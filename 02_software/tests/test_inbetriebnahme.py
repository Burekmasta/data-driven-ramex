from pathlib import Path

import sqlalchemy as sa
from fastapi.testclient import TestClient

from conftest import legacy_schema
from ramex.belegung import BelegungRepo
from ramex.cli import main
from ramex.inbetriebnahme import pruefen
from ramex.planung import PlanungRepo
from ramex.web import create_app


def _zeilen(erg, titel):
    return next(a for a in erg.abschnitte if a.titel.startswith(titel)).zeilen


def test_check_findet_luecken(cfg, repo, stamm):
    bel, plan = BelegungRepo(repo.rx_engine), PlanungRepo(repo.rx_engine)
    bel.init_tabellen(), plan.init_tabellen()
    bel.speichern("EX1", {"teilenummer": "T-FRR"})
    plan.speichern("9000001", {"teilenummer": "T-UNBEKANNT", "anlage": "EX1"})
    stamm.speichere_teil("T-OHNESPEC", material="GIBTSNICHT", verfahren="RAM-Ex", neu=True)
    erg = pruefen(cfg=cfg, repo=repo, stamm=stamm, belegung=bel, planung=plan)
    teile = "\n".join(t for _, t in _zeilen(erg, "Teilenummern"))
    assert "T-UNBEKANNT (Planung): nicht in RAMEX-Stammdaten" in teile
    assert "keine Spezifikation in Stamm_Material für GIBTSNICHT / RAM-Ex" in teile
    assert "Messintervall leer" in teile
    plan_ex1 = {z["teil"]: z for z in erg.pruefplan if z["extruder"] == "EX1"}
    assert plan_ex1["T-FRR"]["pruefungen"] == ["Flachzug", "Dichte", "Ringzug", "Rückstellverhalten"]  # Material + Kombi
    assert plan_ex1["T-FRR"]["labels"] == 8 and plan_ex1["T-FRR"]["spec"]                          # 4 × 2 Labels
    assert plan_ex1["T-UNBEKANNT"]["pruefungen"] == ["Flachzug"]
    mail = dict((t.split(" ")[0], s) for s, t in _zeilen(erg, "Mail"))
    assert any(s == "FEHLT" and "Versand aus" in t for s, t in _zeilen(erg, "Mail"))              # backend datei
    assert mail["material_nio"] == "OK"
    assert any("PID" in t or "nächste PID" in t for _, t in _zeilen(erg, "Proben-ID"))
    assert any(s == "FEHLT" and "Admin-Passwort" in t for s, t in _zeilen(erg, "Sicherheit"))
    csv = erg.pruefplan_csv()
    assert csv.startswith("﻿Extruder;Teilenummer") and "T-FRR" in csv and "Flachzug, Dichte, Ringzug" in csv


def test_check_im_browser(cfg, repo, stamm):
    cfg.admin_passwort = "geheim"
    c = TestClient(create_app(cfg, repo, stamm))
    assert c.get("/stammdaten/check", follow_redirects=False).status_code == 303          # erst anmelden
    seite = c.get("/stammdaten/check", auth=("x", "geheim")).text
    assert "Inbetriebnahme-Check" in seite and "Teilenummern" in seite and "Prüfplan als CSV" in seite
    r = c.get("/stammdaten/check/pruefplan.csv", auth=("x", "geheim"))
    assert r.status_code == 200 and "attachment" in r.headers["content-disposition"]


def test_kommandozeile_schreibt_nichts(tmp_path: Path):
    datei = tmp_path / "firma.db"
    e = sa.create_engine(f"sqlite:///{datei}")
    legacy_schema(e)
    e.dispose()
    toml = tmp_path / "ramex.toml"
    toml.write_text(f'[datenbank]\nurl = "sqlite:///{datei.as_posix()}"\n', encoding="utf-8")
    vorher = datei.read_bytes()
    code = main(["--config", str(toml), "inbetriebnahme-check", "--pruefplan", str(tmp_path / "plan.csv")])
    assert code == 1                                     # RX_-Tabellen fehlen, Mail aus -> FEHLT
    assert datei.read_bytes() == vorher                  # nichts angelegt, nichts geändert
    assert (tmp_path / "plan.csv").exists()
