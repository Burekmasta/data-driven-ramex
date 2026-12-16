"""Lokale Demo ohne Firmennetz: SQLite mit nachgebauten Alt-Tabellen, Beispieldaten, Weboberfläche.

    python scripts/demo.py            -> http://localhost:8765
    python scripts/demo.py --netz     -> auch vom iPhone im selben WLAN: http://<IP des Rechners>:8765
    python scripts/demo.py --ohne-prozessdaten  -> Hallenplan nur mit Belegung/Messstatus (wie heute in der Firma)
Labels landen als .zpl in demo/labels, Mails als .eml in demo/mails.
Stammdaten (/stammdaten): Passwort "demo", Benutzername beliebig.
"""
from __future__ import annotations

import datetime as dt
import math
import shutil
import sys
from pathlib import Path

import sqlalchemy as sa
import uvicorn

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "src"), str(ROOT / "tests")]

import conftest  # noqa: E402  (Alt-Schema + Stammdaten aus den Tests)
from ramex.benachrichtigung import Mailer  # noqa: E402
from ramex.config import Konfig, Mail  # noqa: E402
from ramex.db import Repository  # noqa: E402
from ramex.proben import probe_anlegen  # noqa: E402
from ramex.stammdaten import StammdatenRepo  # noqa: E402
from ramex.transfer import TransferService  # noqa: E402
from ramex.hallenplan import LeistungskennwerteRepo  # noqa: E402
from ramex.rohre import RohrRepo, importiere_access, lese_accdb  # noqa: E402
from ramex.messplatz import Entscheidung, MessService  # noqa: E402
from ramex.messwerterfassung import RX_MESSAUFTRAG, LkMessRepo, MesswerteRepo, SpcRepo  # noqa: E402
from ramex.web import create_app  # noqa: E402
from ramex.prozessdaten import Simulation  # noqa: E402

DEMO = ROOT / "demo"
ACCDB = ROOT.parent / "01_altsysteme" / "04_bestandsfuehrung_rohre" / "Bestandsfuehrung_Rohre.accdb"


def aufbauen() -> tuple[Konfig, Repository, StammdatenRepo]:
    DEMO.mkdir(exist_ok=True)
    (DEMO / "demo.db").unlink(missing_ok=True)
    (DEMO / "prozessdaten_demo.sqlite3").unlink(missing_ok=True)    # nachgebaute PM-QUALITY: jedes Mal frisch
    for alt in ("mails", "labels", "zwick_export", "archiv", "fehler", "wartet", "log"):   # jede Vorführung frisch
        shutil.rmtree(DEMO / alt, ignore_errors=True)
    repo = conftest.baue_test_repo(DEMO / "demo.db")
    cfg = Konfig(
        db_url="sqlite://", archiv=DEMO / "archiv", fehler=DEMO / "fehler", wartet=DEMO / "wartet",
        log_ordner=DEMO / "log", mail=Mail(backend="datei", ordner=DEMO / "mails", empfaenger={
            "material_io": ["qs-labor@firma.example"], "material_nio": ["qs-labor@firma.example", "schichtleitung@firma.example"],
            "moldflon_io": ["qs-labor@firma.example"], "moldflon_nio": ["qs-labor@firma.example"],
            "schlauch_nio": ["qs-labor@firma.example"], "entwicklung": ["werkstoffentwicklung@firma.example"],
            "labor": ["werkstoffpruefung@firma.example"], "nachbestellen": ["ramex-lager@firma.example"]}),
        label_ordner=DEMO / "labels", admin_passwort="demo",
        mcp_schreiben=True,           # Demo: Ändern per Chat (MCP unter /mcp/) erlaubt
    )
    stamm = StammdatenRepo(repo.engine, cfg.label_ordner)
    stamm.init_tabellen()
    stamm.importiere_toml(ROOT / "stammdaten.example.toml")
    # Demo: Drucker schreiben .zpl-Dateien statt an echte IPs zu senden
    for d in stamm.drucker_liste():
        stamm.speichere_drucker(d["ID"], name=d["NAME"], art="datei", breite_mm=d["BREITE_MM"],
                                hoehe_mm=d["HOEHE_MM"], dpi=d["DPI"], standort=d["STANDORT"] or "")
    ber = stamm.anlage("EX1").bereich_id
    for nr, bez in (("T-FRR", "Dichtring Kombi FL/RI/RÜ"), ("T-FR", "Dichtring Kombi FL/RI"),
                    ("T-NUR", "Flachdichtung")):
        stamm.speichere_teil(nr, bezeichnung=bez, material="EPDM70", verfahren="RAM-Ex", bereich_id=ber)

    svc = TransferService(cfg, repo, Mailer(cfg.mail))
    a = probe_anlegen(cfg, repo, stamm, anlage="EX1", teilenummer="T-FRR", material="EPDM70", verfahren="RAM-Ex",
                      charge="2611-0412", auftrag="4711")
    exp = conftest.schreibe_export(DEMO / "flach.xlsx", conftest.flach_param(
        **{"Teile-Nr.": "T-FRR", "ProbenID": a.pid, "Charge": "2611-0412"}),
        conftest.FLACH_KOPF, conftest.flach_zeilen())
    svc.verarbeite(exp, "17469")
    probe_anlegen(cfg, repo, stamm, anlage="EX2", teilenummer="T-FR", material="EPDM70", verfahren="RAM-Ex",
                  charge="2611-0415", auftrag="4712")
    b = probe_anlegen(cfg, repo, stamm, anlage="EX1", teilenummer="T-NUR", material="EPDM70", verfahren="RAM-Ex",
                      charge="2611-0420", auftrag="4713")
    exp = conftest.schreibe_export(DEMO / "flach2.xlsx", conftest.flach_param(ProbenID=b.pid, Charge="2611-0420"),
                                   conftest.FLACH_KOPF, conftest.flach_zeilen(sm_nest2=5.0))
    svc.verarbeite(exp, "17469")
    auftrag_verlauf_demo(repo)
    lk_beispieldaten(repo)
    lager_demo(cfg, repo, stamm)
    belegung_demo(repo, stamm)
    planung_demo(repo, stamm)
    ablieferung_demo(repo)
    return cfg, repo, stamm


def auftrag_verlauf_demo(repo: Repository) -> None:
    """Auftrag 4711 mit früheren Proben (erfundene Werte): Bruchdehnung fällt langsam Richtung Untergrenze,
    Zugfestigkeit und Dichte stabil – für die Gesamtübersicht /auftrag/4711."""
    import random
    import sqlalchemy as sa
    rnd = random.Random(4711)
    jetzt = dt.datetime.now()
    sql = sa.text("INSERT INTO Messungen_Material (PROBEID, NEST, TEILENUMMER, MATERIAL, VERFAHREN, CHARGE, AUFTRAG, "
                  "MASCHINE, DATUM, DICHTE, ZUGFESTIGKEIT_LAENGS, BRUCHDEHNUNG_LAENGS, QUERSCHNITT, STATUS) VALUES "
                  "(:p, :n, 'T-FRR', 'EPDM70', 'RAM-Ex', '2611-0412', '4711', '17469', :d, :di, :zf, :bd, '9,42', 'Frei')")
    with repo.engine.begin() as c:
        for i in range(10):
            datum = jetzt - dt.timedelta(hours=8 * (10 - i) + 1)
            for nest in (1, 2, 3):
                c.execute(sql, {"p": f"P10129{i:02d}", "n": str(nest), "d": datum,
                                "di": f"{1.205 + rnd.uniform(-.01, .01):.3f}".replace(".", ","),
                                "zf": f"{25 + rnd.uniform(-1.5, 1.5):.1f}".replace(".", ","),
                                "bd": f"{560 - 30 * i + rnd.uniform(-25, 25):.0f}"})


def lager_demo(cfg: Konfig, repo: Repository, stamm: StammdatenRepo) -> None:
    """Stangenlager wie am Regal: Reihen je Extruder, Fächer mit Stangen, Prüfstatus aus den Demo-Proben."""
    from ramex.lager import LagerRepo
    lager = LagerRepo(repo.engine)
    lager.init_tabellen()
    gut = probe_anlegen(cfg, repo, stamm, anlage="EX4", teilenummer="70037852", material="EPDM70",
                        verfahren="RAM-Ex", charge="2611-0430", auftrag="4720", drucken=False)
    with repo.rx_transaktion() as c:                 # Prüfung i.O. (in echt: Zwick-Transfer)
        repo.setze_pruefauftrag(c, gut.pid, "Flachzug", "io", "17469", "")
        repo.setze_probe_status(c, gut.pid, "Frei")
    from ramex.lager import regale_anlegen
    regale_anlegen(lager)
    ids = {x["NAME"]: x["ID"] for x in lager.lager_liste()}
    lid = ids["Regal 1"]
    lager.speichere_lager(lid, name="Regal 1", reihen=10, faecher=12, versatz=True, stangenlaenge=2,
                          reihen_anlagen={1: "EX1", 2: "EX4", 3: "EX2", 4: "EX1", 5: "EX13", 7: "EX4"})
    jetzt = dt.datetime.now()
    heute6 = jetzt.replace(hour=6, minute=0, second=0, microsecond=0)
    if jetzt.hour < 6:
        heute6 -= dt.timedelta(days=1)
    belegung = [  # Reihe, Fächer, Anlage, Teil, Charge, Auftrag, Stück je Schicht (Früh, Spät, Nacht)
        (1, 6, "EX1", "T-NUR", "2611-0420", "4713", (2, 2, 1)),
        (2, 7, "EX4", "70037852", "2611-0430", "4720", (2, 1, 2)),
        (3, 8, "EX2", "T-FR", "2611-0415", "4712", (2, 2, 2)),
        (4, 7, "EX1", "T-FRR", "2611-0412", "4711", (1, 2, 1)),
        (5, 5, "EX13", "70117170", "2611-0444", "4730", (3, 2, 0)),
    ]
    for reihe, n, anlage, teil, charge, fa, je in belegung:
        for s in range(1, n + 1):
            for i, (k, stk) in enumerate(zip("FSN", je)):
                if stk:
                    lager.einlagern(lid, reihe=reihe, spalte=s, anlage=anlage, teilenummer=teil, charge=charge,
                                    auftrag=fa, stueck=stk, benutzer="Demo", schicht=k,
                                    zeit=heute6 - dt.timedelta(days=1) + dt.timedelta(hours=8 * i + 1, minutes=s))
    for s in range(1, 9):                            # untere Reihen ohne Ring
        lager.einlagern(lid, reihe=8, spalte=s, anlage="EX2", teilenummer="T-FR", charge="2611-0415", auftrag="4712",
                        stueck=6, benutzer="Demo", zeit=jetzt - dt.timedelta(days=2))
    lager.einlagern(lid, reihe=None, spalte=None, anlage="EX4", teilenummer="70037852", charge="2611-0430",
                    auftrag="4720", stueck=14, benutzer="Demo")
    for s in range(1, 5):                            # Musterregal: Muster der Woche
        lager.einlagern(ids["Musterregal"], reihe=1, spalte=s, anlage="EX1", teilenummer="T-NUR", charge="2611-0420",
                        auftrag="4713", stueck=1, benutzer="Demo", zeit=jetzt - dt.timedelta(days=4 - s))
    # Abgänge für Ausschussquote und Gründe
    for grund, stk in (("Oberfläche / Optik", 3), ("Maßabweichung", 2)):
        b = lager.einlagern(lid, reihe=9, spalte=1, anlage="EX4", teilenummer="70037852", charge="2611-0430",
                            auftrag="4720", stueck=stk, benutzer="Demo", zeit=jetzt - dt.timedelta(days=2))
        lager.abgang(b, art="ausschuss", grund=grund, benutzer="Demo")
    b = lager.einlagern(lid, reihe=9, spalte=2, anlage="EX4", teilenummer="70037852", charge="2611-0430",
                        auftrag="4720", stueck=40, benutzer="Demo", zeit=jetzt - dt.timedelta(days=3))
    lager.abgang(b, art="entnommen", grund="Versand", benutzer="Demo")


def belegung_demo(repo: Repository, stamm: StammdatenRepo) -> None:
    """Extruderbelegung mit erfundenen Aufträgen (Aufbau wie RAM Planung.xlsx)."""
    from ramex.belegung import BelegungRepo
    bel = BelegungRepo(repo.engine)
    bel.init_tabellen()
    status = {1: "Läuft", 2: "Steht", 3: "Läuft", 4: "Werkzeugwechsel", 5: "Steht", 6: "Läuft", 7: "Steht",
              8: "Materialprüfung", 9: "Läuft", 10: "Läuft", 11: "Anlauf neuer FA", 12: "Fehlender Rohstoff",
              13: "Läuft", 14: "Läuft"}
    rohre = ["1-Fach lang", "4-Fach lang", "6-Fach kurz", "10-Fach lang", "12-Fach"]
    for a in stamm.anlagen():
        n = int(a.key[2:]) if a.key[2:].isdigit() else 0
        stamm.setze_anlage_felder(a.key, arbeitsplatz=f"180{n:02d}", werkzeuge="1/4/6/10/12-Fach")
        st = status.get(n, "Läuft")
        laeuft = st not in ("Steht",)
        jetzt = dt.datetime.now()
        # Verlauf der letzten Stunden, damit der Zeitstrahl auch ohne Prozessdaten etwas zeigt
        bel.speichern(a.key, {"status": "Läuft"}, benutzer="Demo", zeit=jetzt - dt.timedelta(hours=10))
        if n % 4 == 2 and st == "Läuft":
            bel.speichern(a.key, {"status": "Werkzeugwechsel"}, benutzer="Demo", zeit=jetzt - dt.timedelta(hours=5))
            bel.speichern(a.key, {"status": "Anlauf neuer FA"}, benutzer="Demo", zeit=jetzt - dt.timedelta(hours=4))
            bel.speichern(a.key, {"status": "Läuft"}, benutzer="Demo", zeit=jetzt - dt.timedelta(hours=3, minutes=20))
        seit = jetzt - dt.timedelta(hours=1 + n % 5, minutes=10 * (n % 6)) if st != "Läuft" else jetzt
        bel.speichern(a.key, {
            "status": st, "fa": f"90{n:02d}{4711 + n}" if laeuft else "", "teilenummer": f"700{36000 + 37 * n}" if laeuft else "",
            "rohstoff": ("HS22116", "TF4215", "807NX", "HS22219")[n % 4] if laeuft else "",
            "rohre": rohre[n % 5] if laeuft else "", "werkzeugmasse": f"{8 + n % 7},{n % 10}x{18 + n}x2000" if laeuft else "",
            "rohr_info": "Neue Rohre 01.12" if n % 3 == 0 else "", "info": "Update Temperatur erl." if n % 4 == 1 else "",
            "folge_fa": f"91{n:02d}{5000 + n}", "prio": str(1 + n % 3),
            "stundenleistung": str(round(4 + (n * 7) % 9 * 0.5, 1)) if laeuft and n % 5 else ""},
            benutzer="Demo", quelle="import", zeit=seit)
        if laeuft:   # Teil auch in den Stammdaten (wie aus Blatt Extruderzuordnung)
            stamm.speichere_teil(f"700{36000 + 37 * n}", material=("HS22116", "TF4215", "807NX", "HS22219")[n % 4],
                                 verfahren="RAM-Ex", bereich_id=a.bereich_id, kunde=("Faltenbalg", "Siemens", "Conti")[n % 3],
                                 extruder=f"{a.key}, EX{(n % 14) + 1}", werkzeug=f"{8 + n % 7},{n % 10}x{18 + n}x2000",
                                 rohre=rohre[n % 5], stundenleistung=str(round(3 + (n * 5) % 7 * 0.5, 1)))


def planung_demo(repo: Repository, stamm: StammdatenRepo) -> None:
    """Auftragsplanung mit erfundenen FAs: Folge-FAs aus der Belegung, Termine verteilt, ein paar Häkchen."""
    from ramex.planung import PlanungRepo
    plan = PlanungRepo(repo.engine)
    plan.init_tabellen()
    heute = dt.date.today()
    eintraege = [  # n (Extruder), FA, Termin in Tagen, Häkchen
        (1, "9001" + "4712", 0, {}), (4, "9104" + "5004", -2, {"druck_offen": True}),
        (3, "9103" + "5003", 3, {"geruestet": True}), (6, "9106" + "5006", 5, {}), (6, "9106" + "5106", 12, {"manuell": True}),
        (9, "9109" + "5009", 20, {}), (12, "9112" + "5012", 1, {"ap_anpassen": True}), (13, "9113" + "5013", 30, {}),
        (0, "9200" + "0001", 9, {}),
        # laufende FAs (aus der Belegung) mit Menge, damit die Terminprognose rechnen kann
        (3, f"9003{4714}", 6, {}), (6, f"9006{4717}", 4, {}), (9, f"9009{4720}", 9, {}), (13, f"9013{4724}", 7, {}),
    ]
    for n, fa, tage, flags in eintraege:
        a = stamm.anlage(f"EX{n}")
        teil = f"700{36000 + 37 * n}" if n else "70036037"
        plan.speichern(fa, {"teilenummer": teil, "arbeitsplatz": a.arbeitsplatz if a else "",
                            "termin": heute + dt.timedelta(days=tage), "zustaendig": "Dispo",
                            "menge": str(400 + (int(fa[-3:]) * 37) % 1600), **flags}, benutzer="Demo")


def ablieferung_demo(repo: Repository) -> None:
    """Erfundene Ablieferungen der letzten 8 Monate (Aufbau wie Blatt "Aufträge abgeliefert")."""
    from ramex.ablieferung import AblieferungRepo
    ab = AblieferungRepo(repo.engine)
    ab.init_tabellen()
    heute = dt.date.today()
    for i in range(140):
        n = 1 + (i * 5) % 14
        menge = 200 + (i * 137) % 1800
        aus = round(menge * ((i * 7) % 9) / 100 * (2 if n in (3, 12) else 1))
        soll_kg = round(menge * 0.38, 1)
        ab.speichern(None, {
            "datum": (heute - dt.timedelta(days=240 - i * 1.7)).isoformat(), "fa": f"89{n:02d}{3000 + i}",
            "teilenummer": f"700{36000 + 37 * n}", "anlage": f"EX{n}", "menge": menge, "ausschuss": aus,
            "rohstoff": ("HS22116", "TF4215", "807NX", "HS22219")[n % 4], "soll": menge - (i % 3) * 50,
            "rohstoff_soll_kg": soll_kg, "rohstoff_ist_kg": round(soll_kg * (0.97 + (i % 8) / 100), 1),
            "teillieferung": i % 6 == 0}, benutzer="Demo")


def messplatz_aufbauen(cfg: Konfig, repo: Repository, stamm: StammdatenRepo) -> MessService:
    """Nachgebaute EKTB_SPC_Teilenummer / EKTB_Messwerte mit den zwei Teilen aus 100660.xlsm und 17727.xlsm."""
    for f in ("spc.db", "messwerte.db"):
        (DEMO / f).unlink(missing_ok=True)
    spc_e = sa.create_engine(f"sqlite:///{DEMO / 'spc.db'}")
    mw_e = sa.create_engine(f"sqlite:///{DEMO / 'messwerte.db'}")
    teil_17727 = {"Teilenummer": "70045482", "Arbeitsgang": "RAM-Ex", "Prüfart": "ZP",
                  "Bezeichnung": "S WKZ 35x3000 RU 20202", "Vorgang": "1009", "Komplett": "0", "Insel": "4",
                  "Merkmal1": "2|AußenØ|1|31,6|32,3|31,6|0|0|0|+ 0,7|0|1|10|0|0",
                  "Merkmal2": "2|Stundenleistung|1|1,3|2,5|0,1|1|0|0|± 1,2|0|1|20|1,5|1,1"}
    conftest.spc_schema(spc_e, (conftest.TEIL_RAM, conftest.TEIL_SPC, teil_17727))
    conftest.messwerte_schema(mw_e)
    RX_MESSAUFTRAG.create(repo.engine, checkfirst=True)
    with repo.engine.begin() as c:
        c.execute(sa.text("INSERT INTO Settings (id, EMAIL_NIO_INSEL4) VALUES (1, 'qs-insel4@example.invalid')"))
        c.execute(sa.text("INSERT INTO EmailTable (ID, EmailTo) VALUES (3, 'qs@example.invalid')"))
    cfg.ram_eg_empfaenger = ["ramex-eingriffsgrenzen@example.invalid"]
    mess = MessService(cfg, repo, stamm, lk=LkMessRepo(repo.engine), spc=SpcRepo(spc_e), mw=MesswerteRepo(mw_e),
                       mailer=Mailer(cfg.mail))
    mess.auftrag_starten("EX14", auftrag="9006778", teilenummer="70054108", charge="0000978877")
    mess.auftrag_starten("EX10", auftrag="8922821", teilenummer="70045482", charge="0000979204")
    for stand, (d, s) in enumerate((("31,8", "1,3"), ("31,9", "1,4"), ("31,7", "1,2"))):
        mess.uebertragen("EX10", {1: [d], 2: [s]}, stand, Entscheidung(esp_kommentar="Schichtbezogene ESP"))
    return mess


def lk_beispieldaten(repo: Repository) -> None:
    """Erfundene Messzeitpunkte in nachgebauten Leistungskennwerte-Tabellen, damit alle Zustände sichtbar sind."""
    conftest.lk_schema(repo.engine)
    jetzt = dt.datetime.now()
    faelle = {  # Maschine: (Teilenummer, Stunden seit Messung, NIO) – None = noch keine Messung
        "17469": ("T-FRR", 3, None), "8169": ("70789518", 6.5, None), "17496": ("70114680", 9, None),
        "7772": ("70000295", 30, None), "17045": ("T-NUR", 1, "NIO"), "17258": ("70841811", 2, None),
        "7773": ("70002850", 20, None), "17645": None, "7649": ("70596000", 7.8, None),
        "17727": ("70789224", 12, None), "18280": ("T-FR", 4, None), "18753": ("70596450", 26, None),
        "18762": ("70117170", 0.5, None), "100660": ("70794651", 5, None),
    }
    for nr, fall in faelle.items():
        if fall:
            teil, stunden, nio = fall
            conftest.lk_messung(repo.engine, nr, f"FA{nr}", teil, jetzt - dt.timedelta(hours=stunden + 8), None)
            conftest.lk_messung(repo.engine, nr, f"FA{nr}", teil, jetzt - dt.timedelta(hours=stunden), nio)
    with repo.engine.begin() as c:
        for nr in faelle:
            c.execute(sa.text("INSERT INTO RAMEX (Maschine, Stillstand) VALUES (:m, :s)"),
                      {"m": nr, "s": 1 if nr == "7773" else 0})


def kardex_demo(rohre: RohrRepo) -> None:
    """Tablare aus dem echten Bestand anlegen; für die Vorführung die Sätze auf Fächer verteilen.
    Im echten Betrieb bestätigt der Werker das Fach beim nächsten Griff ins Tablar."""
    import sqlalchemy as sa
    from ramex.kardex import KardexRepo
    from ramex.rohre import RX_KARDEX_TABLAR, RX_ROHRSATZ, kardex_ort
    k = KardexRepo(rohre)
    k.aus_bestand_anlegen()
    with rohre.engine.begin() as c:
        c.execute(RX_KARDEX_TABLAR.update().values(GERAET="G8"))   # wie auf dem Foto „G8 T 119“
        for t in k.tablare():
            frei = [f["nr"] for f in t["faecher"] if not f["satz"]]
            # ein Satz je Tablar ab dem dritten bleibt ohne Fach – so lässt sich das Bestätigen zeigen
            for i, s in enumerate(t["ohne_fach"]):
                if not frei or (i == len(t["ohne_fach"]) - 1 and i >= 2):
                    break
                nr = frei.pop(0)
                c.execute(RX_ROHRSATZ.update().where(RX_ROHRSATZ.c.ID == s["ID"]).values(
                    FACH=nr, ORT=kardex_ort(t["NUMMER"], nr)))
    # Zum Vorführen: ein neuer Satz 15x28x1160 an der Ramex und einer, der ausgebaut zum Sandstrahlen bereitliegt
    neu = rohre.anlegen(masse="15x28x1160", groesse="10x", anzahl=2, bemerkung="Demo")
    rohre.aktion(neu[1], "strahlen_einbauen", anlage="EX3", auftrag="4720", material="EPDM70")
    rohre.aktion(neu[1], "ausbauen", meter=1850)
    print(f"Kardex: {len(k.tablare())} Tablare")


def pm_quality_demo(cfg: Konfig, stamm: StammdatenRepo, sim: Simulation):
    """Nachgebaute PM-QUALITY-API (Werte aus der Simulation, alle 2 s ein Messpunkt) + echter Sammler/Live-Dienst."""
    import httpx

    from ramex.pmquality import SIGNALE, LiveDienst, PmEinstellungen, PmKlient, PmQualityQuelle, Sammler
    anlagen = [a for a in stamm.anlagen(nur_aktiv=True) if a.maschinennr]
    einheit_nr = {}
    for a in anlagen:
        nr = int("".join(ch for ch in a.key if ch.isdigit()) or 0)
        einheit_nr[f"{nr:02d}RAM Demo"] = a.maschinennr
    adressen = list(SIGNALE)
    kanal = {"DB_PROZ_DR_IST_MAX": "druck", "DB_TMP_T_IST1": "t1", "DB_TMP_T_IST2": "t2", "DB_TMP_T_IST3": "t3",
             "DB_TMP_T_IST4": "t4"}

    def antwort(req: httpx.Request) -> httpx.Response:
        pfad = req.url.path
        if pfad == "/connect/token":
            return httpx.Response(200, json={"access_token": "demo", "expires_in": 3600})
        if pfad.endswith("/productionunits"):
            return httpx.Response(200, json=[{"id": i, "name": n} for i, n in enumerate(einheit_nr)])
        if pfad.endswith("/pmquality/batches"):
            n = req.url.params["ProductionUnitName"]
            return httpx.Response(200, json=[{"id": f"B-{einheit_nr[n]}", "productionUnitName": n,
                                              "startTime": "2026-01-01T00:00:00Z"}] if n in einheit_nr else [])
        teile = pfad.split("/")
        maschine = teile[teile.index("batches") + 1][2:]
        if pfad.endswith("/datapoints"):
            return httpx.Response(200, json=[{"id": i, "address": f"PLC/{a}"} for i, a in enumerate(adressen)])
        adresse = adressen[int(teile[-2])]
        von = dt.datetime.fromisoformat(req.url.params["From"].replace("Z", "+00:00")).astimezone().replace(tzinfo=None)
        bis = min(dt.datetime.fromisoformat(req.url.params["To"].replace("Z", "+00:00")).astimezone().replace(tzinfo=None), dt.datetime.now())
        von = von.replace(microsecond=0) + dt.timedelta(seconds=von.second % 2 + (1 if von.microsecond else 0))
        if bis <= von:
            return httpx.Response(200, json=[])
        v = sim.verlauf(maschine, von, bis, schritt_s=2)
        k = kanal.get(adresse)
        werte = []
        for i, t in enumerate(v.zeiten):
            if k:
                w = v.werte[k][i]
            elif adresse == "DB_PROZ_T_ZYK_IST":
                w = 40 + (zlib_crc(maschine) % 20) + 0.5 * math.sin(t.timestamp() / 90)
            elif adresse == "DB_ROHR_DELTA_Hub":
                w = round((t.timestamp() % 600) / 600 * 180, 1)
            else:
                w = 1.0 if (v.werte["druck"][i] or 0) > 20 else 0.0
            werte.append({"timestamp": t.astimezone(dt.timezone.utc).isoformat(), "value": w})
        seite, groesse = int(req.url.params["PageNumber"]), int(req.url.params["PageSize"])
        return httpx.Response(200, json=werte[(seite - 1) * groesse: seite * groesse])

    e = PmEinstellungen(speicher=Path(cfg.label_ordner).parent / "prozessdaten_demo.sqlite3", nachladen_h=2,
                        intervall_s=30, pause_s=0)
    klient = PmKlient(e, "demo", "demo", session=httpx.Client(transport=httpx.MockTransport(antwort)))
    sammler = Sammler(e, klient=klient, maschinen=lambda: [a.maschinennr for a in anlagen])
    sammler.hinweise.update({a.maschinennr: a.key for a in anlagen})
    print("PM-QUALITY (nachgebaut): erster Abruf …")
    sammler.einmal()
    sammler.starten()
    return PmQualityQuelle(e, speicher=sammler.speicher, live=LiveDienst(sammler))


def zlib_crc(text: str) -> int:
    import zlib
    return zlib.crc32(text.encode())


if __name__ == "__main__":
    cfg, repo, stamm = aufbauen()
    mess = messplatz_aufbauen(cfg, repo, stamm)
    rohre = RohrRepo(repo.engine)
    rohre.init_tabellen()
    if ACCDB.exists():   # echter Bestand aus der Access-Datenbank
        try:
            b = importiere_access(rohre, lese_accdb(str(ACCDB)))
            print(f"Rohrsätze übernommen: {b['uebernommen']} ({len(b['uebersprungen'])} beschädigte Zeilen übersprungen)")
            kardex_demo(rohre)
        except Exception as e:   # Demo läuft auch ohne Rohrdaten weiter
            print(f"Hinweis: Rohrsätze nicht geladen – {e}")
    print("Demo: http://localhost:8765/demo (Leitfaden)  –  Stammdaten-Passwort: demo")
    lk = LeistungskennwerteRepo(repo.engine)   # Demo: dieselbe SQLite-Datei
    # Prozesskurven bis zur Anbindung von PM Quality Live simuliert; ein paar Maschinen in anderen Zuständen
    prozess = Simulation({"7773": "steht", "17645": "aufheizen", "18753": "abkuehlen", "7772": "bereit",
                          "17496": "unruhig", "18280": "anlauf"})
    from ramex.betrieb import StillstandRepo
    still = StillstandRepo(repo.engine)
    still.init_tabellen()
    still.setze("EX7", "Kein Auftrag", zeit=dt.datetime.now() - dt.timedelta(hours=20), benutzer="Demo")
    if "--ohne-prozessdaten" in sys.argv:    # so sieht es heute in der Firma aus (noch kein PM Quality Live)
        prozess = None
    if "--pm-quality" in sys.argv:           # ganzer Weg über die (nachgebaute) PM-QUALITY-REST-API
        prozess = pm_quality_demo(cfg, stamm, prozess)
    uvicorn.run(create_app(cfg, repo, stamm, lk, mess, rohre, demo=True, prozess=prozess),
                host="0.0.0.0" if "--netz" in sys.argv else "127.0.0.1", port=8765)
