"""Konfiguration aus einer TOML-Datei. Keine Pfade, Server oder Mailadressen mehr im Code."""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

try:
    import tomllib  # Python 3.11+
except ModuleNotFoundError:  # pragma: no cover
    import tomli as tomllib  # type: ignore[no-redef]


@dataclass
class Eingang:
    ordner: Path
    maschine: str


@dataclass
class Drucker:
    """Technische Druckerdaten (kommen aus der Tabelle RX_Drucker, gepflegt unter /stammdaten)."""
    art: str = "datei"        # "netzwerk" (Zebra, Port 9100) oder "datei" (schreibt .zpl)
    host: str = ""
    port: int = 9100
    ordner: Path = Path("labels")
    breite_mm: float = 50.0
    hoehe_mm: float = 30.0
    dpi: int = 203


@dataclass
class Mail:
    backend: str = "datei"    # "smtp" oder "datei" (.eml in Ordner, für Test/Probebetrieb)
    smtp_host: str = ""
    smtp_port: int = 25
    starttls: bool = False
    benutzer: str = ""
    passwort: str = ""               # besser über RAMEX_SMTP_PASSWORT setzen
    absender: str = "materialdaten@example.invalid"
    ordner: Path = Path("mails")
    empfaenger: dict[str, list[str]] = field(default_factory=dict)

    def an(self, gruppe: str) -> list[str]:
        return self.empfaenger.get(gruppe, [])


def _standard_vorlagen() -> dict[str, list[str]]:
    from .labels import SCAN_VORLAGEN
    return {k: list(v) for k, v in SCAN_VORLAGEN.items()}


@dataclass
class Konfig:
    db_url: str
    dezimaltrennzeichen: str = ","
    # Lesemodus: Firmendatenbanken nur lesen, RX_-Tabellen in einer lokalen SQLite-Datei
    lesemodus: bool = False
    lokal_datei: Path = Path("ramex_lokal.db")
    pid_sequenz: str = "dbo.RX_ProbeID_Seq"
    # Eigene Datenbank für die RX_-Tabellen (z. B. EKTB_RAM). Leer = RX_-Tabellen liegen in der Materialdatenbank.
    rx_db_url: str = ""
    # Aktiver Datenbank-Modus (nur Anzeige/Log) und Proben-Tabelle als DB.dbo.Tabelle (leer = RX_Probe bzw. Synonym)
    modus: str = ""
    # Verfahren (PROCESS in Stamm_Material) – in der RAM immer gleich, wird nicht abgefragt
    verfahren: str = "RAM-Ex"
    proben_tabelle: str = ""
    eingaenge: list[Eingang] = field(default_factory=list)
    archiv: Path = Path("archiv")
    fehler: Path = Path("fehler")
    wartet: Path = Path("wartet_auf_werte")
    log_ordner: Path = Path("log")
    poll_sekunden: float = 10.0
    kugel_fehlt: str = "kommentar"   # "kommentar" oder "ablehnen"
    kugel_kommentar: str = ("Eine normgerechte Messung der Kugeleindruckhärte ist nicht möglich, da die Probe "
                            "eine Messung 10 mm vom Rand des Probekörpers entfernt nicht zulässt.")
    kugel_kundenforderung: set[str] = field(default_factory=set)
    io_mail_bei_schlauchzug: bool = False
    mail: Mail = field(default_factory=Mail)
    label_ordner: Path = Path("labels")   # Ziel für Drucker der Art "datei" ohne eigenen Ordner
    web_host: str = "0.0.0.0"
    web_port: int = 8080
    api_schluessel: str = ""         # leer = API ohne Schlüssel (nur im geschützten Werksnetz!)
    admin_passwort: str = ""         # leer = Stammdatenpflege im Browser gesperrt
    # Hallenplan (MAIN_RAM): Datenbank EKTB_Leistungskennwerte, leer = Hallenplan ohne Messintervall-Status
    lk_db_url: str = ""
    # Messwerterfassung an der Maschine (Excel <MaschNr>.xlsm)
    messwerte_db_url: str = ""       # EKTB_Messwerte
    spc_db_url: str = ""             # EKTB_SPC_Teilenummer
    ram_eg_empfaenger: list[str] = field(default_factory=list)   # Mail bei Eingriffsgrenzen RAM-Ex
    hallenplan_aktualisierung_s: int = 30
    prozessdaten_quelle: str = ""    # "" = keine Kurven, "simulation" = Vorschau, "pm_quality" = PM-QUALITY
    prozessdaten: dict[str, Any] = field(default_factory=dict)   # Abschnitt [prozessdaten] (PM-QUALITY-Einstellungen)
    basis: Path = Path(".")          # Ordner der ramex.toml (relative Pfade)
    stillstandsgruende: list[str] = field(default_factory=lambda: [
        "Prüfung", "Qualitätsprobleme", "Hubrisse", "Kein Auftrag", "Rohrwechsel", "Wartung / Reparatur",
        "Materialmangel", "Personalmangel", "Sonstiges"])
    messwerterfassung_pfad: str = r"K:\Messwerterfassung\{lk_abteilung}\{maschinennr}.xlsm"
    belegung_status: list[str] = field(default_factory=list)   # leer = Liste aus RAM Planung.xlsx
    # Terminprognose: Arbeitszeit der Extruder und Rüstzeit zwischen zwei Aufträgen
    planung_stunden_pro_tag: float = 24.0
    planung_tage_pro_woche: int = 5           # 5 = Mo–Fr, 7 = durchgehend
    planung_tagesbeginn_h: float = 6.0        # Beginn der Frühschicht: 3 Schichten Mo–Fr = Mo 6:00 bis Sa 6:00
    planung_ruestzeit_h: float = 2.0
    # QR-Code auf dem Label: Tastenfolge je Prüfmethode für die testXpert-Maske ([scan] in der ramex.toml)
    scan_vorlagen: dict[str, list[str]] = field(default_factory=lambda: _standard_vorlagen())
    scan_tabs: int = 2                        # Tabs zwischen zwei Feldern (testXpert: Häkchen + Feld)
    scan_ende: str = ""                       # "" | "tab" | "enter" – Taste nach dem letzten Feld
    lager_ablieferung_einheit: str = "meter"  # Menge der Ablieferung aus dem Lager: "meter" oder "stueck"
    # MCP-Schnittstelle (LibreChat): /mcp/ in der Weboberfläche
    mcp_schreiben: bool = False               # Ändern per Chat erlauben (immer mit Vorschau + Bestätigung)
    mcp_schluessel: str = ""                  # leer = api_schluessel aus [web]; besser über RAMEX_MCP_KEY


def _pfad(basis: Path, wert: Any, default: str) -> Path:
    p = Path(wert or default)
    return p if p.is_absolute() else (basis / p)


def lade_konfig(pfad: str | Path | None = None) -> Konfig:
    pfad = Path(pfad or os.environ.get("RAMEX_CONFIG", "ramex.toml")).resolve()
    if not pfad.exists():
        raise FileNotFoundError(f"Konfigurationsdatei nicht gefunden: {pfad}")
    roh = tomllib.loads(pfad.read_text(encoding="utf-8"))
    basis = pfad.parent

    db = dict(roh.get("datenbank", {}))
    # Umschalter: modus = "test" | "produktiv" – Werte aus [datenbank.<modus>] überschreiben die allgemeinen
    modus = str(os.environ.get("RAMEX_MODUS", db.get("modus", ""))).strip()
    if modus:
        profil = db.get(modus)
        if not isinstance(profil, dict):
            raise ValueError(f"[datenbank] modus = \"{modus}\", aber Abschnitt [datenbank.{modus}] fehlt")
        db.update(profil)
    db_url = os.environ.get("RAMEX_DB_URL", db.get("url", ""))
    if not db_url:
        raise ValueError("[datenbank] url fehlt")

    tr = roh.get("transfer", {})
    m = roh.get("mail", {})
    mail = Mail(
        backend=m.get("backend", "datei"),
        smtp_host=m.get("smtp_host", ""),
        smtp_port=int(m.get("smtp_port", 25)),
        starttls=bool(m.get("starttls", False)),
        benutzer=m.get("benutzer", ""),
        passwort=os.environ.get("RAMEX_SMTP_PASSWORT", m.get("passwort", "")),
        absender=m.get("absender", "materialdaten@example.invalid"),
        ordner=_pfad(basis, m.get("ordner"), "mails"),
        empfaenger={k: list(v) for k, v in m.get("empfaenger", {}).items()},
    )
    k = Konfig(
        db_url=db_url,
        dezimaltrennzeichen=db.get("dezimaltrennzeichen", ","),
        lesemodus=os.environ.get("RAMEX_LESEMODUS", str(db.get("lesemodus", False))).lower() in ("1", "true", "ja"),
        lokal_datei=_pfad(basis, db.get("lokal_datei"), "ramex_lokal.db"),
        pid_sequenz=db.get("pid_sequenz", "dbo.RX_ProbeID_Seq"),
        rx_db_url=os.environ.get("RAMEX_RX_DB_URL", db.get("rx_url", "")),
        modus=modus,
        proben_tabelle=str(db.get("proben_tabelle", "")).strip(),
        verfahren=str(tr.get("verfahren", "RAM-Ex")).strip() or "RAM-Ex",
        eingaenge=[Eingang(_pfad(basis, e["ordner"], "."), str(e["maschine"])) for e in tr.get("eingang", [])],
        archiv=_pfad(basis, tr.get("archiv"), "archiv"),
        fehler=_pfad(basis, tr.get("fehler"), "fehler"),
        wartet=_pfad(basis, tr.get("wartet"), "wartet_auf_werte"),
        log_ordner=_pfad(basis, tr.get("log"), "log"),
        poll_sekunden=float(tr.get("poll_sekunden", 10)),
        kugel_fehlt=tr.get("kugel_fehlt", "kommentar"),
        kugel_kundenforderung={str(t) for t in tr.get("kugel_kundenforderung", [])},
        io_mail_bei_schlauchzug=bool(tr.get("io_mail_bei_schlauchzug", False)),
        mail=mail,
        label_ordner=_pfad(basis, tr.get("label_ordner"), "labels"),
        web_host=roh.get("web", {}).get("host", "0.0.0.0"),
        web_port=int(roh.get("web", {}).get("port", 8080)),
        api_schluessel=os.environ.get("RAMEX_API_KEY", roh.get("web", {}).get("api_schluessel", "")),
        messwerte_db_url=os.environ.get("RAMEX_MESSWERTE_DB_URL", roh.get("messwerterfassung", {}).get("messwerte_url", "")),
        spc_db_url=os.environ.get("RAMEX_SPC_DB_URL", roh.get("messwerterfassung", {}).get("spc_url", "")),
        ram_eg_empfaenger=list(roh.get("messwerterfassung", {}).get("ram_eg_empfaenger", [])),
        lk_db_url=os.environ.get("RAMEX_LK_DB_URL", roh.get("hallenplan", {}).get("url", "")),
        prozessdaten_quelle=roh.get("prozessdaten", {}).get("quelle", ""),
        prozessdaten=dict(roh.get("prozessdaten", {})),
        basis=basis,
        hallenplan_aktualisierung_s=int(roh.get("hallenplan", {}).get("aktualisierung_sekunden", 30)),
        messwerterfassung_pfad=roh.get("hallenplan", {}).get(
            "messwerterfassung_pfad", r"K:\Messwerterfassung\{lk_abteilung}\{maschinennr}.xlsm"),
        admin_passwort=os.environ.get("RAMEX_ADMIN_PASSWORT", roh.get("web", {}).get("admin_passwort", "")),
    )
    pl = roh.get("planung", {})
    k.planung_stunden_pro_tag = float(pl.get("stunden_pro_tag", k.planung_stunden_pro_tag))
    k.planung_tage_pro_woche = int(pl.get("tage_pro_woche", k.planung_tage_pro_woche))
    k.planung_ruestzeit_h = float(pl.get("ruestzeit_h", k.planung_ruestzeit_h))
    k.planung_tagesbeginn_h = float(pl.get("tagesbeginn", k.planung_tagesbeginn_h))
    k.lager_ablieferung_einheit = str(roh.get("lager", {}).get("ablieferung_einheit", "meter"))
    from .labels import SCAN_VORLAGEN, pruefe_vorlagen
    sc = roh.get("scan", {})
    k.scan_vorlagen = {**SCAN_VORLAGEN, **pruefe_vorlagen(sc.get("vorlagen", {}))}
    if sc.get("aktiv", True) is False:
        k.scan_vorlagen = {}
    k.scan_tabs = int(sc.get("tabs", 2))
    k.scan_ende = str(sc.get("ende", "")).lower()
    if k.scan_ende not in ("", "tab", "enter"):
        raise ValueError('[scan] ende muss "", "tab" oder "enter" sein')
    mc = roh.get("mcp", {})
    k.mcp_schreiben = bool(mc.get("schreiben", False))
    k.mcp_schluessel = os.environ.get("RAMEX_MCP_KEY", mc.get("schluessel", ""))
    if roh.get("belegung", {}).get("status"):
        k.belegung_status = [str(s) for s in roh["belegung"]["status"]]
    if roh.get("hallenplan", {}).get("stillstandsgruende"):
        k.stillstandsgruende = [str(g) for g in roh["hallenplan"]["stillstandsgruende"]]
    if "kugel_kommentar" in tr:
        k.kugel_kommentar = tr["kugel_kommentar"]
    if k.kugel_fehlt not in ("kommentar", "ablehnen"):
        raise ValueError("transfer.kugel_fehlt muss 'kommentar' oder 'ablehnen' sein")
    return k
