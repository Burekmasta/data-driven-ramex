"""PM-QUALITY als Prozessdatenquelle: Druck, Temperaturzonen, Zykluszeit, Hub, Produktionsstatus je Extruder.

Aufbau (nur lesend auf PM-QUALITY):

    PM-QUALITY REST-API  ──Sammler (Hintergrund, alle intervall_s)──►  lokale SQLite-Datei  ──►  Kurven im Browser
    https://<host>:3081/api/v1                                          prozessdaten.sqlite3      Hallenplan, Extruder

Warum ein Zwischenspeicher: Der Hallenplan zeichnet für jeden Extruder 24 h Verlauf und wird alle 30 s neu
geladen. Das direkt bei PM-QUALITY abzufragen hieße hunderte langsame Anfragen je Seitenaufruf. Der Sammler
holt stattdessen nur, was seit dem letzten Abruf dazugekommen ist, und die Seiten lesen lokal (Millisekunden).
Fällt PM-QUALITY aus, bleibt der Verlauf bis dahin sichtbar; danach holt der Sammler die Lücke nach.

Gespeichert wird zweifach:
  wert  – je Kanal auf ein Raster verdichtet (Standard 10 s), 90 Tage: Druck als Maximum (Spitzendruck des
          Kolbenhubs bleibt sichtbar), Produktionsstatus als letzter Wert, alles andere als Mittelwert
  roh   – unverdichtete Werte der letzten Stunden (live_stunden) für die Sekunden-Ansicht
PM-QUALITY bleibt die Quelle der Rohdaten.

Takt: Der Sammler fragt alle Extruder reihum ab (intervall_s, Standard 30 s). Schaut jemand einen Extruder an,
fragt der Live-Dienst genau diesen zusätzlich jede Sekunde ab (live_takt_s) – nur solange die Seite offen ist.

Welche Charge (Batch) gerade läuft, sucht RAMEX selbst wie scan_all_extruders.py: Produktionseinheit des
Extruders (Name beginnt mit der zweistelligen Extrudernummer und "RAM", z. B. "13RAM…") -> jüngster Batch.

Zugang: OAuth2 Client Credentials (Token-Server https://<host>:3079/connect/token). Client-ID und -Secret
nur aus den Umgebungsvariablen RAMEX_PM_CLIENT_ID / RAMEX_PM_CLIENT_SECRET (alt: PM_CLIENT_ID / PM_CLIENT_SECRET),
nie in ramex.toml.
"""
from __future__ import annotations

import csv
import datetime as dt
import logging
import os
import sqlite3
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

from .prozessdaten import KANAELE, Verlauf

log = logging.getLogger("ramex.pmquality")
logging.getLogger("httpx").setLevel(logging.WARNING)      # sonst eine Logzeile je Anfrage (live: mehrere pro Sekunde)

# Adresse des Datenpunkts (letzter Teil nach "/") -> Kanal in RAMEX
SIGNALE: dict[str, str] = {
    "DB_PROZ_DR_IST_MAX": "druck",
    "DB_TMP_T_IST1": "t1",
    "DB_TMP_T_IST2": "t2",
    "DB_TMP_T_IST3": "t3",
    "DB_TMP_T_IST4": "t4",
    "DB_PROZ_T_ZYK_IST": "zyklus",
    "DB_ROHR_DELTA_Hub": "hub",
    "PM_Quality_Produktionsstatus": "status",
}
MAX_KANAELE = ("druck",)          # je Rasterfeld Maximum
LETZTER_KANAELE = ("status",)     # je Rasterfeld letzter Wert
SEITE = 400                       # PageSize der API


# ------------------------------------------------------------------------------------------------ Einstellungen
@dataclass
class PmEinstellungen:
    host: str = "bievmpmq1"
    api_port: int = 3081
    token_port: int = 3079
    tls_pruefen: bool | str = False          # True, False oder Pfad zu einer CA-Datei (.pem)
    speicher: Path = Path("prozessdaten.sqlite3")
    intervall_s: int = 30
    live_takt_s: float = 1.0                 # Abfrage des gerade angezeigten Extruders
    live_nachlauf_s: float = 20.0            # so lange nach dem letzten Seitenabruf weiter live abfragen
    live_stunden: float = 3.0                # Rohwerte lokal so lange aufheben
    batch_pruefen_s: int = 300               # so oft prüfen, ob eine neue Charge (Batch) begonnen hat
    einheit_muster: str = r"^\d{2}RAM"       # Produktionseinheiten der RAM-Extruder in PM-QUALITY
    nachladen_h: float = 24.0                # beim ersten Start so weit zurück holen
    max_luecke_h: float = 72.0               # nach längerem Ausfall höchstens so weit nachholen
    fenster_min: int = 30                    # Zeitfenster je Abfrage (wird bei vollen Seiten halbiert)
    raster_s: int = 10
    aufbewahren_tage: int = 90
    pause_s: float = 0.2                     # zwischen zwei Anfragen (PM-QUALITY schonen)
    maschinen: dict[str, str] = field(default_factory=dict)   # Maschinennummer RAMEX -> Extruder in PM-QUALITY
    batches: dict[str, str] = field(default_factory=dict)     # Maschinennummer oder Extruder -> Batch-ID
    batch_datei: Path | None = None          # extruder_uebersicht.csv (Spalten extruder;batch_id)
    signale: dict[str, str] = field(default_factory=lambda: dict(SIGNALE))

    def konfigurierte_maschinen(self) -> list[str]:
        """Maschinennummern aus [prozessdaten.maschinen] und aus batches (ohne PM-Namen doppelt zu zählen)."""
        namen = set(self.maschinen.values())
        return list(dict.fromkeys([*self.maschinen, *(k for k in self.batches if k not in namen)]))

    @classmethod
    def aus_dict(cls, d: dict[str, Any], basis: Path = Path(".")) -> "PmEinstellungen":
        def pfad(x: Any, standard: str | None) -> Path | None:
            if not x and standard is None:
                return None
            p = Path(str(x or standard))
            return p if p.is_absolute() else basis / p
        tls = d.get("tls_pruefen", False)
        if d.get("ca_datei"):
            tls = str(pfad(d["ca_datei"], None))
        return cls(
            host=str(d.get("host", cls.host)), api_port=int(d.get("api_port", 3081)),
            token_port=int(d.get("token_port", 3079)), tls_pruefen=tls,
            speicher=pfad(d.get("speicher"), "prozessdaten.sqlite3") or Path("prozessdaten.sqlite3"),
            intervall_s=max(5, int(d.get("intervall_s", 30))), nachladen_h=float(d.get("nachladen_h", 24)),
            live_takt_s=max(0.5, float(d.get("live_takt_s", 1.0))),
            live_nachlauf_s=float(d.get("live_nachlauf_s", 20)), live_stunden=float(d.get("live_stunden", 3)),
            batch_pruefen_s=max(30, int(d.get("batch_pruefen_s", 300))),
            einheit_muster=str(d.get("einheit_muster", r"^\d{2}RAM")),
            max_luecke_h=float(d.get("max_luecke_h", 72)), fenster_min=max(1, int(d.get("fenster_min", 30))),
            raster_s=max(1, int(d.get("raster_s", 10))), aufbewahren_tage=max(1, int(d.get("aufbewahren_tage", 90))),
            pause_s=float(d.get("pause_s", 0.2)),
            maschinen={str(k): str(v) for k, v in (d.get("maschinen") or {}).items()},
            batches={str(k): str(v) for k, v in (d.get("batches") or {}).items()},
            batch_datei=pfad(d.get("batch_datei"), None),
            signale={**SIGNALE, **{str(k): str(v) for k, v in (d.get("signale") or {}).items()}},
        )


# ------------------------------------------------------------------------------------------------ REST-Zugriff
class PmFehler(RuntimeError):
    pass


class PmKlient:
    """Dünne, nur lesende Hülle um die PM-QUALITY-API (Token wird zwischengespeichert und erneuert)."""

    def __init__(self, e: PmEinstellungen, client_id: str | None = None, secret: str | None = None,
                 session: Any = None):
        self.e = e
        self.id = client_id or os.environ.get("RAMEX_PM_CLIENT_ID") or os.environ.get("PM_CLIENT_ID") or ""
        self.secret = secret or os.environ.get("RAMEX_PM_CLIENT_SECRET") or os.environ.get("PM_CLIENT_SECRET") or ""
        if session is None:
            import ssl

            import httpx
            tls = e.tls_pruefen
            verify: Any = ssl.create_default_context(cafile=tls) if isinstance(tls, str) else bool(tls)
            session = httpx.Client(verify=verify, timeout=httpx.Timeout(90.0, connect=10.0))
        self.s = session
        self._token: str | None = None
        self._token_bis = 0.0

    @property
    def api(self) -> str:
        return f"https://{self.e.host}:{self.e.api_port}/api/v1"

    def token(self) -> str:
        if self._token and time.time() < self._token_bis:
            return self._token
        if not self.id or not self.secret:
            raise PmFehler("RAMEX_PM_CLIENT_ID / RAMEX_PM_CLIENT_SECRET fehlen (Umgebungsvariablen)")
        r = self.s.post(f"https://{self.e.host}:{self.e.token_port}/connect/token",
                        data={"client_id": self.id, "client_secret": self.secret, "grant_type": "client_credentials"})
        if not _ok(r):
            raise PmFehler(f"Token: HTTP {r.status_code}")
        j = r.json()
        self._token = j["access_token"]
        self._token_bis = time.time() + max(60, int(j.get("expires_in", 3600)) - 120)
        return self._token

    def get(self, pfad: str, params: dict[str, Any] | None = None) -> list[dict[str, Any]]:
        for versuch in (1, 2):
            r = self.s.get(self.api + pfad, params=params,
                           headers={"Authorization": "Bearer " + self.token(), "Accept": "application/json"})
            if r.status_code == 401 and versuch == 1:
                self._token = None                       # abgelaufen -> einmal neu anmelden
                continue
            if not _ok(r):
                raise PmFehler(f"HTTP {r.status_code} bei {pfad}: {r.text[:160]}")
            return _liste(r.json())
        raise PmFehler("nicht angemeldet")

    def einheiten(self) -> list[dict[str, Any]]:
        return self.get("/pmquality/productionunits")

    def batches(self, einheit: str, seiten: int = 5, groesse: int = 100) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        for seite in range(1, seiten + 1):
            rows = self.get("/pmquality/batches", {"ProductionUnitName": einheit, "PageSize": groesse,
                                                   "PageNumber": seite})
            out += rows
            if len(rows) < groesse:
                break
        return out

    def datenpunkte(self, batch: str) -> list[dict[str, Any]]:
        return self.get(f"/pmquality/batches/{batch}/datapoints")

    def daten(self, batch: str, punkt: Any, von: dt.datetime, bis: dt.datetime) -> list[tuple[float, float]]:
        """(Unix-Zeit UTC, Wert) im Zeitraum, alle Seiten; bei sehr vielen Werten Fenster halbieren."""
        out: list[tuple[float, float]] = []
        for seite in range(1, 51):
            rows = self.get(f"/pmquality/batches/{batch}/datapoints/{punkt}/data",
                            {"From": von.isoformat(), "To": bis.isoformat(), "PageSize": SEITE, "PageNumber": seite})
            for r in rows:
                t, w = _zeit(r.get("timestamp")), _zahl(r.get("value"))
                if t is not None and w is not None:
                    out.append((t, w))
            if len(rows) < SEITE:
                return out
            time.sleep(self.e.pause_s)
        raise PmFehler("mehr als 50 Seiten – fenster_min verkleinern")


def feld(obj: Any, *namen: str) -> Any:
    """Feld ohne Rücksicht auf Groß-/Kleinschreibung (die API liefert camelCase)."""
    if not isinstance(obj, dict):
        return None
    klein = {str(k).lower(): v for k, v in obj.items()}
    for n in namen:
        if n.lower() in klein:
            return klein[n.lower()]
    return None


def extrudernummer(text: str) -> int | None:
    """'13RAM…' -> 13, 'EX13' -> 13, 'RAM 7' -> 7."""
    import re
    m = re.match(r"^\s*(\d{1,2})\s*RAM", text, re.I) or re.search(r"(\d{1,2})\D*$", text)
    return int(m.group(1)) if m else None


def juengster_batch(batches: list[dict[str, Any]], einheit: str, einheit_id: Any) -> dict[str, Any] | None:
    """Wie scan_all_extruders.py: nur Batches, die eindeutig zu dieser Einheit gehören; dann der jüngste."""
    import re
    passend, ohne = [], []
    for b in batches:
        b_name, b_id = feld(b, "productionUnitName"), feld(b, "productionUnitId")
        if b_name is not None:
            if str(b_name).lower() == einheit.lower():
                passend.append(b)
        elif b_id is not None:
            if str(b_id) == str(einheit_id):
                passend.append(b)
        else:
            ohne.append(b)
    if not passend and ohne and len(ohne) == len(batches):
        nr = extrudernummer(einheit)
        if nr is not None:       # Antwort ohne Zuordnung: Batch-Name "RAM13…"/"RAM013…" muss passen
            passend = [b for b in ohne if re.match(rf"^RAM0?{nr}(?!\d)", str(feld(b, "name") or ""), re.I)]
    if not passend:
        return None
    passend.sort(key=lambda b: str(feld(b, "startTime", "startDate", "start") or ""), reverse=True)
    return passend[0]


def _ok(r: Any) -> bool:
    return 200 <= int(r.status_code) < 300


def _liste(x: Any) -> list[dict[str, Any]]:
    if isinstance(x, list):
        return x
    if isinstance(x, dict):
        for k in ("items", "value", "data", "results"):
            if isinstance(x.get(k), list):
                return x[k]
    return []


def _zeit(s: Any) -> float | None:
    if not s:
        return None
    try:
        t = dt.datetime.fromisoformat(str(s).replace("Z", "+00:00"))
    except ValueError:
        return None
    if t.tzinfo is None:
        t = t.replace(tzinfo=dt.timezone.utc)
    return t.timestamp()


def _zahl(v: Any) -> float | None:
    if v is None or isinstance(v, bool):
        return float(v) if isinstance(v, bool) else None
    try:
        return float(str(v).replace(",", "."))
    except ValueError:
        return None


# ------------------------------------------------------------------------------------------------ Speicher
class Speicher:
    """Lokale SQLite-Datei: verdichtete Werte und Stand je Maschine/Kanal."""

    def __init__(self, pfad: Path):
        self.pfad = Path(pfad)
        self.pfad.parent.mkdir(parents=True, exist_ok=True)
        with self._c() as c:
            c.executescript("""
                PRAGMA journal_mode=WAL;
                CREATE TABLE IF NOT EXISTS wert (
                    maschine TEXT NOT NULL, kanal TEXT NOT NULL, zeit INTEGER NOT NULL, wert REAL,
                    PRIMARY KEY (maschine, kanal, zeit)) WITHOUT ROWID;
                CREATE TABLE IF NOT EXISTS roh (
                    maschine TEXT NOT NULL, kanal TEXT NOT NULL, zeit REAL NOT NULL, wert REAL,
                    PRIMARY KEY (maschine, kanal, zeit)) WITHOUT ROWID;
                CREATE TABLE IF NOT EXISTS stand (
                    maschine TEXT NOT NULL, kanal TEXT NOT NULL, batch TEXT, letzte_zeit REAL,
                    abgerufen REAL, fehler TEXT, PRIMARY KEY (maschine, kanal));
            """)

    def _c(self) -> sqlite3.Connection:
        return sqlite3.connect(self.pfad, timeout=15)

    def schreiben(self, maschine: str, kanal: str, raster_s: int, werte: list[tuple[float, float]]) -> int:
        """Rohwerte aufs Raster verdichten und speichern; angeschnittene Rasterfelder werden ersetzt."""
        if not werte:
            return 0
        felder: dict[int, list[float]] = {}
        for t, w in sorted(werte):
            felder.setdefault(int(t // raster_s * raster_s), []).append(w)
        if kanal in MAX_KANAELE:
            zeilen = [(maschine, kanal, z, max(ws)) for z, ws in felder.items()]
        elif kanal in LETZTER_KANAELE:
            zeilen = [(maschine, kanal, z, ws[-1]) for z, ws in felder.items()]
        else:
            zeilen = [(maschine, kanal, z, sum(ws) / len(ws)) for z, ws in felder.items()]
        with self._c() as c:
            c.executemany("INSERT OR REPLACE INTO wert VALUES (?, ?, ?, ?)", zeilen)
            c.executemany("INSERT OR REPLACE INTO roh VALUES (?, ?, ?, ?)",
                          [(maschine, kanal, t, w) for t, w in werte])
        return len(zeilen)

    def stand(self, maschine: str, kanal: str) -> dict[str, Any] | None:
        with self._c() as c:
            c.row_factory = sqlite3.Row
            r = c.execute("SELECT * FROM stand WHERE maschine = ? AND kanal = ?", (maschine, kanal)).fetchone()
            return dict(r) if r else None

    def setze_stand(self, maschine: str, kanal: str, *, batch: str, letzte_zeit: float | None, fehler: str = "") -> None:
        with self._c() as c:
            c.execute("INSERT INTO stand VALUES (?, ?, ?, ?, ?, ?) ON CONFLICT(maschine, kanal) DO UPDATE SET "
                      "batch = excluded.batch, letzte_zeit = COALESCE(excluded.letzte_zeit, stand.letzte_zeit), "
                      "abgerufen = excluded.abgerufen, fehler = excluded.fehler",
                      (maschine, kanal, batch, letzte_zeit, time.time(), fehler))

    def staende(self) -> list[dict[str, Any]]:
        with self._c() as c:
            c.row_factory = sqlite3.Row
            return [dict(r) for r in c.execute("SELECT * FROM stand ORDER BY maschine, kanal")]

    def aufraeumen(self, tage: int, roh_stunden: float = 3.0) -> int:
        grenze = int(time.time() - tage * 86400)
        with self._c() as c:
            c.execute("DELETE FROM roh WHERE zeit < ?", (time.time() - roh_stunden * 3600,))
            return c.execute("DELETE FROM wert WHERE zeit < ?", (grenze,)).rowcount

    def lesen(self, maschine: str, von: float, bis: float, roh: bool = False) -> dict[str, list[tuple[float, float]]]:
        out: dict[str, list[tuple[float, float]]] = {}
        tabelle = "roh" if roh else "wert"
        with self._c() as c:
            for kanal, zeit, wert in c.execute(f"SELECT kanal, zeit, wert FROM {tabelle} WHERE maschine = ? "
                                               "AND zeit >= ? AND zeit <= ? ORDER BY zeit", (maschine, von, bis)):
                out.setdefault(kanal, []).append((zeit, wert))
        return out


# ------------------------------------------------------------------------------------------------ Sammler
class Sammler:
    """Holt je Maschine und Kanal alles seit dem letzten Wert und legt es im Speicher ab."""

    def __init__(self, e: PmEinstellungen, klient: PmKlient | None = None, speicher: Speicher | None = None,
                 maschinen: Callable[[], list[str]] | None = None):
        self.e = e
        self.klient = klient or PmKlient(e)
        self.speicher = speicher or Speicher(e.speicher)
        self._maschinen = maschinen or e.konfigurierte_maschinen
        self.hinweise: dict[str, str] = {}                  # Maschinennummer -> Anlagen-Kürzel (EX13), für die Zuordnung
        self._punkte: dict[str, dict[str, Any]] = {}       # batch -> {adresse: id}
        self._einheiten: tuple[float, list[dict[str, Any]]] = (0.0, [])
        self._batch: dict[str, tuple[float, str]] = {}     # Einheit -> (geprüft um, Batch-ID)
        self._lock = threading.Lock()                      # Sammler und Live-Dienst teilen die Zwischenspeicher
        self._stopp = threading.Event()
        self.letzter_lauf: dict[str, Any] = {}

    def einheiten(self) -> list[dict[str, Any]]:
        """RAM-Produktionseinheiten aus PM-QUALITY (1 h zwischengespeichert)."""
        import re
        if time.time() - self._einheiten[0] > 3600 or not self._einheiten[1]:
            alle = self.klient.einheiten()
            ram = sorted([u for u in alle if re.match(self.e.einheit_muster, str(feld(u, "name") or ""), re.I)],
                         key=lambda u: str(feld(u, "name")))
            self._einheiten = (time.time(), ram)
        return self._einheiten[1]

    def einheit_fuer(self, maschine: str) -> str:
        """PM-Name des Extruders: aus [prozessdaten.maschinen], sonst über die Extrudernummer im Anlagen-Kürzel."""
        if maschine in self.e.maschinen:
            return self.e.maschinen[maschine]
        nr = extrudernummer(self.hinweise.get(maschine, ""))
        if nr is not None:
            for u in self.einheiten():
                if extrudernummer(str(feld(u, "name"))) == nr:
                    return str(feld(u, "name"))
        raise PmFehler("Extruder in PM-QUALITY nicht gefunden – in [prozessdaten.maschinen] zuordnen")

    def batch_fuer(self, maschine: str, neu_suchen: bool = False) -> str:
        """Fest eingetragen > jüngster Batch der Einheit (alle batch_pruefen_s neu gesucht) > batch_datei."""
        if maschine in self.e.batches:
            return self.e.batches[maschine]
        einheit = self.einheit_fuer(maschine) if (maschine in self.e.maschinen or self.hinweise.get(maschine)) \
            else maschine
        if einheit in self.e.batches:
            return self.e.batches[einheit]
        zeit, batch = self._batch.get(einheit, (0.0, ""))
        if neu_suchen or not batch or time.time() - zeit > self.e.batch_pruefen_s:
            try:
                uid = next((feld(u, "id") for u in self.einheiten() if str(feld(u, "name")) == einheit), None)
                b = juengster_batch(self.klient.batches(einheit), einheit, uid)
            except PmFehler:
                if not (batch or self._aus_datei(einheit, maschine)):
                    raise
                b = None                       # Suche gestört: bisherige Charge bzw. batch_datei weiter nutzen
            neu = str(feld(b, "id", "batchId") or "") if b else ""
            if neu and neu != batch and batch:
                log.info("PM-QUALITY %s: neue Charge %s (vorher %s)", einheit, neu, batch)
            batch = neu or batch
            self._batch[einheit] = (time.time(), batch)
        return batch or self._aus_datei(einheit, maschine)

    def _aus_datei(self, einheit: str, maschine: str) -> str:
        """Rückfall: extruder_uebersicht.csv aus scan_all_extruders.py."""
        if self.e.batch_datei and self.e.batch_datei.exists():
            with self.e.batch_datei.open(encoding="utf-8-sig", newline="") as f:
                for r in csv.DictReader(f, delimiter=";"):
                    if str(r.get("extruder", "")).strip() in (einheit, maschine):
                        return str(r.get("batch_id", "")).strip()
        return ""

    def _punkte_fuer(self, batch: str) -> dict[str, Any]:
        if batch not in self._punkte:
            m: dict[str, Any] = {}
            for p in self.klient.datenpunkte(batch):
                adr = str(p.get("address", "")).split("/")[-1].strip().upper()
                if adr:
                    m.setdefault(adr, []).append(p.get("id"))
            self._punkte[batch] = m
        return self._punkte[batch]

    def einmal(self, jetzt: dt.datetime | None = None) -> dict[str, Any]:
        """Ein Durchlauf über alle Maschinen. Gibt je Maschine die Zahl neuer Rasterwerte oder den Fehler zurück."""
        ende = jetzt or dt.datetime.now(dt.timezone.utc)
        ergebnis: dict[str, Any] = {}
        for maschine in self._maschinen():
            if self._stopp.is_set():
                break
            try:
                ergebnis[maschine] = self._maschine(maschine, ende)
            except Exception as ex:                       # eine Maschine darf die anderen nicht aufhalten
                log.warning("PM-QUALITY %s: %s", maschine, ex)
                ergebnis[maschine] = f"Fehler: {ex}"
        self.speicher.aufraeumen(self.e.aufbewahren_tage, self.e.live_stunden)
        self.letzter_lauf = {"zeit": ende, "ergebnis": ergebnis}
        return ergebnis

    def _maschine(self, maschine: str, ende: dt.datetime, parallel: bool = False) -> int:
        with self._lock:
            batch = self.batch_fuer(maschine)
            if not batch:
                raise PmFehler("keine Charge (Batch) gefunden")
            try:
                punkte = self._punkte_fuer(batch)
            except PmFehler:
                batch = self.batch_fuer(maschine, neu_suchen=True)     # Batch inzwischen beendet?
                punkte = self._punkte_fuer(batch)
        auftraege = []
        for adresse, kanal in self.e.signale.items():
            ids = punkte.get(adresse.upper(), [])
            if len(ids) != 1:
                self.speicher.setze_stand(maschine, kanal, batch=batch, letzte_zeit=None,
                                          fehler="Signal fehlt" if not ids else "Signal mehrdeutig")
                continue
            auftraege.append((kanal, ids[0]))

        def ein_kanal(kanal: str, punkt: Any) -> int:
            st = self.speicher.stand(maschine, kanal) or {}
            if st.get("letzte_zeit"):
                # ab Beginn des letzten Rasterfelds: das wird dann vollständig neu berechnet
                start = dt.datetime.fromtimestamp(st["letzte_zeit"] // self.e.raster_s * self.e.raster_s,
                                                  dt.timezone.utc)
            else:
                start = ende - dt.timedelta(hours=self.e.nachladen_h)
            start = max(start, ende - dt.timedelta(hours=self.e.max_luecke_h))
            try:
                werte = self._holen(batch, punkt, start, ende)
            except Exception as ex:
                self.speicher.setze_stand(maschine, kanal, batch=batch, letzte_zeit=None, fehler=str(ex)[:120])
                raise
            n = self.speicher.schreiben(maschine, kanal, self.e.raster_s, werte)
            letzte = max((t for t, _ in werte), default=None)
            self.speicher.setze_stand(maschine, kanal, batch=batch, letzte_zeit=letzte)
            return n

        if parallel:          # Live: alle Signale gleichzeitig, damit ein Takt unter einer Sekunde bleibt
            from concurrent.futures import ThreadPoolExecutor
            with ThreadPoolExecutor(max_workers=max(1, len(auftraege))) as ex:
                return sum(ex.map(lambda a: ein_kanal(*a), auftraege))
        neu = 0
        for kanal, punkt in auftraege:
            neu += ein_kanal(kanal, punkt)
            time.sleep(self.e.pause_s)
        return neu

    def live(self, maschine: str) -> int:
        """Ein Live-Abruf für einen Extruder (alle Signale parallel)."""
        return self._maschine(maschine, dt.datetime.now(dt.timezone.utc), parallel=True)

    def _holen(self, batch: str, punkt: Any, von: dt.datetime, bis: dt.datetime) -> list[tuple[float, float]]:
        out: list[tuple[float, float]] = []
        fenster = dt.timedelta(minutes=self.e.fenster_min)
        t = von
        while t < bis:
            t2 = min(t + fenster, bis)
            out += self.klient.daten(batch, punkt, t, t2)
            t = t2
        return out

    # -- Hintergrundbetrieb
    def starten(self) -> threading.Thread:
        th = threading.Thread(target=self.schleife, name="pmquality-sammler", daemon=True)
        th.start()
        return th

    def schleife(self) -> None:
        log.info("PM-QUALITY-Sammler läuft: alle %s s, Speicher %s", self.e.intervall_s, self.e.speicher)
        while not self._stopp.is_set():
            t0 = time.time()
            try:
                self.einmal()
            except Exception:
                log.exception("PM-QUALITY-Sammler")
            self._stopp.wait(max(1.0, self.e.intervall_s - (time.time() - t0)))

    def stoppen(self) -> None:
        self._stopp.set()


# ------------------------------------------------------------------------------------------------ Live
class LiveDienst:
    """Fragt die gerade angezeigten Extruder im Sekundentakt ab – je Extruder ein Thread, der sich beendet,
    sobald niemand mehr hinschaut (live_nachlauf_s ohne Anfrage aus dem Browser)."""

    def __init__(self, sammler: Sammler):
        self.s = sammler
        self._zuletzt: dict[str, float] = {}
        self._threads: dict[str, threading.Thread] = {}
        self._fehler: dict[str, str] = {}
        self._lock = threading.Lock()

    def interesse(self, maschine: str) -> None:
        with self._lock:
            self._zuletzt[maschine] = time.time()
            th = self._threads.get(maschine)
            if th is None or not th.is_alive():
                th = threading.Thread(target=self._schleife, args=(maschine,), name=f"pm-live-{maschine}", daemon=True)
                self._threads[maschine] = th
                th.start()

    def aktiv(self) -> list[str]:
        return [m for m, th in self._threads.items() if th.is_alive()]

    def fehler(self, maschine: str) -> str:
        return self._fehler.get(maschine, "")

    def _schleife(self, maschine: str) -> None:
        log.info("PM-QUALITY live: %s", maschine)
        while time.time() - self._zuletzt.get(maschine, 0) < self.s.e.live_nachlauf_s:
            t0 = time.time()
            try:
                self.s.live(maschine)
                self._fehler[maschine] = ""
            except Exception as ex:
                self._fehler[maschine] = str(ex)[:160]
                log.warning("PM-QUALITY live %s: %s", maschine, ex)
                time.sleep(5)                       # bei Störung nicht im Sekundentakt weiterhämmern
            time.sleep(max(0.05, self.s.e.live_takt_s - (time.time() - t0)))
        log.info("PM-QUALITY live beendet: %s", maschine)


# ------------------------------------------------------------------------------------------------ Quelle
class PmQualityQuelle:
    """Prozessdatenquelle für Hallenplan und Diagramme – liest nur den lokalen Speicher."""
    name = "PM-QUALITY"

    def __init__(self, e: PmEinstellungen, speicher: Speicher | None = None, live: LiveDienst | None = None):
        self.e = e
        self.speicher = speicher or Speicher(e.speicher)
        self.live = live

    def interesse(self, maschinennr: str) -> None:
        """Browser zeigt diesen Extruder: Live-Abfrage im Sekundentakt starten bzw. verlängern."""
        if self.live is not None:
            self.live.interesse(str(maschinennr))

    def verlauf(self, maschinennr: str, von: dt.datetime, bis: dt.datetime, schritt_s: int = 60) -> Verlauf:
        """Gemeinsame Zeitachse im Raster schritt_s (lokale Zeit wie im Rest von RAMEX).
        Feiner als raster_s und innerhalb von live_stunden: aus den Rohwerten."""
        a, b = von.timestamp(), bis.timestamp()
        aus_roh = int(schritt_s) < self.e.raster_s and a >= time.time() - self.e.live_stunden * 3600
        schritt = max(1, int(schritt_s)) if aus_roh else max(self.e.raster_s, int(schritt_s))
        roh = self.speicher.lesen(str(maschinennr), a, b, roh=aus_roh)
        v = Verlauf()
        if not roh:
            return v
        for k in roh:
            v.werte.setdefault(k, [])
        felder: dict[int, dict[str, list[float]]] = {}
        for kanal, punkte in roh.items():
            for z, w in punkte:
                felder.setdefault(int(z // schritt * schritt), {}).setdefault(kanal, []).append(w)
        for z in sorted(felder):
            v.zeiten.append(dt.datetime.fromtimestamp(z))
            f = felder[z]
            for k in v.werte:
                ws = f.get(k)
                if not ws:
                    v.werte[k].append(None)
                elif k in MAX_KANAELE:
                    v.werte[k].append(max(ws))
                elif k in LETZTER_KANAELE:
                    v.werte[k].append(ws[-1])
                else:
                    v.werte[k].append(sum(ws) / len(ws))
        for k in KANAELE:                      # Hauptkanäle immer vorhanden (auch wenn ein Signal fehlt)
            if not v.werte.get(k):
                v.werte[k] = [None] * len(v.zeiten)
        return v

    def stand(self, maschinennr: str) -> dict[str, Any]:
        """Wie frisch sind die Daten? letzter Wert (lokale Zeit), Batch, Fehler je Kanal."""
        st = [s for s in self.speicher.staende() if s["maschine"] == str(maschinennr)]
        letzte = max((s["letzte_zeit"] for s in st if s["letzte_zeit"]), default=None)
        fehler = sorted({f"{s['kanal']}: {s['fehler']}" for s in st if s["fehler"]})
        if self.live is not None and self.live.fehler(str(maschinennr)):
            fehler.insert(0, "live: " + self.live.fehler(str(maschinennr)))
        return {"letzter_wert": dt.datetime.fromtimestamp(letzte) if letzte else None,
                "alter_s": round(time.time() - letzte, 1) if letzte else None,
                "batch": next((s["batch"] for s in st if s["batch"]), ""), "fehler": fehler,
                "live": self.live is not None and str(maschinennr) in self.live.aktiv()}
