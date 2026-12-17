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

Takt: Der Sammler fragt alle Extruder ab (intervall_s, Standard 10 s), mehrere Anfragen gleichzeitig (parallel),
und holt dabei nur die letzten Minuten (aktuell_min). Was davor fehlt – erster Start, Neustart, Ausfall –,
merkt er sich als Lücke; ein eigener Nachlader holt Lücken im Hintergrund nach, neueste zuerst, eine Anfrage
nach der anderen. So hängt die aktuelle Anzeige nie am Nachholen. Schaut jemand einen Extruder an, fragt der
Live-Dienst genau diesen zusätzlich jede Sekunde ab (live_takt_s) – nur solange die Seite offen ist.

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
    intervall_s: int = 10
    parallel: int = 4                        # gleichzeitige Anfragen an PM-QUALITY (Sammler)
    timeout_s: float = 90.0                  # so lange auf eine Antwort warten (PM-QUALITY ist teils sehr langsam)
    fehler_pause_s: int = 600                # Signal mit Serverfehler so lange auslassen (bremst sonst jede Runde)
    zeitstempel: str = "utc"                 # Zeitstempel ohne Zeitzone von PM-QUALITY: "utc" oder "lokal"
    ruhe_min: float = 5.0                    # so lange kein neuer Wert -> Extruder gilt als aus
    ruhe_pruefen_s: int = 120                # Signale ohne aktuelle Werte nur so oft prüfen (im Hintergrund)
    pruef_parallel: int = 2                  # gleichzeitige Prüfanfragen auf ruhige Signale (dauern bis ~30 s)
    aktuell_min: float = 1.0                 # je Runde höchstens so weit zurück; Älteres holt der Nachlader
                                             # (PM-QUALITY braucht ~60 ms je Wert: 1 min bei 1 Hz ≈ 4 s)
    verzug_s: float = 20.0                   # PM-QUALITY trägt Werte teils verspätet ein: so weit zurück erneut fragen
    live_fehler_pause_s: float = 15.0        # Live: nach einem Fehler nur kurz aussetzen (Runde: fehler_pause_s)
    live_takt_s: float = 1.0                 # Abfrage des gerade angezeigten Extruders
    live_nachlauf_s: float = 20.0            # so lange nach dem letzten Seitenabruf weiter live abfragen
    live_stunden: float = 48.0               # Rohwerte (jede Sekunde) lokal so lange aufheben – Kurven bis zu
                                             # dieser Spanne zeigen jeden Hub; älter nur noch 10-s-Raster
    batch_pruefen_s: int = 300               # so oft prüfen, ob eine neue Charge (Batch) begonnen hat
    einheit_muster: str = r"^\d{2}RAM"       # Produktionseinheiten der RAM-Extruder in PM-QUALITY
    nachladen_h: float = 1.0                 # beim ersten Start so weit zurück holen
    max_luecke_h: float = 6.0                # nach längerem Ausfall höchstens so weit nachholen
    fenster_min: int = 5                     # Zeitfenster je Abfrage (größer läuft in PM-QUALITYs 30-s-Grenze)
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
            intervall_s=max(2, int(d.get("intervall_s", 10))), nachladen_h=float(d.get("nachladen_h", 1)),
            parallel=max(1, min(32, int(d.get("parallel", 4)))), timeout_s=max(5.0, float(d.get("timeout_s", 90))),
            fehler_pause_s=max(0, int(d.get("fehler_pause_s", 600))),
            zeitstempel="lokal" if str(d.get("zeitstempel", "utc")).lower() == "lokal" else "utc",
            ruhe_min=max(0.5, float(d.get("ruhe_min", 5))), ruhe_pruefen_s=max(10, int(d.get("ruhe_pruefen_s", 120))),
            pruef_parallel=max(1, min(8, int(d.get("pruef_parallel", 2)))),
            aktuell_min=max(0.25, float(d.get("aktuell_min", 1))),
            verzug_s=max(0.0, float(d.get("verzug_s", 20))),
            live_fehler_pause_s=max(1.0, float(d.get("live_fehler_pause_s", 15))),
            live_takt_s=max(0.5, float(d.get("live_takt_s", 1.0))),
            live_nachlauf_s=float(d.get("live_nachlauf_s", 20)), live_stunden=float(d.get("live_stunden", 48)),
            batch_pruefen_s=max(30, int(d.get("batch_pruefen_s", 300))),
            einheit_muster=str(d.get("einheit_muster", r"^\d{2}RAM")),
            max_luecke_h=float(d.get("max_luecke_h", 6)), fenster_min=max(1, int(d.get("fenster_min", 5))),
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
            session = httpx.Client(verify=verify, timeout=httpx.Timeout(e.timeout_s, connect=10.0),
                                   limits=httpx.Limits(max_connections=64, max_keepalive_connections=32))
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

    def daten_roh(self, batch: str, punkt: Any, von: dt.datetime, bis: dt.datetime) -> list[dict[str, Any]]:
        """Alle Zeilen der API im Zeitraum (alle Seiten), unverändert."""
        out: list[dict[str, Any]] = []
        for seite in range(1, 51):
            rows = self.get(f"/pmquality/batches/{batch}/datapoints/{punkt}/data",
                            {"From": _stempel(von), "To": _stempel(bis), "PageSize": SEITE, "PageNumber": seite})
            out += rows
            if len(rows) < SEITE:
                return out
            time.sleep(self.e.pause_s)
        raise PmFehler("mehr als 50 Seiten – fenster_min verkleinern")

    def daten(self, batch: str, punkt: Any, von: dt.datetime, bis: dt.datetime) -> list[tuple[float, float]]:
        """(Unix-Zeit UTC, Wert) im Zeitraum, alle Seiten."""
        out: list[tuple[float, float]] = []
        for r in self.daten_roh(batch, punkt, von, bis):
            t, w = _zeit(feld(r, "timestamp"), self.e.zeitstempel == "lokal"), _zahl(feld(r, "value"))
            if t is not None and w is not None:
                out.append((t, w))
        return out


def waehle_punkt(ids: list[Any]) -> list[Any]:
    """Gibt es ein Signal doppelt (z. B. "cyclic-…" und eine andere Art), den nicht zyklischen nehmen."""
    if len(ids) > 1:
        zeit = [i for i in ids if not str(i).lower().startswith("cyclic")]
        if len(zeit) == 1:
            return zeit
    return list(ids)


def _stempel(t: dt.datetime) -> str:
    """Zeit für die API wie in den bewährten Skripten: UTC, Millisekunden, 'Z'."""
    return t.astimezone(dt.timezone.utc).isoformat(timespec="milliseconds").replace("+00:00", "Z")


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


def _zeit(s: Any, lokal: bool = False) -> float | None:
    """Zeitstempel der API -> Unix-Zeit. Ohne Zeitzone: UTC, oder Ortszeit des Rechners (zeitstempel = "lokal")."""
    if not s:
        return None
    try:
        t = dt.datetime.fromisoformat(str(s).replace("Z", "+00:00"))
    except ValueError:
        return None
    if t.tzinfo is None:
        t = t.astimezone() if lokal else t.replace(tzinfo=dt.timezone.utc)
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
                CREATE TABLE IF NOT EXISTS luecke (
                    maschine TEXT NOT NULL, kanal TEXT NOT NULL, batch TEXT NOT NULL, punkt TEXT NOT NULL,
                    von REAL NOT NULL, bis REAL NOT NULL, PRIMARY KEY (maschine, kanal, von));
            """)
            spalten = {r[1] for r in c.execute("PRAGMA table_info(stand)")}
            if "geholt_bis" not in spalten:          # bis wann schon abgefragt (auch wenn keine Werte kamen)
                c.execute("ALTER TABLE stand ADD COLUMN geholt_bis REAL")
            self.luecken_aufraeumen(c)

    # -- Lücken: Zeiträume, die der Nachlader noch holen muss
    def luecke_merken(self, maschine: str, kanal: str, batch: str, punkt: Any, von: float, bis: float) -> None:
        """Lücke merken; überlappende Lücken desselben Kanals werden zu einer zusammengefasst."""
        if bis <= von:
            return
        with self._c() as c:
            alt = c.execute("SELECT von, bis FROM luecke WHERE maschine = ? AND kanal = ? AND von <= ? AND bis >= ?",
                            (maschine, kanal, bis, von)).fetchall()
            for v, b in alt:
                von, bis = min(von, v), max(bis, b)
            c.execute("DELETE FROM luecke WHERE maschine = ? AND kanal = ? AND von <= ? AND bis >= ?",
                      (maschine, kanal, bis, von))
            c.execute("INSERT OR REPLACE INTO luecke VALUES (?, ?, ?, ?, ?, ?)",
                      (maschine, kanal, batch, str(punkt), von, bis))

    def luecken_aufraeumen(self, verbindung: sqlite3.Connection | None = None) -> None:
        """Überlappende Lücken je Kanal zusammenfassen (ältere Versionen haben sie mehrfach angelegt)."""
        with (verbindung or self._c()) as c:
            zeilen = c.execute("SELECT maschine, kanal, batch, punkt, von, bis FROM luecke "
                               "ORDER BY maschine, kanal, von").fetchall()
            neu: list[list[Any]] = []
            for z in zeilen:
                if neu and neu[-1][0] == z[0] and neu[-1][1] == z[1] and z[4] <= neu[-1][5]:
                    neu[-1][5] = max(neu[-1][5], z[5])
                else:
                    neu.append(list(z))
            if len(neu) < len(zeilen):
                c.execute("DELETE FROM luecke")
                c.executemany("INSERT INTO luecke VALUES (?, ?, ?, ?, ?, ?)", neu)

    def naechste_luecke(self, aktiv_seit: float | None = None) -> dict[str, Any] | None:
        """Die jüngste offene Lücke (was zuletzt fehlte, ist am interessantesten). Mit aktiv_seit nur Lücken von
        Kanälen, die seitdem Werte geliefert haben – Abfragen auf ausgeschaltete Extruder sind bei PM-QUALITY
        langsam und meist leer."""
        with self._c() as c:
            c.row_factory = sqlite3.Row
            if aktiv_seit is None:
                r = c.execute("SELECT * FROM luecke ORDER BY bis DESC LIMIT 1").fetchone()
            else:
                r = c.execute("SELECT l.* FROM luecke l JOIN stand s ON s.maschine = l.maschine AND s.kanal = l.kanal "
                              "WHERE s.letzte_zeit >= ? ORDER BY l.bis DESC LIMIT 1", (aktiv_seit,)).fetchone()
            return dict(r) if r else None

    def letzter_wert(self, maschine: str) -> float | None:
        """Zeit des jüngsten Werts über alle Kanäle der Maschine."""
        with self._c() as c:
            return c.execute("SELECT MAX(letzte_zeit) FROM stand WHERE maschine = ?", (maschine,)).fetchone()[0]

    def luecke_kuerzen(self, maschine: str, kanal: str, von: float, neues_bis: float) -> None:
        with self._c() as c:
            if neues_bis <= von:
                c.execute("DELETE FROM luecke WHERE maschine = ? AND kanal = ? AND von = ?", (maschine, kanal, von))
            else:
                c.execute("UPDATE luecke SET bis = ? WHERE maschine = ? AND kanal = ? AND von = ?",
                          (neues_bis, maschine, kanal, von))

    def luecken_begrenzen(self, ab: float) -> None:
        """Lücken vor 'ab' (Unix-Zeit) aufgeben – so weit zurück lohnt das Nachholen nicht."""
        with self._c() as c:
            c.execute("DELETE FROM luecke WHERE bis <= ?", (ab,))
            c.execute("UPDATE luecke SET von = ? WHERE von < ?", (ab, ab))

    def offen_s(self) -> float:
        """Summe der noch nachzuholenden Zeit über alle Kanäle (Sekunden)."""
        with self._c() as c:
            return float(c.execute("SELECT COALESCE(SUM(bis - von), 0) FROM luecke").fetchone()[0])

    def _c(self) -> sqlite3.Connection:
        return sqlite3.connect(self.pfad, timeout=15)

    def schreiben(self, maschine: str, kanal: str, raster_s: int, werte: list[tuple[float, float]]) -> int:
        """Rohwerte aufs Raster verdichten und speichern; angeschnittene Rasterfelder werden ersetzt."""
        if not werte:
            return 0
        felder = sorted({int(t // raster_s * raster_s) for t, _ in werte})
        with self._c() as c:
            c.executemany("INSERT OR REPLACE INTO roh VALUES (?, ?, ?, ?)",
                          [(maschine, kanal, t, w) for t, w in werte])
            # Rasterfeld aus allen Rohwerten des Felds (auch früher geholten) – Abfragen holen nur Neues
            zeilen = []
            for z in felder:
                ws = [w for (w,) in c.execute("SELECT wert FROM roh WHERE maschine = ? AND kanal = ? AND zeit >= ? "
                                              "AND zeit < ? ORDER BY zeit", (maschine, kanal, z, z + raster_s))
                      if w is not None]
                if not ws:
                    continue
                w = max(ws) if kanal in MAX_KANAELE else ws[-1] if kanal in LETZTER_KANAELE else sum(ws) / len(ws)
                zeilen.append((maschine, kanal, z, w))
            c.executemany("INSERT OR REPLACE INTO wert VALUES (?, ?, ?, ?)", zeilen)
        return len(zeilen)

    def stand(self, maschine: str, kanal: str) -> dict[str, Any] | None:
        with self._c() as c:
            c.row_factory = sqlite3.Row
            r = c.execute("SELECT * FROM stand WHERE maschine = ? AND kanal = ?", (maschine, kanal)).fetchone()
            return dict(r) if r else None

    def setze_stand(self, maschine: str, kanal: str, *, batch: str, letzte_zeit: float | None, fehler: str = "",
                    geholt_bis: float | None = None) -> None:
        with self._c() as c:
            c.execute("INSERT INTO stand (maschine, kanal, batch, letzte_zeit, abgerufen, fehler, geholt_bis) "
                      "VALUES (?, ?, ?, ?, ?, ?, ?) ON CONFLICT(maschine, kanal) DO UPDATE SET batch = excluded.batch, "
                      "letzte_zeit = NULLIF(MAX(COALESCE(excluded.letzte_zeit, 0), COALESCE(stand.letzte_zeit, 0)), 0), "
                      "geholt_bis = NULLIF(MAX(COALESCE(excluded.geholt_bis, 0), COALESCE(stand.geholt_bis, 0)), 0), "
                      "abgerufen = excluded.abgerufen, fehler = excluded.fehler",
                      (maschine, kanal, batch, letzte_zeit, time.time(), fehler, geholt_bis))

    def staende(self) -> list[dict[str, Any]]:
        with self._c() as c:
            c.row_factory = sqlite3.Row
            return [dict(r) for r in c.execute("SELECT * FROM stand ORDER BY maschine, kanal")]

    def aufraeumen(self, tage: int, roh_stunden: float = 3.0) -> int:
        grenze = int(time.time() - tage * 86400)
        with self._c() as c:
            c.execute("DELETE FROM roh WHERE zeit < ?", (time.time() - roh_stunden * 3600,))
            c.execute("DELETE FROM luecke WHERE bis < ?", (grenze,))
            return c.execute("DELETE FROM wert WHERE zeit < ?", (grenze,)).rowcount

    def lesen(self, maschine: str, von: float, bis: float, roh: bool = False) -> dict[str, list[tuple[float, float]]]:
        out: dict[str, list[tuple[float, float]]] = {}
        tabelle = "roh" if roh else "wert"
        with self._c() as c:
            # je Kanal über den Primärschlüssel (maschine, kanal, zeit) – bei Rohwerten (jede Sekunde, 2 Tage)
            # sonst ein Durchlauf über alle Werte der Maschine
            kanaele = [k for (k,) in c.execute("SELECT DISTINCT kanal FROM stand WHERE maschine = ?", (maschine,))]
            if not kanaele:
                kanaele = [k for (k,) in c.execute(f"SELECT DISTINCT kanal FROM {tabelle} WHERE maschine = ?",
                                                   (maschine,))]
            for kanal in kanaele:
                werte = c.execute(f"SELECT zeit, wert FROM {tabelle} WHERE maschine = ? AND kanal = ? AND zeit >= ? "
                                  "AND zeit <= ? ORDER BY zeit", (maschine, kanal, von, bis)).fetchall()
                if werte:
                    out[kanal] = werte
        return out


# ------------------------------------------------------------------------------------------------ Sammler
def _nr(text: str) -> tuple[int, str]:
    """EX2 vor EX10."""
    import re
    z = re.search(r"\d+", text)
    return (int(z.group()) if z else 999, text)


# Reihenfolge beim Prüfen ruhiger Signale: Temperaturen zuerst – sie kommen auch, wenn der Extruder nur warm ist
RANG = {"t1": 0, "t2": 1, "t3": 1, "t4": 1, "zyklus": 2, "druck": 3, "hub": 4, "status": 5}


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
        self._lock = threading.Lock()                      # schützt _sperren und die Einheiten-Liste
        self._sperren: dict[str, threading.Lock] = {}      # je Maschine: Charge/Datenpunkte nur einmal suchen
        self._pause: dict[tuple[str, str], float] = {}     # (Maschine, Kanal) -> nach Serverfehler auslassen bis
        self._ruhig_geprueft: dict[tuple[str, str], float] = {}   # ruhiges Signal -> zuletzt geprüft
        self._laeuft: set[tuple[str, str]] = set()         # gerade laufende Abfragen (Runde, Live, Prüfung)
        self._wartend: set[tuple[str, str, str]] = set()   # (Pool, Maschine, Kanal) in der Warteschlange
        self._live_pause: dict[tuple[str, str], float] = {}
        self._nachlese: dict[tuple[str, str], float] = {}  # Live: zuletzt verzug_s zurück nachgefragt
        self.live_maschinen: Callable[[], list[str]] = lambda: []   # gerade live abgefragt (setzt der LiveDienst)
        self._flug_lock = threading.Lock()
        self._pools: dict[str, Any] = {}
        self.aus: set[str] = set()                         # Extruder, bei denen kein Signal aktuelle Werte hat
        self._stopp = threading.Event()
        self.letzter_lauf: dict[str, Any] = {}

    def einheiten(self) -> list[dict[str, Any]]:
        """RAM-Produktionseinheiten aus PM-QUALITY (1 h zwischengespeichert)."""
        import re
        with self._lock:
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

    def einmal(self, jetzt: dt.datetime | None = None, nachholen: bool = False,
               warten: bool = True) -> dict[str, Any]:
        """Eine Runde über alle Maschinen. Signale mit aktuellen Werten: die letzten aktuell_min Minuten, parallel.
        Ruhige Signale (kein Wert seit ruhe_min) prüft ein eigener kleiner Pool höchstens alle ruhe_pruefen_s –
        Abfragen ohne Daten dauern bei PM-QUALITY bis ~30 s und dürfen die laufenden Extruder nicht aufhalten.
        warten=False (Dauerbetrieb): auf diese Prüfungen nicht warten. Gibt je Maschine die Zahl neuer Rasterwerte
        oder den Fehler zurück. nachholen=True holt danach auch alle Lücken (Befehlszeile/Test)."""
        ende = jetzt or dt.datetime.now(dt.timezone.utc)
        self._bezug = ende.timestamp()           # "jetzt" für nachholen (Tests rechnen mit fester Zeit)
        t0 = time.time()
        ergebnis: dict[str, Any] = {}
        maschinen = list(self._maschinen())
        live = set(self.live_maschinen())
        for m in maschinen:
            if m in live:
                ergebnis[m] = "live"          # fragt der LiveDienst schon jede Sekunde ab
        vorbereitet = {m: self._pool("runde").submit(self._vorbereiten, m) for m in maschinen if m not in live}
        jobs: dict[str, list[Any]] = {}
        pruefen: list[tuple[tuple[int, float], str, str, str, Any, list[tuple[str, Any]]]] = []
        for m, f in vorbereitet.items():
            try:
                batch, auftraege = f.result()
            except Exception as ex:                   # eine Maschine darf die anderen nicht aufhalten
                log.warning("PM-QUALITY %s: %s", m, ex)
                ergebnis[m] = f"Fehler: {ex}"
                continue
            jobs[m] = []
            ruhig: list[tuple[str, Any]] = []
            for k, p in auftraege:
                if not self._ruhig(self._letzte(m, k), ende.timestamp()):
                    f2 = self._abfrage("runde", m, batch, k, p, ende)
                    if f2 is not None:
                        jobs[m].append(f2)
                else:
                    ruhig.append((k, p))
            ruhig.sort(key=lambda a: RANG.get(a[0], 9))
            faellig = [a for a in ruhig if time.time() - self._ruhig_geprueft.get((m, a[0]), 0) >= self.e.ruhe_pruefen_s]
            if jobs[m] or len(ruhig) < len(auftraege):
                # Extruder liefert: jedes ruhige Signal einzeln prüfen (z. B. Druck bei "warm, ohne Druck")
                pruefen += [((RANG.get(k, 9), -(self._letzte(m, k) or 0)), m, batch, k, p, []) for k, p in faellig]
            elif ruhig and ruhig[0] in faellig:
                # Extruder liefert nichts: nur ein Signal (Temperatur) prüfen; kommen Werte, die übrigen hinterher
                k, p = ruhig[0]
                for k2, _ in ruhig[1:]:
                    self._ruhig_geprueft[(m, k2)] = time.time()
                pruefen.append(((RANG.get(k, 9), -(self._letzte(m, k) or 0)), m, batch, k, p, ruhig[1:]))
        # erst die Temperaturen (kommen auch, wenn der Extruder nur warm ist), zuletzt gelaufene zuerst
        geprueft: dict[str, list[Any]] = {}
        for _, m, batch, k, p, rest in sorted(pruefen, key=lambda x: x[0]):
            self._ruhig_geprueft[(m, k)] = time.time()
            f2 = self._abfrage("pruef", m, batch, k, p, ende, danach=rest)
            if f2 is not None:
                geprueft.setdefault(m, []).append(f2)
        for m in jobs:
            fs = jobs[m] + (geprueft.get(m, []) if warten else [])
            n, fehler = 0, None
            for f in fs:
                try:
                    n += f.result()
                except Exception as ex:
                    fehler = ex
            if fehler is not None:
                log.warning("PM-QUALITY %s: %s", m, fehler)
            ergebnis[m] = f"Fehler: {fehler}" if fehler is not None and not n else n
        self.aus = {m for m in jobs if all(self._ruhig(self._letzte(m, k), ende.timestamp())
                                           for k in self.e.signale.values())}
        if nachholen:
            for m, n in self.nachholen().items():
                if isinstance(ergebnis.get(m), int):
                    ergebnis[m] += n
        self.speicher.aufraeumen(self.e.aufbewahren_tage, self.e.live_stunden)
        self.speicher.luecken_begrenzen((ende - dt.timedelta(hours=self.e.max_luecke_h)).timestamp())
        dauer = time.time() - t0
        self.letzter_lauf = {"zeit": ende, "ergebnis": ergebnis, "dauer_s": round(dauer, 1)}
        log.info("PM-QUALITY: Runde %d Extruder in %.1f s, nachzuholen %.1f h", len(maschinen), dauer,
                 self.speicher.offen_s() / 3600)
        return ergebnis

    def _sperre(self, maschine: str) -> threading.Lock:
        with self._lock:
            return self._sperren.setdefault(maschine, threading.Lock())

    def _vorbereiten(self, maschine: str) -> tuple[str, list[tuple[str, Any]]]:
        """Charge und Datenpunkt-IDs der Maschine (zwischengespeichert)."""
        with self._sperre(maschine):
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
            ids = waehle_punkt(punkte.get(adresse.upper(), []))
            if len(ids) != 1:
                self.speicher.setze_stand(maschine, kanal, batch=batch, letzte_zeit=None,
                                          fehler="Signal fehlt" if not ids else "Signal mehrdeutig")
                continue
            auftraege.append((kanal, ids[0]))
        return batch, auftraege

    def _kanal(self, maschine: str, batch: str, kanal: str, punkt: Any, ende: dt.datetime, live: bool = False) -> int:
        """Neue Werte eines Kanals – höchstens die letzten aktuell_min Minuten, Älteres wird als Lücke gemerkt."""
        pausen = self._live_pause if live else self._pause
        if pausen.get((maschine, kanal), 0) > time.time():
            return 0                                       # Serverfehler vor kurzem: nicht jede Runde wieder warten
        st = self.speicher.stand(maschine, kanal) or {}
        r = self.e.raster_s
        letzte, geholt = st.get("letzte_zeit") or 0, st.get("geholt_bis") or 0
        if geholt:
            # PM-QUALITY trägt Werte teils verspätet ein: die Runde und alle 15 s auch Live fragen verzug_s vor dem
            # letzten Abruf noch einmal nach („Nachlese“); dazwischen holt Live nur, was nach dem letzten Wert kam
            # (wenig Werte = schnelle Antwort). Zeiträume ohne Werte nicht immer wieder abfragen.
            verzug = min(self.e.verzug_s, self.e.aktuell_min * 60 / 2)
            if live and time.time() - self._nachlese.get((maschine, kanal), 0) < 15:
                start = max(letzte, geholt - min(3.0, verzug))
            else:
                if live:
                    self._nachlese[(maschine, kanal)] = time.time()
                start = geholt - verzug
        elif letzte:
            start = letzte
        else:
            start = (ende - dt.timedelta(hours=self.e.nachladen_h)).timestamp()
        start = max(start, (ende - dt.timedelta(hours=self.e.max_luecke_h)).timestamp())
        grenze = (ende.timestamp() - self.e.aktuell_min * 60) // r * r
        if start < grenze:
            self.speicher.luecke_merken(maschine, kanal, batch, punkt, start, grenze)
            self.speicher.setze_stand(maschine, kanal, batch=batch, letzte_zeit=None, geholt_bis=grenze,
                                      fehler=st.get("fehler") or "")
            start = grenze
        try:
            werte = self._holen(batch, punkt, dt.datetime.fromtimestamp(start, dt.timezone.utc), ende)
        except Exception as ex:
            pausen[(maschine, kanal)] = time.time() + (self.e.live_fehler_pause_s if live else self.e.fehler_pause_s)
            self.speicher.setze_stand(maschine, kanal, batch=batch, letzte_zeit=None, fehler=str(ex)[:120])
            raise
        pausen.pop((maschine, kanal), None)
        if live:
            self._pause.pop((maschine, kanal), None)     # Live klappt wieder: auch die Runde nicht mehr aussetzen
        n = self.speicher.schreiben(maschine, kanal, r, werte)
        self.speicher.setze_stand(maschine, kanal, batch=batch, letzte_zeit=max((t for t, _ in werte), default=None),
                                  geholt_bis=ende.timestamp())
        return n

    def _pool(self, art: str) -> Any:
        """Dauerhafte Thread-Pools: "runde" (aktive Signale, parallel) und "pruef" (ruhige Signale, pruef_parallel)."""
        from concurrent.futures import ThreadPoolExecutor
        with self._lock:
            if art not in self._pools:
                n = {"pruef": self.e.pruef_parallel, "live": 16}.get(art, max(self.e.parallel, 2))
                self._pools[art] = ThreadPoolExecutor(max_workers=n, thread_name_prefix=f"pm-{art}")
            return self._pools[art]

    def _abfrage(self, art: str, maschine: str, batch: str, kanal: str, punkt: Any, ende: dt.datetime,
                 danach: list[tuple[str, Any]] | None = None) -> Any:
        """Kanal abfragen, außer er wird gerade schon abgefragt (Runde, Live und Prüfung kommen sich nicht in die
        Quere). Kommen Werte, werden die Signale in danach sofort hinterher geholt (ohne darauf zu warten).
        Gibt das Future zurück oder None."""
        schluessel = (maschine, kanal)
        warte = (art, maschine, kanal)
        with self._flug_lock:
            # nur doppelte Einträge im selben Pool vermeiden – eine wartende Abfrage der Runde blockiert Live nicht
            if warte in self._wartend or (art == "live" and schluessel in self._laeuft):
                return None
            self._wartend.add(warte)

        def lauf() -> int:
            with self._flug_lock:
                self._wartend.discard(warte)
                if schluessel in self._laeuft:
                    return 0                       # läuft schon (z. B. Live), holt dieselben Werte
                if art != "live":
                    st = self.speicher.stand(maschine, kanal) or {}
                    if (st.get("geholt_bis") or 0) >= ende.timestamp():
                        return 0                   # inzwischen schon aktueller geholt (Live war schneller)
                self._laeuft.add(schluessel)
            try:
                n = self._kanal(maschine, batch, kanal, punkt, ende, live=art == "live")
            finally:
                with self._flug_lock:
                    self._laeuft.discard(schluessel)
            if n and danach:
                log.info("PM-QUALITY %s liefert wieder (%s)", self.hinweise.get(maschine, maschine), kanal)
                fs = [self._abfrage("runde", maschine, batch, k, p, ende) for k, p in danach]
                for f in fs:                     # laufender Extruder: das geht schnell
                    try:
                        n += f.result() if f is not None else 0
                    except Exception as ex:      # Fehler steht im Stand des Kanals
                        log.warning("PM-QUALITY %s: %s", maschine, ex)
            return n
        try:
            return self._pool(art).submit(lauf)
        except RuntimeError:                       # Pool beendet (Programmende)
            with self._flug_lock:
                self._wartend.discard(warte)
            return None

    def _letzte(self, maschine: str, kanal: str) -> float | None:
        return (self.speicher.stand(maschine, kanal) or {}).get("letzte_zeit")

    def _ruhig(self, letzte: float | None, jetzt: float) -> bool:
        return not letzte or letzte < jetzt - self.e.ruhe_min * 60

    def ist_aus(self, maschine: str, jetzt: float | None = None) -> bool:
        letzte = self.speicher.letzter_wert(maschine)
        return self._ruhig(letzte, jetzt or time.time())

    def _maschine(self, maschine: str, ende: dt.datetime, parallel: bool = False) -> int:
        batch, auftraege = self._vorbereiten(maschine)
        if not parallel:
            return sum(self._kanal(maschine, batch, k, p, ende) for k, p in auftraege)
        # Live: aktive Signale gleichzeitig (ein Takt bleibt unter einer Sekunde); ruhige höchstens alle 10 s
        # im Prüf-Pool, ohne darauf zu warten
        fs = []
        for k, p in auftraege:
            if not self._ruhig(self._letzte(maschine, k), ende.timestamp()):
                fs.append(self._abfrage("live", maschine, batch, k, p, ende))
            elif time.time() - self._ruhig_geprueft.get((maschine, k), 0) >= 10:
                self._ruhig_geprueft[(maschine, k)] = time.time()
                self._abfrage("pruef", maschine, batch, k, p, ende)
        n, fehler = 0, None
        for f in fs:
            if f is None:
                continue
            try:
                n += f.result()
            except Exception as ex:
                fehler = ex
        if fehler is not None and not n:
            raise fehler
        return n

    def live(self, maschine: str) -> int:
        """Ein Live-Abruf für einen Extruder (alle Signale parallel)."""
        return self._maschine(maschine, dt.datetime.now(dt.timezone.utc), parallel=True)

    def live_test(self, maschine: str = "", sekunden: float = 60, kanal: str = "t1", fenster_s: float = 40,
                  ausgabe: Callable[[str], None] | None = None, schlafen: Callable[[float], None] = time.sleep,
                  uhr: Callable[[], float] = time.time) -> dict[str, Any]:
        """Fehlersuche Live: ein Signal so oft wie möglich abfragen (immer die letzten fenster_s Sekunden) und
        zeigen, wann neue Werte auftauchen – liefert PM-QUALITY gleichmäßig oder schubweise und verspätet?"""
        ausgabe = ausgabe or (lambda z: None)
        maschine = self.maschine_zu(maschine) if maschine else next(iter(self._maschinen()), "")
        batch, auftraege = self._vorbereiten(maschine)
        punkt = dict(auftraege).get(kanal)
        if punkt is None:
            kanal, punkt = auftraege[0]
        ausgabe(f"Live-Test {self.hinweise.get(maschine, maschine)} · Signal {kanal} · {sekunden:.0f} s · "
                f"je Abruf die letzten {fenster_s:.0f} s")
        ausgabe("Uhrzeit    Antwort  neu  nachgetragen  jüngster Wert vor")
        gesehen: set[float] = set()
        juengster = 0.0
        abrufe: list[dict[str, Any]] = []
        ende = uhr() + sekunden
        while uhr() < ende:
            t0 = uhr()
            bis = dt.datetime.fromtimestamp(t0, dt.timezone.utc)
            try:
                werte = self.klient.daten(batch, punkt, bis - dt.timedelta(seconds=fenster_s), bis)
            except Exception as ex:
                ausgabe(f"{dt.datetime.fromtimestamp(t0):%H:%M:%S}  FEHLER: {str(ex)[:100]}")
                abrufe.append({"fehler": True, "dauer": uhr() - t0, "neu": 0, "nach": 0, "verzug": None})
                schlafen(1)
                continue
            dauer = uhr() - t0
            neu = sorted(t for t, _ in werte if t not in gesehen)
            nach = [t for t in neu if t < juengster]          # kam später als ein jüngerer Wert: nachgetragen
            nach_s = max((t0 - t for t in nach), default=0.0)
            gesehen.update(neu)
            juengster = max([juengster] + neu)
            verzug = t0 - juengster if juengster else None
            abrufe.append({"fehler": False, "dauer": dauer, "neu": len(neu), "nach": len(nach), "nach_s": nach_s,
                           "verzug": verzug})
            ausgabe(f"{dt.datetime.fromtimestamp(t0):%H:%M:%S}  {dauer:5.2f} s  {len(neu):3d}  "
                    f"{(f'{len(nach)} (bis {nach_s:.0f} s alt)') if nach else '–':>12}  "
                    f"{f'{verzug:.1f} s' if verzug is not None else 'keine Werte':>10}")
            schlafen(max(0.0, 1.0 - (uhr() - t0)))
        ok = [a for a in abrufe if not a["fehler"]]
        erg = {"abrufe": len(abrufe), "fehler": len(abrufe) - len(ok),
               "antwort_s": sum(a["dauer"] for a in ok) / len(ok) if ok else None,
               "leer": sum(1 for a in ok if not a["neu"]), "nachgetragen": sum(a["nach"] for a in ok),
               "nach_max_s": max((a.get("nach_s", 0) for a in ok), default=0.0),
               "verzug_max_s": max((a["verzug"] for a in ok if a["verzug"] is not None), default=None)}
        ausgabe("")
        if not ok:
            ausgabe("Kein Abruf erfolgreich – PM-QUALITY gestört oder Signal falsch.")
            return erg
        ausgabe(f"{erg['abrufe']} Abrufe, {erg['fehler']} Fehler, Antwort im Mittel {erg['antwort_s']:.2f} s, "
                f"{erg['leer']} ohne neuen Wert")
        if erg["antwort_s"] > 1.5:
            ausgabe("-> PM-QUALITY antwortet zu langsam für einen Sekundentakt; Werte kommen dann in Schüben.")
        if erg["nachgetragen"]:
            ausgabe(f"-> PM-QUALITY trägt Werte verspätet ein (bis {erg['nach_max_s']:.0f} s). RAMEX fragt "
                    f"{self.e.verzug_s:.0f} s zurück (verzug_s)" + (" – bitte erhöhen." if erg["nach_max_s"] >
                                                                     self.e.verzug_s else " – reicht."))
        if erg["verzug_max_s"] is not None and erg["verzug_max_s"] > 10:
            ausgabe(f"-> Der jüngste Wert war bis {erg['verzug_max_s']:.0f} s alt: PM-QUALITY bekommt die Werte "
                    "selbst nur schubweise von der Maschine – das kann RAMEX nicht schneller machen.")
        if erg["fehler"]:
            ausgabe("-> Fehler bei einzelnen Abrufen: Live setzt danach nur kurz aus (live_fehler_pause_s).")
        return erg

    def messen(self, maschine: str = "", ausgabe: Callable[[str], None] | None = None) -> list[str]:
        """Antwortzeiten und Datenlage bei PM-QUALITY für einen Extruder – zur Fehlersuche, wenn es langsam ist.
        ausgabe bekommt jede Zeile, sobald sie fertig ist (die Befehlszeile zeigt so den Fortschritt)."""
        zeilen: list[str] = []
        ausgabe = ausgabe or (lambda z: None)

        class _Zeilen(list):
            def append(self, z: str) -> None:          # type: ignore[override]
                super().append(z)
                ausgabe(z)
        zeilen = _Zeilen()
        ausgabe(f"PM-QUALITY {self.e.host}: Wartezeit je Anfrage höchstens {self.e.timeout_s:.0f} s")

        def stoppuhr(text: str, f: Callable[[], Any]) -> Any:
            t0 = time.perf_counter()
            try:
                erg = f()
            except Exception as ex:
                zeilen.append(f"{text:<34} FEHLER nach {time.perf_counter() - t0:5.2f} s: {ex}")
                raise
            zeilen.append(f"{text:<34} {time.perf_counter() - t0:5.2f} s")
            return erg

        maschine = self.maschine_zu(maschine) if maschine else next(iter(self._maschinen()), "")
        if not maschine:
            return ["keine Maschine mit Maschinennummer gefunden"]
        zeilen.append(f"Extruder {self.hinweise.get(maschine, '')} – Maschinennummer {maschine}")
        try:
            self.klient._token = None
            stoppuhr("Anmelden (Token)", self.klient.token)
            batch = stoppuhr(f"Charge suchen ({maschine})", lambda: self.batch_fuer(maschine, neu_suchen=True))
            self._punkte.pop(batch, None)
            punkte = stoppuhr(f"Datenpunkte von {batch}", lambda: self._punkte_fuer(batch))
        except Exception:
            return zeilen
        jetzt = dt.datetime.now(dt.timezone.utc)
        zeitprobe: tuple[str, Any] | None = None
        for adresse, kanal in self.e.signale.items():
            alle = punkte.get(adresse.upper(), [])
            ids = waehle_punkt(alle)
            if len(ids) != 1:
                zeilen.append(f"{kanal:<7} {adresse}: {'fehlt' if not ids else 'mehrdeutig: ' + ', '.join(map(str, ids))}")
                continue
            hinweis = f" (von {', '.join(map(str, alle))})" if len(alle) > 1 else ""
            t0 = time.perf_counter()
            try:
                werte = self.klient.daten(batch, ids[0], jetzt - dt.timedelta(minutes=2), jetzt)
            except Exception as ex:
                zeilen.append(f"{kanal + ' [' + str(ids[0]) + ']':<34} FEHLER nach {time.perf_counter() - t0:5.2f} s: "
                              f"{ex}{hinweis}")
                continue
            text = f"{kanal + ' [' + str(ids[0]) + ']':<34} {time.perf_counter() - t0:5.2f} s"
            if werte:
                alter = jetzt.timestamp() - max(t for t, _ in werte)
                text += f"  {len(werte):4d} Werte in 2 min = 1 je {120 / len(werte):5.1f} s, neuester vor {alter:6.0f} s"
            else:
                text += "  keine Werte in den letzten 2 min"
                zeitprobe = zeitprobe or (kanal, ids[0])
            zeilen.append(text + hinweis)
        druck = waehle_punkt(punkte.get("DB_PROZ_DR_IST_MAX", []))
        if len(druck) == 1:
            # Hängt die Dauer an der Zahl der Werte? Das entscheidet, ob der Sekundentakt klappt.
            for sek in (5, 30):
                t0 = time.perf_counter()
                try:
                    n = len(self.klient.daten(batch, druck[0], jetzt - dt.timedelta(seconds=sek), jetzt))
                    zeilen.append(f"{'druck letzte ' + str(sek) + ' s':<34} {time.perf_counter() - t0:5.2f} s  {n:4d} Werte")
                except Exception as ex:
                    zeilen.append(f"{'druck letzte ' + str(sek) + ' s':<34} FEHLER nach {time.perf_counter() - t0:5.2f} s: {ex}")
        if zeitprobe:
            # Kommen Werte, nur nicht "jetzt"? Weiter Fenster: 6 h zurück bis 3 h voraus (Zeitzonen-Fehler)
            kanal, punkt = zeitprobe
            try:
                roh = self.klient.daten_roh(batch, punkt, jetzt - dt.timedelta(hours=6), jetzt + dt.timedelta(hours=3))
            except Exception as ex:
                zeilen.append(f"Zeitprobe {kanal}: FEHLER {ex}")
                roh = None
            if roh is not None and not roh:
                zeilen.append(f"Zeitprobe {kanal}: auch in den letzten 6 h keine Werte – Maschine steht, oder "
                              "PM-QUALITY speichert nur bei Änderung")
            elif roh:
                zeiten = [(feld(r, "timestamp"), _zeit(feld(r, "timestamp"), self.e.zeitstempel == "lokal"))
                          for r in roh]
                zeiten = [z for z in zeiten if z[1] is not None]
                neu_txt, neu_t = max(zeiten, key=lambda z: z[1])
                ab = jetzt.timestamp() - neu_t
                zeilen.append(f"Zeitprobe {kanal}: {len(roh)} Werte in −6 h … +3 h, neuester Zeitstempel "
                              f"\"{neu_txt}\" = vor {ab:.0f} s")
                if ab < -120:
                    zeilen.append("  -> neuester Wert liegt in der ZUKUNFT: Zeitzone falsch (lokale Zeit als UTC?)")
                elif ab > 1800:
                    zeilen.append(f"  -> neuester Wert ist {ab / 3600:.1f} h alt: PM-QUALITY hat keine aktuellen Werte "
                                  "(oder Zeitzone um diese Spanne verschoben)")
        for nr in (1, 2):
            ausgabe(f"Runde {nr} über alle Extruder läuft …" + (" (laufender Betrieb: nur das Neue)" if nr == 2 else ""))
            t0 = time.perf_counter()
            erg = self.einmal()
            for m, v in erg.items():
                if isinstance(v, str):
                    zeilen.append(f"  {self.hinweise.get(m, m)} ({m}): {v}")
            ok = sum(1 for v in erg.values() if not isinstance(v, str))
            zeilen.append(f"Runde {nr} ({len(erg)} Extruder, {self.e.parallel} parallel): "
                          f"{time.perf_counter() - t0:5.2f} s – {ok} ohne Fehler")
        # Überblick je Extruder: welche Signale liefern gerade, welche sind ruhig (werden nur alle
        # ruhe_pruefen_s im Hintergrund geprüft), welche haben Fehler
        zeilen.append("Signale je Extruder (aktiv = Wert in den letzten "
                      f"{self.e.ruhe_min:g} min, ruhig = nur alle {self.e.ruhe_pruefen_s} s geprüft):")
        jetzt_s = time.time()
        je: dict[str, dict[str, list[str]]] = {}
        for x in self.speicher.staende():
            d = je.setdefault(x["maschine"], {"aktiv": [], "ruhig": [], "Fehler": []})
            if x.get("fehler"):
                d["Fehler"].append(x["kanal"])
            elif self._ruhig(x.get("letzte_zeit"), jetzt_s):
                d["ruhig"].append(x["kanal"])
            else:
                d["aktiv"].append(x["kanal"])
        for m in sorted(je, key=lambda m: _nr(self.hinweise.get(m, m))):
            teile = [f"{art} {' '.join(ks)}" for art, ks in je[m].items() if ks]
            zeilen.append(f"  {self.hinweise.get(m, m):<5} ({m}): " + " · ".join(teile))
        zeilen.append(f"Noch nachzuholen: {self.speicher.offen_s() / 3600:.1f} h (alle Kanäle zusammen)")
        return zeilen

    def maschine_zu(self, text: str) -> str:
        """Maschinennummer zu einer Eingabe: Maschinennummer, Anlagen-Kürzel (EX13) oder Extrudernummer (13)."""
        text = str(text).strip()
        maschinen = list(self._maschinen())
        if text in maschinen:
            return text
        for m in maschinen:
            if self.hinweise.get(m, "").lower() == text.lower():
                return m
        nr = int(text) if text.isdigit() else extrudernummer(text)
        for m in maschinen:
            if nr is not None and extrudernummer(self.hinweise.get(m, "")) == nr:
                return m
        return text

    def _holen(self, batch: str, punkt: Any, von: dt.datetime, bis: dt.datetime) -> list[tuple[float, float]]:
        out: list[tuple[float, float]] = []
        fenster = dt.timedelta(minutes=self.e.fenster_min)
        t = von
        while t < bis:
            t2 = min(t + fenster, bis)
            out += self.klient.daten(batch, punkt, t, t2)
            t = t2
        return out

    def nachholen(self, max_anfragen: int | None = None) -> dict[str, int]:
        """Lücken nachholen, jüngste zuerst, je Anfrage ein Fenster (fenster_min) von hinten nach vorn."""
        geholt: dict[str, int] = {}
        anfragen = 0
        fenster = self.e.fenster_min * 60
        while not self._stopp.is_set() and (max_anfragen is None or anfragen < max_anfragen):
            g = self.speicher.naechste_luecke(aktiv_seit=getattr(self, "_bezug", time.time()) - self.e.ruhe_min * 60)
            if g is None:
                break
            von = max(g["von"], g["bis"] - fenster)
            try:
                werte = self.klient.daten(g["batch"], g["punkt"], dt.datetime.fromtimestamp(von, dt.timezone.utc),
                                          dt.datetime.fromtimestamp(g["bis"], dt.timezone.utc))
            except PmFehler as ex:
                log.warning("PM-QUALITY nachholen %s/%s: %s", g["maschine"], g["kanal"], ex)
                if any(f"HTTP {c}" in str(ex) for c in (400, 404, 500)):   # Signal so nicht abrufbar
                    self.speicher.luecke_kuerzen(g["maschine"], g["kanal"], g["von"], g["von"])
                    continue
                break                                                  # Server gestört: später weiter
            geholt[g["maschine"]] = geholt.get(g["maschine"], 0) + self.speicher.schreiben(
                g["maschine"], g["kanal"], self.e.raster_s, werte)
            self.speicher.luecke_kuerzen(g["maschine"], g["kanal"], g["von"], von)
            anfragen += 1
            if self.e.pause_s:
                time.sleep(self.e.pause_s)
        return geholt

    # -- Hintergrundbetrieb
    def starten(self) -> threading.Thread:
        threading.Thread(target=self.nachlader, name="pmquality-nachlader", daemon=True).start()
        th = threading.Thread(target=self.schleife, name="pmquality-sammler", daemon=True)
        th.start()
        return th

    def nachlader(self) -> None:
        """Holt Lücken im Hintergrund – eine Anfrage nach der anderen, damit PM-QUALITY nicht überlastet wird."""
        while not self._stopp.is_set():
            try:
                n = self.nachholen(max_anfragen=20)
            except Exception:
                log.exception("PM-QUALITY-Nachlader")
                n = {}
            if not n:
                self._stopp.wait(10)

    def schleife(self) -> None:
        log.info("PM-QUALITY-Sammler läuft: alle %s s, Speicher %s", self.e.intervall_s, self.e.speicher)
        while not self._stopp.is_set():
            t0 = time.time()
            try:
                self.einmal(warten=False)
            except Exception:
                log.exception("PM-QUALITY-Sammler")
            self._stopp.wait(max(1.0, self.e.intervall_s - (time.time() - t0)))

    def stoppen(self) -> None:
        self._stopp.set()
        for pool in list(self._pools.values()):
            pool.shutdown(wait=False, cancel_futures=True)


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
        sammler.live_maschinen = self.aktiv              # die Runde lässt diese Extruder aus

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
                time.sleep(2)                       # bei Störung kurz aussetzen (das Signal pausiert live_fehler_pause_s)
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

    def roh_seit(self) -> float:
        """Ab wann Rohwerte (jede Sekunde) vorliegen – feinere Kurven als das 10-s-Raster."""
        return time.time() - self.e.live_stunden * 3600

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
