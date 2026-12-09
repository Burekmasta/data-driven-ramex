"""PM-QUALITY als Prozessdatenquelle: Druck, Temperaturzonen, Zykluszeit, Hub, Produktionsstatus je Extruder.

Aufbau (nur lesend auf PM-QUALITY):

    PM-QUALITY REST-API  ──Sammler (Hintergrund, alle intervall_s)──►  lokale SQLite-Datei  ──►  Kurven im Browser
    https://<host>:3081/api/v1                                          prozessdaten.sqlite3      Hallenplan, Extruder

Warum ein Zwischenspeicher: Der Hallenplan zeichnet für jeden Extruder 24 h Verlauf und wird alle 30 s neu
geladen. Das direkt bei PM-QUALITY abzufragen hieße hunderte langsame Anfragen je Seitenaufruf. Der Sammler
holt stattdessen nur, was seit dem letzten Abruf dazugekommen ist, und die Seiten lesen lokal (Millisekunden).
Fällt PM-QUALITY aus, bleibt der Verlauf bis dahin sichtbar; danach holt der Sammler die Lücke nach.

Gespeichert wird je Kanal auf ein Raster verdichtet (Standard 10 s): Druck als Maximum (Spitzendruck des
Kolbenhubs bleibt sichtbar), Produktionsstatus als letzter Wert, alles andere als Mittelwert. PM-QUALITY
bleibt die Quelle der Rohdaten; lokal wird nach aufbewahren_tage gelöscht.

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
    intervall_s: int = 60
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
            intervall_s=max(10, int(d.get("intervall_s", 60))), nachladen_h=float(d.get("nachladen_h", 24)),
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

    def aufraeumen(self, tage: int) -> int:
        grenze = int(time.time() - tage * 86400)
        with self._c() as c:
            return c.execute("DELETE FROM wert WHERE zeit < ?", (grenze,)).rowcount

    def lesen(self, maschine: str, von: float, bis: float) -> dict[str, list[tuple[int, float]]]:
        out: dict[str, list[tuple[int, float]]] = {}
        with self._c() as c:
            for kanal, zeit, wert in c.execute("SELECT kanal, zeit, wert FROM wert WHERE maschine = ? AND zeit >= ? "
                                               "AND zeit <= ? ORDER BY zeit", (maschine, int(von), int(bis))):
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
        self._punkte: dict[str, dict[str, Any]] = {}       # batch -> {adresse: id}
        self._stopp = threading.Event()
        self.letzter_lauf: dict[str, Any] = {}

    def batch_fuer(self, maschine: str) -> str:
        name = self.e.maschinen.get(maschine, maschine)
        b = self.e.batches.get(maschine) or self.e.batches.get(name)
        if b:
            return b
        if self.e.batch_datei and self.e.batch_datei.exists():
            with self.e.batch_datei.open(encoding="utf-8-sig", newline="") as f:
                for r in csv.DictReader(f, delimiter=";"):
                    if str(r.get("extruder", "")).strip() in (name, maschine):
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
        self.speicher.aufraeumen(self.e.aufbewahren_tage)
        self.letzter_lauf = {"zeit": ende, "ergebnis": ergebnis}
        return ergebnis

    def _maschine(self, maschine: str, ende: dt.datetime) -> int:
        batch = self.batch_fuer(maschine)
        if not batch:
            raise PmFehler("keine Batch-ID (batches / batch_datei in [prozessdaten])")
        punkte = self._punkte_fuer(batch)
        neu = 0
        for adresse, kanal in self.e.signale.items():
            ids = punkte.get(adresse.upper(), [])
            if len(ids) != 1:
                self.speicher.setze_stand(maschine, kanal, batch=batch, letzte_zeit=None,
                                          fehler="Signal fehlt" if not ids else "Signal mehrdeutig")
                continue
            st = self.speicher.stand(maschine, kanal) or {}
            if st.get("letzte_zeit") and st.get("batch") == batch:
                # ab Beginn des letzten Rasterfelds: das wird dann vollständig neu berechnet
                start = dt.datetime.fromtimestamp(st["letzte_zeit"] // self.e.raster_s * self.e.raster_s,
                                                  dt.timezone.utc)
            else:
                start = ende - dt.timedelta(hours=self.e.nachladen_h)
            start = max(start, ende - dt.timedelta(hours=self.e.max_luecke_h))
            werte = self._holen(batch, ids[0], start, ende)
            neu += self.speicher.schreiben(maschine, kanal, self.e.raster_s, werte)
            letzte = max((t for t, _ in werte), default=None)
            self.speicher.setze_stand(maschine, kanal, batch=batch, letzte_zeit=letzte)
            time.sleep(self.e.pause_s)
        return neu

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


# ------------------------------------------------------------------------------------------------ Quelle
class PmQualityQuelle:
    """Prozessdatenquelle für Hallenplan und Diagramme – liest nur den lokalen Speicher."""
    name = "PM-QUALITY"

    def __init__(self, e: PmEinstellungen, speicher: Speicher | None = None):
        self.e = e
        self.speicher = speicher or Speicher(e.speicher)

    def verlauf(self, maschinennr: str, von: dt.datetime, bis: dt.datetime, schritt_s: int = 60) -> Verlauf:
        """Gemeinsame Zeitachse im Raster schritt_s (lokale Zeit wie im Rest von RAMEX)."""
        schritt = max(self.e.raster_s, int(schritt_s))
        a, b = von.timestamp(), bis.timestamp()
        roh = self.speicher.lesen(str(maschinennr), a, b)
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
        return {"letzter_wert": dt.datetime.fromtimestamp(letzte) if letzte else None,
                "batch": next((s["batch"] for s in st if s["batch"]), ""),
                "fehler": sorted({f"{s['kanal']}: {s['fehler']}" for s in st if s["fehler"]})}
