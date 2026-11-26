"""Kardex (Hochregallager) für die Rohrsätze: Tablare mit Fächern S1..Sn, je Fach ein Satz (Bündel).

Im Altsystem stand nur „Kardex Tablar 119“ als Text am Satz. Jetzt ist jedes Tablar ein Stammdatum (Nummer, Gerät,
Anzahl Fächer, Rohrtyp) und jeder eingelagerte Satz hat sein Fach. Entnehmen, Einlagern und Umlagern sind
Ereignisse in der Rohr-Historie (RX_RohrEreignis) – wie alle anderen Aktionen.

Altdaten ohne Fach bleiben dem Tablar zugeordnet („Fach unbekannt“) und werden beim nächsten Griff ins Tablar
mit einem Tipp einem Fach zugewiesen.
"""
from __future__ import annotations

import re
from typing import Any

import sqlalchemy as sa

from .rohre import (AKTIV, ENTSORGT, GEBRAUCHT, LAGER_RAMEX, NEU, RX_KARDEX_TABLAR, RX_ROHRSATZ, RX_ROHRTYP,
                    STRAHLEN, RohrFehler, RohrRepo, kardex_ort)

STANDARD_FAECHER = 8
ORT_TABLAR = re.compile(r"^\s*Kardex\s+Tablar\s+(\w+)", re.I)


def _nr_sort(nummer: str) -> tuple[int, str]:
    return (int(nummer) if nummer.isdigit() else 10**9, nummer)


class KardexRepo:
    def __init__(self, rohre: RohrRepo):
        self.rohre = rohre
        self.engine = rohre.engine

    # ------------------------------------------------------------------ Lesen
    def tablare(self) -> list[dict[str, Any]]:
        """Alle Tablare mit Belegung je Fach – Grundlage für Übersicht und Detail."""
        with self.engine.connect() as c:
            tab = [dict(r) for r in c.execute(
                sa.select(RX_KARDEX_TABLAR, RX_ROHRTYP.c.MASSE, RX_ROHRTYP.c.GROESSE)
                .join_from(RX_KARDEX_TABLAR, RX_ROHRTYP, isouter=True)).mappings()]
        saetze = [s for s in self.rohre.saetze(ort="Kardex") if s["ZUSTAND"] != ENTSORGT]
        je_tablar: dict[int, list[dict[str, Any]]] = {}
        for s in saetze:
            if s.get("TABLAR_ID"):
                je_tablar.setdefault(s["TABLAR_ID"], []).append(s)
        for t in tab:
            eigene = je_tablar.get(t["ID"], [])
            im_fach = {s["FACH"]: s for s in eigene if s.get("FACH")}
            t["faecher"] = [{"nr": n, "satz": _mit_stufe(im_fach.get(n))} for n in range(1, t["FAECHER"] + 1)]
            t["ohne_fach"] = [_mit_stufe(s) for s in eigene if not s.get("FACH") or s["FACH"] > t["FAECHER"]]
            t["belegt"] = sum(1 for f in t["faecher"] if f["satz"])
            t["frei"] = t["FAECHER"] - t["belegt"]
            t["typ_text"] = f"{t['MASSE']} · {t['GROESSE']}" if t.get("MASSE") else _typen_text(eigene)
            t["suchtext"] = " ".join([t["NUMMER"], t.get("GERAET") or "", t["typ_text"],
                                      *(s["BEZEICHNUNG"] for s in eigene)]).lower()
            t["haelften"] = _haelften(t["FAECHER"])
        tab.sort(key=lambda t: _nr_sort(t["NUMMER"]))
        return tab

    def tablar(self, tablar_id: int) -> dict[str, Any] | None:
        return next((t for t in self.tablare() if t["ID"] == tablar_id), None)

    def ohne_tablar(self) -> list[dict[str, Any]]:
        """Sätze mit Ort „Kardex …“, deren Tablar nicht angelegt oder unbekannt ist (Altdaten)."""
        return [_mit_stufe(s) for s in self.rohre.saetze(ort="Kardex")
                if s["ZUSTAND"] != ENTSORGT and not s.get("TABLAR_ID")]

    def zum_einlagern(self, tablare: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
        """Sätze, die ausgebaut/neu in der Ramex liegen – mit Vorschlag für Tablar und freies Fach."""
        tablare = tablare if tablare is not None else self.tablare()
        out = []
        for s in self.rohre.saetze(ort=LAGER_RAMEX):
            if s["ORT"] != LAGER_RAMEX or s["ZUSTAND"] not in (NEU, GEBRAUCHT, STRAHLEN):
                continue
            s = _mit_stufe(s)
            s["vorschlag"] = self.vorschlag(s, tablare)
            out.append(s)
        out.sort(key=lambda s: (s["vorschlag"] is None, s["MASSE"], s["SATZ"]))
        return out

    @staticmethod
    def vorschlag(satz: dict[str, Any], tablare: list[dict[str, Any]]) -> dict[str, Any] | None:
        """Erstes freies Fach in einem Tablar für diesen Rohrtyp (Typ am Tablar, sonst Standard-Tablar des Typs)."""
        passend = [t for t in tablare if t.get("TYP_ID") == satz["TYP_ID"]] + \
                  [t for t in tablare if not t.get("TYP_ID") and t["NUMMER"] == (satz.get("KARDEX_TABLAR") or "")]
        for t in passend:
            frei = next((f["nr"] for f in t["faecher"] if not f["satz"]), None)
            if frei:
                return {"tablar_id": t["ID"], "nummer": t["NUMMER"], "fach": frei}
        return None

    def kennzahlen(self, tablare: list[dict[str, Any]]) -> dict[str, int]:
        faecher = sum(t["FAECHER"] for t in tablare)
        belegt = sum(t["belegt"] for t in tablare)
        return {"tablare": len(tablare), "faecher": faecher, "belegt": belegt, "frei": faecher - belegt,
                "ohne_fach": sum(len(t["ohne_fach"]) for t in tablare)}

    # ------------------------------------------------------------------ Tablare pflegen
    def speichere_tablar(self, tablar_id: int | None, *, nummer: str, geraet: str = "", faecher: Any = STANDARD_FAECHER,
                         typ_id: Any = None, bemerkung: str = "") -> int:
        nummer = str(nummer).strip()
        if not nummer:
            raise RohrFehler("Tablarnummer angeben")
        try:
            n = int(faecher)
        except (TypeError, ValueError):
            raise RohrFehler("Fächer: Zahl angeben") from None
        if not 1 <= n <= 24:
            raise RohrFehler("Fächer: 1 bis 24")
        werte = {"NUMMER": nummer, "GERAET": geraet.strip() or None, "FAECHER": n,
                 "TYP_ID": int(typ_id) if str(typ_id or "").strip() else None, "BEMERKUNG": bemerkung.strip() or None}
        with self.engine.begin() as c:
            doppelt = c.execute(sa.select(RX_KARDEX_TABLAR.c.ID).where(RX_KARDEX_TABLAR.c.NUMMER == nummer)).first()
            if doppelt and doppelt[0] != tablar_id:
                raise RohrFehler(f"Tablar {nummer} gibt es schon")
            if tablar_id:
                hoechstes = c.execute(sa.select(sa.func.max(RX_ROHRSATZ.c.FACH)).where(
                    RX_ROHRSATZ.c.TABLAR_ID == tablar_id, RX_ROHRSATZ.c.ZUSTAND != ENTSORGT)).scalar()
                if hoechstes and hoechstes > n:
                    raise RohrFehler(f"Fach S{hoechstes} ist belegt – zuerst umlagern, dann Fächer verringern")
                c.execute(RX_KARDEX_TABLAR.update().where(RX_KARDEX_TABLAR.c.ID == tablar_id).values(**werte))
                # Ort-Text der eingelagerten Sätze mitziehen (Nummer könnte sich geändert haben)
                for sid, fach in c.execute(sa.select(RX_ROHRSATZ.c.ID, RX_ROHRSATZ.c.FACH).where(
                        RX_ROHRSATZ.c.TABLAR_ID == tablar_id)).all():
                    c.execute(RX_ROHRSATZ.update().where(RX_ROHRSATZ.c.ID == sid).values(ORT=kardex_ort(nummer, fach)))
                return tablar_id
            return int(c.execute(RX_KARDEX_TABLAR.insert().values(**werte)).inserted_primary_key[0])

    def aus_bestand_anlegen(self) -> dict[str, int]:
        """Tablare aus den Altdaten anlegen (Ort „Kardex Tablar N“ und Standard-Tablare der Rohrtypen) und die
        dort liegenden Sätze zuordnen – ohne Fach, das wird beim nächsten Griff ins Tablar bestätigt."""
        with self.engine.begin() as c:
            vorhanden = {r[0]: r[1] for r in c.execute(sa.select(RX_KARDEX_TABLAR.c.NUMMER, RX_KARDEX_TABLAR.c.ID))}
            typen_je_nr: dict[str, set[int]] = {}
            for typ_id, nr in c.execute(sa.select(RX_ROHRTYP.c.ID, RX_ROHRTYP.c.KARDEX_TABLAR).where(
                    RX_ROHRTYP.c.KARDEX_TABLAR.is_not(None))):
                typen_je_nr.setdefault(str(nr), set()).add(typ_id)
            saetze = c.execute(sa.select(RX_ROHRSATZ.c.ID, RX_ROHRSATZ.c.ORT, RX_ROHRSATZ.c.TYP_ID).where(
                RX_ROHRSATZ.c.ZUSTAND != ENTSORGT, RX_ROHRSATZ.c.TABLAR_ID.is_(None))).all()
            for _, ort, typ in saetze:
                m = ORT_TABLAR.match(ort or "")
                if m:
                    typen_je_nr.setdefault(m[1], set()).add(typ)
            neu = 0
            for nr, typen in typen_je_nr.items():
                if nr not in vorhanden:
                    vorhanden[nr] = int(c.execute(RX_KARDEX_TABLAR.insert().values(
                        NUMMER=nr, FAECHER=STANDARD_FAECHER,
                        TYP_ID=next(iter(typen)) if len(typen) == 1 else None)).inserted_primary_key[0])
                    neu += 1
            zugeordnet = 0
            for sid, ort, _ in saetze:
                m = ORT_TABLAR.match(ort or "")
                if m and m[1] in vorhanden:
                    c.execute(RX_ROHRSATZ.update().where(RX_ROHRSATZ.c.ID == sid).values(
                        TABLAR_ID=vorhanden[m[1]], FACH=None, ORT=kardex_ort(m[1], None)))
                    zugeordnet += 1
        return {"tablare": neu, "zugeordnet": zugeordnet}

    # ------------------------------------------------------------------ Bewegungen
    def _satz(self, satz_id: int) -> dict[str, Any]:
        s = self.rohre.satz(satz_id)
        if s is None:
            raise RohrFehler("Rohrsatz nicht gefunden")
        if s["ZUSTAND"] == ENTSORGT:
            raise RohrFehler("Der Satz ist entsorgt")
        return s

    def _tablar_nummer(self, tablar_id: int) -> str:
        with self.engine.connect() as c:
            nr = c.execute(sa.select(RX_KARDEX_TABLAR.c.NUMMER).where(RX_KARDEX_TABLAR.c.ID == tablar_id)).scalar()
        if nr is None:
            raise RohrFehler("Tablar nicht gefunden")
        return nr

    def einlagern(self, satz_id: int, tablar_id: int, fach: Any, *, benutzer: str = "") -> str:
        """In ein Fach legen. Liegt der Satz „bereit zum Sandstrahlen“, wird er dabei als gestrahlt gebucht."""
        s = self._satz(satz_id)
        if s["ZUSTAND"] == AKTIV:
            raise RohrFehler(f"{s['BEZEICHNUNG']} ist in {s['ANLAGE']} eingebaut – zuerst ausbauen")
        aktion = "strahlen_einlagern" if s["ZUSTAND"] == STRAHLEN else "einlagern"
        return self.rohre.aktion(satz_id, aktion, tablar=self._tablar_nummer(tablar_id), fach=fach, benutzer=benutzer)

    def entnehmen(self, satz_id: int, *, benutzer: str = "") -> str:
        """Aus dem Kardex genommen, liegt jetzt an der Ramex (z. B. zum Einbauen oder Sandstrahlen)."""
        s = self._satz(satz_id)
        if not str(s["ORT"]).startswith("Kardex"):
            raise RohrFehler(f"{s['BEZEICHNUNG']} liegt nicht im Kardex")
        with self.engine.begin() as c:
            self.rohre._setzen(c, satz_id, ORT=LAGER_RAMEX)
            self.rohre._ereignis(c, satz_id, "entnommen", ort=s["ORT"], benutzer=benutzer)
        return f"{s['BEZEICHNUNG']} aus {s['ORT']} entnommen – liegt jetzt an der Ramex."

    def umlagern(self, satz_id: int, tablar_id: int, fach: Any, *, benutzer: str = "") -> str:
        """In ein anderes Fach/Tablar – auch zum Bestätigen des Fachs bei Altdaten („Fach unbekannt“)."""
        s = self._satz(satz_id)
        if not str(s["ORT"]).startswith("Kardex"):
            raise RohrFehler(f"{s['BEZEICHNUNG']} liegt nicht im Kardex – bitte einlagern")
        nummer = self._tablar_nummer(tablar_id)
        with self.engine.begin() as c:
            lage = self.rohre._kardex_platz(c, nummer, fach, satz_id)
            ort = kardex_ort(nummer, lage["FACH"])
            if s.get("TABLAR_ID") == tablar_id and s.get("FACH") == lage["FACH"]:
                return f"{s['BEZEICHNUNG']} liegt bereits in {ort}."
            self.rohre._setzen(c, satz_id, ORT=ort, **lage)
            self.rohre._ereignis(c, satz_id, "umgelagert", ort=ort, bemerkung=f"vorher {s['ORT']}", benutzer=benutzer)
        return f"{s['BEZEICHNUNG']} liegt jetzt in {ort}."


def _mit_stufe(s: dict[str, Any] | None) -> dict[str, Any] | None:
    """Farbe für die Ansicht: neu / gebraucht / grenze (Sandstrahl-Grenze des Rohrtyps erreicht)."""
    if s is None:
        return None
    s = dict(s)
    grenze = s.get("MAX_STRAHLUNGEN")
    if grenze and (s.get("SANDSTRAHLUNGEN") or 0) >= grenze:
        s["farbe"] = "grenze"
    elif s["ZUSTAND"] == STRAHLEN:
        s["farbe"] = "strahlen"
    else:
        s["farbe"] = "neu" if s["ZUSTAND"] == NEU else "gebraucht"
    return s


def _typen_text(saetze: list[dict[str, Any]]) -> str:
    typen = sorted({f"{s['MASSE']} · {s['GROESSE']}" for s in saetze})
    return " / ".join(typen) if typen else "Rohrtyp nicht festgelegt"


def _haelften(n: int) -> list[list[int]]:
    """Wie im echten Tablar: links S1..S(n/2), rechts der Rest; S1 vorne. Für die Anzeige von hinten nach vorne."""
    if n < 4:
        return [list(range(n, 0, -1))]
    links = (n + 1) // 2
    return [list(range(links, 0, -1)), list(range(n, links, -1))]
