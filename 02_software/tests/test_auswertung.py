from pathlib import Path

import pytest

from ramex.auswertung import SpezFehler, fehlende_messwerte, grenzwerte, nestgruppen, werte_aus
from ramex.kennwerte import Pruefmerkmal
from ramex.transfer import db_wert
from ramex.zwick import ZwickExport

M = Pruefmerkmal("ZUGFESTIGKEIT_LAENGS", "Zugfestigkeit längs", "ZUGFESTIGKEIT_LAENGS",
                 "KOMBI_SM_SB_LAENGS", "BRUCHSPANNUNG_LAENGS")


def ex(kopf, zeilen):
    return ZwickExport(Path("x.xlsx"), {}, kopf, zeilen)


def spec(methode, mn=None, mx=None, smin=None, **extra):
    return {"ZUGFESTIGKEIT_LAENGS": methode, "ZUGFESTIGKEIT_LAENGSMIN": mn, "ZUGFESTIGKEIT_LAENGSMAX": mx,
            "ZUGFESTIGKEIT_LAENGSSINGLEMIN": smin, **extra}


NESTER = [1, 1, 1, 2, 2, 2]


def test_nestgruppen_nach_echter_nestspalte():
    assert nestgruppen([1, 1, 2, 2, 2, 3]) == [(1, [0, 1]), (2, [2, 3, 4]), (3, [5])]


def test_mn2_sperrt_nur_betroffenes_nest():
    e = ex(["Nest Nr.", "sM"], [[n, v] for n, v in zip(NESTER, [20, 21, 22, 5, 6, 7])])
    a = werte_aus(e, [M], spec("MN2", "10", "40"), NESTER)
    assert a.nio and a.gesperrte_nester == {2}
    assert a.nio_zelle(4, "ZUGFESTIGKEIT_LAENGS") and not a.nio_zelle(0, "ZUGFESTIGKEIT_LAENGS")


def test_mn3_einzelwert_unter_singlemin():
    e = ex(["Nest Nr.", "sM"], [[n, v] for n, v in zip(NESTER, [20, 21, 22, 30, 30, 9])])
    a = werte_aus(e, [M], spec("MN3", "10", "40", "15"), NESTER)
    assert a.gesperrte_nester == {2}


def test_mn4_jeder_einzelwert():
    e = ex(["Nest Nr.", "sM"], [[n, v] for n, v in zip(NESTER, [20, 41, 22, 30, 30, 30])])
    assert werte_aus(e, [M], spec("MN4", "10", "40"), NESTER).gesperrte_nester == {1}


def test_mn5_nur_erster_wert_je_nest():
    e = ex(["Nest Nr.", "sM"], [[n, v] for n, v in zip(NESTER, [20, 99, 99, 5, None, None])])
    assert werte_aus(e, [M], spec("MN5", "10", "40"), NESTER).gesperrte_nester == {2}


def test_mn6_mittel_der_ersten_zwei():
    e = ex(["Nest Nr.", "sM"], [[n, v] for n, v in zip(NESTER, [20, 20, 99, 5, 9, 30])])
    assert werte_aus(e, [M], spec("MN6", "10", "40"), NESTER).gesperrte_nester == {2}


def test_m1_im_nestmodus_sperrt_alle_nester():
    e = ex(["Nest Nr.", "sM"], [[n, 5] for n in NESTER])
    a = werte_aus(e, [M], spec("M1", "10", "40"), NESTER)
    assert a.reihe_gesperrt and a.gesperrte_nester == {1, 2}


def test_m7_erste_drei_werte_ohne_nest():
    e = ex(["sM"], [[30], [30], [30], [1], [1]])
    assert not werte_aus(e, [M], spec("M7", "10", "40"), None).nio


def test_none_und_leer_werden_nicht_geprueft():
    e = ex(["sM"], [[1]])
    assert werte_aus(e, [M], spec("None"), None).ergebnisse == []
    assert werte_aus(e, [M], spec(""), None).ergebnisse == []


def test_unbekannte_methode_ist_fehler():
    with pytest.raises(SpezFehler):
        grenzwerte(spec("MX9"), "ZUGFESTIGKEIT_LAENGS")


def test_kombi_nimmt_spalte_mit_groesserem_mittelwert():
    e = ex(["Nest Nr.", "sM", "sB"], [[n, 5, 20] for n in NESTER])
    a = werte_aus(e, [M], spec("MN2", "10", "40", KOMBI_SM_SB_LAENGS=True), NESTER)
    assert not a.nio and a.ergebnisse[0].kennwert == "BRUCHSPANNUNG_LAENGS"


def test_fehlende_messwerte():
    e = ex(["Nest Nr.", "sM"], [[n, None if i == 2 else 20] for i, n in enumerate(NESTER)])
    assert fehlende_messwerte(e, [M], spec("MN2", "10", "40"), NESTER) == [M]
    assert fehlende_messwerte(e, [M], spec("MN5", "10", "40"), NESTER) == []   # nur 1. Wert je Nest nötig
    e2 = ex(["Nest Nr."], [[n] for n in NESTER])
    assert fehlende_messwerte(e2, [M], spec("MN2", "10", "40"), NESTER) == [M]


def test_fehlende_obergrenze_heisst_keine_obergrenze():
    e = ex(["sM"], [[1000]])
    assert not werte_aus(e, [M], spec("M1", "10", None), None).nio


@pytest.mark.parametrize("wert,nio,erwartet", [
    (31.487726, False, "31,488"), (1.0, False, "1"), (600.2310180664062, True, "600,231*"),
    (None, False, ""), ("x", False, "x"), (-0.0001, False, "0"),
])
def test_db_wert_wie_vba(wert, nio, erwartet):
    assert db_wert(wert, nio, ",") == erwartet
