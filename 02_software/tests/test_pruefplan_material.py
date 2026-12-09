"""Prüfungen (Labels) aus den Grenzwerten in Stamm_Material, wie im alten System aus den Stammdaten."""
from ramex import pruefplan as pp


def spec(**aktiv):
    basis = {g: "None" for g in ("DICHTE", "ZUGFESTIGKEIT_QUER", "BRUCHDEHNUNG_QUER", "KUGELDRUCK", "SHORE",
                                 "ZUGFESTIGKEIT_LAENGS", "BRUCHDEHNUNG_LAENGS", "STRECKSPANNUNG", "STRECKDEHNUNG",
                                 "EMODUL", "BRUCHSPANNUNG_MOLDFLON", "BRUCHDEHNUNG_MOLDFLON")}
    return basis | aktiv


def test_je_pruefgeraet_ein_label():
    assert pp.pruefungen_aus_material(spec(ZUGFESTIGKEIT_LAENGS="MN2")) == ["Flachzug"]
    assert pp.pruefungen_aus_material(spec(DICHTE="MN5", SHORE="M1", KUGELDRUCK="MN5", EMODUL="M1")) == \
        ["Flachzug", "Dichte", "Shore", "Kugeldruck"]
    assert pp.pruefungen_aus_material(spec(DICHTE="MN5")) == ["Dichte"]
    assert pp.pruefungen_aus_material(spec(DICHTE="", SHORE=None)) == []      # leer / NULL = keine Prüfung


def test_plan_mit_teilenummer_und_ersatz():
    kombi = {"Teilenummer": "T", "KOMBI_FL_RI_RÜ": True}
    assert pp.pruefplan_neue_probe(spec(ZUGFESTIGKEIT_LAENGS="MN2", DICHTE="MN5"), kombi) == \
        ["Flachzug", "Dichte", "Ringzug", "Rückstellverhalten"]
    assert pp.pruefplan_neue_probe(spec(DICHTE="MN5"), {"Teilenummer": "T"}) == ["Dichte"]   # Ring nur mit Flachzug
    assert pp.pruefplan_neue_probe(None, None, ["Flachzug", "Dichte"]) == ["Flachzug", "Dichte"]  # Material fehlt
    assert pp.pruefplan_neue_probe(None, None) == ["Flachzug"]
