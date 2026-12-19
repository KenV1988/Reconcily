import pytest

import pangavordlus_universaalne as P


@pytest.mark.parametrize("raw,expected", [
    ("100,00", 100.0), ("1 234,56", 1234.56), ("1.234,56", 1234.56),
    ("1,234.56", 1234.56), ("-3000,00", -3000.0), ("3000.00", 3000.0),
    ("", 0.0), ("\xa012,5", 12.5),
])
def test_num(raw, expected):
    assert P.num(raw) == expected


@pytest.mark.parametrize("raw,expected", [
    ("05.01.2025", "2025-01-05"), ("2025-01-05", "2025-01-05"),
    ("2025-01-05 00:00:00", "2025-01-05"), ("5/1/2025", "2025-01-05"),
    ("Algsaldo", None), ("", None),
])
def test_parse_date(raw, expected):
    assert P.parse_date(raw) == expected


def test_tuvasta_ettevote_ja_aasta():
    assert P.tuvasta_ettevote("backdek_statement.csv") == "Backdek"
    assert P.tuvasta_ettevote("pank_2025.csv") == "Ettevõtte nimi"
    assert P.tuvasta_aasta("x_2024.csv") == "2024"


def test_loe_pank(pank):
    bank = P.loe_pank(pank)
    assert len(bank) == 4                       # USD row excluded
    assert [b["dir"] for b in bank] == ["IN", "OUT", "OUT", "OUT"]
    assert bank[0]["amt"] == 100.0 and bank[0]["name"] == "Klient OU"


def test_loe_programm(pearaamat):
    prog, alg, lopp = P.loe_programm(pearaamat)
    assert len(prog) == 4
    assert (alg, lopp) == (1000.0, 997.0)
    assert prog[0]["dir"] == "IN" and prog[1]["dir"] == "OUT"


def test_loe_programm_valib_pangakonto(lame_pearaamat):
    prog, _, _ = P.loe_programm(lame_pearaamat)
    assert [(p["dir"], p["amt"]) for p in prog] == [("IN", 100.0), ("OUT", 50.0)]
