import io

import pytest
from openpyxl import load_workbook

import pangavordlus_universaalne as P


def _vordlus(pank, pearaamat, **kw):
    vahele = []
    bank = P.loe_pank(pank, vahele)
    prog, alg, lopp = P.loe_programm(pearaamat, vahele=vahele)
    P.sobita(bank, prog)
    P.leia_ristviited(bank, prog)
    buf = io.BytesIO()
    P.koosta_excel(bank, prog, alg, lopp, buf, vahele=vahele, **kw)
    buf.seek(0)
    return load_workbook(buf), bank, prog, vahele


def test_vordluse_aruanne(pank, pearaamat):
    wb, bank, prog, vahele = _vordlus(pank, pearaamat, ettevote="Acme OÜ", aasta="2025")
    assert wb.sheetnames == ["KOKKUVÕTE", "① PROGRAMMIST_PUUDU", "② AINULT_PROGRAMMIS",
                             "③ TÕENÄOLISED_VASTED", "④ KATEGOORIAD"]
    assert wb["KOKKUVÕTE"]["A1"].value == "Acme OÜ — Panga ja pearaamatu vastavusse viimine 2025"
    puudu = [b for b in bank if not b["matched"] and not b["xref"]]
    ainult = [p for p in prog if not p["matched"] and not p["xref"]]
    assert [b["name"] for b in puudu] == ["Uus OU"]
    assert [p["kirjeldus"] for p in ainult] == ["Fantoom kanne"]
    assert wb["① PROGRAMMIST_PUUDU"]["C4"].value == "Uus OU"
    assert wb["① PROGRAMMIST_PUUDU"]["G4"].value == 77.0
    assert vahele == []


def test_ettevote_ja_aasta_ei_tule_mooduli_globaalidest(pank, pearaamat):
    """Kaks järjestikust käivitust eri nimedega ei tohi teineteist mõjutada."""
    wb1, *_ = _vordlus(pank, pearaamat, ettevote="Esimene", aasta="2024")
    wb2, *_ = _vordlus(pank, pearaamat, ettevote="Teine", aasta="2025")
    assert wb1["KOKKUVÕTE"]["A1"].value.startswith("Esimene") and "2024" in wb1["KOKKUVÕTE"]["A1"].value
    assert wb2["KOKKUVÕTE"]["A1"].value.startswith("Teine")
    assert P.ETTEVOTE == "" and P.AASTA == ""


def test_valemisysti_kaitse(write, pearaamat):
    pank = write("p.csv", "Kuupäev;Saaja/Maksja;Selgitus;Summa;Deebet/Kreedit\n"
                          '08.01.2025;=HYPERLINK("http://x","klikk");=1+1;5,00;D\n')
    wb, *_ = _vordlus(pank, pearaamat)
    ws = wb["① PROGRAMMIST_PUUDU"]
    assert ws["C4"].data_type == "s" and ws["C4"].value.startswith("=HYPERLINK")
    assert ws["D4"].data_type == "s"
    assert wb["④ KATEGOORIAD"]["A4"].data_type == "s"
    # meie enda valemid jäävad valemiteks
    assert ws["F5"].data_type == "f"


def test_vahele_jaetud_read(write):
    pank = write("p.csv", "Kuupäev;Saaja/Maksja;Summa;Deebet/Kreedit\n"
                          "05.01.2025;Hea;10,00;D\n"
                          "06.01.2025;Katkine summa;kümme;D\n"
                          "32.13.2025x;Katkine kuupäev;20,00;D\n"
                          "07.01.2025;Tundmatu suund;30,00;X\n"
                          ";;;\n")
    pr = write("g.csv", "Kuupäev;Kande kirjeldus;Deebet;Kreedit\n"
                        "05.01.2025;Hea;;10,00\n"
                        "06.01.2025;Storno;-5,00;\n"
                        "07.01.2025;Katkine;abc;\n")
    wb, bank, prog, vahele = _vordlus(pank, pr)
    assert len(bank) == 1 and len(prog) == 1
    assert [(v["allikas"], v["rida"], v["pohjus"].split(" ")[0]) for v in vahele] == [
        ("Pank", 3, "summa"), ("Pank", 4, "kuupäev"), ("Pank", 5, "suund"),
        ("Pearaamat", 3, "negatiivne"), ("Pearaamat", 4, "summa")]
    ws = wb["⑤ VAHELE_JAETUD"]
    assert ws["A5"].value == "Pank" and ws["B5"].value == 3
    assert "lugemata" in wb["KOKKUVÕTE"].cell(wb["KOKKUVÕTE"].max_row, 1).value


def test_aruanded(lame_pearaamat):
    buf = io.BytesIO()
    t, k, kasum, v, koh, ok, pb = P.koosta_aruanded(lame_pearaamat, buf, "Acme", "2025")
    assert (t, k, kasum, v, koh, ok, pb) == (100.0, 80.0, 20.0, 50.0, 30.0, 20.0, 0.0)
    buf.seek(0)
    wb = load_workbook(buf)
    assert wb.sheetnames == ["KASUMIARUANNE", "BILANSS", "PROOVIBILANSS"]
    assert wb["BILANSS"]["A1"].value == "Acme — Bilanss seisuga 31.12.2025"
    bilanss = [c.value for c in wb["BILANSS"]["B"] if c.value]
    assert not any("Kontroll: varad" in x for x in bilanss)      # võlts-kontroll eemaldatud
    pb_ws = wb["PROOVIBILANSS"]
    viimane = pb_ws.max_row
    assert "deebet − kreedit" in pb_ws.cell(viimane, 2).value
    assert pb_ws.cell(viimane, 4).value == f"=D{viimane-1}-E{viimane-1}"


def test_aruanded_tasakaalust_valjas(write):
    p = write("l.csv", "Konto kood;Konto nimetus;Kuupäev;Deebet;Kreedit\n"
                       "1010;Swedbank;05.01.2025;100,00;\n"
                       "3000;Müügitulu;05.01.2025;;90,00\n")
    *_, pb = P.koosta_aruanded(p, io.BytesIO(), "X", "2025")
    assert pb == 10.0


def test_kaibemaks(km_pearaamat, emta):
    buf = io.BytesIO()
    n_par, ebak = P.koosta_kaibemaks(km_pearaamat, emta, buf, "Acme")
    # jaanuar: programm 240-40=200, EMTA 200-10=190 -> vahe +10; veebruar: 100 vs 80 -> +20
    assert ebak == [("2025-01", 10.0), ("2025-02", 20.0)]
    assert n_par == 2                                  # 1 käsikanne + 1 EMTA vähendamine
    buf.seek(0)
    wb = load_workbook(buf)
    assert wb.sheetnames == ["PARANDUSED", "EBAKÕLAD EMTA-ga"]
    assert wb["PARANDUSED"]["A1"].value.startswith("Acme")


def test_koondamine():
    B = [{"d": "2025-01-05", "n": "Alexela AS", "a": 10.10},
         {"d": "2025-01-20", "n": "ALEXELA tankla", "a": 20.20},
         {"d": "2025-02-03", "n": "Alexela AS", "a": 5.0},
         {"d": "2025-02-04", "n": "=cmd", "a": 1.0}]
    koondid, jaanud = P.arvuta_koondid(B, [{"term": "alexela", "konto": "Kütus", "km": "24%"}])
    assert koondid == [("31.01.2025", "alexela", "Kütus", "24%", 30.3, 2),
                       ("28.02.2025", "alexela", "Kütus", "24%", 5.0, 1)]
    assert [x["n"] for x in jaanud] == ["=cmd"]
    buf = io.BytesIO()
    P.koosta_koondarved(koondid, jaanud, buf)
    buf.seek(0)
    wb = load_workbook(buf)
    assert wb["KOONDARVED"]["E2"].value == 30.3
    assert wb["JARELEJAANUD"]["B2"].data_type == "s"


def test_koondamine_esimene_reegel_voidab():
    B = [{"d": "2025-01-05", "n": "Circle K Alexela", "a": 10.0}]
    koondid, jaanud = P.arvuta_koondid(B, [{"term": "circle k", "konto": "A", "km": "24%"},
                                           {"term": "alexela", "konto": "B", "km": "24%"}])
    assert len(koondid) == 1 and koondid[0][1] == "circle k" and jaanud == []


@pytest.mark.parametrize("fn", ["loe_pank", "loe_programm", "loe_km_emta"])
def test_vale_fail_annab_reconcily_vea(write, fn):
    junk = write("junk.csv", "foo;bar\n1;2\n")
    with pytest.raises(P.ReconcilyError):
        getattr(P, fn)(junk)


def test_mitu_kontot_ilma_pangakontota(write):
    p = write("l.csv", "Konto kood;Konto nimetus;Kuupäev;Deebet;Kreedit\n"
                       "3000;Müügitulu;05.01.2025;;90,00\n5000;Kulu;05.01.2025;90,00;\n")
    with pytest.raises(P.ReconcilyError, match="pangakontot ei tuvastatud"):
        P.loe_programm(p)
    prog, _, _ = P.loe_programm(p, "5000")              # kasutaja määratud konto
    assert len(prog) == 1
