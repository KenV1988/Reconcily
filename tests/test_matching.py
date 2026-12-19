import pangavordlus_universaalne as P


def rec(date, d, amt, **kw):
    r = {"date": date, "dir": d, "amt": amt, "name": kw.get("name", ""),
         "kirjeldus": kw.get("kirjeldus", ""), "matched": False, "xref": False}
    return r


def test_tapne_vaste():
    b, p = [rec("2025-01-05", "IN", 100.0)], [rec("2025-01-05", "IN", 100.0)]
    P.sobita(b, p)
    assert b[0]["matched"] and p[0]["matched"]


def test_kuupaev_pluss_miinus_4_paeva():
    b, p = [rec("2025-01-05", "OUT", 50.0)], [rec("2025-01-09", "OUT", 50.0)]
    P.sobita(b, p)
    assert b[0]["matched"]
    b, p = [rec("2025-01-05", "OUT", 50.0)], [rec("2025-01-10", "OUT", 50.0)]
    P.sobita(b, p)
    assert not b[0]["matched"]


def test_nimega_kuni_35_paeva():
    b = [rec("2025-01-05", "OUT", 50.0, name="Alexela AS")]
    p = [rec("2025-02-01", "OUT", 50.0, kirjeldus="Alexela arve")]
    P.sobita(b, p)
    assert b[0]["matched"]


def test_suund_peab_klappima():
    b, p = [rec("2025-01-05", "IN", 100.0)], [rec("2025-01-05", "OUT", 100.0)]
    P.sobita(b, p)
    assert not b[0]["matched"]


def test_osamaksed_uks_pank_mitu_programmi():
    b = [rec("2025-01-05", "IN", 100.0)]
    p = [rec("2025-01-05", "IN", 60.0), rec("2025-01-05", "IN", 40.0), rec("2025-01-05", "IN", 7.0)]
    P.sobita(b, p)
    assert b[0]["matched"] and p[0]["matched"] and p[1]["matched"] and not p[2]["matched"]


def test_liitmakse_mitu_panka_uks_programm():
    b = [rec("2025-01-05", "OUT", 30.0), rec("2025-01-05", "OUT", 20.0)]
    p = [rec("2025-01-05", "OUT", 50.0)]
    P.sobita(b, p)
    assert all(x["matched"] for x in b) and p[0]["matched"]


def test_sendivahe_ristviide():
    b = [rec("2025-01-07", "OUT", 20.01, name="Tele2 Eesti AS")]
    p = [rec("2025-01-07", "OUT", 20.00, kirjeldus="Tele2 side")]
    P.sobita(b, p)
    P.leia_ristviited(b, p)
    assert not b[0]["matched"] and b[0]["xref"] and b[0]["xref_amt"] == 20.0
