import glob
import os
import subprocess
import sys
import tempfile

from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

from conftest import PANK_CSV, PEARAAMAT_CSV

JUUR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
APP = os.path.join(JUUR, "app.py")
CLI = os.path.join(JUUR, "pangavordlus_universaalne.py")


def _ajutisi():
    return set(glob.glob(os.path.join(tempfile.gettempdir(), "reconcily_*")))


def _kaivita(pank, pearaamat):
    at = AppTest.from_file(APP, default_timeout=30).run()
    fu = at.get("file_uploader")
    fu[0].upload("acme_pank_2025.csv", pank.encode("utf-8"), "text/csv")
    fu[1].upload("acme_pearaamat_2025.csv", pearaamat.encode("utf-8"), "text/csv")
    at.run()
    next(b for b in at.button if "Käivita" in b.label).click().run()
    return at


def test_app_laeb_vigadeta():
    at = AppTest.from_file(APP, default_timeout=30).run()
    assert not at.exception
    assert len(at.radio[0].options) == 4


def test_app_vordlus_ja_ajutised_failid_kustutatakse():
    enne = _ajutisi()
    at = _kaivita(PANK_CSV, PEARAAMAT_CSV)
    assert not at.exception and not at.error
    assert at.success[0].value == "Valmis — Acme 2025"
    assert [m.value for m in at.metric] == ["1", "1", "1"]
    assert _ajutisi() == enne


def test_app_vale_fail_naitab_veateadet():
    enne = _ajutisi()
    at = _kaivita("foo;bar\n1;2\n", PEARAAMAT_CSV)
    assert not at.exception
    assert len(at.error) == 1 and "ei leitud paiserida" in at.error[0].value
    assert not at.success
    assert _ajutisi() == enne


def test_app_hoiatab_lugemata_ridadest():
    at = _kaivita(PANK_CSV + "EE1;20;11.01.2025;Katkine;x;kümme;EUR;D;A9\n", PEARAAMAT_CSV)
    assert not at.exception and len(at.warning) == 1 and "1 rida" in at.warning[0].value


def _cli(*args, cwd):
    return subprocess.run([sys.executable, CLI, *args], cwd=cwd, capture_output=True, text=True)


def test_cli_vordlus(pank, pearaamat, tmp_path):
    r = _cli(pank, pearaamat, cwd=tmp_path)
    assert r.returncode == 0, r.stderr
    assert "Ettevõte: Acme   Aasta: 2025" in r.stdout
    wb = load_workbook(tmp_path / "Acme_vastavus_2025.xlsx")
    assert "KOKKUVÕTE" in wb.sheetnames


def test_cli_vead_annavad_nullist_erineva_koodi(write, pearaamat, tmp_path):
    junk = write("junk.csv", "foo;bar\n1;2\n")
    r = _cli(junk, pearaamat, cwd=tmp_path)
    assert r.returncode == 2 and r.stderr.startswith("Viga:") and "Traceback" not in r.stderr
    r = _cli("pole_olemas.csv", pearaamat, cwd=tmp_path)
    assert r.returncode == 2 and "faili ei leitud" in r.stderr


def test_app_kulude_koondamine():
    enne = _ajutisi()
    at = AppTest.from_file(APP, default_timeout=30).run()
    at.radio[0].set_value("Kulude koondamine (SmartAccounts)").run()
    fu = at.get("file_uploader")
    fu[0].upload("acme_pank_2025.csv", PANK_CSV.encode("utf-8"), "text/csv")
    fu[1].upload("acme_pearaamat_2025.csv", PEARAAMAT_CSV.encode("utf-8"), "text/csv")
    at.run()
    assert not at.exception and not at.error
    assert "2 kannet" in at.info[0].value            # Tele2 20,01 + Uus OU 77,00 sobitamata
    at.text_input(key="kk_term").set_value("tele2").run()
    next(b for b in at.button if "Lisa" in b.label).click().run()
    assert not at.exception
    assert [m.value for m in at.metric] == ["1", "20.01", "1"]
    next(b for b in at.button if "Kinnita" in b.label).click().run()
    assert not at.exception and "1 koondarvet" in at.success[0].value
    assert _ajutisi() == enne
