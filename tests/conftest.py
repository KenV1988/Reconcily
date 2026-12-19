import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

PANK_CSV = """Kliendi konto;Rea tüüp;Kuupäev;Saaja/Maksja;Selgitus;Summa;Valuuta;Deebet/Kreedit;Arhiveerimistunnus
EE1;20;05.01.2025;Klient OU;arve 1;100,00;EUR;K;A1
EE1;20;06.01.2025;Alexela AS;kytus;50,00;EUR;D;A2
EE1;20;07.01.2025;Tele2 Eesti AS;side;20,01;EUR;D;A3
EE1;20;09.01.2025;Uus OU;missing;77,00;EUR;D;A5
EE1;20;10.01.2025;USD pood;usd;10,00;USD;D;A6
"""

PEARAAMAT_CSV = """Kuupäev;Kande kirjeldus;Alus;Deebet;Kreedit;Saldo
Algsaldo;;;;;1000,00
05.01.2025;Klient OU laekumine;A;100,00;;1100,00
07.01.2025;Alexela kütus;B;;50,00;1050,00
07.01.2025;Tele2 Eesti side;C;;20,00;1030,00
15.01.2025;Fantoom kanne;D;;33,00;997,00
Lõppsaldo;;;;;997,00
"""

LAME_PEARAAMAT_CSV = """Konto kood;Konto nimetus;Kuupäev;Deebet;Kreedit
1010;Swedbank;05.01.2025;100,00;
3000;Müügitulu;05.01.2025;;100,00
5000;Kütus;06.01.2025;50,00;
1010;Swedbank;06.01.2025;;50,00
2000;Võlad tarnijatele;06.01.2025;;30,00
5100;Side;06.01.2025;30,00;
"""

KM_PEARAAMAT_CSV = """Kuupäev;Tüüp;Kirjeldus;Deebet;Kreedit
2025-01-15;Müügiarve;arve 1;;240,00
2025-01-20;Ostuarve;arve 2;40,00;
2025-02-10;Müügiarve;arve 3;;100,00
2025-02-20;Väljamakse;EMTA tasumine;200,00;
2025-03-05;Käsikanne;parandus jaanuar;10,00;
"""

EMTA_CSV = """Toimingu kp;Nõue;Summa muutus;Toimingu liigi nimi
20.02.2025;KMD/01.2025;200,00;Nõude lisamine
20.03.2025;KMD/02.2025;80,00;Nõude lisamine
05.04.2025;KMD/01.2025;-10,00;Nõude vähendamine
25.02.2025;KMD/01.2025;-200,00;Tasumine
"""


def _write(tmp_path, name, text):
    p = tmp_path / name
    p.write_text(text, encoding="utf-8")
    return str(p)


@pytest.fixture
def pank(tmp_path):
    return _write(tmp_path, "acme_pank_2025.csv", PANK_CSV)


@pytest.fixture
def pearaamat(tmp_path):
    return _write(tmp_path, "acme_pearaamat_2025.csv", PEARAAMAT_CSV)


@pytest.fixture
def lame_pearaamat(tmp_path):
    return _write(tmp_path, "ledger_2025.csv", LAME_PEARAAMAT_CSV)


@pytest.fixture
def km_pearaamat(tmp_path):
    return _write(tmp_path, "km_2025.csv", KM_PEARAAMAT_CSV)


@pytest.fixture
def emta(tmp_path):
    return _write(tmp_path, "emta_2025.csv", EMTA_CSV)


@pytest.fixture
def write(tmp_path):
    return lambda name, text: _write(tmp_path, name, text)
