# Reconcily — raamatupidamise võrdlustööriist

Väike tööriist raamatupidajale. Töötab **ainult sinu arvutis**: andmeid ei saadeta kuhugi.
*(English summary below.)*

## Mida see teeb
| Funktsioon | Sisend | Väljund (Excel) |
|---|---|---|
| Panga ja pearaamatu võrdlus | pangaväljavõte + pearaamat | pangas olemas / programmist puudu, ainult programmis, sendivahega vasted, kategooriad, lugemata read |
| Bilanss ja kasumiaruanne | pearaamat kõigi kontodega | kasumiaruanne, bilanss, proovibilanss (deebet − kreedit kontroll) |
| Käibemaks: programm vs EMTA | käibemaksukonto pearaamat + EMTA toimingute fail | parandused aasta kaupa, ebakõlad perioodide kaupa |
| Kulude koondamine (ainult veebiliides) | pangaväljavõte + pearaamat | kuukoondarved otsingusõna järgi + järelejäänud üksikud kulud |

Failivormingud: `.csv`, `.xlsx`, `.xls`. Veerud tuvastatakse päise nime järgi (eesti ja inglise keeles).

## Paigaldus ja käivitamine
Testitud: Python 3.13.

**Kõige lihtsam:** Windowsis topeltklõpsa failil `start.bat` (macOS/Linux/WSL: `./start.sh`).
Esimesel korral loob see keskkonna ja paigaldab vajaliku, seejärel avab rakenduse brauseris.

Käsitsi:
```bash
python -m venv .venv
.venv\Scripts\activate          # Windows   (macOS/Linux: source .venv/bin/activate)
pip install -r requirements.txt
streamlit run app.py            # avaneb http://localhost:8501
```
Käsurealt (ilma veebiliideseta):
```bash
python pangavordlus_universaalne.py PANK.csv PEARAAMAT.csv [VALJUND.xlsx]
python pangavordlus_universaalne.py aruanne PEARAAMAT.csv [VALJUND.xlsx]
python pangavordlus_universaalne.py kaibemaks KM_PEARAAMAT.csv EMTA.csv [VALJUND.xlsx]
```
Vea korral on väljumiskood 2 ja veateade algab sõnaga `Viga:`.

## Privaatsus ja piirangud
- **Ainult kohalik kasutus.** `.streamlit/config.toml` seob rakenduse aadressile `localhost` ja lülitab välja
  Streamliti kasutusstatistika. Ära pane seda avalikku serverisse: sisselogimist ei ole.
- Üleslaaditud failid kirjutatakse ajutisse kausta ja kustutatakse kohe pärast lugemist. Aruanne koostatakse mälus.
- `.gitignore` välistab `.csv`/`.xlsx`/`.xls` failid, et kliendiandmed kogemata GitHubi ei satuks.
- Võrdlusvaluuta on EUR; muu valuuta read jäetakse välja.
- Kuupäevad loetakse kujul PP.KK.AAAA või AAAA-KK-PP (USA kuju KK/PP/AAAA loetaks valesti).
- Read, mis näevad välja nagu kanded, kuid mida ei õnnestu lugeda, kuvatakse lehel **⑤ VAHELE_JAETUD**.
  Negatiivse summaga pearaamatu read (stornod) võrdluses ei osale ja on samuti seal kirjas.
- Bilansis on omakapital **tuletatud** (varad − kohustused). Kontod liigitatakse koodi esimese numbri järgi:
  1 = varad, 2 = kohustused, 3 = tulud, 4–9 = kulud. Kui sinu kontoplaan erineb, on aruanne vale.
- Tulemus on abivahend, mitte ametlik aruanne. Kontrolli alati üle.

## Testid
```bash
pip install -r requirements-dev.txt
python -m pytest -q
python -m pyflakes app.py pangavordlus_universaalne.py tests
```
Testandmed on väljamõeldud. Päris pankade eksportfailidega automaatteste ei ole.

## Litsents
TODO (Ken): litsents on valimata. Repo on avalik, kuid ilma litsentsita ei ole teistel õigust koodi kasutada.

---

## English summary
Reconcily is a small accounting helper for Estonian bookkeeping. It runs **only on your own computer**.
The interface and reports are in Estonian.

- **Bank vs general ledger reconciliation** → Excel report of entries missing from the ledger, entries only in
  the ledger, probable matches with a small amount difference, and rows that could not be read.
- **Balance sheet, income statement and trial balance** from a full ledger export.
- **VAT check**: ledger VAT account vs the Estonian Tax and Customs Board (EMTA) transactions file.
- **Expense grouping** into monthly summary invoices by search term (web interface only).

Run: double-click `start.bat` on Windows (`./start.sh` elsewhere), or `pip install -r requirements.txt`,
then `streamlit run app.py`. Tests: `python -m pytest -q`.
The app binds to `localhost`, has no login and must not be hosted publicly. Uploaded files are deleted right
after they are read. Results are an aid for the bookkeeper, not an official statement. License: not chosen yet.
