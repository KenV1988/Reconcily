"""
Panga ja pearaamatu vastavusse viimine — UNIVERSAALNE versioon
==============================================================
Mida see teeb:
  - Loeb sisse panga väljavõtte JA pearaamatu — nii .csv kui .xlsx failist
  - Tuvastab veerud PÄISE NIME järgi (töötab eri pankade vormingutega)
  - Viib kanded kokku (kuupäev + summa + suund; ka osamaksed ja sendivahed)
  - Koostab Exceli aruande: mis on PANGAS aga PROGRAMMIST puudu,
    mis on PROGRAMMIS aga PANGAS pole, ja tõenäolised sendivahega vasted
  - Loeb algsaldo ja lõppsaldo automaatselt pearaamatust
  - Teeb sisemise kontrolli, et kõik klapib sendini

Kasutamine (käsureal selles kaustas, kus failid on):
    python pangavordlus_universaalne.py PANK.csv PROGRAMM.csv
    python pangavordlus_universaalne.py pank.xlsx programm.xlsx VALJUND.xlsx
Kui faile ei anta, kasutatakse all SEADISTUSes määratud vaikenimesid.
"""

import sys, os, csv, re, io, itertools
from collections import defaultdict
from datetime import date
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ===========================================================================
#  SEADISTUS  —  muuda siin enne käivitamist
# ===========================================================================
ETTEVOTE = ""                                  # jäta TÜHJAKS -> tuvastatakse failinimest
                                               #   nt backdek_statement.csv -> "Backdek"
AASTA    = ""                                  # jäta TÜHJAKS -> tuvastatakse failinimest
                                               #   nt ..._2025.csv -> "2025" (muidu jooksev aasta)
KONTO    = "Arveldusarve pangas"               # pearaamatu konto kirjeldus (ainult info)
VALUUTA  = "EUR"                               # võrdlusvaluuta; muu valuuta read jäetakse välja

# Kui pearaamat sisaldab MITUT kontot (kulud, käibemaks, võlad jne), siis võrdluseks
# kasutatakse AINULT pangakontot. Märgi siia panga konto KOOD (nt "1010") VÕI nime osa
# (nt "Swedbank"). Jäta tühjaks -> tuvastatakse automaatselt panga-/arvelduskonto nime järgi.
PEARAAMATU_KONTO = ""

# Suunakokkulepe — TAVALISELT EI PEA MUUTMA.
#  Pangaväljavõttes:  Deebet (D) = raha VÄLJA,  Kreedit (C) = raha SISSE
#  Pearaamatus (varakonto): Deebet = raha SISSE, Kreedit = raha VÄLJA
PANGA_DEEBET_ON   = "OUT"     # mida pangas "Deebet/D" tähendab: OUT (väljaminek)
RAAMATU_DEEBET_ON = "IN"      # mida pearaamatus "Deebet" tähendab: IN (laekumine)

# Vaikefailinimed, kui käsureal midagi ei anta
VAIKE_PANK     = "pank.csv"
VAIKE_PROGRAMM = "programm.csv"
VAIKE_EMTA     = "emta.csv"        # käibemaksu-võrdluse jaoks: EMTA toimingute fail
# ===========================================================================


class ReconcilyError(Exception):
    """Kasutajale näidatav viga (vale fail, puuduv päis jms).
    Veebiliides ja käsurida püüavad selle kinni ja näitavad sõnumit."""


# ---------------------------------------------------------------------------
# 1) ABIFUNKTSIOONID
# ---------------------------------------------------------------------------
def num_voi_none(s):
    """Nagu num(), aga tagastab None, kui tekst EI ole arv (tühi tekst -> 0.0)."""
    s = str(s).strip().replace('\xa0', '').replace(' ', '')
    if not s:
        return 0.0
    if ',' in s and '.' in s:
        if s.rfind(',') > s.rfind('.'):     # viimane on kümnenderaldaja
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '')
    elif ',' in s:
        s = s.replace(',', '.')
    try:
        return round(float(s), 2)
    except ValueError:
        return None


def num(s):
    """Teisendab teksti numbriks. Saab hakkama nii komaga (-3000,00) kui
    punktiga (3000.00) ja tuhandeeraldajatega (1 234,56 / 1,234.56).
    Loetamatu tekst -> 0.0 (lugejad märgivad sellised read vahele jäetuks)."""
    v = num_voi_none(s)
    return 0.0 if v is None else v


def tx(cell):
    """Kasutaja failist pärit tekstilahter: '='-ga algav väärtus jääb TEKSTIKS,
    mitte ei muutu Exceli valemiks (valemisüsti kaitse)."""
    if cell.data_type == 'f':
        cell.data_type = 's'
    return cell


def _vahele(vahele, allikas, rida, pohjus, r):
    if vahele is not None:
        sisu = ' | '.join(str(c).strip() for c in r if str(c).strip())
        vahele.append({'allikas': allikas, 'rida': rida, 'pohjus': pohjus, 'sisu': sisu[:200]})


def parse_date(s):
    """Tunneb ära mitu kuupäevavormingut ja tagastab ISO 'AAAA-KK-PP'.
    Tagastab None, kui tekst pole kuupäev."""
    s = str(s).strip()
    if not s:
        return None
    s = s.split(' ')[0].split('T')[0]          # eemalda kellaaeg (xlsx datetime)
    for sep in ('-', '.', '/'):
        if sep in s:
            p = s.split(sep)
            if len(p) == 3:
                if len(p[0]) == 4:             # AAAA-KK-PP
                    y, m, d = p
                else:                          # PP-KK-AAAA (Eesti/EL)
                    d, m, y = p
                try:
                    return f'{int(y):04d}-{int(m):02d}-{int(d):02d}'
                except ValueError:
                    return None
    return None


def d2(s):
    y, m, d = map(int, s.split('-'))
    return date(y, m, d)


def ddmmyyyy(s):
    y, m, d = s.split('-')
    return f'{d}.{m}.{y}'


def kindel_summa(col, first, last):
    """SUM-valem, mis ei anna viga ka tühja nimekirja korral (tagastab 0)."""
    return f'=SUM({col}{first}:{col}{last})' if last >= first else 0


def slug(s):
    return re.sub(r'[^\w]+', '_', s, flags=re.UNICODE).strip('_') or 'aruanne'


# Geneerilised sõnad, mis EI ole ettevõtte nimi (failinime esimese sõnana)
GENEERILISED = {'pank', 'bank', 'statement', 'vvljavte', 'valjavote', 'väljavõte',
                'programm', 'program', 'pearaamat', 'ledger', 'export', 'eksport',
                'konto', 'account', 'arveldus', 'raamat'}


def tuvasta_ettevote(*paths):
    """Tuletab ettevõtte nime failinime esimesest sõnast.
    Nt 'backdek_statement.csv' -> 'Backdek', 'light24_pank_2025.csv' -> 'Light24'."""
    for p in paths:
        base = os.path.basename(p).rsplit('.', 1)[0]
        token = re.split(r'[ _\-.]', base)[0]
        if token and token.lower() not in GENEERILISED:
            return token[:1].upper() + token[1:]
    return 'Ettevõtte nimi'


def tuvasta_aasta(*paths):
    """Otsib failinimest 4-kohalise aasta (20xx). Kui ei leia, tagastab jooksva aasta."""
    for p in paths:
        m = re.search(r'(20\d{2})', os.path.basename(p))
        if m:
            return m.group(1)
    return str(date.today().year)


def leia(headers, *keywords):
    """Tagastab esimese veeru indeksi, mille päis sisaldab mõnda märksõna.
    Märksõnad eelistusjärjekorras (kõige täpsem esimesena)."""
    low = [str(h).lower().strip() for h in headers]
    for kw in keywords:
        for i, h in enumerate(low):
            if kw in h:
                return i
    return None


def esimene_arv(rida):
    """Esimene arvuks teisendatav (nullist erinev) väärtus reas."""
    for c in rida:
        v = num(c)
        if v != 0.0:
            return v
    return 0.0


# Sõnad, mida nime võrdlemisel ignoreerime (õigusvormid jms)
STOP = {'as', 'ou', 'oü', 'mtü', 'mtu', 'sa', 'sp', 'zoo', 'z', 'o', 'o.o.',
        'the', 'ltd', 'limited', 'co', 'sia', 'of', 'and', 'srl', 'oy', 'ab'}

# Märksõnad pangakonto äratundmiseks pearaamatus (kui failis on mitu kontot)
PANGA_KONTO_MARKSONAD = ('swedbank', 'seb', 'lhv', 'coop', 'luminor', 'revolut',
                         'wise', 'citadele', 'arveldusarve', 'arvelduskonto',
                         'pangakonto', 'pank', 'bank')


def toks(s):
    s = str(s).lower()
    s = re.sub(r'[^a-zõäöü0-9 ]', ' ', s)
    return {t for t in s.split() if len(t) > 2 and t not in STOP}


# ---------------------------------------------------------------------------
# 2) FAILIDE SISSELUGEMINE
# ---------------------------------------------------------------------------
def ava_tabel(path):
    """Universaalne lugeja: tagastab read (list of list of str).
    Toetab .xlsx/.xlsm, päris vana .xls (BIFF) ja valesti nimetatud faile, ning .csv.
    CSV puhul tuvastab kodeeringu ja eraldaja ise."""
    ext = path.lower().rsplit('.', 1)[-1] if '.' in path else ''
    if ext in ('xlsx', 'xlsm', 'xls'):
        data = open(path, 'rb').read()
        if data[:2] == b'PK':                      # tegelikult xlsx (zip), ka kui laiend .xls
            wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
            ws = wb.active
            return [['' if c is None else str(c) for c in r]
                    for r in ws.iter_rows(values_only=True)]
        # päris vana .xls (OLE2) -> xlrd
        try:
            import xlrd
        except ImportError:
            raise ReconcilyError("Vana .xls lugemiseks paigalda: pip install xlrd  "
                             "(või salvesta fail Excelis .xlsx kujul).")
        wb = xlrd.open_workbook(file_contents=data)
        ws = wb.sheet_by_index(0)
        out = []
        for i in range(ws.nrows):
            out.append([('' if ws.cell_value(i, j) in (None,) else str(ws.cell_value(i, j)))
                        for j in range(ws.ncols)])
        return out
    # --- CSV ---
    raw = open(path, 'rb').read()
    text = None
    for enc in ('utf-8-sig', 'cp1252', 'utf-8', 'iso-8859-1'):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw.decode('utf-8', errors='replace')
    first = next((ln for ln in text.splitlines() if ln.strip()), '')
    delim = max([';', ',', '\t'], key=lambda d: first.count(d))
    return list(csv.reader(io.StringIO(text), delimiter=delim))


def loe_pank(path, vahele=None):
    """Loeb panga väljavõtte ükskõik millisest pangast (päise nime järgi).
    D = raha välja, C = raha sisse (vt SEADISTUS). Muu valuuta read jäetakse välja.
    vahele: valikuline list, kuhu lisatakse kande moodi read, mida ei õnnestunud lugeda."""
    rows = ava_tabel(path)
    H, start = None, 0
    for i, r in enumerate(rows[:30]):
        low = [str(c).lower() for c in r]
        on_kuup = any('kuup' in c or 'date' in c or 'päev' in c for c in low)
        on_summa = any(k in c for c in low for k in
                       ('summa', 'amount', 'sum', 'deebet', 'debit', 'kreedit', 'credit'))
        if on_kuup and on_summa:
            H, start = r, i + 1
            break
    if H is None:
        raise ReconcilyError(f"Pangafailist '{path}' ei leitud paiserida (kuupaev + summa).")

    c_date = leia(H, 'makse kuup', 'tehingu kuup', 'value date', 'kuup', 'date', 'päev')
    c_flag = leia(H, 'd/c', 'deebet/kreedit')
    c_sum  = leia(H, 'summa', 'amount', 'sum')
    c_deb  = leia(H, 'deebet', 'debit', 'väljaminek', 'withdrawal')
    c_kre  = leia(H, 'kreedit', 'credit', 'laekumine', 'deposit')
    c_name = leia(H, 'saaja/maksja nimi', 'saaja nimi', 'maksja nimi', 'saaja',
                  'maksja', 'nimi', 'name', 'beneficiary', 'counterparty')
    c_expl = leia(H, 'makse selgitus', 'selgitus', 'kirjeldus', 'details',
                  'description', 'explanation', 'payment reference')
    c_arh  = leia(H, 'arhiv', 'archive', 'reference id')
    c_dok  = leia(H, 'dok', 'document')
    c_cur  = leia(H, 'valuuta', 'currency')

    def g(r, idx):
        return r[idx].strip() if idx is not None and idx < len(r) else ''

    # Veerud, kust summa tegelikult loetakse (sama valik mis allpool suuna määramisel)
    if c_flag is not None and c_sum is not None:
        summa_veerud = [c_sum]
    elif c_deb is not None and c_kre is not None and c_deb != c_kre:
        summa_veerud = [c_deb, c_kre]
    else:
        summa_veerud = [c for c in (c_sum,) if c is not None]

    out = []
    for i, r in enumerate(rows[start:], start=start + 1):
        ds = parse_date(g(r, c_date))
        if not ds:
            if g(r, c_date) and any(num_voi_none(g(r, c)) for c in summa_veerud):
                _vahele(vahele, 'Pank', i, 'kuupäev loetamatu', r)
            continue
        if c_cur is not None and g(r, c_cur) and g(r, c_cur).upper() != VALUUTA.upper():
            continue
        # --- suuna ja summa määramine ---
        direction = amt = None
        if c_flag is not None and c_sum is not None:                 # lipp + summa (nt Swedbank)
            flag = g(r, c_flag).upper()
            if flag.startswith('D'):
                direction = PANGA_DEEBET_ON
            elif flag.startswith('C') or flag.startswith('K'):
                direction = 'IN' if PANGA_DEEBET_ON == 'OUT' else 'OUT'
            amt = abs(num(g(r, c_sum)))
        elif c_deb is not None and c_kre is not None and c_deb != c_kre:   # eraldi veerud
            deb, kre = num(g(r, c_deb)), num(g(r, c_kre))
            if deb:
                direction, amt = PANGA_DEEBET_ON, abs(deb)
            elif kre:
                direction, amt = ('IN' if PANGA_DEEBET_ON == 'OUT' else 'OUT'), abs(kre)
        elif c_sum is not None:                                       # üks märgiga summa
            v = num(g(r, c_sum))
            direction = 'OUT' if v < 0 else 'IN'
            amt = abs(v)
        if not direction or not amt:
            if any(num_voi_none(g(r, c)) is None for c in summa_veerud):
                _vahele(vahele, 'Pank', i, 'summa loetamatu', r)
            elif amt and not direction:
                _vahele(vahele, 'Pank', i, 'suund (D/C) tundmatu', r)
            continue
        out.append({
            'src_row': i, 'date': ds, 'dir': direction, 'amt': amt,
            'name': g(r, c_name), 'expl': g(r, c_expl),
            'arh': g(r, c_arh), 'dok': g(r, c_dok),
            'matched': False, 'xref': False,
        })
    return out


def loe_programm(path, pearaamatu_konto=None, vahele=None):
    """Loeb pearaamatu (päise nime järgi). Varakonto: Deebet = sisse, Kreedit = välja.
    Tagastab (kanded, algsaldo, lõppsaldo)."""
    rows = ava_tabel(path)
    H, start = None, 0
    for i, r in enumerate(rows[:40]):
        low = [str(c).lower() for c in r]
        if any('kuup' in c or 'date' in c for c in low) and \
           any('deebet' in c or 'debit' in c for c in low):
            H, start = r, i + 1
            break
    if H is None:
        raise ReconcilyError(f"Pearaamatust '{path}' ei leitud paiserida (kuupaev + deebet).")

    c_date  = leia(H, 'kuup', 'date')
    c_deb   = leia(H, 'deebet', 'debit')
    c_kre   = leia(H, 'kreedit', 'credit')
    c_desc  = leia(H, 'kande kirjeldus', 'kirjeldus', 'selgitus', 'description')
    c_alus  = leia(H, 'alus', 'tõend', 'dokument', 'dok')
    c_saldo = leia(H, 'saldo', 'balance')
    c_kood  = leia(H, 'konto kood', 'konto kod', 'account code', 'konto nr', 'kontonr')
    c_knimi = leia(H, 'konto nimetus', 'konto nimi', 'account name')

    def g(r, idx):
        return r[idx].strip() if idx is not None and idx < len(r) else ''

    # --- Kui failis on mitu kontot, vali AINULT pangakonto ---
    valitud_konto = None
    if c_kood is not None or c_knimi is not None:
        kontod = {}  # (kood, nimi) -> ridade arv
        for r in rows[start:]:
            kood, knimi = g(r, c_kood), g(r, c_knimi)
            if kood or knimi:
                kontod[(kood, knimi)] = kontod.get((kood, knimi), 0) + 1
        if len(kontod) > 1:
            soov = (PEARAAMATU_KONTO if pearaamatu_konto is None else pearaamatu_konto).strip().lower()
            kandidaadid = []
            if soov:                                   # kasutaja määras koodi/nime
                kandidaadid = [k for k in kontod
                               if soov == k[0].lower() or soov in k[1].lower()]
            if not kandidaadid:                        # automaatne: panga märksõnade järgi
                kandidaadid = [k for k in kontod
                               if any(m in k[1].lower() for m in PANGA_KONTO_MARKSONAD)]
            if len(kandidaadid) >= 1:
                valitud_konto = max(kandidaadid, key=lambda k: kontod[k])
            else:
                raise ReconcilyError(
                    "Pearaamatus on mitu kontot, aga pangakontot ei tuvastatud. "
                    "Sisesta pangakonto kood või nimi (nt \"1010\" või \"Swedbank\"). "
                    "Leitud kontod: " + ", ".join(f'{k[0]} {k[1]}' for k in kontod))

    out = []
    algsaldo = loppsaldo_expl = None
    last_saldo = 0.0
    for i, r in enumerate(rows[start:], start=start + 1):
        first = (str(r[0]).strip().lower() if r else '')
        if first.startswith('algsaldo'):
            algsaldo = esimene_arv(r); continue
        if first.startswith('lõppsaldo') or first.startswith('loppsaldo'):
            loppsaldo_expl = esimene_arv(r); continue
        if first.startswith('kokku') or 'käibed' in first or 'kaibed' in first:
            continue
        if valitud_konto is not None and (g(r, c_kood), g(r, c_knimi)) != valitud_konto:
            continue                                   # jäta muud kontod vahele
        ds = parse_date(g(r, c_date))
        if not ds:
            if g(r, c_date) and (num_voi_none(g(r, c_deb)) or num_voi_none(g(r, c_kre))):
                _vahele(vahele, 'Pearaamat', i, 'kuupäev loetamatu', r)
            continue
        deb = num(g(r, c_deb)) if g(r, c_deb) else 0.0
        kre = num(g(r, c_kre)) if g(r, c_kre) else 0.0
        if deb > 0:
            direction, amt = RAAMATU_DEEBET_ON, deb
        elif kre > 0:
            direction, amt = ('OUT' if RAAMATU_DEEBET_ON == 'IN' else 'IN'), kre
        else:
            if num_voi_none(g(r, c_deb)) is None or num_voi_none(g(r, c_kre)) is None:
                _vahele(vahele, 'Pearaamat', i, 'summa loetamatu', r)
            elif deb < 0 or kre < 0:
                _vahele(vahele, 'Pearaamat', i, 'negatiivne summa (storno?) — ei võrrelda', r)
            continue
        if g(r, c_saldo):
            last_saldo = num(g(r, c_saldo))
        out.append({
            'src_row': i, 'date': ds, 'dir': direction, 'amt': amt,
            'alus': g(r, c_alus), 'kirjeldus': g(r, c_desc),
            'matched': False, 'xref': False,
        })
    algsaldo = algsaldo if algsaldo is not None else 0.0
    loppsaldo = loppsaldo_expl if loppsaldo_expl is not None else last_saldo
    if valitud_konto is not None:
        print(f'Pearaamatust kasutati ainult kontot: {valitud_konto[0]} {valitud_konto[1]}')
    return out, algsaldo, loppsaldo


# ---------------------------------------------------------------------------
# 3) SOBITAMINE (mitu sammu)
# ---------------------------------------------------------------------------
def sobita(bank, prog):
    # Samm 1: täpne kuupäev + suund + summa
    idx = defaultdict(list)
    for p in prog:
        idx[(p['date'], p['dir'], p['amt'])].append(p)
    for b in bank:
        for p in idx[(b['date'], b['dir'], b['amt'])]:
            if not p['matched']:
                b['matched'] = p['matched'] = True
                break

    # Samm 2: summa + suund, kuupäev ±4 päeva
    by_da = defaultdict(list)
    for p in prog:
        if not p['matched']:
            by_da[(p['dir'], p['amt'])].append(p)
    for b in bank:
        if b['matched']:
            continue
        cands = [p for p in by_da[(b['dir'], b['amt'])] if not p['matched']]
        if not cands:
            continue
        cands.sort(key=lambda p: abs((d2(p['date']) - d2(b['date'])).days))
        if abs((d2(cands[0]['date']) - d2(b['date'])).days) <= 4:
            b['matched'] = cands[0]['matched'] = True

    # Samm 2b: sama summa + nimi klapib, kuupäev ±35 päeva
    by_da = defaultdict(list)
    for p in prog:
        if not p['matched']:
            by_da[(p['dir'], p['amt'])].append(p)
    for b in bank:
        if b['matched']:
            continue
        bt = toks(b['name'])
        cands = [p for p in by_da[(b['dir'], b['amt'])]
                 if not p['matched'] and (bt & toks(p['kirjeldus']))]
        if not cands:
            continue
        cands.sort(key=lambda p: abs((d2(p['date']) - d2(b['date'])).days))
        if abs((d2(cands[0]['date']) - d2(b['date'])).days) <= 35:
            b['matched'] = cands[0]['matched'] = True

    # Samm 3: osamaksed — 1 pangakanne = mitu programmikannet (sama päev+suund)
    pg = defaultdict(list)
    for p in prog:
        if not p['matched']:
            pg[(p['date'], p['dir'])].append(p)
    for b in bank:
        if b['matched']:
            continue
        grp = [p for p in pg[(b['date'], b['dir'])] if not p['matched']]
        if 2 <= len(grp) <= 12:
            found = None
            for r in range(2, len(grp) + 1):
                for combo in itertools.combinations(grp, r):
                    if abs(sum(c['amt'] for c in combo) - b['amt']) < 0.005:
                        found = combo
                        break
                if found:
                    break
            if found:
                b['matched'] = True
                for c in found:
                    c['matched'] = True

    # Samm 3b: liitmakse — mitu pangakannet = 1 programmikanne
    bg = defaultdict(list)
    for b in bank:
        if not b['matched']:
            bg[(b['date'], b['dir'])].append(b)
    for p in prog:
        if p['matched']:
            continue
        grp = [b for b in bg[(p['date'], p['dir'])] if not b['matched']]
        if 2 <= len(grp) <= 12:
            found = None
            for r in range(2, len(grp) + 1):
                for combo in itertools.combinations(grp, r):
                    if abs(sum(c['amt'] for c in combo) - p['amt']) < 0.005:
                        found = combo
                        break
                if found:
                    break
            if found:
                p['matched'] = True
                for c in found:
                    c['matched'] = True


def leia_ristviited(bank, prog):
    """Märgistab tõenäolised vasted: sama suund + nimi klapib + summa ±1 EUR/1% + ±35 päeva."""
    ub = [b for b in bank if not b['matched']]
    up = [p for p in prog if not p['matched']]
    used = set()
    for b in ub:
        bt = toks(b['name'])
        best, bestkey = None, None
        for p in up:
            if id(p) in used or p['dir'] != b['dir']:
                continue
            if not (bt & toks(p['kirjeldus'])):
                continue
            dd = abs((d2(p['date']) - d2(b['date'])).days)
            if dd > 35:
                continue
            adiff = abs(p['amt'] - b['amt'])
            if adiff > max(1.00, 0.01 * b['amt']):
                continue
            key = (adiff, dd)
            if best is None or key < bestkey:
                best, bestkey = p, key
        if best is not None:
            used.add(id(best))
            b['xref'] = best['xref'] = True
            b['xref_amt'] = best['amt']


# ---------------------------------------------------------------------------
# 4) EXCELI KOOSTAMINE
# ---------------------------------------------------------------------------
FONT = 'Arial'
HFILL = PatternFill('solid', start_color='1F4E78')
HFONT = Font(name=FONT, bold=True, color='FFFFFF', size=10)
TITLE = Font(name=FONT, bold=True, size=14, color='1F4E78')
SUB = Font(name=FONT, italic=True, size=9, color='595959')
BOLD = Font(name=FONT, bold=True, size=10)
NORM = Font(name=FONT, size=10)
GREEN = Font(name=FONT, size=10, color='006100')
RED = Font(name=FONT, size=10, color='9C0006')
INFILL = PatternFill('solid', start_color='E2EFDA')
OUTFILL = PatternFill('solid', start_color='FCE4D6')
YEL = PatternFill('solid', start_color='FFF2CC')
thin = Side(style='thin', color='BFBFBF')
BORD = Border(left=thin, right=thin, top=thin, bottom=thin)
EUR = '#,##0.00;[Red](#,##0.00);"-"'


def koosta_excel(bank, prog, algsaldo, loppsaldo, valjund, ettevote=None, aasta=None, vahele=None):
    ettevote = ettevote or ETTEVOTE or 'Ettevõtte nimi'
    aasta = aasta or AASTA or str(date.today().year)
    miss_bank = sorted([b for b in bank if not b['matched'] and not b['xref']], key=lambda x: x['date'])
    only_prog = sorted([p for p in prog if not p['matched'] and not p['xref']], key=lambda x: x['date'])
    xref = sorted([b for b in bank if not b['matched'] and b['xref']], key=lambda x: x['date'])

    wb = Workbook()
    # --- KOKKUVÕTE ---
    ws = wb.active
    ws.title = 'KOKKUVÕTE'
    ws.sheet_view.showGridLines = False
    ws['A1'] = f'{ettevote} — Panga ja pearaamatu vastavusse viimine {aasta}'; ws['A1'].font = TITLE
    ws['A2'] = f'Konto {KONTO}. Panga andmed = tõene alus.'; ws['A2'].font = SUB
    ws['A3'] = f'Muus valuutas kui {VALUUTA} read on võrdlusest välja jäetud.'; ws['A3'].font = SUB

    bank_in = sum(b['amt'] for b in bank if b['dir'] == 'IN')
    bank_out = sum(b['amt'] for b in bank if b['dir'] == 'OUT')
    prog_in = sum(p['amt'] for p in prog if p['dir'] == 'IN')
    prog_out = sum(p['amt'] for p in prog if p['dir'] == 'OUT')

    r = 5
    ws.cell(r, 1, '1. Lähteandmete kontroll').font = Font(name=FONT, bold=True, size=11, color='1F4E78'); r += 1
    for i, h in enumerate(['', 'Kanded', 'Deebet / Laekumine', 'Kreedit / Väljaminek']):
        c = ws.cell(r, i + 1, h); c.font = HFONT; c.fill = HFILL; c.alignment = Alignment(horizontal='center', wrap_text=True)
    r += 1
    start = r
    for label, n, din, dout in [('Pank', len(bank), bank_in, bank_out),
                                 ('Pearaamat', len(prog), prog_in, prog_out)]:
        ws.cell(r, 1, label).font = NORM; ws.cell(r, 2, n).font = NORM
        ws.cell(r, 3, round(din, 2)).font = NORM; ws.cell(r, 3).number_format = EUR
        ws.cell(r, 4, round(dout, 2)).font = NORM; ws.cell(r, 4).number_format = EUR
        r += 1
    vahe_row = r
    ws.cell(r, 1, 'VAHE (pank − programm)').font = BOLD
    ws.cell(r, 3, f'=C{start}-C{start+1}').font = BOLD; ws.cell(r, 3).number_format = EUR; ws.cell(r, 3).fill = YEL
    ws.cell(r, 4, f'=D{start}-D{start+1}').font = BOLD; ws.cell(r, 4).number_format = EUR; ws.cell(r, 4).fill = YEL
    r += 2

    ws.cell(r, 1, '2. Saldode kontroll').font = Font(name=FONT, bold=True, size=11, color='1F4E78'); r += 1
    ws.cell(r, 1, 'Panga netomuutus (sisse − välja)').font = NORM
    ws.cell(r, 3, f'=C{start}-D{start}').font = NORM; ws.cell(r, 3).number_format = EUR
    r += 1
    ws.cell(r, 1, 'Programmi netomuutus (sisse − välja)').font = NORM
    ws.cell(r, 3, f'=C{start+1}-D{start+1}').font = NORM; ws.cell(r, 3).number_format = EUR
    r += 1
    ws.cell(r, 1, 'Saldode vahe (pank − programm)').font = BOLD
    ws.cell(r, 3, f'=C{vahe_row}-D{vahe_row}').font = BOLD; ws.cell(r, 3).number_format = EUR; ws.cell(r, 3).fill = YEL
    r += 1
    if algsaldo or loppsaldo:
        ws.cell(r, 1, '(info) Pearaamatu algsaldo / lõppsaldo').font = SUB
        ws.cell(r, 3, round(algsaldo, 2)).font = NORM; ws.cell(r, 3).number_format = EUR
        ws.cell(r, 4, round(loppsaldo, 2)).font = NORM; ws.cell(r, 4).number_format = EUR
    else:
        ws.cell(r, 1, '(Pearaamatus puudus saldo-info — vahe arvutatud käivete põhjal)').font = SUB
    r += 2

    ws.cell(r, 1, '3. Vastavusse viimise tulemus').font = Font(name=FONT, bold=True, size=11, color='1F4E78'); r += 1
    for i, h in enumerate(['Kategooria', 'Kanded', 'Laekumine IN', 'Väljaminek OUT', 'Netomõju saldole']):
        c = ws.cell(r, i + 1, h); c.font = HFONT; c.fill = HFILL; c.alignment = Alignment(horizontal='center', wrap_text=True)
    r += 1
    mi = sum(b['amt'] for b in miss_bank if b['dir'] == 'IN'); mo = sum(b['amt'] for b in miss_bank if b['dir'] == 'OUT')
    oi = sum(p['amt'] for p in only_prog if p['dir'] == 'IN'); oo = sum(p['amt'] for p in only_prog if p['dir'] == 'OUT')
    rstart = r
    rows3 = [('① PANGAS olemas, PROGRAMMIST puudu (lisa programmi)', len(miss_bank), round(mi, 2), round(mo, 2)),
             ('② PROGRAMMIS olemas, PANGAS pole (kontrolli)', len(only_prog), round(oi, 2), round(oo, 2)),
             ('③ Tõenäolised vasted — sendivahe (kontrolli)', len(xref), None, None)]
    for label, n, din, dout in rows3:
        ws.cell(r, 1, label).font = NORM; ws.cell(r, 2, n).font = NORM
        if din is not None:
            ws.cell(r, 3, din).font = NORM; ws.cell(r, 3).number_format = EUR
            ws.cell(r, 4, dout).font = NORM; ws.cell(r, 4).number_format = EUR
            ws.cell(r, 5, f'=C{r}-D{r}').font = NORM; ws.cell(r, 5).number_format = EUR
        else:
            ws.cell(r, 5, f"='③ TÕENÄOLISED_VASTED'!H{4 + len(xref) + 1}").font = NORM; ws.cell(r, 5).number_format = EUR
        r += 1
    ws.cell(r, 1, 'KONTROLL: ① − ② + ③ peab = saldode vahe').font = BOLD
    ws.cell(r, 5, f'=E{rstart}-E{rstart+1}+E{rstart+2}').font = BOLD; ws.cell(r, 5).number_format = EUR; ws.cell(r, 5).fill = YEL
    if vahele:
        r += 2
        ws.cell(r, 1, 'TÄHELEPANU: lugemata jäänud ridu (vt leht ⑤ VAHELE_JAETUD)').font = RED
        ws.cell(r, 2, len(vahele)).font = RED
    ws.column_dimensions['A'].width = 52
    for col in 'BCDE':
        ws.column_dimensions[col].width = 22

    # --- Detaillehed ---
    def detail(name, title, recs, kind):
        ws = wb.create_sheet(name); ws.sheet_view.showGridLines = False
        ws['A1'] = title; ws['A1'].font = TITLE
        if kind == 'bank':
            heads = ['Jrk', 'Kuupäev', 'Saaja / maksja', 'Selgitus', 'Suund', 'Deebet (laekumine)', 'Kreedit (väljaminek)', 'Panga arhiivitunnus', 'Dok nr']
        else:
            heads = ['Jrk', 'Kuupäev', 'Kande kirjeldus', 'Alus', 'Suund', 'Deebet (laekumine)', 'Kreedit (väljaminek)', 'Programmi rida', '']
        hr = 3
        for i, h in enumerate(heads):
            c = ws.cell(hr, i + 1, h); c.font = HFONT; c.fill = HFILL; c.alignment = Alignment(horizontal='center', wrap_text=True); c.border = BORD
        rr = hr + 1; first = rr
        for idx, x in enumerate(recs, 1):
            ws.cell(rr, 1, idx).font = NORM
            dc = ws.cell(rr, 2, d2(x['date'])); dc.font = NORM; dc.number_format = 'DD.MM.YYYY'
            if kind == 'bank':
                tx(ws.cell(rr, 3, x['name'])).font = NORM; tx(ws.cell(rr, 4, x['expl'])).font = NORM
            else:
                tx(ws.cell(rr, 3, x['kirjeldus'])).font = NORM; tx(ws.cell(rr, 4, x['alus'])).font = NORM
            isin = x['dir'] == 'IN'
            ws.cell(rr, 5, 'Laekumine' if isin else 'Väljaminek').font = GREEN if isin else RED
            ws.cell(rr, 6 if isin else 7, x['amt']).font = NORM; ws.cell(rr, 6 if isin else 7).number_format = EUR
            if kind == 'bank':
                tx(ws.cell(rr, 8, x['arh'])).font = NORM; tx(ws.cell(rr, 9, x['dok'])).font = NORM
            else:
                ws.cell(rr, 8, x['src_row']).font = NORM
            for cc in range(1, 10):
                ws.cell(rr, cc).border = BORD
            rr += 1
        last = rr - 1
        ws.cell(rr, 5, 'KOKKU').font = BOLD
        ws.cell(rr, 6, kindel_summa('F', first, last)).font = BOLD; ws.cell(rr, 6).number_format = EUR; ws.cell(rr, 6).fill = INFILL
        ws.cell(rr, 7, kindel_summa('G', first, last)).font = BOLD; ws.cell(rr, 7).number_format = EUR; ws.cell(rr, 7).fill = OUTFILL
        rr += 1
        ws.cell(rr, 5, 'NETO (laekumine − väljaminek)').font = BOLD
        ws.cell(rr, 6, f'=F{rr-1}-G{rr-1}').font = BOLD; ws.cell(rr, 6).number_format = EUR; ws.cell(rr, 6).fill = YEL
        for i, w in enumerate([6, 12, 32, 40, 12, 18, 18, 20, 10]):
            ws.column_dimensions[get_column_letter(i + 1)].width = w
        ws.freeze_panes = f'A{hr+1}'

    detail('① PROGRAMMIST_PUUDU', 'PANGAS OLEMAS, PROGRAMMIST PUUDU — need kanded LISA programmi', miss_bank, 'bank')
    detail('② AINULT_PROGRAMMIS', 'PROGRAMMIS OLEMAS, PANGAS POLE — kontrolli ja vajadusel eemalda', only_prog, 'prog')

    # --- ③ Tõenäolised vasted ---
    ws = wb.create_sheet('③ TÕENÄOLISED_VASTED'); ws.sheet_view.showGridLines = False
    ws['A1'] = 'TÕENÄOLISED VASTED — sama kanne, väike summa/sendivahe (kontrolli)'; ws['A1'].font = TITLE
    ws['A2'] = 'Tõenäoliselt juba programmis kirjas, kuid summa erineb mõne sendi. EI ole puuduolevad.'; ws['A2'].font = SUB
    hr = 4
    for i, h in enumerate(['Jrk', 'Kuupäev', 'Saaja / maksja', 'Suund', 'Panga summa', 'Programmi summa', 'Vahe', 'Netomõju saldole']):
        c = ws.cell(hr, i + 1, h); c.font = HFONT; c.fill = HFILL; c.alignment = Alignment(horizontal='center', wrap_text=True); c.border = BORD
    rr = hr + 1; first = rr
    for idx, b in enumerate(xref, 1):
        ws.cell(rr, 1, idx).font = NORM
        dc = ws.cell(rr, 2, d2(b['date'])); dc.font = NORM; dc.number_format = 'DD.MM.YYYY'
        tx(ws.cell(rr, 3, b['name'])).font = NORM
        ws.cell(rr, 4, 'Laekumine' if b['dir'] == 'IN' else 'Väljaminek').font = NORM
        ws.cell(rr, 5, b['amt']).font = NORM; ws.cell(rr, 5).number_format = EUR
        ws.cell(rr, 6, b['xref_amt']).font = NORM; ws.cell(rr, 6).number_format = EUR
        ws.cell(rr, 7, f'=E{rr}-F{rr}').font = NORM; ws.cell(rr, 7).number_format = EUR
        ws.cell(rr, 8, f'=IF(D{rr}="Laekumine",E{rr}-F{rr},-(E{rr}-F{rr}))').font = NORM; ws.cell(rr, 8).number_format = EUR
        for cc in range(1, 9):
            ws.cell(rr, cc).border = BORD
        rr += 1
    last = rr - 1
    ws.cell(rr, 4, 'KOKKU').font = BOLD
    ws.cell(rr, 7, kindel_summa('G', first, last)).font = BOLD; ws.cell(rr, 7).number_format = EUR
    ws.cell(rr, 8, kindel_summa('H', first, last)).font = BOLD; ws.cell(rr, 8).number_format = EUR; ws.cell(rr, 8).fill = YEL
    for i, w in enumerate([6, 12, 34, 12, 16, 16, 14, 20]):
        ws.column_dimensions[get_column_letter(i + 1)].width = w
    ws.freeze_panes = f'A{hr+1}'

    # --- ④ Kategooriad ---
    ws = wb.create_sheet('④ KATEGOORIAD'); ws.sheet_view.showGridLines = False
    ws['A1'] = 'PUUDUOLEVATE KANNETE KATEGOORIAD (leht ① PROGRAMMIST_PUUDU)'; ws['A1'].font = TITLE
    hr = 3
    for i, h in enumerate(['Saaja / maksja (grupp)', 'Kanded', 'Laekumine', 'Väljaminek', 'Neto', 'Esimene kuupäev', 'Viimane kuupäev']):
        c = ws.cell(hr, i + 1, h); c.font = HFONT; c.fill = HFILL; c.alignment = Alignment(horizontal='center', wrap_text=True); c.border = BORD
    g = defaultdict(lambda: [0, 0.0, 0.0, None, None])
    for b in miss_bank:
        k = b['name'].strip().upper()[:35] if b['name'] else ('(nimeta) ' + b['expl'][:25])
        g[k][0] += 1
        if b['dir'] == 'IN':
            g[k][1] += b['amt']
        else:
            g[k][2] += b['amt']
        if g[k][3] is None or b['date'] < g[k][3]:
            g[k][3] = b['date']
        if g[k][4] is None or b['date'] > g[k][4]:
            g[k][4] = b['date']
    rr = hr + 1; first = rr
    for k, v in sorted(g.items(), key=lambda kv: -abs(kv[1][1] - kv[1][2])):
        tx(ws.cell(rr, 1, k)).font = NORM; ws.cell(rr, 2, v[0]).font = NORM
        ws.cell(rr, 3, round(v[1], 2)).font = NORM; ws.cell(rr, 3).number_format = EUR
        ws.cell(rr, 4, round(v[2], 2)).font = NORM; ws.cell(rr, 4).number_format = EUR
        ws.cell(rr, 5, f'=C{rr}-D{rr}').font = NORM; ws.cell(rr, 5).number_format = EUR
        c6 = ws.cell(rr, 6, d2(v[3])); c6.font = NORM; c6.number_format = 'DD.MM.YYYY'
        c7 = ws.cell(rr, 7, d2(v[4])); c7.font = NORM; c7.number_format = 'DD.MM.YYYY'
        for cc in range(1, 8):
            ws.cell(rr, cc).border = BORD
        rr += 1
    last = rr - 1
    ws.cell(rr, 1, 'KOKKU').font = BOLD
    ws.cell(rr, 2, kindel_summa('B', first, last)).font = BOLD
    ws.cell(rr, 3, kindel_summa('C', first, last)).font = BOLD; ws.cell(rr, 3).number_format = EUR
    ws.cell(rr, 4, kindel_summa('D', first, last)).font = BOLD; ws.cell(rr, 4).number_format = EUR
    ws.cell(rr, 5, f'=C{rr}-D{rr}').font = BOLD; ws.cell(rr, 5).number_format = EUR; ws.cell(rr, 5).fill = YEL
    for i, w in enumerate([40, 10, 18, 18, 18, 16, 16]):
        ws.column_dimensions[get_column_letter(i + 1)].width = w
    ws.freeze_panes = f'A{hr+1}'

    # --- ⑤ Vahele jäetud read ---
    if vahele:
        ws = wb.create_sheet('⑤ VAHELE_JAETUD'); ws.sheet_view.showGridLines = False
        ws['A1'] = 'VAHELE JÄETUD READ — näevad välja nagu kanded, kuid neid ei õnnestunud lugeda'; ws['A1'].font = TITLE
        ws['A2'] = 'Need read EI osale võrdluses. Kontrolli algfailist ja paranda käsitsi.'; ws['A2'].font = SUB
        hr = 4
        for i, h in enumerate(['Fail', 'Rea nr failis', 'Põhjus', 'Rea sisu']):
            c = ws.cell(hr, i + 1, h); c.font = HFONT; c.fill = HFILL; c.border = BORD
        for rr, v in enumerate(vahele, start=hr + 1):
            ws.cell(rr, 1, v['allikas']).font = NORM
            ws.cell(rr, 2, v['rida']).font = NORM
            ws.cell(rr, 3, v['pohjus']).font = NORM
            tx(ws.cell(rr, 4, v['sisu'])).font = NORM
        for i, w in enumerate([12, 14, 40, 90]):
            ws.column_dimensions[get_column_letter(i + 1)].width = w
        ws.freeze_panes = f'A{hr+1}'

    wb.save(valjund)


# ---------------------------------------------------------------------------
# 5) BILANSS JA KASUMIARUANNE (pearaamatust)
# ---------------------------------------------------------------------------
def loe_kontod(path):
    """Loeb pearaamatust kontode kaupa: kood, nimi, algsaldo, deebet, kreedit, lõppsaldo.
    Toetab nii sektsioonide kaupa (konto-pealkiri + Algsaldo/Kokku/Lõppsaldo read)
    kui lameda 'Konto kood' veeruga formaadi."""
    rows = ava_tabel(path)
    H = None
    for r in rows[:30]:
        low = [str(c).lower() for c in r]
        if any('deebet' in c or 'debit' in c for c in low) and \
           any('kreedit' in c or 'credit' in c for c in low):
            H = r
            break
    c_kood = leia(H, 'konto kood', 'konto number', 'konto nr', 'account code') if H else None
    c_knimi = leia(H, 'konto nimetus', 'konto nimi', 'account name') if H else None
    c_deb = leia(H, 'deebet', 'debit') if H else None
    c_kre = leia(H, 'kreedit', 'credit') if H else None
    c_lopp = leia(H, 'lõppsaldo', 'loppsaldo', 'closing') if H else None
    c_alg = leia(H, 'algsaldo', 'opening') if H else None

    accs, idx = [], {}
    if c_kood is not None:
        # --- LAME formaat: agregeeri konto kaupa ---
        for r in rows:
            kood = r[c_kood].strip() if c_kood < len(r) else ''
            if not re.match(r'^\d', kood):
                continue
            nimi = r[c_knimi].strip() if (c_knimi is not None and c_knimi < len(r)) else ''
            deb = num(r[c_deb]) if (c_deb is not None and c_deb < len(r)) else 0.0
            kre = num(r[c_kre]) if (c_kre is not None and c_kre < len(r)) else 0.0
            a = idx.get(kood)
            if not a:
                a = {'kood': kood, 'nimi': nimi, 'alg': 0.0, 'deb': 0.0, 'kre': 0.0, 'lopp': None}
                idx[kood] = a; accs.append(a)
            a['deb'] += deb; a['kre'] += kre
            if c_lopp is not None and c_lopp < len(r) and r[c_lopp].strip():
                a['lopp'] = num(r[c_lopp])
            if c_alg is not None and c_alg < len(r) and r[c_alg].strip() and a['alg'] == 0.0:
                a['alg'] = num(r[c_alg])
        for a in accs:
            if a['lopp'] is None:        # lõppsaldot polnud -> tuletame käibest (märk konto järgi)
                a['lopp'] = (a['alg'] + a['deb'] - a['kre']) if a['kood'][:1] in ('1', '4', '5', '6', '7', '8') \
                    else (a['alg'] + a['kre'] - a['deb'])
    else:
        # --- SEKTSIOONIDE formaat ---
        def numbrid(r):
            out = []
            for c in r:
                s = str(c).strip()
                if not s:
                    continue
                try:
                    out.append(round(float(s.replace('\xa0', '').replace(' ', '').replace(',', '.')), 2))
                except ValueError:
                    pass
            return out
        cur = None
        for r in rows:
            head = None
            for cell in r:
                m = re.match(r'^(\d{3,5})\s+(\S.*)$', str(cell).strip())
                if m:
                    head = m; break
            label = ' '.join(str(c).lower() for c in r)
            if head and not any(x in label for x in ('saldo', 'kokku', 'muutus', 'käive', 'kaive')):
                cur = {'kood': head.group(1), 'nimi': head.group(2).strip(),
                       'alg': 0.0, 'deb': 0.0, 'kre': 0.0, 'lopp': 0.0}
                accs.append(cur); continue
            if cur is None:
                continue
            nums = numbrid(r)
            if 'lõppsaldo' in label or 'loppsaldo' in label:
                if nums: cur['lopp'] = nums[-1]
            elif 'perioodi algsaldo' in label or label.strip().startswith('algsaldo'):
                if nums: cur['alg'] = nums[-1]
            elif 'kokku' in label:
                if len(nums) >= 2: cur['deb'], cur['kre'] = nums[0], nums[1]
    return accs


def tuvasta_ettevote_sisust(path):
    """Otsib pearaamatu sisust 'Organisatsioon: X' (või Ettevõte/Firma) ja tagastab nime."""
    try:
        rows = ava_tabel(path)
    except Exception:
        return None
    for r in rows[:15]:
        for c in r:
            m = re.search(r'(?:organisatsioon|ettev[õo]te|firma|company)\s*:\s*(.+)', str(c), re.I)
            if m:
                return m.group(1).strip()
    return None


# Kasumiaruande kulugruppide nimed (konto esimese numbri järgi)
KULU_GRUPID = {'4': 'Kaubad, toore, materjal, teenused',
               '5': 'Mitmesugused tegevuskulud',
               '6': 'Tööjõukulud',
               '7': 'Muud ärikulud',
               '8': 'Finantstulud ja -kulud',
               '9': 'Muud kulud'}


def koosta_aruanded(path, valjund, ettevote=None, aasta=None):
    """Koostab pearaamatust bilansi ja kasumiaruande kokkuvõtte (Exceli fail)."""
    ettevote = ettevote or ETTEVOTE or 'Ettevõtte nimi'
    aasta = aasta or AASTA or str(date.today().year)
    accs = loe_kontod(path)
    if not accs:
        raise ReconcilyError(f"Pearaamatust '{path}' ei õnnestunud kontosid lugeda.")

    varad = [a for a in accs if a['kood'][:1] == '1']
    kohustused = [a for a in accs if a['kood'][:1] == '2']
    tulud = [a for a in accs if a['kood'][:1] == '3']
    kulud = [a for a in accs if a['kood'][:1] in ('4', '5', '6', '7', '8', '9')]

    def liik(a):           # perioodi käive (selle aasta tulemus)
        return round(a['kre'] - a['deb'], 2)     # tulu suund

    tulu_kokku = round(sum(liik(a) for a in tulud), 2)
    kulu_kokku = round(sum(-liik(a) for a in kulud), 2)   # kulu = deb - kre
    kasum = round(tulu_kokku - kulu_kokku, 2)
    varad_kokku = round(sum(a['lopp'] for a in varad), 2)
    koh_kokku = round(sum(a['lopp'] for a in kohustused), 2)
    omakapital = round(varad_kokku - koh_kokku, 2)

    wb = Workbook()

    # ---------- KASUMIARUANNE ----------
    ws = wb.active
    ws.title = 'KASUMIARUANNE'
    ws.sheet_view.showGridLines = False
    ws['A1'] = f'{ettevote} — Kasumiaruanne {aasta}'; ws['A1'].font = TITLE
    ws['A2'] = 'Perioodi käibe (selle aasta liikumise) põhjal. Summad eurodes.'; ws['A2'].font = SUB
    r = 4
    for i, h in enumerate(['Konto', 'Nimetus', 'Summa']):
        c = ws.cell(r, i + 1, h); c.font = HFONT; c.fill = HFILL; c.alignment = Alignment(horizontal='center'); c.border = BORD
    r += 1
    # Tulud
    ws.cell(r, 2, 'ÄRITULUD').font = BOLD; r += 1
    for a in sorted(tulud, key=lambda x: x['kood']):
        tx(ws.cell(r, 1, a['kood'])).font = NORM; tx(ws.cell(r, 2, a['nimi'])).font = NORM
        ws.cell(r, 3, liik(a)).font = NORM; ws.cell(r, 3).number_format = EUR; r += 1
    ws.cell(r, 2, 'Äritulud kokku').font = BOLD
    ws.cell(r, 3, tulu_kokku).font = BOLD; ws.cell(r, 3).number_format = EUR; ws.cell(r, 3).fill = INFILL; r += 2
    # Kulud gruppide kaupa
    ws.cell(r, 2, 'ÄRIKULUD').font = BOLD; r += 1
    for g in sorted(KULU_GRUPID):
        grp = [a for a in kulud if a['kood'][:1] == g]
        if not grp:
            continue
        for a in sorted(grp, key=lambda x: x['kood']):
            tx(ws.cell(r, 1, a['kood'])).font = NORM; tx(ws.cell(r, 2, a['nimi'])).font = NORM
            ws.cell(r, 3, round(-liik(a), 2)).font = NORM; ws.cell(r, 3).number_format = EUR; r += 1
    ws.cell(r, 2, 'Ärikulud kokku').font = BOLD
    ws.cell(r, 3, kulu_kokku).font = BOLD; ws.cell(r, 3).number_format = EUR; ws.cell(r, 3).fill = OUTFILL; r += 2
    ws.cell(r, 2, 'ARUANDEAASTA KASUM (KAHJUM)').font = BOLD
    ws.cell(r, 3, kasum).font = BOLD; ws.cell(r, 3).number_format = EUR; ws.cell(r, 3).fill = YEL
    ws.column_dimensions['A'].width = 10; ws.column_dimensions['B'].width = 48; ws.column_dimensions['C'].width = 16

    # ---------- BILANSS ----------
    ws = wb.create_sheet('BILANSS')
    ws.sheet_view.showGridLines = False
    ws['A1'] = f'{ettevote} — Bilanss seisuga 31.12.{aasta}'; ws['A1'].font = TITLE
    ws['A2'] = ('Lõppsaldode põhjal. Omakapital on TULETATUD (varad − kohustused), mitte eraldi kontrollitud — '
                'bilanss on seetõttu alati tasakaalus. Päris kontroll: leht PROOVIBILANSS.'); ws['A2'].font = SUB
    r = 4
    for i, h in enumerate(['Konto', 'Nimetus', 'Summa']):
        c = ws.cell(r, i + 1, h); c.font = HFONT; c.fill = HFILL; c.alignment = Alignment(horizontal='center'); c.border = BORD
    r += 1
    ws.cell(r, 2, 'VARAD').font = BOLD; r += 1
    for a in sorted(varad, key=lambda x: x['kood']):
        tx(ws.cell(r, 1, a['kood'])).font = NORM; tx(ws.cell(r, 2, a['nimi'])).font = NORM
        ws.cell(r, 3, round(a['lopp'], 2)).font = NORM; ws.cell(r, 3).number_format = EUR; r += 1
    ws.cell(r, 2, 'VARAD KOKKU').font = BOLD
    ws.cell(r, 3, varad_kokku).font = BOLD; ws.cell(r, 3).number_format = EUR; ws.cell(r, 3).fill = INFILL; r += 2
    ws.cell(r, 2, 'KOHUSTUSED').font = BOLD; r += 1
    for a in sorted(kohustused, key=lambda x: x['kood']):
        tx(ws.cell(r, 1, a['kood'])).font = NORM; tx(ws.cell(r, 2, a['nimi'])).font = NORM
        ws.cell(r, 3, round(a['lopp'], 2)).font = NORM; ws.cell(r, 3).number_format = EUR; r += 1
    ws.cell(r, 2, 'Kohustused kokku').font = BOLD
    ws.cell(r, 3, koh_kokku).font = BOLD; ws.cell(r, 3).number_format = EUR; ws.cell(r, 3).fill = OUTFILL; r += 1
    ws.cell(r, 2, 'Omakapital (tuletatud, sh kasum)').font = BOLD
    ws.cell(r, 3, omakapital).font = BOLD; ws.cell(r, 3).number_format = EUR; r += 1
    ws.cell(r, 2, 'KOHUSTUSED JA OMAKAPITAL KOKKU').font = BOLD
    ws.cell(r, 3, round(koh_kokku + omakapital, 2)).font = BOLD; ws.cell(r, 3).number_format = EUR; ws.cell(r, 3).fill = YEL
    ws.column_dimensions['A'].width = 10; ws.column_dimensions['B'].width = 48; ws.column_dimensions['C'].width = 16

    # ---------- PROOVIBILANSS (kõik kontod) ----------
    ws = wb.create_sheet('PROOVIBILANSS')
    ws.sheet_view.showGridLines = False
    ws['A1'] = f'{ettevote} — Proovibilanss (kõik kontod) {aasta}'; ws['A1'].font = TITLE
    r = 3
    for i, h in enumerate(['Konto', 'Nimetus', 'Algsaldo', 'Deebet', 'Kreedit', 'Lõppsaldo']):
        c = ws.cell(r, i + 1, h); c.font = HFONT; c.fill = HFILL; c.alignment = Alignment(horizontal='center'); c.border = BORD
    r += 1; first = r
    for a in sorted(accs, key=lambda x: x['kood']):
        tx(ws.cell(r, 1, a['kood'])).font = NORM; tx(ws.cell(r, 2, a['nimi'])).font = NORM
        for ci, key in [(3, 'alg'), (4, 'deb'), (5, 'kre'), (6, 'lopp')]:
            ws.cell(r, ci, round(a[key], 2)).font = NORM; ws.cell(r, ci).number_format = EUR
        for cc in range(1, 7):
            ws.cell(r, cc).border = BORD
        r += 1
    last = r - 1
    ws.cell(r, 2, 'KOKKU').font = BOLD
    ws.cell(r, 4, kindel_summa('D', first, last)).font = BOLD; ws.cell(r, 4).number_format = EUR
    ws.cell(r, 5, kindel_summa('E', first, last)).font = BOLD; ws.cell(r, 5).number_format = EUR
    r += 1
    ws.cell(r, 2, 'KONTROLL: deebet − kreedit (peab olema 0)').font = BOLD
    ws.cell(r, 4, f'=D{r-1}-E{r-1}').font = BOLD; ws.cell(r, 4).number_format = EUR; ws.cell(r, 4).fill = YEL
    for col, w in zip('ABCDEF', [10, 46, 14, 14, 14, 14]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A4'

    wb.save(valjund)
    # Kahekordse kirjendamise kontroll: kõigi kontode deebetkäive peab võrduma kreeditkäibega.
    pb_vahe = round(sum(a['deb'] for a in accs) - sum(a['kre'] for a in accs), 2)
    return tulu_kokku, kulu_kokku, kasum, varad_kokku, koh_kokku, omakapital, pb_vahe


# ---------------------------------------------------------------------------
# 6) PEAPROGRAMM
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# 6) KÄIBEMAKS: programm vs EMTA  (parandused + ebakõlad)
# ---------------------------------------------------------------------------
def _km_kuu(s):
    """ 'KMD/MM.YYYY' -> 'YYYY-MM' (perioodi võti). """
    m = re.search(r'(\d{2})\.(\d{4})', str(s))
    return f'{m.group(2)}-{m.group(1)}' if m else ''


def _km_aasta(s):
    """ Esimene 4-kohaline aasta (20xx) stringist. """
    m = re.search(r'(20\d{2})', str(s))
    return m.group(1) if m else ''


def _leia_paiserida(rows, *vajalikud):
    """Otsib esimese rea, mis sisaldab kõiki nõutud märksõnu (esimese 12 rea seast)."""
    for i, r in enumerate(rows[:12]):
        low = ' | '.join(str(c).lower() for c in r)
        if all(any(k in low for k in grp) for grp in vajalikud):
            return i
    return 0


def loe_km_programm(path):
    """Loeb käibemaksu pearaamatu (nt konto 21510 Käibemaksuvõlg, lameformaadis).
    Tagastab: prog (kuu -> arvete neto KM) ja parandused (programmipoolsed käsikanded)."""
    rows = ava_tabel(path)
    hidx = _leia_paiserida(rows, ('kuupäev', 'kuupaev', 'date'), ('deebet', 'debit'))
    H = rows[hidx]
    c_kp = leia(H, 'kuupäev', 'kuupaev', 'date')
    c_deb = leia(H, 'deebet', 'debit')
    c_kre = leia(H, 'kreedit', 'credit')
    c_tyyp = leia(H, 'tüüp', 'tuup', 'liik', 'type')
    c_kirj = leia(H, 'kirjeldus', 'selgitus', 'description')
    if c_kp is None or c_deb is None or c_kre is None:
        raise ReconcilyError("Käibemaksu pearaamatust ei leitud Kuupäev / Deebet / Kreedit veerge.")
    prog = defaultdict(float)
    parandused = []
    for r in rows[hidx + 1:]:
        if c_kp >= len(r):
            continue
        kp = str(r[c_kp]).strip()
        kuu = kp[:7] if len(kp) >= 7 else ''
        deb = num(r[c_deb]) if c_deb < len(r) else 0.0
        kre = num(r[c_kre]) if c_kre < len(r) else 0.0
        tyyp = str(r[c_tyyp]).lower() if (c_tyyp is not None and c_tyyp < len(r)) else ''
        kirj = str(r[c_kirj]) if (c_kirj is not None and c_kirj < len(r)) else ''
        # 1) parandused: käsikanded + deklaratsiooniviitega maksed
        if 'käsikan' in tyyp or 'kasikan' in tyyp or 'deklaratsioon' in kirj.lower():
            summa = -deb if deb else kre
            parandused.append((_km_aasta(kp), kp, '(vt kirjeldus)', round(summa, 2),
                               'Programm', kirj[:60]))
            continue
        # 2) maksed EMTA-le jätame arvete KM arvestusest välja
        if any(x in tyyp for x in ('väljamaks', 'valjamaks', 'makse', 'tasum')):
            continue
        # 3) ülejäänu = müügi/ostu arvete käibemaks
        if kuu:
            prog[kuu] += kre - deb
    return prog, parandused


def loe_km_emta(path):
    """Loeb EMTA toimingute faili (Maksu- ja Tolliamet).
    Tagastab: orig (kuu -> deklareeritud), corr (kuu -> paranduste summa), parandused (list)."""
    rows = ava_tabel(path)
    hidx = _leia_paiserida(rows, ('toiming',), ('summa',))
    H = rows[hidx]
    c_kp = leia(H, 'toimingu kp', 'toimingu kuup', 'kuupäev', 'kuupaev', 'date')
    c_noue = leia(H, 'nõue', 'noue', 'periood')
    c_summa = leia(H, 'summa muutus', 'summa')
    c_liik = leia(H, 'toimingu liigi nimi', 'liigi nimi', 'toimingu liik', 'toiming')
    if None in (c_kp, c_noue, c_summa, c_liik):
        raise ReconcilyError("EMTA failist ei leitud veerge "
                         "(Toimingu kp / Nõue / Summa muutus / Toimingu liigi nimi).")
    orig = defaultdict(float)
    corr = defaultdict(float)
    parandused = []
    for r in rows[hidx + 1:]:
        if c_liik >= len(r):
            continue
        liik = str(r[c_liik]).strip()
        if not liik:
            continue
        periood = _km_kuu(r[c_noue]) if c_noue < len(r) else ''
        summa = num(r[c_summa]) if c_summa < len(r) else 0.0
        kp = str(r[c_kp]).strip() if c_kp < len(r) else ''
        per_silt = str(r[c_noue]).replace('KMD/', '').strip().strip('"') if c_noue < len(r) else ''
        ll = liik.lower()
        if ll == 'nõude lisamine' or ll == 'noude lisamine':
            orig[periood] += summa
        elif 'vähendamine' in ll or 'vahendamine' in ll or 'suurendamine' in ll:
            corr[periood] += summa
            parandused.append((_km_aasta(kp), kp, per_silt, round(summa, 2), 'EMTA', liik))
        elif 'tühistamine' in ll or 'tuhistamine' in ll:
            parandused.append((_km_aasta(kp), kp, per_silt, round(summa, 2), 'EMTA', liik))
        # 'Tasumine' jätame vahele
    return orig, corr, parandused


def koosta_kaibemaks(ledger_path, emta_path, valjund, ettevote=None):
    """Koostab käibemaksu võrdluse Exceli: parandused (tehtud aasta järgi) + ebakõlad EMTA-ga."""
    ettevote = ettevote or ETTEVOTE or 'Ettevõtte nimi'
    prog, par_prog = loe_km_programm(ledger_path)
    orig, corr, par_emta = loe_km_emta(emta_path)
    parandused = par_prog + par_emta
    aastad = sorted({p[0] for p in parandused if p[0]})
    SEC = Font(name=FONT, bold=True, size=11, color='1F4E78')

    wb = Workbook()

    # ---------- LEHT 1: PARANDUSED ----------
    ws = wb.active
    ws.title = 'PARANDUSED'
    ws.sheet_view.showGridLines = False
    ws['A1'] = f'{ettevote} — Käibemaksu parandused (tehtud aasta järgi)'; ws['A1'].font = TITLE
    ws['A2'] = 'Allikad: EMTA toimingud + programmi käsikanded. Miinus = vähendamine.'; ws['A2'].font = SUB
    r = 4
    for aasta in aastad:
        ws.cell(r, 1, f'{aasta}. aastal tehtud parandused').font = SEC; r += 1
        for i, h in enumerate(['Tehtud kuupäev', 'Periood', 'Summa', 'Allikas', 'Selgitus']):
            c = ws.cell(r, i + 1, h); c.font = HFONT; c.fill = HFILL
            c.alignment = Alignment(horizontal='center'); c.border = BORD
        r += 1
        tot = 0.0
        for _, kp, per, s, allikas, kirj in sorted([p for p in parandused if p[0] == aasta],
                                                    key=lambda x: x[1]):
            tx(ws.cell(r, 1, kp)).font = NORM
            tx(ws.cell(r, 2, per)).font = NORM
            ws.cell(r, 3, s).font = NORM; ws.cell(r, 3).number_format = EUR
            ws.cell(r, 4, allikas).font = NORM
            tx(ws.cell(r, 5, kirj)).font = NORM
            for cc in range(1, 6):
                ws.cell(r, cc).border = BORD
            tot += s; r += 1
        ws.cell(r, 2, 'Kokku').font = BOLD
        ws.cell(r, 3, round(tot, 2)).font = BOLD
        ws.cell(r, 3).number_format = EUR; ws.cell(r, 3).fill = YEL
        r += 2
    for col, w in zip('ABCDE', [16, 12, 12, 12, 55]):
        ws.column_dimensions[col].width = w

    # ---------- LEHT 2: EBAKÕLAD EMTA-ga ----------
    ws = wb.create_sheet('EBAKÕLAD EMTA-ga')
    ws.sheet_view.showGridLines = False
    ws['A1'] = f'{ettevote} — Programm vs EMTA deklaratsioonid'; ws['A1'].font = TITLE
    ws['A2'] = ('Programm = arvete KM kuus (kreedit − deebet). EMTA neto = deklareeritud + parandused. '
                'Punane = lahendamata ebakõla.'); ws['A2'].font = SUB
    r = 4
    for i, h in enumerate(['Periood', 'Programm', 'EMTA algne', 'EMTA parandus',
                           'EMTA neto', 'Vahe (pr − neto)', 'Märkus']):
        c = ws.cell(r, i + 1, h); c.font = HFONT; c.fill = HFILL
        c.alignment = Alignment(horizontal='center', wrap_text=True); c.border = BORD
    r += 1
    ebakolad = []
    for p in sorted(set(list(prog) + list(orig))):
        pr = round(prog.get(p, 0), 2)
        o = round(orig.get(p, 0), 2)
        c = round(corr.get(p, 0), 2)
        net = round(o + c, 2)
        if o == 0 and pr == 0:
            continue
        d = round(pr - net, 2)
        mark = ''
        if o == 0 and pr != 0:
            mark = 'EMTA-s veel deklareerimata'
        elif abs(d) > 1:
            mark = ('programm KÕRGEM' if d > 0 else 'programm MADALAM') + ' — kontrolli'
        ws.cell(r, 1, p).font = NORM
        ws.cell(r, 2, pr).font = NORM
        ws.cell(r, 3, o).font = NORM
        ws.cell(r, 4, c).font = NORM
        ws.cell(r, 5, net).font = NORM
        ws.cell(r, 6, d).font = NORM
        for cc in (2, 3, 4, 5, 6):
            ws.cell(r, cc).number_format = EUR
        ws.cell(r, 7, mark).font = NORM
        for cc in range(1, 8):
            ws.cell(r, cc).border = BORD
        if abs(d) > 1 and o != 0:
            for cc in range(1, 8):
                ws.cell(r, cc).fill = OUTFILL
            ebakolad.append((p, d))
        elif o != 0 and abs(d) <= 1:
            ws.cell(r, 6).fill = INFILL
        r += 1
    for col, w in zip('ABCDEFG', [10, 12, 12, 13, 12, 16, 32]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A5'

    wb.save(valjund)
    return len(parandused), ebakolad


# ---------------------------------------------------------------------------
# 7) KULUDE KOONDAMINE (kuukoondarved otsingusõna järgi)
# ---------------------------------------------------------------------------
def arvuta_koondid(kanded, reeglid):
    """kanded: [{'d': 'AAAA-KK-PP', 'n': saaja, 'a': summa}], reeglid: [{'term','konto','km'}].
    Iga kanne läheb ESIMESE sobiva reegli alla. Tagastab (koondid, jaanud), kus
    koondid = [(arve kuupäev = kuu viimane päev, otsing, konto, km, summa, kannete arv)]."""
    import calendar

    def viimane_paev(kuu):
        y, m = int(kuu[:4]), int(kuu[5:7])
        return f'{calendar.monthrange(y, m)[1]:02d}.{m:02d}.{y}'

    kasutatud, koondid = set(), []
    for r in reeglid:
        grp = {}
        for idx, x in enumerate(kanded):
            if idx in kasutatud:
                continue
            if r['term'] in x['n'].lower():
                kasutatud.add(idx)
                g = grp.setdefault(x['d'][:7], [0, 0.0])
                g[0] += 1
                g[1] += x['a']
        for kuu in sorted(grp):
            koondid.append((viimane_paev(kuu), r['term'], r['konto'], r['km'],
                            round(grp[kuu][1], 2), grp[kuu][0]))
    jaanud = [x for i, x in enumerate(kanded) if i not in kasutatud]
    return koondid, jaanud


def koosta_koondarved(koondid, jaanud, valjund):
    """Salvestab koondarved ja järelejäänud üksikud kulud Exceli faili."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'KOONDARVED'
    for i, h in enumerate(['Arve kuupäev', 'Otsing', 'Kulukonto', 'KM', 'Summa', 'Kandeid']):
        c = ws.cell(1, i + 1, h); c.font = HFONT; c.fill = HFILL
    for r0, k in enumerate(koondid, start=2):
        for i, v in enumerate(k):
            tx(ws.cell(r0, i + 1, v))
        ws.cell(r0, 5).number_format = EUR
    ws2 = wb.create_sheet('JARELEJAANUD')
    for i, h in enumerate(['Kuupäev', 'Saaja', 'Summa']):
        c = ws2.cell(1, i + 1, h); c.font = HFONT; c.fill = HFILL
    for r0, x in enumerate(sorted(jaanud, key=lambda z: z['d']), start=2):
        ws2.cell(r0, 1, x['d'])
        tx(ws2.cell(r0, 2, x['n']))
        ws2.cell(r0, 3, round(x['a'], 2)).number_format = EUR
    wb.save(valjund)


def main():
    ettevote, aasta = ETTEVOTE, AASTA      # SEADISTUSe vaikeväärtused
    args = sys.argv[1:]
    cmd = args[0].lower() if args else ''

    # --- FUNKTSIOON: käibemaks (programm vs EMTA) ---
    if cmd in ('kaibemaks', 'käibemaks', 'km', 'vat'):
        ledger = args[1] if len(args) > 1 else VAIKE_PROGRAMM
        emta = args[2] if len(args) > 2 else VAIKE_EMTA
        if not ettevote:
            ettevote = tuvasta_ettevote_sisust(ledger) or tuvasta_ettevote(ledger, emta)
        if (ettevote.lower() in ('ledger', 'programm', 'emta', 'toimingud', 'aruanne', '')
                or ettevote.strip().isdigit() or len(ettevote.strip()) < 3):
            ettevote = 'Ettevõtte nimi'
        if not aasta:
            aasta = tuvasta_aasta(ledger, emta)
        valjund = args[3] if len(args) > 3 else f'{slug(ettevote)}_kaibemaks_{aasta}.xlsx'
        n_par, ebak = koosta_kaibemaks(ledger, emta, valjund, ettevote)
        print(f'Ettevõte: {ettevote}')
        print(f'Valmis! Salvestatud: {valjund}')
        print(f'  Parandusi kokku: {n_par}')
        print(f'  Lahendamata ebakõlasid (üle 1 €): {len(ebak)}')
        for p, d in ebak:
            print(f'    {p}: {d:+.2f}')
        return

    # --- FUNKTSIOON: bilanss + kasumiaruanne ---
    if cmd in ('aruanne', 'aruanded', 'bilanss', 'kasum'):
        pearaamat = args[1] if len(args) > 1 else VAIKE_PROGRAMM
        if not ettevote:
            ettevote = tuvasta_ettevote_sisust(pearaamat) or tuvasta_ettevote(pearaamat)
        if not aasta:
            aasta = tuvasta_aasta(pearaamat)
        valjund = args[2] if len(args) > 2 else f'{slug(ettevote)}_aruanded_{aasta}.xlsx'
        t, k, kasum, v, koh, ok, pb_vahe = koosta_aruanded(pearaamat, valjund, ettevote, aasta)
        print(f'Ettevõte: {ettevote}   Aasta: {aasta}')
        print(f'Valmis! Salvestatud: {valjund}')
        print(f'  Äritulud kokku:   {t:12.2f}')
        print(f'  Ärikulud kokku:   {k:12.2f}')
        print(f'  Aruandeaasta kasum:{kasum:11.2f}')
        print(f'  Varad kokku:      {v:12.2f}')
        print(f'  Kohustused kokku: {koh:12.2f}')
        print(f'  Omakapital:       {ok:12.2f}  (tuletatud: varad − kohustused)')
        if pb_vahe:
            print(f'  HOIATUS: deebet − kreedit = {pb_vahe:+.2f} (peaks olema 0) — '
                  f'pearaamat pole täielik või osa ridu jäi lugemata.')
        return

    # --- FUNKTSIOON: panga ja pearaamatu võrdlus (vaikimisi) ---
    if cmd == 'pank':
        args = args[1:]
    pank_fail = args[0] if len(args) > 0 else VAIKE_PANK
    prog_fail = args[1] if len(args) > 1 else VAIKE_PROGRAMM
    if not ettevote:
        ettevote = tuvasta_ettevote(pank_fail, prog_fail)
    if not aasta:
        aasta = tuvasta_aasta(pank_fail, prog_fail)
    valjund = args[2] if len(args) > 2 else f'{slug(ettevote)}_vastavus_{aasta}.xlsx'

    vahele = []
    bank = loe_pank(pank_fail, vahele)
    prog, algsaldo, loppsaldo = loe_programm(prog_fail, vahele=vahele)
    print(f'Ettevõte: {ettevote}   Aasta: {aasta}')
    print(f'Loetud: pank {len(bank)} {VALUUTA}-kannet, programm {len(prog)} kannet')

    sobita(bank, prog)
    leia_ristviited(bank, prog)
    koosta_excel(bank, prog, algsaldo, loppsaldo, valjund, ettevote, aasta, vahele)

    miss = sum(1 for b in bank if not b['matched'] and not b['xref'])
    only = sum(1 for p in prog if not p['matched'] and not p['xref'])
    xr = sum(1 for b in bank if not b['matched'] and b['xref'])
    print(f'Valmis! Salvestatud: {valjund}')
    print(f'  Pangas puudu programmist: {miss} kannet')
    print(f'  Programmis ainult (pangas pole): {only} kannet')
    print(f'  Tõenäolised sendivahe-vasted: {xr} kannet')
    if vahele:
        print(f'  TÄHELEPANU: {len(vahele)} rida jäi lugemata (vt leht ⑤ VAHELE_JAETUD)')


if __name__ == '__main__':
    try:
        main()
    except ReconcilyError as e:
        print(f'Viga: {e}', file=sys.stderr)
        sys.exit(2)
    except FileNotFoundError as e:
        print(f'Viga: faili ei leitud: {e.filename}', file=sys.stderr)
        sys.exit(2)
