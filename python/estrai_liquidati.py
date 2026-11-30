#!/usr/bin/env python3
"""
estrai_liquidati.py  -  strumento di VERIFICA
Uso: python estrai_liquidati.py <elenco_file.txt> <output_xlsx>

Legge tutti i fogli table1_1 ... table1_n dei file indicati (uno per riga in
<elenco_file.txt>, lo scrive la macro VBA EstraiLiquidati.bas) e riversa in
un unico foglio Excel ("Dati") SOLO i record con IMP_LIQUIDATO > 0, SENZA
nessuna depurazione dai duplicati e senza aggregare nulla. La macro VBA
aggiunge poi un foglio "Pivot" con una tabella pivot su "Dati".
Se i record superassero il limite di un foglio Excel (1.048.575) vengono
scritti in <output>.csv e il foglio "Dati" contiene solo una nota.

E' indipendente da accoda_table1.py (ne riusa solo il lettore di riserva per
i file che calamine rifiuta), cosi' i suoi totali servono a controllare
quelli della matrice.

Colonne del foglio "Dati":
  file_origine | foglio | riga (riga Excel) | tutte le colonne di table1_x
  tranne IMP_IMPOSTA | IMP_LIQUIDATO | anno_cessz (= primi 4 caratteri di
  DT_CESSZ) | occorrenza
  occorrenza: 1 per la prima riga di ogni combinazione file + CODINDIVID +
  ANNO + MESE, 2 per la seconda, ... (ordine dei fogli e delle righe);
  vuota se CODINDIVID manca. Filtrando occorrenza = 1 si escludono i
  duplicati.
  ANNO, MESE, IMP_LIQUIDATO e anno_cessz sono numeri (anche se nel file sono
  testo); CODINDIVID, MATRICOLA e DT_CESSZ restano testo (sono codici); le
  altre colonne come nel file.
Foglio "Info": per ogni file record letti, estratti, totale, lettore usato.

Output su stdout (letto dalla macro VBA):
  OK|n_file|record_letti|record_estratti|totale_imp_liquidato|imp_non_numerici|secondi
  poi una riga per file:
  FILE|nome|fogli|record_letti|record_estratti|totale|imp_non_numerici|lettore
  oppure  ERRORE|messaggio
"""
import os
import re
import csv
import sys
import time
import argparse
import traceback
from concurrent.futures import ProcessPoolExecutor

RE_TABLE1 = re.compile(r'^table1_(\d+)$', re.IGNORECASE)
ESCLUDI = 'impimposta'
NUMERICHE = {'anno', 'mese'}                       # convertite in numero
CODICI = {'codindivid', 'matricola', 'dtcessz'}    # sempre testo
MAX_RIGHE_XLSX = 1_048_575


def _chiave(nome):
    return re.sub(r'[\s_]', '', str(nome).strip().lower())


def numero(v):
    """Valore di IMP_LIQUIDATO -> float, oppure None se non e' un numero."""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip().replace('\u20ac', '').replace(' ', '')
    if not t:
        return None
    if ',' in t:                                   # formato italiano 1.234,56
        t = t.replace('.', '').replace(',', '.')
    try:
        return float(t)
    except ValueError:
        return None


def testo(v):
    """Valore di cella -> testo per il CSV, come appare nel file."""
    if v is None:
        return ''
    if hasattr(v, 'strftime'):
        return v.strftime('%d/%m/%Y')
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return repr(v).replace('.', ',')
    return str(v).strip()


def valore(v, chiave):
    """Valore tipizzato per il foglio Excel."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if chiave in CODICI:
        return testo(v)
    if chiave in NUMERICHE:
        n = numero(v)
        if n is None:
            return testo(v)
        return int(n) if n.is_integer() else n
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str):
        return v.strip()
    return v


def anno_cessz(v):
    """Primi 4 caratteri di DT_CESSZ (testo aaaammgg); vuoto se non e' un anno."""
    if v is None:
        return ''
    if hasattr(v, 'year') and not isinstance(v, str):
        return str(v.year)
    t = testo(v)[:4]
    return t if len(t) == 4 and t.isdigit() else ''


_NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
_NS_REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def _col_indice(ref):
    """'AB12' -> 27 (0-based)."""
    n = 0
    for ch in ref:
        if not ch.isalpha():
            break
        n = n * 26 + (ord(ch.upper()) - 64)
    return n - 1


def apri_xlsx_grezzo(path):
    """Lettore di riserva per .xlsx/.xlsm: legge l'XML interno del file e
    prende i valori cosi' come sono scritti, senza interpretarli. Serve per i
    file che le librerie normali rifiutano (es. celle dichiarate numeriche ma
    con un valore come '1234,56'): i valori arrivano come testo e vengono poi
    convertiti da a_numero. Restituisce (nomi dei fogli, funzione di lettura)."""
    import zipfile
    import xml.etree.ElementTree as ET
    z = zipfile.ZipFile(path)
    nomi_zip = set(z.namelist())
    wbx = ET.fromstring(z.read('xl/workbook.xml'))
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    target = {r.get('Id'): r.get('Target') for r in rels}
    fogli = []
    for sh in wbx.iter(_NS + 'sheet'):
        t = target.get(sh.get(_NS_REL + 'id'), '')
        t = t.lstrip('/')
        if not t.startswith('xl/'):
            t = 'xl/' + t
        fogli.append((sh.get('name'), t))
    condivise = []
    if 'xl/sharedStrings.xml' in nomi_zip:
        for _, el in ET.iterparse(z.open('xl/sharedStrings.xml')):
            if el.tag == _NS + 'si':
                condivise.append(''.join(t.text or '' for t in el.iter(_NS + 't')))
                el.clear()
    mappa = dict(fogli)

    def leggi(nome):
        righe = []
        for _, el in ET.iterparse(z.open(mappa[nome])):
            if el.tag != _NS + 'row':
                continue
            riga = []
            for c in el.iter(_NS + 'c'):
                ref = c.get('r')
                j = _col_indice(ref) if ref else len(riga)
                tipo = c.get('t')
                v = c.find(_NS + 'v')
                if tipo == 's':
                    val = condivise[int(v.text)] if v is not None and v.text else None
                elif tipo == 'inlineStr':
                    val = ''.join(t.text or '' for t in c.iter(_NS + 't'))
                else:
                    val = v.text if v is not None else None
                    if val is not None and tipo in (None, 'n'):
                        try:
                            val = float(val)
                        except ValueError:
                            pass                    # resta testo: lo converte a_numero
                if j > len(riga):
                    riga.extend([None] * (j - len(riga)))
                riga.append(val)
            righe.append(riga)
            el.clear()
        return righe
    return [n for n, _ in fogli], leggi



def apri(path):
    """(nomi dei fogli, funzione che legge un foglio, nome del lettore)."""
    try:
        from python_calamine import CalamineWorkbook
        wb = CalamineWorkbook.from_path(path)
        nomi = wb.sheet_names
        # prova a leggere subito i fogli: se calamine rifiuta il file si passa
        # al lettore di riserva
        cache = {n: wb.get_sheet_by_name(n).to_python(skip_empty_area=True)
                 for n in nomi if RE_TABLE1.match(n.strip())}
        return nomi, cache.__getitem__, 'calamine'
    except Exception as e:  # noqa: BLE001
        if not path.lower().endswith(('.xlsx', '.xlsm')):
            raise
        nomi, leggi = apri_xlsx_grezzo(path)
        return nomi, leggi, 'riserva (calamine: %s)' % str(e)[:60]


def elabora(path):
    nome_file = os.path.basename(path)
    nomi, leggi, lettore = apri(path)
    fogli = sorted([f for f in nomi if RE_TABLE1.match(f.strip())],
                   key=lambda f: int(RE_TABLE1.match(f.strip()).group(1)))
    if not fogli:
        raise ValueError('%s: nessun foglio table1_x' % nome_file)
    intestazione, righe_out = None, []
    letti = estratti = non_num = 0
    totale = 0.0
    for f in fogli:
        righe = leggi(f)
        if not righe:
            continue
        h = None
        for i, r in enumerate(righe[:20]):
            if 'impliquidato' in [_chiave(c) for c in r]:
                h = i
                break
        if h is None:
            raise ValueError('%s / %s: colonna IMP_LIQUIDATO non trovata' % (nome_file, f))
        nomi_col = [str(c).strip() if c is not None else '' for c in righe[h]]
        chiavi = [_chiave(c) for c in nomi_col]
        i_liq = chiavi.index('impliquidato')
        i_dt = chiavi.index('dtcessz') if 'dtcessz' in chiavi else None
        tieni = [j for j, k in enumerate(chiavi) if k and k != ESCLUDI and j != i_liq]
        chiavi_tieni = [chiavi[j] for j in tieni]
        if intestazione is None:
            intestazione = [nomi_col[j] for j in tieni]
        for n, r in enumerate(righe[h + 1:], start=h + 2):
            if not any(v not in (None, '') for v in r):
                continue                              # riga vuota
            letti += 1
            v = numero(r[i_liq] if i_liq < len(r) else None)
            if v is None:
                if i_liq < len(r) and r[i_liq] not in (None, ''):
                    non_num += 1
                continue
            if v <= 0:
                continue
            estratti += 1
            totale += v
            dt = r[i_dt] if i_dt is not None and i_dt < len(r) else None
            ac = anno_cessz(dt)
            righe_out.append([nome_file, f, n] +
                             [valore(r[j], k) if j < len(r) else None
                              for j, k in zip(tieni, chiavi_tieni)] +
                             [v, int(ac) if ac else None])
    return {'file': nome_file, 'fogli': len(fogli), 'letti': letti, 'estratti': estratti,
            'totale': totale, 'non_num': non_num, 'lettore': lettore,
            'intestazione': intestazione, 'righe': righe_out}


def _worker(path):
    try:
        return elabora(path), None
    except Exception as e:  # noqa: BLE001
        return None, '%s: %s' % (os.path.basename(path), e)


def numera_occorrenze(testata, ris):
    """Aggiunge a ogni record la colonna 'occorrenza': 1 per la prima riga di
    ogni combinazione file + CODINDIVID + ANNO + MESE, 2 per la seconda, ...
    nell'ordine dei fogli table1_1, table1_2, ... e delle righe. Vuota se
    CODINDIVID manca (non confrontabile). Restituisce quante righe hanno
    occorrenza > 1."""
    chiavi = [_chiave(c) for c in testata]
    i_cod, i_anno, i_mese = (chiavi.index(k) if k in chiavi else None
                             for k in ('codindivid', 'anno', 'mese'))
    if i_cod is None:
        raise RuntimeError('colonna CODINDIVID non trovata')
    ripetute = 0
    for r in ris:
        conta = {}                                  # per file
        for riga in r['righe']:
            cod = riga[i_cod]
            if cod in (None, ''):
                riga.append(None)
                continue
            k = (cod,
                 riga[i_anno] if i_anno is not None else None,
                 riga[i_mese] if i_mese is not None else None)
            n = conta.get(k, 0) + 1
            conta[k] = n
            riga.append(n)
            if n > 1:
                ripetute += 1
    return ripetute


def scrivi(path, testata, ris, n_righe, info):
    """Fogli "Dati" (i record) e "Info". Se i record non entrano in un foglio
    vanno in <output>.csv."""
    i_imp = testata.index('IMP_LIQUIDATO')
    troppi = n_righe > MAX_RIGHE_XLSX
    if troppi:
        csv_path = os.path.splitext(path)[0] + '.csv'
        with open(csv_path, 'w', newline='', encoding='utf-8-sig') as fh:
            w = csv.writer(fh, delimiter=';')
            w.writerow(testata)
            for r in ris:
                for riga in r['righe']:
                    w.writerow([testo(v) if v is not None else '' for v in riga])
        info.insert(2, ['ATTENZIONE', '%d record: troppi per un foglio, sono in %s'
                        % (n_righe, os.path.basename(csv_path))])
    tmp = path + '.tmp.xlsx'
    try:
        import xlsxwriter
    except ImportError:
        xlsxwriter = None
    if xlsxwriter is not None:
        wb = xlsxwriter.Workbook(tmp, {'constant_memory': True})
        f_head = wb.add_format({'bold': True, 'bg_color': '#DDEBF7', 'border': 1})
        f_imp = wb.add_format({'num_format': '#,##0.00'})
        f_data = wb.add_format({'num_format': 'dd/mm/yyyy'})
        ws = wb.add_worksheet('Dati')
        ws.write_row(0, 0, testata, f_head)
        for j, c in enumerate(testata):
            ws.set_column(j, j, max(10, min(30, len(c) + 3)))
        ws.freeze_panes(1, 0)
        if not troppi:
            ws.autofilter(0, 0, n_righe, len(testata) - 1)
            i = 0
            for r in ris:
                for riga in r['righe']:
                    i += 1
                    for j, v in enumerate(riga):
                        if v is None:
                            continue
                        if isinstance(v, str):
                            ws.write_string(i, j, v)
                        elif j == i_imp:
                            ws.write_number(i, j, v, f_imp)
                        elif hasattr(v, 'year'):
                            ws.write_datetime(i, j, v, f_data)
                        else:
                            ws.write(i, j, v)
        else:
            ws.write(1, 0, info[2][1])
        wi = wb.add_worksheet('Info')
        for i, riga in enumerate(info):
            for j, v in enumerate(riga):
                wi.write(i, j, v, f_imp if isinstance(v, float) else None)
        wi.set_column(0, 0, 50)
        wi.set_column(1, 6, 18)
        wb.close()
    else:
        from openpyxl import Workbook
        from openpyxl.cell import WriteOnlyCell
        wb = Workbook(write_only=True)
        ws = wb.create_sheet('Dati')
        ws.append(testata)
        if not troppi:
            for r in ris:
                for riga in r['righe']:
                    celle = list(riga)
                    if celle[i_imp] is not None:
                        c = WriteOnlyCell(ws, value=celle[i_imp])
                        c.number_format = '#,##0.00'
                        celle[i_imp] = c
                    ws.append(celle)
        else:
            ws.append([info[2][1]])
        wi = wb.create_sheet('Info')
        for riga in info:
            wi.append(riga)
        wb.save(tmp)
    os.replace(tmp, path)


def main():
    t0 = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument('elenco')
    ap.add_argument('output')
    a = ap.parse_args()
    grezzo = open(a.elenco, 'rb').read()
    try:
        testo_el = grezzo.decode('utf-8-sig')
    except UnicodeDecodeError:
        testo_el = grezzo.decode('cp1252')
    files = [r.strip() for r in testo_el.splitlines() if r.strip()]
    if not files:
        raise RuntimeError('nessun file indicato')

    n_proc = min(len(files), max(1, (os.cpu_count() or 2) - 1))
    if n_proc > 1:
        with ProcessPoolExecutor(max_workers=n_proc) as ex:
            ris = list(ex.map(_worker, files))
    else:
        ris = [_worker(f) for f in files]
    errori = [e for _, e in ris if e]
    if errori:
        raise RuntimeError(' | '.join(errori[:5]))
    ris = [r for r, _ in ris]

    intest = next((r['intestazione'] for r in ris if r['intestazione']), [])
    for r in ris:
        if r['intestazione'] and r['intestazione'] != intest:
            raise RuntimeError('%s: colonne diverse dal primo file (%s)'
                               % (r['file'], ', '.join(r['intestazione'])))
    testata = ['file_origine', 'foglio', 'riga'] + intest + ['IMP_LIQUIDATO', 'anno_cessz',
                                                             'occorrenza']
    n_righe = sum(len(r['righe']) for r in ris)
    n_ripetute = numera_occorrenze(testata, ris)
    info = [['Elaborazione del', time.strftime('%d/%m/%Y %H:%M')],
            ['Record con IMP_LIQUIDATO > 0 (nessuna depurazione)', n_righe],
            ['  di cui occorrenze successive alla prima (occorrenza > 1)', n_ripetute],
            [],
            ['File', 'Fogli table1_x', 'Record letti', 'Record estratti',
             'Totale IMP_LIQUIDATO', 'IMP_LIQUIDATO non numerici', 'Lettore']]
    for r in ris:
        info.append([r['file'], r['fogli'], r['letti'], r['estratti'], r['totale'],
                     r['non_num'], r['lettore']])
    scrivi(a.output, testata, ris, n_righe, info)

    print('OK|%d|%d|%d|%.2f|%d|%.1f' % (
        len(ris), sum(r['letti'] for r in ris), sum(r['estratti'] for r in ris),
        sum(r['totale'] for r in ris), sum(r['non_num'] for r in ris), time.time() - t0))
    for r in ris:
        print('FILE|%s|%d|%d|%d|%.2f|%d|%s' % (r['file'], r['fogli'], r['letti'], r['estratti'],
                                               r['totale'], r['non_num'], r['lettore']))


if __name__ == '__main__':
    try:
        main()
    except Exception as e:  # noqa: BLE001
        print('ERRORE|%s' % e)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)
