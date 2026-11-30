#!/usr/bin/env python3
"""
accoda_rate.py
Uso: python accoda_rate.py <elenco_file.txt> <output_xlsx>

  <elenco_file.txt>  percorsi dei file di origine, uno per riga (lo scrive la
                     macro VBA AccodaRate.bas)
  <output_xlsx>      file Excel prodotto

File di origine (.xlsx/.xlsm/.xls/.csv), con le colonne:
  Codice fiscale, Data decorrenza pagamento,
  Lordo rata 1, Netto rata 1, Anno pagamento rata 1,
  [Lordo rata 2, Netto rata 2, Anno pagamento rata 2,
   Lordo rata 3, Netto rata 3, Anno pagamento rata 3]   (facoltative)
oppure, con una sola rata:
  Codice fiscale, Data decorrenza pagamento, Importo lordo, Importo netto,
  Anno pagamento   (trattate come rata 1)
Si leggono tutti i fogli che hanno l'intestazione con "Codice fiscale"
(cercata nelle prime 20 righe); i nomi delle colonne sono riconosciuti anche
con maiuscole/spazi diversi.

Output, foglio "Dati" (una riga per rata):
  nome file | Codice fiscale | Data decorrenza pagamento | Lordo | Netto |
  Anno pagamento | rata
  - rata 1: una riga per ogni riga del file
  - rata 2 e 3: una riga in piu', con Codice fiscale e Data decorrenza
    ripetuti, se il file ha quelle colonne
  - FILTRO: si tengono solo i record con Lordo > 0; quelli con Lordo vuoto,
    zero o negativo vengono esclusi e contati (foglio Info)
  - Anno pagamento > ANNO_MAX (2032) = anomalo: per le rate 2 e 3 diventa
    l'anno della rata precedente + 1 (gia' corretto, se lo era); la rata 1
    non si corregge. Correzioni e anomalie contate nel foglio Info.
  Lordo/Netto e Anno convertiti in numero anche se salvati come testo
  (anche 1.234,56); Data decorrenza convertita in data (data Excel,
  gg/mm/aaaa, aaaa-mm-gg, aaaammgg, aaaa-mm = giorno 1).
Foglio "Info": per file e foglio righe lette e record prodotti per rata,
totali lordo/netto, lettore usato.
La pivot sul foglio "Dati" la crea la macro VBA.
Oltre 1.048.575 record i dati vanno in <output>.csv (e niente pivot).

Output su stdout (letto dalla macro VBA):
  OK|n_file|righe_lette|record|rata1|rata2|rata3|tot_lordo|tot_netto|secondi|
    valori_non_numerici|date_non_valide|rate_escluse_lordo_non_positivo|
    anni_corretti|anni_anomali_non_corretti
  oppure  ERRORE|messaggio
"""
import os
import re
import csv
import sys
import time
import argparse
import datetime as dt
import traceback
from concurrent.futures import ProcessPoolExecutor

MAX_RIGHE_XLSX = 1_048_575
ANNO_MAX = 2032      # anno di pagamento oltre questo valore = anomalo
TESTATA = ['nome file', 'Codice fiscale', 'Data decorrenza pagamento', 'Lordo', 'Netto',
           'Anno pagamento', 'rata']


def _chiave(nome):
    return re.sub(r'[^a-z0-9]', '', str(nome).strip().lower())


# colonne riconosciute: chiave normalizzata -> (campo, rata)
def _ruolo(k):
    if k in ('codicefiscale', 'cf', 'codfisc', 'codicefisc'):
        return ('cf', None)
    if k.startswith('datadecorrenza') or k == 'decorrenzapagamento':
        return ('decorrenza', None)
    campo = {'lordo': 'lordo', 'importolordo': 'lordo',
             'netto': 'netto', 'importonetto': 'netto',
             'annopagamento': 'anno', 'anno': 'anno'}
    # con il numero di rata: "Lordo rata 2", "Importo netto rata 3", ...
    m = re.match(r'^(importolordo|importonetto|lordo|netto|annopagamento|anno)rata(\d)$', k)
    if m:
        return (campo[m.group(1)], int(m.group(2)))
    # senza numero di rata = rata 1: "Importo lordo", "Importo netto", "Anno pagamento"
    if k in ('importolordo', 'importonetto', 'lordo', 'netto', 'annopagamento'):
        return (campo[k], 1)
    return None


# ----------------------------------------------------------------------------
# Conversioni
# ----------------------------------------------------------------------------
def numero(v):
    """-> float, None se vuoto, False se non numerico."""
    if v is None:
        return None
    if isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip().replace('\u20ac', '').replace(' ', '')
    if not t:
        return None
    if ',' in t:
        t = t.replace('.', '').replace(',', '.')
    try:
        return float(t)
    except ValueError:
        return False


def data(v):
    """-> datetime, None se vuoto, False se non interpretabile."""
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = int(v)
        if 19000101 <= n <= 21001231:                    # aaaammgg
            try:
                return dt.datetime(n // 10000, n // 100 % 100, n % 100)
            except ValueError:
                return False
        if 1 <= n < 100000:                              # seriale Excel
            return dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))
        return False
    t = str(v).strip()
    if not t:
        return None
    for fmt in ('%d/%m/%Y', '%d-%m-%Y', '%d.%m.%Y', '%Y-%m-%d', '%Y%m%d', '%d/%m/%y'):
        try:
            return dt.datetime.strptime(t[:10] if fmt != '%Y%m%d' else t[:8], fmt)
        except ValueError:
            pass
    m = re.match(r'^(\d{4})[-/](\d{1,2})$', t)            # aaaa-mm: giorno 1
    if m:
        return dt.datetime(int(m.group(1)), int(m.group(2)), 1)
    m = re.match(r'^(\d{1,2})[-/](\d{4})$', t)            # mm/aaaa: giorno 1
    if m:
        return dt.datetime(int(m.group(2)), int(m.group(1)), 1)
    return False


def cf(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip().upper()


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



# ----------------------------------------------------------------------------
# Lettura
# ----------------------------------------------------------------------------
def _leggi_csv(path):
    grezzo = open(path, 'rb').read()
    try:
        t = grezzo.decode('utf-8-sig')
    except UnicodeDecodeError:
        t = grezzo.decode('cp1252')
    righe = t.splitlines()
    sep = max([';', ',', '\t', '|'], key=righe[0].count) if righe else ';'
    return [[c if c != '' else None for c in r] for r in csv.reader(righe, delimiter=sep)]


def apri(path):
    """(lista dei fogli, funzione di lettura, nome del lettore)."""
    if path.lower().endswith(('.csv', '.txt')):
        return ['csv'], lambda n: _leggi_csv(path), 'csv'
    try:
        from python_calamine import CalamineWorkbook
        wb = CalamineWorkbook.from_path(path)
        cache = {n: wb.get_sheet_by_name(n).to_python(skip_empty_area=True)
                 for n in wb.sheet_names}
        return list(cache), cache.__getitem__, 'calamine'
    except Exception as e:  # noqa: BLE001
        if not path.lower().endswith(('.xlsx', '.xlsm')):
            raise
        nomi, leggi = apri_xlsx_grezzo(path)
        return nomi, leggi, 'riserva (calamine: %s)' % str(e)[:60]


def elabora(path):
    nome_file = os.path.basename(path)
    fogli, leggi, lettore = apri(path)
    righe_out, info = [], []
    non_num = date_ko = esclusi_tot = corretti_tot = anomali_tot = 0
    for f in fogli:
        righe = leggi(f)
        h = None
        for i, r in enumerate(righe[:20]):
            if any((_ruolo(_chiave(c)) or (None,))[0] == 'cf' for c in r if c is not None):
                h = i
                break
        if h is None:
            continue                                   # foglio senza i dati
        pos = {}
        for j, c in enumerate(righe[h]):
            if c is None:
                continue
            ruolo = _ruolo(_chiave(c))
            if ruolo and ruolo not in pos:
                pos[ruolo] = j
        if ('decorrenza', None) not in pos:
            raise ValueError('%s / %s: colonna "Data decorrenza pagamento" mancante'
                             % (nome_file, f))
        rate = sorted({r for (_, r) in pos if r})
        if 1 not in rate:
            trovate = ', '.join(str(c) for c in righe[h] if c not in (None, ''))
            raise ValueError('%s / %s: colonne di lordo/netto/anno non riconosciute '
                             '(colonne trovate: %s)' % (nome_file, f, trovate[:200]))
        for r in rate:
            for campo in ('lordo', 'netto', 'anno'):
                if (campo, r) not in pos:
                    raise ValueError('%s / %s: manca la colonna %s rata %d'
                                     % (nome_file, f, {'anno': 'Anno pagamento'}.get(campo, campo.capitalize()), r))
        conta = {r: 0 for r in rate}
        lette = esclusi = anni_corretti = anni_anomali = 0
        lordo_tot = netto_tot = 0.0

        def cella(riga, chiave):
            j = pos.get(chiave)
            return riga[j] if j is not None and j < len(riga) else None

        for riga in righe[h + 1:]:
            if not any(v not in (None, '') for v in riga):
                continue
            lette += 1
            codice = cf(cella(riga, ('cf', None)))
            dec = data(cella(riga, ('decorrenza', None)))
            if dec is False:
                date_ko += 1
                dec = None
            anno_prec = None              # anno (gia' corretto) della rata precedente
            for r in rate:
                valori = []
                for campo in ('lordo', 'netto', 'anno'):
                    v = numero(cella(riga, (campo, r)))
                    if v is False:
                        non_num += 1
                        v = None
                    valori.append(v)
                lordo, netto, anno = valori
                # rata 2 o 3 del tutto assente: nessun record e nessun conteggio
                if r > 1 and not any(v not in (None, 0.0) for v in valori):
                    continue
                # anno anomalo (> ANNO_MAX): per le rate 2 e 3 diventa l'anno della
                # rata precedente + 1; la rata 1, o una rata la cui precedente non
                # ha un anno valido, non si puo' correggere e viene solo segnalata
                stato_anno = ''
                if anno is not None and anno > ANNO_MAX:
                    if r > 1 and anno_prec is not None:
                        anno = anno_prec + 1
                        stato_anno = 'corretto'
                    else:
                        stato_anno = 'anomalo'
                # solo un anno valido (<= ANNO_MAX) fa da riferimento per la rata dopo
                anno_prec = anno if anno is not None and anno <= ANNO_MAX else None
                # si tengono solo i record con importo lordo positivo
                if lordo is None or lordo <= 0:
                    esclusi += 1
                    continue
                if stato_anno == 'corretto':
                    anni_corretti += 1
                elif stato_anno == 'anomalo':
                    anni_anomali += 1
                if anno is not None and anno.is_integer():
                    anno = int(anno)
                righe_out.append([nome_file, codice, dec, lordo, netto, anno, r])
                conta[r] += 1
                lordo_tot += lordo or 0.0
                netto_tot += netto or 0.0
        esclusi_tot += esclusi
        corretti_tot += anni_corretti
        anomali_tot += anni_anomali
        info.append({'file': nome_file, 'foglio': f, 'lette': lette, 'esclusi': esclusi,
                     'anni_corretti': anni_corretti, 'anni_anomali': anni_anomali,
                     'rate_col': len(rate),
                     'conta': conta, 'lordo': lordo_tot, 'netto': netto_tot, 'lettore': lettore})
    if not info:
        raise ValueError('%s: nessun foglio con la colonna "Codice fiscale"' % nome_file)
    return {'file': nome_file, 'righe': righe_out, 'info': info,
            'non_num': non_num, 'date_ko': date_ko, 'esclusi': esclusi_tot,
            'anni_corretti': corretti_tot, 'anni_anomali': anomali_tot}


def _worker(path):
    try:
        return elabora(path), None
    except Exception as e:  # noqa: BLE001
        return None, '%s: %s' % (os.path.basename(path), e)


# ----------------------------------------------------------------------------
# Scrittura
# ----------------------------------------------------------------------------
def scrivi(path, righe, info):
    troppi = len(righe) > MAX_RIGHE_XLSX
    if troppi:
        csv_path = os.path.splitext(path)[0] + '.csv'
        with open(csv_path, 'w', newline='', encoding='utf-8-sig') as fh:
            w = csv.writer(fh, delimiter=';')
            w.writerow(TESTATA)
            for r in righe:
                w.writerow(['' if v is None else
                            v.strftime('%d/%m/%Y') if isinstance(v, dt.datetime) else
                            str(v).replace('.', ',') if isinstance(v, float) else v for v in r])
        info.insert(0, ['ATTENZIONE', '%d record: troppi per un foglio, sono in %s'
                        % (len(righe), os.path.basename(csv_path))])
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
        ws.write_row(0, 0, TESTATA, f_head)
        for j, w_ in enumerate([28, 20, 16, 14, 14, 10, 6]):
            ws.set_column(j, j, w_)
        ws.freeze_panes(1, 0)
        if not troppi:
            ws.autofilter(0, 0, len(righe), len(TESTATA) - 1)
            for i, r in enumerate(righe, start=1):
                ws.write_string(i, 0, r[0])
                if r[1]:
                    ws.write_string(i, 1, r[1])
                if r[2] is not None:
                    ws.write_datetime(i, 2, r[2], f_data)
                if r[3] is not None:
                    ws.write_number(i, 3, r[3], f_imp)
                if r[4] is not None:
                    ws.write_number(i, 4, r[4], f_imp)
                if r[5] is not None:
                    ws.write_number(i, 5, r[5])
                ws.write_number(i, 6, r[6])
        else:
            ws.write(1, 0, info[0][1])
        wi = wb.add_worksheet('Info')
        for i, riga in enumerate(info):
            for j, v in enumerate(riga):
                wi.write(i, j, v, f_imp if isinstance(v, float) else None)
        wi.set_column(0, 0, 40)
        wi.set_column(1, 10, 16)
        wb.close()
    else:
        from openpyxl import Workbook
        from openpyxl.cell import WriteOnlyCell
        wb = Workbook(write_only=True)
        ws = wb.create_sheet('Dati')
        ws.append(TESTATA)
        if not troppi:
            for r in righe:
                celle = list(r)
                for j, f in ((2, 'DD/MM/YYYY'), (3, '#,##0.00'), (4, '#,##0.00')):
                    if celle[j] is not None:
                        c = WriteOnlyCell(ws, value=celle[j])
                        c.number_format = f
                        celle[j] = c
                ws.append(celle)
        else:
            ws.append([info[0][1]])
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
        testo = grezzo.decode('utf-8-sig')
    except UnicodeDecodeError:
        testo = grezzo.decode('cp1252')
    files = [r.strip() for r in testo.splitlines() if r.strip()]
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

    righe = [x for r in ris for x in r['righe']]
    per_rata = {1: 0, 2: 0, 3: 0}
    for x in righe:
        per_rata[x[6]] = per_rata.get(x[6], 0) + 1
    lette = sum(i['lette'] for r in ris for i in r['info'])
    lordo = sum(x[3] or 0 for x in righe)
    netto = sum(x[4] or 0 for x in righe)
    non_num = sum(r['non_num'] for r in ris)
    date_ko = sum(r['date_ko'] for r in ris)
    esclusi = sum(r['esclusi'] for r in ris)
    corretti = sum(r['anni_corretti'] for r in ris)
    anomali = sum(r['anni_anomali'] for r in ris)

    info = [['Elaborazione del', time.strftime('%d/%m/%Y %H:%M')],
            ['File', len(ris)],
            ['Righe lette', lette],
            ['Rate escluse perche\' con Lordo vuoto, zero o negativo', esclusi],
            ['Record prodotti (una riga per rata, Lordo > 0)', len(righe)],
            ['  rata 1 / 2 / 3', '%d / %d / %d' % (per_rata[1], per_rata[2], per_rata[3])],
            ['Totale Lordo', lordo],
            ['Totale Netto', netto],
            ['Valori di lordo/netto/anno non numerici (lasciati vuoti)', non_num],
            ['Date di decorrenza non interpretabili (lasciate vuote)', date_ko],
            ['Anni di pagamento > %d corretti (rata 2/3 = anno rata precedente + 1)'
             % ANNO_MAX, corretti],
            ['Anni di pagamento > %d NON correggibili (rata 1, o rata precedente senza anno valido)'
             % ANNO_MAX, anomali],
            [],
            ['File', 'Foglio', 'Righe lette', 'Rate escluse (Lordo <= 0)', 'Rate nel file', 'Record rata 1',
             'Record rata 2', 'Record rata 3', 'Lordo', 'Netto', 'Lettore',
             'Anni corretti', 'Anni anomali non corretti']]
    for r in ris:
        for i in r['info']:
            info.append([i['file'], i['foglio'], i['lette'], i['esclusi'], i['rate_col'],
                         i['conta'].get(1, 0), i['conta'].get(2, 0), i['conta'].get(3, 0),
                         i['lordo'], i['netto'], i['lettore'],
                         i['anni_corretti'], i['anni_anomali']])
    scrivi(a.output, righe, info)

    print('OK|%d|%d|%d|%d|%d|%d|%.2f|%.2f|%.1f|%d|%d' % (
        len(ris), lette, len(righe), per_rata[1], per_rata[2], per_rata[3],
        lordo, netto, time.time() - t0, non_num, date_ko)
        + '|%d|%d|%d' % (esclusi, corretti, anomali))


if __name__ == '__main__':
    try:
        main()
    except Exception as e:  # noqa: BLE001
        print('ERRORE|%s' % e)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)
