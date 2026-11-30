#!/usr/bin/env python3
"""
accoda_table1.py
Uso: python accoda_table1.py <elenco_file.txt> <output_xlsx> [--dettaglio]

  <elenco_file.txt>  file di testo con i percorsi dei file Excel di origine,
                     uno per riga (lo scrive la macro VBA AccodaTable1.bas:
                     cosi' non c'e' il limite di lunghezza della riga di
                     comando di Windows)
  <output_xlsx>      file Excel prodotto

Ogni file di origine contiene:
  - piu' fogli "table1_1", "table1_2", ... "table1_n", tutti con le colonne
    ANNO, MESE, CODINDIVID, MATRICOLA, Q1, Q2, Q3, TC, TL, TD, DT_CESSZ,
    IMP_LIQUIDATO, IMP_IMPOSTA
  - un foglio "table2_1", uguale in tutti i file

Output:
  table1  matrice aggregata (l'accodamento di tutti i record, ~2 milioni di
          righe, non entrerebbe in un foglio Excel: max 1.048.576 righe):
            file_origine | anno | mese | imp_liquidato | imp_imposta |
            anno_cessz | n_record | beneficiari
          (n_record = record dopo la depurazione dai duplicati; beneficiari =
          quelli con IMP_LIQUIDATO > 0)
          una riga per ogni combinazione file_origine / anno / mese / anno_cessz,
          importi sommati (anno_cessz vuoto se DT_CESSZ manca).
          anno_cessz = primi 4 caratteri di DT_CESSZ (testo aaaammgg).
          ANNO, MESE, IMP_LIQUIDATO, IMP_IMPOSTA convertiti in numero anche se
          memorizzati come testo (anche in formato italiano 1.234,56).
  table2  contenuto di table2_1 del primo file; si verifica che sia uguale
          in tutti i file (le differenze sono segnalate nel foglio Info)
  Info    per ogni file: fogli table1_x letti, record letti, duplicati
          scartati, record dopo la depurazione, beneficiari, totali, esito del
          confronto di table2_1

Duplicati (nel file CSV <output>_duplicati.csv, separatore ';', decimali ','
e NON nel file Excel): tutte le righe dei CODINDIVID ripetuti nello stesso
file, con Esito TENUTA/SCARTATA, Importi uguali alla tenuta SI/NO, foglio e
riga di origine.

Duplicati: stesso CODINDIVID nello stesso file (anche su fogli table1_x
diversi); si tiene la prima riga nell'ordine dei fogli e delle righe.

Con --dettaglio scrive anche tutti i record accodati (file_origine, anno,
imp_liquidato, imp_imposta, anno_cessz) accanto all'output:
<nome>_dettaglio.csv (separatore ';', decimali ',') e <nome>_dettaglio.parquet.

I file vengono letti in parallelo (un processo per core) con calamine; se
calamine rifiuta un file (es. 'Parse float error: invalid float literal' per
celle numeriche con valori non validi) il file viene riletto con un lettore
di riserva che legge direttamente l'XML del file (piu' lento). Il foglio Info
indica il lettore usato per ogni file.

Output su stdout (letto dalla macro VBA):
  OK|n_file|n_fogli|n_record_depurati|righe_matrice|table2_uguali(SI/NO)|secondi|
    tot_liquidato|tot_imposta|record_anno_non_numerico|n_letti|n_scartati|
    n_beneficiari|n_scartati_con_importi_diversi|percorso_csv_duplicati
  oppure  ERRORE|messaggio
"""
import os
import re
import sys
import time
import argparse
import traceback
from concurrent.futures import ProcessPoolExecutor

import pandas as pd

RE_TABLE1 = re.compile(r'^table1_(\d+)$', re.IGNORECASE)
NOME_TABLE2 = 'table2_1'
CAMPI = {'codindivid': 'CODINDIVID', 'anno': 'ANNO', 'mese': 'MESE', 'dt_cessz': 'DT_CESSZ',
         'imp_liquidato': 'IMP_LIQUIDATO', 'imp_imposta': 'IMP_IMPOSTA'}
MAX_RIGHE_XLSX = 1_048_575


def _chiave(nome):
    return re.sub(r'[\s_]', '', str(nome).strip().lower())


# ----------------------------------------------------------------------------
# Conversioni
# ----------------------------------------------------------------------------
def a_numero(s):
    """Serie -> float; accetta numeri, testo '1234.56', '1.234,56', '1234,56'."""
    if pd.api.types.is_numeric_dtype(s):
        return s.astype(float)
    t = s.map(lambda v: '' if v is None else (repr(v) if isinstance(v, float) else str(v)))
    t = t.str.strip().str.replace('€', '', regex=False).str.replace(' ', '', regex=False)
    ita = t.str.contains(',', regex=False)
    t = t.where(~ita, t.str.replace('.', '', regex=False).str.replace(',', '.', regex=False))
    return pd.to_numeric(t, errors='coerce')


def anno_cessazione(s):
    """anno_cessz = SINISTRA(DT_CESSZ; 4): DT_CESSZ e' testo aaaammgg.
    Se la cella fosse un numero (20250131) o una data vera, si usa lo stesso
    l'anno; vuoto se i primi 4 caratteri non sono un anno."""
    def uno(v):
        if v is None or (isinstance(v, float) and v != v):
            return None
        if hasattr(v, 'year') and not isinstance(v, str):
            return v.year
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        if isinstance(v, int) and 1 <= v < 100000:  # data Excel letta come numero seriale
            return (pd.Timestamp('1899-12-30') + pd.Timedelta(days=v)).year
        t = str(v).strip()[:4]
        return int(t) if len(t) == 4 and t.isdigit() else None
    if pd.api.types.is_datetime64_any_dtype(s):
        return s.dt.year.astype('Int64')
    # molte righe hanno lo stesso valore: una conversione per valore distinto
    distinti = {v: uno(v) for v in pd.unique(s.astype(object))} if len(s) else {}
    return s.astype(object).map(distinti).astype('Int64')


# ----------------------------------------------------------------------------
# Lettura di un file
# ----------------------------------------------------------------------------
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


def leggi_file(path):
    """Legge un file con calamine (veloce); se calamine rifiuta il file,
    lo rilegge con il lettore di riserva apri_xlsx_grezzo."""
    try:
        return _leggi_file(path, 'calamine')
    except Exception as e:  # noqa: BLE001
        if not path.lower().endswith(('.xlsx', '.xlsm')):
            raise
        r = _leggi_file(path, 'grezzo')
        r['lettore'] = 'riserva (calamine: %s)' % str(e)[:80]
        return r


def _leggi_file(path, motore):
    """Restituisce dict con: dati (DataFrame aggregabile), fogli, table2 (righe).
    Lavora in un processo separato."""
    nome_file = os.path.basename(path)
    if motore == 'grezzo':
        fogli, leggi = apri_xlsx_grezzo(path)
    else:
        try:
            from python_calamine import CalamineWorkbook
            wb = CalamineWorkbook.from_path(path)
            fogli = wb.sheet_names
            leggi = lambda n: wb.get_sheet_by_name(n).to_python(skip_empty_area=True)  # noqa: E731
        except ImportError:
            x = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
            fogli = list(x)
            leggi = lambda n: x[n].where(x[n].notna(), None).values.tolist()  # noqa: E731

    t1 = sorted([f for f in fogli if RE_TABLE1.match(f.strip())],
                key=lambda f: int(RE_TABLE1.match(f.strip()).group(1)))
    if not t1:
        raise ValueError('%s: nessun foglio table1_x' % nome_file)

    parti, info_fogli = [], []
    for f in t1:
        righe = leggi(f)
        if not righe:
            info_fogli.append((f, 0))
            continue
        # intestazione: prima riga (entro le prime 20) che contiene ANNO e IMP_LIQUIDATO
        h = None
        for i, r in enumerate(righe[:20]):
            chiavi = [_chiave(c) for c in r]
            if 'anno' in chiavi and 'impliquidato' in chiavi:
                h = i
                break
        if h is None:
            raise ValueError('%s / %s: intestazione con ANNO e IMP_LIQUIDATO non trovata'
                             % (nome_file, f))
        chiavi = [_chiave(c) for c in righe[h]]
        pos = {}
        for campo, nome in CAMPI.items():
            k = _chiave(nome)
            if k not in chiavi:
                raise ValueError('%s / %s: colonna %s mancante' % (nome_file, f, nome))
            pos[campo] = chiavi.index(k)
        dati = righe[h + 1:]
        df = pd.DataFrame({campo: [r[p] if p < len(r) else None for r in dati]
                           for campo, p in pos.items()})
        df['foglio'] = f
        df['riga'] = range(h + 2, h + 2 + len(df))      # riga Excel, per i controlli
        # righe completamente vuote (in fondo al foglio)
        vuote = df[list(CAMPI)].replace('', None).isna().all(axis=1)
        df = df[~vuote]
        parti.append(df)
        info_fogli.append((f, len(df)))

    df = pd.concat(parti, ignore_index=True) if parti else \
        pd.DataFrame(columns=list(CAMPI) + ['foglio', 'riga'])
    out = pd.DataFrame({
        'file_origine': nome_file,
        'foglio': df['foglio'],
        'riga': df['riga'],
        'codindivid': df['codindivid'].map(_norm_cella).map(
            lambda v: '' if v is None else str(v).strip()),
        'anno': a_numero(df['anno']).round().astype('Int64'),
        'mese': a_numero(df['mese']).round().astype('Int64'),
        'imp_liquidato': a_numero(df['imp_liquidato']).fillna(0.0),
        'imp_imposta': a_numero(df['imp_imposta']).fillna(0.0),
        'anno_cessz': anno_cessazione(df['dt_cessz']),
    })
    n_anno_nn = int(out['anno'].isna().sum())
    n_letti = len(out)

    # --- duplicati: stesso CODINDIVID nello stesso file (anche su fogli
    # table1_x diversi). Si tiene la prima riga (ordine dei fogli e delle
    # righe); tutte le righe dei CODINDIVID ripetuti vanno nel foglio
    # Duplicati. Le righe con CODINDIVID vuoto non si possono confrontare e
    # restano tutte.
    cod = out['codindivid']
    valido = cod != ''
    ripetuto = cod.duplicated(keep=False) & valido
    tenuta = ~(cod.duplicated(keep='first') & valido)
    dup = out[ripetuto].copy()
    if len(dup):
        firma = (dup['anno'].astype(str) + '|' + dup['mese'].astype(str) + '|' + dup['imp_liquidato'].round(2).astype(str) + '|'
                 + dup['imp_imposta'].round(2).astype(str) + '|' + dup['anno_cessz'].astype(str))
        prima = firma[tenuta[ripetuto]]
        firma_tenuta = pd.Series(prima.values, index=dup.loc[prima.index, 'codindivid'].values)
        uguale = firma.values == firma_tenuta.reindex(dup['codindivid'].values).values
        dup.insert(2, 'Esito', ['TENUTA' if t else 'SCARTATA' for t in tenuta[ripetuto]])
        dup.insert(3, 'Importi uguali alla tenuta',
                   ['' if e == 'TENUTA' else ('SI' if u else 'NO')
                    for e, u in zip(dup['Esito'], uguale)])
        n_diversi = int(((dup['Esito'] == 'SCARTATA') & (dup['Importi uguali alla tenuta'] == 'NO')).sum())
    else:
        n_diversi = 0
    n_scartati = int((~tenuta).sum())
    n_cod_vuoto = int((~valido).sum())
    out = out[tenuta]

    table2 = None
    for f in fogli:
        if f.strip().lower() == NOME_TABLE2:
            table2 = [[_norm_cella(v) for v in r] for r in leggi(f)]
            break
    return {'file': nome_file, 'percorso': path, 'dati': out, 'fogli': info_fogli,
            'table2': table2, 'anno_non_numerico': n_anno_nn, 'lettore': motore,
            'duplicati': dup, 'letti': n_letti, 'scartati': n_scartati,
            'diversi': n_diversi, 'cod_vuoto': n_cod_vuoto}


def _norm_cella(v):
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str):
        return v.strip()
    return v


def _worker(path):
    try:
        return leggi_file(path), None
    except Exception as e:  # noqa: BLE001
        return None, '%s: %s' % (os.path.basename(path), e)


# ----------------------------------------------------------------------------
# Scrittura
# ----------------------------------------------------------------------------
def scrivi_xlsx(fogli, path):
    """fogli: lista (nome, DataFrame o righe, formati {colonna: formato})."""
    tmp = path + '.tmp.xlsx'
    try:
        import xlsxwriter
    except ImportError:
        xlsxwriter = None
    if xlsxwriter is not None:
        wb = xlsxwriter.Workbook(tmp, {'constant_memory': True})
        f_head = wb.add_format({'bold': True, 'bg_color': '#DDEBF7', 'border': 1})
        cache = {}

        def fmt(n):
            if n not in cache:
                cache[n] = wb.add_format({'num_format': n})
            return cache[n]
        for nome, dati, formati in fogli:
            ws = wb.add_worksheet(nome)
            if isinstance(dati, pd.DataFrame):
                ws.write_row(0, 0, list(dati.columns), f_head)
                cols = [dati[c].astype(object).where(dati[c].notna(), None).tolist()
                        for c in dati.columns]
                ff = [fmt(formati[c]) if c in formati else None for c in dati.columns]
                for j, c in enumerate(dati.columns):
                    ws.set_column(j, j, max(12, min(40, len(str(c)) + 4)))
                for i, riga in enumerate(zip(*cols), start=1):
                    for j, v in enumerate(riga):
                        if v is None:
                            continue
                        if isinstance(v, str):
                            ws.write_string(i, j, v)
                        else:
                            ws.write(i, j, v, ff[j])
                ws.freeze_panes(1, 0)
                ws.autofilter(0, 0, len(dati), len(dati.columns) - 1)
            else:                                   # righe grezze (table2, Info)
                for i, riga in enumerate(dati):
                    for j, v in enumerate(riga):
                        if v is None or v == '':
                            continue
                        if hasattr(v, 'year'):
                            ws.write_datetime(i, j, v, fmt('dd/mm/yyyy'))
                        else:
                            ws.write(i, j, v)
        wb.close()
    else:
        from openpyxl import Workbook
        wb = Workbook(write_only=True)
        for nome, dati, formati in fogli:
            ws = wb.create_sheet(nome)
            if isinstance(dati, pd.DataFrame):
                ws.append(list(dati.columns))
                for riga in dati.astype(object).where(dati.notna(), None).itertuples(index=False):
                    ws.append(list(riga))
            else:
                for riga in dati:
                    ws.append(list(riga))
        wb.save(tmp)
    os.replace(tmp, path)


# ----------------------------------------------------------------------------
def main():
    t0 = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument('elenco')
    ap.add_argument('output')
    ap.add_argument('--dettaglio', action='store_true')
    a = ap.parse_args()

    grezzo = open(a.elenco, 'rb').read()
    try:                                   # UTF-8, oppure codifica di Windows (VBA)
        testo = grezzo.decode('utf-8-sig')
    except UnicodeDecodeError:
        testo = grezzo.decode('cp1252')
    files = [r.strip() for r in testo.splitlines() if r.strip()]
    if not files:
        raise RuntimeError('nessun file di origine indicato')
    mancanti = [f for f in files if not os.path.exists(f)]
    if mancanti:
        raise RuntimeError('file non trovati: ' + '; '.join(mancanti[:5]))

    n_proc = min(len(files), max(1, (os.cpu_count() or 2) - 1))
    if n_proc > 1:
        with ProcessPoolExecutor(max_workers=n_proc) as ex:
            risultati = list(ex.map(_worker, files))
    else:
        risultati = [_worker(f) for f in files]
    errori = [e for _, e in risultati if e]
    if errori:
        raise RuntimeError(' | '.join(errori[:5]))
    ris = [r for r, _ in risultati]

    # --- table1: accodamento e matrice aggregata
    tutti = pd.concat([r['dati'] for r in ris], ignore_index=True)
    n_record = len(tutti)                                 # dopo la depurazione
    n_letti = sum(r['letti'] for r in ris)
    n_scartati = sum(r['scartati'] for r in ris)
    n_diversi = sum(r['diversi'] for r in ris)
    tutti['_benef'] = (tutti['imp_liquidato'] > 0).astype(int)
    matrice = (tutti.groupby(['file_origine', 'anno', 'mese', 'anno_cessz'], dropna=False, sort=True)
               .agg(imp_liquidato=('imp_liquidato', 'sum'),
                    imp_imposta=('imp_imposta', 'sum'),
                    n_record=('imp_liquidato', 'size'),
                    beneficiari=('_benef', 'sum'))
               .reset_index())
    matrice = matrice[['file_origine', 'anno', 'mese', 'imp_liquidato', 'imp_imposta',
                       'anno_cessz', 'n_record', 'beneficiari']]
    n_benef = int(tutti['_benef'].sum())
    tutti = tutti.drop(columns='_benef')

    # duplicati: sempre e solo in un CSV accanto all'output (mai nel file Excel);
    # scritto anche se vuoto (solo intestazione), cosi' non resta quello di
    # un'elaborazione precedente
    col_dup = ['file_origine', 'codindivid', 'Esito', 'Importi uguali alla tenuta',
               'foglio', 'riga', 'anno', 'mese', 'imp_liquidato', 'imp_imposta', 'anno_cessz']
    duplicati = pd.concat([r['duplicati'] for r in ris], ignore_index=True) \
        .reindex(columns=col_dup)
    # righe dello stesso codice vicine (prima la tenuta, poi le scartate)
    duplicati = duplicati.sort_values(['file_origine', 'codindivid'], kind='stable')
    csv_dup = os.path.splitext(a.output)[0] + '_duplicati.csv'
    tmp_dup = csv_dup + '.tmp'
    duplicati.to_csv(tmp_dup, sep=';', decimal=',', index=False, encoding='utf-8-sig')
    os.replace(tmp_dup, csv_dup)
    if len(matrice) > MAX_RIGHE_XLSX:
        raise RuntimeError('matrice di %d righe: troppe per Excel' % len(matrice))

    # --- table2: confronto tra i file
    rif = ris[0]['table2']
    esiti = []
    for r in ris:
        if r['table2'] is None:
            esiti.append('MANCANTE')
        elif rif is None:
            esiti.append('-')
        else:
            esiti.append('UGUALE' if r['table2'] == rif else 'DIVERSA')
    uguali = all(e == 'UGUALE' for e in esiti)

    # --- Info
    info = [['Elaborazione del', time.strftime('%d/%m/%Y %H:%M')],
            ['File di origine', len(ris)],
            ['Record letti', n_letti],
            ['Duplicati scartati (stesso CODINDIVID nello stesso file)', n_scartati],
            ['  di cui con importi diversi dalla riga tenuta', n_diversi],
            ['Record dopo la depurazione', n_record],
            ['Beneficiari (record con IMP_LIQUIDATO > 0)', n_benef],
            ['Righe della matrice table1', len(matrice)],
            ['table2 uguale in tutti i file', 'SI' if uguali else 'NO'],
            ['table2 copiata da', ris[0]['file']],
            ['Duplicati (tutte le righe dei CODINDIVID ripetuti)',
             '%s (%d righe)' % (os.path.basename(csv_dup), len(duplicati))],
            [],
            ['File', 'Fogli table1_x', 'Record letti', 'Duplicati scartati',
             'di cui importi diversi', 'CODINDIVID vuoto', 'Record dopo depurazione',
             'Beneficiari', 'IMP_LIQUIDATO', 'IMP_IMPOSTA',
             'ANNO non numerico', 'table2_1 rispetto al primo file', 'Dettaglio fogli',
             'Lettore']]
    for r, e in zip(ris, esiti):
        d = r['dati']
        info.append([r['file'], len(r['fogli']), r['letti'], r['scartati'], r['diversi'],
                     r['cod_vuoto'], len(d), int((d['imp_liquidato'] > 0).sum()),
                     float(d['imp_liquidato'].sum()),
                     float(d['imp_imposta'].sum()), r['anno_non_numerico'], e,
                     ', '.join('%s=%d' % f for f in r['fogli']), r['lettore']])

    formati = {'imp_liquidato': '#,##0.00', 'imp_imposta': '#,##0.00',
               'anno': '0', 'mese': '0', 'anno_cessz': '0', 'n_record': '#,##0', 'beneficiari': '#,##0',
               'riga': '0'}
    scrivi_xlsx([('table1', matrice, formati),
                 ('table2', rif or [['table2_1 non presente nel primo file']], {}),
                 ('Info', info, {})], a.output)

    if a.dettaglio:
        base = os.path.splitext(a.output)[0] + '_dettaglio'
        tutti.to_parquet(base + '.parquet', index=False)
        tutti.to_csv(base + '.csv', sep=';', decimal=',', index=False, encoding='utf-8-sig')

    print('OK|%d|%d|%d|%d|%s|%.1f|%.2f|%.2f|%d|%d|%d|%d|%d' % (
        len(ris), sum(len(r['fogli']) for r in ris), n_record, len(matrice),
        'SI' if uguali else 'NO', time.time() - t0,
        tutti['imp_liquidato'].sum(), tutti['imp_imposta'].sum(),
        sum(r['anno_non_numerico'] for r in ris), n_letti, n_scartati, n_benef, n_diversi)
        + '|' + csv_dup)


if __name__ == '__main__':
    try:
        main()
    except Exception as e:  # noqa: BLE001
        print('ERRORE|%s' % e)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)
