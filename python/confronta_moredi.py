#!/usr/bin/env python3
"""
confronta_moredi.py
Uso: python confronta_moredi.py <moredi_1> <moredi_2> <output_xlsx> [--anno 2026]

Confronta due file "moredi" estratti in date diverse (consolidati creati da
OneriQuota100 in .csv/.parquet, oppure file .xlsx/.xls con lo stesso
tracciato; nomi di colonna riconosciuti anche se scritti diversamente), agganciandoli
per Num Domanda.

  - si tengono solo le domande con Onere <anno> > 0 in ALMENO uno dei due file
  - campi riportati (una volta sola):
      Num Domanda, Id Univoco, Settore, Fondo, Data Presentazione,
      Decorrenza Onere, Scadenza Onere, Importo Mensile Pensione (€),
      Onere Complessivo (€)
    presi dal SECONDO file; se la domanda c'e' solo nel primo, dal primo
  - Onere <anno> (€) primo file, Onere <anno> (€) secondo file,
    Differenza Onere <anno> (€) = secondo - primo (assente = 0)
  - Presenza = Entrambi / Solo primo file / Solo secondo file

Formati: date dd/mm/aaaa, oneri con separatore delle migliaia e senza
decimali (solo formato: il valore resta esatto), importo mensile con 2
decimali.

Output su stdout (letto dalla macro VBA ConfrontaMoredi.bas):
  OK|righe_1|righe_2|entrambi|solo_primo|solo_secondo|righe_output|
    totale_1|totale_2|differenza|secondi
  oppure  ERRORE|messaggio
"""
import os
import re
import sys
import time
import argparse
import traceback

import pandas as pd

COL_DOM = 'Num Domanda'
COL_ULTVAR = 'Data Ultima Var'
CAMPI = ['Num Domanda', 'Id Univoco', 'Settore', 'Fondo', 'Data Presentazione',
         'Decorrenza Onere', 'Scadenza Onere', 'Importo Mensile Pensione (€)',
         'Onere Complessivo (€)']
# campi che, se mancano in un file, restano vuoti invece di dare errore
FACOLTATIVI = ['Settore', 'Fondo']
MAX_RIGHE_XLSX = 1_048_575


# ----------------------------------------------------------------------------
# Lettura di un file moredi in qualunque formato (blocco identico in
# confronta_moredi.py e abbina_moredi_pop.py)
# ----------------------------------------------------------------------------
COLONNE_MOREDI = [
    'Num Domanda', 'Id Univoco', 'Sesso', 'Data Nascita', 'Data Presentazione',
    'Bimestre', 'Trimestre', 'Stato', 'Data Ultima Var', 'Patronato', 'Ufficio',
    'Regione', 'Provincia', 'Sede', 'Fonte', 'Settore', 'Gestione', 'Fondo',
    'Decorrenza Finestra Presunta', 'Decorrenza Onere', 'Scadenza Onere',
    'Importo Mensile Pensione (€)', 'Onere Complessivo (€)'] + \
    ['Onere %d (€)' % a for a in range(2019, 2041)] + \
    ['Pensione Eliminata', 'Descrizione Prodotto', 'File']
DATE_MOREDI = ['Data Nascita', 'Data Presentazione', 'Data Ultima Var',
               'Decorrenza Onere', 'Scadenza Onere']


def _chiave(nome):
    """'Onere 2026 (€)', 'onere_2026', 'ONERE 2026' -> 'onere2026'."""
    return re.sub(r'[\s_().€\-]', '', str(nome).lower())


def _leggi_csv_moredi(path):
    """CSV con separatore e codifica qualsiasi (UTF-8 del consolidato, oppure
    ANSI/Windows-1252 se salvato da Excel)."""
    for enc in ('utf-8-sig', 'cp1252'):
        try:
            with open(path, encoding=enc) as fh:
                prima = fh.readline()
            break
        except UnicodeDecodeError:
            continue
    sep = max([';', ',', '\t', '|'], key=prima.count)
    return pd.read_csv(path, sep=sep, dtype=str, encoding=enc, keep_default_na=False)


def _leggi_excel_moredi(path):
    """.xlsx/.xls/.xlsm: legge i fogli che hanno l'intestazione 'Num Domanda'
    (nelle prime 50 righe) e li mette insieme."""
    try:
        from python_calamine import CalamineWorkbook
        wb = CalamineWorkbook.from_path(path)
        fogli = [wb.get_sheet_by_name(n).to_python(skip_empty_area=True)
                 for n in wb.sheet_names]
    except ImportError:
        x = pd.read_excel(path, header=None, sheet_name=None, dtype=object)
        fogli = [d.where(d.notna(), None).values.tolist() for d in x.values()]
    parti = []
    for righe in fogli:
        for i, r in enumerate(righe[:50]):
            if any(_chiave(v) == 'numdomanda' for v in r):
                header = [str(v).strip() if v is not None else '' for v in r]
                n = len(header)
                dati = [list(x[:n]) + [None] * (n - len(x)) for x in righe[i + 1:]]
                df = pd.DataFrame(dati, columns=header)
                parti.append(df.loc[:, [c for c in df.columns if c]])
                break
    if not parti:
        raise ValueError("nessun foglio di %s ha la colonna 'Num Domanda'"
                         % os.path.basename(path))
    return pd.concat(parti, ignore_index=True)


def _a_numero(v):
    if v is None or v == '':
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace('€', '').replace(' ', '')
    if ',' in s:                          # formato italiano 1.234,56
        s = s.replace('.', '').replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return 0.0


def _a_data(v):
    if v is None or v == '':
        return pd.NaT
    if isinstance(v, (int, float)):       # numero seriale di Excel
        return pd.Timestamp('1899-12-30') + pd.Timedelta(days=float(v))
    if hasattr(v, 'year'):
        return pd.Timestamp(v)
    s = str(v).strip()[:10]
    for f in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y'):
        try:
            return pd.to_datetime(s, format=f)
        except ValueError:
            pass
    return pd.NaT


def leggi_moredi(path):
    """Legge un file moredi .parquet / .csv / .xlsx / .xls e lo restituisce con
    i nomi di colonna standard del consolidato (riconosciuti anche se scritti
    diversamente: maiuscole, spazi, senza '(€)'), importi come numeri e date
    come date. Se si sceglie un .csv e accanto c'e' il .parquet omonimo, si
    usa il .parquet (stesso contenuto, molto piu' veloce)."""
    base, ext = os.path.splitext(path)
    ext = ext.lower()
    if ext == '.csv' and os.path.exists(base + '.parquet'):
        path, ext = base + '.parquet', '.parquet'
    if ext == '.parquet':
        df = pd.read_parquet(path)
    elif ext in ('.csv', '.txt'):
        df = _leggi_csv_moredi(path)
    else:
        df = _leggi_excel_moredi(path)

    std = {_chiave(c): c for c in COLONNE_MOREDI}
    df = df.rename(columns={c: std.get(_chiave(c), c) for c in df.columns})
    df = df.loc[:, ~df.columns.duplicated()]
    for c in df.columns:
        s = df[c]
        if isinstance(s.dtype, pd.CategoricalDtype):
            s = df[c] = s.astype(str)
        solo_testo = (pd.api.types.is_string_dtype(s) or pd.api.types.is_object_dtype(s)) \
            and s.map(lambda v: v is None or isinstance(v, str)).all()
        if c in DATE_MOREDI:
            if pd.api.types.is_datetime64_any_dtype(s):
                continue
            if solo_testo:                # veloce: conversione dell'intera colonna
                t = s.fillna('').astype(str).str.strip().str[:10]
                d = pd.to_datetime(t, format='%d/%m/%Y', errors='coerce')
                d = d.fillna(pd.to_datetime(t, format='%Y-%m-%d', errors='coerce'))
                df[c] = d
            else:                         # misto (date Excel, numeri seriali, testo)
                df[c] = pd.to_datetime(s.map(_a_data), errors='coerce')
        elif '(€)' in c or c in ('Bimestre', 'Trimestre'):
            if pd.api.types.is_numeric_dtype(s):
                continue
            if solo_testo:
                t = s.fillna('').astype(str).str.strip().str.replace('€', '', regex=False) \
                    .str.replace(' ', '', regex=False)
                ita = t.str.contains(',', regex=False)
                t = t.where(~ita, t.str.replace('.', '', regex=False)
                            .str.replace(',', '.', regex=False))
                df[c] = pd.to_numeric(t, errors='coerce').fillna(0.0)
            else:
                df[c] = s.map(_a_numero).astype(float)
    return df


def carica_moredi(path, col_onere):
    df = leggi_moredi(path)
    nome = os.path.basename(path)
    for c in FACOLTATIVI:
        if c not in df.columns:
            df[c] = ''
    for c in CAMPI + [col_onere]:
        if c not in df.columns:
            raise ValueError("colonna '%s' assente in %s" % (c, nome))
    df[COL_DOM] = df[COL_DOM].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    df['Id Univoco'] = df['Id Univoco'].astype(str).str.strip() \
        .str.replace(r'\.0$', '', regex=True)
    df = df[df[COL_DOM] != '']
    # difesa: se una domanda fosse ripetuta, tieni la variazione piu' recente
    if COL_ULTVAR in df.columns:
        df = df.sort_values(COL_ULTVAR, na_position='first', kind='stable')
    n = len(df)
    df = df.drop_duplicates(COL_DOM, keep='last')
    return df[CAMPI + [col_onere]].copy(), n


def scrivi_xlsx_openpyxl(df, tmp, foglio, blocca):
    """Ripiego se xlsxwriter non e' installato: openpyxl in modalita'
    write_only, con gli stessi formati (date dd/mm/aaaa, oneri senza
    decimali, altri importi con 2 decimali, interi senza decimali)."""
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook(write_only=True)
    ws = wb.create_sheet(foglio)
    ws.freeze_panes = blocca
    fmt, colonne = [], []
    for i, c in enumerate(df.columns, start=1):
        s = df[c]
        ws.column_dimensions[get_column_letter(i)].width = min(max(10, len(c) + 2), 40)
        if pd.api.types.is_datetime64_any_dtype(s):
            fmt.append('DD/MM/YYYY')
            s = s.astype(object).where(s.notna(), None)
        elif 'onere' in c.lower():
            fmt.append('#,##0')
        elif pd.api.types.is_float_dtype(s) and (s.dropna() % 1 == 0).all():
            fmt.append(None)
        elif pd.api.types.is_numeric_dtype(s):
            fmt.append('#,##0.00')
        else:
            fmt.append(None)
        colonne.append(s.astype(object).where(s.notna(), None).tolist())

    testa = []
    for c in df.columns:
        cel = WriteOnlyCell(ws, value=c)
        cel.font = Font(bold=True)
        cel.fill = PatternFill('solid', fgColor='DDEBF7')
        testa.append(cel)
    ws.append(testa)
    for riga in zip(*colonne):
        celle = []
        for j, v in enumerate(riga):
            if v is None or v == '' or isinstance(v, str):
                celle.append(v if v != '' else None)
                continue
            f = fmt[j] or ('DD/MM/YYYY' if hasattr(v, 'year') else None)
            if f:
                cel = WriteOnlyCell(ws, value=v)
                cel.number_format = f
                celle.append(cel)
            else:
                celle.append(v)
        ws.append(celle)
    ws.auto_filter.ref = 'A1:%s%d' % (get_column_letter(len(df.columns)), len(df) + 1)
    wb.save(tmp)


def scrivi_xlsx(df, path):
    tmp = path + '.tmp.xlsx'
    try:
        import xlsxwriter   # piu' veloce; se manca si usa openpyxl
    except ImportError:
        scrivi_xlsx_openpyxl(df, tmp, 'Confronto', 'B2')
        os.replace(tmp, path)
        return
    wb = xlsxwriter.Workbook(tmp, {'constant_memory': True})
    f_data = wb.add_format({'num_format': 'dd/mm/yyyy'})
    f_onere = wb.add_format({'num_format': '#,##0'})
    f_imp = wb.add_format({'num_format': '#,##0.00'})
    f_head = wb.add_format({'bold': True, 'bg_color': '#DDEBF7', 'border': 1,
                            'text_wrap': True, 'valign': 'top'})
    ws = wb.add_worksheet('Confronto')
    colonne, fmt, e_data = [], [], []
    for i, c in enumerate(df.columns):
        s = df[c]
        if pd.api.types.is_datetime64_any_dtype(s):          # data -> seriale Excel
            s = (s - pd.Timestamp('1899-12-30')).dt.total_seconds() / 86400
            fmt.append(f_data)
            e_data.append(True)
        else:
            e_data.append(False)
            if 'onere' in c.lower():
                fmt.append(f_onere)
            elif pd.api.types.is_numeric_dtype(s):
                fmt.append(f_imp)
            else:
                fmt.append(None)
        colonne.append(s.astype(object).where(s.notna(), None).tolist())
        ws.set_column(i, i, 16 if i else 18)
    ws.set_row(0, 45)
    ws.freeze_panes(1, 1)
    ws.autofilter(0, 0, len(df), len(df.columns) - 1)
    ws.write_row(0, 0, list(df.columns), f_head)
    wn, wstr = ws.write_number, ws.write_string
    for i, riga in enumerate(zip(*colonne), start=1):
        for j, v in enumerate(riga):
            if v is None or v == '':
                continue
            if isinstance(v, str):
                wstr(i, j, v)
            else:
                wn(i, j, v, fmt[j])
    wb.close()
    os.replace(tmp, path)


def main():
    t0 = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument('moredi1')
    ap.add_argument('moredi2')
    ap.add_argument('output')
    ap.add_argument('--anno', default='2026')
    a = ap.parse_args()
    col = 'Onere %s (€)' % a.anno
    c1, c2 = col + ' primo file', col + ' secondo file'
    c_diff = 'Differenza Onere %s (€) (secondo - primo)' % a.anno

    m1, n1 = carica_moredi(a.moredi1, col)
    m2, n2 = carica_moredi(a.moredi2, col)

    m = m1.merge(m2, on=COL_DOM, how='outer', suffixes=('_1', '_2'), indicator=True)
    m['Presenza'] = m['_merge'].map({'both': 'Entrambi', 'left_only': 'Solo primo file',
                                     'right_only': 'Solo secondo file'}).astype(str)
    out = pd.DataFrame({COL_DOM: m[COL_DOM]})
    # campi descrittivi: dal secondo file, se manca dal primo
    for c in CAMPI[1:]:
        out[c] = m[c + '_2'].where(m['_merge'] != 'left_only', m[c + '_1'])
    out[c1] = m[col + '_1'].fillna(0.0)
    out[c2] = m[col + '_2'].fillna(0.0)
    out[c_diff] = out[c2] - out[c1]
    out['Presenza'] = m['Presenza']

    # solo domande con onere > 0 in almeno uno dei due file
    out = out[(out[c1] > 0) | (out[c2] > 0)].sort_values(COL_DOM).reset_index(drop=True)
    if len(out) > MAX_RIGHE_XLSX:
        raise RuntimeError('%d righe: troppe per un foglio Excel' % len(out))
    scrivi_xlsx(out, a.output)

    conta = out['Presenza'].value_counts()
    print('OK|%d|%d|%d|%d|%d|%d|%.0f|%.0f|%.0f|%.1f' % (
        n1, n2, conta.get('Entrambi', 0), conta.get('Solo primo file', 0),
        conta.get('Solo secondo file', 0), len(out), out[c1].sum(), out[c2].sum(),
        out[c_diff].sum(), time.time() - t0))


if __name__ == '__main__':
    try:
        main()
    except Exception as e:  # noqa: BLE001
        print('ERRORE|%s' % e)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)
