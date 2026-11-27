#!/usr/bin/env python3
"""
confronta_moredi.py
Uso: python confronta_moredi.py <moredi_1> <moredi_2> <output_xlsx> [--anno 2026]

Confronta due file "moredi" (consolidati creati da OneriQuota100 /
oneri_quota100.py, .csv o .parquet) estratti in date diverse, agganciandoli
per Num Domanda.

  - si tengono solo le domande con Onere <anno> > 0 in ALMENO uno dei due file
  - campi riportati (una volta sola):
      Num Domanda, Id Univoco, Data Presentazione, Decorrenza Onere,
      Scadenza Onere, Importo Mensile Pensione (€), Onere Complessivo (€)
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
import sys
import time
import argparse
import traceback

import pandas as pd

COL_DOM = 'Num Domanda'
COL_ULTVAR = 'Data Ultima Var'
CAMPI = ['Num Domanda', 'Id Univoco', 'Data Presentazione', 'Decorrenza Onere',
         'Scadenza Onere', 'Importo Mensile Pensione (€)', 'Onere Complessivo (€)']
DATE = ['Data Presentazione', 'Decorrenza Onere', 'Scadenza Onere', 'Data Ultima Var']
MAX_RIGHE_XLSX = 1_048_575


def carica_moredi(path, col_onere):
    base, ext = os.path.splitext(path)
    if ext.lower() == '.csv' and os.path.exists(base + '.parquet'):
        path = base + '.parquet'          # stesso contenuto, molto piu' veloce
    if path.lower().endswith('.parquet'):
        df = pd.read_parquet(path)
    else:  # CSV del consolidato: separatore ';', decimali ','
        df = pd.read_csv(path, sep=';', dtype=str, encoding='utf-8-sig',
                         keep_default_na=False)
        for c in df.columns:
            if '(€)' in c:
                df[c] = pd.to_numeric(df[c].str.replace('.', '', regex=False)
                                      .str.replace(',', '.', regex=False),
                                      errors='coerce').fillna(0.0)
            elif c in DATE:
                df[c] = pd.to_datetime(df[c], format='%d/%m/%Y', errors='coerce')
    nome = os.path.basename(path)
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


def scrivi_xlsx(df, path):
    import xlsxwriter
    tmp = path + '.tmp.xlsx'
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
