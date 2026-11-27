#!/usr/bin/env python3
"""
abbina_moredi_pop.py
Uso: python abbina_moredi_pop.py <moredi> <decodifica> <pop> <output_xlsx> [opzioni]

  <moredi>      file consolidato creato da OneriQuota100 / oneri_quota100.py
                (<nome>_consolidato.parquet oppure .csv). Se si indica il
                .csv e accanto c'e' il .parquet, si usa il .parquet (molto
                piu' veloce): il contenuto e' lo stesso.
  <decodifica>  file con ID, Codice fiscale, Anno (.xls/.xlsx/.csv). Le
                righe ripetute per i diversi anni vengono ridotte a una
                per ID.
  <pop>         file da agganciare per Codice fiscale (.xls/.xlsx/.csv)
  <output_xlsx> file Excel prodotto

Passi:
  1. moredi: si tengono solo le righe con Onere 2026 > 0 OPPURE
     Onere 2027 > 0
  2. Id Univoco di moredi -> Codice fiscale tramite <decodifica>
  3. aggancio per Codice fiscale con <pop> (full outer join)
  4. output, foglio "Abbinamento":
       Codice Fiscale | Presenza | pop.<campi di pop> | moredi.<campi di moredi>
     Presenza = "Entrambi" / "Solo moredi" / "Solo pop" /
                "Solo moredi - ID non decodificato" (ID assente nella
                decodifica: il codice fiscale non e' noto)

Le colonne ID e Codice fiscale dei file decodifica e pop vengono
individuate da sole: il Codice fiscale dal contenuto (formato a 16
caratteri, omocodie comprese), l'ID dal nome della colonna. Se
l'individuazione non va bene si possono forzare con:
  --col-id-dec  "<nome colonna ID nel file decodifica>"
  --col-cf-dec  "<nome colonna CF nel file decodifica>"
  --col-cf-pop  "<nome colonna CF nel file pop>"
  --anni 2026,2027   anni degli oneri usati per il filtro (default 2026,2027)

Output su stdout (letto dalla macro VBA AbbinaMorediPop.bas):
  OK|moredi_tot|moredi_filtrate|id_non_decodificati|id_con_piu_cf|pop_righe|
    entrambi|solo_moredi|solo_pop|cf_ripetuti_pop|righe_output|secondi|colonne
  oppure  ERRORE|messaggio
"""
import os
import re
import sys
import time
import argparse
import traceback

import pandas as pd

RE_CF = re.compile(r'^[A-Z]{6}[0-9LMNPQRSTUV]{2}[A-Z][0-9LMNPQRSTUV]{2}[A-Z]'
                   r'[0-9LMNPQRSTUV]{3}[A-Z]$')
COL_ID_MOREDI = 'Id Univoco'
MAX_RIGHE_XLSX = 1_048_575
DATE_MOREDI = ['Data Nascita', 'Data Presentazione', 'Data Ultima Var',
               'Decorrenza Onere', 'Scadenza Onere']


# ----------------------------------------------------------------------------
# Lettura
# ----------------------------------------------------------------------------
def leggi_tabella(path):
    """Primo foglio (o CSV) come DataFrame; header = prima riga. Dai file Excel
    si mantengono i tipi originali (numeri, date), cosi' finiscono nell'output
    come numeri e date veri; ID e CF vengono normalizzati a testo a parte."""
    ext = os.path.splitext(path)[1].lower()
    if ext == '.parquet':
        return pd.read_parquet(path)
    if ext in ('.csv', '.txt'):
        return pd.read_csv(path, sep=None, engine='python', dtype=str,
                           encoding='utf-8-sig', keep_default_na=False)
    try:
        from python_calamine import CalamineWorkbook
        rows = CalamineWorkbook.from_path(path).get_sheet_by_index(0) \
            .to_python(skip_empty_area=True)
    except ImportError:
        rows = pd.read_excel(path, header=None, dtype=str).fillna('').values.tolist()
    if not rows:
        raise ValueError('file vuoto: ' + os.path.basename(path))
    header = [str(c).strip() for c in rows[0]]
    # nomi vuoti o ripetuti -> resi unici
    visti = {}
    for i, h in enumerate(header):
        h = h or 'Colonna_%d' % (i + 1)
        if h in visti:
            visti[h] += 1
            h = '%s_%d' % (h, visti[h])
        else:
            visti[h] = 1
        header[i] = h
    df = pd.DataFrame(rows[1:], columns=header)
    for c in df.columns:
        df[c] = df[c].map(cella)
    return df


def cella(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)               # 232394.0 -> 232394
    if isinstance(v, str):
        return v.strip()
    return v


def norm_id(s):
    s = s.map(lambda v: '' if v is None else str(int(v)) if isinstance(v, float)
              and v == v and v.is_integer() else str(v))
    s = s.str.strip().str.replace(r'\.0$', '', regex=True)
    s = s.str.lstrip('0')            # "000232394" e "232394" sono lo stesso ID
    return s.replace({'nan': '', 'None': ''})


def norm_cf(s):
    return s.map(lambda v: '' if v is None else str(v)).str.strip().str.upper().str.replace(' ', '', regex=False) \
        .replace({'NAN': '', 'NONE': ''})


def trova_col_cf(df, forzata, nome_file):
    if forzata:
        if forzata not in df.columns:
            raise ValueError("colonna '%s' non trovata in %s" % (forzata, nome_file))
        return forzata
    migliore, quota_max = None, 0.0
    campione = df.head(2000)
    for c in df.columns:
        v = norm_cf(campione[c])
        v = v[v != '']
        if len(v) == 0:
            continue
        quota = v.str.match(RE_CF).mean()
        if quota > quota_max:
            migliore, quota_max = c, quota
    if quota_max < 0.5:
        raise ValueError('nessuna colonna con codici fiscali in %s: usa --col-cf-...'
                         % nome_file)
    return migliore


def trova_col_id(df, forzata, escludi, nome_file):
    if forzata:
        if forzata not in df.columns:
            raise ValueError("colonna '%s' non trovata in %s" % (forzata, nome_file))
        return forzata
    cand = [c for c in df.columns if c != escludi]
    for c in cand:                                   # nome esatto
        if c.strip().lower() in ('id', 'id univoco', 'idunivoco', 'identificativo',
                                 'id_univoco'):
            return c
    for c in cand:                                   # nome che contiene "id"
        if re.search(r'(^|[^a-z])id([^a-z]|$)|identific', c.lower()):
            return c
    raise ValueError('colonna ID non individuata in %s (colonne: %s): usa --col-id-dec'
                     % (nome_file, ', '.join(df.columns)))


def carica_moredi(path, anni):
    base, ext = os.path.splitext(path)
    if ext.lower() == '.csv' and os.path.exists(base + '.parquet'):
        path = base + '.parquet'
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
            elif c in DATE_MOREDI:
                df[c] = pd.to_datetime(df[c], format='%d/%m/%Y', errors='coerce')
    if COL_ID_MOREDI not in df.columns:
        raise ValueError("colonna '%s' assente nel file moredi" % COL_ID_MOREDI)
    col_anni = []
    for a in anni:
        c = 'Onere %s (€)' % a
        if c not in df.columns:
            raise ValueError("colonna '%s' assente nel file moredi" % c)
        col_anni.append(c)
    for c in df.columns:  # le colonne "category" del parquet complicano il merge
        if isinstance(df[c].dtype, pd.CategoricalDtype):
            df[c] = df[c].astype(str)
    n_tot = len(df)
    filtro = (df[col_anni] > 0).any(axis=1)
    return df[filtro].copy(), n_tot


# ----------------------------------------------------------------------------
def scrivi_xlsx(df, path):
    """Scrive il foglio "Abbinamento". Con xlsxwriter scrive cella per cella in
    modalita' constant_memory: ~2,5 volte piu' veloce di DataFrame.to_excel e
    con memoria costante. Senza xlsxwriter ripiega su pandas/openpyxl."""
    tmp = path + '.tmp.xlsx'
    try:
        import xlsxwriter
    except ImportError:
        with pd.ExcelWriter(tmp, engine='openpyxl') as xw:
            df.to_excel(xw, sheet_name='Abbinamento', index=False)
            ws = xw.sheets['Abbinamento']
            ws.freeze_panes = 'C2'
            ws.auto_filter.ref = ws.dimensions
        os.replace(tmp, path)
        return

    wb = xlsxwriter.Workbook(tmp, {'constant_memory': True})
    f_data = wb.add_format({'num_format': 'dd/mm/yyyy'})
    f_num = wb.add_format({'num_format': '#,##0.00'})
    f_head = wb.add_format({'bold': True, 'bg_color': '#DDEBF7', 'border': 1})
    ws = wb.add_worksheet('Abbinamento')

    colonne, tipi = [], []
    for i, c in enumerate(df.columns):
        s = df[c]
        if pd.api.types.is_datetime64_any_dtype(s):      # data -> seriale Excel
            s = (s - pd.Timestamp('1899-12-30')).dt.total_seconds() / 86400
            tipi.append(1)
        elif pd.api.types.is_float_dtype(s):
            tipi.append(2)
        elif pd.api.types.is_numeric_dtype(s):
            tipi.append(3)
        else:
            tipi.append(0)
        colonne.append(s.astype(object).where(s.notna(), None).tolist())
        ws.set_column(i, i, min(max(10, len(c) + 2), 40))
    ws.freeze_panes(1, 2)
    ws.autofilter(0, 0, len(df), len(df.columns) - 1)
    ws.write_row(0, 0, list(df.columns), f_head)

    wn, wstr = ws.write_number, ws.write_string
    for i, riga in enumerate(zip(*colonne), start=1):
        for j, v in enumerate(riga):
            if v is None or v == '':
                continue
            t = tipi[j]
            if t == 1:
                wn(i, j, v, f_data)
            elif t == 2:
                wn(i, j, v, f_num)
            elif t == 3:
                wn(i, j, v)
            elif isinstance(v, str):
                wstr(i, j, v)
            elif isinstance(v, bool):
                ws.write_boolean(i, j, v)
            elif isinstance(v, (int, float)):           # colonne miste (pop)
                wn(i, j, v)
            elif hasattr(v, 'year'):                    # date da Excel (pop)
                ws.write_datetime(i, j, v, f_data)
            else:
                wstr(i, j, str(v))
    wb.close()
    os.replace(tmp, path)


def main():
    t0 = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument('moredi')
    ap.add_argument('decodifica')
    ap.add_argument('pop')
    ap.add_argument('output')
    ap.add_argument('--col-id-dec')
    ap.add_argument('--col-cf-dec')
    ap.add_argument('--col-cf-pop')
    ap.add_argument('--anni', default='2026,2027')
    a = ap.parse_args()
    anni = [x.strip() for x in a.anni.split(',') if x.strip()]

    # 1. moredi filtrato
    mor, n_mor_tot = carica_moredi(a.moredi, anni)
    mor['_id'] = norm_id(mor[COL_ID_MOREDI])

    # 2. decodifica ID -> CF (una riga per ID)
    dec = leggi_tabella(a.decodifica)
    nd = os.path.basename(a.decodifica)
    c_cf = trova_col_cf(dec, a.col_cf_dec, nd)
    c_id = trova_col_id(dec, a.col_id_dec, c_cf, nd)
    dec = pd.DataFrame({'_id': norm_id(dec[c_id]), 'Codice Fiscale': norm_cf(dec[c_cf])})
    dec = dec[(dec['_id'] != '') & (dec['Codice Fiscale'] != '')].drop_duplicates()
    n_cf_per_id = dec.groupby('_id')['Codice Fiscale'].nunique()
    id_multi = n_cf_per_id[n_cf_per_id > 1].index
    # se un ID avesse piu' CF (non dovrebbe), si tiene il primo e lo si segnala
    dec = dec.drop_duplicates('_id')

    mor = mor.merge(dec, on='_id', how='left')
    mor['Codice Fiscale'] = mor['Codice Fiscale'].fillna('')
    n_non_dec = int((mor['Codice Fiscale'] == '').sum())

    # 3. pop
    pop = leggi_tabella(a.pop)
    c_cf_pop = trova_col_cf(pop, a.col_cf_pop, os.path.basename(a.pop))
    cf_pop = norm_cf(pop[c_cf_pop])
    n_pop = len(pop)
    pop = pop.add_prefix('pop.')
    pop['Codice Fiscale'] = cf_pop
    pop = pop[pop['Codice Fiscale'] != '']
    n_cf_rip_pop = int(pop['Codice Fiscale'].duplicated().sum())

    mor_cols = [c for c in mor.columns if c not in ('_id', 'Codice Fiscale')]
    mor_out = mor[['Codice Fiscale'] + mor_cols].rename(
        columns={c: 'moredi.' + c for c in mor_cols})
    con_cf = mor_out[mor_out['Codice Fiscale'] != '']
    senza_cf = mor_out[mor_out['Codice Fiscale'] == '']

    m = con_cf.merge(pop, on='Codice Fiscale', how='outer', indicator=True)
    m['Presenza'] = m['_merge'].map({'both': 'Entrambi', 'left_only': 'Solo moredi',
                                     'right_only': 'Solo pop'}).astype(str)
    m = m.drop(columns='_merge')
    if len(senza_cf):
        s = senza_cf.copy()
        s['Presenza'] = 'Solo moredi - ID non decodificato'
        m = pd.concat([m, s], ignore_index=True)

    pop_cols = [c for c in pop.columns if c != 'Codice Fiscale']
    mor_cols_out = ['moredi.' + c for c in mor_cols]
    m = m[['Codice Fiscale', 'Presenza'] + pop_cols + mor_cols_out]
    ordine = {'Entrambi': 0, 'Solo moredi': 1, 'Solo moredi - ID non decodificato': 2,
              'Solo pop': 3}
    m = m.sort_values(['Presenza', 'Codice Fiscale'],
                      key=lambda s: s.map(ordine) if s.name == 'Presenza' else s,
                      kind='stable').reset_index(drop=True)

    if len(m) > MAX_RIGHE_XLSX:
        raise RuntimeError('%d righe: troppe per un foglio Excel' % len(m))
    scrivi_xlsx(m, a.output)

    conta = m['Presenza'].value_counts()
    colonne = 'ID decodifica=%s; CF decodifica=%s; CF pop=%s' % (c_id, c_cf, c_cf_pop)
    print('OK|%d|%d|%d|%d|%d|%d|%d|%d|%d|%d|%.1f|%s' % (
        n_mor_tot, len(mor), n_non_dec, len(id_multi), n_pop,
        conta.get('Entrambi', 0),
        conta.get('Solo moredi', 0) + conta.get('Solo moredi - ID non decodificato', 0),
        conta.get('Solo pop', 0), n_cf_rip_pop, len(m), time.time() - t0, colonne))


if __name__ == '__main__':
    try:
        main()
    except Exception as e:  # noqa: BLE001
        print('ERRORE|%s' % e)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)
