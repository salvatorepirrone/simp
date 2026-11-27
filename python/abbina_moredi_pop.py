#!/usr/bin/env python3
"""
abbina_moredi_pop.py
Uso: python abbina_moredi_pop.py <moredi> <decodifica> <pop> <output_xlsx> [opzioni]

  <moredi>      file consolidato creato da OneriQuota100 / oneri_quota100.py
                (<nome>_consolidato.parquet oppure .csv) o un file
                .xlsx/.xls con lo stesso tracciato. Se si indica il
                .csv e accanto c'e' il .parquet, si usa il .parquet (molto
                piu' veloce): il contenuto e' lo stesso.
  <decodifica>  file con idanonimo, codicefiscale, anno (.xls/.xlsx/.csv).
                Se il file ha piu' fogli, l'ID viene cercato in TUTTI i
                fogli (i fogli senza le due colonne vengono ignorati; un
                foglio senza intestazione usa quella del foglio
                precedente). Le righe ripetute per i diversi anni vengono
                ridotte a una per ID.
  <pop>         file da agganciare per Codice fiscale (.xls/.xlsx/.csv)
  <output_xlsx> file Excel prodotto

Passi:
  1. moredi: si tengono solo le righe con Onere 2026 > 0 OPPURE
     Onere 2027 > 0
  2. Id Univoco di moredi -> Codice fiscale tramite <decodifica>
  3. aggancio per Codice fiscale con <pop> (full outer join)
  4. output, foglio "Abbinamento":
       Codice Fiscale | Presenza | pop.<campi di pop> | moredi.<campi di moredi>
     Non vengono riportati: da pop la colonna del codice fiscale e onere1;
     da moredi Id Univoco, Patronato, Ufficio, Regione, Provincia, Sede,
     Fonte, Descrizione Prodotto.
     Formati: date dd/mm/aaaa; campi "onere" con separatore delle migliaia e
     senza decimali.
     Presenza = "Entrambi" / "Solo moredi" / "Solo pop" /
                "Solo moredi - ID non decodificato" (ID assente nella
                decodifica: il codice fiscale non e' noto)

Le colonne ID e Codice fiscale dei file decodifica e pop vengono
individuate da sole: il Codice fiscale dal contenuto (formato a 16
caratteri, omocodie comprese), l'ID dal nome della colonna (idanonimo,
id, id univoco, ...). Se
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
# campi da NON riportare nell'output
ESCLUDI_MOREDI = ['Id Univoco', 'Patronato', 'Ufficio', 'Regione', 'Provincia',
                  'Sede', 'Fonte', 'Descrizione Prodotto']
ESCLUDI_POP = ['onere1']          # (piu' la colonna del codice fiscale di pop)
RE_DATA_TESTO = re.compile(r'^(\d{1,2}/\d{1,2}/\d{4}|\d{4}-\d{2}-\d{2})([ T].*)?$')


# ----------------------------------------------------------------------------
# Lettura
# ----------------------------------------------------------------------------
def fogli_excel(path):
    """Elenco (nome_foglio, righe) di TUTTI i fogli di un file Excel."""
    try:
        from python_calamine import CalamineWorkbook
        wb = CalamineWorkbook.from_path(path)
        return [(n, wb.get_sheet_by_name(n).to_python(skip_empty_area=True))
                for n in wb.sheet_names]
    except ImportError:
        x = pd.read_excel(path, header=None, sheet_name=None, dtype=object)
        return [(n, d.where(d.notna(), None).values.tolist()) for n, d in x.items()]


def intestazione(riga):
    """Nomi colonna puliti; vuoti o ripetuti resi unici."""
    header, visti = [], {}
    for i, h in enumerate(riga):
        h = str(h).strip() if h is not None else ''
        h = h or 'Colonna_%d' % (i + 1)
        if h in visti:
            visti[h] += 1
            h = '%s_%d' % (h, visti[h])
        else:
            visti[h] = 1
        header.append(h)
    return header


def tabella(righe, header=None):
    """DataFrame da righe grezze: se header e' None la prima riga e'
    l'intestazione, altrimenti tutte le righe sono dati."""
    if header is None:
        header, righe = intestazione(righe[0]), righe[1:]
    n = len(header)
    righe = [list(r[:n]) + [None] * (n - len(r)) for r in righe]
    df = pd.DataFrame(righe, columns=header)
    for c in df.columns:
        df[c] = df[c].map(cella)
    return df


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
    fogli = [(n, r) for n, r in fogli_excel(path) if r]
    if not fogli:
        raise ValueError('file vuoto: ' + os.path.basename(path))
    return tabella(fogli[0][1])


def leggi_decodifica(path, col_id, col_cf):
    """Legge la decodifica ID -> CF da TUTTI i fogli del file (o dal CSV).
    In ogni foglio le colonne vengono individuate per nome (idanonimo,
    codicefiscale) o, per il CF, dal contenuto. Un foglio senza riga di
    intestazione (prima riga gia' con un codice fiscale) viene letto con le
    colonne del foglio precedente. Restituisce (DataFrame _id/Codice Fiscale,
    descrizione dei fogli usati, fogli scartati)."""
    nome = os.path.basename(path)
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.csv', '.txt'):
        fogli = [('csv', leggi_tabella(path), None)]
    else:
        fogli = []
        for n, righe in fogli_excel(path):
            if righe:
                fogli.append((n, None, righe))

    parti, usati, scartati = [], [], []
    header_prec = None
    for n, df, righe in fogli:
        if df is None:
            prima = [cella(v) for v in righe[0]]
            ha_cf = any(isinstance(v, str) and RE_CF.match(v.strip().upper()) for v in prima)
            if ha_cf and header_prec and len(prima) <= len(header_prec):
                df = tabella(righe, header_prec)        # foglio di continuazione
            else:
                df = tabella(righe)
        etichetta = '%s/%s' % (nome, n)
        try:
            c_cf = trova_col_cf(df, col_cf, etichetta)
            c_id = trova_col_id(df, col_id, c_cf, etichetta)
        except ValueError:
            scartati.append(n)
            continue
        header_prec = list(df.columns)
        parti.append(pd.DataFrame({'_id': norm_id(df[c_id]),
                                   'Codice Fiscale': norm_cf(df[c_cf])}))
        usati.append('%s (%d righe: ID=%s, CF=%s)' % (n, len(df), c_id, c_cf))
    if not parti:
        raise ValueError('nessun foglio di %s contiene le colonne ID e codice fiscale'
                         % nome)
    return pd.concat(parti, ignore_index=True), usati, scartati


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
        if re.sub(r'[\s_]', '', c.lower()) in ('idanonimo', 'id', 'idunivoco',
                                               'identificativo'):
            return c
    for c in cand:                                   # nome che inizia/contiene "id"
        if re.search(r'^id|(^|[^a-z])id([^a-z]|$)|identific', c.lower()):
            return c
    raise ValueError('colonna ID non individuata in %s (colonne: %s): usa --col-id-dec'
                     % (nome_file, ', '.join(df.columns)))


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


def carica_moredi(path, anni):
    df = leggi_moredi(path)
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
def e_onere(nome):
    return 'onere' in nome.lower()


def prepara_tipi(df):
    """- colonne con date (oggetti data da Excel o testo gg/mm/aaaa o
      aaaa-mm-gg) -> date vere, scritte come dd/mm/yyyy
    - colonne 'onere' arrivate come testo (es. pop da CSV) -> numeri"""
    for c in df.columns:
        s = df[c]
        # testo: object (pandas 2) oppure StringDtype (pandas 3)
        if not (pd.api.types.is_object_dtype(s) or pd.api.types.is_string_dtype(s)):
            continue
        v = s.dropna()
        v = v[v.astype(str).str.strip() != '']
        if v.empty:
            continue
        camp = v.head(500)
        if camp.map(lambda x: hasattr(x, 'year') and not isinstance(x, str)).all():
            df[c] = pd.to_datetime(s, errors='coerce')
        elif camp.map(lambda x: isinstance(x, str) and bool(RE_DATA_TESTO.match(x.strip()))).all():
            t = s.astype(str).str.strip().str[:10]
            df[c] = pd.to_datetime(t, format='%d/%m/%Y', errors='coerce') \
                .fillna(pd.to_datetime(t, format='%Y-%m-%d', errors='coerce'))
        elif e_onere(c) and camp.map(lambda x: isinstance(x, str)).any():
            t = s.astype(str).str.strip()
            t = t.where(~t.str.contains(',', regex=False),
                        t.str.replace('.', '', regex=False).str.replace(',', '.', regex=False))
            df[c] = pd.to_numeric(t, errors='coerce')
    return df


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
    """Scrive il foglio "Abbinamento". Con xlsxwriter scrive cella per cella in
    modalita' constant_memory: ~2,5 volte piu' veloce di DataFrame.to_excel e
    con memoria costante. Senza xlsxwriter ripiega su pandas/openpyxl."""
    tmp = path + '.tmp.xlsx'
    try:
        import xlsxwriter
    except ImportError:
        scrivi_xlsx_openpyxl(df, tmp, 'Abbinamento', 'C2')
        os.replace(tmp, path)
        return

    wb = xlsxwriter.Workbook(tmp, {'constant_memory': True})
    f_data = wb.add_format({'num_format': 'dd/mm/yyyy'})
    f_num = wb.add_format({'num_format': '#,##0.00'})
    f_onere = wb.add_format({'num_format': '#,##0'})   # oneri: migliaia, senza decimali
    f_head = wb.add_format({'bold': True, 'bg_color': '#DDEBF7', 'border': 1})
    ws = wb.add_worksheet('Abbinamento')

    colonne, tipi, fmt = [], [], []
    for i, c in enumerate(df.columns):
        s = df[c]
        if e_onere(c):
            fmt.append(f_onere)
        elif pd.api.types.is_float_dtype(s) and (s.dropna() % 1 == 0).all():
            fmt.append(None)     # interi diventati float per i vuoti (Bimestre, ...)
        else:
            fmt.append(f_num)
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
                wn(i, j, v, fmt[j])
            elif t == 3:
                wn(i, j, v, f_onere if fmt[j] is f_onere else None)
            elif isinstance(v, str):
                wstr(i, j, v)
            elif isinstance(v, bool):
                ws.write_boolean(i, j, v)
            elif isinstance(v, (int, float)):           # colonne miste (pop)
                wn(i, j, v, f_onere if fmt[j] is f_onere else None)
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
    #    (tutti i fogli del file: l'ID viene cercato in ognuno)
    dec, fogli_usati, fogli_scartati = leggi_decodifica(a.decodifica, a.col_id_dec,
                                                        a.col_cf_dec)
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
    via = {c for c in pop.columns
           if c == c_cf_pop or re.sub(r'[\s_]', '', c.lower()) in ESCLUDI_POP}
    pop = pop.drop(columns=list(via)).add_prefix('pop.')
    pop['Codice Fiscale'] = cf_pop
    pop = pop[pop['Codice Fiscale'] != '']
    n_cf_rip_pop = int(pop['Codice Fiscale'].duplicated().sum())

    mor_cols = [c for c in mor.columns
                if c not in ['_id', 'Codice Fiscale'] + ESCLUDI_MOREDI]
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
    scrivi_xlsx(prepara_tipi(m), a.output)

    conta = m['Presenza'].value_counts()
    colonne = 'decodifica, fogli usati: %s' % '; '.join(fogli_usati)
    if fogli_scartati:
        colonne += ' - fogli ignorati (senza ID/CF): %s' % ', '.join(fogli_scartati)
    colonne += ' - CF pop=%s' % c_cf_pop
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
