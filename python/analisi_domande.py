#!/usr/bin/env python3
"""
analisi_domande.py
Uso: python analisi_domande.py <domande> <abbinamento_xlsx> <output_xlsx>

  <domande>           file moredi delle domande di pensione (.xlsx/.xls/.csv)
                      con le colonne Num Domanda, Id Univoco, Sesso, Data
                      Nascita, Data Presentazione, ..., Stato, ..., Settore,
                      Gestione, Fondo, ...
  <abbinamento_xlsx>  file prodotto dalla macro AbbinaMorediPop (aggancio pop /
                      moredi), GIA' APERTO E SALVATO DA EXCEL: servono i valori
                      delle formule "Onere 2026 calcolato" ... "Onere 2032
                      calcolato" (colonne BF:BL) e "Anno inizio beneficio" (BM)
  <output_xlsx>       file Excel prodotto

Fogli dell'output:
  Matrice                 Sesso | Anno | Mese | Stato | Agganciata | Settore |
                          Gestione | Fondo | N. domande | Onere 2026 ... Onere 2032
                          (Anno e Mese della Data Presentazione; N. domande =
                          conteggio delle righe del file)
                          Agganciata = SI se il Num Domanda compare nel file di
                          abbinamento (in un foglio qualsiasi), altrimenti NO.
                          Onere AAAA = media dell'"Onere AAAA calcolato" degli
                          individui del foglio Abbinamento con Anno inizio
                          beneficio = Anno della riga, moltiplicata per
                          N. domande; calcolato SOLO per le righe con Stato =
                          Accolta, Accolta senza emissione elaborati, Giacente,
                          Richiesta evasa e Agganciata = NO (vuoto nelle altre
                          e se nessun individuo ha quell'anno di inizio)
  Domande non agganciate  dettaglio delle domande con onere stimato (stessi
                          criteri): Num Domanda | Id Univoco | Sesso | Data
                          Nascita | Data Presentazione | Stato | Settore |
                          Gestione | Fondo | Onere 2026 ... Onere 2032 (media
                          dell'anno di presentazione, per singola domanda).
                          I totali coincidono con quelli della matrice.
  Medie onere             la tabella delle medie usate: anno inizio beneficio |
                          n. individui | media onere 2026 ... 2032
  Info                    conteggi e controlli

Output su stdout (letto dalla macro VBA):
  OK|domande|righe_matrice|domande_stati_scelti|agganciate|non_agganciate|
    non_agganciate_senza_media|tot_2026|...|tot_2032|secondi
  oppure  ERRORE|messaggio
"""
import os
import re
import sys
import time
import argparse
import traceback

import pandas as pd

STATI = ['Accolta', 'Chiusa senza esito', 'Respinta', 'Accolta senza emissione elaborati',
         'Cancellata', 'Giacente', 'Chiusa per decorrenza dei termini',
         'Chiusa per sopravvenuto ricorso/causa', 'Richiesta evasa']
STATI_SCELTI = ['Accolta', 'Accolta senza emissione elaborati', 'Giacente', 'Richiesta evasa']
ANNI = list(range(2026, 2033))
CAMPI_DOMANDE = ['Num Domanda', 'Id Univoco', 'Sesso', 'Data Nascita', 'Data Presentazione',
                 'Stato', 'Settore', 'Gestione', 'Fondo']
DIM_MATRICE = ['Sesso', 'Anno', 'Mese', 'Stato', 'Agganciata', 'Settore', 'Gestione', 'Fondo']
MAX_RIGHE_XLSX = 1_048_575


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



def leggi_fogli(path):
    """{nome foglio: righe} di un file Excel; calamine, con il lettore di
    riserva se calamine rifiuta il file."""
    try:
        from python_calamine import CalamineWorkbook
        wb = CalamineWorkbook.from_path(path)
        return {n: wb.get_sheet_by_name(n).to_python(skip_empty_area=True)
                for n in wb.sheet_names}
    except ImportError:
        x = pd.read_excel(path, header=None, sheet_name=None, dtype=object)
        return {n: d.where(d.notna(), None).values.tolist() for n, d in x.items()}
    except Exception:  # noqa: BLE001
        if not path.lower().endswith(('.xlsx', '.xlsm')):
            raise
        nomi, leggi = apri_xlsx_grezzo(path)
        return {n: leggi(n) for n in nomi}


# ----------------------------------------------------------------------------
# Lettura di un file moredi in qualunque formato (stesso blocco di
# confronta_moredi.py e abbina_moredi_pop.py; qui con il lettore di riserva)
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
    fogli = list(leggi_fogli(path).values())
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



# ----------------------------------------------------------------------------
def norm_domanda(v):
    """Num Domanda come testo, senza '.0' finale."""
    if v is None or (isinstance(v, float) and v != v):
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r'\.0$', '', str(v).strip())


def a_num(v):
    if v is None or v == '':
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    t = str(v).strip().replace('\u20ac', '').replace(' ', '')
    if ',' in t:
        t = t.replace('.', '').replace(',', '.')
    try:
        return float(t)
    except ValueError:
        return None


def leggi_abbinamento(path):
    """(insieme dei Num Domanda presenti in tutti i fogli, DataFrame
    anno_inizio + onere AAAA del foglio Abbinamento, nomi delle colonne usate)."""
    fogli = leggi_fogli(path)
    domande = set()
    abb = None
    for nome, righe in fogli.items():
        if not righe:
            continue
        intest = [str(c).strip() if c is not None else '' for c in righe[0]]
        chiavi = [_chiave(c) for c in intest]
        k_dom = next((i for i, k in enumerate(chiavi) if k in ('moredinumdomanda', 'numdomanda')), None)
        if k_dom is not None:
            for r in righe[1:]:
                if k_dom < len(r):
                    d = norm_domanda(r[k_dom])
                    if d:
                        domande.add(d)
        if nome.strip().lower() == 'abbinamento':
            abb = (intest, chiavi, righe[1:])
    if abb is None:
        raise ValueError('nel file di abbinamento manca il foglio "Abbinamento"')
    intest, chiavi, dati = abb
    try:
        i_anno = chiavi.index('annoiniziobeneficio')
    except ValueError:
        raise ValueError('nel foglio Abbinamento manca la colonna "Anno inizio beneficio" '
                         '(colonna BM, la crea la macro AbbinaMorediPop): rilanciare quella '
                         'macro o aprire e salvare il file con Excel')
    i_oneri = {}
    for a in ANNI:
        k = 'onere%dcalcolato' % a
        if k not in chiavi:
            raise ValueError('nel foglio Abbinamento manca la colonna "Onere %d calcolato"' % a)
        i_oneri[a] = chiavi.index(k)
    righe = []
    for r in dati:
        anno = a_num(r[i_anno]) if i_anno < len(r) else None
        valori = [a_num(r[i_oneri[a]]) if i_oneri[a] < len(r) else None for a in ANNI]
        righe.append([anno] + valori)
    df = pd.DataFrame(righe, columns=['anno_inizio'] + ANNI)
    if len(df) and df[ANNI].isna().all().all():
        raise ValueError('le colonne "Onere ... calcolato" del foglio Abbinamento sono vuote: '
                         'sono formule, il file va aperto e salvato con Excel (la macro '
                         'AbbinaMorediPop lo fa da sola)')
    return domande, df


def medie_onere(abb):
    """Media dell'onere di ogni anno per anno di inizio del beneficio."""
    d = abb.dropna(subset=['anno_inizio']).copy()
    d['anno_inizio'] = d['anno_inizio'].astype(int)
    d[ANNI] = d[ANNI].fillna(0.0)
    g = d.groupby('anno_inizio')
    medie = g[ANNI].mean()
    medie.insert(0, 'n_individui', g.size())
    return medie


# ----------------------------------------------------------------------------
def scrivi(path, fogli):
    """fogli: lista (nome, DataFrame, formati {colonna: formato})."""
    tmp = path + '.tmp.xlsx'
    try:
        import xlsxwriter
    except ImportError:
        xlsxwriter = None
    if xlsxwriter is not None:
        wb = xlsxwriter.Workbook(tmp, {'constant_memory': True})
        f_head = wb.add_format({'bold': True, 'bg_color': '#DDEBF7', 'border': 1,
                                'text_wrap': True, 'valign': 'top'})
        cache = {}

        def fmt(n):
            if n not in cache:
                cache[n] = wb.add_format({'num_format': n})
            return cache[n]
        for nome, df, formati in fogli:
            ws = wb.add_worksheet(nome)
            ws.write_row(0, 0, list(df.columns), f_head)
            ws.set_row(0, 30)
            for j, c in enumerate(df.columns):
                ws.set_column(j, j, max(11, min(30, len(str(c)) + 3)))
            ws.freeze_panes(1, 0)
            if len(df):
                ws.autofilter(0, 0, len(df), len(df.columns) - 1)
            cols = []
            for c in df.columns:
                s = df[c]
                if pd.api.types.is_datetime64_any_dtype(s):
                    s = s.astype(object).where(s.notna(), None)
                cols.append(s.astype(object).where(s.notna(), None).tolist())
            ff = [fmt(formati[c]) if c in formati else None for c in df.columns]
            for i, riga in enumerate(zip(*cols), start=1):
                for j, v in enumerate(riga):
                    if v is None or v == '':
                        continue
                    if isinstance(v, str):
                        ws.write_string(i, j, v)
                    elif hasattr(v, 'year'):
                        ws.write_datetime(i, j, v, ff[j] or fmt('dd/mm/yyyy'))
                    else:
                        ws.write(i, j, v, ff[j])
        wb.close()
    else:
        with pd.ExcelWriter(tmp, engine='openpyxl') as xw:
            for nome, df, _ in fogli:
                df.to_excel(xw, sheet_name=nome, index=False)
    os.replace(tmp, path)


def main():
    t0 = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument('domande')
    ap.add_argument('abbinamento')
    ap.add_argument('output')
    a = ap.parse_args()

    # --- domande
    dom = leggi_moredi(a.domande)
    mancano = [c for c in CAMPI_DOMANDE if c not in dom.columns]
    if mancano:
        raise ValueError('nel file delle domande mancano le colonne: ' + ', '.join(mancano))
    dom = dom[dom['Num Domanda'].map(norm_domanda) != ''].copy()
    dom['Num Domanda'] = dom['Num Domanda'].map(norm_domanda)
    for c in ['Id Univoco']:
        dom[c] = dom[c].map(norm_domanda)
    for c in ['Sesso', 'Stato', 'Settore', 'Gestione', 'Fondo']:
        dom[c] = dom[c].fillna('').astype(str).str.strip()
    # stato nella grafia standard (maiuscole/spazi diversi -> stessa riga della matrice)
    standard = {re.sub(r'\s+', ' ', x.lower()): x for x in STATI}
    dom['Stato'] = dom['Stato'].map(lambda x: standard.get(re.sub(r'\s+', ' ', x.lower()), x))
    dom['Anno'] = dom['Data Presentazione'].dt.year.astype('Int64')
    dom['Mese'] = dom['Data Presentazione'].dt.month.astype('Int64')

    # --- aggancio al file pop/moredi (per Num Domanda, tutti i fogli)
    domande_abb, abb = leggi_abbinamento(a.abbinamento)
    medie = medie_onere(abb)
    dom['Agganciata'] = dom['Num Domanda'].isin(domande_abb).map({True: 'SI', False: 'NO'})
    da_stimare = dom['Stato'].isin(STATI_SCELTI) & (dom['Agganciata'] == 'NO')
    sel = dom[dom['Stato'].isin(STATI_SCELTI)]
    n_agg = int((sel['Agganciata'] == 'SI').sum())
    n_non_agg = int(da_stimare.sum())

    # --- matrice con gli oneri stimati
    # onere AAAA = media dell'onere AAAA per anno di inizio (= anno della Data
    # Presentazione) x N. domande, SOLO per le righe con uno degli STATI_SCELTI
    # e Agganciata = NO (le domande agganciate hanno gia' il loro onere nel file
    # di abbinamento); nelle altre righe gli oneri restano vuoti
    matrice = (dom.groupby(DIM_MATRICE, dropna=False, sort=True)
               .size().rename('N. domande').reset_index())
    stima = matrice['Stato'].isin(STATI_SCELTI) & (matrice['Agganciata'] == 'NO')
    con_media = stima & matrice['Anno'].map(lambda x: pd.notna(x) and int(x) in medie.index)
    for anno in ANNI:
        col = 'Onere %d' % anno
        matrice[col] = None
        matrice.loc[con_media, col] = [
            medie.at[int(y), anno] * n
            for y, n in zip(matrice.loc[con_media, 'Anno'], matrice.loc[con_media, 'N. domande'])]
        matrice[col] = pd.to_numeric(matrice[col])
    senza_media = int(matrice.loc[stima & ~con_media, 'N. domande'].sum())

    # --- dettaglio: una riga per domanda non agganciata, con l'onere medio
    # dell'anno di presentazione (la matrice ne e' la somma per riga)
    non_agg = dom[da_stimare][CAMPI_DOMANDE + ['Anno']].copy()
    for anno in ANNI:
        non_agg['Onere %d' % anno] = pd.to_numeric(non_agg['Anno'].map(
            lambda x, anno=anno: medie.at[int(x), anno] if pd.notna(x) and int(x) in medie.index
            else None))
    non_agg = non_agg.drop(columns='Anno').sort_values(['Data Presentazione', 'Num Domanda'])
    anni_senza = sorted({int(x) for x in matrice.loc[stima & ~con_media, 'Anno'] if pd.notna(x)})

    tab_medie = medie.reset_index().rename(columns={'anno_inizio': 'Anno inizio beneficio',
                                                    'n_individui': 'N. individui'})
    tab_medie.columns = [('Media onere %d' % c) if isinstance(c, int) else c
                         for c in tab_medie.columns]

    tot = {anno: float(matrice['Onere %d' % anno].fillna(0).sum()) for anno in ANNI}
    stati_trovati = dom['Stato'].value_counts()
    info = [['Elaborazione del', time.strftime('%d/%m/%Y %H:%M')],
            ['File domande', os.path.basename(a.domande)],
            ['File abbinamento', os.path.basename(a.abbinamento)],
            ['Domande lette', len(dom)],
            ['Domande senza Data Presentazione valida', int(dom['Anno'].isna().sum())],
            ['Domande negli stati ' + ', '.join(STATI_SCELTI), len(sel)],
            ['  agganciate (Num Domanda presente nel file di abbinamento)', n_agg],
            ['  NON agganciate (foglio "Domande non agganciate" e oneri della matrice)',
             n_non_agg],
            ['  di cui senza media (anno di presentazione assente tra gli anni di inizio)',
             senza_media],
            ['  anni senza media', ', '.join(map(str, anni_senza))],
            ['Individui del foglio Abbinamento usati per le medie', int(medie['n_individui'].sum())],
            []]
    for anno in ANNI:
        info.append(['Totale onere %d delle domande non agganciate' % anno, tot[anno]])
    info += [[], ['Stato', 'N. domande']] + [[s, int(n)] for s, n in stati_trovati.items()]
    info_df = pd.DataFrame(info).fillna('')
    info_df.columns = ['Voce', 'Valore'] + [''] * (info_df.shape[1] - 2)

    # controllo: i totali della matrice e del dettaglio devono coincidere
    for anno in ANNI:
        d = float(non_agg['Onere %d' % anno].fillna(0).sum())
        if abs(d - tot[anno]) > max(0.01, 1e-9 * abs(d)):      # oltre il centesimo
            raise RuntimeError('totale onere %d diverso tra matrice (%.2f) e dettaglio (%.2f)'
                               % (anno, tot[anno], d))
    if len(matrice) > MAX_RIGHE_XLSX or len(non_agg) > MAX_RIGHE_XLSX:
        raise RuntimeError('troppe righe per un foglio Excel')
    f_onere = {('Onere %d' % y): '#,##0.00' for y in ANNI}
    f_media = {('Media onere %d' % y): '#,##0.00' for y in ANNI}
    scrivi(a.output, [
        ('Matrice', matrice, dict(f_onere, **{'Anno': '0', 'Mese': '0', 'N. domande': '#,##0'})),
        ('Domande non agganciate', non_agg,
         dict(f_onere, **{'Data Nascita': 'dd/mm/yyyy', 'Data Presentazione': 'dd/mm/yyyy'})),
        ('Medie onere', tab_medie, dict(f_media, **{'N. individui': '#,##0'})),
        ('Info', info_df, {}),
    ])

    print('OK|%d|%d|%d|%d|%d|%d|%s|%.1f' % (
        len(dom), len(matrice), len(sel), n_agg, n_non_agg, senza_media,
        '|'.join('%.2f' % tot[y] for y in ANNI), time.time() - t0))


if __name__ == '__main__':
    try:
        main()
    except Exception as e:  # noqa: BLE001
        print('ERRORE|%s' % e)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)
