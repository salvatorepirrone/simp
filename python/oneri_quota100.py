#!/usr/bin/env python3
"""
oneri_quota100.py
Uso: python oneri_quota100.py <cartella_input> <file_output_xlsx> [opzioni]

Elabora CUMULATIVAMENTE tutti i file "Pensioni_QuotaCento_Dettaglio_Oneri_*"
(.xls / .xlsx / .csv) presenti in <cartella_input> (anche nelle sottocartelle)
e produce un unico file Excel di riepilogo con:

  Matrice    una riga per ogni combinazione presente nei dati di
             File di provenienza x Anno domanda x Mese domanda x Sesso x
             Settore x Stato x Decorrenza (anno-mese di Decorrenza Onere);
             in ogni cella: N Domande, Onere Complessivo e la somma degli
             oneri di ciascun anno 2019..2040. I duplicati sono esclusi.
  Duplicati  tutte le righe delle domande presenti in piu' file, con
             Esito = TENUTA (entra nella matrice) o SCARTATA. Si tiene la
             riga con Data Ultima Var piu' recente; a parita' di data, quella
             del file che viene dopo in ordine alfabetico.

La tabella pivot (foglio "Pivot") basata sulla matrice viene creata dalla
macro VBA OneriQuota100.bas all'apertura del file: openpyxl non sa
generare tabelle pivot vere.

Con --consolidato scrive anche il file unico con tutti i dati (vedi sotto).

TEMPI DI RISPOSTA - cache incrementale:
  leggere i .xls e' la parte lenta. Ogni file letto viene salvato in una
  cache (.parquet, o .pkl se pyarrow non e' installato) in
  <cartella_input>/_cache_oneri/. Alle esecuzioni successive vengono
  riletti SOLO i file nuovi o modificati (confronto dimensione + data di
  modifica); per gli altri si carica la cache, che e' 10-50 volte piu'
  veloce. I file nuovi vengono letti in parallelo (un processo per core).

Opzioni:
  --escludi-eliminate   esclude le righe con "Pensione Eliminata" = SI
  --no-dedup            non rimuove i duplicati tra file
  --cache <cartella>    cartella cache alternativa
  --ricostruisci        ignora la cache e rilegge tutto
  --consolidato         scrive anche il file unico con tutte le righe e
                        tutte le colonne (deduplicato), accanto all'output:
                        <cartella_output>/_consolidato_<nome>/<nome>_consolidato.csv
                        (+ .parquet), dove <nome> e' il nome dell'output

I file senza intestazione 'Num Domanda' (es. riepiloghi di altri monitoraggi
salvati nella stessa cartella) vengono ignorati e segnalati.

Output su stdout (letto dalla macro VBA):
  OK|n_file|n_da_cache|n_righe|n_domande|n_duplicati|secondi|n_ignorati|file_ignorati
  oppure  ERRORE|messaggio
"""
import os
import re
import sys
import time
import hashlib
import argparse
import traceback
from concurrent.futures import ProcessPoolExecutor

import pandas as pd

ESTENSIONI = ('.xls', '.xlsx', '.xlsm', '.csv')
SCHEMA_VER = 3  # incrementare se cambia il modo di leggere/normalizzare

COL_DOMANDA = 'Num Domanda'
COL_PRES = 'Data Presentazione'
COL_STATO = 'Stato'
COL_ULTVAR = 'Data Ultima Var'
COL_ELIM = 'Pensione Eliminata'
COL_ONERE_TOT = 'Onere Complessivo (€)'
COL_IMPORTO = 'Importo Mensile Pensione (€)'
RE_ONERE_ANNO = re.compile(r'^Onere (\d{4})')

COL_DATE = ['Data Nascita', 'Data Presentazione', 'Data Ultima Var',
            'Decorrenza Onere', 'Scadenza Onere']
COL_NUM = ['Bimestre', 'Trimestre']  # oltre a tutte le colonne in (€)
CATEG = ['Sesso', 'Stato', 'Patronato', 'Ufficio', 'Regione', 'Provincia', 'Sede',
         'Fonte', 'Settore', 'Gestione', 'Fondo', 'Pensione Eliminata',
         'Descrizione Prodotto']


class SenzaIntestazione(ValueError):
    """Il file non e' un Dettaglio Oneri (es. il riepilogo di un altro
    monitoraggio salvato nella stessa cartella): viene ignorato."""


# ----------------------------------------------------------------------------
# Lettura di un singolo file
# ----------------------------------------------------------------------------
def leggi_righe(path):
    """Restituisce (header, righe) del primo foglio."""
    ext = os.path.splitext(path)[1].lower()
    if ext == '.csv':
        df = pd.read_csv(path, sep=None, engine='python', dtype=str,
                         encoding='utf-8-sig')
        return list(df.columns), df.values.tolist()
    try:
        from python_calamine import CalamineWorkbook  # veloce (Rust)
        wb = CalamineWorkbook.from_path(path)
        rows = wb.get_sheet_by_index(0).to_python(skip_empty_area=True)
    except ImportError:
        if ext == '.xls':
            import xlrd
            sh = xlrd.open_workbook(path, on_demand=True).sheet_by_index(0)
            rows = [sh.row_values(i) for i in range(sh.nrows)]
        else:
            import openpyxl
            ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
    # salta eventuali righe vuote iniziali / titoli: header = prima riga con 'Num Domanda'
    for i, r in enumerate(rows[:50]):
        if any(str(c).strip() == COL_DOMANDA for c in r):
            return [str(c).strip() for c in r], rows[i + 1:]
    raise SenzaIntestazione("intestazione '%s' non trovata" % COL_DOMANDA)


def to_num(s):
    if s.dtype == object:
        s = s.astype(str).str.strip()
        # formato italiano "1.234,56" -> "1234.56" (solo se c'e' la virgola)
        virg = s.str.contains(',', regex=False)
        s = s.where(~virg, s.str.replace('.', '', regex=False).str.replace(',', '.', regex=False))
    return pd.to_numeric(s, errors='coerce').fillna(0.0)


def to_date(s):
    if pd.api.types.is_datetime64_any_dtype(s):
        return s
    s2 = s.astype(str).str.strip().str[:10]
    return pd.to_datetime(s2, format='%d/%m/%Y', errors='coerce') \
        .fillna(pd.to_datetime(s2, format='%Y-%m-%d', errors='coerce'))


def normalizza(header, rows):
    df = pd.DataFrame(rows, columns=header)
    df = df.loc[:, [c for c in df.columns if c]]          # colonne senza nome
    df = df[df[COL_DOMANDA].astype(str).str.strip() != '']  # righe vuote
    # in cache si tengono TUTTE le colonne (servono al file consolidato)
    keep = list(dict.fromkeys(df.columns))
    df = df.loc[:, ~df.columns.duplicated()].copy()
    for c in keep:
        if c in COL_DATE:
            df[c] = to_date(df[c])
        elif '(€)' in c or c in COL_NUM:
            df[c] = to_num(df[c])
        else:  # tutto il resto resta testo (es. "Decorrenza Finestra Presunta" = 08/2019)
            v = df[c].astype(str).str.strip()
            # codici numerici letti come float (es. 2002806400113.0)
            df[c] = v.str.replace(r'\.0$', '', regex=True)
    # testo ripetuto -> category: molta meno memoria e group-by piu' veloci
    for c in CATEG:
        if c in df.columns:
            df[c] = df[c].astype('category')
    return df


def leggi_file(path):
    t = time.time()
    header, rows = leggi_righe(path)
    df = normalizza(header, rows)
    return df, time.time() - t


# ----------------------------------------------------------------------------
# Cache
# ----------------------------------------------------------------------------
try:
    import pyarrow  # noqa: F401
    CACHE_EXT = '.parquet'
except ImportError:
    CACHE_EXT = '.pkl'


def chiave_cache(path):
    st = os.stat(path)
    firma = '%s|%d|%d|%d' % (os.path.abspath(path).lower(), st.st_size,
                             int(st.st_mtime), SCHEMA_VER)
    return hashlib.md5(firma.encode('utf-8')).hexdigest()


def salva_cache(df, p):
    if CACHE_EXT == '.parquet':
        df.to_parquet(p, index=False)
    else:
        df.to_pickle(p)


def carica_cache(p):
    return pd.read_parquet(p) if CACHE_EXT == '.parquet' else pd.read_pickle(p)


def _worker(path):
    try:
        df, sec = leggi_file(path)
        return path, df, sec, None
    except SenzaIntestazione:
        return path, None, 0.0, 'IGNORA'
    except Exception as e:  # noqa: BLE001
        return path, None, 0.0, '%s: %s' % (type(e).__name__, e)


def carica_tutti(files, cache_dir, ricostruisci):
    """Restituisce (frames, info, ignorati): i file senza intestazione
    'Num Domanda' finiscono in ignorati (ricordati in cache con un .ignora,
    cosi' non vengono riaperti alle esecuzioni successive)."""
    os.makedirs(cache_dir, exist_ok=True)
    frames, info, da_leggere, ignorati = {}, {}, [], []
    for f in files:
        cp = os.path.join(cache_dir, chiave_cache(f) + CACHE_EXT)
        if not ricostruisci and os.path.exists(cp[:-len(CACHE_EXT)] + '.ignora'):
            ignorati.append(f)
            continue
        if not ricostruisci and os.path.exists(cp):
            try:
                frames[f] = carica_cache(cp)
                info[f] = ('cache', 0.0)
                continue
            except Exception:  # cache corrotta: rileggi
                pass
        da_leggere.append((f, cp))

    if da_leggere:
        n_proc = min(len(da_leggere), max(1, (os.cpu_count() or 2) - 1))
        if n_proc > 1:
            with ProcessPoolExecutor(max_workers=n_proc) as ex:
                risultati = list(ex.map(_worker, [f for f, _ in da_leggere]))
        else:
            risultati = [_worker(f) for f, _ in da_leggere]
        cps = dict(da_leggere)
        for f, df, sec, err in risultati:
            if err == 'IGNORA':
                ignorati.append(f)
                open(cps[f][:-len(CACHE_EXT)] + '.ignora', 'w').close()
                continue
            if err:
                raise RuntimeError('lettura %s fallita - %s' % (os.path.basename(f), err))
            salva_cache(df, cps[f])
            frames[f] = df
            info[f] = ('letto', sec)

    # pulizia cache orfane (file rimossi o modificati)
    chiavi = {chiave_cache(f) for f in files}
    valide = {k + CACHE_EXT for k in chiavi} | {k + '.ignora' for k in chiavi}
    for n in os.listdir(cache_dir):
        if n.endswith((CACHE_EXT, '.ignora')) and n not in valide:
            try:
                os.remove(os.path.join(cache_dir, n))
            except OSError:
                pass
    return frames, info, ignorati


# ----------------------------------------------------------------------------
# Riepiloghi
# ----------------------------------------------------------------------------
DIM_MATRICE = ['File', 'Anno Domanda', 'Mese Domanda', 'Sesso', 'Settore', 'Stato',
               'Decorrenza']
MAX_RIGHE_XLSX = 1_000_000


def matrice(df, anni):
    """Una riga per ogni combinazione (presente nei dati) di File x
    Anno/Mese domanda x Sesso x Settore x Stato x Decorrenza (anno-mese di
    'Decorrenza Onere'); in ogni cella: n. domande, onere complessivo e
    somma degli oneri di ciascun anno."""
    m = pd.DataFrame({
        'File': df['File'].astype(str),
        'Anno Domanda': df[COL_PRES].dt.year.astype('Int64'),
        'Mese Domanda': df[COL_PRES].dt.month.astype('Int64'),
        'Sesso': df['Sesso'].astype(str) if 'Sesso' in df else '',
        'Settore': df['Settore'].astype(str) if 'Settore' in df else '',
        'Stato': df[COL_STATO].astype(str),
        'Decorrenza': df['Decorrenza Onere'].dt.strftime('%Y-%m').fillna('(n.d.)')
        if 'Decorrenza Onere' in df else '(n.d.)',
    })
    valori = [COL_ONERE_TOT] + anni
    for c in valori:
        m[c] = df[c].values
    m['N Domande'] = 1
    g = m.groupby(DIM_MATRICE, dropna=False, sort=True)[['N Domande'] + valori].sum()
    # tutte le colonne-anno, anche se a zero: struttura stabile tra un'esecuzione
    # e l'altra (pivot e formule collegate non si rompono)
    return g.reset_index()


def scrivi_xlsx(fogli, path):
    tmp = path + '.tmp.xlsx'
    with pd.ExcelWriter(tmp, engine='openpyxl') as xw:
        for nome, d in fogli.items():
            if len(d) > MAX_RIGHE_XLSX:  # oltre il limite di Excel: solo CSV
                csv = os.path.splitext(path)[0] + '_' + nome + '.csv'
                d.to_csv(csv, sep=';', decimal=',', index=False, encoding='utf-8-sig')
                d = pd.DataFrame({'Nota': ['%d righe: troppe per Excel, vedi %s'
                                           % (len(d), os.path.basename(csv))]})
            d.to_excel(xw, sheet_name=nome[:31], index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = 'H2' if ws.title == 'Matrice' else 'B2'
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions  # filtri su tutte le colonne
            for col in ws.iter_cols(max_row=min(ws.max_row, 200)):
                larg = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(10, larg + 2), 45)
            # formato numerico: una sola passata, solo sulle celle float/data
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    v = c.value
                    if isinstance(v, float):
                        c.number_format = '#,##0.00'
                    elif hasattr(v, 'year'):
                        c.number_format = 'DD/MM/YYYY'
    os.replace(tmp, path)  # sostituzione atomica: Excel non legge mai un file a meta'


def scrivi_consolidato(df, base, firma):
    """Tutte le righe (dopo deduplica/filtri), tutte le colonne + 'File'.
    - .parquet: veloce e compatto, per Python/Power BI/DuckDB
    - .csv (separatore ';', decimali ',', UTF-8 con BOM): si apre con doppio
      clic in Excel italiano o con Power Query. Niente .xlsx: oltre ~1 milione
      di righe Excel non lo apre e scriverlo richiederebbe minuti."""
    os.makedirs(os.path.dirname(base), exist_ok=True)
    # se file in ingresso e opzioni non sono cambiati, il consolidato e' gia' giusto
    pf = base + '.firma'
    try:
        if open(pf).read() == firma and os.path.exists(base + '.csv'):
            return False
    except OSError:
        pass
    df = df.sort_values([COL_PRES, COL_DOMANDA])
    if CACHE_EXT == '.parquet':
        df.to_parquet(base + '.parquet.tmp', index=False)
        os.replace(base + '.parquet.tmp', base + '.parquet')
    df.to_csv(base + '.csv.tmp', sep=';', decimal=',', index=False,
              encoding='utf-8-sig', date_format='%d/%m/%Y')
    os.replace(base + '.csv.tmp', base + '.csv')
    with open(pf, 'w') as fh:
        fh.write(firma)
    return True


# ----------------------------------------------------------------------------
def main():
    t0 = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument('cartella')
    ap.add_argument('output')
    ap.add_argument('--cache')
    ap.add_argument('--escludi-eliminate', action='store_true')
    ap.add_argument('--no-dedup', action='store_true')
    ap.add_argument('--ricostruisci', action='store_true')
    ap.add_argument('--consolidato', action='store_true')
    a = ap.parse_args()

    cartella = os.path.abspath(a.cartella)
    cache_dir = a.cache or os.path.join(cartella, '_cache_oneri')
    out_abs = os.path.abspath(a.output)
    files = []
    for root, dirs, names in os.walk(cartella):
        dirs[:] = [d for d in dirs if not d.startswith('_')]  # cache e consolidato
        for n in names:
            p = os.path.join(root, n)
            if n.lower().endswith(ESTENSIONI) and not n.startswith('~$') \
                    and os.path.abspath(p) != out_abs:
                files.append(p)
    files.sort()
    if not files:
        raise RuntimeError('nessun file .xls/.xlsx/.csv in ' + cartella)

    frames, info, ignorati = carica_tutti(files, cache_dir, a.ricostruisci)
    files = [f for f in files if f in frames]
    if not files:
        raise RuntimeError('nessun file Dettaglio Oneri (con colonna %s) in %s'
                           % (COL_DOMANDA, cartella))

    anni_set = set()
    for d in frames.values():
        anni_set.update(c for c in d.columns if RE_ONERE_ANNO.match(c))
    anni = sorted(anni_set)

    parti = []
    for f in files:
        d = frames[f]
        for c in anni:
            if c not in d.columns:
                d[c] = 0.0
        d['File'] = os.path.relpath(f, cartella)
        parti.append(d)
    df = pd.concat(parti, ignore_index=True)
    for c in CATEG + ['File']:
        if c in df.columns:
            df[c] = df[c].astype(str).astype('category')
    n_righe = len(df)

    # Duplicati tra file: tieni la riga con Data Ultima Var piu' recente
    # (a parita', quella del file successivo in ordine alfabetico: sort stabile)
    df = df.sort_values(COL_ULTVAR, na_position='first', kind='stable')
    dup_mask = df.duplicated(COL_DOMANDA, keep=False)
    tenute = ~df.duplicated(COL_DOMANDA, keep='last')
    col_dup = [c for c in [COL_DOMANDA, 'File', COL_STATO, COL_PRES, COL_ULTVAR,
                           'Decorrenza Onere', COL_ONERE_TOT] if c in df.columns]
    dup = df.loc[dup_mask, col_dup].copy()
    dup['Esito'] = 'SCARTATA'
    if a.no_dedup:
        dup['Esito'] = 'TENUTA (--no-dedup)'
    else:
        dup.loc[tenute[dup_mask], 'Esito'] = 'TENUTA'
    dup = dup.sort_values([COL_DOMANDA, COL_ULTVAR])
    n_dup = int((~tenute).sum())
    if not a.no_dedup:
        df = df[tenute]
    if a.escludi_eliminate and COL_ELIM in df.columns:
        df = df[df[COL_ELIM].astype(str).str.upper() != 'SI']

    scrivi_xlsx({'Matrice': matrice(df, anni), 'Duplicati': dup}, a.output)
    if a.consolidato:
        firma = '|'.join(sorted(chiave_cache(f) for f in files)) + \
            '|%s|%s' % (a.no_dedup, a.escludi_eliminate)
        # accanto all'output, in una cartella che inizia con "_" (mai letta come input)
        nome = os.path.splitext(os.path.basename(out_abs))[0]
        base = os.path.join(os.path.dirname(out_abs), '_consolidato_' + nome,
                            nome + '_consolidato')
        scrivi_consolidato(df, base, firma)

    n_cache = sum(1 for v in info.values() if v[0] == 'cache')
    ign = ';'.join(os.path.relpath(f, cartella) for f in ignorati)
    print('OK|%d|%d|%d|%d|%d|%.1f|%d|%s' % (len(files), n_cache, n_righe, len(df),
                                            n_dup, time.time() - t0, len(ignorati),
                                            ign[:500]))


if __name__ == '__main__':
    try:
        main()
    except Exception as e:  # noqa: BLE001
        print('ERRORE|%s' % e)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)
