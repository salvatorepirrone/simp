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

Memoria: al massimo MAX_PROCESSI (2) fogli vengono letti contemporaneamente;
se un processo viene terminato per mancanza di memoria, i fogli mancanti
vengono riletti uno alla volta con un lettore "a basso consumo" che scorre il
file riga per riga tenendo solo le colonne utili (piu' lento).

Tempi: il file domande e i fogli dell'abbinamento vengono letti in parallelo
(solo le colonne che servono) e il risultato di ogni lettura viene salvato in
una cache nella cartella temporanea (%TEMP%\\analisi_domande_cache): se un file
non e' cambiato non viene riletto. Il foglio Info indica cosa e' stato letto e
cosa preso dalla cache.

Output su stdout (letto dalla macro VBA):
  OK|domande|righe_matrice|domande_stati_scelti|agganciate|non_agganciate|
    non_agganciate_senza_media|tot_2026|...|tot_2032|secondi
  oppure  ERRORE|messaggio
"""
import os
import re
import csv
import sys
import time
import pickle
import hashlib
import argparse
import tempfile
import traceback
import datetime as dt
import struct
from concurrent.futures import ProcessPoolExecutor
from concurrent.futures.process import BrokenProcessPool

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



# ----------------------------------------------------------------------------
# Lettura veloce: in parallelo, solo le colonne necessarie, con cache
# ----------------------------------------------------------------------------
# Il tempo di lettura e' quasi tutto nel "parsing" del foglio Excel (fatto per
# intero dalla libreria anche se serve una colonna sola). Per questo:
#  - il file domande e ogni foglio dell'abbinamento vengono letti in processi
#    paralleli (il tempo totale e' quello del foglio piu' lento, non la somma);
#  - delle domande si convertono solo le colonne CAMPI_DOMANDE;
#  - il risultato di ogni lettura viene salvato in una cache nella cartella
#    temporanea dell'utente: se il file non e' cambiato (stesso percorso,
#    dimensione e data di modifica) non viene riletto.
SCHEMA_CACHE = 1
MAX_PROCESSI = 2          # fogli letti contemporaneamente (memoria!)
PYTHON_32BIT = struct.calcsize('P') * 8 == 32
FOGLI_DA_SALTARE = {'pivot', 'riepilogoanni', 'infoelaborazione', 'info'}
CACHE_DIR = os.path.join(tempfile.gettempdir(), 'analisi_domande_cache')


def _chiave(nome):
    """'moredi.Num Domanda' -> 'moredinumdomanda'."""
    return re.sub(r'[^a-z0-9]', '', str(nome).lower())


def a_num(v):
    if v is None or v == '':
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    t = str(v).strip().replace('€', '').replace(' ', '')
    if ',' in t:
        t = t.replace('.', '').replace(',', '.')
    try:
        return float(t)
    except ValueError:
        return None


def nomi_fogli(path):
    try:
        from python_calamine import CalamineWorkbook
        return CalamineWorkbook.from_path(path).sheet_names
    except ImportError:
        return list(pd.ExcelFile(path).sheet_names)
    except Exception:  # noqa: BLE001
        return apri_xlsx_grezzo(path)[0]


def leggi_colonne_xlsx(path, nome, chiavi_utili):
    """Lettore a BASSO CONSUMO di memoria per .xlsx/.xlsm: scorre il foglio
    riga per riga (senza caricarlo tutto) e tiene SOLO le colonne la cui
    intestazione, normalizzata con _chiave, e' in chiavi_utili. L'intestazione
    e' la prima riga (entro le prime 50) che contiene una di queste colonne.
    Restituisce [intestazione ridotta] + righe ridotte. Piu' lento di calamine,
    ma la memoria usata dipende solo dalle colonne tenute."""
    import zipfile
    import xml.etree.ElementTree as ET
    z = zipfile.ZipFile(path)
    wbx = ET.fromstring(z.read('xl/workbook.xml'))
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    target = {r.get('Id'): r.get('Target') for r in rels}
    mappa = {}
    for sh in wbx.iter(_NS + 'sheet'):
        t = target.get(sh.get(_NS_REL + 'id'), '').lstrip('/')
        mappa[sh.get('name')] = t if t.startswith('xl/') else 'xl/' + t
    condivise = []
    if 'xl/sharedStrings.xml' in z.namelist():
        for _, el in ET.iterparse(z.open('xl/sharedStrings.xml')):
            if el.tag == _NS + 'si':
                condivise.append(''.join(t.text or '' for t in el.iter(_NS + 't')))
                el.clear()

    def valore(c):
        tipo = c.get('t')
        v = c.find(_NS + 'v')
        if tipo == 's':
            return condivise[int(v.text)] if v is not None and v.text else None
        if tipo == 'inlineStr':
            return ''.join(t.text or '' for t in c.iter(_NS + 't'))
        if v is None or v.text is None:
            return None
        if tipo in (None, 'n'):
            try:
                return float(v.text)
            except ValueError:
                return v.text
        return v.text

    out, lettere, n_righe = [], None, 0
    for _, el in ET.iterparse(z.open(mappa[nome])):
        if el.tag != _NS + 'row':
            continue
        n_righe += 1
        if lettere is None:
            # ancora in cerca dell'intestazione: riga completa
            celle = [(c.get('r') or '').rstrip('0123456789') for c in el.iter(_NS + 'c')]
            vals = [valore(c) for c in el.iter(_NS + 'c')]
            utili = [(l, v) for l, v in zip(celle, vals)
                     if v is not None and _chiave(v) in chiavi_utili]
            if utili:
                lettere = [l for l, _ in utili]
                pos = {l: i for i, l in enumerate(lettere)}
                out.append([v for _, v in utili])
            elif n_righe > 50:
                break
        else:
            riga = [None] * len(lettere)
            for c in el.iter(_NS + 'c'):
                i = pos.get((c.get('r') or '').rstrip('0123456789'))
                if i is not None:
                    riga[i] = valore(c)
            out.append(riga)
        el.clear()
    return out


def righe_foglio(path, nome, modo='calamine', chiavi_utili=None):
    """(righe del foglio, lettore usato). Con modo='calamine': calamine, con il
    lettore di riserva se calamine rifiuta il file. Con modo='basso_consumo'
    (.xlsx/.xlsm): leggi_colonne_xlsx, solo le colonne in chiavi_utili."""
    if modo == 'basso_consumo' and path.lower().endswith(('.xlsx', '.xlsm')):
        return leggi_colonne_xlsx(path, nome, chiavi_utili), 'basso consumo di memoria'
    if path.lower().endswith(('.csv', '.txt')):
        grezzo = open(path, 'rb').read()
        try:
            t = grezzo.decode('utf-8-sig')
        except UnicodeDecodeError:
            t = grezzo.decode('cp1252')
        righe = t.splitlines()
        sep = max([';', ',', '\t', '|'], key=righe[0].count) if righe else ';'
        return [[c if c != '' else None for c in r] for r in csv.reader(righe, delimiter=sep)], 'csv'
    try:
        from python_calamine import CalamineWorkbook
        return (CalamineWorkbook.from_path(path).get_sheet_by_name(nome)
                .to_python(skip_empty_area=True), 'calamine')
    except ImportError:
        d = pd.read_excel(path, sheet_name=nome, header=None, dtype=object)
        return d.where(d.notna(), None).values.tolist(), 'pandas'
    except Exception as e:  # noqa: BLE001
        if not path.lower().endswith(('.xlsx', '.xlsm')):
            raise
        return apri_xlsx_grezzo(path)[1](nome), 'riserva (calamine: %s)' % str(e)[:50]


def _cache(tipo, path, foglio, funzione):
    """Risultato di funzione() dalla cache, o calcolato e salvato in cache."""
    st = os.stat(path)
    firma = '%s|%s|%s|%d|%d|%d' % (tipo, os.path.abspath(path).lower(), foglio,
                                   st.st_size, int(st.st_mtime), SCHEMA_CACHE)
    nome = os.path.join(CACHE_DIR, hashlib.md5(firma.encode('utf-8')).hexdigest() + '.pkl')
    try:
        with open(nome, 'rb') as fh:
            ris = pickle.load(fh)
        ris['da_cache'] = True
        return ris
    except Exception:  # noqa: BLE001
        pass
    ris = funzione()
    try:
        os.makedirs(CACHE_DIR, exist_ok=True)
        tmp = nome + '.%d.tmp' % os.getpid()
        with open(tmp, 'wb') as fh:
            pickle.dump(ris, fh, protocol=pickle.HIGHEST_PROTOCOL)
        os.replace(tmp, nome)
    except OSError:
        pass                                     # la cache e' solo un'ottimizzazione
    ris['da_cache'] = False
    return ris


def pulisci_cache(giorni=30):
    """Toglie dalla cache le letture piu' vecchie di 'giorni' giorni."""
    try:
        limite = time.time() - giorni * 86400
        for n in os.listdir(CACHE_DIR):
            f = os.path.join(CACHE_DIR, n)
            if os.path.getmtime(f) < limite:
                os.remove(f)
    except OSError:
        pass


def _codici(valori):
    """Num Domanda / Id Univoco come testo, senza '.0' finale."""
    out = []
    for v in valori:
        if v is None:
            out.append('')
        elif isinstance(v, float):
            out.append(str(int(v)) if v.is_integer() else repr(v))
        else:
            t = str(v).strip()
            out.append(t[:-2] if t.endswith('.0') else t)
    return out


def _date(valori):
    """Valori di cella -> date (data Excel, numero seriale, gg/mm/aaaa, aaaa-mm-gg)."""
    s = pd.Series(valori, dtype=object)
    ris = pd.Series(pd.NaT, index=s.index, dtype='datetime64[ns]')
    e_data = s.map(lambda v: isinstance(v, (dt.date, pd.Timestamp)))
    if e_data.any():
        ris[e_data] = pd.to_datetime(s[e_data], errors='coerce')
    e_num = s.map(lambda v: isinstance(v, (int, float)) and not isinstance(v, bool))
    if e_num.any():
        ris[e_num] = pd.Timestamp('1899-12-30') + pd.to_timedelta(
            s[e_num].astype(float), unit='D')
    e_testo = s.map(lambda v: isinstance(v, str) and v.strip() != '')
    if e_testo.any():
        t = s[e_testo].astype(str).str.strip().str[:10]
        d = pd.to_datetime(t, format='%d/%m/%Y', errors='coerce')
        d = d.fillna(pd.to_datetime(t, format='%Y-%m-%d', errors='coerce'))
        ris[e_testo] = d
    return ris


def _testi(valori):
    return ['' if v is None else str(v).strip() for v in valori]


def _leggi_domande(path, modo):
    csv_ = path.lower().endswith(('.csv', '.txt'))
    nomi = ['csv'] if csv_ else nomi_fogli(path)
    parti, lettori = [], set()
    richieste = {_chiave(c): c for c in CAMPI_DOMANDE}
    for nome in nomi:
        if _chiave(nome) in FOGLI_DA_SALTARE:
            continue
        righe, lettore = righe_foglio(path, nome, modo, set(richieste))
        h = next((i for i, r in enumerate(righe[:50])
                  if any(_chiave(v) == 'numdomanda' for v in r if v is not None)), None)
        if h is None:
            continue
        lettori.add(lettore)
        chiavi = [_chiave(v) if v is not None else '' for v in righe[h]]
        mancano = [c for k, c in richieste.items() if k not in chiavi]
        if mancano:
            raise ValueError('nel file delle domande (foglio %s) mancano le colonne: %s'
                             % (nome, ', '.join(mancano)))
        dati = righe[h + 1:]
        col = {}
        for k, c in richieste.items():
            j = chiavi.index(k)
            col[c] = [r[j] if j < len(r) else None for r in dati]
        parti.append(pd.DataFrame({
            'Num Domanda': _codici(col['Num Domanda']),
            'Id Univoco': _codici(col['Id Univoco']),
            'Sesso': _testi(col['Sesso']),
            'Data Nascita': _date(col['Data Nascita']).values,
            'Data Presentazione': _date(col['Data Presentazione']).values,
            'Stato': _testi(col['Stato']),
            'Settore': _testi(col['Settore']),
            'Gestione': _testi(col['Gestione']),
            'Fondo': _testi(col['Fondo']),
        }))
    if not parti:
        raise ValueError("nessun foglio del file delle domande ha la colonna 'Num Domanda'")
    return {'df': pd.concat(parti, ignore_index=True), 'lettore': ', '.join(sorted(lettori))}


CHIAVI_ABB = {'moredinumdomanda', 'numdomanda', 'annoiniziobeneficio'} | \
    {'onere%dcalcolato' % a for a in ANNI}


def _leggi_foglio_abb(path, nome, modo):
    """Num Domanda presenti nel foglio e, per il foglio Abbinamento, anno di
    inizio e oneri calcolati."""
    righe, lettore = righe_foglio(path, nome, modo, CHIAVI_ABB)
    ris = {'foglio': nome, 'domande': [], 'abb': None, 'lettore': lettore}
    if not righe:
        return ris
    chiavi = [_chiave(c) if c is not None else '' for c in righe[0]]
    dati = righe[1:]
    k_dom = next((i for i, k in enumerate(chiavi) if k in ('moredinumdomanda', 'numdomanda')), None)
    if k_dom is not None:
        ris['domande'] = [d for d in _codici([r[k_dom] if k_dom < len(r) else None for r in dati])
                          if d]
    if _chiave(nome) == 'abbinamento':
        if 'annoiniziobeneficio' not in chiavi:
            raise ValueError('nel foglio Abbinamento manca la colonna "Anno inizio beneficio" '
                             '(colonna BM, la crea la macro AbbinaMorediPop): rilanciare quella '
                             'macro o aprire e salvare il file con Excel')
        i_anno = chiavi.index('annoiniziobeneficio')
        colonne = {'anno_inizio': [a_num(r[i_anno]) if i_anno < len(r) else None for r in dati]}
        for a in ANNI:
            k = 'onere%dcalcolato' % a
            if k not in chiavi:
                raise ValueError('nel foglio Abbinamento manca la colonna "Onere %d calcolato"' % a)
            i = chiavi.index(k)
            colonne[a] = [a_num(r[i]) if i < len(r) else None for r in dati]
        df = pd.DataFrame(colonne)
        if len(df) and df[ANNI].isna().all().all():
            raise ValueError('le colonne "Onere ... calcolato" del foglio Abbinamento sono vuote: '
                             'sono formule, il file va aperto e salvato con Excel (la macro '
                             'AbbinaMorediPop lo fa da sola)')
        ris['abb'] = df
    return ris


def _esegui(compito, modo='calamine'):
    """Un compito di lettura (in un processo separato), passando dalla cache."""
    tipo, path, foglio = compito
    if tipo == 'domande':
        return _cache(tipo, path, '', lambda: _leggi_domande(path, modo))
    return _cache(tipo, path, foglio, lambda: _leggi_foglio_abb(path, foglio, modo))


def leggi_tutto(path_domande, path_abb, basso_consumo=False):
    """Legge in parallelo il file domande e i fogli utili dell'abbinamento.
    Restituisce (domande, insieme dei Num Domanda agganciati, DataFrame del
    foglio Abbinamento, righe di dettaglio per il foglio Info)."""
    fogli = [f for f in nomi_fogli(path_abb) if _chiave(f) not in FOGLI_DA_SALTARE]
    if not any(_chiave(f) == 'abbinamento' for f in fogli):
        raise ValueError('nel file di abbinamento manca il foglio "Abbinamento"')
    compiti = [('domande', path_domande, '')] + [('abb', path_abb, f) for f in fogli]
    risultati = [None] * len(compiti)
    if basso_consumo:                    # scelto dall'utente: niente calamine
        n = 0
    # 1) calamine in parallelo, al massimo MAX_PROCESSI fogli insieme (ogni
    #    foglio grande occupa centinaia di MB durante la lettura)
    else:
        n = min(len(compiti), MAX_PROCESSI, max(1, os.cpu_count() or 1))
    try:
        if n == 0:
            raise BrokenProcessPool('lettura a basso consumo richiesta')
        with ProcessPoolExecutor(max_workers=n) as ex:
            futuri = [ex.submit(_esegui, c) for c in compiti]
            for i, f in enumerate(futuri):
                try:
                    risultati[i] = f.result()
                except BrokenProcessPool:
                    raise
                except MemoryError:
                    pass
    except BrokenProcessPool:
        pass                 # un processo e' stato terminato (di solito: memoria)
    # 2) ripiego: i fogli non ancora letti con il lettore a basso consumo di
    #    memoria, prima ancora 2 alla volta, poi (se serve) uno alla volta;
    #    sempre in processi separati, cosi' un errore di memoria non chiude lo script
    for n_rip in (MAX_PROCESSI, 1):
        mancanti = [i for i, r in enumerate(risultati) if r is None]
        if not mancanti:
            break
        try:
            with ProcessPoolExecutor(max_workers=min(n_rip, len(mancanti))) as ex:
                futuri = {i: ex.submit(_esegui, compiti[i], 'basso_consumo') for i in mancanti}
                for i, f in futuri.items():
                    risultati[i] = f.result()
        except BrokenProcessPool:
            continue
    mancanti = [i for i, r in enumerate(risultati) if r is None]
    if mancanti:
        c = compiti[mancanti[0]]
        raise MemoryError(
            'memoria insufficiente per leggere %s%s anche con il lettore a basso consumo. '
            '%sChiudere altri programmi e riprovare.'
            % (os.path.basename(c[1]), (' / ' + c[2]) if c[2] else '',
               'Python e\' a 32 bit (massimo ~2 GB di memoria): installare la versione '
               'a 64 bit da python.org. ' if PYTHON_32BIT else ''))
    dom = risultati[0]['df']
    agganciate, abb, dettaglio = set(), None, []
    dettaglio.append(['File domande', '%d righe' % len(dom), risultati[0]['lettore'],
                      'cache' if risultati[0]['da_cache'] else 'letto'])
    for r in risultati[1:]:
        agganciate.update(r['domande'])
        if r['abb'] is not None:
            abb = r['abb']
        dettaglio.append(['Abbinamento / ' + r['foglio'], '%d Num Domanda' % len(r['domande']),
                          r['lettore'], 'cache' if r['da_cache'] else 'letto'])
    return dom, agganciate, abb, dettaglio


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
    ap.add_argument('--basso-consumo', action='store_true',
                    help='usa subito il lettore a basso consumo di memoria')
    a = ap.parse_args()

    # --- lettura (in parallelo, con cache)
    pulisci_cache()
    dom, domande_abb, abb, dettaglio_lettura = leggi_tutto(a.domande, a.abbinamento, a.basso_consumo)
    dom = dom[dom['Num Domanda'] != ''].copy()
    # stato nella grafia standard (maiuscole/spazi diversi -> stessa riga della matrice)
    standard = {re.sub(r'\s+', ' ', x.lower()): x for x in STATI}
    # (una normalizzazione per valore distinto, non per riga)
    distinti = {x: standard.get(re.sub(r'\s+', ' ', x.lower()), x) for x in dom['Stato'].unique()}
    dom['Stato'] = dom['Stato'].map(distinti)
    dom['Anno'] = dom['Data Presentazione'].dt.year.astype('Int64')
    dom['Mese'] = dom['Data Presentazione'].dt.month.astype('Int64')

    # --- aggancio al file pop/moredi (per Num Domanda, tutti i fogli)
    medie = medie_onere(abb)
    # confronto diretto con l'insieme (molto piu' veloce di Series.isin su un set grande)
    dom['Agganciata'] = ['SI' if d in domande_abb else 'NO' for d in dom['Num Domanda']]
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
    info += [[], ['Lettura', 'Contenuto', 'Lettore', 'Origine']] + dettaglio_lettura
    info += [['Python', '%d bit' % (struct.calcsize('P') * 8)]]
    info_df = pd.DataFrame(info).fillna('')
    nomi = ['Voce', 'Valore', 'Lettore', 'Origine']
    info_df.columns = (nomi + ['Colonna %d' % i for i in range(5, info_df.shape[1] + 1)])[:info_df.shape[1]]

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
