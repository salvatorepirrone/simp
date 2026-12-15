#!/usr/bin/env python3
"""
accoda_graduatorie.py
Uso: python accoda_graduatorie.py <elenco_file.txt> <output_csv> <output_xlsx>

  <elenco_file.txt>  file di origine, uno per riga (lo scrive la macro VBA
                     AccodaGraduatorie.bas)
  <output_csv>       CSV con tutti i record accodati e i calcoli
  <output_xlsx>      Excel con la matrice aggregata

Si leggono, in ogni file, i soli fogli il cui nome inizia con "Graduatoria"
seguito da un anno (es. "Graduatoria 2022", "Graduatoria 2026 1°"); gli altri
fogli sono ignorati. Colonne attese (nomi riconosciuti ignorando maiuscole,
spazi, apostrofi e accenti):
  CODICE SEDE, CODICE ZONA, NUMERO DOMUS, CODICE FISCALE, TIPOLOGIA WEBDOM,
  CATEGORIA, ENTE, ESITO VERIFICA ALTRI ENTI, TIPO ATTIVITA' GRAVOSA,
  DATA DOMANDA, DATA RAGGIUNGIMENTO REQUISITO CONTRIBUTIVO,
  DATA RAGGIUNGIMENTO REQUISITI, DECORRENZA, SCADENZA INDENNITA',
  STATO DOMANDA, ONERE
Date nel formato aaaammgg (anche date Excel o gg/mm/aaaa). Tutte le colonne
non numeriche restano testo (codici con zeri iniziali).

CSV (separatore ';', decimali ','): file | foglio | graduatoria (anno) |
scrutinio | tutte le colonne del foglio | e, a seguire:
  Mesi fruizione   dal mese di DECORRENZA compreso al mese di SCADENZA
                   INDENNITA' escluso (0 se la scadenza non e' successiva)
  Onere mensile    ONERE / Mesi fruizione (0 se i mesi sono 0)
  Mesi AAAA        mesi di fruizione che cadono nell'anno AAAA (2022-2026)
  Onere AAAA       Onere mensile x Mesi AAAA
  Mesi altri anni / Onere altri anni   la parte fuori dal periodo 2022-2026
                   (cosi' Onere 2022 + ... + Onere 2026 + Onere altri anni =
                   ONERE per ogni domanda con mesi > 0)

DECORRENZA CORRETTA (colonne in fondo al CSV): dai fogli "Domande di
prestazione" (Num Domanda, Id Univoco, ..., Data Presentazione, ...) e
"decodifica precoci" (Id Univoco <-> codice fiscale), letti da tutti i file:
  codice fiscale della graduatoria -> decodifica -> Id Univoco -> domande
  - si usano solo le domande ACCOLTE (anche "Accolta senza emissione
    elaborati") o GIACENTI: la prima accolta per data, in assenza la prima
    giacente;
  - domanda usabile trovata: Decorrenza corretta = la maggiore tra la
    DECORRENZA e il primo giorno del mese successivo alla Data Presentazione;
  - nessuna domanda accolta o giacente: Decorrenza corretta = 01/01/2027.
  Mesi corretti: dalla decorrenza corretta alla SCADENZA INDENNITA' (invariata,
  mese di scadenza escluso), quindi oneri corretti <= oneri originali.
  Colonne: Id Univoco | Esito aggancio | N. domande prestazione | N. domande
  accolte o giacenti | Num Domanda prestazione | Stato domanda prestazione |
  Data domanda prestazione | Decorrenza corretta | Mesi corretti |
  Mesi corretti AAAA | Onere corretto AAAA (= Onere mensile x Mesi corretti
  AAAA) | Mesi/Onere corretto altri anni.

Excel:
  Matrice  Anno decorrenza | Anno fine | Anno onere | Categoria |
           Tipo attivita' gravosa | Tipologia | Graduatoria | Stato domanda |
           Importo (somma dell'onere dell'anno) | Importo corretto (con la
           decorrenza corretta) | Numero (domande con fruizione nell'anno) |
           Numero corretto (domande con fruizione corretta nell'anno)
           Una riga per ogni combinazione; ogni domanda conta in ogni anno
           onere (2022-2026) in cui ha mesi di fruizione. Le domande senza
           mesi nel periodo compaiono con Anno onere vuoto e Importo 0, cosi'
           il numero di domande non si perde.
           Anno fine = anno della SCADENZA INDENNITA'.
  Info     per file e foglio: righe, totale ONERE, onere ripartito, controlli

Output su stdout (letto dalla macro VBA):
  OK|n_file|n_fogli|n_domande|righe_matrice|tot_onere|tot_ripartito_2022_2026|
    tot_altri_anni|domande_mesi_zero|date_non_valide|onere_non_numerico|secondi|
    domande_trovate|domande_non_trovate|tot_onere_corretto_2022_2026|piu_domande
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
import unicodedata

import pandas as pd

ANNI = list(range(2022, 2027))
RE_FOGLIO = re.compile(r'^\s*graduatoria\s*(\d{4})\s*(.*)$', re.IGNORECASE)
MAX_RIGHE_XLSX = 1_048_575
# colonne usate nei calcoli (chiave normalizzata -> nome interno)
CHIAVI = {
    'codicefiscale': 'cf',
    'categoria': 'categoria',
    'tipoattivitagravosa': 'gravosa',
    'tipologiawebdom': 'tipologia',
    'decorrenza': 'decorrenza',
    'scadenzaindennita': 'scadenza',
    'statodomanda': 'stato',
    'onere': 'onere',
}


DECORRENZA_SE_NON_TROVATA = (2027, 1, 1)  # decorrenza corretta se la domanda non c'e'
RE_CF = re.compile(r'^[A-Z]{6}[0-9LMNPQRSTUV]{2}[A-Z][0-9LMNPQRSTUV]{2}[A-Z][0-9LMNPQRSTUV]{3}[A-Z]$')


def _chiave(nome):
    """"TIPO ATTIVITA' GRAVOSA" / "Tipo attività gravosa" -> 'tipoattivitagravosa'."""
    t = unicodedata.normalize('NFKD', str(nome)).encode('ascii', 'ignore').decode('ascii')
    return re.sub(r'[^a-z0-9]', '', t.lower())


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
    """(nomi fogli, funzione di lettura, lettore)."""
    try:
        from python_calamine import CalamineWorkbook
        wb = CalamineWorkbook.from_path(path)
        cache = {}

        def leggi(n):
            if n not in cache:
                cache[n] = wb.get_sheet_by_name(n).to_python(skip_empty_area=True)
            return cache[n]
        # prova subito i fogli utili: se calamine rifiuta il file si usa la riserva
        for n in wb.sheet_names:
            if RE_FOGLIO.match(n) or _chiave(n) == 'domandediprestazione' \
                    or _chiave(n).startswith('decodifica'):
                leggi(n)
        return wb.sheet_names, leggi, 'calamine'
    except ImportError:
        x = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
        return list(x), (lambda n: x[n].where(x[n].notna(), None).values.tolist()), 'pandas'
    except Exception as e:  # noqa: BLE001
        if not path.lower().endswith(('.xlsx', '.xlsm')):
            raise
        nomi, leggi = apri_xlsx_grezzo(path)
        return nomi, leggi, 'riserva (calamine: %s)' % str(e)[:50]


# ----------------------------------------------------------------------------
# Conversioni
# ----------------------------------------------------------------------------
def testo(v):
    """Valore di cella come testo (codici: niente '.0', zeri iniziali mantenuti
    se nel file la cella e' testo)."""
    if v is None:
        return ''
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v).replace('.', ',')
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime('%d/%m/%Y')
    return str(v).strip()


def data(v):
    """-> (anno, mese, giorno) oppure None; accetta aaaammgg (testo o numero),
    data Excel, numero seriale, gg/mm/aaaa, aaaa-mm-gg."""
    if v is None:
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        return (v.year, v.month, v.day)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = int(v)
        if 19000101 <= n <= 21001231:
            a, m, g = n // 10000, n // 100 % 100, n % 100
            return (a, m, g) if 1 <= m <= 12 and 1 <= g <= 31 else None
        if 1 <= n < 100000:                                   # seriale Excel
            d = dt.date(1899, 12, 30) + dt.timedelta(days=n)
            return (d.year, d.month, d.day)
        return None
    t = str(v).strip()
    if not t or set(t) <= {'0'}:
        return None
    if re.fullmatch(r'\d{8}', t):
        return data(int(t))
    m = re.match(r'^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})', t)
    if m:
        return (int(m.group(3)), int(m.group(2)), int(m.group(1)))
    m = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})', t)
    if m:
        return (int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return None


def numero(v):
    """-> float, None se vuoto, False se non numerico."""
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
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


def mesi_per_anno(dec, sca):
    """Mesi di fruizione: dal mese di decorrenza (compreso) al mese di scadenza
    (escluso). Restituisce (totale, {anno: mesi}, mesi fuori da ANNI)."""
    if dec is None or sca is None:
        return 0, {a: 0 for a in ANNI}, 0
    inizio = dec[0] * 12 + dec[1] - 1          # indice del primo mese
    fine = sca[0] * 12 + sca[1] - 1            # indice del mese di scadenza (escluso)
    tot = max(0, fine - inizio)
    per_anno = {}
    for a in ANNI:
        per_anno[a] = max(0, min(fine, a * 12 + 12) - max(inizio, a * 12))
    return tot, per_anno, tot - sum(per_anno.values())


def _codice(v):
    """Id Univoco / Num Domanda come testo (senza '.0')."""
    t = testo(v)
    return t[:-2] if t.endswith('.0') else t


def leggi_domande_prestazione(righe, etichetta):
    """Foglio "Domande di prestazione" -> {Id Univoco: [(data presentazione,
    num domanda, stato), ...]}."""
    h = next((i for i, r in enumerate(righe[:20])
              if 'idunivoco' in [_chiave(c) for c in r if c is not None]), None)
    if h is None:
        raise ValueError('%s: colonna "Id Univoco" non trovata' % etichetta)
    chiavi = [_chiave(c) if c is not None else '' for c in righe[h]]
    for k in ('idunivoco', 'datapresentazione'):
        if k not in chiavi:
            raise ValueError('%s: colonna mancante (%s)' % (etichetta, k))
    i_id, i_data = chiavi.index('idunivoco'), chiavi.index('datapresentazione')
    i_num = chiavi.index('numdomanda') if 'numdomanda' in chiavi else None
    i_stato = chiavi.index('stato') if 'stato' in chiavi else None
    out = {}
    for r in righe[h + 1:]:
        if i_id >= len(r):
            continue
        id_ = _codice(r[i_id])
        d = data(r[i_data]) if i_data < len(r) else None
        if not id_ or d is None:
            continue
        out.setdefault(id_, []).append(
            (d, _codice(r[i_num]) if i_num is not None and i_num < len(r) else '',
             testo(r[i_stato]) if i_stato is not None and i_stato < len(r) else ''))
    return out


def leggi_decodifica(righe, etichetta):
    """Foglio "decodifica precoci" -> {codice fiscale: Id Univoco}. Colonna ID
    riconosciuta dal nome (Id Univoco, ID, ...), colonna CF dal nome o dal
    contenuto (16 caratteri)."""
    for h, r in enumerate(righe[:20]):
        chiavi = [_chiave(c) if c is not None else '' for c in r]
        i_id = next((j for j, k in enumerate(chiavi)
                     if k in ('idunivoco', 'id', 'idanonimo') or k.startswith('idunivoco')), None)
        if i_id is None:
            continue
        i_cf = next((j for j, k in enumerate(chiavi)
                     if k in ('codicefiscale', 'cf', 'codfisc', 'codicefisc')), None)
        if i_cf is None:                     # dal contenuto
            campione = righe[h + 1:h + 201]
            migliore, quota = None, 0.0
            for j in range(len(chiavi)):
                vals = [str(x[j]).strip().upper() for x in campione
                        if j < len(x) and x[j] not in (None, '')]
                if vals:
                    q = sum(bool(RE_CF.match(v)) for v in vals) / len(vals)
                    if q > quota:
                        migliore, quota = j, q
            i_cf = migliore if quota >= 0.5 else None
        if i_cf is None:
            raise ValueError('%s: colonna del codice fiscale non trovata' % etichetta)
        out = {}
        for x in righe[h + 1:]:
            if max(i_id, i_cf) < len(x):
                cf, id_ = testo(x[i_cf]).upper().replace(' ', ''), _codice(x[i_id])
                if cf and id_:
                    out.setdefault(cf, id_)
        return out
    raise ValueError('%s: colonna "Id Univoco" non trovata' % etichetta)


def _stato(t):
    """'Accolta', 'Accolta senza emissione elaborati' -> 'accolta';
    'Giacente' -> 'giacente'; altro -> ''."""
    t = (t or '').strip().lower()
    if t.startswith('accolta'):
        return 'accolta'
    if t.startswith('giacente'):
        return 'giacente'
    return ''


def mese_successivo(d):
    """Primo giorno del mese successivo a d (anno, mese, giorno)."""
    return (d[0] + 1, 1, 1) if d[1] == 12 else (d[0], d[1] + 1, 1)


# ----------------------------------------------------------------------------
def elabora_file(path):
    nome_file = os.path.basename(path)
    fogli, leggi, lettore = leggi_fogli(path)
    record, info, intestazione = [], [], None
    domande, decod = {}, {}
    for f in fogli:
        k = _chiave(f)
        if k == 'domandediprestazione':
            for id_, l in leggi_domande_prestazione(leggi(f), '%s / %s' % (nome_file, f)).items():
                domande.setdefault(id_, []).extend(l)
            continue
        if k.startswith('decodifica'):
            for cf, id_ in leggi_decodifica(leggi(f), '%s / %s' % (nome_file, f)).items():
                decod.setdefault(cf, id_)
            continue
        m = RE_FOGLIO.match(f)
        if not m:
            continue
        anno_grad, scrutinio = int(m.group(1)), m.group(2).strip()
        righe = leggi(f)
        h = next((i for i, r in enumerate(righe[:20])
                  if 'decorrenza' in [_chiave(c) for c in r if c is not None]
                  and 'onere' in [_chiave(c) for c in r if c is not None]), None)
        if h is None:
            raise ValueError('%s / %s: intestazione con DECORRENZA e ONERE non trovata'
                             % (nome_file, f))
        nomi = [str(c).strip() if c is not None else '' for c in righe[h]]
        chiavi = [_chiave(c) for c in nomi]
        pos = {}
        for k, interno in CHIAVI.items():
            if k not in chiavi:
                raise ValueError('%s / %s: colonna mancante (%s). Colonne trovate: %s'
                                 % (nome_file, f, k, ', '.join(n for n in nomi if n)[:200]))
            pos[interno] = chiavi.index(k)
        tieni = [j for j, n in enumerate(nomi) if n]
        if intestazione is None:
            intestazione = [nomi[j] for j in tieni]
        n_righe, tot_onere = 0, 0.0
        for r in righe[h + 1:]:
            if not any(v not in (None, '') for v in r):
                continue
            n_righe += 1

            def cella(campo):
                j = pos[campo]
                return r[j] if j < len(r) else None
            dec, sca = data(cella('decorrenza')), data(cella('scadenza'))
            on = numero(cella('onere'))
            on_ko = on is False
            on = on if isinstance(on, float) else 0.0
            mesi, per_anno, mesi_altri = mesi_per_anno(dec, sca)
            mensile = on / mesi if mesi > 0 else 0.0
            tot_onere += on
            record.append({
                'file': nome_file, 'foglio': f, 'graduatoria': anno_grad,
                'scrutinio': scrutinio,
                'valori': [testo(r[j]) if j < len(r) else '' for j in tieni],
                'categoria': testo(cella('categoria')), 'gravosa': testo(cella('gravosa')),
                'tipologia': testo(cella('tipologia')), 'stato': testo(cella('stato')),
                'anno_dec': dec[0] if dec else None, 'anno_fine': sca[0] if sca else None,
                'date_ko': (dec is None and cella('decorrenza') not in (None, '')) or
                           (sca is None and cella('scadenza') not in (None, '')),
                'onere_ko': on_ko,
                'onere': on, 'mesi': mesi, 'mensile': mensile, 'per_anno': per_anno,
                'mesi_altri': mesi_altri,
                'cf': testo(cella('cf')).upper().replace(' ', ''), 'dec': dec, 'sca': sca,
            })
        info.append([nome_file, f, anno_grad, scrutinio, n_righe, tot_onere, lettore])
    if not info and not domande and not decod:
        raise ValueError('%s: nessun foglio "Graduatoria aaaa", "Domande di prestazione" '
                         'o "decodifica precoci"' % nome_file)
    return record, info, intestazione, domande, decod


def correggi_decorrenze(record, domande, decod):
    """DECORRENZA corretta e oneri corretti per ogni record:
    - si considerano solo le domande di prestazione ACCOLTE (anche "Accolta
      senza emissione elaborati") o GIACENTI (CF -> decodifica -> Id Univoco ->
      domande): la prima accolta per data, in assenza la prima giacente;
    - domanda usabile trovata: la maggiore tra la DECORRENZA della graduatoria
      e il primo giorno del mese successivo alla sua Data Presentazione;
    - nessuna domanda accolta o giacente: DECORRENZA_SE_NON_TROVATA (1/1/2027).
    I mesi corretti vanno dalla decorrenza corretta alla SCADENZA INDENNITA'
    (invariata, mese di scadenza escluso); gli oneri corretti usano lo stesso
    onere mensile (ONERE / mesi originali). La decorrenza corretta non e' mai
    anteriore a quella originale, quindi gli oneri corretti non superano mai
    quelli originali."""
    conta = {}
    for x in record:
        id_ = decod.get(x['cf']) if x['cf'] else None
        tutte = domande.get(id_, []) if id_ else []
        # solo domande accolte o giacenti: la prima accolta per data, in
        # assenza la prima giacente
        accolte = sorted(d for d in tutte if _stato(d[2]) == 'accolta')
        giacenti = sorted(d for d in tutte if _stato(d[2]) == 'giacente')
        scelta = accolte[0] if accolte else (giacenti[0] if giacenti else None)
        if not x['cf']:
            esito = 'Codice fiscale vuoto'
        elif id_ is None:
            esito = 'CF assente nella decodifica'
        elif not tutte:
            esito = 'Nessuna domanda per l\'Id Univoco'
        elif scelta is None:
            esito = 'Nessuna domanda accolta o giacente'
        elif accolte:
            esito = 'Domanda accolta'
        else:
            esito = 'Domanda giacente'
        conta[esito] = conta.get(esito, 0) + 1
        if scelta:
            dom = scelta[0]
            cand = mese_successivo(dom)
            dec_c = max(x['dec'], cand) if x['dec'] else cand
        else:
            dom, dec_c = None, DECORRENZA_SE_NON_TROVATA
        mesi_c, per_anno_c, altri_c = mesi_per_anno(dec_c, x['sca'])
        x.update({'id': id_ or '', 'data_dom': dom, 'n_dom': len(tutte), 'esito': esito,
                  'dec_c': dec_c, 'mesi_c': mesi_c, 'per_anno_c': per_anno_c,
                  'altri_c': altri_c, 'num_dom': scelta[1] if scelta else '',
                  'stato_dom': scelta[2] if scelta else '',
                  'n_utili': len(accolte) + len(giacenti)})
    return conta


def scrivi_csv(path, record, intestazione):
    tmp = path + '.tmp'

    def num(x):
        return ('%.2f' % x).replace('.', ',')

    def gma(d):
        return '%02d/%02d/%04d' % (d[2], d[1], d[0]) if d else ''
    with open(tmp, 'w', newline='', encoding='utf-8-sig') as fh:
        w = csv.writer(fh, delimiter=';')
        w.writerow(['File', 'Foglio', 'Graduatoria', 'Scrutinio'] + intestazione +
                   ['Mesi fruizione', 'Onere mensile'] +
                   ['Mesi %d' % a for a in ANNI] + ['Onere %d' % a for a in ANNI] +
                   ['Mesi altri anni', 'Onere altri anni'] +
                   ['Id Univoco', 'Esito aggancio', 'N. domande prestazione',
                    'N. domande accolte o giacenti', 'Num Domanda prestazione',
                    'Stato domanda prestazione', 'Data domanda prestazione', 'Decorrenza corretta',
                    'Mesi corretti'] +
                   ['Mesi corretti %d' % a for a in ANNI] +
                   ['Onere corretto %d' % a for a in ANNI] +
                   ['Mesi corretti altri anni', 'Onere corretto altri anni'])
        for x in record:
            w.writerow([x['file'], x['foglio'], x['graduatoria'], x['scrutinio']] + x['valori'] +
                       [x['mesi'], num(x['mensile'])] +
                       [x['per_anno'][a] for a in ANNI] +
                       [num(x['mensile'] * x['per_anno'][a]) for a in ANNI] +
                       [x['mesi_altri'], num(x['mensile'] * x['mesi_altri'])] +
                       [x['id'], x['esito'], x['n_dom'], x['n_utili'], x['num_dom'],
                        x['stato_dom'], gma(x['data_dom']),
                        gma(x['dec_c']), x['mesi_c']] +
                       [x['per_anno_c'][a] for a in ANNI] +
                       [num(x['mensile'] * x['per_anno_c'][a]) for a in ANNI] +
                       [x['altri_c'], num(x['mensile'] * x['altri_c'])])
    os.replace(tmp, path)


def matrice(record):
    righe = []
    for x in record:
        base = {'Anno decorrenza': x['anno_dec'], 'Anno fine': x['anno_fine'],
                'Categoria': x['categoria'], 'Tipo attivita\' gravosa': x['gravosa'],
                'Tipologia': x['tipologia'],
                'Graduatoria': ('%d %s' % (x['graduatoria'], x['scrutinio'])).strip(),
                'Stato domanda': x['stato']}
        # anni con mesi di fruizione, originali o corretti
        anni = [a for a in ANNI if x['per_anno'][a] > 0 or x['per_anno_c'][a] > 0]
        if not anni:
            righe.append(dict(base, **{'Anno onere': None, 'Importo': 0.0,
                                       'Importo corretto': 0.0, 'Numero': 1,
                                       'Numero corretto': 1}))
        for a in anni:
            righe.append(dict(base, **{
                'Anno onere': a,
                'Importo': x['mensile'] * x['per_anno'][a],
                'Importo corretto': x['mensile'] * x['per_anno_c'][a],
                'Numero': 1 if x['per_anno'][a] > 0 else 0,
                'Numero corretto': 1 if x['per_anno_c'][a] > 0 else 0}))
    df = pd.DataFrame(righe)
    dim = ['Anno decorrenza', 'Anno fine', 'Anno onere', 'Categoria',
           "Tipo attivita' gravosa", 'Tipologia', 'Graduatoria', 'Stato domanda']
    for c in ['Anno decorrenza', 'Anno fine', 'Anno onere']:
        df[c] = df[c].astype('Int64')
    m = (df.groupby(dim, dropna=False, sort=True)
         .agg(**{'Importo': ('Importo', 'sum'), 'Importo corretto': ('Importo corretto', 'sum'),
                 'Numero': ('Numero', 'sum'), 'Numero corretto': ('Numero corretto', 'sum')})
         .reset_index())
    return m


def scrivi_xlsx(path, m, info):
    tmp = path + '.tmp.xlsx'
    try:
        import xlsxwriter
    except ImportError:
        with pd.ExcelWriter(tmp, engine='openpyxl') as xw:
            m.to_excel(xw, sheet_name='Matrice', index=False)
            pd.DataFrame(info).to_excel(xw, sheet_name='Info', index=False, header=False)
        os.replace(tmp, path)
        return
    wb = xlsxwriter.Workbook(tmp)
    f_head = wb.add_format({'bold': True, 'bg_color': '#DDEBF7', 'border': 1,
                            'text_wrap': True, 'valign': 'top'})
    f_imp = wb.add_format({'num_format': '#,##0.00'})
    f_int = wb.add_format({'num_format': '#,##0'})
    ws = wb.add_worksheet('Matrice')
    ws.write_row(0, 0, list(m.columns), f_head)
    ws.set_row(0, 30)
    for j, c in enumerate(m.columns):
        ws.set_column(j, j, 14 if c != 'Graduatoria' else 18)
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, max(1, len(m)), len(m.columns) - 1)
    for i, riga in enumerate(m.itertuples(index=False), start=1):
        for j, v in enumerate(riga):
            if v is None or (isinstance(v, float) and v != v) or v is pd.NA:
                continue
            c = m.columns[j]
            if c in ('Importo', 'Importo corretto'):
                ws.write_number(i, j, float(v), f_imp)
            elif c in ('Numero', 'Numero corretto'):
                ws.write_number(i, j, int(v), f_int)
            elif isinstance(v, str):
                ws.write_string(i, j, v)
            else:
                ws.write_number(i, j, int(v))
    wi = wb.add_worksheet('Info')
    for i, riga in enumerate(info):
        for j, v in enumerate(riga):
            if v is None:
                continue
            wi.write(i, j, v, f_imp if isinstance(v, float) else None)
    wi.set_column(0, 0, 55)
    wi.set_column(1, 7, 16)
    wb.close()
    os.replace(tmp, path)


def main():
    t0 = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument('elenco')
    ap.add_argument('output_csv')
    ap.add_argument('output_xlsx')
    a = ap.parse_args()
    grezzo = open(a.elenco, 'rb').read()
    try:
        el = grezzo.decode('utf-8-sig')
    except UnicodeDecodeError:
        el = grezzo.decode('cp1252')
    files = [r.strip() for r in el.splitlines() if r.strip()]
    if not files:
        raise RuntimeError('nessun file indicato')

    record, info_fogli, intest = [], [], None
    domande, decod = {}, {}
    for f in files:
        r, i, h, dm, dc = elabora_file(f)
        if h is not None:
            if intest is None:
                intest = h
            elif h != intest:
                raise RuntimeError('%s: colonne diverse dal primo file letto' % os.path.basename(f))
        record += r
        info_fogli += i
        for id_, l in dm.items():
            domande.setdefault(id_, []).extend(l)
        for cf, id_ in dc.items():
            decod.setdefault(cf, id_)
    if not record:
        raise RuntimeError('nessun foglio "Graduatoria aaaa" nei file indicati')
    conta = correggi_decorrenze(record, domande, decod)

    scrivi_csv(a.output_csv, record, intest)
    m = matrice(record)
    if len(m) > MAX_RIGHE_XLSX:
        raise RuntimeError('matrice di %d righe: troppe per Excel' % len(m))

    tot = sum(x['onere'] for x in record)
    ripartito = sum(x['mensile'] * x['per_anno'][y] for x in record for y in ANNI)
    altri = sum(x['mensile'] * x['mesi_altri'] for x in record)
    mesi_zero = sum(1 for x in record if x['mesi'] == 0)
    onere_mesi_zero = sum(x['onere'] for x in record if x['mesi'] == 0)
    date_ko = sum(1 for x in record if x['date_ko'])
    trovate = conta.get('Domanda accolta', 0) + conta.get('Domanda giacente', 0)
    corretto = sum(x['mensile'] * x['per_anno_c'][y] for x in record for y in ANNI)
    piu_domande = sum(1 for x in record if x['n_utili'] > 1)
    mensile_zero = sum(1 for x in record if x['mesi'] == 0 and x['mesi_c'] > 0 and x['onere'] > 0)
    onere_ko = sum(1 for x in record if x['onere_ko'])
    info = [['Elaborazione del', time.strftime('%d/%m/%Y %H:%M')],
            ['File', len(files)],
            ['Fogli "Graduatoria" letti', len(info_fogli)],
            ['Domande (righe)', len(record)],
            ['Totale ONERE', tot],
            ['Onere ripartito negli anni %d-%d' % (ANNI[0], ANNI[-1]), ripartito],
            ['Onere ripartito in anni fuori dal periodo', altri],
            ['Domande con 0 mesi (scadenza non successiva alla decorrenza, o date mancanti)',
             mesi_zero],
            ['  loro ONERE (non ripartito in nessun anno)', onere_mesi_zero],
            ['Date di decorrenza/scadenza non interpretabili', date_ko],
            ['ONERE non numerico (considerato 0)', onere_ko],
            ['Righe della matrice', len(m)],
            [],
            ['DECORRENZA CORRETTA', ''],
            ['Righe "Domande di prestazione" lette (Id Univoco distinti)', len(domande)],
            ['Codici fiscali nella decodifica', len(decod)]] + \
           [['  ' + k, v] for k, v in sorted(conta.items())] + \
           [['  con piu\' domande accolte o giacenti (usata la prima accolta, '
             'in assenza la prima giacente)', piu_domande],
            ['Onere corretto %d-%d' % (ANNI[0], ANNI[-1]), corretto],
            ['Domande con ONERE > 0 ma 0 mesi originali (onere mensile non calcolabile, '
             'onere corretto = 0)', mensile_zero],
            [],
            ['File', 'Foglio', 'Graduatoria', 'Scrutinio', 'Domande', 'Totale ONERE', 'Lettore']]
    info += info_fogli
    scrivi_xlsx(a.output_xlsx, m, info)

    print('OK|%d|%d|%d|%d|%.2f|%.2f|%.2f|%d|%d|%d|%.1f|%d|%d|%.2f|%d' % (
        len(files), len(info_fogli), len(record), len(m), tot, ripartito, altri,
        mesi_zero, date_ko, onere_ko, time.time() - t0,
        trovate, len(record) - trovate,
        corretto, piu_domande))


if __name__ == '__main__':
    try:
        main()
    except Exception as e:  # noqa: BLE001
        print('ERRORE|%s' % e)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)
