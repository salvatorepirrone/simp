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

Excel:
  Matrice  Anno decorrenza | Anno fine | Anno onere | Categoria |
           Tipo attivita' gravosa | Tipologia | Graduatoria | Stato domanda |
           Importo (somma dell'onere dell'anno) | Numero (domande)
           Una riga per ogni combinazione; ogni domanda conta in ogni anno
           onere (2022-2026) in cui ha mesi di fruizione. Le domande senza
           mesi nel periodo compaiono con Anno onere vuoto e Importo 0, cosi'
           il numero di domande non si perde.
           Anno fine = anno della SCADENZA INDENNITA'.
  Info     per file e foglio: righe, totale ONERE, onere ripartito, controlli

Output su stdout (letto dalla macro VBA):
  OK|n_file|n_fogli|n_domande|righe_matrice|tot_onere|tot_ripartito_2022_2026|
    tot_altri_anni|domande_mesi_zero|date_non_valide|onere_non_numerico|secondi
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
    'categoria': 'categoria',
    'tipoattivitagravosa': 'gravosa',
    'tipologiawebdom': 'tipologia',
    'decorrenza': 'decorrenza',
    'scadenzaindennita': 'scadenza',
    'statodomanda': 'stato',
    'onere': 'onere',
}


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
            if RE_FOGLIO.match(n):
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


# ----------------------------------------------------------------------------
def elabora_file(path):
    nome_file = os.path.basename(path)
    fogli, leggi, lettore = leggi_fogli(path)
    record, info, intestazione = [], [], None
    for f in fogli:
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
            })
        info.append([nome_file, f, anno_grad, scrutinio, n_righe, tot_onere, lettore])
    if not info:
        raise ValueError('%s: nessun foglio "Graduatoria aaaa"' % nome_file)
    return record, info, intestazione


def scrivi_csv(path, record, intestazione):
    tmp = path + '.tmp'

    def num(x):
        return ('%.2f' % x).replace('.', ',')
    with open(tmp, 'w', newline='', encoding='utf-8-sig') as fh:
        w = csv.writer(fh, delimiter=';')
        w.writerow(['File', 'Foglio', 'Graduatoria', 'Scrutinio'] + intestazione +
                   ['Mesi fruizione', 'Onere mensile'] +
                   ['Mesi %d' % a for a in ANNI] + ['Onere %d' % a for a in ANNI] +
                   ['Mesi altri anni', 'Onere altri anni'])
        for x in record:
            w.writerow([x['file'], x['foglio'], x['graduatoria'], x['scrutinio']] + x['valori'] +
                       [x['mesi'], num(x['mensile'])] +
                       [x['per_anno'][a] for a in ANNI] +
                       [num(x['mensile'] * x['per_anno'][a]) for a in ANNI] +
                       [x['mesi_altri'], num(x['mensile'] * x['mesi_altri'])])
    os.replace(tmp, path)


def matrice(record):
    righe = []
    for x in record:
        base = {'Anno decorrenza': x['anno_dec'], 'Anno fine': x['anno_fine'],
                'Categoria': x['categoria'], 'Tipo attivita\' gravosa': x['gravosa'],
                'Tipologia': x['tipologia'],
                'Graduatoria': ('%d %s' % (x['graduatoria'], x['scrutinio'])).strip(),
                'Stato domanda': x['stato']}
        anni = [a for a in ANNI if x['per_anno'][a] > 0]
        if not anni:
            righe.append(dict(base, **{'Anno onere': None, 'Importo': 0.0, 'Numero': 1}))
        for a in anni:
            righe.append(dict(base, **{'Anno onere': a,
                                       'Importo': x['mensile'] * x['per_anno'][a],
                                       'Numero': 1}))
    df = pd.DataFrame(righe)
    dim = ['Anno decorrenza', 'Anno fine', 'Anno onere', 'Categoria',
           "Tipo attivita' gravosa", 'Tipologia', 'Graduatoria', 'Stato domanda']
    for c in ['Anno decorrenza', 'Anno fine', 'Anno onere']:
        df[c] = df[c].astype('Int64')
    m = (df.groupby(dim, dropna=False, sort=True)
         .agg(Importo=('Importo', 'sum'), Numero=('Numero', 'sum')).reset_index())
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
            if c == 'Importo':
                ws.write_number(i, j, float(v), f_imp)
            elif c == 'Numero':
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
    for f in files:
        r, i, h = elabora_file(f)
        if intest is None:
            intest = h
        elif h != intest:
            raise RuntimeError('%s: colonne diverse dal primo file letto' % os.path.basename(f))
        record += r
        info_fogli += i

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
            ['File', 'Foglio', 'Graduatoria', 'Scrutinio', 'Domande', 'Totale ONERE', 'Lettore']]
    info += info_fogli
    scrivi_xlsx(a.output_xlsx, m, info)

    print('OK|%d|%d|%d|%d|%.2f|%.2f|%.2f|%d|%d|%d|%.1f' % (
        len(files), len(info_fogli), len(record), len(m), tot, ripartito, altri,
        mesi_zero, date_ko, onere_ko, time.time() - t0))


if __name__ == '__main__':
    try:
        main()
    except Exception as e:  # noqa: BLE001
        print('ERRORE|%s' % e)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)
