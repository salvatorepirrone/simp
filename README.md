# SIMP Pensioni - Macro ImportaMensile

> Per chi deve gestire o sviluppare questi strumenti: vedi
> [docs/GUIDA_MANUTENZIONE.md](docs/GUIDA_MANUTENZIONE.md) (architettura,
> regole di calcolo, decisioni aperte, errori frequenti).

## Cosa e' cambiato (v13)

1. **Aggregazione a livello di Provincia.** `ImportaDatiMensili` non scrive
   piu' una riga per ogni singola Sede: aggrega i dati a livello di
   Descrizione Provincia (la stessa aggregazione gia' usata dalla macro
   `FiltraProvincia`). Questo riduce drasticamente il numero di righe
   scritte ogni mese nel foglio `Consolidato`, che era la causa principale
   del peso eccessivo del file.
2. **Percorsi SharePoint autorilevati.** `SCRIPT_DIR` e `BASE_DIR` non sono
   piu' costanti fisse con un percorso locale (`C:\INPS\...`): vengono
   risolte a runtime individuando la cartella locale di sincronizzazione
   OneDrive/SharePoint, cosi' sia gli script Python sia i file prodotti
   possono risiedere su una libreria SharePoint condivisa dal team.
3. **Nessun percorso con lo username in chiaro.** Anche `PYTHON_EXE` e la
   cartella temporanea non sono piu' percorsi fissi con lo username di chi
   ha scritto la macro (`C:\Users\spirrone01\...`): vengono risolti a
   runtime per l'utente che sta effettivamente eseguendo Excel, cosi' la
   macro funziona invariata sul PC di qualunque collega.

## File

- `vba/ImportaMensile.bas` - il modulo VBA da importare nel workbook Excel
  (VBA Editor -> click destro sul progetto -> Importa file).
- `python/filtra_consolidato_provincia.py` - **nuovo**, usato da
  `ImportaDatiMensili`: filtra + aggrega per Provincia.
- `python/filtra_consolidato.py` - il vecchio script (aggregazione per
  sede), non piu' richiamato da nessuna macro dopo questa modifica.
  Tenuto solo come riferimento/rollback.
- `python/filtra_dcpensioni.py` - usato da `Filtra` (invariato).

Nota: `filtra_dcpensioni_regione.py` e `filtra_dcpensioni_provincia.py`
(usati rispettivamente da `FiltraRegione` e `FiltraProvincia`) non sono
stati toccati e restano quelli gia' presenti nella cartella script del
team: non li ho ricreati perche' non facevano parte di questa richiesta e
non erano stati forniti.

## Setup richiesto prima del primo utilizzo

### 1. Configura l'aggancio alla libreria SharePoint

In cima a `ImportaMensile.bas` valorizza:

```vb
Private Const SHAREPOINT_SITE_MATCH As String = "sites/NOME-SITO"
Private Const SHAREPOINT_LIB_MATCH  As String = "Documenti condivisi"
```

con una porzione (case-insensitive, basta un frammento) dell'indirizzo
del sito e del nome della libreria SharePoint che ospita `Scripts\` e
`SIMP_Pensioni\`. La macro individua da sola il percorso locale
sincronizzato interrogando il registro di Windows dove OneDrive registra
ogni libreria SharePoint sincronizzata (indirizzo del sito + percorso
locale corrispondente): funziona su qualsiasi PC/utente senza modificare
il codice, a patto che OneDrive abbia quella libreria effettivamente
**sincronizzata** (non solo "disponibile online").

Se sul tuo PC l'autorilevamento non funzionasse (politiche aziendali
particolari, versione OneDrive diversa, ecc.), puoi sempre forzare il
percorso a mano:

```vb
Private Const SHAREPOINT_ROOT_OVERRIDE As String = "C:\Users\<utente>\<Azienda>\<Sito> - <Libreria>\"
```

Con `SHAREPOINT_ROOT_OVERRIDE` valorizzato, l'autorilevamento viene
saltato del tutto.

### 2. Copia gli script Python

Nella cartella `<radice SharePoint>\Scripts\` copia:
`filtra_consolidato_provincia.py`, `filtra_dcpensioni.py`,
`filtra_dcpensioni_regione.py`, `filtra_dcpensioni_provincia.py`.

### 3. Python

Non serve piu' configurare nulla in genere: la macro cerca da sola `py`
(il launcher ufficiale) o `python` nel PATH di sistema, per l'utente che
sta usando Excel in quel momento (funziona quindi automaticamente anche
per i colleghi, ognuno con il proprio Python installato). Se
sul tuo PC l'autorilevamento non trovasse nulla (Python non installato, o
installato senza l'opzione "Aggiungi al PATH"), valorizza
`PYTHON_EXE_OVERRIDE` in cima al modulo con il percorso completo del tuo
`python.exe`.

### 4. Migra lo storico (una tantum)

I mesi gia' presenti nel `Consolidato` sono a livello di Sede (vecchio
layout). Prima di importare il primo mese nuovo con il layout a Provincia,
**fai un backup del file**, poi lancia la macro `MigraStoricoProvincia`
(una sola volta): riaggrega tutte le righe storiche a livello di
Provincia, cosi' l'intero foglio torna ad avere granularita' uniforme.

Dopo la migrazione, verifica manualmente i campi delle eventuali tabelle
pivot: i riferimenti a "Codice Sede"/"Sede" non sono piu' validi e vanno
sostituiti con "Descrizione Provincia".

### 5. Uso ordinario

Da qui in poi, `ImportaDatiMensili` funziona come prima (stesso flusso:
selezione file, calcolo differenziale rispetto al mese precedente,
scrittura nel Consolidato), solo con una riga per Provincia invece che per
Sede, e con i percorsi risolti automaticamente sulla libreria SharePoint
configurata.

---

# Oneri Quota 100 - riepilogo cumulativo

Elabora insieme tutti i file `Pensioni_QuotaCento_Dettaglio_Oneri_*.xls`
(anche `.xlsx`/`.csv`, anche in sottocartelle) e produce un file Excel di
output. La stessa macro serve per piu' monitoraggi con file dello stesso
tracciato: chiede la cartella di input e poi, con "Salva con nome", **nome e
posizione del file di output** (propone l'ultima scelta fatta per quella
cartella). I file senza la colonna `Num Domanda` (es. output di altri
monitoraggi salvati nella stessa cartella) vengono ignorati e segnalati.

- `python/oneri_quota100.py` - lettura, deduplica, aggregazioni
- `vba/OneriQuota100.bas` - macro `ElaboraOneriQuota100` (scegli la
  cartella, attende Python, apre il riepilogo)

Dipendenze (una volta sola, o macro `InstallaDipendenzeOneri`):

```
py -m pip install pandas pyarrow python-calamine openpyxl
```

Uso da riga di comando:

```
py oneri_quota100.py "C:\...\cartella_file" "C:\...\Riepilogo.xlsx" [--escludi-eliminate] [--no-dedup] [--ricostruisci]
```

Fogli prodotti:

- `Matrice`: una riga per ogni combinazione presente nei dati di File di
  provenienza x Anno domanda x Mese domanda x Sesso x Settore
  (pubblica/privata) x Stato x Decorrenza (anno-mese di `Decorrenza Onere`);
  per ogni cella `N Domande`, `Onere Complessivo` e la somma degli oneri di
  ciascun anno 2019-2040. Duplicati esclusi.
- `Duplicati`: tutte le righe delle domande presenti in piu' file, con
  `Esito` = TENUTA (entra nella matrice) o SCARTATA.
- `Pivot`: tabella pivot su `Matrice`, creata dalla macro VBA (filtri File,
  Sesso, Settore, Stato, Decorrenza; righe Anno > Mese domanda; valori N
  Domande e oneri annui). Lanciando lo script da riga di comando questo
  foglio non c'e'.

Tempi: ogni file letto viene messo in cache (`_cache_oneri\`, formato
Parquet). Alle esecuzioni successive si rileggono solo i file nuovi o
modificati; i file nuovi vengono letti in parallelo. Test: 160.000 righe in
5 file -> 4,6 s la prima volta, 1,2 s con la cache.

File consolidato (`--consolidato`, attivo di default nella macro con
`CREA_CONSOLIDATO = True`): accanto all'output, in
`_consolidato_<nome>\<nome>_consolidato.csv` (dove `<nome>` e' il nome
scelto per l'output)
con tutte le righe e tutte le colonne, deduplicato, con la colonna `File`
di provenienza. Separatore `;` e decimali `,` (si apre con doppio clic in
Excel italiano o con Power Query). Accanto c'e' un `.parquet` molto piu'
compatto per Python/Power BI. Viene riscritto solo se i file sono cambiati.
Non e' in formato .xlsx: oltre 1.048.576 righe Excel non lo aprirebbe.

Duplicati: se la stessa `Num Domanda` compare in piu' file si tiene la riga
con `Data Ultima Var` piu' recente (disattivabile con `--no-dedup`).

---

# Abbinamento moredi / pop

- `python/abbina_moredi_pop.py` - filtro, decodifica, aggancio, output
- `vba/AbbinaMorediPop.bas` - macro `AbbinaMorediPop` (modulo `modAbbinaMorediPop`)

La macro chiede, nell'ordine:

1. **moredi**: un file consolidato creato da `OneriQuota100`
   (`<nome>_consolidato.csv` o `.parquet`) oppure un `.xlsx`/`.xls` con lo
   stesso tracciato (se si sceglie il `.csv` e accanto
   c'e' il `.parquet` si usa quest'ultimo, piu' veloce). Si tengono solo le
   righe con `Onere 2026 (€)` > 0 **oppure** `Onere 2027 (€)` > 0
   (costante `ANNI_FILTRO`).
2. **decodifica**: file con `idanonimo`, `codicefiscale`, `anno`. Le righe
   ripetute per anno vengono ridotte a una per ID; serve a tradurre
   `Id Univoco` di moredi in Codice fiscale. Se il file ha **piu' fogli**,
   l'ID viene cercato in tutti; i fogli senza le due colonne (es. note)
   vengono ignorati e un foglio senza riga di intestazione usa quella del
   foglio precedente. Il messaggio finale elenca i fogli usati.
3. **pop**: file da agganciare per Codice fiscale.
4. nome e posizione del file Excel di output.

Output, foglio `Abbinamento` (filtri attivi):
`Codice Fiscale | Presenza | pop.<campi di pop> | moredi.<campi di moredi>`

- `Data Requisito Vecchiaia` (terza colonna): data in cui si compie l'eta'
  per la pensione di vecchiaia ordinaria secondo la **Tabella A1.4** del
  Rapporto RGS n. 27 (luglio 2026, scenario Istat mediano base 2024; dal 2029
  requisiti stimati). Si prende il primo anno A in cui nascita + requisito(A)
  cade entro il 31/12/A. Data di nascita e sesso da moredi; se mancano (righe
  `Solo pop`) dal codice fiscale (omocodie comprese). Per le donne la colonna
  della tabella dipende da Settore/Gestione (differenze solo 2012-2018). Il
  requisito contributivo di 20 anni si assume posseduto.
- le righe con data requisito **anteriore al 01/01/2026** vanno nel foglio
  `Requisito prima del 2026` (stesse colonne)
- **duplicati** (stesso codice fiscale su piu' righe), sia in pop sia in
  moredi: per ogni codice fiscale si tiene la riga con la **fine del
  beneficio maggiore**:
  - pop: colonna di cessazione (riconosciuta dal nome: cessaz/fine/scadenz;
    altrimenti la colonna che finisce in G; si forza con `COL_FINE_POP`)
  - moredi (stessa persona con piu' domande o piu' ID): `Scadenza Onere`,
    a parita' `Data Ultima Var`
  - a parita' anche di queste, la prima riga nel file; date mancanti = le
    piu' vecchie
  - tutte le righe dei codici fiscali ripetuti vanno nei fogli
    `Duplicati pop` / `Duplicati moredi`, con `Esito` (TENUTA/SCARTATA) e
    `Uguale alla tenuta` (SI/NO); nei fogli principali ogni codice fiscale
    compare una sola volta
- le colonne di pop in formato `aaaa-mm` (anno, trattino, mese) diventano
  date al giorno 1 del mese (es. `2023-05` -> 01/05/2023)
- formule aggiunte dalla macro VBA sul foglio `Abbinamento` (poi il file
  viene salvato). Fine fruizione = la minore tra data requisito (col. C) e
  data di cessazione del beneficio (col. G); se cade il giorno 1 di un
  mese, quel mese non si conta; inizio sempre il 1/1 dell'anno.
  - fine del beneficio = la minore tra data requisito (C) e cessazione (G):
    la cessazione viene anticipata alla data requisito se precedente (solo
    nelle formule, G resta il dato originale). **Non** si applica alle righe
    "Solo moredi", i cui oneri sono presi da moredi (AF:AL) fino alla
    Scadenza Onere: vedi docs/GUIDA_MANUTENZIONE.md, sezione 7.2
  - `AW` mesi di fruizione 2026:
    `=MAX(0,MIN(12,(YEAR(fine)-2026)*12+MONTH(fine)-IF(DAY(fine)=1,1,0)))`
  - `AX` beneficio mensile = onere (col. H) / mesi 2026 (0 se i mesi sono 0)
  - `AY:BE` mesi di fruizione 2027 ... 2033 (stessa formula)
  - `BF:BL` onere 2026 ... 2032 = `AX` x mesi dell'anno (BF usa AW, BG usa AY, ...);
    per i soggetti **solo su moredi** (Presenza che inizia con "Solo moredi",
    compresi gli ID non decodificati) si riportano invece gli oneri di moredi:
    `BF`=`AF` ... `BL`=`AL` (moredi.Onere 2026 ... 2032). Il messaggio finale
    mostra le intestazioni di AF e AL e avvisa se non sembrano quegli oneri.
  - se la colonna AW e' gia' occupata le formule non vengono inserite e il
    messaggio finale lo segnala
- foglio `Riepilogo anni` (creato dalla macro, con formule collegate ad
  `Abbinamento`):
  - colonna di appoggio `BM` in `Abbinamento` = anno di inizio del beneficio:
    `ANNO(F)` per pop ed entrambi, `ANNO(U)` per i soli moredi (vuota se la
    data manca)
  - `A:B` anno di inizio | numero di soggetti (`CONTA.SE`), riga `(n.d.)` per
    le date mancanti e riga `Totale`
  - da `D`: anni di inizio in riga, anni dell'onere 2026-2032 in colonna,
    somma degli oneri calcolati `BF:BL` (`SOMMA.SE`), con colonna e riga `Totale`
- non riportati: da pop la colonna del codice fiscale (c'e' gia' la prima
  colonna) e `onere1`; da moredi `Id Univoco`, `Patronato`, `Ufficio`,
  `Regione`, `Provincia`, `Sede`, `Fonte`, `Descrizione Prodotto`
  (liste `ESCLUDI_POP` / `ESCLUDI_MOREDI` in cima allo script)
- date in formato `dd/mm/aaaa` (anche quelle di pop scritte come testo)
- campi il cui nome contiene "onere": separatore delle migliaia, senza
  decimali (solo formato: il valore nella cella resta esatto, al centesimo)
con `Presenza` = `Entrambi`, `Solo moredi`, `Solo pop` oppure
`Solo moredi - ID non decodificato` (ID assente nella decodifica). E' un
aggancio completo: se un codice fiscale compare piu' volte in pop o in
moredi, ogni combinazione e' una riga.

Le colonne vengono individuate da sole: il Codice fiscale dal contenuto
(16 caratteri, omocodie comprese; maiuscole/minuscole e spazi ignorati),
l'ID della decodifica dal nome della colonna (`idanonimo`, `ID`, ...). Se
sbaglia si forzano con le costanti `COL_ID_DECODIFICA`, `COL_CF_DECODIFICA`,
`COL_CF_POP`. Le colonne usate sono riportate nel messaggio finale.

Dipendenze: `py -m pip install pandas pyarrow python-calamine openpyxl xlsxwriter`
(macro `InstallaDipendenzeAbbina`). `xlsxwriter` e' facoltativo ma rende la
scrittura dell'Excel ~2,5 volte piu' veloce. Test: 160.000 righe moredi,
480.000 righe decodifica, 48.000 pop -> 93.000 righe di output in 15 s.

---

# Confronto tra due estrazioni moredi

- `python/confronta_moredi.py` - aggancio per `Num Domanda`, filtro, differenza
- `vba/ConfrontaMoredi.bas` - macro `ConfrontaMoredi` (modulo `modConfrontaMoredi`)

La macro chiede il **primo** file moredi (estrazione meno recente), il
**secondo** (piu' recente) e nome/posizione dell'output. I file moredi
possono essere consolidati `.csv`/`.parquet` creati da `OneriQuota100`
oppure `.xlsx`/`.xls` con lo stesso tracciato (anche su piu' fogli); i CSV
salvati da Excel (codifica Windows) vanno bene; i nomi delle colonne sono
riconosciuti anche se scritti diversamente (`ONERE 2026`, `Onere 2026 (€)`).

Output, foglio `Confronto`, una riga per `Num Domanda`, solo le domande con
`Onere 2026` > 0 in almeno uno dei due file:

`Num Domanda | Id Univoco | Settore | Fondo | Data Presentazione | Decorrenza Onere |
Scadenza Onere | Importo Mensile Pensione | Onere Complessivo |
Onere 2026 primo file | Onere 2026 secondo file |
Differenza (secondo - primo) | Presenza`

- i campi descrittivi sono presi dal secondo file (dal primo se la domanda
  c'e' solo li')
- domanda assente in un file: il suo onere vale 0 nella differenza
- `Presenza` = Entrambi / Solo primo file / Solo secondo file
- date `dd/mm/aaaa`, oneri senza decimali con separatore delle migliaia
- anno confrontabile cambiando la costante `ANNO` nella macro

Dipendenze: `py -m pip install pandas pyarrow python-calamine openpyxl xlsxwriter`
(macro `InstallaDipendenzeConfronto`). `xlsxwriter` e' facoltativo: senza,
l'Excel viene scritto con openpyxl, piu' lentamente ma con gli stessi formati.
Test: 160.000 contro 154.000 domande in ~4,5 s.

---

# Accodamento dei fogli table1_x

- `python/accoda_table1.py` - lettura (in parallelo), conversioni, matrice
- `vba/AccodaTable1.bas` - macro `AccodaTable1` (modulo `modAccodaTable1`)

La macro chiede i **file di origine** (selezione multipla) e nome/posizione
dell'output. Ogni file ha i fogli `table1_1` ... `table1_n` (colonne ANNO,
MESE, CODINDIVID, MATRICOLA, Q1, Q2, Q3, TC, TL, TD, DT_CESSZ,
IMP_LIQUIDATO, IMP_IMPOSTA) e un foglio `table2_1` uguale in tutti i file.

Output:

- `table1`: **matrice aggregata** `file_origine | anno | mese | imp_liquidato |
  imp_imposta | anno_cessz | n_record | beneficiari`, una riga per
  combinazione file / anno / mese / anno di cessazione, importi sommati;
  `n_record` = record dopo la depurazione dai duplicati, `beneficiari` =
  record con IMP_LIQUIDATO > 0.
- **duplicati**: stesso CODINDIVID nello stesso file (anche su fogli diversi);
  si tiene la prima riga (ordine dei fogli table1_1, table1_2, ... e delle
  righe). Tutte le righe dei codici ripetuti (Esito TENUTA/SCARTATA, Importi
  uguali alla tenuta SI/NO, foglio e riga) vanno **solo** nel CSV
  `<output>_duplicati.csv` (`;` e decimali `,`), non nel file Excel; il CSV
  viene scritto anche se vuoto. Le righe con CODINDIVID vuoto non si possono
  confrontare e restano tutte. L'accodamento di tutti i
  record (~2 milioni) non entra in un foglio Excel (max 1.048.576 righe):
  con `CREA_DETTAGLIO = True` i record vengono scritti anche in
  `<output>_dettaglio.csv` (`;` e decimali `,`) e `.parquet`.
- ANNO, IMP_LIQUIDATO, IMP_IMPOSTA convertiti in numero anche se salvati come
  testo (anche `1.234,56`); `anno_cessz` = primi 4 caratteri di DT_CESSZ
  (testo `aaaammgg`), vuoto se manca.
- se calamine rifiuta un file (es. `Parse float error: invalid float
  literal`, celle dichiarate numeriche con valori non validi, tipico delle
  versioni vecchie di python-calamine) il file viene riletto con un lettore
  di riserva che legge l'XML del file (circa 2,5 volte piu' lento); il
  foglio `Info` indica il lettore usato. Conviene comunque aggiornare:
  `py -m pip install -U python-calamine` (macro `InstallaDipendenzeAccoda`).
- `Pivot` (creato dalla macro VBA, primo foglio): tabella pivot su `table1`,
  filtri `file_origine` e `anno_cessz`, righe `anno` > `mese` (mesi compressi),
  valori somma di `imp_liquidato`, `imp_imposta`, `n_record`, `beneficiari`.
- `table2`: `table2_1` del primo file; si verifica che sia uguale in tutti i
  file (esito nel messaggio finale e nel foglio `Info`).
- `Info`: per ogni file fogli letti, record letti, duplicati scartati (e
  quanti con importi diversi dalla riga tenuta), record depurati,
  beneficiari, totali, confronto di `table2_1`, lettore usato.

Test: 4 file, 15 fogli, 2.000.000 record -> ~25-30 s.

---

# Verifica: estrazione dei record con IMP_LIQUIDATO > 0

- `python/estrai_liquidati.py` - indipendente da `accoda_table1.py`
- `vba/EstraiLiquidati.bas` - macro `EstraiLiquidati` (modulo `modEstraiLiquidati`)

Strumento di controllo per la matrice di `AccodaTable1`. La macro chiede i
file di origine (selezione multipla) e nome/posizione di un file Excel, in cui
riversa **tutti** i record dei fogli `table1_x` con `IMP_LIQUIDATO > 0`,
**senza depurazione dai duplicati** e senza aggregare.

- foglio `Dati`: `file_origine | foglio | riga | colonne di table1_x tranne
  IMP_IMPOSTA | IMP_LIQUIDATO | anno_cessz`; `riga` e' la riga Excel del
  record nel foglio di origine; ANNO, MESE, IMP_LIQUIDATO, anno_cessz sono
  numeri (anche se nel file sono testo), CODINDIVID, MATRICOLA, DT_CESSZ testo;
  `anno_cessz` = primi 4 caratteri di `DT_CESSZ`
- colonna `occorrenza`: 1, 2, 3, ... per le righe con lo stesso CODINDIVID,
  stesso file, stesso ANNO e MESE (ordine dei fogli e delle righe); vuota se
  CODINDIVID manca. Filtrando `occorrenza = 1` si escludono i duplicati
- foglio `Pivot` (creato dalla macro): filtri `file_origine`, `anno_cessz` e
  `occorrenza`,
  righe `ANNO` > `MESE`, valori somma di `IMP_LIQUIDATO` e numero di record
- foglio `Info`: per file record letti, estratti, totale, lettore usato
- oltre 1.048.575 record i dati vanno in `<output>.csv` (e niente pivot)

Confronto con la matrice: il numero di record e il totale di IMP_LIQUIDATO
coincidono con `beneficiari` e `imp_liquidato` della matrice solo se non ci
sono duplicati; altrimenti la differenza e' data dai record scartati (vedi
`<output>_duplicati.csv` di AccodaTable1). Se lo stesso CODINDIVID compare
in mesi diversi dello stesso file, la depurazione per CODINDIVID scarta
pagamenti legittimi: in quel caso il criterio dei duplicati va rivisto.

---

# Accodamento dei file con le rate

- `python/accoda_rate.py` - lettura, una riga per rata, conversioni
- `vba/AccodaRate.bas` - macro `AccodaRate` (modulo `modAccodaRate`)

File di origine (`.xlsx`/`.xls`/`.csv`): `Codice fiscale, Data decorrenza
pagamento, Lordo rata 1, Netto rata 1, Anno pagamento rata 1` e, in alcuni
file, le stesse colonne per le rate 2 e 3; oppure, con una sola rata,
`Codice fiscale, Data decorrenza pagamento, Importo lordo, Importo netto,
Anno pagamento` (trattate come rata 1). Si leggono tutti i fogli con
l'intestazione "Codice fiscale" (nomi delle colonne riconosciuti anche con
maiuscole/spazi diversi).

Output:

- `Dati`: `nome file | Codice fiscale | Data decorrenza pagamento | Lordo |
  Netto | Anno pagamento | rata`, una riga per rata. Le rate 2 e 3 diventano
  righe in piu' (Codice fiscale e Data decorrenza ripetuti, `rata` = 2 o 3).
  **Filtro: si tengono solo i record con Lordo > 0**; quelli con Lordo vuoto,
  zero o negativo vengono esclusi e contati (messaggio finale e foglio Info).
  **Anno pagamento anomalo (> 2032)**: per le rate 2 e 3 diventa l'anno della
  rata precedente + 1 (gia' corretto, se lo era; vale anche se la rata
  precedente e' esclusa dal filtro). Non si corregge la rata 1, ne' una rata
  la cui precedente non ha un anno valido: restano com'erano e sono contate
  (costante `ANNO_MAX` nello script). Importi e anno convertiti in numero (anche `1.234,56`), data
  di decorrenza in data (`gg/mm/aaaa`, data Excel, `aaaa-mm-gg`, `aaaammgg`,
  `aaaa-mm` = giorno 1).
- `Pivot` (creato dalla macro): filtro `nome file`, righe `Anno pagamento`,
  colonne `rata`, valori somma di Lordo e Netto e numero di record.
- `Info`: per file e foglio righe lette, record per rata, totali; valori non
  numerici e date non interpretabili (lasciati vuoti e contati).

Test: 250.000 righe (500.000 record) in ~20 s.

---

# Analisi delle domande di pensione moredi

- `python/analisi_domande.py` - matrice, selezione, aggancio, onere medio
- `vba/AnalisiDomande.bas` - macro `AnalisiDomande` (modulo `modAnalisiDomande`)

La macro chiede il **file delle domande** moredi (`.xlsx`/`.xls`/`.csv`, colonne
Num Domanda, Id Univoco, Sesso, Data Nascita, Data Presentazione, ..., Stato,
..., Settore, Gestione, Fondo, ...), il **file di abbinamento** pop/moredi
prodotto e salvato dalla macro `AbbinaMorediPop` e nome/posizione
dell'output.

Fogli dell'output:

- `Matrice`: `Sesso | Anno | Mese | Stato | Agganciata | Settore | Gestione |
  Fondo | N. domande | Onere 2026 ... Onere 2032`; Anno e Mese della Data
  Presentazione; stati riportati alla grafia standard (maiuscole/spazi diversi
  finiscono nella stessa riga). `Agganciata` = SI se il Num Domanda compare
  nel file di abbinamento. Gli oneri (= media dell'anno di presentazione x
  N. domande) sono calcolati **solo** nelle righe con gli stati sotto e
  Agganciata = NO (le agganciate hanno gia' il loro onere nell'abbinamento);
  i loro totali coincidono con quelli del foglio di dettaglio (lo script lo
  controlla).
- `Domande non agganciate`: domande con Stato `Accolta`, `Accolta senza
  emissione elaborati`, `Giacente`, `Richiesta evasa` il cui **Num Domanda non
  compare** nel file di abbinamento (in nessun foglio: Abbinamento, Requisito
  prima del 2026, Duplicati moredi); colonne `Num Domanda | Id Univoco | Sesso |
  Data Nascita | Data Presentazione | Stato | Settore | Gestione | Fondo |
  Onere 2026 ... Onere 2032`.
  `Onere AAAA` = media di `Onere AAAA calcolato` (colonne BF:BL) degli
  individui del foglio Abbinamento con `Anno inizio beneficio` (BM) uguale
  all'anno della Data Presentazione (zeri compresi; colonne lette per nome).
  Vuoto, e segnalato, se nessun individuo ha quell'anno di inizio.
- `Medie onere`: la tabella delle medie usate (anno di inizio, n. individui,
  media per anno).
- `Info`: conteggi, totali dell'onere stimato, numero di domande per stato.

Il file di abbinamento deve contenere i valori delle formule (lo salva la
macro AbbinaMorediPop); altrimenti lo script si ferma con un messaggio.

Tempi: il file domande e i fogli dell'abbinamento vengono letti **in
parallelo** (solo le colonne che servono) e ogni lettura viene salvata in una
**cache** (`%TEMP%\analisi_domande_cache`, file piu' vecchi di 30 giorni
cancellati da soli): se un file non e' cambiato (percorso, dimensione, data di
modifica) non viene riletto. Test con 500.000 domande e un abbinamento di
450.000 righe: ~29 s la prima volta, ~8 s le volte successive (prima di questa
ottimizzazione: 103 s). Il foglio `Info` dice cosa e' stato letto e cosa preso
dalla cache.

Memoria: la lettura veloce (calamine) carica in memoria l'intero foglio
(fino a ~1,7 GB per 500.000 domande con 36 colonne), quindi si leggono al
massimo 2 fogli insieme. Se un processo viene terminato per mancanza di
memoria, lo script rilegge da solo i fogli mancanti con un lettore **a basso
consumo** (scorre il file riga per riga e tiene solo le colonne utili: 3-6
volte meno memoria, ~2 volte piu' lento; risultati identici). Con la
costante VBA `LETTURA_BASSO_CONSUMO = True` si usa subito quel lettore. Il
foglio `Info` riporta il lettore usato e se Python e' a 32 bit (in quel caso
installare la versione a 64 bit).

---

# Accodamento delle graduatorie

- `python/accoda_graduatorie.py` - accodamento, mesi e oneri per anno, matrice
- `vba/AccodaGraduatorie.bas` - macro `AccodaGraduatorie` (modulo `modAccodaGraduatorie`)

La macro chiede i **file di origine** (selezione multipla), **dove salvare il
CSV** e **dove salvare l'Excel**. Di ogni file si leggono solo i fogli
`Graduatoria aaaa` (2022 ... 2026; per il 2026 anche con lo scrutinio, es.
`Graduatoria 2026 1°`), con le colonne CODICE SEDE ... DECORRENZA, SCADENZA
INDENNITA', STATO DOMANDA, ONERE (date `aaaammgg`). I codici restano testo
(zeri iniziali conservati).

- **CSV** (`;`, decimali `,`): file, foglio, graduatoria, scrutinio, tutte le
  colonne e, a seguire:
  - `Mesi fruizione`: dal mese di DECORRENZA (compreso) al mese di SCADENZA
    INDENNITA' (escluso); 0 se la scadenza non e' successiva alla decorrenza
  - `Onere mensile` = ONERE / Mesi fruizione
  - `Mesi 2022 ... 2026`, `Onere 2022 ... 2026` (= onere mensile x mesi
    dell'anno)
  - `Mesi altri anni`, `Onere altri anni`: la parte fuori dal 2022-2026, cosi'
    per ogni domanda la somma degli oneri annui + altri anni = ONERE
- **Decorrenza corretta** (in fondo al CSV): dai fogli `Domande di prestazione`
  e `decodifica precoci` (letti da tutti i file): codice fiscale della
  graduatoria -> decodifica -> Id Univoco -> domanda. Si usano solo le domande
  **accolte** (anche "Accolta senza emissione elaborati") o **giacenti**: la
  prima accolta per data, in assenza la prima giacente. Se c'e', la decorrenza
  corretta e' la maggiore tra DECORRENZA e il primo giorno del mese successivo
  alla sua Data Presentazione; se non c'e', 01/01/2027. I mesi corretti vanno
  dalla decorrenza corretta alla SCADENZA INDENNITA' (invariata), quindi gli
  oneri corretti (= onere mensile originale x mesi corretti) non superano mai
  quelli originali. Colonne: Id Univoco, Esito aggancio, N. domande, N. domande
  accolte o giacenti, Num Domanda, Stato domanda, Data domanda, Decorrenza
  corretta, Mesi corretti, Mesi/Onere corretto 2022-2026 e altri anni.
- **Excel**, foglio `Matrice`: `Anno decorrenza | Anno fine | Anno onere |
  Categoria | Tipo attivita' gravosa | Tipologia | Graduatoria | Stato domanda
  | Importo | Importo corretto | Numero | Numero corretto`.
- **Pivot** (creato dalla macro, primo foglio): filtri Graduatoria, Categoria,
  Tipo attivita' gravosa, Tipologia, Stato domanda, Anno decorrenza; righe
  Anno onere; valori somma di Importo, Importo corretto, Numero, Numero
  corretto. Ogni domanda conta in ogni anno onere
  in cui ha mesi di fruizione; le domande senza mesi nel periodo compaiono
  con Anno onere vuoto e Importo 0. Foglio `Info`: totali e controlli.

Anni del periodo: costante `ANNI` nello script.
