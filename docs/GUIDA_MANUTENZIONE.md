# SIMP Pensioni - Guida per chi gestisce e sviluppa le macro

Questa guida serve a chi deve **usare, correggere o estendere** gli strumenti
di questo repository senza aver seguito il lavoro fin qui. Il `README.md`
descrive ogni strumento dal punto di vista dell'utente; qui si spiega come
sono fatti, perche' sono fatti cosi' e dove mettere le mani.

Indice

1. [Panoramica](#1-panoramica)
2. [Installazione su un PC nuovo](#2-installazione-su-un-pc-nuovo)
3. [Architettura comune (vale per tutti gli strumenti)](#3-architettura-comune)
4. [Gli strumenti uno per uno](#4-gli-strumenti-uno-per-uno)
5. [Come si collegano tra loro](#5-come-si-collegano-tra-loro)
6. [Come fare una modifica senza rompere niente](#6-come-fare-una-modifica)
7. [Decisioni aperte e limiti noti](#7-decisioni-aperte-e-limiti-noti)
8. [Errori frequenti e soluzioni](#8-errori-frequenti-e-soluzioni)

---

## 1. Panoramica

Tutti gli strumenti hanno la stessa forma: **una macro VBA** (file `.bas` in
`vba/`) che fa da interfaccia in Excel (sceglie i file, mostra i risultati,
crea pivot e formule) e **uno script Python** (in `python/`) che fa il lavoro
pesante (lettura di file grandi, controlli, aggregazioni, scrittura
dell'Excel di output). Excel non apre mai i file di origine: e' questo che
tiene bassi i tempi anche con milioni di righe.

| Macro (modulo VBA) | Script Python | A cosa serve |
|---|---|---|
| `ElaboraOneriQuota100` (`OneriQuota100`) | `oneri_quota100.py` | Accoda i file *Dettaglio Oneri* Quota 100, matrice degli oneri, file consolidato |
| `AbbinaMorediPop` (`modAbbinaMorediPop`) | `abbina_moredi_pop.py` | Aggancia il consolidato ("moredi") al file "pop" tramite codice fiscale; requisito di vecchiaia; formule di beneficio/oneri; riepilogo per anno |
| `ConfrontaMoredi` (`modConfrontaMoredi`) | `confronta_moredi.py` | Confronta due estrazioni moredi per Num Domanda (onere 2026) |
| `AccodaTable1` (`modAccodaTable1`) | `accoda_table1.py` | Accoda i fogli `table1_x` (TFR, ~2 milioni di record), depura i duplicati, matrice + pivot |
| `EstraiLiquidati` (`modEstraiLiquidati`) | `estrai_liquidati.py` | **Verifica** di AccodaTable1: tutti i record con IMP_LIQUIDATO > 0, senza depurazione, con numerazione delle occorrenze + pivot |
| `AccodaRate` (`modAccodaRate`) | `accoda_rate.py` | Accoda i file con le rate (lordo/netto/anno rata 1..3), una riga per rata + pivot |
| `AnalisiDomande` (`modAnalisiDomande`) | `analisi_domande.py` | Domande di pensione moredi: matrice per stato e onere stimato delle domande non agganciate |
| `AccodaGraduatorie` (`modAccodaGraduatorie`) | `accoda_graduatorie.py` | Fogli "Graduatoria aaaa": accodamento in CSV con mesi di fruizione e oneri 2022-2026, matrice aggregata |
| `ImportaDatiMensili`, `Filtra`, ... (`ImportaMensile`) | `filtra_*.py` | Strumento preesistente (consolidato mensile DC Pensioni): vedi la prima parte del `README.md` |

---

## 2. Installazione su un PC nuovo

1. **Python** (python.org o Microsoft Store), con l'opzione *Aggiungi al PATH*.
   La macro cerca `py` o `python` nel PATH; se non lo trova si valorizza la
   costante `PYTHON_EXE_OVERRIDE` in cima al modulo.
2. **Pacchetti**:
   ```
   py -m pip install -U pandas pyarrow python-calamine openpyxl xlsxwriter
   ```
   (oppure le macro `InstallaDipendenze...` presenti in quasi tutti i moduli).
   `-U` e' importante: versioni vecchie di `python-calamine` rifiutano alcuni
   file (vedi errori frequenti).
3. **Script**: copiare i file di `python/` in una cartella locale o in una
   cartella SharePoint **sincronizzata** con OneDrive (es. `C:\INPS\Scripts\`).
   Python non puo' eseguire uno script da un indirizzo `https://`.
4. **Macro**: nel VBA Editor del workbook (Alt+F11) -> clic destro sul
   progetto -> *Importa file* -> i `.bas` che servono. Per aggiornare un
   modulo: *Rimuovi* il vecchio modulo e reimporta.
5. **Primo avvio**: se lo script non e' accanto al workbook, la macro chiede
   di selezionarlo e **ricorda** il percorso (vedi 3.4). In alternativa si
   valorizza `SCRIPT_DIR_OVERRIDE`.

---

## 3. Architettura comune

### 3.1 Il ciclo VBA -> Python -> VBA

Ogni macro esegue gli stessi passi:

1. sceglie i file di input (`FileDialog`) e l'output (`GetSaveAsFilename`);
2. trova Python (`TrovaPython`: `where py || where python`) e lo script
   (`TrovaScript`);
3. scrive in `%TEMP%` un file `.bat` che lancia
   `python script.py <argomenti> 1> log 2> err`;
   quando i file di input sono molti, il loro elenco va in un file di testo
   (`..._elenco.txt`) per non superare il limite di lunghezza della riga di
   comando di Windows;
4. lancia il `.bat` nascosto (`Shell ... vbHide`) e controlla il file di log
   ogni secondo finche' non inizia con `OK` o `ERRORE` (oppure scade
   `TIMEOUT_SEC`);
5. legge la risposta, apre l'output, aggiunge pivot/formule se previste,
   salva e mostra il messaggio finale.

### 3.2 Il protocollo di risposta (IMPORTANTE)

Lo script scrive su stdout **una riga** del tipo:

```
OK|valore1|valore2|...|valoreN
```

oppure `ERRORE|messaggio` (seguito dal traceback, che la macro mostra).
La macro fa `Split(..., "|")` e legge i valori **per posizione** con la
funzione `Campo(p, i)` (che restituisce "" se l'indice non esiste, invece di
andare in errore 9).

L'elenco dei campi e' documentato **in due punti**, che vanno tenuti allineati:

- nella docstring in cima allo script Python (sezione *Output su stdout*);
- nel commento `' Risposta di Python (indici dell'array p dopo lo Split)`
  nella macro.

Quando si aggiunge un valore, **aggiungerlo in fondo** alla riga (mai in
mezzo), cosi' gli indici esistenti non cambiano. Un disallineamento di indici
ha gia' causato un errore 9 e messaggi con le etichette sbagliate.

### 3.3 Lettura dei file Excel

- Lettore principale: **python-calamine** (veloce, legge `.xlsx/.xls/.xlsb`).
- **Lettore di riserva** `apri_xlsx_grezzo` (in `accoda_table1.py`,
  copiato in `estrai_liquidati.py`, `accoda_rate.py`, `analisi_domande.py`):
  legge direttamente l'XML dell'`.xlsx` e prende i valori come testo. Entra in
  gioco da solo se calamine rifiuta un file (es. *Parse float error: invalid
  float literal*, celle dichiarate numeriche ma con `1234,56`). Il foglio
  *Info* degli output indica quale lettore e' stato usato.
- **Conversioni tolleranti**: numeri anche da testo italiano (`1.234,56`),
  date da data Excel, numero seriale, `gg/mm/aaaa`, `aaaa-mm-gg`, `aaaammgg`,
  `aaaa-mm` (giorno 1). Nomi di colonna riconosciuti ignorando maiuscole,
  spazi, trattini, `(€)` (funzione `_chiave`).
- La lettura dei file **moredi** (`leggi_moredi`) e' un blocco di codice
  **copiato identico** in `confronta_moredi.py`, `abbina_moredi_pop.py` e
  `analisi_domande.py`: se si corregge in uno, correggerlo negli altri.
  (Scelta deliberata: ogni script e' autonomo e si copia da solo nella
  cartella Scripts. Se si preferisce, si puo' estrarre in un modulo comune
  `comune.py`, ricordando di distribuirlo insieme agli script.)

### 3.4 Scrittura dell'output

- **xlsxwriter** in modalita' `constant_memory` (scrive cella per cella, con
  i formati: date `dd/mm/yyyy`, oneri `#,##0`, importi `#,##0.00`); se non e'
  installato si ripiega su **openpyxl** (piu' lento, stessi formati).
- Il file viene scritto in `<nome>.tmp.xlsx` e poi rinominato: Excel non legge
  mai un file a meta'.
- **Limite di Excel**: 1.048.576 righe per foglio. Oltre, gli strumenti
  scrivono un CSV accanto all'output (`;` e decimali `,`) e lo segnalano.
- **Tabelle pivot e formule** non le crea Python (le librerie non sanno
  generare pivot vere): le crea la macro dopo aver aperto il file, poi salva.

### 3.5 Impostazioni ricordate

Le macro ricordano l'ultima cartella/file scelti e il percorso dello script con
`SaveSetting` / `GetSetting`, cioe' nel registro di Windows dell'utente:
`HKEY_CURRENT_USER\Software\VB and VBA Program Settings\SIMP_Pensioni\<macro>`.
Ogni modulo ha la sua sezione (`REG_SEZ`). Le macro `ReimpostaPercorsoScript...`
cancellano il percorso dello script ricordato.

### 3.6 Convenzioni sui nomi dei moduli

I moduli si chiamano `mod<Nome>` mentre la macro pubblica si chiama `<Nome>`:
una Sub con lo stesso nome del suo modulo da' l'errore "nome ambiguo" (per
esempio quando si assegna la macro a un pulsante). I due moduli storici
(`OneriQuota100`, `ImportaMensile`) non seguono la regola ma le loro macro
hanno nomi diversi dal modulo.

---

## 4. Gli strumenti uno per uno

Per ciascuno: input, output, regole di calcolo, costanti modificabili.
Dettagli d'uso nel `README.md`.

### 4.1 OneriQuota100 - `oneri_quota100.py`

- **Input**: una cartella con i file `Pensioni_QuotaCento_Dettaglio_Oneri_*`
  (`.xls/.xlsx/.csv`, anche in sottocartelle).
- **Cache**: ogni file letto e' salvato in `<cartella>\_cache_oneri\`
  (Parquet). Alle esecuzioni successive si rileggono solo i file nuovi o
  modificati (dimensione + data di modifica). `ElaboraOneriQuota100_Ricostruisci`
  ignora la cache. Le cartelle che iniziano con `_` non vengono mai lette come
  input.
- **Duplicati tra file**: stessa Num Domanda -> si tiene quella con
  `Data Ultima Var` piu' recente.
- **Output** (nome e posizione scelti dall'utente): `Matrice` (File x anno/mese
  domanda x Sesso x Settore x Stato x Decorrenza, con oneri annui sommati),
  `Duplicati`, `Pivot` (creata da VBA). Con `CREA_CONSOLIDATO = True` scrive
  anche `_consolidato_<nome>\<nome>_consolidato.csv/.parquet`: e' il file
  **"moredi"** usato da quasi tutti gli altri strumenti.
- I file che non hanno la colonna *Num Domanda* (es. output di altri
  monitoraggi nella stessa cartella) vengono ignorati e segnalati.

### 4.2 AbbinaMorediPop - `abbina_moredi_pop.py` (lo strumento piu' complesso)

**Input**: moredi (consolidato o `.xlsx` con lo stesso tracciato), file di
**decodifica** (`idanonimo`, `codicefiscale`, `anno`; anche su piu' fogli),
file **pop**.

**Passi dello script**:

1. moredi: solo righe con `Onere 2026 > 0` **oppure** `Onere 2027 > 0`
   (costante VBA `ANNI_FILTRO`);
2. `Id Univoco` -> codice fiscale con la decodifica (ID confrontati come testo,
   senza zeri iniziali; se un ID ha piu' CF si tiene il primo e si segnala);
3. **duplicati** (stesso codice fiscale): in pop e in moredi si tiene la riga
   con la **fine del beneficio maggiore** (pop: colonna di cessazione, per nome
   `cessaz/fine/scadenz` o forzata con `COL_FINE_POP`; moredi: `Scadenza
   Onere`, a parita' `Data Ultima Var`). Le righe dei CF ripetuti vanno nei
   fogli `Duplicati pop` / `Duplicati moredi`;
4. aggancio per codice fiscale (outer join) -> `Presenza` = Entrambi / Solo
   moredi / Solo pop / Solo moredi - ID non decodificato;
5. **Data Requisito Vecchiaia** (colonna C): compimento dell'eta' per la
   pensione di vecchiaia secondo la **Tabella A1.4 del Rapporto RGS n. 27
   (luglio 2026)**, scenario Istat mediano base 2024 (costante `TAB_A14`, eta'
   in mesi per anno 2012-2084 e per 4 categorie). Nascita e sesso da moredi o,
   se mancano, dal codice fiscale (omocodie comprese). Si prende il primo anno
   A in cui nascita + requisito(A) cade entro il 31/12/A. Il requisito
   contributivo (20 anni) si assume posseduto;
6. righe con data requisito < 01/01/2026 -> foglio `Requisito prima del 2026`.

Campi esclusi (liste in cima allo script): da pop `ESCLUDI_POP` (+ la colonna
del CF), da moredi `ESCLUDI_MOREDI`. Colonne pop in formato `aaaa-mm`
diventano date al giorno 1.

**Formule aggiunte dalla macro** (`AggiungiFormuleBeneficio`) sul foglio
`Abbinamento`, dalla riga 2 all'ultima (trovata sulle colonne A **e** B:
le righe "ID non decodificato" hanno A vuota):

| Colonne | Contenuto |
|---|---|
| AW | mesi di fruizione 2026: `MAX(0,MIN(12,(ANNO(fine)-2026)*12+MESE(fine)-SE(GIORNO(fine)=1;1;0)))`, fine = `MIN(C;G)`: la cessazione (G) e' anticipata alla data requisito (C) se precedente (correzione solo nelle formule; **non** per i soli moredi, vedi 7.2) |
| AX | beneficio mensile = H / AW |
| AY:BE | mesi 2027 ... 2033 (stessa formula) |
| BF:BL | onere 2026 ... 2032 = AX x mesi; **per i soli moredi** (B inizia con "Solo moredi") = AF:AL (onere di moredi) |
| BM | anno di inizio del beneficio: ANNO(F) per pop/entrambi, ANNO(U) per i soli moredi |

Poi crea il foglio `Riepilogo anni` (CONTA.SE / SOMMA.SE su BM e BF:BL) e il
foglio `Info elaborazione`, e salva.

> **Attenzione**: le lettere C, G, H, F, U, AF:AL dipendono dal tracciato del
> file pop (numero e ordine delle colonne dopo le esclusioni). Se pop cambia,
> le lettere si spostano. La macro controlla AW libera e mostra nel messaggio
> finale le intestazioni delle colonne usate: **controllarle sempre**.
> Le costanti sono all'inizio di `AggiungiFormuleBeneficio` e di
> `CreaRiepilogoAnni`.

### 4.3 ConfrontaMoredi - `confronta_moredi.py`

Due file moredi (estrazioni in date diverse), aggancio per Num Domanda, solo
domande con `Onere 2026 > 0` in almeno un file. Campi descrittivi dal secondo
file (dal primo se la domanda c'e' solo li'); onere 2026 dei due file,
differenza (secondo - primo), Presenza. Anno modificabile con la costante
`ANNO`. Campi facoltativi (`Settore`, `Fondo`): se mancano restano vuoti.

### 4.4 AccodaTable1 - `accoda_table1.py`

- **Input**: piu' file con fogli `table1_1 ... table1_n` (ANNO, MESE,
  CODINDIVID, MATRICOLA, Q1-Q3, TC, TL, TD, DT_CESSZ, IMP_LIQUIDATO,
  IMP_IMPOSTA) e `table2_1` (uguale in tutti i file). Letti in parallelo.
- **anno_cessz** = primi 4 caratteri di DT_CESSZ (testo `aaaammgg`).
- **Duplicati**: stesso CODINDIVID nello **stesso file**; si tiene la prima
  riga. Tutte le righe dei codici ripetuti vanno in `<output>_duplicati.csv`.
  **Vedi la decisione aperta in 7.1.**
- **Output**: `table1` = matrice aggregata (file x anno x mese x anno_cessz:
  imp_liquidato, imp_imposta, n_record, beneficiari = record con
  IMP_LIQUIDATO > 0), `table2` (copiata dal primo file, verificata sugli
  altri), `Info`, `Pivot` (VBA). Con `CREA_DETTAGLIO = True` anche tutti i
  record in CSV/Parquet.

### 4.5 EstraiLiquidati - `estrai_liquidati.py` (strumento di verifica)

Scritto **indipendente** da `accoda_table1.py` (riusa solo il lettore di
riserva) per controllarne i risultati. Riversa nel foglio `Dati` tutti i
record con IMP_LIQUIDATO > 0, **senza depurazione**, con file/foglio/riga di
origine e la colonna **occorrenza** (1, 2, 3... per stesso CODINDIVID + file +
ANNO + MESE). Pivot con filtro su occorrenza: `occorrenza = 1` = totali senza
duplicati.

### 4.6 AccodaRate - `accoda_rate.py`

- **Input**: file con `Codice fiscale, Data decorrenza pagamento, Lordo rata 1,
  Netto rata 1, Anno pagamento rata 1` (+ rate 2 e 3), oppure `Importo lordo,
  Importo netto, Anno pagamento` (= rata 1). Si leggono tutti i fogli con
  l'intestazione "Codice fiscale"; riconoscimento colonne in `_ruolo`.
- **Una riga per rata** (rate 2 e 3 = righe in piu' con CF e decorrenza
  ripetuti); **solo record con Lordo > 0**.
- **Anno di pagamento > 2032** (costante `ANNO_MAX`): per le rate 2 e 3 =
  anno della rata precedente + 1 (solo se quello e' valido); la rata 1 non si
  corregge. Correzioni contate in `Info`.
- **Output**: `Dati`, `Info`, `Pivot` (VBA: anno in riga, rata in colonna).

### 4.7 AnalisiDomande - `analisi_domande.py`

- **Input**: file delle domande moredi (tracciato completo, con `Stato`) e il
  file di **abbinamento salvato** da AbbinaMorediPop (servono i *valori* delle
  formule BF:BL e BM).
- `Matrice`: Sesso x Anno x Mese (della Data Presentazione) x Stato x
  Agganciata x Settore x Gestione x Fondo -> N. domande e Onere 2026-2032.
  Stati riportati alla grafia standard (lista `STATI`). Gli oneri (media x
  N. domande) solo per stati `STATI_SCELTI` e Agganciata = NO; lo script
  verifica che i totali coincidano con quelli del foglio di dettaglio.
- `Domande non agganciate`: stati `STATI_SCELTI` (Accolta, Accolta senza
  emissione elaborati, Giacente, Richiesta evasa) il cui Num Domanda non
  compare in **nessun foglio** del file di abbinamento. Onere 2026-2032 =
  **media** di "Onere AAAA calcolato" degli individui del foglio Abbinamento
  con *Anno inizio beneficio* = anno della Data Presentazione (zeri compresi;
  colonne lette per nome).
- `Medie onere` (la tabella usata), `Info`.
- **Prestazioni**: il tempo di lettura e' quasi tutto nel parsing del foglio
  Excel, che calamine fa per intero anche se serve una colonna. Per questo lo
  script legge file domande e fogli dell'abbinamento **in processi paralleli**
  (`leggi_tutto`), converte solo le colonne `CAMPI_DOMANDE` e salva ogni
  lettura in una **cache** (`%TEMP%\analisi_domande_cache`, chiave =
  percorso + dimensione + data di modifica + `SCHEMA_CACHE`). Se si cambia il
  modo di leggere o convertire i dati, **incrementare `SCHEMA_CACHE`** per
  invalidare le letture gia' salvate. Per svuotarla basta cancellare la
  cartella.
- **Memoria**: calamine tiene in memoria il foglio intero (1,5-1,8 GB per i
  fogli piu' grandi): per questo `MAX_PROCESSI = 2`. Se un processo muore
  (`BrokenProcessPool`, tipicamente "memory allocation ... failed"), i fogli
  mancanti vengono riletti con `leggi_colonne_xlsx` (streaming XML, solo le
  colonne in `CAMPI_DOMANDE` / `CHIAVI_ABB`), prima 2 alla volta, poi uno alla
  volta. Opzione `--basso-consumo` (costante VBA `LETTURA_BASSO_CONSUMO`) per
  usarlo subito. Lo stesso schema si puo' applicare agli altri script se
  danno errori di memoria.

### 4.8 AccodaGraduatorie - `accoda_graduatorie.py`

- **Input**: piu' file; si leggono solo i fogli il cui nome corrisponde a
  `RE_FOGLIO` ("Graduatoria" + anno + eventuale scrutinio). Colonne usate nei
  calcoli: `CHIAVI` (categoria, tipo attivita' gravosa, tipologia webdom,
  decorrenza, scadenza indennita', stato domanda, onere); nomi riconosciuti
  ignorando maiuscole, spazi, apostrofi e accenti (`_chiave` con
  normalizzazione Unicode).
- **Mesi** (`mesi_per_anno`): indice mese = anno x 12 + mese; fruizione =
  [mese decorrenza, mese scadenza), cioe' il mese di scadenza escluso; mesi
  dell'anno A = intersezione con [gennaio A, gennaio A+1). Periodo: `ANNI`.
- **Output**: CSV con tutti i record (nessun limite di righe) ed Excel con la
  matrice (una riga per combinazione, ogni domanda ripetuta per ogni anno
  onere con mesi > 0) e il foglio Info con la quadratura.
- **Decorrenza corretta** (`correggi_decorrenze`): fogli `Domande di
  prestazione` (`leggi_domande_prestazione`) e `decodifica precoci`
  (`leggi_decodifica`, colonna CF trovata per nome o per contenuto) raccolti da
  tutti i file. Si usano solo domande accolte (stato che inizia con "Accolta")
  o giacenti (`_stato`): la prima accolta per data, in assenza la prima
  giacente. Domanda trovata -> decorrenza corretta = max(DECORRENZA, primo
  giorno del mese dopo la Data Presentazione); non trovata ->
  `DECORRENZA_SE_NON_TROVATA` (1/1/2027). Mesi corretti = dalla decorrenza
  corretta alla scadenza originale; oneri corretti = onere mensile originale x
  mesi corretti, quindi sempre <= oneri originali. Se i mesi originali sono 0
  l'onere mensile non e' calcolabile e l'onere corretto resta 0 (contato in
  Info). Pivot creata dalla macro (`CreaPivotMatrice`).

---

## 5. Come si collegano tra loro

```
 file Dettaglio Oneri (.xls) ──► OneriQuota100 ──► consolidato "moredi" (.csv/.parquet)
                                                       │
                     ┌─────────────────────────────────┼───────────────────────┐
                     ▼                                 ▼                       ▼
               ConfrontaMoredi                  AbbinaMorediPop          (altri usi)
            (due estrazioni)               + decodifica + pop
                                                       │  file di abbinamento salvato
                                                       ▼  (formule BF:BL, BM)
                         file domande moredi ──► AnalisiDomande

 file TFR con table1_x ──► AccodaTable1  ◄─ verifica ─  EstraiLiquidati
 file con le rate       ──► AccodaRate
```

---

## 6. Come fare una modifica

### 6.1 Dove si cambia cosa

| Voglio cambiare... | Dove |
|---|---|
| un anno, una soglia, un elenco di stati/campi | costanti in cima allo script (`ANNI`, `ANNO_MAX`, `STATI_SCELTI`, `ESCLUDI_*`, `TAB_A14`...) o al modulo VBA (`ANNI_FILTRO`, `ANNO`, `CREA_*`) |
| come si legge una colonna | `_chiave`, `_ruolo`, `trova_col_*`, `COLONNE_MOREDI` |
| una regola di calcolo | funzione dedicata nello script (es. `depura`, `data_requisito`, `numera_occorrenze`) |
| formule Excel o pivot | modulo VBA (`AggiungiFormuleBeneficio`, `CreaRiepilogoAnni`, `CreaPivot...`) |
| il messaggio finale | modulo VBA, dopo `p = Split(...)`; se serve un dato nuovo aggiungerlo **in fondo** alla riga `OK|...` dello script (vedi 3.2) |

### 6.2 Aggiornamenti periodici da ricordare

- **Tabella A1.4 (requisiti di vecchiaia)**: aggiornarla quando esce un nuovo
  Rapporto RGS (`TAB_A14` in `abbina_moredi_pop.py`: per ogni anno, l'eta' in
  **mesi** per uomini, lavoratrici pubbliche, private dipendenti, private
  autonome; es. 67 anni e 1 mese = 805). Procedura usata per estrarla senza
  ricopiarla a mano: `pdftotext -layout Appendice.pdf testo.txt`, poi
  cercare "Tabella A1.4" e convertire ogni riga "AAAA  67 e 1 mese ..." in
  mesi; controllare che i valori non diminuiscano mai negli anni. Attenzione:
  i caratteri di cambio pagina del PDF spostano la numerazione delle righe se
  si divide il testo con `splitlines()`; dividerlo solo su `\n`.
- **Anni di analisi** (2026-2032/2033) in AbbinaMorediPop e AnalisiDomande:
  le colonne AW:BM sono costruite su questi anni.

### 6.3 Come provare una modifica

Non c'e' una suite di test automatici: ogni modifica e' stata provata con
**dati sintetici costruiti apposta** di cui si conosce il risultato. Prima di
distribuire una modifica, provare almeno:

- un file piccolo costruito a mano con i casi limite (valori zero, negativi,
  vuoti, testo all'italiana `1.234,56`, date in formati diversi);
- un file **senza duplicati** e uno **con una sola riga** (entrambi hanno gia'
  causato errori: tabelle vuote in pandas, `Range.Value` di una sola cella in
  VBA che restituisce un valore e non una matrice);
- un file grande (centinaia di migliaia di righe) per i tempi;
- lo script **senza xlsxwriter** (ripiego openpyxl);
- con **pandas 2 e pandas 3** se possibile: pandas 3 memorizza il testo come
  `StringDtype` (non `object`) e i valori mancanti restano `NaN` anche dopo
  `astype(str)` -> usare `fillna('')` prima di `astype(str)` e
  `is_string_dtype or is_object_dtype` nei controlli.

Le formule Excel si possono verificare anche senza Excel ricalcolando un file
di prova con LibreOffice (`soffice --headless --convert-to xlsx`).

### 6.4 Trappole di VBA gia' incontrate

- `Left(testo, n)` con `n` negativo -> errore 5: calcolare sempre lunghezze
  con un minimo di 0.
- `If A And B` valuta **sempre** entrambe le condizioni: un confronto tra un
  numero (o un valore di errore) e `""` da' *Tipo non corrispondente*.
- `MsgBox` mostra circa 1.000 caratteri: i riepiloghi lunghi vanno in un
  foglio (es. `Info elaborazione`).
- `Dir()` su un percorso `https://` (workbook aperto da SharePoint) va in
  errore: usare `FileSystemObject.FileExists`.
- `FileDialog.InitialFileName` con un nome di file puo' filtrare la finestra
  su quel tipo: proporre la cartella, non il file.
- Il `.bat` e' scritto da VBA con la codifica di Windows: non usare
  `chcp 65001`, e negli script leggere gli elenchi di file sia in UTF-8 sia in
  cp1252.

---

## 7. Decisioni aperte e limiti noti

### 7.1 Criterio dei duplicati in AccodaTable1 (DA DECIDERE)

Oggi un duplicato e' "stesso CODINDIVID nello stesso file". La verifica con
EstraiLiquidati ha dato totali diversi dalla matrice: se i fogli contengono
pagamenti **mensili**, lo stesso CODINDIVID in mesi diversi e' un pagamento
legittimo e non va scartato. Il criterio corretto e' probabilmente **stesso
CODINDIVID + file + ANNO + MESE** (quello usato dalla colonna *occorrenza* di
EstraiLiquidati). La modifica e' nella funzione di lettura di
`accoda_table1.py` (blocco "duplicati": `cod.duplicated(...)` -> duplicare su
`['codindivid', 'anno', 'mese']`).

### 7.2 Fine del beneficio alla data requisito: NON applicata ai soli moredi (DA DECIDERE)

In AbbinaMorediPop la fine del beneficio viene anticipata alla data di
raggiungimento dei requisiti di vecchiaia quando questa e' precedente alla
data di cessazione del file: le formule dei mesi (AW, AY:BE) usano come fine
`MIN(C;G)` (C = data requisito, G = cessazione di pop). La colonna G resta
quella originale: la correzione e' solo dentro le formule.

**Per le righe "Solo moredi" (e "Solo moredi - ID non decodificato") questa
correzione NON c'e'**: gli oneri BF:BL vengono presi cosi' come sono dalle
colonne AF:AL (`moredi.Onere 2026 ... 2032`), che moredi calcola fino alla
`Scadenza Onere`, senza tenere conto della data requisito in colonna C.
Quindi per chi raggiunge i requisiti di vecchiaia prima della Scadenza Onere
gli oneri dei soli moredi sono sovrastimati negli anni successivi alla data
requisito.

Correzione possibile (non applicata): per i soli moredi, onere dell'anno A
= onere moredi dell'anno A x (mesi dell'anno A fino a `MIN(C; Scadenza
Onere)`) / (mesi dell'anno A fino a `Scadenza Onere`), con la stessa formula
dei mesi usata in AW:BE (`moredi.Scadenza Onere` e' una colonna del foglio
Abbinamento: verificarne la lettera). In alternativa la correzione si puo'
fare nello script Python prima di scrivere il foglio.

### 7.3 Altre scelte fatte, da confermare con chi usa i dati

- AbbinaMorediPop: in caso di duplicati si tiene la fine del beneficio
  maggiore; requisito contributivo di vecchiaia sempre considerato posseduto;
  data requisito = compimento dell'eta' (non la decorrenza, che sarebbe il
  primo giorno del mese successivo).
- AnalisiDomande: aggancio per Num Domanda (il file domande non ha il CF);
  media dell'onere comprensiva degli zeri.
- AccodaRate: la correzione dell'anno > 2032 non si applica alla rata 1.
- ConfrontaMoredi: domanda presente in un solo file = onere 0 nell'altro.

### 7.4 Limiti tecnici

- Un foglio Excel ha al massimo 1.048.576 righe (oltre: CSV, niente pivot).
- Le formule di AbbinaMorediPop dipendono dalle **lettere** delle colonne
  (vedi 4.2).
- AnalisiDomande legge i **valori salvati** delle formule: il file di
  abbinamento deve essere stato salvato da Excel dopo le formule.
- Il lettore di riserva prende i valori come testo: le date salvate come data
  Excel arrivano come numero seriale (gestito nelle conversioni).

---

## 8. Errori frequenti e soluzioni

| Messaggio | Causa | Soluzione |
|---|---|---|
| *Python non trovato nel PATH* | Python non installato o non nel PATH | reinstallare con "Aggiungi al PATH" o valorizzare `PYTHON_EXE_OVERRIDE` |
| *Impossibile trovare il file* (su `Dir`) / richiesta di selezionare lo script | script non accanto al workbook, o workbook aperto da SharePoint | selezionare lo script nella finestra (viene ricordato) o `SCRIPT_DIR_OVERRIDE` |
| *No module named 'xlsxwriter'* (o altro) | pacchetto mancante | `py -m pip install -U ...` (macro `InstallaDipendenze...`) |
| *Parse float error: invalid float literal* | versione vecchia di python-calamine | `py -m pip install -U python-calamine`; comunque il lettore di riserva subentra da solo |
| *'utf-8' codec can't decode byte* | file `.xlsx` trattato come CSV (bug corretto) | aggiornare lo script |
| *colonne ... non riconosciute (colonne trovate: ...)* | nomi di colonna nuovi nel file | aggiungere il nome in `_ruolo` / `_chiave` / `COLONNE_MOREDI` |
| Errore 9 *Indice non compreso nell'intervallo* nel messaggio finale | indici `p(i)` disallineati con la riga `OK|...` | riallineare (vedi 3.2) |
| Errore 5 su `Left(...)` | lunghezza negativa | vedi 6.4 |
| *Tipo non corrispondente* su `UBound` | `Range.Value` di una sola cella | gestire il caso di una riga (gia' fatto in `CreaRiepilogoAnni`) |
| *memory allocation of ... bytes failed* / *A process in the process pool was terminated abruptly* | memoria insufficiente durante la lettura di fogli grandi | AnalisiDomande ripiega da solo sul lettore a basso consumo; altrimenti `LETTURA_BASSO_CONSUMO = True`, chiudere altri programmi, usare Python a 64 bit |
| *le colonne "Onere ... calcolato" sono vuote* (AnalisiDomande) | file di abbinamento mai salvato da Excel | rilanciare AbbinaMorediPop (salva da sola) o aprire e salvare il file |
| Codici fiscali ripetuti nel foglio Abbinamento | script vecchio senza depurazione | aggiornare `abbina_moredi_pop.py`; controllare i fogli Duplicati |

---

*Repository*: `salvatorepirrone/simp`, sviluppo sul branch
`claude/dazzling-wright-dereig`. Ogni modifica e' descritta nella storia dei
commit (`git log`), che e' il modo piu' rapido per capire perche' una certa
riga e' fatta cosi'.
