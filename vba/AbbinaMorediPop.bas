Attribute VB_Name = "modAbbinaMorediPop"
'==============================================================================
' AbbinaMorediPop - aggancio tra il consolidato oneri ("moredi") e il file
'                   "pop" tramite Codice fiscale
'
' Macro:
'   AbbinaMorediPop                chiede i tre file in ingresso e nome/posizione
'                                  dell'output, lancia python\abbina_moredi_pop.py
'                                  e apre il risultato
'   ReimpostaPercorsoScriptAbbina  dimentica il percorso dello script ricordato
'   InstallaDipendenzeAbbina       installa i pacchetti Python necessari
'
' File richiesti (nell'ordine in cui vengono chiesti):
'   1. moredi      consolidato creato da OneriQuota100
'                  (<nome>_consolidato.csv o .parquet); si tengono solo le
'                  righe con Onere 2026 > 0 oppure Onere 2027 > 0
'   2. decodifica  idanonimo / codicefiscale / anno: decodifica l'Id Univoco;
'                  se il file ha piu' fogli, l'ID viene cercato in tutti
'   3. pop         file da agganciare per Codice fiscale
'   4. output      file Excel da creare (Salva con nome)
'
' Output, foglio "Abbinamento":
'   Codice Fiscale | Presenza | Data Requisito Vecchiaia | pop.<campi pop> |
'   moredi.<campi moredi>
'   Data Requisito Vecchiaia = compimento dell'eta' per la pensione di
'   vecchiaia ordinaria (Tabella A1.4, Rapporto RGS n. 27, luglio 2026);
'   nascita e sesso da moredi o, se mancano, dal codice fiscale.
'   Le righe con data requisito anteriore al 01/01/2026 vanno nel foglio
'   "Requisito prima del 2026" (stesse colonne).
'   Dopo l'apertura la macro aggiunge al foglio "Abbinamento" le formule
'   (vedi AggiungiFormuleBeneficio): AW mesi 2026, AX beneficio mensile,
'   AY:BE mesi 2027-2033, BF:BL onere 2026-2032 (per i soli moredi = AF:AL);
'   BM anno di inizio del beneficio (F per pop/entrambi, U per i soli moredi)
'   e crea il foglio "Riepilogo anni" (n. soggetti e oneri 2026-2032 per anno
'   di inizio, vedi CreaRiepilogoAnni); poi salva il file.
'   (esclusi: da pop il CF e onere1; da moredi Id Univoco, Patronato, Ufficio,
'   Regione, Provincia, Sede, Fonte, Descrizione Prodotto)
'   date dd/mm/aaaa, oneri con separatore delle migliaia e senza decimali
'   Presenza = Entrambi / Solo moredi / Solo pop /
'              Solo moredi - ID non decodificato
'
' Ogni scelta viene ricordata e riproposta alla volta successiva.
'
' PREREQUISITI:
'   py -m pip install pandas pyarrow python-calamine openpyxl xlsxwriter
'==============================================================================
Option Explicit

Private Const SCRIPT_NAME As String = "abbina_moredi_pop.py"
Private Const PYTHON_EXE_OVERRIDE As String = ""   ' es. "C:\Python312\python.exe"
Private Const SCRIPT_DIR_OVERRIDE As String = ""   ' es. "C:\...\Scripts\"
Private Const ANNI_FILTRO As String = "2026,2027"  ' Onere <anno> > 0 su almeno uno
' Colonne da forzare se l'individuazione automatica sbaglia ("" = automatico)
Private Const COL_ID_DECODIFICA As String = ""
Private Const COL_CF_DECODIFICA As String = ""
Private Const COL_CF_POP As String = ""
' Colonna di pop con la data di fine (cessazione) del beneficio, usata per
' scegliere quale riga tenere tra i duplicati ("" = automatico: nome che
' contiene cessaz/fine/scadenz, altrimenti la colonna che finisce in G)
Private Const COL_FINE_POP As String = ""
Private Const TIMEOUT_SEC As Long = 1800
Private Const REG_APP As String = "SIMP_Pensioni"
Private Const REG_SEZ As String = "AbbinaMorediPop"

Sub AbbinaMorediPop()
    Dim moredi As String, decod As String, pop As String, outXlsx As String

    moredi = ScegliFile("1/3 - File consolidato MOREDI", "File moredi", "*.xlsx;*.xls;*.xlsm;*.csv;*.parquet", "Moredi")
    If moredi = "" Then Exit Sub
    decod = ScegliFile("2/3 - File di DECODIFICA (ID, Codice fiscale, Anno)", "Excel o CSV", "*.xls;*.xlsx;*.xlsm;*.csv", "Decodifica")
    If decod = "" Then Exit Sub
    pop = ScegliFile("3/3 - File POP", "Excel o CSV", "*.xls;*.xlsx;*.xlsm;*.csv", "Pop")
    If pop = "" Then Exit Sub
    outXlsx = ChiediOutput(moredi)
    If outXlsx = "" Then Exit Sub

    Dim py As String, script As String
    py = TrovaPython()
    If py = "" Then Exit Sub
    script = TrovaScript()
    If script = "" Then Exit Sub

    ' se l'output e' aperto, chiudilo (altrimenti Python non puo' sovrascriverlo)
    Dim wb As Workbook
    For Each wb In Workbooks
        If LCase(wb.FullName) = LCase(outXlsx) Then wb.Close SaveChanges:=False
    Next wb

    Dim tmp As String, logPath As String, errPath As String, batPath As String
    tmp = Environ$("TEMP")
    If Right(tmp, 1) <> "\" Then tmp = tmp & "\"
    logPath = tmp & "abbina_moredi.log"
    errPath = tmp & "abbina_moredi_err.log"
    batPath = tmp & "abbina_moredi.bat"
    On Error Resume Next
    Kill logPath: Kill errPath
    On Error GoTo 0

    Dim opz As String
    opz = " --anni " & ANNI_FILTRO
    If COL_ID_DECODIFICA <> "" Then opz = opz & " --col-id-dec """ & COL_ID_DECODIFICA & """"
    If COL_CF_DECODIFICA <> "" Then opz = opz & " --col-cf-dec """ & COL_CF_DECODIFICA & """"
    If COL_CF_POP <> "" Then opz = opz & " --col-cf-pop """ & COL_CF_POP & """"
    If COL_FINE_POP <> "" Then opz = opz & " --col-fine-pop """ & COL_FINE_POP & """"

    Dim f As Integer
    f = FreeFile
    Open batPath For Output As #f
    Print #f, "@echo off"
    Print #f, """" & py & """ """ & script & """ """ & moredi & """ """ & decod & """ """ & _
              pop & """ """ & outXlsx & """" & opz & " 1> """ & logPath & """ 2> """ & errPath & """"
    Print #f, "if %ERRORLEVEL% NEQ 0 type """ & errPath & """ >> """ & logPath & """"
    Close #f

    Shell "cmd.exe /c """ & batPath & """", vbHide

    Dim t0 As Single, txt As String
    t0 = Timer
    Do
        DoEvents
        Application.Wait Now + TimeValue("00:00:01")
        txt = Trim(LeggiTesto(logPath))
        Application.StatusBar = "Abbinamento moredi / pop con Python... " & CLng(Timer - t0) & "s"
        If Left(txt, 2) = "OK" Or Left(txt, 6) = "ERRORE" Then Exit Do
    Loop While Timer - t0 < TIMEOUT_SEC
    Application.StatusBar = False

    If Left(txt, 2) <> "OK" Then
        MsgBox "Errore nello script Python:" & vbCrLf & Left(txt, 800), vbCritical
        Exit Sub
    End If

    ' Risposta di Python (indici dell'array p dopo lo Split):
    '  0 OK | 1 moredi_tot | 2 moredi_filtrate | 3 id_non_decodificati |
    '  4 id_con_piu_cf | 5 pop_righe | 6 entrambi | 7 solo_moredi |
    '  8 solo_pop | 9 cf_ripetuti_pop | 10 righe_output | 11 secondi | 12 dettaglio |
    ' 13 righe_requisito_prima_2026 | 14 righe_senza_data_requisito |
    ' 15 righe_moredi_duplicate
    Dim p() As String
    p = Split(Split(txt, vbCrLf)(0), "|")
    Dim wbOut As Workbook, esitoFormule As String
    Set wbOut = Workbooks.Open(outXlsx)
    Application.StatusBar = "Inserimento formule mesi / beneficio / oneri..."
    esitoFormule = AggiungiFormuleBeneficio(wbOut.Worksheets("Abbinamento"))
    If Left(esitoFormule, 10) <> "ATTENZIONE" Then
        Application.StatusBar = "Creazione riepilogo per anno di inizio del beneficio..."
        esitoFormule = esitoFormule & vbCrLf & CreaRiepilogoAnni(wbOut, wbOut.Worksheets("Abbinamento"))
    End If
    Application.StatusBar = False

    Dim msg As String
    msg = "MOREDI: " & N(Campo(p, 1)) & " righe, di cui " & N(Campo(p, 2)) & _
          " con onere " & Replace(ANNI_FILTRO, ",", " o ") & " > 0" & vbCrLf
    msg = msg & "   ID non presenti nella decodifica: " & N(Campo(p, 3)) & vbCrLf
    msg = msg & "   ID con piu' codici fiscali (tenuto il primo): " & N(Campo(p, 4)) & vbCrLf
    msg = msg & "   righe con codice fiscale ripetuto, scartate: " & N(Campo(p, 15)) & _
          " (vedi foglio ""Duplicati moredi"")" & vbCrLf
    msg = msg & "POP: " & N(Campo(p, 5)) & " righe, di cui duplicate e scartate: " & N(Campo(p, 9)) & _
          " (vedi foglio ""Duplicati pop"")" & vbCrLf
    msg = msg & "   (per ogni codice fiscale si tiene la riga con la fine del beneficio maggiore)" & vbCrLf & vbCrLf
    msg = msg & "Presenza:" & vbCrLf
    msg = msg & "   Entrambi: " & N(Campo(p, 6)) & vbCrLf
    msg = msg & "   Solo moredi: " & N(Campo(p, 7)) & " (di cui ID non decodificati: " & N(Campo(p, 3)) & ")" & vbCrLf
    msg = msg & "   Solo pop: " & N(Campo(p, 8)) & vbCrLf & vbCrLf
    msg = msg & "Righe nel file: " & N(Campo(p, 10)) & " - tempo Python: " & Campo(p, 11) & " s" & vbCrLf
    msg = msg & "   nel foglio ""Requisito prima del 2026"": " & N(Campo(p, 13)) & vbCrLf
    msg = msg & "   senza data requisito (nascita non determinabile): " & N(Campo(p, 14)) & vbCrLf & vbCrLf
    msg = msg & esitoFormule & vbCrLf & vbCrLf
    msg = msg & "Dettaglio: " & Campo(p, 12)

    ' riepilogo completo nel foglio "Info elaborazione" del file di output
    ScriviInfo wbOut, msg
    Application.DisplayAlerts = False
    wbOut.Save
    Application.DisplayAlerts = True

    ' MsgBox mostra al massimo ~1000 caratteri: se il testo e' piu' lungo si
    ' tronca (il testo intero e' nel foglio "Info elaborazione")
    Const MAX_MSG As Long = 950
    If Len(msg) > MAX_MSG Then
        msg = Left(msg, MAX_MSG) & " ..." & vbCrLf & vbCrLf & _
              "(testo completo nel foglio ""Info elaborazione"")"
    End If
    MsgBox msg, vbInformation, "Abbinamento moredi / pop"
End Sub

' Scrive il riepilogo, una riga per cella, nel foglio "Info elaborazione"
' (ricreato a ogni esecuzione, in fondo al file).
Private Sub ScriviInfo(wb As Workbook, testo As String)
    Dim wi As Worksheet, righe() As String, i As Long, attivo As Worksheet
    Set attivo = ActiveSheet
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Info elaborazione").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set wi = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wi.Name = "Info elaborazione"
    wi.Range("A1").Value = "Elaborazione del " & Format(Now, "dd/mm/yyyy hh:nn")
    wi.Range("A1").Font.Bold = True
    righe = Split(Replace(testo, " - ", vbCrLf & "   "), vbCrLf)
    For i = 0 To UBound(righe)
        wi.Cells(i + 3, 1).Value = "'" & righe(i)    ' apostrofo: sempre testo
    Next i
    wi.Columns("A").ColumnWidth = 120
    attivo.Activate
End Sub

'------------------------------------------------------------------------------
' Ultima riga con dati del foglio "Abbinamento". Si guarda la colonna B
' (Presenza, sempre compilata) oltre alla A: le righe "Solo moredi - ID non
' decodificato" hanno il codice fiscale (A) vuoto e, se sono in fondo,
' guardando solo la A verrebbero escluse da formule e riepilogo.
Private Function UltimaRiga(ws As Worksheet) As Long
    Dim ra As Long, rb As Long
    ra = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    rb = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    UltimaRiga = IIf(ra > rb, ra, rb)
End Function

'------------------------------------------------------------------------------
' Formule sul foglio "Abbinamento" (una riga per soggetto, dalla riga 2):
'   AW       mesi di fruizione nel 2026
'   AX       beneficio mensile = onere (H) / mesi 2026 (AW)
'   AY:BE    mesi di fruizione 2027 ... 2033
'   BF:BL    onere 2026 ... 2032 = beneficio mensile (AX) x mesi dell'anno;
'            per i soggetti solo su moredi (Presenza, col. B, che inizia con
'            "Solo moredi") si riporta invece l'onere di moredi: BF=AF ... BL=AL
'   BN       FINE BENEFICIO CORRETTA = la minore tra data requisito vecchiaia (C)
'            e data di cessazione del file (G): se la persona raggiunge i
'            requisiti di vecchiaia prima della cessazione indicata nel file,
'            la fine viene anticipata alla data requisito
'   BO       "Fine anticipata a requisito": SI se C < G
' Fine fruizione = BN; se cade il giorno 1 di un mese, quel mese non
' si conta. Mesi nell'anno A:
'   MAX(0; MIN(12; (ANNO(fine)-A)*12 + MESE(fine) - SE(GIORNO(fine)=1;1;0)))
' (inizio sempre il 1/1 dell'anno: 1/1/2026 per il 2026).
' Restituisce una riga di testo per il messaggio finale.
Private Function AggiungiFormuleBeneficio(ws As Worksheet) As String
    Const COL_REQ As String = "C"        ' data requisito vecchiaia
    Const COL_CESS As String = "G"       ' data cessazione beneficio
    Const COL_ONERE As String = "H"      ' onere 2026
    Const ANNO_INIZIO As Integer = 2026
    Const N_ANNI As Integer = 8          ' mesi: 2026..2033 (AW, AY..BE)
    Const N_ONERI As Integer = 7         ' oneri: 2026..2032 (BF..BL)
    Const COL_ONERE_MOREDI As String = "AF"   ' moredi.Onere 2026 (AF..AL = 2026..2032)
    ' BM e' l'anno di inizio (CreaRiepilogoAnni); BN e BO sono le colonne della
    ' data di fine corretta
    Const COL_FINE_CORR As String = "BN"     ' fine beneficio corretta = MIN(C;G)
    Const COL_FLAG_CORR As String = "BO"     ' SI se anticipata alla data requisito

    Dim ultima As Long
    ultima = UltimaRiga(ws)
    If ultima < 2 Then
        AggiungiFormuleBeneficio = "Formule beneficio: foglio Abbinamento vuoto, nessuna formula inserita."
        Exit Function
    End If
    If Len(ws.Range("AW1").Value) > 0 Then
        AggiungiFormuleBeneficio = "ATTENZIONE: la colonna AW e' gia' occupata (""" & ws.Range("AW1").Value & _
            """): formule NON inserite. Probabilmente il file pop ha piu' colonne del previsto."
        Exit Function
    End If

    ' colonne dei mesi: AW per il 2026, poi AY..BE per 2027..2033
    ' colonne degli oneri: BF..BL per 2026..2032
    Dim colMesi(1 To 8) As Long, colOnere(1 To 7) As Long, k As Integer
    colMesi(1) = ws.Range("AW1").Column
    For k = 2 To N_ANNI
        colMesi(k) = ws.Range("AY1").Column + (k - 2)
    Next k
    For k = 1 To N_ONERI
        colOnere(k) = ws.Range("BF1").Column + (k - 1)
    Next k

    Dim fine As String, anno As Integer, rng As Range

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' Data di fine del beneficio CORRETTA, visibile in BN: la minore tra data
    ' requisito vecchiaia (C) e data di cessazione del file (G). BO = SI se la
    ' fine e' stata anticipata alla data requisito (C < G). Le formule dei
    ' mesi usano BN (N(): cella vuota = 0, cioe' nessun mese).
    ws.Range(COL_FINE_CORR & "1").Value = "Fine beneficio corretta"
    With ws.Range(COL_FINE_CORR & "2:" & COL_FINE_CORR & ultima)
        .Formula = "=IF(COUNT($" & COL_REQ & "2,$" & COL_CESS & "2)=0,""""," & _
                   "MIN($" & COL_REQ & "2,$" & COL_CESS & "2))"
        .NumberFormat = "dd/mm/yyyy"
    End With
    ws.Range(COL_FLAG_CORR & "1").Value = "Fine anticipata a requisito"
    ws.Range(COL_FLAG_CORR & "2:" & COL_FLAG_CORR & ultima).Formula = _
        "=IF(AND(ISNUMBER($" & COL_REQ & "2),ISNUMBER($" & COL_CESS & "2),$" & COL_REQ & _
        "2<$" & COL_CESS & "2),""SI"",""NO"")"
    fine = "N($" & COL_FINE_CORR & "2)"

    For k = 1 To N_ANNI
        anno = ANNO_INIZIO + k - 1
        ws.Cells(1, colMesi(k)).Value = "Mesi " & anno
        Set rng = ws.Range(ws.Cells(2, colMesi(k)), ws.Cells(ultima, colMesi(k)))
        rng.Formula = "=MAX(0,MIN(12,(YEAR(" & fine & ")-" & anno & ")*12+MONTH(" & fine & _
                      ")-IF(DAY(" & fine & ")=1,1,0)))"
        rng.NumberFormat = "0"
    Next k

    ws.Range("AX1").Value = "Beneficio mensile"
    With ws.Range("AX2:AX" & ultima)
        .Formula = "=IF($AW2>0,$" & COL_ONERE & "2/$AW2,0)"
        .NumberFormat = "#,##0"
    End With

    ' oneri: calcolati (AX x mesi) oppure, per i soli soggetti su moredi e non
    ' su pop, presi dalle colonne dell'onere di moredi (AF..AL)
    Dim letMesi As String, letMoredi As String, colMor As Long
    colMor = ws.Range(COL_ONERE_MOREDI & "1").Column
    For k = 1 To N_ONERI
        anno = ANNO_INIZIO + k - 1
        ws.Cells(1, colOnere(k)).Value = "Onere " & anno & " calcolato"
        letMesi = Split(ws.Cells(1, colMesi(k)).Address(True, False), "$")(0)
        letMoredi = Split(ws.Cells(1, colMor + k - 1).Address(True, False), "$")(0)
        With ws.Range(ws.Cells(2, colOnere(k)), ws.Cells(ultima, colOnere(k)))
            .Formula = "=IF(LEFT($B2,11)=""Solo moredi""," & letMoredi & "2,$AX2*" & letMesi & "2)"
            .NumberFormat = "#,##0"
        End With
    Next k

    ' intestazioni come le altre, filtro esteso alle nuove colonne (fino a BO)
    ws.Range("A1").Copy
    ws.Range(ws.Cells(1, colMesi(1)), ws.Range(COL_FLAG_CORR & "1")).PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    ws.Range(ws.Cells(1, colMesi(1)), ws.Range(COL_FLAG_CORR & "1")).ColumnWidth = 13
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range(ws.Cells(1, 1), ws.Range(COL_FLAG_CORR & ultima)).AutoFilter

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    ws.Activate
    ws.Range("A1").Select

    ' controllo: le colonne AF..AL devono essere gli oneri 2026..2032 di moredi
    Dim avviso As String, hIni As String, hFin As String
    hIni = ws.Cells(1, colMor).Value
    hFin = ws.Cells(1, colMor + N_ONERI - 1).Value
    If InStr(hIni, CStr(ANNO_INIZIO)) = 0 Or InStr(hFin, CStr(ANNO_INIZIO + N_ONERI - 1)) = 0 Then
        avviso = vbCrLf & "ATTENZIONE: per i soli moredi BF:BL riprendono AF:AL, ma AF=""" & hIni & _
                 """ e AL=""" & hFin & """ non sembrano gli oneri " & ANNO_INIZIO & "-" & _
                 (ANNO_INIZIO + N_ONERI - 1) & ": verificare."
    End If

    ' quante righe hanno la fine del beneficio anticipata alla data requisito
    Dim nAnticipate As Long
    ws.Calculate
    nAnticipate = Application.WorksheetFunction.CountIf( _
        ws.Range(COL_FLAG_CORR & "2:" & COL_FLAG_CORR & ultima), "SI")

    AggiungiFormuleBeneficio = "Fine beneficio anticipata alla data requisito vecchiaia (BN/BO): " & _
        Format(nAnticipate, "#,##0") & " righe." & vbCrLf & _
        "Formule beneficio inserite su " & Format(ultima - 1, "#,##0") & _
        " righe (AW:BL, BN:BO). Colonne usate: C=""" & ws.Range(COL_REQ & "1").Value & _
        """, G=""" & ws.Range(COL_CESS & "1").Value & """, H=""" & ws.Range(COL_ONERE & "1").Value & _
        """; solo moredi: BF:BL = AF:AL (""" & hIni & " ... " & hFin & ")" & avviso
End Function

'------------------------------------------------------------------------------
' Foglio "Riepilogo anni", costruito con formule sul foglio "Abbinamento":
'   - colonna di appoggio BM in "Abbinamento": anno di inizio del beneficio
'       = ANNO(F) per pop ed entrambi, ANNO(U) per i soli moredi
'       (vuota se la data manca)
'   - A:B  anno di inizio | n. soggetti                     (CONTA.SE)
'   - D:L  anno di inizio in riga, anni dell'onere 2026..2032 in colonna,
'          somma degli oneri calcolati BF:BL                  (SOMMA.SE)
'          + colonna e riga "Totale"
' Le formule restano collegate: se si modificano i dati in Abbinamento il
' riepilogo si aggiorna.
Private Function CreaRiepilogoAnni(wb As Workbook, ws As Worksheet) As String
    Const COL_INIZIO_POP As String = "F"     ' data inizio beneficio (pop, entrambi)
    Const COL_INIZIO_MOR As String = "U"     ' data inizio beneficio (solo moredi)
    Const COL_ANNO As String = "BM"          ' colonna di appoggio
    Const PRIMA_ONERE As String = "BF"       ' oneri calcolati BF..BL
    Const ANNO_ONERE_1 As Integer = 2026
    Const N_ONERI As Integer = 7

    Dim ultima As Long
    ultima = UltimaRiga(ws)
    If ultima < 2 Then Exit Function

    Application.ScreenUpdating = False

    ' 1. colonna di appoggio con l'anno di inizio del beneficio
    ws.Range(COL_ANNO & "1").Value = "Anno inizio beneficio"
    ws.Range("A1").Copy
    ws.Range(COL_ANNO & "1").PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    With ws.Range(COL_ANNO & "2:" & COL_ANNO & ultima)
        ' F e' gia' convertita in data dallo script Python; se fosse ancora
        ' testo "aaaa-mm" l'anno si prende dai primi 4 caratteri
        .Formula = "=IFERROR(IF(LEFT($B2,11)=""Solo moredi""," & _
                   "IF(ISNUMBER($" & COL_INIZIO_MOR & "2),YEAR($" & COL_INIZIO_MOR & "2),"""")," & _
                   "IF(ISNUMBER($" & COL_INIZIO_POP & "2),YEAR($" & COL_INIZIO_POP & "2)," & _
                   "IF($" & COL_INIZIO_POP & "2="""","""",VALUE(LEFT($" & COL_INIZIO_POP & "2,4))))),"""")"
        .NumberFormat = "0"
    End With
    ws.Range(COL_ANNO & "1").ColumnWidth = 13
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range("A1:BO" & ultima).AutoFilter          ' fino a BO (fine beneficio corretta)
    ws.Calculate

    ' 2. anni distinti (ordinati), piu' eventuale riga "(n.d.)" per le date mancanti
    Dim v As Variant, i As Long, anni As Object, nd As Long
    Set anni = CreateObject("Scripting.Dictionary")
    If ultima = 2 Then
        ' una sola riga: .Value darebbe un valore singolo, non una tabella
        ReDim v(1 To 1, 1 To 1)
        v(1, 1) = ws.Range(COL_ANNO & "2").Value
    Else
        v = ws.Range(COL_ANNO & "2:" & COL_ANNO & ultima).Value
    End If
    For i = 1 To UBound(v, 1)
        ' VarType: numero = anno; testo vuoto, cella vuota o errore = data mancante
        Select Case VarType(v(i, 1))
            Case vbDouble, vbLong, vbInteger, vbSingle, vbCurrency
                anni(CLng(v(i, 1))) = True
            Case Else
                nd = nd + 1
        End Select
    Next i
    Dim lista() As Long, n As Long, j As Long, t As Long
    n = anni.Count
    If n > 0 Then
        ReDim lista(1 To n)
        i = 0
        Dim kk As Variant
        For Each kk In anni.Keys
            i = i + 1: lista(i) = kk
        Next kk
        For i = 1 To n - 1                     ' ordinamento crescente
            For j = i + 1 To n
                If lista(j) < lista(i) Then t = lista(i): lista(i) = lista(j): lista(j) = t
            Next j
        Next i
    End If

    ' 3. foglio di riepilogo
    Dim wr As Worksheet
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Riepilogo anni").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set wr = wb.Worksheets.Add(After:=ws)
    wr.Name = "Riepilogo anni"

    Dim rngAnno As String, r As Long, c As Long, nRighe As Long
    rngAnno = "Abbinamento!$" & COL_ANNO & "$2:$" & COL_ANNO & "$" & ultima
    nRighe = n + IIf(nd > 0, 1, 0)

    wr.Range("A1").Value = "Anno inizio beneficio"
    wr.Range("B1").Value = "N. soggetti"
    wr.Range("D1").Value = "Anno inizio \ Anno onere"
    For c = 1 To N_ONERI
        wr.Cells(1, 4 + c).Value = ANNO_ONERE_1 + c - 1
    Next c
    wr.Cells(1, 5 + N_ONERI).Value = "Totale"

    Dim colOn As String, crit As String
    For r = 1 To nRighe
        If r <= n Then
            wr.Cells(1 + r, 1).Value = lista(r)
            crit = "$A" & (1 + r)
        Else
            wr.Cells(1 + r, 1).Value = "(n.d.)"      ' data di inizio mancante
            crit = """"""
        End If
        wr.Cells(1 + r, 2).Formula = "=COUNTIF(" & rngAnno & "," & crit & ")"
        wr.Cells(1 + r, 4).Formula = "=$A" & (1 + r)
        For c = 1 To N_ONERI
            colOn = Split(ws.Cells(1, ws.Range(PRIMA_ONERE & "1").Column + c - 1).Address(True, False), "$")(0)
            wr.Cells(1 + r, 4 + c).Formula = "=SUMIF(" & rngAnno & "," & crit & ",Abbinamento!$" & _
                colOn & "$2:$" & colOn & "$" & ultima & ")"
        Next c
        wr.Cells(1 + r, 5 + N_ONERI).Formula = "=SUM(" & wr.Cells(1 + r, 5).Address(False, False) & ":" & _
            wr.Cells(1 + r, 4 + N_ONERI).Address(False, False) & ")"
    Next r

    ' riga dei totali
    Dim rt As Long
    rt = 2 + nRighe
    wr.Cells(rt, 1).Value = "Totale"
    wr.Cells(rt, 2).Formula = "=SUM(B2:B" & (rt - 1) & ")"
    wr.Cells(rt, 4).Value = "Totale"
    For c = 5 To 5 + N_ONERI
        wr.Cells(rt, c).Formula = "=SUM(" & wr.Cells(2, c).Address(False, False) & ":" & _
            wr.Cells(rt - 1, c).Address(False, False) & ")"
    Next c

    ' formati
    wr.Range("B2:B" & rt).NumberFormat = "#,##0"
    wr.Range(wr.Cells(2, 5), wr.Cells(rt, 5 + N_ONERI)).NumberFormat = "#,##0"
    ws.Range("A1").Copy
    wr.Range("A1:B1").PasteSpecial xlPasteFormats
    wr.Range(wr.Cells(1, 4), wr.Cells(1, 5 + N_ONERI)).PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    wr.Range("A" & rt & ":B" & rt).Font.Bold = True
    wr.Range(wr.Cells(rt, 4), wr.Cells(rt, 5 + N_ONERI)).Font.Bold = True
    wr.Range(wr.Cells(2, 4), wr.Cells(rt, 4)).Font.Bold = True
    wr.Columns("A").ColumnWidth = 22
    wr.Columns("B").ColumnWidth = 12
    wr.Columns("C").ColumnWidth = 3
    wr.Columns("D").ColumnWidth = 24
    wr.Range(wr.Cells(1, 5), wr.Cells(1, 5 + N_ONERI)).EntireColumn.ColumnWidth = 15
    wr.Range("A1").Select
    Application.ScreenUpdating = True

    CreaRiepilogoAnni = "Foglio ""Riepilogo anni"": " & n & " anni di inizio" & _
        IIf(nd > 0, " + " & Format(nd, "#,##0") & " soggetti senza data di inizio (n.d.)", "") & _
        ". Date di inizio: F=""" & ws.Range(COL_INIZIO_POP & "1").Value & """ (pop/entrambi), U=""" & _
        ws.Range(COL_INIZIO_MOR & "1").Value & """ (solo moredi)."
End Function

' Dimentica il percorso dello script ricordato (utile se lo sposti)
Sub ReimpostaPercorsoScriptAbbina()
    On Error Resume Next
    DeleteSetting REG_APP, REG_SEZ, "ScriptPath"
    MsgBox "Percorso dello script dimenticato: verra' richiesto al prossimo avvio.", vbInformation
End Sub

Sub InstallaDipendenzeAbbina()
    Dim py As String
    py = TrovaPython()
    If py = "" Then Exit Sub
    Shell "cmd.exe /c """"" & py & """ -m pip install pandas pyarrow python-calamine openpyxl xlsxwriter && pause""", vbNormalFocus
End Sub

'------------------------------------------------------------------------------
Private Function N(v As String) As String
    N = Format(Val(v), "#,##0")
End Function

' Elemento i dell'array, oppure "" se non c'e' (niente errore 9 se Python
' restituisce meno campi del previsto)
Private Function Campo(p() As String, i As Integer) As String
    If i <= UBound(p) Then Campo = p(i)
End Function

' Finestra di scelta di un file; propone l'ultimo scelto per la stessa voce.
Private Function ScegliFile(titolo As String, descr As String, filtro As String, chiave As String) As String
    Dim ultimo As String
    ultimo = GetSetting(REG_APP, REG_SEZ, chiave, "")
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = titolo
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add descr, filtro
        .Filters.Add "Tutti i file", "*.*"
        ' si propone la CARTELLA dell'ultimo file scelto (non il file: con un nome
        ' di file preimpostato la finestra puo' mostrare solo file di quel tipo)
        If ultimo <> "" Then .InitialFileName = Left(ultimo, InStrRev(ultimo, "\"))
        If .Show <> -1 Then Exit Function
        ScegliFile = .SelectedItems(1)
    End With
    If LCase(Left(ScegliFile, 4)) = "http" Then
        MsgBox "Scegli un file su una cartella locale o sincronizzata con OneDrive, " & _
               "non un indirizzo web.", vbExclamation
        ScegliFile = ""
        Exit Function
    End If
    SaveSetting REG_APP, REG_SEZ, chiave, ScegliFile
End Function

Private Function ChiediOutput(moredi As String) As String
    Dim proposta As Variant, scelta As Variant, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    proposta = GetSetting(REG_APP, REG_SEZ, "Output", "")
    If proposta = "" Then proposta = Left(moredi, InStrRev(moredi, "\")) & "Abbinamento_moredi_pop.xlsx"
    Do
        scelta = Application.GetSaveAsFilename(InitialFileName:=proposta, _
            FileFilter:="Cartella di lavoro Excel (*.xlsx), *.xlsx", _
            Title:="Nome e posizione del file di output")
        If VarType(scelta) = vbBoolean Then Exit Function   ' Annulla
        If LCase(Right(scelta, 5)) <> ".xlsx" Then scelta = scelta & ".xlsx"
        If LCase(Left(scelta, 4)) = "http" Then
            MsgBox "Scegli una cartella locale o sincronizzata con OneDrive, non un indirizzo web.", vbExclamation
        ElseIf fso.FileExists(scelta) Then
            If MsgBox("Il file esiste gia' e verra' sostituito:" & vbCrLf & scelta & vbCrLf & vbCrLf & _
                      "Continuare?", vbYesNo + vbQuestion) = vbYes Then Exit Do
        Else
            Exit Do
        End If
        proposta = scelta
    Loop
    SaveSetting REG_APP, REG_SEZ, "Output", CStr(scelta)
    ChiediOutput = CStr(scelta)
End Function

' Cerca lo script senza Dir() (che va in errore se ThisWorkbook.Path e' un
' URL SharePoint): override, percorso ricordato, cartella del workbook, scelta.
Private Function TrovaScript() As String
    Dim fso As Object, cand As String
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Len(SCRIPT_DIR_OVERRIDE) > 0 Then
        cand = SCRIPT_DIR_OVERRIDE
        If Right(cand, 1) <> "\" Then cand = cand & "\"
        cand = cand & SCRIPT_NAME
        If fso.FileExists(cand) Then TrovaScript = cand: Exit Function
    End If
    cand = GetSetting(REG_APP, REG_SEZ, "ScriptPath", "")
    If Len(cand) > 0 Then
        If fso.FileExists(cand) Then TrovaScript = cand: Exit Function
    End If
    cand = ThisWorkbook.Path
    If Len(cand) > 0 And LCase(Left(cand, 4)) <> "http" Then
        cand = cand & "\" & SCRIPT_NAME
        If fso.FileExists(cand) Then TrovaScript = cand: Exit Function
    End If

    MsgBox "Non trovo lo script " & SCRIPT_NAME & "." & vbCrLf & _
           "Selezionalo nella finestra che segue (la scelta verra' ricordata).", vbInformation
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Seleziona " & SCRIPT_NAME
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Script Python", "*.py"
        If .Show <> -1 Then Exit Function
        cand = .SelectedItems(1)
    End With
    If LCase(Left(cand, 4)) = "http" Or Not fso.FileExists(cand) Then
        MsgBox "Il file scelto non e' su un percorso locale:" & vbCrLf & cand, vbCritical
        Exit Function
    End If
    SaveSetting REG_APP, REG_SEZ, "ScriptPath", cand
    TrovaScript = cand
End Function

Private Function TrovaPython() As String
    If Len(PYTHON_EXE_OVERRIDE) > 0 Then TrovaPython = PYTHON_EXE_OVERRIDE: Exit Function
    Dim tmp As String, bat As String, outp As String, f As Integer, t0 As Single, r As String
    tmp = Environ$("TEMP")
    If Right(tmp, 1) <> "\" Then tmp = tmp & "\"
    bat = tmp & "abbina_py.bat": outp = tmp & "abbina_py.txt"
    On Error Resume Next: Kill outp: On Error GoTo 0
    f = FreeFile
    Open bat For Output As #f
    Print #f, "@echo off"
    Print #f, "(where py || where python) > """ & outp & """ 2>nul"
    Close #f
    Shell "cmd.exe /c """ & bat & """", vbHide
    t0 = Timer
    Do While Dir(outp) = "" And Timer - t0 < 10
        DoEvents
        Application.Wait Now + TimeValue("00:00:01")
    Loop
    Application.Wait Now + TimeValue("00:00:01")
    r = LeggiTesto(outp)
    If InStr(r, vbCrLf) > 0 Then r = Left(r, InStr(r, vbCrLf) - 1)
    r = Trim(r)
    If r = "" Then MsgBox "Python non trovato nel PATH: valorizza PYTHON_EXE_OVERRIDE.", vbCritical
    TrovaPython = r
End Function

Private Function LeggiTesto(path As String) As String
    If Dir(path) = "" Then Exit Function
    Dim f As Integer, s As String, r As String
    f = FreeFile
    On Error GoTo Fine
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        If Len(r) > 0 Then r = r & vbCrLf
        r = r & s
    Loop
Fine:
    Close #f
    LeggiTesto = r
End Function
