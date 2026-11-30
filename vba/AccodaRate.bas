Attribute VB_Name = "modAccodaRate"
'==============================================================================
' AccodaRate - accodamento dei file con le rate (Codice fiscale, Data
'              decorrenza pagamento, Lordo/Netto/Anno pagamento rata 1..3)
'
' Macro:
'   AccodaRate                    chiede i file di origine (selezione
'                                 multipla) e nome/posizione del file Excel,
'                                 lancia python\accoda_rate.py, apre il
'                                 risultato e crea la pivot
'   ReimpostaPercorsoScriptRate   dimentica il percorso dello script
'   InstallaDipendenzeRate        installa i pacchetti Python necessari
'
' File di origine (.xlsx/.xls/.csv): Codice fiscale, Data decorrenza
' pagamento, Lordo rata 1, Netto rata 1, Anno pagamento rata 1 e, in alcuni
' file, le stesse colonne per le rate 2 e 3.
'
' Output:
'   Dati   nome file | Codice fiscale | Data decorrenza pagamento | Lordo |
'          Netto | Anno pagamento | rata
'          una riga per rata: le rate 2 e 3 diventano righe in piu' (con
'          Codice fiscale e Data decorrenza ripetuti). Si tengono SOLO i
'          record con Lordo > 0 (gli altri sono esclusi e contati)
'   Pivot  (creato dalla macro, primo foglio) filtro nome file, righe Anno
'          pagamento, colonne rata, valori somma di Lordo e Netto e numero
'          di record
'   Info   per file e foglio: righe lette, record per rata, totali
'
' PREREQUISITI:
'   py -m pip install python-calamine xlsxwriter openpyxl
'==============================================================================
Option Explicit

Private Const SCRIPT_NAME As String = "accoda_rate.py"
Private Const PYTHON_EXE_OVERRIDE As String = ""   ' es. "C:\Python312\python.exe"
Private Const SCRIPT_DIR_OVERRIDE As String = ""   ' es. "C:\...\Scripts\"
Private Const TIMEOUT_SEC As Long = 3600
Private Const REG_APP As String = "SIMP_Pensioni"
Private Const REG_SEZ As String = "AccodaRate"

Sub AccodaRate()
    ' file di origine (selezione multipla)
    Dim files As Collection, i As Long, ultimo As String
    Set files = New Collection
    ultimo = GetSetting(REG_APP, REG_SEZ, "CartellaOrigine", "")
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "File con le rate (Ctrl o Maiusc per sceglierne piu' di uno)"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "File Excel o CSV", "*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv"
        .Filters.Add "Tutti i file", "*.*"
        If ultimo <> "" Then .InitialFileName = ultimo
        If .Show <> -1 Then Exit Sub
        For i = 1 To .SelectedItems.Count
            If LCase(Left(.SelectedItems(i), 4)) = "http" Then
                MsgBox "Scegli file su una cartella locale o sincronizzata con OneDrive, " & _
                       "non indirizzi web.", vbExclamation
                Exit Sub
            End If
            files.Add .SelectedItems(i)
        Next i
    End With
    SaveSetting REG_APP, REG_SEZ, "CartellaOrigine", Left(files(1), InStrRev(files(1), "\"))

    ' nome e posizione del file Excel
    Dim outXlsx As String
    outXlsx = ChiediOutput(Left(files(1), InStrRev(files(1), "\")))
    If outXlsx = "" Then Exit Sub
    For i = 1 To files.Count
        If LCase(files(i)) = LCase(outXlsx) Then
            MsgBox "L'output non puo' essere uno dei file di origine.", vbExclamation
            Exit Sub
        End If
    Next i

    Dim py As String, script As String
    py = TrovaPython()
    If py = "" Then Exit Sub
    script = TrovaScript()
    If script = "" Then Exit Sub

    Dim wb As Workbook
    For Each wb In Workbooks
        If LCase(wb.FullName) = LCase(outXlsx) Then wb.Close SaveChanges:=False
    Next wb

    Dim tmp As String, elenco As String, logPath As String, errPath As String, batPath As String
    Dim f As Integer
    tmp = Environ$("TEMP")
    If Right(tmp, 1) <> "\" Then tmp = tmp & "\"
    elenco = tmp & "accoda_rate_elenco.txt"
    logPath = tmp & "accoda_rate.log"
    errPath = tmp & "accoda_rate_err.log"
    batPath = tmp & "accoda_rate.bat"
    On Error Resume Next
    Kill logPath: Kill errPath
    On Error GoTo 0
    f = FreeFile
    Open elenco For Output As #f
    For i = 1 To files.Count
        Print #f, files(i)
    Next i
    Close #f

    f = FreeFile
    Open batPath For Output As #f
    Print #f, "@echo off"
    Print #f, """" & py & """ """ & script & """ """ & elenco & """ """ & outXlsx & """" & _
              " 1> """ & logPath & """ 2> """ & errPath & """"
    Print #f, "if %ERRORLEVEL% NEQ 0 type """ & errPath & """ >> """ & logPath & """"
    Close #f

    Shell "cmd.exe /c """ & batPath & """", vbHide

    Dim t0 As Single, txt As String
    t0 = Timer
    Do
        DoEvents
        Application.Wait Now + TimeValue("00:00:01")
        txt = Trim(LeggiTesto(logPath))
        Application.StatusBar = "Accodamento delle rate con Python... " & CLng(Timer - t0) & "s"
        If Left(txt, 2) = "OK" Or Left(txt, 6) = "ERRORE" Then Exit Do
    Loop While Timer - t0 < TIMEOUT_SEC
    Application.StatusBar = False

    If Left(txt, 2) <> "OK" Then
        MsgBox "Errore nello script Python:" & vbCrLf & Left(txt, 800), vbCritical
        Exit Sub
    End If

    ' Risposta di Python (indici dell'array p dopo lo Split):
    '  0 OK | 1 n_file | 2 righe_lette | 3 record | 4 rata1 | 5 rata2 | 6 rata3 |
    '  7 tot_lordo | 8 tot_netto | 9 secondi | 10 non_numerici | 11 date_non_valide |
    ' 12 rate_escluse_lordo_non_positivo | 13 anni_corretti | 14 anni_anomali_non_corretti
    Dim p() As String
    p = Split(Split(txt, vbCrLf)(0), "|")

    Dim wbOut As Workbook, esitoPivot As String
    Set wbOut = Workbooks.Open(outXlsx)
    Application.StatusBar = "Creazione tabella pivot..."
    esitoPivot = CreaPivotRate(wbOut)
    Application.StatusBar = False

    Dim msg As String
    msg = "File elaborati: " & N(Campo(p, 1)) & vbCrLf
    msg = msg & "Righe lette: " & N(Campo(p, 2)) & vbCrLf
    msg = msg & "Rate escluse (Lordo vuoto, zero o negativo): " & N(Campo(p, 12)) & vbCrLf
    msg = msg & "Record prodotti (una riga per rata, Lordo > 0): " & N(Campo(p, 3)) & vbCrLf
    msg = msg & "   rata 1: " & N(Campo(p, 4)) & " - rata 2: " & N(Campo(p, 5)) & _
                " - rata 3: " & N(Campo(p, 6)) & vbCrLf & vbCrLf
    msg = msg & "Totale Lordo: " & Format(Val(Campo(p, 7)), "#,##0.00") & vbCrLf
    msg = msg & "Totale Netto: " & Format(Val(Campo(p, 8)), "#,##0.00") & vbCrLf
    If Val(Campo(p, 10)) > 0 Then
        msg = msg & "ATTENZIONE: valori non numerici lasciati vuoti: " & N(Campo(p, 10)) & vbCrLf
    End If
    If Val(Campo(p, 11)) > 0 Then
        msg = msg & "ATTENZIONE: date di decorrenza non interpretabili: " & N(Campo(p, 11)) & vbCrLf
    End If
    If Val(Campo(p, 13)) > 0 Then
        msg = msg & "Anni di pagamento > 2032 corretti (rata 2/3 = anno rata precedente + 1): " & _
              N(Campo(p, 13)) & vbCrLf
    End If
    If Val(Campo(p, 14)) > 0 Then
        msg = msg & "ATTENZIONE: anni di pagamento > 2032 non correggibili: " & N(Campo(p, 14)) & _
              " (vedi foglio Info)" & vbCrLf
    End If
    msg = msg & vbCrLf & esitoPivot & vbCrLf & "Tempo Python: " & Campo(p, 9) & " s"
    MsgBox msg, vbInformation, "Accodamento rate"
End Sub

Sub ReimpostaPercorsoScriptRate()
    On Error Resume Next
    DeleteSetting REG_APP, REG_SEZ, "ScriptPath"
    MsgBox "Percorso dello script dimenticato: verra' richiesto al prossimo avvio.", vbInformation
End Sub

Sub InstallaDipendenzeRate()
    Dim py As String
    py = TrovaPython()
    If py = "" Then Exit Sub
    Shell "cmd.exe /c """"" & py & """ -m pip install -U python-calamine openpyxl xlsxwriter && pause""", vbNormalFocus
End Sub

'------------------------------------------------------------------------------
' Foglio "Pivot" (primo foglio) con una tabella pivot sul foglio "Dati":
'   filtro:   nome file
'   righe:    Anno pagamento
'   colonne:  rata
'   valori:   somma di Lordo, somma di Netto, numero di record
' Poi salva il file. Restituisce una riga per il messaggio finale.
Private Function CreaPivotRate(wb As Workbook) As String
    Dim wsD As Worksheet, wsP As Worksheet, rng As Range, ultima As Long
    Dim pc As PivotCache, pt As PivotTable

    Set wsD = wb.Worksheets("Dati")
    ultima = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    If ultima < 2 Or IsEmpty(wsD.Range("G2").Value) Then
        CreaPivotRate = "Pivot non creata: nessun record nel foglio Dati (vedi foglio Info)."
        Exit Function
    End If
    Set rng = wsD.Range("A1:G" & ultima)

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Pivot").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set wsP = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    wsP.Name = "Pivot"
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, _
        SourceData:="Dati!" & rng.Address(ReferenceStyle:=xlR1C1))
    Set pt = pc.CreatePivotTable(TableDestination:=wsP.Range("A3"), TableName:="PivotRate")

    pt.ManualUpdate = True
    pt.PivotFields("nome file").Orientation = xlPageField
    pt.PivotFields("Anno pagamento").Orientation = xlRowField
    pt.PivotFields("rata").Orientation = xlColumnField
    With pt.AddDataField(pt.PivotFields("Lordo"), "Tot Lordo", xlSum)
        .NumberFormat = "#,##0.00"
    End With
    With pt.AddDataField(pt.PivotFields("Netto"), "Tot Netto", xlSum)
        .NumberFormat = "#,##0.00"
    End With
    With pt.AddDataField(pt.PivotFields("Codice fiscale"), "N. record", xlCount)
        .NumberFormat = "#,##0"
    End With
    pt.RowAxisLayout xlCompactRow
    pt.ManualUpdate = False

    wsP.Range("A1").Value = "Pivot sul foglio Dati (una riga per rata)"
    wsP.Range("A1").Font.Bold = True
    wsP.Columns("A").ColumnWidth = 20
    wsP.Activate
    wsP.Range("A1").Select
    Application.ScreenUpdating = True

    Application.DisplayAlerts = False
    wb.Save
    Application.DisplayAlerts = True
    CreaPivotRate = "Foglio Pivot creato su " & Format(ultima - 1, "#,##0") & " record."
End Function

'------------------------------------------------------------------------------
Private Function ChiediOutput(cartella As String) As String
    Dim proposta As Variant, scelta As Variant, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    proposta = GetSetting(REG_APP, REG_SEZ, "Output", "")
    If LCase(Right(proposta, 4)) = ".csv" Then proposta = Left(proposta, Len(proposta) - 4) & ".xlsx"
    If proposta = "" Then proposta = cartella & "Rate_accodate.xlsx"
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



'------------------------------------------------------------------------------
Private Function N(v As String) As String
    N = Format(Val(v), "#,##0")
End Function

Private Function Campo(p() As String, i As Integer) As String
    If i <= UBound(p) Then Campo = p(i)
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
    bat = tmp & "rate_py.bat": outp = tmp & "rate_py.txt"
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
