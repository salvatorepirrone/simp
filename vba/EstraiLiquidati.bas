Attribute VB_Name = "modEstraiLiquidati"
'==============================================================================
' EstraiLiquidati - strumento di VERIFICA per AccodaTable1
'
' Macro:
'   EstraiLiquidati                 chiede i file di origine (selezione
'                                   multipla) e nome/posizione del file Excel,
'                                   lancia python\estrai_liquidati.py, apre il
'                                   risultato e crea la pivot
'   ReimpostaPercorsoScriptEstrai   dimentica il percorso dello script
'
' Riversa in un foglio Excel ("Dati") tutti i record dei fogli table1_x con
' IMP_LIQUIDATO > 0, SENZA depurazione dai duplicati e senza aggregare:
'   file_origine | foglio | riga | colonne di table1_x tranne IMP_IMPOSTA |
'   IMP_LIQUIDATO (numero) | anno_cessz (= primi 4 caratteri di DT_CESSZ)
' Colonna occorrenza: 1, 2, 3, ... per le righe con lo stesso CODINDIVID,
' file, ANNO e MESE (ordine dei fogli e delle righe).
' Poi crea il foglio "Pivot" (filtri file_origine, anno_cessz, occorrenza; righe ANNO >
' MESE, valori somma di IMP_LIQUIDATO e numero di record). Foglio "Info" con
' i totali per file. Oltre 1.048.575 record i dati vanno in <output>.csv.
' Lo script e' indipendente da accoda_table1.py: i totali del messaggio
' finale servono a controllare quelli della matrice.
'
' PREREQUISITI:
'   py -m pip install python-calamine xlsxwriter openpyxl
'==============================================================================
Option Explicit

Private Const SCRIPT_NAME As String = "estrai_liquidati.py"
Private Const PYTHON_EXE_OVERRIDE As String = ""   ' es. "C:\Python312\python.exe"
Private Const SCRIPT_DIR_OVERRIDE As String = ""   ' es. "C:\...\Scripts\"
Private Const TIMEOUT_SEC As Long = 3600
Private Const REG_APP As String = "SIMP_Pensioni"
Private Const REG_SEZ As String = "EstraiLiquidati"

Sub EstraiLiquidati()
    ' file di origine (selezione multipla)
    Dim files As Collection, i As Long, ultimo As String
    Set files = New Collection
    ultimo = GetSetting(REG_APP, REG_SEZ, "CartellaOrigine", "")
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "File di origine (Ctrl o Maiusc per sceglierne piu' di uno)"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "File Excel", "*.xlsx;*.xlsm;*.xlsb;*.xls"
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
    elenco = tmp & "estrai_liquidati_elenco.txt"
    logPath = tmp & "estrai_liquidati.log"
    errPath = tmp & "estrai_liquidati_err.log"
    batPath = tmp & "estrai_liquidati.bat"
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
        Application.StatusBar = "Estrazione record con IMP_LIQUIDATO > 0... " & CLng(Timer - t0) & "s"
        If Left(txt, 2) = "OK" Or Left(txt, 6) = "ERRORE" Then
            ' attende che siano scritte anche le righe per file
            Application.Wait Now + TimeValue("00:00:01")
            txt = Trim(LeggiTesto(logPath))
            Exit Do
        End If
    Loop While Timer - t0 < TIMEOUT_SEC
    Application.StatusBar = False

    If Left(txt, 2) <> "OK" Then
        MsgBox "Errore nello script Python:" & vbCrLf & Left(txt, 800), vbCritical
        Exit Sub
    End If

    ' prima riga:  OK|n_file|letti|estratti|totale|non_numerici|secondi
    ' righe dopo:  FILE|nome|fogli|letti|estratti|totale|non_numerici|lettore
    Dim righe() As String, p() As String, q() As String, msg As String
    righe = Split(txt, vbCrLf)
    p = Split(righe(0), "|")

    Dim wbOut As Workbook, esitoPivot As String
    Set wbOut = Workbooks.Open(outXlsx)
    Application.StatusBar = "Creazione tabella pivot..."
    esitoPivot = CreaPivotDati(wbOut)
    Application.StatusBar = False

    msg = "Record letti (fogli table1_x): " & N(Campo(p, 2)) & vbCrLf
    msg = msg & "Record con IMP_LIQUIDATO > 0 estratti: " & N(Campo(p, 3)) & vbCrLf
    msg = msg & "Totale IMP_LIQUIDATO estratto: " & Format(Val(Campo(p, 4)), "#,##0.00") & vbCrLf
    If Val(Campo(p, 5)) > 0 Then
        msg = msg & "ATTENZIONE: valori di IMP_LIQUIDATO non numerici (esclusi): " & N(Campo(p, 5)) & vbCrLf
    End If
    msg = msg & "(nessuna depurazione dai duplicati)" & vbCrLf & vbCrLf & "Per file:" & vbCrLf
    For i = 1 To UBound(righe)
        If Left(righe(i), 5) = "FILE|" And Len(msg) < 850 Then
            q = Split(righe(i), "|")
            msg = msg & "  " & Campo(q, 1) & ": letti " & N(Campo(q, 3)) & ", estratti " & _
                  N(Campo(q, 4)) & ", totale " & Format(Val(Campo(q, 5)), "#,##0.00") & vbCrLf
        End If
    Next i
    msg = msg & vbCrLf & esitoPivot & vbCrLf & "Tempo Python: " & Campo(p, 6) & " s"
    MsgBox msg, vbInformation, "Verifica IMP_LIQUIDATO > 0"
End Sub

Sub ReimpostaPercorsoScriptEstrai()
    On Error Resume Next
    DeleteSetting REG_APP, REG_SEZ, "ScriptPath"
    MsgBox "Percorso dello script dimenticato: verra' richiesto al prossimo avvio.", vbInformation
End Sub

'------------------------------------------------------------------------------
Private Function ChiediOutput(cartella As String) As String
    Dim proposta As Variant, scelta As Variant, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    proposta = GetSetting(REG_APP, REG_SEZ, "Output", "")
    If LCase(Right(proposta, 4)) = ".csv" Then proposta = Left(proposta, Len(proposta) - 4) & ".xlsx"
    If proposta = "" Then proposta = cartella & "Liquidati_maggiori_di_zero.xlsx"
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
' Foglio "Pivot" (primo foglio) con una tabella pivot sul foglio "Dati":
'   filtri:  file_origine, anno_cessz, occorrenza (1 = esclude i duplicati)
'   righe:   ANNO > MESE (mesi compressi, si aprono con +)
'   valori:  somma di IMP_LIQUIDATO, numero di record (= beneficiari: tutti
'            i record di "Dati" hanno IMP_LIQUIDATO > 0)
' Poi salva il file. Restituisce una riga per il messaggio finale.
Private Function CreaPivotDati(wb As Workbook) As String
    Dim wsD As Worksheet, wsP As Worksheet, rng As Range, ultima As Long, ultCol As Long
    Dim pc As PivotCache, pt As PivotTable, nome As Variant

    Set wsD = wb.Worksheets("Dati")
    ultima = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    If ultima < 2 Or Not IsNumeric(wsD.Range("C2").Value) Or IsEmpty(wsD.Range("C2").Value) Then
        CreaPivotDati = "Pivot non creata: nessun record nel foglio Dati (vedi foglio Info)."
        Exit Function
    End If
    ultCol = wsD.Cells(1, wsD.Columns.Count).End(xlToLeft).Column
    Set rng = wsD.Range(wsD.Cells(1, 1), wsD.Cells(ultima, ultCol))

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
    Set pt = pc.CreatePivotTable(TableDestination:=wsP.Range("A3"), TableName:="PivotLiquidati")

    pt.ManualUpdate = True
    For Each nome In Array("file_origine", "anno_cessz", "occorrenza")
        pt.PivotFields(nome).Orientation = xlPageField
    Next nome
    With pt.PivotFields("ANNO")
        .Orientation = xlRowField
        .Position = 1
    End With
    With pt.PivotFields("MESE")
        .Orientation = xlRowField
        .Position = 2
    End With
    With pt.AddDataField(pt.PivotFields("IMP_LIQUIDATO"), "Tot IMP_LIQUIDATO", xlSum)
        .NumberFormat = "#,##0.00"
    End With
    With pt.AddDataField(pt.PivotFields("IMP_LIQUIDATO"), "N. record", xlCount)
        .NumberFormat = "#,##0"
    End With
    pt.RowAxisLayout xlCompactRow
    pt.ManualUpdate = False

    On Error Resume Next
    pt.PivotFields("ANNO").ShowDetail = False   ' mesi compressi
    On Error GoTo 0

    wsP.Range("A1").Value = "Pivot sul foglio Dati: record con IMP_LIQUIDATO > 0, senza depurazione dai duplicati"
    wsP.Range("A1").Font.Bold = True
    wsP.Columns("A:D").ColumnWidth = 20
    wsP.Activate
    wsP.Range("A1").Select
    Application.ScreenUpdating = True

    Application.DisplayAlerts = False
    wb.Save
    Application.DisplayAlerts = True
    CreaPivotDati = "Foglio Pivot creato su " & Format(ultima - 1, "#,##0") & " record."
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
    bat = tmp & "estrai_py.bat": outp = tmp & "estrai_py.txt"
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
