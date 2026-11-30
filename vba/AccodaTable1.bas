Attribute VB_Name = "modAccodaTable1"
'==============================================================================
' AccodaTable1 - statistica cumulativa dei fogli table1_x di piu' file
'
' Macro:
'   AccodaTable1                    chiede i file di origine (selezione
'                                   multipla) e nome/posizione dell'output,
'                                   lancia python\accoda_table1.py e apre il
'                                   risultato
'   ReimpostaPercorsoScriptAccoda   dimentica il percorso dello script
'   InstallaDipendenzeAccoda        installa i pacchetti Python necessari
'
' Ogni file di origine ha i fogli table1_1 ... table1_n (colonne ANNO, MESE,
' CODINDIVID, MATRICOLA, Q1, Q2, Q3, TC, TL, TD, DT_CESSZ, IMP_LIQUIDATO,
' IMP_IMPOSTA) e un foglio table2_1 uguale in tutti i file.
'
' Output:
'   table1  matrice aggregata: file_origine | anno | mese | imp_liquidato |
'           imp_imposta | anno_cessz | n_record | beneficiari (una riga per
'           combinazione file / anno / mese / anno di cessazione; importi
'           sommati; n_record = record dopo la depurazione dai duplicati,
'           beneficiari = quelli con IMP_LIQUIDATO > 0). L'elenco completo dei
'           record non entra in un foglio Excel: con CREA_DETTAGLIO = True
'           viene scritto a parte in CSV/Parquet.
'   table2  table2_1 del primo file (si verifica che sia uguale negli altri)
'   Info    per ogni file: fogli letti, record letti, duplicati scartati,
'           record depurati, beneficiari, totali, confronto table2_1
'   Duplicati  NON nel file Excel: tutte le righe dei CODINDIVID ripetuti
'           nello stesso file (TENUTA/SCARTATA) vanno nel CSV
'           <output>_duplicati.csv (separatore ';', decimali ',')
'   Pivot   (creato dalla macro, primo foglio) tabella pivot su table1:
'           filtri file_origine e anno_cessz, righe anno > mese, valori
'           imp_liquidato, imp_imposta, n_record, beneficiari
' Duplicati: stesso CODINDIVID nello stesso file; si tiene la prima riga
' nell'ordine dei fogli table1_1, table1_2, ... e delle righe.
'
' PREREQUISITI:
'   py -m pip install pandas pyarrow python-calamine openpyxl xlsxwriter
'==============================================================================
Option Explicit

Private Const SCRIPT_NAME As String = "accoda_table1.py"
Private Const PYTHON_EXE_OVERRIDE As String = ""   ' es. "C:\Python312\python.exe"
Private Const SCRIPT_DIR_OVERRIDE As String = ""   ' es. "C:\...\Scripts\"
' True = scrive anche tutti i record accodati in <output>_dettaglio.csv/.parquet
Private Const CREA_DETTAGLIO As Boolean = False
Private Const TIMEOUT_SEC As Long = 3600
Private Const REG_APP As String = "SIMP_Pensioni"
Private Const REG_SEZ As String = "AccodaTable1"

Sub AccodaTable1()
    ' a) scelta dei file di origine (selezione multipla)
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

    ' b) nome e posizione dell'output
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

    ' elenco dei file in un file di testo (niente limite di lunghezza del comando)
    Dim tmp As String, elenco As String, logPath As String, errPath As String, batPath As String
    Dim f As Integer
    tmp = Environ$("TEMP")
    If Right(tmp, 1) <> "\" Then tmp = tmp & "\"
    elenco = tmp & "accoda_table1_elenco.txt"
    logPath = tmp & "accoda_table1.log"
    errPath = tmp & "accoda_table1_err.log"
    batPath = tmp & "accoda_table1.bat"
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
              IIf(CREA_DETTAGLIO, " --dettaglio", "") & _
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
        Application.StatusBar = "Accodamento di " & files.Count & " file con Python... " & CLng(Timer - t0) & "s"
        If Left(txt, 2) = "OK" Or Left(txt, 6) = "ERRORE" Then Exit Do
    Loop While Timer - t0 < TIMEOUT_SEC
    Application.StatusBar = False

    If Left(txt, 2) <> "OK" Then
        MsgBox "Errore nello script Python:" & vbCrLf & Left(txt, 800), vbCritical
        Exit Sub
    End If

    ' Risposta di Python (indici dell'array p dopo lo Split):
    '  0 OK | 1 n_file | 2 n_fogli | 3 n_record | 4 righe_matrice |
    '  5 table2_uguali | 6 secondi | 7 tot_liquidato | 8 tot_imposta |
    '  9 record_anno_non_numerico | 10 n_letti | 11 n_scartati |
    ' 12 n_beneficiari | 13 n_scartati_con_importi_diversi | 14 csv_duplicati
    Dim p() As String
    p = Split(Split(txt, vbCrLf)(0), "|")
    Dim wbOut As Workbook
    Set wbOut = Workbooks.Open(outXlsx)
    Application.StatusBar = "Creazione tabella pivot..."
    CreaPivotTable1 wbOut
    Application.StatusBar = False

    Dim msg As String
    msg = "File elaborati: " & N(Campo(p, 1)) & " (fogli table1_x: " & N(Campo(p, 2)) & ")" & vbCrLf
    msg = msg & "Record letti: " & N(Campo(p, 10)) & vbCrLf
    msg = msg & "Duplicati scartati (stesso CODINDIVID nello stesso file): " & N(Campo(p, 11))
    If Val(Campo(p, 13)) > 0 Then
        msg = msg & vbCrLf & "   ATTENZIONE: di cui con importi diversi dalla riga tenuta: " & N(Campo(p, 13))
    End If
    msg = msg & vbCrLf
    If Campo(p, 14) <> "" Then
        msg = msg & "   righe dei duplicati nel file: " & Mid(Campo(p, 14), InStrRev(Campo(p, 14), "\") + 1) & vbCrLf
    End If
    msg = msg & "Record dopo la depurazione: " & N(Campo(p, 3)) & vbCrLf
    msg = msg & "Beneficiari (IMP_LIQUIDATO > 0): " & N(Campo(p, 12)) & vbCrLf
    msg = msg & "Righe della matrice table1: " & N(Campo(p, 4)) & vbCrLf & vbCrLf
    msg = msg & "Totale IMP_LIQUIDATO: " & N(Campo(p, 7)) & vbCrLf
    msg = msg & "Totale IMP_IMPOSTA: " & N(Campo(p, 8)) & vbCrLf
    If Val(Campo(p, 9)) > 0 Then
        msg = msg & "ATTENZIONE: record con ANNO non numerico: " & N(Campo(p, 9)) & vbCrLf
    End If
    msg = msg & vbCrLf
    If Campo(p, 5) = "SI" Then
        msg = msg & "table2_1 e' uguale in tutti i file." & vbCrLf
    Else
        msg = msg & "ATTENZIONE: table2_1 NON e' uguale in tutti i file: vedi il foglio Info " & _
                    "(nel foglio table2 c'e' quella del primo file)." & vbCrLf
    End If
    msg = msg & vbCrLf & "Tempo Python: " & Campo(p, 6) & " s"
    If CREA_DETTAGLIO Then
        msg = msg & vbCrLf & "Dettaglio dei record: " & Left(outXlsx, Len(outXlsx) - 5) & "_dettaglio.csv"
    End If
    MsgBox msg, IIf(Campo(p, 5) = "SI", vbInformation, vbExclamation), "Accodamento table1"
End Sub

'------------------------------------------------------------------------------
' Foglio "Pivot" (primo foglio del file) con una tabella pivot su table1:
'   filtri:  file_origine, anno_cessz
'   righe:   anno > mese (mesi compressi, si aprono con +)
'   valori:  somma di imp_liquidato, imp_imposta, n_record, beneficiari
' Il layout si puo' poi cambiare trascinando i campi. Il file viene salvato.
Private Sub CreaPivotTable1(wb As Workbook)
    Dim wsM As Worksheet, wsP As Worksheet, rng As Range
    Dim pc As PivotCache, pt As PivotTable, nome As Variant

    Set wsM = wb.Worksheets("table1")
    If wsM.Range("A1").Value <> "file_origine" Then Exit Sub
    Set rng = wsM.Range("A1").CurrentRegion
    If rng.Rows.Count < 2 Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Pivot").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set wsP = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    wsP.Name = "Pivot"
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, _
        SourceData:="table1!" & rng.Address(ReferenceStyle:=xlR1C1))
    Set pt = pc.CreatePivotTable(TableDestination:=wsP.Range("A3"), TableName:="PivotTable1")

    pt.ManualUpdate = True
    For Each nome In Array("file_origine", "anno_cessz")
        pt.PivotFields(nome).Orientation = xlPageField
    Next nome
    With pt.PivotFields("anno")
        .Orientation = xlRowField
        .Position = 1
    End With
    With pt.PivotFields("mese")
        .Orientation = xlRowField
        .Position = 2
    End With
    With pt.AddDataField(pt.PivotFields("imp_liquidato"), "Tot imp_liquidato", xlSum)
        .NumberFormat = "#,##0"
    End With
    With pt.AddDataField(pt.PivotFields("imp_imposta"), "Tot imp_imposta", xlSum)
        .NumberFormat = "#,##0"
    End With
    With pt.AddDataField(pt.PivotFields("n_record"), "Tot record", xlSum)
        .NumberFormat = "#,##0"
    End With
    With pt.AddDataField(pt.PivotFields("beneficiari"), "Tot beneficiari", xlSum)
        .NumberFormat = "#,##0"
    End With
    pt.RowAxisLayout xlCompactRow
    pt.ManualUpdate = False

    On Error Resume Next
    pt.PivotFields("anno").ShowDetail = False   ' mesi compressi
    On Error GoTo 0

    wsP.Range("A1").Value = "Pivot sul foglio table1 (record depurati dai duplicati)"
    wsP.Range("A1").Font.Bold = True
    wsP.Columns("A:F").ColumnWidth = 18
    wsP.Activate
    wsP.Range("A1").Select
    Application.ScreenUpdating = True

    Application.DisplayAlerts = False
    wb.Save
    Application.DisplayAlerts = True
End Sub

Sub ReimpostaPercorsoScriptAccoda()
    On Error Resume Next
    DeleteSetting REG_APP, REG_SEZ, "ScriptPath"
    MsgBox "Percorso dello script dimenticato: verra' richiesto al prossimo avvio.", vbInformation
End Sub

Sub InstallaDipendenzeAccoda()
    Dim py As String
    py = TrovaPython()
    If py = "" Then Exit Sub
    Shell "cmd.exe /c """"" & py & """ -m pip install -U pandas pyarrow python-calamine openpyxl xlsxwriter && pause""", vbNormalFocus
End Sub

'------------------------------------------------------------------------------
Private Function N(v As String) As String
    N = Format(Val(v), "#,##0")
End Function

Private Function Campo(p() As String, i As Integer) As String
    If i <= UBound(p) Then Campo = p(i)
End Function

Private Function ChiediOutput(cartella As String) As String
    Dim proposta As Variant, scelta As Variant, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    proposta = GetSetting(REG_APP, REG_SEZ, "Output", "")
    If proposta = "" Then proposta = cartella & "Statistica_table1.xlsx"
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
    bat = tmp & "accoda_py.bat": outp = tmp & "accoda_py.txt"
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
