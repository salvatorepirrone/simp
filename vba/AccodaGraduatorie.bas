Attribute VB_Name = "modAccodaGraduatorie"
'==============================================================================
' AccodaGraduatorie - accodamento dei fogli "Graduatoria aaaa" e calcolo degli
'                     oneri per anno
'
' Macro:
'   AccodaGraduatorie                  chiede i file di origine (anche piu' di
'                                      uno), dove salvare il CSV e dove salvare
'                                      l'Excel, lancia python\accoda_graduatorie.py
'                                      e apre l'Excel
'   ReimpostaPercorsoScriptGraduatorie dimentica il percorso dello script
'
' Si leggono solo i fogli "Graduatoria aaaa" (2022 ... 2026, per il 2026 anche
' con lo scrutinio: "Graduatoria 2026 1°", ...), colonne CODICE SEDE ...
' DECORRENZA, SCADENZA INDENNITA', STATO DOMANDA, ONERE.
'
' Output:
'   CSV    tutti i record accodati (file, foglio, graduatoria, scrutinio + le
'          colonne del foglio) e a seguire: Mesi fruizione (dal mese di
'          decorrenza al mese di scadenza escluso), Onere mensile (ONERE / mesi),
'          Mesi 2022 ... 2026, Onere 2022 ... 2026, Mesi/Onere altri anni;
'          poi la DECORRENZA CORRETTA e gli oneri corretti: CF della graduatoria
'          -> foglio "decodifica precoci" -> Id Univoco -> foglio "Domande di
'          prestazione"; si usano solo le domande accolte o giacenti (la prima
'          accolta per data, in assenza la prima giacente): la maggiore tra la
'          decorrenza e il primo giorno del mese successivo alla Data
'          Presentazione; nessuna domanda accolta o giacente: 01/01/2027.
'          Mesi corretti = dalla decorrenza corretta alla scadenza (invariata);
'          Onere corretto AAAA = onere mensile x mesi corretti AAAA
'   Excel  Matrice: Anno decorrenza | Anno fine | Anno onere | Categoria |
'          Tipo attivita' gravosa | Tipologia | Graduatoria | Stato domanda |
'          Importo | Importo corretto | Numero | Numero corretto;
'          Pivot (creato dalla macro, primo foglio) sulla matrice;
'          Info: controlli e totali
'
' PREREQUISITI:
'   py -m pip install pandas python-calamine openpyxl xlsxwriter
'==============================================================================
Option Explicit

Private Const SCRIPT_NAME As String = "accoda_graduatorie.py"
Private Const PYTHON_EXE_OVERRIDE As String = ""   ' es. "C:\Python312\python.exe"
Private Const SCRIPT_DIR_OVERRIDE As String = ""   ' es. "C:\...\Scripts\"
Private Const TIMEOUT_SEC As Long = 1800
Private Const REG_APP As String = "SIMP_Pensioni"
Private Const REG_SEZ As String = "AccodaGraduatorie"

Sub AccodaGraduatorie()
    ' file di origine (selezione multipla)
    Dim files As Collection, i As Long, ultimo As String, cartella As String
    Set files = New Collection
    ultimo = GetSetting(REG_APP, REG_SEZ, "CartellaOrigine", "")
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "File con i fogli Graduatoria (Ctrl o Maiusc per sceglierne piu' di uno)"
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
    cartella = Left(files(1), InStrRev(files(1), "\"))
    SaveSetting REG_APP, REG_SEZ, "CartellaOrigine", cartella

    ' dove salvare il CSV e l'Excel
    Dim outCsv As String, outXlsx As String
    outCsv = ChiediFile(cartella, "OutputCsv", "Graduatorie_dati.csv", ".csv", _
                        "File CSV (*.csv), *.csv", "1/2 - Dove salvare il CSV con tutti i record")
    If outCsv = "" Then Exit Sub
    outXlsx = ChiediFile(cartella, "OutputXlsx", "Graduatorie_matrice.xlsx", ".xlsx", _
                         "Cartella di lavoro Excel (*.xlsx), *.xlsx", "2/2 - Dove salvare l'Excel con la matrice")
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
        If LCase(wb.FullName) = LCase(outXlsx) Or LCase(wb.FullName) = LCase(outCsv) Then
            wb.Close SaveChanges:=False
        End If
    Next wb

    Dim tmp As String, elenco As String, logPath As String, errPath As String, batPath As String
    Dim f As Integer
    tmp = Environ$("TEMP")
    If Right(tmp, 1) <> "\" Then tmp = tmp & "\"
    elenco = tmp & "accoda_graduatorie_elenco.txt"
    logPath = tmp & "accoda_graduatorie.log"
    errPath = tmp & "accoda_graduatorie_err.log"
    batPath = tmp & "accoda_graduatorie.bat"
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
    Print #f, """" & py & """ """ & script & """ """ & elenco & """ """ & outCsv & """ """ & _
              outXlsx & """ 1> """ & logPath & """ 2> """ & errPath & """"
    Print #f, "if %ERRORLEVEL% NEQ 0 type """ & errPath & """ >> """ & logPath & """"
    Close #f

    Shell "cmd.exe /c """ & batPath & """", vbHide

    Dim t0 As Single, txt As String
    t0 = Timer
    Do
        DoEvents
        Application.Wait Now + TimeValue("00:00:01")
        txt = Trim(LeggiTesto(logPath))
        Application.StatusBar = "Accodamento graduatorie con Python... " & CLng(Timer - t0) & "s"
        If Left(txt, 2) = "OK" Or Left(txt, 6) = "ERRORE" Then Exit Do
    Loop While Timer - t0 < TIMEOUT_SEC
    Application.StatusBar = False

    If Left(txt, 2) <> "OK" Then
        MsgBox "Errore nello script Python:" & vbCrLf & Left(txt, 800), vbCritical
        Exit Sub
    End If

    ' Risposta di Python (indici dell'array p dopo lo Split):
    '  0 OK | 1 n_file | 2 n_fogli | 3 n_domande | 4 righe_matrice | 5 tot_onere |
    '  6 tot_ripartito_2022_2026 | 7 tot_altri_anni | 8 domande_mesi_zero |
    '  9 date_non_valide | 10 onere_non_numerico | 11 secondi | 12 domande_trovate |
    ' 13 domande_non_trovate | 14 tot_onere_corretto | 15 piu_domande
    Dim p() As String, msg As String
    p = Split(Split(txt, vbCrLf)(0), "|")
    Dim wbOut As Workbook, esitoPivot As String
    Set wbOut = Workbooks.Open(outXlsx)
    Application.StatusBar = "Creazione tabella pivot..."
    esitoPivot = CreaPivotMatrice(wbOut)
    Application.StatusBar = False

    msg = "File elaborati: " & N(Campo(p, 1)) & " - fogli Graduatoria letti: " & N(Campo(p, 2)) & vbCrLf
    msg = msg & "Domande accodate: " & N(Campo(p, 3)) & vbCrLf & vbCrLf
    msg = msg & "Totale ONERE: " & Format(Val(Campo(p, 5)), "#,##0.00") & vbCrLf
    msg = msg & "   ripartito negli anni 2022-2026: " & Format(Val(Campo(p, 6)), "#,##0.00") & vbCrLf
    msg = msg & "   ripartito in anni fuori dal periodo: " & Format(Val(Campo(p, 7)), "#,##0.00") & vbCrLf
    msg = msg & "Domande con 0 mesi di fruizione (scadenza non successiva alla decorrenza): " & _
          N(Campo(p, 8)) & vbCrLf
    If Val(Campo(p, 9)) > 0 Then
        msg = msg & "ATTENZIONE: date non interpretabili: " & N(Campo(p, 9)) & vbCrLf
    End If
    If Val(Campo(p, 10)) > 0 Then
        msg = msg & "ATTENZIONE: ONERE non numerico (considerato 0): " & N(Campo(p, 10)) & vbCrLf
    End If
    msg = msg & vbCrLf & "Decorrenza corretta (domande di prestazione accolte o giacenti):" & vbCrLf
    msg = msg & "   domanda trovata: " & N(Campo(p, 12)) & _
          IIf(Val(Campo(p, 15)) > 0, " (di cui con piu' domande: " & N(Campo(p, 15)) & ")", "") & vbCrLf
    msg = msg & "   non trovata (decorrenza 01/01/2027): " & N(Campo(p, 13)) & vbCrLf
    msg = msg & "   onere corretto 2022-2026: " & Format(Val(Campo(p, 14)), "#,##0.00") & vbCrLf
    msg = msg & vbCrLf & "Righe della matrice: " & N(Campo(p, 4)) & " - " & esitoPivot & vbCrLf
    msg = msg & "CSV: " & outCsv & vbCrLf & "Tempo Python: " & Campo(p, 11) & " s"
    MsgBox msg, vbInformation, "Accodamento graduatorie"
End Sub

'------------------------------------------------------------------------------
' Foglio "Pivot" (primo foglio) con una tabella pivot sul foglio "Matrice":
'   filtri:  Graduatoria, Categoria, Tipo attivita' gravosa, Tipologia,
'            Stato domanda, Anno decorrenza
'   righe:   Anno onere
'   valori:  somma di Importo, Importo corretto, Numero, Numero corretto
' Il layout si puo' poi cambiare trascinando i campi. Il file viene salvato.
Private Function CreaPivotMatrice(wb As Workbook) As String
    Dim wsM As Worksheet, wsP As Worksheet, rng As Range, ultima As Long, ultCol As Long
    Dim pc As PivotCache, pt As PivotTable, nome As Variant

    Set wsM = wb.Worksheets("Matrice")
    ultima = wsM.Cells(wsM.Rows.Count, "I").End(xlUp).Row     ' colonna Importo
    If ultima < 2 Then
        CreaPivotMatrice = "pivot non creata (matrice vuota)"
        Exit Function
    End If
    ultCol = wsM.Cells(1, wsM.Columns.Count).End(xlToLeft).Column
    Set rng = wsM.Range(wsM.Cells(1, 1), wsM.Cells(ultima, ultCol))

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Pivot").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set wsP = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    wsP.Name = "Pivot"
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, _
        SourceData:="Matrice!" & rng.Address(ReferenceStyle:=xlR1C1))
    Set pt = pc.CreatePivotTable(TableDestination:=wsP.Range("A3"), TableName:="PivotGraduatorie")

    pt.ManualUpdate = True
    For Each nome In Array("Graduatoria", "Categoria", "Tipo attivita' gravosa", "Tipologia", _
                           "Stato domanda", "Anno decorrenza")
        pt.PivotFields(nome).Orientation = xlPageField
    Next nome
    pt.PivotFields("Anno onere").Orientation = xlRowField
    With pt.AddDataField(pt.PivotFields("Importo"), "Tot Importo", xlSum)
        .NumberFormat = "#,##0.00"
    End With
    With pt.AddDataField(pt.PivotFields("Importo corretto"), "Tot Importo corretto", xlSum)
        .NumberFormat = "#,##0.00"
    End With
    With pt.AddDataField(pt.PivotFields("Numero"), "Tot Numero", xlSum)
        .NumberFormat = "#,##0"
    End With
    With pt.AddDataField(pt.PivotFields("Numero corretto"), "Tot Numero corretto", xlSum)
        .NumberFormat = "#,##0"
    End With
    pt.RowAxisLayout xlCompactRow
    pt.ManualUpdate = False

    wsP.Range("A1").Value = "Pivot sul foglio Matrice (graduatorie)"
    wsP.Range("A1").Font.Bold = True
    wsP.Columns("A:E").ColumnWidth = 20
    wsP.Activate
    wsP.Range("A1").Select
    Application.ScreenUpdating = True

    Application.DisplayAlerts = False
    wb.Save
    Application.DisplayAlerts = True
    CreaPivotMatrice = "foglio Pivot creato"
End Function

Sub ReimpostaPercorsoScriptGraduatorie()
    On Error Resume Next
    DeleteSetting REG_APP, REG_SEZ, "ScriptPath"
    MsgBox "Percorso dello script dimenticato: verra' richiesto al prossimo avvio.", vbInformation
End Sub

'------------------------------------------------------------------------------
Private Function ChiediFile(cartella As String, chiave As String, nomeProposto As String, _
                            ext As String, filtro As String, titolo As String) As String
    Dim proposta As Variant, scelta As Variant, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    proposta = GetSetting(REG_APP, REG_SEZ, chiave, "")
    If proposta = "" Then proposta = cartella & nomeProposto
    Do
        scelta = Application.GetSaveAsFilename(InitialFileName:=proposta, _
            FileFilter:=filtro, Title:=titolo)
        If VarType(scelta) = vbBoolean Then Exit Function   ' Annulla
        If LCase(Right(scelta, Len(ext))) <> ext Then scelta = scelta & ext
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
    SaveSetting REG_APP, REG_SEZ, chiave, CStr(scelta)
    ChiediFile = CStr(scelta)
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
    bat = tmp & "grad_py.bat": outp = tmp & "grad_py.txt"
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
