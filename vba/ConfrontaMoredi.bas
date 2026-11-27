Attribute VB_Name = "modConfrontaMoredi"
'==============================================================================
' ConfrontaMoredi - confronto tra due file "moredi" (consolidati creati da
'                   OneriQuota100) estratti in date diverse, agganciati per
'                   Num Domanda
'
' Macro:
'   ConfrontaMoredi                 chiede i due file e nome/posizione
'                                   dell'output, lancia python\confronta_moredi.py
'                                   e apre il risultato
'   ReimpostaPercorsoScriptConfronto  dimentica il percorso dello script
'   InstallaDipendenzeConfronto     installa i pacchetti Python necessari
'
' Output, foglio "Confronto" (una riga per Num Domanda, filtri attivi):
'   Num Domanda, Id Univoco, Settore, Fondo, Data Presentazione, Decorrenza Onere,
'   Scadenza Onere, Importo Mensile Pensione, Onere Complessivo
'   (dal secondo file; dal primo se la domanda c'e' solo li'),
'   Onere 2026 primo file, Onere 2026 secondo file,
'   Differenza (secondo - primo), Presenza
' Solo le domande con Onere 2026 > 0 in almeno uno dei due file.
'
' PREREQUISITI:
'   py -m pip install pandas pyarrow python-calamine openpyxl xlsxwriter
'   (xlsxwriter e' facoltativo: senza, l'Excel viene scritto con openpyxl,
'   piu' lentamente ma con gli stessi formati)
'==============================================================================
Option Explicit

Private Const SCRIPT_NAME As String = "confronta_moredi.py"
Private Const PYTHON_EXE_OVERRIDE As String = ""   ' es. "C:\Python312\python.exe"
Private Const SCRIPT_DIR_OVERRIDE As String = ""   ' es. "C:\...\Scripts\"
Private Const ANNO As String = "2026"              ' anno dell'onere confrontato
Private Const TIMEOUT_SEC As Long = 1800
Private Const REG_APP As String = "SIMP_Pensioni"
Private Const REG_SEZ As String = "ConfrontaMoredi"

Sub ConfrontaMoredi()
    Dim f1 As String, f2 As String, outXlsx As String

    f1 = ScegliFile("1/2 - PRIMO file moredi (estrazione meno recente)", "Primo")
    If f1 = "" Then Exit Sub
    f2 = ScegliFile("2/2 - SECONDO file moredi (estrazione piu' recente)", "Secondo")
    If f2 = "" Then Exit Sub
    If LCase(f1) = LCase(f2) Then
        MsgBox "Hai scelto due volte lo stesso file.", vbExclamation
        Exit Sub
    End If
    outXlsx = ChiediOutput(f2)
    If outXlsx = "" Then Exit Sub

    Dim py As String, script As String
    py = TrovaPython()
    If py = "" Then Exit Sub
    script = TrovaScript()
    If script = "" Then Exit Sub

    Dim wb As Workbook
    For Each wb In Workbooks
        If LCase(wb.FullName) = LCase(outXlsx) Then wb.Close SaveChanges:=False
    Next wb

    Dim tmp As String, logPath As String, errPath As String, batPath As String
    tmp = Environ$("TEMP")
    If Right(tmp, 1) <> "\" Then tmp = tmp & "\"
    logPath = tmp & "confronta_moredi.log"
    errPath = tmp & "confronta_moredi_err.log"
    batPath = tmp & "confronta_moredi.bat"
    On Error Resume Next
    Kill logPath: Kill errPath
    On Error GoTo 0

    Dim f As Integer
    f = FreeFile
    Open batPath For Output As #f
    Print #f, "@echo off"
    Print #f, """" & py & """ """ & script & """ """ & f1 & """ """ & f2 & """ """ & _
              outXlsx & """ --anno " & ANNO & " 1> """ & logPath & """ 2> """ & errPath & """"
    Print #f, "if %ERRORLEVEL% NEQ 0 type """ & errPath & """ >> """ & logPath & """"
    Close #f

    Shell "cmd.exe /c """ & batPath & """", vbHide

    Dim t0 As Single, txt As String
    t0 = Timer
    Do
        DoEvents
        Application.Wait Now + TimeValue("00:00:01")
        txt = Trim(LeggiTesto(logPath))
        Application.StatusBar = "Confronto moredi con Python... " & CLng(Timer - t0) & "s"
        If Left(txt, 2) = "OK" Or Left(txt, 6) = "ERRORE" Then Exit Do
    Loop While Timer - t0 < TIMEOUT_SEC
    Application.StatusBar = False

    If Left(txt, 2) <> "OK" Then
        MsgBox "Errore nello script Python:" & vbCrLf & Left(txt, 800), vbCritical
        Exit Sub
    End If

    ' Risposta di Python (indici dell'array p dopo lo Split):
    '  0 OK | 1 righe_1 | 2 righe_2 | 3 entrambi | 4 solo_primo | 5 solo_secondo |
    '  6 righe_output | 7 totale_1 | 8 totale_2 | 9 differenza | 10 secondi
    Dim p() As String
    p = Split(Split(txt, vbCrLf)(0), "|")
    Workbooks.Open outXlsx

    Dim msg As String
    msg = "Primo file: " & NomeFile(f1) & " (" & N(Campo(p, 1)) & " domande)" & vbCrLf
    msg = msg & "Secondo file: " & NomeFile(f2) & " (" & N(Campo(p, 2)) & " domande)" & vbCrLf & vbCrLf
    msg = msg & "Domande con onere " & ANNO & " > 0 in almeno un file: " & N(Campo(p, 6)) & vbCrLf
    msg = msg & "   in entrambi: " & N(Campo(p, 3)) & vbCrLf
    msg = msg & "   solo nel primo: " & N(Campo(p, 4)) & vbCrLf
    msg = msg & "   solo nel secondo: " & N(Campo(p, 5)) & vbCrLf & vbCrLf
    msg = msg & "Onere " & ANNO & " primo file: " & N(Campo(p, 7)) & vbCrLf
    msg = msg & "Onere " & ANNO & " secondo file: " & N(Campo(p, 8)) & vbCrLf
    msg = msg & "Differenza (secondo - primo): " & N(Campo(p, 9)) & vbCrLf & vbCrLf
    msg = msg & "Tempo Python: " & Campo(p, 10) & " s"
    MsgBox msg, vbInformation, "Confronto moredi"
End Sub

Sub InstallaDipendenzeConfronto()
    Dim py As String
    py = TrovaPython()
    If py = "" Then Exit Sub
    Shell "cmd.exe /c """"" & py & """ -m pip install pandas pyarrow python-calamine openpyxl xlsxwriter && pause""", vbNormalFocus
End Sub

Sub ReimpostaPercorsoScriptConfronto()
    On Error Resume Next
    DeleteSetting REG_APP, REG_SEZ, "ScriptPath"
    MsgBox "Percorso dello script dimenticato: verra' richiesto al prossimo avvio.", vbInformation
End Sub

'------------------------------------------------------------------------------
Private Function N(v As String) As String
    N = Format(Val(v), "#,##0")
End Function

Private Function Campo(p() As String, i As Integer) As String
    If i <= UBound(p) Then Campo = p(i)
End Function

Private Function NomeFile(percorso As String) As String
    NomeFile = Mid(percorso, InStrRev(percorso, "\") + 1)
End Function

' Finestra di scelta di un file moredi; propone l'ultimo scelto per la stessa voce.
Private Function ScegliFile(titolo As String, chiave As String) As String
    Dim ultimo As String
    ultimo = GetSetting(REG_APP, REG_SEZ, chiave, "")
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = titolo
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "File moredi", "*.xlsx;*.xls;*.xlsm;*.csv;*.parquet"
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

Private Function ChiediOutput(rif As String) As String
    Dim proposta As Variant, scelta As Variant, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    proposta = GetSetting(REG_APP, REG_SEZ, "Output", "")
    If proposta = "" Then proposta = Left(rif, InStrRev(rif, "\")) & "Confronto_moredi.xlsx"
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
    bat = tmp & "confronta_py.bat": outp = tmp & "confronta_py.txt"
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
