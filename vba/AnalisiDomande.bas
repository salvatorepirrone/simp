Attribute VB_Name = "modAnalisiDomande"
'==============================================================================
' AnalisiDomande - domande di pensione moredi: matrice per stato e onere
'                  stimato delle domande non agganciate a pop
'
' Macro:
'   AnalisiDomande                  chiede il file delle domande, il file di
'                                   abbinamento pop/moredi (prodotto da
'                                   AbbinaMorediPop) e nome/posizione
'                                   dell'output, lancia python\analisi_domande.py
'                                   e apre il risultato
'   ReimpostaPercorsoScriptDomande  dimentica il percorso dello script
'
' Output:
'   Matrice                 Sesso | Anno | Mese | Stato | Agganciata | Settore |
'                           Gestione | Fondo | N. domande | Onere 2026 ... 2032
'                           (Anno/Mese della Data Presentazione; Agganciata =
'                           SI/NO; oneri = media x N. domande, solo per le righe
'                           con gli stati sotto e Agganciata = NO)
'   Domande non agganciate  domande con Stato Accolta, Accolta senza emissione
'                           elaborati, Giacente, Richiesta evasa il cui Num
'                           Domanda non compare nel file di abbinamento, con
'                           Onere 2026 ... 2032 = media dell'onere calcolato
'                           (colonne BF:BL del foglio Abbinamento) degli
'                           individui con Anno inizio beneficio (BM) uguale
'                           all'anno della Data Presentazione
'   Medie onere             la tabella delle medie usate
'   Info                    conteggi e controlli
'
' Il file di abbinamento deve essere quello salvato dalla macro AbbinaMorediPop
' (che contiene i valori delle formule BF:BL e BM).
'
' PREREQUISITI:
'   py -m pip install pandas python-calamine openpyxl xlsxwriter
'==============================================================================
Option Explicit

Private Const SCRIPT_NAME As String = "analisi_domande.py"
Private Const PYTHON_EXE_OVERRIDE As String = ""   ' es. "C:\Python312\python.exe"
Private Const SCRIPT_DIR_OVERRIDE As String = ""   ' es. "C:\...\Scripts\"
Private Const TIMEOUT_SEC As Long = 1800
' True = legge i file con il lettore "a basso consumo" di memoria (piu' lento,
' ~2 volte). Utile se il PC ha poca memoria: con False lo script prova prima
' la lettura veloce e passa da solo al basso consumo se la memoria non basta.
Private Const LETTURA_BASSO_CONSUMO As Boolean = False
Private Const REG_APP As String = "SIMP_Pensioni"
Private Const REG_SEZ As String = "AnalisiDomande"

Sub AnalisiDomande()
    Dim domande As String, abbinamento As String, outXlsx As String
    domande = ScegliFile("1/2 - File delle DOMANDE moredi", "File Excel o CSV", _
                         "*.xlsx;*.xlsm;*.xls;*.csv", "Domande")
    If domande = "" Then Exit Sub
    abbinamento = ScegliFile("2/2 - File di ABBINAMENTO pop/moredi (prodotto da AbbinaMorediPop)", _
                             "File Excel", "*.xlsx;*.xlsm", "Abbinamento")
    If abbinamento = "" Then Exit Sub
    outXlsx = ChiediOutput(Left(domande, InStrRev(domande, "\")))
    If outXlsx = "" Then Exit Sub
    If LCase(outXlsx) = LCase(domande) Or LCase(outXlsx) = LCase(abbinamento) Then
        MsgBox "L'output non puo' essere uno dei file di origine.", vbExclamation
        Exit Sub
    End If

    Dim py As String, script As String
    py = TrovaPython()
    If py = "" Then Exit Sub
    script = TrovaScript()
    If script = "" Then Exit Sub

    ' se l'abbinamento e' aperto con modifiche non salvate, Python leggerebbe
    ' i valori dell'ultima versione salvata: meglio avvisare
    Dim wb As Workbook
    For Each wb In Workbooks
        If LCase(wb.FullName) = LCase(outXlsx) Then wb.Close SaveChanges:=False
    Next wb
    For Each wb In Workbooks
        If LCase(wb.FullName) = LCase(abbinamento) And Not wb.Saved Then
            If MsgBox("Il file di abbinamento e' aperto con modifiche non salvate." & vbCrLf & _
                      "Verra' letta l'ultima versione salvata. Continuare?", _
                      vbYesNo + vbExclamation) = vbNo Then Exit Sub
        End If
    Next wb

    Dim tmp As String, logPath As String, errPath As String, batPath As String, f As Integer
    tmp = Environ$("TEMP")
    If Right(tmp, 1) <> "\" Then tmp = tmp & "\"
    logPath = tmp & "analisi_domande.log"
    errPath = tmp & "analisi_domande_err.log"
    batPath = tmp & "analisi_domande.bat"
    On Error Resume Next
    Kill logPath: Kill errPath
    On Error GoTo 0

    f = FreeFile
    Open batPath For Output As #f
    Print #f, "@echo off"
    Print #f, """" & py & """ """ & script & """ """ & domande & """ """ & abbinamento & """ """ & _
              outXlsx & """" & IIf(LETTURA_BASSO_CONSUMO, " --basso-consumo", "") & " 1> """ & logPath & """ 2> """ & errPath & """"
    Print #f, "if %ERRORLEVEL% NEQ 0 type """ & errPath & """ >> """ & logPath & """"
    Close #f

    Shell "cmd.exe /c """ & batPath & """", vbHide

    Dim t0 As Single, txt As String
    t0 = Timer
    Do
        DoEvents
        Application.Wait Now + TimeValue("00:00:01")
        txt = Trim(LeggiTesto(logPath))
        Application.StatusBar = "Analisi delle domande con Python... " & CLng(Timer - t0) & "s"
        If Left(txt, 2) = "OK" Or Left(txt, 6) = "ERRORE" Then Exit Do
    Loop While Timer - t0 < TIMEOUT_SEC
    Application.StatusBar = False

    If Left(txt, 2) <> "OK" Then
        MsgBox "Errore nello script Python:" & vbCrLf & Left(txt, 800), vbCritical
        Exit Sub
    End If

    ' Risposta di Python (indici dell'array p dopo lo Split):
    '  0 OK | 1 domande | 2 righe_matrice | 3 domande_stati_scelti | 4 agganciate |
    '  5 non_agganciate | 6 senza_media | 7..13 totale onere 2026..2032 | 14 secondi
    Dim p() As String, i As Integer, msg As String
    p = Split(Split(txt, vbCrLf)(0), "|")
    Workbooks.Open outXlsx

    msg = "Domande lette: " & N(Campo(p, 1)) & " (righe della matrice: " & N(Campo(p, 2)) & ")" & vbCrLf & vbCrLf
    msg = msg & "Domande Accolta / Accolta senza emissione elaborati / Giacente / Richiesta evasa: " & _
          N(Campo(p, 3)) & vbCrLf
    msg = msg & "   agganciate al file pop/moredi: " & N(Campo(p, 4)) & vbCrLf
    msg = msg & "   NON agganciate: " & N(Campo(p, 5)) & vbCrLf
    If Val(Campo(p, 6)) > 0 Then
        msg = msg & "   ATTENZIONE: senza media (anno di presentazione assente tra gli anni di " & _
              "inizio): " & N(Campo(p, 6)) & " - vedi foglio Info" & vbCrLf
    End If
    msg = msg & vbCrLf & "Onere stimato delle domande non agganciate:" & vbCrLf
    For i = 0 To 6
        msg = msg & "   " & (2026 + i) & ": " & Format(Val(Campo(p, 7 + i)), "#,##0") & vbCrLf
    Next i
    msg = msg & vbCrLf & "Tempo Python: " & Campo(p, 14) & " s"
    MsgBox msg, vbInformation, "Analisi domande"
End Sub

Sub ReimpostaPercorsoScriptDomande()
    On Error Resume Next
    DeleteSetting REG_APP, REG_SEZ, "ScriptPath"
    MsgBox "Percorso dello script dimenticato: verra' richiesto al prossimo avvio.", vbInformation
End Sub

'------------------------------------------------------------------------------
' Finestra di scelta di un file; propone la cartella dell'ultimo scelto.
Private Function ScegliFile(titolo As String, descr As String, filtro As String, chiave As String) As String
    Dim ultimo As String
    ultimo = GetSetting(REG_APP, REG_SEZ, chiave, "")
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = titolo
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add descr, filtro
        .Filters.Add "Tutti i file", "*.*"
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

'------------------------------------------------------------------------------
Private Function ChiediOutput(cartella As String) As String
    Dim proposta As Variant, scelta As Variant, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    proposta = GetSetting(REG_APP, REG_SEZ, "Output", "")
    If LCase(Right(proposta, 4)) = ".csv" Then proposta = Left(proposta, Len(proposta) - 4) & ".xlsx"
    If proposta = "" Then proposta = cartella & "Analisi_domande.xlsx"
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
    bat = tmp & "domande_py.bat": outp = tmp & "domande_py.txt"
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
