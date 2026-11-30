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
    ' 13 righe_requisito_prima_2026 | 14 righe_senza_data_requisito
    Dim p() As String
    p = Split(Split(txt, vbCrLf)(0), "|")
    Workbooks.Open outXlsx

    Dim msg As String
    msg = "MOREDI: " & N(Campo(p, 1)) & " righe, di cui " & N(Campo(p, 2)) & _
          " con onere " & Replace(ANNI_FILTRO, ",", " o ") & " > 0" & vbCrLf
    msg = msg & "   ID non presenti nella decodifica: " & N(Campo(p, 3)) & vbCrLf
    msg = msg & "   ID con piu' codici fiscali (tenuto il primo): " & N(Campo(p, 4)) & vbCrLf
    msg = msg & "POP: " & N(Campo(p, 5)) & " righe (codici fiscali ripetuti: " & N(Campo(p, 9)) & ")" & vbCrLf & vbCrLf
    msg = msg & "Presenza:" & vbCrLf
    msg = msg & "   Entrambi: " & N(Campo(p, 6)) & vbCrLf
    msg = msg & "   Solo moredi: " & N(Campo(p, 7)) & " (di cui ID non decodificati: " & N(Campo(p, 3)) & ")" & vbCrLf
    msg = msg & "   Solo pop: " & N(Campo(p, 8)) & vbCrLf & vbCrLf
    msg = msg & "Righe nel file: " & N(Campo(p, 10)) & " - tempo Python: " & Campo(p, 11) & " s" & vbCrLf
    msg = msg & "   nel foglio ""Requisito prima del 2026"": " & N(Campo(p, 13)) & vbCrLf
    msg = msg & "   senza data requisito (nascita non determinabile): " & N(Campo(p, 14)) & vbCrLf & vbCrLf
    ' MsgBox mostra al massimo ~1000 caratteri: il dettaglio dei fogli puo' essere lungo
    msg = msg & "Dettaglio: " & Left(Campo(p, 12), 900 - Len(msg))
    MsgBox msg, vbInformation, "Abbinamento moredi / pop"
End Sub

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
