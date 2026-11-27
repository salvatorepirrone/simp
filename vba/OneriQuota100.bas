Attribute VB_Name = "OneriQuota100"
'==============================================================================
' OneriQuota100 - riepilogo cumulativo dei file
'                 "Pensioni_QuotaCento_Dettaglio_Oneri_*.xls"
'
' Macro:
'   ElaboraOneriQuota100    chiede la cartella con i file e nome/posizione
'                           del file di output, lancia python\oneri_quota100.py
'                           e apre il risultato (la stessa macro serve per
'                           piu' monitoraggi: basta dare un nome diverso)
'   ElaboraOneriQuota100_Ricostruisci   come sopra ma rilegge tutti i file
'                           ignorando la cache
'   InstallaDipendenzeOneri installa i pacchetti Python necessari
'
' Output: Riepilogo_Oneri_Quota100.xlsx con i fogli
'   Matrice    (scritto da Python) File x Anno/Mese domanda x Sesso x Settore
'              x Stato x Decorrenza, con N Domande e oneri sommati
'   Duplicati  (scritto da Python) righe duplicate tra file, TENUTA/SCARTATA
'   Pivot      (creato qui da CreaPivot) tabella pivot basata su Matrice
'
' Il lavoro pesante (lettura dei .xls, deduplica, aggregazioni) e' tutto in
' Python: Excel non apre MAI i file sorgente. Le esecuzioni successive alla
' prima rileggono solo i file nuovi/modificati (cache in
' <cartella>\_cache_oneri\), quindi restano rapide anche con molti file.
'
' PREREQUISITI:
'   py -m pip install pandas pyarrow python-calamine openpyxl
'   oneri_quota100.py nella stessa cartella del workbook oppure in
'   SCRIPT_DIR_OVERRIDE
'==============================================================================
Option Explicit

Private Const SCRIPT_NAME As String = "oneri_quota100.py"
Private Const OUTPUT_NAME As String = "Riepilogo_Oneri_Quota100.xlsx"  ' nome proposto la prima volta
Private Const PYTHON_EXE_OVERRIDE As String = ""   ' es. "C:\Python312\python.exe"
Private Const SCRIPT_DIR_OVERRIDE As String = ""   ' es. "C:\...\Scripts\"
Private Const ESCLUDI_ELIMINATE As Boolean = False ' True = esclude "Pensione Eliminata" = SI
' True = scrive anche il file unico con TUTTE le righe e colonne (deduplicato)
' accanto all'output: <cartella output>\_consolidato_<nome>\<nome>_consolidato.csv
' (+ .parquet), dove <nome> e' il nome scelto per il file di output.
' Viene riscritto solo se i file in ingresso sono cambiati.
Private Const CREA_CONSOLIDATO As Boolean = True
Private Const TIMEOUT_SEC As Long = 1800           ' prima esecuzione su molti file

Sub ElaboraOneriQuota100()
    Esegui False
End Sub

Sub ElaboraOneriQuota100_Ricostruisci()
    Esegui True
End Sub

' Dimentica il percorso dello script ricordato (utile se lo sposti)
Sub ReimpostaPercorsoScriptOneri()
    On Error Resume Next
    DeleteSetting "SIMP_Pensioni", "OneriQuota100", "ScriptPath"
    MsgBox "Percorso dello script dimenticato: verra' richiesto al prossimo avvio.", vbInformation
End Sub

Sub InstallaDipendenzeOneri()
    Dim py As String
    py = TrovaPython()
    If py = "" Then Exit Sub
    Shell "cmd.exe /c """"" & py & """ -m pip install pandas pyarrow python-calamine openpyxl && pause""", vbNormalFocus
End Sub

'------------------------------------------------------------------------------
Private Sub Esegui(ricostruisci As Boolean)
    Dim cartella As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Cartella con i file Dettaglio Oneri Quota 100"
        If .Show <> -1 Then Exit Sub
        cartella = .SelectedItems(1)
    End With
    If Right(cartella, 1) <> "\" Then cartella = cartella & "\"

    ' nome e posizione del file di output (proposta: ultima scelta per questa cartella)
    Dim outXlsx As String
    outXlsx = ChiediOutput(cartella)
    If outXlsx = "" Then Exit Sub

    Dim py As String, script As String
    py = TrovaPython()
    If py = "" Then Exit Sub
    script = TrovaScript()
    If script = "" Then Exit Sub

    Dim tmp As String, logPath As String, errPath As String, batPath As String
    tmp = Environ$("TEMP")
    If Right(tmp, 1) <> "\" Then tmp = tmp & "\"
    logPath = tmp & "q100_oneri.log"
    errPath = tmp & "q100_oneri_err.log"
    batPath = tmp & "q100_oneri.bat"

    ' se il riepilogo e' aperto, chiudilo (altrimenti Python non puo' sovrascriverlo)
    Dim wb As Workbook
    For Each wb In Workbooks
        If LCase(wb.FullName) = LCase(outXlsx) Then wb.Close SaveChanges:=False
    Next wb

    On Error Resume Next
    Kill logPath: Kill errPath
    On Error GoTo 0

    Dim opz As String
    If ricostruisci Then opz = opz & " --ricostruisci"
    If ESCLUDI_ELIMINATE Then opz = opz & " --escludi-eliminate"
    If CREA_CONSOLIDATO Then opz = opz & " --consolidato"

    Dim f As Integer
    f = FreeFile
    Open batPath For Output As #f
    Print #f, "@echo off"
    ' cartella passata senza "\" finale: "C:\x\" farebbe saltare le virgolette
    Print #f, """" & py & """ """ & script & """ """ & Left(cartella, Len(cartella) - 1) & """ """ & _
              outXlsx & """" & opz & " 1> """ & logPath & """ 2> """ & errPath & """"
    Print #f, "if %ERRORLEVEL% NEQ 0 type """ & errPath & """ >> """ & logPath & """"
    Close #f

    Shell "cmd.exe /c """ & batPath & """", vbHide

    Dim t0 As Single, txt As String
    t0 = Timer
    Do
        DoEvents
        Application.Wait Now + TimeValue("00:00:01")
        txt = Trim(LeggiTesto(logPath))
        Application.StatusBar = "Elaborazione oneri Quota 100 con Python... " & CLng(Timer - t0) & "s"
        If Left(txt, 2) = "OK" Or Left(txt, 6) = "ERRORE" Then Exit Do
    Loop While Timer - t0 < TIMEOUT_SEC
    Application.StatusBar = False

    If Left(txt, 2) <> "OK" Then
        MsgBox "Errore nello script Python:" & vbCrLf & Left(txt, 800), vbCritical
        Exit Sub
    End If

    ' OK|n_file|n_da_cache|n_righe|n_domande|n_duplicati|secondi|n_ignorati|file_ignorati
    Dim p() As String, nomeOut As String, ignorati As String
    p = Split(Split(txt, vbCrLf)(0), "|")
    nomeOut = Mid(outXlsx, InStrRev(outXlsx, "\") + 1)
    nomeOut = Left(nomeOut, InStrRev(nomeOut, ".") - 1)
    If UBound(p) >= 8 Then
        If Val(p(7)) > 0 Then ignorati = vbCrLf & vbCrLf & "Ignorati perche' non sono file Dettaglio Oneri (" & _
            p(7) & "):" & vbCrLf & Replace(p(8), ";", vbCrLf)
    End If
    Dim wbOut As Workbook
    Set wbOut = Workbooks.Open(outXlsx)
    Application.StatusBar = "Creazione tabella pivot..."
    CreaPivot wbOut, nomeOut
    Application.StatusBar = False
    MsgBox "File elaborati: " & p(1) & " (da cache: " & p(2) & ")" & vbCrLf & _
           "Righe lette: " & Format(p(3), "#,##0") & vbCrLf & _
           "Domande uniche: " & Format(p(4), "#,##0") & vbCrLf & _
           "Duplicati tra file scartati: " & p(5) & vbCrLf & _
           "Tempo Python: " & p(6) & " s" & vbCrLf & vbCrLf & _
           "Output: " & outXlsx & _
           IIf(CREA_CONSOLIDATO, vbCrLf & "Consolidato: " & Left(outXlsx, InStrRev(outXlsx, "\")) & _
               "_consolidato_" & nomeOut & "\" & nomeOut & "_consolidato.csv", "") & _
           ignorati, vbInformation, nomeOut
End Sub

'------------------------------------------------------------------------------
' Chiede nome e cartella del file di output con la finestra "Salva con nome".
' Propone l'ultima scelta fatta per la stessa cartella di input (ricordata
' nel registro con SaveSetting), altrimenti OUTPUT_NAME nella cartella input.
' Restituisce "" se l'utente annulla.
Private Function ChiediOutput(cartellaInput As String) As String
    Dim proposta As Variant, scelta As Variant, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    proposta = GetSetting("SIMP_Pensioni", "OneriQuota100_Output", LCase(cartellaInput), "")
    If proposta = "" Then proposta = cartellaInput & OUTPUT_NAME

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

    SaveSetting "SIMP_Pensioni", "OneriQuota100_Output", LCase(cartellaInput), CStr(scelta)
    ChiediOutput = CStr(scelta)
End Function

'------------------------------------------------------------------------------
' Crea il foglio "Pivot" con una tabella pivot sull'intero foglio Matrice:
'   filtri:  File, Sesso, Settore, Stato, Decorrenza
'   righe:   Anno Domanda > Mese Domanda (mesi compressi)
'   valori:  somma di N Domande, Onere Complessivo e di ogni Onere AAAA
' Il layout si puo' poi cambiare liberamente trascinando i campi.
Private Sub CreaPivot(wb As Workbook, titolo As String)
    Dim wsM As Worksheet, wsP As Worksheet, rng As Range
    Dim pc As PivotCache, pt As PivotTable
    Dim c As Range, nome As Variant, inValori As Boolean

    Set wsM = wb.Worksheets("Matrice")
    If wsM.Range("A1").Value <> "File" Then Exit Sub   ' matrice finita in CSV (troppe righe)
    Set rng = wsM.Range("A1").CurrentRegion

    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Pivot").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set wsP = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    wsP.Name = "Pivot"
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, _
        SourceData:="Matrice!" & rng.Address(ReferenceStyle:=xlR1C1))
    Set pt = pc.CreatePivotTable(TableDestination:=wsP.Range("A3"), TableName:="PivotOneri")

    pt.ManualUpdate = True
    For Each nome In Array("File", "Sesso", "Settore", "Stato", "Decorrenza")
        pt.PivotFields(nome).Orientation = xlPageField
    Next nome
    pt.PivotFields("Anno Domanda").Orientation = xlRowField
    pt.PivotFields("Mese Domanda").Orientation = xlRowField

    ' valori: tutte le colonne da "N Domande" in poi
    For Each c In rng.Rows(1).Cells
        If c.Value = "N Domande" Then inValori = True
        If inValori Then
            With pt.AddDataField(pt.PivotFields(c.Value), "Tot " & c.Value, xlSum)
                .NumberFormat = IIf(c.Value = "N Domande", "#,##0", "#,##0.00")
            End With
        End If
    Next c
    pt.RowAxisLayout xlCompactRow
    pt.ManualUpdate = False

    On Error Resume Next
    pt.PivotFields("Anno Domanda").ShowDetail = False   ' mesi compressi, si espandono con +
    On Error GoTo 0

    wsP.Range("A1").Value = titolo & " - pivot sul foglio Matrice (duplicati esclusi)"
    wsP.Range("A1").Font.Bold = True
    wsP.Activate
    Application.DisplayAlerts = False
    wb.Save
    Application.DisplayAlerts = True
End Sub

'------------------------------------------------------------------------------
' Cerca oneri_quota100.py senza usare Dir(): con il workbook aperto da
' SharePoint/OneDrive ThisWorkbook.Path e' un URL (https://...) e Dir() va in
' errore "Impossibile trovare il file". Ordine di ricerca:
'   1. SCRIPT_DIR_OVERRIDE
'   2. percorso scelto in precedenza (salvato nel registro con SaveSetting)
'   3. cartella del workbook, solo se e' un percorso locale
'   4. finestra di selezione: il percorso scelto viene ricordato
Private Function TrovaScript() As String
    Dim fso As Object, cand As String
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Len(SCRIPT_DIR_OVERRIDE) > 0 Then
        cand = SCRIPT_DIR_OVERRIDE
        If Right(cand, 1) <> "\" Then cand = cand & "\"
        cand = cand & SCRIPT_NAME
        If fso.FileExists(cand) Then TrovaScript = cand: Exit Function
    End If

    cand = GetSetting("SIMP_Pensioni", "OneriQuota100", "ScriptPath", "")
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
        MsgBox "Il file scelto non e' su un percorso locale:" & vbCrLf & cand & vbCrLf & vbCrLf & _
               "Python non puo' eseguire uno script da un indirizzo web. Sincronizza la " & _
               "cartella con OneDrive (o copia lo script in una cartella locale) e riprova.", vbCritical
        Exit Function
    End If
    SaveSetting "SIMP_Pensioni", "OneriQuota100", "ScriptPath", cand
    TrovaScript = cand
End Function

Private Function TrovaPython() As String
    If Len(PYTHON_EXE_OVERRIDE) > 0 Then TrovaPython = PYTHON_EXE_OVERRIDE: Exit Function
    Dim tmp As String, bat As String, outp As String, f As Integer, t0 As Single, r As String
    tmp = Environ$("TEMP")
    If Right(tmp, 1) <> "\" Then tmp = tmp & "\"
    bat = tmp & "q100_py.bat": outp = tmp & "q100_py.txt"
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
