' ============================================================================
' Script pentru injectarea codului VBA direct in Excel
' Ruleaza cu dublu-click DUPA ce ai deschis VerificareExporturi.xls
' ============================================================================

Option Explicit

Dim xlApp, xlBook, vbModule, vbComp
Dim fso, scriptPath, excelPath, vbaPath
Dim vbaCode, shp, ws, btn

Set fso = CreateObject("Scripting.FileSystemObject")
scriptPath = fso.GetParentFolderName(WScript.ScriptFullName)
excelPath = scriptPath & "\VerificareExporturi.xls"
vbaPath = scriptPath & "\VerificareExporturi.vba"

' Verifica daca fisierul Excel exista
If Not fso.FileExists(excelPath) Then
    MsgBox "Eroare: Nu gasesc VerificareExporturi.xls!", vbCritical, "Eroare"
    WScript.Quit
End If

' Verifica daca fisierul VBA exista
If Not fso.FileExists(vbaPath) Then
    MsgBox "Eroare: Nu gasesc VerificareExporturi.vba!", vbCritical, "Eroare"
    WScript.Quit
End If

' Citeste codul VBA cu encoding ANSI (Windows default)
Dim textStream
Set textStream = fso.OpenTextFile(vbaPath, 1, False, 0) ' 0 = TristateFalse = ANSI
vbaCode = textStream.ReadAll
textStream.Close

' Obtine instanta Excel existenta sau deschide una noua
On Error Resume Next
Set xlApp = GetObject(, "Excel.Application")
If Err.Number <> 0 Then
    Err.Clear
    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = True
End If
On Error GoTo 0

xlApp.Visible = True
xlApp.DisplayAlerts = False

' Deschide sau obtine workbook-ul
Dim bookOpened
bookOpened = False

On Error Resume Next
For Each xlBook In xlApp.Workbooks
    If LCase(xlBook.Name) = "verificareexporturi.xls" Then
        bookOpened = True
        Exit For
    End If
Next
On Error GoTo 0

If Not bookOpened Then
    Set xlBook = xlApp.Workbooks.Open(excelPath)
End If

' Sterge modulele existente (cu exceptia ThisWorkbook si Sheet-uri)
On Error Resume Next
For Each vbComp In xlBook.VBProject.VBComponents
    If vbComp.Type = 1 Then ' vbext_ct_StdModule
        xlBook.VBProject.VBComponents.Remove vbComp
    End If
Next
Err.Clear
On Error GoTo 0

' Adauga un modul nou
On Error Resume Next
Set vbModule = xlBook.VBProject.VBComponents.Add(1) ' 1 = vbext_ct_StdModule
If Err.Number <> 0 Then
    MsgBox "Eroare la adaugarea modulului VBA!" & vbCrLf & _
           "Cod eroare: " & Err.Number & vbCrLf & _
           "Descriere: " & Err.Description & vbCrLf & vbCrLf & _
           "Verifica setarile de securitate pentru macro-uri:" & vbCrLf & _
           "File -> Options -> Trust Center -> Trust Center Settings -> " & vbCrLf & _
           "Macro Settings -> Trust access to the VBA project object model", _
           vbCritical, "Eroare"
    WScript.Quit
End If
On Error GoTo 0

' Adauga codul in modul
vbModule.CodeModule.AddFromString vbaCode

' ============================================================================
' Sterge butoanele existente si creeaza butoane noi
' ============================================================================

' Sheet Rezultate
Set ws = xlBook.Sheets("Rezultate")

' Sterge butoanele existente
For Each shp In ws.Shapes
    If shp.Type = 8 Then shp.Delete
Next

' Buton Incarca Fisier Sursa
Set btn = ws.Buttons.Add(10, 30, 120, 25)
btn.OnAction = "IncarcaFisierSursa"
btn.Caption = "Incarca Fisier Sursa"
btn.Name = "btnIncarca"

' Buton Ruleaza Verificarea
Set btn = ws.Buttons.Add(140, 30, 120, 25)
btn.OnAction = "RuleazaVerificarea"
btn.Caption = "Ruleaza Verificarea"
btn.Name = "btnRuleaza"

' Buton Exporta Rezultate
Set btn = ws.Buttons.Add(270, 30, 120, 25)
btn.OnAction = "ExportaRezultate"
btn.Caption = "Exporta Rezultate"
btn.Name = "btnExporta"

' Buton Toggle Ignorare
Set btn = ws.Buttons.Add(400, 30, 130, 25)
btn.OnAction = "ToggleIgnorareRand"
btn.Caption = "Marcheaza/Demarcheaza"
btn.Name = "btnIgnora"

' Sheet Config
Set ws = xlBook.Sheets("Config")

' Sterge butoanele existente
For Each shp In ws.Shapes
    If shp.Type = 8 Then shp.Delete
Next

' Buton Selecteaza RE6 2024
Set btn = ws.Buttons.Add(350, 55, 100, 20)
btn.OnAction = "SelecteazaCaleRE6_2024"
btn.Caption = "Selecteaza..."
btn.Name = "btnRE6_2024"

' Buton Selecteaza RE6 2025
Set btn = ws.Buttons.Add(350, 75, 100, 20)
btn.OnAction = "SelecteazaCaleRE6_2025"
btn.Caption = "Selecteaza..."
btn.Name = "btnRE6_2025"

' Salveaza
xlBook.Save

MsgBox "Codul VBA si butoanele au fost adaugate cu succes!" & vbCrLf & vbCrLf & _
       "Aplicatia este gata de utilizare!" & vbCrLf & vbCrLf & _
       "Pasi:" & vbCrLf & _
       "1. Du-te la sheet-ul Config" & vbCrLf & _
       "2. Selecteaza caile catre fisierele RE6" & vbCrLf & _
       "3. Du-te la sheet-ul Rezultate" & vbCrLf & _
       "4. Foloseste butoanele pentru operatiuni", vbInformation, "Finalizat"

Set btn = Nothing
Set ws = Nothing
Set vbModule = Nothing
Set xlBook = Nothing
Set xlApp = Nothing

WScript.Quit
