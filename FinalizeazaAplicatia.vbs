' ============================================================================
' Script pentru finalizarea aplicației - adaugă butoane
' Rulează DUPĂ ce ai deschis VerificareExporturi.xls și ai adăugat codul VBA
' ============================================================================

Option Explicit

Dim xlApp, xlBook, xlSheet, btn, shp
Dim fso, scriptPath, excelPath

Set fso = CreateObject("Scripting.FileSystemObject")
scriptPath = fso.GetParentFolderName(WScript.ScriptFullName)
excelPath = scriptPath & "\VerificareExporturi.xls"

' Verifică dacă fișierul există
If Not fso.FileExists(excelPath) Then
    MsgBox "Eroare: Nu găsesc VerificareExporturi.xls!", vbCritical, "Eroare"
    WScript.Quit
End If

' Deschide Excel
On Error Resume Next
Set xlApp = CreateObject("Excel.Application")
If Err.Number <> 0 Then
    MsgBox "Eroare: Nu pot porni Excel!", vbCritical, "Eroare"
    WScript.Quit
End If
On Error GoTo 0

xlApp.Visible = True
xlApp.DisplayAlerts = False

Set xlBook = xlApp.Workbooks.Open(excelPath)

' ============================================================================
' Creează butoane pe sheet-ul Rezultate
' ============================================================================
Set xlSheet = xlBook.Sheets("Rezultate")

' Șterge butoanele existente
For Each shp In xlSheet.Shapes
    If shp.Type = 8 Then shp.Delete ' msoFormControl
Next

' Buton Încarcă Fișier Sursă
Set btn = xlSheet.Buttons.Add(10, 30, 120, 25)
btn.OnAction = "IncarcaFisierSursa"
btn.Caption = "Încarcă Fișier Sursă"
btn.Name = "btnIncarca"

' Buton Rulează Verificarea
Set btn = xlSheet.Buttons.Add(140, 30, 120, 25)
btn.OnAction = "RuleazaVerificarea"
btn.Caption = "Rulează Verificarea"
btn.Name = "btnRuleaza"

' Buton Exportă Rezultate
Set btn = xlSheet.Buttons.Add(270, 30, 120, 25)
btn.OnAction = "ExportaRezultate"
btn.Caption = "Exportă Rezultate"
btn.Name = "btnExporta"

' Buton Toggle Ignorare
Set btn = xlSheet.Buttons.Add(400, 30, 140, 25)
btn.OnAction = "ToggleIgnorareRand"
btn.Caption = "Marchează/Demarchează"
btn.Name = "btnIgnora"

' ============================================================================
' Creează butoane pe sheet-ul Config
' ============================================================================
Set xlSheet = xlBook.Sheets("Config")

' Șterge butoanele existente
For Each shp In xlSheet.Shapes
    If shp.Type = 8 Then shp.Delete
Next

' Buton Selectează RE6 2024
Set btn = xlSheet.Buttons.Add(350, 55, 100, 20)
btn.OnAction = "SelecteazaCaleRE6_2024"
btn.Caption = "Selectează..."
btn.Name = "btnRE6_2024"

' Buton Selectează RE6 2025
Set btn = xlSheet.Buttons.Add(350, 75, 100, 20)
btn.OnAction = "SelecteazaCaleRE6_2025"
btn.Caption = "Selectează..."
btn.Name = "btnRE6_2025"

' Salvează
xlBook.Save

MsgBox "Butoanele au fost create cu succes!" & vbCrLf & vbCrLf & _
       "Aplicația este gata de utilizare!" & vbCrLf & vbCrLf & _
       "Pași:" & vbCrLf & _
       "1. Du-te la sheet-ul Config" & vbCrLf & _
       "2. Selectează căile către fișierele RE6" & vbCrLf & _
       "3. Du-te la sheet-ul Rezultate" & vbCrLf & _
       "4. Folosește butoanele pentru operațiuni", vbInformation, "Finalizat"

' Nu închide Excel - lasă utilizatorul să lucreze
Set btn = Nothing
Set xlSheet = Nothing
Set xlBook = Nothing
Set xlApp = Nothing

WScript.Quit
