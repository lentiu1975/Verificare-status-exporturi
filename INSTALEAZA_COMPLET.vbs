' ============================================================================
' Script COMPLET pentru crearea aplicatiei Excel cu VBA si butoane
' Ruleaza cu dublu-click - face TOTUL automat
' ============================================================================

Option Explicit

Dim xlApp, xlBook, xlSheet, vbModule, shp, btn
Dim fso, scriptPath, outputPath, vbaCodePath
Dim vbaCode

' Obtine calea curenta
Set fso = CreateObject("Scripting.FileSystemObject")
scriptPath = fso.GetParentFolderName(WScript.ScriptFullName)
outputPath = scriptPath & "\VerificareExporturi.xls"
vbaCodePath = scriptPath & "\VerificareExporturi.vba"

' Verifica daca exista codul VBA
If Not fso.FileExists(vbaCodePath) Then
    MsgBox "Eroare: Nu gasesc fisierul VerificareExporturi.vba in acelasi folder!", vbCritical, "Eroare"
    WScript.Quit
End If

' Citeste codul VBA (ANSI encoding)
Dim textFile
Set textFile = fso.OpenTextFile(vbaCodePath, 1, False, 0)
vbaCode = textFile.ReadAll
textFile.Close

' Creaza Excel
On Error Resume Next
Set xlApp = CreateObject("Excel.Application")
If Err.Number <> 0 Then
    MsgBox "Eroare: Nu pot porni Excel. Asigura-te ca Microsoft Excel este instalat.", vbCritical, "Eroare"
    WScript.Quit
End If
On Error GoTo 0

xlApp.Visible = False
xlApp.DisplayAlerts = False

' Creaza workbook nou
Set xlBook = xlApp.Workbooks.Add

' ============================================================================
' Creaza Sheet-ul CONFIG
' ============================================================================
Set xlSheet = xlBook.Sheets(1)
xlSheet.Name = "Config"

' Titlu
xlSheet.Range("A1").Value = "CONFIGURARE APLICATIE - VERIFICARE STATUS EXPORTURI"
xlSheet.Range("A1").Font.Bold = True
xlSheet.Range("A1").Font.Size = 14
xlSheet.Range("A1:F1").Merge

' Sectiunea Cai fisiere RE6
xlSheet.Range("A3").Value = "CAILE CATRE FISIERELE RE6:"
xlSheet.Range("A3").Font.Bold = True

xlSheet.Range("A4").Value = "Cale RE6 2024:"
xlSheet.Range("B4").Value = ""
xlSheet.Range("B4").Interior.Color = RGB(255, 255, 200)
xlSheet.Range("B4:D4").Merge

xlSheet.Range("A5").Value = "Cale RE6 2025:"
xlSheet.Range("B5").Value = ""
xlSheet.Range("B5").Interior.Color = RGB(255, 255, 200)
xlSheet.Range("B5:D5").Merge

' Sectiunea Configurare ani
xlSheet.Range("A7").Value = "CONFIGURARE ANI (pentru adaptare anuala):"
xlSheet.Range("A7").Font.Bold = True

xlSheet.Range("A8").Value = "Anul curent:"
xlSheet.Range("B8").Value = 2025
xlSheet.Range("B8").Interior.Color = RGB(200, 255, 200)

xlSheet.Range("A9").Value = "Anul anterior:"
xlSheet.Range("B9").Value = 2024
xlSheet.Range("B9").Interior.Color = RGB(200, 255, 200)

' Sectiunea Configurare tabele RE6
xlSheet.Range("A11").Value = "CONFIGURARE TABELE RE6:"
xlSheet.Range("A11").Font.Bold = True

xlSheet.Range("A12").Value = "Prefix nume fisier RE6:"
xlSheet.Range("B12").Value = "REGISTRU INTRARE RE6 "
xlSheet.Range("B12:D12").Merge

xlSheet.Range("A13").Value = "Prefix nume tabela:"
xlSheet.Range("B13").Value = "REGISTRU INTRARE "
xlSheet.Range("B13:D13").Merge

xlSheet.Range("A15").Value = "COLOANE RE6 PENTRU EXTRAGERE:"
xlSheet.Range("A15").Font.Bold = True

xlSheet.Range("A16").Value = "Coloana cautare (MRN):"
xlSheet.Range("B16").Value = "MRN"

xlSheet.Range("A17").Value = "Coloana extragere 1:"
xlSheet.Range("B17").Value = "TIP DOC IESIRE"

xlSheet.Range("A18").Value = "Coloana extragere 2:"
xlSheet.Range("B18").Value = "NR DOC IESIRE"

xlSheet.Range("A19").Value = "Coloana extragere 3:"
xlSheet.Range("B19").Value = "NAVA IESIRE"

' Sectiunea Mapare coloane fisier sursa
xlSheet.Range("A21").Value = "CONFIGURARE FISIER SURSA:"
xlSheet.Range("A21").Font.Bold = True

xlSheet.Range("A22").Value = "Coloana MRN in sursa:"
xlSheet.Range("B22").Value = "C"
xlSheet.Range("B22").Interior.Color = RGB(200, 255, 200)

xlSheet.Range("A23").Value = "Coloana pentru denumire fisier:"
xlSheet.Range("B23").Value = "J"
xlSheet.Range("B23").Interior.Color = RGB(200, 255, 200)

xlSheet.Range("A24").Value = "Rand pentru denumire fisier:"
xlSheet.Range("B24").Value = 2
xlSheet.Range("B24").Interior.Color = RGB(200, 255, 200)

' Ajusteaza latimea coloanelor
xlSheet.Columns("A").ColumnWidth = 30
xlSheet.Columns("B").ColumnWidth = 40
xlSheet.Columns("C").ColumnWidth = 15
xlSheet.Columns("D").ColumnWidth = 15

' ============================================================================
' Creaza Sheet-ul REZULTATE
' ============================================================================
Set xlSheet = xlBook.Sheets.Add(, xlBook.Sheets(xlBook.Sheets.Count))
xlSheet.Name = "Rezultate"

' Titlu
xlSheet.Range("A1").Value = "REZULTATE VERIFICARE EXPORTURI"
xlSheet.Range("A1").Font.Bold = True
xlSheet.Range("A1").Font.Size = 14
xlSheet.Range("A1:J1").Merge

' Header
xlSheet.Range("A3").Value = "Ignora"
xlSheet.Range("A3").Font.Bold = True
xlSheet.Range("A3").Interior.Color = RGB(200, 200, 200)
xlSheet.Columns("A").ColumnWidth = 8

' ============================================================================
' Creaza Sheet-ul IGNORATE
' ============================================================================
Set xlSheet = xlBook.Sheets.Add(, xlBook.Sheets(xlBook.Sheets.Count))
xlSheet.Name = "Ignorate"

xlSheet.Range("A1").Value = "MRN-URI IGNORATE"
xlSheet.Range("A1").Font.Bold = True
xlSheet.Range("A1").Font.Size = 12

xlSheet.Range("A2").Value = "MRN"
xlSheet.Range("B2").Value = "Data Ignorare"
xlSheet.Range("A2:B2").Font.Bold = True
xlSheet.Range("A2:B2").Interior.Color = RGB(200, 200, 200)

xlSheet.Columns("A").ColumnWidth = 25
xlSheet.Columns("B").ColumnWidth = 15

' ============================================================================
' Adauga codul VBA
' ============================================================================
On Error Resume Next
Set vbModule = xlBook.VBProject.VBComponents.Add(1) ' 1 = vbext_ct_StdModule
vbModule.CodeModule.AddFromString vbaCode

If Err.Number <> 0 Then
    MsgBox "Atentie: Nu am putut adauga codul VBA automat." & vbCrLf & _
           "Eroare: " & Err.Description & vbCrLf & vbCrLf & _
           "Verifica setarile:" & vbCrLf & _
           "File -> Options -> Trust Center -> Trust Center Settings" & vbCrLf & _
           "Macro Settings -> Trust access to the VBA project object model", vbExclamation, "Atentie"
    Err.Clear
End If
On Error GoTo 0

' ============================================================================
' Creaza butoane pe sheet-ul REZULTATE
' ============================================================================
Set xlSheet = xlBook.Sheets("Rezultate")

' Sterge butoanele existente
For Each shp In xlSheet.Shapes
    If shp.Type = 8 Then shp.Delete
Next

' Buton Incarca Fisier Sursa
Set btn = xlSheet.Buttons.Add(10, 30, 120, 25)
btn.OnAction = "IncarcaFisierSursa"
btn.Caption = "Incarca Fisier Sursa"
btn.Name = "btnIncarca"

' Buton Ruleaza Verificarea
Set btn = xlSheet.Buttons.Add(140, 30, 120, 25)
btn.OnAction = "RuleazaVerificarea"
btn.Caption = "Ruleaza Verificarea"
btn.Name = "btnRuleaza"

' Buton Exporta Rezultate
Set btn = xlSheet.Buttons.Add(270, 30, 120, 25)
btn.OnAction = "ExportaRezultate"
btn.Caption = "Exporta Rezultate"
btn.Name = "btnExporta"

' Buton Toggle Ignorare
Set btn = xlSheet.Buttons.Add(400, 30, 140, 25)
btn.OnAction = "ToggleIgnorareRand"
btn.Caption = "Marcheaza/Demarcheaza"
btn.Name = "btnIgnora"

' ============================================================================
' Creaza butoane pe sheet-ul CONFIG
' ============================================================================
Set xlSheet = xlBook.Sheets("Config")

' Sterge butoanele existente
For Each shp In xlSheet.Shapes
    If shp.Type = 8 Then shp.Delete
Next

' Buton Selecteaza RE6 2024
Set btn = xlSheet.Buttons.Add(350, 55, 100, 20)
btn.OnAction = "SelecteazaCaleRE6_2024"
btn.Caption = "Selecteaza..."
btn.Name = "btnRE6_2024"

' Buton Selecteaza RE6 2025
Set btn = xlSheet.Buttons.Add(350, 75, 100, 20)
btn.OnAction = "SelecteazaCaleRE6_2025"
btn.Caption = "Selecteaza..."
btn.Name = "btnRE6_2025"

' ============================================================================
' Salveaza fisierul
' ============================================================================

' Sterge fisierul vechi daca exista
If fso.FileExists(outputPath) Then
    fso.DeleteFile outputPath, True
End If

' Salveaza ca .xls (Excel 97-2003)
xlBook.SaveAs outputPath, 56 ' 56 = xlExcel8

xlBook.Close False
xlApp.Quit

Set btn = Nothing
Set xlSheet = Nothing
Set xlBook = Nothing
Set xlApp = Nothing

MsgBox "Aplicatia a fost creata cu succes!" & vbCrLf & vbCrLf & _
       "Fisier: " & outputPath & vbCrLf & vbCrLf & _
       "Pasi urmatori:" & vbCrLf & _
       "1. Deschide VerificareExporturi.xls" & vbCrLf & _
       "2. Activeaza macro-urile cand esti intrebat" & vbCrLf & _
       "3. Configureaza caile RE6 in sheet-ul Config" & vbCrLf & _
       "4. Gata de utilizare!", vbInformation, "Succes"

WScript.Quit

Function RGB(r, g, b)
    RGB = r + (g * 256) + (b * 65536)
End Function
