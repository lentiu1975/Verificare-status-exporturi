' ============================================================================
' Script VBScript pentru crearea automată a aplicației Excel
' Rulează acest fișier cu dublu-click pentru a genera VerificareExporturi.xls
' ============================================================================

Option Explicit

Dim xlApp, xlBook, xlSheet
Dim fso, scriptPath, outputPath, vbaCodePath
Dim vbaCode, moduleCode

' Obține calea curentă
Set fso = CreateObject("Scripting.FileSystemObject")
scriptPath = fso.GetParentFolderName(WScript.ScriptFullName)
outputPath = scriptPath & "\VerificareExporturi.xls"
vbaCodePath = scriptPath & "\VerificareExporturi.vba"

' Verifică dacă există codul VBA
If Not fso.FileExists(vbaCodePath) Then
    MsgBox "Eroare: Nu găsesc fișierul VerificareExporturi.vba în același folder!", vbCritical, "Eroare"
    WScript.Quit
End If

' Citește codul VBA
Dim textFile
Set textFile = fso.OpenTextFile(vbaCodePath, 1, False)
vbaCode = textFile.ReadAll
textFile.Close

' Creează Excel
On Error Resume Next
Set xlApp = CreateObject("Excel.Application")
If Err.Number <> 0 Then
    MsgBox "Eroare: Nu pot porni Excel. Asigură-te că Microsoft Excel este instalat.", vbCritical, "Eroare"
    WScript.Quit
End If
On Error GoTo 0

xlApp.Visible = False
xlApp.DisplayAlerts = False

' Creează workbook nou
Set xlBook = xlApp.Workbooks.Add

' ============================================================================
' Creează Sheet-ul CONFIG
' ============================================================================
Set xlSheet = xlBook.Sheets(1)
xlSheet.Name = "Config"

' Titlu
xlSheet.Range("A1").Value = "CONFIGURARE APLICAȚIE - VERIFICARE STATUS EXPORTURI"
xlSheet.Range("A1").Font.Bold = True
xlSheet.Range("A1").Font.Size = 14
xlSheet.Range("A1:F1").Merge

' Secțiunea Căi fișiere RE6
xlSheet.Range("A3").Value = "CĂILE CĂTRE FIȘIERELE RE6:"
xlSheet.Range("A3").Font.Bold = True

xlSheet.Range("A4").Value = "Cale RE6 2024:"
xlSheet.Range("B4").Value = ""
xlSheet.Range("B4").Interior.Color = RGB(255, 255, 200)
xlSheet.Range("B4:D4").Merge

xlSheet.Range("A5").Value = "Cale RE6 2025:"
xlSheet.Range("B5").Value = ""
xlSheet.Range("B5").Interior.Color = RGB(255, 255, 200)
xlSheet.Range("B5:D5").Merge

' Secțiunea Configurare ani
xlSheet.Range("A7").Value = "CONFIGURARE ANI (pentru adaptare anuală):"
xlSheet.Range("A7").Font.Bold = True

xlSheet.Range("A8").Value = "Anul curent:"
xlSheet.Range("B8").Value = 2025
xlSheet.Range("B8").Interior.Color = RGB(200, 255, 200)

xlSheet.Range("A9").Value = "Anul anterior:"
xlSheet.Range("B9").Value = 2024
xlSheet.Range("B9").Interior.Color = RGB(200, 255, 200)

' Secțiunea Configurare tabele RE6
xlSheet.Range("A11").Value = "CONFIGURARE TABELE RE6:"
xlSheet.Range("A11").Font.Bold = True

xlSheet.Range("A12").Value = "Prefix nume fișier RE6:"
xlSheet.Range("B12").Value = "REGISTRU INTRARE RE6 "
xlSheet.Range("B12:D12").Merge

xlSheet.Range("A13").Value = "Prefix nume tabelă:"
xlSheet.Range("B13").Value = "REGISTRU INTRARE "
xlSheet.Range("B13:D13").Merge

xlSheet.Range("A15").Value = "COLOANE RE6 PENTRU EXTRAGERE:"
xlSheet.Range("A15").Font.Bold = True

xlSheet.Range("A16").Value = "Coloană căutare (MRN):"
xlSheet.Range("B16").Value = "MRN"

xlSheet.Range("A17").Value = "Coloană extragere 1:"
xlSheet.Range("B17").Value = "TIP DOC IESIRE"

xlSheet.Range("A18").Value = "Coloană extragere 2:"
xlSheet.Range("B18").Value = "NR DOC IESIRE"

xlSheet.Range("A19").Value = "Coloană extragere 3:"
xlSheet.Range("B19").Value = "NAVA IESIRE"

' Secțiunea Mapare coloane fișier sursă
xlSheet.Range("A21").Value = "CONFIGURARE FIȘIER SURSĂ:"
xlSheet.Range("A21").Font.Bold = True

xlSheet.Range("A22").Value = "Coloană MRN în sursă:"
xlSheet.Range("B22").Value = "C"
xlSheet.Range("B22").Interior.Color = RGB(200, 255, 200)

xlSheet.Range("A23").Value = "Coloană pentru denumire fișier:"
xlSheet.Range("B23").Value = "J"
xlSheet.Range("B23").Interior.Color = RGB(200, 255, 200)

xlSheet.Range("A24").Value = "Rând pentru denumire fișier:"
xlSheet.Range("B24").Value = 2
xlSheet.Range("B24").Interior.Color = RGB(200, 255, 200)

' Ajustează lățimea coloanelor
xlSheet.Columns("A").ColumnWidth = 30
xlSheet.Columns("B").ColumnWidth = 40
xlSheet.Columns("C").ColumnWidth = 15
xlSheet.Columns("D").ColumnWidth = 15

' ============================================================================
' Creează Sheet-ul REZULTATE
' ============================================================================
Set xlSheet = xlBook.Sheets.Add(, xlBook.Sheets(xlBook.Sheets.Count))
xlSheet.Name = "Rezultate"

' Titlu
xlSheet.Range("A1").Value = "REZULTATE VERIFICARE EXPORTURI"
xlSheet.Range("A1").Font.Bold = True
xlSheet.Range("A1").Font.Size = 14
xlSheet.Range("A1:J1").Merge

' Header
xlSheet.Range("A3").Value = "Ignoră"
xlSheet.Range("A3").Font.Bold = True
xlSheet.Range("A3").Interior.Color = RGB(200, 200, 200)
xlSheet.Columns("A").ColumnWidth = 8

' ============================================================================
' Creează Sheet-ul IGNORATE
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
' Adaugă codul VBA
' ============================================================================
On Error Resume Next
Dim vbModule
Set vbModule = xlBook.VBProject.VBComponents.Add(1) ' 1 = vbext_ct_StdModule
vbModule.CodeModule.AddFromString vbaCode

If Err.Number <> 0 Then
    MsgBox "Atenție: Nu am putut adăuga codul VBA automat." & vbCrLf & _
           "Eroare: " & Err.Description & vbCrLf & vbCrLf & _
           "Trebuie să adaugi manual codul din VerificareExporturi.vba" & vbCrLf & _
           "(Alt+F11 -> Insert -> Module -> Paste)", vbExclamation, "Atenție"
    Err.Clear
End If
On Error GoTo 0

' ============================================================================
' Salvează fișierul
' ============================================================================

' Șterge fișierul vechi dacă există
If fso.FileExists(outputPath) Then
    fso.DeleteFile outputPath, True
End If

' Salvează ca .xls (Excel 97-2003)
xlBook.SaveAs outputPath, 56 ' 56 = xlExcel8

xlBook.Close False
xlApp.Quit

Set xlSheet = Nothing
Set xlBook = Nothing
Set xlApp = Nothing

MsgBox "Aplicația a fost creată cu succes!" & vbCrLf & vbCrLf & _
       "Fișier: " & outputPath & vbCrLf & vbCrLf & _
       "Pași următori:" & vbCrLf & _
       "1. Deschide VerificareExporturi.xls" & vbCrLf & _
       "2. Activează macro-urile când ești întrebat" & vbCrLf & _
       "3. Apasă Alt+F8 și rulează 'CreeazaButoane'" & vbCrLf & _
       "4. Configurează căile RE6 în sheet-ul Config" & vbCrLf & _
       "5. Gata de utilizare!", vbInformation, "Succes"

WScript.Quit

Function RGB(r, g, b)
    RGB = r + (g * 256) + (b * 65536)
End Function
