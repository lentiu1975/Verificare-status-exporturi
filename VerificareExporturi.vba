'==============================================================================
' VERIFICARE STATUS EXPORTURI - Aplicatie Excel VBA
' Versiune: 1.0
' Descriere: Cauta MRN-uri in registrele RE6 si extrage date
'==============================================================================

Option Explicit

' Constante pentru configurare
Public Const SHEET_CONFIG As String = "Config"
Public Const SHEET_REZULTATE As String = "Rezultate"
Public Const SHEET_IGNORATE As String = "Ignorate"
Public Const SHEET_SURSA As String = "DateSursa"

' Variabile globale
Public g_CaleRE6_2024 As String
Public g_CaleRE6_2025 As String
Public g_CaleFisierSursa As String

'==============================================================================
' MODUL: Initializare si Setup
'==============================================================================

Public Sub InitializeazaAplicatia()
    ' Creeaza sheet-urile necesare daca nu exista
    CreazaSheetDacaLipseste SHEET_CONFIG
    CreazaSheetDacaLipseste SHEET_REZULTATE
    CreazaSheetDacaLipseste SHEET_IGNORATE

    ' Configureaza sheet-ul Config
    ConfigureazaSheetConfig

    ' Configureaza sheet-ul Rezultate
    ConfigureazaSheetRezultate

    ' Configureaza sheet-ul Ignorate
    ConfigureazaSheetIgnorate

    MsgBox "Aplicatia a fost initializata cu succes!", vbInformation, "Verificare Exporturi"
End Sub

Private Sub CreazaSheetDacaLipseste(numeSh As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(numeSh)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = numeSh
    End If
End Sub

Private Sub ConfigureazaSheetConfig()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(SHEET_CONFIG)

    ' Curata si configureaza
    ws.Cells.Clear

    ' Titlu
    ws.Range("A1").Value = "CONFIGURARE APLICATIE - VERIFICARE STATUS EXPORTURI"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A1:F1").Merge

    ' Sectiunea Cai fisiere RE6
    ws.Range("A3").Value = "CAILE CATRE FISIERELE RE6:"
    ws.Range("A3").Font.Bold = True

    ws.Range("A4").Value = "Cale RE6 2024:"
    ws.Range("B4").Value = ""
    ws.Range("B4").Interior.Color = RGB(255, 255, 200)
    ws.Range("B4:D4").Merge

    ws.Range("A5").Value = "Cale RE6 2025:"
    ws.Range("B5").Value = ""
    ws.Range("B5").Interior.Color = RGB(255, 255, 200)
    ws.Range("B5:D5").Merge

    ' Sectiunea Configurare ani
    ws.Range("A7").Value = "CONFIGURARE ANI (pentru adaptare anuala):"
    ws.Range("A7").Font.Bold = True

    ws.Range("A8").Value = "Anul curent:"
    ws.Range("B8").Value = Year(Date)
    ws.Range("B8").Interior.Color = RGB(200, 255, 200)

    ws.Range("A9").Value = "Anul anterior:"
    ws.Range("B9").Value = Year(Date) - 1
    ws.Range("B9").Interior.Color = RGB(200, 255, 200)

    ' Sectiunea Mapare coloane RE6
    ws.Range("A11").Value = "CONFIGURARE TABELE RE6:"
    ws.Range("A11").Font.Bold = True

    ws.Range("A12").Value = "Prefix nume fisier RE6:"
    ws.Range("B12").Value = "REGISTRU INTRARE RE6 "
    ws.Range("B12:D12").Merge

    ws.Range("A13").Value = "Prefix nume tabela:"
    ws.Range("B13").Value = "REGISTRU INTRARE "
    ws.Range("B13:D13").Merge

    ws.Range("A15").Value = "COLOANE RE6 PENTRU EXTRAGERE:"
    ws.Range("A15").Font.Bold = True

    ws.Range("A16").Value = "Coloana cautare (MRN):"
    ws.Range("B16").Value = "MRN"

    ws.Range("A17").Value = "Coloana extragere 1:"
    ws.Range("B17").Value = "TIP DOC IESIRE"

    ws.Range("A18").Value = "Coloana extragere 2:"
    ws.Range("B18").Value = "NR DOC IESIRE"

    ws.Range("A19").Value = "Coloana extragere 3:"
    ws.Range("B19").Value = "NAVA IESIRE"

    ' Sectiunea Mapare coloane fisier sursa
    ws.Range("A21").Value = "CONFIGURARE FISIER SURSA:"
    ws.Range("A21").Font.Bold = True

    ws.Range("A22").Value = "Coloana MRN in sursa:"
    ws.Range("B22").Value = "C"
    ws.Range("B22").Interior.Color = RGB(200, 255, 200)

    ws.Range("A23").Value = "Coloana pentru denumire fisier:"
    ws.Range("B23").Value = "J"
    ws.Range("B23").Interior.Color = RGB(200, 255, 200)

    ws.Range("A24").Value = "Rand pentru denumire fisier:"
    ws.Range("B24").Value = 2
    ws.Range("B24").Interior.Color = RGB(200, 255, 200)

    ' Ajusteaza latimea coloanelor
    ws.Columns("A").ColumnWidth = 30
    ws.Columns("B").ColumnWidth = 40
    ws.Columns("C").ColumnWidth = 15
    ws.Columns("D").ColumnWidth = 15
End Sub

Private Sub ConfigureazaSheetRezultate()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(SHEET_REZULTATE)

    ' Curata
    ws.Cells.Clear

    ' Titlu
    ws.Range("A1").Value = "REZULTATE VERIFICARE EXPORTURI"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A1:J1").Merge

    ' Header tabel rezultate (va fi populat la incarcare)
    ws.Range("A3").Value = "Ignora"
    ws.Range("A3").Font.Bold = True
    ws.Range("A3").Interior.Color = RGB(200, 200, 200)

    ' Ajusteaza latimea coloanelor
    ws.Columns("A").ColumnWidth = 8
End Sub

Private Sub ConfigureazaSheetIgnorate()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(SHEET_IGNORATE)

    ' Pastreaza datele existente, doar adauga header daca lipseste
    If ws.Range("A1").Value = "" Then
        ws.Range("A1").Value = "MRN-URI IGNORATE"
        ws.Range("A1").Font.Bold = True
        ws.Range("A1").Font.Size = 12

        ws.Range("A2").Value = "MRN"
        ws.Range("B2").Value = "Data Ignorare"
        ws.Range("A2:B2").Font.Bold = True
        ws.Range("A2:B2").Interior.Color = RGB(200, 200, 200)

        ws.Columns("A").ColumnWidth = 25
        ws.Columns("B").ColumnWidth = 15
    End If
End Sub

'==============================================================================
' MODUL: Selectare Fisiere
'==============================================================================

Public Sub SelecteazaCaleRE6_2024()
    Dim caleFisier As String
    caleFisier = SelecteazaFisierMDB("Selecteaza fisierul RE6 2024")

    If caleFisier <> "" Then
        ThisWorkbook.Sheets(SHEET_CONFIG).Range("B4").Value = caleFisier
    End If
End Sub

Public Sub SelecteazaCaleRE6_2025()
    Dim caleFisier As String
    caleFisier = SelecteazaFisierMDB("Selecteaza fisierul RE6 2025")

    If caleFisier <> "" Then
        ThisWorkbook.Sheets(SHEET_CONFIG).Range("B5").Value = caleFisier
    End If
End Sub

Private Function SelecteazaFisierMDB(titlu As String) As String
    Dim fd As Object
    Set fd = Application.FileDialog(1) ' msoFileDialogFilePicker

    With fd
        .Title = titlu
        .Filters.Clear
        .Filters.Add "Fisiere Access", "*.mdb;*.accdb"
        .FilterIndex = 1
        .AllowMultiSelect = False

        If .Show = -1 Then
            SelecteazaFisierMDB = .SelectedItems(1)
        Else
            SelecteazaFisierMDB = ""
        End If
    End With
End Function

Public Sub IncarcaFisierSursa()
    Dim caleFisier As String
    Dim fd As Object

    Set fd = Application.FileDialog(1)

    With fd
        .Title = "Selecteaza fisierul sursa (Declaratii BVI)"
        .Filters.Clear
        .Filters.Add "Fisiere Excel", "*.xlsx;*.xls"
        .FilterIndex = 1
        .AllowMultiSelect = False

        If .Show = -1 Then
            caleFisier = .SelectedItems(1)
            g_CaleFisierSursa = caleFisier
            ImportaDateDinSursa caleFisier
        End If
    End With
End Sub

Private Sub ImportaDateDinSursa(caleFisier As String)
    Dim wbSursa As Workbook
    Dim wsSursa As Worksheet
    Dim wsRezultate As Worksheet
    Dim wsIgnorate As Worksheet
    Dim wsConfig As Worksheet

    Dim ultimulRand As Long
    Dim ultimaColoana As Long
    Dim i As Long, j As Long
    Dim colMRN As String
    Dim mrnValue As String
    Dim dictIgnorate As Object

    Application.ScreenUpdating = False

    Set wsRezultate = ThisWorkbook.Sheets(SHEET_REZULTATE)
    Set wsIgnorate = ThisWorkbook.Sheets(SHEET_IGNORATE)
    Set wsConfig = ThisWorkbook.Sheets(SHEET_CONFIG)

    ' Citeste configurarea
    colMRN = wsConfig.Range("B22").Value

    ' Incarca MRN-urile ignorate intr-un dictionary
    Set dictIgnorate = CreateObject("Scripting.Dictionary")
    Dim ultimulRandIgnorate As Long
    ultimulRandIgnorate = wsIgnorate.Cells(wsIgnorate.Rows.Count, "A").End(-4162).Row ' xlUp

    For i = 3 To ultimulRandIgnorate
        If wsIgnorate.Cells(i, 1).Value <> "" Then
            dictIgnorate(CStr(wsIgnorate.Cells(i, 1).Value)) = True
        End If
    Next i

    ' Deschide fisierul sursa
    Set wbSursa = Workbooks.Open(caleFisier, ReadOnly:=True)
    Set wsSursa = wbSursa.Sheets(1)

    ' Gaseste dimensiunile datelor
    ultimulRand = wsSursa.Cells(wsSursa.Rows.Count, colMRN).End(-4162).Row
    ultimaColoana = wsSursa.Cells(1, wsSursa.Columns.Count).End(-4159).Column ' xlToLeft

    ' Curata rezultatele anterioare (pastreaza randul 1-3)
    wsRezultate.Range("A3:Z" & wsRezultate.Rows.Count).Clear

    ' Adauga header pentru checkbox ignorare
    wsRezultate.Range("A3").Value = "Ignora"
    wsRezultate.Range("A3").Font.Bold = True
    wsRezultate.Range("A3").Interior.Color = RGB(200, 200, 200)

    ' Copiaza header-ul din sursa
    For j = 1 To ultimaColoana
        wsRezultate.Cells(3, j + 1).Value = wsSursa.Cells(1, j).Value
        wsRezultate.Cells(3, j + 1).Font.Bold = True
        wsRezultate.Cells(3, j + 1).Interior.Color = RGB(200, 200, 200)
    Next j

    ' Adauga coloanele pentru rezultatele din RE6
    wsRezultate.Cells(3, ultimaColoana + 2).Value = "TIP DOC IESIRE"
    wsRezultate.Cells(3, ultimaColoana + 3).Value = "NR DOC IESIRE"
    wsRezultate.Cells(3, ultimaColoana + 4).Value = "NAVA IESIRE"
    wsRezultate.Cells(3, ultimaColoana + 5).Value = "STATUS"

    wsRezultate.Range(wsRezultate.Cells(3, ultimaColoana + 2), wsRezultate.Cells(3, ultimaColoana + 5)).Font.Bold = True
    wsRezultate.Range(wsRezultate.Cells(3, ultimaColoana + 2), wsRezultate.Cells(3, ultimaColoana + 5)).Interior.Color = RGB(144, 238, 144)

    ' Copiaza datele din sursa (excluzand cele ignorate)
    Dim randDestinatie As Long
    randDestinatie = 4

    For i = 2 To ultimulRand
        mrnValue = CStr(wsSursa.Cells(i, colMRN).Value)

        ' Verifica daca MRN-ul este ignorat
        If Not dictIgnorate.Exists(mrnValue) Then
            ' Adauga checkbox pentru ignorare (simulat cu "[ ]")
            wsRezultate.Cells(randDestinatie, 1).Value = "[ ]"
            wsRezultate.Cells(randDestinatie, 1).HorizontalAlignment = -4108 ' xlCenter

            ' Copiaza datele din sursa
            For j = 1 To ultimaColoana
                wsRezultate.Cells(randDestinatie, j + 1).Value = wsSursa.Cells(i, j).Value
            Next j

            randDestinatie = randDestinatie + 1
        End If
    Next i

    ' Inchide fisierul sursa
    wbSursa.Close SaveChanges:=False

    ' Auto-fit coloane
    wsRezultate.Columns.AutoFit

    ' Salveaza numarul de coloane pentru utilizare ulterioara
    wsConfig.Range("E22").Value = ultimaColoana

    Application.ScreenUpdating = True

    MsgBox "Au fost incarcate " & (randDestinatie - 4) & " inregistrari." & vbNewLine & _
           "MRN-uri ignorate: " & dictIgnorate.Count, vbInformation, "Import Finalizat"
End Sub

'==============================================================================
' MODUL: Cautare in RE6
'==============================================================================

Public Sub RuleazaVerificarea()
    Dim wsRezultate As Worksheet
    Dim wsConfig As Worksheet
    Dim wsIgnorate As Worksheet

    Dim caleRE6_2024 As String
    Dim caleRE6_2025 As String
    Dim anCurent As Integer
    Dim anAnterior As Integer
    Dim prefixFisier As String
    Dim prefixTabela As String

    Dim colMRN As Integer
    Dim col1 As String, col2 As String, col3 As String
    Dim colCautare As String

    Dim ultimulRand As Long
    Dim ultimaColoanaSursa As Long
    Dim i As Long
    Dim mrnValue As String
    Dim anMRN As String
    Dim rezultat As Variant
    Dim gasit As Boolean

    Dim totalProcesate As Long
    Dim totalGasite As Long
    Dim totalNegasite As Long

    Application.ScreenUpdating = False

    Set wsRezultate = ThisWorkbook.Sheets(SHEET_REZULTATE)
    Set wsConfig = ThisWorkbook.Sheets(SHEET_CONFIG)
    Set wsIgnorate = ThisWorkbook.Sheets(SHEET_IGNORATE)

    ' Citeste configurarea
    caleRE6_2024 = wsConfig.Range("B4").Value
    caleRE6_2025 = wsConfig.Range("B5").Value
    anCurent = CInt(wsConfig.Range("B8").Value)
    anAnterior = CInt(wsConfig.Range("B9").Value)
    prefixFisier = wsConfig.Range("B12").Value
    prefixTabela = wsConfig.Range("B13").Value
    colCautare = wsConfig.Range("B16").Value
    col1 = wsConfig.Range("B17").Value
    col2 = wsConfig.Range("B18").Value
    col3 = wsConfig.Range("B19").Value
    colMRN = ColumnLetterToNumber(wsConfig.Range("B22").Value) + 1 ' +1 pentru coloana Ignora
    ultimaColoanaSursa = wsConfig.Range("E22").Value

    ' Validari
    If caleRE6_2025 = "" Then
        MsgBox "Va rugam selectati calea catre fisierul RE6 " & anCurent & "!", vbExclamation, "Eroare"
        Exit Sub
    End If

    ' Gaseste ultimul rand cu date
    ultimulRand = wsRezultate.Cells(wsRezultate.Rows.Count, colMRN).End(-4162).Row

    If ultimulRand < 4 Then
        MsgBox "Nu exista date de procesat. Va rugam incarcati mai intai fisierul sursa!", vbExclamation, "Eroare"
        Exit Sub
    End If

    totalProcesate = 0
    totalGasite = 0
    totalNegasite = 0

    ' Proceseaza fiecare rand
    For i = 4 To ultimulRand
        mrnValue = CStr(wsRezultate.Cells(i, colMRN).Value)

        If Len(mrnValue) >= 2 Then
            anMRN = Left(mrnValue, 2)
            gasit = False

            ' Logica de cautare bazata pe anul din MRN
            If anMRN = Right(CStr(anAnterior), 2) Then
                ' MRN cu anul anterior - cauta intai in RE6 anterior, apoi in cel curent
                If caleRE6_2024 <> "" Then
                    rezultat = CautaInRE6(caleRE6_2024, prefixTabela & anAnterior, _
                                         colCautare, mrnValue, col1, col2, col3)
                    If Not IsEmpty(rezultat(0)) Then
                        gasit = True
                    End If
                End If

                ' Daca nu a gasit, cauta in anul curent
                If Not gasit And caleRE6_2025 <> "" Then
                    rezultat = CautaInRE6(caleRE6_2025, prefixTabela & anCurent, _
                                         colCautare, mrnValue, col1, col2, col3)
                    If Not IsEmpty(rezultat(0)) Then
                        gasit = True
                    End If
                End If
            Else
                ' MRN cu anul curent sau alt an - cauta doar in RE6 curent
                rezultat = CautaInRE6(caleRE6_2025, prefixTabela & anCurent, _
                                     colCautare, mrnValue, col1, col2, col3)
                If Not IsEmpty(rezultat(0)) Then
                    gasit = True
                End If
            End If

            ' Scrie rezultatele
            If gasit Then
                wsRezultate.Cells(i, ultimaColoanaSursa + 2).Value = rezultat(0)
                wsRezultate.Cells(i, ultimaColoanaSursa + 3).Value = rezultat(1)
                wsRezultate.Cells(i, ultimaColoanaSursa + 4).Value = rezultat(2)
                wsRezultate.Cells(i, ultimaColoanaSursa + 5).Value = "Gasit"
                wsRezultate.Cells(i, ultimaColoanaSursa + 5).Interior.Color = RGB(144, 238, 144)
                totalGasite = totalGasite + 1
            Else
                wsRezultate.Cells(i, ultimaColoanaSursa + 2).Value = ""
                wsRezultate.Cells(i, ultimaColoanaSursa + 3).Value = ""
                wsRezultate.Cells(i, ultimaColoanaSursa + 4).Value = ""
                wsRezultate.Cells(i, ultimaColoanaSursa + 5).Value = "Negasit"
                wsRezultate.Cells(i, ultimaColoanaSursa + 5).Interior.Color = RGB(255, 255, 0)
                wsRezultate.Cells(i, colMRN).Interior.Color = RGB(255, 255, 0)
                totalNegasite = totalNegasite + 1
            End If

            totalProcesate = totalProcesate + 1
        End If
    Next i

    Application.ScreenUpdating = True

    MsgBox "Verificare finalizata!" & vbNewLine & vbNewLine & _
           "Total procesate: " & totalProcesate & vbNewLine & _
           "Gasite: " & totalGasite & vbNewLine & _
           "Negasite: " & totalNegasite, vbInformation, "Rezultate"
End Sub

Private Function CautaInRE6(caleFisier As String, numeTabela As String, _
                            colCautare As String, valoareCautata As String, _
                            col1 As String, col2 As String, col3 As String) As Variant

    Dim conn As Object
    Dim rs As Object
    Dim sql As String
    Dim rezultat(2) As Variant
    Dim connString As String
    Dim errMsg As String

    ' Initializeaza rezultatul
    rezultat(0) = Empty
    rezultat(1) = Empty
    rezultat(2) = Empty

    ' Verifica daca fisierul exista
    If Dir(caleFisier) = "" Then
        CautaInRE6 = rezultat
        Exit Function
    End If

    ' Creeaza conexiunea
    Set conn = CreateObject("ADODB.Connection")

    ' Incearca cu ACE 12.0 (Office 2010+)
    On Error Resume Next
    connString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & caleFisier & ";"
    conn.Open connString

    If Err.Number <> 0 Then
        Err.Clear
        ' Incearca cu ACE 16.0 (Office 2016+)
        connString = "Provider=Microsoft.ACE.OLEDB.16.0;Data Source=" & caleFisier & ";"
        conn.Open connString
    End If

    If Err.Number <> 0 Then
        Err.Clear
        ' Incearca cu Jet 4.0 (Office 32-bit vechi)
        connString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & caleFisier & ";"
        conn.Open connString
    End If

    If Err.Number <> 0 Then
        errMsg = Err.Description
        Err.Clear
        On Error GoTo 0
        MsgBox "Nu pot conecta la baza de date:" & vbNewLine & _
               caleFisier & vbNewLine & vbNewLine & _
               "Eroare: " & errMsg & vbNewLine & vbNewLine & _
               "Solutie: Instaleaza Microsoft Access Database Engine 2010 sau 2016", _
               vbCritical, "Eroare conexiune"
        CautaInRE6 = rezultat
        Exit Function
    End If

    On Error GoTo ErrorHandler

    ' Construieste query-ul
    sql = "SELECT [" & col1 & "], [" & col2 & "], [" & col3 & "] " & _
          "FROM [" & numeTabela & "] " & _
          "WHERE [" & colCautare & "] = '" & Replace(valoareCautata, "'", "''") & "'"

    ' Executa query-ul
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, conn, 0, 1 ' adOpenForwardOnly, adLockReadOnly

    If Not rs.EOF Then
        rezultat(0) = rs.Fields(0).Value
        rezultat(1) = rs.Fields(1).Value
        rezultat(2) = rs.Fields(2).Value
    End If

    rs.Close
    conn.Close

    Set rs = Nothing
    Set conn = Nothing

    CautaInRE6 = rezultat
    Exit Function

ErrorHandler:
    MsgBox "Eroare la cautare in RE6:" & vbNewLine & _
           "Tabela: " & numeTabela & vbNewLine & _
           "Eroare: " & Err.Description, vbExclamation, "Eroare"

    CautaInRE6 = rezultat

    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not conn Is Nothing Then conn.Close
    Set rs = Nothing
    Set conn = Nothing
End Function

'==============================================================================
' MODUL: Gestionare Ignorare Randuri
'==============================================================================

Public Sub ToggleIgnorareRand()
    Dim ws As Worksheet
    Dim celula As Range
    Dim mrnValue As String
    Dim colMRN As Integer

    Set ws = ThisWorkbook.Sheets(SHEET_REZULTATE)
    Set celula = Selection

    ' Verifica daca suntem pe sheet-ul corect si pe coloana de ignorare
    If ActiveSheet.Name <> SHEET_REZULTATE Then
        MsgBox "Va rugam selectati o celula din sheet-ul Rezultate!", vbExclamation
        Exit Sub
    End If

    If celula.Column <> 1 Or celula.Row < 4 Then
        MsgBox "Va rugam selectati o celula din coloana 'Ignora' (A), incepand de la randul 4!", vbExclamation
        Exit Sub
    End If

    colMRN = ColumnLetterToNumber(ThisWorkbook.Sheets(SHEET_CONFIG).Range("B22").Value) + 1
    mrnValue = ws.Cells(celula.Row, colMRN).Value

    ' Toggle starea
    If celula.Value = "[ ]" Then
        celula.Value = "[X]"
        celula.Interior.Color = RGB(255, 200, 200)
        ws.Rows(celula.Row).Font.Strikethrough = True
        AdaugaMRNIgnorat mrnValue
    Else
        celula.Value = "[ ]"
        celula.Interior.ColorIndex = 0
        ws.Rows(celula.Row).Font.Strikethrough = False
        SteargeMRNIgnorat mrnValue
    End If
End Sub

Private Sub AdaugaMRNIgnorat(mrnValue As String)
    Dim ws As Worksheet
    Dim ultimulRand As Long

    Set ws = ThisWorkbook.Sheets(SHEET_IGNORATE)

    ' Verifica daca exista deja
    ultimulRand = ws.Cells(ws.Rows.Count, "A").End(-4162).Row

    Dim i As Long
    For i = 3 To ultimulRand
        If CStr(ws.Cells(i, 1).Value) = mrnValue Then
            Exit Sub ' Exista deja
        End If
    Next i

    ' Adauga la sfarsitul listei
    ws.Cells(ultimulRand + 1, 1).Value = mrnValue
    ws.Cells(ultimulRand + 1, 2).Value = Date
End Sub

Private Sub SteargeMRNIgnorat(mrnValue As String)
    Dim ws As Worksheet
    Dim ultimulRand As Long
    Dim i As Long

    Set ws = ThisWorkbook.Sheets(SHEET_IGNORATE)
    ultimulRand = ws.Cells(ws.Rows.Count, "A").End(-4162).Row

    For i = 3 To ultimulRand
        If CStr(ws.Cells(i, 1).Value) = mrnValue Then
            ws.Rows(i).Delete
            Exit Sub
        End If
    Next i
End Sub

'==============================================================================
' MODUL: Export Rezultate
'==============================================================================

Public Sub ExportaRezultate()
    Dim wsRezultate As Worksheet
    Dim wsConfig As Worksheet
    Dim wbNou As Workbook
    Dim wsNou As Worksheet

    Dim colDenumire As String
    Dim randDenumire As Integer
    Dim denumireFisier As String
    Dim caleExport As String

    Dim ultimulRand As Long
    Dim ultimaColoana As Long
    Dim colMRN As Integer
    Dim i As Long
    Dim randDestinatie As Long

    Application.ScreenUpdating = False

    Set wsRezultate = ThisWorkbook.Sheets(SHEET_REZULTATE)
    Set wsConfig = ThisWorkbook.Sheets(SHEET_CONFIG)

    ' Citeste configurarea pentru denumire
    colDenumire = wsConfig.Range("B23").Value
    randDenumire = CInt(wsConfig.Range("B24").Value)

    ' Construieste denumirea fisierului
    ' Coloana pentru denumire + 1 (pentru coloana Ignora)
    denumireFisier = CStr(wsRezultate.Cells(randDenumire + 2, ColumnLetterToNumber(colDenumire) + 1).Value)
    denumireFisier = CurataDenumireFisier(denumireFisier)
    denumireFisier = denumireFisier & "_" & Format(Date, "YYYY-MM-DD") & ".xls"

    ' Solicita locatia de salvare
    Dim fd As Object
    Set fd = Application.FileDialog(2) ' msoFileDialogSaveAs

    With fd
        .Title = "Salveaza rezultatele"
        .InitialFileName = denumireFisier
        .FilterIndex = 1

        If .Show = -1 Then
            caleExport = .SelectedItems(1)
            If Right(LCase(caleExport), 4) <> ".xls" Then
                caleExport = caleExport & ".xls"
            End If
        Else
            Application.ScreenUpdating = True
            Exit Sub
        End If
    End With

    ' Creeaza workbook nou
    Set wbNou = Workbooks.Add
    Set wsNou = wbNou.Sheets(1)
    wsNou.Name = "Rezultate Export"

    ' Gaseste dimensiunile datelor
    ultimulRand = wsRezultate.Cells(wsRezultate.Rows.Count, 2).End(-4162).Row
    ultimaColoana = wsRezultate.Cells(3, wsRezultate.Columns.Count).End(-4159).Column
    colMRN = ColumnLetterToNumber(wsConfig.Range("B22").Value) + 1

    ' Copiaza header-ul (fara coloana Ignora)
    For i = 2 To ultimaColoana
        wsNou.Cells(1, i - 1).Value = wsRezultate.Cells(3, i).Value
        wsNou.Cells(1, i - 1).Font.Bold = True
        wsNou.Cells(1, i - 1).Interior.Color = RGB(200, 200, 200)
    Next i

    ' Copiaza doar randurile neignorate
    randDestinatie = 2
    For i = 4 To ultimulRand
        If wsRezultate.Cells(i, 1).Value = "[ ]" Then
            Dim j As Long
            For j = 2 To ultimaColoana
                wsNou.Cells(randDestinatie, j - 1).Value = wsRezultate.Cells(i, j).Value

                ' Copiaza si formatarea pentru celulele colorate
                If wsRezultate.Cells(i, j).Interior.Color = RGB(255, 255, 0) Then
                    wsNou.Cells(randDestinatie, j - 1).Interior.Color = RGB(255, 255, 0)
                ElseIf wsRezultate.Cells(i, j).Interior.Color = RGB(144, 238, 144) Then
                    wsNou.Cells(randDestinatie, j - 1).Interior.Color = RGB(144, 238, 144)
                End If
            Next j
            randDestinatie = randDestinatie + 1
        End If
    Next i

    ' Auto-fit coloane
    wsNou.Columns.AutoFit

    ' Salveaza ca .xls
    Application.DisplayAlerts = False
    wbNou.SaveAs Filename:=caleExport, FileFormat:=56 ' xlExcel8 = .xls
    Application.DisplayAlerts = True

    wbNou.Close SaveChanges:=False

    Application.ScreenUpdating = True

    MsgBox "Fisierul a fost exportat cu succes!" & vbNewLine & vbNewLine & _
           "Locatie: " & caleExport & vbNewLine & _
           "Randuri exportate: " & (randDestinatie - 2), vbInformation, "Export Finalizat"
End Sub

Private Function CurataDenumireFisier(denumire As String) As String
    Dim caractereInterzise As String
    Dim i As Integer

    caractereInterzise = "\/:*?""<>|"

    For i = 1 To Len(caractereInterzise)
        denumire = Replace(denumire, Mid(caractereInterzise, i, 1), "_")
    Next i

    CurataDenumireFisier = Trim(denumire)
End Function

'==============================================================================
' MODUL: Functii Utilitare
'==============================================================================

Private Function ColumnLetterToNumber(colLetter As String) As Integer
    Dim i As Integer
    Dim result As Integer

    colLetter = UCase(colLetter)
    result = 0

    For i = 1 To Len(colLetter)
        result = result * 26 + (Asc(Mid(colLetter, i, 1)) - Asc("A") + 1)
    Next i

    ColumnLetterToNumber = result
End Function

'==============================================================================
' MODUL: Evenimente Workbook (pentru ThisWorkbook)
'==============================================================================

' Adaugati acest cod in modulul ThisWorkbook:
'
' Private Sub Workbook_Open()
'     ' Verifica daca sheet-urile exista, daca nu, initializeaza
'     Dim ws As Worksheet
'     On Error Resume Next
'     Set ws = ThisWorkbook.Sheets(SHEET_CONFIG)
'     On Error GoTo 0
'
'     If ws Is Nothing Then
'         InitializeazaAplicatia
'     End If
' End Sub

'==============================================================================
' MODUL: Creare Butoane (rulati o singura data)
'==============================================================================

Public Sub CreeazaButoane()
    Dim ws As Worksheet
    Dim btn As Button

    Set ws = ThisWorkbook.Sheets(SHEET_REZULTATE)

    ' Sterge butoanele existente
    Dim shp As Shape
    For Each shp In ws.Shapes
        If shp.Type = 8 Then shp.Delete ' msoFormControl
    Next shp

    ' Buton Incarca Fisier Sursa
    Set btn = ws.Buttons.Add(10, 30, 120, 25)
    With btn
        .OnAction = "IncarcaFisierSursa"
        .Caption = "Incarca Fisier Sursa"
        .Name = "btnIncarca"
    End With

    ' Buton Ruleaza Verificarea
    Set btn = ws.Buttons.Add(140, 30, 120, 25)
    With btn
        .OnAction = "RuleazaVerificarea"
        .Caption = "Ruleaza Verificarea"
        .Name = "btnRuleaza"
    End With

    ' Buton Exporta Rezultate
    Set btn = ws.Buttons.Add(270, 30, 120, 25)
    With btn
        .OnAction = "ExportaRezultate"
        .Caption = "Exporta Rezultate"
        .Name = "btnExporta"
    End With

    ' Buton Toggle Ignorare
    Set btn = ws.Buttons.Add(400, 30, 130, 25)
    With btn
        .OnAction = "ToggleIgnorareRand"
        .Caption = "Marcheaza/Demarcheaza"
        .Name = "btnIgnora"
    End With

    ' Butoane pe sheet-ul Config
    Set ws = ThisWorkbook.Sheets(SHEET_CONFIG)

    ' Sterge butoanele existente
    For Each shp In ws.Shapes
        If shp.Type = 8 Then shp.Delete
    Next shp

    ' Buton Selecteaza RE6 2024
    Set btn = ws.Buttons.Add(350, 55, 100, 20)
    With btn
        .OnAction = "SelecteazaCaleRE6_2024"
        .Caption = "Selecteaza..."
        .Name = "btnRE6_2024"
    End With

    ' Buton Selecteaza RE6 2025
    Set btn = ws.Buttons.Add(350, 75, 100, 20)
    With btn
        .OnAction = "SelecteazaCaleRE6_2025"
        .Caption = "Selecteaza..."
        .Name = "btnRE6_2025"
    End With

    MsgBox "Butoanele au fost create cu succes!", vbInformation
End Sub
