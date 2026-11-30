Attribute VB_Name = "PortfelHistoria"
Option Explicit

' ---------------------------------------------------------------------------
' WCZYTANIE EKSPORTÓW BROKERÓW (przycisk WCZYTAJ EKSPORTY w arkuszu Analiza)
' Te same pliki zasilaj¹: dywidendy, wyniki sprzeda¿y, nowe transakcje (PortfelImport)
' oraz historiê wartoœci portfela:
' Na koniec ka¿dego miesi¹ca (od pierwszej wp³aty do pierwszego zapisu historii):
'   wartoœæ = liczba jednostek z transakcji × kurs zamkniêcia z Yahoo (w PLN) + gotówka,
'   wp³aty netto = wp³aty - wyp³aty (wydatki kart¹ jak wyp³aty, cashback jak wp³ata).
' Operacje z wczytanych plików zapisuj¹ siê w ukrytym arkuszu "Historia operacji"
' (tabela OperacjeHistoria) - kolejne pliki s¹ dopisywane, powtórzone operacje
' pomijane. Wycena zawsze liczy siê ze WSZYSTKICH zapisanych operacji.
' Punkty trafiaj¹ do tabeli HistoriaPortfela (godzina 23:59 = punkt odtworzony)
' i do tabeli WycenaMiesieczna w arkuszu Historia.
' Pliki s¹ czytane tylko lokalnie - nic nie jest nigdzie wysy³ane.
' ---------------------------------------------------------------------------
Public Const HIST_SHEET As String = "Historia operacji"   ' "Historia" jest nazw¹ zastrze¿on¹ w Excelu
Private Const OPS_TABLE As String = "OperacjeHistoria"
Private Const VAL_TABLE As String = "WycenaMiesieczna"
' Pozycje w tablicy operacji (= kolejnoœæ kolumn tabeli OperacjeHistoria).
Private Const EV_DATE As Long = 0
Private Const EV_BROKER As Long = 1
Private Const EV_TYPE As Long = 2
Private Const EV_KEY As Long = 3
Private Const EV_SYM As Long = 4
Private Const EV_UNITS As Long = 5
Private Const EV_CUR As Long = 6
Private Const EV_CASH As Long = 7
Private Const EV_DEP As Long = 8
Private Const EV_PRICE As Long = 9
Private Const EV_ID As Long = 10
Private Const EV_COUNT As Long = 11
Private evBroker As String
Private evType As String
Private evId As String
Private evSeq As Long

Public Sub WczytajEksporty()
    Dim files As Variant, f As Variant
    Dim events As Collection
    Dim nT As Long, nX As Long
    Dim lo As ListObject
    Dim firstReal As Date, firstEv As Date, d As Date
    Dim points As Collection
    Dim syms As Object, series As Object, fxSeries As Object
    Dim ev As Variant, key As Variant, cur As Variant
    Dim units As Object, cash As Object, lastTrade As Object
    Dim depPln As Double, value As Double, px As Double, fx As Double
    Dim rowsOut As Collection
    Dim fallback As Object
    Dim i As Long, r As Long
    Dim msg As String
    Dim dts() As Date, pxs() As Double, cnt As Long, fxCur As String
    Dim lastPoint As Variant
    Dim nNew As Long
    Dim csvFiles As Variant, xlsxFiles As Variant
    Dim importInfo As String

    files = Application.GetOpenFilename("Eksporty brokerów (*.csv;*.xlsx),*.csv;*.xlsx", , _
            "Wybierz eksporty: CSV z Trading 212 i XLSX z XTB (najlepiej wszystkie naraz)", , True)

    On Error GoTo Failed
    Application.ScreenUpdating = False
    If IsArray(files) Then
        Set events = New Collection
        For Each f In files
            Application.StatusBar = "Czytanie " & Dir$(CStr(f)) & "..."
            If LCase$(Right$(CStr(f), 4)) = ".csv" Then
                nT = nT + ReadT212Events(CStr(f), events)
            Else
                nX = nX + ReadXtbEvents(CStr(f), events)
            End If
        Next f
        nNew = StoreEvents(events)
        ' Te same pliki: dywidendy, wyniki sprzeda¿y i nowe transakcje (dawne IMPORT T212 / XTB).
        csvFiles = FilesWithExt(files, ".csv")
        xlsxFiles = FilesWithExt(files, ".xlsx")
        If IsArray(csvFiles) Then
            Application.StatusBar = "Import Trading 212 (dywidendy, transakcje)..."
            ImportTrading212 csvFiles, True
            importInfo = importInfo & vbCrLf & LastImportSummary & vbCrLf
        End If
        If IsArray(xlsxFiles) Then
            Application.StatusBar = "Import XTB (dywidendy, transakcje)..."
            ImportXTB xlsxFiles, True
            importInfo = importInfo & vbCrLf & LastImportSummary & vbCrLf
        End If
        Application.ScreenUpdating = False
    Else
        If MsgBox("Nie wybrano plików. Przeliczyæ historiê z operacji zapisanych wczeœniej w arkuszu Historia?", _
                  vbQuestion + vbYesNo, "Historia portfela") <> vbYes Then GoTo Done
    End If
    Set events = LoadEvents()
    If events.Count = 0 Then Err.Raise vbObjectError + 700, , "brak zapisanych operacji - wybierz pliki z eksportów."

    ' Zakres: od miesi¹ca pierwszej operacji do pierwszego prawdziwego zapisu historii.
    Set lo = GetHistoryTable()
    If lo Is Nothing Then Err.Raise vbObjectError + 701, , "brak tabeli historii - uruchom InstallPortfolioTools."
    firstReal = Date + 1
    For i = 1 To lo.ListRows.Count
        If IsDate(lo.ListRows(i).Range.Cells(1, 1).Value) Then
            d = CDate(lo.ListRows(i).Range.Cells(1, 1).Value)
            If Not IsRebuiltPoint(d) And d < firstReal Then firstReal = Int(CDbl(d))
        End If
    Next i
    firstEv = Date + 1
    For Each ev In events
        If ev(EV_DATE) < firstEv Then firstEv = ev(EV_DATE)
    Next ev
    Set points = New Collection
    d = DateSerial(Year(firstEv), Month(firstEv) + 1, 0)
    Do While d < firstReal
        points.Add d
        d = DateSerial(Year(d), Month(d) + 2, 0)
    Loop
    If points.Count = 0 Then Err.Raise vbObjectError + 702, , "operacje z plików nie s¹ wczeœniejsze ni¿ historia portfela."

    ' Kursy instrumentów i walut z Yahoo (w PLN).
    Set syms = CreateObject("Scripting.Dictionary")
    Set fxSeries = CreateObject("Scripting.Dictionary")
    For Each ev In events
        If Len(ev(EV_KEY)) > 0 Then syms(ev(EV_KEY)) = ev(EV_SYM)
        If ev(EV_CUR) <> "PLN" Then fxSeries(ev(EV_CUR)) = Empty
    Next ev
    Set series = CreateObject("Scripting.Dictionary")
    Set fallback = CreateObject("Scripting.Dictionary")
    i = 0
    For Each key In syms.keys
        i = i + 1
        Application.StatusBar = "Kursy historyczne " & i & "/" & syms.Count & ": " & syms(key)
        If GetSeriesInPLN(CStr(syms(key)), firstEv - 10, dts, pxs, cnt) Then
            series(key) = Array(dts, pxs, cnt)
        Else
            fallback(key) = syms(key)
        End If
    Next key
    For Each cur In fxSeries.keys
        Application.StatusBar = "Kursy walut: " & cur
        If GetYahooSeries(CStr(cur) & "PLN=X", firstEv - 10, dts, pxs, cnt, fxCur) Then
            fxSeries(cur) = Array(dts, pxs, cnt)
        Else
            Err.Raise vbObjectError + 703, , "nie uda³o siê pobraæ kursu " & cur & "/PLN z Yahoo."
        End If
    Next cur

    ' Wycena na koniec ka¿dego miesi¹ca.
    Set rowsOut = New Collection
    For Each lastPoint In points
        d = lastPoint
        Set units = CreateObject("Scripting.Dictionary")
        Set cash = CreateObject("Scripting.Dictionary")
        Set lastTrade = CreateObject("Scripting.Dictionary")
        depPln = 0
        For Each ev In events
            If ev(EV_DATE) <= d Then
                If Len(ev(EV_KEY)) > 0 Then
                    units(ev(EV_KEY)) = units(ev(EV_KEY)) + ev(EV_UNITS)
                    If ev(EV_PRICE) > 0 Then lastTrade(ev(EV_KEY)) = ev(EV_PRICE)
                End If
                cash(ev(EV_CUR)) = cash(ev(EV_CUR)) + ev(EV_CASH)
                If ev(EV_DEP) <> 0 Then depPln = depPln + ev(EV_DEP) * FxAt(fxSeries, CStr(ev(EV_CUR)), ev(EV_DATE))
            End If
        Next ev
        value = 0
        For Each key In units.keys
            If units(key) > 0.000001 Then
                px = 0
                If series.Exists(key) Then px = SeriesAt(series(key), d)
                If px <= 0 And lastTrade.Exists(key) Then
                    px = lastTrade(key)
                    fallback(key) = syms(key)
                End If
                value = value + units(key) * px
            End If
        Next key
        For Each cur In cash.keys
            fx = FxAt(fxSeries, CStr(cur), d)
            value = value + cash(cur) * fx
        Next cur
        If value > 0 Then rowsOut.Add Array(d + TimeSerial(23, 59, 0), Round(value, 2), Round(depPln, 2))
    Next lastPoint
    Application.StatusBar = False

    ' Zapis: usuñ poprzednio odtworzone punkty, wstaw nowe na pocz¹tek tabeli.
    For i = lo.ListRows.Count To 1 Step -1
        If IsDate(lo.ListRows(i).Range.Cells(1, 1).Value) Then
            If IsRebuiltPoint(CDate(lo.ListRows(i).Range.Cells(1, 1).Value)) Then lo.ListRows(i).Delete
        End If
    Next i
    For i = rowsOut.Count To 1 Step -1
        If lo.ListRows.Count = 0 Then
            r = lo.ListRows.Add.Index
        Else
            r = lo.ListRows.Add(1).Index
        End If
        lo.ListRows(r).Range.Cells(1, 1).Value = rowsOut(i)(0)
        lo.ListRows(r).Range.Cells(1, 2).Value = rowsOut(i)(1)
        lo.ListRows(r).Range.Cells(1, 3).Value = rowsOut(i)(2)
    Next i
    lo.ListColumns(1).DataBodyRange.NumberFormat = "dd.mm.yyyy hh:mm"

    Application.StatusBar = "Przeliczanie historii i indeksów..."
    SetupHistoryColumns
    SyncBenchmarks False
    Application.Calculate
    If IsArray(files) Then
        Application.StatusBar = "Odœwie¿anie Dashboardu i dywidend..."
        BuildDashboard
        BuildDividendsSheet
        SyncDividends True
        RecordPortfolioSnapshot
        Application.Calculate
    End If
    RefreshDashboardVisuals
    Application.StatusBar = False
    Application.ScreenUpdating = True

    WriteValuationTable rowsOut
    msg = "Odtworzono " & rowsOut.Count & " punktów (koniec ka¿dego miesi¹ca od " & Format$(points(1), "mm.yyyy") & ")." & vbCrLf & _
          "Zapisane operacje: " & events.Count & " (nowe z tych plików: " & nNew & ")." & vbCrLf & _
          BrokerSummary(events)
    If rowsOut.Count > 0 Then
        msg = msg & vbCrLf & "Ostatni punkt (" & Format$(rowsOut(rowsOut.Count)(0), "dd.mm.yyyy") & "): wartoœæ " & _
              Format$(rowsOut(rowsOut.Count)(1), "#,##0.00") & " z³, wp³aty netto " & Format$(rowsOut(rowsOut.Count)(2), "#,##0.00") & " z³."
    End If
    If fallback.Count > 0 Then
        msg = msg & vbCrLf & vbCrLf & "Bez notowañ z Yahoo (wycena po cenie ostatniej transakcji):"
        For Each key In fallback.keys
            msg = msg & " " & fallback(key)
        Next key
    End If
    If Len(importInfo) > 0 Then msg = msg & vbCrLf & importInfo
    MsgBox msg, vbInformation, "Wczytanie eksportów"
Done:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Exit Sub

Failed:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Odtwarzanie historii przerwane: " & Err.Description, vbExclamation, "Historia portfela"
End Sub

' Ile operacji i z jakiego okresu jest zapisanych dla ka¿dego brokera.
Private Function BrokerSummary(ByVal events As Collection) As String
    Dim info As Object
    Dim ev As Variant, b As Variant
    Dim a As Variant
    Set info = CreateObject("Scripting.Dictionary")
    For Each ev In events
        b = CStr(ev(EV_BROKER))
        If Not info.Exists(b) Then
            info(b) = Array(0&, ev(EV_DATE), ev(EV_DATE))
        End If
        a = info(b)
        a(0) = a(0) + 1
        If ev(EV_DATE) < a(1) Then a(1) = ev(EV_DATE)
        If ev(EV_DATE) > a(2) Then a(2) = ev(EV_DATE)
        info(b) = a
    Next ev
    For Each b In info.keys
        BrokerSummary = BrokerSummary & "  " & b & ": " & info(b)(0) & " operacji, " & _
                        Format$(info(b)(1), "dd.mm.yyyy") & " - " & Format$(info(b)(2), "dd.mm.yyyy") & vbCrLf
    Next b
End Function

' Pliki z listy (z okna wyboru) o danym rozszerzeniu; Empty gdy brak.
Private Function FilesWithExt(ByVal files As Variant, ByVal ext As String) As Variant
    Dim f As Variant
    Dim out() As Variant
    Dim n As Long
    For Each f In files
        If LCase$(Right$(CStr(f), Len(ext))) = ext Then
            n = n + 1
            ReDim Preserve out(1 To n)
            out(n) = f
        End If
    Next f
    If n > 0 Then FilesWithExt = out
End Function

Private Function IsRebuiltPoint(ByVal d As Date) As Boolean
    IsRebuiltPoint = (Abs((CDbl(d) - Int(CDbl(d))) - CDbl(TimeSerial(23, 59, 0))) < 0.00001)
End Function

Private Function SeriesAt(ByVal s As Variant, ByVal d As Date) As Double
    SeriesAt = PriceAt(s(0), s(1), s(2), d)
End Function

Private Function FxAt(ByVal fxSeries As Object, ByVal cur As String, ByVal d As Date) As Double
    FxAt = 1
    If cur = "PLN" Or Len(cur) = 0 Then Exit Function
    If fxSeries.Exists(cur) Then
        If IsArray(fxSeries(cur)) Then FxAt = SeriesAt(fxSeries(cur), d)
    End If
    If FxAt <= 0 Then FxAt = 1
End Function

Private Sub AddEvent(ByVal events As Collection, ByVal d As Date, ByVal key As String, ByVal units As Double, _
                     ByVal cur As String, ByVal cashDelta As Double, ByVal depDelta As Double, _
                     ByVal sym As String, ByVal pricePln As Double)
    ' Broker, typ i identyfikator ustawia czytaj¹cy plik (zmienne modu³u).
    Dim ev(0 To 10) As Variant
    evSeq = evSeq + 1
    ev(EV_DATE) = d
    ev(EV_BROKER) = evBroker
    ev(EV_TYPE) = evType
    ev(EV_KEY) = key
    ev(EV_SYM) = sym
    ev(EV_UNITS) = units
    ev(EV_CUR) = UCase$(cur)
    ev(EV_CASH) = cashDelta
    ev(EV_DEP) = depDelta
    ev(EV_PRICE) = pricePln
    ev(EV_ID) = evId & "#" & evSeq
    events.Add ev
End Sub

' Arkusz "Historia" (ukryty) z tabelami operacji i wyceny.
Private Function HistorySheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HIST_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        On Error Resume Next
        ws.Name = HIST_SHEET
        If Err.Number <> 0 Then
            On Error GoTo 0
            Application.DisplayAlerts = False
            ws.Delete
            Application.DisplayAlerts = True
            Err.Raise vbObjectError + 710, , "nie uda³o siê utworzyæ arkusza """ & HIST_SHEET & """."
        End If
        On Error GoTo 0
    End If
    ws.Visible = xlSheetHidden
    Set HistorySheet = ws
End Function

Private Function OpsTable() As ListObject
    Set OpsTable = EnsureTable(HistorySheet(), OPS_TABLE, "A1", Array("Data", "Broker", "Typ", "Instrument", "Symbol Yahoo", _
                   "Jednostki", "Waluta", "Gotówka", "Wp³ata", "Cena PLN", "Klucz"))
End Function

' Dopisuje operacje, których jeszcze nie ma (po kluczu). Zwraca liczbê nowych.
Private Function StoreEvents(ByVal events As Collection) As Long
    Dim lo As ListObject
    Dim keys As Object
    Dim data As Variant
    Dim out() As Variant
    Dim ev As Variant
    Dim i As Long, j As Long, n As Long, n0 As Long
    Dim firstCell As Range

    If events.Count = 0 Then Exit Function
    Set lo = OpsTable()
    Set keys = CreateObject("Scripting.Dictionary")
    n0 = 0
    If Not lo.DataBodyRange Is Nothing Then
        data = lo.DataBodyRange.Value
        For i = 1 To UBound(data, 1)
            If Len(CStr(data(i, EV_ID + 1))) > 0 Then
                keys(CStr(data(i, EV_ID + 1))) = True
                n0 = i
            End If
        Next i
    End If
    ReDim out(1 To events.Count, 1 To EV_COUNT)
    For Each ev In events
        If Not keys.Exists(CStr(ev(EV_ID))) Then
            keys(CStr(ev(EV_ID))) = True
            n = n + 1
            For j = 0 To EV_COUNT - 1
                out(n, j + 1) = ev(j)
            Next j
        End If
    Next ev
    If n > 0 Then
        Set firstCell = lo.HeaderRowRange.Cells(1, 1).Offset(n0 + 1, 0)
        lo.Parent.Range(firstCell, firstCell.Offset(n - 1, EV_COUNT - 1)).Value = SliceRows(out, n)
        lo.Resize lo.HeaderRowRange.Resize(n0 + n + 1)
        lo.ListColumns(1).DataBodyRange.NumberFormat = "dd.mm.yyyy"
    End If
    StoreEvents = n
End Function

Private Function SliceRows(ByVal arr As Variant, ByVal n As Long) As Variant
    Dim res() As Variant
    Dim i As Long, j As Long
    ReDim res(1 To n, 1 To UBound(arr, 2))
    For i = 1 To n
        For j = 1 To UBound(arr, 2)
            res(i, j) = arr(i, j)
        Next j
    Next i
    SliceRows = res
End Function

Private Function LoadEvents() As Collection
    Dim lo As ListObject
    Dim data As Variant
    Dim i As Long, j As Long
    Dim ev() As Variant
    Set LoadEvents = New Collection
    Set lo = OpsTable()
    If lo.DataBodyRange Is Nothing Then Exit Function
    data = lo.DataBodyRange.Value
    For i = 1 To UBound(data, 1)
        If IsDate(data(i, 1)) Then
            ReDim ev(0 To EV_COUNT - 1)
            For j = 0 To EV_COUNT - 1
                ev(j) = data(i, j + 1)
            Next j
            ev(EV_DATE) = CDate(ev(EV_DATE))
            ev(EV_KEY) = CStr(ev(EV_KEY))
            ev(EV_SYM) = CStr(ev(EV_SYM))
            ev(EV_CUR) = CStr(ev(EV_CUR))
            ev(EV_UNITS) = NumVal(ev(EV_UNITS))
            ev(EV_CASH) = NumVal(ev(EV_CASH))
            ev(EV_DEP) = NumVal(ev(EV_DEP))
            ev(EV_PRICE) = NumVal(ev(EV_PRICE))
            LoadEvents.Add ev
        End If
    Next i
End Function

' Wynik wyceny (do wgl¹du) w arkuszu Historia.
Private Sub WriteValuationTable(ByVal rowsOut As Collection)
    Dim lo As ListObject
    Dim out() As Variant
    Dim i As Long
    Set lo = EnsureTable(HistorySheet(), VAL_TABLE, "N1", Array("Koniec miesi¹ca", "Wartoœæ portfela", "Wp³aty netto"))
    lo.Parent.Range(lo.HeaderRowRange.Cells(1, 1).Offset(1, 0), lo.HeaderRowRange.Cells(1, 3).Offset(2000, 0)).ClearContents
    If rowsOut.Count = 0 Then Exit Sub
    ReDim out(1 To rowsOut.Count, 1 To 3)
    For i = 1 To rowsOut.Count
        out(i, 1) = Int(CDbl(rowsOut(i)(0)))
        out(i, 2) = rowsOut(i)(1)
        out(i, 3) = rowsOut(i)(2)
    Next i
    lo.Resize lo.HeaderRowRange.Resize(rowsOut.Count + 1)
    lo.DataBodyRange.Value = out
    lo.ListColumns(1).DataBodyRange.NumberFormat = "mm.yyyy"
    lo.ListColumns(2).DataBodyRange.NumberFormat = "#,##0.00"
    lo.ListColumns(3).DataBodyRange.NumberFormat = "#,##0.00"
End Sub

' Trading 212: CSV z historii konta.
Private Function ReadT212Events(ByVal path As String, ByVal events As Collection) As Long
    Dim lines As Variant, header As Variant, fields As Variant
    Dim col As Object
    Dim i As Long, j As Long
    Dim action As String, ticker As String, priceCur As String, totalCur As String
    Dim total As Double, shares As Double, d As Date
    Dim key As String, sym As String
    Dim curFrom As String, curTo As String

    lines = Split(Replace(ReadUtf8File(path), vbCrLf, vbLf), vbLf)
    If UBound(lines) < 1 Then Exit Function
    header = SplitCsvLine(CStr(lines(0)))
    Set col = CreateObject("Scripting.Dictionary")
    For j = LBound(header) To UBound(header)
        col(CStr(header(j))) = j
    Next j
    If Not col.Exists("Action") Or Not col.Exists("Total") Then Exit Function

    For i = 1 To UBound(lines)
        If Len(Trim$(CStr(lines(i)))) > 0 Then
            fields = SplitCsvLine(CStr(lines(i)))
            action = LCase$(CsvField(fields, col, "Action"))
            d = ParseT212Date(CsvField(fields, col, "Time (UTC)"))
            total = NumVal(CsvField(fields, col, "Total"))
            totalCur = CsvField(fields, col, "Currency (Total)")
            If Len(totalCur) = 0 Then totalCur = "PLN"
            ticker = CsvField(fields, col, "Ticker")
            priceCur = CsvField(fields, col, "Currency (Price / share)")
            shares = NumVal(CsvField(fields, col, "No. of shares"))
            key = "T:" & ticker
            sym = T212Symbol(ticker, priceCur)
            evBroker = "Trading 212"
            evType = CsvField(fields, col, "Action")
            evId = "T212|" & CsvField(fields, col, "Action") & "|" & CsvField(fields, col, "Time (UTC)") & "|" & ticker & "|" & _
                   CsvField(fields, col, "Total") & "|" & CsvField(fields, col, "No. of shares") & "|" & CsvField(fields, col, "ID")
            evSeq = 0

            If InStr(action, "buy") > 0 And Len(ticker) > 0 Then
                AddEvent events, d, key, shares, totalCur, -Abs(total), 0, sym, IIf(shares > 0 And totalCur = "PLN", Abs(total) / shares, 0)
            ElseIf InStr(action, "sell") > 0 And Len(ticker) > 0 Then
                AddEvent events, d, key, -shares, totalCur, Abs(total), 0, sym, IIf(shares > 0 And totalCur = "PLN", Abs(total) / shares, 0)
            ElseIf action = "deposit" Then
                AddEvent events, d, "", 0, totalCur, Abs(total), Abs(total), "", 0
            ElseIf action = "withdrawal" Then
                AddEvent events, d, "", 0, totalCur, -Abs(total), -Abs(total), "", 0
            ElseIf action = "card debit" Or action = "spending cashback" Then
                ' Wariant A: wydatki kart¹ jak wyp³ata, cashback jak wp³ata.
                AddEvent events, d, "", 0, totalCur, total, total, "", 0
            ElseIf action = "currency conversion" Then
                curFrom = CsvField(fields, col, "Currency (Currency conversion from amount)")
                curTo = CsvField(fields, col, "Currency (Currency conversion to amount)")
                If Len(curFrom) > 0 Then AddEvent events, d, "", 0, curFrom, -NumVal(CsvField(fields, col, "Currency conversion from amount")), 0, "", 0
                If Len(curTo) > 0 Then AddEvent events, d, "", 0, curTo, NumVal(CsvField(fields, col, "Currency conversion to amount")), 0, "", 0
                AddEvent events, d, "", 0, totalCur, total, 0, "", 0
            Else
                ' Dywidendy, odsetki, korekty - tylko gotówka.
                AddEvent events, d, "", 0, totalCur, total, 0, "", 0
            End If
            ReadT212Events = ReadT212Events + 1
        End If
    Next i
End Function

' Symbol Yahoo dla tickera T212: najpierw instrument z arkusza Notowania, potem zgadywanie.
Private Function T212Symbol(ByVal ticker As String, ByVal priceCur As String) As String
    Dim wsQ As Worksheet
    Dim guess As String
    Dim r As Long, lastRow As Long
    Dim b As String
    If Len(ticker) = 0 Then Exit Function
    guess = T212YahooSymbol(ticker, priceCur, "")
    Set wsQ = ThisWorkbook.Worksheets("Notowania")
    If FindQuoteByYahooSymbol(wsQ, guess) > 0 Then
        T212Symbol = guess
        Exit Function
    End If
    lastRow = wsQ.Cells(wsQ.Rows.Count, "S").End(xlUp).Row
    For r = FIRST_QUOTE_ROW To lastRow
        b = UCase$(CStr(wsQ.Cells(r, "B").Value))
        If InStr(b, ":") > 0 Then b = Mid$(b, InStr(b, ":") + 1)
        If b = UCase$(ticker) And Len(CStr(wsQ.Cells(r, "S").Value)) > 0 Then
            T212Symbol = CStr(wsQ.Cells(r, "S").Value)
            Exit Function
        End If
    Next r
    T212Symbol = guess
End Function

' XTB: arkusz "Cash Operations" (rachunek, IKE, IKZE - wszystko w PLN).
Private Function ReadXtbEvents(ByVal path As String, ByVal events As Collection) As Long
    Dim wb As Workbook, wsC As Worksheet
    Dim data As Variant
    Dim colIx As Object
    Dim r As Long, hdrRow As Long
    Dim opType As String, xtbTicker As String, comment As String
    Dim amount As Double, units As Double, d As Date
    Dim t As Variant

    Set wb = Workbooks.Open(path, ReadOnly:=True, UpdateLinks:=False)
    On Error Resume Next
    Set wsC = wb.Worksheets("Cash Operations")
    On Error GoTo 0
    If wsC Is Nothing Then
        wb.Close False
        Exit Function
    End If
    data = wsC.UsedRange.Value
    wb.Close False
    If Not IsArray(data) Then Exit Function
    For r = 1 To UBound(data, 1)
        If CStr(data(r, 1)) = "Type" Then hdrRow = r: Exit For
    Next r
    If hdrRow = 0 Then Exit Function
    Set colIx = HeaderIndex(data, hdrRow)

    For r = hdrRow + 1 To UBound(data, 1)
        opType = XField(data, r, colIx, "Type")
        If Len(opType) > 0 And opType <> "Total" And colIx.Exists("Time") Then
            t = data(r, colIx("Time"))
            If IsDate(t) Then
                d = Int(CDbl(CDate(t)))
                amount = NumVal(data(r, colIx("Amount")))
                xtbTicker = XField(data, r, colIx, "Ticker")
                comment = XField(data, r, colIx, "Comment")
                evBroker = "XTB"
                evType = opType
                evId = "XTB|" & XField(data, r, colIx, "ID") & "|" & XField(data, r, colIx, "Product") & "|" & Format$(CDate(t), "yyyymmddhhnnss") & "|" & CStr(amount)
                evSeq = 0
                Select Case LCase$(opType)
                    Case "stock purchase", "etf purchase"
                        units = XtbUnits(comment)
                        AddEvent events, d, "X:" & xtbTicker, units, "PLN", amount, 0, XtbYahooSymbol(xtbTicker), IIf(units > 0, Abs(amount) / units, 0)
                    Case "stock sell", "stock sale", "etf sell", "etf sale"
                        units = XtbUnits(comment)
                        AddEvent events, d, "X:" & xtbTicker, -units, "PLN", amount, 0, XtbYahooSymbol(xtbTicker), IIf(units > 0, Abs(amount) / units, 0)
                    Case "deposit", "withdrawal"
                        AddEvent events, d, "", 0, "PLN", amount, amount, "", 0
                    Case Else
                        ' Przelewy miêdzy rachunkami XTB (IKE/IKZE), dywidendy, odsetki, podatki.
                        AddEvent events, d, "", 0, "PLN", amount, 0, "", 0
                End Select
                ReadXtbEvents = ReadXtbEvents + 1
            End If
        End If
    Next r
End Function
