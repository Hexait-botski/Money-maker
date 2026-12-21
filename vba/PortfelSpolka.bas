Attribute VB_Name = "PortfelSpolka"
Option Explicit

' ---------------------------------------------------------------------------
' ARKUSZ "SPRAWDè SP”£K " - akcja albo ETF na jednej stronie, pod d≥ugi termin
' i dywidendy. Dane z Yahoo (miesiÍczne zamkniÍcia z ~11 lat + dywidendy):
'   - podstawy: nazwa, typ, waluta, cena, zakres 52 tygodni,
'   - úredni roczny zwrot z dywidendami 1/3/5/10 lat (w walucie i w PLN)
'     na tle S&P 500 (SPY z dywidendami, w PLN), najwiÍkszy spadek,
'   - dywidendy: stopa 12 mies., roczne kwoty 10 lat, wzrost, lata z rzÍdu,
'   - Twoja pozycja (gdy symbol jest w arkuszu Notowania),
'   - krÛtkie sygna≥y faktÛw (nie rekomendacje).
' Bez wskaünikÛw wyceny (C/Z itp.).
' ---------------------------------------------------------------------------
Public Const STOCK_SHEET As String = "Sprawdü spÛ≥kÍ"
Private Const SYM_CELL As String = "C4"
Private Const BENCH_SYMBOL As String = "SPY"
Private Const CHART_COL As String = "Z"      ' ukryte kolumny Z:AA - dane wykresu dywidend

' Wynik pobrania jednego instrumentu (miesiÍcznie, daty rosnπco).
Private Type ChartData
    ok As Boolean
    cnt As Long
    dts As Variant          ' daty (tablica)
    px As Variant           ' zamkniÍcie
    tr As Variant           ' zamkniÍcie skorygowane o dywidendy (zwrot ca≥kowity)
    divCnt As Long
    divD As Variant
    divA As Variant
    cur As String
    instName As String
    instType As String
    exch As String
    price As Double
    hi52 As Double
    lo52 As Double
    errText As String
End Type

Public Sub GoToStockCheck(Optional ByVal fromButton As Boolean = False)
    ThisWorkbook.Worksheets(STOCK_SHEET).Activate
    ThisWorkbook.Worksheets(STOCK_SHEET).Range(SYM_CELL).Select
End Sub

Public Sub CheckStockNow(Optional ByVal fromButton As Boolean = False)
    CheckStock True
End Sub

' Buduje arkusz (wpisany symbol zostaje).
Public Sub SetupStockSheet(Optional ByVal fromCode As Boolean = False)
    Dim ws As Worksheet
    Dim keepSym As String
    Dim lastQ As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(STOCK_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(DIVIDEND_SHEET))
        ws.Name = STOCK_SHEET
    Else
        keepSym = Trim$(CStr(ws.Range(SYM_CELL).Value))
        Do While ws.ChartObjects.Count > 0
            ws.ChartObjects(1).Delete
        Loop
        Do While ws.Shapes.Count > 0
            ws.Shapes(1).Delete
        Loop
        On Error Resume Next
        ws.Cells.Validation.Delete
        ws.Cells.FormatConditions.Delete
        On Error GoTo 0
        ws.Cells.UnMerge
        ws.Cells.Clear
        ws.Columns.Hidden = False
    End If
    ThemeSheet ws
    ShowSheetLikeApp ws, True

    With ws
        .Columns("A").ColumnWidth = 2
        .Columns("B").ColumnWidth = 30
        .Columns("C:G").ColumnWidth = 16
        .Columns("H").ColumnWidth = 3
        .Range("B1").Value = "Sprawdü spÛ≥kÍ lub ETF"
        .Range("B1").Font.Size = 20
        .Range("B1").Font.Bold = True
        .Rows(1).RowHeight = 36
        .Range("B1").VerticalAlignment = xlCenter
        .Range("B2").Value = "Najwaøniejsze pod d≥ugi termin i dywidendy. Dane z Yahoo, kwoty na akcjÍ w walucie notowaÒ, porÛwnania w z≥otych."
        .Range("B2").Font.Color = C_MUTED

        .Range("B4").Value = "Symbol Yahoo"
        .Range("B4").Font.Bold = True
        .Range(SYM_CELL).NumberFormat = "@"
        .Range(SYM_CELL).Value = IIf(Len(keepSym) > 0, keepSym, "KO")
        .Range(SYM_CELL).Interior.Color = C_INPUT
        .Range(SYM_CELL).Borders.Color = C_BORDER
        .Range(SYM_CELL).Font.Bold = True
        .Range(SYM_CELL).Font.Size = 12
        .Range("D4").Value = "np. KO, XTB.WA, VWCE.DE, VUSA.L - albo wybierz z listy swoich pozycji (strza≥ka)."
        .Range("D4").Font.Color = C_MUTED
        .Range("D4").Font.Size = 9
        .Rows(4).RowHeight = 24
    End With
    lastQ = ThisWorkbook.Worksheets("Notowania").Cells(ThisWorkbook.Worksheets("Notowania").Rows.Count, "S").End(xlUp).Row
    If lastQ >= FIRST_QUOTE_ROW Then
        ' Lista swoich symboli, ale moøna wpisaÊ dowolny (bez komunikatu o b≥Ídzie).
        AddListValidation ws.Range(SYM_CELL), "=Notowania!$S$" & FIRST_QUOTE_ROW & ":$S$" & lastQ, False
    End If

    AddButton ws, "btnCheckStock", "SPRAWDè", ws.Range("E1").Left, ws.Range("B1").Top + 6, 120, "CheckStockNow", True
    AddButton ws, "btnStockToDashboard", "DASHBOARD", ws.Range("E1").Left + 130, ws.Range("B1").Top + 6, 110, "GoToDashboard", False
    ws.Range("B6").Value = "Wpisz symbol i kliknij SPRAWDè."
    ws.Range("B6").Font.Color = C_MUTED
End Sub

' Pobiera dane i wype≥nia arkusz.
Public Sub CheckStock(Optional ByVal showMessage As Boolean = False)
    Dim ws As Worksheet
    Dim sym As String
    Dim cd As ChartData, bench As ChartData, fx As ChartData, fxUsd As ChartData
    Dim curFx As Boolean
    Dim r As Long, i As Long, y As Long, k As Long
    Dim yrs As Variant
    Dim cagrCur As Double, cagrPln As Double, cagrBen As Double
    Dim okC As Boolean, okP As Boolean, okB As Boolean
    Dim mdd As Double, mddPeak As Date, mddTrough As Date, recMonths As Long
    Dim curDD As Double
    Dim annual(0 To 10) As Double, yearList(0 To 10) As Long
    Dim ttm As Double, nTtm As Long, yld As Double
    Dim growth5 As Double, okG As Boolean
    Dim payYears As Long, upYears As Long
    Dim freq As String
    Dim avgYld5 As Double, nAvg As Long, yePx As Double
    Dim signals As Collection
    Dim isEtf As Boolean
    Dim d5 As Double
    Dim sigRow As Long
    Dim v As Variant

    On Error GoTo Failed
    Set ws = ThisWorkbook.Worksheets(STOCK_SHEET)
    sym = UCase$(Trim$(CStr(ws.Range(SYM_CELL).Value)))
    If Len(sym) = 0 Then
        If showMessage Then MsgBox "Wpisz symbol w komÛrce C4.", vbInformation, "Sprawdü spÛ≥kÍ"
        Exit Sub
    End If
    ws.Range(SYM_CELL).Value = sym
    Application.ScreenUpdating = False
    ClearResults ws

    Application.StatusBar = "Pobieranie " & sym & " z Yahoo..."
    FetchMonthly sym, cd
    If Not cd.ok Then
        Application.StatusBar = False
        Application.ScreenUpdating = True
        ws.Range("B6").Value = "Nie uda≥o siÍ pobraÊ danych dla " & sym & ". Sprawdü symbol (np. gie≥da w Warszawie: .WA, Londyn: .L, Xetra: .DE)."
        ws.Range("B6").Font.Color = C_BAD
        ws.Range("B7").Value = cd.errText
        Exit Sub
    End If
    Application.StatusBar = "Pobieranie S&P 500 i kursÛw walut..."
    FetchMonthly BENCH_SYMBOL, bench
    FetchMonthly "USDPLN=X", fxUsd
    curFx = (UCase$(cd.cur) <> "PLN")
    If curFx Then
        If UCase$(cd.cur) = "USD" Then
            fx = fxUsd
        Else
            FetchMonthly UCase$(cd.cur) & "PLN=X", fx
        End If
    End If
    Application.StatusBar = False
    isEtf = (UCase$(cd.instType) = "ETF" Or UCase$(cd.instType) = "MUTUALFUND")

    With ws
        ' --- Nag≥Ûwek ---
        .Range("B6").Value = IIf(Len(cd.instName) > 0, cd.instName, sym)
        .Range("B6").Font.Size = 16
        .Range("B6").Font.Bold = True
        .Range("B6").Font.Color = C_FG
        .Range("B7").Value = IIf(isEtf, "ETF", "Akcja") & "  ∑  " & cd.exch & "  ∑  waluta " & cd.cur & "  ∑  dane z " & Format$(Now, "dd.mm.yyyy hh:mm")
        .Range("B7").Font.Color = C_MUTED

        ' --- Podstawy ---
        SectionTitle ws, 9, "Podstawy"
        Tile ws, 10, "B", "Cena", cd.price, "#,##0.00 """ & cd.cur & """"
        Tile ws, 10, "C", "Min. 52 tyg.", cd.lo52, "#,##0.00"
        Tile ws, 10, "D", "Maks. 52 tyg.", cd.hi52, "#,##0.00"
        If cd.hi52 > cd.lo52 Then
            Tile ws, 10, "E", "Miejsce w zakresie 52 tyg.", (cd.price - cd.lo52) / (cd.hi52 - cd.lo52), "0%"
            Tile ws, 10, "F", "Poniøej maks. 52 tyg.", cd.price / cd.hi52 - 1, "0.0%;-0.0%;0%"
        End If

        ' --- D≥ugi termin ---
        SectionTitle ws, 13, "D≥ugi termin (úrednio rocznie, z dywidendami)"
        .Range("B14:F14").Value = Array("Okres", "W walucie " & cd.cur, "W z≥otych", "S&P 500 w z≥otych", "RÛønica (pkt proc. rocznie)")
        StyleTableHeader .Range("B14:F14")
        yrs = Array(1, 3, 5, 10)
        For i = 0 To 3
            r = 15 + i
            .Cells(r, "B").Value = yrs(i) & IIf(yrs(i) = 1, " rok", IIf(yrs(i) < 5, " lata", " lat"))
            okC = Cagr(cd, yrs(i), cagrCur)
            If curFx Then
                okP = CagrConv(cd, fx, yrs(i), cagrPln)
            Else
                okP = okC
                cagrPln = cagrCur
            End If
            okB = CagrConv(bench, fxUsd, yrs(i), cagrBen)
            .Cells(r, "C").Value = IIf(okC, cagrCur, "-")
            .Cells(r, "D").Value = IIf(okP, cagrPln, "-")
            .Cells(r, "E").Value = IIf(okB, cagrBen, "-")
            If okP And okB Then .Cells(r, "F").Value = (cagrPln - cagrBen) * 100 Else .Cells(r, "F").Value = "-"
            If yrs(i) = 5 And okP And okB Then d5 = cagrPln - cagrBen
        Next i
        StyleTableBody .Range("B15:F18")
        .Range("C15:E18").NumberFormat = "+0.0%;-0.0%;0.0%"
        .Range("F15:F18").NumberFormat = "+0.0;-0.0;0.0"
        .Range("C15:F18").HorizontalAlignment = xlRight
        AddSign .Range("C15:F18")

        MaxDrawdown cd, mdd, mddPeak, mddTrough, recMonths, curDD
        .Range("B19").Value = "NajwiÍkszy spadek (10 lat, zamkniÍcia miesiÍczne)"
        .Range("C19").Value = mdd
        .Range("C19").NumberFormat = "0.0%"
        .Range("C19").Font.Color = C_BAD
        If mdd < 0 Then
            .Range("D19").Value = Format$(mddPeak, "mm.yyyy") & " - " & Format$(mddTrough, "mm.yyyy") & _
                IIf(recMonths >= 0, ", odrobione po " & recMonths & " mies.", ", jeszcze nie odrobione")
        End If
        .Range("D19").Font.Color = C_MUTED
        .Range("B20").Value = "Dziú poniøej szczytu z 10 lat"
        .Range("C20").Value = curDD
        .Range("C20").NumberFormat = "0.0%;-0.0%;0%"

        ' --- Dywidendy ---
        SectionTitle ws, 22, "Dywidendy (na akcjÍ, w " & cd.cur & ")"
        y = Year(Date)
        For k = 0 To 10
            yearList(k) = y - 10 + k
            annual(k) = 0
        Next k
        For k = 1 To cd.divCnt
            If Year(cd.divD(k)) >= y - 10 Then annual(Year(cd.divD(k)) - (y - 10)) = annual(Year(cd.divD(k)) - (y - 10)) + cd.divA(k)
            If cd.divD(k) > Date - 365 Then
                ttm = ttm + cd.divA(k)
                nTtm = nTtm + 1
            End If
        Next k
        If cd.price > 0 Then yld = ttm / cd.price
        ' åredni wzrost 5 lat (pe≥ne lata): rok-1 wzglÍdem rok-6.
        If annual(9) > 0 And annual(4) > 0 Then
            growth5 = (annual(9) / annual(4)) ^ (1 / 5) - 1
            okG = True
        End If
        For k = 9 To 0 Step -1
            If annual(k) > 0 Then payYears = payYears + 1 Else Exit For
        Next k
        For k = 9 To 1 Step -1
            If annual(k) > annual(k - 1) * 1.0001 And annual(k - 1) > 0 Then upYears = upYears + 1 Else Exit For
        Next k
        Select Case nTtm
            Case 0: freq = IIf(isEtf, "brak wyp≥at (ETF akumulujπcy)", "brak wyp≥at")
            Case 1: freq = "raz w roku"
            Case 2: freq = "co pÛ≥ roku"
            Case 3 To 5: freq = "co kwarta≥"
            Case Else: freq = "co miesiπc"
        End Select
        For k = 5 To 9
            yePx = PriceAtYearEnd(cd, yearList(k))
            If annual(k) > 0 And yePx > 0 Then
                avgYld5 = avgYld5 + annual(k) / yePx
                nAvg = nAvg + 1
            End If
        Next k
        If nAvg > 0 Then avgYld5 = avgYld5 / nAvg

        Tile ws, 23, "B", "Stopa dywidendy (12 mies.)", yld, "0.00%"
        Tile ws, 23, "C", "Dywidenda 12 mies.", ttm, "0.00"
        If okG Then
            Tile ws, 23, "D", "åredni wzrost 5 lat", growth5, "+0.0%;-0.0%;0.0%"
        Else
            Tile ws, 23, "D", "åredni wzrost 5 lat", "-", "@"
        End If
        Tile ws, 23, "E", "Lat wyp≥at z rzÍdu", payYears, "0"
        Tile ws, 23, "F", "Lat podwyøek z rzÍdu", upYears, "0"
        Tile ws, 23, "G", "Jak czÍsto", freq, "@"

        ' Dane wykresu (ukryte kolumny) i wykres.
        .Cells(1, CHART_COL).Value = "Rok"
        .Cells(1, CHART_COL).Offset(0, 1).Value = "Dywidenda"
        For k = 0 To 10
            .Cells(2 + k, CHART_COL).Value = IIf(k = 10, yearList(k) & " (do dziú)", CStr(yearList(k)))
            .Cells(2 + k, CHART_COL).Offset(0, 1).Value = annual(k)
        Next k
        .Range(.Cells(1, CHART_COL), .Cells(1, CHART_COL).Offset(0, 1)).EntireColumn.Hidden = True
        BuildDividendChart ws

        ' --- Twoja pozycja ---
        WritePosition ws, sym, cd, ttm, curFx, fx

        ' --- Sygna≥y ---
        Set signals = New Collection
        If yld > 0 And avgYld5 > 0 Then
            If yld > avgYld5 * 1.1 Then
                signals.Add "Stopa dywidendy " & Format$(yld, "0.0%") & " - wyøej niø jej úrednia z 5 lat (" & Format$(avgYld5, "0.0%") & "): kurs wzglÍdnie niski albo dywidenda wzros≥a."
            ElseIf yld < avgYld5 * 0.9 Then
                signals.Add "Stopa dywidendy " & Format$(yld, "0.0%") & " - niøej niø jej úrednia z 5 lat (" & Format$(avgYld5, "0.0%") & "): kurs wzglÍdnie wysoki albo dywidenda spad≥a."
            End If
        End If
        If upYears >= 5 Then signals.Add "Dywidenda roúnie " & upYears & " lat z rzÍdu."
        If annual(9) > 0 And annual(8) > 0 And annual(9) < annual(8) * 0.98 Then
            signals.Add "W " & yearList(9) & " dywidenda spad≥a o " & Format$(1 - annual(9) / annual(8), "0%") & " wzglÍdem " & yearList(8) & "."
        End If
        If cd.hi52 > 0 And cd.price < cd.hi52 * 0.8 Then signals.Add "Kurs " & Format$(1 - cd.price / cd.hi52, "0%") & " poniøej maksimum z 52 tygodni."
        If d5 <> 0 Then
            signals.Add "Przez 5 lat (w z≥otych, z dywidendami): " & IIf(d5 > 0, "lepiej", "gorzej") & " niø S&P 500 o " & _
                        Format$(Abs(d5) * 100, "0.0") & " pkt proc. rocznie."
        End If
        If mdd < -0.3 Then signals.Add "Duøe wahania: najwiÍkszy spadek w 10 latach " & Format$(mdd, "0%") & "."
        If isEtf And nTtm = 0 Then signals.Add "ETF akumulujπcy - dywidendy zostajπ w funduszu (widaÊ je w zwrocie, nie jako wyp≥aty)."
        SectionTitle ws, 44, "Na co zwrÛciÊ uwagÍ (fakty, nie rekomendacja)"
        sigRow = 45
        If signals.Count = 0 Then
            .Cells(sigRow, "B").Value = "Nic szczegÛlnego."
            .Cells(sigRow, "B").Font.Color = C_MUTED
        Else
            For Each v In signals
                .Cells(sigRow, "B").Value = "ï  " & v
                sigRow = sigRow + 1
            Next v
        End If
    End With
    Application.ScreenUpdating = True
    Exit Sub

Failed:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    If showMessage Then MsgBox "Sprawdzanie przerwane: " & Err.Description, vbExclamation, "Sprawdü spÛ≥kÍ"
End Sub

Private Sub ClearResults(ByVal ws As Worksheet)
    Do While ws.ChartObjects.Count > 0
        ws.ChartObjects(1).Delete
    Loop
    With ws.Range("B6:G80")
        .UnMerge
        .ClearContents
        .ClearFormats
        .Interior.Color = C_BG
        .Font.Name = THEME_FONT
        .Font.Size = 10
        .Font.Color = C_FG
        .Font.Bold = False
    End With
    On Error Resume Next
    ws.Range("B6:G80").FormatConditions.Delete
    On Error GoTo 0
    ws.Range(ws.Cells(1, CHART_COL), ws.Cells(20, CHART_COL).Offset(0, 1)).ClearContents
End Sub

Private Sub SectionTitle(ByVal ws As Worksheet, ByVal r As Long, ByVal txt As String)
    ws.Cells(r, "B").Value = txt
    ws.Cells(r, "B").Font.Size = 12
    ws.Cells(r, "B").Font.Bold = True
    ws.Rows(r).RowHeight = 22
End Sub

' Kafelek: etykieta w wierszu r, wartoúÊ w r+1.
Private Sub Tile(ByVal ws As Worksheet, ByVal r As Long, ByVal col As String, ByVal label As String, _
                 ByVal v As Variant, ByVal fmt As String)
    With ws.Range(col & r)
        .Value = label
        .Font.Size = 9
        .Font.Color = C_MUTED
        .Interior.Color = C_PANEL
        .WrapText = True
    End With
    With ws.Range(col & (r + 1))
        .NumberFormat = fmt
        .Value = v
        .Font.Size = 14
        .Font.Bold = True
        .Interior.Color = C_PANEL
        .HorizontalAlignment = xlLeft
    End With
    ws.Rows(r).RowHeight = 26
    ws.Rows(r + 1).RowHeight = 26
End Sub

Private Sub AddSign(ByVal rng As Range)
    Dim c As Range
    For Each c In rng.Cells
        If IsNumeric(c.Value) And Not IsEmpty(c.Value) Then
            If c.Value > 0 Then c.Font.Color = C_OK
            If c.Value < 0 Then c.Font.Color = C_BAD
        End If
    Next c
End Sub

Private Sub BuildDividendChart(ByVal ws As Worksheet)
    Dim co As ChartObject
    Dim s As Series
    Set co = ws.ChartObjects.Add(ws.Range("B26").Left, ws.Range("B26").Top, ws.Range("B1:G1").Width, ws.Range("B26:B38").Height)
    co.Name = "WykresDywidendSpolki"
    With co.Chart
        .ChartType = xlColumnClustered
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        Set s = .SeriesCollection.NewSeries
        s.Name = "Dywidenda na akcjÍ"
        s.XValues = ws.Range(ws.Cells(2, CHART_COL), ws.Cells(12, CHART_COL))
        s.Values = ws.Range(ws.Cells(2, CHART_COL).Offset(0, 1), ws.Cells(12, CHART_COL).Offset(0, 1))
        s.Format.Fill.ForeColor.RGB = C_OK
        .PlotVisibleOnly = False
        .HasLegend = False
        .ChartGroups(1).GapWidth = 50
        StyleChartDark co.Chart, "Dywidenda na akcjÍ w kolejnych latach"
        On Error Resume Next
        ' Formaty wykresu w jÍzyku Excela (polski: przecinek dziesiÍtny).
        .Axes(xlValue).TickLabels.NumberFormatLocal = "0" & Application.International(xlDecimalSeparator) & "00"
        s.HasDataLabels = True
        s.DataLabels.NumberFormatLocal = "0" & Application.International(xlDecimalSeparator) & "00;;"
        s.DataLabels.Font.Color = C_FG
        s.DataLabels.Font.Size = 8
        On Error GoTo 0
    End With
End Sub

' Twoja pozycja: arkusz Notowania (symbol w kolumnie S) -> Pozycje i dywidendy z arkusza Dane.
Private Sub WritePosition(ByVal ws As Worksheet, ByVal sym As String, ByRef cd As ChartData, ByVal ttm As Double, _
                          ByVal curFx As Boolean, ByRef fx As ChartData)
    Dim wsQ As Worksheet, wsP As Worksheet
    Dim qRow As Long, pRow As Long
    Dim nm As String
    Dim units As Double, cost As Double, value As Double
    Dim fxNow As Double
    Dim got As Variant

    Set wsQ = ThisWorkbook.Worksheets("Notowania")
    Set wsP = ThisWorkbook.Worksheets("Pozycje")
    qRow = FindQuoteByYahooSymbol(wsQ, sym)
    ws.Range("B40").Value = "Twoja pozycja"
    ws.Range("B40").Font.Size = 12
    ws.Range("B40").Font.Bold = True
    If qRow = 0 Then
        ws.Range("B41").Value = "Nie masz tej pozycji w portfelu."
        ws.Range("B41").Font.Color = C_MUTED
        Exit Sub
    End If
    pRow = qRow - QUOTE_ROW_OFFSET
    nm = CStr(wsQ.Cells(qRow, "A").Value)
    units = NumVal(wsP.Cells(pRow, "D").Value)
    cost = NumVal(wsP.Cells(pRow, "F").Value)
    value = NumVal(wsP.Cells(pRow, "G").Value)
    fxNow = 1
    If curFx And fx.ok And fx.cnt > 0 Then fxNow = fx.px(fx.cnt)
    On Error Resume Next
    got = Application.Evaluate("=IFERROR(SUMIFS(INDEX(" & DATA_SHEET & "!$AP$2#,0,5),INDEX(" & DATA_SHEET & "!$AP$2#,0,2),""" & Replace(nm, """", """""") & """),0)")
    On Error GoTo 0
    If Not IsNumeric(got) Then got = 0
    Tile ws, 41, "B", "Liczba jednostek", units, "0.####"
    Tile ws, 41, "C", "WartoúÊ", value, "#,##0.00 ""z≥"""
    Tile ws, 41, "D", "Zysk / strata", value - cost, "+#,##0.00 ""z≥"";-#,##0.00 ""z≥"";0.00 ""z≥"""
    If cost > 0 Then Tile ws, 41, "E", "Stopa dywidendy od Twojego kosztu", ttm * units * fxNow / cost, "0.00%"
    Tile ws, 41, "F", "Otrzymane dywidendy (netto)", got, "#,##0.00 ""z≥"""
    If value - cost > 0 Then ws.Range("D42").Font.Color = C_OK
    If value - cost < 0 Then ws.Range("D42").Font.Color = C_BAD
End Sub

' åredni roczny zwrot (z dywidendami) z ostatnich n lat, w walucie notowaÒ.
Private Function Cagr(ByRef cd As ChartData, ByVal n As Long, ByRef res As Double) As Boolean
    Dim i0 As Long
    If Not cd.ok Or cd.cnt < 2 Then Exit Function
    i0 = IndexAtOrBefore(cd, DateAdd("m", -12 * n, cd.dts(cd.cnt)))
    If i0 = 0 Then Exit Function
    If cd.tr(i0) <= 0 Then Exit Function
    If cd.dts(cd.cnt) - cd.dts(i0) < 365 * n - 45 Then Exit Function
    res = (cd.tr(cd.cnt) / cd.tr(i0)) ^ (1 / n) - 1
    Cagr = True
End Function

' To samo w z≥otych: wartoúci mnoøone przez kurs waluty z tego samego miesiπca.
Private Function CagrConv(ByRef cd As ChartData, ByRef fx As ChartData, ByVal n As Long, ByRef res As Double) As Boolean
    Dim i0 As Long
    Dim f0 As Double, f1 As Double
    If Not cd.ok Or Not fx.ok Or cd.cnt < 2 Then Exit Function
    i0 = IndexAtOrBefore(cd, DateAdd("m", -12 * n, cd.dts(cd.cnt)))
    If i0 = 0 Then Exit Function
    If cd.dts(cd.cnt) - cd.dts(i0) < 365 * n - 45 Then Exit Function
    f0 = FxAtDate(fx, cd.dts(i0))
    f1 = FxAtDate(fx, cd.dts(cd.cnt))
    If f0 <= 0 Or f1 <= 0 Or cd.tr(i0) <= 0 Then Exit Function
    res = ((cd.tr(cd.cnt) * f1) / (cd.tr(i0) * f0)) ^ (1 / n) - 1
    CagrConv = True
End Function

Private Function IndexAtOrBefore(ByRef cd As ChartData, ByVal d As Date) As Long
    Dim i As Long
    For i = 1 To cd.cnt
        If cd.dts(i) <= d + 3 Then IndexAtOrBefore = i Else Exit For
    Next i
End Function

Private Function FxAtDate(ByRef fx As ChartData, ByVal d As Date) As Double
    Dim i As Long
    For i = 1 To fx.cnt
        If fx.dts(i) <= d + 3 Then FxAtDate = fx.px(i) Else Exit For
    Next i
    If FxAtDate = 0 And fx.cnt > 0 Then FxAtDate = fx.px(1)
End Function

Private Function PriceAtYearEnd(ByRef cd As ChartData, ByVal y As Long) As Double
    Dim i As Long
    For i = 1 To cd.cnt
        If Year(cd.dts(i)) = y Then PriceAtYearEnd = cd.px(i)
    Next i
End Function

' NajwiÍkszy spadek (na zamkniÍciach miesiÍcznych) i ile miesiÍcy trwa≥o odrobienie.
Private Sub MaxDrawdown(ByRef cd As ChartData, ByRef mdd As Double, ByRef peakD As Date, ByRef troughD As Date, _
                        ByRef recMonths As Long, ByRef curDD As Double)
    Dim i As Long, j As Long
    Dim peak As Double, peakI As Long
    Dim dd As Double
    Dim bestPeakI As Long, bestTroughI As Long
    mdd = 0
    recMonths = -1
    If cd.cnt < 2 Then Exit Sub
    peak = cd.px(1)
    peakI = 1
    For i = 1 To cd.cnt
        If cd.px(i) > peak Then
            peak = cd.px(i)
            peakI = i
        End If
        If peak > 0 Then
            dd = cd.px(i) / peak - 1
            If dd < mdd Then
                mdd = dd
                bestPeakI = peakI
                bestTroughI = i
            End If
        End If
    Next i
    If peak > 0 Then curDD = cd.px(cd.cnt) / peak - 1
    If bestTroughI = 0 Then Exit Sub
    peakD = cd.dts(bestPeakI)
    troughD = cd.dts(bestTroughI)
    For j = bestTroughI To cd.cnt
        If cd.px(j) >= cd.px(bestPeakI) Then
            recMonths = DateDiff("m", troughD, cd.dts(j))
            Exit For
        End If
    Next j
End Sub

' MiesiÍczne notowania z ~11 lat z Yahoo (zamkniÍcia, zwrot z dywidendami, dywidendy, dane podstawowe).
Private Sub FetchMonthly(ByVal symbol As String, ByRef cd As ChartData)
    Dim aD() As Date, aP() As Double, aT() As Double
    Dim dD() As Date, dA() As Double
    Dim http As Object, re As Object, ms As Object
    Dim body As String
    Dim p1 As Double, p2 As Double
    Dim tsList As Variant, pxList As Variant, adjList As Variant
    Dim k As Long, n As Long
    Dim divisor As Double
    Dim gmtOff As Double
    Dim v As String, a As String
    Dim num As Variant

    cd.ok = False
    cd.cnt = 0
    cd.divCnt = 0
    cd.errText = ""
    cd.price = 0
    cd.hi52 = 0
    cd.lo52 = 0
    On Error GoTo Fail
    p1 = (CDbl(DateAdd("yyyy", -11, Date)) - CDbl(DateSerial(1970, 1, 1))) * 86400#
    p2 = (CDbl(Date + 2) - CDbl(DateSerial(1970, 1, 1))) * 86400#
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "GET", YAHOO_QUOTE_ROOT & Replace(Replace(symbol, "^", "%5E"), "=", "%3D") & _
              "?period1=" & Format$(p1, "0") & "&period2=" & Format$(p2, "0") & "&interval=1mo&events=div", False
    http.SetRequestHeader "User-Agent", "Mozilla/5.0"
    http.SetRequestHeader "Accept", "application/json"
    http.SetTimeouts 5000, 5000, 15000, 15000
    http.Send
    If http.Status <> 200 Then
        cd.errText = "Yahoo: HTTP " & http.Status
        Exit Sub
    End If
    body = CStr(http.ResponseText)

    cd.cur = YahooQuoteJsonString(body, "currency")
    divisor = 1
    If cd.cur = "GBp" Or cd.cur = "GBX" Or cd.cur = "GBPX" Then
        divisor = 100
        cd.cur = "GBP"
    End If
    If Len(cd.cur) = 0 And UCase$(Right$(symbol, 3)) = ".WA" Then cd.cur = "PLN"
    cd.instName = YahooQuoteJsonString(body, "longName")
    If Len(cd.instName) = 0 Then cd.instName = YahooQuoteJsonString(body, "shortName")
    cd.instType = YahooQuoteJsonString(body, "instrumentType")
    cd.exch = YahooQuoteJsonString(body, "fullExchangeName")
    If Len(cd.exch) = 0 Then cd.exch = YahooQuoteJsonString(body, "exchangeName")
    num = YahooQuoteJsonNumber(body, "regularMarketPrice")
    If Not IsEmpty(num) Then cd.price = num / divisor
    num = YahooQuoteJsonNumber(body, "fiftyTwoWeekHigh")
    If Not IsEmpty(num) Then cd.hi52 = num / divisor
    num = YahooQuoteJsonNumber(body, "fiftyTwoWeekLow")
    If Not IsEmpty(num) Then cd.lo52 = num / divisor
    num = YahooQuoteJsonNumber(body, "gmtoffset")
    If Not IsEmpty(num) Then gmtOff = num

    Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.Pattern = """timestamp""\s*:\s*\[([^\]]*)\]"
    If Not re.Test(body) Then
        cd.errText = "Yahoo nie zwrÛci≥o notowaÒ."
        Exit Sub
    End If
    tsList = Split(re.Execute(body)(0).SubMatches(0), ",")
    re.Pattern = """close""\s*:\s*\[([^\]]*)\]"
    If Not re.Test(body) Then GoTo Fail
    pxList = Split(re.Execute(body)(0).SubMatches(0), ",")
    re.Pattern = """adjclose""\s*:\s*\[\s*\{\s*""adjclose""\s*:\s*\[([^\]]*)\]"
    If re.Test(body) Then
        adjList = Split(re.Execute(body)(0).SubMatches(0), ",")
    Else
        adjList = pxList
    End If
    If UBound(pxList) <> UBound(tsList) Then GoTo Fail
    If UBound(adjList) <> UBound(tsList) Then adjList = pxList

    n = UBound(tsList) + 1
    ReDim aD(1 To n)
    ReDim aP(1 To n)
    ReDim aT(1 To n)
    For k = 0 To UBound(tsList)
        v = Trim$(CStr(pxList(k)))
        a = Trim$(CStr(adjList(k)))
        If Len(v) > 0 And v <> "null" Then
            If Len(a) = 0 Or a = "null" Then a = v
            cd.cnt = cd.cnt + 1
            aD(cd.cnt) = DateSerial(1970, 1, 1) + Int((Val(Trim$(CStr(tsList(k)))) + gmtOff) / 86400#)
            aP(cd.cnt) = Val(v) / divisor
            aT(cd.cnt) = Val(a) / divisor
        End If
    Next k
    If cd.cnt = 0 Then GoTo Fail
    cd.dts = aD
    cd.px = aP
    cd.tr = aT
    If cd.price <= 0 Then cd.price = aP(cd.cnt)

    re.Global = True
    re.Pattern = """amount""\s*:\s*([0-9.eE+-]+)\s*,\s*""date""\s*:\s*([0-9]+)"
    Set ms = re.Execute(body)
    ReDim dD(1 To IIf(ms.Count > 0, ms.Count, 1))
    ReDim dA(1 To IIf(ms.Count > 0, ms.Count, 1))
    For k = 0 To ms.Count - 1
        cd.divCnt = cd.divCnt + 1
        dA(cd.divCnt) = Val(ms(k).SubMatches(0)) / divisor
        dD(cd.divCnt) = Int(DateAdd("s", CDbl(ms(k).SubMatches(1)), DateSerial(1970, 1, 1)))
    Next k
    cd.divD = dD
    cd.divA = dA
    cd.ok = True
    Exit Sub
Fail:
    If Len(cd.errText) = 0 Then cd.errText = "B≥πd odczytu danych Yahoo: " & Err.Description
    cd.ok = False
End Sub
