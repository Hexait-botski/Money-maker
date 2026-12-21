Attribute VB_Name = "PortfelSpolka"
Option Explicit

' ---------------------------------------------------------------------------
' ARKUSZ "SPRAWDè SP”£K " - akcja albo ETF na jednej stronie, pod d≥ugi termin
' i dywidendy. Dane z Yahoo (miesiÍczne zamkniÍcia z ~11 lat + dywidendy):
'   - podstawy: nazwa, typ, waluta, cena, zakres 52 tygodni,
'   - úredni roczny zwrot z dywidendami 1/3/5/10 lat (w walucie i w PLN)
'     na tle S&P 500 (SPY z dywidendami, w PLN), najwiÍkszy spadek,
'   - dywidendy: stopa 12 mies., roczne kwoty 10 lat, wzrost, lata z rzÍdu,
'   - ocena "x/6" w dwÛch obszarach (dywidenda, d≥ugi termin) - proste testy,
'   - Twoja pozycja (gdy symbol jest w arkuszu Notowania): dochÛd z dywidend,
'     stopa od kosztu dziú i za 5/10 lat,
'   - krÛtkie sygna≥y faktÛw (nie rekomendacje),
'   - lista obserwowanych (kolumny J:Q) z tymi samymi liczbami w skrÛcie.
' Bez wskaünikÛw wyceny (C/Z itp.).
' ---------------------------------------------------------------------------
Public Const STOCK_SHEET As String = "Sprawdü spÛ≥kÍ"
Private Const SYM_CELL As String = "C4"
Private Const BENCH_SYMBOL As String = "SPY"
Private Const CHART_COL As String = "Z"      ' ukryte kolumny Z:AA - dane wykresu dywidend
' Wiersze sekcji arkusza (kolumny B:G).
Private Const R_SCORE As Long = 9
Private Const R_BASIC As Long = 19
Private Const R_LT As Long = 23
Private Const R_DIV As Long = 32
Private Const R_CHART As Long = 38
Private Const R_POS As Long = 52
Private Const R_SIG As Long = 59
' Lista obserwowanych (kolumny J:Q).
Private Const W_HDR As Long = 6
Private Const W_FIRST As Long = 7
Private Const W_LAST As Long = 26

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
    Dim keepWatch As Variant
    Dim lastQ As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(STOCK_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(DIVIDEND_SHEET))
        ws.Name = STOCK_SHEET
    Else
        keepSym = Trim$(CStr(ws.Range(SYM_CELL).Value))
        If CStr(ws.Cells(W_HDR, "J").Value) = "Symbol" Then keepWatch = ws.Range(ws.Cells(W_FIRST, "J"), ws.Cells(W_LAST, "Q")).Value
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
    AddButton ws, "btnRefreshWatchlist", "ODåWIEØ LIST ", ws.Range("J1").Left, ws.Range("B1").Top + 6, 130, "RefreshWatchlistNow", False
    SetupWatchlist ws, keepWatch
    ws.Range("B6").Value = "Wpisz symbol i kliknij SPRAWDè."
    ws.Range("B6").Font.Color = C_MUTED
End Sub

' Pobiera dane i wype≥nia arkusz.
Public Sub CheckStock(Optional ByVal showMessage As Boolean = False)
    Dim ws As Worksheet
    Dim sym As String
    Dim cd As ChartData, bench As ChartData, fx As ChartData, fxUsd As ChartData
    Dim curFx As Boolean
    Dim m As Object
    Dim r As Long, i As Long, k As Long
    Dim yrs As Variant
    Dim annual As Variant, yearList As Variant
    Dim sigRow As Long
    Dim v As Variant
    Dim signals As Collection

    On Error GoTo Failed
    Set ws = ThisWorkbook.Worksheets(STOCK_SHEET)
    sym = ResolveSymbol(CStr(ws.Range(SYM_CELL).Value))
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
    Set m = ComputeMetrics(cd, bench, fxUsd, fx, curFx)
    annual = m("annual")
    yearList = m("years")

    With ws
        ' --- Nag≥Ûwek ---
        .Range("B6").Value = IIf(Len(cd.instName) > 0, cd.instName, sym)
        .Range("B6").Font.Size = 16
        .Range("B6").Font.Bold = True
        .Range("B6").Font.Color = C_FG
        .Range("B7").Value = IIf(m("isEtf"), "ETF", "Akcja") & "  ∑  " & cd.exch & "  ∑  waluta " & cd.cur & "  ∑  dane z " & Format$(Now, "dd.mm.yyyy hh:mm")
        .Range("B7").Font.Color = C_MUTED

        ' --- Ocena x/6 ---
        RenderScore ws, m

        ' --- Podstawy ---
        SectionTitle ws, R_BASIC, "Podstawy"
        Tile ws, R_BASIC + 1, "B", "Cena", cd.price, "#,##0.00 """ & cd.cur & """"
        Tile ws, R_BASIC + 1, "C", "Min. 52 tyg.", cd.lo52, "#,##0.00"
        Tile ws, R_BASIC + 1, "D", "Maks. 52 tyg.", cd.hi52, "#,##0.00"
        If cd.hi52 > cd.lo52 Then
            Tile ws, R_BASIC + 1, "E", "Miejsce w zakresie 52 tyg.", (cd.price - cd.lo52) / (cd.hi52 - cd.lo52), "0%"
            Tile ws, R_BASIC + 1, "F", "Poniøej maks. 52 tyg.", cd.price / cd.hi52 - 1, "0.0%;-0.0%;0%"
        End If

        ' --- D≥ugi termin ---
        SectionTitle ws, R_LT, "D≥ugi termin (úrednio rocznie, z dywidendami)"
        .Range(.Cells(R_LT + 1, "B"), .Cells(R_LT + 1, "F")).Value = Array("Okres", "W walucie " & cd.cur, "W z≥otych", "S&P 500 w z≥otych", "RÛønica (pkt proc. rocznie)")
        StyleTableHeader .Range(.Cells(R_LT + 1, "B"), .Cells(R_LT + 1, "F"))
        yrs = Array(1, 3, 5, 10)
        For i = 0 To 3
            r = R_LT + 2 + i
            .Cells(r, "B").Value = yrs(i) & IIf(yrs(i) = 1, " rok", IIf(yrs(i) < 5, " lata", " lat"))
            .Cells(r, "C").Value = MetricOr(m, "cC" & yrs(i), "-")
            .Cells(r, "D").Value = MetricOr(m, "cP" & yrs(i), "-")
            .Cells(r, "E").Value = MetricOr(m, "cB" & yrs(i), "-")
            If m.Exists("cP" & yrs(i)) And m.Exists("cB" & yrs(i)) Then
                .Cells(r, "F").Value = (m("cP" & yrs(i)) - m("cB" & yrs(i))) * 100
            Else
                .Cells(r, "F").Value = "-"
            End If
        Next i
        StyleTableBody .Range(.Cells(R_LT + 2, "B"), .Cells(R_LT + 5, "F"))
        .Range(.Cells(R_LT + 2, "C"), .Cells(R_LT + 5, "E")).NumberFormat = "+0.0%;-0.0%;0.0%"
        .Range(.Cells(R_LT + 2, "F"), .Cells(R_LT + 5, "F")).NumberFormat = "+0.0;-0.0;0.0"
        .Range(.Cells(R_LT + 2, "C"), .Cells(R_LT + 5, "F")).HorizontalAlignment = xlRight
        AddSign .Range(.Cells(R_LT + 2, "C"), .Cells(R_LT + 5, "F"))

        .Cells(R_LT + 6, "B").Value = "NajwiÍkszy spadek (10 lat)"
        .Cells(R_LT + 6, "C").Value = m("mdd")
        .Cells(R_LT + 6, "C").NumberFormat = "0.0%"
        .Cells(R_LT + 6, "C").Font.Color = C_BAD
        If m("mdd") < 0 Then
            .Cells(R_LT + 6, "D").Value = Format$(m("peak"), "mm.yyyy") & " - " & Format$(m("trough"), "mm.yyyy") & _
                IIf(m("rec") >= 0, ", odrobione po " & m("rec") & " mies.", ", jeszcze nie odrobione")
        End If
        .Cells(R_LT + 6, "D").Font.Color = C_MUTED
        .Cells(R_LT + 7, "B").Value = "Dziú poniøej szczytu z 10 lat"
        .Cells(R_LT + 7, "C").Value = m("curDD")
        .Cells(R_LT + 7, "C").NumberFormat = "0.0%;-0.0%;0%"

        ' --- Dywidendy ---
        SectionTitle ws, R_DIV, "Dywidendy (na akcjÍ, w " & cd.cur & ")"
        Tile ws, R_DIV + 1, "B", "Stopa dywidendy (12 mies.)", m("yld"), "0.00%"
        Tile ws, R_DIV + 1, "C", "Dywidenda 12 mies.", m("ttm"), "0.00"
        If m.Exists("g5") Then
            Tile ws, R_DIV + 1, "D", "åredni wzrost 5 lat", m("g5"), "+0.0%;-0.0%;0.0%"
        Else
            Tile ws, R_DIV + 1, "D", "åredni wzrost 5 lat", "-", "@"
        End If
        Tile ws, R_DIV + 1, "E", "Lat wyp≥at z rzÍdu", m("pay"), "0"
        Tile ws, R_DIV + 1, "F", "Lat podwyøek z rzÍdu", m("up"), "0"
        Tile ws, R_DIV + 1, "G", "Jak czÍsto", m("freq"), "@"
        Tile ws, R_DIV + 3, "B", "Obniøki dywidendy w 10 lat", m("cuts"), "0"
        Tile ws, R_DIV + 3, "C", "Miesiπce wyp≥at (ostatnie 12 mies.)", IIf(Len(m("months")) > 0, m("months"), "-"), "@"
        Tile ws, R_DIV + 3, "D", "årednia stopa z 5 lat", IIf(m("avgYld5") > 0, m("avgYld5"), "-"), "0.00%"
        .Range(.Cells(R_DIV + 4, "C"), .Cells(R_DIV + 4, "C")).Font.Size = 11
        If m("cuts") > 0 Then .Cells(R_DIV + 4, "B").Font.Color = C_BAD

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
        WritePosition ws, sym, cd, m, curFx, fx

        ' --- Sygna≥y ---
        Set signals = New Collection
        If m("yld") > 0 And m("avgYld5") > 0 Then
            If m("yld") > m("avgYld5") * 1.1 Then
                signals.Add "Stopa dywidendy " & Format$(m("yld"), "0.0%") & " - wyøej niø jej úrednia z 5 lat (" & Format$(m("avgYld5"), "0.0%") & "): kurs wzglÍdnie niski albo dywidenda wzros≥a."
            ElseIf m("yld") < m("avgYld5") * 0.9 Then
                signals.Add "Stopa dywidendy " & Format$(m("yld"), "0.0%") & " - niøej niø jej úrednia z 5 lat (" & Format$(m("avgYld5"), "0.0%") & "): kurs wzglÍdnie wysoki albo dywidenda spad≥a."
            End If
        End If
        If m("up") >= 5 Then signals.Add "Dywidenda roúnie " & m("up") & " lat z rzÍdu."
        If annual(9) > 0 And annual(8) > 0 And annual(9) < annual(8) * 0.98 Then
            signals.Add "W " & yearList(9) & " dywidenda spad≥a o " & Format$(1 - annual(9) / annual(8), "0%") & " wzglÍdem " & yearList(8) & "."
        End If
        If cd.hi52 > 0 And cd.price < cd.hi52 * 0.8 Then signals.Add "Kurs " & Format$(1 - cd.price / cd.hi52, "0%") & " poniøej maksimum z 52 tygodni."
        If m.Exists("cP5") And m.Exists("cB5") Then
            signals.Add "Przez 5 lat (w z≥otych, z dywidendami): " & IIf(m("cP5") > m("cB5"), "lepiej", "gorzej") & " niø S&P 500 o " & _
                        Format$(Abs(m("cP5") - m("cB5")) * 100, "0.0") & " pkt proc. rocznie."
        End If
        If m("mdd") < -0.3 Then signals.Add "Duøe wahania: najwiÍkszy spadek w 10 latach " & Format$(m("mdd"), "0%") & "."
        If m("divNA") Then signals.Add "ETF akumulujπcy - dywidendy zostajπ w funduszu (widaÊ je w zwrocie, nie jako wyp≥aty)."
        SectionTitle ws, R_SIG, "Na co zwrÛciÊ uwagÍ (fakty, nie rekomendacja)"
        sigRow = R_SIG + 1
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

'' Symbol Yahoo: gdy wpisano sam ticker z portfela (np. "PZU" zamiast "PZU.WA"),
' bierze symbol z arkusza Notowania (kolumna B "GPW:PZU" -> kolumna S "PZU.WA").
Private Function ResolveSymbol(ByVal raw As String) As String
    Dim wsQ As Worksheet
    Dim r As Long, lastRow As Long
    Dim b As String
    ResolveSymbol = UCase$(Trim$(raw))
    If Len(ResolveSymbol) = 0 Then Exit Function
    Set wsQ = ThisWorkbook.Worksheets("Notowania")
    If FindQuoteByYahooSymbol(wsQ, ResolveSymbol) > 0 Then Exit Function
    lastRow = wsQ.Cells(wsQ.Rows.Count, "S").End(xlUp).Row
    For r = FIRST_QUOTE_ROW To lastRow
        b = UCase$(Trim$(CStr(wsQ.Cells(r, "B").Value)))
        If InStr(b, ":") > 0 Then b = Mid$(b, InStr(b, ":") + 1)
        If b = ResolveSymbol And Len(Trim$(CStr(wsQ.Cells(r, "S").Value))) > 0 Then
            ResolveSymbol = UCase$(Trim$(CStr(wsQ.Cells(r, "S").Value)))
            Exit Function
        End If
    Next r
End Function

Private Function MetricOr(ByVal m As Object, ByVal key As String, ByVal fallback As Variant) As Variant
    If m.Exists(key) Then MetricOr = m(key) Else MetricOr = fallback
End Function

' Wszystkie liczby dla jednego instrumentu (arkusz spÛ≥ki i lista obserwowanych liczπ tak samo).
Private Function ComputeMetrics(ByRef cd As ChartData, ByRef bench As ChartData, ByRef fxUsd As ChartData, _
                                ByRef fx As ChartData, ByVal curFx As Boolean) As Object
    Dim m As Object
    Dim yrs As Variant
    Dim i As Long, k As Long, y As Long, idx As Long
    Dim res As Double
    Dim annual(0 To 10) As Double, yearList(0 To 10) As Long
    Dim annV As Variant, yrV As Variant
    Dim ttm As Double, nTtm As Long, yld As Double
    Dim avgYld5 As Double, nAvg As Long, yePx As Double
    Dim payYears As Long, upYears As Long, cuts As Long
    Dim mdd As Double, peakD As Date, troughD As Date, recM As Long, curDD As Double
    Dim paidMonth(1 To 12) As Boolean
    Dim mText As String, freq As String
    Dim isEtf As Boolean, divNA As Boolean
    Dim dc As Collection, lc As Collection
    Dim g5 As Double, hasG5 As Boolean
    Dim mNames As Variant

    Set m = CreateObject("Scripting.Dictionary")
    isEtf = (UCase$(cd.instType) = "ETF" Or UCase$(cd.instType) = "MUTUALFUND")
    m("isEtf") = isEtf

    ' Zwroty.
    yrs = Array(1, 3, 5, 10)
    For i = 0 To 3
        If Cagr(cd, yrs(i), res) Then m("cC" & yrs(i)) = res
        If curFx Then
            If CagrConv(cd, fx, yrs(i), res) Then m("cP" & yrs(i)) = res
        ElseIf m.Exists("cC" & yrs(i)) Then
            m("cP" & yrs(i)) = m("cC" & yrs(i))
        End If
        If CagrConv(bench, fxUsd, yrs(i), res) Then m("cB" & yrs(i)) = res
    Next i
    MaxDrawdown cd, mdd, peakD, troughD, recM, curDD
    m("mdd") = mdd
    m("peak") = peakD
    m("trough") = troughD
    m("rec") = recM
    m("curDD") = curDD

    ' Dywidendy: kwoty roczne (11 lat: 10 pe≥nych + bieøπcy), 12 mies., miesiπce wyp≥at.
    y = Year(Date)
    For k = 0 To 10
        yearList(k) = y - 10 + k
    Next k
    For k = 1 To cd.divCnt
        idx = Year(cd.divD(k)) - (y - 10)
        If idx >= 0 And idx <= 10 Then annual(idx) = annual(idx) + cd.divA(k)
        If cd.divD(k) > Date - 365 Then
            ttm = ttm + cd.divA(k)
            nTtm = nTtm + 1
            paidMonth(Month(cd.divD(k))) = True
        End If
    Next k
    If cd.price > 0 Then yld = ttm / cd.price
    If annual(9) > 0 And annual(4) > 0 Then
        g5 = (annual(9) / annual(4)) ^ (1 / 5) - 1
        hasG5 = True
        m("g5") = g5
    End If
    For k = 9 To 0 Step -1
        If annual(k) > 0 Then payYears = payYears + 1 Else Exit For
    Next k
    For k = 9 To 1 Step -1
        If annual(k - 1) > 0 And annual(k) > annual(k - 1) * 1.0001 Then upYears = upYears + 1 Else Exit For
    Next k
    For k = 1 To 9
        If annual(k - 1) > 0 And annual(k) < annual(k - 1) * 0.98 Then cuts = cuts + 1
    Next k
    Select Case nTtm
        Case 0: freq = IIf(isEtf, "brak wyp≥at (ETF akumulujπcy)", "brak wyp≥at")
        Case 1: freq = "raz w roku"
        Case 2: freq = "co pÛ≥ roku"
        Case 3 To 5: freq = "co kwarta≥"
        Case Else: freq = "co miesiπc"
    End Select
    mNames = Array("sty", "lut", "mar", "kwi", "maj", "cze", "lip", "sie", "wrz", "paü", "lis", "gru")
    For k = 1 To 12
        If paidMonth(k) Then mText = mText & IIf(Len(mText) > 0, ", ", "") & mNames(k - 1)
    Next k
    For k = 5 To 9
        yePx = PriceAtYearEnd(cd, yearList(k))
        If annual(k) > 0 And yePx > 0 Then
            avgYld5 = avgYld5 + annual(k) / yePx
            nAvg = nAvg + 1
        End If
    Next k
    If nAvg > 0 Then avgYld5 = avgYld5 / nAvg
    divNA = (isEtf And nTtm = 0 And payYears = 0)

    ReDim annV(0 To 10)
    ReDim yrV(0 To 10)
    For k = 0 To 10
        annV(k) = annual(k)
        yrV(k) = yearList(k)
    Next k
    m("annual") = annV
    m("years") = yrV
    m("ttm") = ttm
    m("nTtm") = nTtm
    m("yld") = yld
    m("pay") = payYears
    m("up") = upYears
    m("cuts") = cuts
    m("freq") = freq
    m("months") = mText
    m("avgYld5") = avgYld5
    m("divNA") = divNA

    ' Testy "x/6" (jak w Simply Wall St): proste warunki spe≥nia / nie spe≥nia.
    Set dc = New Collection
    dc.Add Array("Stopa dywidendy powyøej 2% (" & Format$(yld, "0.0%") & ")", yld > 0.02)
    dc.Add Array("Wyp≥aty co roku od co najmniej 10 lat (" & payYears & ")", payYears >= 10)
    dc.Add Array("Podwyøki od co najmniej 5 lat z rzÍdu (" & upYears & ")", upYears >= 5)
    If hasG5 Then
        dc.Add Array("Wzrost dywidendy w 5 lat powyøej 3% rocznie (" & Format$(g5, "0.0%") & ")", g5 > 0.03)
    Else
        dc.Add Array("Wzrost dywidendy w 5 lat powyøej 3% rocznie (brak danych)", False)
    End If
    dc.Add Array("Bez obniøki dywidendy w 10 lat (obniøki: " & cuts & ")", cuts = 0 And payYears > 0)
    If avgYld5 > 0 Then
        dc.Add Array("Stopa wyøsza niø jej úrednia z 5 lat (" & Format$(avgYld5, "0.0%") & ")", yld > avgYld5)
    Else
        dc.Add Array("Stopa wyøsza niø jej úrednia z 5 lat (brak danych)", False)
    End If
    Set lc = New Collection
    If m.Exists("cP5") And m.Exists("cB5") Then
        lc.Add Array("5 lat: lepiej niø S&P 500 w z≥otych (" & Format$(m("cP5"), "0.0%") & " vs " & Format$(m("cB5"), "0.0%") & " rocznie)", m("cP5") > m("cB5"))
    Else
        lc.Add Array("5 lat: lepiej niø S&P 500 w z≥otych (za krÛtka historia)", False)
    End If
    If m.Exists("cP10") And m.Exists("cB10") Then
        lc.Add Array("10 lat: lepiej niø S&P 500 w z≥otych (" & Format$(m("cP10"), "0.0%") & " vs " & Format$(m("cB10"), "0.0%") & " rocznie)", m("cP10") > m("cB10"))
    Else
        lc.Add Array("10 lat: lepiej niø S&P 500 w z≥otych (za krÛtka historia)", False)
    End If
    If m.Exists("cP10") Then
        lc.Add Array("10 lat: zarobek w z≥otych (" & Format$(m("cP10"), "0.0%") & " rocznie)", m("cP10") > 0)
    Else
        lc.Add Array("10 lat: zarobek w z≥otych (za krÛtka historia)", False)
    End If
    lc.Add Array("NajwiÍkszy spadek p≥ytszy niø 40% (" & Format$(mdd, "0%") & ")", mdd > -0.4)
    lc.Add Array("Spadek odrobiony w mniej niø 2 lata" & IIf(recM >= 0, " (" & recM & " mies.)", " (jeszcze nie)"), (recM >= 0 And recM < 24) Or mdd > -0.1)
    lc.Add Array("Kurs blisko szczytu z 10 lat (" & Format$(curDD, "0%") & ")", curDD > -0.15)
    Set m("divChecks") = dc
    Set m("ltChecks") = lc
    m("divScore") = CountPass(dc)
    m("ltScore") = CountPass(lc)
    Set ComputeMetrics = m
End Function

Private Function CountPass(ByVal c As Collection) As Long
    Dim it As Variant
    For Each it In c
        If it(1) Then CountPass = CountPass + 1
    Next it
End Function

Private Sub RenderScore(ByVal ws As Worksheet, ByVal m As Object)
    Dim it As Variant
    Dim r As Long
    SectionTitle ws, R_SCORE, "Ocena: proste testy (spe≥nia / nie spe≥nia), nie rekomendacja"
    If m("divNA") Then
        Tile ws, R_SCORE + 1, "B", "Dywidenda", "nie dotyczy (ETF akumulujπcy)", "@"
    Else
        Tile ws, R_SCORE + 1, "B", "Dywidenda", m("divScore") & " / 6", "@"
    End If
    Tile ws, R_SCORE + 1, "D", "D≥ugi termin", m("ltScore") & " / 6", "@"
    ws.Cells(R_SCORE + 2, "B").Font.Color = ScoreColor(m("divScore"), m("divNA"))
    ws.Cells(R_SCORE + 2, "D").Font.Color = ScoreColor(m("ltScore"), False)
    r = R_SCORE + 3
    For Each it In m("divChecks")
        CheckLine ws.Cells(r, "B"), it, m("divNA")
        r = r + 1
    Next it
    r = R_SCORE + 3
    For Each it In m("ltChecks")
        CheckLine ws.Cells(r, "D"), it, False
        r = r + 1
    Next it
End Sub

Private Function ScoreColor(ByVal n As Long, ByVal na As Boolean) As Long
    If na Then
        ScoreColor = C_MUTED
    ElseIf n >= 4 Then
        ScoreColor = C_OK
    ElseIf n >= 2 Then
        ScoreColor = C_WARN
    Else
        ScoreColor = C_BAD
    End If
End Function

Private Sub CheckLine(ByVal c As Range, ByVal it As Variant, ByVal na As Boolean)
    c.Value = IIf(it(1), ChrW(10003), ChrW(10007)) & "  " & it(0)
    c.Font.Size = 9
    If na Then
        c.Font.Color = C_MUTED
    ElseIf it(1) Then
        c.Font.Color = C_OK
    Else
        c.Font.Color = C_BAD
    End If
End Sub

Private Sub ClearResults(ByVal ws As Worksheet)
    Do While ws.ChartObjects.Count > 0
        ws.ChartObjects(1).Delete
    Loop
    With ws.Range("B6:G100")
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
    ws.Range("B6:G100").FormatConditions.Delete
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
    Set co = ws.ChartObjects.Add(ws.Range("B" & R_CHART).Left, ws.Range("B" & R_CHART).Top, ws.Range("B1:G1").Width, ws.Range("B" & R_CHART & ":B" & (R_CHART + 12)).Height)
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
Private Sub WritePosition(ByVal ws As Worksheet, ByVal sym As String, ByRef cd As ChartData, ByVal m As Object, _
                          ByVal curFx As Boolean, ByRef fx As ChartData)
    Dim wsQ As Worksheet, wsP As Worksheet
    Dim qRow As Long, pRow As Long
    Dim nm As String
    Dim units As Double, cost As Double, posValue As Double
    Dim fxNow As Double
    Dim got As Variant
    Dim yoc As Double, income As Double

    Set wsQ = ThisWorkbook.Worksheets("Notowania")
    Set wsP = ThisWorkbook.Worksheets("Pozycje")
    qRow = FindQuoteByYahooSymbol(wsQ, sym)
    SectionTitle ws, R_POS, "Twoja pozycja"
    If qRow = 0 Then
        ws.Cells(R_POS + 1, "B").Value = "Nie masz tej pozycji w portfelu."
        ws.Cells(R_POS + 1, "B").Font.Color = C_MUTED
        Exit Sub
    End If
    pRow = qRow - QUOTE_ROW_OFFSET
    nm = CStr(wsQ.Cells(qRow, "A").Value)
    units = NumVal(wsP.Cells(pRow, "D").Value)
    cost = NumVal(wsP.Cells(pRow, "F").Value)
    posValue = NumVal(wsP.Cells(pRow, "G").Value)
    fxNow = 1
    If curFx And fx.ok And fx.cnt > 0 Then fxNow = fx.px(fx.cnt)
    On Error Resume Next
    got = Application.Evaluate("=IFERROR(SUMIFS(INDEX(" & DATA_SHEET & "!$AP$2#,0,5),INDEX(" & DATA_SHEET & "!$AP$2#,0,2),""" & Replace(nm, """", """""") & """),0)")
    On Error GoTo 0
    If Not IsNumeric(got) Then got = 0
    income = m("ttm") * units * fxNow * (1 - WithholdingRate(cd.cur))
    If cost > 0 Then yoc = m("ttm") * units * fxNow / cost

    Tile ws, R_POS + 1, "B", "Liczba jednostek", units, "0.####"
    Tile ws, R_POS + 1, "C", "WartoúÊ", posValue, "#,##0.00 ""z≥"""
    Tile ws, R_POS + 1, "D", "Zysk / strata", posValue - cost, "+#,##0.00 ""z≥"";-#,##0.00 ""z≥"";0.00 ""z≥"""
    Tile ws, R_POS + 1, "E", "Otrzymane dywidendy (netto)", got, "#,##0.00 ""z≥"""
    If posValue - cost > 0 Then ws.Cells(R_POS + 2, "D").Font.Color = C_OK
    If posValue - cost < 0 Then ws.Cells(R_POS + 2, "D").Font.Color = C_BAD

    Tile ws, R_POS + 3, "B", "Dywidendy na rok (netto, szacunek)", income, "#,##0.00 ""z≥"""
    Tile ws, R_POS + 3, "C", "Stopa od Twojego kosztu", yoc, "0.00%"
    If m.Exists("g5") And yoc > 0 Then
        Tile ws, R_POS + 3, "D", "Stopa od kosztu za 5 lat*", yoc * (1 + m("g5")) ^ 5, "0.00%"
        Tile ws, R_POS + 3, "E", "Stopa od kosztu za 10 lat*", yoc * (1 + m("g5")) ^ 10, "0.00%"
        ws.Cells(R_POS + 5, "B").Value = "* gdyby dywidenda dalej ros≥a jak úrednio przez 5 lat (" & Format$(m("g5"), "0.0%") & _
                                         " rocznie), bez dokupowania. Podatek u ürÛd≥a: " & Format$(WithholdingRate(cd.cur), "0%") & "."
        ws.Cells(R_POS + 5, "B").Font.Size = 8.5
        ws.Cells(R_POS + 5, "B").Font.Color = C_MUTED
    End If
End Sub

' ---------------------------------------------------------------------------
' LISTA OBSERWOWANYCH (kolumny J:Q): symbol w J, reszta liczy siÍ przyciskiem.
' ---------------------------------------------------------------------------
Public Sub RefreshWatchlistNow(Optional ByVal fromButton As Boolean = False)
    RefreshWatchlist True
End Sub

Public Sub RefreshWatchlist(Optional ByVal showMessage As Boolean = False)
    Dim ws As Worksheet
    Dim r As Long, n As Long, nOk As Long
    Dim sym As String
    Dim cd As ChartData, bench As ChartData, fxUsd As ChartData, fx As ChartData
    Dim fxCur As String
    Dim curFx As Boolean
    Dim m As Object

    On Error GoTo Failed
    Set ws = ThisWorkbook.Worksheets(STOCK_SHEET)
    Application.ScreenUpdating = False
    Application.StatusBar = "Pobieranie S&P 500 i USD/PLN..."
    FetchMonthly BENCH_SYMBOL, bench
    FetchMonthly "USDPLN=X", fxUsd
    For r = W_FIRST To W_LAST
        ws.Range(ws.Cells(r, "K"), ws.Cells(r, "Q")).ClearContents
        ws.Range(ws.Cells(r, "K"), ws.Cells(r, "Q")).Font.Color = C_FG
        sym = ResolveSymbol(CStr(ws.Cells(r, "J").Value))
        If Len(sym) = 0 Then GoTo NextRow
        n = n + 1
        ws.Cells(r, "J").Value = sym
        ws.Range(ws.Cells(r, "L"), ws.Cells(r, "M")).NumberFormat = "@"
        Application.StatusBar = "Lista obserwowanych: " & sym & "..."
        FetchMonthly sym, cd
        If Not cd.ok Then
            ws.Cells(r, "K").Value = "brak danych - sprawdü symbol"
            ws.Cells(r, "K").Font.Color = C_BAD
            GoTo NextRow
        End If
        curFx = (UCase$(cd.cur) <> "PLN")
        If curFx Then
            If UCase$(cd.cur) = "USD" Then
                fx = fxUsd
            ElseIf UCase$(cd.cur) <> fxCur Then
                FetchMonthly UCase$(cd.cur) & "PLN=X", fx
                fxCur = UCase$(cd.cur)
            End If
            If UCase$(cd.cur) = "USD" Then fxCur = ""
        End If
        Set m = ComputeMetrics(cd, bench, fxUsd, fx, curFx)
        ws.Cells(r, "K").Value = IIf(Len(cd.instName) > 0, cd.instName, sym)
        If m("divNA") Then
            ws.Cells(r, "L").Value = "-"
        Else
            ws.Cells(r, "L").Value = m("divScore") & "/6"
            ws.Cells(r, "L").Font.Color = ScoreColor(m("divScore"), False)
        End If
        ws.Cells(r, "M").Value = m("ltScore") & "/6"
        ws.Cells(r, "M").Font.Color = ScoreColor(m("ltScore"), False)
        ws.Cells(r, "N").Value = m("yld")
        ws.Cells(r, "O").Value = MetricOr(m, "g5", "-")
        ws.Cells(r, "P").Value = MetricOr(m, "cP5", "-")
        ws.Cells(r, "Q").Value = m("mdd")
        nOk = nOk + 1
NextRow:
    Next r
    ws.Range("J5").Value = "Odúwieøono " & Format$(Now, "dd.mm.yyyy hh:mm") & " (" & nOk & "/" & n & ")."
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Exit Sub
Failed:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    If showMessage Then MsgBox "Odúwieøanie listy przerwane: " & Err.Description, vbExclamation, "Lista obserwowanych"
End Sub

Private Sub SetupWatchlist(ByVal ws As Worksheet, ByVal keep As Variant)
    With ws
        .Columns("I").ColumnWidth = 3
        .Columns("J").ColumnWidth = 11
        .Columns("K").ColumnWidth = 26
        .Columns("L:Q").ColumnWidth = 11
        .Range("J4").Value = "Lista obserwowanych"
        .Range("J4").Font.Size = 12
        .Range("J4").Font.Bold = True
        .Range("J5").Font.Size = 8.5
        .Range("J5").Font.Color = C_MUTED
        .Range(.Cells(W_HDR, "J"), .Cells(W_HDR, "Q")).Value = Array("Symbol", "Nazwa", "Dywidenda (test)", "D≥ugi termin (test)", _
            "Stopa dywidendy", "Wzrost dyw. 5 lat", "Zwrot 5 lat (PLN, rocznie)", "Najw. spadek 10 lat")
        StyleTableHeader .Range(.Cells(W_HDR, "J"), .Cells(W_HDR, "Q"))
        .Range(.Cells(W_HDR, "J"), .Cells(W_HDR, "Q")).WrapText = True
        .Rows(W_HDR).RowHeight = 30
        StyleTableBody .Range(.Cells(W_FIRST, "J"), .Cells(W_LAST, "Q"))
        With .Range(.Cells(W_FIRST, "J"), .Cells(W_LAST, "J"))
            .Interior.Color = C_INPUT
            .Borders.Color = C_BORDER
            .NumberFormat = "@"
        End With
        .Range(.Cells(W_FIRST, "L"), .Cells(W_LAST, "Q")).HorizontalAlignment = xlRight
        .Range(.Cells(W_FIRST, "J"), .Cells(W_LAST, "K")).HorizontalAlignment = xlLeft
        ' Wynik "5/6" jako tekst - inaczej Excel zamienia go na datÍ.
        .Range(.Cells(W_FIRST, "L"), .Cells(W_LAST, "M")).NumberFormat = "@"
        .Range(.Cells(W_FIRST, "N"), .Cells(W_LAST, "N")).NumberFormat = "0.00%"
        .Range(.Cells(W_FIRST, "O"), .Cells(W_LAST, "P")).NumberFormat = "+0.0%;-0.0%;0.0%"
        .Range(.Cells(W_FIRST, "Q"), .Cells(W_LAST, "Q")).NumberFormat = "0%"
        .Cells(W_LAST + 1, "J").Value = "Wpisz symbole w kolumnie J i kliknij ODåWIEØ LIST . Øeby obejrzeÊ szczegÛ≥y, przepisz symbol do C4 i kliknij SPRAWDè."
        .Cells(W_LAST + 1, "J").Font.Size = 8.5
        .Cells(W_LAST + 1, "J").Font.Color = C_MUTED
        If IsArray(keep) Then .Range(.Cells(W_FIRST, "J"), .Cells(W_LAST, "Q")).Value = keep
    End With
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
