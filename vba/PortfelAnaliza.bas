Attribute VB_Name = "PortfelAnaliza"
Option Explicit

' ---------------------------------------------------------------------------
' ARKUSZ "ANALIZA" - portfel na tle rynku.
' Dwa indeksy porównawcze (domyœlnie S&P 500 i WIG), oba przeliczone na z³ote.
' Notowania pobierane z Yahoo do tabeli Benchmarki (ukryty arkusz Dane)
' przy ka¿dej aktualizacji kursów. Zwrot portfela liczony bez wp³ywu wp³at
' i wyp³at (zwroty miêdzy wpisami historii mno¿one ³añcuchowo).
' ---------------------------------------------------------------------------
Public Const BENCH_TABLE As String = "Benchmarki"
Public Const BENCH_ANCHOR As String = "CA1"
Private Const SET_ROW As Long = 7            ' Analiza: I7:J8 = nazwy i symbole indeksów
Private Const CMP_ROW As Long = 6            ' Analiza: tabela porównania B6:E9
Private Const CHART_ROW As Long = 12         ' Analiza: wykres B12:G31
Private Const PERIOD_ROW As Long = 33        ' Analiza: tabela okresów od B33

Public Sub GoToAnalysis(Optional ByVal fromButton As Boolean = False)
    ThisWorkbook.Worksheets(ANALYSIS_SHEET).Activate
    ThisWorkbook.Worksheets(ANALYSIS_SHEET).Range("A1").Select
End Sub

Public Sub SetupAnalysisSheet(Optional ByVal fromCode As Boolean = False)
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim keepSet As Variant
    Dim keepPeriod As String
    Dim r As Long

    keepSet = Array("S&P 500", "^GSPC", "mWIG40", "MWIG40.WA")
    keepPeriod = "Miesi¹c"
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ANALYSIS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(DASH_SHEET))
        ws.Name = ANALYSIS_SHEET
    Else
        ' Zachowaj ustawienia wpisane przez u¿ytkownika.
        If CStr(ws.Range("I6").Value) = "Porównanie z" Then
            For r = 0 To 1
                If Len(Trim$(CStr(ws.Cells(SET_ROW + r, "I").Value))) > 0 Then keepSet(r * 2) = Trim$(CStr(ws.Cells(SET_ROW + r, "I").Value))
                If Len(Trim$(CStr(ws.Cells(SET_ROW + r, "J").Value))) > 0 Then keepSet(r * 2 + 1) = Trim$(CStr(ws.Cells(SET_ROW + r, "J").Value))
                ' Dawny domyœlny WIG (Yahoo nie ma jego historii) -> mWIG40.
                If UCase$(CStr(keepSet(r * 2 + 1))) = "WIG.WA" Then
                    keepSet(r * 2) = "mWIG40"
                    keepSet(r * 2 + 1) = "MWIG40.WA"
                End If
            Next r
            If CStr(ws.Cells(PERIOD_ROW, "G").Value) = "Rok" Then keepPeriod = "Rok"
        End If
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

    ' Tabela notowañ indeksów i kolumny historii (formu³y ni¿ej z nich korzystaj¹).
    EnsureBenchmarkTable
    Set lo = SetupHistoryColumns()

    With ws
        .Columns("A").ColumnWidth = 2
        .Columns("B").ColumnWidth = 26
        .Columns("C:G").ColumnWidth = 17
        .Columns("H").ColumnWidth = 4
        .Columns("I").ColumnWidth = 14
        .Columns("J").ColumnWidth = 12

        .Range("B1").Value = "Portfel na tle rynku"
        .Range("B1").Font.Size = 20
        .Range("B1").Font.Bold = True
        .Rows(1).RowHeight = 36
        .Range("B1").VerticalAlignment = xlCenter
        .Range("B2").Value = "Czy Twoje inwestycje radz¹ sobie lepiej ni¿ rynek? Porównanie z dwoma indeksami, oba przeliczone na z³ote."
        .Range("B2").Font.Color = C_MUTED

        ' Jedno zdanie z wnioskiem.
        With .Range("B4:G4")
            .Merge
            .WrapText = True
            .VerticalAlignment = xlCenter
            .Font.Size = 12
            .Font.Bold = True
        End With
        .Rows(4).RowHeight = 40
        SetF2 .Range("B4"), SummaryFormula()

        ' Ustawienia: nazwy i symbole Yahoo indeksów.
        .Columns("K").ColumnWidth = 12
        .Range("I6").Value = "Porównanie z"
        .Range("J6").Value = "Symbol"
        .Range("K6").Value = "ród³o danych"
        .Range("I6:K6").Font.Size = 9
        .Range("I6:K6").Font.Color = C_MUTED
        .Range("K7:K8").Font.Size = 9
        .Range("K7:K8").Font.Color = C_MUTED
        For r = 0 To 1
            .Cells(SET_ROW + r, "I").Value = keepSet(r * 2)
            .Cells(SET_ROW + r, "J").NumberFormat = "@"
            .Cells(SET_ROW + r, "J").Value = keepSet(r * 2 + 1)
        Next r
        With .Range(.Cells(SET_ROW, "I"), .Cells(SET_ROW + 1, "J"))
            .Interior.Color = C_INPUT
            .Borders.Color = C_BORDER
        End With
        .Range("I9").Value = "Po zmianie kliknij AKTUALIZUJ KURSY."
        .Range("I10").Value = "Np. WIG20.WA, ^NDX, ^STOXX50E albo stooq:wig."
        .Range("I9:I10").Font.Size = 8
        .Range("I9:I10").Font.Color = C_MUTED

        ' Tabela porównania.
        .Range(.Cells(CMP_ROW, "B"), .Cells(CMP_ROW, "E")).Value = Array("", "Zwrot od pocz¹tku", "Ile masz / mia³byœ dziœ *", "Twój portfel lepszy o")
        StyleTableHeader .Range(.Cells(CMP_ROW, "B"), .Cells(CMP_ROW, "E"))
        .Cells(CMP_ROW + 1, "B").Value = "Twój portfel"
        SetF2 .Cells(CMP_ROW + 2, "B"), "=$I$" & SET_ROW
        SetF2 .Cells(CMP_ROW + 3, "B"), "=$I$" & (SET_ROW + 1)
        SetF2 .Cells(CMP_ROW + 1, "C"), LastOf("Stopa portfela")
        SetF2 .Cells(CMP_ROW + 2, "C"), LastOf("Stopa B1")
        SetF2 .Cells(CMP_ROW + 3, "C"), LastOf("Stopa B2")
        SetF2 .Cells(CMP_ROW + 1, "D"), LastOf("Wartoœæ portfela")
        SetF2 .Cells(CMP_ROW + 2, "D"), LastOf("Gdyby w B1")
        SetF2 .Cells(CMP_ROW + 3, "D"), LastOf("Gdyby w B2")
        .Cells(CMP_ROW + 1, "E").Value = "-"
        SetF2 .Cells(CMP_ROW + 2, "E"), "=IF(AND(ISNUMBER(D" & (CMP_ROW + 1) & "),ISNUMBER(D" & (CMP_ROW + 2) & ")),D" & (CMP_ROW + 1) & "-D" & (CMP_ROW + 2) & ",""-"")"
        SetF2 .Cells(CMP_ROW + 3, "E"), "=IF(AND(ISNUMBER(D" & (CMP_ROW + 1) & "),ISNUMBER(D" & (CMP_ROW + 3) & ")),D" & (CMP_ROW + 1) & "-D" & (CMP_ROW + 3) & ",""-"")"
        StyleTableBody .Range(.Cells(CMP_ROW + 1, "B"), .Cells(CMP_ROW + 3, "E"))
        .Range(.Cells(CMP_ROW + 1, "B"), .Cells(CMP_ROW + 3, "B")).Font.Bold = True
        .Range(.Cells(CMP_ROW + 1, "C"), .Cells(CMP_ROW + 3, "E")).HorizontalAlignment = xlRight
        .Range(.Cells(CMP_ROW + 1, "C"), .Cells(CMP_ROW + 3, "C")).NumberFormat = "+0.00%;-0.00%;0.00%"
        .Range(.Cells(CMP_ROW + 1, "D"), .Cells(CMP_ROW + 3, "D")).NumberFormat = "#,##0.00 ""z³"""
        .Range(.Cells(CMP_ROW + 1, "E"), .Cells(CMP_ROW + 3, "E")).NumberFormat = "+#,##0.00 ""z³"";-#,##0.00 ""z³"";0.00 ""z³"""
        .Rows(CMP_ROW + 1).Resize(3).RowHeight = 24
        .Range(.Cells(CMP_ROW + 1, "B"), .Cells(CMP_ROW + 3, "E")).Font.Size = 11
        AddSignFormat .Range(.Cells(CMP_ROW + 1, "C"), .Cells(CMP_ROW + 3, "C"))
        AddSignFormat .Range(.Cells(CMP_ROW + 2, "E"), .Cells(CMP_ROW + 3, "E"))
        With .Range(.Cells(CMP_ROW + 4, "B"), .Cells(CMP_ROW + 4, "G"))
            .Merge
            .WrapText = True
            .VerticalAlignment = xlTop
            .Font.Size = 8.5
            .Font.Color = C_MUTED
        End With
        .Cells(CMP_ROW + 4, "B").Value = "* Dla indeksu: ile mia³byœ dziœ, gdyby ka¿d¹ swoj¹ wp³atê (i wyp³atê) w tym samym dniu wk³adaæ w ten indeks zamiast w portfel. " & _
            "Zwrot portfela liczony jest bez wp³ywu wp³at i wyp³at, wiêc mo¿na go uczciwie porównaæ ze zwrotem indeksu."
        .Rows(CMP_ROW + 4).RowHeight = 30

        ' Okresy.
        .Cells(PERIOD_ROW, "B").Value = "Okres po okresie (najnowsze na górze)"
        .Cells(PERIOD_ROW, "B").Font.Size = 12
        .Cells(PERIOD_ROW, "B").Font.Bold = True
        .Cells(PERIOD_ROW, "F").Value = "Poka¿ wg:"
        .Cells(PERIOD_ROW, "F").HorizontalAlignment = xlRight
        .Cells(PERIOD_ROW, "F").Font.Color = C_MUTED
        .Cells(PERIOD_ROW, "G").Value = keepPeriod
        .Cells(PERIOD_ROW, "G").Interior.Color = C_INPUT
        .Cells(PERIOD_ROW, "G").Borders.Color = C_BORDER
        AddListValidation .Cells(PERIOD_ROW, "G"), "Miesi¹c" & Application.International(xlListSeparator) & "Rok", True
        .Range(.Cells(PERIOD_ROW + 1, "B"), .Cells(PERIOD_ROW + 1, "G")).Value = Array("Okres", "Twój portfel", "", "", "Zysk portfela", "Wp³aty netto w okresie")
        SetF2 .Cells(PERIOD_ROW + 1, "D"), "=$I$" & SET_ROW
        SetF2 .Cells(PERIOD_ROW + 1, "E"), "=$I$" & (SET_ROW + 1)
        StyleTableHeader .Range(.Cells(PERIOD_ROW + 1, "B"), .Cells(PERIOD_ROW + 1, "G"))
        SetF2 .Cells(PERIOD_ROW + 2, "B"), PeriodTableFormula()
        StyleTableBody .Range(.Cells(PERIOD_ROW + 2, "B"), .Cells(PERIOD_ROW + 60, "G"))
        .Range(.Cells(PERIOD_ROW + 2, "B"), .Cells(PERIOD_ROW + 60, "B")).HorizontalAlignment = xlLeft
        .Range(.Cells(PERIOD_ROW + 2, "C"), .Cells(PERIOD_ROW + 60, "G")).HorizontalAlignment = xlRight
        .Range(.Cells(PERIOD_ROW + 2, "C"), .Cells(PERIOD_ROW + 60, "E")).NumberFormat = "+0.00%;-0.00%;0.00%"
        .Range(.Cells(PERIOD_ROW + 2, "F"), .Cells(PERIOD_ROW + 60, "G")).NumberFormat = "#,##0.00;-#,##0.00;0.00"
        AddSignFormat .Range(.Cells(PERIOD_ROW + 2, "C"), .Cells(PERIOD_ROW + 60, "F"))
    End With

    BuildAnalysisCharts ws, lo
End Sub

' Zielony / czerwony tekst dla liczb dodatnich / ujemnych.
Private Sub AddSignFormat(ByVal rng As Range)
    Dim a As String
    a = rng.Cells(1, 1).Address(False, False)
    rng.FormatConditions.Add(Type:=xlExpression, Formula1:=ToLocalFormula("=AND(ISNUMBER(" & a & ")," & a & ">0)")).Font.Color = C_OK
    rng.FormatConditions.Add(Type:=xlExpression, Formula1:=ToLocalFormula("=AND(ISNUMBER(" & a & ")," & a & "<0)")).Font.Color = C_BAD
End Sub

' Formatowanie warunkowe przyjmuje formu³y w jêzyku Excela (np. po polsku: ORAZ, CZY.LICZBA, ";").
' T³umaczenie: angielska formu³a wpisana do pustej komórki i odczytana jako FormulaLocal.
Private Function ToLocalFormula(ByVal f As String) As String
    Dim c As Range
    Set c = ThisWorkbook.Worksheets(DATA_SHEET).Range("DZ5000")
    c.Formula = f
    ToLocalFormula = c.FormulaLocal
    c.ClearContents
End Function

' Ostatnia wartoœæ kolumny historii (albo "brak danych").
Private Function LastOf(ByVal colName As String) As String
    LastOf = "=IFERROR(INDEX(" & HISTORY_TABLE & "[" & colName & "],ROWS(" & HISTORY_TABLE & "[" & colName & "])),""brak danych"")"
End Function

Private Function SummaryFormula() As String
    Dim p As String, a As String, b As String
    p = "$C$" & (CMP_ROW + 1)
    a = "$C$" & (CMP_ROW + 2)
    b = "$C$" & (CMP_ROW + 3)
    SummaryFormula = "=IFERROR(LET(sinceD,MIN(" & HISTORY_TABLE & "[Data])," & _
        "zwrotP," & p & ",zwrotA," & a & ",zwrotB," & b & ",nazwaA,$I$" & SET_ROW & ",nazwaB,$I$" & (SET_ROW + 1) & "," & _
        "okA,ISNUMBER(zwrotA),okB,ISNUMBER(zwrotB)," & _
        "pct,LAMBDA(x,IF(x>=0,""+"",""-"")&FIXED(ABS(x)*100,2)&""%"")," & _
        "werdykt,IF(AND(okA,okB),IF(AND(zwrotP>zwrotA,zwrotP>zwrotB),""Radzisz sobie lepiej ni¿ oba indeksy.""," & _
        "IF(AND(zwrotP<zwrotA,zwrotP<zwrotB),""Na razie oba indeksy radz¹ sobie lepiej ni¿ Twój portfel.""," & _
        """Wypadasz lepiej ni¿ ""&IF(zwrotP>zwrotA,nazwaA,nazwaB)&"", ale gorzej ni¿ ""&IF(zwrotP>zwrotA,nazwaB,nazwaA)&"".""))," & _
        """(brak notowañ indeksu - kliknij AKTUALIZUJ KURSY)"")," & _
        """Od ""&RIGHT(""0""&DAY(sinceD),2)&"".""&RIGHT(""0""&MONTH(sinceD),2)&"".""&YEAR(sinceD)&"": Twój portfel ""&pct(zwrotP)" & _
        "&IF(okA,"", ""&nazwaA&"" ""&pct(zwrotA),"""")&IF(okB,"", ""&nazwaB&"" ""&pct(zwrotB),"""")&"". ""&werdykt)," & _
        """Brak danych w historii portfela - kliknij AKTUALIZUJ KURSY."")"
End Function

Public Function PeriodTableFormula() As String
    PeriodTableFormula = "=IFERROR(LET(" & _
        "dni,INT(" & HISTORY_TABLE & "[Data]),okres,$G$" & PERIOD_ROW & "," & _
        "keyArr,IF(okres=""Rok"",YEAR(dni),YEAR(dni)*100+MONTH(dni))," & _
        "uniq,UNIQUE(keyArr),seq,SEQUENCE(ROWS(uniq))," & _
        "endIx,XMATCH(uniq,keyArr,0,-1)," & _
        "prvIx,IF(seq=1,1,INDEX(endIx,IF(seq=1,1,seq-1)))," & _
        "valA," & HISTORY_TABLE & "[Wartoœæ portfela],depA," & HISTORY_TABLE & "[Wp³aty netto]," & _
        "idxA," & HISTORY_TABLE & "[Indeks portfela],cenaA," & HISTORY_TABLE & "[Cena B1],cenaB," & HISTORY_TABLE & "[Cena B2]," & _
        "vEnd,INDEX(valA,endIx),vSt,INDEX(valA,prvIx),dEnd,INDEX(depA,endIx),dSt,INDEX(depA,prvIx)," & _
        "rPort,INDEX(idxA,endIx)/INDEX(idxA,prvIx)-1," & _
        "rBenA,IFERROR(INDEX(cenaA,endIx)/INDEX(cenaA,prvIx)-1,""-"")," & _
        "rBenB,IFERROR(INDEX(cenaB,endIx)/INDEX(cenaB,prvIx)-1,""-"")," & _
        "lbl,IF(okres=""Rok"",""""&uniq,RIGHT(""0""&MOD(uniq,100),2)&"".""&INT(uniq/100))," & _
        "SORTBY(HSTACK(lbl,rPort,rBenA,rBenB,vEnd-vSt-(dEnd-dSt),dEnd-dSt),uniq,-1))," & _
        """Brak danych w historii portfela"")"
End Function

' Kolumny obliczeniowe tabeli HistoriaPortfela (po Data, Wartoœæ portfela, Wp³aty netto).
' Ustawiane wed³ug pozycji: nazwy z poprzednich wersji s¹ zmieniane na nowe,
' nadmiarowe kolumny odcinane - bez przesuwania s¹siednich komórek.
Public Function SetupHistoryColumns() As ListObject
    Dim lo As ListObject
    Dim i As Long
    Dim specs As Variant
    Dim firstRow As String
    Dim prevIx As String
    Dim units As String
    Dim want As Long
    Dim extra As Range

    Set lo = GetHistoryTable()
    For i = lo.ListRows.Count To 1 Step -1
        If Len(Trim$(CStr(lo.ListRows(i).Range.Cells(1, 2).Value))) = 0 Then lo.ListRows(i).Delete
    Next i

    firstRow = "ROW()=ROW(" & HISTORY_TABLE & "[#Headers])+1"
    ' Poprzedni wiersz przez INDEX (OFFSET jest funkcj¹ ulotn¹ - przelicza³by siê przy ka¿dej zmianie w pliku).
    prevIx = "ROW()-ROW(" & HISTORY_TABLE & "[#Headers])-1"
    ' Jednostki indeksu: (wartoœæ startowa + wszystkie póŸniejsze wp³aty) / cena w dniu wp³aty.
    units = "SUM(IFERROR((INDEX([Przep³yw],1):[@Przep³yw]+IF(ROW(INDEX([Przep³yw],1):[@Przep³yw])=ROW(" & HISTORY_TABLE & "[#Headers])+1," & _
            "INDEX([Wartoœæ portfela],1),0))/INDEX([#CENA#],1):[@[#CENA#]],0))"
    specs = Array( _
        Array("Przep³yw", "=IF(" & firstRow & ",0,[@[Wp³aty netto]]-INDEX([Wp³aty netto]," & prevIx & "))", "#,##0.00"), _
        Array("Zwrot okresu", "=IF(" & firstRow & ",0,IFERROR([@[Wartoœæ portfela]]/(INDEX([Wartoœæ portfela]," & prevIx & ")+[@Przep³yw])-1,0))", "0.00%"), _
        Array("Indeks portfela", "=PRODUCT(1+INDEX([Zwrot okresu],1):[@[Zwrot okresu]])", "0.0000"), _
        Array("Stopa portfela", "=[@[Indeks portfela]]-1", "0.00%"), _
        Array("Cena B1", BenchPriceFormula(2), "#,##0.00"), _
        Array("Cena B2", BenchPriceFormula(3), "#,##0.00"), _
        Array("Stopa B1", "=IFERROR([@[Cena B1]]/INDEX([Cena B1],1)-1,NA())", "0.00%"), _
        Array("Stopa B2", "=IFERROR([@[Cena B2]]/INDEX([Cena B2],1)-1,NA())", "0.00%"), _
        Array("Gdyby w B1", "=IF(ISNUMBER([@[Cena B1]]),IFERROR(" & Replace(units, "#CENA#", "Cena B1") & "*[@[Cena B1]],NA()),NA())", "#,##0.00"), _
        Array("Gdyby w B2", "=IF(ISNUMBER([@[Cena B2]]),IFERROR(" & Replace(units, "#CENA#", "Cena B2") & "*[@[Cena B2]],NA()),NA())", "#,##0.00"))

    want = 3 + UBound(specs) - LBound(specs) + 1
    ' Odetnij nadmiarowe kolumny (np. z poprzedniej wersji).
    If lo.ListColumns.Count > want Then
        Set extra = lo.Range.Offset(0, want).Resize(, lo.ListColumns.Count - want)
        lo.Resize lo.Range.Resize(, want)
        extra.Clear
    End If
    For i = LBound(specs) To UBound(specs)
        If lo.ListColumns.Count < 4 + i Then
            AddTableColumn lo, CStr(specs(i)(0))
        ElseIf lo.HeaderRowRange.Cells(1, 4 + i).Value <> CStr(specs(i)(0)) Then
            lo.HeaderRowRange.Cells(1, 4 + i).Value = CStr(specs(i)(0))
        End If
    Next i
    If lo.ListRows.Count > 0 Then
        For i = LBound(specs) To UBound(specs)
            With lo.ListColumns(CStr(specs(i)(0))).DataBodyRange
                .ClearContents
                SetF2 .Cells, CStr(specs(i)(1))
                .NumberFormat = CStr(specs(i)(2))
            End With
        Next i
    End If
    Set SetupHistoryColumns = lo
End Function

Private Function BenchPriceFormula(ByVal colIx As Long) As String
    BenchPriceFormula = "=LET(cena,IFERROR(XLOOKUP(INT([@Data])," & BENCH_TABLE & "[Data],INDEX(" & BENCH_TABLE & ",0," & colIx & "),0,-1),0)," & _
                        "IF(ISNUMBER(cena),IF(cena>0,cena,""""),""""))"
End Function

Public Sub BuildAnalysisCharts(ByVal ws As Worksheet, ByVal lo As ListObject)
    Dim co As ChartObject

    If lo.ListRows.Count = 0 Then Exit Sub
    Set co = ws.ChartObjects.Add(ws.Range("B" & CHART_ROW).Left, ws.Range("B" & CHART_ROW).Top, _
                                 ws.Range("B1:G1").Width, ws.Range("B" & CHART_ROW & ":B" & (CHART_ROW + 19)).Height)
    co.Name = "WykresPorownania"
    PrepareLineChart co.Chart, "Zwrot od pocz¹tku: Twój portfel na tle indeksów (w z³otych)"
    AddLineSeries co.Chart, "Twój portfel", lo, "Stopa portfela", C_ACCENT
    AddLineSeries co.Chart, "=" & ANALYSIS_SHEET & "!$I$" & SET_ROW, lo, "Stopa B1", C_WARN
    AddLineSeries co.Chart, "=" & ANALYSIS_SHEET & "!$I$" & (SET_ROW + 1), lo, "Stopa B2", C_ACCENT2
    FormatChartAxes co.Chart, "+0%;-0%;0%"
    On Error Resume Next
    co.Chart.SeriesCollection(1).Format.Line.Weight = 3
    co.Chart.Legend.Position = xlLegendPositionTop
    On Error GoTo 0
End Sub

' Oœ dat: przy krótkiej historii dni (dd.mm), przy d³u¿szej miesi¹ce z rokiem (mm.rrrr).
Public Sub SetDateAxis(ByVal ch As Chart)
    Dim xs As Variant
    Dim k As Long
    Dim mn As Double, mx As Double, v As Double
    Dim spanM As Double
    On Error Resume Next
    mn = 1E+99
    mx = -1E+99
    xs = ch.SeriesCollection(1).XValues
    If IsArray(xs) Then
        For k = LBound(xs) To UBound(xs)
            If IsNumeric(xs(k)) Or IsDate(xs(k)) Then
                v = CDbl(xs(k))
                If v > 0 And v < mn Then mn = v
                If v > mx Then mx = v
            End If
        Next k
    End If
    With ch.Axes(xlCategory)
        .CategoryType = xlTimeScale
        .BaseUnit = xlDays
        .TickLabelPosition = xlTickLabelPositionLow
        If mx - mn > 92 Then
            spanM = (mx - mn) / 30.4
            .MajorUnitScale = xlMonths
            If spanM > 24 Then
                .MajorUnit = 3
            ElseIf spanM > 9 Then
                .MajorUnit = 2
            Else
                .MajorUnit = 1
            End If
            .TickLabels.NumberFormat = "mm.yyyy"
        Else
            .TickLabels.NumberFormat = "dd.mm"
        End If
    End With
End Sub

Public Sub PrepareLineChart(ByVal ch As Chart, ByVal title As String)
    ch.ChartType = xlLine
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop
    ch.PlotVisibleOnly = False          ' dane historii s¹ w ukrytym arkuszu
    ch.DisplayBlanksAs = xlInterpolated
    ch.HasLegend = True
    ch.HasTitle = True
    ch.ChartTitle.Text = title
End Sub

Public Sub AddLineSeries(ByVal ch As Chart, ByVal seriesName As String, ByVal lo As ListObject, _
                          ByVal valueColumn As String, ByVal colorRGB As Long)
    Dim s As Series
    Set s = ch.SeriesCollection.NewSeries
    s.Name = seriesName
    s.XValues = lo.ListColumns("Data").DataBodyRange
    s.Values = lo.ListColumns(valueColumn).DataBodyRange
    s.Format.Line.ForeColor.RGB = colorRGB
    s.Format.Line.Weight = 2.25
    s.MarkerStyle = xlMarkerStyleCircle
    s.MarkerSize = 4
    s.MarkerBackgroundColor = colorRGB
    s.MarkerForegroundColor = colorRGB
End Sub

' Formaty osi bez kropek i przecinków: wykresy czytaj¹ je w jêzyku Excela (po polsku
' kropka nie jest separatorem dziesiêtnym), a spacja dzia³a jako separator tysiêcy.
Public Sub FormatChartAxes(ByVal ch As Chart, ByVal valueFormat As String)
    On Error Resume Next
    SetDateAxis ch
    ch.Axes(xlValue).TickLabels.NumberFormat = valueFormat
    StyleChartDark ch, ch.ChartTitle.Text
End Sub

' ---------------------------------------------------------------------------
' Notowania indeksów (Yahoo, dzienne zamkniêcia) przeliczone na z³ote.
' ---------------------------------------------------------------------------
Public Function EnsureBenchmarkTable() As ListObject
    Set EnsureBenchmarkTable = EnsureTable(ThisWorkbook.Worksheets(DATA_SHEET), BENCH_TABLE, BENCH_ANCHOR, _
                                           Array("Data", "Benchmark 1 (PLN)", "Benchmark 2 (PLN)"))
End Function

' Pobiera notowania obu indeksów od pierwszego wpisu historii. Zwraca True, gdy siê uda³o.
Public Function SyncBenchmarks(Optional ByVal showMessage As Boolean = False) As Boolean
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim loH As ListObject
    Dim startDate As Date
    Dim syms(1 To 2) As String
    Dim dts() As Date, pxs() As Double
    Dim cnt(1 To 2) As Long
    Dim allDates As Object
    Dim keys As Variant
    Dim out() As Variant
    Dim k As Long, j As Long, n As Long
    Dim d As Date
    Dim okAny As Boolean
    Dim errText As String
    Dim ser(1 To 2) As Variant
    Dim srcName As String

    On Error GoTo Failed
    Set lo = EnsureBenchmarkTable()
    syms(1) = "^GSPC"
    syms(2) = "MWIG40.WA"
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ANALYSIS_SHEET)
    On Error GoTo Failed
    If Not ws Is Nothing Then
        If Len(Trim$(CStr(ws.Cells(SET_ROW, "J").Value))) > 0 Then syms(1) = Trim$(CStr(ws.Cells(SET_ROW, "J").Value))
        If Len(Trim$(CStr(ws.Cells(SET_ROW + 1, "J").Value))) > 0 Then syms(2) = Trim$(CStr(ws.Cells(SET_ROW + 1, "J").Value))
    End If

    startDate = Date - 30
    Set loH = GetHistoryTable()
    If Not loH Is Nothing Then
        If loH.ListRows.Count > 0 Then
            If IsDate(loH.ListRows(1).Range.Cells(1, 1).Value) Then startDate = Int(CDbl(CDate(loH.ListRows(1).Range.Cells(1, 1).Value)))
        End If
    End If
    startDate = startDate - 14

    Set allDates = CreateObject("Scripting.Dictionary")
    For j = 1 To 2
        Application.StatusBar = "Pobieranie notowañ indeksu " & syms(j) & "..."
        srcName = GetBenchSeries(syms(j), startDate, dts, pxs, cnt(j))
        If Not ws Is Nothing Then
            If Len(srcName) > 0 Then
                ws.Cells(SET_ROW + j - 1, "K").Value = srcName & ", od " & Format$(dts(1), "mm.yyyy")
            Else
                ws.Cells(SET_ROW + j - 1, "K").Value = "brak danych"
            End If
        End If
        If Len(srcName) > 0 Then
            ser(j) = Array(dts, pxs)
            For k = 1 To cnt(j)
                allDates(CLng(dts(k))) = True
            Next k
            okAny = True
        Else
            errText = errText & " " & syms(j)
        End If
    Next j
    Application.StatusBar = False
    If Not okAny Then GoTo Report

    ' Wspólna oœ dat; brak notowania danego dnia = ostatnie wczeœniejsze.
    keys = SortedKeys(allDates)
    n = UBound(keys) - LBound(keys) + 1
    ReDim out(1 To n, 1 To 3)
    For k = 1 To n
        d = CDate(keys(LBound(keys) + k - 1))
        out(k, 1) = d
        For j = 1 To 2
            If cnt(j) > 0 Then
                out(k, 1 + j) = PriceAt(ser(j)(0), ser(j)(1), cnt(j), d)
                ' Przed pierwszym notowaniem: pierwsza znana cena, ale tylko przy krótkiej luce
                ' na pocz¹tku (np. weekend). Przy d³ugiej luce zostaje pusto = "brak danych".
                If out(k, 1 + j) = 0 And ser(j)(0)(1) <= startDate + 45 Then out(k, 1 + j) = ser(j)(1)(1)
            Else
                out(k, 1 + j) = Empty
            End If
            If out(k, 1 + j) = 0 Then out(k, 1 + j) = Empty
        Next j
    Next k

    ' Zapis do tabeli bez przesuwania komórek (zmiana rozmiaru + nadpisanie).
    lo.Resize lo.HeaderRowRange.Resize(n + 1)
    lo.Parent.Range(lo.HeaderRowRange.Cells(1, 1).Offset(n + 1, 0), lo.HeaderRowRange.Cells(1, 3).Offset(4000, 0)).ClearContents
    lo.DataBodyRange.Value = out
    lo.ListColumns(1).DataBodyRange.NumberFormat = "dd.mm.yyyy"
    lo.ListColumns(2).DataBodyRange.NumberFormat = "#,##0.00"
    lo.ListColumns(3).DataBodyRange.NumberFormat = "#,##0.00"
    SyncBenchmarks = (Len(errText) = 0)

Report:
    If showMessage And Len(errText) > 0 Then
        MsgBox "Nie uda³o siê pobraæ notowañ:" & errText & vbCrLf & _
               "SprawdŸ symbol Yahoo w arkuszu Analiza (komórki J7:J8).", vbExclamation, "Portfel inwestycyjny"
    End If
    Exit Function

Failed:
    Application.StatusBar = False
    ' B³¹d widoczny w arkuszu Analiza (K7), nawet gdy pobieranie sz³o bez okienek.
    If Not ws Is Nothing Then ws.Cells(SET_ROW, "K").Value = "b³¹d: " & Err.Description
    If showMessage Then MsgBox "Pobieranie notowañ indeksów nie powiod³o siê: " & Err.Description, vbExclamation, "Portfel inwestycyjny"
End Function

' Dzienne zamkniêcia w PLN (dla walut obcych mno¿one przez kurs z tego samego lub wczeœniejszego dnia).
Public Function GetSeriesInPLN(ByVal symbol As String, ByVal fromDate As Date, ByRef dts() As Date, _
                                ByRef pxs() As Double, ByRef cnt As Long) As Boolean
    Dim cur As String
    Dim fxD() As Date, fxP() As Double, fxCnt As Long
    Dim fxCur As String
    Dim k As Long
    Dim rate As Double

    If Not GetYahooSeries(symbol, fromDate, dts, pxs, cnt, cur) Then Exit Function
    If cnt = 0 Then Exit Function
    If UCase$(cur) <> "PLN" Then
        If Not GetYahooSeries(UCase$(cur) & "PLN=X", fromDate - 10, fxD, fxP, fxCnt, fxCur) Then Exit Function
        For k = 1 To cnt
            rate = PriceAt(fxD, fxP, fxCnt, dts(k))
            If rate <= 0 Then rate = fxP(1)
            pxs(k) = pxs(k) * rate
        Next k
    End If
    GetSeriesInPLN = True
End Function

' Ostatnia znana wartoœæ z dnia d lub wczeœniej (daty rosn¹co); 0 gdy brak.
Public Function PriceAt(ByVal dts As Variant, ByVal pxs As Variant, ByVal cnt As Long, ByVal d As Date) As Double
    Dim k As Long
    For k = 1 To cnt
        If Int(CDbl(dts(k))) > Int(CDbl(d)) Then Exit For
        If pxs(k) > 0 Then PriceAt = pxs(k)
    Next k
End Function

Private Function SortedKeys(ByVal dict As Object) As Variant
    Dim arr As Variant
    Dim i As Long, j As Long
    Dim tmp As Variant
    arr = dict.keys
    For i = LBound(arr) + 1 To UBound(arr)
        tmp = arr(i)
        j = i - 1
        Do While j >= LBound(arr)
            If arr(j) <= tmp Then Exit Do
            arr(j + 1) = arr(j)
            j = j - 1
        Loop
        arr(j + 1) = tmp
    Next i
    SortedKeys = arr
End Function

' Dzienne kursy zamkniêcia z Yahoo od fromDate do dziœ (puste dni pomijane).
Public Function GetYahooSeries(ByVal symbol As String, ByVal fromDate As Date, ByRef dts() As Date, _
                               ByRef pxs() As Double, ByRef cnt As Long, ByRef quoteCurrency As String) As Boolean
    Dim http As Object
    Dim re As Object
    Dim body As String
    Dim tsList As Variant, pxList As Variant
    Dim p1 As Double, p2 As Double
    Dim gmtOff As Double
    Dim divisor As Double
    Dim k As Long
    Dim v As String

    cnt = 0
    ReDim dts(1 To 1)
    ReDim pxs(1 To 1)
    On Error GoTo Fail
    p1 = (CDbl(fromDate) - CDbl(DateSerial(1970, 1, 1))) * 86400#
    p2 = (CDbl(Date + 2) - CDbl(DateSerial(1970, 1, 1))) * 86400#
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "GET", YAHOO_QUOTE_ROOT & Replace(Replace(symbol, "^", "%5E"), "=", "%3D") & _
              "?period1=" & Format$(p1, "0") & "&period2=" & Format$(p2, "0") & "&interval=1d", False
    http.SetRequestHeader "User-Agent", "Mozilla/5.0"
    http.SetRequestHeader "Accept", "application/json"
    http.SetTimeouts 5000, 5000, 10000, 10000
    http.Send
    If http.Status <> 200 Then
        YahooQuoteLastError = "HTTP " & CStr(http.Status) & " dla " & symbol
        Exit Function
    End If
    body = CStr(http.ResponseText)
    quoteCurrency = YahooQuoteJsonString(body, "currency")
    If Len(quoteCurrency) = 0 And UCase$(Right$(symbol, 3)) = ".WA" Then quoteCurrency = "PLN"
    divisor = 1
    If quoteCurrency = "GBp" Or quoteCurrency = "GBX" Or quoteCurrency = "GBPX" Then
        divisor = 100
        quoteCurrency = "GBP"
    End If
    gmtOff = 0
    If Not IsEmpty(YahooQuoteJsonNumber(body, "gmtoffset")) Then gmtOff = YahooQuoteJsonNumber(body, "gmtoffset")

    Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.Pattern = """timestamp""\s*:\s*\[([^\]]*)\]"
    If Not re.Test(body) Then Exit Function
    tsList = Split(re.Execute(body)(0).SubMatches(0), ",")
    re.Pattern = """close""\s*:\s*\[([^\]]*)\]"
    If Not re.Test(body) Then Exit Function
    pxList = Split(re.Execute(body)(0).SubMatches(0), ",")
    If UBound(pxList) <> UBound(tsList) Then Exit Function

    ReDim dts(1 To UBound(tsList) + 1)
    ReDim pxs(1 To UBound(tsList) + 1)
    For k = 0 To UBound(tsList)
        v = Trim$(CStr(pxList(k)))
        If Len(v) > 0 And v <> "null" Then
            cnt = cnt + 1
            dts(cnt) = DateSerial(1970, 1, 1) + Int((Val(Trim$(CStr(tsList(k)))) + gmtOff) / 86400#)
            pxs(cnt) = Val(v) / divisor
        End If
    Next k
    GetYahooSeries = (cnt > 0 And Len(quoteCurrency) > 0)
    Exit Function
Fail:
    YahooQuoteLastError = "B³¹d pobierania " & symbol & ": " & Err.Description
    GetYahooSeries = False
End Function

' Notowania indeksu w PLN: najpierw Yahoo, potem Stooq (indeksy GPW, np. WIG).
' Symbol "stooq:xxx" = od razu Stooq. Zwraca nazwê Ÿród³a albo "" gdy brak danych.
Private Function GetBenchSeries(ByVal symbol As String, ByVal fromDate As Date, ByRef dts() As Date, _
                                ByRef pxs() As Double, ByRef cnt As Long) As String
    ' Kandydaci: symbol z Yahoo, ten sam indeks ze Stooq, ETF œledz¹cy indeks (Yahoo).
    ' Wygrywa ten z najd³u¿sz¹ histori¹ (najwczeœniejsz¹ pierwsz¹ dat¹).
    Dim cands As Collection
    Dim c As Variant
    Dim cD() As Date, cP() As Double, cCnt As Long
    Dim ok As Boolean
    Dim better As Boolean
    Dim baseSym As String

    Set cands = New Collection
    cnt = 0
    If LCase$(Left$(symbol, 6)) = "stooq:" Then
        cands.Add Array("stooq", LCase$(Mid$(symbol, 7)))
    Else
        cands.Add Array("yahoo", symbol)
        baseSym = UCase$(symbol)
        If Right$(baseSym, 3) = ".WA" Then baseSym = Left$(baseSym, Len(baseSym) - 3)
        If Left$(baseSym, 1) = "^" Then baseSym = Mid$(baseSym, 2)
        If baseSym = "WIG" Or baseSym = "WIG20" Or baseSym = "MWIG40" Or baseSym = "SWIG80" Or UCase$(Right$(symbol, 3)) = ".WA" Then
            cands.Add Array("stooq", LCase$(baseSym))
        End If
        If baseSym = "WIG20" Then cands.Add Array("yahoo", "ETFBW20TR.WA")
        If baseSym = "MWIG40" Then cands.Add Array("yahoo", "ETFBM40TR.WA")
        If baseSym = "SWIG80" Then cands.Add Array("yahoo", "ETFBS80TR.WA")
    End If

    For Each c In cands
        If c(0) = "stooq" Then
            ok = GetStooqSeries(CStr(c(1)), fromDate, cD, cP, cCnt)
        Else
            ok = GetSeriesInPLN(CStr(c(1)), fromDate, cD, cP, cCnt)
        End If
        If ok And cCnt > 0 Then
            ' (VBA nie skraca Or - przy cnt = 0 nie wolno siêgaæ do dts(1)).
            better = (cnt = 0)
            If Not better Then better = (cD(1) < dts(1))
            If better Then
                dts = cD
                pxs = cP
                cnt = cCnt
                GetBenchSeries = IIf(c(0) = "stooq", "Stooq ", "Yahoo ") & c(1)
            End If
            If dts(1) <= fromDate + 31 Then Exit Function
        End If
    Next c
End Function

' Dzienne zamkniêcia ze stooq.pl (CSV: Data,Otwarcie,Najwyzszy,Najnizszy,Zamkniecie,...), w PLN.
Public Function GetStooqSeries(ByVal stooqSym As String, ByVal fromDate As Date, ByRef dts() As Date, _
                               ByRef pxs() As Double, ByRef cnt As Long) As Boolean
    Dim http As Object
    Dim body As String
    Dim lines As Variant, parts As Variant
    Dim k As Long
    Dim d As Date

    cnt = 0
    ReDim dts(1 To 1)
    ReDim pxs(1 To 1)
    On Error GoTo Fail
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "GET", "https://stooq.pl/q/d/l/?s=" & stooqSym & "&d1=" & Format$(fromDate, "yyyymmdd") & _
              "&d2=" & Format$(Date, "yyyymmdd") & "&i=d", False
    http.SetRequestHeader "User-Agent", "Mozilla/5.0"
    http.SetTimeouts 5000, 5000, 15000, 15000
    http.Send
    If http.Status <> 200 Then Exit Function
    body = CStr(http.ResponseText)
    lines = Split(Replace(body, vbCr, ""), vbLf)
    If UBound(lines) < 1 Then Exit Function
    ReDim dts(1 To UBound(lines) + 1)
    ReDim pxs(1 To UBound(lines) + 1)
    For k = 1 To UBound(lines)
        parts = Split(CStr(lines(k)), ",")
        If UBound(parts) >= 4 Then
            If Len(parts(0)) = 10 Then
                d = DateSerial(Val(Left$(parts(0), 4)), Val(Mid$(parts(0), 6, 2)), Val(Mid$(parts(0), 9, 2)))
                If Val(parts(4)) > 0 Then
                    cnt = cnt + 1
                    dts(cnt) = d
                    pxs(cnt) = Val(parts(4))
                End If
            End If
        End If
    Next k
    GetStooqSeries = (cnt > 0)
    Exit Function
Fail:
    GetStooqSeries = False
End Function
