Attribute VB_Name = "PortfelSzczegoly"
Option Explicit

' ---------------------------------------------------------------------------
' ARKUSZ "SZCZEGÓ£Y" (przycisk SZCZEGÓ£Y na Dashboardzie) - wzorowane na
' Snowball / getquin / Parqet / Sharesight:
'   - ostatnia sesja: zmiana portfela i pozycje, które najbardziej zyska³y/straci³y
'     (poprzednie zamkniêcie z Yahoo zapisywane w Notowania!Y przy aktualizacji),
'   - mapa portfela: kafelki od najwiêkszej pozycji, kolor wg zwrotu,
'   - sk¹d zysk: zysk z kursu + otrzymane dywidendy dla ka¿dej pozycji,
'   - sektory i kraje: przypisanie (wstêpnie wype³nione, do poprawienia)
'     i podzia³ wartoœci portfela.
' Wszystko formu³ami - odœwie¿a siê samo przy ka¿dej aktualizacji kursów.
' Dane wspólne: tabela w arkuszu Dane (CO2#), jedna pozycja w wierszu:
'   1 nazwa, 2 grupa, 3 wartoœæ, 4 koszt, 5 zysk z kursu, 6 dywidendy, 7 razem,
'   8 zwrot, 9 zmiana sesji %, 10 zmiana sesji PLN, 11 sektor, 12 kraj, 13 ticker.
' ---------------------------------------------------------------------------
Public Const DETAILS_SHEET As String = "Szczegó³y"
Private Const MAP_TABLE As String = "SektoryKraje"
Private Const BASE_CELL As String = "CO2"
Private Const R_DAY As Long = 4
Private Const R_MAP As Long = 14
Private Const MAP_COLS As Long = 6
Private Const MAP_ROWS As Long = 6
Private Const R_GAIN As Long = 29

Public Sub GoToDetails(Optional ByVal fromButton As Boolean = False)
    ThisWorkbook.Worksheets(DETAILS_SHEET).Activate
    ThisWorkbook.Worksheets(DETAILS_SHEET).Range("A1").Select
End Sub

Public Sub SetupDetailsSheet(Optional ByVal fromCode As Boolean = False)
    Dim ws As Worksheet, wsD As Worksheet
    Dim lo As ListObject
    Dim keepMap As Variant
    Dim r As Long, c As Long, k As Long
    Dim baseRef As String
    Dim sep As String

    Set wsD = ThisWorkbook.Worksheets(DATA_SHEET)
    baseRef = DATA_SHEET & "!$" & Left$(BASE_CELL, 2) & "$" & Mid$(BASE_CELL, 3) & "#"
    sep = Application.International(xlListSeparator)

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(DETAILS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(DASH_SHEET))
        ws.Name = DETAILS_SHEET
    Else
        Set lo = FindTable(MAP_TABLE)
        If Not lo Is Nothing Then
            If Not lo.DataBodyRange Is Nothing Then keepMap = lo.DataBodyRange.Value
            lo.Delete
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
    End If
    ThemeSheet ws
    ShowSheetLikeApp ws, True

    With ws
        .Columns("A").ColumnWidth = 2
        .Columns("B:G").ColumnWidth = 17
        .Columns("H").ColumnWidth = 15
        .Columns("I").ColumnWidth = 3
        .Columns("J").ColumnWidth = 30
        .Columns("K").ColumnWidth = 24
        .Columns("L").ColumnWidth = 18
        .Columns("M").ColumnWidth = 3
        .Columns("N").ColumnWidth = 26
        .Columns("O").ColumnWidth = 14
        .Columns("P").ColumnWidth = 10
        .Range("B1").Value = "Szczegó³y portfela"
        .Range("B1").Font.Size = 20
        .Range("B1").Font.Bold = True
        .Rows(1).RowHeight = 36
        .Range("B1").VerticalAlignment = xlCenter
        SetF2 .Range("B2"), "=""Wartoœci w z³otych. ""&" & DATA_SHEET & "!$AB$18"
        .Range("B2").Font.Color = C_MUTED
    End With

    ' --- Tabela sektorów i krajów (do wpisania / poprawienia) ---
    ws.Range("J4").Value = "Sektory i kraje - przypisanie"
    ws.Range("J4").Font.Size = 12
    ws.Range("J4").Font.Bold = True
    ws.Range("J5:L5").Value = Array("Spó³ka", "Sektor", "Kraj")
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("J5:L6"), , xlYes)
    lo.Name = MAP_TABLE
    lo.TableStyle = ""
    If IsArray(keepMap) Then
        lo.Resize ws.Range("J5").Resize(UBound(keepMap, 1) + 1, 3)
        lo.DataBodyRange.Value = keepMap
    Else
        lo.ListRows(1).Delete
    End If
    PrefillSectors ws
    StyleMapTable ws

    ' --- Wspólna tabela pozycji (Dane) ---
    wsD.Range("CO1:DA1").Value = Array("Nazwa", "Grupa", "Wartoœæ", "Koszt", "Zysk z kursu", "Dywidendy", "Razem", "Zwrot", _
                                       "Sesja %", "Sesja PLN", "Sektor", "Kraj", "Ticker")
    SetF2 wsD.Range(BASE_CELL), "=LET(nazwy,Pozycje!$B$5:$B$500,grupy,Pozycje!$A$5:$A$500,wart,Pozycje!$G$5:$G$500," & _
        "koszt,Pozycje!$F$5:$F$500,zysk,Pozycje!$H$5:$H$500,zwrot,Pozycje!$I$5:$I$500," & _
        "cena,Notowania!$T$7:$T$502,pop,Notowania!$Y$7:$Y$502,tick,Notowania!$B$7:$B$502," & _
        "tKrotki,IFERROR(MID(tick,FIND("":"",tick)+1,20),tick)," & _
        "maska,(nazwy<>"""")*ISNUMBER(wart)," & _
        "dyw,IFERROR(SUMIFS(INDEX(" & DATA_SHEET & "!$AP$2#,0,5),INDEX(" & DATA_SHEET & "!$AP$2#,0,2),nazwy),IF(nazwy="""",0,0))," & _
        "sesja,IF(ISNUMBER(cena)*ISNUMBER(pop),IF(pop>0,cena/pop-1,""""),"""")," & _
        "sesjaPln,IF(ISNUMBER(sesja),wart*(1-pop/cena),0)," & _
        "sekt,IFERROR(XLOOKUP(nazwy," & MAP_TABLE & "[Spó³ka]," & MAP_TABLE & "[Sektor],""""),IF(nazwy="""","""",""""))," & _
        "kraj,IFERROR(XLOOKUP(nazwy," & MAP_TABLE & "[Spó³ka]," & MAP_TABLE & "[Kraj],""""),IF(nazwy="""","""",""""))," & _
        "IF(SUM(maska)=0,"""",SORTBY(FILTER(HSTACK(nazwy,grupy,wart,koszt,zysk,dyw,zysk+dyw,zwrot,sesja,sesjaPln," & _
        "IF(sekt="""",""nieprzypisane"",sekt),IF(kraj="""",""nieprzypisane"",kraj),tKrotki),maska),FILTER(wart,maska),-1)))"

    With ws
        ' --- Ostatnia sesja ---
        SectionHead ws, R_DAY, "Ostatnia sesja (zmiana od poprzedniego zamkniêcia)"
        SmallLabel ws.Range("B" & (R_DAY + 1)), "Zmiana portfela"
        SetF2 .Range("B" & (R_DAY + 2)), "=IFERROR(SUM(INDEX(" & baseRef & ",0,10)),0)"
        .Range("B" & (R_DAY + 2)).NumberFormat = "+#,##0.00 ""z³"";-#,##0.00 ""z³"";0.00 ""z³"""
        SmallLabel ws.Range("C" & (R_DAY + 1)), "w procentach"
        SetF2 .Range("C" & (R_DAY + 2)), "=IFERROR(B" & (R_DAY + 2) & "/(SUM(INDEX(" & baseRef & ",0,3))-B" & (R_DAY + 2) & "),0)"
        .Range("C" & (R_DAY + 2)).NumberFormat = "+0.00%;-0.00%;0.00%"
        SmallLabel ws.Range("D" & (R_DAY + 1)), "pozycje z notowaniem"
        SetF2 .Range("D" & (R_DAY + 2)), "=IFERROR(COUNT(INDEX(" & baseRef & ",0,9))&"" z ""&ROWS(" & baseRef & "),""-"")"
        With .Range("B" & (R_DAY + 1) & ":D" & (R_DAY + 2))
            .Interior.Color = C_PANEL
        End With
        .Range("B" & (R_DAY + 2) & ":D" & (R_DAY + 2)).Font.Size = 15
        .Range("B" & (R_DAY + 2) & ":D" & (R_DAY + 2)).Font.Bold = True
        .Range("B" & (R_DAY + 2) & ":D" & (R_DAY + 2)).HorizontalAlignment = xlLeft
        .Rows(R_DAY + 2).RowHeight = 28
        SignColors ws.Range("B" & (R_DAY + 2) & ":C" & (R_DAY + 2)), "B" & (R_DAY + 2)

        .Range("B" & (R_DAY + 4)).Value = "Najmocniej w górê"
        .Range("F" & (R_DAY + 4)).Value = "Najs³abiej"
        .Range("B" & (R_DAY + 4) & ",F" & (R_DAY + 4)).Font.Bold = True
        SetF2 .Range("B" & (R_DAY + 5)), "=IFERROR(LET(t," & baseRef & ",s,INDEX(t,0,9),m,ISNUMBER(s)," & _
              "TAKE(SORTBY(FILTER(HSTACK(INDEX(t,0,1),s,INDEX(t,0,10)),m),FILTER(s,m),-1),3)),""brak notowañ z ostatniej sesji"")"
        SetF2 .Range("F" & (R_DAY + 5)), "=IFERROR(LET(t," & baseRef & ",s,INDEX(t,0,9),m,ISNUMBER(s)," & _
              "TAKE(SORTBY(FILTER(HSTACK(INDEX(t,0,1),s,INDEX(t,0,10)),m),FILTER(s,m),1),3)),""-"")"
        StyleTableBody .Range("B" & (R_DAY + 5) & ":D" & (R_DAY + 7))
        StyleTableBody .Range("F" & (R_DAY + 5) & ":H" & (R_DAY + 7))
        .Range("C" & (R_DAY + 5) & ":C" & (R_DAY + 7) & ",G" & (R_DAY + 5) & ":G" & (R_DAY + 7)).NumberFormat = "+0.0%;-0.0%;0.0%"
        .Range("D" & (R_DAY + 5) & ":D" & (R_DAY + 7) & ",H" & (R_DAY + 5) & ":H" & (R_DAY + 7)).NumberFormat = "+#,##0.00 ""z³"";-#,##0.00 ""z³"";0.00 ""z³"""
        .Range("C" & (R_DAY + 5) & ":D" & (R_DAY + 7) & ",G" & (R_DAY + 5) & ":H" & (R_DAY + 7)).HorizontalAlignment = xlRight
        SignColors .Range("C" & (R_DAY + 5) & ":D" & (R_DAY + 7)), "C" & (R_DAY + 5)
        SignColors .Range("G" & (R_DAY + 5) & ":H" & (R_DAY + 7)), "G" & (R_DAY + 5)

        ' --- Mapa portfela ---
        SectionHead ws, R_MAP, "Mapa portfela (od najwiêkszej pozycji; kolor = zwrot od zakupu, w nawiasie udzia³)"
        k = 0
        For r = 0 To MAP_ROWS - 1
            For c = 0 To MAP_COLS - 1
                k = k + 1
                ' D³uga nazwa (np. ETF) -> krótki ticker.
                SetF2 .Cells(R_MAP + 1 + r * 2, 2 + c), "=IFERROR(LET(nz,INDEX(" & baseRef & "," & k & ",1),tk,INDEX(" & baseRef & "," & k & ",13)," & _
                      "IF(LEN(nz)>16,tk,nz)&""  (""&FIXED(INDEX(" & baseRef & "," & k & ",3)/SUM(INDEX(" & baseRef & ",0,3))*100,1)&""%)""),"""")"
                SetF2 .Cells(R_MAP + 2 + r * 2, 2 + c), "=IFERROR(INDEX(" & baseRef & "," & k & ",8),"""")"
            Next c
            With .Range(.Cells(R_MAP + 1 + r * 2, 2), .Cells(R_MAP + 1 + r * 2, 1 + MAP_COLS))
                .WrapText = False
                .ShrinkToFit = True
                .Font.Size = 9
                .VerticalAlignment = xlBottom
                .HorizontalAlignment = xlCenter
            End With
            With .Range(.Cells(R_MAP + 2 + r * 2, 2), .Cells(R_MAP + 2 + r * 2, 1 + MAP_COLS))
                .NumberFormat = "+0.0%;-0.0%;0.0%"
                .Font.Size = 12
                .Font.Bold = True
                .VerticalAlignment = xlTop
                .HorizontalAlignment = xlCenter
            End With
            .Rows(R_MAP + 1 + r * 2).RowHeight = 26
            .Rows(R_MAP + 2 + r * 2).RowHeight = 20
            MapColors ws, R_MAP + 1 + r * 2
        Next r
        With .Range(.Cells(R_MAP + 1, 2), .Cells(R_MAP + MAP_ROWS * 2, 1 + MAP_COLS)).Borders
            .Color = C_BG
            .Weight = xlThick
        End With

        ' --- Sk¹d zysk ---
        SectionHead ws, R_GAIN, "Sk¹d zysk (od zakupu)"
        .Range("B" & (R_GAIN + 1) & ":H" & (R_GAIN + 1)).Value = Array("Spó³ka / ETF", "Koszt", "Wartoœæ", "Zysk z kursu*", "Dywidendy otrzymane", "Razem", "Razem (% kosztu)")
        StyleTableHeader .Range("B" & (R_GAIN + 1) & ":H" & (R_GAIN + 1))
        .Range("B" & (R_GAIN + 1) & ":H" & (R_GAIN + 1)).WrapText = True
        .Rows(R_GAIN + 1).RowHeight = 30
        .Range("B" & (R_GAIN + 2)).Value = "Ca³y portfel"
        For c = 0 To 4
            SetF2 .Cells(R_GAIN + 2, 3 + c), "=IFERROR(SUM(INDEX(" & baseRef & ",0," & Choose(c + 1, 4, 3, 5, 6, 7) & ")),0)"
        Next c
        SetF2 .Range("H" & (R_GAIN + 2)), "=IFERROR(G" & (R_GAIN + 2) & "/C" & (R_GAIN + 2) & ",0)"
        .Range("B" & (R_GAIN + 2) & ":H" & (R_GAIN + 2)).Font.Bold = True
        .Range("B" & (R_GAIN + 2) & ":H" & (R_GAIN + 2)).Interior.Color = C_HERO
        SetF2 .Range("B" & (R_GAIN + 3)), "=IFERROR(LET(t," & baseRef & ",k,INDEX(t,0,4),raz,INDEX(t,0,7)," & _
              "HSTACK(INDEX(t,0,1),k,INDEX(t,0,3),INDEX(t,0,5),INDEX(t,0,6),raz,IF(k>0,raz/k,""""))),"""")"
        StyleTableBody .Range("B" & (R_GAIN + 3) & ":H" & (R_GAIN + 52))
        .Range("C" & (R_GAIN + 2) & ":G" & (R_GAIN + 52)).NumberFormat = "#,##0.00;-#,##0.00;0.00"
        .Range("H" & (R_GAIN + 2) & ":H" & (R_GAIN + 52)).NumberFormat = "+0.0%;-0.0%;0.0%"
        .Range("C" & (R_GAIN + 2) & ":H" & (R_GAIN + 52)).HorizontalAlignment = xlRight
        SignColors .Range("E" & (R_GAIN + 2) & ":H" & (R_GAIN + 52)), "E" & (R_GAIN + 2)
        .Range("B" & (R_GAIN + 53)).Value = "* zysk z kursu zawiera te¿ zmianê kursów walut. Dywidendy: netto, otrzymane od pocz¹tku historii (import + szacunek automatyczny)."
        .Range("B" & (R_GAIN + 53)).Font.Size = 8.5
        .Range("B" & (R_GAIN + 53)).Font.Color = C_MUTED

        ' --- Podzia³ wg sektora i kraju ---
        BreakdownTable ws, "N", 4, "Wg sektora", 11, baseRef
        BreakdownTable ws, "N", 22, "Wg kraju", 12, baseRef
    End With

    AddButton ws, "btnDetailsRefresh", "AKTUALIZUJ KURSY", ws.Range("E1").Left, ws.Range("B1").Top + 6, 150, "RefreshPortfolio", True
    AddButton ws, "btnDetailsToDashboard", "DASHBOARD", ws.Range("E1").Left + 160, ws.Range("B1").Top + 6, 110, "GoToDashboard", False
    AddButton ws, "btnDetailsPrefill", "DOPISZ NOWE SPÓ£KI", ws.Range("J1").Left, ws.Range("B1").Top + 6, 160, "PrefillSectorsNow", False
End Sub

Public Sub PrefillSectorsNow(Optional ByVal fromButton As Boolean = False)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(DETAILS_SHEET)
    PrefillSectors ws
    StyleMapTable ws
End Sub

' Dopisuje do tabeli SektoryKraje pozycje z portfela, których tam jeszcze nie ma
' (sektor i kraj zgadywane po symbolu; wpisane rêcznie zostaj¹).
Private Sub PrefillSectors(ByVal ws As Worksheet)
    Dim lo As ListObject
    Dim wsP As Worksheet, wsQ As Worksheet
    Dim have As Object
    Dim r As Long, lastP As Long, i As Long
    Dim nm As String, sym As String, grp As String
    Dim guess As Variant
    Dim lr As ListRow

    Set lo = FindTable(MAP_TABLE)
    If lo Is Nothing Then Exit Sub
    Set wsP = ThisWorkbook.Worksheets("Pozycje")
    Set wsQ = ThisWorkbook.Worksheets("Notowania")
    Set have = CreateObject("Scripting.Dictionary")
    For i = 1 To lo.ListRows.Count
        have(UCase$(Trim$(CStr(lo.ListRows(i).Range.Cells(1, 1).Value)))) = True
    Next i
    lastP = wsP.Cells(wsP.Rows.Count, "B").End(xlUp).Row
    For r = FIRST_POSITION_ROW To lastP
        nm = Trim$(CStr(wsP.Cells(r, "B").Value))
        If Len(nm) > 0 And Not have.Exists(UCase$(nm)) Then
            sym = UCase$(Trim$(CStr(wsQ.Cells(r + QUOTE_ROW_OFFSET, "S").Value)))
            grp = CStr(wsP.Cells(r, "A").Value)
            guess = GuessSectorCountry(sym, grp)
            Set lr = lo.ListRows.Add
            lr.Range.Value = Array(nm, guess(0), guess(1))
            have(UCase$(nm)) = True
        End If
    Next r
End Sub

Private Sub StyleMapTable(ByVal ws As Worksheet)
    Dim lo As ListObject
    Dim sectors As String
    Dim sep As String
    Set lo = FindTable(MAP_TABLE)
    If lo Is Nothing Then Exit Sub
    sep = Application.International(xlListSeparator)
    StyleTableHeader lo.HeaderRowRange
    If lo.DataBodyRange Is Nothing Then Exit Sub
    With lo.DataBodyRange
        .Interior.Color = C_PANEL
        .Font.Color = C_FG
        .Borders(xlInsideHorizontal).Color = C_ROWLINE
    End With
    With lo.ListColumns(2).DataBodyRange
        .Interior.Color = C_INPUT
        .Borders.Color = C_BORDER
    End With
    With lo.ListColumns(3).DataBodyRange
        .Interior.Color = C_INPUT
        .Borders.Color = C_BORDER
    End With
    sectors = Join(Array("Technologia", "Finanse", "Zdrowie", "Dobra podstawowe", "Dobra cykliczne", "Przemys³", "Energia", _
                         "Surowce", "Nieruchomoœci", "Us³ugi komunikacyjne", "U¿ytecznoœæ publiczna", "ETF szeroki rynek", "ETF sektorowy"), sep)
    AddListValidation lo.ListColumns(2).DataBodyRange, sectors, False
    ws.Range("J" & (lo.Range.Row + lo.Range.Rows.Count + 1)).Value = _
        "Sektor i kraj wpisane wstêpnie - popraw, jeœli trzeba (lista z sektorami pod strza³k¹, kraj wpisz dowolnie). Nowe spó³ki: DOPISZ NOWE SPÓ£KI."
    ws.Range("J" & (lo.Range.Row + lo.Range.Rows.Count + 1)).Font.Size = 8.5
    ws.Range("J" & (lo.Range.Row + lo.Range.Rows.Count + 1)).Font.Color = C_MUTED
End Sub

' Wstêpne przypisanie po symbolu Yahoo (popularne spó³ki) albo po gie³dzie.
Private Function GuessSectorCountry(ByVal sym As String, ByVal grp As String) As Variant
    Dim known As Object
    Dim baseRef As String
    Set known = CreateObject("Scripting.Dictionary")
    known("AAPL") = Array("Technologia", "USA"): known("MSFT") = Array("Technologia", "USA")
    known("NVDA") = Array("Technologia", "USA"): known("CSCO") = Array("Technologia", "USA")
    known("MU") = Array("Technologia", "USA"): known("AVGO") = Array("Technologia", "USA")
    known("GOOGL") = Array("Us³ugi komunikacyjne", "USA"): known("GOOG") = Array("Us³ugi komunikacyjne", "USA")
    known("META") = Array("Us³ugi komunikacyjne", "USA"): known("AMZN") = Array("Dobra cykliczne", "USA")
    known("TSLA") = Array("Dobra cykliczne", "USA"): known("MCD") = Array("Dobra cykliczne", "USA")
    known("SBUX") = Array("Dobra cykliczne", "USA"): known("HD") = Array("Dobra cykliczne", "USA")
    known("V") = Array("Finanse", "USA"): known("MA") = Array("Finanse", "USA")
    known("BAC") = Array("Finanse", "USA"): known("JPM") = Array("Finanse", "USA")
    known("KO") = Array("Dobra podstawowe", "USA"): known("PEP") = Array("Dobra podstawowe", "USA")
    known("MO") = Array("Dobra podstawowe", "USA"): known("PM") = Array("Dobra podstawowe", "USA")
    known("WMT") = Array("Dobra podstawowe", "USA"): known("PG") = Array("Dobra podstawowe", "USA")
    known("JNJ") = Array("Zdrowie", "USA"): known("ABBV") = Array("Zdrowie", "USA")
    known("PFE") = Array("Zdrowie", "USA"): known("MRK") = Array("Zdrowie", "USA")
    known("XOM") = Array("Energia", "USA"): known("CVX") = Array("Energia", "USA")
    known("VICI") = Array("Nieruchomoœci", "USA"): known("O") = Array("Nieruchomoœci", "USA")
    known("RIO") = Array("Surowce", "Wielka Brytania"): known("NG.L") = Array("U¿ytecznoœæ publiczna", "Wielka Brytania")
    known("AIR.PA") = Array("Przemys³", "Francja"): known("AIR.DE") = Array("Przemys³", "Francja")
    known("OTGLY") = Array("Us³ugi komunikacyjne", "Polska")
    known("PZU.WA") = Array("Finanse", "Polska"): known("PEO.WA") = Array("Finanse", "Polska")
    known("PKO.WA") = Array("Finanse", "Polska"): known("XTB.WA") = Array("Finanse", "Polska")
    known("PKN.WA") = Array("Energia", "Polska"): known("KGH.WA") = Array("Surowce", "Polska")
    known("DNP.WA") = Array("Dobra podstawowe", "Polska"): known("CDR.WA") = Array("Us³ugi komunikacyjne", "Polska")
    known("LPP.WA") = Array("Dobra cykliczne", "Polska"): known("ALE.WA") = Array("Dobra cykliczne", "Polska")
    known("VWCE.DE") = Array("ETF szeroki rynek", "Œwiat"): known("VUSA.L") = Array("ETF szeroki rynek", "USA")
    known("SXR8.DE") = Array("ETF szeroki rynek", "USA"): known("IUKP.L") = Array("ETF sektorowy", "Wielka Brytania")
    known("CBUK.DE") = Array("ETF sektorowy", "Chiny")
    If known.Exists(sym) Then
        GuessSectorCountry = known(sym)
        Exit Function
    End If
    If InStr(sym, ".") > 0 Then baseRef = Mid$(sym, InStrRev(sym, ".") + 1) Else baseRef = ""
    Select Case baseRef
        Case "WA": GuessSectorCountry = Array(IIf(InStr(grp, "ETF") > 0, "ETF szeroki rynek", ""), "Polska")
        Case "L": GuessSectorCountry = Array(IIf(InStr(grp, "ETF") > 0, "ETF szeroki rynek", ""), IIf(InStr(grp, "ETF") > 0, "", "Wielka Brytania"))
        Case "DE": GuessSectorCountry = Array(IIf(InStr(grp, "ETF") > 0, "ETF szeroki rynek", ""), IIf(InStr(grp, "ETF") > 0, "", "Niemcy"))
        Case "PA": GuessSectorCountry = Array("", "Francja")
        Case "": GuessSectorCountry = Array(IIf(InStr(grp, "ETF") > 0, "ETF szeroki rynek", ""), "USA")
        Case Else: GuessSectorCountry = Array(IIf(InStr(grp, "ETF") > 0, "ETF szeroki rynek", ""), "")
    End Select
End Function

' Tabela "wartoœæ i udzia³" po kolumnie colIx wspólnej tabeli (11 = sektor, 12 = kraj).
Private Sub BreakdownTable(ByVal ws As Worksheet, ByVal col As String, ByVal r As Long, ByVal title As String, _
                           ByVal colIx As Long, ByVal baseRef As String)
    Dim c2 As String, c3 As String
    c2 = Chr(Asc(col) + 1)
    c3 = Chr(Asc(col) + 2)
    ws.Range(col & r).Value = title
    ws.Range(col & r).Font.Size = 12
    ws.Range(col & r).Font.Bold = True
    ws.Range(col & (r + 1) & ":" & c3 & (r + 1)).Value = Array(IIf(colIx = 11, "Sektor", "Kraj"), "Wartoœæ", "Udzia³")
    StyleTableHeader ws.Range(col & (r + 1) & ":" & c3 & (r + 1))
    SetF2 ws.Range(col & (r + 2)), "=IFERROR(LET(t," & baseRef & ",g,INDEX(t,0," & colIx & "),w,INDEX(t,0,3),u,UNIQUE(g),s,SUMIFS(w,g,u)," & _
          "SORTBY(HSTACK(u,s,s/SUM(w)),s,-1)),""-"")"
    StyleTableBody ws.Range(col & (r + 2) & ":" & c3 & (r + 15))
    ws.Range(c2 & (r + 2) & ":" & c2 & (r + 15)).NumberFormat = "#,##0 ""z³"""
    ws.Range(c3 & (r + 2) & ":" & c3 & (r + 15)).NumberFormat = "0.0%"
    ws.Range(c2 & (r + 2) & ":" & c3 & (r + 15)).HorizontalAlignment = xlRight
    ws.Range(col & (r + 2) & ":" & col & (r + 15)).HorizontalAlignment = xlLeft
    ' Ciemny, jednolity pasek - bia³a liczba pozostaje czytelna.
    With ws.Range(c3 & (r + 2) & ":" & c3 & (r + 15)).FormatConditions.AddDatabar
        .BarColor.Color = RGB(37, 70, 160)
        .BarFillType = xlDataBarFillSolid
        .ShowValue = True
    End With
End Sub

Private Sub SectionHead(ByVal ws As Worksheet, ByVal r As Long, ByVal txt As String)
    ws.Range("B" & r).Value = txt
    ws.Range("B" & r).Font.Size = 12
    ws.Range("B" & r).Font.Bold = True
    ws.Rows(r).RowHeight = 22
End Sub

Private Sub SmallLabel(ByVal c As Range, ByVal txt As String)
    c.Value = txt
    c.Font.Size = 9
    c.Font.Color = C_MUTED
End Sub

' Zielony / czerwony tekst wg znaku (formatowanie warunkowe; adres = lewa górna komórka).
Private Sub SignColors(ByVal rng As Range, ByVal topLeft As String)
    rng.FormatConditions.Add(Type:=xlExpression, Formula1:=LocalF("=AND(ISNUMBER(" & topLeft & ")," & topLeft & ">0)")).Font.Color = C_OK
    rng.FormatConditions.Add(Type:=xlExpression, Formula1:=LocalF("=AND(ISNUMBER(" & topLeft & ")," & topLeft & "<0)")).Font.Color = C_BAD
End Sub

' Kolory kafelków mapy: wiersz nazw (r) i wiersz zwrotów (r + 1), kolor wg zwrotu.
Private Sub MapColors(ByVal ws As Worksheet, ByVal r As Long)
    Dim rng As Range
    Dim ref As String
    Dim levels As Variant, colors As Variant
    Dim i As Long
    Set rng = ws.Range(ws.Cells(r, 2), ws.Cells(r + 1, 1 + MAP_COLS))
    ref = "B$" & (r + 1)
    ' Kolejnoœæ: najmocniejsze najpierw (StopIfTrue).
    levels = Array("=AND(ISNUMBER(" & ref & ")," & ref & ">=0.2)", "=AND(ISNUMBER(" & ref & ")," & ref & ">0)", _
                   "=AND(ISNUMBER(" & ref & ")," & ref & "<=-0.2)", "=AND(ISNUMBER(" & ref & ")," & ref & "<0)", _
                   "=AND(ISNUMBER(" & ref & ")," & ref & "=0)")
    colors = Array(RGB(22, 101, 52), RGB(20, 70, 45), RGB(127, 29, 29), RGB(80, 30, 34), C_TRACK)
    For i = 0 To 4
        With rng.FormatConditions.Add(Type:=xlExpression, Formula1:=LocalF(CStr(levels(i))))
            .Interior.Color = colors(i)
            .Font.Color = C_FG
            .StopIfTrue = True
        End With
    Next i
End Sub

' Formu³a do formatowania warunkowego w jêzyku Excela (przez pomocnicz¹ komórkê).
Private Function LocalF(ByVal f As String) As String
    Dim c As Range
    Set c = ThisWorkbook.Worksheets(DATA_SHEET).Range("DZ4999")
    c.Formula = f
    LocalF = c.FormulaLocal
    c.ClearContents
End Function
