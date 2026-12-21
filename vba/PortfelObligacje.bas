Attribute VB_Name = "PortfelObligacje"
Option Explicit

' ---------------------------------------------------------------------------
' ARKUSZ "OBLIGACJE" - detaliczne obligacje skarbowe (OTS, ROR, DOR, TOS, COI,
' EDO, ROS, ROD). Osobno od portfela akcji: nie wchodz¹ do Dashboardu ani Analizy.
'
' Zasady (nomina³ 100 z³, odsetki liczone od dnia zakupu):
'   OTS  3 mies., sta³e, odsetki na koniec, bez wczeœniejszego wykupu
'   ROR  1 rok,  zmienne (stopa referencyjna NBP), odsetki co miesi¹c
'   DOR  2 lata, zmienne (stopa ref. + mar¿a), odsetki co miesi¹c
'   TOS  3 lata, sta³e, kapitalizacja co rok, wyp³ata na koniec
'   COI  4 lata, 1. rok sta³y, potem inflacja + mar¿a, odsetki co rok
'   EDO 10 lat, ROS 6 lat, ROD 12 lat: 1. rok sta³y, potem inflacja + mar¿a,
'        kapitalizacja co rok, wyp³ata na koniec
' Inflacja dla roku odsetkowego: wskaŸnik r/r z miesi¹ca dwa miesi¹ce przed
' pocz¹tkiem tego roku (ujemna = 0). Odsetki w okresie narastaj¹ liniowo (dni).
' Wczeœniejszy wykup: op³ata (najwy¿ej do wysokoœci naliczonych odsetek)
' i podatek Belki 19% od odsetek po op³acie; na IKE/IKZE bez podatku.
' ---------------------------------------------------------------------------
Public Const BOND_SHEET As String = "Obligacje"
Private Const B_HDR As Long = 8
Private Const B_FIRST As Long = 9
Private Const B_LAST As Long = 58
Private Const SIDE_HDR As Long = 63
Private Const SIDE_FIRST As Long = 64
Private Const SIDE_LAST As Long = 223
Private Const TYPE_CODES As String = "OTS,ROR,DOR,TOS,COI,EDO,ROS,ROD"

Private inflTbl As Variant
Private refTbl As Variant
Private feeTbl As Object

Public Sub GoToBonds(Optional ByVal fromButton As Boolean = False)
    ThisWorkbook.Worksheets(BOND_SHEET).Activate
    ThisWorkbook.Worksheets(BOND_SHEET).Range("A1").Select
End Sub

Public Sub RecalcBondsNow(Optional ByVal fromButton As Boolean = False)
    RecalcBonds True
End Sub

' Tworzy / odœwie¿a arkusz. Wpisane obligacje, inflacja, stopy i op³aty zostaj¹.
Public Sub SetupBondsSheet(Optional ByVal fromCode As Boolean = False)
    Dim ws As Worksheet
    Dim keepBonds As Variant, keepInfl As Variant, keepRef As Variant, keepTypes As Variant
    Dim defTypes As Variant
    Dim i As Long
    Dim sep As String

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BOND_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(DIVIDEND_SHEET))
        ws.Name = BOND_SHEET
    Else
        If CStr(ws.Cells(B_HDR, "B").Value) = "Seria" Then
            keepBonds = ws.Range(ws.Cells(B_FIRST, "B"), ws.Cells(B_LAST, "H")).Value
            keepInfl = ws.Range(ws.Cells(SIDE_FIRST, "B"), ws.Cells(SIDE_LAST, "C")).Value
            keepRef = ws.Range(ws.Cells(SIDE_FIRST, "E"), ws.Cells(SIDE_LAST, "F")).Value
            keepTypes = ws.Range(ws.Cells(SIDE_FIRST, "H"), ws.Cells(SIDE_FIRST + 7, "K")).Value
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
    sep = Application.International(xlListSeparator)

    With ws
        .Columns("A").ColumnWidth = 2
        .Columns("B").ColumnWidth = 13
        .Columns("C").ColumnWidth = 13
        .Columns("D").ColumnWidth = 11
        .Columns("E").ColumnWidth = 11
        .Columns("F:H").ColumnWidth = 12
        .Columns("I").ColumnWidth = 7
        .Columns("J").ColumnWidth = 12
        .Columns("K").ColumnWidth = 12
        .Columns("L:N").ColumnWidth = 15
        .Columns("O").ColumnWidth = 34

        .Range("B1").Value = "Obligacje skarbowe"
        .Range("B1").Font.Size = 20
        .Range("B1").Font.Bold = True
        .Rows(1).RowHeight = 36
        .Range("B1").VerticalAlignment = xlCenter
        .Range("B2").Value = "Osobno od portfela akcji (nie wchodz¹ do Dashboardu ani Analizy). Kwoty w z³otych, nomina³ 100 z³ za sztukê."
        .Range("B2").Font.Color = C_MUTED

        ' Kafelki.
        .Range("B4:N4").Value = Array("Wartoœæ dziœ", "", "", "Odsetki naliczone", "", "", "Odsetki wyp³acone (netto)", "", "", _
                                      "Wykup wszystkiego dziœ (netto)", "", "", "Najbli¿szy wykup")
        For i = 0 To 4
            With .Range(.Cells(4, 2 + i * 3), .Cells(5, 2 + i * 3 + IIf(i = 4, 1, 2)))
                .Interior.Color = C_PANEL
            End With
        Next i
        .Range("B4:O4").Font.Size = 9
        .Range("B4:O4").Font.Color = C_MUTED
        .Range("B5:O5").Font.Size = 15
        .Range("B5:O5").Font.Bold = True
        .Range("B5:O5").HorizontalAlignment = xlLeft
        .Rows(5).RowHeight = 30
        .Range("B5,E5,H5,K5").NumberFormat = "#,##0.00 ""z³"""

        ' Tabela obligacji: B:H wpisujesz, I:O liczy makro.
        .Range(.Cells(B_HDR, "B"), .Cells(B_HDR, "O")).Value = Array("Seria", "Data zakupu", "Liczba sztuk", "Rachunek", _
            "Oproc. 1. okresu", "Mar¿a", "Oproc. bie¿¹ce (rêcznie)", "Typ", "Wykup", "Oproc. bie¿¹ce", _
            "Wartoœæ dziœ", "Odsetki wyp³acone (netto)", "Wykup dziœ (netto)", "Uwagi")
        StyleTableHeader .Range(.Cells(B_HDR, "B"), .Cells(B_HDR, "O"))
        .Rows(B_HDR).RowHeight = 30
        .Range(.Cells(B_HDR, "B"), .Cells(B_HDR, "O")).WrapText = True
        StyleTableBody .Range(.Cells(B_FIRST, "B"), .Cells(B_LAST, "O"))
        With .Range(.Cells(B_FIRST, "B"), .Cells(B_LAST, "H"))
            .Interior.Color = C_INPUT
            .Borders.Color = C_BORDER
        End With
        .Range(.Cells(B_FIRST, "B"), .Cells(B_LAST, "B")).NumberFormat = "@"
        .Range(.Cells(B_FIRST, "C"), .Cells(B_LAST, "C")).NumberFormat = "dd.mm.yyyy"
        .Range(.Cells(B_FIRST, "D"), .Cells(B_LAST, "D")).NumberFormat = "0"
        .Range(.Cells(B_FIRST, "F"), .Cells(B_LAST, "H")).NumberFormat = "0.00%"
        .Range(.Cells(B_FIRST, "J"), .Cells(B_LAST, "J")).NumberFormat = "dd.mm.yyyy"
        .Range(.Cells(B_FIRST, "K"), .Cells(B_LAST, "K")).NumberFormat = "0.00%"
        .Range(.Cells(B_FIRST, "L"), .Cells(B_LAST, "N")).NumberFormat = "#,##0.00"
        .Range(.Cells(B_FIRST, "C"), .Cells(B_LAST, "N")).HorizontalAlignment = xlRight
        .Range(.Cells(B_FIRST, "O"), .Cells(B_LAST, "O")).Font.Color = C_MUTED
        .Range(.Cells(B_FIRST, "O"), .Cells(B_LAST, "O")).Font.Size = 9
        AddListValidation .Range(.Cells(B_FIRST, "E"), .Cells(B_LAST, "E")), "Zwyk³y" & sep & "IKE" & sep & "IKZE", True

        With .Range(.Cells(B_LAST + 2, "B"), .Cells(B_LAST + 3, "O"))
            .Merge
            .WrapText = True
            .VerticalAlignment = xlTop
            .Font.Size = 9
            .Font.Color = C_MUTED
        End With
        .Cells(B_LAST + 2, "B").Value = "Wpisz seriê (np. EDO1136), datê zakupu, liczbê sztuk i oprocentowanie 1. okresu z listu emisyjnego; " & _
            "dla COI, EDO, ROS, ROD i DOR tak¿e mar¿ê. Rachunek pusty = zwyk³y (podatek Belki). Kolumna H jest opcjonalna: " & _
            "wpisz tam oprocentowanie bie¿¹cego okresu, jeœli znasz je z banku - ma pierwszeñstwo przed wyliczeniem. " & _
            "Wartoœci licz¹ siê po klikniêciu PRZELICZ i przy ka¿dej aktualizacji kursów."
        .Rows(B_LAST + 2).RowHeight = 28

        ' Tabele pomocnicze.
        .Cells(SIDE_HDR - 1, "B").Value = "Inflacja (GUS, r/r)"
        .Cells(SIDE_HDR - 1, "E").Value = "Stopa referencyjna NBP"
        .Cells(SIDE_HDR - 1, "H").Value = "Typy obligacji"
        .Range(.Cells(SIDE_HDR - 1, "B"), .Cells(SIDE_HDR - 1, "H")).Font.Bold = True
        .Range(.Cells(SIDE_HDR, "B"), .Cells(SIDE_HDR, "C")).Value = Array("Miesi¹c", "Inflacja r/r")
        .Range(.Cells(SIDE_HDR, "E"), .Cells(SIDE_HDR, "F")).Value = Array("Od dnia", "Stopa")
        .Range(.Cells(SIDE_HDR, "H"), .Cells(SIDE_HDR, "K")).Value = Array("Typ", "Okres", "Odsetki", "Op³ata za wcz. wykup (z³/szt.)")
        StyleTableHeader .Range(.Cells(SIDE_HDR, "B"), .Cells(SIDE_HDR, "C"))
        StyleTableHeader .Range(.Cells(SIDE_HDR, "E"), .Cells(SIDE_HDR, "F"))
        StyleTableHeader .Range(.Cells(SIDE_HDR, "H"), .Cells(SIDE_HDR, "K"))
        .Range(.Cells(SIDE_HDR, "H"), .Cells(SIDE_HDR, "K")).WrapText = True
        .Rows(SIDE_HDR).RowHeight = 30
        With .Range(.Cells(SIDE_FIRST, "B"), .Cells(SIDE_LAST, "C"))
            .Interior.Color = C_INPUT
            .Borders.Color = C_BORDER
        End With
        With .Range(.Cells(SIDE_FIRST, "E"), .Cells(SIDE_LAST, "F"))
            .Interior.Color = C_INPUT
            .Borders.Color = C_BORDER
        End With
        .Range(.Cells(SIDE_FIRST, "B"), .Cells(SIDE_LAST, "B")).NumberFormat = "mm.yyyy"
        .Range(.Cells(SIDE_FIRST, "C"), .Cells(SIDE_LAST, "C")).NumberFormat = "0.0%"
        .Range(.Cells(SIDE_FIRST, "E"), .Cells(SIDE_LAST, "E")).NumberFormat = "dd.mm.yyyy"
        .Range(.Cells(SIDE_FIRST, "F"), .Cells(SIDE_LAST, "F")).NumberFormat = "0.00%"

        defTypes = Array( _
            Array("OTS", "3 mies.", "na koniec", 0), _
            Array("ROR", "1 rok", "co miesi¹c", 0.5), _
            Array("DOR", "2 lata", "co miesi¹c", 0.7), _
            Array("TOS", "3 lata", "kapitalizacja co rok", 1), _
            Array("COI", "4 lata", "co rok", 2), _
            Array("EDO", "10 lat", "kapitalizacja co rok", 3), _
            Array("ROS", "6 lat", "kapitalizacja co rok", 2), _
            Array("ROD", "12 lat", "kapitalizacja co rok", 3))
        For i = 0 To 7
            .Range(.Cells(SIDE_FIRST + i, "H"), .Cells(SIDE_FIRST + i, "K")).Value = defTypes(i)
        Next i
        StyleTableBody .Range(.Cells(SIDE_FIRST, "H"), .Cells(SIDE_FIRST + 7, "K"))
        With .Range(.Cells(SIDE_FIRST, "K"), .Cells(SIDE_FIRST + 7, "K"))
            .Interior.Color = C_INPUT
            .Borders.Color = C_BORDER
            .NumberFormat = "0.00"
        End With
        With .Range(.Cells(SIDE_FIRST + 9, "H"), .Cells(SIDE_FIRST + 16, "O"))
            .Merge
            .WrapText = True
            .VerticalAlignment = xlTop
            .Font.Size = 9
            .Font.Color = C_MUTED
        End With
        .Cells(SIDE_FIRST + 9, "H").Value = "Inflacja: wskaŸnik cen r/r z GUS. Oprocentowanie kolejnego roku odsetkowego (COI, EDO, ROS, ROD) " & _
            "= inflacja z miesi¹ca dwa miesi¹ce przed jego pocz¹tkiem + mar¿a (np. rok od maja -> inflacja za marzec). " & _
            "Dopisz miesi¹c, gdy zbli¿a siê rocznica zakupu; bez niego makro zostawi poprzednie oprocentowanie i poka¿e uwagê. " & _
            "Stopa referencyjna NBP jest potrzebna tylko dla ROR i DOR (dopisz datê ka¿dej zmiany). " & _
            "Op³aty za wczeœniejszy wykup ró¿ni¹ siê miêdzy seriami - sprawdŸ w liœcie emisyjnym swojej serii (starsze serie maj¹ czêsto ni¿sze)."

        ' Przywróæ wpisane dane.
        If IsArray(keepBonds) Then .Range(.Cells(B_FIRST, "B"), .Cells(B_LAST, "H")).Value = keepBonds
        If IsArray(keepInfl) Then .Range(.Cells(SIDE_FIRST, "B"), .Cells(SIDE_LAST, "C")).Value = keepInfl
        If IsArray(keepRef) Then .Range(.Cells(SIDE_FIRST, "E"), .Cells(SIDE_LAST, "F")).Value = keepRef
        If IsArray(keepTypes) Then .Range(.Cells(SIDE_FIRST, "H"), .Cells(SIDE_FIRST + 7, "K")).Value = keepTypes
    End With

    AddButton ws, "btnRecalcBonds", "PRZELICZ", ws.Range("H1").Left, ws.Range("B1").Top + 6, 110, "RecalcBondsNow", True
    AddButton ws, "btnBondsToDashboard", "DASHBOARD", ws.Range("H1").Left + 120, ws.Range("B1").Top + 6, 110, "GoToDashboard", False
    RecalcBonds False
End Sub

' Przelicza wszystkie wiersze i kafelki.
Public Sub RecalcBonds(Optional ByVal showMessage As Boolean = False)
    Dim ws As Worksheet
    Dim r As Long
    Dim ser As String, typ As String, acct As String
    Dim buy As Date
    Dim units As Double, rate1 As Double, margin As Double, manual As Double
    Dim st As Variant
    Dim totVal As Double, totAccr As Double, totPaid As Double, totEarly As Double
    Dim nextMat As Date, nextSer As String
    Dim nBonds As Long, nWarn As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BOND_SHEET)
    On Error GoTo Failed
    If ws Is Nothing Then Exit Sub
    LoadSideTables ws

    For r = B_FIRST To B_LAST
        ws.Range(ws.Cells(r, "I"), ws.Cells(r, "O")).ClearContents
        ser = UCase$(Trim$(CStr(ws.Cells(r, "B").Value)))
        If Len(ser) = 0 Then GoTo NextRow
        typ = Left$(ser, 3)
        If InStr("," & TYPE_CODES & ",", "," & typ & ",") = 0 Or Len(ser) < 3 Then
            ws.Cells(r, "O").Value = "nieznany typ (seria zaczyna siê od OTS, ROR, DOR, TOS, COI, EDO, ROS albo ROD)"
            nWarn = nWarn + 1
            GoTo NextRow
        End If
        ws.Cells(r, "I").Value = typ
        If Not IsDate(ws.Cells(r, "C").Value) Then
            ws.Cells(r, "O").Value = "wpisz datê zakupu"
            nWarn = nWarn + 1
            GoTo NextRow
        End If
        buy = Int(CDbl(CDate(ws.Cells(r, "C").Value)))
        units = NumVal(ws.Cells(r, "D").Value)
        rate1 = PctVal(ws.Cells(r, "F").Value)
        margin = PctVal(ws.Cells(r, "G").Value)
        manual = PctVal(ws.Cells(r, "H").Value)
        acct = UCase$(Trim$(CStr(ws.Cells(r, "E").Value)))
        If units <= 0 Then
            ws.Cells(r, "O").Value = "wpisz liczbê sztuk"
            nWarn = nWarn + 1
            GoTo NextRow
        End If
        If rate1 <= 0 Then
            ws.Cells(r, "O").Value = "wpisz oprocentowanie 1. okresu (z listu emisyjnego)"
            nWarn = nWarn + 1
            GoTo NextRow
        End If

        st = BondState(typ, buy, rate1, margin, manual, Date, (acct = "IKE" Or acct = "IKZE"), FeeFor(typ))
        ' st: 0 wykup, 1 oproc. bie¿¹ce, 2 wartoœæ/szt, 3 odsetki naliczone/szt, 4 wyp³acone netto/szt,
        '     5 wykup dziœ netto/szt (-1 = niemo¿liwy), 6 uwagi, 7 wykupiona
        ws.Cells(r, "J").Value = st(0)
        ws.Cells(r, "O").Value = SeriesCheck(ser, CDate(st(0))) & st(6)
        If st(7) Then
            ws.Cells(r, "K").Value = "-"
            ws.Cells(r, "L").Value = 0
            ws.Cells(r, "M").Value = Round(st(4) * units, 2)
            ws.Cells(r, "N").Value = "-"
            If Len(CStr(ws.Cells(r, "O").Value)) = 0 Then ws.Cells(r, "O").Value = "wykupiona " & Format$(st(0), "dd.mm.yyyy")
        Else
            nBonds = nBonds + units
            ws.Cells(r, "K").Value = st(1)
            ws.Cells(r, "L").Value = Round(st(2) * units, 2)
            ws.Cells(r, "M").Value = Round(st(4) * units, 2)
            If st(5) < 0 Then
                ws.Cells(r, "N").Value = "-"
            Else
                ws.Cells(r, "N").Value = Round(st(5) * units, 2)
                totEarly = totEarly + Round(st(5) * units, 2)
            End If
            totVal = totVal + Round(st(2) * units, 2)
            totAccr = totAccr + Round(st(3) * units, 2)
            If nextMat = 0 Or CDate(st(0)) < nextMat Then
                nextMat = CDate(st(0))
                nextSer = ser
            End If
        End If
        totPaid = totPaid + Round(st(4) * units, 2)
        If Len(CStr(st(6))) > 0 Then nWarn = nWarn + 1
NextRow:
    Next r

    ws.Range("B5").Value = totVal
    ws.Range("E5").Value = totAccr
    ws.Range("H5").Value = totPaid
    ws.Range("K5").Value = totEarly
    If nextMat > 0 Then
        ws.Range("N5").Value = Format$(nextMat, "dd.mm.yyyy") & "  " & nextSer
    Else
        ws.Range("N5").Value = "-"
    End If
    If showMessage Then
        MsgBox "Przeliczono obligacje: " & nBonds & " szt. w posiadaniu." & _
               IIf(nWarn > 0, vbCrLf & "Wiersze z uwagami: " & nWarn & " (kolumna Uwagi).", ""), vbInformation, "Obligacje"
    End If
    Exit Sub

Failed:
    If showMessage Then MsgBox "Przeliczanie obligacji przerwane: " & Err.Description, vbExclamation, "Obligacje"
End Sub

' Stan jednej obligacji (na 1 sztukê, nomina³ 100 z³) na dzieñ asOf.
Private Function BondState(ByVal typ As String, ByVal buy As Date, ByVal rate1 As Double, ByVal margin As Double, _
                           ByVal manual As Double, ByVal asOf As Date, ByVal taxFree As Boolean, ByVal fee As Double) As Variant
    Dim term As Long, plen As Long
    Dim kind As String
    Dim capit As Boolean, coupon As Boolean
    Dim maturity As Date, s As Date, e As Date
    Dim k As Long, nPer As Long
    Dim capital As Double, rateK As Double, intK As Double, accrued As Double
    Dim paidNet As Double, curRate As Double
    Dim found As Boolean
    Dim v As Double
    Dim note As String
    Dim unpaid As Double, feeEff As Double, tax As Double, earlyNet As Double

    Select Case typ
        Case "OTS": term = 3: plen = 3: kind = "fixed"
        Case "ROR": term = 12: plen = 1: kind = "ref": coupon = True
        Case "DOR": term = 24: plen = 1: kind = "ref": coupon = True
        Case "TOS": term = 36: plen = 12: kind = "fixed": capit = True
        Case "COI": term = 48: plen = 12: kind = "cpi": coupon = True
        Case "EDO": term = 120: plen = 12: kind = "cpi": capit = True
        Case "ROS": term = 72: plen = 12: kind = "cpi": capit = True
        Case "ROD": term = 144: plen = 12: kind = "cpi": capit = True
    End Select
    maturity = DateAdd("m", term, buy)
    nPer = term \ plen
    capital = 100
    rateK = rate1
    curRate = rate1

    For k = 1 To nPer
        s = DateAdd("m", plen * (k - 1), buy)
        e = DateAdd("m", plen * k, buy)
        If s > asOf Then Exit For
        If k > 1 Then
            If kind = "cpi" Then
                v = CpiFor(DateAdd("m", -2, s), found)
                If found Then
                    If v < 0 Then v = 0
                    rateK = v + margin
                Else
                    note = "brak inflacji za " & Format$(DateAdd("m", -2, s), "mm.yyyy") & " - przyjêto poprzednie oprocentowanie; "
                End If
            ElseIf kind = "ref" Then
                v = RefRateFor(s - 1, found)
                If found Then
                    rateK = v + margin
                Else
                    note = "brak stopy referencyjnej NBP - przyjêto oprocentowanie 1. okresu; "
                End If
            End If
        End If

        If e > asOf Then
            ' Bie¿¹cy okres odsetkowy.
            If manual > 0 Then
                rateK = manual
                note = ""
            End If
            curRate = rateK
            accrued = Round(capital * rateK * plen / 12 * (CDbl(asOf) - CDbl(s)) / (CDbl(e) - CDbl(s)), 2)
            Exit For
        End If

        ' Okres zakoñczony.
        intK = Round(capital * rateK * plen / 12, 2)
        If coupon Then
            paidNet = paidNet + intK - IIf(taxFree, 0, Round(intK * 0.19, 2))
        Else
            capital = capital + intK
        End If
        curRate = rateK
    Next k

    If asOf >= maturity Then
        ' Wykupiona: kapita³ + odsetki skapitalizowane wyp³acone w dniu wykupu.
        If Not coupon Then paidNet = paidNet + (capital - 100) - IIf(taxFree, 0, Round((capital - 100) * 0.19, 2))
        BondState = Array(maturity, curRate, 0, 0, paidNet, -1, note, True)
        Exit Function
    End If

    If coupon Then unpaid = accrued Else unpaid = capital - 100 + accrued
    If typ = "OTS" Then
        earlyNet = -1
    Else
        feeEff = fee
        If feeEff > unpaid Then feeEff = unpaid
        If feeEff < 0 Then feeEff = 0
        tax = IIf(taxFree, 0, Round((unpaid - feeEff) * 0.19, 2))
        If tax < 0 Then tax = 0
        earlyNet = capital + accrued - feeEff - tax
    End If
    BondState = Array(maturity, curRate, capital + accrued, unpaid, paidNet, earlyNet, note, False)
End Function

' Ostrze¿enie, gdy seria (np. EDO1136 = wykup 11.2036) nie pasuje do daty zakupu.
Private Function SeriesCheck(ByVal ser As String, ByVal maturity As Date) As String
    Dim mm As Long, yy As Long
    If Len(ser) < 7 Then Exit Function
    If Not IsNumeric(Mid$(ser, 4, 4)) Then Exit Function
    mm = Val(Mid$(ser, 4, 2))
    yy = Val(Mid$(ser, 6, 2))
    If mm <> Month(maturity) Or yy <> (Year(maturity) Mod 100) Then
        SeriesCheck = "seria wskazuje wykup " & Format$(mm, "00") & "." & Format$(2000 + yy, "0000") & _
                      " - sprawdŸ datê zakupu; "
    End If
End Function

' Procent z komórki: 6,8% albo 6,8 (wtedy dzielone przez 100).
Private Function PctVal(ByVal v As Variant) As Double
    PctVal = NumVal(v)
    If PctVal > 1 Then PctVal = PctVal / 100
End Function

Private Sub LoadSideTables(ByVal ws As Worksheet)
    Dim i As Long
    inflTbl = ws.Range(ws.Cells(SIDE_FIRST, "B"), ws.Cells(SIDE_LAST, "C")).Value
    refTbl = ws.Range(ws.Cells(SIDE_FIRST, "E"), ws.Cells(SIDE_LAST, "F")).Value
    Set feeTbl = CreateObject("Scripting.Dictionary")
    For i = 0 To 7
        feeTbl(UCase$(Trim$(CStr(ws.Cells(SIDE_FIRST + i, "H").Value)))) = NumVal(ws.Cells(SIDE_FIRST + i, "K").Value)
    Next i
End Sub

Private Function FeeFor(ByVal typ As String) As Double
    If feeTbl Is Nothing Then Exit Function
    If feeTbl.Exists(typ) Then FeeFor = feeTbl(typ)
End Function

' Inflacja r/r za miesi¹c daty d (tabela Miesi¹c / Inflacja).
Private Function CpiFor(ByVal d As Date, ByRef found As Boolean) As Double
    Dim i As Long
    found = False
    If Not IsArray(inflTbl) Then Exit Function
    For i = 1 To UBound(inflTbl, 1)
        If IsDate(inflTbl(i, 1)) And Not IsEmpty(inflTbl(i, 2)) Then
            If Year(CDate(inflTbl(i, 1))) = Year(d) And Month(CDate(inflTbl(i, 1))) = Month(d) Then
                CpiFor = PctVal(inflTbl(i, 2))
                found = True
                Exit Function
            End If
        End If
    Next i
End Function

' Stopa referencyjna NBP obowi¹zuj¹ca w dniu d (ostatnia zmiana nie póŸniej ni¿ d).
Private Function RefRateFor(ByVal d As Date, ByRef found As Boolean) As Double
    Dim i As Long
    Dim best As Date
    found = False
    If Not IsArray(refTbl) Then Exit Function
    For i = 1 To UBound(refTbl, 1)
        If IsDate(refTbl(i, 1)) And Not IsEmpty(refTbl(i, 2)) Then
            If CDate(refTbl(i, 1)) <= d And CDate(refTbl(i, 1)) >= best Then
                best = CDate(refTbl(i, 1))
                RefRateFor = PctVal(refTbl(i, 2))
                found = True
            End If
        End If
    Next i
End Function
