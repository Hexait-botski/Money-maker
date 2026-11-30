Attribute VB_Name = "Aktualizator"
Option Explicit

' ---------------------------------------------------------------------------
' Aktualizacja makr jednym klikniêciem (Alt+F8 > AktualizujMakra).
' Pobiera listê modu³ów (vba/moduly.txt) i pliki .bas z repozytorium na GitHubie,
' podmienia modu³y w tym pliku i uruchamia InstallPortfolioTools.
' Ten modu³ nie podmienia sam siebie - wstawia siê go raz, rêcznie.
'
' Wymaga jednorazowego ustawienia w Excelu:
' Plik > Opcje > Centrum zaufania > Ustawienia Centrum zaufania > Ustawienia makr >
' "Ufaj dostêpowi do modelu obiektowego projektu VBA".
' ---------------------------------------------------------------------------
Private Const RAW_ROOT As String = "https://raw.githubusercontent.com/Hexait-botski/Money-maker/main/vba/"
Private Const MODULE_PREFIX As String = "Portfel"

Public Sub AktualizujMakra()
    Dim proj As Object
    Dim comp As Object
    Dim listText As String
    Dim lines As Variant
    Dim nm As Variant
    Dim names As Collection
    Dim folder As String
    Dim stamp As String
    Dim toRemove As Collection
    Dim item As Variant
    Dim n As Long

    ' Dostêp do projektu VBA.
    On Error Resume Next
    Set proj = ThisWorkbook.VBProject
    n = proj.VBComponents.Count
    If Err.Number <> 0 Or proj Is Nothing Then
        On Error GoTo 0
        MsgBox "Excel nie pozwala makru podmieniaæ modu³ów." & vbCrLf & vbCrLf & _
               "W³¹cz raz: Plik > Opcje > Centrum zaufania > Ustawienia Centrum zaufania > Ustawienia makr >" & vbCrLf & _
               """Ufaj dostêpowi do modelu obiektowego projektu VBA"", potem uruchom AktualizujMakra ponownie.", _
               vbExclamation, "Aktualizacja makr"
        Exit Sub
    End If
    On Error GoTo Failed

    If MsgBox("Pobraæ najnowsze makra z GitHuba i zainstalowaæ je w tym pliku?" & vbCrLf & vbCrLf & _
              "Arkusze i dane zostaj¹ bez zmian (jak przy InstallPortfolioTools).", _
              vbQuestion + vbOKCancel, "Aktualizacja makr") <> vbOK Then Exit Sub

    stamp = Format$(Now, "yyyymmddhhnnss")
    Application.StatusBar = "Pobieranie listy modu³ów..."
    listText = DownloadText(RAW_ROOT & "moduly.txt?t=" & stamp)
    lines = Split(Replace(listText, vbCr, ""), vbLf)
    Set names = New Collection
    For Each nm In lines
        nm = Trim$(CStr(nm))
        If Len(nm) > 0 And Left$(nm, 1) <> "#" Then names.Add CStr(nm)
    Next nm
    If names.Count = 0 Then Err.Raise vbObjectError + 600, , "Pusta lista modu³ów (moduly.txt)."

    ' Najpierw pobierz wszystko - modu³y podmieniamy dopiero, gdy ka¿dy plik jest na dysku.
    folder = Environ$("TEMP") & "\PortfelMakra"
    If Len(Dir$(folder, vbDirectory)) = 0 Then MkDir folder
    For Each nm In names
        Application.StatusBar = "Pobieranie " & nm & ".bas..."
        DownloadFile RAW_ROOT & nm & ".bas?t=" & stamp, folder & "\" & nm & ".bas"
    Next nm

    ' Usuñ stare modu³y Portfel* (najpierw zmiana nazwy - VBA usuwa je dopiero po zakoñczeniu makra).
    Set toRemove = New Collection
    For Each comp In proj.VBComponents
        If comp.Type = 1 And Left$(comp.Name, Len(MODULE_PREFIX)) = MODULE_PREFIX Then toRemove.Add comp
    Next comp
    n = 0
    For Each item In toRemove
        n = n + 1
        item.Name = "StaryModul_" & stamp & "_" & n
        proj.VBComponents.Remove item
    Next item

    For Each nm In names
        Application.StatusBar = "Wstawianie " & nm & "..."
        proj.VBComponents.Import folder & "\" & nm & ".bas"
    Next nm
    Application.StatusBar = False

    MsgBox "Makra zaktualizowane (" & names.Count & " modu³ów)." & vbCrLf & _
           "Za chwilê uruchomi siê instalacja (InstallPortfolioTools).", vbInformation, "Aktualizacja makr"
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & ThisWorkbook.Name & "'!InstallPortfolioTools"
    Exit Sub

Failed:
    Application.StatusBar = False
    MsgBox "Aktualizacja przerwana: " & Err.Description & vbCrLf & vbCrLf & _
           "Jeœli modu³y zniknê³y, zamknij plik BEZ zapisywania i otwórz go ponownie.", _
           vbExclamation, "Aktualizacja makr"
End Sub

Private Function DownloadBytes(ByVal url As String) As Variant
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "GET", url, False
    http.SetRequestHeader "User-Agent", "Mozilla/5.0"
    http.SetRequestHeader "Cache-Control", "no-cache"
    http.SetTimeouts 5000, 5000, 15000, 15000
    http.Send
    If http.Status <> 200 Then Err.Raise vbObjectError + 601, , "HTTP " & http.Status & " przy pobieraniu " & url
    DownloadBytes = http.ResponseBody
End Function

Private Function DownloadText(ByVal url As String) As String
    Dim b() As Byte
    b = DownloadBytes(url)
    DownloadText = StrConv(b, vbUnicode)
End Function

Private Sub DownloadFile(ByVal url As String, ByVal path As String)
    Dim stm As Object
    Dim b() As Byte
    b = DownloadBytes(url)
    If UBound(b) < 50 Then Err.Raise vbObjectError + 602, , "Pusty plik: " & url
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.Write b
    stm.SaveToFile path, 2
    stm.Close
End Sub
