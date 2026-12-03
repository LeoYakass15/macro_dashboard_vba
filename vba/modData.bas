Attribute VB_Name = "modData"
' -----------------------------------------------------------------------------
' Button "Refresh data": downloads every series listed on the "Series" sheet
' and writes it into the data sheets "Daily" and "Monthly".
'
' Three free sources, no API key:
'   FRED (St. Louis Fed)  fred.stlouisfed.org
'   ECB Data Portal       data-api.ecb.europa.eu
'   BIS Data Portal       stats.bis.org
'
' The dashboards never contain numbers: they read Daily / Monthly with
' INDEX / MATCH formulas, so they update by themselves after a refresh.
'
' Daily sheet   : one row per weekday, a day without data takes the previous
'                 value (holidays, weekly or monthly series).
' Monthly sheet : one row per month (first day of the month), a month not yet
'                 published stays empty.
' -----------------------------------------------------------------------------
Option Explicit

Const FIRST_ROW As Long = 6     ' first series row on the Series sheet
Const MAX_ROWS As Long = 6000   ' rows cleared on the data sheets

Sub RefreshAll()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    RefreshSheet "Daily", True
    RefreshSheet "Monthly", False
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Data updated up to " & Format(ThisWorkbook.Names("AsOf").RefersToRange.Value, "dd mmm yyyy"), vbInformation
End Sub

' Downloads the series of one data sheet and writes them on a common date axis
Sub RefreshSheet(sheetName As String, isDaily As Boolean)
    Dim lst As Worksheet, data As Worksheet
    Set lst = ThisWorkbook.Sheets("Series")
    Set data = ThisWorkbook.Sheets(sheetName)

    Dim startDate As Date, lastDate As Date
    startDate = lst.Range("StartDate").Value
    If Not isDaily Then startDate = DateSerial(Year(startDate), Month(startDate), 1)

    ' 1) download: for each series two arrays, dates and values (oldest first)
    Dim allDates As New Collection, allValues As New Collection, seriesRow As New Collection
    Dim r As Long, dts() As Date, vals() As Double, n As Long
    r = FIRST_ROW
    Do While lst.Cells(r, 3).Value <> ""
        If lst.Cells(r, 4).Value = sheetName Then
            Application.StatusBar = "Downloading " & lst.Cells(r, 3).Value & " ..."
            n = DownloadSeries(lst.Cells(r, 2).Value, lst.Cells(r, 3).Value, startDate, dts, vals)
            If n > 0 Then
                allDates.Add dts
                allValues.Add vals
                seriesRow.Add r
                If dts(n) > lastDate Then lastDate = dts(n)
            End If
        End If
        r = r + 1
    Loop
    If lastDate = 0 Then Exit Sub

    ' 2) date axis: every weekday (daily) or every month (monthly)
    Dim axis() As Variant, nAxis As Long, dt As Date
    ReDim axis(1 To MAX_ROWS, 1 To 1)
    dt = startDate
    Do While dt <= lastDate And nAxis < MAX_ROWS
        If isDaily Then
            If Weekday(dt, vbMonday) <= 5 Then
                nAxis = nAxis + 1
                axis(nAxis, 1) = dt
            End If
            dt = dt + 1
        Else
            nAxis = nAxis + 1
            axis(nAxis, 1) = dt
            dt = DateSerial(Year(dt), Month(dt) + 1, 1)
        End If
    Loop
    data.Range("A2").Resize(MAX_ROWS, 1).ClearContents
    data.Range("A2").Resize(nAxis, 1).Value = axis

    ' 3) one column per series: walk through the observations with a pointer j
    Dim s As Long, i As Long, j As Long, col As String, out() As Variant
    For s = 1 To seriesRow.Count
        dts = allDates(s)
        vals = allValues(s)
        r = seriesRow(s)
        col = lst.Cells(r, 5).Value
        ReDim out(1 To nAxis, 1 To 1)
        j = 0
        For i = 1 To nAxis
            ' move j to the last observation dated on or before this row
            Do While j < UBound(dts)
                If dts(j + 1) > axis(i, 1) Then Exit Do
                j = j + 1
            Loop
            If j > 0 Then
                If isDaily Then
                    out(i, 1) = vals(j)                       ' last known value
                ElseIf dts(j) = axis(i, 1) Then
                    out(i, 1) = vals(j)                       ' exact month only
                End If
            End If
        Next i
        data.Range(col & "2").Resize(MAX_ROWS, 1).ClearContents
        data.Range(col & "2").Resize(nAxis, 1).Value = out
        lst.Cells(r, 7).Value = dts(UBound(dts))    ' last observation
        lst.Cells(r, 8).Value = vals(UBound(vals))
    Next s
End Sub

' Builds the web address of a series
Function SeriesUrl(source As String, key As String, startDate As Date) As String
    Dim s As String
    s = Format(startDate, "yyyy-mm-dd")
    Select Case source
    Case "FRED"
        SeriesUrl = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=" & key & "&cosd=" & s
    Case "ECB"
        SeriesUrl = "https://data-api.ecb.europa.eu/service/data/" & key & _
                    "?format=csvdata&detail=dataonly&startPeriod=" & s
    Case "BIS"   ' key = "FLOW/SERIES", e.g. WS_CBPOL/D.JP
        SeriesUrl = "https://stats.bis.org/api/v1/data/" & Split(key, "/")(0) & "/" & Split(key, "/")(1) & _
                    "/all?detail=dataonly&format=csv&startPeriod=" & s
    End Select
End Function

' Downloads one series. Returns the number of observations, fills dts() and vals().
Function DownloadSeries(source As String, key As String, startDate As Date, _
                        dts() As Date, vals() As Double) As Long
    Dim http As Object
    ' WinHttp: FRED refuses requests that look like a web browser
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    On Error GoTo failed
    http.Open "GET", SeriesUrl(source, key, startDate), False
    http.Send
    If http.Status <> 200 Then GoTo failed
    DownloadSeries = ParseCsv(http.ResponseText, dts, vals)
    Exit Function
failed:
    MsgBox "No data for " & source & " " & key & ". Check the internet connection or the code.", vbExclamation
    DownloadSeries = 0
End Function

' FRED csv : "observation_date,CODE" then "2026-10-26,4.68"
' ECB / BIS: header with TIME_PERIOD and OBS_VALUE columns, dates "2026-10-26" or "2026-07"
Function ParseCsv(txt As String, dts() As Date, vals() As Double) As Long
    Dim lines() As String, p() As String, i As Long, k As Long, n As Long
    Dim iDate As Long, iVal As Long, d As String
    lines = Split(Replace(txt, vbCr, ""), vbLf)
    p = Split(lines(0), ",")
    iDate = 0: iVal = 1
    For k = 0 To UBound(p)
        If p(k) = "TIME_PERIOD" Then iDate = k
        If p(k) = "OBS_VALUE" Then iVal = k
    Next k
    ReDim dts(1 To UBound(lines) + 1)
    ReDim vals(1 To UBound(lines) + 1)
    For i = 1 To UBound(lines)
        p = Split(lines(i), ",")
        If UBound(p) >= iVal Then
            If p(iVal) <> "" And p(iVal) <> "." And p(iVal) <> "NaN" Then
                d = p(iDate)
                n = n + 1
                If Len(d) >= 10 Then
                    dts(n) = DateSerial(Left(d, 4), Mid(d, 6, 2), Mid(d, 9, 2))
                Else
                    dts(n) = DateSerial(Left(d, 4), Mid(d, 6, 2), 1)   ' monthly: first day
                End If
                vals(n) = Val(p(iVal))   ' Val always reads "." as the decimal point
            End If
        End If
    Next i
    If n > 0 Then
        ReDim Preserve dts(1 To n)
        ReDim Preserve vals(1 To n)
    End If
    ParseCsv = n
End Function
