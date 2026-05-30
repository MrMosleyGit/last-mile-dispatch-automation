Attribute VB_Name = "DispatchAutomation"
'================================================================
' Dispatch Planning and Launch Readiness Automation  (VBA)
'================================================================
' Self contained. Reads the "Ops Plan" sheet in THIS workbook and
' regenerates three formatted tabs entirely inside Excel:
'
'   Dispatch Summary  ->  Pad / Wave / Vans / DSPs   (launch view)
'   Route Detail      ->  every route with full metadata
'   DSP Summary       ->  per partner rollup, formula driven
'
' Business rules applied automatically:
'   * In station virtual partners (ISVP) are filtered out
'   * Staging positions are mapped to physical pads
'   * Van, route, and package totals use live Excel formulas
'
' All data is synthetic. Built as a portfolio demonstration.
' Run:  RebuildDispatch   (or click the Rebuild button)
'================================================================
Option Explicit

Private Const VIRTUAL_DSP As String = "ISVP"
Private Const SRC_SHEET As String = "Ops Plan"

' ---- Palette (generic, not tied to any employer brand) ----
Private Function clrTitle() As Long: clrTitle = RGB(27, 58, 75): End Function
Private Function clrHeader() As Long: clrHeader = RGB(44, 122, 123): End Function
Private Function clrAlt() As Long: clrAlt = RGB(230, 244, 241): End Function
Private Function clrWhite() As Long: clrWhite = RGB(255, 255, 255): End Function
Private Function clrLine() As Long: clrLine = RGB(191, 201, 204): End Function

'----------------------------------------------------------------
' Staging letter to physical pad
'----------------------------------------------------------------
Private Function PadFor(ByVal staging As String) As String
    Dim L As String
    L = UCase$(Left$(Trim$(staging), 1))
    Select Case L
        Case "A", "B", "C": PadFor = "West Pad 1"
        Case "D", "E", "F": PadFor = "West Pad 2"
        Case "G", "H", "J": PadFor = "West Pad 3"
        Case "K", "L", "M": PadFor = "East Pad 1"
        Case "N", "P", "Q": PadFor = "East Pad 2"
        Case "R", "S", "T": PadFor = "East Pad 3"
        Case Else: PadFor = "Unmapped (" & L & ")"
    End Select
End Function

Private Function PadOrder(ByVal pad As String) As Long
    Select Case pad
        Case "West Pad 1": PadOrder = 1
        Case "West Pad 2": PadOrder = 2
        Case "West Pad 3": PadOrder = 3
        Case "East Pad 1": PadOrder = 4
        Case "East Pad 2": PadOrder = 5
        Case "East Pad 3": PadOrder = 6
        Case Else: PadOrder = 99
    End Select
End Function

'----------------------------------------------------------------
' Main entry point
'----------------------------------------------------------------
Public Sub RebuildDispatch()
    Dim wb As Workbook: Set wb = ThisWorkbook
    Dim src As Worksheet

    On Error Resume Next
    Set src = wb.Worksheets(SRC_SHEET)
    On Error GoTo 0
    If src Is Nothing Then
        MsgBox "Could not find a sheet named '" & SRC_SHEET & "'." & vbCrLf & _
               "Add the raw plan to that sheet and run again.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' ---- Read and clean the source ----
    ' Source columns: A RouteCode, B DSP, C Wave, D Staging,
    '                 E Packages, F Zones, G Duration, H ServiceType
    Dim lastRow As Long
    lastRow = src.Cells(src.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "The '" & SRC_SHEET & "' sheet has no data rows.", vbExclamation
        GoTo CleanExit
    End If

    Dim detail() As Variant            ' 1..count x 1..9
    ReDim detail(1 To lastRow, 1 To 9)
    Dim cnt As Long: cnt = 0

    Dim r As Long, dsp As String, routeCode As String
    For r = 2 To lastRow
        routeCode = Trim$(CStr(src.Cells(r, 1).Value))
        dsp = Trim$(CStr(src.Cells(r, 2).Value))
        If Len(routeCode) > 0 And UCase$(dsp) <> VIRTUAL_DSP Then
            cnt = cnt + 1
            detail(cnt, 1) = PadFor(CStr(src.Cells(r, 4).Value)) ' Pad
            detail(cnt, 2) = CStr(src.Cells(r, 3).Value)         ' Wave
            detail(cnt, 3) = routeCode                            ' Route Code
            detail(cnt, 4) = dsp                                  ' DSP
            detail(cnt, 5) = CStr(src.Cells(r, 4).Value)         ' Staging
            detail(cnt, 6) = src.Cells(r, 5).Value               ' Packages
            detail(cnt, 7) = src.Cells(r, 6).Value               ' Zones
            detail(cnt, 8) = src.Cells(r, 7).Value               ' Duration
            detail(cnt, 9) = CStr(src.Cells(r, 8).Value)         ' Service Type
        End If
    Next r

    If cnt = 0 Then
        MsgBox "No on road routes found after filtering.", vbExclamation
        GoTo CleanExit
    End If

    SortDetail detail, cnt                       ' by Wave then Staging

    Dim lastDetail As Long
    lastDetail = BuildRouteDetail(detail, cnt)    ' returns last data row index
    BuildDispatchSummary detail, cnt, lastDetail
    BuildDSPSummary detail, cnt, lastDetail

    ' Order tabs: Dispatch Summary first
    wb.Worksheets("Dispatch Summary").Move Before:=wb.Worksheets(1)
    wb.Worksheets("Dispatch Summary").Activate

    MsgBox "Dispatch sheet rebuilt: " & cnt & " routes.", vbInformation

CleanExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Sub

'----------------------------------------------------------------
' Sort the detail array by Wave (col 2) then Staging (col 5)
'----------------------------------------------------------------
Private Sub SortDetail(ByRef a() As Variant, ByVal n As Long)
    Dim i As Long, j As Long, k As Long
    Dim tmp As Variant
    For i = 2 To n
        For j = i To 2 Step -1
            If KeyLess(a(j, 2), a(j, 5), a(j - 1, 2), a(j - 1, 5)) Then
                For k = 1 To 9
                    tmp = a(j, k): a(j, k) = a(j - 1, k): a(j - 1, k) = tmp
                Next k
            Else
                Exit For
            End If
        Next j
    Next i
End Sub

Private Function KeyLess(w1 As String, s1 As String, w2 As String, s2 As String) As Boolean
    If w1 < w2 Then KeyLess = True: Exit Function
    If w1 > w2 Then KeyLess = False: Exit Function
    KeyLess = (s1 < s2)
End Function

'----------------------------------------------------------------
' Route Detail tab
'----------------------------------------------------------------
Private Function BuildRouteDetail(ByRef a() As Variant, ByVal n As Long) As Long
    Dim ws As Worksheet: Set ws = FreshSheet("Route Detail")
    Dim hdr As Variant
    hdr = Array("Pad", "Wave", "Route Code", "DSP", "Staging Pad", _
                "Packages", "Zones", "Duration (hrs)", "Service Type")

    WriteTitle ws, "Route Detail", 9
    WriteHeaders ws, hdr, 2

    ws.Columns(2).NumberFormat = "@"   ' keep wave as text
    ws.Columns(8).NumberFormat = "0.0" ' duration
    Dim i As Long, c As Long
    For i = 1 To n
        For c = 1 To 9
            ws.Cells(i + 2, c).Value = a(i, c)
        Next c
    Next i

    Dim lastRow As Long: lastRow = n + 2
    StyleBody ws, 3, lastRow, 9
    LeftAlign ws, 3, lastRow, Array(1, 3, 9)
    SetWidths ws, Array(13, 9, 12, 8, 12, 11, 8, 14, 16)
    FreezeAt ws, "A3"
    BuildRouteDetail = lastRow
End Function

'----------------------------------------------------------------
' Dispatch Summary tab (grouped by pad + wave)
'----------------------------------------------------------------
Private Sub BuildDispatchSummary(ByRef a() As Variant, ByVal n As Long, ByVal lastDetail As Long)
    Dim ws As Worksheet: Set ws = FreshSheet("Dispatch Summary")
    Dim hdr As Variant: hdr = Array("Pad", "Wave", "Vans", "DSPs")
    WriteTitle ws, "Dispatch Summary: Launch Readiness", 4
    WriteHeaders ws, hdr, 2

    Dim groups As Object: Set groups = CreateObject("Scripting.Dictionary")
    Dim i As Long, key As String, pad As String, wave As String, dsp As String
    Dim dspd As Object
    For i = 1 To n
        pad = a(i, 1): wave = a(i, 2): dsp = a(i, 4)
        key = pad & "|" & wave
        If Not groups.Exists(key) Then groups.Add key, CreateObject("Scripting.Dictionary")
        Set dspd = groups(key)
        If dspd.Exists(dsp) Then dspd(dsp) = dspd(dsp) + 1 Else dspd.Add dsp, 1
    Next i

    ' order keys by pad order then wave
    Dim keys() As String, m As Long
    m = groups.Count
    ReDim keys(1 To m)
    Dim kk As Variant, idx As Long: idx = 0
    For Each kk In groups.Keys
        idx = idx + 1: keys(idx) = CStr(kk)
    Next kk
    SortKeys keys, m

    Dim rTitle As String
    Dim detRange As String
    detRange = "'Route Detail'!"
    Dim row As Long: row = 3
    For idx = 1 To m
        SplitKey keys(idx), pad, wave
        Set dspd = groups(keys(idx))
        ws.Cells(row, 1).Value = pad
        ws.Cells(row, 2).NumberFormat = "@"
        ws.Cells(row, 2).Value = wave
        ws.Cells(row, 3).Formula = "=COUNTIFS(" & detRange & "$A$3:$A$" & lastDetail & _
            ",$A" & row & "," & detRange & "$B$3:$B$" & lastDetail & ",$B" & row & ")"
        ws.Cells(row, 4).Value = DspLabel(dspd)
        row = row + 1
    Next idx
    Dim lastRow As Long: lastRow = row - 1
    StyleBody ws, 3, lastRow, 4
    LeftAlign ws, 3, lastRow, Array(1, 4)

    ' total row
    ws.Cells(row, 1).Value = "TOTAL"
    ws.Cells(row, 3).Formula = "=SUM(C3:C" & lastRow & ")"
    StyleTotal ws, row, 4
    SetWidths ws, Array(14, 10, 9, 32)
    FreezeAt ws, "A3"
End Sub

Private Function DspLabel(ByRef dspd As Object) As String
    Dim ks() As String, i As Long, c As Long
    c = dspd.Count
    ReDim ks(1 To c)
    Dim kk As Variant, idx As Long: idx = 0
    For Each kk In dspd.Keys
        idx = idx + 1: ks(idx) = CStr(kk)
    Next kk
    If c = 1 Then DspLabel = ks(1): Exit Function
    SortPlain ks, c
    Dim s As String
    For i = 1 To c
        If Len(s) > 0 Then s = s & ", "
        s = s & ks(i) & " (" & dspd(ks(i)) & ")"
    Next i
    DspLabel = s
End Function

'----------------------------------------------------------------
' DSP Summary tab (formula driven rollup)
'----------------------------------------------------------------
Private Sub BuildDSPSummary(ByRef a() As Variant, ByVal n As Long, ByVal lastDetail As Long)
    Dim ws As Worksheet: Set ws = FreshSheet("DSP Summary")
    Dim hdr As Variant
    hdr = Array("DSP", "Routes", "Packages", "Avg Pkg/Route", "Wave Range")
    WriteTitle ws, "DSP Summary", 5
    WriteHeaders ws, hdr, 2

    ' distinct DSPs
    Dim seen As Object: Set seen = CreateObject("Scripting.Dictionary")
    Dim i As Long, dsp As String
    For i = 1 To n
        dsp = a(i, 4)
        If Not seen.Exists(dsp) Then seen.Add dsp, True
    Next i
    Dim ks() As String, c As Long: c = seen.Count
    ReDim ks(1 To c)
    Dim kk As Variant, idx As Long: idx = 0
    For Each kk In seen.Keys
        idx = idx + 1: ks(idx) = CStr(kk)
    Next kk
    SortPlain ks, c

    Dim detRange As String: detRange = "'Route Detail'!"
    Dim row As Long: row = 3
    For idx = 1 To c
        dsp = ks(idx)
        ws.Cells(row, 1).Value = dsp
        ws.Cells(row, 2).Formula = "=COUNTIF(" & detRange & "$D$3:$D$" & lastDetail & ",$A" & row & ")"
        ws.Cells(row, 3).Formula = "=SUMIF(" & detRange & "$D$3:$D$" & lastDetail & _
            ",$A" & row & "," & detRange & "$F$3:$F$" & lastDetail & ")"
        ws.Cells(row, 4).Formula = "=IFERROR(C" & row & "/B" & row & ",0)"
        ws.Cells(row, 4).NumberFormat = "0.0"
        ws.Cells(row, 5).Value = WaveRange(a, n, dsp)
        row = row + 1
    Next idx
    Dim lastRow As Long: lastRow = row - 1
    StyleBody ws, 3, lastRow, 5
    LeftAlign ws, 3, lastRow, Array(1, 5)

    ws.Cells(row, 1).Value = "TOTAL"
    ws.Cells(row, 2).Formula = "=SUM(B3:B" & lastRow & ")"
    ws.Cells(row, 3).Formula = "=SUM(C3:C" & lastRow & ")"
    ws.Cells(row, 4).Formula = "=IFERROR(C" & row & "/B" & row & ",0)"
    ws.Cells(row, 4).NumberFormat = "0.0"
    StyleTotal ws, row, 5
    SetWidths ws, Array(10, 9, 11, 15, 18)
    FreezeAt ws, "A3"
End Sub

Private Function WaveRange(ByRef a() As Variant, ByVal n As Long, ByVal dsp As String) As String
    Dim i As Long, lo As String, hi As String
    For i = 1 To n
        If a(i, 4) = dsp Then
            If Len(lo) = 0 Or a(i, 2) < lo Then lo = a(i, 2)
            If Len(hi) = 0 Or a(i, 2) > hi Then hi = a(i, 2)
        End If
    Next i
    If lo = hi Then WaveRange = lo Else WaveRange = lo & " to " & hi
End Function

'================================================================
' Shared helpers
'================================================================
Private Function FreshSheet(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
    Set FreshSheet = ThisWorkbook.Worksheets.Add( _
        After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    FreshSheet.Name = nm
End Function

Private Sub WriteTitle(ws As Worksheet, ByVal text As String, ByVal ncols As Long)
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols))
        .Merge
        .Value = text
        .Font.Bold = True
        .Font.Size = 14
        .Font.Color = clrWhite
        .Font.Name = "Arial"
        .Interior.Color = clrTitle
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 26
End Sub

Private Sub WriteHeaders(ws As Worksheet, ByVal hdr As Variant, ByVal row As Long)
    Dim c As Long
    For c = LBound(hdr) To UBound(hdr)
        With ws.Cells(row, c - LBound(hdr) + 1)
            .Value = hdr(c)
            .Font.Bold = True
            .Font.Color = clrWhite
            .Font.Name = "Arial"
            .Interior.Color = clrHeader
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            ApplyBorder ws.Cells(row, c - LBound(hdr) + 1)
        End With
    Next c
    ws.Rows(row).RowHeight = 22
End Sub

Private Sub StyleBody(ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal ncols As Long)
    Dim r As Long, c As Long
    For r = r1 To r2
        For c = 1 To ncols
            With ws.Cells(r, c)
                .Font.Name = "Arial"
                .Font.Size = 10
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
                If ((r - r1) Mod 2) = 1 Then
                    .Interior.Color = clrAlt
                Else
                    .Interior.Color = clrWhite
                End If
                ApplyBorder ws.Cells(r, c)
            End With
        Next c
    Next r
End Sub

Private Sub LeftAlign(ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal cols As Variant)
    Dim r As Long, i As Long
    For r = r1 To r2
        For i = LBound(cols) To UBound(cols)
            ws.Cells(r, cols(i)).HorizontalAlignment = xlLeft
        Next i
    Next r
End Sub

Private Sub StyleTotal(ws As Worksheet, ByVal row As Long, ByVal ncols As Long)
    Dim c As Long
    For c = 1 To ncols
        With ws.Cells(row, c)
            .Font.Bold = True
            .Font.Color = clrWhite
            .Font.Name = "Arial"
            .Interior.Color = clrTitle
            .HorizontalAlignment = xlCenter
            ApplyBorder ws.Cells(row, c)
        End With
    Next c
End Sub

Private Sub ApplyBorder(rng As Range)
    Dim b As Variant
    For Each b In Array(xlEdgeLeft, xlEdgeRight, xlEdgeTop, xlEdgeBottom)
        With rng.Borders(b)
            .LineStyle = xlContinuous
            .Color = clrLine
            .Weight = xlThin
        End With
    Next b
End Sub

Private Sub SetWidths(ws As Worksheet, ByVal widths As Variant)
    Dim i As Long
    For i = LBound(widths) To UBound(widths)
        ws.Columns(i - LBound(widths) + 1).ColumnWidth = widths(i)
    Next i
End Sub

Private Sub FreezeAt(ws As Worksheet, ByVal cell As String)
    ws.Activate
    ws.Range(cell).Select
    ActiveWindow.FreezePanes = True
End Sub

' Sort "pad|wave" keys by pad order then wave
Private Sub SortKeys(ByRef k() As String, ByVal n As Long)
    Dim i As Long, j As Long, tmp As String
    Dim pa As String, wa As String, pb As String, wb As String
    For i = 2 To n
        For j = i To 2 Step -1
            SplitKey k(j), pa, wa
            SplitKey k(j - 1), pb, wb
            If KeyLessPad(pa, wa, pb, wb) Then
                tmp = k(j): k(j) = k(j - 1): k(j - 1) = tmp
            Else
                Exit For
            End If
        Next j
    Next i
End Sub

Private Function KeyLessPad(pa As String, wa As String, pb As String, wb As String) As Boolean
    If PadOrder(pa) < PadOrder(pb) Then KeyLessPad = True: Exit Function
    If PadOrder(pa) > PadOrder(pb) Then KeyLessPad = False: Exit Function
    KeyLessPad = (wa < wb)
End Function

Private Sub SplitKey(ByVal key As String, ByRef pad As String, ByRef wave As String)
    Dim p As Long: p = InStr(key, "|")
    pad = Left$(key, p - 1)
    wave = Mid$(key, p + 1)
End Sub

' Plain alphabetical string sort
Private Sub SortPlain(ByRef k() As String, ByVal n As Long)
    Dim i As Long, j As Long, tmp As String
    For i = 2 To n
        For j = i To 2 Step -1
            If k(j) < k(j - 1) Then
                tmp = k(j): k(j) = k(j - 1): k(j - 1) = tmp
            Else
                Exit For
            End If
        Next j
    Next i
End Sub
