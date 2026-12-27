Attribute VB_Name = "modOverlay"
Option Explicit
' Draws highlights as separate windows on top of Excel. Nothing in the workbook changes.

Public Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Private Type POINTAPI
    X As Long
    Y As Long
End Type
Private Type MONITORINFO
    cbSize As Long
    rcMonitor As RECT
    rcWork As RECT
    dwFlags As Long
End Type

Private Declare PtrSafe Function CreateWindowExW Lib "user32" (ByVal exStyle As Long, ByVal cls As LongPtr, ByVal title As LongPtr, ByVal style As Long, ByVal X As Long, ByVal Y As Long, ByVal w As Long, ByVal h As Long, ByVal owner As LongPtr, ByVal menu As LongPtr, ByVal inst As LongPtr, ByVal param As LongPtr) As LongPtr
Private Declare PtrSafe Function DestroyWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal cmd As Long) As Long
Private Declare PtrSafe Function UpdateLayeredWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal dcDst As LongPtr, ptDst As POINTAPI, sz As POINTAPI, ByVal dcSrc As LongPtr, ptSrc As POINTAPI, ByVal key As Long, blend As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal parent As LongPtr, ByVal after As LongPtr, ByVal cls As LongPtr, ByVal title As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, pid As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, r As RECT) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function MonitorFromRect Lib "user32" (r As RECT, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfoW Lib "user32" (ByVal mon As LongPtr, mi As MONITORINFO) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function FillRect Lib "user32" (ByVal dc As LongPtr, r As RECT, ByVal brush As LongPtr) As Long
Private Declare PtrSafe Function CreateCompatibleDC Lib "gdi32" (ByVal dc As LongPtr) As LongPtr
Private Declare PtrSafe Function CreateCompatibleBitmap Lib "gdi32" (ByVal dc As LongPtr, ByVal w As Long, ByVal h As Long) As LongPtr
Private Declare PtrSafe Function CreateSolidBrush Lib "gdi32" (ByVal color As Long) As LongPtr
Private Declare PtrSafe Function CreateFontW Lib "gdi32" (ByVal h As Long, ByVal w As Long, ByVal esc As Long, ByVal ori As Long, ByVal weight As Long, ByVal ital As Long, ByVal under As Long, ByVal strike As Long, ByVal cs As Long, ByVal op As Long, ByVal cp As Long, ByVal q As Long, ByVal pf As Long, ByVal face As LongPtr) As LongPtr
Private Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal dc As LongPtr, ByVal obj As LongPtr) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal obj As LongPtr) As Long
Private Declare PtrSafe Function DeleteDC Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function GetPixel Lib "gdi32" (ByVal dc As LongPtr, ByVal X As Long, ByVal Y As Long) As Long
Private Declare PtrSafe Function SetTextColor Lib "gdi32" (ByVal dc As LongPtr, ByVal color As Long) As Long
Private Declare PtrSafe Function SetBkMode Lib "gdi32" (ByVal dc As LongPtr, ByVal mode As Long) As Long
Private Declare PtrSafe Function TextOutW Lib "gdi32" (ByVal dc As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function GetTextExtentPoint32W Lib "gdi32" (ByVal dc As LongPtr, ByVal s As LongPtr, ByVal n As Long, sz As POINTAPI) As Long

Private Const TITLE_TEXT As String = "FormulaJumpOverlay"
Private Const MAX_LINES As Long = 8
Private Const MAX_BOXES As Long = 8

Private mBar As LongPtr            ' the formula view
Private mBarBack As Long           ' its background colour, taken from Excel's own bar
Private mCells As Collection       ' the cell highlights

Public Function OV_Yellow() As Long
    OV_Yellow = RGB(255, 224, 64)
End Function

Public Function OV_Dpi(ByVal hwnd As LongPtr) As Long
    On Error Resume Next
    OV_Dpi = GetDpiForWindow(hwnd)     ' Windows 10 and later
    If OV_Dpi = 0 Then OV_Dpi = 96
End Function

Public Function OV_WorkArea(ByVal X As Long, ByVal Y As Long) As RECT
    Dim r As RECT, mi As MONITORINFO
    r.Left = X: r.Top = Y: r.Right = X + 1: r.Bottom = Y + 1
    mi.cbSize = LenB(mi)
    GetMonitorInfoW MonitorFromRect(r, 2), mi
    OV_WorkArea = mi.rcWork
End Function

' Removes highlights left behind if the code was ever interrupted.
Public Sub OV_Sweep()
    Dim h As LongPtr, nxt As LongPtr, pid As Long
    h = FindWindowExW(0, 0, StrPtr("Static"), StrPtr(TITLE_TEXT))
    Do While h <> 0
        nxt = FindWindowExW(0, h, StrPtr("Static"), StrPtr(TITLE_TEXT))
        GetWindowThreadProcessId h, pid
        If pid = GetCurrentProcessId() Then DestroyWindow h
        h = nxt
    Loop
End Sub

Public Sub OV_Close()
    OV_ClearCells
    If mBar <> 0 Then DestroyWindow mBar
    mBar = 0
End Sub

Public Sub OV_ClearCells()
    Dim h As Variant
    If Not mCells Is Nothing Then
        For Each h In mCells
            DestroyWindow h
        Next h
    End If
    Set mCells = New Collection
End Sub

Private Function NewWindow() As LongPtr
    ' layered, click-through, never takes the focus, not in the taskbar
    NewWindow = CreateWindowExW(&H80000 Or &H20 Or &H8000000 Or &H80, StrPtr("Static"), StrPtr(TITLE_TEXT), _
                                &H80000000, 0, 0, 1, 1, Application.hwnd, 0, 0, 0)
End Function

' ---------- cells ----------

Public Sub OV_ShowCells(ByVal rng As Range)
    Dim pn As Pane, k As Long, area As Range, vis As Range, r As RECT, grid As RECT, hGrid As LongPtr, n As Long
    hGrid = FindChild("XLDESK", "EXCEL7")
    If hGrid = 0 Then Exit Sub
    GetWindowRect hGrid, grid
    ' stay clear of the scroll bar and the sheet tabs
    If ActiveWindow.DisplayVerticalScrollBar Then grid.Right = grid.Right - 20 * OV_Dpi(Application.hwnd) \ 96
    If ActiveWindow.DisplayWorkbookTabs Or ActiveWindow.DisplayHorizontalScrollBar Then grid.Bottom = grid.Bottom - 29 * OV_Dpi(Application.hwnd) \ 96
    For k = 1 To ActiveWindow.Panes.Count
        Set pn = ActiveWindow.Panes(k)
        For Each area In rng.Areas
            Set vis = Application.Intersect(area, pn.VisibleRange)
            If Not vis Is Nothing Then
                r.Left = pn.PointsToScreenPixelsX(vis.Left)
                r.Top = pn.PointsToScreenPixelsY(vis.Top)
                r.Right = pn.PointsToScreenPixelsX(vis.Left + vis.Width)
                r.Bottom = pn.PointsToScreenPixelsY(vis.Top + vis.Height)
                If r.Right > grid.Right Then r.Right = grid.Right
                If r.Bottom > grid.Bottom Then r.Bottom = grid.Bottom
                If r.Right > r.Left And r.Bottom > r.Top Then DrawBox r
                n = n + 1
                If n >= MAX_BOXES Then Exit Sub
            End If
        Next area
    Next k
End Sub

' A see-through yellow fill, plus a solid frame around it.
Private Sub DrawBox(ByRef r As RECT)
    Dim scr As LongPtr, dc As LongPtr, bmp As LongPtr, old As LongPtr, w As Long, h As Long, t As Long
    Dim whole As RECT, inner As RECT
    Const KEY_COLOR As Long = &HFF00FF
    t = OV_Dpi(Application.hwnd) \ 48                 ' frame thickness: 2 pixels at 100%
    whole.Right = r.Right - r.Left + t: whole.Bottom = r.Bottom - r.Top + t
    w = whole.Right: h = whole.Bottom
    inner.Left = t: inner.Top = t: inner.Right = w - t: inner.Bottom = h - t

    scr = GetDC(0)
    dc = CreateCompatibleDC(scr)
    bmp = CreateCompatibleBitmap(scr, w, h)
    old = SelectObject(dc, bmp)
    Paint dc, whole, OV_Yellow()
    Present r.Left - t \ 2, r.Top - t \ 2, w, h, dc, 0, &H700000, 2        ' about 45% solid
    Paint dc, whole, RGB(230, 126, 0)
    If inner.Right > inner.Left And inner.Bottom > inner.Top Then Paint dc, inner, KEY_COLOR
    Present r.Left - t \ 2, r.Top - t \ 2, w, h, dc, KEY_COLOR, 0, 1
    SelectObject dc, old
    DeleteObject bmp
    DeleteDC dc
    ReleaseDC 0, scr
End Sub

Private Sub Present(ByVal X As Long, ByVal Y As Long, ByVal w As Long, ByVal h As Long, ByVal dc As LongPtr, ByVal key As Long, ByVal blend As Long, ByVal flags As Long)
    Dim hwnd As LongPtr
    hwnd = NewWindow()
    If hwnd = 0 Then Exit Sub
    PutImage hwnd, X, Y, w, h, dc, key, blend, flags
    mCells.Add hwnd
End Sub

Private Sub PutImage(ByVal hwnd As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal w As Long, ByVal h As Long, ByVal dc As LongPtr, ByVal key As Long, ByVal blend As Long, ByVal flags As Long)
    Dim pos As POINTAPI, sz As POINTAPI, src As POINTAPI
    pos.X = X: pos.Y = Y: sz.X = w: sz.Y = h
    UpdateLayeredWindow hwnd, 0, pos, sz, dc, src, key, blend, flags
    ShowWindow hwnd, 4                                ' show without taking the focus
End Sub

Private Sub Paint(ByVal dc As LongPtr, ByRef r As RECT, ByVal color As Long)
    Dim b As LongPtr
    b = CreateSolidBrush(color)
    FillRect dc, r, b
    DeleteObject b
End Sub

Private Function FindChild(ByVal cls1 As String, Optional ByVal cls2 As String) As LongPtr
    FindChild = FindWindowExW(Application.hwnd, 0, StrPtr(cls1), 0)
    If Len(cls2) > 0 And FindChild <> 0 Then FindChild = FindWindowExW(FindChild, 0, StrPtr(cls2), 0)
End Function

' ---------- formula bar ----------

' Shows the formula over Excel's formula bar, with some parts highlighted.
' parts: "start,length;start,length". Grows downwards when the formula is long.
Public Sub OV_ShowFormula(ByVal f As String, ByVal parts As String)
    Dim r As RECT, hBar As LongPtr, scr As LongPtr, dc As LongPtr, bmp As LongPtr, oldBmp As LongPtr
    Dim font As LongPtr, oldFont As LongPtr, sz As POINTAPI, box As RECT
    Dim dpi As Long, w As Long, h As Long, barH As Long, lh As Long, pad As Long, X As Long, i As Long, n As Long
    Dim cw() As Long, ln() As Long, lx() As Long, hi() As Boolean, lines As Long, first As Long, brk As Long, k As Long
    Dim p As Variant, q() As String, fg As Long, y0 As Long, c As String

    hBar = FindChild("EXCEL<")
    If hBar <> 0 Then If IsWindowVisible(hBar) = 0 Then hBar = 0
    If hBar = 0 Then                                  ' bar hidden: use the top of the grid
        hBar = FindChild("XLDESK", "EXCEL7")
        If hBar = 0 Then Exit Sub
        GetWindowRect hBar, r
        r.Bottom = r.Top + OV_Dpi(Application.hwnd) * 24 \ 96
    Else
        GetWindowRect hBar, r
    End If
    w = r.Right - r.Left: barH = r.Bottom - r.Top
    If w < 20 Or barH < 8 Then Exit Sub
    dpi = OV_Dpi(Application.hwnd)
    pad = 4 * dpi \ 96

    scr = GetDC(0)
    If mBar = 0 Then
        mBarBack = BarColor(scr, r)
    End If
    fg = IIf((mBarBack And 255) + ((mBarBack \ 256) And 255) + ((mBarBack \ 65536) And 255) > 380, vbBlack, vbWhite)

    dc = CreateCompatibleDC(scr)
    font = BarFont(dpi)
    oldFont = SelectObject(dc, font)

    ' measure every character, then break the text into lines
    n = Len(f)
    ReDim cw(1 To n): ReDim ln(1 To n): ReDim lx(1 To n): ReDim hi(1 To n)
    GetTextExtentPoint32W dc, StrPtr("Ag"), 2, sz
    lh = sz.Y + dpi \ 96
    X = pad: brk = 0
    For i = 1 To n
        c = Mid$(f, i, 1)
        If c = vbLf Then
            cw(i) = 0: ln(i) = lines: lx(i) = X
            lines = lines + 1: X = pad: brk = 0
        Else
            If c = vbCr Or c = vbTab Then c = " ": Mid$(f, i, 1) = " "
            GetTextExtentPoint32W dc, StrPtr(c), 1, sz
            cw(i) = sz.X
            If X + cw(i) > w - pad And X > pad Then
                lines = lines + 1
                If brk > 0 And brk < i - 1 Then       ' move the unfinished word down
                    X = pad
                    For k = brk + 1 To i - 1
                        ln(k) = lines: lx(k) = X: X = X + cw(k)
                    Next k
                Else
                    X = pad
                End If
                brk = 0
            End If
            ln(i) = lines: lx(i) = X: X = X + cw(i)
            If InStr(",()+-*/&= ", c) > 0 Then brk = i
        End If
    Next i
    lines = lines + 1

    first = -1
    If Len(parts) > 0 Then
        For Each p In Split(parts, ";")
            q = Split(p, ",")
            For i = CLng(q(0)) To CLng(q(0)) + CLng(q(1)) - 1
                If i <= n Then hi(i) = True
            Next i
            If first < 0 Then first = ln(CLng(q(0)))
        Next p
    End If
    ' keep the highlighted part in view when the formula is very long
    If lines <= MAX_LINES Or first < 2 Then
        first = 0
    Else
        first = first - 2
        If first > lines - MAX_LINES Then first = lines - MAX_LINES
    End If
    k = lines: If k > MAX_LINES Then k = MAX_LINES
    h = barH: y0 = 0
    If k * lh + pad > barH Then
        h = k * lh + 2 * pad
        If barH < lh * 2 Then y0 = (barH - lh) \ 2 Else y0 = pad \ 2
        If y0 < 0 Then y0 = 0
    ElseIf barH < lh * 2 Then
        y0 = (barH - lh) \ 2
    Else
        y0 = pad \ 2
    End If

    bmp = CreateCompatibleBitmap(scr, w, h)
    oldBmp = SelectObject(dc, bmp)
    box.Right = w: box.Bottom = h
    If h > barH Then Paint dc, box, RGB(150, 150, 150): box.Left = 1: box.Right = w - 1: box.Bottom = h - 1
    Paint dc, box, mBarBack
    SetBkMode dc, 1
    For i = 1 To n
        If ln(i) >= first And ln(i) < first + k And cw(i) > 0 Then
            If hi(i) Then
                box.Left = lx(i): box.Right = lx(i) + cw(i)
                box.Top = y0 + (ln(i) - first) * lh: box.Bottom = box.Top + lh
                Paint dc, box, OV_Yellow()
            End If
        End If
    Next i
    For i = 1 To n
        If ln(i) >= first And ln(i) < first + k And cw(i) > 0 Then
            SetTextColor dc, IIf(hi(i), vbBlack, fg)
            TextOutW dc, lx(i), y0 + (ln(i) - first) * lh, StrPtr(Mid$(f, i, 1)), 1
        End If
    Next i

    If mBar = 0 Then mBar = NewWindow()
    If mBar <> 0 Then PutImage mBar, r.Left, r.Top, w, h, dc, 0, 0, 4
    SelectObject dc, oldBmp: DeleteObject bmp
    SelectObject dc, oldFont: DeleteObject font
    DeleteDC dc
    ReleaseDC 0, scr
End Sub

' The most common colour across the bar, so that text and borders don't count.
Private Function BarColor(ByVal scr As LongPtr, ByRef r As RECT) As Long
    Dim i As Long, k As Long, c(0 To 14) As Long, n As Long, best As Long
    BarColor = vbWhite
    For i = 0 To 14
        c(i) = GetPixel(scr, r.Left + (r.Right - r.Left) * (i + 2) \ 20, r.Top + (r.Bottom - r.Top) * (4 + i Mod 3) \ 10)
    Next i
    For i = 0 To 14
        n = 0
        For k = 0 To 14
            If c(k) = c(i) Then n = n + 1
        Next k
        If n > best And c(i) >= 0 Then best = n: BarColor = c(i)
    Next i
End Function

' Excel shows the formula bar in the workbook's Normal font.
Private Function BarFont(ByVal dpi As Long) As LongPtr
    Dim face As String, size As Double
    face = Application.StandardFont
    size = Application.StandardFontSize
    On Error Resume Next
    face = ActiveWorkbook.Styles("Normal").Font.Name
    size = ActiveWorkbook.Styles("Normal").Font.Size
    On Error GoTo 0
    If size < 8 Or size > 20 Then size = 11
    BarFont = CreateFontW(-CLng(size * dpi / 72), 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, StrPtr(face))
End Function
