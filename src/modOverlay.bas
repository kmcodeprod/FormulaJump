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
Private Declare PtrSafe Function BitBlt Lib "gdi32" (ByVal dc As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal w As Long, ByVal h As Long, ByVal src As LongPtr, ByVal sx As Long, ByVal sy As Long, ByVal op As Long) As Long
Private Declare PtrSafe Function GetDIBits Lib "gdi32" (ByVal dc As LongPtr, ByVal bmp As LongPtr, ByVal first As Long, ByVal n As Long, bits As Long, bi As Long, ByVal usage As Long) As Long
Private Declare PtrSafe Function GdiAlphaBlend Lib "gdi32" (ByVal dc As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal w As Long, ByVal h As Long, ByVal src As LongPtr, ByVal sx As Long, ByVal sy As Long, ByVal sw As Long, ByVal sh As Long, ByVal blend As Long) As Long
Private Declare PtrSafe Function PrintWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal dc As LongPtr, ByVal flags As Long) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare PtrSafe Function SetTextColor Lib "gdi32" (ByVal dc As LongPtr, ByVal color As Long) As Long
Private Declare PtrSafe Function SetBkMode Lib "gdi32" (ByVal dc As LongPtr, ByVal mode As Long) As Long
Private Declare PtrSafe Function TextOutW Lib "gdi32" (ByVal dc As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function GetTextExtentPoint32W Lib "gdi32" (ByVal dc As LongPtr, ByVal s As LongPtr, ByVal n As Long, sz As POINTAPI) As Long

Private Const TITLE_TEXT As String = "FormulaJumpOverlay"
Private Const MAX_BOXES As Long = 30

Private mBar As LongPtr            ' the formula view
Private mBarRect As RECT           ' Excel's formula bar on the screen
Private mBox As RECT               ' the text box inside it
Private mBack As Long              ' the colour behind its text
Private mPix() As Long             ' its picture, as colours
Private mShotDC As LongPtr, mShotBmp As LongPtr, mShotOld As LongPtr
Private mListSep As String         ' between arguments: a semicolon in French Excel, for example
Private mReady As String           ' the formula worked out below
Private Const EDGE_X As Long = 3, EDGE_Y As Long = 2
Private mKeep As Boolean, mDrawing() As Long
Private Const LOOKS_SAME As Double = 0.6
Private mLook As Double
Private mInk As String              ' for the tests
Private mError As Double
Private mMatches As Boolean        ' the text was found where expected
Private mFace As String, mDpi As Long, mPitch As Double, mShown As Long, mLines As Long, mTextLeft As Long
Private mLineOf() As Long, mXOf() As Double, mWidths() As Double
Private mCells As Collection       ' the cell highlights

' The highlight colour, everywhere.
Public Function OV_Fill() As Long
    OV_Fill = RGB(252, 221, 189)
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
    OV_HideFormula
    DropPicture
    Erase mPix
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

' The part of a split or frozen window that shows this range. Positions are only right for that part.
Public Function OV_PaneOf(ByVal rng As Range) As Pane
    Dim k As Long
    Set OV_PaneOf = ActiveWindow.ActivePane
    If Not Application.Intersect(rng, OV_PaneOf.VisibleRange) Is Nothing Then Exit Function
    For k = 1 To ActiveWindow.Panes.Count
        If Not Application.Intersect(rng, ActiveWindow.Panes(k).VisibleRange) Is Nothing Then
            Set OV_PaneOf = ActiveWindow.Panes(k)
            Exit Function
        End If
    Next k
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

' A see-through orange fill, plus a solid frame around it.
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
    Paint dc, whole, RGB(230, 126, 0)
    Present r.Left - t \ 2, r.Top - t \ 2, w, h, dc, 0, &H300000, 2        ' a light tint, so the number stays easy to read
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
' Excel's own formula bar stays as it is. A picture of its text area is tinted where the link is and shown on top,
' so the size, font and text are Excel's. Only when the link is on a line that the bar doesn't show is the text
' redrawn, scrolled to that line, inside the same box.

' Call before the list opens: lets Excel finish drawing the bar, then works out where each character is.
Public Sub OV_Prepare(ByVal f As String)
    Dim t As Long, was As String
    If mReady = f And mShotDC <> 0 Then Exit Sub
    mListSep = Application.International(xlListSeparator)
    For t = 1 To 8
        DoEvents
        Sleep 10 * t
        If Not TakePicture() Then Exit Sub
        mReady = f
        If FindText(f) Then Exit For
        If t > 3 And mInk = was Then Exit For         ' Excel has finished drawing: waiting won't help
        was = mInk
    Next t
End Sub

Public Sub OV_HideFormula()
    If mBar <> 0 Then DestroyWindow mBar
    mBar = 0
End Sub

Private Sub DropPicture()
    If mShotDC <> 0 Then
        SelectObject mShotDC, mShotOld
        DeleteObject mShotBmp
        DeleteDC mShotDC
    End If
    mShotDC = 0
    mReady = vbNullString
End Sub

' Copies what Excel shows in the formula bar and finds the text box in it.
Private Function TakePicture() As Boolean
    Dim hBar As LongPtr, scr As LongPtr, bi(0 To 10) As Long, w As Long, h As Long, cx As Long, mid As Long, y As Long, x As Long
    DropPicture
    hBar = FindChild("EXCEL<")
    If hBar = 0 Then Exit Function
    If IsWindowVisible(hBar) = 0 Then Exit Function
    GetWindowRect hBar, mBarRect
    w = mBarRect.Right - mBarRect.Left: h = mBarRect.Bottom - mBarRect.Top
    If w < 60 Or h < 12 Then Exit Function
    mDpi = OV_Dpi(Application.hwnd)

    scr = GetDC(0)
    mShotDC = CreateCompatibleDC(scr)
    mShotBmp = CreateCompatibleBitmap(scr, w, h)
    mShotOld = SelectObject(mShotDC, mShotBmp)
    PrintWindow hBar, mShotDC, 2                      ' this window only, never the rest of the screen
    ReleaseDC 0, scr
    SelectObject mShotDC, mShotOld                    ' it can only be read while not in use
    ReDim mPix(0 To w - 1, 0 To h - 1)
    bi(0) = 40: bi(1) = w: bi(2) = -h: bi(3) = 1 Or (32 * 65536)
    GetDIBits mShotDC, mShotBmp, 0, h, mPix(0, 0), bi(0), 0
    SelectObject mShotDC, mShotBmp

    ' the box is the area with one colour around a point just inside its left edge
    cx = 4 * mDpi \ 96: mid = h \ 2
    mBack = mPix(cx, mid) And &HFFFFFF
    y = mid
    Do While y > 0
        If (mPix(cx, y - 1) And &HFFFFFF) <> mBack Then Exit Do
        y = y - 1
    Loop
    mBox.Top = y
    y = mid
    Do While y < h - 1
        If (mPix(cx, y + 1) And &HFFFFFF) <> mBack Then Exit Do
        y = y + 1
    Loop
    mBox.Bottom = y + 1
    x = cx: y = mBox.Top + 2
    Do While x < w - 1
        If (mPix(x + 1, y) And &HFFFFFF) <> mBack Then Exit Do
        x = x + 1
    Loop
    mBox.Right = x + 1
    x = cx
    Do While x > 0
        If (mPix(x - 1, mid) And &HFFFFFF) <> mBack Then Exit Do
        x = x - 1
    Loop
    mBox.Left = x
    mShown = Application.FormulaBarHeight
    If mShown < 1 Then mShown = 1
    mPitch = (mBox.Bottom - mBox.Top - 4 * mDpi / 96) / mShown
    TakePicture = (mPitch > 6 And mBox.Right - mBox.Left > 40)
    If Not TakePicture Then DropPicture
End Function

' Finds the font and line breaks that put the text exactly where Excel shows it. True when they match.
Private Function FindText(ByVal f As String) As Boolean
    Dim inkL() As Long, inkR() As Long, i As Long, k As Long, x As Long, y As Long, y1 As Long, y2 As Long, edge As Long
    Dim faces As Variant, face As Variant, natural As Long, lim As Long, first As Long, last As Long, e As Double, best As Double
    Dim fe As Double, fLim As Long, look As Double
    Dim cw() As Double, ends() As Double, bestFace As String, bestNatural As Long, bestLim As Long, stp As Long, n As Long

    ReDim inkL(0 To mShown - 1): ReDim inkR(0 To mShown - 1)
    edge = mBox.Right - 18 * mDpi \ 96                ' the arrows are to the right of this
    For i = 0 To mShown - 1
        inkL(i) = -1: inkR(i) = -1
        y1 = mBox.Top + 2 * mDpi \ 96 + CLng(i * mPitch) + 2: y2 = y1 + CLng(mPitch) - 5
        If y2 >= mBox.Bottom Then y2 = mBox.Bottom - 1
        For x = mBox.Left + 5 * mDpi \ 96 To edge        ' clear of the rounded border
            For y = y1 To y2
                If Differs(mPix(x, y)) Then
                    If inkL(i) < 0 Then inkL(i) = x
                    inkR(i) = x
                    Exit For
                End If
            Next y
        Next x
    Next i
    mTextLeft = mBox.Left + 10 * mDpi \ 96
    If inkL(0) >= 0 Then mTextLeft = inkL(0) - mDpi \ 96

    mInk = ""
    For i = 0 To mShown - 1: mInk = mInk & " " & inkL(i) & "-" & inkR(i): Next i
    faces = Array("Consolas", Application.StandardFont, NormalFont(), "Aptos Mono", "Calibri", "Segoe UI")
    first = mBox.Right - 10 * mDpi \ 96 - mTextLeft
    last = mBox.Right - 46 * mDpi \ 96 - mTextLeft
    stp = -2 * mDpi \ 96
    best = 1E+30: n = Len(f): mLook = 0
    For Each face In faces
        For natural = 0 To 1
            MeasureText f, CStr(face), natural = 1, cw
            fe = 1E+30
            For lim = first To last Step stp
                k = BreakLines(f, cw, lim, mShown, ends)
                e = 0
                For i = 0 To mShown - 1
                    If i < k And inkR(i) >= 0 Then
                        e = e + Abs(mTextLeft + ends(i) - inkR(i) - 1)
                    ElseIf i < k Or inkR(i) >= 0 Then
                        e = e + 1000
                    End If
                Next i
                If e < fe - 0.01 Then fe = e: fLim = lim
                If k = 1 Then Exit For                ' one line: the width makes no difference
            Next lim
            ' another font can end in the same place by chance, so the letters must look the same too
            look = 0
            If fe <= 5 * mDpi / 96 * mShown Then BreakLines f, cw, fLim, 1, ends: look = Likeness(f, CStr(face), cw)
            If look < LOOKS_SAME Then fe = fe + 100000
            If fe < best - 0.01 Then best = fe: bestFace = face: bestNatural = natural: bestLim = fLim: mLook = look
            If best <= 1.5 * mShown Then Exit For
        Next natural
        If best <= 1.5 * mShown Then Exit For
    Next face
    mFace = bestFace
    MeasureText f, bestFace, bestNatural = 1, cw
    mLines = BreakLines(f, cw, bestLim, 0, ends)
    mWidths = cw
    mError = best
    mMatches = (best <= 5 * mDpi / 96 * mShown)       ' includes that the letters look the same
    FindText = mMatches
End Function

Private Function Differs(ByVal c As Long) As Boolean
    c = c And &HFFFFFF
    Differs = Abs((c And 255) - (mBack And 255)) + Abs((c \ 256 And 255) - (mBack \ 256 And 255)) + Abs((c \ 65536 And 255) - (mBack \ 65536 And 255)) > 150
End Function

' How closely the first line, drawn in this font, follows Excel's picture of it (1 = the same).
Private Function Likeness(ByVal f As String, ByVal face As String, ByRef cw() As Double) As Double
    Dim scr As LongPtr, dc As LongPtr, bmp As LongPtr, old As LongPtr, font As LongPtr, oldFont As LongPtr, r As RECT, bi(0 To 10) As Long
    Dim px() As Long, a() As Double, b() As Double, w As Long, h As Long, x As Long, y As Long, i As Long, y0 As Long, d As Long, c As Double
    Dim sa As Double, sb As Double, saa As Double, sbb As Double, sab As Double, m As Long
    w = mBox.Right - 18 * mDpi \ 96 - mTextLeft: h = CLng(mPitch) - 4
    If w < 8 Or h < 6 Then Exit Function
    scr = GetDC(0): dc = CreateCompatibleDC(scr): bmp = CreateCompatibleBitmap(scr, w, h + 10): old = SelectObject(dc, bmp)
    r.Right = w: r.Bottom = h + 10
    Paint dc, r, vbWhite
    font = MakeFont(face, 1): oldFont = SelectObject(dc, font)
    SetBkMode dc, 1: SetTextColor dc, 0
    For i = 1 To Len(f)
        If mLineOf(i) > 0 Or mXOf(i) >= w Then Exit For
        If cw(i) > 0 Then TextOutW dc, CLng(mXOf(i)), 0, StrPtr(Mid$(f, i, 1)), 1
    Next i
    SelectObject dc, oldFont: DeleteObject font: SelectObject dc, old
    ReDim px(0 To w - 1, 0 To h + 9)
    bi(0) = 40: bi(1) = w: bi(2) = -(h + 10): bi(3) = 1 Or (32 * 65536)
    GetDIBits dc, bmp, 0, h + 10, px(0, 0), bi(0), 0
    DeleteObject bmp: DeleteDC dc: ReleaseDC 0, scr

    ReDim a(0 To w - 1): ReDim b(0 To w - 1)          ' the amount of ink in each column
    y0 = mBox.Top + 2 * mDpi \ 96 + 2
    For x = 0 To w - 1
        For y = y0 To y0 + h - 1
            If y < mBox.Bottom Then a(x) = a(x) + Abs(((mPix(mTextLeft + x, y) And &HFFFFFF) \ 256 And 255) - (mBack \ 256 And 255))
        Next y
        For y = 0 To h + 9
            b(x) = b(x) + 255 - ((px(x, y) And &HFFFFFF) \ 256 And 255)
        Next y
    Next x
    For d = -1 To 1
        sa = 0: sb = 0: saa = 0: sbb = 0: sab = 0: m = 0
        For x = 1 To w - 2
            sa = sa + a(x): sb = sb + b(x + d): saa = saa + a(x) * a(x): sbb = sbb + b(x + d) * b(x + d): sab = sab + a(x) * b(x + d): m = m + 1
        Next x
        c = (m * saa - sa * sa) * (m * sbb - sb * sb)
        If c > 0 Then
            c = (m * sab - sa * sb) / Sqr(c)
            If c > Likeness Then Likeness = c
        End If
    Next d
End Function

Private Function NormalFont() As String
    On Error Resume Next
    NormalFont = Application.StandardFont
    NormalFont = ActiveWorkbook.Styles("Normal").Font.Name
End Function

' The width of each character, either as Windows rounds it at this size or in exact proportion.
Private Sub MeasureText(ByVal f As String, ByVal face As String, ByVal natural As Boolean, ByRef cw() As Double)
    Dim dc As LongPtr, font As LongPtr, old As LongPtr, i As Long, c As Long, sz As POINTAPI, known(0 To 255) As Double, s As String, k As Double
    dc = CreateCompatibleDC(0)
    font = MakeFont(face, IIf(natural, 40, 1))
    old = SelectObject(dc, font)
    k = IIf(natural, 1 / 40, 1)
    ReDim cw(1 To Len(f))
    For i = 1 To Len(f)
        s = Mid$(f, i, 1): c = AscW(s) And &HFFFF&
        If c = 9 Then s = " "
        If c = 10 Or c = 13 Then
            cw(i) = 0
        ElseIf c < 256 Then
            If known(c) = 0 Then GetTextExtentPoint32W dc, StrPtr(s), 1, sz: known(c) = sz.X * k
            cw(i) = known(c)
        Else
            GetTextExtentPoint32W dc, StrPtr(s), 1, sz: cw(i) = sz.X * k
        End If
    Next i
    SelectObject dc, old: DeleteObject font: DeleteDC dc
End Sub

Private Function MakeFont(ByVal face As String, ByVal times As Long) As LongPtr
    Dim size As Double
    size = Application.StandardFontSize
    If size < 6 Or size > 30 Then size = 11
    MakeFont = CreateFontW(-CLng(size * mDpi / 72 * times), 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, StrPtr(face))
End Function

' Breaks the formula into lines as wide as lim. Stops after maxLines when that is not 0.
' Fills mLineOf and mXOf (position of each character) and ends (right edge of each line). Returns the number of lines.
Private Function BreakLines(ByVal f As String, ByRef cw() As Double, ByVal lim As Double, ByVal maxLines As Long, ByRef ends() As Double) As Long
    Dim i As Long, k As Long, n As Long, x As Double, line As Long, brk As Long, c As String
    n = Len(f)
    ReDim mLineOf(1 To n): ReDim mXOf(1 To n): ReDim ends(0 To 31)
    For i = 1 To n
        c = Mid$(f, i, 1)
        If x + cw(i) > lim And x > 0 And c <> " " Then
            If brk > 0 And brk < i - 1 Then           ' move the unfinished word down
                line = line + 1: x = 0
                For k = brk + 1 To i - 1
                    mLineOf(k) = line: mXOf(k) = x: x = x + cw(k)
                Next k
                If line <= 31 Then ends(line - 1) = InkEnd(f, cw, brk)
            Else
                If line <= 31 Then ends(line) = InkEnd(f, cw, i - 1)
                line = line + 1: x = 0
            End If
            brk = 0
        End If
        If maxLines > 0 And line >= maxLines Then BreakLines = maxLines + 1: Exit Function
        mLineOf(i) = line: mXOf(i) = x: x = x + cw(i)
        If c = vbLf Then
            If line <= 31 Then ends(line) = InkEnd(f, cw, i)
            line = line + 1: x = 0: brk = 0
        ElseIf InStr(",()+-*/&=<> " & mListSep, c) > 0 Then
            brk = i
        End If
    Next i
    If line <= 31 Then ends(line) = InkEnd(f, cw, n)
    BreakLines = line + 1
End Function

' The right edge of the text up to character i, not counting spaces at the end of the line.
Private Function InkEnd(ByVal f As String, ByRef cw() As Double, ByVal i As Long) As Double
    Dim line As Long
    line = mLineOf(i)
    Do While i > 1
        If AscW(Mid$(f, i, 1)) > 32 Then Exit Do
        If mLineOf(i - 1) <> line Then Exit Do
        i = i - 1
    Loop
    InkEnd = mXOf(i) + cw(i)
End Function

' parts: "start,length;start,length"
Public Sub OV_ShowFormula(ByVal f As String, ByVal parts As String)
    Dim p As Variant, q() As String, hi() As Boolean, i As Long, k As Long, n As Long, firstHit As Long, top As Long, seen As Boolean
    Dim scr As LongPtr, dc As LongPtr, bmp As LongPtr, old As LongPtr, w As Long, h As Long, r As RECT, slot As Double
    If Len(parts) = 0 Then OV_HideFormula: Exit Sub
    OV_Prepare f
    If mShotDC = 0 Then Exit Sub
    n = Len(f): firstHit = -1
    ReDim hi(1 To n)
    For Each p In Split(parts, ";")
        q = Split(p, ",")
        For i = CLng(q(0)) To CLng(q(0)) + CLng(q(1)) - 1
            If i <= n Then hi(i) = True
        Next i
        k = mLineOf(CLng(q(0)))
        If firstHit < 0 Then firstHit = k
    Next p
    seen = mMatches And firstHit < mShown
    If Not seen Then
        top = firstHit - IIf(mShown > 1, 1, 0)
        If top > mLines - mShown Then top = mLines - mShown
        If top < 0 Then top = 0
    End If

    w = mBox.Right - mBox.Left: h = mBox.Bottom - mBox.Top
    scr = GetDC(0)
    dc = CreateCompatibleDC(scr)
    bmp = CreateCompatibleBitmap(scr, w, h)
    old = SelectObject(dc, bmp)
    BitBlt dc, 0, 0, w, h, mShotDC, mBox.Left, mBox.Top, &HCC0020
    If Not seen Then
        r.Top = 1: r.Bottom = h - 1: r.Left = 2: r.Right = w - 18 * mDpi \ 96
        Paint dc, r, BackColor()
    End If

    i = 1
    Do While i <= n
        If hi(i) And mLineOf(i) >= top And mLineOf(i) < top + mShown Then
            k = i                                      ' one box for each unbroken run on a line
            Do While k < n
                If Not hi(k + 1) Or mLineOf(k + 1) <> mLineOf(i) Then Exit Do
                k = k + 1
            Loop
            slot = 2 * mDpi / 96 + (mLineOf(i) - top) * mPitch
            r.Left = CLng(mTextLeft - mBox.Left + mXOf(i)): r.Right = CLng(mTextLeft - mBox.Left + mXOf(k) + mWidths(k))
            r.Top = CLng(slot) + 1: r.Bottom = CLng(slot + mPitch) - 1
            If seen Then Tint dc, r Else Paint dc, r, OV_Fill()
            i = k
        End If
        i = i + 1
    Loop
    If Not seen Then WriteLines dc, f, hi, top

    If mBar = 0 Then mBar = NewWindow()
    ' only the text area: the rounded border and the arrow on the right stay Excel's own
    w = w - EDGE_X - 18 * mDpi \ 96: h = h - 2 * EDGE_Y
    If mBar <> 0 Then PutImage mBar, mBarRect.Left + mBox.Left + EDGE_X, mBarRect.Top + mBox.Top + EDGE_Y, w, h, dc, EDGE_X, EDGE_Y, 4
    SelectObject dc, old
    If mKeep Then KeepDrawing dc, bmp, w, h
    DeleteObject bmp: DeleteDC dc
    ReleaseDC 0, scr
End Sub

Private Function BackColor() As Long                   ' picture colours are stored blue first
    BackColor = RGB(mBack \ 65536 And 255, mBack \ 256 And 255, mBack And 255)
End Function

Private Function IsDark() As Boolean
    IsDark = (mBack And 255) + (mBack \ 256 And 255) + (mBack \ 65536 And 255) < 380
End Function

' Orange behind Excel's own text. In a dark theme the text is light, so it gets a see-through layer instead.
Private Sub Tint(ByVal dc As LongPtr, ByRef r As RECT)
    Dim b As LongPtr, bmp As LongPtr, old As LongPtr, full As RECT, w As Long, h As Long
    w = r.Right - r.Left: h = r.Bottom - r.Top
    If w < 1 Or h < 1 Then Exit Sub
    b = CreateCompatibleDC(dc)
    bmp = CreateCompatibleBitmap(dc, w, h)
    old = SelectObject(b, bmp)
    full.Right = w: full.Bottom = h
    Paint b, full, OV_Fill()
    If IsDark() Then
        GdiAlphaBlend dc, r.Left, r.Top, w, h, b, 0, 0, w, h, &H600000
    Else
        BitBlt dc, r.Left, r.Top, w, h, b, 0, 0, &H8800C6
    End If
    SelectObject b, old: DeleteObject bmp: DeleteDC b
End Sub

Private Sub WriteLines(ByVal dc As LongPtr, ByVal f As String, ByRef hi() As Boolean, ByVal top As Long)
    Dim font As LongPtr, old As LongPtr, sz As POINTAPI, i As Long, c As String, dy As Double
    font = MakeFont(mFace, 1)
    old = SelectObject(dc, font)
    SetBkMode dc, 1
    GetTextExtentPoint32W dc, StrPtr("Ag"), 2, sz
    dy = 2 * mDpi / 96 + (mPitch - sz.Y) / 2
    For i = 1 To Len(f)
        If mLineOf(i) >= top + mShown Then Exit For
        If mLineOf(i) >= top And mWidths(i) > 0 Then
            c = Mid$(f, i, 1)
            If AscW(c) = 9 Then c = " "
            SetTextColor dc, IIf(hi(i) Or Not IsDark(), RGB(36, 36, 36), vbWhite)
            TextOutW dc, CLng(mTextLeft - mBox.Left + mXOf(i)), CLng(dy + (mLineOf(i) - top) * mPitch), StrPtr(c), 1
        End If
    Next i
    SelectObject dc, old: DeleteObject font
End Sub

' For the tests: a copy of what was drawn over the bar, with its position in the first row.
Public Sub OV_Test_Keep()
    mKeep = True
End Sub

Private Sub KeepDrawing(ByVal dc As LongPtr, ByVal bmp As LongPtr, ByVal w As Long, ByVal h As Long)
    Dim bi(0 To 10) As Long, all() As Long, fw As Long, fh As Long, x As Long, y As Long
    fw = mBox.Right - mBox.Left: fh = mBox.Bottom - mBox.Top
    ReDim all(0 To fw - 1, 0 To fh - 1)
    ReDim mDrawing(0 To w - 1, 0 To h - 1)
    bi(0) = 40: bi(1) = fw: bi(2) = -fh: bi(3) = 1 Or (32 * 65536)
    GetDIBits dc, bmp, 0, fh, all(0, 0), bi(0), 0
    For x = 0 To w - 1
        For y = 0 To h - 1
            mDrawing(x, y) = all(x + EDGE_X, y + EDGE_Y)
        Next y
    Next x
End Sub

Public Function OV_Test_Drawing() As Variant
    If mKeep Then OV_Test_Drawing = mDrawing
End Function

' For the tests: how the last formula was matched.
Public Function OV_Test_Bar() As String
    If mShotDC = 0 Then OV_Test_Bar = "no picture": Exit Function
    OV_Test_Bar = IIf(mMatches, "match", "no match") & ", " & mFace & ", " & mLines & " lines" & ", box " & mBox.Left & "," & mBox.Top & "," & mBox.Right & "," & mBox.Bottom & " of " & UBound(mPix, 1) + 1 & "x" & UBound(mPix, 2) + 1 & ", text at " & mTextLeft & ", error " & Format$(mError, "0.0") & ", ink" & mInk & ", looks " & Format$(mLook, "0.00") & ", dpi " & mDpi
End Function
