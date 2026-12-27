Attribute VB_Name = "modPanel"
Option Explicit
' Draws the list of links as one picture: a box for each function, with its arguments inside.

Public Const LINE_FUNCTION As Long = 1
Public Const LINE_LINK As Long = 2
Public Const LINE_END As Long = 3
Public Const MARK_FORMULA As Long = 1, MARK_TYPED As Long = 2, MARK_ERROR As Long = 3      ' 0: nothing to say

Public Type TLine
    Kind As Long
    Level As Long          ' 0 outside every function
    Name As String         ' function or argument
    Place As String        ' the cell, or the remark after a function name
    Shown As String        ' its value, or how many cells
    Used As Boolean
    IsOutput As Boolean    ' not in the formula itself: a cell the function picked or used
    Mark As Long           ' what the cell holds, one of the marks below
End Type
Private Type PICTDESC
    Size As Long
    Kind As Long
    Bitmap As LongPtr
    Palette As LongPtr
End Type
Private Type GUID
    D1 As Long
    D2 As Integer
    D3 As Integer
    D4(0 To 7) As Byte
End Type
Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function FillRect Lib "user32" (ByVal dc As LongPtr, r As RECT, ByVal brush As LongPtr) As Long
Private Declare PtrSafe Function DrawTextW Lib "user32" (ByVal dc As LongPtr, ByVal s As LongPtr, ByVal n As Long, r As RECT, ByVal flags As Long) As Long
Private Declare PtrSafe Function CreateCompatibleDC Lib "gdi32" (ByVal dc As LongPtr) As LongPtr
Private Declare PtrSafe Function CreateCompatibleBitmap Lib "gdi32" (ByVal dc As LongPtr, ByVal w As Long, ByVal h As Long) As LongPtr
Private Declare PtrSafe Function CreateSolidBrush Lib "gdi32" (ByVal color As Long) As LongPtr
Private Declare PtrSafe Function CreatePen Lib "gdi32" (ByVal style As Long, ByVal w As Long, ByVal color As Long) As LongPtr
Private Declare PtrSafe Function CreateFontW Lib "gdi32" (ByVal h As Long, ByVal w As Long, ByVal esc As Long, ByVal ori As Long, ByVal weight As Long, ByVal ital As Long, ByVal under As Long, ByVal strike As Long, ByVal cs As Long, ByVal op As Long, ByVal cp As Long, ByVal q As Long, ByVal pf As Long, ByVal face As LongPtr) As LongPtr
Private Declare PtrSafe Function RoundRect Lib "gdi32" (ByVal dc As LongPtr, ByVal l As Long, ByVal t As Long, ByVal r As Long, ByVal b As Long, ByVal w As Long, ByVal h As Long) As Long
Private Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal dc As LongPtr, ByVal obj As LongPtr) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal obj As LongPtr) As Long
Private Declare PtrSafe Function DeleteDC Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function SetTextColor Lib "gdi32" (ByVal dc As LongPtr, ByVal color As Long) As Long
Private Declare PtrSafe Function SetBkMode Lib "gdi32" (ByVal dc As LongPtr, ByVal mode As Long) As Long
Private Declare PtrSafe Function GetTextExtentPoint32W Lib "gdi32" (ByVal dc As LongPtr, ByVal s As LongPtr, ByVal n As Long, sz As POINTAPI) As Long
Private Declare PtrSafe Function CreateRoundRectRgn Lib "gdi32" (ByVal l As Long, ByVal t As Long, ByVal r As Long, ByVal b As Long, ByVal w As Long, ByVal h As Long) As LongPtr
Private Declare PtrSafe Function SetWindowRgn Lib "user32" (ByVal hwnd As LongPtr, ByVal rgn As LongPtr, ByVal redraw As Long) As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, r As RECT) As Long
Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As LongPtr, ByVal attr As Long, value As Long, ByVal size As Long) As Long
Private Declare PtrSafe Function OleCreatePictureIndirect Lib "oleaut32" (pd As PICTDESC, id As GUID, ByVal own As Long, pic As IPicture) As Long

Private Const PAD As Long = 6, ROW_HIGH As Long = 22, FOOT As Long = 25, INSIDE As Long = 9
Private Const DEEPEST As Long = 6              ' further levels are not indented more

Private mL() As TLine, mN As Long, mDpi As Long
Private mY() As Long, mBottom() As Long        ' top of each line; bottom of each box
Private mRow() As Long, mRows As Long          ' line number of each link
Private mNameW As Long
Private mMarkW As Long                         ' room for the marks, 0 when no line has one
Private mLegend As String                      ' what the marks in this list mean
Private mCorners As Long                       ' for the tests: how the last corners were made

Public Function PN_Px(ByVal v As Long) As Long
    PN_Px = CLng(v * mDpi / 96)
End Function

' Works out where everything goes. Gives the width and height in pixels, without the last line with the keys.
Public Sub PN_Layout(ByRef lines() As TLine, ByVal n As Long, ByVal dpi As Long, ByRef w As Long, ByRef h As Long)
    Dim i As Long, y As Long, dc As LongPtr, fBody As LongPtr, fHead As LongPtr, fSmall As LongPtr, fCell As LongPtr, old As LongPtr
    Dim stack() As Long, depth As Long, need As Long, x As Long, has(0 To 3) As Boolean
    mL = lines: mN = n: mDpi = dpi: mRows = 0: mNameW = 0: mMarkW = 0: mLegend = ""
    ReDim mY(1 To n): ReDim mBottom(1 To n): ReDim mRow(1 To n): ReDim stack(0 To n)
    dc = CreateCompatibleDC(0)
    fBody = Face(13, 400): fHead = Face(13, 600): fSmall = Face(11, 400): fCell = CellFace()
    old = SelectObject(dc, fBody)
    For i = 1 To n
        mL(i).Place = Replace(mL(i).Place, "  >  ", "  " & ChrW(&H2192) & "  ")     ' > would look like "greater than"
        If mL(i).Kind = LINE_LINK And Len(mL(i).Name) > 0 Then
            x = Wide(dc, mL(i).Name)
            If x > mNameW Then mNameW = x
        End If
        has(mL(i).Mark) = True
    Next i
    For i = MARK_FORMULA To MARK_ERROR
        If has(i) Then
            mMarkW = PN_Px(22)
            mLegend = mLegend & MarkSign(i) & " " & Choose(i, "formula", "typed", "error") & "   "
        End If
    Next i
    w = PN_Px(230)
    y = PN_Px(PAD)
    For i = 1 To n
        x = BoxLeft(mL(i).Level) + PN_Px(INSIDE)
        need = 0
        Select Case mL(i).Kind
            Case LINE_FUNCTION
                y = y + PN_Px(3)
                depth = depth + 1: stack(depth) = i
                mY(i) = y
                y = y + PN_Px(ROW_HIGH + 2)
                SelectObject dc, fHead: need = Wide(dc, mL(i).Name)
                SelectObject dc, fSmall: need = need + PN_Px(8) + Wide(dc, mL(i).Place)
                SelectObject dc, fBody
            Case LINE_LINK
                mRows = mRows + 1: mRow(mRows) = i
                mY(i) = y
                y = y + PN_Px(ROW_HIGH)
                If IsCell(i) Then SelectObject dc, fHead
                need = Wide(dc, mL(i).Shown) + PN_Px(24) + mMarkW
                If IsCell(i) Then SelectObject dc, fCell
                need = need + Wide(dc, mL(i).Place)
                SelectObject dc, fBody
                If Len(mL(i).Name) > 0 Then need = need + mNameW + PN_Px(12)
            Case LINE_END
                y = y + PN_Px(4)
                If depth > 0 Then mBottom(stack(depth)) = y: depth = depth - 1
                y = y + PN_Px(3)
        End Select
        If need > 0 Then need = need + x + PN_Px(INSIDE) + BoxInset(mL(i).Level)
        If need > w Then w = need
    Next i
    SelectObject dc, fSmall                                 ' the last line, with room for how many links are out of view
    need = Wide(dc, LastLine()) + PN_Px(2 * (PAD + INSIDE) + IIf(mRows > 10, 100, 0))
    If need > w Then w = need
    If w > PN_Px(760) Then w = PN_Px(760)
    h = y + PN_Px(2)
    SelectObject dc, old
    DeleteObject fBody: DeleteObject fHead: DeleteObject fSmall: DeleteObject fCell
    DeleteDC dc
End Sub

Private Function LastLine() As String
    LastLine = mLegend & IIf(Len(mLegend) > 0, "   ", "") & "Enter: go    Esc: close"
End Function

Private Function MarkSign(ByVal mark As Long) As String
    MarkSign = Choose(mark, ChrW(&H192) & "x", "#", "!")
End Function

Public Function PN_FootHeight() As Long
    PN_FootHeight = PN_Px(FOOT)
End Function

Public Sub PN_Forget()
    Erase mL, mY, mBottom, mRow
    mN = 0: mRows = 0
End Sub

' The link at this height in the list, 0 for none.
Public Function PN_RowAt(ByVal y As Long) As Long
    Dim lo As Long, hi As Long, k As Long
    lo = 1: hi = mRows
    Do While lo <= hi
        k = (lo + hi) \ 2
        If y < mY(mRow(k)) Then
            hi = k - 1
        ElseIf y >= mY(mRow(k)) + PN_Px(ROW_HIGH) Then
            lo = k + 1
        Else
            PN_RowAt = k
            Exit Function
        End If
    Loop
End Function

' How far down the list must start so that this link shows whole.
Public Function PN_TopFor(ByVal k As Long, ByVal top As Long, ByVal view As Long, ByVal total As Long) As Long
    Dim y As Long, keep As Long
    y = mY(mRow(k)): keep = PN_Px(ROW_HIGH + 8)            ' with a little of what is next to it
    PN_TopFor = top
    If y - keep < top Then PN_TopFor = y - keep
    If y + PN_Px(ROW_HIGH) + PN_Px(10) > top + view Then PN_TopFor = y + PN_Px(ROW_HIGH) + PN_Px(10) - view
    If k = 1 Then PN_TopFor = 0
    If PN_TopFor > total - view Then PN_TopFor = total - view
    If PN_TopFor < 0 Then PN_TopFor = 0
End Function

' Links hidden above and below the visible part.
Public Sub PN_Hidden(ByVal top As Long, ByVal view As Long, ByRef above As Long, ByRef below As Long)
    Dim k As Long
    above = 0: below = 0
    For k = 1 To mRows
        If mY(mRow(k)) + PN_Px(ROW_HIGH) \ 2 < top Then above = above + 1
        If mY(mRow(k)) + PN_Px(ROW_HIGH) \ 2 > top + view Then below = below + 1
    Next k
End Sub

Public Function PN_Picture(ByVal w As Long, ByVal view As Long, ByVal top As Long, ByVal sel As Long) As IPicture
    Dim scr As LongPtr, dc As LongPtr, bmp As LongPtr, old As LongPtr, fBody As LongPtr, fHead As LongPtr, fSmall As LongPtr, fCell As LongPtr
    Dim r As RECT, i As Long, y As Long, x As Long, l As Long, rt As Long, above As Long, below As Long, s As String
    Dim pd As PICTDESC, id As GUID, vw As Long, ink As Long
    scr = GetDC(0)
    dc = CreateCompatibleDC(scr)
    bmp = CreateCompatibleBitmap(scr, w, view + PN_Px(FOOT))
    ReleaseDC 0, scr
    old = SelectObject(dc, bmp)
    fBody = Face(13, 400): fHead = Face(13, 600): fSmall = Face(11, 400): fCell = CellFace()
    SetBkMode dc, 1
    r.Right = w: r.Bottom = view + PN_Px(FOOT)
    Fill dc, r, PN_Grey()

    For i = 1 To mN                                         ' the boxes, outer ones first
        If mL(i).Kind = LINE_FUNCTION Then
            If mBottom(i) >= top And mY(i) <= top + view Then
                Box dc, BoxLeft(mL(i).Level), mY(i) - top, w - BoxInset(mL(i).Level), mBottom(i) - top, 6, _
                    IIf(mL(i).Level Mod 2 = 1, vbWhite, RGB(247, 248, 249)), RGB(208, 212, 217)
            End If
        End If
    Next i
    For i = 1 To mN
        y = mY(i) - top
        If mL(i).Kind <> LINE_END And y > -PN_Px(ROW_HIGH + 4) And y < view Then
            l = BoxLeft(mL(i).Level): rt = w - BoxInset(mL(i).Level)
            x = l + PN_Px(INSIDE)
            If mL(i).Kind = LINE_FUNCTION Then
                y = y + PN_Px(2)
                SelectObject dc, fHead
                Say dc, mL(i).Name, x, y, rt - PN_Px(INSIDE), IIf(mL(i).Used, Dark(), Faint()), False
                x = x + Wide(dc, mL(i).Name) + PN_Px(8)
                SelectObject dc, fSmall
                Say dc, mL(i).Place, x, y + PN_Px(1), rt - PN_Px(INSIDE), IIf(mL(i).Used, Soft(), Faint()), False
            Else
                If sel > 0 Then If mRow(sel) = i Then Box dc, l + PN_Px(3), y, rt - PN_Px(3), y + PN_Px(ROW_HIGH), 4, OV_Fill(), OV_Fill()
                ink = IIf(mL(i).Used, IIf(mL(i).Mark = MARK_ERROR, Red(), Dark()), Faint())
                SelectObject dc, IIf(IsCell(i) And mL(i).Used, fHead, fBody)      ' values are bold
                vw = Wide(dc, mL(i).Shown)
                Say dc, mL(i).Shown, rt - PN_Px(INSIDE) - vw, y, rt - PN_Px(INSIDE), ink, True
                SelectObject dc, fBody
                If mL(i).Mark > 0 Then
                    s = MarkSign(mL(i).Mark)
                    If mL(i).Mark = MARK_ERROR And mL(i).Used Then SelectObject dc, fHead
                    Say dc, s, x + (PN_Px(14) - Wide(dc, s)) \ 2, y, x + mMarkW, IIf(mL(i).Used, IIf(mL(i).Mark = MARK_ERROR, Red(), Soft()), Faint()), False
                    SelectObject dc, fBody
                End If
                x = x + mMarkW
                ink = IIf(mL(i).Used, Dark(), Faint())
                If Len(mL(i).Name) > 0 Then
                    Say dc, mL(i).Name, x, y, x + mNameW + 1, IIf(mL(i).IsOutput, RGB(168, 80, 8), IIf(mL(i).Used, Soft(), Faint())), False
                    x = x + mNameW + PN_Px(12)
                End If
                If IsCell(i) Then
                    SelectObject dc, fCell
                    If mL(i).Used Then ink = Blue()
                End If
                Say dc, mL(i).Place, x, y, rt - PN_Px(INSIDE) - vw - PN_Px(12), ink, False
            End If
        End If
    Next i

    r.Top = view
    Fill dc, r, PN_Grey()
    SelectObject dc, fSmall
    PN_Hidden top, view, above, below
    y = view + PN_Px(1): s = ""
    Say dc, LastLine(), PN_Px(PAD + INSIDE), y, w, Soft(), False
    If above > 0 Then s = ChrW(&H25B2) & " " & above & "   "
    If below > 0 Then s = s & ChrW(&H25BC) & " " & below & " more"
    If Len(s) > 0 Then Say dc, s, 0, y, w - PN_Px(PAD + INSIDE), Dark(), True
    Frame dc, w, view + PN_Px(FOOT)

    SelectObject dc, old
    DeleteObject fBody: DeleteObject fHead: DeleteObject fSmall: DeleteObject fCell
    DeleteDC dc
    pd.Size = LenB(pd): pd.Kind = 1: pd.Bitmap = bmp
    id.D1 = &H7BF80980: id.D2 = &HBF32: id.D3 = &H101A
    id.D4(0) = &H8B: id.D4(1) = &HBB: id.D4(3) = &HAA: id.D4(5) = &H30: id.D4(6) = &HC: id.D4(7) = &HAB
    If OleCreatePictureIndirect(pd, id, 1, PN_Picture) <> 0 Then DeleteObject bmp
End Function

' Rounded corners: Windows 11 draws smooth ones itself, older versions get them cut out.
Public Sub PN_RoundWindow(ByVal hwnd As LongPtr, ByVal small As Boolean)
    Dim v As Long, r As RECT, d As Long
    v = IIf(small, 3, 2)
    mCorners = 1
    On Error Resume Next
    v = DwmSetWindowAttribute(hwnd, 33, v, 4)
    If Err.Number <> 0 Then v = -1
    If v <> 0 Then
        GetWindowRect hwnd, r
        d = IIf(small, 8, 16) * OV_Dpi(hwnd) \ 96
        mCorners = 2
        SetWindowRgn hwnd, CreateRoundRectRgn(0, 0, r.Right - r.Left + 1, r.Bottom - r.Top + 1, d, d), 1
    Else
        d = RGB(190, 194, 200)
        DwmSetWindowAttribute hwnd, 34, d, 4
    End If
End Sub

Public Function PN_Test_Corners() As Long
    PN_Test_Corners = mCorners
End Function

' ---------- drawing ----------

Public Function PN_Grey() As Long
    PN_Grey = RGB(241, 242, 244)
End Function
Private Function Dark() As Long
    Dark = RGB(36, 36, 36)
End Function
Private Function Soft() As Long
    Soft = RGB(91, 95, 102)
End Function
Private Function Faint() As Long               ' for what the formula did not use
    Faint = RGB(116, 119, 125)
End Function

Private Function Red() As Long                 ' for errors
    Red = RGB(163, 45, 45)
End Function

Private Function BoxLeft(ByVal level As Long) As Long
    If level > DEEPEST Then level = DEEPEST
    BoxLeft = PN_Px(PAD + IIf(level > 1, 8 * (level - 1), 0))
End Function

Private Function BoxInset(ByVal level As Long) As Long
    If level > DEEPEST Then level = DEEPEST
    BoxInset = PN_Px(PAD + IIf(level > 1, 6 * (level - 1), 0))
End Function

Private Function Blue() As Long                ' for cells, in the font of the formula bar
    Blue = RGB(26, 84, 150)
End Function
Private Function IsCell(ByVal i As Long) As Boolean     ' every link but the line that goes back
    IsCell = Not (i = mN And mL(i).Place = "Back")
End Function
Private Function CellFace() As LongPtr
    CellFace = CreateFontW(-PN_Px(13), 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, StrPtr("Consolas"))
End Function

Private Function Face(ByVal px As Long, ByVal weight As Long) As LongPtr
    Face = CreateFontW(-PN_Px(px), 0, 0, 0, weight, 0, 0, 0, 1, 0, 0, 5, 0, StrPtr("Segoe UI"))
End Function

Private Function Wide(ByVal dc As LongPtr, ByVal s As String) As Long
    Dim sz As POINTAPI
    If Len(s) = 0 Then Exit Function
    GetTextExtentPoint32W dc, StrPtr(s), Len(s), sz
    Wide = sz.X
End Function

Private Sub Say(ByVal dc As LongPtr, ByVal s As String, ByVal x As Long, ByVal y As Long, ByVal xEnd As Long, ByVal color As Long, ByVal toRight As Boolean)
    Dim r As RECT
    If Len(s) = 0 Or xEnd <= x Then Exit Sub
    r.Left = x: r.Right = xEnd: r.Top = y: r.Bottom = y + PN_Px(ROW_HIGH)
    SetTextColor dc, color
    ' one line, centred in height, no & shortcuts, dots at the end when it doesn't fit
    DrawTextW dc, StrPtr(s), Len(s), r, &H20 Or &H4 Or &H800 Or &H8000& Or IIf(toRight, 2, 0)
End Sub

Private Sub Fill(ByVal dc As LongPtr, ByRef r As RECT, ByVal color As Long)
    Dim b As LongPtr
    b = CreateSolidBrush(color)
    FillRect dc, r, b
    DeleteObject b
End Sub

Private Sub Box(ByVal dc As LongPtr, ByVal l As Long, ByVal t As Long, ByVal r As Long, ByVal b As Long, ByVal radius As Long, ByVal inside As Long, ByVal edge As Long)
    Dim brush As LongPtr, pen As LongPtr, oldB As LongPtr, oldP As LongPtr
    brush = CreateSolidBrush(inside): pen = CreatePen(0, 1, edge)
    oldB = SelectObject(dc, brush): oldP = SelectObject(dc, pen)
    RoundRect dc, l, t, r, b, PN_Px(radius * 2), PN_Px(radius * 2)
    SelectObject dc, oldB: SelectObject dc, oldP
    DeleteObject brush: DeleteObject pen
End Sub

' The thin edge around the whole list.
Private Sub Frame(ByVal dc As LongPtr, ByVal w As Long, ByVal h As Long)
    Dim r As RECT, c As Long
    c = RGB(190, 194, 200)
    r.Right = w: r.Bottom = 1: Fill dc, r, c
    r.Top = h - 1: r.Bottom = h: Fill dc, r, c
    r.Top = 0: r.Right = 1: Fill dc, r, c
    r.Left = w - 1: r.Right = w: Fill dc, r, c
End Sub
