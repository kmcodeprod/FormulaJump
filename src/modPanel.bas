Attribute VB_Name = "modPanel"
Option Explicit
' Draws the list of links as one picture: a box for each function, with its arguments inside.

Public Const LINE_FUNCTION As Long = 1
Public Const LINE_LINK As Long = 2
Public Const LINE_END As Long = 3
Public Const LINE_PART As Long = 4             ' a typed argument, such as 0 or "East": a row that leads nowhere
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
    Total As String        ' what a function gives
    IsBad As Boolean       ' it gives an error
    Sign As String         ' what stands between this and the line above, such as +
    Owner As Long          ' the outer box or loose row it belongs to, to light up its part of the sum
    Func As Long           ' the function's number while the formula is read
    Pos As Long            ' first and last position in the formula, 0 for a cell a function picked
    Fin As Long
    Places As String       ' every position, when the formula has the same link twice
    Arg As Long            ' which argument of its function it is, or sits in
    Link As Long           ' its number among the links, 0 for none
    After As String        ' what stands after it in the same argument, such as x 2
    Blue As String         ' where the cells are in Place: "start,length;". Empty: all of it
    One As Boolean         ' a single cell that is the only link of its argument
    Whole As Boolean       ' the row shows its whole argument, and what that gives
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
Private Const SIGN_HIGH As Long = 20
Private Const SUM_LINES As Long = 3            ' a sum that needs more lines is not shown
Private Const SUM_WIDE As Long = 420           ' the list may grow this wide for it
Private Const DEEPEST As Long = 6              ' further levels are not indented more

Private mL() As TLine, mN As Long, mDpi As Long
Private mY() As Long, mBottom() As Long        ' top of each line; bottom of each box
Private mRow() As Long, mRows As Long          ' line number of each link
Private mNameW As Long
Private mMarkW As Long                         ' room for the marks, 0 when no line has one
Private mLegend As String                      ' what the marks in this list mean
Private mSignY() As Long, mAfterY() As Long
Private mPX() As Long, mPLine() As Long        ' where each part of the sum goes
Private mSumLines As Long, mResX As Long       ' 0 lines: no sum
Private mCorners As Long                       ' for the tests: how the last corners were made

Public Function PN_Px(ByVal v As Long) As Long
    PN_Px = CLng(v * mDpi / 96)
End Function

' Works out where everything goes. Gives the width and height in pixels, without the last line with the keys.
Public Sub PN_Layout(ByRef lines() As TLine, ByVal n As Long, ByVal dpi As Long, ByRef w As Long, ByRef h As Long)
    Dim i As Long, y As Long, dc As LongPtr, fBody As LongPtr, fHead As LongPtr, fSmall As LongPtr, fCell As LongPtr, old As LongPtr
    Dim stack() As Long, depth As Long, need As Long, x As Long, has(0 To 3) As Boolean
    mL = lines: mN = n: mDpi = dpi: mRows = 0: mNameW = 0: mMarkW = 0: mLegend = "": mSumLines = 0
    ReDim mY(1 To n): ReDim mBottom(1 To n): ReDim mRow(1 To n): ReDim mSignY(1 To n): ReDim mAfterY(1 To n): ReDim stack(0 To n)
    dc = CreateCompatibleDC(0)
    fBody = Face(13, 400): fHead = Face(13, 600): fSmall = Face(11, 400): fCell = CellFace()
    old = SelectObject(dc, fBody)
    For i = 1 To n
        mL(i).Place = Replace(mL(i).Place, "  >  ", "  " & ChrW(&H2192) & "  ")     ' > would look like "greater than"
        If (mL(i).Kind = LINE_LINK Or mL(i).Kind = LINE_PART) And Len(mL(i).Name) > 0 Then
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
        If Len(mL(i).Sign) > 0 Then mSignY(i) = y: y = y + PN_Px(SIGN_HIGH + IIf(mL(i).Kind = LINE_LINK, 3, 0))
        Select Case mL(i).Kind
            Case LINE_FUNCTION
                y = y + PN_Px(3)
                depth = depth + 1: stack(depth) = i
                mY(i) = y
                y = y + PN_Px(ROW_HIGH + 2)
                SelectObject dc, fHead: need = Wide(dc, mL(i).Name)
                If Len(mL(i).Total) > 0 Then need = need + PN_Px(16) + Wide(dc, mL(i).Total)
                SelectObject dc, fSmall: need = need + PN_Px(8) + Wide(dc, mL(i).Place)
                SelectObject dc, fBody
            Case LINE_LINK, LINE_PART
                If mL(i).Kind = LINE_LINK Then mRows = mRows + 1: mRow(mRows) = i
                mY(i) = y
                y = y + PN_Px(ROW_HIGH)
                If IsCell(i) Then SelectObject dc, fHead
                need = Wide(dc, mL(i).Shown) + PN_Px(24) + mMarkW
                If IsCell(i) Then SelectObject dc, fCell
                need = need + Wide(dc, mL(i).Place)
                SelectObject dc, fBody
                If Len(mL(i).Name) > 0 Then need = need + mNameW + PN_Px(12)
                If Len(mL(i).After) > 0 Then mAfterY(i) = y + PN_Px(2): y = y + PN_Px(SIGN_HIGH + 3)
            Case LINE_END
                y = y + PN_Px(4)
                If depth > 0 Then mBottom(stack(depth)) = y: depth = depth - 1
                y = y + PN_Px(3)
                If Len(mL(i).After) > 0 Then mAfterY(i) = y: y = y + PN_Px(SIGN_HIGH + 2)
        End Select
        If need > 0 Then need = need + x + PN_Px(INSIDE) + BoxInset(mL(i).Level)
        If need > w Then w = need
    Next i
    SelectObject dc, fHead                                  ' the signs, with what is typed next to them
    For i = 1 To n
        need = Wide(dc, mL(i).Sign)
        If Wide(dc, mL(i).After) > need Then need = Wide(dc, mL(i).After)
        If need > 0 Then need = need + PN_Px(14 + 2 * (PAD + INSIDE))
        If need > w Then w = need
    Next i
    SelectObject dc, fSmall                                 ' the last line, with room for how many links are out of view
    need = Wide(dc, LastLine()) + PN_Px(2 * (PAD + INSIDE) + IIf(mRows > 10, 100, 0))
    If need > w Then w = need
    If w > PN_Px(760) Then w = PN_Px(760)
    SelectObject dc, fHead
    PlaceSum dc, w
    h = y + PN_Px(2)
    SelectObject dc, old
    DeleteObject fBody: DeleteObject fHead: DeleteObject fSmall: DeleteObject fCell
    DeleteDC dc
End Sub

' Finds room for the sum under the list. The list grows a little when the sum needs it.
Private Sub PlaceSum(ByVal dc As LongPtr, ByRef w As Long)
    Dim i As Long, n As Long, gap As Long, all As Long, res As Long
    n = SM_Count()
    If n = 0 Then Exit Sub
    gap = PN_Px(5): res = Wide(dc, SM_Result())
    For i = 1 To n
        all = all + Wide(dc, SM_Piece(i).Text) + IIf(SM_Piece(i).Gap, gap, 0)
    Next i
    all = all + PN_Px(16) + res + PN_Px(2 * (PAD + INSIDE))
    If all > w And all <= PN_Px(SUM_WIDE) Then w = all
    BreakSum dc, w, res, gap
    If mSumLines > 0 Or w >= PN_Px(SUM_WIDE) Then Exit Sub
    BreakSum dc, PN_Px(SUM_WIDE), res, gap
    If mSumLines > 0 Then w = PN_Px(SUM_WIDE)
End Sub

' Puts the parts of the sum on up to three lines. A new line starts at a sign. Leaves mSumLines at 0 when it does not fit.
Private Sub BreakSum(ByVal dc As LongPtr, ByVal w As Long, ByVal res As Long, ByVal gap As Long)
    Dim i As Long, j As Long, n As Long, x As Long, room As Long, part As Long, lineNo As Long
    n = SM_Count()
    ReDim mPX(1 To n): ReDim mPLine(1 To n)
    room = w - PN_Px(2 * (PAD + INSIDE))
    lineNo = 1
    i = 1
    Do While i <= n
        part = 0
        For j = i To n                                      ' up to the next sign
            If j > i And SM_Piece(j).IsSign Then Exit For
            part = part + Wide(dc, SM_Piece(j).Text) + IIf(SM_Piece(j).Gap And (j > i Or x > 0), gap, 0)
        Next j
        If x > 0 And x + part > room Then lineNo = lineNo + 1: x = 0
        If part > room Then Exit Sub
        For i = i To j - 1
            If SM_Piece(i).Gap And x > 0 Then x = x + gap
            mPX(i) = x: mPLine(i) = lineNo
            x = x + Wide(dc, SM_Piece(i).Text)
        Next i
    Loop
    If x + PN_Px(16) + res > room Then lineNo = lineNo + 1
    If lineNo > SUM_LINES Or res > room Then Exit Sub
    mResX = room - res
    mSumLines = lineNo
End Sub

Private Function SumHeight() As Long
    If mSumLines > 0 Then SumHeight = PN_Px(4 + 8) + mSumLines * PN_Px(ROW_HIGH)
End Function

Private Sub DrawSum(ByVal dc As LongPtr, ByVal w As Long, ByVal y As Long, ByVal owner As Long)
    Dim i As Long, x As Long, t As Long, wide1 As Long, pass As Long
    Box dc, PN_Px(PAD), y + PN_Px(4), w - PN_Px(PAD), y + SumHeight(), 6, vbWhite, RGB(208, 212, 217)
    For pass = 1 To 2                                       ' the highlight first, so it can't cover a bracket next to it
        For i = 1 To SM_Count()
            x = PN_Px(PAD + INSIDE) + mPX(i)
            t = y + PN_Px(8) + (mPLine(i) - 1) * PN_Px(ROW_HIGH)
            wide1 = Wide(dc, SM_Piece(i).Text)
            If pass = 2 Then
                Say dc, SM_Piece(i).Text, x, t, x + wide1 + 2, Dark(), False
            ElseIf owner <> 0 And SM_Piece(i).Owner = owner Then
                Box dc, x - PN_Px(3), t + PN_Px(1), x + wide1 + PN_Px(3), t + PN_Px(ROW_HIGH - 1), 4, OV_Fill(), OV_Fill()
            End If
        Next i
    Next pass
    Say dc, SM_Result(), PN_Px(PAD + INSIDE) + mResX, y + PN_Px(8) + (mSumLines - 1) * PN_Px(ROW_HIGH), w, Dark(), False
End Sub

Private Function LastLine() As String
    LastLine = mLegend & IIf(Len(mLegend) > 0, "   ", "") & "Enter: go    Esc: close"
End Function

Private Function MarkSign(ByVal mark As Long) As String
    MarkSign = Choose(mark, ChrW(&H192) & "x", "#", "!")
End Function

Public Function PN_FootHeight() As Long
    PN_FootHeight = PN_Px(FOOT) + SumHeight()
End Function

Public Sub PN_Forget()
    Erase mL, mY, mBottom, mRow, mSignY, mAfterY, mPX, mPLine
    mN = 0: mRows = 0: mSumLines = 0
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
    bmp = CreateCompatibleBitmap(scr, w, view + PN_FootHeight())
    ReleaseDC 0, scr
    old = SelectObject(dc, bmp)
    fBody = Face(13, 400): fHead = Face(13, 600): fSmall = Face(11, 400): fCell = CellFace()
    SetBkMode dc, 1
    r.Right = w: r.Bottom = view + PN_FootHeight()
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
                vw = Wide(dc, mL(i).Total)
                Say dc, mL(i).Total, rt - PN_Px(INSIDE) - vw, y, rt - PN_Px(INSIDE), IIf(mL(i).IsBad, Red(), Dark()), True
                If vw > 0 Then vw = vw + PN_Px(8)
                x = x + Wide(dc, mL(i).Name) + PN_Px(8)
                SelectObject dc, fSmall
                Say dc, mL(i).Place, x, y + PN_Px(1), rt - PN_Px(INSIDE) - vw, IIf(mL(i).Used, Soft(), Faint()), False
            Else
                If sel > 0 Then If mRow(sel) = i Then Box dc, l + PN_Px(3), y, rt - PN_Px(3), y + PN_Px(ROW_HIGH), 4, OV_Fill(), OV_Fill()
                ink = IIf(mL(i).Used, IIf(mL(i).Mark = MARK_ERROR Or mL(i).IsBad, Red(), Dark()), Faint())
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
                If IsCell(i) Then SelectObject dc, fCell
                SayPlace dc, i, x, y, rt - PN_Px(INSIDE) - vw - PN_Px(12)
            End If
        End If
    Next i

    SelectObject dc, fHead                                  ' the signs between the boxes
    For i = 1 To mN
        If Len(mL(i).Sign) > 0 And mSignY(i) - top > -PN_Px(SIGN_HIGH) And mSignY(i) - top < view Then
            vw = Wide(dc, mL(i).Sign)
            l = vw + PN_Px(14)
            If l < PN_Px(30) Then l = PN_Px(30)
            y = mSignY(i) - top
            Box dc, (w - l) \ 2, y, (w - l) \ 2 + l, y + PN_Px(SIGN_HIGH), 9, vbWhite, RGB(190, 194, 200)
            Say dc, mL(i).Sign, (w - vw) \ 2, y - PN_Px(2), w, IIf(mL(i).Used, Dark(), Faint()), False
        End If
        If Len(mL(i).After) > 0 And mAfterY(i) - top > -PN_Px(SIGN_HIGH) And mAfterY(i) - top < view Then
            vw = Wide(dc, mL(i).After)
            l = vw + PN_Px(14)
            If l < PN_Px(30) Then l = PN_Px(30)
            y = mAfterY(i) - top
            Box dc, (w - l) \ 2, y, (w - l) \ 2 + l, y + PN_Px(SIGN_HIGH), 9, vbWhite, RGB(190, 194, 200)
            Say dc, mL(i).After, (w - vw) \ 2, y - PN_Px(2), w, IIf(mL(i).Used, Dark(), Faint()), False
        End If
    Next i

    r.Top = view
    Fill dc, r, PN_Grey()
    If mSumLines > 0 Then
        i = 0
        If sel > 0 Then i = mL(mRow(sel)).Owner
        DrawSum dc, w, view, i
    End If
    SelectObject dc, fSmall
    PN_Hidden top, view, above, below
    y = view + SumHeight() + PN_Px(1): s = ""
    Say dc, LastLine(), PN_Px(PAD + INSIDE), y, w, Soft(), False
    If above > 0 Then s = ChrW(&H25B2) & " " & above & "   "
    If below > 0 Then s = s & ChrW(&H25BC) & " " & below & " more"
    If Len(s) > 0 Then Say dc, s, 0, y, w - PN_Px(PAD + INSIDE), Dark(), True
    Frame dc, w, view + PN_FootHeight()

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
' The cell of a row in blue, and what is typed around it in black.
Private Sub SayPlace(ByVal dc As LongPtr, ByVal i As Long, ByVal x As Long, ByVal y As Long, ByVal xEnd As Long)
    Dim part As Variant, q() As String, at As Long, s As Long, n As Long, plain As Long, cellInk As Long
    plain = IIf(mL(i).Used, Dark(), Faint())
    cellInk = plain
    If mL(i).Used And mL(i).Kind = LINE_LINK And IsCell(i) Then cellInk = Blue()
    If Len(mL(i).Blue) = 0 Then Say dc, mL(i).Place, x, y, xEnd, cellInk, False: Exit Sub
    at = 1
    For Each part In Split(mL(i).Blue, ";")
        If Len(part) > 0 Then
            q = Split(part, ",")
            s = CLng(q(0)): n = CLng(q(1))
            If s > at Then Say dc, Mid$(mL(i).Place, at, s - at), x, y, xEnd, plain, False: x = x + Wide(dc, Mid$(mL(i).Place, at, s - at))
            Say dc, Mid$(mL(i).Place, s, n), x, y, xEnd, cellInk, False: x = x + Wide(dc, Mid$(mL(i).Place, s, n))
            at = s + n
        End If
    Next part
    If at <= Len(mL(i).Place) Then Say dc, Mid$(mL(i).Place, at), x, y, xEnd, plain, False
End Sub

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
