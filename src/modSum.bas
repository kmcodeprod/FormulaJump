Attribute VB_Name = "modSum"
Option Explicit
' The result of each function, the sign between two boxes, and the sum under the list: $3,200 - 10 x $180 = $1,400.
' The parts are put back together and compared with the cell. If they don't give the same answer, no result is shown.
' VIEW-ONLY: nothing here may change a workbook. FAST: stops after SUM_SECONDS.

Private Const SUM_SECONDS As Single = 0.15
Private Const MAX_PIECES As Long = 40          ' a longer sum is not shown
Private Const LONGEST_SIGN As Long = 14

Public Type TPiece
    Text As String
    Owner As Long          ' the box or row it belongs to, 0 for signs and typed numbers
    Gap As Boolean         ' a space in front
    IsSign As Boolean      ' a new line may start here
End Type

Public SM_Piece() As TPiece
Private mN As Long
Private mResult As String
Private mText As String
Private mEnd As Double
Private mTried() As Boolean, mGot() As Boolean, mVal() As Variant, mShow() As String     ' for each function

' Fills in the signs and results of the lines, and the sum. Call it before EX_Forget.
Public Sub SM_Read(ByVal f As String, ByVal cell As Range, ByRef lines() As TLine, ByVal n As Long)
    Dim i As Long, k As Long, state As Long
    SM_Forget
    If n = 0 Then Exit Sub
    mText = f
    mEnd = Timer + SUM_SECONDS
    On Error GoTo GiveUp
    FindSigns lines, n
    If Application.CalculationState <> xlDone Then GoTo GiveUp       ' the cell may still hold an old answer
    ReDim mTried(0 To EX_Count()): ReDim mGot(0 To EX_Count()): ReDim mVal(0 To EX_Count()): ReDim mShow(0 To EX_Count())
    If IsOneFunction() Then
        mTried(1) = True
        If Not IsSpilling(cell) Then
            mGot(1) = True: mVal(1) = cell.Value2
            mShow(1) = Trim$(OneLine(cell.Text))
            If Left$(mShow(1), 2) = "##" Then mShow(1) = Pretty(mVal(1), cell)             ' column too narrow
        End If
    Else
        state = BuildSum(cell, lines, n)
        If state = 2 Then GoTo GiveUp
        If state = 0 Then mN = 0: mResult = ""
    End If
    For i = 1 To n
        If lines(i).Kind = LINE_FUNCTION And lines(i).Used Then
            k = lines(i).Func
            If WorkOut(k, cell) Then
                If Not IsError(mVal(k)) Then
                    lines(i).Total = mShow(k)
                ElseIf MayFail(k, cell) Then
                    lines(i).Total = mShow(k): lines(i).IsBad = True
                End If
            End If
        End If
    Next i
    Tidy
    Exit Sub
GiveUp:
    For i = 1 To n
        lines(i).Total = "": lines(i).IsBad = False
    Next i
    mN = 0: mResult = ""
    Tidy
End Sub

' The answers are not needed once the lines have them.
Private Sub Tidy()
    Erase mTried, mGot, mVal, mShow
    mText = vbNullString
End Sub

Public Sub SM_Forget()
    Erase SM_Piece
    mN = 0: mResult = ""
    Tidy
End Sub

Public Function SM_Count() As Long
    SM_Count = mN
End Function

Public Function SM_Result() As String
    SM_Result = mResult
End Function

Private Function TimeUp() As Boolean
    TimeUp = Timer > mEnd Or Timer < mEnd - 2 * SUM_SECONDS           ' the second part: past midnight
End Function

' ---------- the signs between the boxes ----------

Private Sub FindSigns(ByRef lines() As TLine, ByVal n As Long)
    Dim i As Long, depth As Long, ends() As Long, wasBox() As Boolean, inside() As Long
    ReDim ends(0 To n): ReDim wasBox(0 To n): ReDim inside(0 To n)
    For i = 1 To n
        With lines(i)
            Select Case .Kind
                Case LINE_FUNCTION
                    If ends(depth) > 0 Then .Sign = SignText(ends(depth) + 1, EX_F(.Func).Start)
                    depth = depth + 1
                    inside(depth) = .Func: ends(depth) = 0: wasBox(depth) = False
                    .Owner = inside(1)
                Case LINE_LINK
                    If depth = 0 Then .Owner = -i Else .Owner = inside(1)
                    If .Pos > 0 Then                                  ' not for the cells a function picked
                        If wasBox(depth) Then .Sign = SignText(ends(depth) + 1, .Pos)
                        ends(depth) = .Fin: wasBox(depth) = False
                    End If
                Case LINE_END
                    ends(depth - 1) = EX_F(inside(depth)).Finish: wasBox(depth - 1) = True
                    depth = depth - 1
            End Select
        End With
    Next i
End Sub

' What stands between two parts of the formula: a sign, or signs with typed numbers. Empty between two arguments.
Private Function SignText(ByVal from As Long, ByVal upTo As Long) As String
    Dim i As Long, j As Long, c As String, out As String, bare As String, sign1 As String, sign2 As String
    Dim signs As Long, typed As Boolean, other As Boolean
    i = from
    Do While i < upTo
        c = Mid$(mText, i, 1)
        j = i + 1
        Select Case c
            Case " ", vbCr, vbLf, "@"
            Case ",", ";", ":", "{": Exit Function
            Case "(": out = out & "( "
            Case ")": out = RTrim$(out) & ") "
            Case "+", "-", "*", "/", "^", "%", "&", "=", "<", ">"
                If (c = "<" Or c = ">") And j < upTo And InStr("=>", Mid$(mText, j, 1)) > 0 Then c = c & Mid$(mText, j, 1): j = j + 1
                signs = signs + 1
                sign2 = SM_Sign(c)
                If signs = 1 Then sign1 = sign2
                out = out & sign2 & " ": bare = bare & sign2 & " "
            Case "#"
                j = SkipError(mText, i): other = True
            Case """"
                j = SkipQuoted(mText, i, """"): typed = True
                out = out & Mid$(mText, i, j - i) & " "
            Case Else
                If c Like "[0-9.]" Then
                    j = EndOfNumber(i): typed = True
                    out = out & Mid$(mText, i, j - i) & " "
                Else                                                  ' something that is not in the list by itself
                    other = True
                    If IsWordChar(c) Then j = SkipWord(mText, i) Else j = SkipAny(mText, i)
                    Do While j < upTo And InStr("([!:#$", Mid$(mText, j, 1)) > 0
                        If InStr("([", Mid$(mText, j, 1)) > 0 Then j = SkipAny(mText, j) Else j = SkipWord(mText, j + 1)
                    Loop
                End If
        End Select
        i = j
    Loop
    If signs = 0 Then Exit Function
    If Not typed Then out = bare
    out = Replace(Replace(Trim$(out), "( ", "("), " %", "%")
    Do While Left$(out, 1) = ")"                                      ' brackets that belong to the parts themselves
        out = LTrim$(Mid$(out, 2))
    Loop
    Do While Right$(out, 1) = "("
        out = RTrim$(Left$(out, Len(out) - 1))
    Loop
    If other Or Len(out) > LONGEST_SIGN Then out = sign1 & " " & ChrW(8230) & " " & sign2
    SignText = out
End Function

Private Function EndOfNumber(ByVal i As Long) As Long
    EndOfNumber = SkipWord(mText, i)
    If UCase$(Mid$(mText, EndOfNumber - 1, 1)) = "E" And InStr("+-", Mid$(mText, EndOfNumber, 1)) > 0 Then
        If Mid$(mText, EndOfNumber + 1, 1) Like "[0-9]" Then EndOfNumber = SkipWord(mText, EndOfNumber + 1)      ' 1E+5
    End If
End Function

Private Function SM_Sign(ByVal c As String) As String
    Select Case c
        Case "-": SM_Sign = ChrW(8722)
        Case "*": SM_Sign = ChrW(215)
        Case "/": SM_Sign = ChrW(247)
        Case Else: SM_Sign = c
    End Select
End Function

' ---------- the sum ----------

' True when the whole formula is one function. Its result is what the cell shows.
Private Function IsOneFunction() As Boolean
    If EX_Count() = 0 Then Exit Function
    IsOneFunction = IsBlankText(2, EX_F(1).Start) And IsBlankText(EX_F(1).Finish + 1, Len(mText) + 1)
End Function

Private Function IsBlankText(ByVal from As Long, ByVal upTo As Long) As Boolean
    If upTo > from Then IsBlankText = Len(Trim$(Replace(Replace(Mid$(mText, from, upTo - from), vbCr, ""), vbLf, ""))) = 0 Else IsBlankText = True
End Function

' True when the formula fills several cells, so this cell shows only the first answer.
Private Function IsSpilling(ByVal cell As Object) As Boolean
    On Error Resume Next                       ' older versions of Excel don't have this
    IsSpilling = cell.HasSpill
    If cell.HasArray Then If cell.CurrentArray.CountLarge > 1 Then IsSpilling = True
End Function

' The formula with each function and cell replaced by its value.
' 0: can't be worked out. 1: gives the same answer as the cell. 2: gives another answer, so don't trust the parts.
Private Function BuildSum(ByVal cell As Range, ByRef lines() As TLine, ByVal n As Long) As Long
    Dim i As Long, j As Long, k As Long, c As String, expr As String, v As Variant, again As Variant, ok As Boolean
    Dim canShow As Boolean, joins As Boolean, signs As Long, biggest As Double
    Dim starts As Boolean                      ' a value comes next, so a minus belongs to it
    Dim glue As Boolean                        ' no space in front of what comes next
    Dim refs As Collection, at As Long, shown As String
    ReDim SM_Piece(1 To MAX_PIECES + 1)
    canShow = True: starts = True: glue = True: at = 1
    joins = InStr(mText, "&") > 0
    i = 2
    Do While i <= Len(mText)
        If mN >= MAX_PIECES Or TimeUp() Then Exit Function
        c = Mid$(mText, i, 1)
        j = i + 1
        Select Case c
            Case " ", vbCr, vbLf
            Case "("
                AddPiece c, 0, Not glue, False
                glue = True: starts = True: expr = expr & c
            Case ")", "%"
                AddPiece c, 0, False, False
                glue = False: starts = False: expr = expr & c
            Case "+", "-", "*", "/", "^"
                If starts Then
                    AddPiece SM_Sign(c), 0, Not glue, False
                    glue = True
                Else
                    AddPiece SM_Sign(c), 0, c <> "^", c <> "^"
                    glue = (c = "^"): signs = signs + 1
                End If
                starts = True: expr = expr & c
            Case "&", "=", "<", ">"                                   ' no sum for text and comparisons, but check the parts
                canShow = False: starts = True: expr = expr & c
            Case """"
                j = SkipQuoted(mText, i, """")
                canShow = False: starts = False: expr = expr & Mid$(mText, i, j - i)
            Case Else
                k = EX_At(i)
                If k > 0 Then
                    If Not WorkOut(k, cell) Then Exit Function
                    v = mVal(k): j = EX_F(k).Finish + 1
                    AddValue mShow(k), k, glue
                ElseIf c Like "[0-9.]" Then
                    j = EndOfNumber(i)
                    v = Val(Mid$(mText, i, j - i))
                    AddValue Mid$(mText, i, j - i), 0, glue
                Else
                    If refs Is Nothing Then Set refs = ExtractRefs(mText)
                    Do While at < refs.Count
                        If refs(at)(1) >= i Then Exit Do
                        at = at + 1
                    Loop
                    If at > refs.Count Then Exit Function
                    If refs(at)(1) <> i Then Exit Function
                    If Not LooseValue(CStr(refs(at)(0)), cell, v, shown) Then Exit Function
                    j = i + refs(at)(2)
                    AddValue shown, OwnerAt(i, lines, n), glue
                End If
                glue = False: starts = False
                If VarType(v) = vbString Then canShow = False
                If IsNumber(v) Then If Abs(v) > biggest Then biggest = Abs(v)
                expr = expr & Literal(v, joins)
        End Select
        i = j
    Loop
    If mN = 0 Or Len(expr) > 255 Then Exit Function                   ' Excel can't work out longer text
    TakeValue cell.Worksheet.Evaluate(expr), again, ok
    If Not ok Then Exit Function
    v = cell.Value2
    BuildSum = 2
    If IsError(v) Or IsError(again) Then
        If Not (IsError(v) And IsError(again)) Then Exit Function
        If CLng(v) <> CLng(again) Then Exit Function
    ElseIf IsNumber(v) And IsNumber(again) Then
        If Abs(v) > biggest Then biggest = Abs(v)
        If Abs(v - again) > biggest * 0.000000001 Then Exit Function
    Else
        If VarType(v) <> VarType(again) Then Exit Function
        If v <> again Then Exit Function
        canShow = False
    End If
    BuildSum = 1
    If canShow And signs > 0 Then mResult = "= " & Pretty(v, cell) Else mN = 0
End Function

Private Sub AddPiece(ByVal text As String, ByVal owner As Long, ByVal gap As Boolean, ByVal isSign As Boolean)
    mN = mN + 1
    SM_Piece(mN).Text = text
    SM_Piece(mN).Owner = owner
    SM_Piece(mN).Gap = gap
    SM_Piece(mN).IsSign = isSign
End Sub

Private Sub AddValue(ByVal text As String, ByVal owner As Long, ByVal glue As Boolean)
    If mN > 0 And Left$(text, 1) = "-" Then text = "(" & text & ")"
    AddPiece text, owner, Not glue, False
End Sub

Private Function OwnerAt(ByVal pos As Long, ByRef lines() As TLine, ByVal n As Long) As Long
    Dim i As Long
    For i = 1 To n
        If lines(i).Level = 0 Then If InStr(lines(i).Places, ";" & pos & ";") > 0 Then OwnerAt = lines(i).Owner: Exit Function
    Next i
End Function

Private Function IsNumber(ByVal v As Variant) As Boolean
    IsNumber = (VarType(v) = vbDouble)
End Function

' A value written so that Excel can read it back.
Private Function Literal(ByVal v As Variant, ByVal joins As Boolean) As String
    If IsError(v) Then
        Literal = ErrorText(v)
    ElseIf IsEmpty(v) Then
        Literal = IIf(joins, """""", "0")
    ElseIf VarType(v) = vbString Then
        Literal = """" & Replace(v, """", """""") & """"
    ElseIf VarType(v) = vbBoolean Then
        Literal = IIf(v, "TRUE", "FALSE")
    Else
        Literal = "(" & Trim$(Str$(v)) & ")"
    End If
End Function

' ---------- the value of one part ----------

' Excel hands back a value, a cell or a list. Only one single value counts.
Private Sub TakeValue(ByVal x As Variant, ByRef v As Variant, ByRef ok As Boolean)
    Dim item As Variant, n As Long
    ok = False
    If IsObject(x) Then
        If x Is Nothing Then Exit Sub
        If TypeName(x) <> "Range" Then Exit Sub
        If x.CountLarge <> 1 Then Exit Sub
        v = x.Value2
    ElseIf IsArray(x) Then
        For Each item In x
            n = n + 1
            If n > 1 Then Exit Sub
            v = item
        Next item
        If n = 0 Then Exit Sub
    Else
        v = x
    End If
    ok = True
End Sub

' A cell or a named value outside every function.
Private Function LooseValue(ByVal tok As String, ByVal cell As Range, ByRef v As Variant, ByRef shown As String) As Boolean
    Dim r As Range, ok As Boolean
    Set r = RangeOf(tok, cell)
    If Not r Is Nothing Then
        If r.CountLarge <> 1 Then Exit Function
        v = r.Value2
    Else
        If Len(tok) > 255 Or InStr(tok, "@") > 0 Then Exit Function
        If Not SafeToEvaluate(tok, cell.Worksheet) Then Exit Function
        TakeValue cell.Worksheet.Evaluate(tok), v, ok
        If Not ok Then Exit Function
    End If
    If IsError(v) Then If Len(ErrorText(v)) = 0 Then Exit Function
    shown = Pretty(v, r)
    LooseValue = True
End Function

' Works out one function, once. False when it gives a list, or can't be worked out safely and quickly.
Private Function WorkOut(ByVal k As Long, ByVal cell As Range) As Boolean
    Dim t As String, v As Variant, ok As Boolean
    If mTried(k) Then WorkOut = mGot(k): Exit Function
    If TimeUp() Then Exit Function
    mTried(k) = True
    If Not EX_F(k).Picked Is Nothing Then                             ' the cell it picked is already known
        If EX_F(k).Picked.CountLarge <> 1 Then Exit Function
        v = EX_F(k).Picked.Value2
    Else
        t = Mid$(mText, EX_F(k).Start, EX_F(k).Finish - EX_F(k).Start + 1)
        If Not EX_CanWorkOut(k, t, cell) Then Exit Function
        If InStr(t, "@") > 0 Then Exit Function
        If FJ_HasRelativeName(t, cell.Worksheet) Then Exit Function
        TakeValue cell.Worksheet.Evaluate(t), v, ok
        If Not ok Then Exit Function
    End If
    If IsEmpty(v) Then v = 0#
    If IsError(v) Then If Len(ErrorText(v)) = 0 Then Exit Function
    mVal(k) = v
    mShow(k) = Pretty(v, LooksLike(k, cell))
    If IsNumber(v) And InStr("|DATE|EOMONTH|EDATE|TODAY|WORKDAY|DATEVALUE|", "|" & EX_F(k).Name & "|") > 0 Then
        If v >= 1 And v < 2958466 Then mShow(k) = Format$(v, "Short Date")
    ElseIf IsNumber(v) And InStr("|IRR|XIRR|MIRR|RATE|EFFECT|NOMINAL|", "|" & EX_F(k).Name & "|") > 0 Then
        mShow(k) = Format$(v, "0.00%")
    End If
    mGot(k) = True
    WorkOut = True
End Function

' An error is worth showing when the cell has one too, or when another function catches it.
' Excel can also give one only because INDIRECT and the like are worked out by themselves here.
Private Function MayFail(ByVal k As Long, ByVal cell As Range) As Boolean
    Dim p As Long, t As String
    If EX_F(k).Picked Is Nothing And Not IsOneFunction() Then
        t = UCase$(Mid$(mText, EX_F(k).Start, EX_F(k).Finish - EX_F(k).Start + 1))
        If InStr(t, "INDIRECT(") > 0 Or InStr(t, "OFFSET(") > 0 Or InStr(t, "INDEX(") > 0 Then Exit Function
    End If
    MayFail = IsError(cell.Value2)
    p = EX_F(k).Parent
    Do While p > 0 And Not MayFail
        MayFail = InStr("|IFERROR|IFNA|ISERROR|ISERR|ISNA|AGGREGATE|COUNT|", "|" & EX_F(p).Name & "|") > 0
        p = EX_F(p).Parent
    Loop
End Function

' ---------- how a value is written ----------

' The cell whose number format suits the answer: a total of dollars is shown in dollars. Nothing when there is no clear one.
Private Function LooksLike(ByVal k As Long, ByVal cell As Range) As Range
    Dim j As Long, from As Long, upTo As Long, r As Range, t As String, fmt As String, one As String
    If Not EX_F(k).Picked Is Nothing Then Set LooksLike = EX_F(k).Picked: Exit Function
    from = 1: upTo = EX_F(k).Args
    Select Case EX_F(k).Name
        Case "SUMIF", "SUMIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS"
            If Not EX_F(k).Hits Is Nothing Then Set LooksLike = EX_F(k).Hits.Areas(1).Cells(1, 1)
            Exit Function
        Case "SUM", "AVERAGE", "MIN", "MAX", "MEDIAN"
        Case "LARGE", "SMALL": upTo = 1
        Case "SUBTOTAL", "IF", "CHOOSE": from = 2
        Case "IFERROR", "IFNA"
        Case Else: Exit Function
    End Select
    If upTo > 5 Then upTo = 5
    For j = from To upTo
        t = EX_ArgText(k, j)
        Set r = Nothing
        If EX_IsUsed(k, j) Then
            If InStr(t, "(") > 0 Then Set LooksLike = Nothing: Exit Function
            Set r = RangeOf(t, cell)
        End If
        If Not r Is Nothing Then
            one = r.Areas(1).Cells(1, 1).NumberFormat
            If Not LooksLike Is Nothing And one <> fmt Then Set LooksLike = Nothing: Exit Function
            fmt = one
            Set LooksLike = r.Areas(1).Cells(1, 1)
        End If
    Next j
End Function

' A value as text. Decimals that the cell's format hides are shown, or the sum would not seem to add up.
Private Function Pretty(ByVal v As Variant, ByVal sample As Range) As String
    Dim fmt As String, own As String, parts() As String, i As Long, p As Long, x As Double
    If IsError(v) Then Pretty = ErrorText(v): Exit Function
    If IsEmpty(v) Then Pretty = "0": Exit Function
    If VarType(v) = vbBoolean Then Pretty = IIf(v, "TRUE", "FALSE"): Exit Function
    If VarType(v) = vbString Then Pretty = Trim$(OneLine(v)): Exit Function
    If Not sample Is Nothing Then fmt = sample.NumberFormat
    If Len(fmt) = 0 Or fmt = "General" Or fmt = "@" Or InThousands(fmt) Then Pretty = Plain(v): Exit Function
    own = sample.NumberFormatLocal
    x = v
    If InStr(fmt, "%") > 0 Then x = x * 100
    If InStr(fmt, ".") = 0 And InStr(fmt, "[$") = 0 And InStr(fmt, "/") = 0 And InStr(fmt, "E") = 0 Then
        If Abs(x - Round(x, 0)) > 0.0000001 Then
            parts = Split(own, ";")
            For i = 0 To UBound(parts)
                p = InStrRev(parts(i), "0")
                If p > 0 Then parts(i) = Left$(parts(i), p) & Application.International(xlDecimalSeparator) & "00" & Mid$(parts(i), p + 1)
            Next i
            own = Join(parts, ";")
        End If
    End If
    On Error Resume Next
    Pretty = Trim$(Application.WorksheetFunction.Text(v, own))
    On Error GoTo 0
    Do While InStr(Pretty, "  ") > 0
        Pretty = Replace(Pretty, "  ", " ")
    Loop
    If Not Pretty Like "*[0-9]*" Then Pretty = Plain(v)               ' a dash for zero, or nothing at all
End Function

' A comma after the last digit of a format: 3,200 is shown as 3.
Private Function InThousands(ByVal fmt As String) As Boolean
    Dim p As Long
    If Len(fmt) = 0 Then Exit Function
    fmt = Split(fmt, ";")(0)
    p = InStrRev(fmt, "0")
    If p > 0 Then InThousands = Mid$(fmt, p + 1, 1) = ","
End Function

Private Function Plain(ByVal v As Double) As String
    Dim a As Double, d As Long
    a = Abs(v)
    If a >= 1E+15 Or (a < 0.0001 And a > 0) Then Plain = Format$(v, "0.##E+0"): Exit Function
    d = IIf(a < 1, 4, 2)
    Plain = Format$(v, "#,##0" & IIf(Round(v, d) = Fix(Round(v, d)), "", "." & String$(d, "#")))
End Function

Private Function OneLine(ByVal s As String) As String
    OneLine = Replace(Replace(s, vbCr, " "), vbLf, " ")
    If Len(OneLine) > 26 Then OneLine = Left$(OneLine, 25) & ChrW(8230)
End Function

Private Function ErrorText(ByVal v As Variant) As String
    Select Case CLng(v)
        Case xlErrNull: ErrorText = "#NULL!"
        Case xlErrDiv0: ErrorText = "#DIV/0!"
        Case xlErrValue: ErrorText = "#VALUE!"
        Case xlErrRef: ErrorText = "#REF!"
        Case xlErrName: ErrorText = "#NAME?"
        Case xlErrNum: ErrorText = "#NUM!"
        Case xlErrNA: ErrorText = "#N/A"
    End Select
End Function

' ---------- used by the automated tests ----------

' Signs and results in the order of the list, then the sum. Plain letters only: x for times, : for divide.
Public Function SM_Test(ByRef lines() As TLine, ByVal n As Long) As String
    Dim i As Long, s As String
    For i = 1 To n
        If Len(lines(i).Sign) > 0 Then s = s & "[" & lines(i).Sign & "] "
        If lines(i).Kind = LINE_FUNCTION Then s = s & lines(i).Name & " " & IIf(Len(lines(i).Total) > 0, lines(i).Total, "?") & IIf(lines(i).IsBad, "!", "") & " "
    Next i
    s = s & "||"
    For i = 1 To mN
        s = s & IIf(SM_Piece(i).Gap Or i = 1, " ", "") & SM_Piece(i).Text
    Next i
    If mN > 0 Then s = s & " " & mResult
    s = Replace(Replace(Replace(s, ChrW(8722), "-"), ChrW(215), "x"), ChrW(247), ":")
    SM_Test = Replace(s, ChrW(8230), "...")
End Function
