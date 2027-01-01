Attribute VB_Name = "modSum"
Option Explicit
' The result of each function, the sign between two boxes, and the sum under the list: $3,200 - 10 x $180 = $1,400.
' The parts are put back together and compared with the cell. If they don't give the same answer, no result is shown.
' VIEW-ONLY: nothing here may change a workbook. FAST: stops after SUM_SECONDS.

Private Const SUM_SECONDS As Single = 0.15
Private Const MAX_PIECES As Long = 40          ' a longer sum is not shown
Private Const LONGEST_SIGN As Long = 30         ' what is typed between two parts is cut when it is longer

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
Private mKnown As Object           ' what a typed piece of the formula gives, so the same text is worked out only once

' Fills in the signs and results of the lines, and the sum. Call it before EX_Forget.
Public Sub SM_Read(ByVal f As String, ByVal cell As Range, ByRef lines() As TLine, ByVal n As Long)
    Dim i As Long, trust As Boolean
    SM_Forget
    If n = 0 Then Exit Sub
    mText = f
    mEnd = Timer + SUM_SECONDS
    FindOwners lines, n
    trust = ReadResults(cell, lines, n)
    For i = 1 To n                                                    ' what is left of the time goes to the rows
        If lines(i).Kind = LINE_PART Then
            If trust And lines(i).Used And Len(lines(i).Shown) = 0 Then TypedValue lines(i), cell
        ElseIf lines(i).One Then
            WholeArgument lines(i), cell, trust
        End If
    Next i
    FindSigns lines, n
    Tidy
End Sub

' The result of each function and the sum. False when the results can't be trusted, and none is shown.
Private Function ReadResults(ByVal cell As Range, ByRef lines() As TLine, ByVal n As Long) As Boolean
    Dim i As Long, k As Long, state As Long
    On Error GoTo GiveUp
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
    ReadResults = True
    Exit Function
GiveUp:
    For i = 1 To n
        lines(i).Total = "": lines(i).IsBad = False
    Next i
    mN = 0: mResult = ""
End Function

' The box at the top that each line sits in. A cell outside every box stands for itself.
Private Sub FindOwners(ByRef lines() As TLine, ByVal n As Long)
    Dim i As Long, depth As Long, top As Long
    For i = 1 To n
        Select Case lines(i).Kind
            Case LINE_FUNCTION
                depth = depth + 1
                If depth = 1 Then top = lines(i).Func
                lines(i).Owner = top
            Case LINE_LINK, LINE_PART
                If depth = 0 Then lines(i).Owner = -i Else lines(i).Owner = top
            Case LINE_END
                depth = depth - 1
        End Select
    Next i
End Sub

' ---------- what one argument gives ----------

' A typed argument that is not just a number or a text, such as TODAY() or 1+2.
Private Sub TypedValue(ByRef ln As TLine, ByVal cell As Range)
    Dim t As String, v As Variant
    On Error GoTo Unknown
    If TimeUp() Then Exit Sub
    t = Mid$(mText, ln.Pos, ln.Fin - ln.Pos + 1)
    If Left$(t, 1) = "{" Then Exit Sub                                ' a list of values
    If Not ValueOf(ln.Func, t, cell, v) Then Exit Sub
    If IsError(v) Then If Not Caught(ln.Func, cell) Then Exit Sub
    ln.Shown = Display(v, Nothing, t)
    ln.IsBad = IsError(v)
Unknown:
End Sub

' An argument with one cell and something typed, such as $B$4+1: the row shows all of it and what it gives.
' When that can't be worked out, the row stays as it is and the typed part goes next to the signs.
Private Sub WholeArgument(ByRef ln As TLine, ByVal cell As Range, ByVal trust As Boolean)
    Dim a As Long, b As Long, t As String, v As Variant, shown As String, place As String, blue As String
    On Error GoTo Unknown
    EX_ArgSpan ln.Func, ln.Arg, a, b
    If b - a <= ln.Fin - ln.Pos Then Exit Sub                         ' the cell is all there is
    If ln.Used Then
        If Not trust Or TimeUp() Then Exit Sub
        t = Mid$(mText, a, b - a + 1)
        If Not ValueOf(ln.Func, t, cell, v) Then Exit Sub
        If IsError(v) Then If Not Caught(ln.Func, cell) Then Exit Sub
        shown = Display(v, SampleFor(FJ_LinkCell(ln.Link), t), t)
    ElseIf ln.Shown = "not used" Then
        shown = ln.Shown
    Else
        Exit Sub
    End If
    place = SM_Show(mText, a, b + 1, False, FJ_LinkPos(ln.Link), ln.Place, blue)
    If Len(place) > 60 Then Exit Sub
    ln.Place = place: ln.Blue = blue: ln.Shown = shown
    ln.IsBad = ln.Used And IsError(v)
    ln.Pos = a: ln.Fin = b
    ln.Whole = True
Unknown:
End Sub

' What a piece of the formula gives, when that is one value that can be worked out safely.
Private Function ValueOf(ByVal k As Long, ByVal t As String, ByVal cell As Range, ByRef v As Variant) As Boolean
    Dim ok As Boolean
    If Not EX_CanWorkOut(k, t, cell) Then Exit Function
    If InStr(t, "@") > 0 Then Exit Function
    If FJ_HasRelativeName(t, cell.Worksheet) Then Exit Function
    If mKnown Is Nothing Then Set mKnown = CreateObject("Scripting.Dictionary")
    If mKnown.Exists(t) Then v = mKnown(t): ValueOf = True: Exit Function
    TakeValue cell.Worksheet.Evaluate(t), v, ok
    If Not ok Then Exit Function
    If IsEmpty(v) Then v = 0#
    If IsError(v) Then If Len(ErrorText(v)) = 0 Then Exit Function
    mKnown.Add t, v
    ValueOf = True
End Function

' An error is worth showing when the cell has one too, or when a function around it catches it.
Private Function Caught(ByVal k As Long, ByVal cell As Range) As Boolean
    Caught = IsError(cell.Value2)
    Do While k > 0 And Not Caught
        Caught = InStr("|IFERROR|IFNA|ISERROR|ISERR|ISNA|AGGREGATE|COUNT|", "|" & EX_F(k).Name & "|") > 0
        k = EX_F(k).Parent
    Loop
End Function

' A date times or divided by something is no longer a date, so its format is not used then.
Private Function SampleFor(ByVal linked As Range, ByVal t As String) As Range
    If linked Is Nothing Then Exit Function
    If VarType(linked.Value) = vbDate Then If t Like "*[*/^]*" Then Exit Function
    Set SampleFor = linked
End Function

Private Function Display(ByVal v As Variant, ByVal sample As Range, ByVal t As String) As String
    Dim p As Long
    Display = Pretty(v, sample)
    If VarType(v) = vbString Then
        If Len(Display) = 0 Then Display = """" & v & """"            ' an empty text, or only spaces
    ElseIf IsNumber(v) And sample Is Nothing Then
        p = InStr(t, "(")                                             ' one function that gives a date
        If p > 1 Then
            If SkipAny(t, p) = Len(t) + 1 And InStr("|DATE|EOMONTH|EDATE|TODAY|WORKDAY|DATEVALUE|", "|" & UCase$(BareName(Left$(t, p - 1))) & "|") > 0 Then
                If v >= 1 And v < 2958466 Then Display = Format$(v, "Short Date")
            End If
        End If
    End If
End Function

' The answers are not needed once the lines have them.
Private Sub Tidy()
    Erase mTried, mGot, mVal, mShow
    Set mKnown = Nothing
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

' Every link and box is a part of its argument. What the formula has between two parts of one argument, before the
' first and after the last, is shown between the lines: a sign, with any typed number or text.
Private Sub FindSigns(ByRef lines() As TLine, ByVal n As Long)
    Dim i As Long, depth As Long, k As Long
    Dim last() As Long             ' for each level: the line of the last part, 0 for none yet in this argument
    Dim fin() As Long, arg() As Long, inside() As Long
    ReDim last(0 To n): ReDim fin(0 To n): ReDim arg(0 To n): ReDim inside(0 To n)
    On Error GoTo GiveUp
    For i = 1 To n
        Select Case lines(i).Kind
            Case LINE_FUNCTION
                k = lines(i).Func
                NextPart lines, i, depth, EX_F(k).Start, last, fin, arg, inside
                fin(depth) = EX_F(k).Finish
                depth = depth + 1
                inside(depth) = k: last(depth) = 0
            Case LINE_LINK
                If lines(i).Whole Then
                    EndArgument lines, depth, last, fin, arg, inside
                ElseIf lines(i).Pos > 0 Then                          ' not for the cells a function picked
                    NextPart lines, i, depth, lines(i).Pos, last, fin, arg, inside
                    fin(depth) = lines(i).Fin: last(depth) = i
                End If
            Case LINE_END
                EndArgument lines, depth, last, fin, arg, inside
                depth = depth - 1
                last(depth) = i
        End Select
    Next i
    EndArgument lines, 0, last, fin, arg, inside
    Exit Sub
GiveUp:
    For i = 1 To n
        lines(i).Sign = "": lines(i).After = ""
    Next i
End Sub

' A part starts on line i at this position. It follows the last part of the same argument, or is the first of its own.
Private Sub NextPart(ByRef lines() As TLine, ByVal i As Long, ByVal d As Long, ByVal start As Long, _
                     ByRef last() As Long, ByRef fin() As Long, ByRef arg() As Long, ByRef inside() As Long)
    Dim a As Long, b As Long
    If last(d) > 0 And arg(d) = lines(i).Arg Then
        Between lines, last(d), i, fin(d) + 1, start - 1
    Else
        EndArgument lines, d, last, fin, arg, inside
        EX_ArgSpan inside(d), lines(i).Arg, a, b
        Between lines, 0, i, a, start - 1
    End If
    arg(d) = lines(i).Arg
End Sub

' What comes after the last part of an argument.
Private Sub EndArgument(ByRef lines() As TLine, ByVal d As Long, _
                        ByRef last() As Long, ByRef fin() As Long, ByRef arg() As Long, ByRef inside() As Long)
    Dim a As Long, b As Long
    If last(d) > 0 Then
        EX_ArgSpan inside(d), arg(d), a, b
        Between lines, last(d), 0, fin(d) + 1, b
    End If
    last(d) = 0
End Sub

' The text from a to b stands between the part that ends on line p and the part on line q. Either can be 0.
' Brackets around a cell go on the cell's own row. The rest goes between the lines.
Private Sub Between(ByRef lines() As TLine, ByVal p As Long, ByVal q As Long, ByVal a As Long, ByVal b As Long)
    Dim c As String, n As Long, s As String
    If p > 0 Then
        If lines(p).Kind = LINE_LINK Then
            Do While a <= b
                c = Mid$(mText, a, 1)
                If c = ")" Then n = n + 1 Else If InStr(" " & vbCr & vbLf, c) = 0 Then Exit Do
                a = a + 1
            Loop
            If n > 0 Then
                If Len(lines(p).Blue) = 0 Then lines(p).Blue = "1," & Len(lines(p).Place) & ";"
                lines(p).Place = lines(p).Place & String$(n, ")")
            End If
        End If
    End If
    n = 0
    If q > 0 Then
        If lines(q).Kind = LINE_LINK Then
            Do While b >= a
                c = Mid$(mText, b, 1)
                If c = "(" Then n = n + 1 Else If InStr(" " & vbCr & vbLf, c) = 0 Then Exit Do
                b = b - 1
            Loop
            If n > 0 Then
                lines(q).Blue = (n + 1) & "," & Len(lines(q).Place) & ";"
                lines(q).Place = String$(n, "(") & lines(q).Place
            End If
        End If
    End If
    If b < a Then Exit Sub
    s = SM_Show(mText, a, b + 1, p > 0)
    If Len(s) > LONGEST_SIGN Then s = Left$(s, LONGEST_SIGN - 14) & " " & ChrW(8230) & " " & Right$(s, 11)
    If q > 0 Then lines(q).Sign = s Else If p > 0 Then lines(p).After = s
End Sub

' A piece of the formula as the list shows it: a space around each sign, real minus and times signs, cells without $.
' cells: "start,length;..." of a link in it, which is written as label. blue gets where that is in the answer.
Public Function SM_Show(ByRef f As String, ByVal from As Long, ByVal upTo As Long, ByVal afterValue As Boolean, _
                        Optional ByVal cells As String, Optional ByVal label As String, Optional ByRef blue As String) As String
    Dim i As Long, j As Long, c As String, out As String, w As String, glue As Boolean, n As Long
    glue = True
    i = from
    Do While i < upTo
        c = Mid$(f, i, 1)
        j = i + 1
        w = "": n = 0
        If Len(cells) > 0 Then n = LengthAt(cells, i)
        If n > 0 Then                                                 ' the link of this row
            j = i + n
            blue = blue & (Len(out) + IIf(glue, 1, 2)) & "," & Len(label) & ";"
            w = label
        Else
            Select Case c
                Case " ", vbCr, vbLf, "@"
                Case """": j = SkipQuoted(f, i, """"): w = Mid$(f, i, j - i)
                Case "'": j = SkipQuoted(f, i, "'"): w = Mid$(f, i, j - i)
                Case "{": j = SkipArray(f, i): w = Mid$(f, i, j - i)
                Case "[": j = SkipBrackets(f, i): w = Mid$(f, i, j - i)
                Case "#"
                    If i > from And IsWordChar(Mid$(f, i - 1, 1)) Then
                        out = out & "#"                               ' the whole of a list that spills: A1#
                    Else
                        j = SkipError(f, i): w = Mid$(f, i, j - i)
                    End If
                Case "("
                    out = out & IIf(glue, "", " ") & "(": glue = True: afterValue = False
                Case ")", "%"
                    out = out & c: glue = False: afterValue = True
                Case ",", ";", ":", "!"
                    out = out & c: glue = True: afterValue = (c = ":" Or c = "!") And afterValue
                Case "+", "-", "*", "/", "^", "&", "=", "<", ">"
                    If (c = "<" Or c = ">") And j < upTo Then If InStr("=>", Mid$(f, j, 1)) > 0 Then c = c & Mid$(f, j, 1): j = j + 1
                    If afterValue Or (c <> "-" And c <> "+") Then     ' between two values
                        out = out & IIf(Len(out) > 0, " ", "") & SM_Sign(c): glue = False
                    Else                                              ' in front of one
                        out = out & IIf(glue, "", " ") & SM_Sign(c): glue = True
                    End If
                    afterValue = False
                Case Else
                    If c Like "[0-9.]" Then
                        j = EndOfNumber(f, i)
                    ElseIf IsWordChar(c) Then
                        j = SkipWord(f, i)
                    End If
                    If j > upTo Then j = upTo
                    w = Replace(Mid$(f, i, j - i), "$", "")
                    If Mid$(f, j, 1) = "(" And j < upTo And IsWordChar(c) And Not c Like "[0-9.]" Then
                        out = out & IIf(glue, "", " ") & w & "(": glue = True: afterValue = False
                        w = "": j = j + 1
                    End If
            End Select
        End If
        If Len(w) > 0 Then
            out = out & IIf(glue, "", " ") & w
            glue = False: afterValue = True
        End If
        i = j
    Loop
    SM_Show = out
End Function

' How long the link is that starts at this position, 0 for none.
Private Function LengthAt(ByVal cells As String, ByVal i As Long) As Long
    Dim p As Long
    p = InStr(";" & cells, ";" & i & ",")
    If p > 0 Then LengthAt = Val(Mid$(cells, p + Len(CStr(i)) + 1))
End Function

' What a typed number, text, TRUE or FALSE gives. Empty for anything that has to be worked out.
Public Function SM_Literal(ByVal t As String) As String
    Dim x As String, s As String
    x = UCase$(t)
    If x = "TRUE" Or x = "FALSE" Then SM_Literal = x: Exit Function
    If Left$(t, 1) = """" Then
        If SkipQuoted(t, 1, """") = Len(t) + 1 And Right$(t, 1) = """" And Len(t) > 1 Then
            s = Trim$(OneLine(Replace(Mid$(t, 2, Len(t) - 2), """""", """")))
            SM_Literal = IIf(Len(s) > 0, s, t)
        End If
        Exit Function
    End If
    If Left$(t, 1) = "#" Then
        If SkipError(t, 1) = Len(t) + 1 Then SM_Literal = x
        Exit Function
    End If
    x = t
    If Left$(x, 1) = "-" Or Left$(x, 1) = "+" Then x = Mid$(x, 2)
    If Right$(x, 1) = "%" Then s = "%": x = Left$(x, Len(x) - 1)
    If Len(x) = 0 Or x Like "*[!0-9.]*" Or x Like "*.*.*" Or Not x Like "*[0-9]*" Then Exit Function
    If Len(s) > 0 Then SM_Literal = t: Exit Function                  ' 25% stays as it is typed
    SM_Literal = Plain(Val(x) * IIf(Left$(t, 1) = "-", -1, 1))
End Function

' For the tests: plain letters only. x for times, : for divide.
Public Function SM_Ascii(ByVal s As String) As String
    s = Replace(Replace(Replace(s, ChrW(8722), "-"), ChrW(215), "x"), ChrW(247), ":")
    SM_Ascii = Replace(s, ChrW(8230), "...")
End Function

Private Function EndOfNumber(ByRef f As String, ByVal i As Long) As Long
    EndOfNumber = SkipWord(f, i)
    If UCase$(Mid$(f, EndOfNumber - 1, 1)) = "E" And InStr("+-", Mid$(f, EndOfNumber, 1)) > 0 Then
        If Mid$(f, EndOfNumber + 1, 1) Like "[0-9]" Then EndOfNumber = SkipWord(f, EndOfNumber + 1)      ' 1E+5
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
                    j = EndOfNumber(mText, i)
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
    ElseIf IsNumber(v) And EX_F(k).Name = "YEAR" Then
        mShow(k) = Format$(v, "0")                                    ' 2026, not 2,026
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
        If Len(lines(i).After) > 0 Then s = s & "[" & lines(i).After & "] "
    Next i
    s = s & "||"
    For i = 1 To mN
        s = s & IIf(SM_Piece(i).Gap Or i = 1, " ", "") & SM_Piece(i).Text
    Next i
    If mN > 0 Then s = s & " " & mResult
    SM_Test = SM_Ascii(s)
End Function
