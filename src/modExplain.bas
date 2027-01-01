Attribute VB_Name = "modExplain"
Option Explicit
' Explains a formula: its functions, the name of each argument, the branch an IF used and the cells a SUMIF used.
' VIEW-ONLY: nothing here may change a workbook. FAST: never loops over cells and stops after EXPLAIN_SECONDS.

Private Const EXPLAIN_SECONDS As Single = 0.25
Private Const MAX_EVAL_CELLS As Double = 1000000     ' don't work out a test that reads more cells than this
Private Const MAX_BLOCKS As Long = 50                ' separate groups of cells to show for one SUMIF
Private Const MAX_PAIRS As Long = 8

Public Type TFunc
    Name As String
    Start As Long          ' position of its first letter in the formula
    Finish As Long         ' position of its closing bracket
    Parent As Long         ' the function it sits in, 0 for none
    ParentArg As Long
    Args As Long
    ArgAt() As Long        ' where each argument starts, plus one extra to mark the end
    Unused As String       ' arguments that were not used: ",3,"
    Off As Boolean         ' the whole function sits in a branch that was not used
    Note As String         ' why: "test is TRUE"
    Hits As Range          ' the cells a SUMIF used
    Picked As Range        ' the cell a lookup picked
    HitCount As Double
    HitOf As Double
    HitsCut As Boolean     ' Hits holds only the first ones
    HitsWide As Boolean    ' the range has several columns
End Type

Public EX_F() As TFunc                               ' the functions, from left to right
Private mN As Long
Private mText As String
Private mSpecs As String
Private mEnd As Double
Private mCr(1 To MAX_PAIRS) As Range, mCv(1 To MAX_PAIRS) As Variant, mPairs As Long
Private mBlk() As Long, mBlocks As Long, mCut As Boolean

' ---------- reading the functions and their arguments ----------

Public Sub EX_Read(ByVal f As String)
    Dim i As Long, s As Long, n As Long, c As String, stack() As Long, depth As Long, k As Long
    EX_Forget
    mText = f
    n = Len(f)
    ReDim EX_F(0 To 16)
    ReDim stack(0 To 32)
    i = 2
    Do While i <= n
        c = Mid$(f, i, 1)
        Select Case c
            Case """": i = SkipQuoted(f, i, """")
            Case "'": i = SkipQuoted(f, i, "'")
            Case "{": i = SkipArray(f, i)
            Case "[": i = SkipBrackets(f, i)
            Case "#": i = SkipError(f, i)
            Case "("                                    ' plain brackets
                depth = depth + 1
                If depth > UBound(stack) Then ReDim Preserve stack(0 To depth * 2)
                stack(depth) = -1
                i = i + 1
            Case ","
                If stack(depth) > 0 Then AddArg stack(depth), i + 1
                i = i + 1
            Case ")"
                k = stack(depth)
                If k > 0 Then
                    EX_F(k).Finish = i
                    If EX_F(k).Args = 1 And Len(Trim$(Mid$(f, EX_F(k).ArgAt(1), i - EX_F(k).ArgAt(1)))) = 0 Then
                        EX_F(k).Args = 0
                    Else
                        AddArg k, i + 1
                        EX_F(k).Args = EX_F(k).Args - 1
                    End If
                End If
                If depth > 0 Then depth = depth - 1
                i = i + 1
            Case Else
                If IsWordChar(c) Then
                    s = i
                    i = SkipWord(f, i)
                    If Mid$(f, i, 1) = "(" Then
                        mN = mN + 1
                        If mN > UBound(EX_F) Then ReDim Preserve EX_F(0 To mN * 2)
                        EX_F(mN).Name = UCase$(BareName(Mid$(f, s, i - s)))
                        EX_F(mN).Start = s
                        For k = depth To 1 Step -1
                            If stack(k) > 0 Then
                                EX_F(mN).Parent = stack(k)
                                EX_F(mN).ParentArg = EX_F(stack(k)).Args
                                Exit For
                            End If
                        Next k
                        i = i + 1
                        AddArg mN, i
                        depth = depth + 1
                        If depth > UBound(stack) Then ReDim Preserve stack(0 To depth * 2)
                        stack(depth) = mN
                    End If
                Else
                    i = i + 1
                End If
        End Select
    Loop
End Sub

' Keep no hold on the user's cells afterwards.
Public Sub EX_Forget()
    Erase EX_F, mCr, mCv, mBlk
    mN = 0: mPairs = 0: mBlocks = 0
    mText = vbNullString
End Sub

Private Sub AddArg(ByVal k As Long, ByVal at As Long)
    With EX_F(k)
        .Args = .Args + 1
        ReDim Preserve .ArgAt(1 To .Args)
        .ArgAt(.Args) = at
    End With
End Sub

Public Function EX_Count() As Long
    EX_Count = mN
End Function

' The function whose name starts at this position.
Public Function EX_At(ByVal pos As Long) As Long
    For EX_At = mN To 1 Step -1
        If EX_F(EX_At).Start = pos Then Exit Function
    Next EX_At
End Function

Public Function EX_ArgText(ByVal k As Long, ByVal j As Long) As String
    If j < 1 Or j > EX_F(k).Args Then Exit Function
    EX_ArgText = Trim$(Mid$(mText, EX_F(k).ArgAt(j), EX_F(k).ArgAt(j + 1) - 1 - EX_F(k).ArgAt(j)))
End Function

' Where an argument starts and ends, without the spaces around it. Function 0: the whole formula.
' last comes before first when nothing is there.
Public Sub EX_ArgSpan(ByVal k As Long, ByVal j As Long, ByRef first As Long, ByRef last As Long)
    first = 2: last = Len(mText)
    If k > 0 Then
        first = 1: last = 0
        If j < 1 Or j > EX_F(k).Args Then Exit Sub
        first = EX_F(k).ArgAt(j): last = EX_F(k).ArgAt(j + 1) - 2
    End If
    Do While first <= last
        If InStr(" " & vbCr & vbLf, Mid$(mText, first, 1)) = 0 Then Exit Do
        first = first + 1
    Loop
    Do While last >= first
        If InStr(" " & vbCr & vbLf, Mid$(mText, last, 1)) = 0 Then Exit Do
        last = last - 1
    Loop
End Sub

' The function and argument that a position in the formula belongs to. Function 0: outside every function.
Public Sub EX_Where(ByVal pos As Long, ByRef k As Long, ByRef j As Long)
    For k = mN To 1 Step -1
        If EX_F(k).Start < pos And EX_F(k).Finish > pos Then
            For j = EX_F(k).Args To 1 Step -1
                If EX_F(k).ArgAt(j) <= pos Then Exit Sub
            Next j
            Exit Sub
        End If
    Next k
    j = 0
End Sub

' False when this argument sits in a branch the formula did not use.
Public Function EX_IsUsed(ByVal k As Long, ByVal j As Long) As Boolean
    EX_IsUsed = True
    If k = 0 Then Exit Function
    If EX_F(k).Off Or InStr(EX_F(k).Unused, "," & j & ",") > 0 Then EX_IsUsed = False
End Function

' ---------- argument names, as Excel shows them ----------

Public Function EX_ArgName(ByVal k As Long, ByVal j As Long) As String
    Dim p As Long, e As Long, parts() As String, own() As String, rep() As String, n As Long, m As Long, total As Long
    If k = 0 Or j = 0 Then Exit Function
    If Len(mSpecs) = 0 Then mSpecs = ArgSpecs()
    p = InStr(mSpecs, "|" & EX_F(k).Name & ":")
    If p = 0 Then Exit Function                       ' a function we have no names for
    p = p + Len(EX_F(k).Name) + 2
    e = InStr(p, mSpecs, "|")
    parts = Split(Mid$(mSpecs, p, e - p), ";")
    own = Split(parts(0), ",")
    n = UBound(own) + 1
    If j <= n Then EX_ArgName = own(j - 1): Exit Function
    If UBound(parts) = 0 Then Exit Function
    rep = Split(parts(1), ",")
    m = UBound(rep) + 1
    j = j - n - 1
    total = EX_F(k).Args - n
    If j = total - 1 And m = 2 And j Mod 2 = 0 Then    ' a last argument without a partner
        If EX_F(k).Name = "LET" Then EX_ArgName = "calculation": Exit Function
        If EX_F(k).Name = "SWITCH" Then EX_ArgName = "default": Exit Function
    End If
    EX_ArgName = rep(j Mod m) & (j \ m + 1)
End Function

' NAME:arguments;arguments that repeat
Private Function ArgSpecs() As String
    Dim s As String, w As Variant
    s = "|XLOOKUP:lookup_value,lookup_array,return_array,if_not_found,match_mode,search_mode"
    s = s & "|VLOOKUP:lookup_value,table_array,col_index_num,range_lookup|HLOOKUP:lookup_value,table_array,row_index_num,range_lookup"
    s = s & "|LOOKUP:lookup_value,lookup_vector,result_vector|MATCH:lookup_value,lookup_array,match_type"
    s = s & "|XMATCH:lookup_value,lookup_array,match_mode,search_mode|INDEX:array,row_num,column_num,area_num"
    s = s & "|OFFSET:reference,rows,cols,height,width|INDIRECT:ref_text,a1|CHOOSE:index_num;value"
    s = s & "|ADDRESS:row_num,column_num,abs_num,a1,sheet_text|HYPERLINK:link_location,friendly_name"
    s = s & "|SUMIF:range,criteria,sum_range|COUNTIF:range,criteria|AVERAGEIF:range,criteria,average_range"
    s = s & "|SUMIFS:sum_range;criteria_range,criteria|COUNTIFS:;criteria_range,criteria|AVERAGEIFS:average_range;criteria_range,criteria"
    s = s & "|MAXIFS:max_range;criteria_range,criteria|MINIFS:min_range;criteria_range,criteria"
    s = s & "|IF:logical_test,value_if_true,value_if_false|IFS:;logical_test,value_if_true|SWITCH:expression;value,result"
    s = s & "|IFERROR:value,value_if_error|IFNA:value,value_if_na|NOT:logical|LET:;name,name_value"
    s = s & "|SUBTOTAL:function_num;ref|AGGREGATE:function_num,options;ref|COUNTBLANK:range"
    s = s & "|LARGE:array,k|SMALL:array,k|PERCENTILE:array,k|PERCENTILE.INC:array,k|PERCENTILE.EXC:array,k|QUARTILE:array,quart|QUARTILE.INC:array,quart"
    s = s & "|RANK:number,ref,order|RANK.EQ:number,ref,order|RANK.AVG:number,ref,order|CORREL:array1,array2"
    s = s & "|MOD:number,divisor|POWER:number,power|MROUND:number,multiple|CEILING:number,significance|FLOOR:number,significance|LOG:number,base"
    s = s & "|PMT:rate,nper,pv,fv,type|IPMT:rate,per,nper,pv,fv,type|PPMT:rate,per,nper,pv,fv,type|PV:rate,nper,pmt,fv,type|FV:rate,nper,pmt,pv,type"
    s = s & "|NPER:rate,pmt,pv,fv,type|RATE:nper,pmt,pv,fv,type,guess|NPV:rate;value|XNPV:rate,values,dates|IRR:values,guess|XIRR:values,dates,guess"
    s = s & "|MIRR:values,finance_rate,reinvest_rate|SLN:cost,salvage,life|DB:cost,salvage,life,period,month|DDB:cost,salvage,life,period,factor"
    s = s & "|EFFECT:nominal_rate,npery|NOMINAL:effect_rate,npery|CUMIPMT:rate,nper,pv,start_period,end_period,type|CUMPRINC:rate,nper,pv,start_period,end_period,type"
    s = s & "|DATE:year,month,day|EOMONTH:start_date,months|EDATE:start_date,months|DAYS:end_date,start_date|DATEDIF:start_date,end_date,unit|DATEVALUE:date_text"
    s = s & "|WEEKDAY:serial_number,return_type|WEEKNUM:serial_number,return_type|YEARFRAC:start_date,end_date,basis"
    s = s & "|NETWORKDAYS:start_date,end_date,holidays|WORKDAY:start_date,days,holidays"
    s = s & "|TEXT:value,format_text|LEFT:text,num_chars|RIGHT:text,num_chars|MID:text,start_num,num_chars|EXACT:text1,text2|REPT:text,number_times"
    s = s & "|FIND:find_text,within_text,start_num|SEARCH:find_text,within_text,start_num|SUBSTITUTE:text,old_text,new_text,instance_num"
    s = s & "|REPLACE:old_text,start_num,num_chars,new_text|TEXTJOIN:delimiter,ignore_empty;text"
    s = s & "|TEXTBEFORE:text,delimiter,instance_num,match_mode,match_end,if_not_found|TEXTAFTER:text,delimiter,instance_num,match_mode,match_end,if_not_found"
    s = s & "|FILTER:array,include,if_empty|SORT:array,sort_index,sort_order,by_col|SORTBY:array;by_array,sort_order|UNIQUE:array,by_col,exactly_once"
    s = s & "|SEQUENCE:rows,columns,start,step|TAKE:array,rows,columns|DROP:array,rows,columns|CHOOSECOLS:array;col_num|CHOOSEROWS:array;row_num|MMULT:array1,array2"
    For Each w In Split("SUM AVERAGE MIN MAX MEDIAN PRODUCT STDEV STDEV.S STDEV.P VAR VAR.S VAR.P")
        s = s & "|" & w & ":;number"
    Next w
    For Each w In Split("SUMPRODUCT VSTACK HSTACK"): s = s & "|" & w & ":;array": Next w
    For Each w In Split("COUNT COUNTA"): s = s & "|" & w & ":;value": Next w
    For Each w In Split("AND OR XOR"): s = s & "|" & w & ":;logical": Next w
    For Each w In Split("CONCAT CONCATENATE"): s = s & "|" & w & ":;text": Next w
    For Each w In Split("ROUND ROUNDUP ROUNDDOWN TRUNC"): s = s & "|" & w & ":number,num_digits": Next w
    For Each w In Split("ABS INT SIGN SQRT EXP LN LOG10"): s = s & "|" & w & ":number": Next w
    For Each w In Split("LEN TRIM UPPER LOWER PROPER VALUE CLEAN"): s = s & "|" & w & ":text": Next w
    For Each w In Split("ISBLANK ISERROR ISERR ISNA ISNUMBER ISTEXT ISLOGICAL N T"): s = s & "|" & w & ":value": Next w
    For Each w In Split("YEAR MONTH DAY HOUR MINUTE SECOND"): s = s & "|" & w & ":serial_number": Next w
    For Each w In Split("ROWS COLUMNS TRANSPOSE"): s = s & "|" & w & ":array": Next w
    For Each w In Split("ROW COLUMN"): s = s & "|" & w & ":reference": Next w
    ArgSpecs = s & "|"
End Function

' ---------- which branch was used, and which cells a SUMIF used ----------

Public Sub EX_Explain(ByVal cell As Range)
    Dim k As Long, p As Long
    mEnd = Timer + EXPLAIN_SECONDS
    For k = 1 To mN                                   ' a function always comes after the one it sits in
        p = EX_F(k).Parent
        If p > 0 Then EX_F(k).Off = Not EX_IsUsed(p, EX_F(k).ParentArg)
        If Not EX_F(k).Off And Not TimeUp() Then
            Select Case EX_F(k).Name
                Case "IF", "IFS", "CHOOSE", "SWITCH", "IFERROR", "IFNA"
                    FindBranch k, cell
                Case "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS"
                    FindHits k, cell
            End Select
        End If
    Next k
End Sub

Private Function TimeUp() As Boolean
    TimeUp = Timer > mEnd Or Timer < mEnd - 2 * EXPLAIN_SECONDS       ' the second part: past midnight
End Function

Private Sub FindBranch(ByVal k As Long, ByVal cell As Range)
    Dim v As Variant, w As Variant, yes As Long, j As Long, n As Long, skip As String, hit As Long
    n = EX_F(k).Args
    Select Case EX_F(k).Name
        Case "IF"
            If Not OneValue(k, 1, cell, v) Then Exit Sub
            yes = YesNo(v)
            If yes = 0 Then Exit Sub
            If yes = 2 Then
                EX_F(k).Unused = ",2,3,": EX_F(k).Note = "test gives an error"
            Else
                EX_F(k).Unused = IIf(yes = 1, ",3,", ",2,"): EX_F(k).Note = "test is " & IIf(yes = 1, "TRUE", "FALSE")
            End If
        Case "IFS"
            For j = 1 To n - 1 Step 2
                If hit > 0 Then
                    skip = skip & j & "," & (j + 1) & ","
                Else
                    If TimeUp() Then Exit Sub
                    If Not OneValue(k, j, cell, v) Then Exit Sub
                    yes = YesNo(v)
                    If yes = 0 Then Exit Sub
                    If yes <> 1 Then skip = skip & (j + 1) & ","
                    If yes > 0 Then hit = j
                End If
            Next j
            EX_F(k).Unused = "," & skip
            If hit = 0 Then
                EX_F(k).Note = "no test is TRUE"
            Else
                EX_F(k).Note = "test " & (hit \ 2 + 1) & IIf(yes = 2, " gives an error", " is TRUE")
            End If
        Case "CHOOSE"
            If Not OneValue(k, 1, cell, v) Then Exit Sub
            If IsError(v) Then Exit Sub
            If Not IsNumeric(v) Then Exit Sub
            hit = Fix(v)
            If hit < 1 Or hit > n - 1 Then Exit Sub
            For j = 1 To n - 1
                If j <> hit Then skip = skip & (j + 1) & ","
            Next j
            EX_F(k).Unused = "," & skip: EX_F(k).Note = "used value" & hit
        Case "SWITCH"
            If Not OneValue(k, 1, cell, v) Then Exit Sub
            If IsError(v) Then Exit Sub
            For j = 2 To n - 1 Step 2
                If hit > 0 Then
                    skip = skip & j & "," & (j + 1) & ","
                Else
                    If TimeUp() Then Exit Sub
                    If Not OneValue(k, j, cell, w) Then Exit Sub
                    If IsError(w) Then Exit Sub
                    If SameValue(v, w) Then hit = j Else skip = skip & (j + 1) & ","
                End If
            Next j
            If hit > 0 And n Mod 2 = 0 Then skip = skip & n & ","
            EX_F(k).Unused = "," & skip
            If hit > 0 Then
                EX_F(k).Note = "used result" & (hit \ 2)
            Else
                EX_F(k).Note = IIf(n Mod 2 = 0, "used the default", "no value matches")
            End If
        Case "IFERROR", "IFNA"
            If Not OneValue(k, 1, cell, v) Then Exit Sub
            yes = 0
            If IsError(v) Then
                If EX_F(k).Name = "IFERROR" Then yes = 1 Else If v = CVErr(xlErrNA) Then yes = 1
            End If
            If yes = 1 Then
                EX_F(k).Note = "value gives an error"
            Else
                EX_F(k).Unused = ",2,": EX_F(k).Note = "no error"
            End If
    End Select
End Sub

' 1 yes, -1 no, 2 an error, 0 can't tell
Private Function YesNo(ByVal v As Variant) As Long
    If IsError(v) Then YesNo = 2: Exit Function
    If VarType(v) = vbString Then
        If UCase$(v) = "TRUE" Then YesNo = 1
        If UCase$(v) = "FALSE" Then YesNo = -1
        Exit Function
    End If
    YesNo = IIf(CBool(v), 1, -1)                      ' an empty cell counts as no
End Function

Private Function SameValue(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsEmpty(a) Then a = IIf(VarType(b) = vbString, "", 0)
    If IsEmpty(b) Then b = IIf(VarType(a) = vbString, "", 0)
    If (VarType(a) = vbString) <> (VarType(b) = vbString) Then Exit Function
    If (VarType(a) = vbBoolean) <> (VarType(b) = vbBoolean) Then Exit Function
    If VarType(a) = vbString Then SameValue = StrComp(a, b, vbTextCompare) = 0 Else SameValue = (a = b)
End Function

' Works out one argument. False when it gives a list, or can't be worked out safely and quickly.
Private Function OneValue(ByVal k As Long, ByVal j As Long, ByVal cell As Range, ByRef v As Variant) As Boolean
    Dim t As String, r As Range, a As Variant, item As Variant, n As Long
    t = EX_ArgText(k, j)
    If Len(t) = 0 Then v = Empty: OneValue = True: Exit Function
    If Not EX_CanWorkOut(k, t, cell) Then Exit Function
    Set r = TryRange(cell.Worksheet, t)
    If Not r Is Nothing Then
        If r.CountLarge = 1 Then v = r.Value2: OneValue = True
        Exit Function
    End If
    On Error GoTo Unknown
    a = cell.Worksheet.Evaluate(t)
    If IsArray(a) Then
        For Each item In a                            ' arithmetic often gives a list of one value
            n = n + 1
            If n > 1 Then Exit Function
            v = item
        Next item
        OneValue = (n = 1)
    Else
        v = a
        OneValue = True
    End If
Unknown:
End Function

' Fills in what depends on the cell, then checks that the text is harmless, short and quick to work out.
Public Function EX_CanWorkOut(ByVal k As Long, ByRef t As String, ByVal cell As Range) As Boolean
    Dim tok As Variant, r As Range, cells As Double, p As Long, j As Long, names As String
    p = k
    Do While p > 0                                    ' names made by LET and LAMBDA mean nothing outside them
        If EX_F(p).Name = "LET" Or EX_F(p).Name = "LAMBDA" Then
            For j = 1 To EX_F(p).Args
                names = names & "|" & UCase$(EX_ArgText(p, j)) & "|"
            Next j
        End If
        p = EX_F(p).Parent
    Loop
    t = InPlace(t, cell)
    If Len(t) > 255 Then Exit Function                ' Excel can't work out longer text
    If Not SafeToEvaluate(t, cell.Worksheet) Then Exit Function
    For Each tok In ExtractRefs("=" & t)
        If Not tok(3) Then
            If Len(names) > 0 Then If InStr(names, "|" & UCase$(tok(0)) & "|") > 0 Then Exit Function
            Set r = RangeOf(CStr(tok(0)), cell)
            If Not r Is Nothing Then cells = cells + InUse(r)
            If cells > MAX_EVAL_CELLS Then Exit Function
        End If
    Next tok
    EX_CanWorkOut = True
End Function

' How many cells of a range lie in the part of the sheet that is in use.
Private Function InUse(ByVal r As Range) As Double
    Dim u As Range
    If r.CountLarge < 1000 Then InUse = r.CountLarge: Exit Function
    Set u = Application.Intersect(r, r.Worksheet.UsedRange)
    If Not u Is Nothing Then InUse = u.CountLarge
End Function

' ---------- the cells a SUMIF used ----------

' Excel counts the matches in the whole range, then in halves of it, and so on. That finds the
' matching cells by Excel's own rules without reading a single cell here.
Private Sub FindHits(ByVal k As Long, ByVal cell As Range)
    Dim vals As Range, first As Long, j As Long, h As Long, w As Long, total As Variant, r As Range, b As Long
    On Error GoTo GiveUp
    Select Case EX_F(k).Name
        Case "SUMIF", "AVERAGEIF"
            Set vals = ArgRange(k, IIf(Len(EX_ArgText(k, 3)) > 0, 3, 1), cell): first = 1: mPairs = 1
        Case "COUNTIF"
            Set vals = ArgRange(k, 1, cell): first = 1: mPairs = 1
        Case "COUNTIFS"
            Set vals = ArgRange(k, 1, cell): first = 1: mPairs = EX_F(k).Args \ 2
        Case Else
            Set vals = ArgRange(k, 1, cell): first = 2: mPairs = (EX_F(k).Args - 1) \ 2
    End Select
    If vals Is Nothing Or mPairs < 1 Or mPairs > MAX_PAIRS Then Exit Sub
    For j = 1 To mPairs
        Set mCr(j) = ArgRange(k, first + 2 * (j - 1), cell)
        If mCr(j) Is Nothing Then Exit Sub
        If mCr(j).Areas.Count > 1 Then Exit Sub
        If mCr(j).Rows.Count <> mCr(1).Rows.Count Or mCr(j).Columns.Count <> mCr(1).Columns.Count Then Exit Sub
        If Not Criterion(k, first + 2 * (j - 1) + 1, cell, mCv(j)) Then Exit Sub
    Next j
    If first = 2 Then If vals.Rows.Count <> mCr(1).Rows.Count Or vals.Columns.Count <> mCr(1).Columns.Count Then Exit Sub

    ' Leave out the unused part of whole columns and rows.
    h = Used(vals, True): w = Used(vals, False)
    For j = 1 To mPairs
        If Used(mCr(j), True) > h Then h = Used(mCr(j), True)
        If Used(mCr(j), False) > w Then w = Used(mCr(j), False)
    Next j
    If h > mCr(1).Rows.Count Then h = mCr(1).Rows.Count
    If w > mCr(1).Columns.Count Then w = mCr(1).Columns.Count
    If h < 1 Or w < 1 Then Exit Sub

    total = Matches(1, 1, h, w)
    If IsError(total) Then Exit Sub
    mBlocks = 0: mCut = False
    ReDim mBlk(1 To 4, 1 To MAX_BLOCKS)
    Dig 1, 1, h, w, total
    For b = 1 To mBlocks
        Set r = vals.Cells(mBlk(1, b), mBlk(2, b)).Resize(mBlk(3, b), mBlk(4, b))
        If EX_F(k).Hits Is Nothing Then Set EX_F(k).Hits = r Else Set EX_F(k).Hits = Application.Union(EX_F(k).Hits, r)
    Next b
    EX_F(k).HitCount = total
    EX_F(k).HitOf = CDbl(h) * w
    EX_F(k).HitsCut = mCut
    EX_F(k).HitsWide = w > 1
    Exit Sub
GiveUp:
    Set EX_F(k).Hits = Nothing
End Sub

Private Sub Dig(ByVal r As Long, ByVal c As Long, ByVal h As Long, ByVal w As Long, ByVal n As Double)
    Dim half As Long, m As Variant
    If n = 0 Or mCut Then Exit Sub
    If n = CDbl(h) * w Then AddBlock r, c, h, w: Exit Sub
    If TimeUp() Then mCut = True: Exit Sub
    If h >= w Then
        half = h \ 2
        m = Matches(r, c, half, w)
        If IsError(m) Then mCut = True: Exit Sub
        Dig r, c, half, w, m
        Dig r + half, c, h - half, w, n - m
    Else
        half = w \ 2
        m = Matches(r, c, h, half)
        If IsError(m) Then mCut = True: Exit Sub
        Dig r, c, h, half, m
        Dig r, c + half, h, w - half, n - m
    End If
End Sub

Private Sub AddBlock(ByVal r As Long, ByVal c As Long, ByVal h As Long, ByVal w As Long)
    If mBlocks > 0 Then                               ' continue the block above
        If mBlk(1, mBlocks) + mBlk(3, mBlocks) = r And mBlk(2, mBlocks) = c And mBlk(4, mBlocks) = w Then
            mBlk(3, mBlocks) = mBlk(3, mBlocks) + h
            Exit Sub
        ElseIf mBlk(2, mBlocks) + mBlk(4, mBlocks) = c And mBlk(1, mBlocks) = r And mBlk(3, mBlocks) = h Then
            mBlk(4, mBlocks) = mBlk(4, mBlocks) + w
            Exit Sub
        End If
    End If
    If mBlocks = MAX_BLOCKS Then mCut = True: Exit Sub
    mBlocks = mBlocks + 1
    mBlk(1, mBlocks) = r: mBlk(2, mBlocks) = c: mBlk(3, mBlocks) = h: mBlk(4, mBlocks) = w
End Sub

Private Function Matches(ByVal r As Long, ByVal c As Long, ByVal h As Long, ByVal w As Long) As Variant
    Dim a(1 To MAX_PAIRS) As Range, j As Long
    For j = 1 To mPairs
        Set a(j) = mCr(j).Cells(r, c).Resize(h, w)
    Next j
    With Application
        Select Case mPairs
            Case 1: Matches = .CountIfs(a(1), mCv(1))
            Case 2: Matches = .CountIfs(a(1), mCv(1), a(2), mCv(2))
            Case 3: Matches = .CountIfs(a(1), mCv(1), a(2), mCv(2), a(3), mCv(3))
            Case 4: Matches = .CountIfs(a(1), mCv(1), a(2), mCv(2), a(3), mCv(3), a(4), mCv(4))
            Case 5: Matches = .CountIfs(a(1), mCv(1), a(2), mCv(2), a(3), mCv(3), a(4), mCv(4), a(5), mCv(5))
            Case 6: Matches = .CountIfs(a(1), mCv(1), a(2), mCv(2), a(3), mCv(3), a(4), mCv(4), a(5), mCv(5), a(6), mCv(6))
            Case 7: Matches = .CountIfs(a(1), mCv(1), a(2), mCv(2), a(3), mCv(3), a(4), mCv(4), a(5), mCv(5), a(6), mCv(6), a(7), mCv(7))
            Case 8: Matches = .CountIfs(a(1), mCv(1), a(2), mCv(2), a(3), mCv(3), a(4), mCv(4), a(5), mCv(5), a(6), mCv(6), a(7), mCv(7), a(8), mCv(8))
        End Select
    End With
End Function

Private Function ArgRange(ByVal k As Long, ByVal j As Long, ByVal cell As Range) As Range
    Dim t As String
    t = EX_ArgText(k, j)
    If Len(t) = 0 Then Exit Function
    If EX_CanWorkOut(k, t, cell) Then
        Set ArgRange = RangeOf(t, cell)
    ElseIf Len(t) <= 255 And InStr(t, "(") = 0 Then
        Set ArgRange = RangeOf(t, cell)               ' a plain range may be large: it is only pointed at
    End If
End Function

' A cell is handed over as it is: Excel treats an empty one in its own way.
Private Function Criterion(ByVal k As Long, ByVal j As Long, ByVal cell As Range, ByRef v As Variant) As Boolean
    Dim r As Range, x As Variant
    Set r = ArgRange(k, j, cell)
    If Not r Is Nothing Then
        If r.CountLarge = 1 Then Set v = r: Criterion = True
    ElseIf OneValue(k, j, cell, x) Then
        If Not IsError(x) Then v = x: Criterion = True
    End If
End Function

' Rows or columns of a range up to the end of the part of the sheet that is in use.
Private Function Used(ByVal r As Range, ByVal byRow As Boolean) As Long
    With r.Worksheet.UsedRange
        If byRow Then
            Used = .Row + .Rows.Count - r.Row
            If Used > r.Rows.Count Then Used = r.Rows.Count
        Else
            Used = .Column + .Columns.Count - r.Column
            If Used > r.Columns.Count Then Used = r.Columns.Count
        End If
    End With
    If Used < 0 Then Used = 0
End Function

' ---------- used by the automated tests ----------

' Every reference with its function and argument ("-" when unused), then what was found out about each function.
Public Function EX_Test(ByVal cell As Range) As String
    Dim tok As Variant, k As Long, j As Long, s As String, r As Range
    EX_Read cell.Formula2
    EX_Explain cell
    For Each tok In ExtractRefs(mText)
        If Not tok(3) Then
            EX_Where tok(1), k, j
            Set r = RangeOf(CStr(tok(0)), cell)
            If Not r Is Nothing Then s = s & " | " & IIf(EX_IsUsed(k, j), "", "-") & EX_F(k).Name & "." & EX_ArgName(k, j) & "=" & tok(0)
        End If
    Next tok
    For k = 1 To mN
        If Len(EX_F(k).Note) > 0 Then s = s & " | " & EX_F(k).Name & ": " & EX_F(k).Note
        If EX_F(k).HitOf > 0 Then
            s = s & " | " & EX_F(k).Name & " used "
            If EX_F(k).Hits Is Nothing Then s = s & "nothing" Else s = s & EX_F(k).Hits.Address(False, False)
            s = s & " (" & EX_F(k).HitCount & " of " & EX_F(k).HitOf & IIf(EX_F(k).HitsCut, ", first ones only", "") & ")"
        End If
    Next k
    EX_Forget
    EX_Test = Mid$(s, 4)
End Function

' The total of the cells found for the first SUMIF, to compare with the formula's own answer.
Public Function EX_Test_Sum(ByVal cell As Range) As Variant
    EX_Read cell.Formula2
    EX_Explain cell
    EX_Test_Sum = 0
    If EX_F(1).HitOf = 0 Then EX_Test_Sum = "not found"
    If EX_F(1).HitsCut Then EX_Test_Sum = "cut"
    If Not EX_F(1).Hits Is Nothing And Not EX_F(1).HitsCut Then EX_Test_Sum = Application.Sum(EX_F(1).Hits)
    EX_Forget
End Function
