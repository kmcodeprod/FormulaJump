Attribute VB_Name = "modFormulaJump"
Option Explicit
' FormulaJump: double-click a formula cell and choose which linked cell to go to.

#If VBA7 Then
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#Else
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#End If

Private Const BAR_NAME As String = "FormulaJumpMenu"
Private Const APP_TITLE As String = "FormulaJump"
Private Const MAX_ITEMS As Long = 30
Private Const MAX_HISTORY As Long = 50

Private Type TLink
    Label As String
    Target As Range        ' set when the source is open
    IsClosed As Boolean    ' source workbook is not open
    FilePath As String
    SheetName As String
    RefText As String      ' cell address or defined name in the closed workbook
End Type

Private mLinks() As TLink
Private mCount As Long
Private mHistory As Collection
Private mEvents As clsAppEvents

' ---------- start / stop ----------

Public Sub FJ_Start()
    Set mEvents = New clsAppEvents
    Set mEvents.App = Application
    If mHistory Is Nothing Then Set mHistory = New Collection
    Application.OnKey "^+{BACKSPACE}", MacroRef("FJ_Back")
End Sub

Public Sub FJ_Stop()
    On Error Resume Next
    Set mEvents = Nothing
    Application.OnKey "^+{BACKSPACE}"
    Application.CommandBars(BAR_NAME).Delete
End Sub

Private Function MacroRef(ByVal macro As String) As String
    MacroRef = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macro
End Function

' ---------- called on double-click ----------

' Returns True when the double-click was handled here.
Public Function FJ_HandleDoubleClick(ByVal cell As Range) As Boolean
    On Error GoTo Fail
    If Not cell.HasFormula Then Exit Function
    CollectLinks cell
    If mCount = 0 Then Exit Function
    FJ_HandleDoubleClick = True
    If mCount = 1 Then
        GoToLink 1
    Else
        ShowMenu cell
    End If
    Exit Function
Fail:
    MsgBox "Could not read the links in this formula." & vbLf & Err.Description, vbExclamation, APP_TITLE
End Function

Private Sub ShowMenu(ByVal cell As Range)
    Dim bar As CommandBar, btn As CommandBarButton, i As Long, x As Long, y As Long, t As Single

    On Error Resume Next
    Application.CommandBars(BAR_NAME).Delete
    On Error GoTo 0

    Set bar = Application.CommandBars.Add(Name:=BAR_NAME, Position:=msoBarPopup, Temporary:=True)
    For i = 1 To mCount
        If i > MAX_ITEMS Then Exit For
        Set btn = bar.Controls.Add(Type:=msoControlButton, Temporary:=True)
        btn.Caption = IIf(i <= 9, "&" & i & "   ", i & "   ") & Replace(mLinks(i).Label, "&", "&&")
        btn.Parameter = CStr(i)
        btn.OnAction = MacroRef("FJ_MenuClick")
    Next i
    If mCount > MAX_ITEMS Then
        Set btn = bar.Controls.Add(Type:=msoControlButton, Temporary:=True)
        btn.Caption = "... and " & (mCount - MAX_ITEMS) & " more"
        btn.Enabled = False
    End If
    If mHistory.Count > 0 Then
        Set btn = bar.Controls.Add(Type:=msoControlButton, Temporary:=True)
        btn.Caption = "&Back   (Ctrl+Shift+Backspace)"
        btn.BeginGroup = True
        btn.OnAction = MacroRef("FJ_Back")
    End If

    ' Let the double-click finish, so releasing the button cannot pick an item.
    t = Timer
    Do While (GetAsyncKeyState(1) And &H8000) <> 0
        DoEvents
        If Abs(Timer - t) > 1 Then Exit Do
    Loop

    On Error GoTo AtCursor
    x = ActiveWindow.ActivePane.PointsToScreenPixelsX(cell.Left)
    y = ActiveWindow.ActivePane.PointsToScreenPixelsY(cell.Top + cell.MergeArea.Height)
    bar.ShowPopup x, y
    Exit Sub
AtCursor:
    bar.ShowPopup
End Sub

Public Sub FJ_MenuClick()
    GoToLink CLng(Application.CommandBars.ActionControl.Parameter)
End Sub

' ---------- navigation ----------

Private Sub GoToLink(ByVal i As Long)
    Dim rng As Range, origin As Variant
    On Error GoTo Fail
    origin = Array(ActiveWorkbook.Name, ActiveSheet.Name, ActiveCell.Address)
    If mLinks(i).IsClosed Then
        Set rng = OpenSource(mLinks(i))
    Else
        Set rng = mLinks(i).Target
    End If
    If rng Is Nothing Then Exit Sub
    If JumpTo(rng) Then
        mHistory.Add origin
        If mHistory.Count > MAX_HISTORY Then mHistory.Remove 1
    End If
    Exit Sub
Fail:
    MsgBox "Could not go to " & mLinks(i).Label & vbLf & vbLf & Err.Description, vbExclamation, APP_TITLE
End Sub

Private Function JumpTo(ByVal rng As Range) As Boolean
    If rng.Worksheet.Visible <> xlSheetVisible Then
        If MsgBox("The sheet '" & rng.Worksheet.Name & "' is hidden. Unhide it?", _
                  vbQuestion + vbYesNo, APP_TITLE) <> vbYes Then Exit Function
        rng.Worksheet.Visible = xlSheetVisible
    End If
    Application.Goto rng
    JumpTo = True
End Function

Private Function OpenSource(ByRef lk As TLink) As Range
    Dim wb As Workbook, fileName As String
    fileName = Mid$(lk.FilePath, InStrRev(Replace(lk.FilePath, "/", "\"), "\") + 1)

    On Error Resume Next
    Set wb = Workbooks(fileName)
    On Error GoTo 0
    If Not wb Is Nothing Then
        If StrComp(wb.FullName, lk.FilePath, vbTextCompare) <> 0 Then
            MsgBox "A different file called " & fileName & " is already open. Close it first." & vbLf & vbLf & _
                   "The formula needs:" & vbLf & lk.FilePath, vbExclamation, APP_TITLE
            Exit Function
        End If
    Else
        If InStr(lk.FilePath, "://") = 0 Then
            If Not CreateObject("Scripting.FileSystemObject").FileExists(lk.FilePath) Then
                MsgBox "The linked file was not found. It may have been moved or renamed:" & vbLf & vbLf & _
                       lk.FilePath, vbExclamation, APP_TITLE
                Exit Function
            End If
        End If
        Set wb = Workbooks.Open(Filename:=lk.FilePath, UpdateLinks:=0, ReadOnly:=True)
    End If

    If Len(lk.SheetName) > 0 Then
        Set OpenSource = wb.Worksheets(lk.SheetName).Range(lk.RefText)
    Else
        Set OpenSource = wb.Names(lk.RefText).RefersToRange
    End If
End Function

Public Sub FJ_Back()
    Dim h As Variant
    On Error GoTo Fail
    If mHistory Is Nothing Then Exit Sub
    If mHistory.Count = 0 Then Exit Sub
    h = mHistory(mHistory.Count)
    mHistory.Remove mHistory.Count
    Application.Goto Workbooks(h(0)).Worksheets(h(1)).Range(h(2))
    Exit Sub
Fail:
    MsgBox "Could not go back. The workbook or sheet may have been closed or renamed.", vbExclamation, APP_TITLE
End Sub

' ---------- reading the formula ----------

Private Sub CollectLinks(ByVal cell As Range)
    Dim f As String, tok As Variant, seen As Object, lk As TLink
    mCount = 0
    ReDim mLinks(1 To 1)
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    f = FormulaText(cell)
    For Each tok In ExtractRefs(f)
        If ResolveLink(CStr(tok), cell, lk) Then
            If Not seen.Exists(lk.Label) Then
                seen.Add lk.Label, True
                mCount = mCount + 1
                ReDim Preserve mLinks(1 To mCount)
                mLinks(mCount) = lk
            End If
        End If
    Next tok
End Sub

Private Function FormulaText(ByVal cell As Range) As String
    Dim o As Object
    Set o = cell
    On Error Resume Next
    FormulaText = o.Formula2          ' Microsoft 365 / 2021
    If Err.Number <> 0 Or Len(FormulaText) = 0 Then FormulaText = cell.Formula
End Function

Private Function ResolveLink(ByVal tok As String, ByVal cell As Range, ByRef lk As TLink) As Boolean
    Dim blank As TLink, p As Long, prefix As String, ref As String, b1 As Long, b2 As Long
    Dim rng As Range, evalText As String, addr As String, is3D As Boolean, plain As String
    lk = blank
    If Left$(tok, 1) = "[" And BangPos(tok) = 0 Then     ' [@Amt] inside a table
        If cell.ListObject Is Nothing Then Exit Function
        tok = cell.ListObject.Name & tok
    End If
    evalText = tok

    p = BangPos(tok)
    If p > 0 Then
        prefix = Left$(tok, p - 1)
        ref = Mid$(tok, p + 1)
        If Left$(prefix, 1) = "'" Then prefix = Replace(Mid$(prefix, 2, Len(prefix) - 2), "''", "'")

        ' A folder or web path in front of the name means the source is closed.
        If InStr(prefix, "\") > 0 Or InStr(prefix, "/") > 0 Then
            lk.IsClosed = True
            lk.RefText = Replace(ref, "$", "")
            b2 = InStrRev(prefix, "]")
            If b2 > 0 Then
                b1 = InStrRev(prefix, "[", b2)
                lk.FilePath = Left$(prefix, b1 - 1) & Mid$(prefix, b1 + 1, b2 - b1 - 1)
                lk.SheetName = Mid$(prefix, b2 + 1)
                If InStr(lk.SheetName, ":") > 0 Then lk.SheetName = Left$(lk.SheetName, InStr(lk.SheetName, ":") - 1)
                lk.Label = Mid$(prefix, b1) & "!" & lk.RefText
            Else
                lk.FilePath = prefix
                lk.RefText = ref
                lk.Label = Mid$(prefix, InStrRev(Replace(prefix, "/", "\"), "\") + 1) & "!" & ref
            End If
            lk.Label = lk.Label & "   (closed, opens read-only)"
            ResolveLink = True
            Exit Function
        End If

        ' Jan:Mar!B5 covers several sheets: go to the first one.
        If InStr(prefix, ":") > 0 Then
            is3D = True
            prefix = Left$(prefix, InStr(prefix, ":") - 1)
            evalText = "'" & Replace(prefix, "'", "''") & "'!" & ref
        End If
    End If

    If InStr(1, tok, "[#This Row]", vbTextCompare) > 0 Or InStr(tok, "[@") > 0 Then
        ' Table1[[#This Row],[Col]] -> the column, limited to this cell's row
        evalText = Replace(tok, "[#This Row],", "", 1, -1, vbTextCompare)
        evalText = Replace(evalText, "[[#This Row]]", "", 1, -1, vbTextCompare)
        evalText = Replace(evalText, "[#This Row]", "", 1, -1, vbTextCompare)
        evalText = Replace(Replace(evalText, "[@]", ""), "[@", "[")
        If InStr(evalText, ":") = 0 Then evalText = Replace(Replace(evalText, "[[", "["), "]]", "]")
        Set rng = TryRange(cell.Worksheet, evalText)
        If Not rng Is Nothing Then Set rng = Application.Intersect(rng, cell.EntireRow)
    Else
        Set rng = TryRange(cell.Worksheet, evalText)
    End If
    If rng Is Nothing Then Exit Function      ' LET variables, constants, broken names

    Set lk.Target = rng
    addr = ShortAddress(rng, cell)
    plain = Replace(Replace(tok, "$", ""), "'", "")
    If is3D Then
        lk.Label = plain & "   (goes to " & prefix & ")"
    ElseIf StrComp(plain, Replace(addr, "'", ""), vbTextCompare) = 0 _
        Or StrComp(Mid$(plain, InStrRev(plain, "!") + 1), rng.Address(False, False), vbTextCompare) = 0 Then
        lk.Label = addr & ValueText(rng)
    Else
        lk.Label = Replace(Replace(tok, "[[#This Row],[", "[@"), "]]", "]") & "  >  " & addr & ValueText(rng)
    End If
    ResolveLink = True
End Function

Private Function TryRange(ByVal ws As Worksheet, ByVal txt As String) As Range
    On Error Resume Next
    Set TryRange = ws.Evaluate(txt)
End Function

Private Function ShortAddress(ByVal rng As Range, ByVal origin As Range) As String
    ShortAddress = rng.Address(False, False)
    If Not rng.Worksheet.Parent Is origin.Worksheet.Parent Then
        ShortAddress = "[" & rng.Worksheet.Parent.Name & "]" & rng.Worksheet.Name & "!" & ShortAddress
    ElseIf Not rng.Worksheet Is origin.Worksheet Then
        ShortAddress = rng.Worksheet.Name & "!" & ShortAddress
    End If
End Function

Private Function ValueText(ByVal rng As Range) As String
    Dim s As String
    If rng.CountLarge > 1 Then
        ValueText = "   (" & Format$(rng.CountLarge, "#,##0") & " cells)"
        Exit Function
    End If
    If IsEmpty(rng.Value) Then
        s = "(empty)"
    Else
        s = Trim$(rng.Text)
        If Left$(s, 2) = "##" Or Len(s) = 0 Then s = CStr(rng.Value2)   ' column too narrow
    End If
    If Len(s) > 40 Then s = Left$(s, 40) & "..."
    ValueText = "   =   " & s
End Function

Private Function BangPos(ByVal tok As String) As Long
    Dim i As Long
    If Left$(tok, 1) = "'" Then
        i = SkipQuoted(tok, 1, "'")
        If Mid$(tok, i, 1) = "!" Then BangPos = i
    ElseIf InStr(tok, "[") > 1 And InStr(tok, "!") > InStr(tok, "[") Then
        BangPos = 0                            ' table column containing "!"
    Else
        BangPos = InStr(tok, "!")
    End If
End Function

' Splits a formula into the references and names it uses, in order.
Private Function ExtractRefs(ByVal f As String) As Collection
    Dim out As New Collection, i As Long, n As Long, c As String, s As Long, j As Long, w As String
    n = Len(f)
    i = 2
    Do While i <= n
        c = Mid$(f, i, 1)
        If c = """" Then
            i = SkipQuoted(f, i, """")
        ElseIf c = "{" Then
            i = SkipArray(f, i)
        ElseIf c = "#" Then
            i = SkipError(f, i)
        ElseIf c = "'" Then
            s = i
            i = SkipQuoted(f, i, "'")
            If Mid$(f, i, 1) = "!" Then i = ReadRef(f, s, i + 1, out)
        ElseIf c = "[" Then
            s = i
            i = SkipBrackets(f, i)
            If Not IsWordChar(Mid$(f, i, 1)) Then out.Add Mid$(f, s, i - s)    ' [@Amt] inside a table
            i = SkipWord(f, i)
            If Mid$(f, i, 1) = ":" Then i = SkipWord(f, i + 1)
            If Mid$(f, i, 1) = "!" Then i = ReadRef(f, s, i + 1, out)
        ElseIf IsWordChar(c) Then
            s = i
            i = SkipWord(f, i)
            If Mid$(f, i, 1) = "!" Then
                i = ReadRef(f, s, i + 1, out)
            Else
                If Mid$(f, i, 1) = ":" Then
                    j = SkipWord(f, i + 1)
                    If Mid$(f, j, 1) = "!" And j > i + 1 Then    ' Jan:Mar!B5
                        i = ReadRef(f, s, j + 1, out)
                        GoTo NextToken
                    End If
                End If
                i = ReadRef(f, s, s, out)
            End If
        Else
            i = i + 1
        End If
NextToken:
    Loop
    Set ExtractRefs = out
End Function

' Reads the part after any sheet prefix, starting at p. The token starts at s.
Private Function ReadRef(ByVal f As String, ByVal s As Long, ByVal p As Long, ByVal out As Collection) As Long
    Dim i As Long, j As Long, w As String
    If Mid$(f, p, 1) = "#" Then ReadRef = SkipError(f, p): Exit Function
    i = SkipWord(f, p)
    If i = p Then ReadRef = p + 1: Exit Function
    w = Mid$(f, p, i - p)
    Select Case Mid$(f, i, 1)
        Case "("                                ' a function, not a reference
            ReadRef = i + 1
            Exit Function
        Case "["                                ' table reference
            i = SkipBrackets(f, i)
        Case ":"
            j = SkipWord(f, i + 1)
            If j > i + 1 And Mid$(f, j, 1) <> "(" And Mid$(f, j, 1) <> "!" Then i = j
    End Select
    If Mid$(f, i, 1) = "#" Then i = i + 1       ' spill range A1#
    If s < p Or Not IsConstant(Mid$(f, s, i - s)) Then out.Add Mid$(f, s, i - s)
    ReadRef = i
End Function

Private Function IsConstant(ByVal w As String) As Boolean
    If InStr(w, ":") > 0 Then Exit Function
    If Left$(w, 1) Like "[0-9.]" Then IsConstant = True
    If UCase$(w) = "TRUE" Or UCase$(w) = "FALSE" Then IsConstant = True
End Function

Private Function IsWordChar(ByVal c As String) As Boolean
    If Len(c) = 0 Then Exit Function
    IsWordChar = (c Like "[A-Za-z0-9_.$\?]") Or AscW(c) > 127 Or AscW(c) < 0
End Function

Private Function SkipWord(ByVal f As String, ByVal i As Long) As Long
    Do While IsWordChar(Mid$(f, i, 1))
        i = i + 1
    Loop
    SkipWord = i
End Function

' i is on the opening quote; returns the position after the closing one.
Private Function SkipQuoted(ByVal f As String, ByVal i As Long, ByVal q As String) As Long
    i = i + 1
    Do While i <= Len(f)
        If Mid$(f, i, 1) = q Then
            If Mid$(f, i + 1, 1) = q Then
                i = i + 1
            Else
                SkipQuoted = i + 1
                Exit Function
            End If
        End If
        i = i + 1
    Loop
    SkipQuoted = i
End Function

Private Function SkipArray(ByVal f As String, ByVal i As Long) As Long
    Do While i <= Len(f)
        If Mid$(f, i, 1) = """" Then
            i = SkipQuoted(f, i, """")
        ElseIf Mid$(f, i, 1) = "}" Then
            Exit Do
        Else
            i = i + 1
        End If
    Loop
    SkipArray = i + 1
End Function

Private Function SkipBrackets(ByVal f As String, ByVal i As Long) As Long
    Dim depth As Long, c As String
    Do While i <= Len(f)
        c = Mid$(f, i, 1)
        If c = "'" Then
            i = i + 1                           ' escaped character in a column name
        ElseIf c = "[" Then
            depth = depth + 1
        ElseIf c = "]" Then
            depth = depth - 1
            If depth = 0 Then SkipBrackets = i + 1: Exit Function
        End If
        i = i + 1
    Loop
    SkipBrackets = i
End Function

Private Function SkipError(ByVal f As String, ByVal i As Long) As Long
    Dim e As Variant
    For Each e In Array("#REF!", "#N/A", "#NAME?", "#VALUE!", "#DIV/0!", "#NUM!", "#NULL!", "#SPILL!", "#CALC!")
        If StrComp(Mid$(f, i, Len(e)), e, vbTextCompare) = 0 Then
            i = i + Len(e)
            If e = "#REF!" Then i = SkipWord(f, i)
            SkipError = i
            Exit Function
        End If
    Next e
    SkipError = i + 1
End Function

' ---------- used by the automated test ----------

Public Function FJ_Test_List(ByVal cell As Range) As String
    Dim i As Long
    CollectLinks cell
    For i = 1 To mCount
        FJ_Test_List = FJ_Test_List & IIf(i > 1, " | ", "") & mLinks(i).Label
    Next i
End Function

Public Function FJ_Test_Go(ByVal cell As Range, ByVal i As Long) As String
    Application.Goto cell
    CollectLinks cell
    GoToLink i
    FJ_Test_Go = FJ_Test_Where()
End Function

Public Function FJ_Test_Where() As String
    FJ_Test_Where = "[" & ActiveWorkbook.Name & "]" & ActiveSheet.Name & "!" & Selection.Address(False, False)
End Function
