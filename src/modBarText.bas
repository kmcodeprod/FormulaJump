Attribute VB_Name = "modBarText"
Option Explicit
' The formula as Excel's formula bar shows it, and where each link is in it.
' FormulaJump reads formulas in English with cells like A1. The bar can show other function names and separators
' (French Excel: SOMME and ;), cells like R1C1, or { } around an array formula.
' Both texts have the same parts in the same order, so a part of one is found by its place in the other.

Private Const K_TEXT As Long = 1, K_ARRAY As Long = 2, K_WORD As Long = 3, K_SIGN As Long = 4

Private mText As String            ' what the bar shows, empty when it can't be followed
Private mSame As Boolean           ' it is exactly the text FormulaJump reads
Private mShift As Long             ' 1 when the bar adds { in front
Private mA() As Long, mB() As Long, mN As Long       ' the parts of both texts: start, end, kind

Public Sub BT_Read(ByVal cell As Range, ByVal f As String)
    Dim shown As String
    BT_Forget
    shown = InBar(cell)
    If Len(shown) = 0 Then shown = f
    Compare f, shown, IsBoxed(cell), Application.International(xlDecimalSeparator)
End Sub

Public Sub BT_Forget()
    Erase mA, mB
    mN = 0: mShift = 0: mSame = False
    mText = vbNullString
End Sub

Public Function BT_Text() As String
    BT_Text = mText
End Function

' "start,length;start,length" in the text FormulaJump reads, turned into places in the bar.
Public Function BT_Parts(ByVal parts As String) As String
    Dim p As Variant, q() As String, first As Long, last As Long
    If mSame Then BT_Parts = parts: Exit Function
    If Len(mText) = 0 Then Exit Function
    For Each p In Split(parts, ";")
        q = Split(p, ",")
        first = mB(1, PartAt(CLng(q(0))))
        last = mB(2, PartAt(CLng(q(0)) + CLng(q(1)) - 1))
        BT_Parts = BT_Parts & IIf(Len(BT_Parts) > 0, ";", "") & (first + mShift) & "," & (last - first + 1)
    Next p
End Function

Private Function InBar(ByVal cell As Range) As String
    Dim o As Object, r1c1 As Boolean
    Set o = cell
    r1c1 = (Application.ReferenceStyle = xlR1C1)
    On Error Resume Next
    If r1c1 Then InBar = o.Formula2R1C1Local Else InBar = o.Formula2Local        ' Microsoft 365 / 2021
    If Len(InBar) = 0 Then
        If r1c1 Then InBar = cell.FormulaR1C1Local Else InBar = cell.FormulaLocal
    End If
End Function

' An array formula entered with Ctrl+Shift+Enter, which the bar shows in { }.
Private Function IsBoxed(ByVal cell As Range) As Boolean
    Dim o As Object, spills As Boolean
    Set o = cell
    On Error Resume Next
    spills = o.HasSpill
    IsBoxed = o.HasArray
    If spills Then IsBoxed = False
End Function

Private Sub Compare(ByVal f As String, ByVal shown As String, ByVal boxed As Boolean, ByVal dec As String)
    Dim i As Long, n As Long
    If f = shown And Not boxed Then mText = f: mSame = True: Exit Sub
    mN = Cut(f, ".", mA)
    n = Cut(shown, dec, mB)
    If n <> mN Then Exit Sub
    For i = 1 To n
        If mA(3, i) <> mB(3, i) Then Exit Sub
    Next i
    If boxed Then mShift = 1: shown = "{" & shown & "}"
    mText = shown
End Sub

' The part that holds this position.
Private Function PartAt(ByVal pos As Long) As Long
    Dim lo As Long, hi As Long, k As Long
    lo = 1: hi = mN
    Do While lo < hi
        k = (lo + hi + 1) \ 2
        If mA(1, k) <= pos Then lo = k Else hi = k - 1
    Loop
    PartAt = lo
End Function

' Cuts a formula into texts, arrays, words (a function, a number or a whole reference) and single signs.
Private Function Cut(ByVal f As String, ByVal dec As String, ByRef out() As Long) As Long
    Dim i As Long, s As Long, n As Long, c As String, kind As Long
    ReDim out(1 To 3, 1 To Len(f) + 1)
    i = 2
    Do While i <= Len(f)
        s = i: c = Mid$(f, i, 1)
        If c = """" Then
            kind = K_TEXT: i = SkipQuoted(f, i, """")
        ElseIf c = "{" Then
            kind = K_ARRAY: i = SkipArray(f, i)
        ElseIf IsWordChar(c) Or InStr("'[#", c) > 0 Then
            kind = K_WORD: i = SkipReference(f, i, dec)
        Else
            kind = K_SIGN: i = i + 1
        End If
        n = n + 1
        out(1, n) = s: out(2, n) = i - 1: out(3, n) = kind
    Loop
    Cut = n
End Function

' From the first character of a word to the end of what it starts: 'My Sheet'!A1:B2, R[-3]C[1], SUM or 1.5.
Private Function SkipReference(ByVal f As String, ByVal i As Long, ByVal dec As String) As Long
    Dim s As Long, c As String, after As String, done As String
    s = i
    Do While i <= Len(f)
        c = Mid$(f, i, 1): after = Mid$(f, i + 1, 1)
        done = Mid$(f, s, i - s)
        If IsWordChar(c) Then
            i = SkipWord(f, i)
        ElseIf c = "'" Then
            i = SkipQuoted(f, i, "'")
        ElseIf c = "[" Then
            i = SkipBrackets(f, i)
        ElseIf c = "#" Or c = "!" Then
            i = i + 1
        ElseIf c = "/" And (done = "#N" Or done = "#DIV") Then
            i = i + 1
        ElseIf c = ":" And i > s Then
            If Not IsWordChar(after) And after <> "'" And after <> "[" Then Exit Do
            If Mid$(f, SkipWord(f, i + 1), 1) = "(" Then Exit Do          ' A1:INDEX(...)
            i = i + 1
        ElseIf c = dec And Not done Like "*[!0-9]*" And after Like "[0-9]" Then
            i = i + 1                                                     ' 1,5 in French Excel
        Else
            Exit Do
        End If
    Loop
    SkipReference = i
End Function

' ---------- used by the automated tests ----------

' Where a piece of the English formula ends up in the text that is shown.
Public Function BT_Test(ByVal f As String, ByVal shown As String, ByVal boxed As Boolean, ByVal dec As String, ByVal piece As String) As String
    Dim q() As String
    BT_Forget
    Compare f, shown, boxed, dec
    If Len(mText) = 0 Then BT_Test = "can't follow": Exit Function
    q = Split(BT_Parts(InStr(f, piece) & "," & Len(piece)), ",")
    BT_Test = Mid$(mText, CLng(q(0)), CLng(q(1)))
    BT_Forget
End Function
