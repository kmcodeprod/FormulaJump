Attribute VB_Name = "modFormulaJump"
Option Explicit
' FormulaJump: double-click a formula cell and choose which linked cell to go to.
' VIEW-ONLY: nothing in this project may change a workbook. See CLAUDE.md, rule 1.

Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare PtrSafe Function ShellExecuteW Lib "shell32" (ByVal hwnd As LongPtr, ByVal verb As LongPtr, ByVal file As LongPtr, ByVal params As LongPtr, ByVal folder As LongPtr, ByVal show As Long) As LongPtr

Private Declare PtrSafe Function RegOpenKeyExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal path As LongPtr, ByVal opt As Long, ByVal access As Long, res As LongPtr) As Long
Private Declare PtrSafe Function RegEnumKeyExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal i As Long, ByVal buf As LongPtr, n As Long, ByVal r As LongPtr, ByVal cls As LongPtr, ByVal nCls As LongPtr, ByVal t As LongPtr) As Long
Private Declare PtrSafe Function RegGetValueW Lib "advapi32" (ByVal hKey As LongPtr, ByVal path As LongPtr, ByVal item As LongPtr, ByVal flags As Long, ByVal kind As LongPtr, ByVal buf As LongPtr, n As Long) As Long
Private Declare PtrSafe Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long

Private Const HKEY_CURRENT_USER As Long = &H80000001
Private Const SYNC_KEY As String = "Software\SyncEngines\Providers\OneDrive"
Private Const PATH_SAME As Long = 1, PATH_DIFFERENT As Long = 2, PATH_UNSURE As Long = 3
Private Const APP_TITLE As String = "FormulaJump"
Private Const FJ_VERSION As String = "0.5.0"    ' shown on the tab; set it to the release being built
Private Const UPDATE_PAGE As String = "https://github.com/kmcodeprod/FormulaJump/releases/latest"
Private Const MAX_HISTORY As Long = 50
Private Const LOOKUP_SECONDS As Single = 0.25   ' stop looking for exact lookup cells after this long

Private Type TLink
    Label As String
    Target As Range        ' set when the source is open
    IsClosed As Boolean    ' source workbook is not open
    FilePath As String
    SheetName As String
    RefText As String      ' cell address or defined name in the closed workbook
    IsBroken As Boolean    ' what it linked to was deleted
    IsOutput As Boolean    ' not in the formula itself: a cell the function picked or used
    IsMany As Boolean      ' the same cell on several sheets
    IsPlain As Boolean     ' one cell, listed by its address
    Pos As String         ' where it appears in the formula: "start,length;start,length"
    Place As String        ' the label in two parts, for the list
    Shown As String
    LineNo As Long         ' where it is in the list
End Type

Private mLinks() As TLink
Private mCount As Long
Private mLines() As TLine          ' the same links as shown: grouped by function
Private mLineCount As Long
Private mFormula As String
Private mNextArg() As Long         ' while the list is built: the first argument of each function that has no row yet
Private mParts As Object           ' and how many links and boxes each argument has
Private mHistory As Collection    ' each item: from book, sheet, address, to book, sheet, address
Private mEvents As clsAppEvents
Private mReturnShown As Boolean
Private mBusy As Boolean
Private mReopenAt As Long          ' the line that was chosen in the list just returned to
Private mRibbon As Object
Private mOn As Boolean, mHighlight As Boolean, mReopen As Boolean     ' the choices on the FormulaJump tab
Private mLoaded As Boolean
Private mTestSynced As String                                        ' made-up synced folders for the tests
Private mTesting As Boolean                                          ' tests must not change the user's choices
Private mOpened As String                                            ' the page a test asked for, which is not opened

' ---------- start / stop ----------

Public Sub FJ_Start()
    LoadChoices
    If Not mOn Then Exit Sub                ' off: nothing runs until it is switched on again
    Set mEvents = New clsAppEvents
    Set mEvents.App = Application
    If mHistory Is Nothing Then Set mHistory = New Collection
    OV_Sweep
    Application.OnKey "^+{BACKSPACE}", "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!FJ_Return"
    Application.OnKey "^+j", "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!FJ_Open"
End Sub

Public Sub FJ_Stop()
    On Error Resume Next
    FJ_HideReturn
    Set mEvents = Nothing
    OV_Close
    Application.OnKey "^+{BACKSPACE}"
    Application.OnKey "^+j"
End Sub

' ---------- the FormulaJump tab ----------

' Excel may draw the tab before or after the add-in starts, so both load the choices.
Private Sub LoadChoices()
    If mLoaded Then Exit Sub
    mLoaded = True
    mOn = GetSetting(APP_TITLE, "Options", "On", "1") = "1"
    mHighlight = GetSetting(APP_TITLE, "Options", "Highlight", "1") = "1"
    mReopen = GetSetting(APP_TITLE, "Options", "Reopen", "1") = "1"
End Sub

Public Sub FJ_RibbonLoad(ByVal ribbon As Object)
    Set mRibbon = ribbon
End Sub

Public Sub FJ_GetPressed(ByVal control As Object, ByRef value As Variant)
    LoadChoices
    Select Case control.ID
        Case "fjOn": value = mOn
        Case "fjHighlight": value = mHighlight
        Case "fjReopen": value = mReopen
    End Select
End Sub

Public Sub FJ_GetLabel(ByVal control As Object, ByRef value As Variant)
    LoadChoices
    If control.ID = "fjVersion" Then value = "Version " & FJ_VERSION Else value = "FormulaJump is " & IIf(mOn, "on", "off")
End Sub

' Opens the download page in the user's browser. FormulaJump itself never goes online, and nothing is sent from Excel.
Public Sub FJ_CheckUpdates(ByVal control As Object)
    If mTesting Then mOpened = UPDATE_PAGE: Exit Sub
    ShellExecuteW 0, StrPtr("open"), StrPtr(UPDATE_PAGE), 0, 0, 1
End Sub

Public Sub FJ_SetPressed(ByVal control As Object, ByVal pressed As Boolean)
    FJ_Choose Mid$(control.ID, 3), pressed
End Sub

Public Sub FJ_Choose(ByVal choice As String, ByVal yes As Boolean)
    Select Case choice
        Case "On": mOn = yes
        Case "Highlight": mHighlight = yes
        Case "Reopen": mReopen = yes
    End Select
    ' Kept in the user's own Windows settings, never in a workbook.
    If Not mTesting Then SaveSetting APP_TITLE, "Options", choice, IIf(yes, "1", "0")
    If choice = "On" Then
        FJ_Stop
        Set mHistory = New Collection
        FJ_Start
    End If
    If Not mRibbon Is Nothing Then mRibbon.Invalidate
End Sub

' ---------- called on double-click or Ctrl+Shift+J ----------

' Returns True when the double-click was handled here.
Public Function FJ_HandleDoubleClick(ByVal cell As Range) As Boolean
    If mBusy Then FJ_HandleDoubleClick = True: Exit Function
    FJ_HandleDoubleClick = OpenLinks(cell, 1, False)
End Function

' Ctrl+Shift+J does the same for the selected cell. It beeps when there is nothing to show.
Public Sub FJ_Open()
    Dim cell As Range
    If mBusy Then Exit Sub
    On Error Resume Next
    Set cell = ActiveCell                   ' none on a chart sheet
    If Not cell Is Nothing Then If Not InView(cell) Then Application.Goto cell
    On Error GoTo 0
    If cell Is Nothing Then Beep: Exit Sub
    If Not OpenLinks(cell, 1, False) Then Beep
End Sub

' The list opens under the cell, so the cell must be on the screen.
Private Function InView(ByVal cell As Range) As Boolean
    Dim p As Pane
    For Each p In ActiveWindow.Panes
        If Not Application.Intersect(p.VisibleRange, cell) Is Nothing Then InView = True: Exit Function
    Next p
End Function

' Shows the links of a cell and goes to the chosen one. reopened: after Return, so only show the list.
Private Function OpenLinks(ByVal cell As Range, ByVal startAt As Long, ByVal reopened As Boolean) As Boolean
    Dim choice As Long, problem As String, onlyOne As Boolean
    On Error GoTo Fail
    If Not cell.HasFormula Then Exit Function
    mBusy = True
    CollectLinks cell
    onlyOne = OnePlace()
    If mCount > 0 And Not (reopened And onlyOne) Then
        OpenLinks = True
        FJ_HideReturn
        ' Back belongs to the last jump. Starting from an unrelated cell begins afresh.
        If Not CameFromJump(cell) Then Set mHistory = New Collection
        If onlyOne Then
            choice = 1
        Else
            choice = AskWhichLink(cell, startAt)
        End If
        If choice > 0 Then GoToLink choice
        If choice = -1 Then FJ_Return
        If choice = 0 And reopened And mHistory.Count > 0 Then ShowReturn cell
    End If
    ForgetLinks
    mBusy = False
    Exit Function
Fail:
    problem = Err.Description
    OV_Close
    ForgetLinks
    mBusy = False
    MsgBox "Could not read the links in this formula." & vbLf & problem, vbExclamation, APP_TITLE
End Function

' True when every link leads to the same place, so there is nothing to choose.
Private Function OnePlace() As Boolean
    Dim i As Long
    For i = 2 To mCount
        If mLinks(i).Place <> mLinks(1).Place Then Exit Function
    Next i
    OnePlace = True
End Function

' True when the last jump landed on this cell.
Private Function CameFromJump(ByVal cell As Range) As Boolean
    Dim h As Variant, part As Variant
    On Error Resume Next
    If mHistory.Count = 0 Then Exit Function
    h = mHistory(mHistory.Count)
    If h(3) = cell.Worksheet.Parent.Name And h(4) = cell.Worksheet.Name Then
        For Each part In Split(h(5), ";")
            If Not Application.Intersect(cell, cell.Worksheet.Range(part)) Is Nothing Then CameFromJump = True: Exit Function
        Next part
    End If
End Function

' Excel shortens the address of many separate cells, so take them one by one.
Private Function FullAddress(ByVal rng As Range) As String
    Dim a As Range
    For Each a In rng.Areas
        FullAddress = FullAddress & IIf(Len(FullAddress) > 0, ";", "") & a.Address
    Next a
End Function

' Keep no hold on the user's workbooks once the jump is done.
Private Sub ForgetLinks()
    Erase mLinks, mLines
    mCount = 0: mLineCount = 0
    EX_Forget
    SM_Forget
    BT_Forget
    mFormula = vbNullString
End Sub

' Shows the list under the cell. Returns the link number, -1 for Back, 0 for nothing.
Private Function AskWhichLink(ByVal cell As Range, ByVal startAt As Long) As Long
    Dim lines() As TLine, n As Long, x As Long, yTop As Long, yBottom As Long, t As Single
    Dim f As frmPicker, problem As String

    lines = mLines
    n = mLineCount
    If mHistory.Count > 0 Then
        n = n + 1
        ReDim Preserve lines(1 To n)
        lines(n).Kind = LINE_LINK: lines(n).Used = True
        lines(n).Name = "": lines(n).Level = 0: lines(n).IsOutput = False
        lines(n).Place = "Back": lines(n).Shown = "press B"
    End If

    ' Let the double-click finish, so releasing the button cannot pick an item.
    t = Timer
    Do While (GetAsyncKeyState(1) And &H8000) <> 0
        DoEvents
        If Abs(Timer - t) > 1 Then Exit Do
    Loop

    With OV_PaneOf(cell)
        x = .PointsToScreenPixelsX(cell.Left)
        yTop = .PointsToScreenPixelsY(cell.Top)
        yBottom = .PointsToScreenPixelsY(cell.Top + cell.MergeArea.Height)
    End With

    On Error GoTo Failed
    If mHighlight And Len(BT_Text()) > 0 Then OV_Prepare BT_Text()
    Set f = New frmPicker
    AskWhichLink = f.Ask(lines, n, mCount, mHistory.Count > 0, x, yTop, yBottom, startAt)
    OV_Close
    Unload f
    Exit Function
Failed:
    problem = Err.Description
    OV_Close
    If Not f Is Nothing Then Unload f
    MsgBox "The list could not be shown." & vbLf & problem, vbExclamation, APP_TITLE
End Function

' Called while the user moves through the list.
Public Sub FJ_Preview(ByVal i As Long)
    On Error Resume Next
    If Not mHighlight Then Exit Sub
    If i >= 1 And i <= mCount Then
        OV_ShowFormula BT_Text(), BT_Parts(mLinks(i).Pos)
        OV_ClearCells
        If Not mLinks(i).Target Is Nothing Then
            If mLinks(i).Target.Worksheet Is ActiveSheet Then OV_ShowCells mLinks(i).Target
        End If
    Else
        OV_ShowFormula "", ""
        OV_ClearCells
    End If
End Sub

' ---------- navigation ----------

Private Sub GoToLink(ByVal i As Long)
    Dim rng As Range, book0 As String, sheet0 As String, addr0 As String, from As Range, problem As String
    If mLinks(i).IsBroken Then
        MsgBox mLinks(i).Place & " is a broken link. The cells, sheet or table it used were deleted, " & _
               "so there is nowhere to go.", vbInformation, APP_TITLE
        Exit Sub
    End If
    Set from = ActiveCell
    On Error GoTo Fail
    book0 = ActiveWorkbook.Name: sheet0 = ActiveSheet.Name: addr0 = ActiveCell.Address
    If mLinks(i).IsClosed Then
        Set rng = OpenSource(mLinks(i))
    Else
        Set rng = mLinks(i).Target
    End If
    If rng Is Nothing Then StayAt from: Exit Sub
    If Not JumpTo(rng) Then
        StayAt from
    Else
        mHistory.Add Array(book0, sheet0, addr0, rng.Worksheet.Parent.Name, rng.Worksheet.Name, FullAddress(rng), i)
        If mHistory.Count > MAX_HISTORY Then mHistory.Remove 1
        ShowReturn rng
    End If
    Exit Sub
Fail:
    problem = Err.Description
    StayAt from
    MsgBox "Could not go to " & mLinks(i).Place & vbLf & vbLf & problem, vbExclamation, APP_TITLE
End Sub

' A workbook that was just opened comes to the front. When the jump fails, don't leave the user there.
Private Sub StayAt(ByVal from As Range)
    On Error Resume Next
    If Not ActiveWorkbook Is from.Worksheet.Parent Then Application.Goto from
End Sub

Private Function JumpTo(ByVal rng As Range) As Boolean
    If rng.Worksheet.Visible <> xlSheetVisible Then
        MsgBox "This link goes to '" & rng.Worksheet.Name & "'!" & rng.Address(False, False) & _
               ", but that sheet is hidden." & vbLf & vbLf & _
               "FormulaJump never changes your workbook, so it won't unhide it. " & _
               "To see it, right-click a sheet tab and choose Unhide.", vbInformation, APP_TITLE
        Exit Function
    End If
    Application.Goto rng
    JumpTo = True
    If OutOfSight(rng) Then
        MsgBox "You are now on " & rng.Areas(1).Address(False, False) & IIf(rng.Areas.Count > 1, " and others", "") & _
               ", but it can't be seen: the row or column is hidden or filtered out." & vbLf & vbLf & _
               "FormulaJump never changes your workbook, so it won't unhide it.", vbInformation, APP_TITLE
    End If
End Function

' True when every row or every column of the range is hidden. Excel gives those no height or width.
Private Function OutOfSight(ByVal rng As Range) As Boolean
    Dim a As Range
    For Each a In rng.Areas
        If a.Height > 0 And a.Width > 0 Then Exit Function
    Next a
    OutOfSight = True
End Function

Private Function OpenSource(ByRef lk As TLink) As Range
    Dim wb As Workbook, fileName As String, security As Long
    fileName = Mid$(lk.FilePath, InStrRev(Replace(lk.FilePath, "/", "\"), "\") + 1)

    On Error Resume Next
    Set wb = Workbooks(fileName)
    On Error GoTo 0
    If Not wb Is Nothing Then
        Select Case ComparePaths(wb.FullName, lk.FilePath)
            Case PATH_DIFFERENT
                MsgBox "A different file called " & fileName & " is already open. Close it first." & vbLf & vbLf & _
                       "The formula needs:" & vbLf & lk.FilePath & vbLf & vbLf & "Open now:" & vbLf & wb.FullName, vbExclamation, APP_TITLE
                Exit Function
            Case PATH_UNSURE
                If MsgBox("A file called " & fileName & " is already open, but it may not be the one the formula uses." & vbLf & vbLf & _
                          "The formula needs:" & vbLf & lk.FilePath & vbLf & vbLf & "Open now:" & vbLf & wb.FullName & vbLf & vbLf & _
                          "Go to the open file?", vbQuestion Or vbOKCancel Or vbDefaultButton2, APP_TITLE) <> vbOK Then Exit Function
        End Select
    Else
        If InStr(lk.FilePath, "://") = 0 Then
            If Not CreateObject("Scripting.FileSystemObject").FileExists(lk.FilePath) Then
                MsgBox "The linked file was not found. It may have been moved or renamed:" & vbLf & vbLf & _
                       lk.FilePath, vbExclamation, APP_TITLE
                Exit Function
            End If
        End If
        ' Follow the user's own macro setting, as if they had opened the file by hand.
        security = Application.AutomationSecurity
        Application.AutomationSecurity = 2        ' msoAutomationSecurityByUI
        On Error GoTo Restore
        ' Not read-only: the user can work in it as usual. FormulaJump itself never changes or saves it.
        Set wb = Workbooks.Open(Filename:=lk.FilePath, UpdateLinks:=0, AddToMru:=False)
        On Error GoTo 0
        Application.AutomationSecurity = security
    End If

    If Len(lk.SheetName) > 0 Then
        Set OpenSource = wb.Worksheets(lk.SheetName).Range(lk.RefText)
    Else
        On Error Resume Next
        Set OpenSource = wb.Names(lk.RefText).RefersToRange
        If OpenSource Is Nothing Then Set OpenSource = TryRange(wb.Worksheets(1), lk.RefText)      ' a table, or a name that works out its cells
        On Error GoTo 0
        If OpenSource Is Nothing Then Err.Raise vbObjectError + 1, , "The file is open, but it has no table or name with cells called " & lk.RefText & "."
    End If
    Exit Function
Restore:
    Application.AutomationSecurity = security
    Err.Raise Err.Number, , Err.Description
End Function

' A OneDrive or SharePoint file can have a web address while the formula has a folder path. Windows keeps a list of
' the folders that are synced and their web addresses, which tells whether the two are the same file.
Private Function ComparePaths(ByVal a As String, ByVal b As String) As Long
    Dim web As String, disk As String, item As Variant, pa() As String, pb() As String
    web = PlainPath(a): disk = PlainPath(b)
    ComparePaths = PATH_SAME
    If web = disk Then Exit Function
    ComparePaths = PATH_DIFFERENT
    If (InStr(web, "://") > 0) = (InStr(disk, "://") > 0) Then Exit Function
    If InStr(web, "://") = 0 Then disk = web: web = PlainPath(b)
    For Each item In SyncedFolders()
        If IsSyncedCopy(web, disk, PlainPath(item(0)), PlainPath(item(1))) Then ComparePaths = PATH_SAME: Exit Function
    Next item
    ' Not on the list, such as a shared folder added to OneDrive. The same folder and file name may or may not be the same file.
    pa = Split(web, "/"): pb = Split(disk, "/")
    If UBound(pa) < 1 Or UBound(pb) < 1 Then Exit Function
    If pa(UBound(pa)) = pb(UBound(pb)) And pa(UBound(pa) - 1) = pb(UBound(pb) - 1) Then ComparePaths = PATH_UNSURE
End Function

Private Function PlainPath(ByVal p As String) As String
    PlainPath = LCase$(Replace(Replace(p, "\", "/"), "%20", " "))
    If Right$(PlainPath, 1) = "/" Then PlainPath = Left$(PlainPath, Len(PlainPath) - 1)
End Function

' folder is synced with the web address root.
Private Function IsSyncedCopy(ByVal web As String, ByVal disk As String, ByVal folder As String, ByVal root As String) As Boolean
    Dim inFolder As String, inRoot As String, between As String
    If Len(folder) = 0 Or Len(root) = 0 Then Exit Function
    If Left$(disk, Len(folder) + 1) <> folder & "/" Or Left$(web, Len(root) + 1) <> root & "/" Then Exit Function
    inFolder = Mid$(disk, Len(folder) + 1)
    inRoot = Mid$(web, Len(root) + 1)
    If inFolder = inRoot Then IsSyncedCopy = True: Exit Function
    If Right$(inRoot, Len(inFolder)) <> inFolder Then Exit Function
    ' Syncing one folder of a library makes "Site - Folder", but the address is still that of the whole library.
    between = Left$(inRoot, Len(inRoot) - Len(inFolder))
    between = Mid$(between, InStrRev(between, "/") + 1)
    IsSyncedCopy = Len(between) > 0 And Right$(folder, Len(between) + 3) = " - " & between
End Function

' Each item: folder on this PC, web address. Only read when a file with the right name is already open.
Private Function SyncedFolders() As Collection
    Dim out As New Collection, part As Variant, hKey As LongPtr, i As Long, n As Long, buf As String, key As String, web As String
    Set SyncedFolders = out
    If mTesting And Len(mTestSynced) > 0 Then
        For Each part In Split(mTestSynced, ";"): out.Add Split(part, "|"): Next part
        Exit Function
    End If
    If RegOpenKeyExW(HKEY_CURRENT_USER, StrPtr(SYNC_KEY), 0, &H20019, hKey) <> 0 Then Exit Function      ' read only
    Do
        n = 260: buf = String$(n, vbNullChar)
        If RegEnumKeyExW(hKey, i, StrPtr(buf), n, 0, 0, 0, 0) <> 0 Then Exit Do
        key = Left$(buf, n)
        web = RegText(hKey, key, "UrlNamespace")
        If InStr(InStr(web, "://") + 3, web, "/") = 0 Then web = web & "/" & RegText(hKey, key, "CID")   ' a personal OneDrive
        out.Add Array(RegText(hKey, key, "MountPoint"), web)
        i = i + 1
    Loop
    RegCloseKey hKey
End Function

Private Function RegText(ByVal hKey As LongPtr, ByVal key As String, ByVal item As String) As String
    Dim buf As String, n As Long
    buf = String$(2048, vbNullChar): n = 4096
    If RegGetValueW(hKey, StrPtr(key), StrPtr(item), 2, 0, StrPtr(buf), n) = 0 Then RegText = Left$(buf, InStr(buf, vbNullChar) - 1)
End Function

' The Return button, the shortcut and Back in the list: go back, then show the same list again.
Public Sub FJ_Return()
    FJ_Back
    ' Excel runs this as soon as the button has closed.
    If mReopenAt > 0 And mReopen Then Application.OnTime Now, "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!FJ_Reopen"
End Sub

Public Sub FJ_Reopen()
    Dim n As Long
    n = mReopenAt
    mReopenAt = 0
    If mBusy Or n = 0 Or Not mOn Then Exit Sub
    If TypeName(Selection) = "Range" Then OpenLinks ActiveCell, n, True
End Sub

Public Sub FJ_Back()
    Dim h As Variant, target As Range
    On Error GoTo Fail
    FJ_HideReturn
    mReopenAt = 0
    If mHistory Is Nothing Then Exit Sub
    If mHistory.Count = 0 Then Exit Sub
    h = mHistory(mHistory.Count)
    mHistory.Remove mHistory.Count
    Set target = Workbooks(h(0)).Worksheets(h(1)).Range(h(2))
    Application.Goto target
    mReopenAt = h(6)
    ' Still part-way through a chain of jumps? Offer the next step back.
    If mHistory.Count > 0 Then
        If CameFromJump(target) Then ShowReturn target
    End If
    Exit Sub
Fail:
    MsgBox "Could not go back. The workbook or sheet may have been closed or renamed.", vbExclamation, APP_TITLE
End Sub

' ---------- the Return button ----------

Private Sub ShowReturn(ByVal landed As Range)
    Dim h As Variant, place As String
    On Error GoTo Fail
    h = mHistory(mHistory.Count)
    place = Replace(h(2), "$", "")
    If h(0) <> landed.Worksheet.Parent.Name Then
        place = "[" & h(0) & "]" & h(1) & "!" & place
    ElseIf h(1) <> landed.Worksheet.Name Then
        place = h(1) & "!" & place
    End If
    frmReturn.Offer "Return to " & place, landed
    mReturnShown = True
    If Not mEvents Is Nothing Then Set mEvents.Moves = Application
    Exit Sub
Fail:
    FJ_HideReturn           ' the button is a convenience: the shortcut still works
End Sub

Public Sub FJ_HideReturn()
    If Not mReturnShown Then Exit Sub
    mReturnShown = False
    On Error Resume Next
    If Not mEvents Is Nothing Then Set mEvents.Moves = Nothing
    Unload frmReturn
End Sub

' ---------- finding the links in a formula ----------

' Goes through the formula from left to right and builds the list: the links of each function inside its own box,
' then the cell it picked or the cells it used. The same link twice in one argument is one line.
' An argument without links, such as 0 or "East", gets a row too, so every part of the formula is in the list.
Private Sub CollectLinks(ByVal cell As Range)
    Dim tok As Variant, seen As Object, known As Object, lk As TLink, outs() As TLink, blank As TLink
    Dim found As Boolean, t As Single, k As Long, j As Long, key As String, i As Long
    Dim boxes() As Long, depth As Long, nextF As Long
    mCount = 0: mLineCount = 0
    ReDim mLinks(1 To 16): ReDim mLines(1 To 32)
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    Set known = CreateObject("Scripting.Dictionary")      ' the same text is worked out only once
    Set mParts = CreateObject("Scripting.Dictionary")
    mFormula = FormulaText(cell)
    BT_Read cell, mFormula
    EX_Read mFormula
    EX_Explain cell
    ReDim outs(0 To EX_Count()): ReDim boxes(0 To EX_Count()): ReDim mNextArg(0 To EX_Count()): nextF = 1
    t = Timer
    For Each tok In ExtractRefs(mFormula)
        If tok(3) Then                                    ' a function that may pick a cell
            k = EX_At(tok(1))
            found = False
            If Not EX_F(k).Off And Abs(Timer - t) <= LOOKUP_SECONDS Then found = ResolveLookup(CStr(tok(0)), cell, lk)
            If found Then outs(k) = lk: Set EX_F(k).Picked = lk.Target: OpenBoxes tok(1), boxes, depth, nextF, outs, cell
        Else
            If known.Exists(tok(0)) Then
                found = known(tok(0)) > 0
                If found Then lk = mLinks(known(tok(0)))
            Else
                found = ResolveLink(CStr(tok(0)), cell, lk)
                If Not found Then known.Add tok(0), 0
            End If
            If found Then
                EX_Where tok(1), k, j
                key = k & "|" & j & "|" & lk.Label
                If seen.Exists(key) Then
                    mLinks(seen(key)).Pos = mLinks(seen(key)).Pos & ";" & tok(1) & "," & tok(2)
                    With mLines(mLinks(seen(key)).LineNo)
                        .Places = .Places & tok(1) & ";"
                    End With
                Else
                    OpenBoxes tok(1), boxes, depth, nextF, outs, cell
                    If k > 0 Then TypedRows k, j - 1, depth: mNextArg(k) = j + 1
                    mParts(k & "|" & j) = mParts(k & "|" & j) + 1
                    lk.Pos = tok(1) & "," & tok(2)
                    AddLink lk, depth, ArgLabel(k, j), EX_IsUsed(k, j), k
                    mLines(mLineCount).Pos = tok(1)
                    mLines(mLineCount).Fin = tok(1) + tok(2) - 1
                    mLines(mLineCount).Places = ";" & tok(1) & ";"
                    mLines(mLineCount).Func = k
                    mLines(mLineCount).Arg = j
                    seen.Add key, mCount
                    If Not known.Exists(tok(0)) Then known.Add tok(0), mCount
                End If
            End If
        End If
    Next tok
    CloseBoxes Len(mFormula) + 1, boxes, depth, outs, cell
    For i = 1 To mLineCount                               ' a single cell that is the only link of its argument
        If mLines(i).Kind = LINE_LINK And mLines(i).Pos > 0 And mLines(i).Func > 0 Then
            If mParts(mLines(i).Func & "|" & mLines(i).Arg) = 1 Then mLines(i).One = mLinks(mLines(i).Link).IsPlain
        End If
    Next i
    SM_Read mFormula, cell, mLines, mLineCount
    For i = 1 To mLineCount                               ' the row shows its whole argument, so that is what lights up
        If mLines(i).Whole Then mLinks(mLines(i).Link).Pos = mLines(i).Pos & "," & (mLines(i).Fin - mLines(i).Pos + 1)
    Next i
    Erase mNextArg
    Set mParts = Nothing
    EX_Forget
End Sub

' A row for each typed argument of a function, from the first one that has no row yet up to this one.
' Every argument that was passed over has no links: those would have come first.
Private Sub TypedRows(ByVal k As Long, ByVal upTo As Long, ByVal level As Long)
    Dim j As Long, a As Long, b As Long, t As String
    For j = mNextArg(k) To upTo
        EX_ArgSpan k, j, a, b
        If b >= a Then                                    ' an argument that was left empty has no row
            NewLine LINE_PART, level, ArgLabel(k, j)
            t = SM_Show(mFormula, a, b + 1, False)
            If Len(t) > 44 Then t = Left$(t, 43) & ChrW(8230)
            mLines(mLineCount).Place = t
            mLines(mLineCount).Func = k
            mLines(mLineCount).Arg = j
            mLines(mLineCount).Pos = a
            mLines(mLineCount).Fin = b
            mLines(mLineCount).Used = EX_IsUsed(k, j)
            mLines(mLineCount).Shown = SM_Literal(Mid$(mFormula, a, b - a + 1))
            If Not mLines(mLineCount).Used Then If Not EX_F(k).Off Then mLines(mLineCount).Shown = "not used"
        End If
    Next j
    If upTo >= mNextArg(k) Then mNextArg(k) = upTo + 1
End Sub

' For the number format of what is worked out with a link, and the places to write it in blue.
Public Function FJ_LinkCell(ByVal i As Long) As Range
    If i >= 1 And i <= mCount Then Set FJ_LinkCell = mLinks(i).Target
End Function

Public Function FJ_LinkPos(ByVal i As Long) As String
    If i >= 1 And i <= mCount Then FJ_LinkPos = mLinks(i).Pos
End Function

Private Function ArgLabel(ByVal k As Long, ByVal j As Long) As String
    If k = 0 Then Exit Function
    ArgLabel = EX_ArgName(k, j)
    If Len(ArgLabel) = 0 Then ArgLabel = "argument " & j
End Function

Private Sub AddLink(ByRef lk As TLink, ByVal level As Long, ByVal argName As String, ByVal isUsed As Boolean, ByVal k As Long)
    mCount = mCount + 1
    If mCount > UBound(mLinks) Then ReDim Preserve mLinks(1 To mCount * 2)
    SplitLabel lk
    mLinks(mCount) = lk
    NewLine LINE_LINK, level, argName
    mLines(mLineCount).Place = lk.Place
    mLines(mLineCount).Shown = lk.Shown
    mLines(mLineCount).IsOutput = lk.IsOutput
    mLines(mLineCount).Used = isUsed
    mLines(mLineCount).Mark = MarkOf(lk)
    mLines(mLineCount).Link = mCount
    mLinks(mCount).LineNo = mLineCount
    If Not isUsed Then If Not EX_F(k).Off Then mLines(mLineCount).Shown = "not used"
End Sub

' What the linked cell holds. It looks at that one cell only: checking a whole range could be slow.
Private Function MarkOf(ByRef lk As TLink) As Long
    Dim v As Variant
    If lk.IsBroken Then MarkOf = MARK_ERROR: Exit Function
    If lk.Target Is Nothing Or lk.IsMany Then Exit Function
    If lk.Target.CountLarge > 1 Then Exit Function
    v = lk.Target.Value2
    If IsError(v) Then
        MarkOf = MARK_ERROR
    ElseIf IsEmpty(v) Then
        MarkOf = 0
    ElseIf lk.Target.HasFormula Or IsSpilled(lk.Target) Then
        MarkOf = MARK_FORMULA
    ElseIf Not IsLoaded(lk.Target) Then
        MarkOf = MARK_TYPED
    End If
End Function

' Filled by a formula in another cell.
Private Function IsSpilled(ByVal cell As Object) As Boolean
    Dim from As Object
    On Error Resume Next                    ' older versions of Excel don't have this
    Set from = cell.SpillParent
    IsSpilled = Not from Is Nothing
End Function

' Filled by a PivotTable or a query, so nobody typed it.
Private Function IsLoaded(ByVal cell As Range) As Boolean
    Dim pt As PivotTable, lo As ListObject
    On Error Resume Next
    Set pt = cell.PivotTable
    Set lo = cell.ListObject
    If Not pt Is Nothing Then IsLoaded = True
    If Not lo Is Nothing Then IsLoaded = lo.SourceType <> xlSrcRange
End Function

Private Sub NewLine(ByVal kind As Long, ByVal level As Long, ByVal text As String)
    mLineCount = mLineCount + 1
    If mLineCount > UBound(mLines) Then ReDim Preserve mLines(1 To mLineCount * 2)
    mLines(mLineCount).Kind = kind
    mLines(mLineCount).Level = level
    mLines(mLineCount).Name = text
End Sub

' Starts a box for every function around this position that has none yet, after ending the ones already passed.
Private Sub OpenBoxes(ByVal pos As Long, ByRef boxes() As Long, ByRef depth As Long, ByRef nextF As Long, ByRef outs() As TLink, ByVal cell As Range)
    Dim p As Long
    CloseBoxes pos, boxes, depth, outs, cell
    Do While nextF <= EX_Count()
        If EX_F(nextF).Start > pos Then Exit Do
        If EX_F(nextF).Finish >= pos Then
            p = 0
            If depth > 0 Then
                p = boxes(depth)
                TypedRows p, EX_F(nextF).ParentArg - 1, depth
                mNextArg(p) = EX_F(nextF).ParentArg + 1
            End If
            mParts(p & "|" & EX_F(nextF).ParentArg) = mParts(p & "|" & EX_F(nextF).ParentArg) + 1
            depth = depth + 1
            boxes(depth) = nextF
            mNextArg(nextF) = 1
            NewLine LINE_FUNCTION, depth, EX_F(nextF).Name
            mLines(mLineCount).Place = Remark(nextF)
            mLines(mLineCount).Func = nextF
            mLines(mLineCount).Arg = EX_F(nextF).ParentArg
            mLines(mLineCount).Used = Not EX_F(nextF).Off
        End If
        nextF = nextF + 1
    Loop
End Sub

Private Sub CloseBoxes(ByVal pos As Long, ByRef boxes() As Long, ByRef depth As Long, ByRef outs() As TLink, ByVal cell As Range)
    Dim k As Long, lk As TLink, blank As TLink
    Do While depth > 0
        k = boxes(depth)
        If EX_F(k).Finish >= pos Then Exit Do
        TypedRows k, EX_F(k).Args, depth
        If Not outs(k).Target Is Nothing Then
            outs(k).Pos = EX_F(k).Start & "," & (EX_F(k).Finish - EX_F(k).Start + 1)
            AddLink outs(k), depth, "Output", True, k
        End If
        If Not EX_F(k).Hits Is Nothing Then
            lk = blank
            lk.IsOutput = True
            Set lk.Target = EX_F(k).Hits
            lk.Pos = EX_F(k).Start & "," & (EX_F(k).Finish - EX_F(k).Start + 1)
            lk.Label = EX_F(k).Name & " used  >  " & AreasText(lk.Target, cell) & "   (" & HitsText(k) & ")"
            AddLink lk, depth, HitsName(k), True, k
        End If
        NewLine LINE_END, depth, ""
        mLines(mLineCount).Used = Not EX_F(k).Off
        depth = depth - 1
    Loop
End Sub

' What to say next to a function's name.
Private Function Remark(ByVal k As Long) As String
    Dim s As String
    If EX_F(k).Off Then
        Remark = "not used"
    ElseIf Len(EX_F(k).Note) > 0 Then
        Remark = EX_F(k).Note
    ElseIf EX_F(k).HitOf > 0 And EX_F(k).HitCount = 0 Then
        Remark = "no cells match"
    ElseIf EX_F(k).Parent > 0 Then
        s = EX_ArgName(EX_F(k).Parent, EX_F(k).ParentArg)
        If Len(s) > 0 Then Remark = "gives " & EX_F(EX_F(k).Parent).Name & " its " & s
    End If
End Function

Private Function HitsName(ByVal k As Long) As String
    HitsName = IIf(EX_F(k).HitsWide, "Cells", "Rows")
    Select Case EX_F(k).Name
        Case "SUMIF", "SUMIFS": HitsName = HitsName & " added"
        Case "COUNTIF", "COUNTIFS": HitsName = HitsName & " counted"
        Case Else: HitsName = HitsName & " used"
    End Select
End Function

Private Function HitsText(ByVal k As Long) As String
    If EX_F(k).HitsCut Then
        HitsText = "first " & Format$(EX_F(k).Hits.CountLarge, "#,##0") & " of " & Format$(EX_F(k).HitCount, "#,##0") & " matches"
    Else
        HitsText = Format$(EX_F(k).HitCount, "#,##0") & " of " & Format$(EX_F(k).HitOf, "#,##0")
    End If
End Function

' Sales!C5, C8, C11:C12, ...
Private Function AreasText(ByVal rng As Range, ByVal cell As Range) As String
    Dim i As Long
    AreasText = ShortAddress(rng.Areas(1), cell)
    For i = 2 To rng.Areas.Count
        If i > 4 Then AreasText = AreasText & ", ...": Exit For
        AreasText = AreasText & ", " & rng.Areas(i).Address(False, False)
    Next i
End Function

' "G30   =   1250.5" and "A5:A8   (4 cells)" in two parts.
Private Sub SplitLabel(ByRef lk As TLink)
    Dim p As Long, s As String
    s = lk.Label
    If lk.IsOutput Then s = Mid$(s, InStr(s, "  >  ") + 5)
    p = InStr(s, "   =   ")
    If p > 0 Then
        lk.Place = Left$(s, p - 1): lk.Shown = Mid$(s, p + 7)
    Else
        p = InStrRev(s, "   (")
        If p > 0 Then
            lk.Place = Left$(s, p - 1): lk.Shown = Mid$(s, p + 4)
            lk.Shown = Left$(lk.Shown, Len(lk.Shown) - 1)
        Else
            lk.Place = s: lk.Shown = ""
        End If
    End If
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
    Dim rng As Range, addr As String, is3D As Boolean, plain As String
    lk = blank

    If HasRefError(tok) Then SetBroken lk, tok: ResolveLink = True: Exit Function
    If Left$(tok, 1) = "[" And BangPos(tok) = 0 Then     ' [@Amt] inside a table
        If cell.ListObject Is Nothing Then Exit Function
        tok = cell.ListObject.Name & tok
    End If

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
            lk.Label = lk.Label & "   (closed, opens the file)"
            ResolveLink = True
            Exit Function
        End If

        If InStr(prefix, ":") > 0 Then           ' Jan:Mar!B5 covers several sheets
            is3D = True
            prefix = Left$(prefix, InStr(prefix, ":") - 1)
        End If
    End If

    Set rng = RangeOf(tok, cell)
    If rng Is Nothing Then                    ' LET variables, constants, broken names
        If NameIsBroken(tok, cell.Worksheet) Then SetBroken lk, tok: ResolveLink = True
        Exit Function
    End If

    Set lk.Target = rng
    addr = ShortAddress(rng, cell)
    plain = Replace(Replace(tok, "$", ""), "'", "")
    If is3D Then
        lk.IsMany = True
        lk.Label = plain & "   (goes to " & prefix & ")"
    ElseIf StrComp(plain, Replace(addr, "'", ""), vbTextCompare) = 0 _
        Or StrComp(Mid$(plain, InStrRev(plain, "!") + 1), rng.Address(False, False), vbTextCompare) = 0 Then
        lk.Label = addr & ValueText(rng)
        lk.IsPlain = (rng.CountLarge = 1)
    Else
        lk.Label = Replace(Replace(tok, "[[#This Row],[", "[@"), "]]", "]") & "  >  " & addr & ValueText(rng)
    End If
    ResolveLink = True
End Function

' #REF!, #REF!A1:A5, Sheet1!#REF! or Table1[#REF!]: Excel's mark for something that was deleted.
Private Function HasRefError(ByVal tok As String) As Boolean
    If Left$(tok, 1) = "'" Then tok = Mid$(tok, SkipQuoted(tok, 1, "'"))     ' not in the name of a sheet
    HasRefError = InStr(1, tok, "#REF!", vbTextCompare) > 0
End Function

Private Function NameIsBroken(ByVal tok As String, ByVal ws As Worksheet) As Boolean
    Dim nm As Name
    If InStr(tok, "!") > 0 Then Exit Function
    Set nm = FindName(tok, ws)
    If Not nm Is Nothing Then NameIsBroken = InStr(1, nm.RefersTo, "#REF!", vbTextCompare) > 0
End Function

Private Sub SetBroken(ByRef lk As TLink, ByVal tok As String)
    lk.IsBroken = True
    tok = Replace(Replace(tok, "$", ""), "'", "")
    lk.Label = Mid$(tok, InStrRev(Replace(tok, "/", "\"), "\") + 1) & "   (broken link)"       ' without the folder
End Sub

' The cells behind one reference in the formula, or Nothing.
Public Function RangeOf(ByVal tok As String, ByVal cell As Range) As Range
    Dim p As Long, prefix As String, rng As Range, evalText As String
    If Left$(tok, 1) = "[" And BangPos(tok) = 0 Then
        If cell.ListObject Is Nothing Then Exit Function
        tok = cell.ListObject.Name & tok
    End If
    evalText = tok

    p = BangPos(tok)
    If p > 0 Then
        prefix = Left$(tok, p - 1)
        If Left$(prefix, 1) = "'" Then prefix = Replace(Mid$(prefix, 2, Len(prefix) - 2), "''", "'")
        If InStr(prefix, "\") > 0 Or InStr(prefix, "/") > 0 Then Exit Function      ' closed workbook
        If InStr(prefix, ":") > 0 Then           ' several sheets: use the first one
            evalText = "'" & Replace(Left$(prefix, InStr(prefix, ":") - 1), "'", "''") & "'!" & Mid$(tok, p + 1)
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
        If Not rng Is Nothing Then Set RangeOf = Application.Intersect(rng, cell.EntireRow)
    Else
        Set RangeOf = TryRange(cell.Worksheet, evalText)
    End If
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
    If IsEmpty(rng.Value2) Then
        s = "(empty)"
    Else
        s = Trim$(rng.Text)
        If Left$(s, 2) = "##" Or Len(s) = 0 Then s = CStr(rng.Value2)   ' column too narrow
    End If
    s = Replace(Replace(s, vbCr, " "), vbLf, " ")
    If Len(s) > 40 Then s = Left$(s, 40) & "..."
    ValueText = "   =   " & s
End Function

' ---------- functions that pick a cell ----------

Private Function ResolveLookup(ByVal callText As String, ByVal cell As Range, ByRef lk As TLink) As Boolean
    Dim blank As TLink, fn As String, t As String, rng As Range, args As Collection
    lk = blank
    fn = UCase$(BareName(Left$(callText, InStr(callText, "(") - 1)))
    If Not SafeToEvaluate(callText, cell.Worksheet) Then Exit Function

    t = InPlace(callText, cell)

    On Error GoTo NotFound
    Select Case fn
        Case "INDEX", "OFFSET", "INDIRECT", "XLOOKUP"      ' these return a cell by themselves
            Set rng = TryRange(cell.Worksheet, t)
            If rng Is Nothing Then Set rng = StepByStep(cell.Worksheet, fn, SplitArgs(t))
        Case "VLOOKUP", "HLOOKUP"
            Set args = SplitArgs(t)
            If args.Count >= 3 Then Set rng = TableLookup(cell.Worksheet, args, fn = "VLOOKUP")
        Case "LOOKUP"
            Set args = SplitArgs(t)
            If args.Count >= 2 Then Set rng = VectorLookup(cell.Worksheet, args)
    End Select
    If rng Is Nothing Then Exit Function

    Set lk.Target = rng
    lk.IsOutput = True
    lk.Label = fn & " output  >  " & ShortAddress(rng, cell) & ValueText(rng)
    ResolveLookup = True
NotFound:
End Function

Private Function TableLookup(ByVal ws As Worksheet, ByVal args As Collection, ByVal byRow As Boolean) As Range
    Dim tbl As Range, what As Variant, idx As Variant, hit As Variant, mode As Variant, matchType As Long
    Set tbl = TryRange(ws, args(2))
    If tbl Is Nothing Then Exit Function
    what = ScalarOf(ws, args(1))
    idx = ScalarOf(ws, args(3))
    If IsError(what) Or IsError(idx) Or IsEmpty(idx) Then Exit Function
    If Not IsNumeric(idx) Then Exit Function
    matchType = 1
    If args.Count >= 4 Then
        If Len(args(4)) = 0 Then
            matchType = 0                                  ' VLOOKUP(a,b,c,) means exact
        Else
            mode = ScalarOf(ws, args(4))
            If IsError(mode) Then Exit Function
            If Not CBool(mode) Then matchType = 0
        End If
    End If
    If IsEmpty(what) Then what = 0
    idx = Int(idx)
    If byRow Then
        hit = Application.Match(what, tbl.Columns(1), matchType)
        If IsError(hit) Or idx < 1 Or idx > tbl.Columns.Count Then Exit Function
        Set TableLookup = tbl.Cells(hit, idx)
    Else
        hit = Application.Match(what, tbl.Rows(1), matchType)
        If IsError(hit) Or idx < 1 Or idx > tbl.Rows.Count Then Exit Function
        Set TableLookup = tbl.Cells(idx, hit)
    End If
End Function

Private Function VectorLookup(ByVal ws As Worksheet, ByVal args As Collection) As Range
    Dim look As Range, res As Range, what As Variant, hit As Variant
    Set look = TryRange(ws, args(2))
    If look Is Nothing Then Exit Function
    If look.Columns.Count > 1 And look.Rows.Count > 1 Then Exit Function
    Set res = look
    If args.Count >= 3 Then Set res = TryRange(ws, args(3))
    If res Is Nothing Then Exit Function
    what = ScalarOf(ws, args(1))
    If IsError(what) Then Exit Function
    hit = Application.Match(what, look, 1)
    If Not IsError(hit) Then Set VectorLookup = res.Cells(hit)
End Function

' One value, or an error when the argument is missing or gives several values.
Private Function ScalarOf(ByVal ws As Worksheet, ByVal txt As String) As Variant
    Dim r As Range, v As Variant, item As Variant, n As Long
    Set r = TryRange(ws, txt)
    If Not r Is Nothing Then
        If r.CountLarge = 1 Then ScalarOf = r.Value2 Else ScalarOf = CVErr(xlErrValue)
        Exit Function
    End If
    v = ws.Evaluate(txt)
    If IsArray(v) Then                       ' arithmetic often gives a list of one value
        For Each item In v
            n = n + 1
            ScalarOf = item
        Next item
        If n <> 1 Then ScalarOf = CVErr(xlErrValue)
    Else
        ScalarOf = v
    End If
End Function

' Evaluate gives no cell when an argument holds arithmetic, such as OFFSET(A1,B1+1,0).
' Work out the arguments first, then find the cell.
Private Function StepByStep(ByVal ws As Worksheet, ByVal fn As String, ByVal args As Collection) As Range
    Dim base As Range, v(1 To 5) As Variant, i As Long, t As String, a As Variant
    If args.Count = 0 Then Exit Function
    Select Case fn
        Case "INDIRECT"
            a = ScalarOf(ws, args(1))
            If args.Count = 1 And VarType(a) = vbString Then Set StepByStep = TryRange(ws, a)
        Case "XLOOKUP"
            a = ScalarOf(ws, args(1))
            If IsError(a) Or IsEmpty(a) Then Exit Function
            If VarType(a) = vbString Then
                t = "XLOOKUP(""" & Replace(a, """", """""") & """"
            Else
                t = "XLOOKUP(" & Trim$(Str$(CDbl(a)))
            End If
            For i = 2 To args.Count
                t = t & "," & args(i)
            Next i
            Set StepByStep = TryRange(ws, t & ")")
        Case "INDEX", "OFFSET"
            Set base = TryRange(ws, args(1))
            If base Is Nothing Or args.Count > 5 Then Exit Function
            For i = 2 To args.Count
                If Len(args(i)) > 0 Then
                    v(i) = ScalarOf(ws, args(i))
                    If IsError(v(i)) Then Exit Function
                    If Not IsNumeric(v(i)) Then Exit Function
                End If
            Next i
            If fn = "OFFSET" Then
                Set base = base.Offset(Fix(v(2)), Fix(v(3)))
                If Fix(v(4)) > 0 Then Set base = base.Resize(Fix(v(4)))
                If Fix(v(5)) > 0 Then Set base = base.Resize(, Fix(v(5)))
                If v(4) < 0 Or v(5) < 0 Then Exit Function
                Set StepByStep = base
            ElseIf args.Count <= 3 And base.Areas.Count = 1 Then
                If args.Count = 2 And base.Rows.Count = 1 Then v(3) = v(2): v(2) = 1
                If args.Count = 2 And base.Columns.Count = 1 Then v(3) = 1
                If Fix(v(2)) < 0 Or Fix(v(3)) < 0 Or Fix(v(2)) > base.Rows.Count Or Fix(v(3)) > base.Columns.Count Then Exit Function
                If Fix(v(2)) > 0 Then Set base = base.Rows(Fix(v(2)))
                If Fix(v(3)) > 0 Then Set base = base.Columns(Fix(v(3)))
                Set StepByStep = base.Worksheet.Range(base.Address)
            End If
    End Select
End Function

' Evaluate does not know which cell it is working for, so fill that in.
Public Function InPlace(ByVal t As String, ByVal cell As Range) As String
    t = Replace(t, "COLUMN()", CStr(cell.Column), 1, -1, vbTextCompare)
    t = Replace(t, "ROW()", CStr(cell.Row), 1, -1, vbTextCompare)
    If InStr(t, "[") > 0 Then t = FillInRowRefs(t, cell)
    InPlace = t
End Function

' Replaces [@Col] style references by the address they mean for this cell, and gives [Col] its table name.
Private Function FillInRowRefs(ByVal t As String, ByVal cell As Range) As String
    Dim toks As Collection, i As Long, tok As Variant, r As Range
    Set toks = ExtractRefs("=" & t)
    For i = toks.Count To 1 Step -1
        tok = toks(i)
        If Not tok(3) Then
            If InStr(tok(0), "@") > 0 Or InStr(1, tok(0), "[#This Row]", vbTextCompare) > 0 Then
                Set r = RangeOf(CStr(tok(0)), cell)
                If Not r Is Nothing Then
                    t = Left$(t, tok(1) - 2) & r.Address(External:=True) & Mid$(t, tok(1) - 1 + tok(2))
                End If
            ElseIf Left$(tok(0), 1) = "[" And BangPos(tok(0)) = 0 Then
                If Not cell.ListObject Is Nothing Then t = Left$(t, tok(1) - 2) & cell.ListObject.Name & Mid$(t, tok(1) - 1)
            End If
        End If
    Next i
    FillInRowRefs = t
End Function

' ---------- only harmless formulas may be evaluated ----------

Private Function SAFE_FUNCTIONS() As String
    SAFE_FUNCTIONS = "|INDEX|MATCH|XMATCH|XLOOKUP|VLOOKUP|HLOOKUP|LOOKUP|OFFSET|INDIRECT|ADDRESS|CHOOSE|ROW|ROWS|COLUMN|COLUMNS|" & _
        "IF|IFS|IFERROR|IFNA|SWITCH|AND|OR|NOT|XOR|TRUE|FALSE|ISBLANK|ISERROR|ISNA|ISNUMBER|ISTEXT|N|T|" & _
        "SUM|SUMIF|SUMIFS|SUMPRODUCT|COUNT|COUNTA|COUNTBLANK|COUNTIF|COUNTIFS|AVERAGE|AVERAGEIF|AVERAGEIFS|" & _
        "MIN|MAX|MINIFS|MAXIFS|LARGE|SMALL|MEDIAN|SUBTOTAL|AGGREGATE|ABS|INT|MOD|ROUND|ROUNDUP|ROUNDDOWN|CEILING|FLOOR|TRUNC|SIGN|" & _
        "TEXT|VALUE|LEFT|RIGHT|MID|LEN|TRIM|UPPER|LOWER|PROPER|FIND|SEARCH|SUBSTITUTE|REPLACE|REPT|CONCAT|CONCATENATE|TEXTJOIN|EXACT|" & _
        "DATE|DATEVALUE|YEAR|MONTH|DAY|WEEKDAY|WEEKNUM|EOMONTH|EDATE|TODAY|NOW|FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|" & _
        "PMT|IPMT|PPMT|PV|FV|NPER|RATE|NPV|XNPV|IRR|XIRR|MIRR|SLN|DB|DDB|EFFECT|NOMINAL|CUMIPMT|CUMPRINC|" & _
        "PI|SQRT|EXP|LN|LOG|LOG10|POWER|PRODUCT|MROUND|SUMSQ|STDEV|STDEV.S|STDEV.P|VAR|VAR.S|VAR.P|CORREL|RANK|RANK.EQ|RANK.AVG|" & _
        "PERCENTILE|PERCENTILE.INC|PERCENTILE.EXC|QUARTILE|QUARTILE.INC|DAYS|DATEDIF|YEARFRAC|NETWORKDAYS|WORKDAY|TIME|HOUR|MINUTE|SECOND|"
End Function

Public Function SafeToEvaluate(ByVal t As String, ByVal ws As Worksheet) As Boolean
    Dim tok As Variant
    If InStr(t, ":\") > 0 Or InStr(t, "\\") > 0 Or InStr(t, "://") > 0 Then Exit Function    ' closed source
    If Not OnlySafeCalls(t) Then Exit Function
    For Each tok In ExtractRefs("=" & t)
        If Not tok(3) Then
            If Not NameIsSafe(CStr(tok(0)), ws) Then Exit Function
        End If
    Next tok
    SafeToEvaluate = True
End Function

' True when every function in the text is on the list above. Custom functions are not.
Private Function OnlySafeCalls(ByVal t As String) As Boolean
    Dim i As Long, s As Long, c As String, w As String
    i = 1
    Do While i <= Len(t)
        c = Mid$(t, i, 1)
        If c = """" Then
            i = SkipQuoted(t, i, """")
        ElseIf c = "'" Then
            i = SkipQuoted(t, i, "'")
        ElseIf c = "[" Then
            i = SkipBrackets(t, i)
        ElseIf IsWordChar(c) Then
            s = i
            i = SkipWord(t, i)
            If Mid$(t, i, 1) = "(" Then
                If s > 1 Then If Mid$(t, s - 1, 1) = "!" Then Exit Function
                w = UCase$(BareName(Mid$(t, s, i - s)))
                If InStr(SAFE_FUNCTIONS(), "|" & w & "|") = 0 Then Exit Function
            End If
        Else
            i = i + 1
        End If
    Loop
    OnlySafeCalls = True
End Function

' A defined name can hide a formula: check that one too.
Private Function NameIsSafe(ByVal tok As String, ByVal ws As Worksheet) As Boolean
    Dim nm As Name, def As String
    Set nm = FindName(Mid$(tok, InStrRev(tok, "!") + 1), ws)
    If nm Is Nothing Then
        NameIsSafe = True
    Else
        def = nm.RefersTo
        NameIsSafe = (InStr(def, "(") = 0)
        If Not NameIsSafe Then NameIsSafe = OnlySafeCalls(def) And InStr(def, ":\") = 0 And InStr(def, "://") = 0
    End If
End Function

' True when the text uses a name that means another cell in each place: Excel would work it out for the wrong one.
Public Function FJ_HasRelativeName(ByVal t As String, ByVal ws As Worksheet) As Boolean
    Dim tok As Variant, nm As Name, s As String
    For Each tok In ExtractRefs("=" & t)
        s = Mid$(tok(0), InStrRev(tok(0), "!") + 1)
        If Not tok(3) And InStr(s, "[") = 0 And InStr(s, ":") = 0 And InStr(s, "$") = 0 And Not IsPlainCell(s) Then
            Set nm = FindName(s, ws)
            If Not nm Is Nothing Then
                s = nm.RefersToR1C1
                If InStr(s, "R[") > 0 Or InStr(s, "C[") > 0 Then FJ_HasRelativeName = True: Exit Function
            End If
        End If
    Next tok
End Function

' E12 or AB7. No name can look like that, so there is no need to search for one.
Private Function IsPlainCell(ByVal s As String) As Boolean
    Dim i As Long
    Do While Mid$(s, i + 1, 1) Like "[A-Za-z]"
        i = i + 1
    Loop
    If i < 1 Or i > 3 Or Len(s) = i Or Len(s) > i + 7 Then Exit Function
    If i = 3 And UCase$(Left$(s, 3)) > "XFD" Then Exit Function
    IsPlainCell = Not Mid$(s, i + 1) Like "*[!0-9]*"
End Function

Private Function FindName(ByVal bare As String, ByVal ws As Worksheet) As Name
    On Error Resume Next
    Set FindName = ws.Names(bare)
    If FindName Is Nothing Then Set FindName = ws.Parent.Names(bare)
End Function

Public Function TryRange(ByVal ws As Worksheet, ByVal txt As String) As Range
    If Len(txt) = 0 Or Len(txt) > 255 Then Exit Function
    If Not SafeToEvaluate(txt, ws) Then Exit Function
    On Error Resume Next
    Set TryRange = ws.Evaluate(txt)
End Function

Public Function BareName(ByVal fn As String) As String
    BareName = Replace(Replace(fn, "_xlfn.", "", 1, -1, vbTextCompare), "_xlws.", "", 1, -1, vbTextCompare)
End Function

' ---------- reading the formula text ----------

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

' Splits a formula into the references, names and lookup calls it uses, in order.
' Each item: text, start position, length, True for a lookup call.
Public Function ExtractRefs(ByVal f As String) As Collection
    Dim out As New Collection, i As Long, n As Long, c As String, s As Long, j As Long
    n = Len(f)
    i = 2
    Do While i <= n
        c = Mid$(f, i, 1)
        If c = """" Then
            i = SkipQuoted(f, i, """")
        ElseIf c = "{" Then
            i = SkipArray(f, i)
        ElseIf c = "#" Then
            s = i
            i = SkipError(f, i)
            If IsRefError(f, s) Then AddToken out, f, s, i, False
        ElseIf c = "'" Then
            s = i
            i = SkipQuoted(f, i, "'")
            If Mid$(f, i, 1) = "!" Then i = ReadRef(f, s, i + 1, out)
        ElseIf c = "[" Then
            s = i
            i = SkipBrackets(f, i)
            If Not IsWordChar(Mid$(f, i, 1)) Then AddToken out, f, s, i, False    ' [@Amt] inside a table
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

Private Sub AddToken(ByVal out As Collection, ByVal f As String, ByVal s As Long, ByVal e As Long, ByVal isCall As Boolean)
    out.Add Array(Mid$(f, s, e - s), s, e - s, isCall)
End Sub

' Reads the part after any sheet prefix, starting at p. The token starts at s.
Private Function ReadRef(ByVal f As String, ByVal s As Long, ByVal p As Long, ByVal out As Collection) As Long
    Dim i As Long, j As Long, w As String
    If Mid$(f, p, 1) = "#" Then
        ReadRef = SkipError(f, p)
        If IsRefError(f, p) Then AddToken out, f, s, ReadRef, False
        Exit Function
    End If
    i = SkipWord(f, p)
    If i = p Then ReadRef = p + 1: Exit Function
    w = Mid$(f, p, i - p)
    Select Case Mid$(f, i, 1)
        Case "("                                ' a function, not a reference
            If s = p Then
                If InStr("|INDEX|OFFSET|INDIRECT|XLOOKUP|VLOOKUP|HLOOKUP|LOOKUP|", "|" & UCase$(BareName(w)) & "|") > 0 Then
                    AddToken out, f, s, SkipParens(f, i), True
                End If
            End If
            ReadRef = i + 1
            Exit Function
        Case "["                                ' table reference
            i = SkipBrackets(f, i)
        Case ":"
            j = SkipWord(f, i + 1)
            If j > i + 1 And Mid$(f, j, 1) <> "(" And Mid$(f, j, 1) <> "!" Then i = j
    End Select
    If Mid$(f, i, 1) = "#" Then i = i + 1       ' spill range A1#
    If s < p Or Not IsConstant(Mid$(f, s, i - s)) Then AddToken out, f, s, i, False
    ReadRef = i
End Function

' The arguments of FN(a,b,c), split at the top-level commas.
Private Function SplitArgs(ByVal t As String) As Collection
    Dim out As New Collection, i As Long, s As Long, c As String, last As Long
    i = InStr(t, "(") + 1
    s = i
    last = SkipParens(t, i - 1) - 1
    Do While i <= last
        c = Mid$(t, i, 1)
        If i = last Or c = "," Then
            out.Add Trim$(Mid$(t, s, i - s))
            i = i + 1
            s = i
        Else
            i = SkipAny(t, i)
        End If
    Loop
    Set SplitArgs = out
End Function

Public Function SkipAny(ByVal f As String, ByVal i As Long) As Long
    Select Case Mid$(f, i, 1)
        Case """": SkipAny = SkipQuoted(f, i, """")
        Case "'": SkipAny = SkipQuoted(f, i, "'")
        Case "{": SkipAny = SkipArray(f, i)
        Case "[": SkipAny = SkipBrackets(f, i)
        Case "(": SkipAny = SkipParens(f, i)
        Case Else: SkipAny = i + 1
    End Select
End Function

' i is on "("; returns the position after the matching ")".
Private Function SkipParens(ByVal f As String, ByVal i As Long) As Long
    i = i + 1
    Do While i <= Len(f)
        If Mid$(f, i, 1) = ")" Then Exit Do
        i = SkipAny(f, i)
    Loop
    SkipParens = i + 1
End Function

Private Function IsConstant(ByVal w As String) As Boolean
    If InStr(w, ":") > 0 Then Exit Function
    If Left$(w, 1) Like "[0-9.]" Then IsConstant = True
    If UCase$(w) = "TRUE" Or UCase$(w) = "FALSE" Then IsConstant = True
End Function

Public Function IsWordChar(ByVal c As String) As Boolean
    If Len(c) = 0 Then Exit Function
    IsWordChar = (c Like "[A-Za-z0-9_.$\?]") Or AscW(c) > 127 Or AscW(c) < 0
End Function

Public Function SkipWord(ByVal f As String, ByVal i As Long) As Long
    Do While IsWordChar(Mid$(f, i, 1))
        i = i + 1
    Loop
    SkipWord = i
End Function

' i is on the opening quote; returns the position after the closing one.
Public Function SkipQuoted(ByVal f As String, ByVal i As Long, ByVal q As String) As Long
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

Public Function SkipArray(ByVal f As String, ByVal i As Long) As Long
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

Public Function SkipBrackets(ByVal f As String, ByVal i As Long) As Long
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

Private Function IsRefError(ByVal f As String, ByVal i As Long) As Boolean
    IsRefError = StrComp(Mid$(f, i, 5), "#REF!", vbTextCompare) = 0
End Function

Public Function SkipError(ByVal f As String, ByVal i As Long) As Long
    Dim e As Variant, j As Long
    For Each e In Array("#REF!", "#N/A", "#NAME?", "#VALUE!", "#DIV/0!", "#NUM!", "#NULL!", "#SPILL!", "#CALC!")
        If StrComp(Mid$(f, i, Len(e)), e, vbTextCompare) = 0 Then
            i = i + Len(e)
            If e = "#REF!" Then                 ' a deleted sheet leaves #REF!A1:A5, or #REF!#REF!
                If IsRefError(f, i) Then i = i + 5
                j = SkipWord(f, i)
                If j > i And Mid$(f, j, 1) <> "(" Then
                    i = j
                    If Mid$(f, i, 1) = ":" Then
                        j = SkipWord(f, i + 1)
                        If j > i + 1 And Mid$(f, j, 1) <> "(" And Mid$(f, j, 1) <> "!" Then i = j
                    End If
                End If
            End If
            SkipError = i
            Exit Function
        End If
    Next e
    SkipError = i + 1
End Function

' ---------- used by the automated tests ----------

Public Function FJ_Test_List(ByVal cell As Range) As String
    Dim i As Long
    CollectLinks cell
    For i = 1 To mCount
        FJ_Test_List = FJ_Test_List & IIf(i > 1, " | ", "") & mLinks(i).Label
    Next i
End Function

' The list as it is shown: NAME (remark) { argument: place = value | ... }
Public Function FJ_Test_Lines(ByVal cell As Range) As String
    Dim i As Long, s As String, first As Boolean
    CollectLinks cell
    first = True
    For i = 1 To mLineCount
        With mLines(i)
            If .Kind = LINE_END Then
                s = s & " }": first = False
            Else
                If Not first Then s = s & " | "
                If Not .Used Then s = s & "-"
                If .Kind = LINE_FUNCTION Then
                    s = s & .Name & IIf(Len(.Place) > 0, " (" & .Place & ")", "") & " { ": first = True
                Else
                    s = s & IIf(Len(.Name) > 0, .Name & ": ", "") & .Place & " = " & .Shown: first = False
                End If
            End If
        End With
    Next i
    FJ_Test_Lines = SM_Ascii(s)
End Function

' The signs, the result of each function and the sum.
Public Function FJ_Test_Sum(ByVal cell As Range) As String
    CollectLinks cell
    FJ_Test_Sum = SM_Test(mLines, mLineCount)
End Function

' The mark of each link in the list.
Public Function FJ_Test_Marks(ByVal cell As Range) As String
    Dim i As Long
    CollectLinks cell
    For i = 1 To mLineCount
        If mLines(i).Kind = LINE_LINK Then FJ_Test_Marks = FJ_Test_Marks & IIf(Len(FJ_Test_Marks) > 0, " | ", "") & mLinks(mLines(i).Link).Place & " " & Choose(mLines(i).Mark + 1, "none", "formula", "typed", "error")
    Next i
End Function

' The list as a picture, with one link marked. tall: height in pixels, 0 for all of it.
Public Function FJ_Test_Picture(ByVal cell As Range, ByVal sel As Long, ByVal tall As Long) As Object
    Dim w As Long, h As Long
    CollectLinks cell
    PN_Layout mLines, mLineCount, OV_Dpi(Application.hwnd), w, h
    If tall = 0 Or tall > h Then tall = h
    Set FJ_Test_Picture = PN_Picture(w, tall, PN_TopFor(sel, 0, tall, h), sel)
    PN_Forget
    ForgetLinks
End Function

' The parts of the formula that would be highlighted for each link.
Public Function FJ_Test_Parts(ByVal cell As Range) As String
    Dim i As Long, p As Variant, q() As String, s As String
    CollectLinks cell
    For i = 1 To mCount
        s = ""
        For Each p In Split(mLinks(i).Pos, ";")
            q = Split(p, ",")
            s = s & IIf(Len(s) > 0, " + ", "") & Mid$(mFormula, CLng(q(0)), CLng(q(1)))
        Next p
        FJ_Test_Parts = FJ_Test_Parts & IIf(i > 1, " | ", "") & s
    Next i
End Function

Public Function FJ_Test_Go(ByVal cell As Range, ByVal i As Long) As String
    Application.Goto cell
    CollectLinks cell
    GoToLink i
    FJ_Test_Go = FJ_Test_Where()
End Function

' Standard choices for tests, whatever the user has chosen on the tab.
Public Sub FJ_Test_Defaults()
    mTesting = True: mLoaded = True
    FJ_Stop
    mOn = True: mHighlight = True: mReopen = True
    FJ_Start
End Sub

Public Function FJ_Test_ShowTab() As Boolean
    If mRibbon Is Nothing Then Exit Function          ' Excel has not drawn it yet
    mRibbon.ActivateTab "fjTab"
    FJ_Test_ShowTab = True
End Function

Public Function FJ_Test_Opened() As String
    FJ_Test_Opened = mOpened
End Function

Public Function FJ_Test_Version() As String
    FJ_Test_Version = FJ_VERSION
End Function

Public Function FJ_Test_Choices() As String
    FJ_Test_Choices = "On=" & mOn & " Highlight=" & mHighlight & " Reopen=" & mReopen & " listening=" & Not (mEvents Is Nothing)
End Function

Public Function FJ_Test_Where() As String
    FJ_Test_Where = "[" & ActiveWorkbook.Name & "]" & ActiveSheet.Name & "!" & Selection.Address(False, False)
End Function

Public Function FJ_Test_SamePath(ByVal a As String, ByVal b As String) As String
    FJ_Test_SamePath = Choose(ComparePaths(a, b), "same", "different", "unsure")
End Function

' Made-up synced folders: "folder|address;folder|address". Empty: the real ones.
Public Sub FJ_Test_Synced(ByVal list As String)
    mTesting = True: mTestSynced = list
End Sub
