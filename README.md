Attribute VB_Name = "PharmaInventory"
Option Explicit
'==============================================================================================
'  PHARMA INVENTORY - MACROS  (generated; column letters come from the workbook generator)
'
'  HOW TO INSTALL (owner, once, 5 minutes):
'    1. Open Pharma_Inventory_PRODUCTION.xlsx in Excel and File > Save As > "Excel Macro-Enabled Workbook (*.xlsm)".
'    2. Press Alt+F11 > File > Import File... > choose this PharmaInventory_Macros.bas > close the VBA window.
'    3. On the "Stock Warning" sheet: Developer tab > Insert > Button (Form Control) ->
'         draw one button, assign "CreateNextDay"   (label: Create Next Day)
'         draw a second,  assign "CreateNextMonth"  (label: Create Next Month)
'         draw a third,   assign "OwnerUnlock"      (label: Owner unlock)  - optional
'    4. File > Options > Trust Center > keep macros enabled for this file / place it in a Trusted Location.
'  The sheet-protection password below is the same one used by the workbook generator. CHANGE IT (see README).
'
'  STATUS: written to mirror, step for step, the Python simulator that was tested with LibreOffice.
'          It has NOT been run inside Microsoft Excel (no Excel in the build environment) - run the
'          dry-run checklist in README section 9 on a COPY before real use.
'==============================================================================================
Private Const PWD As String = "owner2026"
Private Const LOG_SHEET As String = "Transfer Log"
Private Const FIRST_ROW As Long = 5                 ' first product row on a daily sheet
Private Const COL_OPEN As Long = 4                  ' D
Private Const COL_CLOSE As Long = 5                 ' E
Private Const COL_SUB As Long = 6                   ' F  SUB STORE
Private Const COL_BATCH As Long = 7                 ' G  OLD / NEW
Private Const COL_CHECK As Long = 8                 ' H  TRANSFER CHECK
Private Const COL_MR_FIRST As Long = 9   ' first MR column (VIKASH return)
Private Const COL_ST_LAST As Long = 41     ' last stockist column
Private Const COL_PHYS As Long = 42
Private Const COL_REM As Long = 44
Private Const LIVE_FIRST_ROW As Long = 6            ' Transfer Log: first live row
Private Const LOG_COLS As Long = 11                 ' A..K

'---------------------------------------------------------------------------------------------
'  Small helpers
'---------------------------------------------------------------------------------------------
Private Function Nm(ByVal n As String) As Range
    Set Nm = ThisWorkbook.Names(n).RefersToRange
End Function

Private Function DayWs() As Worksheet                 ' the active daily sheet = the sheet DAY_DATE points to
    Set DayWs = Nm("DAY_DATE").Worksheet
End Function

Private Function WhWs() As Worksheet                  ' the active monthly warehouse sheet
    Set WhWs = Nm("WH_MONTH").Worksheet
End Function

Private Function SheetExists(ByVal n As String) As Boolean
    Dim s As Worksheet
    For Each s In ThisWorkbook.Worksheets
        If StrComp(s.Name, n, vbTextCompare) = 0 Then SheetExists = True: Exit Function
    Next s
End Function

Private Function EnglishMonth(ByVal d As Date) As String
    EnglishMonth = Choose(Month(d), "January", "February", "March", "April", "May", "June", "July", _
                          "August", "September", "October", "November", "December")
End Function

Private Sub ProtectIt(ByVal ws As Worksheet)
    ws.Protect Password:=PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFormattingColumns:=True
End Sub

Private Sub UnprotectIt(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Unprotect PWD
    On Error GoTo 0
End Sub

Private Sub BackupNow(ByVal tag As String)
    Dim p As String, ext As String, base As String
    p = ThisWorkbook.Path
    If Len(p) = 0 Then Err.Raise vbObjectError + 513, , "Please save the workbook first (it has no folder yet)."
    If Dir(p & "\Backup", vbDirectory) = "" Then MkDir p & "\Backup"
    ext = Mid$(ThisWorkbook.Name, InStrRev(ThisWorkbook.Name, "."))
    base = Left$(ThisWorkbook.Name, InStrRev(ThisWorkbook.Name, ".") - 1)
    ThisWorkbook.SaveCopyAs p & "\Backup\" & base & "_" & tag & "_" & Format$(Now, "yyyymmdd_hhnnss") & ext
End Sub

'  Replace every formula on a sheet by its current value, lock every cell and protect the sheet
Private Sub FreezeSheet(ByVal ws As Worksheet)
    Dim c As Range
    UnprotectIt ws
    For Each c In ws.UsedRange.Cells
        If c.HasFormula Then c.Value = c.Value
    Next c
    ws.Cells.Locked = True
    ws.Tab.Color = RGB(128, 128, 128)
    ProtectIt ws
End Sub

'  Copying a sheet makes sheet-level duplicates of workbook names that point to it - remove them
Private Sub DropLocalNames(ByVal ws As Worksheet)
    Dim i As Long
    For i = ThisWorkbook.Names.Count To 1 Step -1
        On Error Resume Next
        If ThisWorkbook.Names(i).RefersToRange.Worksheet.Name = ws.Name Then
            If InStr(ThisWorkbook.Names(i).Name, "!") > 0 Then ThisWorkbook.Names(i).Delete
        End If
        On Error GoTo 0
    Next i
End Sub

Private Sub PointDayNames(ByVal ws As Worksheet)
    Dim defs As Variant, d As Variant, n As Long
    n = Nm("DAY_PROD").Rows.Count
    defs = Array( _
        Array("DAY_PROD", "A"), _
        Array("DAY_CLOSE", "E"), _
        Array("DAY_SEL", "G"), _
        Array("DAY_CHECK", "H"), _
        Array("DAY_DIFF", "AQ"), _
        Array("DAY_SEQ", "BH"), _
        Array("DAY_TYPE", "AX"), _
        Array("DAY_BNO", "AZ"), _
        Array("DAY_MFG", "BF"), _
        Array("DAY_EXP", "BA"), _
        Array("DAY_CASEQ", "BB"), _
        Array("DAY_QTY", "BG"))
    For Each d In defs
        ThisWorkbook.Names(d(0)).RefersTo = "='" & ws.Name & "'!$" & d(1) & "$" & FIRST_ROW & ":$" & d(1) & "$" & (FIRST_ROW + n - 1)
    Next d
    ThisWorkbook.Names("DAY_DATE").RefersTo = "='" & ws.Name & "'!$A$2"
    ThisWorkbook.Names("DAY_VERIFIER").RefersTo = "='" & ws.Name & "'!$D$2"
End Sub

Private Sub PointWhNames(ByVal ws As Worksheet, ByVal m0 As Long, ByVal m1 As Long, ByVal r0 As Long, ByVal r1 As Long)
    Dim defs As Variant, d As Variant
    defs = Array( _
        Array("WH_PROD", "A"), _
        Array("WH_TYPE", "B"), _
        Array("WH_BATCH", "C"), _
        Array("WH_MFG", "D"), _
        Array("WH_EXP", "E"), _
        Array("WH_CASE", "F"), _
        Array("WH_OPEN", "H"), _
        Array("WH_ADJ", "K"), _
        Array("WH_CLOSE", "N"), _
        Array("WH_CASES", "O"), _
        Array("WH_KEY", "AX"))
    For Each d In defs
        ThisWorkbook.Names(d(0)).RefersTo = "='" & ws.Name & "'!$" & d(1) & "$" & m0 & ":$" & d(1) & "$" & m1
    Next d
    defs = Array( _
        Array("RC_DATE", "A"), _
        Array("RC_PROD", "B"), _
        Array("RC_TYPE", "C"), _
        Array("RC_STAT", "H"), _
        Array("RC_COUNT", "AY"))
    For Each d In defs
        ThisWorkbook.Names(d(0)).RefersTo = "='" & ws.Name & "'!$" & d(1) & "$" & r0 & ":$" & d(1) & "$" & r1
    Next d
    ThisWorkbook.Names("WH_MONTH").RefersTo = "='" & ws.Name & "'!$B$2"
    ThisWorkbook.Names("GOLIVE").RefersTo = "='" & ws.Name & "'!$B$3"
    ThisWorkbook.Names("WH_MISSING").RefersTo = "='" & ws.Name & "'!$R$3:$AV$3"
End Sub

'---------------------------------------------------------------------------------------------
'  Permanent Transfer Log - copy today's live lines as VALUES (once; safe to re-run)
'---------------------------------------------------------------------------------------------
Private Sub CommitTransfers(ByVal wsDay As Worksheet)
    Dim tl As Worksheet, expected As Long, have As Long, n As Long, i As Long, r As Long, w As Long
    Dim permSrc As Range, permFirst As Long, permLast As Long, liveCount As Long
    Set tl = ThisWorkbook.Worksheets(LOG_SHEET)
    UnprotectIt tl
    Set permSrc = Nm("PERM_SRC")
    permFirst = permSrc.Row: permLast = permSrc.Row + permSrc.Rows.Count - 1
    expected = Application.WorksheetFunction.CountIf(Nm("DAY_QTY"), ">0")          ' transfers that must be in the log
    have = Application.WorksheetFunction.CountIf(permSrc, CDbl(wsDay.Range("A2").Value))   ' source column holds the DATE
    If have = expected Then GoTo Done                                              ' already saved (repeat click / resume)
    If have > 0 Then                                                               ' interrupted earlier: clear partial lines, redo
        For r = permFirst To permLast
            If IsDate(tl.Cells(r, 10).Value) Then
                If CDbl(tl.Cells(r, 10).Value) = CDbl(wsDay.Range("A2").Value) Then tl.Range(tl.Cells(r, 1), tl.Cells(r, LOG_COLS)).ClearContents
            End If
        Next r
        Application.Calculate
    End If
    liveCount = Nm("DAY_PROD").Rows.Count
    w = permFirst
    For i = 0 To liveCount - 1
        r = LIVE_FIRST_ROW + i
        If Len(CStr(tl.Cells(r, 1).Value)) > 0 Then
            Do While Len(CStr(tl.Cells(w, 1).Value)) > 0
                w = w + 1
                If w > permLast Then Err.Raise vbObjectError + 514, , "The permanent Transfer Log is full. Ask the owner to start a new year file."
            Loop
            tl.Range(tl.Cells(w, 1), tl.Cells(w, LOG_COLS)).Value = tl.Range(tl.Cells(r, 1), tl.Cells(r, LOG_COLS)).Value
            n = n + 1
        End If
    Next i
    If n <> expected Then Err.Raise vbObjectError + 515, , "Transfer Log count mismatch (" & n & " saved, " & expected & " expected). Nothing was locked."
Done:
    ProtectIt tl
End Sub

'---------------------------------------------------------------------------------------------
'  CREATE NEXT DAY  (button)
'  Order of work: checks -> backup -> permanent log -> build the new sheet(s) -> [commit point] ->
'  lock yesterday -> repoint names.  Anything that fails BEFORE the commit point leaves the old day untouched
'  (stray new sheets are deleted by the error handler), so a power failure never leaves half a roll-over.
'---------------------------------------------------------------------------------------------
Public Sub CreateNextDay()
    Dim wsOld As Worksheet, wsNew As Worksheet, wsWhNew As Worksheet, wsWhOld As Worksheet
    Dim nxt As Date, newName As String
    Dim r As Long, r0 As Long, r1 As Long, bad As Long, neg As Long, notCounted As Long
    Dim m0 As Long, m1 As Long, rc0 As Long, rc1 As Long
    Dim whMonth As Date, v As Variant, committed As Boolean
    Dim oldCalc As XlCalculation
    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    Set wsOld = DayWs()
    nxt = CDate(wsOld.Range("A2").Value) + 1
    newName = Format$(nxt, "dd-mm-yyyy")
    r0 = FIRST_ROW: r1 = FIRST_ROW + Nm("DAY_PROD").Rows.Count - 1

    If SheetExists(newName) Then                                                   ' repeated click
        MsgBox "The sheet " & newName & " already exists - nothing was changed.", vbInformation
        GoTo Finish
    End If

    '--- stop if today's sheet is not clean
    For r = r0 To r1
        If Left$(CStr(wsOld.Cells(r, COL_CHECK).Value), 8) = "REJECTED" Then bad = bad + 1
        v = wsOld.Cells(r, COL_CLOSE).Value
        If IsNumeric(v) And Not IsEmpty(v) Then
            If v < 0 Then neg = neg + 1
        End If
        If IsEmpty(wsOld.Cells(r, COL_PHYS).Value) Then notCounted = notCounted + 1
    Next r
    If bad > 0 Then MsgBox bad & " SUB STORE line(s) are REJECTED. Fix or clear them first.", vbExclamation: GoTo Finish
    If neg > 0 Then MsgBox neg & " product(s) have NEGATIVE closing stock. Correct the sheet first.", vbExclamation: GoTo Finish
    If notCounted > 0 Then
        If MsgBox(notCounted & " product(s) have no PHYSICAL count. Create the next day anyway?", vbYesNo + vbQuestion) = vbNo Then GoTo Finish
    End If
    If MsgBox("Create " & newName & " and lock " & wsOld.Name & "?", vbYesNo + vbQuestion) = vbNo Then GoTo Finish

    Application.Calculation = xlCalculationManual                                  ' nothing recalculates until the commit point
    BackupNow "before_" & newName                                                  ' 1. dated backup
    CommitTransfers wsOld                                                          ' 2. today's transfers -> permanent log (values, once)

    whMonth = WhWs().Range("B2").Value                                             ' 3. new month? prepare next warehouse sheet
    If Year(nxt) <> Year(whMonth) Or Month(nxt) <> Month(whMonth) Then
        Set wsWhOld = WhWs()
        m0 = Nm("WH_PROD").Row: m1 = m0 + Nm("WH_PROD").Rows.Count - 1
        rc0 = Nm("RC_DATE").Row: rc1 = rc0 + Nm("RC_DATE").Rows.Count - 1
        Set wsWhNew = PrepareNextWarehouse(wsWhOld, m0, m1, rc0, rc1)
    End If

    wsOld.Copy After:=wsOld                                                        ' 4. new daily sheet = copy of today (formulas intact)
    Set wsNew = ThisWorkbook.Worksheets(wsOld.Index + 1)
    DropLocalNames wsNew
    UnprotectIt wsNew
    wsNew.Name = newName
    wsNew.Range("A2").Value = nxt
    wsNew.Range("D2").ClearContents                                                ' verified-by
    For r = r0 To r1
        v = wsOld.Cells(r, COL_CLOSE).Value                                        ' yesterday's closing = today's opening (a VALUE)
        If IsNumeric(v) And Not IsEmpty(v) Then wsNew.Cells(r, COL_OPEN).Value = v Else wsNew.Cells(r, COL_OPEN).ClearContents
        wsNew.Cells(r, COL_OPEN).Locked = True
        wsNew.Cells(r, COL_OPEN).Interior.Color = RGB(242, 242, 242)
        wsNew.Cells(r, COL_OPEN).Font.Color = RGB(0, 0, 0)
        wsNew.Cells(r, COL_SUB).ClearContents                                      ' SUB STORE
        wsNew.Cells(r, COL_BATCH).ClearContents                                    ' batch confirmation
        wsNew.Range(wsNew.Cells(r, COL_MR_FIRST), wsNew.Cells(r, COL_ST_LAST)).ClearContents   ' MR return/issue/sample + stockists
        wsNew.Cells(r, COL_PHYS).ClearContents
        wsNew.Cells(r, COL_REM).ClearContents
    Next r                                                                         ' (stockist HEADINGS in row 4 are kept - editable)
    wsNew.Tab.Color = RGB(112, 173, 71)

    '=== COMMIT POINT: from here only quick, local operations ===
    committed = True
    FreezeSheet wsOld                                                              ' 5. lock yesterday (values only, protected)
    If Not wsWhNew Is Nothing Then
        FreezeSheet wsWhOld                                                        '    lock last month (values only, protected)
        PointWhNames wsWhNew, m0, m1, rc0, rc1
        ProtectIt wsWhNew
    End If
    PointDayNames wsNew                                                            ' 6. DAY_* names now follow the new sheet
    ProtectIt wsNew
    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    wsNew.Activate
    MsgBox newName & " is ready. " & wsOld.Name & " is now locked." & IIf(wsWhNew Is Nothing, "", vbCrLf & wsWhNew.Name & " created; " & wsWhOld.Name & " is locked."), vbInformation
Finish:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Dim msg As String: msg = Err.Description
    Application.DisplayAlerts = False
    On Error Resume Next
    If Not committed Then                                                          ' undo half-built sheets - the old day is untouched
        If Not wsNew Is Nothing Then wsNew.Delete
        If Not wsWhNew Is Nothing Then wsWhNew.Delete
        DropLocalNames wsOld
    End If
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Create Next Day stopped: " & msg & vbCrLf & vbCrLf & _
           "Nothing was locked or lost - a backup is in the Backup folder. Fix the message above and press the button again.", vbCritical
End Sub

'---------------------------------------------------------------------------------------------
'  CREATE NEXT MONTH (button) - month roll-over happens inside CreateNextDay on the last day of the month
'---------------------------------------------------------------------------------------------
Public Sub CreateNextMonth()
    Dim d As Date, whMonth As Date
    whMonth = WhWs().Range("B2").Value
    d = CDate(DayWs().Range("A2").Value)
    If d <> DateSerial(Year(whMonth), Month(whMonth) + 1, 0) Then
        MsgBox "Create Next Month is done on the LAST day of the month, after that day's stock work is complete." & vbCrLf & _
               "The active sheet is " & Format$(d, "dd-mm-yyyy") & ". When you reach the last day of the month, press this button again " & _
               "(or Create Next Day) - the warehouse rolls over automatically.", vbInformation
        Exit Sub
    End If
    CreateNextDay
End Sub

'  Builds (but does not yet activate) next month's warehouse sheet: December -> January
Private Function PrepareNextWarehouse(ByVal wsOld As Worksheet, ByVal m0 As Long, ByVal m1 As Long, _
                                      ByVal rc0 As Long, ByVal rc1 As Long) As Worksheet
    Dim wsNew As Worksheet, ms As Date, ns As Date, nm2 As String
    Dim r As Long, oOpen As Double, nOpen As Double
    ms = wsOld.Range("B2").Value
    ns = DateSerial(Year(ms), Month(ms) + 1, 1)
    nm2 = EnglishMonth(ns) & " Warehouse"
    If SheetExists(nm2) Then Err.Raise vbObjectError + 516, , nm2 & " already exists."
    For r = m0 To m1
        If wsOld.Cells(r, 14).Value < 0 Then Err.Raise vbObjectError + 517, , "Warehouse stock is negative on row " & r & " - correct it before month end."
    Next r
    wsOld.Copy After:=wsOld
    Set wsNew = ThisWorkbook.Worksheets(wsOld.Index + 1)
    DropLocalNames wsNew
    UnprotectIt wsNew
    wsNew.Name = nm2
    wsNew.Range("B2").Value = ns
    wsNew.Range("B3").Value = ns
    For r = m0 To m1 Step 2                                                        ' OLD row r, NEW row r+1
        oOpen = Val(wsOld.Cells(r, 14).Value)                                      ' last month's closing (column N)
        nOpen = Val(wsOld.Cells(r + 1, 14).Value)
        If oOpen <= 0 And nOpen > 0 Then                                           ' OLD finished: NEW details move to the OLD row
            wsNew.Range(wsNew.Cells(r, 3), wsNew.Cells(r, 7)).Value = wsOld.Range(wsOld.Cells(r + 1, 3), wsOld.Cells(r + 1, 7)).Value
            wsNew.Cells(r, 8).Value = nOpen
            wsNew.Range(wsNew.Cells(r + 1, 3), wsNew.Cells(r + 1, 8)).ClearContents
        Else
            If oOpen > 0 Then wsNew.Cells(r, 8).Value = oOpen Else wsNew.Range(wsNew.Cells(r, 3), wsNew.Cells(r, 8)).ClearContents
            If nOpen > 0 Then wsNew.Cells(r + 1, 8).Value = nOpen Else wsNew.Range(wsNew.Cells(r + 1, 3), wsNew.Cells(r + 1, 8)).ClearContents
        End If
        wsNew.Cells(r, 11).ClearContents                                           ' approved adjustments start again at zero
        wsNew.Cells(r + 1, 11).ClearContents
    Next r
    wsNew.Range(wsNew.Cells(rc0, 1), wsNew.Cells(rc1, 6)).ClearContents            ' receipt lines (date .. extra boxes)
    wsNew.Tab.Color = RGB(237, 125, 49)
    Set PrepareNextWarehouse = wsNew
End Function

'---------------------------------------------------------------------------------------------
'  OWNER TOOLS
'---------------------------------------------------------------------------------------------
Public Sub OwnerUnlock()
    Dim p As String
    p = InputBox("Owner password:", "Unlock this sheet")
    If p = "" Then Exit Sub
    On Error Resume Next
    ActiveSheet.Unprotect p
    If ActiveSheet.ProtectContents Then
        MsgBox "Wrong password.", vbExclamation
    Else
        MsgBox "Sheet unlocked. Make the correction, then run OwnerRelock.", vbInformation
    End If
End Sub

Public Sub OwnerRelock()
    ProtectIt ActiveSheet
    MsgBox "Sheet locked again.", vbInformation
End Sub
