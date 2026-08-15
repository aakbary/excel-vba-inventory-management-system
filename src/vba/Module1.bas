Attribute VB_Name = "Module1"
Option Explicit

'=========================================================
' PART A: GENERAL INVENTORY RULES
'=========================================================

'Public so worksheet code (Bangles/Mix) can use it
Public Function GetDateSoldForInventoryEntry(ByVal entryDate As Date) As Date

    Dim d As Date
    d = entryDate - 1

    'If yesterday was Monday, go back to Sunday
    If Weekday(d, vbMonday) = 1 Then
        d = d - 1
    End If

    GetDateSoldForInventoryEntry = d

End Function


'Runs when sheets change (called from ThisWorkbook)
Public Sub CheckSerialAndAutoDate(ByVal Target As Range, ByVal ws As Worksheet)

    Dim cell As Range
    Dim rng As Range
    Dim r As Long
    Dim serialValue As String
    Dim countMatch As Long
    Dim statusValue As String
    Dim statusCol As String

    'Skip boss sheets
    If ws.Name = "Boss_History" Or ws.Name = "Boss_Dashboard" Then Exit Sub

    '===========================
    ' PART 1: Auto Input Date + Auto AVAILABLE
    '===========================
    Set rng = Application.Intersect(Target, ws.Range("B:C"))

    If Not rng Is Nothing Then

        'Determine status column by sheet
        If UCase$(ws.Name) = "BANGLES" Or UCase$(ws.Name) = "MIX" Then
            statusCol = "F"
        Else
            statusCol = "E"
        End If

        For Each cell In rng.Cells

            r = cell.Row

            If r >= 2 Then

                'Auto Input Date
                If Len(ws.Cells(r, "A").Value) = 0 Then
                    ws.Cells(r, "A").Value = Date
                    ws.Cells(r, "A").NumberFormat = "mm/dd/yyyy"
                End If

                'Auto AVAILABLE
                If Len(Trim$(CStr(ws.Cells(r, statusCol).Value))) = 0 Then
                    If Len(Trim$(CStr(ws.Cells(r, "B").Value))) > 0 _
                       Or Len(Trim$(CStr(ws.Cells(r, "C").Value))) > 0 Then
                        ws.Cells(r, statusCol).Value = "AVAILABLE"
                    End If
                End If

            End If

        Next cell

    End If

    '===========================
    ' PART 2: Serial Uniqueness
    '===========================
    Set rng = Application.Intersect(Target, ws.Range("C2:C1000"))

    If Not rng Is Nothing Then

        For Each cell In rng.Cells

            r = cell.Row

            serialValue = UCase$(Trim$(CStr(cell.Value)))

            If Len(serialValue) > 0 Then
                If cell.Value <> serialValue Then cell.Value = serialValue
            End If

            If Len(serialValue) > 0 Then

                countMatch = Application.CountIf(ws.Columns("C"), serialValue)

                If countMatch > 1 Then

                    MsgBox "This Serial Number already exists." & vbNewLine & _
                           "Please use a unique serial.", _
                           vbCritical, "Duplicate Serial"

                    cell.ClearContents

                End If

            End If

        Next cell

    End If

    'Skip normal sold logic here for Bangles and Mix
    If UCase$(ws.Name) = "BANGLES" Or UCase$(ws.Name) = "MIX" Then Exit Sub

    '===========================
    ' PART 3: Auto Date Sold (normal sheets only)
    '===========================
    Set rng = Application.Intersect(Target, ws.Range("E2:E1000"))

    If Not rng Is Nothing Then

        For Each cell In rng.Cells

            r = cell.Row
            statusValue = UCase$(Trim$(CStr(ws.Cells(r, "E").Value)))

            If statusValue = "SOLD" Then

                If Len(ws.Cells(r, "F").Value) = 0 Then
                    ws.Cells(r, "F").Value = GetDateSoldForInventoryEntry(Date)
                    ws.Cells(r, "F").NumberFormat = "mm/dd/yyyy"
                End If

            ElseIf statusValue = "AVAILABLE" Then

                ws.Cells(r, "F").ClearContents

            End If

        Next cell

    End If

End Sub


'=========================================================
' PART B: SNAPSHOT SYSTEM (BOSS HISTORY)
'=========================================================

'All category sheets
Private Function CategorySheets() As Variant

    CategorySheets = Array( _
        "Mala", "Mangalsutra", "Necklace", "Rings", "Bracelets", _
        "Pendents", "Chains", "Earrings", "Sets", "Pend.Sets", _
        "Bangles", "Mix" _
    )

End Function


'Column layout per sheet
Private Sub GetCols(ByVal shName As String, _
                    ByRef colInput As String, _
                    ByRef colSerial As String, _
                    ByRef colWeight As String, _
                    ByRef colStatus As String, _
                    ByRef colDateSold As String, _
                    ByRef colPieces As String)

    If UCase$(shName) = "BANGLES" Or UCase$(shName) = "MIX" Then

        colInput = "A"
        colSerial = "C"
        colWeight = "D"
        colPieces = "E"
        colStatus = "F"
        colDateSold = "G"

    Else

        colInput = "A"
        colSerial = "C"
        colWeight = "D"
        colPieces = ""
        colStatus = "E"
        colDateSold = "F"

    End If

End Sub


'Manual runs
Public Sub GeneratePreviousMonthSnapshot()

    Dim dStart As Date, dEnd As Date

    GetPreviousMonthRange Date, dStart, dEnd
    GenerateSnapshot "MONTH", dStart, dEnd

End Sub


Public Sub GeneratePreviousYearSnapshot()

    Dim dStart As Date, dEnd As Date

    GetPreviousYearRange Date, dStart, dEnd
    GenerateSnapshot "YEAR", dStart, dEnd

End Sub


'Main snapshot generator
Public Sub GenerateSnapshot(ByVal periodType As String, _
                            ByVal periodStart As Date, _
                            ByVal periodEnd As Date)

    Dim hist As Worksheet
    Dim ws As Worksheet
    Dim shName As Variant
    Dim nextRow As Long

    Set hist = EnsureHistorySheet()

    Application.ScreenUpdating = False

    For Each shName In CategorySheets()

        If SnapshotCategoryAlreadyExists(hist, periodType, periodStart, periodEnd, CStr(shName)) Then
            GoTo NextSheet
        End If

        Set ws = Nothing
        On Error Resume Next
        Set ws = Sheets(CStr(shName))
        On Error GoTo 0

        If ws Is Nothing Then GoTo NextSheet

        Dim itemsAdded As Long
        Dim itemsSold As Long
        Dim weightAdded As Double
        Dim weightSold As Double
        Dim currentPieces As Double
        Dim currentWeight As Double

        ComputeMetrics ws, CStr(shName), periodStart, periodEnd, _
                       itemsAdded, weightAdded, _
                       itemsSold, weightSold, _
                       currentPieces, currentWeight

        nextRow = hist.Cells(hist.Rows.Count, "A").End(xlUp).Row + 1

        hist.Cells(nextRow, "A").Value = periodType
        hist.Cells(nextRow, "B").Value = periodStart
        hist.Cells(nextRow, "C").Value = periodEnd
        hist.Cells(nextRow, "D").Value = CStr(shName)

        hist.Cells(nextRow, "E").Value = itemsAdded
        hist.Cells(nextRow, "F").Value = Round(weightAdded, 2)
        hist.Cells(nextRow, "G").Value = itemsSold
        hist.Cells(nextRow, "H").Value = Round(weightSold, 2)
        hist.Cells(nextRow, "I").Value = currentPieces
        hist.Cells(nextRow, "J").Value = Round(currentWeight, 2)
        hist.Cells(nextRow, "K").Value = Now

NextSheet:
        Set ws = Nothing

    Next shName

    hist.Columns("B:C").NumberFormat = "mm/dd/yyyy"
    hist.Columns("K").NumberFormat = "mm/dd/yyyy hh:mm"

    Application.ScreenUpdating = True

End Sub


'Compute per-sheet metrics
Private Sub ComputeMetrics(ByVal ws As Worksheet, _
                           ByVal shName As String, _
                           ByVal periodStart As Date, _
                           ByVal periodEnd As Date, _
                           ByRef itemsAdded As Long, _
                           ByRef weightAdded As Double, _
                           ByRef itemsSold As Long, _
                           ByRef weightSold As Double, _
                           ByRef currentPieces As Double, _
                           ByRef currentWeight As Double)

    Dim cIn As String, cSer As String, cWt As String
    Dim cSt As String, cDt As String, cPc As String

    GetCols shName, cIn, cSer, cWt, cSt, cDt, cPc

    Dim rIn As Range, rSer As Range, rWt As Range
    Dim rSt As Range, rDt As Range, rPc As Range

    Set rIn = ws.Columns(cIn)
    Set rSer = ws.Columns(cSer)
    Set rWt = ws.Columns(cWt)
    Set rSt = ws.Columns(cSt)
    Set rDt = ws.Columns(cDt)

    If cPc <> "" Then Set rPc = ws.Columns(cPc)

    'Added
    itemsAdded = WorksheetFunction.CountIfs( _
        rIn, ">=" & periodStart, _
        rIn, "<=" & periodEnd, _
        rSer, "<>" _
    )

    weightAdded = WorksheetFunction.SumIfs( _
        rWt, _
        rIn, ">=" & periodStart, _
        rIn, "<=" & periodEnd, _
        rSer, "<>" _
    )

    'Sold
    itemsSold = WorksheetFunction.CountIfs( _
        rDt, ">=" & periodStart, _
        rDt, "<=" & periodEnd, _
        rSt, "SOLD", _
        rSer, "<>" _
    )

    weightSold = WorksheetFunction.SumIfs( _
        rWt, _
        rDt, ">=" & periodStart, _
        rDt, "<=" & periodEnd, _
        rSt, "SOLD", _
        rSer, "<>" _
    )

    'Current
    If UCase$(shName) = "BANGLES" Or UCase$(shName) = "MIX" Then

        currentPieces = WorksheetFunction.SumIfs( _
            rPc, rSer, "<>", rSt, "<>SOLD")

    Else

        currentPieces = WorksheetFunction.CountIfs( _
            rSer, "<>", rSt, "<>SOLD")

    End If

    currentWeight = WorksheetFunction.SumIfs( _
        rWt, rSer, "<>", rSt, "<>SOLD")

End Sub


'Ensure history sheet exists
Private Function EnsureHistorySheet() As Worksheet

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = Sheets("Boss_History")
    On Error GoTo 0

    If ws Is Nothing Then

        Set ws = Sheets.Add(After:=Sheets(Sheets.Count))
        ws.Name = "Boss_History"

    End If

    If ws.Cells(1, "A").Value = "" Then

        ws.Range("A1:K1").Value = Array( _
            "PeriodType", "PeriodStart", "PeriodEnd", "Category", _
            "ItemsAdded", "WeightAdded", "ItemsSold", "WeightSold", _
            "CurrentPieces", "CurrentWeight", "CreatedAt")

        ws.Rows(1).Font.Bold = True
        ws.Columns("A:K").AutoFit

    End If

    Set EnsureHistorySheet = ws

End Function


'Check duplicates
Private Function SnapshotCategoryAlreadyExists(ByVal hist As Worksheet, _
                                              ByVal periodType As String, _
                                              ByVal periodStart As Date, _
                                              ByVal periodEnd As Date, _
                                              ByVal category As String) As Boolean

    Dim i As Long
    Dim lastRow As Long

    lastRow = hist.Cells(hist.Rows.Count, "A").End(xlUp).Row
    category = UCase$(Trim$(category))

    For i = 2 To lastRow

        If UCase$(CStr(hist.Cells(i, "A").Value)) = UCase$(periodType) _
           And CLng(hist.Cells(i, "B").Value) = CLng(periodStart) _
           And CLng(hist.Cells(i, "C").Value) = CLng(periodEnd) _
           And UCase$(Trim$(CStr(hist.Cells(i, "D").Value))) = category Then

            SnapshotCategoryAlreadyExists = True
            Exit Function

        End If

    Next i

End Function


'Date helpers
Private Sub GetPreviousMonthRange(ByVal today As Date, _
                                  ByRef dStart As Date, _
                                  ByRef dEnd As Date)

    Dim firstThisMonth As Date

    firstThisMonth = DateSerial(Year(today), Month(today), 1)

    dEnd = firstThisMonth - 1
    dStart = DateSerial(Year(dEnd), Month(dEnd), 1)

End Sub


Private Sub GetPreviousYearRange(ByVal today As Date, _
                                 ByRef dStart As Date, _
                                 ByRef dEnd As Date)

    dStart = DateSerial(Year(today), 1, 1)
    dEnd = DateSerial(Year(today), 12, 31)

End Sub

'=========================================================
' PART C: PROTECTION + 48-HOUR LOCKING
' Locks key fields 48 hours after Input Date in column A
' Filtering and Ctrl+F still work
'=========================================================

Public Sub ProtectAllSheetsForMacros()
    Dim ws As Worksheet
    Const PW As String = "demo2026"

    For Each ws In ThisWorkbook.Worksheets

        If ws.Name = "Boss_History" Or ws.Name = "Boss_Dashboard" Then GoTo NextWS

        On Error Resume Next
        ws.Unprotect Password:=PW

        ws.Protect Password:=PW, UserInterfaceOnly:=True, _
                   AllowDeletingRows:=False, AllowDeletingColumns:=False, _
                   AllowInsertingRows:=False, AllowInsertingColumns:=False, _
                   AllowSorting:=True, AllowFiltering:=True

        'Allows Ctrl+F and clicking locked cells
        ws.EnableSelection = xlNoRestrictions

        On Error GoTo 0

NextWS:
    Next ws
End Sub


Public Sub Apply48HourLocks_AllSheets()
    Dim ws As Worksheet

    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Boss_History" And ws.Name <> "Boss_Dashboard" Then
            Apply48HourLocks_OneSheet ws
        End If
    Next ws
End Sub


Private Sub Apply48HourLocks_OneSheet(ByVal ws As Worksheet)

    Const PW As String = "demo2026"

    Dim lastRow As Long
    Dim r As Long
    Dim dtVal As Variant
    Dim hoursOld As Double

    On Error Resume Next
    ws.Unprotect Password:=PW
    On Error GoTo 0

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < 2 Then GoTo ReProtectSheet

    'Always keep total cells locked
    LockTotalsForSheet ws

    For r = 2 To lastRow

        dtVal = ws.Cells(r, "A").Value

        If IsDate(dtVal) Then
            hoursOld = (Now - CDate(dtVal)) * 24

            If hoursOld >= 48 Then

                Select Case UCase$(ws.Name)

                    Case "BANGLES", "MIX"
                        'Lock A, C, D, E after 48 hours
                        ws.Range("A" & r).Locked = True
                        ws.Range("C" & r & ":E" & r).Locked = True

                    Case Else
                        'Normal sheets + Sets + Pend.Sets
                        'Lock A, C, D after 48 hours
                        ws.Range("A" & r).Locked = True
                        ws.Range("C" & r & ":D" & r).Locked = True

                End Select

            Else

                Select Case UCase$(ws.Name)

                    Case "BANGLES", "MIX"
                        'Editable before 48 hours
                        ws.Range("A" & r).Locked = False
                        ws.Range("C" & r & ":E" & r).Locked = False

                    Case Else
                        'Editable before 48 hours
                        ws.Range("A" & r).Locked = False
                        ws.Range("C" & r & ":D" & r).Locked = False

                End Select

            End If
        End If

    Next r

ReProtectSheet:
    ws.Protect Password:=PW, UserInterfaceOnly:=True, _
               AllowDeletingRows:=False, AllowDeletingColumns:=False, _
               AllowInsertingRows:=False, AllowInsertingColumns:=False, _
               AllowSorting:=True, AllowFiltering:=True

    ws.EnableSelection = xlNoRestrictions
End Sub


Private Sub LockTotalsForSheet(ByVal ws As Worksheet)

    Select Case UCase$(ws.Name)

        Case "BANGLES", "MIX"
            ws.Range("L1:O1").Locked = True

        Case "SETS", "PEND.SETS"
            ws.Range("J1:M1").Locked = True

        Case Else
            ws.Range("H1:K1").Locked = True

    End Select

End Sub


Public Sub AdminUnlockSelectedRow()

    Const PW As String = "demo2026"

    Dim enteredPw As String
    Dim ws As Worksheet
    Dim r As Long

    enteredPw = InputBox("Enter admin password to unlock this row:")

    If enteredPw <> PW Then
        MsgBox "Incorrect password.", vbCritical
        Exit Sub
    End If

    Set ws = ActiveSheet
    r = ActiveCell.Row

    If r < 2 Then
        MsgBox "Select a data row first.", vbExclamation
        Exit Sub
    End If

    ws.Unprotect Password:=PW

    Select Case UCase$(ws.Name)

        Case "BANGLES", "MIX"
            ws.Range("A" & r).Locked = False
            ws.Range("C" & r & ":E" & r).Locked = False

        Case Else
            ws.Range("A" & r).Locked = False
            ws.Range("C" & r & ":D" & r).Locked = False

    End Select

    ws.Protect Password:=PW, UserInterfaceOnly:=True, _
               AllowDeletingRows:=False, AllowDeletingColumns:=False, _
               AllowInsertingRows:=False, AllowInsertingColumns:=False, _
               AllowSorting:=True, AllowFiltering:=True

    ws.EnableSelection = xlNoRestrictions

    MsgBox "Selected row unlocked.", vbInformation
End Sub


Public Sub AdminRelockSelectedRow()

    Const PW As String = "demo2026"

    Dim enteredPw As String
    Dim ws As Worksheet
    Dim r As Long

    enteredPw = InputBox("Enter admin password to re-lock this row:")

    If enteredPw <> PW Then
        MsgBox "Incorrect password.", vbCritical
        Exit Sub
    End If

    Set ws = ActiveSheet
    r = ActiveCell.Row

    If r < 2 Then
        MsgBox "Select a data row first.", vbExclamation
        Exit Sub
    End If

    ws.Unprotect Password:=PW

    Select Case UCase$(ws.Name)

        Case "BANGLES", "MIX"
            ws.Range("A" & r).Locked = True
            ws.Range("C" & r & ":E" & r).Locked = True

        Case Else
            ws.Range("A" & r).Locked = True
            ws.Range("C" & r & ":D" & r).Locked = True

    End Select

    ws.Protect Password:=PW, UserInterfaceOnly:=True, _
               AllowDeletingRows:=False, AllowDeletingColumns:=False, _
               AllowInsertingRows:=False, AllowInsertingColumns:=False, _
               AllowSorting:=True, AllowFiltering:=True

    ws.EnableSelection = xlNoRestrictions

    MsgBox "Selected row re-locked.", vbInformation
End Sub


Public Sub AdminUnlockWholeSheet()

    Const PW As String = "demo2026"
    Dim enteredPw As String
    Dim ws As Worksheet

    enteredPw = InputBox("Enter admin password to unlock this sheet:", "ADMIN ACCESS")

    If enteredPw <> PW Then
        MsgBox "Incorrect password.", vbCritical
        Exit Sub
    End If

    Set ws = ActiveSheet

    If ws.Name = "Boss_History" Or ws.Name = "Boss_Dashboard" Then
        MsgBox "This sheet does not use inventory locking.", vbInformation
        Exit Sub
    End If

    ws.Unprotect Password:=PW
    ws.Cells.Locked = False
    ws.EnableSelection = xlNoRestrictions

    ThisWorkbook.AdminModeOn = True

    MsgBox "This sheet is now fully unlocked. Admin mode is ON.", vbInformation
End Sub

Public Sub AdminRelockWholeSheet()

    Const PW As String = "demo2026"
    Dim enteredPw As String
    Dim ws As Worksheet

    enteredPw = InputBox("Enter admin password to re-lock this sheet:", "ADMIN ACCESS")

    If enteredPw <> PW Then
        MsgBox "Incorrect password.", vbCritical
        Exit Sub
    End If

    Set ws = ActiveSheet

    If ws.Name = "Boss_History" Or ws.Name = "Boss_Dashboard" Then
        MsgBox "This sheet does not use inventory locking.", vbInformation
        Exit Sub
    End If

    Apply48HourLocks_OneSheet ws
    ThisWorkbook.AdminModeOn = False

    MsgBox "This sheet is now re-locked. Admin mode is OFF.", vbInformation
End Sub

Public Sub Apply48HourLocks_OneSheet_Public(ByVal ws As Worksheet)

    Const PW As String = "demo2026"

    Dim lastRow As Long
    Dim r As Long
    Dim dtVal As Variant
    Dim hoursOld As Double

    On Error Resume Next
    ws.Unprotect Password:=PW
    On Error GoTo 0

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    LockTotalsForSheet_Public ws

    For r = 2 To lastRow

        dtVal = ws.Cells(r, "A").Value

        If IsDate(dtVal) Then
            hoursOld = (Now - CDate(dtVal)) * 24

            If hoursOld >= 48 Then
                Select Case UCase$(ws.Name)
                    Case "BANGLES", "MIX"
                        ws.Range("A" & r).Locked = True
                        ws.Range("C" & r & ":E" & r).Locked = True
                    Case Else
                        ws.Range("A" & r).Locked = True
                        ws.Range("C" & r & ":D" & r).Locked = True
                End Select
            Else
                Select Case UCase$(ws.Name)
                    Case "BANGLES", "MIX"
                        ws.Range("A" & r).Locked = False
                        ws.Range("C" & r & ":E" & r).Locked = False
                    Case Else
                        ws.Range("A" & r).Locked = False
                        ws.Range("C" & r & ":D" & r).Locked = False
                End Select
            End If
        End If

    Next r

End Sub


Public Sub LockTotalsForSheet_Public(ByVal ws As Worksheet)

    Select Case UCase$(ws.Name)
        Case "BANGLES", "MIX"
            ws.Range("L1:O1").Locked = True
        Case "SETS", "PEND.SETS"
            ws.Range("J1:M1").Locked = True
        Case Else
            ws.Range("H1:K1").Locked = True
    End Select

End Sub



