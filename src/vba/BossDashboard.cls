VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet13"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

'=========================================================
' BOSS DASHBOARD
' - No C2/C3 selectors needed
' - Shows one full-year overview on one sheet
' - Top = Year Total
' - Then Jan through Dec stacked underneath
'=========================================================

Private Sub Worksheet_Activate()
    RefreshBossDashboard
End Sub

Public Sub RefreshBossDashboard()

    Dim hist As Worksheet
    Dim reportYear As Long

    On Error Resume Next
    Set hist = ThisWorkbook.Sheets("Boss_History")
    On Error GoTo 0

    If hist Is Nothing Then
        MsgBox "Boss_History sheet not found.", vbExclamation
        Exit Sub
    End If

    If hist.Cells(hist.Rows.Count, "A").End(xlUp).Row < 2 Then
        MsgBox "Boss_History has no data yet. Run the snapshot generator first.", vbExclamation
        Exit Sub
    End If

    reportYear = GetLatestHistoryYear(hist)
    If reportYear = 0 Then
        MsgBox "Could not detect a valid year from Boss_History.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    BuildDashboardLayout reportYear
    FillYearSection hist, reportYear
    FillMonthlySections hist, reportYear

    Application.ScreenUpdating = True

End Sub


'=========================================================
' LAYOUT
'=========================================================

Private Sub BuildDashboardLayout(ByVal reportYear As Long)

    Dim startRow As Long
    Dim m As Long

    Me.Cells.Clear

    'Main title
    Me.Range("A1").Value = "Boss Dashboard"
    Me.Range("A1").Font.Bold = True
    Me.Range("A1").Font.Size = 18

    Me.Range("A2").Value = "Year: " & reportYear
    Me.Range("A2").Font.Bold = True

    'Year total section
    startRow = 4
    WriteSectionFrame startRow, CStr(reportYear) & " Year Total"

    'Monthly sections
    startRow = 22
    For m = 1 To 12
        WriteSectionFrame startRow, Format(DateSerial(reportYear, m, 1), "mmmm yyyy")
        startRow = startRow + 18
    Next m

    'Column widths
    Me.Columns("A").ColumnWidth = 18
    Me.Columns("B").ColumnWidth = 14
    Me.Columns("C").ColumnWidth = 16
    Me.Columns("D").ColumnWidth = 12
    Me.Columns("E").ColumnWidth = 16
    Me.Columns("F").ColumnWidth = 14
    Me.Columns("G").ColumnWidth = 18

End Sub


Private Sub WriteSectionFrame(ByVal topRow As Long, ByVal titleText As String)

    Dim cats As Variant
    Dim i As Long

    cats = Array("Mala", "Mangalsutra", "Necklace", "Rings", "Bracelets", _
                 "Pendents", "Chains", "Earrings", "Sets", "Pend.Sets", _
                 "Bangles", "Mix")

    'Section title
    Me.Cells(topRow, "A").Value = titleText
    Me.Cells(topRow, "A").Font.Bold = True
    Me.Cells(topRow, "A").Font.Size = 13

    'Headers
    Me.Cells(topRow + 1, "A").Value = "Category"
    Me.Cells(topRow + 1, "B").Value = "Items Added"
    Me.Cells(topRow + 1, "C").Value = "Weight Added (g)"
    Me.Cells(topRow + 1, "D").Value = "Items Sold"
    Me.Cells(topRow + 1, "E").Value = "Weight Sold (g)"
    Me.Cells(topRow + 1, "F").Value = "Current Pieces"
    Me.Cells(topRow + 1, "G").Value = "Current Weight (g)"

    With Me.Range(Me.Cells(topRow + 1, "A"), Me.Cells(topRow + 1, "G"))
        .Font.Bold = True
        .Interior.Color = RGB(240, 240, 240)
    End With

    'Categories
    For i = LBound(cats) To UBound(cats)
        Me.Cells(topRow + 2 + i, "A").Value = cats(i)
    Next i

    'Formats
    Me.Range(Me.Cells(topRow + 2, "B"), Me.Cells(topRow + 13, "B")).NumberFormat = "0"
    Me.Range(Me.Cells(topRow + 2, "C"), Me.Cells(topRow + 13, "C")).NumberFormat = "0.00"
    Me.Range(Me.Cells(topRow + 2, "D"), Me.Cells(topRow + 13, "D")).NumberFormat = "0"
    Me.Range(Me.Cells(topRow + 2, "E"), Me.Cells(topRow + 13, "E")).NumberFormat = "0.00"
    Me.Range(Me.Cells(topRow + 2, "F"), Me.Cells(topRow + 13, "F")).NumberFormat = "0"
    Me.Range(Me.Cells(topRow + 2, "G"), Me.Cells(topRow + 13, "G")).NumberFormat = "0.00"

    'Borders
    With Me.Range(Me.Cells(topRow + 1, "A"), Me.Cells(topRow + 13, "G")).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With

End Sub


'=========================================================
' FILL YEAR TOTAL
'=========================================================

Private Sub FillYearSection(ByVal hist As Worksheet, ByVal reportYear As Long)

    Dim yearTopRow As Long
    yearTopRow = 4

    'Try YEAR snapshot first
    If HasYearSnapshot(hist, reportYear) Then
        FillFromExactPeriod hist, "YEAR", _
                            DateSerial(reportYear, 1, 1), _
                            DateSerial(reportYear, 12, 31), _
                            yearTopRow
    Else
        'Fallback: aggregate monthly snapshots for Add/Sold,
        'and use latest month for Current Pieces/Current Weight
        FillYearFromMonthlyFallback hist, reportYear, yearTopRow
    End If

End Sub


Private Function HasYearSnapshot(ByVal hist As Worksheet, ByVal reportYear As Long) As Boolean

    Dim lastRow As Long, i As Long
    Dim pStart As Date, pEnd As Date

    pStart = DateSerial(reportYear, 1, 1)
    pEnd = DateSerial(reportYear, 12, 31)

    lastRow = hist.Cells(hist.Rows.Count, "A").End(xlUp).Row

    For i = 2 To lastRow
        If UCase$(Trim$(CStr(hist.Cells(i, "A").Value))) = "YEAR" _
           And CLng(hist.Cells(i, "B").Value) = CLng(pStart) _
           And CLng(hist.Cells(i, "C").Value) = CLng(pEnd) Then
            HasYearSnapshot = True
            Exit Function
        End If
    Next i

    HasYearSnapshot = False

End Function


Private Sub FillYearFromMonthlyFallback(ByVal hist As Worksheet, ByVal reportYear As Long, ByVal topRow As Long)

    Dim cats As Variant
    Dim cat As Variant
    Dim startDate As Date, endDate As Date
    Dim monthNum As Long
    Dim outRow As Long

    Dim itemsAdded As Double, weightAdded As Double
    Dim itemsSold As Double, weightSold As Double
    Dim currentPieces As Double, currentWeight As Double

    cats = Array("Mala", "Mangalsutra", "Necklace", "Rings", "Bracelets", _
                 "Pendents", "Chains", "Earrings", "Sets", "Pend.Sets", _
                 "Bangles", "Mix")

    For Each cat In cats

        itemsAdded = 0
        weightAdded = 0
        itemsSold = 0
        weightSold = 0
        currentPieces = 0
        currentWeight = 0

        'Sum monthly add/sold values
        For monthNum = 1 To 12
            startDate = DateSerial(reportYear, monthNum, 1)
            endDate = DateSerial(reportYear, monthNum + 1, 1) - 1

            itemsAdded = itemsAdded + GetHistoryValue(hist, "MONTH", startDate, endDate, CStr(cat), "E")
            weightAdded = weightAdded + GetHistoryValue(hist, "MONTH", startDate, endDate, CStr(cat), "F")
            itemsSold = itemsSold + GetHistoryValue(hist, "MONTH", startDate, endDate, CStr(cat), "G")
            weightSold = weightSold + GetHistoryValue(hist, "MONTH", startDate, endDate, CStr(cat), "H")
        Next monthNum

        'Use latest available monthly snapshot for current values
        GetLatestMonthlyCurrentValues hist, reportYear, CStr(cat), currentPieces, currentWeight

        outRow = FindCategoryRow(topRow, CStr(cat))
        If outRow > 0 Then
            Me.Cells(outRow, "B").Value = itemsAdded
            Me.Cells(outRow, "C").Value = weightAdded
            Me.Cells(outRow, "D").Value = itemsSold
            Me.Cells(outRow, "E").Value = weightSold
            Me.Cells(outRow, "F").Value = currentPieces
            Me.Cells(outRow, "G").Value = currentWeight
        End If

    Next cat

End Sub


Private Sub GetLatestMonthlyCurrentValues(ByVal hist As Worksheet, ByVal reportYear As Long, ByVal cat As String, _
                                          ByRef currentPieces As Double, ByRef currentWeight As Double)

    Dim lastRow As Long, i As Long
    Dim latestEnd As Double
    Dim thisEnd As Double

    currentPieces = 0
    currentWeight = 0
    latestEnd = 0

    lastRow = hist.Cells(hist.Rows.Count, "A").End(xlUp).Row
    cat = UCase$(Trim$(cat))

    For i = 2 To lastRow
        If UCase$(Trim$(CStr(hist.Cells(i, "A").Value))) = "MONTH" _
           And Year(hist.Cells(i, "B").Value) = reportYear _
           And UCase$(Trim$(CStr(hist.Cells(i, "D").Value))) = cat Then

            thisEnd = CDbl(hist.Cells(i, "C").Value)
            If thisEnd > latestEnd Then
                latestEnd = thisEnd
                currentPieces = NzNum(hist.Cells(i, "I").Value)
                currentWeight = NzNum(hist.Cells(i, "J").Value)
            End If

        End If
    Next i

End Sub


'=========================================================
' FILL MONTHLY SECTIONS
'=========================================================

Private Sub FillMonthlySections(ByVal hist As Worksheet, ByVal reportYear As Long)

    Dim m As Long
    Dim topRow As Long
    Dim pStart As Date, pEnd As Date

    topRow = 22

    For m = 1 To 12
        pStart = DateSerial(reportYear, m, 1)
        pEnd = DateSerial(reportYear, m + 1, 1) - 1

        FillFromExactPeriod hist, "MONTH", pStart, pEnd, topRow

        topRow = topRow + 18
    Next m

End Sub


Private Sub FillFromExactPeriod(ByVal hist As Worksheet, ByVal periodType As String, _
                                ByVal pStart As Date, ByVal pEnd As Date, ByVal topRow As Long)

    Dim lastRow As Long
    Dim i As Long
    Dim cat As String
    Dim outRow As Long

    lastRow = hist.Cells(hist.Rows.Count, "A").End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    For i = 2 To lastRow

        If UCase$(Trim$(CStr(hist.Cells(i, "A").Value))) = UCase$(periodType) _
           And CLng(hist.Cells(i, "B").Value) = CLng(pStart) _
           And CLng(hist.Cells(i, "C").Value) = CLng(pEnd) Then

            cat = CStr(hist.Cells(i, "D").Value)
            outRow = FindCategoryRow(topRow, cat)

            If outRow > 0 Then
                Me.Cells(outRow, "B").Value = NzNum(hist.Cells(i, "E").Value)
                Me.Cells(outRow, "C").Value = NzNum(hist.Cells(i, "F").Value)
                Me.Cells(outRow, "D").Value = NzNum(hist.Cells(i, "G").Value)
                Me.Cells(outRow, "E").Value = NzNum(hist.Cells(i, "H").Value)
                Me.Cells(outRow, "F").Value = NzNum(hist.Cells(i, "I").Value)
                Me.Cells(outRow, "G").Value = NzNum(hist.Cells(i, "J").Value)
            End If

        End If

    Next i

End Sub


'=========================================================
' HELPERS
'=========================================================

Private Function GetLatestHistoryYear(ByVal hist As Worksheet) As Long

    Dim lastRow As Long, i As Long
    Dim y As Long
    Dim maxYear As Long

    lastRow = hist.Cells(hist.Rows.Count, "A").End(xlUp).Row
    maxYear = 0

    For i = 2 To lastRow
        If IsDate(hist.Cells(i, "B").Value) Then
            y = Year(hist.Cells(i, "B").Value)
            If y > maxYear Then maxYear = y
        End If
    Next i

    GetLatestHistoryYear = maxYear

End Function


Private Function FindCategoryRow(ByVal topRow As Long, ByVal cat As String) As Long

    Dim r As Long
    cat = UCase$(Trim$(cat))

    For r = topRow + 2 To topRow + 13
        If UCase$(Trim$(CStr(Me.Cells(r, "A").Value))) = cat Then
            FindCategoryRow = r
            Exit Function
        End If
    Next r

    FindCategoryRow = 0

End Function


Private Function NzNum(ByVal v As Variant) As Double
    If IsNumeric(v) Then
        NzNum = CDbl(v)
    Else
        NzNum = 0#
    End If
End Function


Private Function GetHistoryValue(ByVal hist As Worksheet, ByVal periodType As String, _
                                 ByVal pStart As Date, ByVal pEnd As Date, _
                                 ByVal cat As String, ByVal colLetter As String) As Double

    Dim lastRow As Long, i As Long
    cat = UCase$(Trim$(cat))
    lastRow = hist.Cells(hist.Rows.Count, "A").End(xlUp).Row

    For i = 2 To lastRow
        If UCase$(Trim$(CStr(hist.Cells(i, "A").Value))) = UCase$(periodType) _
           And CLng(hist.Cells(i, "B").Value) = CLng(pStart) _
           And CLng(hist.Cells(i, "C").Value) = CLng(pEnd) _
           And UCase$(Trim$(CStr(hist.Cells(i, "D").Value))) = cat Then

            GetHistoryValue = NzNum(hist.Cells(i, colLetter).Value)
            Exit Function
        End If
    Next i

    GetHistoryValue = 0
End Function

