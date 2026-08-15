VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet12"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)

    Dim watchRange As Range, cell As Range
    Dim r As Long

    Dim companyVal As String
    Dim statusVal As String
    Dim serialHere As String
    Dim baseSerial As String
    Dim childSerial As String

    Dim lotPieces As Double, lotWeight As Double
    Dim soldPieces As Double
    Dim remPieces As Double, remWeight As Double
    Dim perPieceWeight As Double, gramsSold As Double

    Dim newRow As Long
    Dim isAnklet As Boolean

    On Error GoTo ExitHandler
    Application.EnableEvents = False

    'React to Status (F) and Pieces Sold (H)
    Set watchRange = Application.Intersect(Target, Me.Range("F:F,H:H"))
    If watchRange Is Nothing Then GoTo ExitHandler

    'Formats
    Me.Columns("H").NumberFormat = "0"
    Me.Columns("I").NumberFormat = "0.00"
    Me.Columns("G").NumberFormat = "mm/dd/yyyy"

    For Each cell In watchRange.Cells

        r = cell.Row
        If r < 2 Then GoTo NextCell

        companyVal = UCase$(Trim$(CStr(Me.Cells(r, "B").Value)))
        statusVal = UCase$(Trim$(CStr(Me.Cells(r, "F").Value)))
        serialHere = UCase$(Trim$(CStr(Me.Cells(r, "C").Value)))

        If Len(serialHere) = 0 Then GoTo NextCell

        isAnklet = (InStr(1, companyVal, "ANKLET", vbTextCompare) > 0)

        '========================
        ' AVAILABLE: clear sold info
        '========================
        If statusVal = "AVAILABLE" Then

            Me.Cells(r, "G").ClearContents   'Date Sold
            Me.Cells(r, "I").ClearContents   'Grams Sold

            'Only anklets have child rows to undo
            If isAnklet Then
                childSerial = Trim$(CStr(Me.Cells(r, "J").Value))
                If Len(childSerial) > 0 Then
                    DeleteRowBySerial Me, childSerial
                    Me.Cells(r, "J").ClearContents
                End If
            End If

            GoTo NextCell
        End If

        '========================
        ' SOLD: stamp Date Sold for ALL items
        '========================
        If statusVal = "SOLD" Then
            If Len(Me.Cells(r, "G").Value) = 0 Then
                Me.Cells(r, "G").Value = GetDateSoldForInventoryEntry(Date)
                Me.Cells(r, "G").NumberFormat = "mm/dd/yyyy"
            End If
        Else
            GoTo NextCell
        End If

        '========================
        ' Read Pieces Sold
        '========================
        soldPieces = 0
        If IsNumeric(Me.Cells(r, "H").Value) Then soldPieces = CDbl(Me.Cells(r, "H").Value)

        'Default Pieces Sold to 1 only if blank and status is SOLD
        If soldPieces <= 0 Then
            If Len(Trim$(CStr(Me.Cells(r, "H").Value))) = 0 Then
                soldPieces = 1
            Else
                GoTo NextCell
            End If
        End If

        '========================
        ' Read lot pieces + lot weight
        ' Works for ALL items
        ' If pieces blank, default to 1
        '========================
        lotPieces = 0
        lotWeight = 0

        If IsNumeric(Me.Cells(r, "E").Value) Then lotPieces = CDbl(Me.Cells(r, "E").Value)
        If IsNumeric(Me.Cells(r, "D").Value) Then lotWeight = CDbl(Me.Cells(r, "D").Value)

        If lotPieces <= 0 Then lotPieces = 1
        If lotWeight <= 0 Then GoTo NextCell
        If soldPieces > lotPieces Then GoTo NextCell

        '========================
        ' Grams Sold (I) for ALL items
        '========================
        perPieceWeight = lotWeight / lotPieces
        gramsSold = perPieceWeight * soldPieces
        Me.Cells(r, "I").Value = Round(gramsSold, 2)

        '========================
        ' Only anklets do split / child serial logic
        '========================
        If Not isAnklet Then GoTo NextCell

        'If fully sold, no remaining row
        If soldPieces >= lotPieces Then GoTo NextCell

        'Prevent double-creating a child row
        If Len(Trim$(CStr(Me.Cells(r, "J").Value))) > 0 Then GoTo NextCell

        'Create remaining row
        baseSerial = GetBaseSerial_MP(serialHere)
        remPieces = lotPieces - soldPieces
        remWeight = perPieceWeight * remPieces

        childSerial = NextMixChildSerial_MP(Me, baseSerial)
        newRow = Me.Cells(Me.Rows.Count, "A").End(xlUp).Row + 1

        Me.Cells(newRow, "A").Value = Date
        Me.Cells(newRow, "A").NumberFormat = "mm/dd/yyyy"
        Me.Cells(newRow, "B").Value = Me.Cells(r, "B").Value
        Me.Cells(newRow, "C").Value = childSerial
        Me.Cells(newRow, "D").Value = Round(remWeight, 2)
        Me.Cells(newRow, "E").Value = remPieces
        Me.Cells(newRow, "F").Value = "AVAILABLE"

        Me.Cells(newRow, "G").ClearContents
        Me.Cells(newRow, "H").ClearContents
        Me.Cells(newRow, "I").ClearContents
        Me.Cells(newRow, "J").ClearContents

        'Store helper so AVAILABLE can undo later
        Me.Cells(r, "J").Value = childSerial

NextCell:
    Next cell

ExitHandler:
    Application.EnableEvents = True
End Sub


'================ Helpers ================

Private Function GetBaseSerial_MP(ByVal s As String) As String
    Dim p As Long, suffix As String, i As Long

    s = UCase$(Trim$(s))
    p = InStrRev(s, "-MP")

    If p = 0 Then
        GetBaseSerial_MP = s
        Exit Function
    End If

    suffix = Mid$(s, p + 3)
    If Len(suffix) = 0 Then
        GetBaseSerial_MP = s
        Exit Function
    End If

    For i = 1 To Len(suffix)
        If Mid$(suffix, i, 1) < "0" Or Mid$(suffix, i, 1) > "9" Then
            GetBaseSerial_MP = s
            Exit Function
        End If
    Next i

    GetBaseSerial_MP = Left$(s, p - 1)
End Function

Private Function NextMixChildSerial_MP(ws As Worksheet, baseSerial As String) As String
    Dim n As Long
    Dim candidate As String

    n = 1
    Do
        candidate = baseSerial & "-MP" & n
        If Application.CountIf(ws.Columns("C"), candidate) = 0 Then
            NextMixChildSerial_MP = candidate
            Exit Function
        End If
        n = n + 1
    Loop
End Function

Private Sub DeleteRowBySerial(ws As Worksheet, serialToFind As String)
    Dim i As Long
    serialToFind = UCase$(Trim$(serialToFind))

    For i = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row To 2 Step -1
        If UCase$(Trim$(CStr(ws.Cells(i, "C").Value))) = serialToFind Then
            ws.Rows(i).Delete
            Exit Sub
        End If
    Next i
End Sub

