VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet9"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)

    Dim wsEarrings As Worksheet
    Dim wsNecklace As Worksheet

    Dim r As Long
    Dim cell As Range
    Dim watchRange As Range

    Dim soldVal As String
    Dim whatSold As String
    Dim prevProcessed As String
    Dim serialNum As String

    On Error GoTo ExitHandler
    Application.EnableEvents = False

    Set wsEarrings = ThisWorkbook.Sheets("Earrings")
    Set wsNecklace = ThisWorkbook.Sheets("Necklace")

    'Watch Status (E) and What Sold (G)
    Set watchRange = Application.Intersect(Target, Me.Range("E:E,G:G"))
    If watchRange Is Nothing Then GoTo ExitHandler

    For Each cell In watchRange.Cells

        r = cell.Row
        If r < 2 Then GoTo NextCell

        soldVal = UCase$(Trim$(CStr(Me.Cells(r, "E").Value)))
        whatSold = UCase$(Trim$(CStr(Me.Cells(r, "G").Value)))
        prevProcessed = UCase$(Trim$(CStr(Me.Cells(r, "H").Value)))
        serialNum = UCase$(Trim$(CStr(Me.Cells(r, "C").Value)))

        If Len(serialNum) = 0 Then GoTo NextCell

        '========================
        ' Date Sold handling
        '========================
        If soldVal = "SOLD" Then
            If Len(Me.Cells(r, "F").Value) = 0 Then
                Me.Cells(r, "F").Value = GetDateSoldForInventoryEntry(Date)
                Me.Cells(r, "F").NumberFormat = "mm/dd/yyyy"
            End If
        ElseIf soldVal = "AVAILABLE" Then
            Me.Cells(r, "F").ClearContents
        End If

        '========================
        ' If reverted to AVAILABLE, remove created piece
        '========================
        If soldVal = "AVAILABLE" And prevProcessed <> "" Then
            DeleteCreatedSetPiece wsEarrings, wsNecklace, serialNum, prevProcessed
            Me.Cells(r, "H").ClearContents
            GoTo NextCell
        End If

        '========================
        ' If SOLD and partial set selected
        '========================
        If soldVal = "SOLD" And (whatSold = "EARRINGS" Or whatSold = "NECKLACE") Then

            'If they changed selection, remove old created piece first
            If prevProcessed <> "" And prevProcessed <> whatSold Then
                DeleteCreatedSetPiece wsEarrings, wsNecklace, serialNum, prevProcessed
                Me.Cells(r, "H").ClearContents
            End If

            'Create remaining piece only once
            If Len(Me.Cells(r, "H").Value) = 0 Then

                If whatSold = "EARRINGS" Then
                    'Earrings sold, remaining piece is Necklace
                    AddSetPiece wsNecklace, Me, r
                ElseIf whatSold = "NECKLACE" Then
                    'Necklace sold, remaining piece is Earrings
                    AddSetPiece wsEarrings, Me, r
                End If

                Me.Cells(r, "H").Value = whatSold
            End If

        End If

NextCell:
    Next cell

ExitHandler:
    Application.EnableEvents = True
End Sub


Private Sub AddSetPiece(targetSheet As Worksheet, sourceSheet As Worksheet, ByVal r As Long)

    Dim lastRow As Long
    Dim newSerial As String

    lastRow = targetSheet.Cells(targetSheet.Rows.Count, "A").End(xlUp).Row + 1

    'Create child serial with -SP
    newSerial = UCase$(Trim$(CStr(sourceSheet.Cells(r, "C").Value))) & "-SP"

    'If that serial already exists, do not create duplicate
    If Application.CountIf(targetSheet.Columns("C"), newSerial) > 0 Then Exit Sub

    'Input Date = today (entry date), not sold date
    targetSheet.Cells(lastRow, "A").Value = Date
    targetSheet.Cells(lastRow, "A").NumberFormat = "mm/dd/yyyy"

    targetSheet.Cells(lastRow, "B").Value = sourceSheet.Cells(r, "B").Value
    targetSheet.Cells(lastRow, "C").Value = newSerial
    targetSheet.Cells(lastRow, "D").Value = ""
    targetSheet.Cells(lastRow, "E").Value = "AVAILABLE"
    targetSheet.Cells(lastRow, "F").ClearContents

End Sub


Private Sub DeleteCreatedSetPiece(wsEarrings As Worksheet, wsNecklace As Worksheet, _
                                  ByVal originalSerial As String, ByVal processedType As String)

    Dim i As Long
    Dim targetSheet As Worksheet
    Dim serialToFind As String

    serialToFind = UCase$(Trim$(originalSerial)) & "-SP"

    If processedType = "EARRINGS" Then
        Set targetSheet = wsNecklace
    ElseIf processedType = "NECKLACE" Then
        Set targetSheet = wsEarrings
    Else
        Exit Sub
    End If

    For i = targetSheet.Cells(targetSheet.Rows.Count, "C").End(xlUp).Row To 2 Step -1
        If UCase$(Trim$(CStr(targetSheet.Cells(i, "C").Value))) = serialToFind Then
            targetSheet.Rows(i).Delete
            Exit For
        End If
    Next i

End Sub

