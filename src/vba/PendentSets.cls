VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)

    Dim wsEarrings As Worksheet, wsPendent As Worksheet
    Dim r As Long
    Dim soldVal As String
    Dim whatSold As String
    Dim prevProcessed As String
    Dim baseSerial As String
    Dim cell As Range
    Dim watchRange As Range

    '*** CHANGE "Pendent" below if your sheet name is different (e.g., "Pendents")
    Set wsEarrings = ThisWorkbook.Sheets("Earrings")
    Set wsPendent = ThisWorkbook.Sheets("Pendents")

    On Error GoTo ExitHandler
    Application.EnableEvents = False

    'Only run when Status (E) or What Sold (G) changes
    Set watchRange = Application.Intersect(Target, Me.Range("E:E,G:G"))
    If watchRange Is Nothing Then GoTo ExitHandler

    For Each cell In watchRange.Cells

        r = cell.Row
        If r < 2 Then GoTo NextCell

        soldVal = UCase$(Trim$(CStr(Me.Cells(r, "E").Value)))          'SOLD / AVAILABLE
        whatSold = UCase$(Trim$(CStr(Me.Cells(r, "G").Value)))         'FULL SET / PENDENT / EARRINGS
        prevProcessed = UCase$(Trim$(CStr(Me.Cells(r, "H").Value)))    'tracks what we created
        baseSerial = UCase$(Trim$(CStr(Me.Cells(r, "C").Value)))       'base serial

        If Len(baseSerial) = 0 Then GoTo NextCell

        'Normalize "PENDANT" -> "PENDENT" if someone types it
        If whatSold = "PENDANT" Then whatSold = "PENDENT"

        '=========================================================
        ' If returned to AVAILABLE -> remove created -PP piece (if any)
        '=========================================================
        If soldVal = "AVAILABLE" Then
            If Len(prevProcessed) > 0 Then
                DeleteCreatedPiece_PP wsEarrings, wsPendent, baseSerial, prevProcessed
                Me.Cells(r, "H").ClearContents
            End If
            GoTo NextCell
        End If

        '=========================================================
        ' If SOLD but changed to FULL SET -> remove any created piece
        '=========================================================
        If soldVal = "SOLD" And whatSold = "FULL SET" Then
            If Len(prevProcessed) > 0 Then
                DeleteCreatedPiece_PP wsEarrings, wsPendent, baseSerial, prevProcessed
                Me.Cells(r, "H").ClearContents
            End If
            GoTo NextCell
        End If

        '=========================================================
        ' SOLD + partial selection -> create remaining piece with -PP
        '=========================================================
        If soldVal = "SOLD" And (whatSold = "EARRINGS" Or whatSold = "PENDENT") Then

            'If selection changed, delete the old created piece first
            If Len(prevProcessed) > 0 And prevProcessed <> whatSold Then
                DeleteCreatedPiece_PP wsEarrings, wsPendent, baseSerial, prevProcessed
                Me.Cells(r, "H").ClearContents
                prevProcessed = ""
            End If

            'If not processed yet, create the remaining piece
            If Len(prevProcessed) = 0 Then

                If whatSold = "EARRINGS" Then
                    'Sold earrings -> create pendent row with serial "-PP"
                    AddPieceIfNotExists_PP wsPendent, Me, r, baseSerial
                ElseIf whatSold = "PENDENT" Then
                    'Sold pendent -> create earrings row with serial "-PP"
                    AddPieceIfNotExists_PP wsEarrings, Me, r, baseSerial
                End If

                'Mark processed so it doesn't recreate duplicates
                Me.Cells(r, "H").Value = whatSold
            End If
        End If

NextCell:
    Next cell

ExitHandler:
    Application.EnableEvents = True
End Sub


'=========================================================
' Adds a piece to targetSheet ONLY if serial "-PP" doesn't exist.
' Leaves Weight (grams) BLANK (Column D).
' Calls your general Module1 rule to fill input date, etc.
'=========================================================
Private Sub AddPieceIfNotExists_PP(targetSheet As Worksheet, sourceSheet As Worksheet, r As Long, baseSerial As String)

    Dim lastRow As Long
    Dim serialOut As String
    Dim trg As Range

    serialOut = UCase$(Trim$(CStr(baseSerial))) & "-PP"

    'Duplicate protection
    If SerialExistsInSheet(targetSheet, serialOut) Then Exit Sub

    lastRow = targetSheet.Cells(targetSheet.Rows.Count, "A").End(xlUp).Row + 1

    'Copy basics
    targetSheet.Cells(lastRow, "B").Value = sourceSheet.Cells(r, "B").Value
    targetSheet.Cells(lastRow, "C").Value = serialOut

    'Leave weight blank for manual entry (assumes Weight = column D)
    targetSheet.Cells(lastRow, "D").ClearContents

    'Standard defaults
    targetSheet.Cells(lastRow, "E").Value = "AVAILABLE"
    targetSheet.Cells(lastRow, "F").ClearContents

    'Run GENERAL module rule on the new row (input date, serial formatting, etc.)
    Set trg = targetSheet.Range("B" & lastRow & ":C" & lastRow)
    CheckSerialAndAutoDate trg, targetSheet

End Sub


'=========================================================
' Deletes the created "-PP" piece based on what was processed
' If processedType = "EARRINGS" -> we created a pendent row
' If processedType = "PENDENT"  -> we created an earrings row
'=========================================================
Private Sub DeleteCreatedPiece_PP(wsEarrings As Worksheet, wsPendent As Worksheet, baseSerial As String, processedType As String)

    Dim targetSheet As Worksheet
    Dim serialToFind As String
    Dim i As Long

    serialToFind = UCase$(Trim$(CStr(baseSerial))) & "-PP"

    If processedType = "EARRINGS" Then
        Set targetSheet = wsPendent
    ElseIf processedType = "PENDENT" Then
        Set targetSheet = wsEarrings
    ElseIf processedType = "PENDANT" Then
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


'=========================================================
' True if serial exists in column C
'=========================================================
Private Function SerialExistsInSheet(ws As Worksheet, serialToFind As String) As Boolean
    SerialExistsInSheet = (Application.CountIf(ws.Columns("C"), serialToFind) > 0)
End Function

