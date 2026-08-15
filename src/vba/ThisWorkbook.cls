VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Public AdminModeOn As Boolean

Private Sub Workbook_Open()
    ProtectAllSheetsForMacros
    Apply48HourLocks_AllSheets
    AdminModeOn = False
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)

    On Error GoTo SafeExit

    If Not TypeOf Sh Is Worksheet Then Exit Sub
    If Sh.Name = "Boss_History" Or Sh.Name = "Boss_Dashboard" Then Exit Sub

    Application.EnableEvents = False

    'Only check password for edits to protected columns on rows older than 48 hours
    If NeedAdminPasswordForEdit(Sh, Target) Then

        Dim PW As String
        PW = InputBox("This entry is locked after 48 hours." & vbNewLine & _
                      "Enter admin password to edit:", "ADMIN ACCESS")

        If PW <> "demo2026" Then
            MsgBox "Incorrect password. Edit denied.", vbCritical
            Application.Undo
            GoTo SafeExit
        End If

    End If

    'Run your normal system
    CheckSerialAndAutoDate Target, Sh

SafeExit:
    Application.EnableEvents = True

End Sub

Private Function NeedAdminPasswordForEdit(ByVal Sh As Worksheet, ByVal Target As Range) As Boolean

    Dim c As Range
    Dim rowNum As Long
    Dim colNum As Long

    NeedAdminPasswordForEdit = False

    For Each c In Target.Cells

        rowNum = c.Row
        colNum = c.Column

        If rowNum >= 2 Then

            If IsDate(Sh.Cells(rowNum, "A").Value) Then

                If Now - Sh.Cells(rowNum, "A").Value >= 2 Then

                    Select Case UCase$(Sh.Name)

                        Case "BANGLES", "MIX"
                            'Allowed without password: B, F, G, H, I'
                            If Not (colNum = 2 Or colNum = 6 Or colNum = 7 Or colNum = 8 Or colNum = 9) Then
                                NeedAdminPasswordForEdit = True
                                Exit Function
                            End If

                        Case "SETS", "PEND.SETS"
                            'Allowed without password: B, E, F, G, I'
                            If Not (colNum = 2 Or colNum = 5 Or colNum = 6 Or colNum = 7 Or colNum = 9) Then
                                NeedAdminPasswordForEdit = True
                                Exit Function
                            End If

                        Case Else
                            'Normal sheets
                            'Allowed without password: B, E, F, G'
                            If Not (colNum = 2 Or colNum = 5 Or colNum = 6 Or colNum = 7) Then
                                NeedAdminPasswordForEdit = True
                                Exit Function
                            End If

                    End Select

                End If

            End If

        End If

    Next c

End Function



