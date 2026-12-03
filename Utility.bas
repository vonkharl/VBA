Attribute VB_Name = "Utility"
Option Explicit

' Return last used Row or Col of given range
' Best used after making all data visible (hidden/filters removed)
Public Function GetLastRowColumn&(ByRef r As Range, Optional ByVal& = 1)
    GetLastRowColumn = 0
    If r Is Nothing Then Exit Function
    
    On Error Resume Next
    If ByRowOrCol = 1 Then
        GetLastRowColumn = r.Find(What:="*", After:=r.Cells(1, 1), _
                            SearchOrder:=xlByRows, SearchDirection:=xlPrevious) _
                            .Row
    Else
        GetLastRowColumn = r.Find(What:="*", After:=r.Cells(1, 1), _
                            SearchOrder:=xlByColumns, SearchDirection:=xlPrevious) _
                            .Column
    End If
    On Error GoTo 0
End Function

' Make all data visible on Worksheet
Public Sub ShowAllData(ByRef ws As Worksheet)
    On Error Resume Next
    With ws
        .Cells.EntireRow.Hidden = False
        .Cells.EntireColumn.Hidden = False
        If .FilterMode Then .ShowAllData
    End With
    On Error GoTo 0
End Sub