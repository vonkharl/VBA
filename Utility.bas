Attribute VB_Name = "Utility"
Option Explicit

Public Function GetLastRowColumn(ByRef r As Range, Optional ByVal ByRowOrCol As Long = 1) As Long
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

Public Sub ShowAllData(ByRef ws As Worksheet)
    On Error Resume Next
    With ws
        .Cells.EntireRow.Hidden = False
        .Cells.EntireColumn.Hidden = False
        If .FilterMode Then .ShowAllData
    End With
    On Error GoTo 0
End Sub