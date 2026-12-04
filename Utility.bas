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

Public Sub BubbleSort_2DArray(ByRef arr As Variant, ByRef COL_TO_SORTBY&)
    Dim i&, j&
    For i = LBound(arr, 1) To UBound(arr, 1) Step 1
        For j = LBound(arr, 1) To UBound(arr, 1) - 1 Step 1
            If arr(j, COL_TO_SORTBY) > arr(j + 1, COL_TO_SORTBY) Then
                Call Swap2DArray(arr, j)
            End If
        Next j
    Next i
End Sub

Private Sub Swap2DArray(ByRef arr As Variant, Row&)
    'Will Swap Row with Row+1
    Dim j&, t As Variant
    For j = LBound(arr, 2) To UBound(arr, 2) Step 1
        t = arr(Row + 1, j)
        arr(Row + 1, j) = arr(Row, j)
        arr(Row, j) = t
    Next j
End Sub