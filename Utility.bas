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

Public Sub BubbleSort(ByRef arr As Variant, Optional ByVal COL_TO_SORTBY& = 1)
    If GetArrayDimensions(arr) > 1 Then
        Call BubbleSort_2DArray(arr, COL_TO_SORTBY)
        Exit Sub
    Else
        Call BubbleSort_1DArray(arr)
    End If
End Sub

Private Sub BubbleSort_1DArray(ByRef arr As Variant)
    Dim i&, j&
    For i = LBound(arr) To UBound(arr) Step 1
        For j = LBound(arr) To UBound(arr) - 1 Step 1
            If arr(j) > arr(j + 1) Then
                Call Swap2DArray(arr, j)
            End If
        Next j
    Next i
End Sub

Private Sub BubbleSort_2DArray(ByRef arr As Variant, ByVal COL_TO_SORTBY&)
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

Private Function GetArrayDimensions&(ByRef arr As Variant)
    If VarType(arr) < 8192 Then GetArrayDimensions = -1
    Dim i&, x&
    On Error GoTo QuitLoop
    For i = 1 To 32 Step 1
        x = UBound(arr, i)
    Next i
    
QuitLoop:
    GetArrayDimensions = i - 1
End Function