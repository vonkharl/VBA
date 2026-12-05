Attribute VB_Name = "Tests"
Option Explicit

Public Sub TEST_BUBBLE_SORT()
    Dim arr As Variant: ReDim arr(1 To 5, 1 To 3)
    arr(1, 1) = 9: arr(1, 2) = 6: arr(1, 3) = "c"
    arr(2, 1) = 7: arr(2, 2) = 2: arr(2, 3) = "a"
    arr(3, 1) = 5: arr(3, 2) = 8: arr(3, 3) = "m"
    arr(4, 1) = 3: arr(4, 2) = 10: arr(4, 3) = "y"
    arr(5, 1) = 1: arr(5, 2) = 4: arr(5, 3) = "p"
    
    Dim r As Variant: r = arr
    
    
    With Sheet3
        .Range("A1").Resize(UBound(arr, 1), 3).Value = arr
        Call BubbleSort(arr, 1)
        Debug.Assert arr(1, 1) = 1
        Debug.Assert arr(2, 1) = 3
        Debug.Assert arr(3, 1) = 5
        Debug.Assert arr(4, 1) = 7
        Debug.Assert arr(5, 1) = 9
        Call BubbleSort(arr, 2)
        Debug.Assert arr(1, 2) = 2
        Debug.Assert arr(2, 2) = 4
        Debug.Assert arr(3, 2) = 6
        Debug.Assert arr(4, 2) = 8
        Debug.Assert arr(5, 2) = 10
        Call BubbleSort(arr, 3)
        Debug.Assert arr(1, 3) = "a"
        Debug.Assert arr(2, 3) = "c"
        Debug.Assert arr(3, 3) = "m"
        Debug.Assert arr(4, 3) = "p"
        Debug.Assert arr(5, 3) = "y"
        
        End
        
        .Range("D1").Resize(UBound(arr, 1), 3).Value = arr
        
        .Range("A7").Resize(UBound(r, 1), 3).Value = r
        Call BubbleSort(r, 2)
        .Range("D7").Resize(UBound(r, 1), 3).Value = r
    End With
End Sub
