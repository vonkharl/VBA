Attribute VB_Name = "Tests"
Option Explicit

Public Sub TEST_SLICE()
    ' Test Utility.Slice(ByVal c_ As Variant, ByVal slicer_op$) function
    
    Const t_01$ = "First_Part_Second_Part"

    Debug.Assert Slice(t_01, "0:10") = "First_Part": Debug.Print "Success!", Chr(34) & "Slice(t_01, '0:10')" & Chr(34)
    Debug.Assert Slice(t_01, "12:") = "Second_Part": Debug.Print "Success!", Chr(34) & "Slice(t_01, '12:')" & Chr(34)
    Debug.Assert Slice(t_01, "11:11") = "_": Debug.Print "Success!", Chr(34) & "Slice(t_01, '11:11')" & Chr(34)
    Debug.Assert Slice(t_01, "19:23") = "Part": Debug.Print "Success!", Chr(34) & "Slice(t_01, '19:23')" & Chr(34)
    Debug.Assert Slice(t_01, "5:999") = "t_Part_Second_Part": Debug.Print "Success!", Chr(34) & "Slice(t_01, '5:999')" & Chr(34)
    Debug.Assert Slice(t_01, "-4") = "First_Part_Second_": Debug.Print "Success!", Chr(34) & "Slice(t_01, '-4')" & Chr(34)
    Debug.Assert Slice(t_01, "0:18") = "First_Part_Second_": Debug.Print "Success!", Chr(34) & "Slice(t_01, '0:18')" & Chr(34)
    Debug.Assert Slice(t_01, ":-4") = "First_Part_Second_": Debug.Print "Success!", Chr(34) & "Slice(t_01, ':-4')" & Chr(34)
    Debug.Assert Slice(t_01, "8:-4") = "First_Part_Second_": Debug.Print "Success!", Chr(34) & "Slice(t_01, '8:-4')" & Chr(34)
    
    Dim arr As Variant: ReDim arr(1 To 6): arr(1) = "H": arr(2) = "a": arr(3) = "s": arr(4) = "N": arr(5) = "o": arr(6) = "t"
    Debug.Assert Slice(arr, "0:3")(1) = "H"
    Debug.Assert Slice(arr, "0:3")(2) = "a"
    Debug.Assert Slice(arr, "0:3")(3) = "s"
    Debug.Assert UBound(Slice(arr, "0:3")) = 3: Debug.Print "Success!", Chr(34) & "Slice(arr, '0:3')" & Chr(34)
    Debug.Assert Slice(arr, "1:3")(1) = "H"
    Debug.Assert Slice(arr, "1:3")(2) = "a"
    Debug.Assert Slice(arr, "1:3")(3) = "s"
    Debug.Assert UBound(Slice(arr, "1:3")) = 3: Debug.Print "Success!", Chr(34) & "Slice(arr, '1:3')" & Chr(34)
    Debug.Assert Slice(arr, "4:6")(1) = "N"
    Debug.Assert Slice(arr, "4:6")(2) = "o"
    Debug.Assert Slice(arr, "4:6")(3) = "t"
    Debug.Assert UBound(Slice(arr, "4:6")) = 3: Debug.Print "Success!", Chr(34) & "Slice(arr, '4:6')" & Chr(34)
    Debug.Assert Slice(arr, "-3")(1) = "H"
    Debug.Assert Slice(arr, "-3")(2) = "a"
    Debug.Assert Slice(arr, "-3")(3) = "s"
    Debug.Assert UBound(Slice(arr, "-3")) = 3: Debug.Print "Success!", Chr(34) & "Slice(arr, '-3')" & Chr(34)
    Debug.Assert Slice(arr, "6:6")(1) = "t"
    Debug.Assert Slice(arr, "2:2")(1) = "a"
    Debug.Assert Slice(arr, "2:999")(1) = "a"
    Debug.Assert Slice(arr, "2:999")(2) = "s"
    Debug.Assert Slice(arr, "2:999")(3) = "N"
    Debug.Assert Slice(arr, "2:999")(4) = "o"
    Debug.Assert Slice(arr, "2:999")(5) = "t": Debug.Print "Success!", Chr(34) & "Slice(arr, '2:999')" & Chr(34)
    Debug.Assert Slice(arr, "-99")(1) = "H"
    Debug.Assert Slice(arr, "-99")(6) = "t": Debug.Print "Success!", Chr(34) & "Slice(arr, '-99')" & Chr(34)
    Debug.Assert Slice(arr, ":-99")(6) = "t": Debug.Print "Success!", Chr(34) & "Slice(arr, ':-99')" & Chr(34)
    
    arr = Array("H", "a", "s", "N", "o", "t")
    Debug.Assert Slice(arr, "0:3")(1) = "H"
    Debug.Assert Slice(arr, "0:3")(2) = "a"
    Debug.Assert Slice(arr, "0:3")(3) = "s"
    Debug.Assert Slice(arr, "0:3")(4) = "N"
    Debug.Assert UBound(Slice(arr, "0:3")) = 4: Debug.Print "Success!", Chr(34) & "Slice(Array, '0:3')" & Chr(34)
    
End Sub

Public Sub TEST_SwapRowsInArray()
    Dim arr As Variant: ReDim arr(1 To 5, 1 To 3)
    arr(1, 1) = 9: arr(1, 2) = 6: arr(1, 3) = "c"
    arr(2, 1) = 7: arr(2, 2) = 2: arr(2, 3) = "a"
    arr(3, 1) = 5: arr(3, 2) = 8: arr(3, 3) = "m"
    arr(4, 1) = 3: arr(4, 2) = 10: arr(4, 3) = "y"
    arr(5, 1) = 1: arr(5, 2) = 4: arr(5, 3) = "p"
    
    Call SwapRowsInArray(arr, 1, 5)
    Debug.Assert arr(1, 1) = 1
    Debug.Assert arr(1, 2) = 4
    Debug.Assert arr(1, 3) = "p"
    Debug.Assert arr(5, 1) = 9
    Debug.Assert arr(5, 2) = 6
    Debug.Assert arr(5, 3) = "c"
    
    Call SwapRowsInArray(arr, 2)
    Debug.Assert arr(2, 1) = 5
    Debug.Assert arr(2, 2) = 8
    Debug.Assert arr(2, 3) = "m"
    Debug.Assert arr(3, 1) = 7
    Debug.Assert arr(3, 2) = 2
    Debug.Assert arr(3, 3) = "a"
    
    arr = Array(6, 3, 1)
    Call SwapRowsInArray(arr, 0)
    Debug.Assert arr(0) = 3
    Debug.Assert arr(1) = 6
    Call SwapRowsInArray(arr, 0, 2)
    Debug.Assert arr(0) = 1
    Debug.Assert arr(2) = 3
End Sub

Public Sub TEST_BUBBLE_SORT()
    Dim arr As Variant: ReDim arr(1 To 5, 1 To 3)
    arr(1, 1) = 9: arr(1, 2) = 6: arr(1, 3) = "c"
    arr(2, 1) = 7: arr(2, 2) = 2: arr(2, 3) = "a"
    arr(3, 1) = 5: arr(3, 2) = 8: arr(3, 3) = "m"
    arr(4, 1) = 3: arr(4, 2) = 10: arr(4, 3) = "y"
    arr(5, 1) = 1: arr(5, 2) = 4: arr(5, 3) = "p"
    Dim r As Variant: r = arr
    
    With Sheet3 'Update to whatever sheet you want the output - for visual review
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

Public Sub TEST_SELECT_FILES()
    Dim the_file$, file_array As Variant, i&
    
    the_file = SelectFiles(True, "Do not select any file - click cancel", "C:\temp\*.*", "All Files(((s)))", "*.*)")(1)
    Debug.Assert LenB(the_file) = 0
    
    file_array = SelectFiles(False, "Select 3 files", "C:\temp\*.*", "All Files(((s)))", "*.*)")
    Debug.Assert UBound(file_array) = 3
End Sub

Public Sub TEST_GetDownloadFolder()
    'Modify path to suit your username
    Debug.Assert GetDownloadFolder(False) = "C:\Users\Home\Downloads"
    Debug.Assert GetDownloadFolder(True) = "C:\Users\Home\Downloads\"
End Sub

Public Sub TEST_GetArrayDimensions()
    Dim arr1 As Variant: ReDim arr1(1 To 5)
    Dim arr2 As Variant: ReDim arr2(1 To 5, 1 To 5)
    Dim arr3 As Variant: ReDim arr3(1 To 5, 1 To 5, 1 To 5)
    Dim arr4 As Variant: ReDim arr4(1 To 5, 1 To 5, 1 To 5, 1 To 5)
    arr1(1) = 1: arr1(2) = 2: arr1(3) = 3
    arr2(1, 1) = 1: arr2(1, 2) = 2: arr2(1, 3) = 3
    arr3(1, 1, 1) = 1: arr3(1, 2, 1) = 2: arr3(1, 3, 1) = 3
    arr4(1, 1, 1, 1) = 1: arr4(1, 2, 1, 1) = 2: arr4(1, 3, 1, 1) = 3
    
    Debug.Assert GetArrayDimensions(arr1) = 1
    Debug.Assert GetArrayDimensions(arr2) = 2
    Debug.Assert GetArrayDimensions(arr3) = 3
    Debug.Assert GetArrayDimensions(arr4) = 4
End Sub

Public Sub TEST_Logs()
    Dim lg As Logger: Set lg = New Logger
    lg.Log ("Hello"): lg.Log ("World")
    Debug.Assert lg.GetLogs(" ") = "Hello World"
    Call lg.Clear
    Debug.Assert lg.Count = 0
    Set lg = Nothing
End Sub

Public Sub TEST_WriteDataToFile()
    Const my_data$ = "Hello World!" & vbNewLine & "This is the first line."
    Call WriteDataToFile(my_data, "C:\temp\my_vba_file.txt", False)
    Call WriteDataToFile("This is a second line", "C:\temp\my_vba_file.txt", True)
End Sub

Public Sub TEST_ReadEntireTextFile()
    Dim my_file$: my_file = "C:\temp\my_vba_file.txt"
    my_file = ReadEntireTextFile(my_file)
    Dim s As Variant: s = Split(my_file, vbNewLine)
    Debug.Assert s(0) = Chr(34) & "Hello World!"
    Debug.Assert s(1) = "This is the first line." & Chr(34)
End Sub

Public Sub TEST_ReadFile_ToArray()
    Dim arr As Variant, my_file$: my_file = "C:\temp\my_vba_file.txt"
    Call ReadFile_ToArray(my_file, arr)
    Stop
End Sub

Public Sub TEST_GetVarType()
    Dim i As Integer, j&
    
    ' Integer
    i = 42
    Debug.Assert GetVarType(i) = "Integer"
    
    ' Long
    j = 42
    Debug.Assert GetVarType(j) = "Long"
    
    ' Double
    Dim dblTest As Variant
    dblTest = 3.14757533
    Debug.Assert GetVarType(dblTest) = "Double"
    Debug.Assert GetVarType(WorksheetFunction.Pi()) = "Double"
    
    ' Boolean
    Debug.Assert GetVarType(True) = "Boolean"
    Debug.Assert GetVarType(False) = "Boolean"
    Debug.Assert Not GetVarType(1) = "Boolean"
    
    ' String
    Debug.Assert GetVarType("Hello World") = "String"
    Dim strVar As Variant: strVar = "Test"
    Debug.Assert GetVarType(strVar) = "String"
    
    ' Date
    Dim today As Date: today = Date
    Debug.Assert GetVarType(today) = "Date"
    Dim today2 As Variant:  today2 = CDate("01-Jan-2020")
    Debug.Assert GetVarType(today2) = "Date"
    
    ' Currency
    Dim cr As Currency: cr = 1234.56789 ^ 10 ^ -10
    Debug.Assert GetVarType(cr) = "Currency"
    
    ' Array
    Dim arr(1 To 3, 1 To 3) As Variant
    For i = 1 To 3
        For j = 1 To 3
            arr(i, j) = i * j
        Next j
    Next i
    Debug.Assert GetVarType(arr) = "Array"
End Sub

Public Sub TEST_MergeSort()
    Dim arr As Variant: ReDim arr(1 To 2)
    
    ' Already sorted
    arr(1) = 10: arr(2) = 20
    arr = MergeSort(arr)
    Debug.Assert arr(1) = 10 And arr(2) = 20
    
    ' Unsorted
    arr(1) = 50: arr(2) = 30
    arr = MergeSort(arr)
    Debug.Assert arr(1) = 30 And arr(2) = 50
    
    ' x9
    ReDim arr(1 To 9)
    arr(1) = 2: arr(2) = 1: arr(3) = 7
    arr(4) = 8: arr(5) = 3: arr(6) = 5
    arr(7) = 9: arr(8) = 8: arr(9) = 6
    arr = MergeSort(arr)
    Debug.Assert arr(1) = 1 And arr(2) = 2 And arr(3) = 3 And arr(4) = 5 And arr(5) = 6 And arr(6) = 7 And arr(7) = 8 And arr(8) = 8 And arr(9) = 9
    
    ' with negative numbers
    arr(1) = -5: arr(2) = 3: arr(3) = -1
    arr(4) = 0: arr(5) = 2
    arr = MergeSort(arr)
    Debug.Assert arr(1) = -5 And arr(2) = -1
End Sub

Public Sub TEST_Entity()
    Dim arr As Variant: ReDim arr(1 To 10, 1 To 10)
    Dim list_entities As Dictionary: Set list_entities = New Dictionary
    Dim e As Entity, i&, k As Variant, temp_id$
    Const COL_ID& = 1
    
    ' Headers
    arr(1, 1) = "Header_ID": arr(1, 2) = "Date": arr(1, 3) = "Val_01": arr(1, 4) = "Val_02"
    arr(1, 5) = "Val_03": arr(1, 6) = "Val_04": arr(1, 7) = "Val_05": arr(1, 8) = "Val_06"
    
    ' Row 2
    arr(2, 1) = "001": arr(2, 2) = CDate("01-Jan-2020"): arr(2, 3) = 1: arr(2, 4) = 2
    arr(2, 5) = 3: arr(2, 6) = 4: arr(2, 7) = 5: arr(2, 8) = 6
    
    ' Row 3
    arr(3, 1) = "002": arr(3, 2) = CDate("01-Feb-2020"): arr(3, 3) = 10: arr(3, 4) = 20
    arr(3, 5) = 30: arr(3, 6) = 40: arr(3, 7) = 50: arr(3, 8) = 60
    
    ' Row 4 - repeated ID
    arr(4, 1) = "001": arr(4, 2) = CDate("01-Jan-2020"): arr(4, 3) = 1: arr(4, 4) = 2
    arr(4, 5) = 3: arr(4, 6) = 4: arr(4, 7) = 5: arr(4, 8) = 6
    
    For i = LBound(arr, 1) + 1 To UBound(arr, 1) Step 1
        If LenB(arr(i, COL_ID)) > 0 Then
            temp_id = Trim(arr(i, COL_ID))
            
            If list_entities.Exists(temp_id) Then
                Call list_entities(temp_id).AddRow(arr, i)
            Else
                Set e = New Entity
                Call e.Initialize_Class(arr, i)
                list_entities.Add e.ID_External, e
                Set e = Nothing
            End If
        End If
    Next i
    
    ' Verification
    Set e = list_entities("001")
    Debug.Assert e.ID_External = arr(2, COL_ID)
    Debug.Assert e.List_Rows.Count = 2
    
    Set e = Nothing: Erase arr
End Sub
