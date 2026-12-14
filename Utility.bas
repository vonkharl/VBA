Attribute VB_Name = "Utility"
Option Explicit

Public Function Slice(ByVal c_ As Variant, ByVal slicer_op$) As Variant
    ' Inspired from Python[1:7] or [-3] slice function
    ' slicer_op is inclusive, so from x to y, y included: x:y
    
    Dim op$: op = "STRING": If VarType(c_) >= 8192 Then op = "ARRAY"
    slicer_op = Replace(slicer_op, " ", vbNullString)
    If Left(slicer_op, 1) = ":" Then slicer_op = "0" & slicer_op
    
    Dim result As Variant, Start&, Endd&, s As Variant, c$, i&, arr As Variant, steps&, arr_counter&, rev_count&
    
    Slice = c_ 'Default return
    
    If LenB(slicer_op) = 0 Then Exit Function
    
    'Negative sign handled first
    If InStr(1, slicer_op, "-") Then
        s = Split(slicer_op, "-")
        If Not IsNumeric(s(1)) Then Exit Function
        rev_count = CLng(s(1))
        
        If op = "STRING" Then
            c = CStr(c_)
            If Len(c) <= rev_count Then
                Slice = c
                Exit Function
            End If
            Slice = mid(c, 1, Len(c) - Abs(rev_count))
            Exit Function
            
        ElseIf op = "ARRAY" Then
            If UBound(c_) <= rev_count Then
                Exit Function
            End If
            
            ReDim arr(1 To UBound(c_) - Abs(rev_count))
            
            For i = LBound(c_) To UBound(c_) - Abs(rev_count)
                arr(i) = c_(i)
            Next i
            Slice = arr
            Exit Function
            
        Else
            Exit Function
        End If
    End If
    
    s = Split(slicer_op, ":")
    If UBound(s) = 1 Then
        If Not IsNumeric(s(0)) Then Exit Function
        If LenB(s(1)) = 0 Then s(1) = Len(c_)
        If Not IsNumeric(s(1)) Then Exit Function
    ElseIf UBound(s) > 1 Then
        Exit Function
    End If
    
    If op = "STRING" Then
        If LenB(c_) = 0 Then Exit Function
        c = CStr(c_)
        If s(0) = 0 Then s(0) = 1
        If CLng(s(1)) > Len(c) Then s(1) = Len(c)
        If s(0) = 1 Then
            Slice = mid(c, CLng(s(0)), CLng(s(0)) + CLng(s(1)) - 1)
        Else
            If CLng(s(0)) = CLng(s(1)) Then
                Slice = mid(c, s(0), 1)
            Else
                Slice = mid(c, CLng(s(0)), (CLng(s(1)) - CLng(s(0))) + 1)
            End If
        End If
        Exit Function
        
    ElseIf op = "ARRAY" Then
        If UBound(c_) = 0 Then Exit Function
        If UBound(c_) < s(1) Then s(1) = UBound(c_)
        If LBound(c_) = 1 And s(0) = 0 Then s(0) = 1
        If s(0) > s(1) Then Exit Function
        
        steps = CLng(s(1)) - CLng(s(0)) + 1
        ReDim arr(1 To steps)
        arr_counter = CLng(s(0))
        
        For i = 1 To steps Step 1
            arr(i) = c_(arr_counter)
            arr_counter = arr_counter + 1
        Next i
        Slice = arr
        Exit Function
        
    Else
        result = c
    End If
    
    Slice = result
End Function

' Return last used Row or Col of given range
' Best used after making all data visible (hidden/filters removed)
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

' Basic/dumb sorting through BubbleSort - sort by given column# for multi-dimension arrays
Public Sub BubbleSort(ByRef arr As Variant, Optional ByVal COL_TO_SORTBY& = 1)
    If GetArrayDimensions(arr) > 1 Then
        Call BubbleSort_2DArray(arr, COL_TO_SORTBY)
        Exit Sub
    Else
        Call BubbleSort_1DArray(arr)
    End If
End Sub

Private Sub BubbleSort_1DArray(ByRef arr As Variant)
    ' Called from BubbleSort for 1D arrays
    Dim i&, j&
    For i = LBound(arr) To UBound(arr) Step 1
        For j = LBound(arr) To UBound(arr) - 1 Step 1
            If arr(j) > arr(j + 1) Then
                Call SwapRowsInArray(arr, j)
            End If
        Next j
    Next i
End Sub

Private Sub BubbleSort_2DArray(ByRef arr As Variant, ByVal COL_TO_SORTBY&)
    ' Called from BubbleSort for 2D arrays
    Dim i&, j&
    For i = LBound(arr, 1) To UBound(arr, 1) Step 1
        For j = LBound(arr, 1) To UBound(arr, 1) - 1 Step 1
            If arr(j, COL_TO_SORTBY) > arr(j + 1, COL_TO_SORTBY) Then
                Call SwapRowsInArray(arr, j)
            End If
        Next j
    Next i
End Sub

Public Sub SwapRowsInArray(ByRef arr As Variant, ByVal first_row&, Optional next_row& = 0)
    ' Swap 2 rows in an array
    ' If next_row not specified, first_row + 1
    Dim dimensions&:  dimensions = GetArrayDimensions(arr)
    Dim j&, t As Variant
    If next_row <= 0 Then next_row = first_row + 1
    
    If dimensions = 1 Then
        t = arr(next_row)
        arr(next_row) = arr(first_row)
        arr(first_row) = t
    ElseIf dimensions >= 2 Then
        For j = LBound(arr, 2) To UBound(arr, 2) Step 1
            t = arr(next_row, j)
            arr(next_row, j) = arr(first_row, j)
            arr(first_row, j) = t
        Next j
    End If
End Sub

' Sort 1-D Array
Public Function MergeSort(ByRef arr As Variant) As Variant
    If UBound(arr) = 1 Then MergeSort = arr: Exit Function
    Dim middle&: middle = UBound(arr) / 2
    
    Dim a As Variant: ReDim a(1 To middle)
    Dim b As Variant: ReDim b(1 To UBound(arr) - middle)
    
    Dim i&
    For i = 1 To middle Step 1
        a(i) = arr(i)
    Next i
    For i = middle + 1 To UBound(arr) Step 1
        b(i - middle) = arr(i)
    Next i
    
    MergeSort = MergeSort_Merge_Helper(MergeSort(a), MergeSort(b))
End Function

Private Function MergeSort_Merge_Helper(ByRef lft As Variant, ByRef rt As Variant) As Variant
    ' Helper of MergeSort
    Dim arr As Variant: ReDim arr(1 To UBound(rt) + UBound(lft))
    Dim indexLeft&, indexRight&, ind As Long
    indexLeft = 1: indexRight = 1: ind = 1
    
    While indexLeft <= UBound(lft) And indexRight <= UBound(rt)
        If lft(indexLeft) <= rt(indexRight) Then
            arr(ind) = lft(indexLeft)
            indexLeft = indexLeft + 1
            ind = ind + 1
        Else
            arr(ind) = rt(indexRight)
            indexRight = indexRight + 1
            ind = ind + 1
        End If
    Wend
    
    If indexLeft <= UBound(lft) Then
        For ind = ind To UBound(arr) Step 1
            arr(ind) = lft(indexLeft)
            indexLeft = indexLeft + 1
        Next ind
    End If
    If indexRight <= UBound(rt) Then
        For ind = ind To UBound(arr) Step 1
            arr(ind) = rt(indexRight)
            indexRight = indexRight + 1
        Next ind
    End If
    
    MergeSort_Merge_Helper = arr
End Function

Public Function GetArrayDimensions&(ByRef arr As Variant)
    If VarType(arr) < 8192 Then GetArrayDimensions = -1
    Dim i&, x&
    On Error GoTo QuitLoop
    For i = 1 To 32 Step 1
        x = UBound(arr, i)
    Next i
    
QuitLoop:
    GetArrayDimensions = i - 1
End Function

' Return a base-1 array with all user selected files
Public Function SelectFiles(Optional ByVal single_file_only As Boolean = True, _
                            Optional ByVal the_title$ = "Select File(s)", _
                            Optional ByVal look_in_and_or_for$ = "", _
                            Optional filters_name$ = "All Files", _
                            Optional filters_file_types$ = "*.*") As Variant
    
    With Application.FileDialog(msoFileDialogFilePicker)
        .AllowMultiSelect = Not single_file_only
        .Title = the_title
        .InitialFileName = look_in_and_or_for
        .Filters.Clear
        .Filters.Add filters_name, filters_file_types
        .Show
        
        Dim arr As Variant, i&
        If .SelectedItems.Count = 0 Then
            ReDim arr(1 To 1): arr(1) = vbNullString
        ElseIf .SelectedItems.Count = 1 Then
            ReDim arr(1 To 1): arr(1) = .SelectedItems(1)
        Else
            ReDim arr(1 To .SelectedItems.Count)
            For i = 1 To .SelectedItems.Count Step 1
                arr(i) = .SelectedItems(i)
            Next i
        End If
        SelectFiles = arr
    End With
End Function

' Return current user path to Downloads folder
Public Function GetDownloadFolder$(Optional with_ending_slash As Boolean = False)
    GetDownloadFolder = Environ("UserProfile") & "\Downloads" & IIf(with_ending_slash, "\", vbNullString)
End Function

' Create/Append string to target file
Public Sub WriteDataToFile(ByRef data_to_write$, target_location_and_filename$, Optional append_data As Boolean = False)
    If LenB(data_to_write) = 0 Then Exit Sub
    If LenB(target_location_and_filename) = 0 Then Exit Sub
    Dim ff&: ff = FreeFile
    
    If append_data Then
        Open target_location_and_filename For Append As #ff
        Write #ff, data_to_write
        Close #ff
    Else
        Open target_location_and_filename For Output As #ff
        Write #ff, data_to_write
        Close #ff
    End If
End Sub

' Return one string with entire target file content
Public Function ReadEntireTextFile$(ByVal file_location_and_name$)
    ReadEntireTextFile = vbNullString
    If LenB(file_location_and_name) = 0 Then Exit Function
    If LenB(Dir(file_location_and_name, vbNormal)) = 0 Then Exit Function
    Dim ff&: ff = FreeFile
    
    Open file_location_and_name For Input As ff
    ReadEntireTextFile = Input$(LOF(ff), ff)
    Close ff
End Function

' Fill array with each line in target file
Public Sub ReadFile_ToArray(ByVal file_location_and_name$, ByRef arr As Variant)
    Dim FSO As FileSystemObject, f As File, ts As TextStream, row_count&, Row&
    Const textstream_tristate& = TristateMixed
    Set FSO = New FileSystemObject
    
    ' Check if file exists
    If LenB(Dir(file_location_and_name, vbNormal)) = 0 Then
        Debug.Print "Error: File not found - " & file_location_and_name
        ' Set 1D array to 2 items, both empty strings
        ReDim arr(1 To 2): arr(1) = Empty: arr(2) = Empty
        Exit Sub
    End If
    
    Set f = FSO.GetFile(file_location_and_name)
    Set ts = f.OpenAsTextStream(ForReading, textstream_tristate)
    
    row_count = 0
    While Not ts.AtEndOfStream
        ts.SkipLine
        row_count = row_count + 1
    Wend
    ts.Close
    
    ReDim arr(1 To row_count)
    Row = 1
    Set ts = f.OpenAsTextStream(ForReading, textstream_tristate)
    While Not ts.AtEndOfStream
        arr(Row) = ts.ReadLine
        Row = Row + 1
    Wend
    
Cleanup:
    Set ts = Nothing: Set f = Nothing: Set FSO = Nothing
End Sub

' Get human-readable type name from VarType
Public Function GetVarType$(ByVal var As Variant)
    Dim typeNum&: typeNum = VarType(var)
    Select Case typeNum
        Case vbEmpty
            GetVarType = "Empty"
        Case vbInteger
            GetVarType = "Integer"
        Case vbLong
            GetVarType = "Long"
        Case vbSingle
            GetVarType = "Single"
        Case vbDouble
            GetVarType = "Double"
        Case vbBoolean
            GetVarType = "Boolean"
        Case vbString
            GetVarType = "String"
        Case vbDate
            GetVarType = "Date"
        Case vbCurrency
            GetVarType = "Currency"
        Case vbArray To 10000
            GetVarType = "Array"
        Case Else
            GetVarType = "Unknown" & Str$(typeNum)
    End Select
End Function
