VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Entity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Stores data, ex Person, things with parts, etc..
Public ID_External$, ID_Internal$, Val_01$, Val_02$, Val_03$, Val_04$, Val_05$, Val_06$
Public List_Rows As Dictionary
Public Logs As Logger

' Following var should be mapped in source definition
Const COL_ID& = 1
Const COL_Name& = 10
Const COL_Date& = 2
Const COL_Val01& = 3
Const COL_Val02& = 4
Const COL_Val03& = 5
Const COL_Val04& = 6
Const COL_Val05& = 7
' ......

Public Sub Initialize_Class(ByRef arr As Variant, ByVal Row&)
    Set Logs = New Logger
    Call Logs.Log("Object initialization at " & Format(Now, "yyyy-mm-dd hh:nn:ss"))
    Set List_Rows = New Dictionary
    If Row < LBound(arr) Or Row > UBound(arr) Then
        Call Logs.Log("Row: " & CStr(Row) & " is out of array bounds.")
        Exit Sub
    End If
    
    With Me
        .ID_External = Trim(arr(Row, COL_ID))
        .Val_01 = arr(Row, COL_Val01)
        .Val_02 = arr(Row, COL_Val02)
        .Val_03 = arr(Row, COL_Val03)
        .Val_04 = arr(Row, COL_Val04)
        .Val_05 = arr(Row, COL_Val05)
        .List_Rows.Add Row, 0
    End With
    Call Logs.Log("Initialization successful - Row: " & CStr(Row))
End Sub

Public Sub AddRow(ByRef arr As Variant, ByVal Row&)
    If Row < LBound(arr) Or Row > UBound(arr) Then
        Call Logs.Log("AddRow: Row: " & CStr(Row) & " is out of array bounds.")
        Exit Sub
    End If
    Me.List_Rows.Add Row, 0
    Call Logs.Log("Row: " & CStr(Row) & " added.")
End Sub

Public Sub Execute_Something(ByRef arr As Variant)
    Dim k As Variant, Row&
    For Each k In List_Rows
        Row = CLng(k)
        Debug.Print "Val_01: ", arr(Row, COL_Val01)
        ' Do something
        ' ...
    Next k
End Sub
