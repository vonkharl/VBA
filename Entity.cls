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

' Stores data
Public ID_External$, ID_Internal$, Val_01$, Val_02$, Val_03$, Val_04$, Val_05$, Val_06$
Public List_Rows As Dictionary
Public Logs As Logger

' Following var should be mapped in source definition
Private COL_ID&, COL_Name&, COL_Date&, COL_Val01&, COL_Val02&, COL_Val03&, COL_Val04&, COL_Val05& ' ......

Public Sub Initialize_Class(ByRef arr As Variant, ByVal Row&)
    Set Logs = New Logger
    Call Logs.Log("Object initialization at " & Format(Now, "yyyy-mm-dd hh:nn:ss"))
    Set List_Rows = New Dictionary
    If Row < LBound(arr) Or Row > UBound(arr) Then
        Call Logs.Log("Row: " & CStr(Row) & " is out of array bounds.")
    End If
    
    With Me
        .ID_External = arr(Row, COL_ID)
        .Val_01 = arr(Row, COL_Val01)
        .Val_02 = arr(Row, COL_Val02)
        .Val_03 = arr(Row, COL_Val03)
        .Val_04 = arr(Row, COL_Val04)
        .Val_05 = arr(Row, COL_Val05)
    End With
    Call Logs.Log("Initialization successful.")
End Sub
