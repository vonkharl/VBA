Attribute VB_Name = "Logger"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' ####################################
' # Utility to store process results
' ####################################

Private Logs As Collection

Private Sub Class_Initialize()
    Call Clear
End Sub

Public Sub Clear()
    Set Logs = New Collection
End Sub

Public Sub Log(ByVal data_to_log$)
    Logs.Add data_to_log
End Sub

Public Function GetLogs$(Optional separator$ = vbNewLine)
    GetLogs = vbNullString
    Dim i&, s$
    If Logs.Count = 0 Then Exit Function
    For i = 1 To Logs.Count Step 1
        If i = 1 Then
            s = Logs(i)
        Else
            s = s & separator & Logs(i)
        End If
    Next i
    GetLogs = s
End Function

Public Function Count&()
    Count = Logs.Count
End Function
