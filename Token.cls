Attribute VB_Name = "Token"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Public type_$, value_ As Variant

' Call at creation
Public Sub Initialize(ByVal the_type$, ByVal the_value As Variant)
    Me.type_ = the_type
    Me.value_ = value_
End Sub

Public Function ToString$()
    ToString = type_ & ": " & Str(value_)
End Function

' Default VBA constructor
Private Sub Class_Initialize()
End Sub
    

