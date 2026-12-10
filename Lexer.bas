Attribute VB_Name = "Lexer"
Option Explicit

Public Sub TEST_TOKEN()
    
    Debug.Print CreateToken("TT_INT", "my_value").ToString
    
End Sub

' Return a token object
Public Function CreateToken(ByVal the_type$, ByVal the_value As Variant) As Token
    Dim t As Token: Set t = New Token
    Call t.Initialize(the_type, the_value)
    Set CreateToken = t
End Function
