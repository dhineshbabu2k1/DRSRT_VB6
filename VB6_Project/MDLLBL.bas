Attribute VB_Name = "MDLLBL"
Public lblname
Public Function LBLENABLE()
Call ENABLEL

If lblname = "PAYMENTS" Then
main.F1.Enabled = True
main.F1.Visible = True
ElseIf lblname = "RECEIPTS" Then
main.f2.Enabled = True
main.f2.Visible = True
ElseIf lblname = "OTHERS" Then
main.F3.Enabled = True
main.F3.Visible = True
ElseIf lblname = "REPORTS" Then
main.F4.Enabled = True
main.F4.Visible = True
ElseIf lblname = "ACCOUNTS" Then
main.F5.Enabled = True
main.F5.Visible = True
End If

End Function
Public Sub ENABLEL()
main.F1.Enabled = False
main.F1.Visible = False
main.f2.Enabled = False
main.f2.Visible = False
main.F3.Enabled = False
main.F3.Visible = False
main.F4.Enabled = False
main.F4.Visible = False
main.F5.Enabled = False
main.F5.Visible = False

End Sub
