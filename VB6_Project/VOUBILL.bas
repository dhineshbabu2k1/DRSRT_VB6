Attribute VB_Name = "VOUBILL"
Public VOUAMOUNT
Public VOUDATE
Public VOUNAME
Public VOUPAR
Public VOUADDR
Public VOUACNO
Public VOUTYPE
Public BILLAMT
Public BILLDATE
Public BILLNAME
Public BILLPAR
Public BILLADDR
Public BILLACNO
Public BILLTYPE
Public SLBL As Integer
Public slblr

Public Sub PRN()
On Error Resume Next
Dim rr As rdoResultset
'Dim SLBL
Dim TM
TM = Format(Now, "HH:MM AM/PM")
'Printer.PaperSize = 123
amountinrupees = Val(VOUAMOUNT)
Call amtinwords.PINT
Set rr = RCC.OpenResultset("select max(BILLNO) as blno from billNO where type='V'")
If rr("BLNO") <> "" Then
SLBL = rr("BLNO") + 1
Else
SLBL = 1
End If
Printer.PaperSize = 123
'Dim BP
'For BP = 1 To 2
Printer.FontName = "Monotype Corsiva"
'Printer.Print
'Printer.Print
'Printer.Print
Printer.FontSize = 18
Printer.Print Tab(29); Tab(29); "RADHA AMMAAL FINANCE "
Printer.FontName = "VERANDA"
Printer.FontSize = 10
Printer.Print Tab(35); "NO :52, 1st Floor Nehru Bazzar, IOB Building, Uthukottai - 602026. "
Printer.FontSize = 10
Printer.Print Tab(55); "9789584828, 9444334828"
Printer.Print Tab(53); "Date : " & VOUDATE & ", " & TM & ", " & fmlogin.txtUser.Text

'Printer.Print Tab(30); "____________________________________________________________________________________________________________"
Printer.FontSize = 14
Printer.Print Tab(45); "VOUCHER "
Printer.FontSize = 10
Printer.Print Tab(30); "_____________________________________________________________________________________________________________"
Printer.FontSize = 14
Printer.Print Tab(27); "V.No : " & SLBL & ""
Printer.FontSize = 10
Printer.Print
Printer.Print Tab(27); "Name : " & VOUNAME & "              ACNO : " & VOUTYPE & "- " & VOUACNO
Printer.Print Tab(27); "Address : " & VOUADDR & ""
Printer.Print
Printer.Print Tab(27); "Particulars : " & VOUPAR
Printer.Print
Printer.FontSize = 14
Printer.FontName = "VERDANA"
Printer.Print Tab(27); "Amount :Rs." & VOUAMOUNT & "/- "
Printer.FontSize = 10
Printer.Print Tab(27); "( " & suma & ")"
'Printer.FontSize = 12
Printer.FontBold = False
Printer.Print
Printer.Print
'Printer.Print Tab(29)"( "& suma & ")"
Printer.Print Tab(27); "For RADHA AMMAAL FINANCE"
Printer.Print Tab(27); "Managing Partner                            Customer Signature"
Printer.Print
'Printer.Print Tab(30); "========================================================================================================="
'Printer.Print
'Printer.Print
'Printer.Print
'Printer.Print
'Next
Printer.EndDoc

Set rr = RCC.OpenResultset("UPDATE BILLNO SET BILLNO=" & SLBL & "WHERE TYPE='V'")

End Sub


Public Sub PRNBILL()
On Error Resume Next
Dim rr As rdoResultset
'Dim slblr As Integer
Dim TM
TM = Format(Now, "HH:MM AM/PM")
amountinrupees = Val(BILLAMT)
Call amtinwords.PINT
If BILLTYPE = "DFC" Then
Set rr = RCC.OpenResultset("select max(BILLNO) as blno from billNO where type='D'")
Else
Set rr = RCC.OpenResultset("select max(BILLNO) as blno from billNO where type='R'")
End If
If rr("BLNO") <> "" Then
w = 1
slblr = rr("BLNO") + 1
Else
slblr = 1
End If

Printer.PaperSize = 123
Dim BP
For BP = 1 To 2

Printer.FontName = "Monotype Corsiva"
'Printer.Print
'Printer.Print
'Printer.Print
Printer.FontSize = 18
Printer.Print Tab(29); "RADHA AMMAAL FINANCE "
Printer.FontName = "VERANDA"
Printer.FontSize = 10
Printer.Print Tab(35); Tab(35); "NO :52, 1st Floor Nehru Bazzar, IOB Building, Uthukottai - 602026. "
Printer.FontSize = 10
Printer.Print Tab(55); "9789584828, 9444334828"
Printer.Print Tab(53); "Date : " & BILLDATE & ", " & TM & ", " & fmlogin.txtUser.Text

'Printer.Print Tab(30); "____________________________________________________________________________________________________________"
Printer.FontSize = 14
Printer.Print Tab(45); "CASH BILL "
Printer.FontSize = 10
Printer.Print Tab(30); "_____________________________________________________________________________________________________________"
Printer.FontSize = 14
Printer.Print Tab(27); "B.No : " & slblr & ""
Printer.FontSize = 10
Printer.Print
Printer.Print Tab(27); "Name : " & BILLNAME & "     ACNO : " & BILLTYPE & "- " & BILLACNO
Printer.Print Tab(27); "Address : " & BILLADDR & ""
Printer.Print
Printer.Print Tab(27); "Particulars : " & BILLPAR
Printer.Print
Printer.FontSize = 14
Printer.FontName = "VERDANA"
Printer.Print Tab(27); "Amount :Rs." & BILLAMT & "/- "
Printer.FontSize = 10
Printer.Print Tab(27); "( " & suma & ")"
'Printer.FontSize = 12
Printer.FontBold = False
Printer.Print
Printer.Print
'Printer.Print Tab(29);"( "& suma & ")"
Printer.Print Tab(27); "Authorised Signature"
Printer.Print
Printer.Print
Printer.Print Tab(27); "Customer Signature"
Printer.Print
'Printer.Print Tab(27); "========================================================================================================="
'Printer.Print
'Printer.Print
'Printer.Print
'Printer.Print
Next
Printer.EndDoc

If BILLTYPE = "DFC" Then
Set rr = RCC.OpenResultset("UPDATE BILLNO SET BILLNO=" & slblr & "WHERE TYPE='D'")

Else
Set rr = RCC.OpenResultset("UPDATE BILLNO SET BILLNO=" & slblr & "WHERE TYPE='R'")
End If

End Sub
