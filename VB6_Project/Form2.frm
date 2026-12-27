VERSION 5.00
Begin VB.Form Form2 
   Caption         =   "Form2"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form2"
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TXTM 
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   960
      Width           =   855
   End
   Begin VB.TextBox TXTDATE 
      Height          =   375
      Left            =   1800
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   240
      Width           =   1455
   End
   Begin VB.TextBox TXTTYPE 
      Height          =   375
      Left            =   360
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   240
      Width           =   735
   End
   Begin VB.TextBox TXTACNO 
      Height          =   615
      Left            =   600
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   2040
      Width           =   1575
   End
   Begin VB.CommandButton CMDOK 
      Caption         =   "CMDOK"
      Height          =   855
      Left            =   1680
      TabIndex        =   0
      Top             =   960
      Width           =   975
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Dim i
i = MsgBox("Are you sure !! You want to exit !!", vbYesNo)
If i = vbYes Then
Unload Me
ElseIf i = vbNo Then
txtfrom.SetFocus
End If

End Sub

Private Sub cmdok_Click()
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim MC As rdoResultset
Dim STR As String
Dim D As Date
Dim A
Dim DT As rdoResultset
Dim upd As rdoResultset
Dim MD
Dim da
Dim YEARR
Dim mon
Dim i
TXTACNO.Text = 14
TXTTYPE.Text = "DF"
txtdate.Text = "27-OCT-10"
TXTM.Text = 100
A = Val(TXTM.Text)
D = Format(txtdate.Text, "DD-MMM-YY")
MD = txtdate.Text

Set DT = RCC.OpenResultset("select * from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " order by slno", rdOpenDynamic)
DT.MoveFirst
Do

Set MC = RCC.OpenResultset("UPDATE INTEREST SET DUEDT='" & Format(D, "DD-MMM-YY") & "' WHERE TYPE='" & TXTTYPE.Text & "' AND ACNO=" & TXTACNO.Text & " AND SLNO=" & DT("SLNO"))

D = Format(D + 1, "DD-MMM-YY")
DT.MoveNext
Loop Until DT.EOF




End Sub

Private Sub Command1_Click()

End Sub

Private Sub Form_Load()
Dim STR As String

Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim NET As rdoResultset
Call MDL.rdoconn
'
'If Val(FRMDF.txtacno.Text) > 0 And FRMDF.txttype.Text = "DF" Then
TXTACNO.Text = 1
TXTTYPE.Text = "DF"
'End If

End Sub





Private Sub Form_Unload(Cancel As Integer)
'''FORMCOIN.txtname.Text = "FRMNEW"
'''FORMCOIN.txtmainamt.Text = Val(Text1.Text)
'''FORMCOIN.txtacno.Text = txtacno.Text
'''FORMCOIN.txttype.Text = txttype.Text
'''FORMCOIN.txtpar.Text = txttype.Text & "NEW A/C"
'''FORMCOIN.Text1.Text = Val(Text1.Text)
'''FORMCOIN.RP.Caption = "Payment"
''''FORMCOIN.Show

End Sub

Private Sub txtfrom_GotFocus()
cmdok.Enabled = False

End Sub

Private Sub TXTM_LostFocus()
If TXTM.Text = 0 Or TXTM.Text = "" Then
MsgBox "You must enter month !!"
TXTM.SetFocus
End If

End Sub

Private Sub txtsingleamt_Change()
Dim i, J, k, l, M
i = Val(txtfrom.Text)
J = Val(txtto.Text)
k = (J - i) + 1
l = k * Val(TXTAMT.Text)
M = Val(txtsingleamt.Text) + l
txtpamt.Text = M
End Sub

Private Sub txtsingleamt_LostFocus()
If Val(txtnetamt.Text) = Val(txtpamt.Text) Then
cmdok.Enabled = True
End If


End Sub


