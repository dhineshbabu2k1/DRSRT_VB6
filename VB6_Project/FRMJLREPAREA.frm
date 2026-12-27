VERSION 5.00
Begin VB.Form FRMJLREPAREA 
   Caption         =   "JL AREA WISE REPORT"
   ClientHeight    =   2715
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5490
   LinkTopic       =   "Form1"
   ScaleHeight     =   2715
   ScaleWidth      =   5490
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "JL AREA WISE REPORT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   600
      TabIndex        =   1
      Top             =   1080
      Width           =   4095
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      Caption         =   "JL AREA WISE REPORT"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   630
      TabIndex        =   0
      Top             =   360
      Width           =   4065
   End
End
Attribute VB_Name = "FRMJLREPAREA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ACNO
Dim NEWINT
Private Sub Command1_Click()
On Local Error Resume Next

Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR5 As rdoResultset
Dim DEL As rdoResultset
Dim SL
Dim inte
Dim TOT
Set DEL = RCC.OpenResultset("delete from tempmi1")
Set RR = RCC.OpenResultset("SELECT * FROM JLNEW ORDER BY ACNO")
SL = 1
Do
ACNO = RR("ACNO")
Set RR1 = RCC.OpenResultset("SELECT * FROM JLREC WHERE CSTS='C' AND ACNO=" & RR("ACNO") & "")
Call cal

inte = Round(RR1("balint") + NEWINT)
TOT = Round(RR1("actamt") + inte)
Set RR5 = RCC.OpenResultset("INSERT INTO tempmi1 VALUES(" & SL & "," & RR("ACNO") & ",'" & RR("ROOT") & "','" & RR("AREA") & "','" & RR("NAME") & "','" & RR("PHNO") & "','" & RR("SO") & "','" & RR("GRNAME") & "'," & RR1("ACTAMT") & "," & RR1("REC") & "," & inte & ",'" & Format(RR1("REPDT"), "dD-MMM-YYYY") & "'," & TOT & ")")
RR.MoveNext
SL = SL + 1
Loop Until RR.EOF

Set RR = RCC.OpenResultset("delete from tempmi1 where actamt=0")
CMD.CommandText = "select * from tempmi1 order by acno"
Set MITEMPREP.DataSource = CMD.Execute
MITEMPREP.Sections(2).Controls("LBLTIT").Caption = "JL MONTHLY REPORT"
MITEMPREP.Show

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
End Sub


Private Sub cal()
On Local Error Resume Next

Dim RR As rdoResultset
Dim A, b, C, D, e
Dim act
Dim ADT As Date
Dim TDT As Date
Dim X, Y, Z

Set RR = RCC.OpenResultset("SELECT * FROM JLREC WHERE ACNO=" & Val(ACNO) & " AND CSTS='C'")
act = RR("ACTAMT")
ADT = Format(RR("REPDT"), "DD-MMM-YYYY")
TDT = Format(Now, "DD-MMM-YYYY")
D = DateDiff("D", ADT, TDT)
X = 12
Y = 30
Z = 100
A = X * Y * Z
b = 12 * Val(RR("INT"))
C = b / A
e = Val(act) * C * D
'TXTTDAYS.Text = D
NEWINT = e

End Sub
