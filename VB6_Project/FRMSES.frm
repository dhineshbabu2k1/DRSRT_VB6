VERSION 5.00
Begin VB.Form FRMSES 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   " RADHAMMAL"
   ClientHeight    =   2505
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3930
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2505
   ScaleWidth      =   3930
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&EXIT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   960
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1080
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "CEASING LIST"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   960
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   240
      Width           =   1935
   End
End
Attribute VB_Name = "FRMSES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CMD As Command

Private Sub Command1_Click()
On Error Resume Next

Dim RR As rdoResultset
Dim upd As rdoResultset
Call MDL.rdoconn
Set RR = RCC.OpenResultset("select acno,type from newentry where bal=0", rdOpenDynamic)
Do
Set upd = RCC.OpenResultset("delete from sea where acno=" & RR("acno") & " and type='" & RR("type") & "'")
RR.MoveNext
Loop Until RR.EOF

'de.cn.open "DSN=DSNRF;driver=addrivernoprompt,RSN=COIN;", "RT", "KAT"
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from sea where sts='T' ORDER BY DAT"
CMD.CommandType = adCmdText
'repdue.Refresh
Set REPSE.DataSource = CMD.Execute
REPSE.Show
End Sub

Private Sub Command2_Click()
Unload Me
main.Show

End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

End Sub
