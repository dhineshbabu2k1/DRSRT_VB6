VERSION 5.00
Begin VB.Form FRMMSG 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RF"
   ClientHeight    =   2445
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4020
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2445
   ScaleWidth      =   4020
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CBOTYPE 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   420
      ItemData        =   "FRMMSG.frx":0000
      Left            =   720
      List            =   "FRMMSG.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   720
      Width           =   3015
   End
   Begin VB.CommandButton CMDMSG 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&MESSAGE"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1680
      Width           =   1695
   End
End
Attribute VB_Name = "FRMMSG"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CMDMSG_Click()
Dim CMD As New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM TBLMSG WHERE TYPE='" & CBOTYPE.Text & "' ORDER BY ACNO"
CMD.CommandType = adCmdText
Set REPMSG.DataSource = CMD.Execute
REPMSG.Show

End Sub

Private Sub Form_Load()
'de.cn.open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook;", "RT", "KAT"

End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

End Sub
