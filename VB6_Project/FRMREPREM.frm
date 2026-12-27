VERSION 5.00
Begin VB.Form FRMREPREM 
   BackColor       =   &H00C0FFC0&
   Caption         =   "REMARK REPORT"
   ClientHeight    =   2115
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5070
   LinkTopic       =   "Form1"
   ScaleHeight     =   2115
   ScaleWidth      =   5070
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00FFFFC0&
      Caption         =   "&EXIT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton CMDREP 
      BackColor       =   &H00FFFFC0&
      Caption         =   "&REPORT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1680
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1440
      Width           =   1215
   End
   Begin VB.ComboBox TXTTYP 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   510
      ItemData        =   "FRMREPREM.frx":0000
      Left            =   1680
      List            =   "FRMREPREM.frx":0013
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   840
      Width           =   2535
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TYPE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   360
      TabIndex        =   4
      Top             =   840
      Width           =   900
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "REMARK REPORT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   585
      Left            =   600
      TabIndex        =   3
      Top             =   0
      Width           =   3930
   End
End
Attribute VB_Name = "FRMREPREM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me
End Sub
Private Sub cmdrep_Click()
Dim CMD As New Command
Dim STR As String
If TXTTYP.Text = "ALL" Then
STR = "SELECT ACNO,TYPE,REM,HNAME AS NAME,HSO AS FNAM,HADDR AS ADDR,HROOT AS ROU,HAREA AS AREA FROM NEWENTRY WHERE REM<>' ' union SELECT ACNO,TYPE,REM,NAME,SO AS FNAM,ADDR,ROOT AS ROU,AREA FROM MINEW WHERE REM<>' ' order by TYPE,ACNO"
'STR = "SELECT ACNO,TYPE,REM,HNAME AS NAME,HSO AS FNAM,HADDR AS ADDR,HROOT AS ROU,HAREA AS AREA FROM NEWENTRY WHERE REM<>' ' union SELECT ACNO,TYPE,REM,NAME,SO AS FNAM,ADDR,ROOT AS ROU,AREA FROM MINEW WHERE REM<>' ' group BY TYPE,ACNO,TYPE,NAME,FNAM,ADDR,ROU,AREA, REM order by TYPE,ACNO"
ElseIf TXTTYP.Text = "MI" Then
STR = "SELECT ACNO,TYPE,REM,NAME,SO AS FNAM,ADDR,ROOT AS ROU,AREA FROM MINEW WHERE REM<>' '"
Else
STR = "SELECT ACNO,TYPE,REM,HNAME AS NAME,HSO AS FNAM,HADDR AS ADDR,HROOT AS ROU,HAREA AS AREA FROM NEWENTRY WHERE TYPE='" & TXTTYP.Text & "' AND REM<>' ' ORDER BY TYPE,ACNO"
End If
'Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = STR
CMD.CommandType = adCmdText
Set RPTREM.DataSource = CMD.Execute
'RPTREM.Sections(2).Controls("ACTYPE").Caption = TXTTYP.Text
RPTREM.Show
End Sub
Private Sub Form_Load()
On Error Resume Next
Call MDL.rdoconn
TXTTYP.Text = "ALL"
End Sub


