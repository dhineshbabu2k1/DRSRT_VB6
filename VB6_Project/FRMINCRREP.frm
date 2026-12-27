VERSION 5.00
Begin VB.Form FRMINCRREP 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "INCREMENT REPORT"
   ClientHeight    =   1950
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7515
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1950
   ScaleWidth      =   7515
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox TXTTYP 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      ItemData        =   "FRMINCRREP.frx":0000
      Left            =   240
      List            =   "FRMINCRREP.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   3600
      Visible         =   0   'False
      Width           =   3495
   End
   Begin VB.CommandButton CMDSHOW 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&REPORT"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2280
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1200
      Width           =   2175
   End
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&EXIT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   5160
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1200
      Width           =   2175
   End
   Begin VB.ComboBox TXTNAM 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      ItemData        =   "FRMINCRREP.frx":0020
      Left            =   2280
      List            =   "FRMINCRREP.frx":0022
      TabIndex        =   1
      Top             =   600
      Width           =   5055
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "INCREMENT REPORT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Left            =   240
      TabIndex        =   5
      Top             =   0
      Width           =   6975
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "NAME           :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000040&
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   600
      Width           =   2055
   End
End
Attribute VB_Name = "FRMINCRREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub CMDSHOW_Click()
On Local Error Resume Next
If TXTNAM.Text = "" Then Exit Sub
CMD.CommandText = "SELECT MIN(DAT) AS DAT1,SAL AS SAL1 FROM SALAR WHERE NAM LIKE '%" & TXTNAM.Text & "%'  GROUP BY SAL ORDER BY DAT1"
    'RS.Open STR, adLockBatchOptimistic
    'CMD.CommandText = "select * from SALAR ORDER BY SLNO"
    Set RPTINCR.DataSource = CMD.Execute
    RPTINCR.Sections(2).Controls("LBLNAM").Caption = TXTNAM.Text
    'RPTINCR.Sections(5).Controls("LBLBAL").Caption = Val(rr2("BAL"))
    RPTINCR.Show
End Sub

Private Sub Form_Load()
On Local Error Resume Next
Call MDL.rdoconn
Dim RR As rdoResultset
'TXTNAM.Text = "ALL"
Call namgf
'TXTNAM.Text = "ALL"
End Sub

Private Sub TXTCTYP_Change()

End Sub

Private Sub namgf()
On Local Error Resume Next
Dim RR As rdoResultset
Dim A
Set RR = RCC.OpenResultset("SELECT distinct NAM FROM SALAR order by NAM")
TXTNAM.CLEAR
'TXTNAM.AddItem "ALL"
Do
TXTNAM.AddItem RR("NAM")
RR.MoveNext
Loop Until RR.EOF
End Sub

Private Sub TXTFROMDT_LostFocus()
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub
