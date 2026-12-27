VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMBONREP 
   BackColor       =   &H00FFC0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "BONUS REPORT"
   ClientHeight    =   2610
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7515
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2610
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
      ItemData        =   "FRMBONREP.frx":0000
      Left            =   240
      List            =   "FRMBONREP.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   5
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
      TabIndex        =   3
      Top             =   1920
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
      TabIndex        =   4
      Top             =   1920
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
      ItemData        =   "FRMBONREP.frx":0020
      Left            =   2280
      List            =   "FRMBONREP.frx":0022
      TabIndex        =   0
      Top             =   600
      Width           =   5055
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   5160
      TabIndex        =   2
      Top             =   1200
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   873
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   150142977
      CurrentDate     =   41039
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   2280
      TabIndex        =   1
      Top             =   1200
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   873
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   150142977
      CurrentDate     =   41039
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "DD/MMM/YYYY"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   240
      TabIndex        =   10
      Top             =   1560
      Width           =   1695
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "TO"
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
      Left            =   4560
      TabIndex        =   9
      Top             =   1320
      Width           =   495
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "FROM DATE :"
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
      TabIndex        =   8
      Top             =   1200
      Width           =   2055
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "BONUS REPORT"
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
      Height          =   495
      Left            =   240
      TabIndex        =   7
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
      TabIndex        =   6
      Top             =   600
      Width           =   2055
   End
End
Attribute VB_Name = "FRMBONREP"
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


If TXTNAM.Text = "ALL" Then
CMD.CommandText = "SELECT * FROM DAYBOOK WHERE ACHEAD='E AND C A/C' AND  TYPE='BON' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' ORDER BY DAT,ACNO"
Else
CMD.CommandText = "select * from DAYBOOK WHERE NAME LIKE '%" & TXTNAM.Text & "%' AND ACHEAD='E AND C A/C' AND  TYPE='BON' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' ORDER BY DAT,ACNO"
End If

Set FRMREPEXP.DataSource = CMD.Execute
FRMREPEXP.Sections(2).Controls("CRTYPE").Caption = "BONUS REPORT"
FRMREPEXP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
FRMREPEXP.Sections(2).Controls("TODT").Caption = TXTTODT.Value

FRMREPEXP.Show
End Sub

Private Sub Form_Load()
On Local Error Resume Next
Call MDL.rdoconn
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1
Dim rr As rdoResultset
Call namgf
TXTNAM.Text = "ALL"
End Sub

Private Sub TXTCTYP_Change()

End Sub

Private Sub namgf()
On Local Error Resume Next
Dim rr As rdoResultset
Dim A
Set rr = RCC.OpenResultset("SELECT distinct NAME FROM DAYBOOK  WHERE ACHEAD='E AND C A/C' AND  TYPE='BON' order by NAME")
TXTNAM.CLEAR
TXTNAM.AddItem "ALL"
Do
TXTNAM.AddItem rr("NAME")
rr.MoveNext
Loop Until rr.EOF
End Sub

Private Sub txtfromdt_LostFocus()
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub
