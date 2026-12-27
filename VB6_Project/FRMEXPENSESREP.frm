VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMEXPENSESREP 
   BackColor       =   &H00C0C0C0&
   Caption         =   "RF"
   ClientHeight    =   4605
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6675
   LinkTopic       =   "Form2"
   ScaleHeight     =   4605
   ScaleWidth      =   6675
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox TXTEXTYPE 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      ItemData        =   "FRMEXPENSESREP.frx":0000
      Left            =   2880
      List            =   "FRMEXPENSESREP.frx":003D
      TabIndex        =   0
      Top             =   960
      Width           =   3615
   End
   Begin VB.CommandButton CMDEXIT 
      Caption         =   "EXIT"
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
      Left            =   3120
      TabIndex        =   4
      Top             =   3840
      Width           =   1335
   End
   Begin VB.CommandButton CMDOK 
      Caption         =   "OK"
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
      Left            =   1200
      TabIndex        =   3
      Top             =   3840
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   2880
      TabIndex        =   1
      Top             =   1800
      Width           =   2295
      _ExtentX        =   4048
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
      Format          =   106692609
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   2880
      TabIndex        =   2
      Top             =   2760
      Width           =   2295
      _ExtentX        =   4048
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
      Format          =   78774273
      CurrentDate     =   41048
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "TO DATE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   8
      Top             =   2880
      Width           =   1695
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "FROM DATE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   7
      Top             =   1920
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "EXPENSES TYPE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   6
      Top             =   960
      Width           =   2295
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "EXPENSES REPORT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1680
      TabIndex        =   5
      Top             =   240
      Width           =   3735
   End
End
Attribute VB_Name = "FRMEXPENSESREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Error Resume Next
If TXTEXTYPE.Text = "ALL" Then
CMD.CommandText = "SELECT * FROM daybook WHERE dat>='" & TXTFROMDT.Value & "' AND dat<='" & TXTTODT.Value & "' and achead='E AND C A/C' ORDER BY dat"
'CMD.CommandText = "SELECT * FROM daybook WHERE dat>='" & TXTFROMDT.VALUE & "' AND dat<='" & TXTTODT.VALUE & "' ORDER BY dat"
Else
CMD.CommandText = "SELECT * FROM daybook WHERE bookmark='" & TXTEXTYPE.Text & "' AND dat>='" & TXTFROMDT.Value & "' AND dat<='" & TXTTODT.Value & "' "
End If
'CMD.ActiveConnection = DE.CN
Set FRMREPEXP.DataSource = CMD.Execute
FRMREPEXP.Sections(2).Controls("ACTYPE").Caption = TXTEXTYPE.Text
FRMREPEXP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
FRMREPEXP.Sections(2).Controls("TODT").Caption = TXTTODT.Value

FRMREPEXP.Show

End Sub

Private Sub Form_Load()
On Error Resume Next
Dim rr As rdoResultset
Call MDL.rdoconn
'Set RR = RCC.OpenResultset("SELECT DISTINCT bookmark FROM daybook where achead='E AND C A/C' ORDER BY bookmark")
'TXTEXTYPE.CLEAR
TXTEXTYPE.AddItem "ALL"
'Do
'TXTEXTYPE.AddItem RR("bookmark")
'RR.MoveNext
'Loop Until RR.EOF
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub

