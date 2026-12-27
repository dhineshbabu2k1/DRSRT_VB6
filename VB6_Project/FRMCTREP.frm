VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMCTREP 
   BackColor       =   &H00FFC0FF&
   Caption         =   "COIN TRANSFER REPORT"
   ClientHeight    =   2475
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3795
   LinkTopic       =   "Form1"
   ScaleHeight     =   2475
   ScaleWidth      =   3795
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox TXTCOIN 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      ItemData        =   "FRMCTREP.frx":0000
      Left            =   1320
      List            =   "FRMCTREP.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1200
      Width           =   2295
   End
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00FFC0C0&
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
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1800
      Width           =   1095
   End
   Begin VB.CommandButton CMDREP 
      BackColor       =   &H00FFC0C0&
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
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1800
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker TXTDT 
      Height          =   495
      Left            =   1320
      TabIndex        =   0
      Top             =   600
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   873
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   104464385
      CurrentDate     =   41048
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Coin :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   360
      TabIndex        =   6
      Top             =   1200
      Width           =   855
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   360
      TabIndex        =   5
      Top             =   600
      Width           =   885
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "COIN REPORT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Left            =   240
      TabIndex        =   4
      Top             =   0
      Width           =   2580
   End
End
Attribute VB_Name = "FRMCTREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub cmdrep_Click()
On Local Error Resume Next

'''CMD11.ActiveConnection = de.cn
If TXTCOIN.Text = "Transfer" Then
CMD.CommandText = "SELECT * FROM COINDET WHERE DT='" & TXTDT.Value & "' AND TYP='TRNSFR' AND TRNSC='Payment' order by TIM"
Else
CMD.CommandText = "SELECT * FROM COINDET WHERE DT='" & TXTDT.Value & "' AND TYP<>'TRNSFR' AND TRNSC='" & TXTCOIN.Text & "' order by TIM"
End If
CMD.CommandType = adCmdText

'''CMD11.CommandType = adCmdText
Set RPTCT.DataSource = CMD.Execute
RPTCT.Sections(2).Controls("LBLHD").Caption = "Coin " & TXTCOIN.Text
RPTCT.Sections(2).Controls("LBLF").Caption = TXTDT.Value
RPTCT.Show

End Sub

Private Sub Form_Load()
On Local Error Resume Next
MDL.rdoconn
TXTDT.Value = Format(Now, "DD-MMM-YY")
TXTCOIN.Text = "Transfer"
End Sub

