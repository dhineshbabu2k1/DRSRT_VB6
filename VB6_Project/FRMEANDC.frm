VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMEANDC 
   BackColor       =   &H00C0C0C0&
   Caption         =   "E AND C A/C"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1920
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2160
      Width           =   975
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3240
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2160
      Width           =   975
   End
   Begin VB.Timer time 
      Interval        =   100
      Left            =   960
      Top             =   2160
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   2040
      TabIndex        =   6
      Top             =   480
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
      Format          =   60358657
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   2040
      TabIndex        =   1
      Top             =   1080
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
      Format          =   60358657
      CurrentDate     =   41048
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "To Date :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   600
      TabIndex        =   5
      Top             =   1200
      Width           =   1005
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "From Date :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   480
      TabIndex        =   4
      Top             =   480
      Width           =   1305
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "dd-mmm-yy format"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   2160
      TabIndex        =   3
      Top             =   1680
      Width           =   1515
   End
End
Attribute VB_Name = "FRMEANDC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Error Resume Next
Call MDL.rdoconn
Dim rr As rdoResultset
'Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='E AND C A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND BOOKMARK<>'INT PAID'")
'CMD.CommandText = "SELECT DISTINCT BOOKMARK,NVL(sum(PAYMENT),0) as AMOUNT FROM DAYBOOK WHERE ACHEAD='E AND C A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "'  AND BOOKMARK<>'INT PAID' GROUP BY BOOKMARK"
Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='E AND C A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "'")
CMD.CommandText = "SELECT DISTINCT BOOKMARK,NVL(sum(PAYMENT),0) as AMOUNT FROM DAYBOOK WHERE ACHEAD='E AND C A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "'  GROUP BY BOOKMARK ORDER BY BOOKMARK"
Set REPEANDC.DataSource = CMD.Execute
REPEANDC.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
REPEANDC.Sections(2).Controls("TODATE").Caption = TXTTODT.Value
REPEANDC.Show
REPEANDC.Sections(5).Controls("TOTAMT").Caption = Val(rr("PAY"))

End Sub

Private Sub Form_Load()
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub

