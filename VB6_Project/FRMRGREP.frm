VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMRGREP 
   BackColor       =   &H00C0FFC0&
   Caption         =   "REPORT"
   ClientHeight    =   2730
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5070
   LinkTopic       =   "Form1"
   ScaleHeight     =   2730
   ScaleWidth      =   5070
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00C0FFFF&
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
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1920
      Width           =   1095
   End
   Begin VB.CommandButton CMDREP 
      BackColor       =   &H00C0FFFF&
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
      TabIndex        =   2
      Top             =   1920
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   1680
      TabIndex        =   0
      Top             =   720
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
      Format          =   99221505
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   1680
      TabIndex        =   1
      Top             =   1320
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
      Format          =   99221505
      CurrentDate     =   41048
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "TO :"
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
      Height          =   495
      Left            =   960
      TabIndex        =   6
      Top             =   1320
      Width           =   735
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "FROM :"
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
      Height          =   495
      Left            =   480
      TabIndex        =   5
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "RED AND GREEN REPORT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   480
      TabIndex        =   4
      Top             =   120
      Width           =   3825
   End
End
Attribute VB_Name = "FRMRGREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me
End Sub
Private Sub cmdrep_Click()
On Local Error Resume Next
CMD.ActiveConnection = de.cn
'CMD.CommandText = "select ROWNUM,SLNO,TYPE,ACNO,NAME,REG,CHNO,CLSDT,sts,UPDT,USR from (select * from CLSAC WHERE CLSDT>='" & TXTFROMDT.Value & "' AND CLSDT<='" & TXTTODT.Value & "'  order by STS,CLSDT,TYPE,ACNO)"
CMD.CommandText = "select ROWNUM,CLSDT,TYPE,ACNO,REG,CHNO,HAREA,sts,UPDT,USR,HNAME FROM (select A.CLSDT,A.TYPE,A.ACNO,B.HNAME,B.HAREA,B.CHNO,B.REG,A.sts,A.UPDT,A.USR from CLSAC A,NEWENTRY B WHERE A.ACNO=B.ACNO AND A.TYPE=B.TYPE AND CLSDT>='" & TXTFROMDT.Value & "' AND CLSDT<='" & TXTTODT.Value & "' order by A.CLSDT,A.TYPE,A.ACNO)"

CMD.CommandType = adCmdText
Set RPTRG.DataSource = CMD.Execute
RPTRG.Sections(2).Controls("LBLHD").Caption = "RED GREEN REPORT"
RPTRG.Sections(2).Controls("LBLFROM").Caption = TXTFROMDT.Value
RPTRG.Sections(2).Controls("LBLTO").Caption = TXTTODT.Value
RPTRG.Show

End Sub
Private Sub Form_Load()
On Local Error Resume Next
Call MDL.rdoconn
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub

Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub




