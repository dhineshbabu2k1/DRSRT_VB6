VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmsep 
   BackColor       =   &H00808080&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "SAI GROUP"
   ClientHeight    =   3720
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4590
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3720
   ScaleWidth      =   4590
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar PB 
      Height          =   255
      Left            =   1440
      TabIndex        =   22
      Top             =   2280
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton CMDACNO 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&ACNO"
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
      TabIndex        =   4
      Top             =   2640
      Width           =   975
   End
   Begin VB.Timer TM 
      Interval        =   1000
      Left            =   240
      Top             =   2520
   End
   Begin VB.TextBox txtdate 
      Height          =   285
      Left            =   2280
      TabIndex        =   21
      Text            =   "Text1"
      Top             =   3360
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtint 
      Height          =   285
      Left            =   0
      TabIndex        =   20
      Text            =   "txtint"
      Top             =   2160
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox Text6 
      Height          =   285
      Left            =   120
      TabIndex        =   19
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTPAY 
      Height          =   285
      Left            =   0
      TabIndex        =   18
      Text            =   "0"
      Top             =   1560
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTBAL 
      Height          =   285
      Left            =   -480
      TabIndex        =   17
      Text            =   "Text1"
      Top             =   960
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTREM 
      Height          =   285
      Left            =   -240
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   720
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox TXTMISS 
      Height          =   285
      Left            =   120
      TabIndex        =   15
      Text            =   "Text1"
      Top             =   360
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox Text4 
      Height          =   285
      Left            =   120
      TabIndex        =   14
      Text            =   "Text1"
      Top             =   240
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTTOT 
      Height          =   285
      Left            =   0
      TabIndex        =   13
      Text            =   "Text1"
      Top             =   1800
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTCURINT 
      Height          =   285
      Left            =   0
      TabIndex        =   12
      Text            =   "Text1"
      Top             =   1320
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTDAY 
      Height          =   285
      Left            =   -120
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTBUF 
      Height          =   285
      Left            =   120
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   600
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.ComboBox CBOTYPE 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmsep.frx":0000
      Left            =   1440
      List            =   "frmsep.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   360
      Width           =   2895
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&DATE"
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
      Left            =   720
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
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
      Height          =   495
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2640
      Width           =   1035
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   1440
      TabIndex        =   1
      Top             =   720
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
      Format          =   104660993
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   1440
      TabIndex        =   2
      Top             =   1320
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
      Format          =   104660993
      CurrentDate     =   41048
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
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
      Left            =   1440
      TabIndex        =   9
      Top             =   1920
      Width           =   1515
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "Type :"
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
      Height          =   240
      Left            =   720
      TabIndex        =   8
      Top             =   360
      Width           =   675
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "To Date :"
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
      Height          =   240
      Left            =   360
      TabIndex        =   7
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "From Date :"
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
      Height          =   240
      Left            =   120
      TabIndex        =   6
      Top             =   840
      Width           =   1215
   End
End
Attribute VB_Name = "frmsep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment

Private Sub CMDACNO_Click()
On Error Resume Next
Dim DEL As rdoResultset
Dim LPQ As rdoResultset
Set CMD = New Command
Dim INS As rdoResultset
CMD.ActiveConnection = de.cn
Dim rr10 As rdoResultset
Dim SL
Me.MousePointer = 11
PB.Visible = True
Dim SL1
Dim abc As rdoResultset
Dim INST As rdoResultset
Printer.PaperSize = vbPRPSA4
Printer.PaperSize = 123
TM.Enabled = True
If CBOTYPE.Text = "KAT LOAN A/C" Then

Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call MF
Set DEL = RCC.OpenResultset("DELETE FROM SEPER WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
'Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Value
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show

ElseIf CBOTYPE.Text = "KT LOAN A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call MF
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER  ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Value
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show

ElseIf CBOTYPE.Text = "DUEBY A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call dueby
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER ORDER BY slno"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Value
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show

ElseIf CBOTYPE.Text = "DUETO A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call dueto
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER  ORDER BY TYPE,ACNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Value
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show

ElseIf CBOTYPE.Text = "MI LOAN A/C - AREA WISE" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEP_AREA")
Call mi_area
'Dim DD As rdoResultset
'Set DD = RCC.OpenResultset("DELETE FROM SEP_AREA WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
'
Set rr10 = RCC.OpenResultset("SELECT * FROM SEP_AREA WHERE OB>0 OR PAY>0 ORDER BY ROOT,AREA")
SL = 1

PB.Value = 0

Do
PB.Value = PB.Value + 0.001
Set INS = RCC.OpenResultset("UPDATE SEP_AREA SET SLNO=" & SL & " WHERE ACNO=" & rr10("ACNO") & " and area='" & rr10("area") & "' and root='" & rr10("root") & "' ")
rr10.MoveNext
SL = SL + 1
Loop Until rr10.EOF
'Set LPQ = RCC.OpenResultset("DELETE FROM SEP_AREA WHERE ob=0 and pay=0 and bal=0 and rec=0")
'Set abc = RCC.OpenResultset("SELECT * FROM SEP_AREA ORDER BY SLNO")
'sl1 = 1
'Do
'Set INST = RCC.OpenResultset("update seper set sl1=" & sl1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
'sl1 = sl1 + 1
'abc.MoveNext
'Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEP_AREA where ob>0 or pay>0 ORDER BY SLno"
CMD.CommandType = adCmdText

Set repareami.DataSource = CMD.Execute
repareami.Sections(2).Controls(8).Caption = TXTTODT.Value
repareami.Sections(2).Controls(6).Caption = TXTFROMDT.Value
repareami.Sections(2).Controls(31).Caption = CBOTYPE.Text
repareami.Show

ElseIf CBOTYPE.Text = "MI LOAN A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call mi
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER  ORDER BY ACNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Value
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show
ElseIf CBOTYPE.Text = "MI INTEREST" Or CBOTYPE.Text = "KT INTEREST" Or CBOTYPE.Text = "DOCUMENT CHARGE" Or CBOTYPE.Text = "KAT INTEREST" Then
CMD.CommandText = "select * from daybook where PAR='" & CBOTYPE.Text & "' and dat>='" & TXTFROMDT.Value & "' and dat<='" & TXTTODT.Value & "' order by DAT"
CMD.CommandType = adCmdText

Set REPSEPERATE.DataSource = CMD.Execute
REPSEPERATE.Sections(2).Controls(10).Caption = TXTTODT.Value
REPSEPERATE.Sections(2).Controls(8).Caption = TXTFROMDT.Value
REPSEPERATE.Sections(2).Controls(21).Caption = CBOTYPE.Text
REPSEPERATE.Show

Else
CMD.CommandText = "select * from daybook where achead='" & CBOTYPE.Text & "' and dat>='" & TXTFROMDT.Value & "' and dat<='" & TXTTODT.Value & "' order by acno"
CMD.CommandType = adCmdText

Set repsep1.DataSource = CMD.Execute
repsep1.Sections(2).Controls("TOD").Caption = TXTTODT.Value
repsep1.Sections(2).Controls("FROMD").Caption = TXTFROMDT.Value
repsep1.Sections(2).Controls("NAME").Caption = CBOTYPE.Text
repsep1.Show
End If


Me.MousePointer = 1
PB.Visible = False
'Call rat
'TXTFROMDT.Value = "__-___-__"
'TXTTODT.Value = "__-___-__"


End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub cmdok_Click()
On Error Resume Next
Dim DEL As rdoResultset
Dim LPQ As rdoResultset
Set CMD = New Command
Dim INS As rdoResultset
CMD.ActiveConnection = de.cn
Dim rr10 As rdoResultset
Dim SL
Me.MousePointer = 11
PB.Visible = True
Dim SL1
Dim abc As rdoResultset
Dim INST As rdoResultset
Printer.PaperSize = vbPRPSA4
'Printer.PaperSize =124
TM.Enabled = True
If CBOTYPE.Text = "DF LOAN A/C" Then

Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call DF
Set DEL = RCC.OpenResultset("DELETE FROM SEPER WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
'Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("todt").Caption = TXTTODT.Value
REPSEP.Sections(2).Controls("fromdt").Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show

ElseIf CBOTYPE.Text = "MF LOAN A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call MF
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER  ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Value
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show

ElseIf CBOTYPE.Text = "DUEBY A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call dueby
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER ORDER BY slno"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Value
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show

ElseIf CBOTYPE.Text = "DUETO A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call dueto
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER  ORDER BY TYPE,ACNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Value
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show

ElseIf CBOTYPE.Text = "MI LOAN A/C - AREA WISE" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEP_AREA")
Call mi_area
'Dim DD As rdoResultset
'Set DD = RCC.OpenResultset("DELETE FROM SEP_AREA WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
'
Set rr10 = RCC.OpenResultset("SELECT * FROM SEP_AREA WHERE OB>0 OR PAY>0 ORDER BY ROOT,AREA")
SL = 1

PB.Value = 0

Do
PB.Value = PB.Value + 0.001
Set INS = RCC.OpenResultset("UPDATE SEP_AREA SET SLNO=" & SL & " WHERE ACNO=" & rr10("ACNO") & " and area='" & rr10("area") & "' and root='" & rr10("root") & "' ")
rr10.MoveNext
SL = SL + 1
Loop Until rr10.EOF
'Set LPQ = RCC.OpenResultset("DELETE FROM SEP_AREA WHERE ob=0 and pay=0 and bal=0 and rec=0")
'Set abc = RCC.OpenResultset("SELECT * FROM SEP_AREA ORDER BY SLNO")
'sl1 = 1
'Do
'Set INST = RCC.OpenResultset("update seper set sl1=" & sl1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
'sl1 = sl1 + 1
'abc.MoveNext
'Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEP_AREA where ob>0 or pay>0 ORDER BY SLno"
CMD.CommandType = adCmdText

Set repareami.DataSource = CMD.Execute
repareami.Sections(2).Controls(8).Caption = TXTTODT.Value
repareami.Sections(2).Controls(6).Caption = TXTFROMDT.Value
repareami.Sections(2).Controls(31).Caption = CBOTYPE.Text
repareami.Show

ElseIf CBOTYPE.Text = "MI LOAN A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call mi
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER  ORDER BY ACNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Value
REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show
ElseIf CBOTYPE.Text = "MI INTEREST" Or CBOTYPE.Text = "KT INTEREST" Or CBOTYPE.Text = "DOCUMENT CHARGE" Or CBOTYPE.Text = "KAT INTEREST" Then
CMD.CommandText = "select * from daybook where PAR='" & CBOTYPE.Text & "' and dat>='" & TXTFROMDT.Value & "' and dat<='" & TXTTODT.Value & "' order by DAT"
CMD.CommandType = adCmdText

Set REPSEPERATE.DataSource = CMD.Execute
REPSEPERATE.Sections(2).Controls(10).Caption = TXTTODT.Value
REPSEPERATE.Sections(2).Controls(8).Caption = TXTFROMDT.Value
REPSEPERATE.Sections(2).Controls(21).Caption = CBOTYPE.Text
REPSEPERATE.Show

Else
CMD.CommandText = "select * from daybook where achead='" & CBOTYPE.Text & "' and dat>='" & TXTFROMDT.Value & "' and dat<='" & TXTTODT.Value & "' order by DAT"
CMD.CommandType = adCmdText

Set repsep1.DataSource = CMD.Execute
repsep1.Sections(2).Controls("TOD").Caption = TXTTODT.Value
repsep1.Sections(2).Controls("FROMD").Caption = TXTFROMDT.Value
repsep1.Sections(2).Controls("NAME").Caption = CBOTYPE.Text
repsep1.Show
End If


Me.MousePointer = 1
PB.Visible = False
'Call rat
'TXTFROMDT.Value = "__-___-__"
'TXTTODT.Value = "__-___-__"

End Sub













Private Sub Form_Load()
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
txtdate.Text = Format(Now, "dd-mmm-yy")
'de.cn.open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook;", "RT", "KAT"
PB.Visible = False
TM.Enabled = False
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub


Private Sub Form_Unload(Cancel As Integer)
'de.cn.close
End Sub

Private Sub DF()
'On Error GoTo ERR
Dim ac As rdoResultset
Dim rr As rdoResultset
Dim pay, rec, BAL As Currency
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim P, r, b, O, s As Currency
Dim EE As rdoResultset
Dim AC1 As rdoResultset
Dim upd As rdoResultset
Dim DD As rdoResultset

Dim DT
'Set DD = RCC.OpenResultset("inseRT into daybook (achead,payment,receipt,sts) values('DF LOAN A/C',0,0,'D')")
'''Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE DAT>='" & txtFROMDT.VALUE & "' AND dat <='" & txtTODT.VALUE & "' and  ACHEAD='DF LOAN A/C' ORDER BY ACNO")
Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE ACHEAD='DF LOAN A/C' AND ACNO>0 ORDER BY ACNO")
SL = 1
PB.Value = 0

Do
PB.Value = PB.Value + 0.001
Set DD = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & ac("ACNO") & " AND TYPE='DF'")
Set INS = RCC.OpenResultset("INSERT INTO SEPER values (" & SL & ",0,0," & DD("acno") & ",'" & DD("type") & "','" & DD("Hname") & "','',0,0,0,0,0)")
ac.MoveNext
SL = SL + 1
Loop Until ac.EOF

Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM SEPER ORDER BY ACNO")
Do
Set AC1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='DF LOAN A/C'  and acno= " & ac("acno") & " AND TYPE='DF'")
Set EE = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='DF LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
Set upd = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='DF LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
If EE("PAY") > 0 Then
P = EE("pay")
Else
P = 0
End If
If upd("REC") > 0 Then
 r = upd("REC")
 Else
 r = 0
 End If
 
 'B = bal + P
 'o = B - R
'DT = Format(AC1("dat"), "dd-mmm-yy")

''Set INS = RCC.OpenResultset("INSERT INTO SEPER values (" & sl & "," & AC1("lno") & "," & AC1("billno") & "," & AC1("acno") & ",'" & AC1("type") & "','" & AC1("name") & "','',0," & P & "," & R & ",0,'" & DT & "')")
'Set INS = RCC.OpenResultset("UPDATE SEPER SET LNO=" & AC1("lno") & ",BILLNO=" & AC1("billno") & ",PAY=" & P & ",REC=" & R & " WHERE ACNO=" & ac("ACNO") & " AND TYPE='DF'")
Set INS = RCC.OpenResultset("UPDATE SEPER SET LNO=0,BILLNO=0,PAY=" & P & ",REC=" & r & " WHERE ACNO=" & ac("ACNO") & " AND TYPE='DF'")
SL = SL + 1
pay = 0
rec = 0
BAL = 0
P = 0
r = 0
b = 0
O = 0
DT = ""
ac.MoveNext
Loop Until ac.EOF
Call RAT1


Exit Sub

ERR:
If ERR.Number = 40009 Then
Call RAT1
ElseIf ERR.Number = 380 Then
PB.Value = 0
End If



End Sub
Private Sub RAT1()
'On Error GoTo err
Dim ac As rdoResultset
Dim rr As rdoResultset
Dim pay, rec, BAL As Currency
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim P, r, b, O, s As Currency
Dim upd As rdoResultset
Dim DT
Dim DEL As rdoResultset
Dim DD As rdoResultset
Dim ob, CB
Dim rrr As rdoResultset
Dim SSS As rdoResultset

Set ac = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY ACNO", rdOpenDynamic)
ac.MoveFirst
Dim DTT  As Date
Dim RA
DTT = TXTFROMDT.Value
RA = Format(DTT - 5, "DD-MMM-YY")
SL = 1

PB.Value = 0

Do

PB.Value = PB.Value + 0.001
Set DD = RCC.OpenResultset("INSERT INTO DAYBOOK(ACNO,ACHEAD,RECEIPT,PAYMENT,STS,DAT) VALUES(" & ac("ACNO") & ",'DF LOAN A/C',0,0,'D','" & RA & "')")
Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='DF LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & ac("ACNO"))
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE ACHEAD='DF LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & ac("ACNO"))
pay = rr("PAY")
rec = RR1("REC")
BAL = pay - rec
'OB = bal + ac("PAY")
'cb = OB - ac("REC")
ob = Val(BAL)

CB = (BAL + ac("PAY")) - ac("REC")

Set upd = RCC.OpenResultset("UPDATE SEPER SET OB=" & BAL & ",BAL=" & CB & " WHERE ACNO=" & ac("ACNO") & " AND TYPE='" & ac("TYPE") & "'")
ac.MoveNext
Loop Until ac.EOF
Set DEL = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE STS='D'")
ERR:
If ERR.Number = 380 Then
PB.Value = 0
 End If
 
End Sub

Private Sub MF()
On Error GoTo ERR
Dim ac As rdoResultset
Dim rr As rdoResultset
Dim pay, rec, BAL As Currency
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim P, r, b, O, s As Currency
Dim EE As rdoResultset
Dim AC1 As rdoResultset
Dim upd As rdoResultset
Dim DD As rdoResultset

Dim DT
'Set DD = RCC.OpenResultset("inseRT into daybook (achead,payment,receipt,sts) values('MF LOAN A/C',0,0,'D')")
'''Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE DAT>='" & txtFROMDT.VALUE & "' AND dat <='" & txtTODT.VALUE & "' and  ACHEAD='KAT LOAN A/C' ORDER BY ACNO")
Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE ACHEAD='MF LOAN A/C' AND ACNO>0 ORDER BY ACNO")
SL = 1
PB.Value = 0

Do


PB.Value = PB.Value + 0.001
Set DD = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & ac("ACNO") & " AND TYPE='MF'")
Set INS = RCC.OpenResultset("INSERT INTO SEPER values (" & SL & ",0,0," & DD("acno") & ",'" & DD("type") & "','" & DD("Hname") & "','',0,0,0,0,0)")
ac.MoveNext
SL = SL + 1
Loop Until ac.EOF

Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM SEPER ORDER BY ACNO")
Do
Set AC1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MF LOAN A/C'  and acno= " & ac("ACNO"))
Set EE = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MF LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
Set upd = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MF LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
If EE("PAY") > 0 Then
P = EE("pay")
Else
P = 0
End If
If upd("REC") > 0 Then
 r = upd("REC")
 Else
 r = 0
 End If
 
 'B = bal + P
 'o = B - R
'DT = Format(AC1("dat"), "dd-mmm-yy")

''Set INS = RCC.OpenResultset("INSERT INTO SEPER values (" & sl & "," & AC1("lno") & "," & AC1("billno") & "," & AC1("acno") & ",'" & AC1("type") & "','" & AC1("name") & "','',0," & P & "," & R & ",0,'" & DT & "')")
'Set INS = RCC.OpenResultset("UPDATE SEPER SET LNO=" & AC1("lno") & ",BILLNO=" & AC1("billno") & ",PAY=" & P & ",REC=" & R & " WHERE ACNO=" & ac("ACNO") & " AND TYPE='KAT'")
Set INS = RCC.OpenResultset("UPDATE SEPER SET LNO=0,BILLNO=0,PAY=" & P & ",REC=" & r & " WHERE ACNO=" & ac("ACNO") & " AND TYPE='MF'")
SL = SL + 1
pay = 0
rec = 0
BAL = 0
P = 0
r = 0
b = 0
O = 0
DT = ""
ac.MoveNext
Loop Until ac.EOF
Call RT1
Exit Sub
ERR:
If ERR.Number = 40009 Then
Call RT1
End If

End Sub
Private Sub RT1()
Dim ac As rdoResultset
Dim rr As rdoResultset
Dim pay, rec, BAL As Currency
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim P, r, b, O, s As Currency
Dim upd As rdoResultset
Dim DT
Dim DEL As rdoResultset
Dim DD As rdoResultset
Dim ob, CB
Dim rrr As rdoResultset
Dim SSS As rdoResultset

Set ac = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY ACNO", rdOpenDynamic)
ac.MoveFirst
Dim DTT  As Date
Dim RA
DTT = TXTFROMDT.Value
RA = Format(DTT - 5, "DD-MMM-YY")
SL = 1
PB.Value = 0


Do

PB.Value = PB.Value + 0.001
Set DD = RCC.OpenResultset("INSERT INTO DAYBOOK(ACNO,ACHEAD,RECEIPT,PAYMENT,STS,DAT) VALUES(" & ac("ACNO") & ",'MF LOAN A/C',0,0,'D','" & RA & "')")
Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='MF LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & ac("ACNO"))
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE ACHEAD='MF LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & ac("ACNO"))
pay = rr("PAY")
rec = RR1("REC")
BAL = pay - rec
'OB = bal + ac("PAY")
'cb = OB - ac("REC")
ob = Val(BAL)

CB = (BAL + ac("PAY")) - ac("REC")

Set upd = RCC.OpenResultset("UPDATE SEPER SET OB=" & BAL & ",BAL=" & CB & " WHERE ACNO=" & ac("ACNO") & " AND TYPE='" & ac("TYPE") & "'")
ac.MoveNext
Loop Until ac.EOF
Set DEL = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE STS='D'")

End Sub

Private Sub dueby()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim RR7 As rdoResultset
Dim rr8 As rdoResultset
Dim pay, rec
Dim INS As rdoResultset
Dim SL
Dim DET As rdoResultset
Dim b, P, r
Dim ob, CB
Dim pa, RA
Set rr = RCC.OpenResultset("SELECT DISTINCT TYPE,ACNO FROM DUEB ORDER BY TYPE,ACNO")
SL = 1
PB.Value = 0

Do

PB.Value = PB.Value + 0.001
Set DET = RCC.OpenResultset("SELECT * FROM DUEB WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "'")
Set RR1 = RCC.OpenResultset("SELECT SUM(PAY) AS PAY FROM DUEB WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & DET("TYPE") & "' AND DAT<'" & TXTFROMDT.Value & "'")
Set RR2 = RCC.OpenResultset("SELECT SUM(REC) AS REC FROM DUEB WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & DET("TYPE") & "' AND DAT<'" & TXTFROMDT.Value & "'")
If RR1("PAY") > 0 Then
P = RR1("PAY")
Else
P = 0
End If

If RR2("REC") > 0 Then
r = RR2("REC")
Else
r = 0
End If
ob = r - P


Set RR5 = RCC.OpenResultset("SELECT SUM(PAY) AS PAY FROM DUEB WHERE ACNO=" & rr("ACNO") & " AND DAT>='" & TXTFROMDT.Value & "' AND TYPE='" & DET("TYPE") & "' AND DAT<='" & TXTTODT.Value & "'")
Set RR6 = RCC.OpenResultset("SELECT SUM(REC) AS REC FROM DUEB WHERE ACNO=" & rr("ACNO") & " AND DAT>='" & TXTFROMDT.Value & "' AND TYPE='" & DET("TYPE") & "' AND DAT<='" & TXTTODT.Value & "'")
If RR5("PAY") > 0 Then
pay = RR5("PAY")
Else
pay = 0
End If

If RR6("REC") > 0 Then
rec = RR6("REC")
Else
rec = 0
End If
CB = (ob + rec) - pay
Set INS = RCC.OpenResultset("INSERT INTO SEPer values (" & SL & ",0 ,0," & rr("acno") & ",'" & DET("type") & "','" & DET("name") & "',''," & ob & "," & pay & "," & rec & "," & CB & ",'')")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF

End Sub
Private Sub dueto()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim RR7 As rdoResultset
Dim rr8 As rdoResultset
Dim pay, rec
Dim INS As rdoResultset
Dim SL
Dim DET As rdoResultset
Dim b, P, r
Dim ob, CB
Dim pa, RA
Dim DELT As rdoResultset
Dim rr9 As rdoResultset
'Set RR9 = RCC.OpenResultset("SELECT * FROM DUET", rdOpenDynamic)
Dim acn, TYP

Set rr = RCC.OpenResultset("SELECT DISTINCT TYPE,ACNO FROM DUET where acno>0 ORDER BY TYPE,ACNO")
acn = Val(rr("acno"))
TYP = rr("type")

SL = 1
PB.Value = 0

Do

PB.Value = PB.Value + 0.001
Set DET = RCC.OpenResultset("SELECT * FROM DUET WHERE ACNO=" & Val(rr("ACNO")) & " AND TYPE='" & rr("TYPE") & "'")
Set RR1 = RCC.OpenResultset("SELECT SUM(PAY) AS PAY FROM DUET WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & DET("TYPE") & "' AND DAT<'" & TXTFROMDT.Value & "'")
Set RR2 = RCC.OpenResultset("SELECT SUM(REC) AS REC FROM DUET WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & DET("TYPE") & "' AND DAT<'" & TXTFROMDT.Value & "'")
If RR1("PAY") > 0 Then
P = RR1("PAY")
Else
P = 0
End If

If RR2("REC") > 0 Then
r = RR2("REC")
Else
r = 0
End If
ob = P - r


Set RR5 = RCC.OpenResultset("SELECT SUM(PAY) AS PAY FROM DUET WHERE ACNO=" & rr("ACNO") & " AND DAT>='" & TXTFROMDT.Value & "' AND TYPE='" & DET("TYPE") & "' AND DAT<='" & TXTTODT.Value & "'")
Set RR6 = RCC.OpenResultset("SELECT SUM(REC) AS REC FROM DUET WHERE ACNO=" & rr("ACNO") & " AND DAT>='" & TXTFROMDT.Value & "' AND TYPE='" & DET("TYPE") & "' AND DAT<='" & TXTTODT.Value & "'")
If RR5("PAY") > 0 Then
pay = RR5("PAY")
Else
pay = 0
End If

If RR6("REC") > 0 Then
rec = RR6("REC")
Else
rec = 0
End If
CB = (ob + pay) - rec
Set INS = RCC.OpenResultset("INSERT INTO SEPer values (" & SL & ",0 ,0," & rr("acno") & ",'" & DET("type") & "','" & DET("name") & "',''," & ob & "," & pay & "," & rec & "," & CB & ",'')")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub mi()
On Error GoTo ERR
Dim ac As rdoResultset
Dim rr As rdoResultset
Dim pay, rec, BAL As Currency
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim P, r, b, O, s As Currency
Dim EE As rdoResultset
Dim AC1 As rdoResultset
Dim upd As rdoResultset
Dim DD As rdoResultset

Dim DT
'Set DD = RCC.OpenResultset("inseRT into daybook (achead,payment,receipt,sts) values('MI LOAN A/C',0,0,'D')")
'''Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE DAT>='" & txtFROMDT.VALUE & "' AND dat <='" & txtTODT.VALUE & "' and  ACHEAD='KAT LOAN A/C' ORDER BY ACNO")
Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND ACNO>0 ORDER BY ACNO")
SL = 1
PB.Value = 0
Do


PB.Value = PB.Value + 0.001
Set DD = RCC.OpenResultset("SELECT * FROM FINANCE WHERE ACNO=" & ac("ACNO"))
Set INS = RCC.OpenResultset("INSERT INTO SEPER values (" & SL & ",0,0," & DD("acno") & ",'MI','" & DD("name") & "','',0,0,0,0,0)")
ac.MoveNext
SL = SL + 1
Loop Until ac.EOF

Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM SEPER ORDER BY ACNO")
Do
Set AC1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MI LOAN A/C'  and acno= " & ac("ACNO"))
Set EE = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MI LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
Set upd = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MI LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
If EE("PAY") > 0 Then
P = EE("pay")
Else
P = 0
End If
If upd("REC") > 0 Then
 r = upd("REC")
 Else
 r = 0
 End If
 Set INS = RCC.OpenResultset("UPDATE SEPER SET LNO=0,BILLNO=0,PAY=" & P & ",REC=" & r & " WHERE ACNO=" & ac("ACNO") & " AND TYPE='MI'")
SL = SL + 1
pay = 0
rec = 0
BAL = 0
P = 0
r = 0
b = 0
O = 0
DT = ""
ac.MoveNext
Loop Until ac.EOF
Call MI1
Exit Sub
ERR:
If ERR.Number = 40009 Then
Call MI1
End If

End Sub
Private Sub MI1()
Dim ac As rdoResultset
Dim rr As rdoResultset
Dim pay, rec, BAL As Currency
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim P, r, b, O, s As Currency
Dim upd As rdoResultset
Dim DT
Dim DEL As rdoResultset
Dim DD As rdoResultset
Dim ob, CB
Dim rrr As rdoResultset
Dim SSS As rdoResultset

Set ac = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY ACNO", rdOpenDynamic)
ac.MoveFirst
Dim DTT  As Date
Dim RA
DTT = TXTFROMDT.Value
RA = Format(DTT - 5, "DD-MMM-YY")
SL = 1
PB.Value = 0
Do

PB.Value = PB.Value + 0.001
Set DD = RCC.OpenResultset("INSERT INTO DAYBOOK(ACNO,ACHEAD,RECEIPT,PAYMENT,STS,DAT) VALUES(" & ac("ACNO") & ",'MI LOAN A/C',0,0,'D','" & RA & "')")
Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & ac("ACNO"))
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & ac("ACNO"))
If rr("PAY") > 0 Then
pay = rr("PAY")
Else
pay = 0
End If
If RR1("REC") > 0 Then
rec = RR1("REC")
Else
rec = 0
End If

BAL = pay - rec
'OB = bal + ac("PAY")
'cb = OB - ac("REC")
ob = Val(BAL)

CB = (ob + ac("PAY")) - ac("REC")

Set upd = RCC.OpenResultset("UPDATE SEPER SET OB=" & BAL & ",BAL=" & CB & " WHERE ACNO=" & ac("ACNO") & " AND TYPE='" & ac("TYPE") & "'")
ac.MoveNext
Loop Until ac.EOF
Set DEL = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE STS='D'")

End Sub

Private Sub mi_area1()
Dim ac As rdoResultset
Dim rr As rdoResultset
Dim pay, rec, BAL As Currency
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim P, r, b, O, s As Currency
Dim upd As rdoResultset
Dim DT
Dim DEL As rdoResultset
Dim DD As rdoResultset
Dim ob, CB
Dim rrr As rdoResultset
Dim SSS As rdoResultset

Set ac = RCC.OpenResultset("SELECT * FROM SEP_area ORDER BY ACNO", rdOpenDynamic)
ac.MoveFirst
Dim DTT  As Date
Dim RA
DTT = TXTFROMDT.Value
RA = Format(DTT - 5, "DD-MMM-YY")
SL = 1
PB.Value = 0
Set DD = RCC.OpenResultset("INSERT INTO DAYBOOK(ACNO,ACHEAD,RECEIPT,PAYMENT,STS,DAT) VALUES(" & ac("ACNO") & ",'MI LOAN A/C',0,0,'D','" & RA & "')")

Do
PB.Value = PB.Value + 0.001
Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & ac("ACNO"))
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & ac("ACNO"))
If rr("PAY") > 0 Then
pay = rr("PAY")
Else
pay = 0
End If
If RR1("REC") > 0 Then
rec = RR1("REC")
Else
rec = 0
End If

BAL = pay - rec
'OB = bal + ac("PAY")
'cb = OB - ac("REC")
ob = Val(BAL)

CB = (ob + ac("PAY")) - ac("REC")

Set upd = RCC.OpenResultset("UPDATE SEP_area SET OB=" & BAL & ",BAL=" & CB & " WHERE ACNO=" & ac("ACNO") & " AND TYPE='" & ac("TYPE") & "'")
ac.MoveNext
Loop Until ac.EOF
Call MICAL
Set DEL = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE STS='D'")

End Sub
Private Sub MICAL()
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim BAL, A, b, C
Dim INS As rdoResultset
Dim P, q, r, s, T, u, ACIN, V
Dim ii As rdoResultset
Dim MD, k
Dim ww
Dim ABCDE As rdoResultset
Dim EFG As rdoResultset
Dim aq As Integer
Dim ADT As rdoResultset
Dim DATT
Dim UQY, TS
Set rr = RCC.OpenResultset("SELECT * FROM SEP_AREA WHERE BAL>0 order by acno", rdOpenDynamic)
rr.MoveFirst
'pb.Value = 0
b = 0
Do

'PB.Value = PB.Value + 0.001


Set RR1 = RCC.OpenResultset("SELECT * FROM FINMAIN WHERE ACNO=" & rr("ACNO") & " AND STS='C'")
Set ABCDE = RCC.OpenResultset("SELECT SUM(BUF) AS BUF FROM FINMAIN WHERE ACNO=" & rr("ACNO") & " AND STS='C'")
Set EFG = RCC.OpenResultset("SELECT SUM(INT) AS INT FROM FINMAIN WHERE ACNO=" & rr("ACNO") & " AND STS='C'")
Set ii = RCC.OpenResultset("SELECT INT FROM FINANCE WHERE ACNO=" & rr("ACNO"))
BAL = RR1("NETBAL")
A = rr("bal")
ACIN = ii("INT")
If Val(ABCDE("BUF")) > 0 Then
UQY = Val(ABCDE("BUF"))
Else
UQY = 0
End If
If Val(EFG("INT")) > 0 Then
TS = EFG("INT")
Else
TS = 0
End If

b = UQY + TS


If Val(b) > 0 Then
P = 12
q = 100
r = 30
s = P * q * r
T = 12 * ACIN
ww = T / s
V = A * ww * 30
k = Round(V)
End If
If Val(k) > 0 Then
u = b / k
Else
u = 0
End If
aq = Round(u)

Set INS = RCC.OpenResultset("UPDATE SEP_AREA SET LASTDT='" & DATT & "', LNO=" & Val(b) & " ,BILLNO=" & Round(aq) & " WHERE ACNO=" & rr("ACNO"))

rr.MoveNext
'aq = 0
'U = 0
'K = 0
'V = 0
'b = 0
'a = 0
'ACIN = 0
'bal = 0

Loop Until rr.EOF
Call abc


End Sub
Private Sub abc()
On Error Resume Next
Dim ADT As rdoResultset
Dim uuv As rdoResultset
Dim rr As rdoResultset
Dim DT

Set rr = RCC.OpenResultset("select * from sep_Area where bal>0 order by acno")
Do
Set ADT = RCC.OpenResultset("SELECT MAX(REPDT) AS REPDT FROM FINMAIN WHERE ACNO=" & rr("ACNO"))
DT = Format(ADT("repdt"), "dd-mmm-yy")

Set uuv = RCC.OpenResultset("UPDATE SEP_AREA SET LASTDT='" & DT & "' WHERE ACNO=" & rr("ACNO"))
rr.MoveNext
Loop Until rr.EOF



End Sub
Private Sub mi_area()
On Error GoTo ERR

Dim ac As rdoResultset
Dim rr As rdoResultset
Dim pay, rec, BAL As Currency
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim P, r, b, O, s As Currency
Dim EE As rdoResultset
Dim AC1 As rdoResultset
Dim upd As rdoResultset
Dim DD As rdoResultset
Dim actamt, root, AREA, GRNAME, PHNO
Dim DT
Dim regg, makee
'Set DD = RCC.OpenResultset("inseRT into daybook (achead,payment,receipt,sts) values('MI LOAN A/C',0,0,'D')")
'''Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE DAT>='" & txtFROMDT.VALUE & "' AND dat <='" & txtTODT.VALUE & "' and  ACHEAD='KAT LOAN A/C' ORDER BY ACNO")
Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND ACNO>0 ORDER BY ACNO")
SL = 1
PB.Value = 0

Do

PB.Value = PB.Value + 0.001
Set DD = RCC.OpenResultset("SELECT * FROM FINANCE WHERE ACNO=" & ac("ACNO"))
actamt = DD("amt")
root = DD("root")
AREA = DD("area")
regg = DD("reg")
makee = DD("make")
GRNAME = DD("GRNAME")
PHNO = DD("PH")

Set INS = RCC.OpenResultset("INSERT INTO SEP_area values (" & SL & ",0,0," & DD("acno") & ",'MI','" & DD("name") & "','',0,0,0,0,0," & actamt & ",'" & root & "','" & AREA & "','" & regg & "','" & makee & "','" & GRNAME & "','" & PHNO & "','','')")
ac.MoveNext
SL = SL + 1
Loop Until ac.EOF

Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM SEP_AREA ORDER BY ACNO")
Do
Set AC1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MI LOAN A/C'  and acno= " & ac("ACNO"))
Set EE = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MI LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
Set upd = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MI LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
If EE("PAY") > 0 Then
P = EE("pay")
Else
P = 0
End If
If upd("REC") > 0 Then
 r = upd("REC")
 Else
 r = 0
 End If
 Set INS = RCC.OpenResultset("UPDATE SEP_area SET LNO=0,BILLNO=0,PAY=" & P & ",REC=" & r & " WHERE ACNO=" & ac("ACNO") & " AND TYPE='MI'")
SL = SL + 1
pay = 0
rec = 0
BAL = 0
P = 0
r = 0
b = 0
O = 0
DT = ""
ac.MoveNext
Loop Until ac.EOF
Call mi_area1
Exit Sub
ERR:
If ERR.Number = 40009 Then
Call mi_area1
End If

End Sub

Private Sub ProgressBar1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub Timer1_Timer()
End Sub

