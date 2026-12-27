VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMCOLLECTION 
   BackColor       =   &H00E0E0E0&
   Caption         =   "REPORT"
   ClientHeight    =   3870
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5310
   LinkTopic       =   "Form1"
   ScaleHeight     =   3870
   ScaleWidth      =   5310
   StartUpPosition =   3  'Windows Default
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
      Left            =   3000
      TabIndex        =   15
      Top             =   2640
      Width           =   1035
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
      ItemData        =   "FRMCOLLECTION.frx":0000
      Left            =   1920
      List            =   "FRMCOLLECTION.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   360
      Width           =   2295
   End
   Begin VB.TextBox TXTBUF 
      Height          =   285
      Left            =   600
      TabIndex        =   13
      Text            =   "Text1"
      Top             =   600
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTDAY 
      Height          =   285
      Left            =   360
      TabIndex        =   12
      Text            =   "Text1"
      Top             =   840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTCURINT 
      Height          =   285
      Left            =   480
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   1320
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTTOT 
      Height          =   285
      Left            =   480
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   1800
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox Text4 
      Height          =   285
      Left            =   600
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   240
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTMISS 
      Height          =   285
      Left            =   600
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   360
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTREM 
      Height          =   285
      Left            =   240
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   720
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox TXTBAL 
      Height          =   285
      Left            =   0
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   960
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTPAY 
      Height          =   285
      Left            =   480
      TabIndex        =   5
      Text            =   "0"
      Top             =   1560
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox Text6 
      Height          =   285
      Left            =   600
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtint 
      Height          =   285
      Left            =   480
      TabIndex        =   3
      Text            =   "txtint"
      Top             =   2160
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtdate 
      Height          =   285
      Left            =   2880
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   3840
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Timer TM 
      Interval        =   1000
      Left            =   720
      Top             =   2520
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
      Left            =   1680
      TabIndex        =   0
      Top             =   2640
      Width           =   975
   End
   Begin MSMask.MaskEdBox txtfromdt 
      Height          =   375
      Left            =   1920
      TabIndex        =   16
      Top             =   840
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      BackColor       =   16777215
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##-&&&-##"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txttodt 
      Height          =   375
      Left            =   1920
      TabIndex        =   17
      Top             =   1440
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      BackColor       =   16777215
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##-&&&-##"
      PromptChar      =   "_"
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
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
      Height          =   240
      Left            =   600
      TabIndex        =   1
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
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
      Height          =   240
      Left            =   840
      TabIndex        =   20
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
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
      Height          =   240
      Left            =   1200
      TabIndex        =   19
      Top             =   360
      Width           =   675
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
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
      Left            =   1920
      TabIndex        =   18
      Top             =   1920
      Width           =   1515
   End
End
Attribute VB_Name = "FRMCOLLECTION"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CMD As Command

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
'PB.Visible = True
Dim SL1
Dim abc As rdoResultset
Dim INST As rdoResultset
''PRINTER.PaperSize = vbPRPSA4
Printer.PaperSize = 123
TM.Enabled = True

If CBOTYPE.Text = "MF LOAN A/C" Then

Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call MF
Set DEL = RCC.OpenResultset("DELETE FROM SEPER WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")

CMD.CommandText = "SELECT * FROM SEPER WHERE REC>0  ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Text
 REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Text
 REPSEP.Sections(2).Controls("ACTYPE").Caption = CBOTYPE.Text
REPSEP.Show

ElseIf CBOTYPE.Text = "DF LOAN A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call DF
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")

CMD.CommandText = "SELECT * FROM SEPER  ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Text
REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Text
REPSEP.Sections(2).Controls("ACTYPE").Caption = CBOTYPE.Text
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
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Text
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Text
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
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Text
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Text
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

'PB.TEXT = 0

Do
'PB.TEXT = 'PB.TEXT + 5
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
repareami.Sections(2).Controls(8).Caption = TXTTODT.Text
repareami.Sections(2).Controls(6).Caption = TXTFROMDT.Text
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
 REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Text
REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Text
REPSEP.Sections(2).Controls("ACTYPE").Caption = CBOTYPE.Text
REPSEP.Show
ElseIf CBOTYPE.Text = "MI INTEREST" Or CBOTYPE.Text = "DF INTEREST" Or CBOTYPE.Text = "DOCUMENT CHARGE" Or CBOTYPE.Text = "MF INTEREST" Then
CMD.CommandText = "select * from daybook where PAR='" & CBOTYPE.Text & "' and dat>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' order by DAT"
CMD.CommandType = adCmdText

Set REPSEPERATE.DataSource = CMD.Execute
REPSEPERATE.Sections(2).Controls(10).Caption = TXTTODT.Text
REPSEPERATE.Sections(2).Controls(8).Caption = TXTFROMDT.Text
REPSEPERATE.Sections(2).Controls(21).Caption = CBOTYPE.Text
REPSEPERATE.Show

Else
CMD.CommandText = "select * from daybook where achead='" & CBOTYPE.Text & "' and dat>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' order by acno"
CMD.CommandType = adCmdText

Set repsep1.DataSource = CMD.Execute
repsep1.Sections(2).Controls("TOD").Caption = TXTTODT.Text
repsep1.Sections(2).Controls("FROMD").Caption = TXTFROMDT.Text
repsep1.Sections(2).Controls("NAME").Caption = CBOTYPE.Text
repsep1.Show
End If


Me.MousePointer = 1
'PB.Visible = False
'Call MF
'txtFROMDT.TEXT = "__-___-__"
'txtTODT.TEXT = "__-___-__"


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
'PB.Visible = True
Dim SL1
Dim abc As rdoResultset
Dim INST As rdoResultset
''PRINTER.PaperSize = vbPRPSA4
Printer.PaperSize = 123
TM.Enabled = True
If CBOTYPE.Text = "MF LOAN A/C" Then

Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call MF
Set DEL = RCC.OpenResultset("DELETE FROM SEPER WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
CMD.CommandText = "SELECT * FROM SEPER ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Text
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Text
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show

ElseIf CBOTYPE.Text = "DF LOAN A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call DF
CMD.CommandText = "SELECT * FROM SEPER  ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Text
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Text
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
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Text
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Text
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
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Text
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Text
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

'PB.TEXT = 0

Do
'PB.TEXT = 'PB.TEXT + 5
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
repareami.Sections(2).Controls(8).Caption = TXTTODT.Text
repareami.Sections(2).Controls(6).Caption = TXTFROMDT.Text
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
REPSEP.Sections(2).Controls(22).Caption = TXTTODT.Text
REPSEP.Sections(2).Controls(20).Caption = TXTFROMDT.Text
REPSEP.Sections(2).Controls(24).Caption = CBOTYPE.Text
REPSEP.Show
ElseIf CBOTYPE.Text = "MI INTEREST" Or CBOTYPE.Text = "DF INTEREST" Or CBOTYPE.Text = "DOCUMENT CHARGE" Or CBOTYPE.Text = "MF INTEREST" Then
CMD.CommandText = "select * from daybook where PAR='" & CBOTYPE.Text & "' and dat>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' order by DAT"
CMD.CommandType = adCmdText

Set REPSEPERATE.DataSource = CMD.Execute
REPSEPERATE.Sections(2).Controls(10).Caption = TXTTODT.Text
REPSEPERATE.Sections(2).Controls(8).Caption = TXTFROMDT.Text
REPSEPERATE.Sections(2).Controls(21).Caption = CBOTYPE.Text
REPSEPERATE.Show

Else
CMD.CommandText = "select * from daybook where achead='" & CBOTYPE.Text & "' and dat>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' order by DAT"
CMD.CommandType = adCmdText

Set repsep1.DataSource = CMD.Execute
repsep1.Sections(2).Controls("TOD").Caption = TXTTODT.Text
repsep1.Sections(2).Controls("FROMD").Caption = TXTFROMDT.Text
repsep1.Sections(2).Controls("NAME").Caption = CBOTYPE.Text
repsep1.Show
End If


Me.MousePointer = 1
'PB.Visible = False
'Call MF
TXTFROMDT.Text = "__-___-__"
TXTTODT.Text = "__-___-__"

End Sub




Private Sub Form_Load()
txtdate.Text = Format(Now, "dd-mmm-yy")
Call MDL.rdoconn
'de.cn.open "dsn=uktha;driver=addrivernoprompt,rsn=daybook;", "raj", "sai_baba"
'PB.Visible = False
TM.Enabled = False
End Sub


Private Sub Form_Unload(Cancel As Integer)
'de.cn.close
End Sub

Private Sub MF()
Dim ac As rdoResultset
Dim RR As rdoResultset
Dim pay, rec, BAL As Currency
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim P, r, b, O, s As Currency
Dim EE As rdoResultset
Dim AC1 As rdoResultset
Dim upd As rdoResultset
Dim DD As rdoResultset
Dim obp, obr, ob
Dim cbp, cbr, CB
Dim DT
Set RR = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='MF' Order by acno ")
SL = 1
Do
Set AC1 = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<='" & TXTFROMDT.Text & "' AND ACHEAD='MF LOAN A/C'  and acno= " & RR("acno") & " AND TYPE='MF'")
'Set EE = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<='" & txtFROMDT.TEXT & "' AND ACHEAD='MF LOAN A/C'  and acno= " & rr("acno") & " AND TYPE='MF'")

If AC1("pay") <> "" Then
obp = AC1("pay")
Else
obp = 0
End If
If AC1("rec") <> "" Then
obr = AC1("rec")
Else
obr = 0
End If
ob = obp - obr

Set EE = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND dat <='" & TXTTODT.Text & "' and  ACHEAD='MF LOAN A/C' AND ACNO=" & RR("ACNO") & " ORDER BY ACNO")

If EE("PAY") > 0 Then
pay = EE("pay")
Else
pay = 0
End If

Set upd = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND dat <='" & TXTTODT.Text & "' and  ACHEAD='MF LOAN A/C' AND ACNO=" & RR("ACNO") & " ORDER BY ACNO")

If upd("REC") > 0 Then
 rec = upd("REC")
 Else
 rec = 0
 End If
 
 Set DD = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<='" & TXTTODT.Text & "' AND ACHEAD='MF LOAN A/C'  and acno= " & RR("acno") & " AND TYPE='MF'")
If DD("pay") <> "" Then
cbp = DD("pay")
Else
cbp = 0
End If
If DD("rec") <> "" Then
cbr = DD("rec")
Else
cbr = 0
End If
CB = cbp - cbr
 Set INS = RCC.OpenResultset("INSErt INTO SEPER values (" & SL & ",0,0," & RR("acno") & ",'MF','" & RR("Hname") & "',''," & ob & "," & pay & "," & rec & "," & CB & ",0)")
RR.MoveNext
SL = SL + 1
'PB = PB + 5

Loop Until RR.EOF

End Sub

Private Sub DF()
Dim ac As rdoResultset
Dim RR As rdoResultset
Dim pay, rec, BAL As Currency
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim P, r, b, O, s As Currency
Dim EE As rdoResultset
Dim AC1 As rdoResultset
Dim upd As rdoResultset
Dim DD As rdoResultset
Dim obp, obr, ob
Dim cbp, cbr, CB
Dim DT
Set RR = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE TYPE='DF' and ACHEAD='DF LOAN A/C' Order by acno ")
SL = 1
Do

Set AC1 = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<='" & TXTFROMDT.Text & "' AND ACHEAD='DF LOAN A/C'  and acno= " & RR("acno") & " AND TYPE='DF'")
'Set EE = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<='" & txtFROMDT.TEXT & "' AND ACHEAD='DF LOAN A/C'  and acno= " & rr("acno") & " AND TYPE='DF'")

If AC1("pay") <> "" Then
obp = AC1("pay")
Else
obp = 0
End If
If AC1("rec") <> "" Then
obr = AC1("rec")
Else
obr = 0
End If
ob = obp - obr

Set EE = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND dat <='" & TXTTODT.Text & "' and  ACHEAD='DF LOAN A/C' AND ACNO=" & RR("ACNO") & " ORDER BY ACNO")

If EE("PAY") > 0 Then
pay = EE("pay")
Else
pay = 0
End If

Set upd = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND dat <='" & TXTTODT.Text & "' and  ACHEAD='DF LOAN A/C' AND ACNO=" & RR("ACNO") & " ORDER BY ACNO")

If upd("REC") > 0 Then
 rec = upd("REC")
 Else
 rec = 0
 End If
 
 Set DD = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<='" & TXTFROMDT.Text & "' AND ACHEAD='DF LOAN A/C'  and acno= " & RR("acno") & " AND TYPE='DF'")
If DD("pay") <> "" Then
cbp = DD("pay")
Else
cbp = 0
End If
If DD("rec") <> "" Then
cbr = DD("rec")
Else
cbr = 0
End If
CB = cbp - cbr
 Set INS = RCC.OpenResultset("INSERT INTO SEPER values (" & SL & ",0,0," & RR("acno") & ",'DF','" & RR("name") & "',''," & ob & "," & pay & "," & rec & "," & CB & ",0)")
RR.MoveNext
'PB = PB + 5

SL = SL + 1
Loop Until RR.EOF


End Sub

Private Sub dueby()
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim rr4 As rdoResultset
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
Set RR = RCC.OpenResultset("SELECT DISTINCT TYPE,ACNO FROM DUEB ORDER BY TYPE,ACNO")
SL = 1
'PB.TEXT = 0

Do

'PB.TEXT = 'PB.TEXT + 5
Set DET = RCC.OpenResultset("SELECT * FROM DUEB WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "'")
Set RR1 = RCC.OpenResultset("SELECT SUM(PAY) AS PAY FROM DUEB WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & DET("TYPE") & "' AND DAT<'" & TXTFROMDT.Text & "'")
Set RR2 = RCC.OpenResultset("SELECT SUM(REC) AS REC FROM DUEB WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & DET("TYPE") & "' AND DAT<'" & TXTFROMDT.Text & "'")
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


Set RR5 = RCC.OpenResultset("SELECT SUM(PAY) AS PAY FROM DUEB WHERE ACNO=" & RR("ACNO") & " AND DAT>='" & TXTFROMDT.Text & "' AND TYPE='" & DET("TYPE") & "' AND DAT<='" & TXTTODT.Text & "'")
Set RR6 = RCC.OpenResultset("SELECT SUM(REC) AS REC FROM DUEB WHERE ACNO=" & RR("ACNO") & " AND DAT>='" & TXTFROMDT.Text & "' AND TYPE='" & DET("TYPE") & "' AND DAT<='" & TXTTODT.Text & "'")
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
Set INS = RCC.OpenResultset("INSERT INTO SEPer values (" & SL & ",0 ,0," & RR("acno") & ",'" & DET("type") & "','" & DET("name") & "',''," & ob & "," & pay & "," & rec & "," & CB & ",'')")
SL = SL + 1
RR.MoveNext
Loop Until RR.EOF

End Sub
Private Sub dueto()
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim rr4 As rdoResultset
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
Dim ACN, TYP

Set RR = RCC.OpenResultset("SELECT DISTINCT TYPE,ACNO FROM DUET where acno>0 ORDER BY TYPE,ACNO")
ACN = Val(RR("acno"))
TYP = RR("type")

SL = 1
'PB.TEXT = 0

Do

'PB.TEXT = 'PB.TEXT + 5
Set DET = RCC.OpenResultset("SELECT * FROM DUET WHERE ACNO=" & Val(RR("ACNO")) & " AND TYPE='" & RR("TYPE") & "'")
Set RR1 = RCC.OpenResultset("SELECT SUM(PAY) AS PAY FROM DUET WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & DET("TYPE") & "' AND DAT<'" & TXTFROMDT.Text & "'")
Set RR2 = RCC.OpenResultset("SELECT SUM(REC) AS REC FROM DUET WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & DET("TYPE") & "' AND DAT<'" & TXTFROMDT.Text & "'")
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


Set RR5 = RCC.OpenResultset("SELECT SUM(PAY) AS PAY FROM DUET WHERE ACNO=" & RR("ACNO") & " AND DAT>='" & TXTFROMDT.Text & "' AND TYPE='" & DET("TYPE") & "' AND DAT<='" & TXTTODT.Text & "'")
Set RR6 = RCC.OpenResultset("SELECT SUM(REC) AS REC FROM DUET WHERE ACNO=" & RR("ACNO") & " AND DAT>='" & TXTFROMDT.Text & "' AND TYPE='" & DET("TYPE") & "' AND DAT<='" & TXTTODT.Text & "'")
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
Set INS = RCC.OpenResultset("INSERT INTO SEPer values (" & SL & ",0 ,0," & RR("acno") & ",'" & DET("type") & "','" & DET("name") & "',''," & ob & "," & pay & "," & rec & "," & CB & ",'')")
SL = SL + 1
RR.MoveNext
Loop Until RR.EOF

End Sub

Private Sub mi()
'On Error GoTo err
Dim ac As rdoResultset
Dim RR As rdoResultset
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
'''Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE DAT>='" & txtFROMDT.TEXT & "' AND dat <='" & txtTODT.TEXT & "' and  ACHEAD='MF LOAN A/C' ORDER BY ACNO")
Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND ACNO>0 ORDER BY ACNO")
SL = 1
'PB.TEXT = 0
Do


'PB.TEXT = 'PB.TEXT + 5
Set DD = RCC.OpenResultset("SELECT * FROM FINANCE WHERE ACNO=" & ac("ACNO"))
Set INS = RCC.OpenResultset("INSERT INTO SEPER values (" & SL & ",0,0," & DD("acno") & ",'MI','" & DD("name") & "','',0,0,0,0,0)")
ac.MoveNext
SL = SL + 1
Loop Until ac.EOF

Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM SEPER ORDER BY ACNO")
Do
Set AC1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND dat <='" & TXTTODT.Text & "' and  ACHEAD='MI LOAN A/C'  and acno= " & ac("ACNO"))
Set EE = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND dat <='" & TXTTODT.Text & "' and  ACHEAD='MI LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
Set upd = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND dat <='" & TXTTODT.Text & "' and  ACHEAD='MI LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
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
Dim RR As rdoResultset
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
DTT = TXTFROMDT.Text
RA = Format(DTT - 5, "DD-MMM-YY")
SL = 1
'PB.TEXT = 0
Do

'PB.TEXT = 'PB.TEXT + 5
Set DD = RCC.OpenResultset("INSERT INTO DAYBOOK(ACNO,ACHEAD,RECEIPT,PAYMENT,STS,DAT) VALUES(" & ac("ACNO") & ",'MI LOAN A/C',0,0,'D','" & RA & "')")
Set RR = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Text & "' AND ACNO=" & ac("ACNO"))
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Text & "' AND ACNO=" & ac("ACNO"))
If RR("PAY") > 0 Then
pay = RR("PAY")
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
Dim RR As rdoResultset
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
DTT = TXTFROMDT.Text
RA = Format(DTT - 5, "DD-MMM-YY")
SL = 1
'PB.TEXT = 0
Set DD = RCC.OpenResultset("INSERT INTO DAYBOOK(ACNO,ACHEAD,RECEIPT,PAYMENT,STS,DAT) VALUES(" & ac("ACNO") & ",'MI LOAN A/C',0,0,'D','" & RA & "')")

Do
'PB.TEXT = 'PB.TEXT + 5
Set RR = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Text & "' AND ACNO=" & ac("ACNO"))
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Text & "' AND ACNO=" & ac("ACNO"))
If RR("PAY") > 0 Then
pay = RR("PAY")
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
Dim RR As rdoResultset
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
Set RR = RCC.OpenResultset("SELECT * FROM SEP_AREA WHERE BAL>0 order by acno", rdOpenDynamic)
RR.MoveFirst
''PB.TEXT = 0
b = 0
Do

''PB.TEXT = 'PB.TEXT + 5


Set RR1 = RCC.OpenResultset("SELECT * FROM FINMAIN WHERE ACNO=" & RR("ACNO") & " AND STS='C'")
Set ABCDE = RCC.OpenResultset("SELECT SUM(BUF) AS BUF FROM FINMAIN WHERE ACNO=" & RR("ACNO") & " AND STS='C'")
Set EFG = RCC.OpenResultset("SELECT SUM(INT) AS INT FROM FINMAIN WHERE ACNO=" & RR("ACNO") & " AND STS='C'")
Set ii = RCC.OpenResultset("SELECT INT FROM FINANCE WHERE ACNO=" & RR("ACNO"))
BAL = RR1("NETBAL")
A = RR("bal")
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

Set INS = RCC.OpenResultset("UPDATE SEP_AREA SET LASTDT='" & DATT & "', LNO=" & Val(b) & " ,BILLNO=" & Round(aq) & " WHERE ACNO=" & RR("ACNO"))

RR.MoveNext
'aq = 0
'U = 0
'K = 0
'V = 0
'b = 0
'a = 0
'ACIN = 0
'bal = 0

Loop Until RR.EOF
Call abc


End Sub
Private Sub abc()
On Error Resume Next
Dim ADT As rdoResultset
Dim uuv As rdoResultset
Dim RR As rdoResultset
Dim DT

Set RR = RCC.OpenResultset("select * from sep_Area where bal>0 order by acno")
Do
Set ADT = RCC.OpenResultset("SELECT MAX(REPDT) AS REPDT FROM FINMAIN WHERE ACNO=" & RR("ACNO"))
DT = Format(ADT("repdt"), "dd-mmm-yy")

Set uuv = RCC.OpenResultset("UPDATE SEP_AREA SET LASTDT='" & DT & "' WHERE ACNO=" & RR("ACNO"))
RR.MoveNext
Loop Until RR.EOF



End Sub
Private Sub mi_area()
On Error GoTo ERR

Dim ac As rdoResultset
Dim RR As rdoResultset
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
'''Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE DAT>='" & txtFROMDT.TEXT & "' AND dat <='" & txtTODT.TEXT & "' and  ACHEAD='MF LOAN A/C' ORDER BY ACNO")
Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND ACNO>0 ORDER BY ACNO")
SL = 1
'PB.TEXT = 0

Do

'PB.TEXT = 'PB.TEXT + 5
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
Set AC1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND dat <='" & TXTTODT.Text & "' and  ACHEAD='MI LOAN A/C'  and acno= " & ac("ACNO"))
Set EE = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND dat <='" & TXTTODT.Text & "' and  ACHEAD='MI LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
Set upd = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND dat <='" & TXTTODT.Text & "' and  ACHEAD='MI LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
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


