VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FRMMONTHLYREP 
   BackColor       =   &H00C0C0C0&
   Caption         =   "REPORT"
   ClientHeight    =   3870
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5505
   LinkTopic       =   "Form1"
   ScaleHeight     =   3870
   ScaleWidth      =   5505
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdexit 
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
      TabIndex        =   6
      Top             =   2640
      Width           =   1035
   End
   Begin VB.ComboBox CBOTYPE 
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
      ItemData        =   "frmareawiselist.frx":0000
      Left            =   1920
      List            =   "frmareawiselist.frx":001F
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   360
      Width           =   3255
   End
   Begin VB.TextBox txtdate 
      Height          =   285
      Left            =   2880
      TabIndex        =   5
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
   Begin VB.CommandButton CMDOK 
      Caption         =   "&SHOW"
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
      TabIndex        =   3
      Top             =   2640
      Width           =   975
   End
   Begin MSComctlLib.ProgressBar PB 
      Height          =   255
      Left            =   480
      TabIndex        =   4
      Top             =   3360
      Visible         =   0   'False
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   450
      _Version        =   393216
      BorderStyle     =   1
      Appearance      =   0
      Max             =   10000
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   1920
      TabIndex        =   1
      Top             =   960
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
      Format          =   126812161
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   1920
      TabIndex        =   2
      Top             =   1560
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
      Format          =   126812161
      CurrentDate     =   41048
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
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
      Height          =   240
      Left            =   600
      TabIndex        =   9
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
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
      Height          =   240
      Left            =   840
      TabIndex        =   8
      Top             =   1680
      Width           =   975
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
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
      Height          =   240
      Left            =   1200
      TabIndex        =   7
      Top             =   360
      Width           =   675
   End
End
Attribute VB_Name = "FRMMONTHLYREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CMD As Command

Private Sub cmdok_Click()
On Error Resume Next
Dim rr As rdoResultset, RR1 As rdoResultset, DEL As rdoResultset, LPQ As rdoResultset
Set CMD = New Command
Dim INS As rdoResultset
CMD.ActiveConnection = de.cn
Dim rr10 As rdoResultset
Dim SL
Me.MousePointer = 11
'PB.Visible = True
Dim SL1
Dim abc As rdoResultset, INST As rdoResultset
''PRINTER.PaperSize = vbPRPSA4
''Printer.PaperSize =124
TM.Enabled = True
Set DEL = RCC.OpenResultset("DELETE FROM SEPER")

If cbotype.Text = "MF LOAN A/C" Then

'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call MF
Set DEL = RCC.OpenResultset("DELETE FROM SEPER WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
Set rr = RCC.OpenResultset("select * from seper order by acno")
SL = 1
Do
Set RR1 = RCC.OpenResultset("update seper set slno=" & SL & " where acno=" & rr("acno") & " and type='" & rr("type") & "'")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF
CMD.CommandText = "SELECT * FROM SEPER ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Value
 REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
 REPSEP.Sections(2).Controls("ACTYPE").Caption = cbotype.Text
REPSEP.Show
ElseIf cbotype.Text = "RAF LOAN A/C" Then

'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call RAF
Set DEL = RCC.OpenResultset("DELETE FROM SEPER WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
Set rr = RCC.OpenResultset("select * from seper order by acno")
SL = 1
Do
Set RR1 = RCC.OpenResultset("update seper set slno=" & SL & " where acno=" & rr("acno") & " and type='" & rr("type") & "'")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF
CMD.CommandText = "SELECT * FROM SEPER ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Value
 REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
 REPSEP.Sections(2).Controls("ACTYPE").Caption = cbotype.Text
REPSEP.Show
ElseIf cbotype.Text = "WF LOAN A/C" Then

'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call WF
Set DEL = RCC.OpenResultset("DELETE FROM SEPER WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
Set rr = RCC.OpenResultset("select * from seper order by acno")
SL = 1
Do
Set RR1 = RCC.OpenResultset("update seper set slno=" & SL & " where acno=" & rr("acno") & " and type='" & rr("type") & "'")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF
CMD.CommandText = "SELECT * FROM SEPER ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Value
 REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
 REPSEP.Sections(2).Controls("ACTYPE").Caption = cbotype.Text
REPSEP.Show

ElseIf cbotype.Text = "EMP ADVANCE A/C" Then

Call WRADV
CMD.CommandText = "SELECT * FROM SEPER ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Value
 REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
 REPSEP.Sections(2).Controls("ACTYPE").Caption = cbotype.Text
REPSEP.Show


ElseIf cbotype.Text = "DF LOAN A/C" Then
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call DF
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set rr = RCC.OpenResultset("select * from seper order by acno")
SL = 1
Do
Set RR1 = RCC.OpenResultset("update seper set slno=" & SL & " where acno=" & rr("acno") & " and type='" & rr("type") & "'")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF

CMD.CommandText = "SELECT * FROM SEPER  ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Value
REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls("ACTYPE").Caption = cbotype.Text
REPSEP.Show

ElseIf cbotype.Text = "DUEBY A/C" Then
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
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
REPSEP.Sections(2).Controls("label15").Caption = "RECEIPTS"
REPSEP.Sections(2).Controls("label8").Caption = "PAYMENT"
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Value
REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls("ACTYPE").Caption = cbotype.Text
REPSEP.Show

ElseIf cbotype.Text = "DUETO A/C" Then
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
Call dueto
Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
SL1 = 1
Do
Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
SL1 = SL1 + 1
abc.MoveNext
Loop Until abc.EOF

CMD.CommandText = "SELECT * FROM SEPER  ORDER BY slno"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Value
REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls("ACTYPE").Caption = cbotype.Text
REPSEP.Show

ElseIf cbotype.Text = "MI LOAN A/C - AREA WISE" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEP_AREA")
Call mi_area
'Dim DD As rdoResultset
'Set DD = RCC.OpenResultset("DELETE FROM SEP_AREA WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
'
Set rr10 = RCC.OpenResultset("SELECT * FROM SEP_AREA WHERE OB>0 OR PAY>0 ORDER BY ROOT,AREA")
SL = 1

'PB.Value = 0

Do
'PB.Value = 'PB.Value + 5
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
repareami.Sections(2).Controls(31).Caption = cbotype.Text
repareami.Show

ElseIf cbotype.Text = "MI LOAN A/C" Then
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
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
REPSEP.Sections(2).Controls("ACTYPE").Caption = cbotype.Text
REPSEP.Show
ElseIf cbotype.Text = "MI INTEREST" Or cbotype.Text = "DF INTEREST" Or cbotype.Text = "DOCUMENT CHARGE" Or cbotype.Text = "MF INTEREST" Then
CMD.CommandText = "select * from daybook where PAR='" & cbotype.Text & "' and dat>='" & TXTFROMDT.Value & "' and dat<='" & TXTTODT.Value & "' order by DAT"
CMD.CommandType = adCmdText

Set REPSEPERATE.DataSource = CMD.Execute
REPSEPERATE.Sections(2).Controls(10).Caption = TXTTODT.Value
REPSEPERATE.Sections(2).Controls(8).Caption = TXTFROMDT.Value
REPSEPERATE.Sections(2).Controls(21).Caption = cbotype.Text
REPSEPERATE.Show

ElseIf cbotype.Text = "BANK A/C" Then
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")

Set rr = RCC.OpenResultset("SELECT DISTINCT BOOKMARK FROM DAYBOOK WHERE ACHEAD='BANK A/C'")
SL = 1
Do

Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(PAYMENT-RECEIPT),0) AS BL FROM DAYBOOK WHERE BOOKMARK='" & rr!Bookmark & "' AND ACHEAD='BANK A/C' and DAT<'" & TXTFROMDT.Value & "'")
Set LPQ = RCC.OpenResultset("SELECT NVL(MAX(ACNO),0) AS ACN, NVL(SUM(PAYMENT),0) AS DEP,NVL(SUM(RECEIPT),0) AS WD FROM DAYBOOK WHERE BOOKMARK='" & rr!Bookmark & "' AND ACHEAD='BANK A/C' and dat>='" & TXTFROMDT.Value & "' and dat<='" & TXTTODT.Value & "'")

If RR1!BL <> 0 Or LPQ!dep <> 0 Or LPQ!wd <> 0 Then

Set DEL = RCC.OpenResultset("INSErt INTO SEPER values (" & SL & ",0,0," & Right(LPQ!acn, 4) & ",'BANK','" & rr!Bookmark & "',''," & RR1!BL & "," & LPQ!dep & "," & LPQ!wd & "," & (RR1!BL + LPQ!dep) - LPQ!wd & ",0)")
SL = SL + 1
End If
rr.MoveNext
Loop Until rr.EOF


CMD.CommandText = "SELECT * FROM SEPER  ORDER BY ACNO"
CMD.CommandType = adCmdText

Set REPSEP.DataSource = CMD.Execute
REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.Value
REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
REPSEP.Sections(2).Controls("ACTYPE").Caption = cbotype.Text
REPSEP.Sections(2).Controls("Label15").Caption = "DEP"
REPSEP.Sections(2).Controls("Label8").Caption = "WD"

REPSEP.Show
Else
CMD.CommandText = "select * from daybook where achead='" & cbotype.Text & "' and dat>='" & TXTFROMDT.Value & "' and dat<='" & TXTTODT.Value & "' order by acno"
CMD.CommandType = adCmdText

Set repsep1.DataSource = CMD.Execute
repsep1.Sections(2).Controls("TOD").Caption = TXTTODT.Value
repsep1.Sections(2).Controls("FROMD").Caption = TXTFROMDT.Value
repsep1.Sections(2).Controls("NAME").Caption = cbotype.Text
repsep1.Show
End If


Me.MousePointer = 1
'PB.Visible = False
'Call MF
'txtFROMDT.VALUE = "__-___-__"
'txtTODT.VALUE = "__-___-__"


End Sub
Private Sub WRADV()
On Error Resume Next
Dim rr As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, INS As rdoResultset
Dim SL ', ob, pay, rec, CB, A, b, C, D

Set rr = RCC.OpenResultset("SELECT * FROM EMPLOYEE ORDER BY SLNO")
SL = 1
Do

Set RR1 = RCC.OpenResultset("SELECT nvl(SUM(RECEIPT),0) AS REC,nvl(SUM(payment),0) AS PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & rr!SLNO & " AND ACHEAD='EMP ADVANCE A/C'")
Set RR2 = RCC.OpenResultset("SELECT nvl(SUM(RECEIPT),0) AS REC,nvl(SUM(payment),0) AS PAY FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "'  AND ACNO=" & rr!SLNO & " AND ACHEAD='EMP ADVANCE A/C'")


If Val(RR1!pay - RR1!rec) <> 0 Or Val(RR2!pay) <> 0 Or Val(RR2!rec) <> 0 Then
Set INS = RCC.OpenResultset("INSERT INTO SEPER VALUES(" & SL & ",'',''," & rr!SLNO & ",'ADV','" & rr!name & "','" & rr!AREA & "'," & Val(RR1!pay - RR1!rec) & "," & RR2!pay & "," & RR2!rec & "," & (Val(RR1!pay - RR1!rec) + RR2!pay) - RR2!rec & ",'')")
SL = SL + 1
End If


rr.MoveNext
Loop Until rr.EOF

'Set RR = RC.OpenResultset("SELECT * FROM TEMPREP ORDER BY SLNO")
'Do
''Set RR1 = RC.OpenResultset("SELECT nvl(SUM(RECEIPT),0) AS REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & RR("ACNO") & " AND ACHEAD='EMP ADVANCE A/C'")
''
''If RR1("REC") <> "" Then
''A = RR1("REC")
''Else
''A = 0
''End If
''
''Set RR2 = RC.OpenResultset("SELECT nvl(SUM(payment),0) AS PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & RR("ACNO") & " AND ACHEAD='EMP ADVANCE A/C'")
''If RR2("PAY") <> "" Then
''B = RR2("PAY")
''Else
''B = 0
''End If
''ob = B - A
'
'Set RR1 = RC.OpenResultset("SELECT nvl(SUM(RECEIPT),0) AS REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "'  AND ACNO=" & RR("ACNO") & " AND ACHEAD='EMP ADVANCE A/C'")
'
'If RR1("REC") <> "" Then
'A = RR1("REC")
'Else
'A = 0
'End If
'REC = A
'Set RR2 = RC.OpenResultset("SELECT nvl(SUM(payment),0) AS PAY FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACNO=" & RR("ACNO") & " AND ACHEAD='EMP ADVANCE A/C'")
'If RR2("PAY") <> "" Then
'B = RR2("PAY")
'Else
'B = 0
'End If
'PAY = B
'
'CB = (Val(ob) + Val(PAY)) - Val(REC)
'Set RR1 = RC.OpenResultset("UPDATE TEMPREP SET OB=" & ob & ",PAY=" & PAY & ",REC=" & REC & ",CB=" & CB & " WHERE ACNO=" & RR("ACNO") & " AND NAME='" & RR("NAME") & "'")
'RR.MoveNext
'Loop Until RR.EOF


End Sub
Private Sub cmdexit_Click()
Unload Me
End Sub

'Private Sub CMDOKOLD_Click()
'On Error Resume Next
'Dim DEL As rdoResultset
'Dim LPQ As rdoResultset
'Set CMD = New Command
'Dim INS As rdoResultset
'CMD.ActiveConnection = de.cn
'Dim rr10 As rdoResultset
'Dim SL
'Me.MousePointer = 11
''PB.Visible = True
'Dim SL1
'Dim abc As rdoResultset
'Dim INST As rdoResultset
'''PRINTER.PaperSize = vbPRPSA4
'''Printer.PaperSize =124
'tm.Enabled = True
'If CBOTYPE.Text = "MF LOAN A/C" Then
'
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
'Call MF
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
'CMD.CommandText = "SELECT * FROM SEPER ORDER BY SLNO"
'CMD.CommandType = adCmdText
'
'Set REPSEP.DataSource = CMD.Execute
'REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.VALUE
'REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.VALUE
'REPSEP.Sections(2).Controls("ACTYPE").Caption = CBOTYPE.Text
'REPSEP.Show
'
'ElseIf CBOTYPE.Text = "DF LOAN A/C" Then
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
'Call DF
'CMD.CommandText = "SELECT * FROM SEPER  ORDER BY SLNO"
'CMD.CommandType = adCmdText
'
'Set REPSEP.DataSource = CMD.Execute
'REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.VALUE
'REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.VALUE
'REPSEP.Sections(2).Controls("ACTYPE").Caption = CBOTYPE.Text
'REPSEP.Show
'
'ElseIf CBOTYPE.Text = "DUEBY A/C" Then
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
'Call dueby
'Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
'Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
'SL1 = 1
'Do
'Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
'SL1 = SL1 + 1
'abc.MoveNext
'Loop Until abc.EOF
'
'CMD.CommandText = "SELECT * FROM SEPER ORDER BY slno"
'CMD.CommandType = adCmdText
'
'Set REPSEP.DataSource = CMD.Execute
'REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.VALUE
'REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.VALUE
'REPSEP.Sections(2).Controls("ACTYPE").Caption = CBOTYPE.Text
'REPSEP.Show
'
'ElseIf CBOTYPE.Text = "DUETO A/C" Then
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
'Call dueto
'Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
'Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
'SL1 = 1
'Do
'Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
'SL1 = SL1 + 1
'abc.MoveNext
'Loop Until abc.EOF
'
'CMD.CommandText = "SELECT * FROM SEPER  ORDER BY TYPE,ACNO"
'CMD.CommandType = adCmdText
'
'Set REPSEP.DataSource = CMD.Execute
'REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.VALUE
'REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.VALUE
'REPSEP.Sections(2).Controls("ACTYPE").Caption = CBOTYPE.Text
'REPSEP.Show
'
'ElseIf CBOTYPE.Text = "MI LOAN A/C - AREA WISE" Then
'Set DEL = RCC.OpenResultset("DELETE FROM SEP_AREA")
'Call mi_area
''Dim DD As rdoResultset
''Set DD = RCC.OpenResultset("DELETE FROM SEP_AREA WHERE OB=0 AND PAY=0 AND REC=0 AND BAL=0")
''
'Set rr10 = RCC.OpenResultset("SELECT * FROM SEP_AREA WHERE OB>0 OR PAY>0 ORDER BY ROOT,AREA")
'SL = 1
'
''PB.Value = 0
'
'Do
''PB.Value = 'PB.Value + 5
'Set INS = RCC.OpenResultset("UPDATE SEP_AREA SET SLNO=" & SL & " WHERE ACNO=" & rr10("ACNO") & " and area='" & rr10("area") & "' and root='" & rr10("root") & "' ")
'rr10.MoveNext
'SL = SL + 1
'Loop Until rr10.EOF
''Set LPQ = RCC.OpenResultset("DELETE FROM SEP_AREA WHERE ob=0 and pay=0 and bal=0 and rec=0")
''Set abc = RCC.OpenResultset("SELECT * FROM SEP_AREA ORDER BY SLNO")
''sl1 = 1
''Do
''Set INST = RCC.OpenResultset("update seper set sl1=" & sl1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
''sl1 = sl1 + 1
''abc.MoveNext
''Loop Until abc.EOF
'
'CMD.CommandText = "SELECT * FROM SEP_AREA where ob>0 or pay>0 ORDER BY SLno"
'CMD.CommandType = adCmdText
'
'Set repareami.DataSource = CMD.Execute
'repareami.Sections(2).Controls(8).Caption = TXTTODT.VALUE
'repareami.Sections(2).Controls(6).Caption = TXTFROMDT.VALUE
'repareami.Sections(2).Controls(31).Caption = CBOTYPE.Text
'repareami.Show
'
'ElseIf CBOTYPE.Text = "MI LOAN A/C" Then
'Set DEL = RCC.OpenResultset("DELETE FROM SEPER")
'Call mi
'Set LPQ = RCC.OpenResultset("DELETE FROM SEPER WHERE ob=0 and pay=0 and bal=0 and rec=0")
'Set abc = RCC.OpenResultset("SELECT * FROM SEPER ORDER BY TYPE,ACNO")
'SL1 = 1
'Do
'Set INST = RCC.OpenResultset("update seper set slno=" & SL1 & " where acno=" & abc("acno") & " and type='" & abc("type") & "'")
'SL1 = SL1 + 1
'abc.MoveNext
'Loop Until abc.EOF
'
'CMD.CommandText = "SELECT * FROM SEPER  ORDER BY ACNO"
'CMD.CommandType = adCmdText
'
'Set REPSEP.DataSource = CMD.Execute
'REPSEP.Sections(2).Controls("TODT").Caption = TXTTODT.VALUE
'REPSEP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.VALUE
'REPSEP.Sections(2).Controls("ACTYPE").Caption = CBOTYPE.Text
'REPSEP.Show
'ElseIf CBOTYPE.Text = "MI INTEREST" Or CBOTYPE.Text = "DF INTEREST" Or CBOTYPE.Text = "DOCUMENT CHARGE" Or CBOTYPE.Text = "MF INTEREST" Then
'CMD.CommandText = "select * from daybook where PAR='" & CBOTYPE.Text & "' and dat>='" & TXTFROMDT.VALUE & "' and dat<='" & TXTTODT.VALUE & "' order by DAT"
'CMD.CommandType = adCmdText
'
'Set REPSEPERATE.DataSource = CMD.Execute
'REPSEPERATE.Sections(2).Controls(10).Caption = TXTTODT.VALUE
'REPSEPERATE.Sections(2).Controls(8).Caption = TXTFROMDT.VALUE
'REPSEPERATE.Sections(2).Controls(21).Caption = CBOTYPE.Text
'REPSEPERATE.Show
'
'Else
'CMD.CommandText = "select * from daybook where achead='" & CBOTYPE.Text & "' and dat>='" & TXTFROMDT.VALUE & "' and dat<='" & TXTTODT.VALUE & "' order by DAT"
'CMD.CommandType = adCmdText
'
'Set repsep1.DataSource = CMD.Execute
'repsep1.Sections(2).Controls("TOD").Caption = TXTTODT.VALUE
'repsep1.Sections(2).Controls("FROMD").Caption = TXTFROMDT.VALUE
'repsep1.Sections(2).Controls("NAME").Caption = CBOTYPE.Text
'repsep1.Show
'End If
'
'
'Me.MousePointer = 1
''PB.Visible = False
''Call MF
'TXTFROMDT.VALUE = "__-___-__"
'TXTTODT.VALUE = "__-___-__"
'
'End Sub


Private Sub Form_Load()
TXTDATE.Text = Format(Now, "dd-mmm-yy")
Call MDL.rdoconn
'de.cn.open "dsn=uktha;driver=addrivernoprompt,rsn=daybook;", "raj", "sai_baba"
'PB.Visible = False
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

Private Sub MF()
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
Dim obp, obr, ob
Dim cbp, cbr, CB
Dim DT
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='MF' Order by acno ")
SL = 1
Do
Set AC1 = RCC.OpenResultset("SELECT NVL(sum(payment),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='MF LOAN A/C'  and acno= " & rr("acno") & " AND TYPE='MF'")

ob = AC1("pay") - AC1("rec")

Set EE = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MF LOAN A/C' AND ACNO=" & rr("ACNO") & " ORDER BY ACNO")

pay = EE("pay")
rec = EE("REC")
 
 Set DD = RCC.OpenResultset("SELECT NVL(sum(payment),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='MF LOAN A/C'  and acno= " & rr("acno") & " AND TYPE='MF'")
CB = DD("pay") - DD("REC")
 Set INS = RCC.OpenResultset("INSErt INTO SEPER values (" & SL & ",0,0," & rr("acno") & ",'MF','" & rr("Hname") & "',''," & ob & "," & pay & "," & rec & "," & CB & ",0)")
rr.MoveNext
SL = SL + 1
'PB = PB + 5

Loop Until rr.EOF

End Sub
Private Sub RAF()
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
Dim obp, obr, ob
Dim cbp, cbr, CB
Dim DT
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='RAF' Order by acno ")
SL = 1
Do
Set AC1 = RCC.OpenResultset("SELECT NVL(sum(payment),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='RAF LOAN A/C'  and acno= " & rr("acno") & " AND TYPE='RAF'")

ob = AC1("pay") - AC1("rec")

Set EE = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='RAF LOAN A/C' AND ACNO=" & rr("ACNO") & " ORDER BY ACNO")

pay = EE("pay")
rec = EE("REC")
 
 Set DD = RCC.OpenResultset("SELECT NVL(sum(payment),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='RAF LOAN A/C'  and acno= " & rr("acno") & " AND TYPE='RAF'")
CB = DD("pay") - DD("REC")
 Set INS = RCC.OpenResultset("INSErt INTO SEPER values (" & SL & ",0,0," & rr("acno") & ",'RAF','" & rr("Hname") & "',''," & ob & "," & pay & "," & rec & "," & CB & ",0)")
rr.MoveNext
SL = SL + 1
'PB = PB + 5

Loop Until rr.EOF

End Sub
Private Sub WF()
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
Dim obp, obr, ob
Dim cbp, cbr, CB
Dim DT
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='WF' Order by acno ")
SL = 1
Do
Set AC1 = RCC.OpenResultset("SELECT NVL(sum(payment),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='WF LOAN A/C'  and acno= " & rr("acno") & " AND TYPE='WF'")

ob = AC1("pay") - AC1("rec")

Set EE = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='WF LOAN A/C' AND ACNO=" & rr("ACNO") & " ORDER BY ACNO")
pay = EE("pay")
rec = EE("REC")
Set DD = RCC.OpenResultset("SELECT NVL(sum(payment),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='WF LOAN A/C'  and acno= " & rr("acno") & " AND TYPE='WF'")
CB = DD("pay") - DD("rec")
 Set INS = RCC.OpenResultset("INSErt INTO SEPER values (" & SL & ",0,0," & rr("acno") & ",'WF','" & rr("Hname") & "',''," & ob & "," & pay & "," & rec & "," & CB & ",0)")
rr.MoveNext
SL = SL + 1
'PB = PB + 5

Loop Until rr.EOF

End Sub
Private Sub DF()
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
Dim obp, obr, ob
Dim cbp, cbr, CB
Dim DT
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='DF' AND ACNO>0 Order by acno ")
SL = 1
Do

Set AC1 = RCC.OpenResultset("SELECT NVL(sum(payment),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='DF LOAN A/C'  and acno= " & rr("acno") & " AND TYPE='DF'")

'ob = AC1("pay") - AC1("rec")

Set EE = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='DF LOAN A/C' AND ACNO=" & rr("ACNO") & " ORDER BY ACNO")


'pay = EE("pay")
'rec = EE("REC")
 
 Set DD = RCC.OpenResultset("SELECT NVL(sum(payment),0) as pay,NVL(sum(receipt),0) as rec FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='DF LOAN A/C'  and acno= " & rr("acno") & " AND TYPE='DF'")
'CB = DD("pay") - DD("rec")
 Set INS = RCC.OpenResultset("INSERT INTO SEPER values (" & SL & ",0,0," & rr("acno") & ",'DF','" & rr("Hname") & "',' '," & AC1("pay") - AC1("rec") & "," & EE("pay") & "," & EE("REC") & "," & DD("pay") - DD("rec") & ",0)")
rr.MoveNext
'PB = PB + 5

SL = SL + 1
Loop Until rr.EOF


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
Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO,type FROM DAYBOOK WHERE  ACHEAD='DUEBY A/C' ORDER BY ACNO")

SL = 1
'PB.Value = 0

Do

'PB.Value = 'PB.Value + 5

Set DET = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "' and achead='DUEBY A/C'")
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & DET("TYPE") & "' AND DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='DUEBY A/C'")
P = RR1("PAY")
r = RR1("REC")
ob = r - P


Set RR5 = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE ACNO=" & rr("ACNO") & " AND DAT>='" & TXTFROMDT.Value & "' AND TYPE='" & DET("TYPE") & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='DUEBY A/C'")
pay = RR5("PAY")
rec = RR5("REC")
CB = (ob + rec) - pay
Set INS = RCC.OpenResultset("INSERT INTO SEPer values (" & SL & ",0 ,0," & rr("acno") & ",'" & DET("type") & "','" & DET("name") & "',''," & ob & "," & rec & "," & pay & "," & CB & ",'')")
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

Set rr = RCC.OpenResultset("SELECT DISTINCT TYPE,ACNO FROM DAYBOOK where ACHEAD='DUETO A/C'  ORDER BY TYPE,ACNO")

SL = 1
'PB.Value = 0
 
Do
acn = Val(rr("acno"))
TYP = rr("type")

'PB.Value = 'PB.Value + 5
Set DET = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE ACNO=" & Val(rr("ACNO")) & " AND TYPE='" & TYP & "' AND ACHEAD='DUETO A/C'")
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & TYP & "' AND ACHEAD='DUETO A/C' AND DAT<'" & TXTFROMDT.Value & "'")
P = RR1("PAY")
r = RR1("REC")
ob = P - r

Set RR5 = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & TYP & "' AND  DAT>='" & TXTFROMDT.Value & "' AND ACHEAD='DUETO A/C'  AND DAT<='" & TXTTODT.Value & "'")
pay = RR5("PAY")
rec = RR5("REC")
CB = (ob + pay) - rec
Set INS = RCC.OpenResultset("INSERT INTO SEPer values (" & SL & ",0 ,0," & rr("acno") & ",'" & TYP & "','" & DET("name") & "',''," & ob & "," & pay & "," & rec & "," & CB & ",'')")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub mi()
'On Error GoTo err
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
Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND ACNO>0 ORDER BY ACNO")
SL = 1
'PB.Value = 0
Do


'PB.Value = 'PB.Value + 5
Set DD = RCC.OpenResultset("SELECT * FROM MINEW WHERE ACNO=" & ac("ACNO"))
Set INS = RCC.OpenResultset("INSERT INTO SEPER values (" & SL & ",0,0," & DD("acno") & ",'MI','" & DD("name") & "','',0,0,0,0,0)")
ac.MoveNext
SL = SL + 1
Loop Until ac.EOF

Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM SEPER ORDER BY ACNO")
Do
Set AC1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MI LOAN A/C'  and acno= " & ac("acno"))
Set EE = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MI LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
P = EE("pay")
 r = EE("REC")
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
err:
If err.Number = 40009 Then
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
'PB.Value = 0
Do

'PB.Value = 'PB.Value + 5
Set DD = RCC.OpenResultset("INSERT INTO DAYBOOK(ACNO,ACHEAD,RECEIPT,PAYMENT,STS,DAT) VALUES(" & ac("ACNO") & ",'MI LOAN A/C',0,0,'D','" & RA & "')")
Set rr = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & ac("ACNO"))
pay = rr("PAY")
rec = rr("REC")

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
'PB.Value = 0
Set DD = RCC.OpenResultset("INSeRT INTO DAYBOOK(ACNO,ACHEAD,RECEIPT,PAYMENT,STS,DAT) VALUES(" & ac("ACNO") & ",'MI LOAN A/C',0,0,'D','" & RA & "')")

Do
'PB.Value = 'PB.Value + 5
Set rr = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "' AND ACNO=" & ac("ACNO"))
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
Dim M, k
Dim ww
Dim ABCDE As rdoResultset
Dim EFG As rdoResultset
Dim aq As Integer
Dim ADT As rdoResultset
Dim DATT
Dim UQY, TS
Set rr = RCC.OpenResultset("SELECT * FROM SEP_AREA WHERE BAL>0 order by acno", rdOpenDynamic)
rr.MoveFirst
''PB.Value = 0
b = 0
Do

''PB.Value = 'PB.Value + 5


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
On Error GoTo err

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
Dim DD1 As rdoResultset
Dim actamt, root, AREA, GRNAME, PHNO
Dim DT
Dim regg, makee
'Set DD = RCC.OpenResultset("inseRT into daybook (achead,payment,receipt,sts) values('MI LOAN A/C',0,0,'D')")
Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND ACNO>0 ORDER BY ACNO")
SL = 1
'PB.Value = 0

Do

'PB.Value = 'PB.Value + 5
Set DD = RCC.OpenResultset("SELECT * FROM MINEW WHERE ACNO=" & ac("ACNO"))
actamt = DD("amt")
root = DD("root")
AREA = DD("area")
regg = ""
makee = ""
GRNAME = DD("GRNAME")
PHNO = DD("PH")

Set INS = RCC.OpenResultset("INSeRT INTO SEP_area values (" & SL & ",0,0," & DD("acno") & ",'MI','" & DD("name") & "','',0,0,0,0,0," & actamt & ",'" & root & "','" & AREA & "','" & regg & "','" & makee & "','" & GRNAME & "','" & PHNO & "','','')")
ac.MoveNext
SL = SL + 1
Loop Until ac.EOF

Set ac = RCC.OpenResultset("SELECT DISTINCT ACNO  FROM SEP_AREA ORDER BY ACNO")
Do
Set AC1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MI LOAN A/C'  and acno= " & ac("ACNO"))
Set EE = RCC.OpenResultset("SELECT NVL(sum(payment),0) AS PAY,NVL(sum(receipt),0) AS REC FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND dat <='" & TXTTODT.Value & "' and  ACHEAD='MI LOAN A/C' AND ACNO=" & ac("ACNO") & " ORDER BY ACNO")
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
err:
If err.Number = 40009 Then
Call mi_area1
End If

End Sub

Private Sub ProgressBar1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub Timer1_Timer()
End Sub


