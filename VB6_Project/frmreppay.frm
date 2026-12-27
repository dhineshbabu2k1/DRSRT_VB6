VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmreppay 
   BackColor       =   &H00C0E0FF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Payments"
   ClientHeight    =   3210
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4020
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3210
   ScaleWidth      =   4020
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer time 
      Interval        =   100
      Left            =   600
      Top             =   2040
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00FFFFC0&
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
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1920
      Width           =   975
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00FFFFC0&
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
      Left            =   1440
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1920
      Width           =   975
   End
   Begin MSComctlLib.ProgressBar PB 
      Height          =   255
      Left            =   1440
      TabIndex        =   7
      Top             =   2640
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   1560
      TabIndex        =   0
      Top             =   360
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
      Left            =   1560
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
      Left            =   1800
      TabIndex        =   6
      Top             =   1560
      Width           =   1515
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
      Left            =   120
      TabIndex        =   5
      Top             =   360
      Width           =   1305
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
      Left            =   240
      TabIndex        =   4
      Top             =   1080
      Width           =   1005
   End
End
Attribute VB_Name = "frmreppay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim DT
Dim CMD As Command
'DIM RE AS  rdoEnvironment
'Dim RCC As rdoConnection
Dim KAT
Private Sub ob()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim r, P, b
Dim INS As rdoResultset
Dim SU As rdoResultset
Dim N
Dim NT As rdoResultset

Set rr = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as pay from daybook where dat<='" & TXTTODT.Value & "'")
Set RR1 = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where dat<='" & TXTTODT.Value & "'")
r = RR1("rec")
P = rr("pay")
If r - P <> "" Then
b = r - P
Else
b = 1
End If

Set INS = RCC.OpenResultset("insert into reppayments(cb) values(" & b & ")")
Set SU = RCC.OpenResultset("select sum(total) as tot from repPAYMENTS")
N = SU("tot") + b
Set NT = RCC.OpenResultset("insert into reppayments(ntot)  values(" & N & ")")

End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub cmdok_Click()
Dim q As Date
Dim r As Date
Dim D
Dim DEL As rdoResultset
Me.MousePointer = 14
q = TXTTODT.Value
'q = Format(TxtToDt, "m/d/yy")
D = Format(q + 1, "dd-mmm-yy")

Set DEL = RCC.OpenResultset("DELETE FROM REPPAYMENTS")

DT = Format(TXTFROMDT.Value, "dd-mmm-yy")
PB.Visible = True
Do

PB.Value = PB.Value + 0.001
Call rAtloan
Call rtloan
Call miloan
Call IOBSB
Call FUR
Call ADV
Call RTO
Call BANK2

Call dueby
Call dueto
Call INTPAID
Call WF
Call RENT
Call sal
Call EXP
Call TOT


r = DT
'r = Format(DT, "m/d/yy")

DT = Format(r + 1, "dd-mmm-yy")
Loop Until DT = D

Call ob

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from REPPAYMENTS order by dat"
CMD.CommandType = adCmdText
Set REPPAYMENTS.DataSource = CMD.Execute
REPPAYMENTS.Sections(2).Controls(6).Caption = TXTTODT.Value
REPPAYMENTS.Sections(2).Controls(4).Caption = TXTFROMDT.Value
REPPAYMENTS.Show
Me.MousePointer = 1
PB.Visible = False

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
'de.cn.open "dsn=DSNRF;addrivernoprompt,rsn=daybook;", "RT", "KAT"
'Text1.Text = Format(Now + 1, "dd-mmm-yy")
PB.Visible = False

TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub


Private Sub rAtloan()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset
Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE BOOKMARK='MF LOAN A/C' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("insert into reppayments(dat,ratloan) values('" & DT & "'," & KAT & ")")
'Call rtloan
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("insert into reppayments(dat,ratloan) values('" & DT & "'," & KAT & ")")
'Call rtloan


End Sub

Private Sub WF()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE BOOKMARK='WF LOAN A/C' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET BANK1=" & KAT & " WHERE DAT='" & DT & "'")
'Call miloan
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET BANK1=0 WHERE DAT='" & DT & "'")
'Call miloan

End Sub
Private Sub rtloan()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE (BOOKMARK='DF LOAN A/C' OR BOOKMARK='RAF LOAN A/C') AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET RTLOAN=" & KAT & " WHERE DAT='" & DT & "'")
'Call miloan
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET RTLOAN=0 WHERE DAT='" & DT & "'")
'Call miloan

End Sub

Private Sub miloan()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE BOOKMARK='MI LOAN A/C' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET MILOAN=" & KAT & " WHERE DAT='" & DT & "'")
'Call IOBSB
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET MILOAN=0 WHERE DAT='" & DT & "'")
'Call IOBSB

End Sub

Private Sub IOBSB()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='BANK A/C' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET IOBSB=" & KAT & " WHERE DAT='" & DT & "'")
'Call IOBCA
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET IOBSB=0 WHERE DAT='" & DT & "'")
'Call IOBCA

End Sub

Private Sub ADV()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE (ACHEAD='ADVANCE A/C' or ACHEAD='EMP ADVANCE A/C') AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET INDIA=" & KAT & " WHERE DAT='" & DT & "'")
'Call IOBCA
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET INDIA=0 WHERE DAT='" & DT & "'")
'Call IOBCA

End Sub
Private Sub RTO()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE BOOKMARK='RTO' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET BANK1=" & KAT & " WHERE DAT='" & DT & "'")
'Call IOBCA
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET BANK1=0 WHERE DAT='" & DT & "'")
'Call IOBCA

End Sub
Private Sub BANK2()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='CAPITAL A/C' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET BANK2=" & KAT & " WHERE DAT='" & DT & "'")
'Call IOBCA
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET BANK2=0 WHERE DAT='" & DT & "'")
'Call IOBCA

End Sub

Private Sub FUR()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE (ACHEAD='FURNITURE A/C' OR ACHEAD='VEHICLE A/C')  AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET IOBCA=" & KAT & " WHERE DAT='" & DT & "'")
'Call DUEBY
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET IOBCA=0 WHERE DAT='" & DT & "'")
'Call DUEBY

End Sub


Private Sub dueby()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE BOOKMARK='DUEBY A/C' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET DUEBY=" & KAT & " WHERE DAT='" & DT & "'")
'Call dueto
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET DUEBY=0 WHERE DAT='" & DT & "'")
'Call dueto

End Sub

Private Sub dueto()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE BOOKMARK='DUETO A/C' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET DUETO=" & KAT & " WHERE DAT='" & DT & "'")
'Call INTPAID
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET DUETO=0 WHERE DAT='" & DT & "'")
'Call INTPAID

End Sub

Private Sub INTPAID()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE BOOKMARK='INT PAID' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET INTPAID=" & KAT & " WHERE DAT='" & DT & "'")
'Call SAL
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET INTPAID=0 WHERE DAT='" & DT & "'")
'Call SAL

End Sub


Private Sub sal()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE BOOKMARK='SALARY' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET SALARY=" & KAT & " WHERE DAT='" & DT & "'")
'Call RENT
Exit Sub
err:
'KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET SALARY=0 WHERE DAT='" & DT & "'")
'Call RENT

End Sub

Private Sub RENT()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE BOOKMARK='RENTAL' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET RENT=" & KAT & " WHERE DAT='" & DT & "'")
'Call EXP
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET RENT=0 WHERE DAT='" & DT & "'")
'Call EXP

End Sub

Private Sub EXP()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='E AND C A/C' AND BOOKMARK<>'SALARY' AND BOOKMARK<>'RENTAL' AND BOOKMARK<>'INT PAID' AND DAT='" & DT & "'")
If rr("PAY") <> "" Then
KAT = rr("PAY")
Else
KAT = 0
End If

Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET E3=" & KAT & " WHERE DAT='" & DT & "'")
'Call TOT
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPPAYMENTS SET E3=0 WHERE DAT='" & DT & "'")
'Call TOT

End Sub


Private Sub TOT()
'On Error GoTo ERR
Dim rr As rdoResultset
Dim INS As rdoResultset
Dim TOT
Dim D
Dim q As Date
Dim r As Date


Set rr = RCC.OpenResultset("select * from reppayments where dat='" & DT & "'")

TOT = rr("ratloan") + rr("rtloan") + rr("miloan") + rr("iobsb") + rr("iobca") + rr("dueby") + rr("dueto") + rr("bank1") + rr("intpaid") + rr("salary") + rr("rent") + rr("e3") + rr("BANK2")

Set INS = RCC.OpenResultset("update reppayments set total=" & TOT & " where dat='" & DT & "'")



End Sub



Private Sub ProgressBar1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close
End Sub

