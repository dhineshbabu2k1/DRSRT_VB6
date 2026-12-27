VERSION 5.00
Begin VB.Form repcoin 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "COIN VAR"
   ClientHeight    =   2625
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5490
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2625
   ScaleWidth      =   5490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox TXTSYS 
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
      ItemData        =   "COIN.frx":0000
      Left            =   1800
      List            =   "COIN.frx":0010
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   240
      Width           =   2655
   End
   Begin VB.TextBox txtdate 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   645
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   840
      Width           =   2655
   End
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
      Top             =   2040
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
      Left            =   3000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2040
      Width           =   1035
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "System :"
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
      Height          =   375
      Left            =   360
      TabIndex        =   6
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   840
      TabIndex        =   3
      Top             =   840
      Width           =   825
   End
   Begin VB.Label l 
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
      ForeColor       =   &H00404040&
      Height          =   195
      Left            =   2520
      TabIndex        =   2
      Top             =   1560
      Width           =   1515
   End
End
Attribute VB_Name = "repcoin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ww
Dim rr As rdoResultset
'DIM RE AS  rdoEnvironment

Private Sub Command1_Click()

End Sub


Private Sub cmdexit_Click()
Unload Me
main.Show
End Sub


Private Sub cmdok_Click()
On Local Error Resume Next

Dim A1 As rdoResultset, A2 As rdoResultset, A3 As rdoResultset, A4 As rdoResultset, A5 As rdoResultset, A6 As rdoResultset, A7 As rdoResultset, A8 As rdoResultset, A9 As rdoResultset, A10 As rdoResultset, A11 As rdoResultset
Dim B1 As rdoResultset, B2 As rdoResultset, B3 As rdoResultset, B4 As rdoResultset, B5 As rdoResultset, B6 As rdoResultset, B7 As rdoResultset, B8 As rdoResultset, B9 As rdoResultset, B10 As rdoResultset, B11 As rdoResultset
Dim C1 As rdoResultset, C2 As rdoResultset, C3 As rdoResultset, C4 As rdoResultset, C5 As rdoResultset, C6 As rdoResultset, C7 As rdoResultset, C8 As rdoResultset, C9 As rdoResultset, C10 As rdoResultset, C11 As rdoResultset
'Dim B1, B2, B3, B4, B5, B6, B7, B8, B9, B10, B11, C1, C2, C3, C4, C5, C6, C7, C8, C9, C10, C11
Dim r, P, w, WHR, gt ', OOB,ASD,LOC,GT,Q
Dim RRDB As rdoResultset, rr As rdoResultset, RR1 As rdoResultset, OPD As rdoResultset, TPO As rdoResultset, TRO As rdoResultset, TPN As rdoResultset, TRN As rdoResultset
Dim OTSYSAMT As rdoResultset, OTSAMT

'If TXTSYS.Text = "REC" Or TXTSYS.Text = "PAY" Or TXTSYS.Text = "ALL" Then

WHR = ""

Set RRDB = RCC.OpenResultset("SELECT MAX(DAT) AS DBDT FROM DAYBOOK WHERE DAT IS NOT NULL")
Set OPD = RCC.OpenResultset("SELECT nvl(sum(receipt-payment),0) as ob FROM daybook where dat<'" & RRDB!DBDT & "'")
Set RR1 = RCC.OpenResultset("SELECT nvl(sum(receipt),0) as rec,nvl(sum(payment),0) as pay from daybook where dat='" & RRDB!DBDT & "'")
OTSAMT = 0
If TXTSYS.Text = "REC" Or TXTSYS.Text = "ALL2" Then
WHR = " AND SYSNAM='PAYSYS'"
ElseIf TXTSYS.Text = "PAY" Then
WHR = " AND SYSNAM='RECSYS'"
End If

If TXTSYS.Text = "REC" Or TXTSYS.Text = "PAY" Or TXTSYS.Text = "ALL2" Then
Set B1 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=1" & WHR)
Set B2 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT,NVL(sum(LOCKER),0) AS LOCKER from coin where slno=2" & WHR)
Set B3 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=3" & WHR)
Set B4 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=4" & WHR)
Set B5 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=5" & WHR)
Set B6 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=6" & WHR)
Set B7 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=7" & WHR)
Set B8 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=8" & WHR)
Set B9 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=9" & WHR)
Set B10 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM from coin where slno=10" & WHR)
Set B11 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM from coin where slno=11" & WHR)
OTSAMT = (B1!num * B1!AMT) + (B2!num * B2!AMT) + (B3!num * B3!AMT) + (B4!num * B4!AMT) + (B5!num * B5!AMT) + (B6!num * B6!AMT) + (B7!num * B7!AMT) + (B8!num * 200) + (B9!num * B9!AMT) + (B10!num * 2000) + (B11!num) + B2!LOCKER
End If

If TXTSYS.Text <> "ALL" And TXTSYS.Text <> "ALL2" Then WHR = " AND SYSNAM='" & TXTSYS.Text & "SYS'"
If TXTSYS.Text = "ALL2" Then WHR = " AND SYSNAM='RECSYS'"
'Set TRO = RCC.OpenResultset("SELECT nvl(sum(tot),0) as rec FROM COINDET where dt<'" & RRDB!DBDT & "' AND TYP='TRNSFR' AND TRNSC='Receipt'" & WHR)
'Set TPO = RCC.OpenResultset("SELECT nvl(sum(tot),0) as pay FROM COINDET where dt<'" & RRDB!DBDT & "' AND TYP='TRNSFR' AND TRNSC='Payment'" & WHR)
'
'Set TRN = RCC.OpenResultset("SELECT nvl(sum(tot),0) as rec FROM COINDET where dt='" & RRDB!DBDT & "' AND TYP='TRNSFR' AND TRNSC='Receipt'" & WHR)
'Set TPN = RCC.OpenResultset("SELECT nvl(sum(tot),0) as pay FROM COINDET where dt='" & RRDB!DBDT & "' AND TYP='TRNSFR' AND TRNSC='Payment'" & WHR)
'R = RR1("rec")

'Set paym = RCC.OpenResultset("SELECT nvl(sum(payment),0) as pay from daybook where dat='" & RRDB!DBDT & "'" & WHR)
'P = paym("pay")
'Set recp = RCC.OpenResultset("select sum(net) as net from coin")
'q = recp("net")
'Set OPD = RCC.OpenResultset("SELECT OB  FROM COIN ")
'OOB = OPD("OB")
'ASD = RR1!rec + OPD!ob
'Q = (RR1!rec + OPD!ob) - RR1!pay
'Set upd = RCC.OpenResultset("update coin set ob=" & OPD!ob & ",rec1=" & RR1!rec & ",pay1=" & RR1!pay & " ,cb=" & Q & " " & WHR)
'Set upd = RCC.OpenResultset("update coin set rec1=" & r & ",pay1=" & P & " ,cb=" & Q & " ")

Set A1 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=1" & WHR)
'B1 = A1!num")
'C1 = A1!num") * A1!amt

Set A2 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT,NVL(sum(LOCKER),0) AS LOCKER from coin where slno=2" & WHR)
'B2 = A2!num")
'LOC = A2!LOCKER")
'C2 = A2!num") * A2!amt
Set A3 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=3" & WHR)
'B3 = A3!num")
'C3 = A3!num") * A3!amt

Set A4 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=4" & WHR)
'B4 = A4!num")
'C4 = A4!num") * A4!amt

Set A5 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=5" & WHR)
'B5 = A5!num")
'C5 = A5!num") * A5!amt

Set A6 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=6" & WHR)
'B6 = A6!num")
'C6 = A6!num") * A6!amt

Set A7 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=7" & WHR)
'B7 = A7!num")
'C7 = A7!num") * A7!amt

Set A8 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=8" & WHR)
'B8 = A8!num")
'C8 = A8!num") * 200

Set A9 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=9" & WHR)
'B9 = A9!num")
'C9 = A9!num") * A9!amt

Set A10 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM from coin where slno=10" & WHR)
'B10 = A10!num")
'C10 = A10!num") * (2000)

Set A11 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM from coin where slno=11" & WHR)
'B11 = A11!num")
'C11 = A11!num") * 1

Set CMD = New Command
CMD.ActiveConnection = de.cn
'Set RR = RCC.OpenResultset("select * from coin WHERE SYSNAM IS NOT NULL " & WHR)

CMD.CommandText = "select * from coin"
CMD.CommandType = adCmdText
'repdue.Refresh

If TXTSYS.Text = "REC" Or TXTSYS.Text = "PAY" Or TXTSYS.Text = "ALL" Then
Set repcoimvar.DataSource = CMD.Execute

'repcoimvar.Sections(2).Controls("ob").Caption = OPD!ob + (TRO!rec - TPO!pay)
repcoimvar.Sections(2).Controls("ob").Caption = OPD!ob
'repcoimvar.Sections(2).Controls("rec").Caption = RR1!rec + TRN!rec
repcoimvar.Sections(2).Controls("rec").Caption = RR1!rec
'repcoimvar.Sections(2).Controls("RECTOT").Caption = RR1!rec + TRN!rec + OPD!ob + TRO!rec
repcoimvar.Sections(2).Controls("RECTOT").Caption = RR1!rec + OPD!ob
'repcoimvar.Sections(2).Controls("pay").Caption = RR1!pay + TPN!pay
repcoimvar.Sections(2).Controls("pay").Caption = RR1!pay
'repcoimvar.Sections(2).Controls("cb").Caption = (RR1!rec + TRN!rec + OPD!ob + TRO!rec) - (RR1!pay + TPN!pay + TPO!pay)
repcoimvar.Sections(2).Controls("cb").Caption = (RR1!rec + OPD!ob) - (RR1!pay)

repcoimvar.Sections(2).Controls("n1000").Caption = A1!num
repcoimvar.Sections(2).Controls("a1000").Caption = A1!num * A1!AMT
repcoimvar.Sections(2).Controls("n500").Caption = A2!num
repcoimvar.Sections(2).Controls("a500").Caption = A2!num * A2!AMT
repcoimvar.Sections(2).Controls("n100").Caption = A3!num
repcoimvar.Sections(2).Controls("a100").Caption = A3!num * A3!AMT
repcoimvar.Sections(2).Controls("n50").Caption = A4!num
repcoimvar.Sections(2).Controls("a50").Caption = A4!num * A4!AMT


repcoimvar.Sections(2).Controls("n20").Caption = A5!num
repcoimvar.Sections(2).Controls("a20").Caption = A5!num * A5!AMT
repcoimvar.Sections(2).Controls("n10").Caption = A6!num
repcoimvar.Sections(2).Controls("a10").Caption = A6!num * A6!AMT

repcoimvar.Sections(2).Controls("n5").Caption = A7!num
repcoimvar.Sections(2).Controls("a5").Caption = A7!num * A7!AMT
repcoimvar.Sections(2).Controls("n2").Caption = A8!num
repcoimvar.Sections(2).Controls("a2").Caption = A8!num * 200
repcoimvar.Sections(2).Controls("n1").Caption = A9!num
repcoimvar.Sections(2).Controls("a1").Caption = A9!num * A9!AMT
repcoimvar.Sections(2).Controls("n50p").Caption = A10!num
repcoimvar.Sections(2).Controls("a50p").Caption = A10!num * 2000
repcoimvar.Sections(2).Controls("n25p").Caption = A11!num
repcoimvar.Sections(2).Controls("a25p").Caption = A11!num
repcoimvar.Sections(2).Controls("ALOC").Caption = A2!LOCKER
'repcoimvar.Sections(2).Controls("LBLSYS").Caption = ""
repcoimvar.Sections(2).Controls("LBLSYSAMT").Caption = OTSAMT
repcoimvar.Sections(2).Controls("LBLTHIS").Caption = (A1!num * A1!AMT) + (A2!num * A2!AMT) + (A3!num * A3!AMT) + (A4!num * A4!AMT) + (A5!num * A5!AMT) + (A6!num * A6!AMT) + (A7!num * A7!AMT) + (A8!num * 200) + (A9!num * A9!AMT) + (A10!num * 2000) + (A11!num) + A2!LOCKER

'GT = (A1!num * A1!amt) + (A2!num * A2!amt) + (A3!num * A3!amt) + (A4!num * A4!amt) + (A5!num * A5!amt) + (A6!num * A6!amt) + (A7!num * A7!amt) + (A8!num * A8!amt) + (A9!num * A9!amt) + (A10!num * A10!amt) + (A11!num * A11!amt) + A2!LOCKER

'repcoimvar.Sections(2).Controls("grand").Caption = (A1!num * A1!amt) + (A2!num * A2!amt) + (A3!num * A3!amt) + (A4!num * A4!amt) + (A5!num * A5!amt) + (A6!num * A6!amt) + (A7!num * A7!amt) + (A8!num * 200) + (A9!num * A9!amt) + (A10!num * 2000) + (A11!num) + A2!LOCKER
repcoimvar.Sections(2).Controls("grand").Caption = (A1!num * A1!AMT) + (A2!num * A2!AMT) + (A3!num * A3!AMT) + (A4!num * A4!AMT) + (A5!num * A5!AMT) + (A6!num * A6!AMT) + (A7!num * A7!AMT) + (A8!num * 200) + (A9!num * A9!AMT) + (A10!num * 2000) + (A11!num) + A2!LOCKER + OTSAMT

amountinrupees = (RR1!rec + OPD!ob) - (RR1!pay)
Call amtinwords.PINT
repcoimvar.Sections(2).Controls("RUPEES").Caption = suma

repcoimvar.Sections(2).Controls("TODT").Caption = RRDB!DBDT - 1
repcoimvar.Sections(2).Controls("FROMDT").Caption = RRDB!DBDT
repcoimvar.Sections(2).Controls("LBLUSR").Caption = fmlogin.txtUser & " " & SYSNAM
repcoimvar.Sections(2).Controls("LBLSYSNM").Caption = TXTSYS
'repcoimvar.Sections(2).Controls("TODT").Caption = DTT
'repcoimvar.Sections(2).Controls("FROMDT").Caption = Label1.Caption
repcoimvar.Show
ElseIf TXTSYS.Text = "ALL2" Then
WHR = " AND SYSNAM<>'PAYSYS' AND SYSNAM<>'RECSYS'"

Set C1 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=1" & WHR)
Set C2 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT,NVL(sum(LOCKER),0) AS LOCKER from coin where slno=2" & WHR)
Set C3 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=3" & WHR)
Set C4 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=4" & WHR)
Set C5 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=5" & WHR)
Set C6 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=6" & WHR)
Set C7 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=7" & WHR)
Set C8 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=8" & WHR)
Set C9 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM,NVL(MAX(AMT),0) AS AMT from coin where slno=9" & WHR)
Set C10 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM from coin where slno=10" & WHR)
Set C11 = RCC.OpenResultset("select NVL(sum(NUM),0) AS NUM from coin where slno=11" & WHR)
OTSAMT = (C1!num * C1!AMT) + (C2!num * C2!AMT) + (C3!num * C3!AMT) + (C4!num * C4!AMT) + (C5!num * C5!AMT) + (C6!num * C6!AMT) + (C7!num * C7!AMT) + (C8!num * 200) + (C9!num * C9!AMT) + (C10!num * 2000) + (C11!num) + C2!LOCKER

Set RPTCOINVAR.DataSource = CMD.Execute
'rptcoinvar.Sections(2).Controls("ob").Caption = OPD!ob + (TRO!rec - TPO!pay)
RPTCOINVAR.Sections(2).Controls("ob").Caption = OPD!ob
'rptcoinvar.Sections(2).Controls("rec").Caption = RR1!rec + TRN!rec
RPTCOINVAR.Sections(2).Controls("rec").Caption = RR1!rec
'rptcoinvar.Sections(2).Controls("RECTOT").Caption = RR1!rec + TRN!rec + OPD!ob + TRO!rec
RPTCOINVAR.Sections(2).Controls("RECTOT").Caption = RR1!rec + OPD!ob
'rptcoinvar.Sections(2).Controls("pay").Caption = RR1!pay + TPN!pay
RPTCOINVAR.Sections(2).Controls("pay").Caption = RR1!pay
'rptcoinvar.Sections(2).Controls("cb").Caption = (RR1!rec + TRN!rec + OPD!ob + TRO!rec) - (RR1!pay + TPN!pay + TPO!pay)
RPTCOINVAR.Sections(2).Controls("cb").Caption = (RR1!rec + OPD!ob) - (RR1!pay)

RPTCOINVAR.Sections(2).Controls("n1000").Caption = A1!num
RPTCOINVAR.Sections(2).Controls("a1000").Caption = A1!num * A1!AMT
RPTCOINVAR.Sections(2).Controls("n500").Caption = A2!num
RPTCOINVAR.Sections(2).Controls("a500").Caption = A2!num * A2!AMT
RPTCOINVAR.Sections(2).Controls("n100").Caption = A3!num
RPTCOINVAR.Sections(2).Controls("a100").Caption = A3!num * A3!AMT
RPTCOINVAR.Sections(2).Controls("n50").Caption = A4!num
RPTCOINVAR.Sections(2).Controls("a50").Caption = A4!num * A4!AMT


RPTCOINVAR.Sections(2).Controls("n20").Caption = A5!num
RPTCOINVAR.Sections(2).Controls("a20").Caption = A5!num * A5!AMT
RPTCOINVAR.Sections(2).Controls("n10").Caption = A6!num
RPTCOINVAR.Sections(2).Controls("a10").Caption = A6!num * A6!AMT

RPTCOINVAR.Sections(2).Controls("n5").Caption = A7!num
RPTCOINVAR.Sections(2).Controls("a5").Caption = A7!num * A7!AMT
RPTCOINVAR.Sections(2).Controls("n2").Caption = A8!num
RPTCOINVAR.Sections(2).Controls("a2").Caption = A8!num * 200
RPTCOINVAR.Sections(2).Controls("n1").Caption = A9!num
RPTCOINVAR.Sections(2).Controls("a1").Caption = A9!num * A9!AMT
RPTCOINVAR.Sections(2).Controls("n50p").Caption = A10!num
RPTCOINVAR.Sections(2).Controls("a50p").Caption = A10!num * 2000
RPTCOINVAR.Sections(2).Controls("n25p").Caption = A11!num
RPTCOINVAR.Sections(2).Controls("a25p").Caption = A11!num

RPTCOINVAR.Sections(2).Controls("n1000b").Caption = B1!num
RPTCOINVAR.Sections(2).Controls("a1000b").Caption = B1!num * B1!AMT
RPTCOINVAR.Sections(2).Controls("n500b").Caption = B2!num
RPTCOINVAR.Sections(2).Controls("a500b").Caption = B2!num * B2!AMT
RPTCOINVAR.Sections(2).Controls("n100b").Caption = B3!num
RPTCOINVAR.Sections(2).Controls("a100b").Caption = B3!num * B3!AMT
RPTCOINVAR.Sections(2).Controls("n50b").Caption = B4!num
RPTCOINVAR.Sections(2).Controls("a50b").Caption = B4!num * B4!AMT


RPTCOINVAR.Sections(2).Controls("n20b").Caption = B5!num
RPTCOINVAR.Sections(2).Controls("a20b").Caption = B5!num * B5!AMT
RPTCOINVAR.Sections(2).Controls("n10b").Caption = B6!num
RPTCOINVAR.Sections(2).Controls("a10b").Caption = B6!num * B6!AMT

RPTCOINVAR.Sections(2).Controls("n5b").Caption = B7!num
RPTCOINVAR.Sections(2).Controls("a5b").Caption = B7!num * B7!AMT
RPTCOINVAR.Sections(2).Controls("n2b").Caption = B8!num
RPTCOINVAR.Sections(2).Controls("a2b").Caption = B8!num * 200
RPTCOINVAR.Sections(2).Controls("n1b").Caption = B9!num
RPTCOINVAR.Sections(2).Controls("a1b").Caption = B9!num * B9!AMT
RPTCOINVAR.Sections(2).Controls("n50pb").Caption = B10!num
RPTCOINVAR.Sections(2).Controls("a50pb").Caption = B10!num * 2000
RPTCOINVAR.Sections(2).Controls("n25pb").Caption = B11!num
RPTCOINVAR.Sections(2).Controls("a25pb").Caption = B11!num



RPTCOINVAR.Sections(2).Controls("AbLOC").Caption = A2!LOCKER + B2!LOCKER


'rptcoinvar.Sections(2).Controls("LBLSYS").Caption = ""
RPTCOINVAR.Sections(2).Controls("LBLSYSAMT").Caption = OTSAMT

'GT = (A1!num * A1!amt) + (A2!num * A2!amt) + (A3!num * A3!amt) + (A4!num * A4!amt) + (A5!num * A5!amt) + (A6!num * A6!amt) + (A7!num * A7!amt) + (A8!num * A8!amt) + (A9!num * A9!amt) + (A10!num * A10!amt) + (A11!num * A11!amt) + A2!LOCKER
gt = (A1!num * A1!AMT) + (A2!num * A2!AMT) + (A3!num * A3!AMT) + (A4!num * A4!AMT) + (A5!num * A5!AMT) + (A6!num * A6!AMT) + (A7!num * A7!AMT) + (A8!num * 200) + (A9!num * A9!AMT) + (A10!num * 2000) + (A11!num) + A2!LOCKER
RPTCOINVAR.Sections(2).Controls("LBLRTOT").Caption = gt
RPTCOINVAR.Sections(2).Controls("LBLPTOT").Caption = (B1!num * B1!AMT) + (B2!num * B2!AMT) + (B3!num * B3!AMT) + (B4!num * B4!AMT) + (B5!num * B5!AMT) + (B6!num * B6!AMT) + (B7!num * B7!AMT) + (B8!num * 200) + (B9!num * B9!AMT) + (B10!num * 2000) + (B11!num) + B2!LOCKER
gt = (gt) + (B1!num * B1!AMT) + (B2!num * B2!AMT) + (B3!num * B3!AMT) + (B4!num * B4!AMT) + (B5!num * B5!AMT) + (B6!num * B6!AMT) + (B7!num * B7!AMT) + (B8!num * 200) + (B9!num * B9!AMT) + (B10!num * 2000) + (B11!num) + B2!LOCKER

RPTCOINVAR.Sections(2).Controls("grand").Caption = gt + OTSAMT


amountinrupees = gt + OTSAMT
Call amtinwords.PINT
RPTCOINVAR.Sections(2).Controls("RUPEES").Caption = suma
'rptcoinvar.Sections(2).Controls("RUPEES").Caption = CRupees((RR1!rec + OPD!ob) - RR1!pay)

RPTCOINVAR.Sections(2).Controls("TODT").Caption = RRDB!DBDT - 1
RPTCOINVAR.Sections(2).Controls("FROMDT").Caption = RRDB!DBDT
RPTCOINVAR.Sections(2).Controls("LBLUSR").Caption = fmlogin.txtUser & " " & SYSNAM
'rptcoinvar.Sections(2).Controls("TODT").Caption = DTT
'rptcoinvar.Sections(2).Controls("FROMDT").Caption = Label1.Caption

RPTCOINVAR.Show
End If

End Sub

Private Sub Form_Load()
TXTSYS.Text = "ALL"
txtdate.Text = Format(Now, "dd-mmm-yy")
Call MDL.rdoconn
TXTSYS.Text = Left(SYSNAM, 3)

End Sub




Private Sub Form_Unload(Cancel As Integer)
'de.cn.close
Unload Me
End Sub

