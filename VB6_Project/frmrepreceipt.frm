VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmrepreceipt 
   BackColor       =   &H00C0FFC0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Receipts"
   ClientHeight    =   3600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4530
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   4530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Left            =   2040
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2160
      Width           =   975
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
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2160
      Width           =   975
   End
   Begin VB.Timer time 
      Interval        =   100
      Left            =   960
      Top             =   2280
   End
   Begin MSComctlLib.ProgressBar PB 
      Height          =   255
      Left            =   960
      TabIndex        =   7
      Top             =   2760
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   1800
      TabIndex        =   0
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
      Format          =   126812161
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   1800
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
      Format          =   126812161
      CurrentDate     =   41048
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFC0&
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
      Left            =   2400
      TabIndex        =   4
      Top             =   1800
      Width           =   1515
   End
   Begin VB.Label Label1 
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
      Left            =   600
      TabIndex        =   6
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label Label2 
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
      Left            =   480
      TabIndex        =   5
      Top             =   600
      Width           =   1215
   End
End
Attribute VB_Name = "frmrepreceipt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim DT
Dim CMD As Command
'DIM RE AS  rdoEnvironment
Dim KAT

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()


Dim q As Date
Dim r As Date
Dim D
Dim DEL As rdoResultset
Me.MousePointer = 14


'q = Format(TxtTODT.VALUE, "m/d/yy")
q = TXTTODT.Value
D = Format(q + 1, "dd-mmm-yy")

Set DEL = RCC.OpenResultset("DELETE FROM REPRECEIPTS")
DT = Format(TXTFROMDT.Value, "dd-mmm-yy")
PB.Visible = True
Do

PB.Value = PB.Value + 0.001
Call CAP
Call rAtloan
Call rtloan
Call miloan
Call IOBSB
'Call INDIA
Call BANK1
'Call BANK2
'Call IOBCA
Call dueby
Call dueto
Call RATINT
Call RTINT
Call MIINT
Call WFINT
Call DOC
Call MISSINC
Call TOT
r = DT
'r = Format(DT, "m/d/yy")
DT = Format(r + 1, "dd-mmm-yy")
Loop Until DT = D

Call ob

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from REPRECEIPTS order by dat"
CMD.CommandType = adCmdText
Set repreceipts.DataSource = CMD.Execute
repreceipts.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
repreceipts.Sections(2).Controls("TODT").Caption = TXTTODT.Value
repreceipts.Show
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

Private Sub CAP()
On Error GoTo err
Dim KAT

Dim rr As rdoResultset
Dim INS As rdoResultset
Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE  (bookmark ='EMPADVRET' or BOOKMARK='CAPITAL A/C' OR BOOKMARK='FURNITURE A/C' OR BOOKMARK='VEHICLE A/C' OR BOOKMARK='ADVANCE A/C' OR BOOKMARK='COMPANY DEPOSIT A/C' OR BOOKMARK='EMPADV') AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("insert into repRECEIPTS(dat,BANK2) values('" & DT & "'," & KAT & ")")
'Call rtloan
Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("insert into repRECEIPTS(dat,BANK2) values('" & DT & "'," & KAT & ")")
'Call rtloan


End Sub

Private Sub rAtloan()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='MF LOAN A/C' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET RATLOAN=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET RATLOAN=0 WHERE DAT='" & DT & "'")

End Sub


Private Sub rtloan()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE (BOOKMARK='DF LOAN A/C' OR BOOKMARK='RAF LOAN A/C') AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET RTLOAN=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET RTLOAN=0 WHERE DAT='" & DT & "'")

End Sub

Private Sub WF()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='WF LOAN A/C' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET BANK1=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET BANK1=0 WHERE DAT='" & DT & "'")

End Sub


Private Sub miloan()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='MI LOAN A/C' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET MILOAN=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET MILOAN=0 WHERE DAT='" & DT & "'")


End Sub

Private Sub IOBSB()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE ACHEAD='BANK A/C' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET IOBSB=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET IOBSB=0 WHERE DAT='" & DT & "'")

End Sub

Private Sub INDIA()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='BANK OF INDIA' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET INDIA=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET INDIA=0 WHERE DAT='" & DT & "'")

End Sub
Private Sub BANK1()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='WF LOAN A/C' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET BANK1=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET BANK1=0 WHERE DAT='" & DT & "'")

End Sub
Private Sub BANK2()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='BANK2' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET BANK2=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET BANK2=0 WHERE DAT='" & DT & "'")

End Sub
Private Sub IOBCA()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='I.O.B C/A' AND DAT='" & DT & "'")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET IOBCA=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET IOBCA=0 WHERE DAT='" & DT & "'")

End Sub


Private Sub dueby()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='DUEBY A/C' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET DUEBY=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET DUEBY=0 WHERE DAT='" & DT & "'")

End Sub

Private Sub dueto()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='DUETO A/C' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET DUETO=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET DUETO=0 WHERE DAT='" & DT & "'")
'Call INTPAID

End Sub

Private Sub RATINT()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='MF INTEREST' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET RATINT=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET RATINT=0 WHERE DAT='" & DT & "'")


End Sub


Private Sub RTINT()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE (BOOKMARK='DF INTEREST'  OR BOOKMARK='RAF INTEREST') AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET RTINT=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET RTINT=0 WHERE DAT='" & DT & "'")


End Sub

Private Sub MIINT()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='MI INTEREST' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET MIINT=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET MIINT=0 WHERE DAT='" & DT & "'")
'Call EXP

End Sub

Private Sub WFINT()
On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='WF INTEREST' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET DUETOINT=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPreceipts SET DUETOINT=0 WHERE DAT='" & DT & "'")


End Sub
Private Sub DOC()

On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE BOOKMARK='DOCUMENT CHARGE' AND DAT='" & DT & "' ")
KAT = rr("PAY")
Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET DOC=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPreceipts SET DOC=0 WHERE DAT='" & DT & "'")
End Sub
Private Sub MISSINC()

On Error GoTo err
Dim rr As rdoResultset
Dim INS As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE  DAT='" & DT & "'  AND BOOKMARK<>'DF INTEREST' AND BOOKMARK<>'MI INTEREST' AND BOOKMARK<>'WF INTEREST' AND BOOKMARK<>'MF INTEREST' AND BOOKMARK<>'DOCUMENT CHARGE' AND ACHEAD='MISS INCOME A/C'")
If rr("PAY") <> "" Then
KAT = rr("PAY")
Else
KAT = 0
End If

Set INS = RCC.OpenResultset("UPDATE REPRECEIPTS SET MISSINC=" & KAT & " WHERE DAT='" & DT & "'")

Exit Sub
err:
KAT = 0
Set INS = RCC.OpenResultset("UPDATE REPreceipts SET MISSINC=0 WHERE DAT='" & DT & "'")

End Sub

Private Sub TOT()
'On Error GoTo ERR
Dim rr As rdoResultset
Dim INS As rdoResultset
Dim TOT
Dim D
Dim q As Date
Dim r As Date


Set rr = RCC.OpenResultset("select * from repRECEIPTS where dat='" & DT & "'")

TOT = rr("BANK2") + rr("BANK1") + Val(rr("ratloan")) + rr("rtloan") + rr("miloan") + rr("iobsb") + rr("dueby") + rr("dueto") + rr("RATINT") + rr("RTINT") + rr("MIINT") + rr("DUETOINT") + rr("DOC") + rr("MISSINC")


Set INS = RCC.OpenResultset("update repRECEIPTS set tot=" & TOT & " where dat='" & DT & "'")



End Sub



Private Sub ProgressBar1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

End Sub

Private Sub ob()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim r, P, b
Dim INS As rdoResultset
Dim SU As rdoResultset
Dim N
Dim NT As rdoResultset

Set rr = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as pay from daybook where dat<'" & TXTFROMDT.Value & "'")
Set RR1 = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where dat<'" & TXTFROMDT.Value & "'")
r = RR1("rec")
P = rr("pay")
If r - P <> "" Then
b = r - P
Else
b = 1
End If

Set INS = RCC.OpenResultset("insert into repreceipts(ob) values(" & b & ")")
Set SU = RCC.OpenResultset("select sum(tot) as tot from repreceipts")

N = SU("tot") + b
Set NT = RCC.OpenResultset("insert into repreceipts(ntot)  values(" & N & ")")

End Sub

