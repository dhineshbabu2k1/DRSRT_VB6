VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMTRIAL 
   BackColor       =   &H00C0FFC0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Trial Balance"
   ClientHeight    =   3375
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4545
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3375
   ScaleWidth      =   4545
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Left            =   1560
      Style           =   1  'Graphical
      TabIndex        =   2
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
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2160
      Width           =   975
   End
   Begin VB.Timer time 
      Interval        =   100
      Left            =   1200
      Top             =   2160
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   2040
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
      Left            =   2040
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
      Height          =   240
      Left            =   840
      TabIndex        =   4
      Top             =   1080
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
      Height          =   240
      Left            =   720
      TabIndex        =   5
      Top             =   480
      Width           =   1215
   End
End
Attribute VB_Name = "FRMTRIAL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CMD As Command
'DIM RE AS  rdoEnvironment
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim INS As rdoResultset

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub cmdok_Click()
Dim del1 As rdoResultset

Dim DEL As rdoResultset

Set DEL = RCC.OpenResultset("DELETE FROM REPTRIAL")
'pb.Visible = True
Call SHARE

Call rat
Call WF
Call DF
Call RAF
Call dueto
Call dueby
Call mi
Call IOBSB
Call MISS
Call INTPAID
Call ADV
Call FUR
Call VEH
Call WRADV
Call ob

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from REPTRIAL order by SL"
CMD.CommandType = adCmdText
Set reptrial.DataSource = CMD.Execute
reptrial.Sections(2).Controls(3).Caption = TXTTODT.Value
reptrial.Sections(2).Controls(1).Caption = TXTFROMDT.Value
reptrial.Show
Me.MousePointer = 1
Set del1 = RCC.OpenResultset("delete from daybook where sts='D'")

'PB.Visible = False

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
'de.cn.open "dsn=DSNRF;addrivernoprompt,rsn=daybook;", "RT", "KAT"
'pb.Visible = False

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

Private Sub rat()
On Error GoTo err
Dim rec As Currency
Dim pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','MF LOAN A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where bookmark='MF LOAN A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' ")
rec = rr("REC")
Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where bookmark='MF LOAN A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' ")
pay = RR1("PAY")
Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (2,'MF LOAN A/C'," & rec & ",'MF LOAN A/C '," & pay & ")")
Exit Sub
err:
MsgBox err.Description
TXTFROMDT.SetFocus


End Sub
Private Sub WF()
On Error GoTo err
Dim rec As Currency
Dim pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','WF LOAN A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where bookmark='WF LOAN A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' ")
rec = rr("REC")
Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where bookmark='WF LOAN A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' ")
pay = RR1("PAY")
Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (3,'WF LOAN A/C'," & rec & ",'WF LOAN A/C '," & pay & ")")
Exit Sub
err:
MsgBox err.Description
TXTFROMDT.SetFocus


End Sub
Private Sub SHARE()

Dim rec, pay As Currency

Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,ACHEAD,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','CAPITAL A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='CAPITAL A/C' ")
If rr("REC") <> "" Then
rec = rr("REC")
Else
rec = 0
End If

Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='CAPITAL A/C' ")
If RR1("PAY") <> "" Then
pay = RR1("PAY")
Else
pay = 0
End If

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (1,'CAPITAL A/C'," & rec & ",'CAPITAL A/C '," & pay & ")")


End Sub

Private Sub DF()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','DF LOAN A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='DF LOAN A/C' ")
If rr("REC") <> "" Then
rec = rr("REC")
Else
rec = 0
End If

Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='DF LOAN A/C' ")
If RR1("PAY") <> "" Then
pay = RR1("PAY")
Else
pay = 0
End If

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (3,'DF LOAN A/C'," & rec & ",'DF LOAN A/C '," & pay & ")")
End Sub
Private Sub RAF()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','RAF LOAN A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='RAF LOAN A/C' ")
If rr("REC") <> "" Then
rec = rr("REC")
Else
rec = 0
End If

Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='RAF LOAN A/C' ")
If RR1("PAY") <> "" Then
pay = RR1("PAY")
Else
pay = 0
End If

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (3,'RAF LOAN A/C'," & rec & ",'RAF LOAN A/C '," & pay & ")")
End Sub

Private Sub mi()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','MI LOAN A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='MI LOAN A/C' ")
If rr("REC") <> "" Then
rec = rr("REC")
Else
rec = 0
End If

Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='MI LOAN A/C' ")
If RR1("PAY") <> "" Then
pay = RR1("PAY")
Else
pay = 0
End If

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (4,'MI LOAN A/C'," & rec & ",'MI LOAN A/C '," & pay & ")")
End Sub

Private Sub dueby()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','DUEBY A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='DUEBY A/C' ")
If rr("REC") <> "" Then
rec = rr("REC")
Else
rec = 0
End If

Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='DUEBY A/C' ")
If RR1("PAY") <> "" Then
pay = RR1("PAY")
Else
pay = 0
End If

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (4,'DUEBY A/C'," & rec & ",'DUEBY A/C '," & pay & ")")
End Sub

Private Sub dueto()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','DUETO A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='DUETO A/C' ")
If rr("REC") <> "" Then
rec = rr("REC")
Else
rec = 0
End If

Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='DUETO A/C' ")
If RR1("PAY") <> "" Then
pay = RR1("PAY")
Else
pay = 0
End If

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (5,'DUETO A/C'," & rec & ",'DUETO A/C '," & pay & ")")

End Sub

Private Sub IOBSB()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,ACHEAD,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','BANK A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='BANK A/C'")
rec = rr("REC")
Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='BANK A/C'")
pay = RR1("PAY")
Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (6,'BANK A/C'," & rec & ",'BANK A/C'," & pay & ")")
End Sub
Private Sub DEBIT()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','DEBIT A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='DEBIT A/C'")
rec = rr("REC")
Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='DEBIT A/C'")
pay = RR1("PAY")
Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (8,'DEBIT A/C'," & rec & ",'DEBIT A/C'," & pay & ")")
End Sub
Private Sub BANK1()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','BANK1','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='BANK1'")
rec = rr("REC")
Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='BANK1'")
pay = RR1("PAY")
Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (9,'BANK1'," & rec & ",'BANK1'," & pay & ")")
End Sub
Private Sub BANK2()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','BANK2','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='BANK2'")
rec = rr("REC")
Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='BANK2'")
pay = RR1("PAY")
Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (10,'BANK2'," & rec & ",'BANK2'," & pay & ")")
End Sub

Private Sub IOBCA()
Dim rec, pay ' As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','I.O.B C/A','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='I.O.B C/A'")
rec = rr("REC")
Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='I.O.B C/A'")
pay = RR1("PAY")
Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (7,'I.O.B C/A'," & rec & ",'I.O.B C/A'," & pay & ")")
End Sub
Private Sub WRADV()
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,bookmark,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','I.O.B C/A','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec,NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='EMP ADVANCE A/C'")
'Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND bookmark='I.O.B C/A'")
Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (16,'EMP ADVANCE A/C'," & rr!rec & ",'EMP ADVANCE A/C'," & rr!pay & ")")
End Sub
Private Sub ADV()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,ACHEAD,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','ADVANCE A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='ADVANCE A/C'")
If rr("REC") <> "" Then
rec = rr("REC")
Else
rec = 0
End If

Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='ADVANCE A/C'")
If RR1("PAY") <> "" Then
pay = RR1("PAY")
Else
pay = 0
End If

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (12,'Advance A/C'," & rec & ",'ADVANCE A/C'," & pay & ")")
End Sub
Private Sub FUR()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,ACHEAD,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','FURNITURE A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='FURNITURE A/C'")
If rr("REC") <> "" Then
rec = rr("REC")
Else
rec = 0
End If

Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='FURNITURE A/C'")
If RR1("PAY") <> "" Then
pay = RR1("PAY")
Else
pay = 0
End If

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (13,'Furniture A/C'," & rec & ",'FURNITURE A/C'," & pay & ")")
End Sub

Private Sub VEH()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,ACHEAD,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','VEHICLE A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='VEHICLE A/C'")
If rr("REC") <> "" Then
rec = rr("REC")
Else
rec = 0
End If

Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='VEHICLE A/C'")
If RR1("PAY") <> "" Then
pay = RR1("PAY")
Else
pay = 0
End If

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (14,'VEHICLE A/C'," & rec & ",'VEHICLE A/C'," & pay & ")")
End Sub

Private Sub MISS()
Dim rec, pay As Currency
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook (DAT,achead,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','MISS INCOME A/C','D',0,0)")

Set rr = RCC.OpenResultset("select NVL(sum(receipt),0) as rec from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='MISS INCOME A/C' ")
rec = rr("REC")
Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='E AND C A/C' AND BOOKMARK<>'INT PAID'")

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (11,'MISS INCOME'," & rec & ",'E AND C A/C'," & RR1!pay & ")")
End Sub

Private Sub INTPAID()
'On Error Resume Next
Dim rec, pay, BAL As Currency
Dim INS2 As rdoResultset
Dim INS As rdoResultset
Dim INS1 As rdoResultset

'Set INS = RCC.OpenResultset("insert into daybook (DAT,ACHEAD,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','INT PAID A/C','D',0,0)")
'Set INS1 = RCC.OpenResultset("insert into daybook (DAT,ACHEAD,sts,receipt,payment) values('" & txtFROMDT.VALUE & "','E AND C A/C','D',0,0)")

'Set RR1 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as REC from daybook where  DAT>='" & txtFROMDT.VALUE & "' AND DAT<='" & txtTODT.VALUE & "' AND ACHEAD='E AND C A/C' AND BOOKMARK<>'INT PAID'")
'If RR1("REC") <> "" Then
'rec = RR1("REC")
'Else
'rec = 0
'End If
Set rr = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACHEAD='E AND C A/C' AND  BOOKMARK='INT PAID'")
'If RR("PAY") <> "" Then
pay = rr("PAY")
'Else
'pay = 0
'End If

'BAL = rec - pay


'Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (14,' ',0,'E AND C A/C '," & rec & ")")
Set INS2 = RCC.OpenResultset("INSERT INTO REPTRIAL VALUES (15,'',0,'INT PAID'," & pay & ")")

End Sub

Private Sub ob()
Dim rec, pay, BAL As Currency
Dim INS As rdoResultset
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim P, r, BA As Currency
Dim tot1 As rdoResultset
Dim tot2 As rdoResultset
Dim TOT3 As rdoResultset
Dim TOT4 As rdoResultset
Dim A, b, C, D As Currency
Dim INS1 As rdoResultset
Dim INS2 As rdoResultset
Dim KT, PT As Currency


Set tot1 = RCC.OpenResultset("SELECT SUM(RECAMT) AS REC FROM REPTRIAL")
Set tot2 = RCC.OpenResultset("SELECT SUM(PAYAMT) AS PAY FROM REPTRIAL")
A = tot1("REC")
BA = tot2("PAY")
Set INS1 = RCC.OpenResultset("INSERT INTO REPTRIAL (SL,REC,RECAMT,PAY,PAYAMT) VALUES(97,'Total'," & A & ",'Total'," & BA & ")")



Set RR1 = RCC.OpenResultset("select NVL(sum(receipt),0) as REC from daybook where  DAT<'" & TXTFROMDT.Value & "'")
If RR1("REC") <> "" Then
rec = RR1("REC")
Else
rec = 0
End If

Set rr = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT<'" & TXTFROMDT.Value & "' ")
If rr("PAY") <> "" Then
pay = rr("PAY")
Else
pay = 0
End If

BAL = rec - pay

Set RR2 = RCC.OpenResultset("select NVL(sum(receipt),0) as REC from daybook where  DAT<='" & TXTTODT.Value & "'")
r = RR2("REC")
Set RR3 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as PAY from daybook where  DAT<='" & TXTTODT.Value & "' ")
P = RR3("PAY")
b = r - P

Set INS = RCC.OpenResultset("INSERT INTO REPTRIAL(SL,REC,RECAMT,PAY,PAYAMT) VALUES (98,'Open Bal'," & BAL & ",'Close Bal'," & b & ")")

C = BAL + A
D = BA + b
Set INS2 = RCC.OpenResultset("INSERT INTO REPTRIAL (SL,REC,RECAMT,PAY,PAYAMT) VALUES(99,'Grand Total'," & C & ",'Grand Total'," & D & ")")



End Sub

