VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmbalance 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Balance Sheet"
   ClientHeight    =   3465
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form2"
   ScaleHeight     =   3465
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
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
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2640
      Width           =   1035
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
      Left            =   1440
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2640
      Width           =   975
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
      Left            =   1680
      TabIndex        =   1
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
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   360
      TabIndex        =   5
      Top             =   720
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
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   480
      TabIndex        =   4
      Top             =   1440
      Width           =   975
   End
End
Attribute VB_Name = "frmbalance"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
Dim CMD As Command

Private Sub cmdexit_Click()


Unload Me

End Sub

Private Sub cmdok_Click()
On Error Resume Next
Dim DT As Date
Dim MD, N, O
Dim DEL As rdoResultset
Dim DTT As Date
Dim FR As Date
Set DEL = RCC.OpenResultset("DELETE FROM REPBALANCE")
Me.MousePointer = 11
Call rat
Call KT

Call WF
Call RAF
Call dueto
Call mi
Call IOBSB
Call CAP


'Call BANK1
'Call BANK2
'Call IOBCA
Call dueby
Call ADV
Call WRADV
Call FUR
Call VEH
'Call SHARE
Call CASH
'Call PD
'Call DEBIT
Call NET

FR = TXTFROMDT.Value
O = Format(FR, "DD-MM-YY")

DT = TXTFROMDT.Value
MD = Format(DT - 1, "DD-MM-YY")
DTT = TXTTODT.Value
N = Format(DTT, "DD-MM-YY")

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from REPBALANCE order by SL"
CMD.CommandType = adCmdText
Set repbalance.DataSource = CMD.Execute
repbalance.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
repbalance.Sections(2).Controls("TODT").Caption = TXTTODT.Value
repbalance.Sections(2).Controls(21).Caption = N
repbalance.Sections(2).Controls(19).Caption = N

repbalance.Sections(2).Controls(22).Caption = MD
repbalance.Sections(2).Controls(20).Caption = MD

repbalance.Show
Me.MousePointer = 1



End Sub

Private Sub Form_Load()
Dim ddd
Dim e, INTPAID, MIS
Dim DT  As Date
Dim upd As rdoResultset
Dim UPD1 As rdoResultset
Dim UPD2 As rdoResultset

Dim A, b, C
Dim PRO, MEE
Dim INS As rdoResultset
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
'de.cn.open "dsn=DSNRF;addrivernoprompt,rsn=daybook;", "RT", "KAT"
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub


Private Sub rat()
On Error GoTo err
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='MF LOAN A/C' ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='MF LOAN A/C'  ")
If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - rec("rec")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='MF LOAN A/C'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='MF LOAN A/C'  ")
If P("PAY") - r("REC") <> "" Then
b = P("pay") - r("rec")
Else
b = 0
End If
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(01,'MF LOAN A/C'," & b & "," & BAL & ")")
Exit Sub
err:
MsgBox err.Description, vbOKOnly
End Sub

Private Sub RAF()
On Error GoTo err

Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='RAF LOAN A/C'")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='RAF LOAN A/C'  ")
If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - rec("rec")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='RAF LOAN A/C'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='RAF LOAN A/C'  ")
If P("PAY") - r("REC") <> "" Then
b = P("pay") - r("rec")
Else
b = 0
End If
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(5,'RAF LOAN A/C'," & b & "," & BAL & ")")
'Set rr = RCC.OpenResultset("insert into repbalance  values(3,'BANK OD A/C',0,0,03,'RAF LOAN A/C'," & b & "," & BAL & ")")
Exit Sub
err:
MsgBox err.Description, vbOKOnly
End Sub
Private Sub WF()
On Error GoTo err

Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='WF LOAN A/C'")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='WF LOAN A/C'  ")
If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - rec("rec")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='WF LOAN A/C'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='WF LOAN A/C'  ")
If P("PAY") - r("REC") <> "" Then
b = P("pay") - r("rec")
Else
b = 0
End If
Set rr = RCC.OpenResultset("insert into repbalance values(3,'BANK OD A/C',0,0,03,'WF LOAN A/C'," & b & "," & BAL & ")")
Exit Sub
err:
MsgBox err.Description, vbOKOnly
End Sub

Private Sub KT()
On Error GoTo err
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='DF LOAN A/C'  ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='DF LOAN A/C' ")
If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - rec("rec")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='DF LOAN A/C' ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='DF LOAN A/C' ")
If P("PAY") - r("REC") <> "" Then
b = P("pay") - r("rec")
Else
b = 0
End If
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(02,'DF LOAN A/C'," & b & "," & BAL & ")")
Exit Sub
err:
MsgBox err.Description, vbOKOnly

End Sub
Private Sub dueby()

Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='DUEBY A/C'  ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='DUEBY A/C'  ")

If rec("REC") - pay("PAY") <> "" Then
BAL = rec("rec") - pay("pay")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='DUEBY A/C'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='DUEBY A/C' ")
If r("REC") - P("PAY") <> "" Then
b = r("rec") - P("pay")
Else
b = 0
End If
Set rr = RCC.OpenResultset("update repbalance set slno=02,lib='DUE BY A/C',LIBVAL1=" & b & ",LIBVAL2=" & BAL & " WHERE SL=2")
End Sub


Private Sub CAP()

Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='CAPITAL A/C'  ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='CAPITAL A/C'  ")

If rec("REC") - pay("PAY") <> "" Then
BAL = rec("rec") - pay("pay")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='CAPITAL A/C'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='CAPITAL A/C'  ")
If r("REC") - P("PAY") <> "" Then
b = r("rec") - P("pay")
Else
b = 0
End If
Set rr = RCC.OpenResultset("update repbalance set slno=01,lib='CAPITAL A/C',LIBVAL1=" & b & ",LIBVAL2=" & BAL & " WHERE SL=1")
End Sub


Private Sub mi()
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='MI LOAN A/C'  ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='MI LOAN A/C'  ")
If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - rec("rec")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='MI LOAN A/C'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='MI LOAN A/C'  ")
If P("PAY") - r("REC") <> "" Then
b = P("pay") - r("rec")
Else
b = 0
End If

Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(04,'MI LOAN A/C'," & b & "," & BAL & ")")
End Sub

'
'
'
'Private Sub DEBIT()
'Dim RR As rdoResultset
'Dim pay As rdoResultset
'Dim rec As rdoResultset
'Dim BAL, B As Currency
'Dim r As rdoResultset
'Dim P As rdoResultset
'
'
'Set pay = RCc.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.VALUE & "' AND ACHEAD='DEBIT A/C'  ")
'Set rec = RCc.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.VALUE & "' AND ACHEAD='DEBIT A/C'  ")
'If pay("PAY") - rec("REC") <> "" Then
'BAL = pay("pay") - rec("rec")
'Else
'BAL = 0
'End If
'
'Set P = RCc.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.VALUE & "' AND ACHEAD='DEBIT A/C'  ")
'Set r = RCc.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.VALUE & "' AND ACHEAD='DEBIT A/C'  ")
'If P("PAY") - r("REC") <> "" Then
'B = P("pay") - r("rec")
'Else
'B = 0
'End If
'
'Set RR = RCc.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(06,'DEBIT A/C'," & B & "," & BAL & ")")
'End Sub
Private Sub DEBIT()

Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='DEBIT A/C'  ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='DEBIT A/C'  ")

If rec("REC") - pay("PAY") <> "" Then
BAL = rec("rec") - pay("pay")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='DEBIT A/C'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='DEBIT A/C'  ")
If r("REC") - P("PAY") <> "" Then
b = r("rec") - P("pay")
Else
b = 0
End If
Set rr = RCC.OpenResultset("update repbalance set slno=04,lib='DEBIT A/C',LIBVAL1=" & b & ",LIBVAL2=" & BAL & " WHERE SL=4")
End Sub


Private Sub IOBCA()
On Error GoTo err
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND BOOKMARK='I.O.B C/A'  ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND BOOKMARK='I.O.B C/A'  ")
If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - rec("rec")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND BOOKMARK='I.O.B C/A'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND BOOKMARK='I.O.B C/A'  ")
If P("PAY") - r("REC") <> "" Then
b = P("pay") - r("rec")
Else
b = 0
End If
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(05,'I.O.B. C/A'," & b & "," & BAL & ")")
Exit Sub
err:
If err.Number = 94 Then
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(05,'I.O.B. C/A',0,0)")
End If

End Sub
Private Sub IOBSB()
'On Error GoTo ERR
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='BANK A/C'  ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='BANK A/C'  ")
If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - rec("rec")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='BANK A/C'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='BANK A/C'  ")
If P("PAY") - r("REC") <> "" Then
b = P("pay") - r("rec")
Else
b = 0
End If

Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(06,'BANK A/C',0,0)")
If Val(BAL) >= 0 Then
Set rr = RCC.OpenResultset("UPDATE REPBALANCE SET astval2=" & BAL & " WHERE SL=6 AND AST='BANK A/C'")
Else
Set rr = RCC.OpenResultset("UPDATE REPBALANCE SET LIBVAL2=" & Abs(BAL) & " WHERE SLNO=3 AND LIB='BANK OD A/C'")
End If

If Val(b) >= 0 Then
Set rr = RCC.OpenResultset("UPDATE REPBALANCE SET astval1=" & b & " WHERE SL=6 AND AST='BANK A/C'")
Else
Set rr = RCC.OpenResultset("UPDATE REPBALANCE SET LIBVAL1=" & Abs(b) & " WHERE SLNO=3 AND LIB='BANK OD A/C'")
End If
'Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(06,'BANK A/C'," & b & "," & BAL & ")")
Exit Sub
err:
If err.Number = 94 Then
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(06,'BANK A/C',0,0)")
End If

End Sub


Private Sub BANK1()
'On Error GoTo err
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND BOOKMARK='BANK1'  ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND BOOKMARK='BANK1'  ")
If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - rec("rec")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND BOOKMARK='BANK1'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND BOOKMARK='BANK1'  ")
If P("PAY") - r("REC") <> "" Then
b = P("pay") - r("rec")
Else
b = 0
End If
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(07,'BANK1'," & b & "," & BAL & ")")
Exit Sub
err:
If err.Number = 94 Then
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(07,'BANK1',0,0)")
End If

End Sub

Private Sub BANK2()
'On Error GoTo err
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND BOOKMARK='BANK2'  ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND BOOKMARK='BANK2'  ")
If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - rec("rec")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND BOOKMARK='BANK2'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND BOOKMARK='BANK2'  ")
If P("PAY") - r("REC") <> "" Then
b = P("pay") - r("rec")
Else
b = 0
End If
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(08,'BANK2'," & b & "," & BAL & ")")
Exit Sub
err:
If err.Number = 94 Then
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(08,'BANK2',0,0)")
End If

End Sub

Private Sub dueto()
On Error GoTo err
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='DUETO A/C'  ")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='DUETO A/C'  ")
If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - rec("rec")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='DUETO A/C'  ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='DUETO A/C' ")
If P("PAY") - r("REC") <> "" Then
b = P("pay") - r("rec")
Else
b = 0
End If
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(09,'DUETO A/C'," & b & "," & BAL & ")")
Exit Sub
err:
MsgBox err.Description, vbOKCancel

End Sub

Private Sub SHARE()
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='CAPITAL A/C'  ")
If pay("PAY") <> "" Then
BAL = pay("pay")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='CAPITAL A/C'  ")
If P("PAY") <> "" Then
b = P("pay")
Else
b = 0
End If

Set rr = RCC.OpenResultset("UPDATE REPBALANCE SET SLNO=01,LIB='SHARE A/C',LIBVAL1=" & b & ",LIBVAL2=" & BAL & " WHERE SL=01")
End Sub

Private Sub PD()
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='P.D A/C'  ")
If pay("PAY") <> "" Then
BAL = pay("pay")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='P.D A/C'  ")
If P("PAY") <> "" Then
b = P("pay")
Else
b = 0
End If


Set rr = RCC.OpenResultset("UPDATE REPBALANCE SET SLNO=03,LIB='P.D A/C',LIBVAL1=" & b & ",LIBVAL2=" & BAL & " WHERE SL=03")
End Sub
Private Sub WRADV()

On Error GoTo err
Dim rr As rdoResultset
Dim pay As rdoResultset
'Dim rec As rdoResultset
Dim BAL, b As Currency
'Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='EMP ADVANCE A/C'  ")
'Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='ADVANCE A/C'  ")
'If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - pay!rec
'Else
'BAL = 0
'End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='EMP ADVANCE A/C'  ")
'Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='ADVANCE A/C' ")
'If P("PAY") - r("REC") <> "" Then
b = P("pay") - P!rec
'Else
'b = 0
'End If
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(14,'EMP ADVANCE A/C'," & b & "," & BAL & ")")
Exit Sub
err:
MsgBox err.Description, vbOKCancel

End Sub
Private Sub ADV()

On Error GoTo err
Dim rr As rdoResultset
Dim pay As rdoResultset
'Dim rec As rdoResultset
Dim BAL, b As Currency
'Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='ADVANCE A/C'  ")
'Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND ACHEAD='ADVANCE A/C'  ")
'If pay("PAY") - rec("REC") <> "" Then
BAL = pay("pay") - pay!rec
'Else
'BAL = 0
'End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='ADVANCE A/C'  ")
'Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND ACHEAD='ADVANCE A/C' ")
'If P("PAY") - r("REC") <> "" Then
b = P("pay") - P!rec
'Else
'b = 0
'End If
Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(13,'ADVANCE A/C'," & b & "," & BAL & ")")
Exit Sub
err:
MsgBox err.Description, vbOKCancel

End Sub
Private Sub FUR()
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND BOOKMARK='FURNITURE A/C'  ")
If pay("PAY") <> "" Then
BAL = pay("pay")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND BOOKMARK='FURNITURE A/C'  ")
If P("PAY") <> "" Then
b = P("pay")
Else
b = 0
End If

Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(11,'FURNITURE A/C'," & b & "," & BAL & ")")
End Sub

Private Sub VEH()
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' AND BOOKMARK='VEHICLE A/C'  ")
If pay("PAY") <> "" Then
BAL = pay("pay")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' AND BOOKMARK='VEHICLE A/C'  ")
If P("PAY") <> "" Then
b = P("pay")
Else
b = 0
End If

Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(12,'VEHICLE A/C'," & b & "," & BAL & ")")
End Sub

Private Sub CASH()
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim r As rdoResultset
Dim P As rdoResultset


Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "'")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<'" & TXTFROMDT.Value & "' ")
If rec("REC") - pay("PAY") <> "" Then
BAL = rec("rec") - pay("pay")
Else
BAL = 0
End If

Set P = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' ")
Set r = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE DAT<='" & TXTTODT.Value & "' ")
If r("REC") - P("PAY") <> "" Then
b = r("REC") - P("PAY")
Else
b = 0
End If

Set rr = RCC.OpenResultset("insert into repbalance (sl,ast,astval1,astval2) values(96,'CASH ON HAND'," & b & "," & BAL & ")")
End Sub

Private Sub NET()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim MISS As rdoResultset
Dim e, INTPAID, MIS As Currency
Dim BAL, NET, TOT As Currency
Dim INS As rdoResultset
Dim tot1 As rdoResultset
Dim tot2 As rdoResultset
Dim TOT3 As rdoResultset
Dim TOT4 As rdoResultset
Dim INS2 As rdoResultset
Dim A, b, C, D, ef, f As Currency
Dim INS1 As rdoResultset
Dim AA As rdoResultset
Dim bb As rdoResultset
Dim CC As rdoResultset
Dim DD, EE, FF, GG, NN As Currency
Dim np1, np2

Set AA = RCC.OpenResultset("SELECT SUM(PAYMENT)as pay FROM DAYBOOK WHERE ACHEAD='E AND C A/C' and dat<'" & TXTFROMDT.Value & "'")
If AA("PAY") <> "" Then
DD = AA("pay")
Else
DD = 0
End If

Set bb = RCC.OpenResultset("SELECT SUM(PAYMENT)as INT FROM DAYBOOK WHERE ACHEAD='INT PAID A/C' and  dat<'" & TXTFROMDT.Value & "'")
If bb("INT") <> "" Then
EE = bb("INT")
Else
EE = 0
End If

Set CC = RCC.OpenResultset("SELECT SUM(RECEIPT)as REC FROM DAYBOOK WHERE ACHEAD='MISS INCOME A/C'  and dat<'" & TXTFROMDT.Value & "'")
If CC("REC") <> "" Then
FF = CC("REC")
Else
FF = 0
End If

GG = Val(DD) + Val(EE)
NN = Val(FF) - Val(GG)
np1 = Round(NN)

Set rr = RCC.OpenResultset("SELECT SUM(PAYMENT)as pay FROM DAYBOOK WHERE ACHEAD='E AND C A/C' and dat<='" & TXTTODT.Value & "' ")
If rr("PAY") <> "" Then
ef = rr("pay")
Else
ef = 0
End If

Set RR1 = RCC.OpenResultset("SELECT SUM(PAYMENT)as INT FROM DAYBOOK WHERE ACHEAD='INT PAID A/C' and  dat<='" & TXTTODT.Value & "'")
If RR1("INT") <> "" Then
INTPAID = RR1("INT")
Else
INTPAID = 0
End If

Set MISS = RCC.OpenResultset("SELECT SUM(RECEIPT)as REC FROM DAYBOOK WHERE ACHEAD='MISS INCOME A/C'  and dat<='" & TXTTODT.Value & "'")
If MISS("REC") <> "" Then
MIS = MISS("REC")
Else
MIS = 0
End If

BAL = Val(ef) + Val(INTPAID)
NET = Val(MIS) - Val(BAL)
np2 = Round(NET)
Set tot1 = RCC.OpenResultset("SELECT SUM(LIBVAL1) AS LIB1 FROM REPBALANCE")
Set tot2 = RCC.OpenResultset("SELECT SUM(LIBVAL2) AS LIB2 FROM REPBALANCE")
A = tot1("LIB1")
b = tot2("LIB2")

Set INS1 = RCC.OpenResultset("INSERT INTO REPBALANCE(SL,LIB,LIBVAL1,LIBVAL2) VALUES(97,'TOTAL'," & A & "," & b & ")")
Set INS = RCC.OpenResultset("insert into repbalance (SL,lib,libval1,libval2) values(98,'T.N.PROFIT'," & np2 & "," & np1 & ")")

e = A + np2
f = b + np1
Set TOT3 = RCC.OpenResultset("SELECT SUM(ASTVAL1) AS AST1 FROM REPBALANCE")
Set TOT4 = RCC.OpenResultset("SELECT SUM(ASTVAL2) AS AST2 FROM REPBALANCE")
C = TOT3("AST1")
D = TOT4("AST2")

Set INS = RCC.OpenResultset("INSERT INTO REPBALANCE(SL,LIB,LIBVAL1,LIBVAL2,AST,ASTVAL1,ASTVAL2) VALUES(99,'TOTAL'," & e & "," & f & ",'TOTAL'," & C & "," & D & ")")


End Sub

Private Sub txttodt_LostFocus()
On Error GoTo err
Dim DT As Date
Dim DT1 As Date
DT = Format(TXTFROMDT.Value, "DD-MMM-YY")
DT1 = Format(TXTTODT.Value, "DD-MMM-YY")
If DT > DT1 Then
MsgBox "wrong entry ! check your dates", vbOKOnly
TXTFROMDT.SetFocus
End If
Exit Sub
err:
MsgBox err.Description, vbOKOnly
TXTFROMDT.SetFocus
End Sub
