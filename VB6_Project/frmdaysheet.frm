VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmdaysheet 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "DAY SHEET"
   ClientHeight    =   1710
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3615
   FillColor       =   &H00000080&
   ForeColor       =   &H00404040&
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1710
   ScaleWidth      =   3615
   ShowInTaskbar   =   0   'False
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
      Left            =   2280
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   960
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
      Left            =   960
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   960
      Width           =   975
   End
   Begin MSComCtl2.DTPicker TXTDT 
      Height          =   495
      Left            =   960
      TabIndex        =   0
      Top             =   240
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
      Format          =   10289153
      CurrentDate     =   41048
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   645
   End
End
Attribute VB_Name = "frmdaysheet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 'Option Explicit
'DIM RE AS  rdoEnvironment
'Dim RCC As rdoConnection

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Error GoTo err
Dim DEL As rdoResultset
Dim gtotrec As rdoResultset
Dim gtotpay As rdoResultset
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim INS As rdoResultset
Dim cal As rdoResultset
Dim insval As rdoResultset
Dim ACNO, ty, lno, name, billno, RE, pa, STS, par
Dim subtotins As rdoResultset
Dim SL
Me.MousePointer = 11
Set CMD = New Command

Dim A, b, C
Dim subtotrec, subtotpay
Set DEL = RCC.OpenResultset("delete from repdaybook")
SL = 0
Set rr = RCC.OpenResultset("select distinct achead from daybook where dat='" & TXTDT.Value & "' AND (PAYMENT >0 OR RECEIPT >0) ORDER BY ACHEAD", rdOpenStatic)
'Set rr = RCC.OpenResultset("select * from DBAC  ORDER BY SLNO")
Do
A = rr("achead")
Set RR1 = RCC.OpenResultset("select NVL(sum(receipt),0) as subrec,NVL(sum(PAYMENT),0) as subpay from daybook where achead='" & A & "' and dat='" & TXTDT.Value & "' AND (PAYMENT >0 OR RECEIPT >0)")
    If Val(RR1!SUBREC) <> 0 Or Val(RR1!SUBPAY) <> 0 Then
        'Set RR2 = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as subpay from daybook where achead='" & A & "' and dat='" & TXTDT.Value & "' AND (PAYMENT >0 OR RECEIPT >0)")
        subtotrec = RR1("subrec")
        subtotpay = RR1("subpay")
        SL = SL + 1
        Set INS = RCC.OpenResultset("insert into repdaybook(slno,achead,subtotrec,subtotpay) values(" & SL & ",'" & A & "'," & Val(subtotrec) & "," & Val(subtotpay) & ")")
        'Set cal = RCC.OpenResultset("select * from daybook where achead='" & A & "' and dat='" & TXTDT.Value & "' AND (PAYMENT >0 OR RECEIPT >0) ORDER BY PAYMENT DESC, billno ", rdOpenDynamic)
        Set cal = RCC.OpenResultset("select * from daybook where achead='" & A & "' and dat='" & TXTDT.Value & "' AND (PAYMENT >0 OR RECEIPT >0) ORDER BY BILLNO ", rdOpenDynamic)
        cal.MoveFirst
        Do
        ACNO = cal("acno")
        ty = cal("type")
        lno = cal("lno")
        name = cal("name")
        billno = cal("billno")
        RE = cal("receipt")
        pa = cal("payment")
        STS = cal("sts")
        par = cal("par")
        SL = SL + 1
        Set insval = RCC.OpenResultset("insert into repdaybook (sts,slno,subhead,type,acno,name,lno,billno,rec,pay,par) values ('" & STS & "'," & SL & ",'" & ty & "','" & ty & "'," & Val(ACNO) & ",'" & name & "'," & lno & "," & billno & "," & RE & "," & pa & ",'" & par & "')")
        ACNO = ""
        ty = ""
        lno = ""
        name = ""
        billno = ""
        RE = ""
        pa = ""
        STS = ""
        par = ""
        cal.MoveNext
        Loop Until cal.EOF
    End If
rr.MoveNext
Loop Until rr.EOF
Set gtotrec = RCC.OpenResultset("select NVL(sum(subtotrec),0) as subrec,NVL(sum(subtotpay),0) as subpay from repdaybook ")
'Set gtotpay = RCC.OpenResultset("select sum(subtotpay) as subpay from repdaybook ")
SL = SL + 1
Set subtotins = RCC.OpenResultset("insert into repdaybook(slno,name,subtotpay,subtotrec) values(" & SL & ",'Total'," & gtotrec("subpay") & "," & gtotrec("subrec") & ")")

Dim obpay As rdoResultset
Dim obrec As rdoResultset
Dim ob
Dim cbpay As rdoResultset
Dim cbrec As rdoResultset
Dim CB
Dim GTOT As rdoResultset
Dim GREC As rdoResultset
Dim UOB1, UOB2
Dim tr, TP, obr, obb
tr = gtotrec("subrec")
TP = gtotrec("subpay")


'Set obpay = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as pay from daybook where dat<'" & TXTDT.Value & "'")
Set obrec = RCC.OpenResultset("select NVL(sum(receipt),0) as rec,NVL(sum(PAYMENT),0) as pay from daybook where dat<'" & TXTDT.Value & "'")
'If obrec("REC") <> "" Then
UOB1 = obrec("REC")
'Else
'UOB1 = 0
'End If
'If obpay("PAY") <> "" Then
UOB2 = obrec("PAY")
'Else
'UOB2 = 0
'End If


ob = UOB1 - UOB2

'Set cbpay = RCC.OpenResultset("select NVL(sum(PAYMENT),0) as pay from daybook where dat<='" & TXTDT.Value & "'")
Set cbrec = RCC.OpenResultset("select NVL(sum(receipt),0) as rec,NVL(sum(PAYMENT),0) as pay from daybook where dat<='" & TXTDT.Value & "'")



CB = cbrec("rec") - cbrec("pay")
obr = tr + ob
obb = TP + CB
SL = SL + 1
Set OBTOT = RCC.OpenResultset("insert into repdaybook(SLNO,name,subtotpay,subtotrec) values(" & SL & ",'O/B  and  C/B'," & CB & "," & ob & ")")
SL = SL + 1
Set GTOT = RCC.OpenResultset("insert into repdaybook(SLNO,name,subtotpay,subtotrec) values(" & SL & ",'Grand Total'," & obb & "," & obr & ")")
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from repdaybook order by SLNO "

CMD.CommandType = adCmdText

Set repDayBook.DataSource = CMD.Execute
repDayBook.Sections(2).Controls("DAT").Caption = TXTDT.Value
repDayBook.Sections(2).Controls("LBLUSR").Caption = fmlogin.txtUser & " " & SYSNAM
Me.MousePointer = 1

repDayBook.Show
Exit Sub
err:
Resume Next

End Sub


Private Sub Form_Load()
'de.cn.Open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook", "RT", "KAT"
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
TXTDT.Value = Format(Now, "DD-MMM-YY")

End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

End Sub

