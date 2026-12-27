VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmaudit 
   BackColor       =   &H00C0C0C0&
   Caption         =   "AUDIT REPORT"
   ClientHeight    =   3705
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4065
   LinkTopic       =   "Form1"
   ScaleHeight     =   3705
   ScaleWidth      =   4065
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3 
      BackColor       =   &H00C0E0FF&
      Caption         =   "KT Only Payments Auditor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   4560
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3720
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C0E0FF&
      Caption         =   "KAT Only Payments Auditor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   4560
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2880
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0E0FF&
      Caption         =   "Only Payments"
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
      Left            =   4560
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2160
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Receipts and Payments"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   960
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1920
      Width           =   2415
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
      Height          =   615
      Left            =   960
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2640
      Width           =   2475
   End
   Begin MSMask.MaskEdBox txtfromdt 
      Height          =   495
      Left            =   1560
      TabIndex        =   0
      Top             =   360
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   873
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
      Height          =   495
      Left            =   1560
      TabIndex        =   1
      Top             =   1200
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   873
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
   Begin VB.Label Label4 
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
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   1560
      TabIndex        =   9
      Top             =   960
      Width           =   1515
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
      Left            =   240
      TabIndex        =   8
      Top             =   1320
      Width           =   975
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
      Left            =   120
      TabIndex        =   7
      Top             =   480
      Width           =   1215
   End
End
Attribute VB_Name = "frmaudit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Error Resume Next
Me.MousePointer = 11
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim AB As rdoResultset
Dim rr7 As rdoResultset
Dim DEL As rdoResultset
Dim A, b, C, D, e, f, g
Dim DT As Date
Dim CD As rdoResultset
Dim DT1
Dim D1, D2 As Date
Dim EC As rdoResultset
Dim EC1 As rdoResultset
Dim CD1 As rdoResultset

Dim AD, AD1
Dim SL
Set DEL = RCC.OpenResultset("delete from repaudit")
A = 0
b = 0
C = 0
D = 0
e = 0
f = 0
Set AB = RCC.OpenResultset("SELECT DISTINCT DAT FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Text & "' AND DAT<='" & TXTTODT.Text & "' ORDER BY DAT")
SL = 1
Do
DT = Format(AB("DAT"), "DD-MMM-YY")
DT1 = Format(DT, "dd-mmm-yy")
Set RR = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE ACHEAD='KAT LOAN A/C' AND BOOKMARK='KAT LOAN A/C' AND DAT='" & DT1 & "'")
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='KAT LOAN A/C' AND BOOKMARK='KAT LOAN A/C' AND DAT='" & DT1 & "'")
b = 0
b = Val(RR1("PAY"))
AD = 0
C = 0
Set CD = RCC.OpenResultset("SELECT DISTINCT ACNO FROM DAYBOOK WHERE  ACHEAD='KAT LOAN A/C' AND BOOKMARK='KAT LOAN A/C' AND DAT='" & DT1 & "'")
Do
Set RR2 = RCC.OpenResultset("SELECT MIN(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & CD("ACNO") & " AND TYPE='KAT'")
D1 = RR2("DAT")
D2 = DT
If D1 = D2 Then
Set EC = RCC.OpenResultset("SELECT RECEIPT FROM DAYBOOK WHERE ACNO=" & CD("ACNO") & " AND TYPE='KAT' AND DAT='" & DT1 & "' AND ACHEAD='MISS INCOME A/C' AND BOOKMARK='KAT INTEREST'")
AD = AD + Val(EC("RECEIPT"))
End If
CD.MoveNext
Loop Until CD.EOF

C = Val(AD)

Set RR3 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE ACHEAD='KT LOAN A/C' AND BOOKMARK='KT LOAN A/C' AND DAT='" & DT1 & "'")
Set RR4 = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='KT LOAN A/C' AND BOOKMARK='KT LOAN A/C' AND DAT='" & DT1 & "'")

AD1 = 0
f = 0
Set CD1 = RCC.OpenResultset("SELECT DISTINCT ACNO FROM DAYBOOK WHERE  ACHEAD='KT LOAN A/C' AND BOOKMARK='KT LOAN A/C' AND DAT='" & DT1 & "'")
Do
Set RR5 = RCC.OpenResultset("SELECT MIN(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & CD1("ACNO") & " AND TYPE='KT'")
D1 = RR5("DAT")
D2 = DT
If D1 = D2 Then
Set EC1 = RCC.OpenResultset("SELECT RECEIPT FROM DAYBOOK WHERE ACNO=" & CD1("ACNO") & " AND TYPE='KT' AND DAT='" & DT1 & "' AND ACHEAD='MISS INCOME A/C' AND BOOKMARK='KT INTEREST'")
AD1 = AD1 + Val(EC1("RECEIPT"))
End If
CD1.MoveNext
Loop Until CD1.EOF

f = Val(AD1)

A = Val(RR("REC"))
b = Val(RR1("PAY")) - Val(C)
D = Val(RR3("rec"))
e = Val(RR4("pay")) - Val(f)


Set rr7 = RCC.OpenResultset("INSERT INTO REPAUDIT VALUES(" & SL & ",'" & DT1 & "'," & A & "," & b & "," & C & "," & D & "," & e & "," & f & ")")

AB.MoveNext
A = 0
b = 0
C = 0
D = 0
e = 0
f = 0
SL = SL + 1
Loop Until AB.EOF
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from repaudit order by SLNO "

CMD.CommandType = adCmdText

Set REPAUDIT.DataSource = CMD.Execute
REPAUDIT.Sections(2).Controls("fromdt").Caption = TXTFROMDT.Text
REPAUDIT.Sections(2).Controls("todt").Caption = TXTTODT.Text

Me.MousePointer = 1

REPAUDIT.Show
Me.MousePointer = 1

End Sub

Private Sub Command1_Click()
Me.MousePointer = 11
Call coderun
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from onlypay order by SLNO "

CMD.CommandType = adCmdText

Set reponlypay.DataSource = CMD.Execute
reponlypay.Sections(2).Controls("fromdt").Caption = TXTFROMDT.Text
reponlypay.Sections(2).Controls("todt").Caption = TXTTODT.Text

Me.MousePointer = 1

reponlypay.Show
Me.MousePointer = 1
End Sub

Private Sub Command2_Click()
Me.MousePointer = 11
Call coderun
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from onlypay WHERE TYPE='KAT' order by SLNO  "

CMD.CommandType = adCmdText

Set reponlypay1.DataSource = CMD.Execute
reponlypay1.Sections(2).Controls("fromdt").Caption = TXTFROMDT.Text
reponlypay1.Sections(2).Controls("todt").Caption = TXTTODT.Text

Me.MousePointer = 1

reponlypay1.Show
Me.MousePointer = 1
End Sub

Private Sub Command3_Click()
Me.MousePointer = 11
Call coderun
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from onlypay WHERE TYPE='KT' order by SLNO  "

CMD.CommandType = adCmdText

Set reponlypay1.DataSource = CMD.Execute
reponlypay1.Sections(2).Controls("fromdt").Caption = TXTFROMDT.Text
reponlypay1.Sections(2).Controls("todt").Caption = TXTTODT.Text

Me.MousePointer = 1

reponlypay1.Show
Me.MousePointer = 1
End Sub

Private Sub Form_Load()
Call MDL.rdoconn

TXTFROMDT.Text = "01-" + Right(Format(Now, "DD-MMM-YY"), 6)
End Sub
Private Sub txtfromdt_LostFocus()
On Error Resume Next
Dim DD As Date
DD = TXTFROMDT.Text
TXTTODT.Text = Format(DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Text), Month(TXTFROMDT.Text), 1)) - 1, "DD-MMM-YY")

End Sub

Private Sub coderun()
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim DEL As rdoResultset
Dim SL
SL = 1
Set DEL = RCC.OpenResultset("delete from onlypay")
Set RR = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE DAT>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' and bal>0  order by Type,Acno")
Do
Set RR1 = RCC.OpenResultset("insert into onlypay values(" & SL & ",'" & RR("type") & "'," & RR("acno") & "," & RR("actamt") & "," & RR("netint") & "," & RR("month") & "," & RR("int") & ",'" & RR("hname") & "','" & RR("new") & "','" & RR("make") & "','" & RR("model") & "')")
RR.MoveNext
SL = SL + 1
Loop Until RR.EOF

End Sub

