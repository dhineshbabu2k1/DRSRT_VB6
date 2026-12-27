VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmpl 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Profit And Loss"
   ClientHeight    =   3165
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5670
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3165
   ScaleWidth      =   5670
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   3135
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   5655
      Begin VB.CommandButton cmdok 
         BackColor       =   &H00C0E0FF&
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
         Left            =   1800
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   2400
         Width           =   975
      End
      Begin VB.CommandButton cmdexit 
         BackColor       =   &H00C0E0FF&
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
         Top             =   2400
         Width           =   975
      End
      Begin MSComCtl2.DTPicker TXTFROMDT 
         Height          =   495
         Left            =   2040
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
         Format          =   93913089
         CurrentDate     =   41048
      End
      Begin MSComCtl2.DTPicker TXTTODT 
         Height          =   495
         Left            =   2040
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
         Format          =   93913089
         CurrentDate     =   41048
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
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
         TabIndex        =   7
         Top             =   1680
         Width           =   1515
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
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
         TabIndex        =   6
         Top             =   1200
         Width           =   975
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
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
         Top             =   600
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmpl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim e, INTPAID, MIS, PUR, SALES, OBV, CBV, i, EI, IU
Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub eandc()
On Error GoTo err
Dim MISS As rdoResultset
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook(PAYMENT,RECEIPT,BOOKMARK,dat,sts) values (0,0,'INT PAID','" & txtFROMDT.VALUE & "','D')")

Set MISS = RCC.OpenResultset("SELECT NVL(SUM(PAYMENT),0) as PAY FROM DAYBOOK WHERE BOOKMARK='INT PAID' and dat>='" & TXTFROMDT.Value & "' and dat<='" & TXTTODT.Value & "'")

EI = MISS("PAY")

Exit Sub
err:
MIS = 0
End Sub
Private Sub EC()
On Error GoTo err
Dim MISS As rdoResultset
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook(PAYMENT,RECEIPT,achead,dat,sts) values (0,0,'E AND C A/C','" & txtFROMDT.VALUE & "','D')")

Set MISS = RCC.OpenResultset("SELECT NVL(SUM(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='E AND C A/C' AND BOOKMARK<>'INT PAID' AND dat>='" & TXTFROMDT.Value & "' and dat<='" & TXTTODT.Value & "'")
e = MISS("PAY")
Exit Sub
err:
MIS = 0
End Sub

Private Sub MISSINC()
On Error GoTo err
Dim MISS As rdoResultset
Dim INS As rdoResultset
'Set INS = RCC.OpenResultset("insert into daybook(PAYMENT,RECEIPT,achead,dat,sts) values (0,0,'MISS INCOME A/C','" & txtFROMDT.VALUE & "','D')")

Set MISS = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) as REC FROM DAYBOOK WHERE ACHEAD='MISS INCOME A/C' AND dat>='" & TXTFROMDT.Value & "' and dat<='" & TXTTODT.Value & "'")
i = MISS("REC")
Exit Sub
err:
MIS = 0
End Sub

'Private Sub um()
'On Error GoTo ERR
'Dim MISS As rdoResultset
'Dim INS As rdoResultset
'Set INS = RCC.OPENResultset("insert into daybook(PAYMENT,RECEIPT,achead,dat,sts) values (0,0,'ITEMS USED','" & TxtFROMDT.VALUE & "','D')")
'
'Set MISS = RCC.OPENResultset("SELECT NVL(SUM(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACHEAD='ITEMS USED' AND dat>='" & TxtFROMDT.VALUE & "' and dat<='" & TxtTODT.VALUE & "'")
'IU = MISS("PAY")
'Exit Sub
'ERR:
'MIS = 0
'End Sub
Private Sub cmdok_Click()
On Error Resume Next

Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim DEL As rdoResultset
Dim MISS As rdoResultset
Dim INS1 As rdoResultset
Dim INS2 As rdoResultset
Dim INS3 As rdoResultset
Dim INS4 As rdoResultset
Dim INS5 As rdoResultset
Dim INS6 As rdoResultset
Dim s
Dim BAL, NET  As Currency
Dim PRO, LOSS As Currency
Dim TOT, GT1, GT2

Me.MousePointer = 14
PRO = 0
LOSS = 0
Set DEL = RCC.OpenResultset("DELETE FROM REPPL")
Call eandc
Call EC
Call MISSINC
s = Val(e) - Val(EI)
NET = Val(i) - (Val(e) + Val(EI))

TOT = Val(e) + Val(EI)
Set INS3 = RCC.OpenResultset("INSERT INTO REPPL VALUES('E AND C'," & Val(e) & ",'INCOME'," & Val(i) & ",1)")
Set INS2 = RCC.OpenResultset("INSERT INTO REPPL(loss,lossamt,slno) VALUES('INT PAID'," & Val(EI) & ",2)")
'Set INS2 = RCC.OPENResultset("INSERT INTO REPPL(loss,lossamt,slno) VALUES('USED METERIALS'," & Val(IU) & ",3)")

Set INS4 = RCC.OpenResultset("INSERT INTO REPPL(LOSS,LOSSAMT,SLNO) VALUES('TOTAL'," & Val(TOT) & ",4)")

If Val(NET) > 0 Then
PRO = NET

Set INS5 = RCC.OpenResultset("INSERT INTO REPPL(LOSS,LOSSAMT,SLNO) VALUES('NET PROFIT'," & PRO & ",5)")
Else
LOSS = (Val(e) + Val(EI)) - Val(i)

Set INS5 = RCC.OpenResultset("INSERT INTO REPPL(PROFIT,PROFITAMT,SLNO) VALUES('NET LOSS'," & LOSS & ",6)")

End If
LOSS = LOSS + Val(i)

GT1 = Val(TOT) + Val(PRO)
GT2 = Val(LOSS)
Set INS6 = RCC.OpenResultset("INSERT INTO REPPL VALUES('GRAND TOTAL'," & Val(GT1) & ",'GRAND TOTAL'," & Val(GT2) & ",7)")

Dim INS As rdoResultset
Set INS = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE STS='D'")


CMD.CommandText = "select * from REPPL order by SLNO"
Set REPPL.DataSource = CMD.Execute
REPPL.Sections(2).Controls(3).Caption = TXTTODT.Value
REPPL.Sections(2).Controls(1).Caption = TXTFROMDT.Value
REPPL.Show
Me.MousePointer = 1


End Sub

Private Sub Form_Load()
Call MDL.rdoconn
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub



