VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMMIEXTRA 
   BackColor       =   &H00C0E0FF&
   Caption         =   "MI EXTRA AMOUNT"
   ClientHeight    =   6270
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8055
   LinkTopic       =   "Form1"
   ScaleHeight     =   6270
   ScaleWidth      =   8055
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Height          =   4455
      Left            =   120
      TabIndex        =   6
      Top             =   600
      Width           =   7815
      Begin VB.TextBox TXTDET 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   1920
         TabIndex        =   2
         Top             =   3720
         Width           =   5535
      End
      Begin VB.TextBox txtacno 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox txtname 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   840
         Width           =   6135
      End
      Begin VB.TextBox txtoldbal 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5520
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   240
         Width           =   2055
      End
      Begin VB.TextBox TXTINT 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   2880
         Width           =   2055
      End
      Begin MSMask.MaskEdBox TXTAMT 
         Height          =   375
         Left            =   1800
         TabIndex        =   0
         Top             =   2280
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "########"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TXTDATE 
         Height          =   375
         Left            =   5400
         TabIndex        =   1
         Top             =   2280
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##-???-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "MESSAGE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   4
         Left            =   600
         TabIndex        =   18
         Top             =   3720
         Width           =   1095
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   7800
         Y1              =   1680
         Y2              =   1680
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "NAME :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   7
         Left            =   480
         TabIndex        =   16
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "OLD BAL :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   5
         Left            =   4440
         TabIndex        =   15
         Top             =   240
         Width           =   1005
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "DATE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   3
         Left            =   4560
         TabIndex        =   14
         Top             =   2280
         Width           =   675
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "AMOUNT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   1
         Left            =   600
         TabIndex        =   13
         Top             =   2280
         Width           =   1065
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "ACNO :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   0
         Left            =   480
         TabIndex        =   12
         Top             =   240
         Width           =   720
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "INTEREST :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   2
         Left            =   480
         TabIndex        =   11
         Top             =   2880
         Width           =   1110
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      Height          =   1215
      Left            =   120
      TabIndex        =   5
      Top             =   4920
      Width           =   7815
      Begin VB.CommandButton Command1 
         BackColor       =   &H00C0C0FF&
         Caption         =   "&SAVE"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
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
         TabIndex        =   3
         Top             =   360
         Width           =   1335
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C0C0FF&
         Caption         =   "&EXIT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   4320
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "MI EXTRA AMOUNT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   17
      Top             =   0
      Width           =   7815
   End
End
Attribute VB_Name = "FRMMIEXTRA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub CALLGRID()
On Error Resume Next
Set CMD = New Command

CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText

'CMD.CommandText = "SELECT ACTDT,ACTAMT,REC,REPDT,DAYS,BALINT,INTPAID,BALANCE FROM MIREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='MI'   ORDER BY SLNO"
CMD.CommandText = "SELECT ACTDT,PRINCIPLE,PAY,TOTAL,REC,REPDT,DAYS,INTPAID,BALINT,BAL,BALANCE FROM MIREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='MI'   ORDER BY SLNO"

    Set FRMMIREC.DUEGRID.DataSource = CMD.Execute
    FRMMIREC.DUEGRID.Refresh

End Sub


Private Sub COINDET()
'''FORMCOIN.txtmainamt = 0
'''FORMCOIN.Text1.Text = Val(TXTAMT.Text)
'''FORMCOIN.txtmainamt.Text = Val(TXTAMT.Text)
'''FORMCOIN.txtacno.Text = txtacno.Text
'''FORMCOIN.TXTTYPE.Text = "MI"
'''FORMCOIN.txtpar.Text = "MI NEW LOAN"
'''FORMCOIN.txtname = "MI"
'''FORMCOIN.RP.Caption = "Payment"
End Sub

Private Sub billsetting()
BILLACNO = ""
BILLTYPE = ""
BILLNAME = ""
BILLADDR = ""
BILLHEAD = ""
BILLAMT = ""


BILLACNO = TXTACNO.Text
BILLTYPE = "MI"
BILLNAME = TXTNAME.Text
BILLADDR = ""
BILLHEAD = "MI - NEW LOAN "
BILLAMT = Val(TXTAMT.Text)
'Call AMTINWORDS.amtcal
'Call MDLVOU.BILLGEN

End Sub


Private Sub PRN()
VOUAMOUNT = Val(TXTAMT.Text)
VOUNAME = TXTNAME.Text
VOUPAR = TXTDET.Text
VOUACNO = TXTACNO.Text
VOUTYPE = "MI"
'VOUADDR = txtarea.Text
VOUADDR = ""
VOUDATE = txtdate.Text
Call VOUBILL.PRN
End Sub
Private Sub Command1_Click()
'On Error Resume Next

Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim DB1 As rdoResultset
Dim A, b, C
Dim bi, IP
Dim rec
Dim BA, TOTBAL
Call COMM
Call billsetting
Call COINDET

Dim BAL As rdoResultset
Dim TBAL
Set BAL = RCC.OpenResultset("select bal from MIrec WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='MI' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
TPAY = BAL("BAL") + Val(TXTAMT.Text)
Else
TBAL = 0
End If
Set INS1 = RCC.OpenResultset("select max(slno) as slno from MIREC")
If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
Else
SL1 = 1
End If
rec = 0
Set RR = RCC.OpenResultset("UPDATE MIREC SET CSTS='F' WHERE ACNO=" & Val(FRMMIREC.TXTACNO.Text) & " AND TYPE='MI'")
bi = Val(FRMMIREC.TXTTTOTINT.Text)
IP = 0
rec = 0

BA = Val(FRMMIREC.TXTTAMT.Text)
TOTBAL = Val(BA) + Val(bi)


'Set rr1 = RCC.OpenResultset("INSERT INTO MIREC VALUES(" & SL1 & "," & Val(FRMMIREC.TXTACNO.Text) & ",'MI'," & Val(ba) & "," & Val(TXTINT.Text) & ",'" & FRMMIREC.TXTTFROMDT.TEXT & "',0,'" & TXTDATE.Text & "'," & Val(FRMMIREC.TXTTDAYS.Text) & "," & BI & "," & IP & "," & TOTBAL & ",'T','" & TXTNAME.Text & "','F',0,'" & Trim(fmlogin.txtUser.Text) & "')")
'Set INS1 = RCC.OpenResultset("select max(slno) as slno from MIREC")
'SL1 = INS1("slno") + 1
BA = BA + Val(TXTAMT.Text)
TOTBAL = TOTBAL + Val(TXTAMT.Text)
Set INS = RCC.OpenResultset("INSERT INTO MIREC VALUES(" & SL1 & "," & Val(TXTACNO.Text) & ",'MI'," & BA & "," & Val(TXTINT.Text) & ",'" & FRMMIREC.TXTTFROMDT.Text & "',0,'" & txtdate.Text & "'," & Val(FRMMIREC.TXTTDAYS.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & TXTNAME.Text & "','C',0," & TBAL & "," & TXTAMT.Text & "," & TPAY & "," & BA & ",'" & TXTDET.Text & "','" & Trim(fmlogin.txtUser.Text) & "')")
Call PRN

Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'MI EXTRA',0,'" & TXTNAME.Text & "'," & SLBL & ",0," & Val(TXTAMT.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & TXTDET.Text & "','" & txtdate.Text & "','MI LOAN A/C','MI LOAN A/C','" & SYSNAM & "')")
formcoin.txtmainamt.Text = Val(TXTAMT.Text)
formcoin.TXTACNO.Text = TXTACNO.Text
'formcoin.TXTTYPE.Text = TXTTYPE.Text
formcoin.Text1.Text = Val(TXTAMT.Text)
formcoin.RP.Caption = "Payment"


TXTAMT.Text = ""
Call COMM
CALLGRID
Unload Me
formcoin.Show 1
End Sub
Private Sub COMM()
On Error Resume Next

Dim RR As rdoResultset
Dim A, b, C, D, e
Dim act
Dim ADT As Date
Dim TDT As Date
Dim X, Y, Z
Set RR = RCC.OpenResultset("SELECT * FROM MIREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND CSTS='C'")
act = RR("ACTAMT")
ADT = Format(RR("REPDT"), "DD-MMM-YY")
TDT = txtdate.Text
D = DateDiff("D", ADT, TDT)
X = 12
Y = 30
Z = 100
A = X * Y * Z
b = 12 * Val(TXTINT.Text)
C = b / A
e = Val(act) * C * D
With FRMMIREC
.TXTTDAYS.Text = D
.TXTTNEWINT.Text = e
.TXTTAMT.Text = act
.TXTTOLDINT.Text = RR("BALINT")
.TXTTFROMDT.Text = Format(ADT, "DD-MMM-YY")
.TXTTTODT.Text = Format(TDT, "DD-MMM-YY")
.TXTTTOTINT.Text = Round(Val(.TXTTOLDINT.Text) + Val(.TXTTNEWINT.Text))
.TXTTTOTAL.Text = Round(Val(.TXTTAMT.Text) + Val(.TXTTTOTINT.Text))
.Command2.Enabled = True
.cmdok.Enabled = True
End With
End Sub



Private Sub SL()

End Sub

Private Sub Command2_Click()
Unload Me

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
End Sub
