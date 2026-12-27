VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMDUETOEXTRA 
   BackColor       =   &H00C0E0FF&
   Caption         =   "DUETO EXTRA AMOUNT"
   ClientHeight    =   6615
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8130
   LinkTopic       =   "Form1"
   ScaleHeight     =   6615
   ScaleWidth      =   8130
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   4335
      Left            =   120
      TabIndex        =   7
      Top             =   720
      Width           =   7815
      Begin VB.ComboBox TXTCOL 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   435
         ItemData        =   "DUETOEXTRA.frx":0000
         Left            =   3480
         List            =   "DUETOEXTRA.frx":000A
         TabIndex        =   1
         Text            =   "OFF"
         Top             =   1800
         Width           =   2055
      End
      Begin VB.ComboBox TXTDTYP 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         ItemData        =   "DUETOEXTRA.frx":0018
         Left            =   3120
         List            =   "DUETOEXTRA.frx":0031
         TabIndex        =   19
         Text            =   "SHR"
         Top             =   120
         Width           =   1455
      End
      Begin VB.TextBox TXTDET 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   1335
         Left            =   1680
         TabIndex        =   3
         Top             =   2760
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
         ForeColor       =   &H00000080&
         Height          =   450
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   165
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
         ForeColor       =   &H00000080&
         Height          =   450
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   10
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
         ForeColor       =   &H00000080&
         Height          =   450
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   165
         Width           =   1695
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
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   2280
         Width           =   1695
      End
      Begin MSMask.MaskEdBox TXTAMT 
         Height          =   495
         Left            =   1680
         TabIndex        =   0
         Top             =   1800
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   873
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   128
         PromptInclude   =   0   'False
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   14.25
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
         Height          =   495
         Left            =   5640
         TabIndex        =   2
         Top             =   1800
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   873
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   128
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   14.25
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
         ForeColor       =   &H00800080&
         Height          =   270
         Index           =   4
         Left            =   480
         TabIndex        =   18
         Top             =   2760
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
         ForeColor       =   &H00800080&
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
         ForeColor       =   &H00800080&
         Height          =   270
         Index           =   5
         Left            =   4680
         TabIndex        =   15
         Top             =   240
         Width           =   1005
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
         ForeColor       =   &H00800080&
         Height          =   270
         Index           =   1
         Left            =   480
         TabIndex        =   14
         Top             =   1800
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
         ForeColor       =   &H00800080&
         Height          =   270
         Index           =   0
         Left            =   480
         TabIndex        =   13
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
         ForeColor       =   &H00800080&
         Height          =   270
         Index           =   2
         Left            =   480
         TabIndex        =   12
         Top             =   2280
         Width           =   1110
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFC0FF&
      Height          =   855
      Left            =   120
      TabIndex        =   6
      Top             =   5160
      Width           =   7815
      Begin VB.CommandButton Command1 
         BackColor       =   &H00C0C0FF&
         Caption         =   "&SAVE"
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
         TabIndex        =   4
         Top             =   240
         Width           =   2175
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C0C0FF&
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
         Left            =   4080
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   240
         Width           =   2055
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "DUETO PAYMENT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   26.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   735
      Left            =   1320
      TabIndex        =   17
      Top             =   0
      Width           =   5775
   End
End
Attribute VB_Name = "FRMDUETOEXTRA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub CALLGRID()
On Error Resume Next
Set CMD = New Command

CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText

'CMD.CommandText = "SELECT ACTDT,ACTAMT,REC,REPDT,DAYS,BALINT,INTPAID,BALANCE FROM DUETOREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "'   ORDER BY SLNO"
CMD.CommandText = "SELECT * FROM DUETOREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "'   ORDER BY SLNO"

    Set FRMDUETOREC.DUEGRID.DataSource = CMD.Execute
    FRMDUETOREC.DUEGRID.Refresh

End Sub


'Private Sub COINDET()
''''FORMCOIN.txtmainamt = 0
''''FORMCOIN.Text1.Text = Val(TXTAMT.Text)
''''FORMCOIN.txtmainamt.Text = Val(TXTAMT.Text)
''''FORMCOIN.txtacno.Text = txtacno.Text
'''FORMCOIN.TXTTYPE.Text = "DUETO"
'''FORMCOIN.txtpar.Text = "DUETO NEW LOAN"
'''FORMCOIN.txtname = "DUETO"
'''FORMCOIN.RP.Caption = "Payment"
'End Sub


Private Sub PRN()
VOUAMOUNT = Val(TXTAMT.Text)
VOUNAME = txtname.Text
VOUPAR = TXTDET.Text
VOUACNO = txtacno.Text
VOUTYPE = Trim(TXTDTYP.Text) + " DUETO"
VOUADDR = FRMDUETOREC.TXTAREA.Text
VOUDATE = TXTDATE.Text
Call VOUBILL.PRN
End Sub

Private Sub Command1_Click()
On Error Resume Next

'Dim RR As rdoResultset
'Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim DB1 As rdoResultset
Dim A, b, C
Dim bi, IP
Dim rec
Dim BA, TOTBAL, DB2 As rdoResultset
If Val(TXTAMT.Text) = 0 Then Exit Sub
Dim BNKSL As rdoResultset, BNKBAL As rdoResultset

If DBCB < Val(TXTAMT) Then MsgBox "NO BALANCE. CHECK DAYBOOK": Exit Sub

Call COMM
'Call COINDET
Call PRN
Dim BAL As rdoResultset
Dim TBAL
Set BAL = RCC.OpenResultset("select bal from DUETOREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
TPAY = BAL("BAL") + Val(TXTAMT.Text)
Else
TBAL = 0
End If
Set INS1 = RCC.OpenResultset("select max(slno) as slno from DUETOREC")
If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
Else
SL1 = 1
End If
rec = 0
Set rr = RCC.OpenResultset("UPDATE DUETOREC SET CSTS='F' WHERE ACNO=" & Val(FRMDUETOREC.txtacno.Text) & " AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "'")
bi = Val(FRMDUETOREC.TXTTTOTINT.Text)
IP = 0
rec = 0

BA = Val(FRMDUETOREC.TXTTAMT.Text)
TOTBAL = Val(BA) + Val(bi)


BA = BA + Val(TXTAMT.Text)
TOTBAL = TOTBAL + Val(TXTAMT.Text)
Set INS = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & SL1 & "," & Val(txtacno.Text) & ",'DUETO'," & BA & "," & Val(TXTINT.Text) & ",'" & FRMDUETOREC.TXTTFROMDT.Text & "',0,'" & TXTDATE.Text & "'," & Val(FRMDUETOREC.TXTTDAYS.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & txtname.Text & "','C',0," & TBAL & "," & TXTAMT.Text & "," & TPAY & "," & BA & ",'" & TXTDET.Text & "','" & TXTDTYP.Text & "','" & Trim(fmlogin.txtUser.Text) & "')")
'Call VOUBILL.PRNBILL
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & TXTDTYP.Text & "',0,'" & txtname.Text & "'," & SLBL & ",0," & Val(TXTAMT.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & TXTDET.Text & "','" & TXTDATE.Text & "','DUETO A/C','DUETO A/C','" & SYSNAM & "')")

If Right(TXTCOL, 4) = "BANK" Then
   
   GetBankDet (Mid(TXTCOL, 1, Len(TXTCOL) - 5))
    Set BNKSL = RCC.OpenResultset("SELECT NVL(MAX(sLNO),0) AS SLNO FROM IOBSB")
    Set BNKBAL = RCC.OpenResultset("select NVL(sum(DEP-wd),0) as BAL from iobsb where bankname='" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'")
    Set DB1 = RCC.OpenResultset("insert into iobsb values ('" & TXTDATE.Text & "','" & "DUETO " & TXTDTYP & txtacno.Text & "','" & txtname & "'," & Val(TXTAMT) & ",0," & BNKBAL!BAL - Val(TXTAMT) & ",'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'," & BNKSL!SLNO + 1 & ")")
    Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(BNKAC) & ",'" & BNKTYP & "',0,'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "',0,0," & Val(TXTAMT) & ",'" & Trim(fmlogin.txtUser) & Left(Format(Now, "HH:MM AM/PM"), 5) & "','" & txtname & " " & "DUETO " & TXTDTYP & txtacno.Text & "','" & TXTDATE.Text & "','BANK A/C','" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "','" & SYSNAM & "')")

End If
formcoin.txtmainamt.Text = Val(TXTAMT.Text)
formcoin.Text1.Text = Val(TXTAMT.Text)
formcoin.RP.Caption = "Payment"

TXTAMT.Text = ""
Call COMM
CALLGRID

Unload Me
If Right(TXTCOL, 4) <> "BANK" Then formcoin.Show

End Sub
Private Sub COMM()
On Error Resume Next

Dim rr As rdoResultset
Dim A, b, C, D, e
Dim act
Dim ADT As Date
Dim TDT As Date
Dim X, Y, Z
Set rr = RCC.OpenResultset("SELECT * FROM DUETOREC WHERE ACNO=" & Val(txtacno.Text) & " AND CSTS='C'  AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "' ")
act = rr("ACTAMT")
ADT = Format(rr("REPDT"), "DD-MMM-YY")
TDT = TXTDATE.Text
D = DateDiff("D", ADT, TDT)
X = 12
Y = 30
Z = 100
A = X * Y * Z
b = 12 * Val(TXTINT.Text)
C = b / A
e = Val(act) * C * D
With FRMDUETOREC
.TXTTDAYS.Text = D
.TXTTNEWINT.Text = e
.TXTTAMT.Text = act
.TXTTOLDINT.Text = rr("BALINT")
.TXTTFROMDT.Text = Format(ADT, "DD-MMM-YY")
.TXTTTODT.Text = Format(TDT, "DD-MMM-YY")
.TXTTTOTINT.Text = Round(Val(.TXTTOLDINT.Text) + Val(.TXTTNEWINT.Text))
.TXTTTOTAL.Text = Round(Val(.TXTTAMT.Text) + Val(.TXTTTOTINT.Text))
.Command2.Enabled = True
.CMDOK.Enabled = True
End With
End Sub



Private Sub SL()

End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Load()
Call MDL.rdoconn

TXTDATE.Text = Format(Date, "DD-MMM-YY")

Dim rr8 As rdoResultset
Set rr8 = RCC.OpenResultset("SELECT DISTINCT BANKNAME FROM IOBSB ORDER BY BANKNAME")

If rr8.EOF = False Then
    Do
    TXTCOL.AddItem rr8!BANKNAME & "-BANK"
    rr8.MoveNext
    Loop Until rr8.EOF
End If
End Sub

