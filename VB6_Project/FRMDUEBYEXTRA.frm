VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMDUEBYEXTRA 
   BackColor       =   &H00C0E0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "DUEBY EXTRA AMOUNT"
   ClientHeight    =   8415
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8580
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8415
   ScaleWidth      =   8580
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0C0FF&
      BorderStyle     =   0  'None
      Height          =   975
      Left            =   600
      TabIndex        =   18
      Top             =   6960
      Width           =   7815
      Begin VB.CommandButton Command2 
         BackColor       =   &H000080FF&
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
         Left            =   3960
         MaskColor       =   &H00004080&
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   240
         Width           =   2655
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H000080FF&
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
         Left            =   1080
         MaskColor       =   &H00004080&
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   240
         Width           =   2535
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0FF&
      BorderStyle     =   0  'None
      Height          =   5775
      Left            =   480
      TabIndex        =   6
      Top             =   1080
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
         ItemData        =   "FRMDUEBYEXTRA.frx":0000
         Left            =   3960
         List            =   "FRMDUEBYEXTRA.frx":000A
         TabIndex        =   1
         Text            =   "OFF"
         Top             =   2520
         Width           =   2775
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
         ItemData        =   "FRMDUEBYEXTRA.frx":0018
         Left            =   3240
         List            =   "FRMDUEBYEXTRA.frx":0034
         TabIndex        =   20
         Text            =   "SHR"
         Top             =   480
         Width           =   1455
      End
      Begin VB.TextBox TXTDET 
         BackColor       =   &H00C0C0FF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   975
         Left            =   1800
         TabIndex        =   3
         Top             =   4200
         Width           =   5535
      End
      Begin VB.TextBox TXTINT 
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   375
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   17
         Top             =   3240
         Width           =   2055
      End
      Begin MSMask.MaskEdBox TXTAMT 
         Height          =   375
         Left            =   1800
         TabIndex        =   0
         Top             =   2520
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   12632319
         ForeColor       =   8388736
         PromptInclude   =   0   'False
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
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
      Begin VB.TextBox txtoldbal 
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   690
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   285
         Width           =   1695
      End
      Begin VB.TextBox txtname 
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   690
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   1200
         Width           =   6135
      End
      Begin VB.TextBox txtacno 
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   570
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   405
         Width           =   1575
      End
      Begin MSMask.MaskEdBox TXTDATE 
         Height          =   375
         Left            =   5400
         TabIndex        =   2
         Top             =   3600
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   12632319
         ForeColor       =   8388736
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
         Mask            =   "##-???-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         Caption         =   "MESSAGE :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   240
         Index           =   4
         Left            =   360
         TabIndex        =   19
         Top             =   4320
         Width           =   1335
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         Caption         =   "INTEREST :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   240
         Index           =   2
         Left            =   480
         TabIndex        =   16
         Top             =   3240
         Width           =   1275
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         Caption         =   "ACNO :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   240
         Index           =   0
         Left            =   480
         TabIndex        =   11
         Top             =   600
         Width           =   765
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         Caption         =   "AMOUNT :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   240
         Index           =   1
         Left            =   600
         TabIndex        =   10
         Top             =   2640
         Width           =   1110
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         Caption         =   "DATE :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   240
         Index           =   3
         Left            =   4560
         TabIndex        =   9
         Top             =   3600
         Width           =   750
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         Caption         =   "OLD BAL :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   240
         Index           =   5
         Left            =   4800
         TabIndex        =   8
         Top             =   600
         Width           =   1065
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         Caption         =   "NAME :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   240
         Index           =   7
         Left            =   480
         TabIndex        =   7
         Top             =   1200
         Width           =   780
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   7800
         Y1              =   2040
         Y2              =   2040
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "DUE BY RECEIPT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Left            =   1200
      TabIndex        =   12
      Top             =   240
      Width           =   5895
   End
End
Attribute VB_Name = "FRMDUEBYEXTRA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CMD As Command


Private Sub CALLGRID()
On Error Resume Next

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText
CMD.CommandText = "SELECT * FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "'   ORDER BY SLNO"

'CMD.CommandText = "SELECT ACTDT,ACTAMT,REC,REPDT,DAYS,BALINT,INTPAID,BALANCE FROM DUEBYREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "'  ORDER BY SLNO"
    
    Set FRMDUEBYREC.DUEGRID.DataSource = CMD.Execute
    FRMDUEBYREC.DUEGRID.Refresh

If TXTDTYP.Text <> "COL" Then Exit Sub
Dim rr As rdoResultset, RR1 As rdoResultset

Set rr = RCC.OpenResultset("SELECT DET,NVL(MIN(SLNO),0) AS SL,MIN(REPDT) AS PDT,MAX(REPDT) AS RDT,NVL(SUM(REC),0) AS RC,NVL(SUM(PAY),0) AS PY FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "' GROUP BY DET ORDER BY SL")

       With FRMDUEBYREC.LVDBY
       FRMDUEBYREC.LVDBY.ListItems.CLEAR
        Do While rr.EOF = False
            .ListItems.add , , rr.AbsolutePosition
            .ListItems(.ListItems.Count).SubItems(1) = rr!SL
            .ListItems(.ListItems.Count).SubItems(2) = Format(rr!PDT, "DD-MMM-YY")
            .ListItems(.ListItems.Count).SubItems(3) = Format(rr!RDT, "DD-MMM-YY")
            .ListItems(.ListItems.Count).SubItems(4) = rr!PY
            .ListItems(.ListItems.Count).SubItems(5) = rr!RC
            .ListItems(.ListItems.Count).SubItems(6) = rr!PY - rr!RC
            .ListItems(.ListItems.Count).SubItems(7) = rr!DET
            '.ListItems(.ListItems.Count).SubItems(8) = 8
            rr.MoveNext
        Loop
        End With


End Sub


'Private Sub COINDET()
'''FORMCOIN.txtmainamt = 0
'''FORMCOIN.Text1.Text = Val(txtamt.Text)
'''FORMCOIN.txtmainamt.Text = Val(txtamt.Text)
'''FORMCOIN.TXTACNO.Text = TXTACNO.Text
'''FORMCOIN.TXTTYPE.Text = "DUEBY"
'''FORMCOIN.TXTPAR.Text = "DUEBY NEW LOAN"
'''FORMCOIN.TXTNAME.Text = "DUEBY"
'''FORMCOIN.RP.Caption = "Receipt"
'End Sub



Private Sub PRN()
VOUAMOUNT = Val(TXTAMT.Text)
VOUNAME = txtname.Text
VOUPAR = "DUEBY EXTRA AMOUNT"

VOUDATE = TXTDATE.Text
Call VOUBILL.PRN
End Sub
Private Sub Command1_Click()
On Error Resume Next
Dim rr As rdoResultset, RR1 As rdoResultset, INS1 As rdoResultset
Dim DB1 As rdoResultset
Dim A, b, C
Dim bi, IP
Dim rec
Dim BA, TOTBAL, TPAY
'Call COINDET
Call COMM
'Call PRN

Dim BAL As rdoResultset
Dim TBAL
If Val(TXTAMT.Text) = 0 Then Exit Sub
Dim BNKSL As rdoResultset, BNKBAL As rdoResultset

Set BAL = RCC.OpenResultset("select bal from duebyrec WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
TPAY = BAL("BAL") + Val(TXTAMT.Text)
Else
TBAL = 0
End If

Set INS1 = RCC.OpenResultset("select max(slno) as slno from dueBYREC")
If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
Else
SL1 = 1
End If
rec = 0
Set rr = RCC.OpenResultset("UPDATE DUEBYREC SET CSTS='F' WHERE ACNO=" & Val(FRMDUEBYREC.txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "'")
bi = Val(FRMDUEBYREC.TXTTTOTINT.Text)
IP = 0
rec = 0

BA = Val(FRMDUEBYREC.TXTTAMT.Text)
TOTBAL = Val(BA) + Val(bi)
Call BILLPRN

BA = BA + Val(TXTAMT.Text)
TOTBAL = TOTBAL + Val(TXTAMT.Text)
'If TXTDTYP.Text = "COL" Then TXTDET.Text = TXTDET.Text  & Format(Now, "HH:MM:SS")
Set INS = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & SL1 & "," & Val(txtacno.Text) & ",'DUEBY'," & BA & "," & Val(TXTINT.Text) & ",'" & FRMDUEBYREC.TXTTFROMDT.Text & "',0,'" & TXTDATE.Text & "'," & Val(FRMDUEBYREC.TXTTDAYS.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & txtname.Text & "','C',0," & TBAL & "," & TXTAMT.Text & "," & TPAY & "," & BA & ",'" & Trim(TXTDET.Text) & "','" & TXTDTYP.Text & "','" & Trim(fmlogin.txtUser.Text) & "'," & SL1 & ")")
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & TXTDTYP.Text & "',0,'" & txtname.Text & "'," & slblr & "," & Val(TXTAMT.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & TXTDET.Text & "','" & TXTDATE.Text & "','DUEBY A/C','DUEBY A/C','" & SYSNAM & "')")

If Right(TXTCOL, 4) = "BANK" Then
   
   GetBankDet (Mid(TXTCOL, 1, Len(TXTCOL) - 5))
    Set BNKSL = RCC.OpenResultset("SELECT NVL(MAX(sLNO),0) AS SLNO FROM IOBSB")
    Set BNKBAL = RCC.OpenResultset("select NVL(sum(DEP-wd),0) as BAL from iobsb where bankname='" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'")
    Set DB1 = RCC.OpenResultset("insert into iobsb values ('" & TXTDATE.Text & "','" & "DUEBY " & TXTDTYP & txtacno.Text & "','" & txtname & "',0," & Val(TXTAMT) & "," & BNKBAL!BAL + Val(TXTAMT) & ",'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'," & BNKSL!SLNO + 1 & ")")
    Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(BNKAC) & ",'" & BNKTYP & "',0,'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "',0,0," & Val(TXTAMT) & ",'" & Trim(fmlogin.txtUser) & Left(Format(Now, "HH:MM AM/PM"), 5) & "','" & txtname & " " & "DUEBY " & TXTDTYP & txtacno.Text & "','" & TXTDATE.Text & "','BANK A/C','" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "','" & SYSNAM & "')")

End If
formcoin.txtmainamt.Text = Val(TXTAMT.Text)
formcoin.Text1.Text = Val(TXTAMT.Text)
formcoin.RP.Caption = "Receipt"
formcoin.txtacno.Text = txtacno.Text
formcoin.TXTTYPE.Text = "DUEBY"
formcoin.txtpar.Text = "DUEBY RECEIPT"
formcoin.txtname.Text = "DUEBY"

TXTAMT.Text = ""
Call COMM
CALLGRID

If Right(TXTCOL, 4) <> "BANK" Then formcoin.Show

Unload Me

End Sub

Private Sub BILLPRN()
BILLAMT = Val(TXTAMT.Text)
BILLNAME = txtname.Text
BILLPAR = TXTDET.Text
BILLACNO = txtacno.Text
BILLTYPE = Trim(TXTDTYP.Text) + " DUEBY"
BILLADDR = FRMDUEBYREC.TXTAREA.Text

'BILLADDR = TXTAREA.Text
BILLADDR = ""
BILLDATE = TXTDATE.Text
Call VOUBILL.PRNBILL
End Sub
Private Sub COMM()
On Error Resume Next

Dim rr As rdoResultset
Dim A, b, C, D, e
Dim act
Dim ADT As Date
Dim TDT As Date
Dim X, Y, Z
Set rr = RCC.OpenResultset("SELECT * FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "' AND CSTS='C'")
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
With FRMDUEBYREC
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


Private Sub Command2_Click()
Unload Me

End Sub

Private Sub Form_Load()

Dim rr8 As rdoResultset
Set rr8 = RCC.OpenResultset("SELECT DISTINCT BANKNAME FROM IOBSB ORDER BY BANKNAME")

If rr8.EOF = False Then
    Do
    TXTCOL.AddItem rr8!BANKNAME & "-BANK"
    rr8.MoveNext
    Loop Until rr8.EOF
End If
End Sub
