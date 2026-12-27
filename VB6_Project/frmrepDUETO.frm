VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmrepDUETO 
   Caption         =   "DUE TO REPORT"
   ClientHeight    =   6660
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7440
   LinkTopic       =   "Form1"
   ScaleHeight     =   6660
   ScaleWidth      =   7440
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0C0&
      Height          =   6615
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   7455
      Begin VB.ComboBox TXTDTYP 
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
         ItemData        =   "frmrepDUETO.frx":0000
         Left            =   2400
         List            =   "frmrepDUETO.frx":0010
         TabIndex        =   0
         Text            =   "SHR"
         Top             =   960
         Width           =   1455
      End
      Begin VB.CommandButton Command3 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&PRINT"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   2400
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   5160
         Width           =   1575
      End
      Begin VB.TextBox TXTBAL 
         Height          =   375
         Left            =   360
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   240
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.TextBox TXTCREDITNO 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   555
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   2400
         Width           =   4335
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&EXIT"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   4320
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   5160
         Width           =   1695
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&PRINT"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   4200
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   6120
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.ComboBox TXTCNAME 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   510
         ItemData        =   "frmrepDUETO.frx":0025
         Left            =   2400
         List            =   "frmrepDUETO.frx":002F
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   1680
         Width           =   4335
      End
      Begin MSComCtl2.DTPicker TXTFROMDT 
         Height          =   495
         Left            =   2400
         TabIndex        =   3
         Top             =   3120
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
         Format          =   60096513
         CurrentDate     =   41048
      End
      Begin MSComCtl2.DTPicker TXTTODT 
         Height          =   495
         Left            =   2400
         TabIndex        =   4
         Top             =   3840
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
         Format          =   60096513
         CurrentDate     =   41048
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "TYPE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   495
         Left            =   480
         TabIndex        =   15
         Top             =   960
         Width           =   1815
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "FROM DATE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   495
         Left            =   240
         TabIndex        =   14
         Top             =   3120
         Width           =   2055
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "TO DATE : "
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   495
         Left            =   480
         TabIndex        =   13
         Top             =   3840
         Width           =   1815
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DUE TO REPORT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   585
         Left            =   2280
         TabIndex        =   12
         Top             =   240
         Width           =   3645
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ACNO :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   495
         Left            =   480
         TabIndex        =   10
         Top             =   2400
         Width           =   1815
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "NAME :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   495
         Left            =   480
         TabIndex        =   9
         Top             =   1680
         Width           =   1815
      End
   End
End
Attribute VB_Name = "frmrepDUETO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ob, CB, rec, pay
Private Sub Command1_Click()
On Error Resume Next
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim A, b, C
Dim DT As Date
Dim D As Date
Dim u, V
Call CALLBAL
Dim DEL As rdoResultset
Set DEL = RCC.OpenResultset("DELETE FROM TEMPDUE")
A = TXTBAL.Text
u = TXTBAL.Text
Set RR = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACNO='" & TXTCREDITNO.Text & "' AND ACHEAD='DUETO A/C' AND TYPE='SHR' ORDER BY DAT,payment,receipt")
Do
u = (u + RR("PAYMENT")) - RR("RECEIPT")
Set RR1 = RCC.OpenResultset("INSERT INTO TEMPDUE VALUES('" & Format(RR("DAT"), "DD-MMM-YY") & "'," & RR("RECEIPT") & "," & RR("PAYMENT") & "," & u & ",'" & RR("PAR") & "'," & RR("billno") & ")")
RR.MoveNext
Loop Until RR.EOF


'Set RR1 = RCC.OpenResultset("SELECT MAX(ACTDT) AS ACT FROM DUETOREC WHERE ACTDT<'" & TXTFROMDT.VALUE & "'  AND   ACNO=" & TXTCREDITNO.Text & " AND NAME='" & TXTCNAME.Text & "' AND TYPE='DUETO' AND DUETYP='" & TXTDTYP.Text & "'")
'D = Format(RR1("ACT"), "DD-MMM-YY")
'Set RR = RCC.OpenResultset("SELECT BALANCE FROM DUETOREC WHERE ACTDT='" & Format(D, "DD-MMM-YY") & "'  AND   ACNO=" & TXTCREDITNO.Text & " AND NAME='" & TXTCNAME.Text & "' AND TYPE='DUETO' AND DUETYP='" & TXTDTYP.Text & "'")
'A = RR("BALANCE")


Call CALLBAL
CMD.CommandText = "SELECT * FROM TEMPDUE ORDER BY DAT,receipt,payment"
Set REPDUETO.DataSource = CMD.Execute
REPDUETO.Sections(2).Controls("CRTYPE").Caption = "DUETO A/C"
REPDUETO.Sections(2).Controls("ACNO").Caption = TXTCREDITNO.Text
REPDUETO.Sections(2).Controls("NAME").Caption = TXTCNAME.Text
'REPDUETO.Sections(5).Controls("CB").Caption = CB
'REPDUETO.Sections(5).Controls("OB").Caption = ob
'REPDUETO.Sections(5).Controls("REC").Caption = rec
'REPDUETO.Sections(5).Controls("PAY").Caption = pay
REPDUETO.Sections(5).Controls("bal").Caption = u

REPDUETO.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
REPDUETO.Sections(2).Controls("TODT").Caption = TXTTODT.Value


REPDUETO.Show

End Sub

Private Sub Command2_Click()
Unload Me

End Sub

Private Sub Command3_Click()
On Error Resume Next
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim A, b, C, D, e
'Dim rr1 As rdoResultset
Dim RR2 As rdoResultset

Set RR = RCC.OpenResultset("select * from duemaster where acno=" & Val(TXTCREDITNO.Text) & " and TYPE='DUETO' AND DUETYP='" & TXTDTYP.Text & "'")

Set RR1 = RCC.OpenResultset("SELECT SUM(REC) AS REC,SUM(PAY) AS PAY,SUM(INTPAID) AS INTPAID,SUM(BALINT) AS INT FROM DUETOREC WHERE ACNO=" & Val(TXTCREDITNO.Text))
A = RR1("REC")
b = RR1("PAY")
C = RR1("INTPAID")
D = RR1("INT")
e = b - A
'F = D - C
Set RR1 = RCC.OpenResultset("SELECT max(actdt) as dt FROM DUETOREC WHERE ACNO=" & Val(TXTCREDITNO.Text))
Set RR2 = RCC.OpenResultset("select * from duetorec where actdt='" & Format(RR1("dt"), "dd-mmm-yy") & "'  and acno=" & TXTCREDITNO.Text)
f = RR2("balint")

CMD.CommandText = "SELECT * FROM DUETOREC WHERE ACNO='" & TXTCREDITNO.Text & "' ORDER BY SLNO"
Set REPDUETOST.DataSource = CMD.Execute
REPDUETOST.Sections(2).Controls("ACNO").Caption = TXTCREDITNO.Text
REPDUETOST.Sections(2).Controls("NAME").Caption = TXTCNAME.Text
REPDUETOST.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
REPDUETOST.Sections(2).Controls("TODT").Caption = TXTTODT.Value
REPDUETOST.Sections(2).Controls("ADDR").Caption = RR("ADDR")
REPDUETOST.Sections(5).Controls("ACTBAL").Caption = e
REPDUETOST.Sections(5).Controls("INTBAL").Caption = f

REPDUETOST.Sections(2).Controls("crtype").Caption = "DUETO REPORT"

REPDUETOST.Show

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


Private Sub TXTCNAME_LostFocus()
On Error Resume Next

Dim RR As rdoResultset
Set RR = RCC.OpenResultset("SELECT * FROM DUETOREC WHERE  NAME='" & TXTCNAME.Text & "' AND TYPE='DUETO' AND DUETYP='" & TXTDTYP.Text & "'")
TXTCREDITNO.Text = RR("ACNO")

End Sub

Private Sub TXTCNAME_GotFocus()
On Error GoTo err
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("SELECT DISTINCT NAME FROM DUETOREC WHERE TYPE='DUETO' AND DUETYP='" & TXTDTYP.Text & "'")
TXTCNAME.CLEAR
Do
TXTCNAME.AddItem RR("NAME")
RR.MoveNext
Loop Until RR.EOF
Exit Sub
err:
If err.Number = 40009 Then
MsgBox "NUMBER NOT FOUND !!"
End If

End Sub
Private Sub CALLBAL()
On Error Resume Next
Dim RR1 As rdoResultset
Dim e, f, g, H
Dim RR2 As rdoResultset
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACNO=" & Val(TXTCREDITNO.Text) & " AND ACHEAD='DUETO A/C' AND TYPE='SHR' AND DAT<'" & TXTFROMDT.Value & "'")
If RR1("REC") <> "" Then
C = Val(RR1("REC"))
Else
C = 0
End If
If RR1("PAY") <> "" Then
D = Val(RR1("PAY"))
Else
D = 0
End If

ob = Round(D - C)

TXTBAL.Text = Round(D - C)

Set RR = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACNO=" & Val(TXTCREDITNO.Text) & " AND ACHEAD='DUETO A/C' AND TYPE='SHR' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "'")
If RR("REC") <> "" Then
e = Val(RR("REC"))
Else
e = 0
End If
If RR("PAY") <> "" Then
f = Val(RR("PAY"))
Else
f = 0
End If
rec = e
pay = f

Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACNO=" & Val(TXTCREDITNO.Text) & " AND ACHEAD='DUETO A/C' AND TYPE='SHR' AND DAT<='" & TXTTODT.Value & "'")
If RR1("REC") <> "" Then
g = Val(RR1("REC"))
Else
g = 0
End If
If RR1("PAY") <> "" Then
H = Val(RR1("PAY"))
Else
H = 0
End If

CB = (ob + pay) - rec


End Sub


