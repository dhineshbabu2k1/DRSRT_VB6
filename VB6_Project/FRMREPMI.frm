VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMREPMI 
   Caption         =   "RT"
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
      TabIndex        =   7
      Top             =   0
      Width           =   7455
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
         TabIndex        =   4
         Top             =   5160
         Width           =   1575
      End
      Begin VB.TextBox TXTADDR 
         Height          =   375
         Left            =   0
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   15
         Top             =   0
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.TextBox TXTPHNO 
         Height          =   285
         Left            =   120
         TabIndex        =   14
         Top             =   840
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox TXTBAL 
         Height          =   375
         Left            =   360
         Locked          =   -1  'True
         TabIndex        =   10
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
         Height          =   615
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   2280
         Width           =   2895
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
         Left            =   4200
         Style           =   1  'Graphical
         TabIndex        =   5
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
         Left            =   4560
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   6000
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
         ItemData        =   "FRMREPMI.frx":0000
         Left            =   2400
         List            =   "FRMREPMI.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   1440
         Width           =   4335
      End
      Begin MSComCtl2.DTPicker TXTFROMDT 
         Height          =   495
         Left            =   2400
         TabIndex        =   2
         Top             =   3240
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
         TabIndex        =   3
         Top             =   3960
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
         TabIndex        =   13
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
         TabIndex        =   12
         Top             =   3960
         Width           =   1815
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "MI REPORT"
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
         TabIndex        =   11
         Top             =   240
         Width           =   2520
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
         TabIndex        =   9
         Top             =   2280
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
         Left            =   360
         TabIndex        =   8
         Top             =   1440
         Width           =   1815
      End
   End
End
Attribute VB_Name = "FRMREPMI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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
Set RR = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACNO='" & TXTCREDITNO.Text & "' AND ACHEAD='MI LOAN A/C' order by billno")
Do
u = (u + RR("PAYMENT")) - RR("RECEIPT")
Set RR1 = RCC.OpenResultset("INSERT INTO TEMPDUE VALUES('" & Format(RR("DAT"), "DD-MMM-YY") & "'," & RR("RECEIPT") & "," & RR("PAYMENT") & "," & u & ",'" & RR("PAR") & "'," & RR("BILLNO") & ")")
RR.MoveNext
Loop Until RR.EOF


'Set RR1 = RCC.OpenResultset("SELECT MAX(ACTDT) AS ACT FROM DUETOREC WHERE ACTDT<'" & TXTFROMDT.VALUE & "'  AND   ACNO=" & TXTCREDITNO.Text & " AND NAME='" & TXTCNAME.Text & "' AND TYPE='DUETO'")
'D = Format(RR1("ACT"), "DD-MMM-YY")
'Set RR = RCC.OpenResultset("SELECT BALANCE FROM DUETOREC WHERE ACTDT='" & Format(D, "DD-MMM-YY") & "'  AND   ACNO=" & TXTCREDITNO.Text & " AND NAME='" & TXTCNAME.Text & "' AND TYPE='DUETO'")
'A = RR("BALANCE")


Call CALLBAL
CMD.CommandText = "SELECT * FROM TEMPDUE ORDER BY DAT"
Set REPDUETO.DataSource = CMD.Execute
REPDUETO.Sections(2).Controls("ACNO").Caption = TXTCREDITNO.Text
REPDUETO.Sections(2).Controls("CRTYPE").Caption = "MI LOAN ACCOUNT"
REPDUETO.Sections(2).Controls("ADDR").Caption = TXTADDR.Text


REPDUETO.Sections(2).Controls("NAME").Caption = TXTCNAME.Text
REPDUETO.Sections(5).Controls("BAL").Caption = u
REPDUETO.Sections(5).Controls("OB").Caption = A
REPDUETO.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
REPDUETO.Sections(2).Controls("TODT").Caption = TXTTODT.Value
REPDUETO.Sections(2).Controls("PHNO").Caption = TXTPHNO.Text

REPDUETO.Show

End Sub

Private Sub Command2_Click()
Unload Me

End Sub

Private Sub Command3_Click()
On Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select * from MINEW where acno=" & Val(TXTCREDITNO.Text) & " and type='MI'")
Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(PAY)-SUM(REC),0) AS ACTB,NVL(SUM(BALINT)-SUM(INTPAID),0) AS INTB FROM mirec WHERE ACNO=" & Val(TXTCREDITNO.Text))

CMD.CommandText = "SELECT * FROM MIREC WHERE ACNO=" & Val(TXTCREDITNO.Text) & " and ACTDT >='" & TXTFROMDT.Value & "' and ACTDT <='" & TXTTODT.Value & "'  ORDER BY SLNO"
Set REPDUETOST.DataSource = CMD.Execute
REPDUETOST.Sections(2).Controls("ACNO").Caption = TXTCREDITNO.Text
REPDUETOST.Sections(2).Controls("NAME").Caption = TXTCNAME.Text
REPDUETOST.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
REPDUETOST.Sections(2).Controls("TODT").Caption = TXTTODT.Value
REPDUETOST.Sections(2).Controls("ADDR").Caption = RR("ADDR")
REPDUETOST.Sections(5).Controls("ACTBAL").Caption = RR1!ACTB
REPDUETOST.Sections(5).Controls("INTBAL").Caption = "CHECK MI REC"


REPDUETOST.Sections(2).Controls("crtype").Caption = "MI REPORT"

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
Set RR = RCC.OpenResultset("SELECT * FROM MINEW WHERE  NAME='" & TXTCNAME.Text & "' AND TYPE='MI'")
TXTCREDITNO.Text = RR("ACNO")
TXTPHNO.Text = RR("PHNO")
TXTADDR.Text = RR("ADDR")

End Sub

Private Sub TXTCNAME_GotFocus()
On Error GoTo err
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("SELECT DISTINCT NAME FROM MINEW WHERE TYPE='MI' order by name")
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
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE ACNO=" & Val(TXTCREDITNO.Text) & " AND ACHEAD='MI LOAN A/C' AND DAT<'" & TXTFROMDT.Value & "'")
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


TXTBAL.Text = Round(D - C)

End Sub

