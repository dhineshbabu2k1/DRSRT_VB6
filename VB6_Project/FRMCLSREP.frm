VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMCLSBALREP 
   BackColor       =   &H00C0FFFF&
   Caption         =   "CLOSING BALANCE REPORT"
   ClientHeight    =   2295
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4485
   LinkTopic       =   "Form1"
   ScaleHeight     =   2295
   ScaleWidth      =   4485
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox TXTROU 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      ItemData        =   "FRMCLSREP.frx":0000
      Left            =   1680
      List            =   "FRMCLSREP.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00C0FFC0&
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
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1680
      Width           =   1035
   End
   Begin VB.ComboBox TXTTYP 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      ItemData        =   "FRMCLSREP.frx":0004
      Left            =   3120
      List            =   "FRMCLSREP.frx":0014
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton CMDOK 
      BackColor       =   &H00C0FFC0&
      Caption         =   "&VIEW"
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
      Left            =   1680
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1680
      Width           =   975
   End
   Begin MSComCtl2.DTPicker TXTDT 
      Height          =   495
      Left            =   1680
      TabIndex        =   2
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
      Format          =   120717313
      CurrentDate     =   41048
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   720
      TabIndex        =   6
      Top             =   960
      Width           =   825
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Route :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   600
      TabIndex        =   5
      Top             =   240
      Width           =   1020
   End
End
Attribute VB_Name = "FRMCLSBALREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CMD As Command

Private Sub cmdok_Click()
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim DEL As rdoResultset
Me.MousePointer = 11

Set DEL = RCC.OpenResultset("DELETE FROM LOGSHEET")
If TXTROU.Text = "ALL" Then
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='" & TXTTYP.Text & "' AND DAT<='" & TXTDT.Value & "' ORDER BY acno")
Else
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='" & TXTTYP.Text & "' AND HROOT='" & TXTROU.Text & "' AND DAT<='" & TXTDT.Value & "' ORDER BY acno")
End If
Do

Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(AMT),0) AS LN,MAX(DUEDT) AS CLDT FROM INTEREST WHERE TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)
Set RR2 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS PD FROM DAYBOOK WHERE TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO & " AND ACHEAD='" & Trim(TXTTYP.Text) + " LOAN A/C" & "' AND DAT<='" & TXTDT.Value & "'")
If Val(RR1!LN - RR2!PD) > 0 Then Set DEL = RCC.OpenResultset("INSERT INTO LOGSHEET (ACNO,NAME,PEND,DuEDT) VALUES(" & rr!ACNO & ",'" & rr!HNAME & "'," & RR1!LN - RR2!PD & ",'" & RR1!cldt & "')")
rr.MoveNext
Loop Until rr.EOF



Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from logsheet ORDER BY ACNO"
CMD.CommandType = adCmdText
Set REPCB.DataSource = CMD.Execute

REPCB.Sections(2).Controls("LBLTIT").Caption = Trim(TXTROU.Text) & " " & Trim(TXTTYP.Text) & " " & Trim(TXTDT.Value)
REPCB.Show

Me.MousePointer = 1


End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub Form_Load()
On Error Resume Next
MDL.rdoconn

Dim RR1 As rdoResultset
TXTROU.AddItem "ALL"
Set RR1 = RCC.OpenResultset("select distinct HROOT from NEWENTRY order by hROOT")
Do
TXTROU.AddItem RR1!HROOT
RR1.MoveNext
Loop Until RR1.EOF
TXTROU.Text = "ALL"
TXTTYP.Text = "DF"
TXTDT.Value = Format(Now, "DD-MMM-YYYY")
End Sub
