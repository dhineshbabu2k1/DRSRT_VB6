VERSION 5.00
Begin VB.Form FRMCHQACNOREP 
   BackColor       =   &H00C0FFC0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "CHEQUE CASH REPORT"
   ClientHeight    =   3015
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5325
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3015
   ScaleWidth      =   5325
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox TXTCONT 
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
      ItemData        =   "FRMCHQACNOREP.frx":0000
      Left            =   3840
      List            =   "FRMCHQACNOREP.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   720
      Width           =   1215
   End
   Begin VB.ComboBox TXTT 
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
      ItemData        =   "FRMCHQACNOREP.frx":0018
      Left            =   3840
      List            =   "FRMCHQACNOREP.frx":001A
      TabIndex        =   3
      Top             =   1440
      Width           =   1215
   End
   Begin VB.ComboBox TXTF 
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
      ItemData        =   "FRMCHQACNOREP.frx":001C
      Left            =   1560
      List            =   "FRMCHQACNOREP.frx":001E
      TabIndex        =   2
      Top             =   1440
      Width           =   1215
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
      ItemData        =   "FRMCHQACNOREP.frx":0020
      Left            =   1560
      List            =   "FRMCHQACNOREP.frx":0030
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton CMDSHOW 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&REPORT"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2040
      Width           =   2175
   End
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&EXIT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2040
      Width           =   2175
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "TYPE :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000040&
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "TO :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000040&
      Height          =   375
      Left            =   2880
      TabIndex        =   8
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "FROM :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000040&
      Height          =   375
      Left            =   240
      TabIndex        =   7
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "CHEQUE CASH REPORT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   615
      Left            =   240
      TabIndex        =   6
      Top             =   120
      Width           =   4815
   End
End
Attribute VB_Name = "FRMCHQACNOREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub CMDSHOW_Click()
On Local Error Resume Next
Dim DL As rdoResultset, RR As rdoResultset
Set RR = RCC.OpenResultset("DELETE FROM REPDAYBOOK")

Set RR = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='" & TXTTYP & "' AND ACNO>=" & Val(TXTF) & " AND ACNO<=" & Val(TXTT) & " ORDER BY ACNO")
    
Do
Set RR1 = RCC.OpenResultset("SELECT nvl(sum(wd),0) as chq,nvl(MAX(BANKNAME),'') as BN,nvl(MAX(CHNO),'') as CH FROM iobsb where PAR LIKE '" & TXTTYP & "-" & RR!ACNO & "%' AND  wd>0 and dat='" & RR!DAT & "'")
If TXTCONT = "ALL" Then
Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (ACNO,DAT,NAME,PAR,TYPE,REC,PAY,SUBTOT,TOT,SUBTOTREC) VALUES(" & RR!ACNO & ",'" & RR!DAT & "','" & RR!HNAME & "','" & RR1!BN & "','" & RR1!CH & "'," & RR1!CHQ & "," & RR!actamt - RR1!CHQ & "," & RR!actamt & "," & RR!NETINT & "," & RR!MAMT & ")")
Else
If RR1!CHQ > 0 Then Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (ACNO,DAT,NAME,PAR,TYPE,REC,PAY,SUBTOT,TOT,SUBTOTREC) VALUES(" & RR!ACNO & ",'" & RR!DAT & "','" & RR!HNAME & "','" & RR1!BN & "','" & RR1!CH & "'," & RR1!CHQ & "," & RR!actamt - RR1!CHQ & "," & RR!actamt & "," & RR!NETINT & "," & RR!MAMT & ")")
End If
RR.MoveNext
Loop Until RR.EOF
CMD.CommandText = "select * from REPDAYBOOK ORDER BY ACNO"
Set RPTCHQACNO.DataSource = CMD.Execute
RPTCHQACNO.Sections(2).Controls("FROMDT").Caption = TXTF
RPTCHQACNO.Sections(2).Controls("TODT").Caption = TXTT
RPTCHQACNO.Sections(2).Controls("LBLNAM").Caption = TXTTYP & "-" & TXTCONT
RPTCHQACNO.Show
End Sub

Private Sub Form_Load()
On Local Error Resume Next
Call MDL.rdoconn
TXTTYP = "MF"
TXTCONT = "ALL"
End Sub

Private Sub AcNoGotFocus()
On Local Error Resume Next
Dim RR As rdoResultset

Set RR = RCC.OpenResultset("SELECT acno FROM newentry WHERE type='" & TXTTYP & "' ORDER BY acno")
TXTF.CLEAR
TXTT.CLEAR
Do
TXTF.AddItem RR!ACNO
TXTT.AddItem RR!ACNO
RR.MoveNext
Loop Until RR.EOF

End Sub

Private Sub TXTF_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Or KeyAscii = 46 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTT_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Or KeyAscii = 46 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTTYP_LostFocus()
AcNoGotFocus
End Sub
