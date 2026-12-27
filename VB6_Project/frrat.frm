VERSION 5.00
Begin VB.Form frrat 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "SAI GROUP"
   ClientHeight    =   2190
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4035
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2190
   ScaleWidth      =   4035
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TXTACNO 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400040&
      Height          =   510
      Left            =   1320
      TabIndex        =   0
      Top             =   360
      Width           =   2535
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1320
      Width           =   975
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "AC NO :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400040&
      Height          =   330
      Left            =   360
      TabIndex        =   3
      Top             =   360
      Width           =   930
   End
End
Attribute VB_Name = "frrat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rr As rdoResultset
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection

Dim CMD As Command

Private Sub Command1_Click()
Dim rr As rdoResultset
Dim RR1 As rdoResultset

Set CMD = New Command
CMD.ActiveConnection = de.cn
Set RR1 = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & TXTACNO.Text)
CMD.CommandText = "select * from due where acno = " & TXTACNO.Text & " ORDER BY dat"
CMD.CommandType = adCmdText
'repdue.Refresh
Set repdue.DataSource = CMD.Execute
repdue.Sections(2).Controls(1).Caption = RR1("HNAME")
repdue.Sections(2).Controls(2).Caption = RR1("HADDR")
repdue.Show

End Sub

Private Sub Command2_Click()

End Sub

Private Sub cmdexit_Click()
Unload Me
main.Show
End Sub

Private Sub cmdok_Click()
Dim rr As rdoResultset
Dim RR1 As rdoResultset

Set CMD = New Command
CMD.ActiveConnection = de.cn
If frmtrn.CBOTYPE.Text = "KAT CUSTOMER" Then
Set RR1 = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & TXTACNO.Text & " AND TYPE='KAT'")
CMD.CommandText = "select * from interest where acno = " & TXTACNO.Text & " AND TYPE='KAT' ORDER BY slno"
ElseIf frmtrn.CBOTYPE = "KT CUSTOMER" Then
Set RR1 = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & TXTACNO.Text & " AND TYPE='KT'")
CMD.CommandText = "select * from interest where acno = " & TXTACNO.Text & " AND TYPE='KT' ORDER BY slno"
End If

CMD.CommandType = adCmdText
'reprat.Refresh
Set reprat.DataSource = CMD.Execute
reprat.Sections(2).Controls(1).Caption = RR1("HNAME")
reprat.Sections(2).Controls(2).Caption = RR1("HADDR")
reprat.Sections(2).Controls(29).Caption = RR1("acno")
reprat.Sections(2).Controls(30).Caption = RR1("type")
reprat.Show
End Sub

Private Sub Form_Load()
'de.cn.open "DSN=DSNRF;driver=addrivernoprompt,RSN=interest;", "RT", "KAT"
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
End Sub




Private Sub Form_Unload(Cancel As Integer)
'de.cn.close
Unload frmtrn
End Sub

