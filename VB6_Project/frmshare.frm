VERSION 5.00
Begin VB.Form frmshare 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SHARE"
   ClientHeight    =   6210
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7635
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6210
   ScaleWidth      =   7635
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdedit 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Edit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4320
      MaskColor       =   &H00FF8080&
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4680
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton cmddue 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Due"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3000
      MaskColor       =   &H00FF8080&
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   4680
      UseMaskColor    =   -1  'True
      Width           =   1095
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
      Height          =   495
      Left            =   5640
      MaskColor       =   &H00FF8080&
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   4680
      UseMaskColor    =   -1  'True
      Width           =   1095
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
      Height          =   495
      Left            =   1440
      MaskColor       =   &H00FF8080&
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4680
      UseMaskColor    =   -1  'True
      Width           =   1215
   End
   Begin VB.TextBox txtaddr 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2295
      Left            =   1440
      MultiLine       =   -1  'True
      TabIndex        =   1
      Text            =   "frmshare.frx":0000
      Top             =   2040
      Width           =   5295
   End
   Begin VB.TextBox TXTNAME 
      BackColor       =   &H00E0E0E0&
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
      Left            =   1440
      TabIndex        =   0
      Text            =   " "
      Top             =   1320
      Width           =   5295
   End
   Begin VB.TextBox TXTTYPE 
      BackColor       =   &H00E0E0E0&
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
      Height          =   375
      Left            =   4320
      Locked          =   -1  'True
      TabIndex        =   4
      TabStop         =   0   'False
      Text            =   " "
      Top             =   600
      Width           =   1335
   End
   Begin VB.TextBox TXTACNO 
      BackColor       =   &H00E0E0E0&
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
      Height          =   375
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   2
      TabStop         =   0   'False
      Text            =   " "
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Address :"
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
      Left            =   360
      TabIndex        =   7
      Top             =   2160
      Width           =   1005
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      Height          =   240
      Left            =   360
      TabIndex        =   6
      Top             =   1440
      Width           =   780
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TYPE :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3240
      TabIndex        =   5
      Top             =   600
      Width           =   735
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "AC NO :"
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
      Left            =   240
      TabIndex        =   3
      Top             =   600
      Width           =   825
   End
End
Attribute VB_Name = "frmshare"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection

Private Sub cmddue_Click()
Me.MousePointer = 11
frmduedet.Show
frmduedet.TXTTYPE.Text = "SHR"
frmduedet.TXTACNO.SetFocus
'Unload Me
Me.MousePointer = 1

End Sub

Private Sub cmdedit_Click()
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("update shar set name='" & Trim(TXTNAME.Text) & "',addr='" & TXTADDR.Text & "' where acno=" & Val(TXTACNO.Text))
TXTNAME.Text = ""
TXTADDR.Text = ""
TXTACNO.Text = ""

Set rr = RCC.OpenResultset("select max(Acno) as acno from shar")
TXTACNO.Text = rr("acno") + 1
TXTTYPE.Text = "SHR"

cmdok.Enabled = True
cmdEdit.Enabled = False

End Sub

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
Dim RR1 As rdoResultset
Dim INS As rdoResultset

Set RR1 = RCC.OpenResultset("insert into shar values(" & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "','" & TXTNAME.Text & "','" & TXTADDR.Text & "')")
Set INS = RCC.OpenResultset("select max(Acno) as acno from shar")
TXTACNO.Text = INS("acno") + 1
TXTTYPE.Text = "SHR"
TXTNAME.Text = ""
TXTADDR.Text = ""
TXTNAME.SetFocus

End Sub

Private Sub Command1_Click()
Dim rr As rdoResultset
Dim RR1 As rdoResultset

Dim A
A = MsgBox("Are you sure, You want to delete !", vbOKCancel, "DELETE")
If A = vbYes Then
Set RR1 = RCC.OpenResultset("DELETE FROM SHAR WHERE ACNO=" & Val(TXTACNO.Text))
Else
TXTNAME.Text = ""
TXTADDR.Text = ""
TXTTYPE.Text = ""
TXTACNO.SetFocus
End If




End Sub

Private Sub Form_Load()
Dim A
Dim rr As rdoResultset
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
Set rr = RCC.OpenResultset("select max(Acno) as acno from shar")
If rr("ACNO") <> "" Then

TXTACNO.Text = rr("acno") + 1
Else
TXTACNO.Text = 1
End If
TXTTYPE.Text = "SHR"

'de.cn.open "DSN=DSNRF;driver=addrivernoprompt,RSN=finance;", "RT", "KAT"


End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next

'de.cn.close

End Sub

Private Sub txtacno_LostFocus()


On Error Resume Next
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("select * from shar where acno=" & Val(TXTACNO.Text))
TXTNAME.Text = rr("name")
TXTADDR.Text = rr("addr")
TXTTYPE.Text = rr("type")

End Sub

Private Sub txtaddr_GotFocus()

Exit Sub
End Sub

Private Sub txtname_GotFocus()
On Error Resume Next

On Error Resume Next
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("select * from shar where acno=" & Val(TXTACNO.Text))
TXTNAME.Text = rr("name")
TXTADDR.Text = rr("addr")
TXTTYPE.Text = rr("type")

End Sub

Private Sub TXTNAME_KeyDown(KeyCode As Integer, Shift As Integer)
Dim k As String
If KeyCode = 40 Then
k = InputBox("Enter Password", "Password")
If k = fmlogin.txtUser.Text Then
frmpopup.Show
cmdok.Enabled = False
cmdEdit.Enabled = True
End If
End If

End Sub

