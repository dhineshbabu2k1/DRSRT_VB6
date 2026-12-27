VERSION 5.00
Begin VB.Form RFRMPERSONAL 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "RF FC"
   ClientHeight    =   2760
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4725
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2760
   ScaleWidth      =   4725
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command2 
      BackColor       =   &H00E0E0E0&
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
      Left            =   2880
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1200
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Photo"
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
      Left            =   1200
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1920
      Width           =   1215
   End
   Begin VB.TextBox txtacno 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   1680
      TabIndex        =   0
      Text            =   " "
      Top             =   360
      Width           =   2535
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Address"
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
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1200
      Width           =   1215
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Document"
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
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A/C No :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   360
      TabIndex        =   3
      Top             =   360
      Width           =   1005
   End
End
Attribute VB_Name = "RFRMPERSONAL"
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
On Error GoTo ERR
Dim A As String
Dim PH As rdoResultset
Set PH = RCC.OpenResultset("SELECT * FROM FINANCE WHERE ACNO=" & TXTACNO.Text)
A = PH("PHOTO")
frmphoto.photo.Picture = LoadPicture(A)
frmphoto.Show
Exit Sub
ERR:
If ERR.Number = 54 Then
MsgBox "Photo Not found !!"
TXTACNO.SetFocus
End If


End Sub

Private Sub cmdexit_Click()
On Error GoTo ERR
Dim DOC As rdoResultset
Set DOC = RCC.OpenResultset("SELECT * FROM FINANCE WHERE ACNO=" & TXTACNO.Text)
FRMDOC1.PICDOC1.Picture = LoadPicture(DOC("DOC1"))
FRMDOC1.Show
Exit Sub
ERR:
If ERR.Number = 53 Then
MsgBox "File not found !!"
TXTACNO.SetFocus
End If

End Sub

Private Sub cmdok_Click()
Dim rr As rdoResultset
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from FINANCE where acno= " & TXTACNO.Text
CMD.CommandType = adCmdText
Set reppersonal.DataSource = CMD.Execute
reppersonal.Show
End Sub


Private Sub Command2_Click()
Unload Me
main.Show
End Sub


Private Sub Form_Load()
de.cn.Open "DSN=DSNRF;driver=addrivernoprompt,RSN=finance;", "RT", "KAT"
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")

End Sub



Private Sub Form_Unload(Cancel As Integer)
de.cn.Close

End Sub
