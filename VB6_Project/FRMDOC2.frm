VERSION 5.00
Begin VB.Form FRMDOC2 
   BackColor       =   &H00C0E0FF&
   Caption         =   "MFC"
   ClientHeight    =   9000
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9000
   ScaleWidth      =   12000
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.PictureBox PICDOC2 
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      Height          =   8415
      Left            =   0
      ScaleHeight     =   8415
      ScaleWidth      =   12015
      TabIndex        =   1
      Top             =   480
      Width           =   12015
      Begin VB.CommandButton Command1 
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
         Left            =   9840
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   7200
         Width           =   1695
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Next"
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
         Left            =   8160
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   7200
         Width           =   1695
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0E0E0&
      Caption         =   "DOCUMENT - 2"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11895
   End
End
Attribute VB_Name = "FRMDOC2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection


Private Sub Command1_Click()
Unload Me
frmpersonal.Show

End Sub


Private Sub Command2_Click()

Dim DOC As rdoResultset
Set DOC = RCC.OpenResultset("SELECT * FROM FINANCE WHERE ACNO='" & frmpersonal.TXTACNO.Text & "'")
FRMDOC3.PICDOC2.Picture = LoadPicture(DOC("DOC3"))
FRMDOC3.Show
Unload Me
End Sub

Private Sub Form_Load()
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")

End Sub

