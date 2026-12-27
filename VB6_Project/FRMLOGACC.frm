VERSION 5.00
Begin VB.Form FRMLOGACC 
   Caption         =   "RADHAMMAL"
   ClientHeight    =   3120
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   ScaleHeight     =   3120
   ScaleWidth      =   4800
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      BackColor       =   &H00E0E0E0&
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      DownPicture     =   "FRMLOGACC.frx":0000
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1680
      MaskColor       =   &H0080FF80&
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2160
      Width           =   975
   End
   Begin VB.CommandButton cmdOK 
      BackColor       =   &H00E0E0E0&
      Caption         =   "OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   600
      MaskColor       =   &H00FFFFC0&
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2160
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Change Password"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2760
      MaskColor       =   &H0080FF80&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2160
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtUser 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   405
      Left            =   1920
      TabIndex        =   0
      Top             =   600
      Width           =   2055
   End
   Begin VB.TextBox txtPassword 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   405
      IMEMode         =   3  'DISABLE
      Left            =   1920
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   1320
      Width           =   2055
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "User Name :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   330
      Index           =   1
      Left            =   480
      TabIndex        =   6
      Top             =   600
      Width           =   1350
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Password :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   600
      TabIndex        =   5
      Top             =   1320
      Width           =   1335
   End
End
Attribute VB_Name = "FRMLOGACC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim dbsAcad As Database
Dim RE As rdoEnvironment
Dim rspass As rdoResultset
Dim dbs As rdoConnection
Dim query As QueryDef
Dim strConnect As String
Dim i, J As Integer
Dim key1, A, userid1, password1 As String
'FRLOGIN
' Login form for UserID and Password
Const gsDialogtitle = "Academic Grades System"


Private Sub cmdcancel_Click()
Unload Me
End Sub

Private Sub cmdok_Click()

If Trim(txtUser) = "DRS" And Trim(txtPassword) = "0685" Then
lblname = ""
lblname = "ACCOUNTS"
Call MDLLBL.LBLENABLE: Unload Me
End If
''On Error GoTo ErrorHandler
'Dim D As Date
'Dim rrr As rdoResultset
'
'
'
'Me.MousePointer = 11
'    Dim i, J As Integer
'Dim key1, A, userid1, password1 As String
'Set RE = rdoEnvironments(0)
'Set dbs = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=SAI_BABA")
'Set rspass = dbs.OpenResultset("SELECT * FROM PASSWORD", rdOpenDynamic, rdConcurValues)
'For J = 1 To Len(txtPassword.Text)
'A = Mid(txtPassword.Text, J, 1)
'key1 = key1 & Chr(Asc(A) + 21)
'Next J
'userid1 = txtUser.Text
'If Len(userid1) <> 0 Then
'password1 = txtPassword.Text
'If Len(password1) <> 0 Then
'rspass.MoveLast
'rspass.MoveFirst
'Do Until rspass.EOF
'If userid1 = "DRS" And key1 = rspass("password") Then
'       If txtUser = "" Or txtPassword = "" Then
'       MsgBox ("You must enter User name and Password"), _
'       vbOKOnly + vbInformation, gsDialogtitle
'       txtUser.SetFocus
'       Me.MousePointer = 1
'      Else
'    '  strConnect = " Provider=SQLOLEDB,Server = mmaserver;" _
'      '  & "DSN = dsnrtMF,UID=RTMF,pwd=sai_baba; User ID =" & txtUser _
'      '  & ";Password =" & txtPassword
''      DE.CN.Open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook;", "RT", "KAT"
'
'Set rrr = dbs.OpenResultset("select * from password where userid='DSG' and password='" & txtPassword.Text & "'")
'
'lblname = ""
'lblname = "ACCOUNTS"
'Call MDLLBL.LBLENABLE
'Unload Me
'Me.MousePointer = 1
''de.cn.close
'
'      End If
'
'ErrorHandler:
'Exit Sub
'Else
'rspass.MoveNext
'End If
'Loop
''Next i
'Else
'End If
'Else
'End If
'MsgBox "Enter proper userid and password", vbOKOnly, "SITAMS"
'txtUser.Text = ""
'txtPassword.Text = ""
'txtUser.SetFocus
'Me.MousePointer = 1


End Sub




Private Sub Command1_Click()
frmchkey.Show
Unload Me
End Sub



Private Sub Form_Load()

'DE1.CN1.Open "DSN=CONNE;driver=addrivernoprompt,RSN=COIN;", "RTmf", "SAI_BABA"


End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

End Sub

Private Sub Frame3_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub p31_Click()

End Sub

Private Sub P1_Click()
End Sub

Private Sub LBLTIME_Click()
End Sub

Private Sub Timer1_Timer()
'If GAN.ForeColor = QBColor(1) Then
'HED(0).ForeColor = QBColor(7)
'HED(1).ForeColor = QBColor(8)
'HED(2).ForeColor = QBColor(9)
'
'GAN.ForeColor = QBColor(4)
'GAN1.ForeColor = QBColor(5)
'GAN2.ForeColor = QBColor(6)
'Line1.BorderColor = QBColor(15)
'Line2.BorderColor = QBColor(14)
'ElseIf GAN.ForeColor = QBColor(4) Then
'HED(0).ForeColor = QBColor(1)
'HED(1).ForeColor = QBColor(2)
'HED(2).ForeColor = QBColor(3)
'
'GAN.ForeColor = QBColor(13)
'GAN1.ForeColor = QBColor(8)
'GAN2.ForeColor = QBColor(9)
'Line1.BorderColor = QBColor(13)
'Line2.BorderColor = QBColor(12)
'ElseIf GAN.ForeColor = QBColor(13) Then
'HED(0).ForeColor = QBColor(4)
'HED(1).ForeColor = QBColor(5)
'HED(2).ForeColor = QBColor(6)
'
'GAN.ForeColor = QBColor(15)
'GAN1.ForeColor = QBColor(12)
'GAN2.ForeColor = QBColor(11)
'Line1.BorderColor = QBColor(10)
'Line2.BorderColor = QBColor(9)
'ElseIf GAN.ForeColor = QBColor(15) Then
'HED(0).ForeColor = QBColor(12)
'HED(1).ForeColor = QBColor(13)
'HED(2).ForeColor = QBColor(14)
'
'GAN.ForeColor = QBColor(1)
'GAN1.ForeColor = QBColor(15)
'GAN2.ForeColor = QBColor(14)
'Line1.BorderColor = QBColor(3)
'Line2.BorderColor = QBColor(2)
'End If
End Sub


