VERSION 5.00
Begin VB.Form FRMLOGIN2 
   BackColor       =   &H00808080&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Login"
   ClientHeight    =   4305
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5940
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4305
   ScaleWidth      =   5940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Index           =   1
      Left            =   480
      TabIndex        =   6
      Top             =   1080
      Width           =   4695
      Begin VB.TextBox txtPassword 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1680
         PasswordChar    =   "*"
         TabIndex        =   1
         Top             =   840
         Width           =   2055
      End
      Begin VB.TextBox txtUser 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   285
         Left            =   1680
         TabIndex        =   0
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Password :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   360
         TabIndex        =   8
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "User Name :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   1
         Left            =   360
         TabIndex        =   7
         Top             =   360
         Width           =   1305
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   735
      Left            =   480
      TabIndex        =   5
      Top             =   2760
      Width           =   4695
      Begin VB.CommandButton Command1 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Change &Password"
         Default         =   -1  'True
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1440
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.CommandButton cmdOK 
         BackColor       =   &H00C0E0FF&
         Caption         =   "&OK"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   240
         Width           =   975
      End
      Begin VB.CommandButton cmdCancel 
         BackColor       =   &H00C0E0FF&
         Cancel          =   -1  'True
         Caption         =   "&Exit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3360
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   240
         Width           =   1095
      End
      Begin VB.Data Data3 
         Caption         =   "Data3"
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   345
         Left            =   360
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   ""
         Top             =   840
         Visible         =   0   'False
         Width           =   1140
      End
   End
End
Attribute VB_Name = "FRMLOGIN2"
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
On Error GoTo ErrorHandler


Me.MousePointer = 11
    Dim i, J As Integer
Dim key1, A, userid1, password1 As String
Set RE = rdoEnvironments(0)
Set dbs = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
Set rspass = dbs.OpenResultset("SELECT * FROM PASSWORD", rdOpenDynamic, rdConcurValues)
For J = 1 To Len(txtPassword.Text)
A = Mid(txtPassword.Text, J, 1)
key1 = key1 & Chr(Asc(A) + 21)
Next J
userid1 = txtUser.Text
If Len(userid1) <> 0 Then
password1 = txtPassword.Text
If Len(password1) <> 0 Then
rspass.MoveLast
rspass.MoveFirst
Do Until rspass.EOF
If userid1 = rspass("userid") And key1 = rspass("key") Then
       If txtUser = "" Or txtPassword = "" Then
       MsgBox ("You must enter User name and Password"), _
       vbOKOnly + vbInformation, gsDialogtitle
       txtUser.SetFocus
       Me.MousePointer = 1
      Else
      strConnect = " Provider=SQLOLEDB,Server = mmaserver;" _
        & "DSN = dsnrtMF,UID=RTMF,pwd=sai_baba; User ID =" & txtUser _
        & ";Password =" & txtPassword

'.Show
txtUser.Text = ""
txtPassword.Text = ""
Unload Me
Me.MousePointer = 1

      End If

ErrorHandler:
Exit Sub
Else
rspass.MoveNext
End If
Loop
'Next i
Else
End If
Else
End If
MsgBox "Enter proper userid and password", vbOKOnly, "SITAMS"
txtUser.Text = ""
txtPassword.Text = ""
txtUser.SetFocus
Me.MousePointer = 1


End Sub

