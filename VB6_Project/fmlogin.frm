VERSION 5.00
Begin VB.Form fmlogin 
   Caption         =   "RADHA AMMAAL"
   ClientHeight    =   10950
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   18960
   LinkTopic       =   "Form1"
   ScaleHeight     =   10950
   ScaleWidth      =   18960
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFC0C0&
      FillColor       =   &H00004000&
      ForeColor       =   &H000000FF&
      Height          =   11295
      Left            =   -360
      ScaleHeight     =   11235
      ScaleWidth      =   20670
      TabIndex        =   5
      Top             =   0
      Width           =   20730
      Begin VB.CommandButton Command2 
         Caption         =   "Command2"
         Height          =   735
         Left            =   960
         TabIndex        =   15
         Top             =   840
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Timer Timer5 
         Interval        =   800
         Left            =   1440
         Top             =   3600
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
         ForeColor       =   &H00000000&
         Height          =   405
         IMEMode         =   3  'DISABLE
         Left            =   14400
         PasswordChar    =   "*"
         TabIndex        =   1
         Top             =   4440
         Width           =   2055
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
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   14400
         TabIndex        =   0
         Top             =   3960
         Width           =   2055
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H0000FF00&
         Caption         =   "Change Password"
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
         Left            =   15120
         MaskColor       =   &H0080FF80&
         Picture         =   "fmlogin.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   5040
         Width           =   1455
      End
      Begin VB.CommandButton cmdOK 
         BackColor       =   &H0000FF00&
         Caption         =   "OK"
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
         Left            =   12960
         MaskColor       =   &H00FFFFC0&
         Picture         =   "fmlogin.frx":2B781
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5040
         Width           =   975
      End
      Begin VB.CommandButton cmdCancel 
         BackColor       =   &H0000FF00&
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         DownPicture     =   "fmlogin.frx":56F02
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
         Left            =   14040
         MaskColor       =   &H0080FF80&
         Picture         =   "fmlogin.frx":5ED06
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5040
         Width           =   975
      End
      Begin VB.Timer Timer3 
         Interval        =   1500
         Left            =   7440
         Top             =   5400
      End
      Begin VB.Timer Timer1 
         Interval        =   1000
         Left            =   4440
         Top             =   6720
      End
      Begin VB.Timer Timer2 
         Interval        =   1500
         Left            =   3000
         Top             =   6720
      End
      Begin VB.Data Data2 
         Caption         =   "Data2"
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   345
         Left            =   2280
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   ""
         Top             =   4560
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.Timer Timer4 
         Interval        =   1500
         Left            =   720
         Top             =   6840
      End
      Begin VB.Image P3 
         Height          =   3525
         Left            =   9480
         Picture         =   "fmlogin.frx":8A487
         Stretch         =   -1  'True
         Top             =   3600
         Width           =   2505
      End
      Begin VB.Image P1 
         Height          =   3615
         Left            =   9480
         Picture         =   "fmlogin.frx":ACC95
         Stretch         =   -1  'True
         Top             =   3600
         Width           =   2535
      End
      Begin VB.Image P2 
         Height          =   3855
         Left            =   9480
         Picture         =   "fmlogin.frx":B39F1
         Stretch         =   -1  'True
         Top             =   3480
         Width           =   2295
      End
      Begin VB.Image IM 
         Height          =   4785
         Left            =   8640
         Picture         =   "fmlogin.frx":C21E0
         Stretch         =   -1  'True
         Top             =   2760
         Width           =   4140
      End
      Begin VB.Shape LINE1 
         BorderStyle     =   3  'Dot
         Height          =   1095
         Left            =   15360
         Shape           =   4  'Rounded Rectangle
         Top             =   10440
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.Label GAN 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RT"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   48
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFC0FF&
         Height          =   1080
         Left            =   15840
         TabIndex        =   14
         Top             =   10320
         Visible         =   0   'False
         Width           =   1230
      End
      Begin VB.Label HED 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RADHA AMMAAL"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   48
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   1095
         Index           =   0
         Left            =   4920
         TabIndex        =   13
         Top             =   960
         Width           =   8295
      End
      Begin VB.Label GAN2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "YOU"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   48
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   1095
         Left            =   12840
         TabIndex        =   12
         Top             =   8280
         Width           =   2130
      End
      Begin VB.Label GAN1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "WELCOMES"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   48
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   1095
         Left            =   6840
         TabIndex        =   11
         Top             =   8280
         Width           =   5790
      End
      Begin VB.Shape LINE2 
         BorderColor     =   &H008080FF&
         BorderStyle     =   3  'Dot
         Height          =   1335
         Left            =   6720
         Top             =   8280
         Width           =   8295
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
         ForeColor       =   &H00400000&
         Height          =   375
         Left            =   13080
         TabIndex        =   10
         Top             =   4440
         Width           =   1335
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
         ForeColor       =   &H00400000&
         Height          =   330
         Index           =   1
         Left            =   12960
         TabIndex        =   9
         Top             =   3960
         Width           =   1350
      End
      Begin VB.Label LBLWEEK 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Label2"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   495
         Left            =   17160
         TabIndex        =   8
         Top             =   240
         Width           =   1260
      End
      Begin VB.Label LBLTIME 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Label3"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   555
         Left            =   17160
         TabIndex        =   7
         Top             =   1320
         Width           =   1380
      End
      Begin VB.Label LBLDATE 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Label4"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   555
         Left            =   17160
         TabIndex        =   6
         Top             =   840
         Width           =   1260
      End
   End
End
Attribute VB_Name = "fmlogin"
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
End
End Sub

Private Sub cmdok_Click()
On Error GoTo ErrorHandler
Dim D As Date
Dim rrr As rdoResultset



Me.MousePointer = 11
    Dim i, J As Integer
Dim key1, A, userid1, password1 As String
Set RE = rdoEnvironments(0)
Set dbs = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=SAI_BABA")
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
If userid1 = rspass("userid") And key1 = rspass("password") Then
       If txtUser = "" Or txtPassword = "" Then
       MsgBox ("You must enter User name and Password"), _
       vbOKOnly + vbInformation, gsDialogtitle
       txtUser.SetFocus
       Me.MousePointer = 1
      Else
    '  strConnect = " Provider=SQLOLEDB,Server = mmaserver;" _
      '  & "DSN = dsnrtMF,UID=RTMF,pwd=sai_baba; User ID =" & txtUser _
      '  & ";Password =" & txtPassword
'      DE.CN.Open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook;", "RT", "KAT"

Set rrr = dbs.OpenResultset("select * from password where userid='" & txtUser.Text & "' and password='" & txtPassword.Text & "'")

main.Show
'txtUser.Text = ""
'txtPassword.Text = ""
Me.Hide
Me.MousePointer = 1
'de.cn.close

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

Private Sub Command1_Click()
frmchkey.Show
Unload Me
End Sub

Private Sub Command2_Click()
BILLAMT = 10000
BILLNAME = "test"
BILLPAR = "Int : 10 Doc 1000"
BILLACNO = 1
BILLTYPE = "ff NEW"
BILLADDR = "address"

BILLDATE = "26-jan-2022"
Call VOUBILL.PRNBILL
End Sub

Private Sub Form_Load()
On Error Resume Next
GAN.ForeColor = QBColor(1)
GAN1.ForeColor = QBColor(2)
GAN2.ForeColor = QBColor(3)

Line1.BorderColor = QBColor(5)
Line2.BorderColor = QBColor(4)
'p1.Visible = True

'If DE1.cn1.State <> 0 Then
'DE1.cn1.Close
'Else
''DE1.CN1.Open "DSN=CONNE;driver=addrivernoprompt,RSN=COIN;", "RTmf", "SAI_BABA"
'End If
'de1.cn1.Open "DSN=connrtmf;driver=addrivernoprompt,RSN=COIN;", "RTmf", "SAI_BABA"
Set RE = rdoEnvironments(0)
Set dbs = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "uid=RTMF;pwd=SAI_BABA")
TM = Format(Now, "HH:MM")

End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

End Sub

Private Sub Frame3_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub p31_Click()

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


Private Sub Timer4_Timer()
LBLDATE.Caption = Format(Date, "DD-MMM-YY")
LBLWEEK.Caption = Format(Date, "DDDD")
LBLTIME.Caption = Format(time, "HH:MM:SS AM/PM")
End Sub

Private Sub Timer5_Timer()
If P1.Visible = True Then
P2.Visible = True
P1.Visible = False
P3.Visible = False
ElseIf P2.Visible = True Then
P2.Visible = False
P3.Visible = True
P1.Visible = False
ElseIf P3.Visible = True Then
P1.Visible = True
P2.Visible = False
P3.Visible = False
End If
End Sub

