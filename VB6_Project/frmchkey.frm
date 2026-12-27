VERSION 5.00
Begin VB.Form frmchkey 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "RF"
   ClientHeight    =   3240
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4575
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3240
   ScaleWidth      =   4575
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CMDOK 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Ok"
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
      Left            =   2040
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2640
      Width           =   975
   End
   Begin VB.TextBox txtconpw 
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
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   1800
      PasswordChar    =   "*"
      TabIndex        =   4
      Top             =   1920
      Width           =   2535
   End
   Begin VB.TextBox txtnewpw 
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
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   1800
      PasswordChar    =   "*"
      TabIndex        =   3
      Top             =   1440
      Width           =   2535
   End
   Begin VB.TextBox txtoldpw 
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
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   1800
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   960
      Width           =   2535
   End
   Begin VB.TextBox txtuserid 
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
      Height          =   375
      Left            =   1800
      TabIndex        =   1
      Top             =   480
      Width           =   2535
   End
   Begin VB.CommandButton cmdcancel 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Cancel"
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
      Left            =   3120
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2640
      Width           =   975
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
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
      Top             =   2640
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "User ID   :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   720
      TabIndex        =   9
      Top             =   480
      Width           =   1035
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Old Password :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   240
      TabIndex        =   8
      Top             =   960
      Width           =   1575
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "New Password :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   120
      TabIndex        =   7
      Top             =   1440
      Width           =   1665
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Conform Password :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   -240
      TabIndex        =   6
      Top             =   1920
      Width           =   2070
   End
End
Attribute VB_Name = "frmchkey"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim query As QueryDef
Dim RE As rdoEnvironment
Dim dbs As rdoConnection
Dim rspass As rdoResultset

Private Sub cmdcancel_Click()
Unload Me
fmlogin.Show

End Sub

Private Sub cmdok_Click()
Dim i, J As Integer
Dim key1, A, userid1, password1 As String
Set RE = rdoEnvironments(0)
Set dbs = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
Set rspass = dbs.OpenResultset("SELECT * FROM PASSWORD", rdOpenDynamic, rdConcurValues)
For J = 1 To Len(txtoldpw.Text)
A = Mid(txtoldpw.Text, J, 1)
key1 = key1 & Chr(Asc(A) + 21)
Next J
userid1 = txtuserid.Text
If Len(userid1) <> 0 Then
password1 = txtoldpw.Text
If Len(password1) <> 0 Then
rspass.MoveLast
rspass.MoveFirst
For i = 0 To rspass.RowCount - 1
If userid1 = rspass("userid") And key1 = rspass("password") Then
Call CKNEW
Exit Sub
Else
rspass.MoveNext
End If
Next i
Else
End If
Else
End If
MsgBox "Enter proper userid and pw", vbOKOnly, "SITAMS"
txtuserid.Text = ""
txtoldpw.Text = ""
txtnewpw.Text = ""
txtconpw.Text = ""

End Sub



Public Sub pass()
Dim QDF As QueryDef
Dim dbs As Database
Dim rst As Recordset
Dim STR As String
Dim i, J As Integer
Dim newkey1 As String
Dim A As String
For J = 1 To Len(txtnewpw.Text)
A = Mid(txtnewpw.Text, J, 1)
newkey1 = newkey1 & Chr(Asc(A) + 21)
Next J
STR = "UPDATE PASSWORD" _
& " SET KEY = '" & newkey1 & "'" _
& " Where (KEY = '" & txtoldpw.Text & "')"
Set QDF = dbs.CreateQueryDef("", STR)
dbs.Execute STR
MsgBox ("O.K, Successfully changed !")
txtuserid.Text = ""
txtoldpw.Text = ""
txtnewpw.Text = ""
txtconpw.Text = ""

End Sub
Public Sub CKNEW()
If txtnewpw.Text = "" Then
MsgBox "ENTER CORRECT PASSWORD", vbInformation, "PASSWORD"
txtuserid.Text = ""
txtoldpw.Text = ""
txtnewpw.Text = ""
txtconpw.Text = ""
ElseIf txtnewpw.Text <> txtconpw.Text Then
MsgBox "ENTER PROPER PASSWORD", vbCritical, "NEW PASSWORD"
txtuserid.Text = ""
txtoldpw.Text = ""
txtnewpw.Text = ""
txtconpw.Text = ""
Exit Sub
End If
Dim i, J As Integer
'frmpassword1 -2
Dim newkey1 As String
Dim A As String
rspass.Edit
For J = 1 To Len(txtnewpw.Text)
A = Mid(txtnewpw.Text, J, 1)
newkey1 = newkey1 & Chr(Asc(A) + 21)
Next J
rspass("password") = newkey1
rspass.Update
MsgBox "'O.K' The keyword has changed", vbOKOnly, "keyword changed"
txtnewpw.Text = ""
txtconpw.Text = ""
txtuserid.Text = ""
txtoldpw.Text = ""

End Sub




