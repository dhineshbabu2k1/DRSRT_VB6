VERSION 5.00
Begin VB.Form FRMEXP 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "RF"
   ClientHeight    =   5190
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5520
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5190
   ScaleWidth      =   5520
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboname 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   450
      ItemData        =   "FRMEXP.frx":0000
      Left            =   1920
      List            =   "FRMEXP.frx":000A
      TabIndex        =   1
      Text            =   "cboname"
      Top             =   1680
      Width           =   3015
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3720
      MaskColor       =   &H000000C0&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4440
      Width           =   1095
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1920
      MaskColor       =   &H000000C0&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4440
      Width           =   1095
   End
   Begin VB.TextBox txtamt 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   540
      Left            =   1920
      TabIndex        =   3
      Top             =   3480
      Width           =   3015
   End
   Begin VB.ComboBox cbotyp 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   450
      ItemData        =   "FRMEXP.frx":0023
      Left            =   1920
      List            =   "FRMEXP.frx":002D
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1080
      Width           =   3015
   End
   Begin VB.TextBox txtdesc 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   1050
      Left            =   1920
      TabIndex        =   2
      Top             =   2280
      Width           =   3015
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Amount :"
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
      Left            =   720
      TabIndex        =   11
      Top             =   3480
      Width           =   1095
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Type :"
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
      Left            =   1080
      TabIndex        =   10
      Top             =   1080
      Width           =   735
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descreption :"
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
      Left            =   240
      TabIndex        =   9
      Top             =   2280
      Width           =   1620
   End
   Begin VB.Label LBLDATE 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   300
      Left            =   2400
      TabIndex        =   8
      Top             =   960
      Width           =   90
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "SAI GROUP "
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   26.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   600
      Left            =   1560
      TabIndex        =   7
      Top             =   120
      Width           =   3030
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Purpose :"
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
      Left            =   720
      TabIndex        =   6
      Top             =   1680
      Width           =   1155
   End
End
Attribute VB_Name = "FRMEXP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection

Private Sub cbotyp_LostFocus()
Dim rr As rdoResultset
If cbotyp.Text = "Expenditure" Then
Set rr = RCC.OpenResultset("Select acno from fincash where area='Expenditure'")
Do Until rr.EOF
cboname.AddItem rr("acno")
rr.MoveNext
Loop

ElseIf cbotyp.Text = "Income" Then
Set rr = RCC.OpenResultset("Select acno from fincash where area='Income'")
Do Until rr.EOF
cboname.AddItem rr("acno")
rr.MoveNext
Loop

End If

End Sub

Private Sub cmdexit_Click()
Unload Me
frm_main.Show
End Sub

Private Sub cmdok_Click()
Dim rr As rdoResultset
If cbotyp.Text = "Expenditure" Then
Set rr = RCC.OpenResultset("insert into fincash values (0,'" & TXTDESC.Text & "'," & TXTAMT.Text & ",0,'" & cbotyp.Text & "','" & LBLDATE.Caption & "','" & cboname.Text & "')")
ElseIf cbotyp.Text = "Income" Then
Set rr = RCC.OpenResultset("insert into fincash values (0,'" & TXTDESC.Text & "',0," & TXTAMT.Text & ",'" & cbotyp.Text & "','" & LBLDATE.Caption & "','" & cboname.Text & "')")
End If
cboname.CLEAR
TXTDESC.Text = ""
TXTAMT.Text = ""
cmdok.Enabled = False
cbotyp.SetFocus

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
LBLDATE.Caption = Format(Date, "dd-mmm-yy")
cmdok.Enabled = False
cboname.CLEAR

End Sub

Private Sub TXTACNO_Change()

End Sub

Private Sub TXTAMT_LostFocus()
cmdok.Enabled = True
cmdok.SetFocus

End Sub
