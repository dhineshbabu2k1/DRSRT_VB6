VERSION 5.00
Begin VB.Form rfrmdetails 
   BackColor       =   &H00000080&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "KAT FC"
   ClientHeight    =   3555
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4620
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3555
   ScaleWidth      =   4620
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TXTFROM 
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
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Text            =   " "
      Top             =   1440
      Width           =   1935
   End
   Begin VB.TextBox txtto 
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
      Height          =   375
      Left            =   1560
      TabIndex        =   3
      Text            =   " "
      Top             =   2040
      Width           =   1935
   End
   Begin VB.ComboBox cbotyp 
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
      Height          =   420
      ItemData        =   "rfrmdetails.frx":0000
      Left            =   1560
      List            =   "rfrmdetails.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   2655
   End
   Begin VB.ComboBox cboname 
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
      Height          =   420
      ItemData        =   "rfrmdetails.frx":002C
      Left            =   1560
      List            =   "rfrmdetails.frx":002E
      TabIndex        =   1
      Top             =   840
      Width           =   2655
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H0080C0FF&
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
      Left            =   3000
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2760
      Width           =   855
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H0080C0FF&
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
      Height          =   495
      Left            =   1320
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2760
      Width           =   855
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "From Date :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   300
      Left            =   0
      TabIndex        =   9
      Top             =   1440
      Width           =   1440
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "To Date :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   300
      Left            =   360
      TabIndex        =   8
      Top             =   2040
      Width           =   1125
   End
   Begin VB.Label Label2 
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
      ForeColor       =   &H00C0FFFF&
      Height          =   300
      Left            =   240
      TabIndex        =   7
      Top             =   720
      Width           =   1155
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
      ForeColor       =   &H00C0FFFF&
      Height          =   300
      Left            =   600
      TabIndex        =   6
      Top             =   240
      Width           =   735
   End
End
Attribute VB_Name = "rfrmdetails"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rr As rdoResultset
Dim RE As rdoEnvironment
Dim RC As rdoConnection

Dim CMD As Command

Private Sub Command1_Click()

End Sub

Private Sub Command2_Click()

End Sub

Private Sub cbotyp_LostFocus()
Dim rr As rdoResultset
If cbotyp.Text = "Both" Then
cboname.Clear
Set rr = RC.OpenResultset("select distinct acno from fincash where area='Income' or area='Expenditure' order by acno")
'rr.MoveFirst
Do Until rr.EOF
cboname.AddItem rr("acno")
rr.MoveNext
Loop
Else
Set rr = RC.OpenResultset("select distinct acno from fincash where area=" & "'" & cbotyp.Text & "' order by acno")
'rr.MoveFirst
cboname.Clear
Do Until rr.EOF
cboname.AddItem rr("acno")
rr.MoveNext
Loop
End If


End Sub

Private Sub cmdexit_Click()
Unload Me
'Call MDL.ena

main.Show
End Sub

Private Sub cmdok_Click()

Set CMD = New Command
CMD.ActiveConnection = DE.CN
If cbotyp.Text = "Both" And cboname.Text = "" Then
CMD.CommandText = "select * from FINcash where dat>=" & "'" & txtfrom.Text & "' and dat<=" & "'" & txtto.Text & "' and area='Income' or area='Expenditure' ORDER BY dat"
CMD.CommandType = adCmdText
Set repdet.DataSource = CMD.Execute
repdet.Show
ElseIf cbotyp.Text = "Both" And cboname.Text <> "" Then
CMD.CommandText = "select * from FINcash where dat>=" & "'" & txtfrom.Text & "' and dat<=" & "'" & txtto.Text & "' and PURPOSE=" & "'" & cboname.Text & "' and area='Income' or area='Expenditure' ORDER BY dat"
CMD.CommandType = adCmdText
Set repdet.DataSource = CMD.Execute
repdet.Show
ElseIf cbotyp.Text <> "Both" And cboname.Text = "" Then
CMD.CommandText = "select * from FINcash where dat>=" & "'" & txtfrom.Text & "' and dat<=" & "'" & txtto.Text & "' and area=" & "'" & cbotyp.Text & "' ORDER BY dat"
CMD.CommandType = adCmdText
Set repdet.DataSource = CMD.Execute
repdet.Show

Else
CMD.CommandText = "select * from FINcash where dat>=" & "'" & txtfrom.Text & "' and dat<=" & "'" & txtto.Text & "' and area=" & "'" & cbotyp.Text & "' and PURPOSE=" & "'" & cboname.Text & "' ORDER BY dat"
CMD.CommandType = adCmdText
Set repdet.DataSource = CMD.Execute
repdet.Show
End If
End Sub

Private Sub Form_Load()
'de.cn.open "DSN=DSNKUBERA;driver=addrivernoprompt,RSN=finance;", "KUBERA", "KAT"
Set RE = rdoEnvironments(0)
Set RC = RE.OpenConnection("DSNKUBERA", rdDriverNoPrompt, False, "uid=KUBERA;pwd=KAT")
'Call MDL.dis
txtfrom.Text = Format(Date, "dd-mmm-yy")
txtto.Text = Format(Date, "dd-mmm-yy")
End Sub




Private Sub Form_Unload(Cancel As Integer)
'de.cn.close
End Sub

