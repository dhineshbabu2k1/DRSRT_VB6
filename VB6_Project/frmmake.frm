VERSION 5.00
Begin VB.Form frmmake 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RF"
   ClientHeight    =   3420
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5025
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3420
   ScaleWidth      =   5025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox TXTMODEL 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      ItemData        =   "frmmake.frx":0000
      Left            =   1560
      List            =   "frmmake.frx":0002
      TabIndex        =   1
      Text            =   "Combo1"
      Top             =   1560
      Width           =   3015
   End
   Begin VB.ComboBox TXTMAKE 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      ItemData        =   "frmmake.frx":0004
      Left            =   1560
      List            =   "frmmake.frx":0006
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   720
      Width           =   3015
   End
   Begin VB.CommandButton cmdexit 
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
      Height          =   615
      Left            =   2280
      MaskColor       =   &H0080C0FF&
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2400
      Width           =   1095
   End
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
      Height          =   615
      Left            =   840
      MaskColor       =   &H0080C0FF&
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Model :"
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
      Height          =   375
      Left            =   600
      TabIndex        =   5
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Make :"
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
      Height          =   375
      Left            =   720
      TabIndex        =   4
      Top             =   720
      Width           =   1095
   End
End
Attribute VB_Name = "frmmake"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CMD As Command
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection

Private Sub cmdexit_Click()

Unload Me

End Sub

Private Sub cmdok_Click()

If txtmake.Text = "" Then
Set CMD = New Command

CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM newentry where  MODEL LIKE '" & RTrim(TXTMODEL.Text) & "%' ORDER BY MODEL"
CMD.CommandType = adCmdText
Set repmake.DataSource = CMD.Execute
repmake.Show
ElseIf TXTMODEL.Text = "" Then
Set CMD = New Command

CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM newentry where  MAKE LIKE '" & RTrim(txtmake.Text) & "%' ORDER BY MAKE"
CMD.CommandType = adCmdText
Set repmake.DataSource = CMD.Execute
repmake.Show
Else
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM newentry where make like '" & RTrim(txtmake.Text) & "%' AND MODEL LIKE '" & RTrim(TXTMODEL.Text) & "%'"
CMD.CommandType = adCmdText
Set repmake.DataSource = CMD.Execute
repmake.Show
End If

End Sub


Private Sub Form_Load()
On Error Resume Next

Dim rr As rdoResultset
Dim RR1 As rdoResultset
On Error Resume Next

Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")

'de.cn.open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook;", "RT", "KAT"
Set rr = RCC.OpenResultset("SELECT DISTINCT MAKE FROM NEWENTRY ORDER BY MAKE")
txtmake.CLEAR
TXTMODEL.CLEAR

Do
txtmake.AddItem RR1("MAKE")
rr.MoveNext
Loop Until rr.EOF





End Sub



Private Sub txtmake_LostFocus()

On Error Resume Next

Dim RR1 As rdoResultset
TXTMODEL.CLEAR
Set RR1 = RCC.OpenResultset("SELECT DISTINCT MODEL FROM NEWENTRY WHERE MAKE='" & txtmake.Text & "' ORDER BY MODEL")
Do
TXTMODEL.AddItem RR1("MODEL")
RR1.MoveNext
Loop Until RR1.EOF
End Sub
