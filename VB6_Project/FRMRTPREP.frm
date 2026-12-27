VERSION 5.00
Begin VB.Form FRMRTPREP 
   BackColor       =   &H00E0E0E0&
   Caption         =   "FRMRTOREP"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5655
   LinkTopic       =   "Form2"
   ScaleHeight     =   3090
   ScaleWidth      =   5655
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00C0C0C0&
      Caption         =   "EXIT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3000
      TabIndex        =   3
      Top             =   2040
      Width           =   1095
   End
   Begin VB.CommandButton CMDOK 
      BackColor       =   &H00C0C0C0&
      Caption         =   "OK"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   960
      TabIndex        =   2
      Top             =   2040
      Width           =   1095
   End
   Begin VB.ComboBox TXTCATA 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   2280
      TabIndex        =   1
      Top             =   720
      Width           =   2895
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CATAGORY :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   240
      TabIndex        =   0
      Top             =   720
      Width           =   1890
   End
End
Attribute VB_Name = "FRMRTPREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
'On Error Resume Next
If TXTCATA.Text = "All" Then
CMD.CommandText = "Select * from NEWENTRY order by NAM "
Else
CMD.CommandText = "select * from NEWENTRY where NME='" & TXTCATA.Text & "'"
End If
Set DataReport1.DataSource = CMD.Execute
DataReport1.Show
End Sub

Private Sub Form_Load()
Call MDL.rdoconn
'On Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select DISTINCT NME  from NEWENTRY  order by NME")
TXTCATA.CLEAR
TXTCATA.AddItem "All"
Do
TXTCATA.AddItem RR("NME")
RR.MoveNext
Loop Until RR.EOF
End Sub

