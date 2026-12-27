VERSION 5.00
Begin VB.Form FRMREGDOC 
   BackColor       =   &H00FFFFC0&
   Caption         =   "REGISTRATION DOCUMENT"
   ClientHeight    =   2325
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4845
   LinkTopic       =   "Form1"
   ScaleHeight     =   2325
   ScaleWidth      =   4845
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox TXTNM 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   405
      ItemData        =   "FRMREGDOC.frx":0000
      Left            =   1320
      List            =   "FRMREGDOC.frx":0002
      TabIndex        =   0
      Top             =   600
      Width           =   3255
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&EXIT"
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
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1440
      Width           =   1035
   End
   Begin VB.CommandButton CMDOK 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&VIEW"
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
      Left            =   1920
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "NAME :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   975
   End
End
Attribute VB_Name = "FRMREGDOC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdok_Click()
On Local Error Resume Next
CMD.CommandText = "SELECT * FROM NEWENTRY WHERE (STS='T' OR BAL>0)  AND EXTNAM LIKE '%" & TXTNM & "%' ORDER BY TYPE,ACNO"
CMD.CommandType = adCmdText
Set REPDF.DataSource = CMD.Execute
REPDF.Show


End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub Form_Load()
On Local Error Resume Next
MDL.rdoconn
TXTNMGotFocus
End Sub



Private Sub TXTNMGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT EXTNAM FROM NEWENTRY ORDER BY EXTNAM")
Do
TXTNM.AddItem rr!EXTNAM
rr.MoveNext
Loop Until rr.EOF

End Sub
