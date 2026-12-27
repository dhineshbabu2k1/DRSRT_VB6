VERSION 5.00
Begin VB.Form frm_main 
   BackColor       =   &H00E0E0E0&
   Caption         =   "RADHAMMAL FINANCE"
   ClientHeight    =   9690
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14385
   LinkTopic       =   "Form1"
   Picture         =   "frm_main.frx":0000
   ScaleHeight     =   9690
   ScaleWidth      =   14385
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Timer Timer1 
      Interval        =   1500
      Left            =   9960
      Top             =   840
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H0000FFFF&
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
      Left            =   9000
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   0
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H0000FFFF&
      Caption         =   "Ot&hers"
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
      Left            =   5400
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   1695
   End
   Begin VB.CommandButton cmdold 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Old Coustmer"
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
      Left            =   1800
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   1695
   End
   Begin VB.CommandButton cmdpay 
      BackColor       =   &H0000FFFF&
      Caption         =   "Re&payment"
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
      Left            =   3600
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   1695
   End
   Begin VB.CommandButton cmdrep 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Reports"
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
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   1695
   End
   Begin VB.CommandButton cmdnew 
      BackColor       =   &H0000FFFF&
      Caption         =   "&New Coustmer"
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
      Left            =   0
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   1695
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
      ForeColor       =   &H00000000&
      Height          =   555
      Left            =   11280
      TabIndex        =   10
      Top             =   1560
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
      ForeColor       =   &H00000000&
      Height          =   555
      Left            =   11280
      TabIndex        =   9
      Top             =   2040
      Width           =   1380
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
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   11280
      TabIndex        =   8
      Top             =   960
      Width           =   1260
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "WELCOMES YOU"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   26.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   600
      Left            =   600
      TabIndex        =   7
      Top             =   11640
      Width           =   4440
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "SAI GROUP FINANCE"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   630
      Left            =   2160
      TabIndex        =   6
      Top             =   2400
      Width           =   5745
   End
End
Attribute VB_Name = "frm_main"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdnew_Click()
Me.MousePointer = 11
frmentry.Show
Me.MousePointer = 1
End Sub

Private Sub Command3_Click()

End Sub

Private Sub cmdold_Click()
Me.MousePointer = 11
FRMEXTRA.Show
Me.MousePointer = 1

End Sub

Private Sub cmdpay_Click()
Me.MousePointer = 11
FRMPAY.Show
Me.MousePointer = 1

End Sub

Private Sub cmdrep_Click()
Me.MousePointer = 11
fmlogin.Show
Me.MousePointer = 1
End Sub

Private Sub Command1_Click()
Me.MousePointer = 11
FRMEXP.Show
Me.MousePointer = 1

End Sub

Private Sub Command2_Click()
End
End Sub

Private Sub Timer1_Timer()
LBLDATE.Caption = Format(Date, "DD-MMM-YY")
LBLWEEK.Caption = Format(Date, "DDDD")
LBLTIME.Caption = Format(time, "HH:MM:SS AM/PM")
End Sub
