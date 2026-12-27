VERSION 5.00
Begin VB.Form FRMMAIN2 
   BackColor       =   &H00FFFFFF&
   Caption         =   "SAI GROUP FINANCE"
   ClientHeight    =   6780
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6675
   LinkTopic       =   "Form2"
   ScaleHeight     =   6780
   ScaleWidth      =   6675
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdyearpay 
      BackColor       =   &H0080FFFF&
      Caption         =   "Yearly Payment"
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
      Left            =   0
      MaskColor       =   &H00FFC0C0&
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   5040
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton frmreppayments 
      BackColor       =   &H0080FFFF&
      Caption         =   "GL &Payments"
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
      Left            =   0
      MaskColor       =   &H00FFC0C0&
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   0
      Width           =   1095
   End
   Begin VB.CommandButton cmdrec 
      BackColor       =   &H0080FFFF&
      Caption         =   "GL &Receipts"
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
      Left            =   0
      MaskColor       =   &H00FFC0C0&
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton CMDPL 
      BackColor       =   &H0080FFFF&
      Caption         =   "Loss and Profit  A/C"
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
      Left            =   0
      MaskColor       =   &H00FFC0C0&
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1440
      Width           =   1095
   End
   Begin VB.CommandButton cmdtrial 
      BackColor       =   &H0080FFFF&
      Caption         =   "Receipts && Payments"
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
      Left            =   0
      MaskColor       =   &H00FFC0C0&
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2160
      Width           =   1095
   End
   Begin VB.CommandButton cmdbalance 
      BackColor       =   &H0080FFFF&
      Caption         =   "&Balance Sheet"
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
      Left            =   0
      MaskColor       =   &H00FFC0C0&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2880
      Width           =   1095
   End
   Begin VB.CommandButton CMDAUD 
      BackColor       =   &H0080FFFF&
      Caption         =   "&Auditor"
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
      Left            =   0
      MaskColor       =   &H00FFC0C0&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3600
      Width           =   1095
   End
   Begin VB.CommandButton cmdyearlyrec 
      BackColor       =   &H0080FFFF&
      Caption         =   "Yearly Receipt"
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
      Left            =   0
      MaskColor       =   &H00FFC0C0&
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4320
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Timer Timer1 
      Interval        =   1500
      Left            =   1800
      Top             =   1080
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
      ForeColor       =   &H00800080&
      Height          =   555
      Left            =   3960
      TabIndex        =   2
      Top             =   720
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
      ForeColor       =   &H00800080&
      Height          =   555
      Left            =   3960
      TabIndex        =   1
      Top             =   1200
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
      ForeColor       =   &H00800080&
      Height          =   495
      Left            =   3960
      TabIndex        =   0
      Top             =   120
      Width           =   1260
   End
   Begin VB.Image Image1 
      Height          =   11520
      Left            =   -720
      Picture         =   "FRMMAIN2.frx":0000
      Top             =   -840
      Width           =   15360
   End
End
Attribute VB_Name = "FRMMAIN2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CMDAUD_Click()
Me.MousePointer = 11
FRMAUD.Show
Me.MousePointer = 1

    
End Sub

Private Sub cmdbalance_Click()
Me.MousePointer = 11
frmbalance.Show
Me.MousePointer = 1
End Sub

Private Sub cmdtrial_Click()
Me.MousePointer = 11
FRMTRIAL.Show
Me.MousePointer = 1

End Sub
Private Sub cmdyearlyrec_Click()
Me.MousePointer = 11
frmyearrec.Show
Me.MousePointer = 1

End Sub
Private Sub CMDPL_Click()
Me.MousePointer = 11
frmpl.Show
Me.MousePointer = 1

End Sub
Private Sub cmdyearpay_Click()
Me.MousePointer = 11
frmyearpay.Show
Me.MousePointer = 1

End Sub
Private Sub frmreppayments_Click()
Me.MousePointer = 11

frmreppay.Show

Me.MousePointer = 1

End Sub
Private Sub cmdrec_Click()
Me.MousePointer = 11
frmrepreceipt.Show
Me.MousePointer = 1

End Sub

Private Sub Timer1_Timer()
LBLDATE.Caption = Format(Date, "DD-MMM-YY")
LBLWEEK.Caption = Format(Date, "DDDD")
LBLTIME.Caption = Format(time, "HH:MM:SS AM/PM")
End Sub
