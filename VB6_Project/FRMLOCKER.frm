VERSION 5.00
Begin VB.Form FRMLOCKER 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RF"
   ClientHeight    =   2640
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4755
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2640
   ScaleWidth      =   4755
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CBOTYPE 
      BackColor       =   &H00E0E0E0&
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
      ItemData        =   "FRMLOCKER.frx":0000
      Left            =   1800
      List            =   "FRMLOCKER.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   360
      Width           =   2655
   End
   Begin VB.TextBox TXTAMT 
      BackColor       =   &H00E0E0E0&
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
      Left            =   1800
      TabIndex        =   1
      Top             =   960
      Width           =   2655
   End
   Begin VB.CommandButton CMDLOCKER 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&LOCKER"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1920
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFFFC0&
      BackStyle       =   0  'Transparent
      Caption         =   "TYPE :"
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
      Left            =   960
      TabIndex        =   4
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFC0&
      BackStyle       =   0  'Transparent
      Caption         =   "AMOUNT :"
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
      Left            =   480
      TabIndex        =   3
      Top             =   960
      Width           =   1335
   End
End
Attribute VB_Name = "FRMLOCKER"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CMDLOCKER_Click()
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim AMT
Call MDL.rdoconn
If CBOTYPE.Text = "PAYMENT" Then
''FORMCOIN.txtmainamt.Text = Val(txtamt.Text)
''FORMCOIN.txtacno.Text = "LOCKER"
''FORMCOIN.txttype.Text = "LOCKER"
''FORMCOIN.txtpar.Text = "LOCKER"
''FORMCOIN.txtname.Text = "LOCKER-PAY"
''FORMCOIN.RP.Caption = "Payment"
Set RR = RCC.OpenResultset("UPDATE COIN SET LOCKER=locker+" & (TXTAMT.Text))

ElseIf CBOTYPE.Text = "RECEIPT" Then
Set RR1 = RCC.OpenResultset("select locker from coin")
AMT = RR1("locker")
If Val(TXTAMT.Text) > Val(AMT) Then
MsgBox "Sorry, You have only  Rs." & Val(AMT) & " /- in locker"
TXTAMT.Text = ""
TXTAMT.SetFocus
Else
''FORMCOIN.txtmainamt.Text = Val(txtamt.Text)
''FORMCOIN.txtacno.Text = "LOCKER"
''FORMCOIN.txttype.Text = "LOCKER"
''FORMCOIN.txtpar.Text = "LOCKER"
''FORMCOIN.txtname.Text = "LOCKER-REC"
''FORMCOIN.RP.Caption = "Payment"
Set RR = RCC.OpenResultset("UPDATE COIN SET LOCKER=locker-" & (TXTAMT.Text))
End If

End If




Unload Me




'''FORMCOIN.Show

End Sub

Private Sub TXTAMT_LostFocus()
If Val(TXTAMT.Text) > 0 Then
CMDLOCKER.SetFocus
Else
TXTAMT.SetFocus
End If


End Sub
