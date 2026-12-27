VERSION 5.00
Begin VB.Form FRMTOTREP 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "RF  FC"
   ClientHeight    =   2610
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4155
   DrawStyle       =   1  'Dash
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2610
   ScaleWidth      =   4155
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtacno 
      BackColor       =   &H00FFFFFF&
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
      Height          =   495
      Left            =   1440
      TabIndex        =   0
      Text            =   " "
      Top             =   360
      Width           =   2415
   End
   Begin VB.CommandButton cmdok 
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
      Height          =   495
      Left            =   1560
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1560
      Width           =   855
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
      Height          =   495
      Left            =   2880
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1560
      Width           =   855
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00FFFFC0&
      Height          =   3495
      Left            =   0
      Top             =   0
      Width           =   5535
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A/C No :"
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
      TabIndex        =   3
      Top             =   480
      Width           =   1005
   End
End
Attribute VB_Name = "FRMTOTREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rr As rdoResultset
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection

Dim CMD As Command

Private Sub Command1_Click()

End Sub

Private Sub Command2_Click()

End Sub

Private Sub cmdexit_Click()
'de.cn.close
Unload Me


main.Show
End Sub

Private Sub cmdok_Click()
On Error GoTo ERR
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Set CMD = New Command
CMD.ActiveConnection = de.cn
Set rr = RCC.OpenResultset("SELECT * FROM FINMAIN WHERE ACNO=" & TXTACNO.Text)
Set RR1 = RCC.OpenResultset("SELECT * FROM FINANCE WHERE ACNO=" & TXTACNO.Text)
CMD.CommandText = "select * from FINMAIN where acno = " & TXTACNO.Text & " ORDER BY ACTDT"
CMD.CommandType = adCmdText
Set TOTREP.DataSource = CMD.Execute
TOTREP.Sections(2).Controls(8).Caption = rr("NAME")
TOTREP.Sections(2).Controls(10).Caption = RR1("ADDR")
TOTREP.Sections(2).Controls(24).Caption = rr("ACNO")

'TOTREP.Sections(2).Controls(13).Picture = LoadPicture(RR1("PHOTO"))
TOTREP.Show
Exit Sub
ERR:
If ERR.Number = 13 Then
MsgBox "Check your Account number !!"
TXTACNO.SetFocus
End If

End Sub

Private Sub Form_Load()
'de.cn.open "DSN=DSNRF;driver=addrivernoprompt,RSN=finance;", "RT", "KAT"
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")

End Sub



Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next
'de.cn.close
Unload frmtrn
End Sub
