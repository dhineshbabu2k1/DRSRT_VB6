VERSION 5.00
Begin VB.Form FRMSAL 
   BackColor       =   &H00FFFFC0&
   Caption         =   "SALARY CALCULATION ENTRY"
   ClientHeight    =   8610
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   8610
   ScaleWidth      =   15240
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.ComboBox TXTNAM 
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
      Height          =   420
      Left            =   3960
      TabIndex        =   0
      Top             =   840
      Width           =   4935
   End
   Begin VB.CommandButton CMDBONREP 
      BackColor       =   &H00C0FFC0&
      Caption         =   "&BONUS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   11280
      MaskColor       =   &H0080FFFF&
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   3600
      Width           =   1485
   End
   Begin VB.CommandButton CMDBON 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&BONUS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   10560
      MaskColor       =   &H0080FFFF&
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   6240
      Width           =   1125
   End
   Begin VB.CommandButton CMDEMPREM 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&REMARK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   9240
      MaskColor       =   &H0080FFFF&
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   6240
      Width           =   1125
   End
   Begin VB.CommandButton CMDEMPREMREP 
      BackColor       =   &H00C0FFC0&
      Caption         =   "&REMARK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   11280
      MaskColor       =   &H0080FFFF&
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   3000
      Width           =   1485
   End
   Begin VB.CommandButton CMDINCR 
      BackColor       =   &H00C0FFC0&
      Caption         =   "&INCREMENT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   11280
      MaskColor       =   &H0080FFFF&
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   4200
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.CommandButton CMDREP 
      BackColor       =   &H00C0FFC0&
      Caption         =   "&SALARY"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   11280
      MaskColor       =   &H0080FFFF&
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   2400
      Width           =   1485
   End
   Begin VB.CommandButton CMDSLP 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&SLIP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   7920
      MaskColor       =   &H0080FFFF&
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   6240
      Width           =   1125
   End
   Begin VB.ComboBox TXTEMPID 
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
      Height          =   420
      Left            =   9000
      TabIndex        =   1
      Top             =   840
      Width           =   735
   End
   Begin VB.CommandButton CMDEX 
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
      Height          =   450
      Left            =   6600
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   6240
      Width           =   1125
   End
   Begin VB.CommandButton cmdclr 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&CLEAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   5280
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   6240
      Width           =   1125
   End
   Begin VB.CommandButton cmdsav 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&SAVE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   3960
      MaskColor       =   &H0080FFFF&
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   6240
      Width           =   1125
   End
   Begin VB.TextBox TXTSALDED 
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
      Height          =   420
      HelpContextID   =   9
      Left            =   3960
      TabIndex        =   11
      Top             =   5160
      Width           =   2415
   End
   Begin VB.TextBox TXTDUEBAL 
      Enabled         =   0   'False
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
      Height          =   420
      HelpContextID   =   8
      Left            =   3960
      TabIndex        =   10
      Top             =   4680
      Width           =   2415
   End
   Begin VB.TextBox TXTLEAMT 
      Enabled         =   0   'False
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
      Height          =   420
      HelpContextID   =   5
      Left            =   4680
      TabIndex        =   8
      Top             =   3480
      Width           =   1695
   End
   Begin VB.TextBox TXTLEDAY 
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
      Height          =   420
      HelpContextID   =   4
      Left            =   3960
      TabIndex        =   7
      Top             =   3480
      Width           =   615
   End
   Begin VB.TextBox TXTOTDAYAMT 
      Enabled         =   0   'False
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
      Height          =   420
      HelpContextID   =   3
      Left            =   4680
      TabIndex        =   5
      Top             =   2280
      Width           =   1695
   End
   Begin VB.TextBox TXTOTDAY 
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
      Height          =   420
      HelpContextID   =   2
      Left            =   3960
      TabIndex        =   4
      Top             =   2280
      Width           =   615
   End
   Begin VB.TextBox TXTOTHRAMT 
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
      Height          =   420
      HelpContextID   =   1
      Left            =   3960
      TabIndex        =   3
      Top             =   1800
      Width           =   2415
   End
   Begin VB.TextBox TXTSALAMT 
      Enabled         =   0   'False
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
      Height          =   420
      Left            =   3960
      TabIndex        =   2
      Top             =   1320
      Width           =   2415
   End
   Begin VB.Label LBLDUEBAL 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   8160
      TabIndex        =   38
      Top             =   4800
      Width           =   960
   End
   Begin VB.Label Label13 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "BALANCE :"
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
      Left            =   6480
      TabIndex        =   37
      Top             =   4800
      Width           =   1560
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "REPORT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Left            =   10560
      TabIndex        =   32
      Top             =   1800
      Width           =   2895
   End
   Begin VB.Label Label14 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "TO BE PAID :"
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
      TabIndex        =   30
      Top             =   5640
      Width           =   2760
   End
   Begin VB.Label LBLPAI 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   3960
      TabIndex        =   12
      Top             =   5640
      Width           =   2400
   End
   Begin VB.Label Label12 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "SALARY DEDUCTION :"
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
      Left            =   480
      TabIndex        =   29
      Top             =   5160
      Width           =   3360
   End
   Begin VB.Label Label9 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "ADVANCE BALANCE :"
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
      TabIndex        =   28
      Top             =   4680
      Width           =   3120
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "EMPLOYEE ID :"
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
      Left            =   1320
      TabIndex        =   27
      Top             =   840
      Width           =   2520
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   4800
      TabIndex        =   26
      Top             =   7440
      Visible         =   0   'False
      Width           =   2400
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "BALANCE AMOUNT :"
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
      TabIndex        =   25
      Top             =   3960
      Width           =   2760
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL AMOUNT :"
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
      Left            =   1320
      TabIndex        =   24
      Top             =   2760
      Width           =   2520
   End
   Begin VB.Label LBLBAL 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   3960
      TabIndex        =   9
      Top             =   3960
      Width           =   2400
   End
   Begin VB.Label LBLTOT 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   3960
      TabIndex        =   6
      Top             =   2760
      Width           =   2400
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   8160
      TabIndex        =   23
      Top             =   7560
      Visible         =   0   'False
      Width           =   2400
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "LEAVE DAYS :"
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
      Left            =   1320
      TabIndex        =   22
      Top             =   3480
      Width           =   2520
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "OT DAYS :"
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
      Left            =   1320
      TabIndex        =   21
      Top             =   2280
      Width           =   2520
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "OT HRS AMOUNT :"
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
      Left            =   1320
      TabIndex        =   20
      Top             =   1800
      Width           =   2520
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "SALARY AMOUNT :"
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
      Left            =   1320
      TabIndex        =   19
      Top             =   1320
      Width           =   2520
   End
   Begin VB.Label LBLHEAD 
      BackStyle       =   0  'Transparent
      Caption         =   "SALARY CALCULATION ENTRY"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Left            =   4440
      TabIndex        =   18
      Top             =   120
      Width           =   7695
   End
End
Attribute VB_Name = "FRMSAL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RDUE As rdoResultset, RDUE1 As rdoResultset
Dim EXP, DUE

Private Sub CMDBON_Click()
On Local Error Resume Next
'If Val(LBLBAL.Caption) < 1 Then Exit Sub
If Val(TXTEMPID) = 0 Or Trim(TXTNAM) = "" Then Exit Sub


frmmis.CBOCODE.Text = "BONUS"
frmmis.txtbillno.Text = Val(TXTEMPID)
frmmis.txttype.Text = "BON"
frmmis.txtlno.Text = TXTNAM.Text
frmmis.txtpar.Text = Format(Now, "MMM-YY") + " BONUS"
frmmis.Show
frmmis.txtamt.SetFocus

End Sub

Private Sub CMDBONREP_Click()
FRMBONREP.Show
End Sub

Private Sub cmdclr_Click()
TXTSALAMT.Text = ""
TXTOTHRAMT.Text = ""
TXTOTDAY.Text = ""
TXTOTDAYAMT.Text = ""
LBLTOT.Caption = 0
TXTLEDAY.Text = ""
TXTLEAMT.Text = ""
LBLBAL.Caption = 0
TXTEMPID.Text = ""
TXTNAM.Text = ""
TXTDUEBAL.Text = ""
TXTSALDED.Text = ""
LBLPAI.Caption = 0

End Sub

Private Sub CMDEMPREM_Click()
FRMEMPREM.Show
Unload Me
End Sub

Private Sub CMDEMPREMREP_Click()
FRMEMPREMREP.Show
End Sub

Private Sub CMDEX_Click()
Unload Me
End Sub


Private Sub CMDINCR_Click()
FRMINCRREP.Show
End Sub

Private Sub cmdrep_Click()
FRMSALREP.Show
End Sub

Private Sub CMDSAV_Click()
On Local Error Resume Next
If Val(LBLBAL.Caption) < 1 Or Val(TXTSALAMT.Text) < 1 Or Val(LBLPAI.Caption) < 0 Then
MsgBox "CHECK SALARY AMOUNT", 16
Exit Sub
ElseIf Val(TXTDUEBAL.Text) < Val(TXTSALDED.Text) Or Val(LBLBAL.Caption) - Val(TXTSALDED.Text) < 0 Then
MsgBox "CHECK SALARY DEDUCTION AMOUNT", 16
Exit Sub
End If
'If Val(TXTEMPID.Text) = 0 Then
'MsgBox "CHECK DUE TO ACCOUNT NUMBER",16
'Exit Sub
'End If
'Exit Sub
Dim DAY As rdoResultset, SALSNO As rdoResultset
Dim NDT As Date, RSP
Dim WASNO As rdoResultset
VOUACNO = TXTEMPID
VOUAMOUNT = Val(LBLPAI.Caption)
VOUNAME = TXTNAM
VOUPAR = Trim(Format(Now, "MMM")) & " SALARY"
VOUTYPE = "SALARY"
VOUDATE = Format(Now, "DD-MMM-YY")
VOUADDR = ""
Call VOUBILL.PRN

NDT = Format(Now, "DD-MMM-YY")
Set SALSNO = RCC.OpenResultset("SELECT NVL(MAX(SLNO),0) + 1 AS SLNO1 FROM SALAR")
Set DAY = RCC.OpenResultset("insert into SALAR values(" & Val(SALSNO!SLNO1) & "," & Val(TXTEMPID.Text) & ",'" & NDT & "','" & Trim(TXTNAM.Text) & "'," & Val(TXTSALAMT.Text) & "," & Val(TXTOTHRAMT.Text) & "," & Val(TXTOTDAY.Text) & "," & Val(TXTOTDAYAMT.Text) & "," & Val(TXTLEDAY.Text) & "," & Val(TXTLEAMT.Text) & ", " & Val(TXTSALDED.Text) & "," & Val(LBLPAI.Caption) & ",'T'," & Val(LBLDUEBAL.Caption) & ")")

If Val(LBLBAL.Caption) > 0 Then
'Dim BI As rdoResultset

'Set BI = RcC.OpenResultset("select NVL(max(Slno),0)+1 as ma from repbill11 where type='VOU'")

Set DAY = RCC.OpenResultset("INSERT INTO EXPANSES VALUES('SALARY','" & TXTNAM.Text & "','" & Trim(Format(Now, "MMM")) + " SALARY" & "','" & NDT & "'," & Val(LBLBAL.Caption) & ")")
Set DAY = RCC.OpenResultset("insert into daybook values (13,'SAL',0,'" & TXTNAM.Text & "'," & Val(SLBL) & ",0," & Val(LBLBAL.Caption) & ",'" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "','" & Trim(Format(Now, "MMM")) + " SALARY" & "','" & NDT & "','E AND C A/C','SALARY','" & SYSNAM & "')")
'Set DAY = RcC.OpenResultset("UPDATE REPBILL11 SET SLNO=" & BI!MA & " WHERE TYPE='VOU'")
End If
If Val(TXTSALDED.Text) > 0 Then
'Dim BM As rdoResultset

Set WASNO = RCC.OpenResultset("SELECT NVL(MAX(SLNO),0) + 1 AS SLNO1 FROM WRADV")
'Set BM = RcC.OpenResultset("select NVL(max(Slno),0)+1 as ma from repbill11 where type='BMISS'")
Set DAY = RCC.OpenResultset("insert into dayBOOK values(" & Val(TXTEMPID.Text) & ",'ADVANCE'," & Val(WASNO!SLNO1) & ",'" & Trim(TXTNAM.Text) & "'," & Val(SLBL) & "," & Val(TXTSALDED.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "','" & Trim(Format(Now, "MMM")) + " Salary Return" & "','" & NDT & "','EMP ADVANCE A/C','EMPADVRET','" & SYSNAM & "')")
'Set DAY = RCC.OpenResultset("UPDATE REPBILL11 SET SLNO=" & BM!MA & " WHERE TYPE='BMISS'")

Set DAY = RCC.OpenResultset("insert into WRADV values(" & Val(WASNO!SLNO1) & ",'" & NDT & "','" & Trim(TXTEMPID.Text) & "','" & Trim(TXTNAM.Text) & "','" & Trim(Format(Now, "MMM")) + " SALARY" & "',0," & Val(TXTSALDED.Text) & "," & Val(TXTDUEBAL.Text) - Val(TXTSALDED.Text) & ",'" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "')")

End If
RSP = MsgBox("SAVED. YOU WANT SLIP PREVIEW", vbYesNo + 32)
If RSP = vbYes Then
Dim RRP As rdoResultset
Set RRP = RCC.OpenResultset("select * from SALAR WHERE SLNO=" & Val(SALSNO!SLNO1))
    CMD.CommandText = "select SLNO,EMPID,DAT, NAM, SAL, OTHRAMT, OTDAY,OTDAYAMT,LDAY,LDAYAMT,ADVRET,PD,SAL+OTHRAMT+OTDAYAMT AS TOT,ADVBAL from SALAR WHERE SLNO=" & Val(SALSNO!SLNO1)
    
    'RS.Open STR, adLockBatchOptimistic
    'CMD.CommandText = "select * from SALAR ORDER BY SLNO"
    Set REPSALST.DataSource = CMD.Execute
    REPSALST.Sections(2).Controls("LBLMON").Caption = Format(DateAdd("M", -1, RRP!DAT), "MMM-YYYY")
    REPSALST.Sections(2).Controls("LBLDAT").Caption = Trim(RRP!DAT) + " " + Format(Now, "HH:MM AM/PM") + " " + Trim(fmlogin.txtUser.Text)
'    billamount = 0
'    billamount = Val(RRP!PD)
'    Call MDLAMTINWORDS.amtcal
    REPSALST.Sections(5).Controls("LBLAIW").Caption = inwords(RRP!PD)
    REPSALST.Show
End If

formcoin.txtmainamt.Text = Val(LBLPAI.Caption)
formcoin.RP.Caption = "Payment"
formcoin.TXTNAME.Text = "payment"
formcoin.txttype.Text = "SALARY"
formcoin.txtacno.Text = TXTEMPID.Text
formcoin.txtpar.Text = TXTNAM.Text
If Val(LBLPAI.Caption) > 0 Then formcoin.Show
Call cmdclr_Click
End Sub

Private Sub CMDSLP_Click()
On Local Error Resume Next
Dim INPT
INPT = InputBox("PLEASE ENTER SALARY BILL NO :")
If INPT = "" Or Val(INPT) = 0 Then Exit Sub

Dim RRP As rdoResultset
Set RRP = RCC.OpenResultset("select * from SALAR WHERE SLNO=" & Val(INPT))
    CMD.CommandText = "select SLNO,EMPID,DAT, NAM, SAL, OTHRAMT, OTDAY,OTDAYAMT,LDAY,LDAYAMT,ADVRET,PD,SAL+OTHRAMT+OTDAYAMT AS TOT,ADVBAL from SALAR WHERE SLNO=" & Val(INPT)
    
    'RS.Open STR, adLockBatchOptimistic
    'CMD.CommandText = "select * from SALAR ORDER BY SLNO"
    Set REPSALST.DataSource = CMD.Execute
    REPSALST.Sections(2).Controls("LBLMON").Caption = Format(DateAdd("M", -1, RRP!DAT), "MMM-YYYY")
    REPSALST.Sections(2).Controls("LBLDAT").Caption = Trim(RRP!DAT) + " " + Format(Now, "HH:MM AM/PM") + " " + Trim(fmlogin.txtUser.Text)
'    billamount = 0
'    billamount = Val(RRP!PD)
'    Call MDLAMTINWORDS.amtcal
    REPSALST.Sections(5).Controls("LBLAIW").Caption = inwords(RRP!PD)
    REPSALST.Show

End Sub

Private Sub Command1_Click()

End Sub

Private Sub Form_Load()
MDL.rdoconn
TXTEMPIDGotFocus
TXTEMPNAMGotFocus
End Sub

Private Sub TXTEMPIDGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("SELECT DISTINCT SLNO FROM EMPLOYEE ORDER BY SLNO")
TXTEMPID.CLEAR
Do
TXTEMPID.AddItem rr("SLNO")
rr.MoveNext
Loop Until rr.EOF

End Sub
Private Sub TXTEMPNAMGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("SELECT DISTINCT NAME FROM EMPLOYEE WHERE STS='T' ORDER BY NAME")
TXTNAM.CLEAR
Do
TXTNAM.AddItem rr("NAME")
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub TXTEMPID_KeyPress(KeyAscii As Integer)
On Local Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTEMPID_LostFocus()
On Local Error Resume Next
TXTNAM.Text = ""
TXTDUEBAL.Text = 0
TXTSALDED.Text = 0
TXTSALAMT.Text = 0
If Val(TXTEMPID.Text) = 0 Then Exit Sub
Set RDUE = RCC.OpenResultset("select * from EMPLOYEE where SLNO=" & Val(TXTEMPID.Text))
If RDUE.EOF = True Then
MsgBox "THIS EMPLOYEE ID NOT AVAILABLE", 16
TXTEMPID.Text = 0
TXTSALAMT.Text = 0
'Exit Sub
Else
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from SALAR where EMPID=" & Val(TXTEMPID.Text) & " AND DAT>='" & Format(DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1)), "DD-MMM-YY") & "' AND DAT<='" & Format(DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1, "DD-MMM-YY") & "'")
    If rr.EOF = False Then MsgBox "THIS EMPLOYEE ID ALREADY SALARY PAID", 16

TXTNAM.Text = RDUE("NAME")
TXTSALAMT.Text = RDUE("SAL")

    Set RDUE1 = RCC.OpenResultset("SELECT NVL(SUM(ADV)-SUM(ADVRET),0) AS BAL FROM WRADV WHERE EMPID=" & Val(TXTEMPID.Text))
    'Set RDUE1 = RcC.OpenResultset("SELECT * FROM DUETOREC WHERE ACNO=" & Val(TXTEMPID.Text) & " AND CSTS='C'")
    TXTDUEBAL.Text = RDUE1!BAL
'    If Val(TXTDUEBAL.Text) > Val(LBLBAL.Caption) Then
'    TXTSALDED.Text = Val(LBLBAL.Caption)
'    Else
'    TXTSALDED.Text = Val(TXTDUEBAL.Text)
'    End If
End If
End Sub

Private Sub TXTLEDAY_KeyPress(KeyAscii As Integer)
On Local Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTLEDAY_LostFocus()
If Val(TXTLEDAY.Text) > 29 Then MsgBox "CHECK LEAVE DAYS", 16
TXTLEAMT.Text = Round(Val(Val(TXTSALAMT.Text) / 30) * Val(TXTLEDAY.Text))
LBLBAL.Caption = Val(LBLTOT.Caption) - Val(TXTLEAMT.Text)
    If Val(TXTDUEBAL.Text) > Val(LBLBAL.Caption) Then
    TXTSALDED.Text = Val(LBLBAL.Caption)
    Else
    TXTSALDED.Text = Val(TXTDUEBAL.Text)
    End If
End Sub

Private Sub TXTNAM_LostFocus()
On Local Error Resume Next
TXTEMPID.Text = ""
TXTDUEBAL.Text = 0
TXTSALDED.Text = 0
TXTSALAMT.Text = 0
If Trim(TXTNAM.Text) = "" Then Exit Sub
Dim RR1 As rdoResultset
Set RR1 = RCC.OpenResultset("select * from EMPLOYEE where NAME='" & Trim(TXTNAM.Text) & "' ")
TXTEMPID.Text = Val(RR1!SLNO)
If Val(TXTEMPID.Text) = 0 Then Exit Sub
Set RDUE = RCC.OpenResultset("select * from EMPLOYEE where SLNO=" & Val(TXTEMPID.Text))
If RDUE.EOF = True Then
MsgBox "THIS EMPLOYEE ID NOT AVAILABLE", 16
TXTEMPID.Text = 0
TXTSALAMT.Text = 0
'Exit Sub
Else
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from SALAR where EMPID=" & Val(TXTEMPID.Text) & " AND DAT>='" & Format(DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1)), "DD-MMM-YY") & "' AND DAT<='" & Format(DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1, "DD-MMM-YY") & "'")
    If rr.EOF = False Then MsgBox "THIS EMPLOYEE ID ALREADY SALARY PAID", 16

TXTNAM.Text = RDUE("NAME")
TXTSALAMT.Text = RDUE("SAL")

    Set RDUE1 = RCC.OpenResultset("SELECT NVL(SUM(ADV)-SUM(ADVRET),0) AS BAL FROM WRADV WHERE EMPID=" & Val(TXTEMPID.Text))
    'Set RDUE1 = RcC.OpenResultset("SELECT * FROM DUETOREC WHERE ACNO=" & Val(TXTEMPID.Text) & " AND CSTS='C'")
    TXTDUEBAL.Text = RDUE1!BAL
'    If Val(TXTDUEBAL.Text) > Val(LBLBAL.Caption) Then
'    TXTSALDED.Text = Val(LBLBAL.Caption)
'    Else
'    TXTSALDED.Text = Val(TXTDUEBAL.Text)
'    End If
End If

End Sub

Private Sub TXTOTDAY_KeyPress(KeyAscii As Integer)
On Local Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTOTDAY_KeyUp(KeyCode As Integer, Shift As Integer)
TXTOTDAY_LostFocus
End Sub

Private Sub TXTOTDAY_LostFocus()
TXTOTDAYAMT.Text = Round(Val(Val(TXTSALAMT.Text) / 30) * Val(TXTOTDAY.Text))
LBLTOT.Caption = Round(Val(TXTSALAMT.Text) + Val(TXTOTHRAMT.Text) + Val(TXTOTDAYAMT.Text))
End Sub

Private Sub TXTOTHRAMT_KeyPress(KeyAscii As Integer)
On Local Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTSALAMT_KeyPress(KeyAscii As Integer)
On Local Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTSALDED_KeyPress(KeyAscii As Integer)
On Local Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTSALDED_LostFocus()
If Val(TXTDUEBAL.Text) < Val(TXTSALDED.Text) Or Val(LBLBAL.Caption) - Val(TXTSALDED.Text) < 0 Then MsgBox "CHECK SALARY DEDUCTION AMOUNT", 16
LBLPAI.Caption = Val(LBLBAL.Caption) - Val(TXTSALDED.Text)
LBLDUEBAL.Caption = Val(TXTDUEBAL.Text) - Val(TXTSALDED.Text)
End Sub
