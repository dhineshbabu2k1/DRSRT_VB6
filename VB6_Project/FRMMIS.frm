VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmmisINCOME 
   BackColor       =   &H00C0C0C0&
   Caption         =   " INCOME"
   ClientHeight    =   7140
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6705
   LinkTopic       =   "Form2"
   ScaleHeight     =   7140
   ScaleWidth      =   6705
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TXTTIME 
      Height          =   285
      Left            =   10440
      TabIndex        =   28
      Text            =   "Text1"
      Top             =   3000
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Height          =   4935
      Left            =   120
      TabIndex        =   20
      Top             =   1200
      Width           =   6495
      Begin VB.ComboBox CBOCODE 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   540
         ItemData        =   "FRMMIS.frx":0000
         Left            =   1920
         List            =   "FRMMIS.frx":0013
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   600
         Width           =   4335
      End
      Begin VB.TextBox TXTPAR 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   1335
         Left            =   1920
         MultiLine       =   -1  'True
         TabIndex        =   4
         Top             =   2640
         Width           =   4335
      End
      Begin VB.TextBox txtamt 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   570
         Left            =   1920
         TabIndex        =   5
         Text            =   " "
         Top             =   4080
         Width           =   4335
      End
      Begin VB.TextBox txtbillno 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   525
         Left            =   1920
         TabIndex        =   1
         Text            =   "0"
         Top             =   1290
         Width           =   1215
      End
      Begin VB.TextBox txtlno 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   570
         Left            =   1920
         TabIndex        =   3
         Text            =   " "
         Top             =   1920
         Width           =   4335
      End
      Begin VB.TextBox txttype 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   570
         Left            =   4920
         TabIndex        =   2
         Text            =   " "
         Top             =   1245
         Width           =   1335
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C000&
         BackStyle       =   0  'Transparent
         Caption         =   "Code :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   390
         Left            =   840
         TabIndex        =   26
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C000&
         BackStyle       =   0  'Transparent
         Caption         =   "Particulars :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   390
         Left            =   120
         TabIndex        =   25
         Top             =   2640
         Width           =   1575
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C000&
         BackStyle       =   0  'Transparent
         Caption         =   "Amount :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   390
         Left            =   480
         TabIndex        =   24
         Top             =   4080
         Width           =   1275
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ACNO :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   390
         Left            =   600
         TabIndex        =   23
         Top             =   1320
         Width           =   1065
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   390
         Left            =   720
         TabIndex        =   22
         Top             =   1920
         Width           =   960
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Type :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   390
         Left            =   3840
         TabIndex        =   21
         Top             =   1200
         Width           =   840
      End
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   2280
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   4320
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   6240
      Width           =   1095
   End
   Begin VB.TextBox words 
      Height          =   495
      Left            =   10800
      TabIndex        =   18
      Text            =   "Text1"
      Top             =   3120
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox t2 
      Height          =   495
      Left            =   10320
      TabIndex        =   17
      Text            =   "Text2"
      Top             =   3000
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox t3 
      Height          =   495
      Left            =   10560
      TabIndex        =   16
      Text            =   "Text3"
      Top             =   2760
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t4 
      Height          =   495
      Left            =   10440
      TabIndex        =   15
      Text            =   "Text4"
      Top             =   2640
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t5 
      Height          =   495
      Left            =   11040
      TabIndex        =   14
      Text            =   "Text5"
      Top             =   2760
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox t6 
      Height          =   495
      Left            =   10800
      TabIndex        =   13
      Text            =   "Text6"
      Top             =   3000
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox t7 
      Height          =   495
      Left            =   10560
      TabIndex        =   12
      Text            =   "Text7"
      Top             =   2880
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox t8 
      Height          =   495
      Left            =   10800
      TabIndex        =   11
      Text            =   "Text8"
      Top             =   2880
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox t9 
      Height          =   495
      Left            =   10680
      TabIndex        =   10
      Text            =   "Text9"
      Top             =   2520
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   10320
      MultiLine       =   -1  'True
      TabIndex        =   9
      Top             =   2880
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox t1 
      Height          =   495
      Left            =   10200
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   2520
      Visible         =   0   'False
      Width           =   1815
   End
   Begin MSMask.MaskEdBox txtdate 
      Height          =   495
      Left            =   120
      TabIndex        =   19
      Top             =   120
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   873
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   14737632
      ForeColor       =   4194368
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##-&&&-##"
      PromptChar      =   "_"
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   " INCOME "
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400040&
      Height          =   585
      Left            =   3000
      TabIndex        =   29
      Top             =   480
      Width           =   2115
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "SAI GROUP"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400040&
      Height          =   585
      Left            =   2760
      TabIndex        =   27
      Top             =   0
      Width           =   2535
   End
End
Attribute VB_Name = "frmmisINCOME"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ww
Dim CMD As Command


Private Sub CBOCODE_GotFocus()
'On Error Resume Next
'CBOCODE.CLEAR
'Dim RR As rdoResultset
'Set RR = RCC.OpenResultset("select distinct code from miss where head='INCOME'")
'Do
'CBOCODE.AddItem RR("CODE")
'RR.MoveNext
'Loop Until RR.EOF

End Sub

Private Sub CBOCODE_LostFocus()
If CBOCODE.Text = "BIKE INCOME" Then
TXTTYPE.Text = "BKI"
ElseIf CBOCODE.Text = "SALARY CUT" Then
TXTTYPE.Text = "SCT"
ElseIf CBOCODE.Text = "EXTRA INT" Then
TXTTYPE.Text = "EIT"
ElseIf CBOCODE.Text = "MISS INCOME" Then
TXTTYPE.Text = "MIC"
ElseIf CBOCODE.Text = "CEIZING" Then
TXTTYPE.Text = "CCG"
End If
End Sub

Private Sub CMDEXIT_Click()
Unload Me
End Sub


'
'Private Sub COINDET()
''FORMCOIN.txtmainamt = 0
''FORMCOIN.Text1.Text = Val(txtamt.Text)
''FORMCOIN.txtmainamt.Text = Val(txtamt.Text)
''FORMCOIN.txtacno.Text = TXTBILLNO.Text
''FORMCOIN.txttype.Text = "INCOME"
''FORMCOIN.txtpar.Text = "INCOME"
''FORMCOIN.txtname = "INCOME"
''FORMCOIN.RP.Caption = "Receipt"
'End Sub



Private Sub BILLPRN()
BILLAMT = Val(TXTAMT.Text)
BILLNAME = txtlno.Text
BILLPAR = txtpar.Text
BILLACNO = Val(txtbillno.Text)
BILLTYPE = "MISS INCOME A/C"
'BILLADDR = TXTAREA.Text
BILLADDR = ""
BILLDATE = txtdate.Text
Call VOUBILL.PRNBILL
End Sub

Private Sub cmdok_Click()
If Val(TXTAMT) = 0 Then Exit Sub
Dim UPD22 As rdoResultset

Dim BIM As rdoResultset
Dim BM
Dim bi As rdoResultset
Dim RR As rdoResultset
'Call COINDET
'Call billsetting
'Call PRN1
Call BILLPRN

Set RR = RCC.OpenResultset("insert into miss values('" & CBOCODE.Text & "','" & txtdate.Text & "','" & txtpar.Text & "'," & Val(TXTAMT.Text) & ",'T','INCOME')")
Dim DB1 As rdoResultset
'Call VOUBILL.PRNBILL
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtbillno.Text) & ",'" & TXTTYPE.Text & "'," & Val(txtbillno.Text) & ",'" & txtlno.Text & "'," & slblr & "," & Val(TXTAMT.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "' ,'" & txtpar.Text & "','" & txtdate.Text & "','MISS INCOME A/C','" & CBOCODE.Text & "','" & SYSNAM & "')")
formcoin.txtmainamt.Text = Val(TXTAMT.Text)
formcoin.Text1.Text = Val(TXTAMT.Text)
formcoin.RP.Caption = "Receipt"
formcoin.TXTTYPE = TXTTYPE
formcoin.TXTACNO = Val(txtbillno)



Call CLR
CMDEXIT.SetFocus
formcoin.Show 1

End Sub
'Private Sub billsetting()
'BILLACTYPE = ""
'BILLACNO = ""
'BILLTYPE = ""
'BILLNAME = ""
'BILLADDR = ""
'BILLHEAD = ""
'billamt = ""
'
'
'BILLACTYPE = "MISS INCOME"
'BILLACNO = TXTBILLNO.Text
'BILLTYPE = TXTTYPE.Text
'BILLNAME = txtlno.Text
'BILLADDR = TXTPAR.Text
'BILLHEAD = "Miss Income -" & CBOCODE.Text
'billamt = Val(TXTAMT.Text)
'Call AMTINWORDS.amtcal
'End Sub
Private Sub Form_Load()
txttime.Text = Format(Now, "HH:MM:SS")
txtdate.Text = Format(Now, "dd-mmm-yy")
Call MDL.rdoconn

End Sub
Private Sub CLR()
txtbillno.Text = ""
txtlno.Text = ""
TXTTYPE.Text = ""
txtpar.Text = ""
TXTAMT.Text = ""
End Sub
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ERR
'main.Enabled = True
'de.cn.close
ERR:
Unload Me
'main.Enabled = True


End Sub

Private Sub TXTAMT_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

'Private Sub txtbillno_LostFocus()
''If txtbillno.Text = 0 Then
''txtbillno.Text = 0
''TXTPAR.Text = CBOCODE.Text
''End If
'
'End Sub
Private Sub txtbillno_Change()

End Sub
