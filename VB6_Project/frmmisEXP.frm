VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmmis 
   BackColor       =   &H00C0C0C0&
   Caption         =   "E AND C ACCOUNT"
   ClientHeight    =   7230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9060
   LinkTopic       =   "Form2"
   ScaleHeight     =   7230
   ScaleWidth      =   9060
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox TXTTIME 
      Height          =   285
      Left            =   -720
      TabIndex        =   28
      Text            =   "Text1"
      Top             =   1560
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Height          =   5175
      Left            =   720
      TabIndex        =   20
      Top             =   960
      Width           =   8055
      Begin VB.ComboBox CBOCODE 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   510
         ItemData        =   "frmmisEXP.frx":0000
         Left            =   2280
         List            =   "frmmisEXP.frx":003A
         TabIndex        =   0
         Text            =   "CBOCODE"
         Top             =   360
         Width           =   4575
      End
      Begin VB.TextBox TXTPAR 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   1095
         Left            =   2280
         MultiLine       =   -1  'True
         TabIndex        =   4
         Top             =   2880
         Width           =   4455
      End
      Begin VB.TextBox txtamt 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   525
         Left            =   2280
         TabIndex        =   5
         Text            =   " "
         Top             =   4320
         Width           =   2175
      End
      Begin VB.TextBox txtbillno 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   570
         Left            =   2280
         TabIndex        =   1
         Text            =   "0"
         Top             =   1080
         Width           =   1575
      End
      Begin VB.TextBox txtlno 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   690
         Left            =   2280
         TabIndex        =   3
         Text            =   " "
         Top             =   1920
         Width           =   4455
      End
      Begin VB.TextBox txttype 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   525
         Left            =   4800
         TabIndex        =   2
         Text            =   "E&C"
         Top             =   1080
         Width           =   1935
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
         Left            =   720
         TabIndex        =   26
         Top             =   360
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
         Left            =   360
         TabIndex        =   25
         Top             =   3000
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
         Top             =   4320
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
         Top             =   1080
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
         Left            =   600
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
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   330
         Left            =   4080
         TabIndex        =   21
         Top             =   1080
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   6600
      Width           =   1455
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   4440
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   6600
      Width           =   1695
   End
   Begin VB.TextBox words 
      Height          =   495
      Left            =   0
      TabIndex        =   18
      Text            =   "Text1"
      Top             =   2640
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox t2 
      Height          =   495
      Left            =   -720
      TabIndex        =   17
      Text            =   "Text2"
      Top             =   2760
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox t3 
      Height          =   495
      Left            =   10560
      TabIndex        =   16
      Text            =   "Text3"
      Top             =   3000
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t4 
      Height          =   495
      Left            =   10920
      TabIndex        =   15
      Text            =   "Text4"
      Top             =   3720
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t5 
      Height          =   495
      Left            =   10800
      TabIndex        =   14
      Text            =   "Text5"
      Top             =   3000
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox t6 
      Height          =   495
      Left            =   10800
      TabIndex        =   13
      Text            =   "Text6"
      Top             =   2640
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox t7 
      Height          =   495
      Left            =   10800
      TabIndex        =   12
      Text            =   "Text7"
      Top             =   3120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox t8 
      Height          =   495
      Left            =   10800
      TabIndex        =   11
      Text            =   "Text8"
      Top             =   3120
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox t9 
      Height          =   495
      Left            =   10560
      TabIndex        =   10
      Text            =   "Text9"
      Top             =   2280
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   10440
      MultiLine       =   -1  'True
      TabIndex        =   9
      Top             =   2160
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox t1 
      Height          =   495
      Left            =   9720
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   1680
      Visible         =   0   'False
      Width           =   1815
   End
   Begin MSMask.MaskEdBox txtdate 
      Height          =   495
      Left            =   840
      TabIndex        =   19
      Top             =   240
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   873
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   14737632
      ForeColor       =   4194368
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   15.75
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
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "E AND C ACCOUNT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400040&
      Height          =   480
      Left            =   2895
      TabIndex        =   29
      Top             =   480
      Width           =   3585
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "SAI GROUP"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400040&
      Height          =   480
      Left            =   3600
      TabIndex        =   27
      Top             =   0
      Width           =   2115
   End
End
Attribute VB_Name = "frmmis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ww
Dim CMD As Command

'Dim SLBL
Private Sub CBOCODEGotFocus()
On Error Resume Next
CBOCODE.CLEAR
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select distinct code from miss where TYPE='EXPENSES'")
CBOCODE.AddItem "DHINESH SOFTWARE"
Do
CBOCODE.AddItem rr("CODE")
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub CBOCODE_LostFocus()
If CBOCODE = "BHAIRAVAR HUNDI" Then
txtbillno.Text = 1
txttype.Text = "BRH"
ElseIf CBOCODE = "CELL PHONE" Then
txttype.Text = "CEL"
txtbillno.Text = 2
'ElseIf CBOCODE = "COLLECTION - TA" Then
'txtbillno.Text = 3
ElseIf CBOCODE = "EB" Then
txttype.Text = "EB"
txtbillno.Text = 4
'ElseIf CBOCODE = "INT PAID" Then

'txtbillno.Text = 5

ElseIf CBOCODE = "DHINESH SOFTWARE" Then
txtbillno.Text = 6
txttype.Text = "DSF"
ElseIf CBOCODE = "OTHERS" Then
txtbillno.Text = 7
txttype.Text = "OTH"
ElseIf CBOCODE = "PETROL COLL" Then
txtbillno.Text = 8
txttype.Text = "PET"
ElseIf CBOCODE = "RENTAL" Then
txtbillno.Text = 9
txttype.Text = "REN"
ElseIf CBOCODE = "SALARY" Then
txtbillno.Text = 10
txttype.Text = "SAL"
ElseIf CBOCODE = "TEA" Then
txtbillno.Text = 11
txttype.Text = "TEA"
ElseIf CBOCODE = "PARTNER - TA" Then
txtbillno.Text = 12
txttype.Text = "PTA"
ElseIf CBOCODE = "PETROL DRS" Then
txtbillno.Text = 13
txttype.Text = "PET"
ElseIf CBOCODE = "PETROL VEN" Then
txtbillno.Text = 14
txttype.Text = "PET"
ElseIf CBOCODE = "STATIONARY" Then
txtbillno.Text = 15
txttype.Text = "STA"
ElseIf CBOCODE = "DONATION" Then
txtbillno.Text = 16
txttype.Text = "DON"
ElseIf CBOCODE = "TA" Then
txtbillno.Text = 17
txttype.Text = "TA"
ElseIf CBOCODE = "SNACKS" Then
txtbillno.Text = 18
txttype.Text = "SNK"
ElseIf CBOCODE = "POOJAI" Then
txtbillno.Text = 19
txttype.Text = "PJA"
ElseIf CBOCODE = "COLL E AND C" Then
txtbillno.Text = 20
txttype.Text = "CEC"
ElseIf CBOCODE = "VEHICLE" Then
txtbillno.Text = 21
txttype.Text = "VEH"
ElseIf CBOCODE = "BONUS" Then
txtbillno.Text = 22
txttype.Text = "BON"
End If
End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub cmdok_Click()
If Val(txtamt) = 0 Then Exit Sub

Dim rr As rdoResultset

If DBCB < Val(txtamt) Then MsgBox "NO BALANCE. CHECK DAYBOOK": Exit Sub

Call PRN
Set rr = RCC.OpenResultset("insert into miss values('" & CBOCODE.Text & "','" & txtdate.Text & "','" & txtpar.Text & "'," & Val(txtamt.Text) & ",'T','EXPENSES')")
'If Val(txtamt.Text) > 0 Then
Set rr = RCC.OpenResultset("insert into daybook values (" & Val(txtbillno.Text) & ",'" & txttype.Text & "'," & Val(txtlno.Text) & ",'" & txtlno.Text & "'," & Val(SLBL) & ",0," & Val(txtamt.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & txtpar.Text & "','" & txtdate.Text & "','E AND C A/C','" & CBOCODE.Text & "','" & SYSNAM & "')")
formcoin.txtmainamt.Text = Val(txtamt.Text)
formcoin.Text1.Text = Val(txtamt.Text)
formcoin.RP.Caption = "Payment"
formcoin.txttype = txttype
formcoin.txtacno = Val(txtbillno)

'formcoin.Show
Call CLR
 CMDEXIT.SetFocus
formcoin.Show

'CBOCODE.SetFocus
''''FORMCOIN.Show
'Me.Hide

End Sub
Private Sub PRN()
VOUACNO = txtbillno.Text
VOUAMOUNT = Val(txtamt.Text)
VOUNAME = txtlno.Text
VOUPAR = txtpar.Text
VOUTYPE = "E & C " + Trim(CBOCODE.Text)
VOUDATE = txtdate.Text
VOUADDR = ""
Call VOUBILL.PRN
End Sub
Private Sub CLR()
txtbillno.Text = ""
txtlno.Text = ""
txtpar.Text = ""
txtamt.Text = ""
'txttype.Text = ""

End Sub
Private Sub Form_Load()
Call MDL.rdoconn

txttime.Text = Format(Now, "HH:MM:SS")
'CALL MDL.RDOCONN
'''Set RCC = RE.OpenConnection("DSNBUTTERFLY", rdDriverNoPrompt, False, "uid=BUTTERFLY;pwd=sai_baba")
txtdate.Text = Format(Now, "dd-mmm-yy")
CBOCODE.Text = "OTHERS"
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo err
'main.Enabled = True
'de.cn.close
err:
Unload Me
'main.Enabled = True


End Sub

Private Sub TXTAMT_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txtbillno_LostFocus()
On Error Resume Next
If txtbillno.Text = 0 Then
txtbillno.Text = 0
txtpar.Text = CBOCODE.Text
End If

End Sub

