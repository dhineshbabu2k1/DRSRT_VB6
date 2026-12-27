VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmgurantor 
   BackColor       =   &H00C0E0FF&
   Caption         =   "GURANTOR DETAILS"
   ClientHeight    =   8550
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14400
   LinkTopic       =   "Form1"
   ScaleHeight     =   8550
   ScaleWidth      =   14400
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CommandButton CMDREPORT 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&REPORT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   13200
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   3840
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&MODIFY"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   13200
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&DELETE"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   13200
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00C0C0FF&
      Caption         =   "E&XIT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   13200
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3240
      Width           =   1215
   End
   Begin VB.CommandButton CMDOK 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&SAVE"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   13200
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&CLEAR"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   13200
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   4095
      Left            =   120
      TabIndex        =   16
      Top             =   600
      Width           =   12735
      Begin VB.TextBox TXTSO 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1560
         TabIndex        =   1
         Top             =   1440
         Width           =   4455
      End
      Begin VB.TextBox CBOTYPE 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   29
         Text            =   "GURANTOR"
         Top             =   240
         Width           =   1695
      End
      Begin VB.ComboBox CBOROOT 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         ItemData        =   "FRMGURANTOR.frx":0000
         Left            =   1560
         List            =   "FRMGURANTOR.frx":0002
         TabIndex        =   3
         Text            =   "cboarea"
         Top             =   2880
         Width           =   4455
      End
      Begin VB.TextBox TXTACNO 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Left            =   4320
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   240
         Width           =   1695
      End
      Begin VB.TextBox TXTADDR 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   1560
         MultiLine       =   -1  'True
         TabIndex        =   2
         Top             =   2040
         Width           =   4455
      End
      Begin VB.TextBox TXTNAME 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1560
         TabIndex        =   0
         Top             =   840
         Width           =   4455
      End
      Begin VB.TextBox TXTDET 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   8040
         TabIndex        =   5
         Top             =   360
         Width           =   4095
      End
      Begin VB.ComboBox cboarea 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         ItemData        =   "FRMGURANTOR.frx":0004
         Left            =   1560
         List            =   "FRMGURANTOR.frx":0006
         TabIndex        =   4
         Text            =   "cboarea"
         Top             =   3480
         Width           =   4455
      End
      Begin MSMask.MaskEdBox TXTAMT 
         Height          =   495
         Left            =   9000
         TabIndex        =   6
         Top             =   2880
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   873
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "0"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TXTINT 
         Height          =   495
         Left            =   9000
         TabIndex        =   7
         Top             =   3720
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   873
         _Version        =   393216
         MaxLength       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "0"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TXTDATE 
         Height          =   495
         Left            =   8040
         TabIndex        =   8
         Top             =   1200
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   873
         _Version        =   393216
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
         Mask            =   "##-???-##"
         PromptChar      =   "_"
      End
      Begin VB.TextBox TXTSLNO 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   0
         Locked          =   -1  'True
         TabIndex        =   26
         Top             =   0
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S/O :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   3
         Left            =   960
         TabIndex        =   30
         Top             =   1440
         Width           =   450
      End
      Begin VB.Label A 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ROOT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   0
         Left            =   720
         TabIndex        =   27
         Top             =   3000
         Width           =   705
      End
      Begin VB.Label A 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AREA :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   2
         Left            =   720
         TabIndex        =   25
         Top             =   3480
         Width           =   660
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DATE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   1
         Left            =   7200
         TabIndex        =   24
         Top             =   1440
         Width           =   675
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NAME :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   11
         Left            =   600
         TabIndex        =   23
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TYPE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   10
         Left            =   720
         TabIndex        =   22
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PHONE NO :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   9
         Left            =   6720
         TabIndex        =   21
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ADDRESS :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   8
         Left            =   240
         TabIndex        =   20
         Top             =   2280
         Width           =   1080
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "INT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   6
         Left            =   8400
         TabIndex        =   19
         Top             =   3840
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   5
         Left            =   7800
         TabIndex        =   18
         Top             =   2880
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ACNO :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   0
         Left            =   3480
         TabIndex        =   17
         Top             =   240
         Width           =   720
      End
   End
   Begin MSDataGridLib.DataGrid GRID 
      Height          =   5775
      Left            =   0
      TabIndex        =   28
      Top             =   4800
      Width           =   14775
      _ExtentX        =   26061
      _ExtentY        =   10186
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   14737632
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   22
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "GURANTOR DETAILS"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   840
      Index           =   2
      Left            =   120
      TabIndex        =   15
      Top             =   0
      Width           =   14415
   End
End
Attribute VB_Name = "frmgurantor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Dim CMD As Command
Private Sub CBOTYPE_LostFocus()
On Error Resume Next

Call ACNO
Call CALLGRID

End Sub


Private Sub CMDEXIT_Click()
Unload Me

End Sub
'Private Sub billsetting()
'BILLACNO = ""
'BILLTYPE = ""
'BILLNAME = ""
'BILLADDR = ""
'BILLHEAD = ""
'billamt = ""
'
'
'BILLACNO = TXTACNO.Text
'BILLTYPE = "GURANTOR"
'BILLNAME = TXTNAME.Text
'BILLADDR = cboarea.Text
'BILLHEAD = "GURANTOR - NEW A/C "
'billamt = Val(TXTAMT.Text)
''Call AMTINWORDS.amtcal
''Call MDLVOU.BILLGEN
'Call MDL.rdoconn
'
'End Sub


''Private Sub COINDET()
'''FORMCOIN.txtmainamt = 0
'''FORMCOIN.Text1.Text = Val(txtamt.Text)
'''FORMCOIN.txtmainamt.Text = Val(txtamt.Text)
'''FORMCOIN.TXTACNO.Text = TXTACNO.Text
'''FORMCOIN.TXTTYPE.Text = "GURANTOR"
'''FORMCOIN.TXTPAR.Text = "GURANTOR NEW LOAN"
'''FORMCOIN.TXTNAME.Text = "GURANTOR"
'''FORMCOIN.RP.Caption = "Receipt"
'End Sub


Private Sub PRN()
VOUAMOUNT = Val(TXTAMT.Text)
VOUNAME = TXTNAME.Text
VOUPAR = "DUETO NEW ACCOUNT"

VOUDATE = txtdate.Text
Call VOUBILL.PRN
End Sub

Private Sub BILLPRN()
BILLAMT = Val(TXTAMT.Text)
BILLNAME = TXTNAME.Text
BILLPAR = "GURANTOR NEW A/C"
BILLACNO = TXTACNO.Text
BILLTYPE = "GURANTOR"
BILLADDR = cboarea.Text

BILLDATE = txtdate.Text
Call VOUBILL.PRNBILL
End Sub
Private Sub cmdok_Click()
On Error Resume Next
Dim RR As rdoResultset
Dim SL, SL1
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim DB1 As rdoResultset
'Call billsetting
'Call COINDET
'Call PRN
Set RR1 = RCC.OpenResultset("select max(slno) as slno from GURANT ")
If RR1("slno") <> "" Then
SL = RR1("slno") + 1
Else
SL = 1
End If
Set INS1 = RCC.OpenResultset("select max(slno) as slno from GURANTORREC ")
If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
Else
SL1 = 1
End If

Set RR = RCC.OpenResultset("INSERT INTO GURANT VALUES(" & SL & "," & Val(TXTACNO.Text) & ",'" & txtdate.Text & "','" & CBOTYPE.Text & "', '" & TXTNAME.Text & "','" & TXTADDR.Text & "','" & TXTDET.Text & "'," & Val(TXTAMT.Text) & "," & Val(TXTINT.Text) & ",'T','" & cboarea.Text & "','" & CBOROOT.Text & "','" & TXTSO.Text & "')")

If CBOTYPE.Text = "GURANTOR" Then
Set INS = RCC.OpenResultset("INSERT INTO GURANTORREC VALUES(" & SL1 & "," & Val(TXTACNO.Text) & ",'" & CBOTYPE.Text & "'," & TXTAMT.Text & "," & Val(TXTINT.Text) & ",'" & txtdate.Text & "',0,'" & txtdate.Text & "',0,0,0," & TXTAMT.Text & ",'T','" & TXTNAME.Text & "','C',0,0," & TXTAMT.Text & "," & TXTAMT.Text & "," & TXTAMT.Text & ",'" & TXTDET.Text & "')")
'Call BILLPRN
'Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'SHR',0,'" & TXTNAME.Text & "'," & slblr & "," & Val(TXTAMT.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(SYSNAM, 1)  & Trim(Format(Now, "HH:MM")) & "','" & TXTDET.Text & "','" & TXTDATE.Text & "','GURANTOR A/C','GURANTOR A/C','" & SYSNAM & "')")

ElseIf CBOTYPE.Text = "DUETO" Then
'Call PRN
Set INS = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & SL1 & "," & Val(TXTACNO.Text) & ",'" & CBOTYPE.Text & "'," & TXTAMT.Text & "," & Val(TXTINT.Text) & ",'" & txtdate.Text & "',0,'" & txtdate.Text & "',0,0,0," & TXTAMT.Text & ",'T','" & TXTNAME.Text & "','C',0,0," & TXTAMT.Text & "," & TXTAMT.Text & "," & TXTAMT.Text & ",'" & TXTDET.Text & "','" & Trim(fmlogin.txtUser.Text) & "')")
'Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'SHR',0,'" & TXTNAME.Text & "'," & SLBL & ",0," & Val(TXTAMT.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(SYSNAM, 1)  & Trim(Format(Now, "HH:MM")) & "','" & TXTDET.Text & "','" & TXTDATE.Text & "','DUETO A/C','DUETO A/C','" & SYSNAM & "')")

End If

formcoin.txtmainamt.Text = Val(TXTAMT.Text)
formcoin.TXTACNO.Text = TXTACNO.Text
'formcoin.TXTTYPE.Text = TXTTYPE.Text
formcoin.Text1.Text = Val(TXTAMT.Text)
formcoin.RP.Caption = "Receipt"
TXTACNO.Text = ""
TXTNAME.Text = ""
TXTSO.Text = ""
TXTADDR.Text = ""
TXTDET.Text = ""
cboarea.Text = ""
CBOROOT.Text = ""
TXTAMT.Text = "_______"
TXTINT.Text = "_.__"
Call ACNO
Call AREA
Call CALLGRID
cmdok.Enabled = True
CMDEXIT.SetFocus

'formcoin.Show

End Sub

Private Sub ACNO()
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select max(acno) as acno from GURANT where type='" & CBOTYPE.Text & "' ")
If RR("acno") <> "" Then
TXTACNO.Text = RR("acno") + 1
Else
TXTACNO.Text = 1
End If
'TXTDATE.Text = Format(Date, "dd-mmm-yy")
'TXTNAME.SetFocus
End Sub
Function CALLGRID()
On Error Resume Next
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT ACNO,NAME,AREA,DAT,AMT,INT FROM GURANT WHERE TYPE='" & CBOTYPE.Text & "' ORDER BY SLNO "
CMD.CommandType = adCmdText

    Set GRID.DataSource = CMD.Execute
    GRID.Refresh
End Function

Private Sub CMDREPORT_Click()
FRMREPDUBY.Show


End Sub

Private Sub Command1_Click()
Dim ac
Dim RR As rdoResultset


Dim i, J, k
Dim PAS
'PAS = InputBox("ENTER PASSWORD ?", "PASSWORD")
'If PAS = "COMMONPASSWORD" Then
i = InputBox("Please enter account number :", "Delete")

k = MsgBox("Are you sure !You want to Delete acount no  " & J & " -" & i, vbOKCancel)
If k = vbOK Then



ac = Val(TXTACNO.Text)
Set RR = RCC.OpenResultset("DELETE FROM GURANT WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & CBOTYPE.Text & "'")
'Set RR = RCC.OpenResultset("DELETE FROM GURANTORREC WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & CBOTYPE.Text & "'")
'Set RR = RCC.OpenResultset("DELETE FROM DUETOREC WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & CBOTYPE.Text & "'")

If CBOTYPE.Text = "GURANTOR" Then
'Set RR = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND TYPE='GURANTOR'")
'Set RR = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND TYPE='GURANTOR INT'")
'Set RR = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND TYPE='GURANTOR EXTRA'")
'
'
'ElseIf CBOTYPE.Text = "DUETO" Then
'Set RR = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND TYPE='DUETO'")
'Set RR = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND TYPE='DUETO INT'")
'Set RR = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND TYPE='DUETO EXTRA'")

End If
'Call CALLGRID
'Call ACNO
Call AREA
Call Command3_Click
Call CALLGRID
TXTAMT.Enabled = True
TXTINT.Enabled = True
txtdate.Enabled = True
TXTACNO.Text = i
TXTACNO.SetFocus

MsgBox "Records deleted !!!"
DELNO = Val(i)
Else

DELNO = 0
CMDDELETE.Enabled = False
End If

End Sub

Private Sub Command2_Click()
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("update GURANT set SO='" & TXTSO.Text & "',  name='" & TXTNAME.Text & "',addr='" & TXTADDR.Text & "',det='" & TXTDET.Text & "',area='" & cboarea.Text & "' where acno=" & TXTACNO.Text & " AND type='" & CBOTYPE.Text & "' AND SLNO=" & TXTSLNO.Text)

TXTACNO.Text = ""
TXTNAME.Text = ""
TXTSO.Text = ""
TXTADDR.Text = ""
TXTDET.Text = ""
cboarea.Text = ""
CBOROOT.Text = ""
'TXTAMT.Text = "_______"
'TXTINT.Text = "_.__"
Call ACNO
Call AREA
Call CALLGRID
TXTAMT.Enabled = True
TXTINT.Enabled = True
txtdate.Enabled = True
End Sub

Private Sub Command3_Click()
TXTACNO.Text = ""
TXTNAME.Text = ""
TXTSO.Text = ""
TXTADDR.Text = ""
TXTDET.Text = ""
CBOROOT.Text = ""
cboarea.Text = ""
'TXTAMT.Text = "_______"
'TXTINT.Text = "_.__"
Call ACNO
'Call AREA
Call CALLGRID
cmdok.Enabled = True
Command1.Enabled = False
Command2.Enabled = False

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
Call ACNO
Call AREA
Call ROOT

Call CALLGRID
cmdok.Enabled = True
Command1.Enabled = False
Command2.Enabled = False
txtdate.Text = Format(Date, "DD-MMM-YY")

End Sub

Private Sub AREA()
On Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.openresult("select DISTINCT AREA from GURANT ORDER BY AREA ")
cboarea.CLEAR
Do
cboarea.AddItem RR("AREA")
RR.MoveNext
Loop Until RR.EOF
End Sub

Private Sub ROOT()
On Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select DISTINCT ROOT from GURANT ORDER BY ROOT ")
CBOROOT.CLEAR
Do
CBOROOT.AddItem RR("ROOT")
RR.MoveNext
Loop Until RR.EOF
End Sub


Private Sub GRID_DblClick()
On Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("SELECT * FROM GURANT WHERE ACNO=" & GRID.Columns(0).Text & " AND TYPE='" & CBOTYPE.Text & "'")
TXTACNO.Text = RR("ACNO")
txtdate.Text = Format(RR("DAT"), "DD-MMM-YY")
CBOTYPE.Text = RR("TYPE")
TXTNAME.Text = RR("NAME")
TXTSO.Text = RR("so")
TXTADDR.Text = RR("ADDR")
TXTDET.Text = RR("DET")
cboarea.Text = RR("AREA")
CBOROOT.Text = RR("root")
TXTAMT.Text = RR("AMT")
TXTINT.Text = RR("INT")
TXTSLNO.Text = RR("SLNO")

cmdok.Enabled = False
Command1.Enabled = True
Command2.Enabled = True
TXTAMT.Enabled = False
TXTINT.Enabled = False
txtdate.Enabled = False

End Sub


Private Sub TXTAMT_LostFocus()
If Val(TXTAMT.Text) > 0 Then
cmdok.Visible = True
Else
cmdok.Visible = False
End If

End Sub

'Private Sub TXTNAME_KeyUp(KeyCode As Integer, Shift As Integer)
''CMD.CommandText = "SELECT * FROM GURANT WHERE TYPE='" & CBOTYPE.Text & "' AND NAME LIKE '" & TXTNAME.Text & "%' ORDER BY SLNO "
''    Set GRID.DataSource = CMD.Execute
''    GRID.Refresh
'End Sub
Private Sub TXTDET_Change()

End Sub
