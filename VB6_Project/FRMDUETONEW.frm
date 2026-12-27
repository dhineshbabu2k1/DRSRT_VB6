VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMDUETONEW 
   BackColor       =   &H00C0E0FF&
   Caption         =   "DUE DETAILS"
   ClientHeight    =   8550
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14400
   LinkTopic       =   "Form1"
   ScaleHeight     =   8550
   ScaleWidth      =   14400
   StartUpPosition =   1  'CenterOwner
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
      Left            =   13080
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   3840
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&MODIFY"
      Enabled         =   0   'False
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
      Left            =   13080
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   1440
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&DELETE"
      Enabled         =   0   'False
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
      Left            =   13080
      Style           =   1  'Graphical
      TabIndex        =   15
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
      Left            =   13080
      Style           =   1  'Graphical
      TabIndex        =   17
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
      Left            =   13080
      Style           =   1  'Graphical
      TabIndex        =   13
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
      Left            =   13080
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   3975
      Left            =   240
      TabIndex        =   19
      Top             =   480
      Width           =   12615
      Begin VB.ComboBox CBOTYPE 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         ItemData        =   "FRMDUETONEW.frx":0000
         Left            =   1560
         List            =   "FRMDUETONEW.frx":0007
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   1335
      End
      Begin VB.ComboBox TXTDTYP 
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
         ItemData        =   "FRMDUETONEW.frx":0012
         Left            =   3840
         List            =   "FRMDUETONEW.frx":001C
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   975
      End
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
         TabIndex        =   4
         Top             =   1560
         Width           =   4455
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
         ItemData        =   "FRMDUETONEW.frx":002A
         Left            =   1560
         List            =   "FRMDUETONEW.frx":002C
         TabIndex        =   6
         Top             =   3000
         Width           =   4455
      End
      Begin VB.TextBox TXTACNO 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   405
         Left            =   4920
         TabIndex        =   2
         Top             =   240
         Width           =   1215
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
         TabIndex        =   5
         Top             =   2160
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
         TabIndex        =   3
         Top             =   960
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
         Height          =   975
         Left            =   7800
         TabIndex        =   8
         Top             =   240
         Width           =   4695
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
         ItemData        =   "FRMDUETONEW.frx":002E
         Left            =   1560
         List            =   "FRMDUETONEW.frx":0030
         TabIndex        =   7
         Top             =   3480
         Width           =   4455
      End
      Begin MSMask.MaskEdBox TXTAMT 
         Height          =   495
         Left            =   7800
         TabIndex        =   9
         Top             =   1440
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   873
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#######"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TXTINT 
         Height          =   495
         Left            =   7800
         TabIndex        =   10
         Top             =   2280
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         _Version        =   393216
         MaxLength       =   4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#.##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TXTDATE 
         Height          =   495
         Left            =   7800
         TabIndex        =   12
         Top             =   3120
         Width           =   2055
         _ExtentX        =   3625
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
         Height          =   615
         Left            =   0
         Locked          =   -1  'True
         TabIndex        =   29
         Top             =   -360
         Visible         =   0   'False
         Width           =   495
      End
      Begin MSMask.MaskEdBox TXTDTOINT 
         Height          =   495
         Left            =   10800
         TabIndex        =   11
         Top             =   2280
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         _Version        =   393216
         MaxLength       =   4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#.##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DUE TO INT :"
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
         Index           =   4
         Left            =   9360
         TabIndex        =   34
         Top             =   2400
         Width           =   1305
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
         Index           =   3
         Left            =   600
         TabIndex        =   32
         Top             =   960
         Width           =   735
      End
      Begin VB.Label A 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ROUTE :"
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
         Left            =   480
         TabIndex        =   30
         Top             =   3000
         Width           =   810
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
         TabIndex        =   28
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
         Left            =   6960
         TabIndex        =   27
         Top             =   3240
         Width           =   675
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
         Index           =   11
         Left            =   840
         TabIndex        =   26
         Top             =   1680
         Width           =   450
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
         TabIndex        =   25
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DETAILS :"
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
         TabIndex        =   24
         Top             =   360
         Width           =   990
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
         TabIndex        =   23
         Top             =   2280
         Width           =   1080
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DUE BY INT :"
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
         Left            =   6360
         TabIndex        =   22
         Top             =   2400
         Width           =   1275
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
         Left            =   6600
         TabIndex        =   21
         Top             =   1560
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
         Left            =   3000
         TabIndex        =   20
         Top             =   240
         Width           =   720
      End
   End
   Begin MSDataGridLib.DataGrid GRID 
      Height          =   5295
      Left            =   240
      TabIndex        =   31
      Top             =   4560
      Width           =   14415
      _ExtentX        =   25426
      _ExtentY        =   9340
      _Version        =   393216
      BackColor       =   14540253
      ForeColor       =   8421376
      HeadLines       =   1
      RowHeight       =   22
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9.75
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
      Caption         =   "DUE MASTER ENTRIES"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   600
      Index           =   2
      Left            =   120
      TabIndex        =   18
      Top             =   0
      Width           =   14415
   End
End
Attribute VB_Name = "FRMDUETONEW"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Dim CMD As Command
Private Sub CBOTYPE_LostFocus()
'On Error Resume Next

Call ACNO
Call CALLGRID
Call TXTDTYP_LostFocus
End Sub


Private Sub cmdexit_Click()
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
'BILLACNO = TXTACNO.Text
'BILLTYPE = "DUETO"
'BILLNAME = TXTNAME.Text
'BILLADDR = cboarea.Text
'BILLHEAD = "DUETO - NEW A/C "
'billamt = Val(TXTAMT.Text)
''Call AMTINWORDS.amtcal
''Call MDLVOU.BILLGEN
'Call MDL.rdoconn
'End Sub

'
'Private Sub COINDET()
'''FORMCOIN.txtmainamt = 0
'''FORMCOIN.Text1.Text = Val(txtamt.Text)
'''FORMCOIN.txtmainamt.Text = Val(txtamt.Text)
'''FORMCOIN.TXTACNO.Text = TXTACNO.Text
'''FORMCOIN.TXTTYPE.Text = "DUETO"
'''FORMCOIN.TXTPAR.Text = "DUETO NEW LOAN"
'''FORMCOIN.TXTNAME = "DUETO"
'''FORMCOIN.RP.Caption = "Payment"
'End Sub


Private Sub PRN()
VOUAMOUNT = Val(txtamt.Text)
VOUNAME = TXTNAME.Text
VOUPAR = "DUETO NEW ACCOUNT"
VOUACNO = TXTACNO.Text
VOUTYPE = Trim(TXTDTYP.Text) + " DUETO"
VOUADDR = cboarea.Text
VOUDATE = TXTDATE.Text
Call VOUBILL.PRN
End Sub

Private Sub cmdok_Click()
On Error Resume Next
Dim rr As rdoResultset
Dim SL, SL1, SL2
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim INS2 As rdoResultset
Dim DB1 As rdoResultset
'Call billsetting
'Call COINDET
If cbotype.Text = "DUETO" Then If DBCB < Val(txtamt) Then MsgBox "NO BALANCE. CHECK DAYBOOK": Exit Sub

Set RR1 = RCC.OpenResultset("select NVL(max(slno),0) as slno from duemaster ")
'If RR1("slno") <> "" Then SL = RR1("slno") + 1

Set INS1 = RCC.OpenResultset("select NVL(max(slno),0) as slno from dueBYREC ")
'If INS1("slno") <> "" Then SL1 = INS1("slno") + 1

Set INS2 = RCC.OpenResultset("select NVL(max(slno),0) as slno from dueTOREC ")
'If INS2("slno") <> "" Then SL2 = INS1("slno") + 1
If TXTDTYP.Text = "SHR" Then
    Set rr = RCC.OpenResultset("INSERT INTO DUEMASTER VALUES(" & RR1!SLNO + 1 & "," & Val(TXTACNO.Text) & ",'" & TXTDATE.Text & "','" & cbotype.Text & "', '" & TXTNAME.Text & "','" & TXTADDR.Text & "','" & TXTDET.Text & "'," & Val(txtamt.Text) & "," & Val(TXTINT.Text) & ",'T','" & cboarea.Text & "','" & CBOROOT.Text & "','" & TXTSO.Text & "','" & TXTDTYP.Text & "')")
    Set rr = RCC.OpenResultset("INSERT INTO DUEMASTER VALUES(" & RR1!SLNO + 2 & "," & Val(TXTACNO.Text) & ",'" & TXTDATE.Text & "','DUETO', '" & TXTNAME.Text & "','" & TXTADDR.Text & "','" & TXTDET.Text & "',0," & Val(TXTDTOINT.Text) & ",'T','" & cboarea.Text & "','" & CBOROOT.Text & "','" & TXTSO.Text & "','" & TXTDTYP.Text & "')")
    Set INS = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & INS2!SLNO + 1 & "," & Val(TXTACNO.Text) & ",'DUETO',0," & Val(TXTDTOINT.Text) & ",'" & TXTDATE.Text & "',0,'" & TXTDATE.Text & "',0,0,0,0,'T','" & TXTNAME.Text & "','C',0,0,0,0,0,'" & TXTDET.Text & "','" & TXTDTYP.Text & "','" & Trim(fmlogin.txtUser.Text) & "')")
    Set INS = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & INS1!SLNO + 1 & "," & Val(TXTACNO.Text) & ",'" & cbotype.Text & "'," & txtamt.Text & "," & Val(TXTINT.Text) & ",'" & TXTDATE.Text & "',0,'" & TXTDATE.Text & "',0,0,0," & txtamt.Text & ",'T','" & TXTNAME.Text & "','C',0,0," & txtamt.Text & "," & txtamt.Text & "," & txtamt.Text & ",'" & TXTDET.Text & "','" & TXTDTYP.Text & "','" & Trim(fmlogin.txtUser.Text) & "'," & INS1!SLNO + 1 & ")")
    Call BILLPRN
    Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & TXTDTYP.Text & "',0,'" & TXTNAME.Text & "'," & slblr & "," & Val(txtamt.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & TXTDET.Text & "','" & TXTDATE.Text & "','DUEBY A/C','DUEBY A/C','" & SYSNAM & "')")
    formcoin.txtmainamt.Text = Val(txtamt.Text)
    formcoin.TXTACNO.Text = TXTACNO.Text
    'formcoin.TXTTYPE.Text = TXTTYPE.Text
    formcoin.Text1.Text = Val(txtamt.Text)
    formcoin.RP.Caption = "Receipt"
    
Else
    Set rr = RCC.OpenResultset("INSERT INTO DUEMASTER VALUES(" & RR1("slno") + 1 & "," & Val(TXTACNO.Text) & ",'" & TXTDATE.Text & "','" & cbotype.Text & "', '" & TXTNAME.Text & "','" & TXTADDR.Text & "','" & TXTDET.Text & "'," & Val(txtamt.Text) & "," & Val(TXTINT.Text) & ",'T','" & cboarea.Text & "','" & CBOROOT.Text & "','" & TXTSO.Text & "','" & TXTDTYP.Text & "')")
    
    If cbotype.Text = "DUEBY" Then
    Set INS = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & INS1!SLNO + 1 & "," & Val(TXTACNO.Text) & ",'" & cbotype.Text & "'," & txtamt.Text & "," & Val(TXTINT.Text) & ",'" & TXTDATE.Text & "',0,'" & TXTDATE.Text & "',0,0,0," & txtamt.Text & ",'T','" & TXTNAME.Text & "','C',0,0," & txtamt.Text & "," & txtamt.Text & "," & txtamt.Text & ",'" & TXTDET.Text & "','" & TXTDTYP.Text & "','" & Trim(fmlogin.txtUser.Text) & "'," & INS1!SLNO + 1 & ")")
    Call BILLPRN
    Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & TXTDTYP.Text & "',0,'" & TXTNAME.Text & "'," & slblr & "," & Val(txtamt.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & TXTDET.Text & "','" & TXTDATE.Text & "','DUEBY A/C','DUEBY A/C','" & SYSNAM & "')")
    formcoin.txtmainamt.Text = Val(txtamt.Text)
    formcoin.TXTACNO.Text = TXTACNO.Text
    'formcoin.TXTTYPE.Text = TXTTYPE.Text
    formcoin.Text1.Text = Val(txtamt.Text)
    formcoin.RP.Caption = "Receipt"
    
    ElseIf cbotype.Text = "DUETO" Then
    Call PRN
    
    Set INS = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & INS2("slno") + 1 & "," & Val(TXTACNO.Text) & ",'" & cbotype.Text & "'," & txtamt.Text & "," & Val(TXTINT.Text) & ",'" & TXTDATE.Text & "',0,'" & TXTDATE.Text & "',0,0,0," & txtamt.Text & ",'T','" & TXTNAME.Text & "','C',0,0," & txtamt.Text & "," & txtamt.Text & "," & txtamt.Text & ",'" & TXTDET.Text & "','" & TXTDTYP.Text & "','" & Trim(fmlogin.txtUser.Text) & "')")
    Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & TXTDTYP.Text & "',0,'" & TXTNAME.Text & "'," & SLBL & ",0," & Val(txtamt.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','DUETO A/C','" & TXTDATE.Text & "','DUETO A/C','DUETO A/C','" & SYSNAM & "')")
    formcoin.txtmainamt.Text = Val(txtamt.Text)
    formcoin.TXTACNO.Text = TXTACNO.Text
    'formcoin.TXTTYPE.Text = TXTTYPE.Text
    formcoin.Text1.Text = Val(txtamt.Text)
    formcoin.RP.Caption = "Payment"
    
    End If
End If
TXTACNO.Text = ""
TXTNAME.Text = ""
TXTSO.Text = ""
TXTADDR.Text = ""
TXTDET.Text = ""
cboarea.Text = ""
CBOROOT.Text = ""
txtamt.Text = "_______"
TXTINT.Text = "_.__"
TXTDTOINT.Text = "3.00"
Call ACNO
Call AREA
Call CALLGRID
cmdok.Enabled = True

cmdexit.SetFocus
formcoin.Show

End Sub
Private Sub BILLPRN()
BILLAMT = Val(txtamt.Text)
BILLNAME = TXTNAME.Text
BILLPAR = "DUEBY NEW A/C"
BILLACNO = TXTACNO.Text
BILLTYPE = Trim(TXTDTYP.Text) + " DUEBY"
BILLADDR = cboarea.Text

BILLDATE = TXTDATE.Text
Call VOUBILL.PRNBILL
End Sub
Private Sub ACNO()
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select max(acno) as acno from duemaster where type='" & cbotype.Text & "'  AND DUETYP='" & TXTDTYP.Text & "'")
If rr("acno") <> "" Then
TXTACNO.Text = rr("acno") + 1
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
CMD.CommandText = "SELECT ACNO,NAME,AREA,DAT,AMT,INT,DUETYP FROM DUEMASTER WHERE TYPE='" & cbotype.Text & "'  AND DUETYP='" & TXTDTYP.Text & "' ORDER BY SLNO "
CMD.CommandType = adCmdText

    Set GRID.DataSource = CMD.Execute
    GRID.Refresh
End Function

Private Sub CMDREPORT_Click()
'FRMREPDUTO.Show

End Sub

Private Sub Command1_Click()
Dim ac
Dim rr As rdoResultset


Dim i, J, k, LL
Dim PAS
'PAS = InputBox("ENTER PASSWORD ?", "PASSWORD")
'If PAS = "COMMONPASSWORD" Then
i = InputBox("Please enter account number :", "Delete")

k = MsgBox("Are you sure !You want to Delete acount no  " & J & " -" & i, vbOKCancel)
If k = vbOK Then
    


ac = Val(TXTACNO.Text)
Set rr = RCC.OpenResultset("DELETE FROM DUEMASTER WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & cbotype.Text & "' AND DUETYP='" & TXTDTYP.Text & "' ")
Set rr = RCC.OpenResultset("DELETE FROM DUEBYREC WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & cbotype.Text & "' AND DUETYP='" & TXTDTYP.Text & "' ")
Set rr = RCC.OpenResultset("DELETE FROM DUETOREC WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & cbotype.Text & "' AND DUETYP='" & TXTDTYP.Text & "' ")

If cbotype.Text = "DUEBY" Then
Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND ACHEAD='DUEBY A/C' AND TYPE='" & TXTDTYP.Text & "' ")
Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND ACHEAD='INT PAID A/C' AND TYPE='" & TXTDTYP.Text & "'  AND BOOKMARK='INT PAID'")
'Set RR = RCc.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND TYPE='DUEBY EXTRA'")


ElseIf cbotype.Text = "DUETO" Then
Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND ACHEAD='DUETO A/C' AND TYPE='" & TXTDTYP.Text & "' ")
Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND ACHEAD='MISS INCOME A/C' AND TYPE='" & TXTDTYP.Text & "'  AND BOOKMARK='DUETO INT'")
'Set RR = RCc.OpenResultset("DELETE FROM daybook WHERE ACNO=" & TXTACNO.Text & " AND TYPE='DUETO EXTRA'")

End If
'Call CALLGRID
'Call ACNO
Call AREA
Call Command3_Click
Call CALLGRID
txtamt.Enabled = False
TXTINT.Enabled = False
TXTDATE.Enabled = False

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
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("update duemaster set name='" & TXTNAME.Text & "',so='" & TXTSO.Text & "',addr='" & TXTADDR.Text & "',det='" & TXTDET.Text & "',area='" & cboarea.Text & "' where acno=" & TXTACNO.Text & " AND type='" & cbotype.Text & "' AND SLNO=" & TXTSLNO.Text & " AND DUETYP='" & TXTDTYP.Text & "'")

TXTACNO.Text = ""
TXTNAME.Text = ""
TXTSO.Text = ""
TXTADDR.Text = ""
TXTDET.Text = ""
cboarea.Text = ""
CBOROOT.Text = ""
txtamt.Text = "_______"
TXTINT.Text = "_.__"
Call ACNO
Call AREA
Call CALLGRID
txtamt.Enabled = True
TXTINT.Enabled = True
TXTDATE.Enabled = True
End Sub

Private Sub Command3_Click()
TXTACNO.Text = ""
TXTNAME.Text = ""
TXTSO.Text = ""
TXTADDR.Text = ""
TXTDET.Text = ""
cboarea.Text = ""
CBOROOT.Text = ""
txtamt.Text = "_______"
TXTINT.Text = "_.__"
Call ACNO
Call AREA
Call CALLGRID
cmdok.Enabled = True
Command1.Enabled = False
Command2.Enabled = False

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
Call ACNO
Call AREA
Call root

Call CALLGRID
cmdok.Enabled = True
Command1.Enabled = False
Command2.Enabled = False
TXTDATE.Text = Format(Date, "DD-MMM-YY")
cbotype.Text = "DUEBY"
TXTDTYP.Text = "SHR"
TXTINT.Text = "0.00"
TXTDTOINT.Text = "3.00"
End Sub

Private Sub AREA()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select DISTINCT AREA from DUEMASTER ORDER BY AREA ")
cboarea.CLEAR
Do
cboarea.AddItem rr("AREA")
rr.MoveNext
Loop Until rr.EOF
End Sub


Private Sub root()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select DISTINCT ROOT from DUEMASTER ORDER BY ROOT ")
CBOROOT.CLEAR
Do
CBOROOT.AddItem rr("ROOT")
rr.MoveNext
Loop Until rr.EOF
End Sub



Private Sub GRID_DblClick()
On Error Resume Next
Dim rr As rdoResultset, RR1 As rdoResultset
Set rr = RCC.OpenResultset("SELECT * FROM DUEMASTER WHERE ACNO=" & GRID.Columns(0).Text & " AND TYPE='" & cbotype.Text & "' and duetyp='" & TXTDTYP.Text & "'")
TXTACNO.Text = rr("ACNO")
TXTDATE.Text = Format(rr("DAT"), "DD-MMM-YY")
cbotype.Text = rr("TYPE")
TXTNAME.Text = rr("NAME")
TXTSO.Text = rr("so")
TXTADDR.Text = rr("ADDR")
TXTDET.Text = rr("DET")
cboarea.Text = rr("AREA")
CBOROOT.Text = rr("root")
txtamt.Text = rr("AMT")
'txtint.Text = RR("INT")
TXTSLNO.Text = rr("SLNO")
'Set RR1 = RCC.OpenResultset("SELECT * FROM DUEMASTER WHERE ACNO=" & GRID.Columns(0).Text & " AND TYPE='" & CBOTYPE.Text & "' and duetyp='DUETO'")
'TXTDTOINT.Text = RR("INT")

cmdok.Enabled = False
Command1.Enabled = True
Command2.Enabled = True
txtamt.Enabled = False
TXTINT.Enabled = False
TXTDATE.Enabled = False

End Sub


Private Sub txtacno_LostFocus()
'If TXTDTYP.Text <> "SHR" Then
'Call calldet
'End If
End Sub
Private Sub calldet()
On Error GoTo err
Set RR1 = RCC.OpenResultset("select * from newentry where acno=" & Val(TXTACNO.Text) & " AND TYPE='" & TXTDTYP.Text & "'")
TXTNAME.Text = RR1("Hname")
TXTSO.Text = RR1("HSO")
TXTADDR.Text = RR1("Haddr")
CBOROOT.Text = RR1("Hroot")
cboarea.Text = RR1("Harea")
'TXTDET.Text = RR("det")
TXTDET.SetFocus
Exit Sub
err:
If err.Number = 40009 Then
MsgBox "ACNO DOES NOT EXIST"
TXTNAME.Text = ""
TXTADDR.Text = ""
CBOROOT.Text = ""
cboarea.Text = ""
TXTDET.Text = ""
'TXTNAME.SetFocus
Else
Resume Next
End If
End Sub
Private Sub TXTAMT_LostFocus()
If Val(txtamt.Text) > 0 Then
cmdok.Visible = True
Else
cmdok.Visible = False
End If

End Sub

Private Sub TXTDTYP_LostFocus()
Call ACNO
Call CALLGRID
TXTINT.Enabled = True
'TXTACNO.Locked = False
'If TXTDTYP.Text = "SHR" Or TXTDTYP.Text = "COL" Then TXTACNO.Locked = True
If TXTDTYP.Text = "COL" Then TXTINT.Enabled = False
End Sub

Private Sub TXTNAME_KeyUp(KeyCode As Integer, Shift As Integer)
'CMD.CommandText = "SELECT * FROM DUEMASTER WHERE TYPE='" & CBOTYPE.Text & "' AND NAME LIKE '" & TXTNAME.Text & "%' ORDER BY SLNO "
'    Set GRID.DataSource = CMD.Execute
'    GRID.Refresh
End Sub
