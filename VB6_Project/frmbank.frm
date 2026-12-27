VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmbank 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Bank Transactions"
   ClientHeight    =   9240
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12765
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9240
   ScaleWidth      =   12765
   WindowState     =   2  'Maximized
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmbank.frx":0000
      Height          =   5535
      Left            =   240
      TabIndex        =   16
      Top             =   3360
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   9763
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   12632256
      HeadLines       =   1
      RowHeight       =   22
      FormatLocked    =   -1  'True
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
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "DAT"
         Caption         =   "DATE"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd-mmm-yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "PAR"
         Caption         =   "PARTICULARS"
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
      BeginProperty Column02 
         DataField       =   "CHNO"
         Caption         =   "CH/ DD NO"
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
      BeginProperty Column03 
         DataField       =   "WD"
         Caption         =   "WITHDRAWALS"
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
      BeginProperty Column04 
         DataField       =   "DEP"
         Caption         =   "DEPOSITS"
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
      BeginProperty Column05 
         DataField       =   "BAL"
         Caption         =   "BALANCE"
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
      BeginProperty Column06 
         DataField       =   "BANKNAME"
         Caption         =   "BANKNAME"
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
            ColumnWidth     =   1319.811
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2789.858
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1454.74
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1860.095
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1695.118
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1484.787
         EndProperty
         BeginProperty Column06 
            Object.Visible         =   0   'False
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txttime 
      Height          =   285
      Left            =   1080
      TabIndex        =   33
      Text            =   "Text1"
      Top             =   480
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox words 
      Height          =   375
      Left            =   7440
      TabIndex        =   32
      Text            =   "Text1"
      Top             =   5520
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.TextBox mamtval 
      Height          =   285
      Left            =   2880
      TabIndex        =   31
      Text            =   "Text1"
      Top             =   6960
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.TextBox pwords 
      Height          =   495
      Left            =   2520
      TabIndex        =   30
      Text            =   "Text1"
      Top             =   6480
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   -240
      MultiLine       =   -1  'True
      TabIndex        =   29
      Top             =   4320
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text9 
      Height          =   495
      Left            =   4800
      TabIndex        =   28
      Text            =   "Text9"
      Top             =   5520
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text8 
      Height          =   495
      Left            =   4200
      TabIndex        =   27
      Text            =   "Text8"
      Top             =   5400
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text7 
      Height          =   495
      Left            =   1680
      TabIndex        =   26
      Text            =   "Text7"
      Top             =   5400
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text6 
      Height          =   495
      Left            =   2040
      TabIndex        =   25
      Text            =   "Text6"
      Top             =   5760
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text5 
      Height          =   495
      Left            =   2040
      TabIndex        =   24
      Text            =   "Text5"
      Top             =   6240
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text4 
      Height          =   495
      Left            =   480
      TabIndex        =   23
      Text            =   "Text4"
      Top             =   4680
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text3 
      Height          =   495
      Left            =   5640
      TabIndex        =   22
      Text            =   "Text3"
      Top             =   5760
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   2520
      TabIndex        =   21
      Text            =   "Text2"
      Top             =   5880
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text10 
      Height          =   495
      Left            =   4320
      TabIndex        =   20
      Text            =   "Text1"
      Top             =   6000
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox BILLDOC 
      Height          =   495
      Left            =   4920
      TabIndex        =   19
      Text            =   "Text8"
      Top             =   6240
      Visible         =   0   'False
      Width           =   2055
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   1440
      Top             =   4920
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   661
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   3
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "DSN=DSNRTMF"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "DSNRTMF"
      OtherAttributes =   ""
      UserName        =   "rtMF"
      Password        =   "SAI_BABA"
      RecordSource    =   "IOBSB"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      Height          =   2415
      Left            =   240
      TabIndex        =   12
      Top             =   840
      Width           =   11175
      Begin VB.ComboBox txtpar 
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
         ForeColor       =   &H00000000&
         Height          =   420
         ItemData        =   "frmbank.frx":0015
         Left            =   6960
         List            =   "frmbank.frx":003A
         TabIndex        =   6
         Top             =   840
         Width           =   3615
      End
      Begin VB.TextBox txtbal 
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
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
         Height          =   375
         Left            =   9840
         Locked          =   -1  'True
         TabIndex        =   36
         Text            =   " "
         Top             =   1440
         Width           =   1215
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Report"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   9840
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   1920
         Width           =   1095
      End
      Begin VB.OptionButton optdep 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Deposits"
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
         Height          =   390
         Left            =   360
         TabIndex        =   1
         Top             =   1080
         Width           =   1815
      End
      Begin VB.OptionButton optwithdraw 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Withdrawals"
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
         Height          =   390
         Left            =   360
         TabIndex        =   2
         Top             =   1680
         Width           =   1815
      End
      Begin VB.TextBox txtamt 
         BackColor       =   &H00E0E0E0&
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
         Height          =   375
         Left            =   6960
         TabIndex        =   7
         Text            =   " "
         Top             =   1440
         Width           =   1575
      End
      Begin VB.CommandButton CMDOK 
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
         Height          =   375
         Left            =   6960
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1920
         Width           =   1095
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
         Height          =   375
         Left            =   8400
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1920
         Width           =   1095
      End
      Begin VB.TextBox txtbillno 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   3720
         TabIndex        =   4
         Text            =   " "
         Top             =   1680
         Width           =   1575
      End
      Begin VB.TextBox txtlno 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   3720
         TabIndex        =   3
         Text            =   " "
         Top             =   1080
         Width           =   1575
      End
      Begin VB.ComboBox TXTBANKNAME 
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
         ForeColor       =   &H00000000&
         Height          =   420
         ItemData        =   "frmbank.frx":00DF
         Left            =   1800
         List            =   "frmbank.frx":00F8
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   3615
      End
      Begin VB.TextBox txtch 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   6960
         TabIndex        =   5
         Text            =   " "
         Top             =   240
         Width           =   3615
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Balance :"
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
         Left            =   8640
         TabIndex        =   37
         Top             =   1440
         Width           =   1140
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amount :"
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
         Left            =   5520
         TabIndex        =   34
         Top             =   1440
         Width           =   1095
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Type :"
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
         Left            =   2760
         TabIndex        =   18
         Top             =   1680
         Width           =   735
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A/C NO:"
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
         Left            =   2640
         TabIndex        =   17
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Particulars :"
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
         Left            =   5400
         TabIndex        =   15
         Top             =   840
         Width           =   1440
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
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
         Left            =   5760
         TabIndex        =   14
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bank Name :"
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
         TabIndex        =   13
         Top             =   240
         Width           =   1545
      End
   End
   Begin VB.TextBox txtdate 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6600
      TabIndex        =   11
      Text            =   " "
      Top             =   120
      Width           =   2415
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CHARGES = CHGS"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9240
      TabIndex        =   38
      Top             =   240
      Width           =   2070
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bank Transactions"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3840
      TabIndex        =   10
      Top             =   0
      Width           =   2715
   End
End
Attribute VB_Name = "frmbank"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment

Private Sub cmdexit_Click()
Unload Me
'main.Show
End Sub
Private Sub PRNBILL()
BILLAMT = Val(TXTAMT.Text)
BILLNAME = TXTBANKNAME.Text
BILLPAR = "BANK WITHDRAW"
BILLACNO = txtlno.Text
BILLTYPE = "BANK A/C"
BILLADDR = ""

BILLDATE = TXTDATE.Text
Call VOUBILL.PRNBILL
End Sub

Private Sub PRN()
VOUAMOUNT = Val(TXTAMT.Text)
VOUNAME = TXTBANKNAME.Text
VOUPAR = "BANK DEPOSIT"
VOUACNO = txtlno.Text
VOUTYPE = "BANK A/C"
VOUADDR = ""

VOUDATE = TXTDATE.Text
Call VOUBILL.PRN

End Sub

Private Sub cmdok_Click()
On Error GoTo err
If Val(TXTAMT) = 0 Or Trim(txtpar) = "" Or Trim(txtch) = "" Then Exit Sub
Dim rr As rdoResultset
Dim UPD22 As rdoResultset
Dim dep As rdoResultset
Dim wd As rdoResultset
Dim BAL As Currency
Dim A, b, C As Currency
Dim SLNO As rdoResultset
Dim SL, DDCOM
Dim bi As rdoResultset
Dim BM, BMA
Dim BIM As rdoResultset
Dim DB1 As rdoResultset
Dim DEPBAL
Dim AAA, BBB, ccc, ddd
If optdep.Value = True Then

formcoin.RP.Caption = ""
formcoin.txtmainamtpay.Text = Val(TXTAMT.Text)
formcoin.txtmainamt.Text = Val(TXTAMT.Text)
formcoin.RP.Caption = "Payment"
ElseIf optwithdraw.Value = True Then
formcoin.txtmainamtrec.Text = Val(TXTAMT.Text)
formcoin.RP.Caption = "Receipt"
End If
If optwithdraw.Value = True Then
If Val(TXTBAL.Text) < Val(TXTAMT.Text) Then
MsgBox "No Balance"
Exit Sub
End If
End If



formcoin.TXTNAME.Text = "frmbank"
formcoin.TXTACNO.Text = txtlno.Text
formcoin.TXTTYPE.Text = txtch.Text
formcoin.txtpar.Text = TXTBANKNAME.Text

Me.MousePointer = 11
Set SLNO = RCC.OpenResultset("SELECT MAX(sLNO) AS SLNO FROM IOBSB")
If SLNO("slno") <> "" Then

SL = SLNO("SLNO") + 1
Else
SL = 1
End If
Dim SL1
Dim SLN As rdoResultset
Set SLN = RCC.OpenResultset("SELECT NVL(MAX(sLNO),0) AS slno1 FROM IOBSB where bankname='" & TXTBANKNAME.Text & "'")

SL1 = Val(SLN("SLNO1"))

Set dep = RCC.OpenResultset("select NVL(MAX(bal),0) AS BAL from iobsb where bankname='" & TXTBANKNAME.Text & "' and slno=" & SL1)
'Set wd = RCC.OpenResultset("select MAX(bal) AS BAL from iobsb where bankname='" & TXTBANKNAME.Text & "' and slno=" & SL1)

Dim IO, OI, KK, FF, HH
IO = TXTBANKNAME.Text
OI = "  -  DEPOSIT"
KK = IO + OI
FF = " - WITHDRAW"
HH = IO + FF

If dep("bal") <> "" Then
DEPBAL = dep("bal")
Else
DEPBAL = 0
End If
A = DEPBAL

If optdep.Value = True And Val(TXTAMT.Text) > 0 Then

A = Val(DEPBAL) + Val(TXTAMT.Text)
ElseIf optwithdraw.Value = True And Val(TXTAMT.Text) > 0 Then
A = Val(DEPBAL) - Val(TXTAMT.Text)

End If

If optdep.Value = True And Val(TXTAMT.Text) > 0 Then
Call PRN
Set rr = RCC.OpenResultset("insert into daybook values (" & Val(txtlno.Text) & ",'" & txtbillno.Text & "'," & Val(txtlno.Text) & ",'" & TXTBANKNAME.Text & "'," & SLBL & ",0," & Val(TXTAMT.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & txtch & txtpar.Text & "','" & TXTDATE.Text & "','BANK A/C','" & TXTBANKNAME.Text & "','" & SYSNAM & "')")
Set rr = RCC.OpenResultset("insert into iobsb values ('" & TXTDATE.Text & "','" & txtpar.Text & "','" & txtch.Text & "',0," & Val(TXTAMT.Text) & "," & A & ",'" & TXTBANKNAME.Text & "'," & SL & ")")
ElseIf optwithdraw.Value = True And Val(TXTAMT.Text) > 0 Then
Set rr = RCC.OpenResultset("insert into iobsb values ('" & TXTDATE.Text & "','" & txtpar.Text & "','" & txtch.Text & "'," & Val(TXTAMT.Text) & ",0," & A & ",'" & TXTBANKNAME.Text & "'," & SL & ")")
Call PRNBILL
Set rr = RCC.OpenResultset("insert into daybook values (" & Val(txtlno.Text) & ",'" & txtbillno.Text & "'," & Val(txtlno.Text) & ",'" & TXTBANKNAME.Text & "'," & slblr & "," & Val(TXTAMT.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & txtch & txtpar.Text & "','" & TXTDATE.Text & "','BANK A/C','" & TXTBANKNAME.Text & "','" & SYSNAM & "')")
'If Trim(txtpar.Text) = "DD COMM" Or Trim(txtpar.Text) = "BANK CHARGES" Or Trim(txtpar.Text) = "CHQ BOUNCE" Or Trim(txtpar.Text) = "SMS CHARGES" Or Trim(txtpar.Text) = "SERVICE CHARGES" Then
If Right(txtpar.Text, 4) = "CHGS" Then
Set rr = RCC.OpenResultset("insert into daybook values (" & Val(txtlno.Text) & ",'" & txtbillno.Text & "'," & Val(txtlno.Text) & ",'" & TXTBANKNAME.Text & "'," & slblr & ",0," & Val(TXTAMT.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & Trim(txtpar.Text) & "','" & TXTDATE.Text & "','E AND C A/C','" & Trim(txtpar.Text) & "','" & SYSNAM & "')")
End If

End If

Me.MousePointer = 1
Call TXTBANKNAME_LostFocus
If Val(TXTAMT) > 0 Then
If Right(txtpar.Text, 4) <> "CHGS" Then formcoin.Show
End If
Call CLR

Exit Sub
err:
Call CLR
TXTBANKNAME.SetFocus

MsgBox "CHECK YOUR ENTRIES !!"
TXTBANKNAME.SetFocus
Me.MousePointer = 1

End Sub
Private Sub CLR()
Dim STR As String

txtpar.Text = ""
txtch.Text = ""
TXTAMT.Text = ""
STR = "SELECT * FROM IOBSB WHERE BANKNAME=''"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh
txtlno.Text = ""
txtbillno.Text = ""

End Sub

Private Sub CALLBAL()
Dim RR1 As rdoResultset
Dim e, f, g, H
Dim C, D, ob
Dim rr As rdoResultset
Dim rec, pay, CB
Dim RR2 As rdoResultset
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE  BOOKMARK='" & TXTBANKNAME.Text & "' ")
If RR1("REC") <> "" Then
C = Val(RR1("REC"))
Else
C = 0
End If
If RR1("PAY") <> "" Then
D = Val(RR1("PAY"))
Else
D = 0
End If

ob = Round(D - C)

TXTBAL.Text = Round(D - C)

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE  BOOKMARK='" & TXTBANKNAME.Text & "' ")
If rr("REC") <> "" Then
e = Val(rr("REC"))
Else
e = 0
End If
If rr("PAY") <> "" Then
f = Val(rr("PAY"))
Else
f = 0
End If
rec = e
pay = f

Set RR1 = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM DAYBOOK WHERE  BOOKMARK='" & TXTBANKNAME.Text & "'")
If RR1("REC") <> "" Then
g = Val(RR1("REC"))
Else
g = 0
End If
If RR1("PAY") <> "" Then
H = Val(RR1("PAY"))
Else
H = 0
End If

CB = (ob + pay) - rec


End Sub



Private Sub Command1_Click()
FRMBANKREP.TXTEXTYPE = TXTBANKNAME
FRMBANKREP.Show
Exit Sub
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim A, b, C
Dim DT As Date
Dim D As Date
Dim u, V
Call CALLBAL
Dim DEL As rdoResultset
Set DEL = RCC.OpenResultset("DELETE FROM TEMPDUE")
A = TXTBAL.Text
u = TXTBAL.Text
Set rr = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE BOOKMARK='" & TXTBANKNAME.Text & "'  ORDER BY DAT,payment,receipt")
Do
u = (u + rr("PAYMENT")) - rr("RECEIPT")
Set RR1 = RCC.OpenResultset("INSERT INTO TEMPDUE VALUES('" & Format(rr("DAT"), "DD-MMM-YY") & "'," & rr("RECEIPT") & "," & rr("PAYMENT") & "," & u & ",'" & rr("PAR") & "'," & rr("billno") & ")")
rr.MoveNext
Loop Until rr.EOF


'Set RR1 = RCC.OpenResultset("SELECT MAX(ACTDT) AS ACT FROM DUETOREC WHERE ACTDT<'" & TXTFROMDT.VALUE & "'  AND   ACNO=" & TXTCREDITNO.Text & " AND NAME='" & TXTCNAME.Text & "' AND TYPE='DUETO'")
'D = Format(RR1("ACT"), "DD-MMM-YY")
'Set RR = RCC.OpenResultset("SELECT BALANCE FROM DUETOREC WHERE ACTDT='" & Format(D, "DD-MMM-YY") & "'  AND   ACNO=" & TXTCREDITNO.Text & " AND NAME='" & TXTCNAME.Text & "' AND TYPE='DUETO'")
'A = RR("BALANCE")


Call CALLBAL
CMD.CommandText = "SELECT * FROM IOBSB WHERE BANKNAME='" & TXTBANKNAME.Text & "'  ORDER BY DAT,SLNO"
Set repbank.DataSource = CMD.Execute
repbank.Sections(2).Controls("BANK").Caption = TXTBANKNAME.Text
repbank.Show
'REPDUEBY.Sections(2).Controls("CRTYPE").Caption = "BANK A/C"
'REPDUEBY.Sections(2).Controls("ACNO").Caption = txtbillno.Text
'REPDUEBY.Sections(2).Controls("NAME").Caption = TXTBANKNAME.Text
''REPDUETO.Sections(5).Controls("CB").Caption = CB
''REPDUETO.Sections(5).Controls("OB").Caption = ob
''REPDUETO.Sections(5).Controls("REC").Caption = rec
''REPDUETO.Sections(5).Controls("PAY").Caption = pay
'REPDUEBY.Sections(5).Controls("bal").Caption = u
'
''REPDUETO.Sections(2).Controls("FROMDT").Caption = TxtFROMDT.VALUE
''REPDUETO.Sections(2).Controls("TODT").Caption = TxtTODT.VALUE
'
'
'REPDUEBY.Show
End Sub

Private Sub Form_Load()
On Error GoTo err
Dim STR As String
txttime.Text = Format(Now, "hh:mm:ss")

Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
TXTDATE.Text = Format(Now, "DD-MMM-YY")
'de.cn.open "DSN=DSNRF;driver=addrivernoprompt,rsn=repbill;", "RT", "KAT"

STR = "SELECT * FROM IOBSB WHERE BANKNAME=''"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh
''FORMCOIN.Hide
Exit Sub
err:
If err.Number = 3705 Then
de.cn.Close
End If


End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo err
'de.cn.close
Exit Sub
err:
If err.Number = 3704 Then
Unload Me
frmsai.Show
End If


End Sub


Private Sub TXTAMT_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTBANKNAME_LostFocus()
On Local Error Resume Next
Dim STR As String
Dim rr As rdoResultset


'BNKAC
GetBankDet (TXTBANKNAME)
txtlno.Text = BNKAC
txtbillno.Text = BNKTYP

CMD.CommandText = "select * from iobsb where bankname='" & TXTBANKNAME.Text & "' ORDER BY SLNO"
Set DataGrid1.DataSource = CMD.Execute
DataGrid1.Refresh

'Dim rr As rdoResultset
Dim RR1 As rdoResultset
Set rr = RCC.OpenResultset("select NVL(MAx(slno),0) as slno1 from iobsb where BANKNAME='" & TXTBANKNAME.Text & "'")
'Set RR1 = RCC.OpenResultset("select NVL(SUM(DEP-wd),0) AS bal from iobsb where BANKNAME='" & TXTBANKNAME.Text & "' and slno='" & RR("slno1") & "'")
Set RR1 = RCC.OpenResultset("select NVL(SUM(DEP-wd),0) AS bal from iobsb where BANKNAME='" & TXTBANKNAME.Text & "' ")
TXTBAL.Text = Val(RR1("bal"))
End Sub


