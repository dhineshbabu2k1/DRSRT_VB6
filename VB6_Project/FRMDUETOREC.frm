VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMDUETOREC 
   BackColor       =   &H00C0E0FF&
   Caption         =   "DUETO RECEIPT"
   ClientHeight    =   10875
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   10875
   ScaleWidth      =   15240
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc ADD 
      Height          =   330
      Left            =   3840
      Top             =   8280
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   582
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
      Connect         =   "DSN=DSNRT"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "DSNRT"
      OtherAttributes =   ""
      UserName        =   "RT"
      Password        =   "SAI_BABA"
      RecordSource    =   "DUETOREC"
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
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame2"
      Height          =   1095
      Left            =   120
      TabIndex        =   19
      Top             =   720
      Width           =   14655
      Begin VB.TextBox TXTINT 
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
         Height          =   495
         Left            =   13320
         Locked          =   -1  'True
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   480
         Width           =   1335
      End
      Begin VB.TextBox TXTAMT 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   495
         Left            =   11280
         Locked          =   -1  'True
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   480
         Width           =   1815
      End
      Begin VB.TextBox TXTTYPE 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   495
         Left            =   9840
         Locked          =   -1  'True
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   480
         Width           =   1335
      End
      Begin VB.TextBox TXTDET 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   495
         Left            =   3480
         Locked          =   -1  'True
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   480
         Width           =   6375
      End
      Begin VB.TextBox TXTAREA 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   495
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   480
         Width           =   3135
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000080&
         Height          =   330
         Index           =   6
         Left            =   13320
         TabIndex        =   29
         Top             =   120
         Width           =   1170
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "AMOUNT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Index           =   5
         Left            =   11280
         TabIndex        =   27
         Top             =   120
         Width           =   1875
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "TYPE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Index           =   10
         Left            =   9840
         TabIndex        =   25
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "DETAILS :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Index           =   9
         Left            =   3480
         TabIndex        =   23
         Top             =   120
         Width           =   6120
      End
      Begin VB.Label A 
         BackColor       =   &H00E0E0E0&
         Caption         =   "AREA :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Index           =   0
         Left            =   120
         TabIndex        =   21
         Top             =   120
         Width           =   3075
      End
   End
   Begin VB.TextBox TXTNAME 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004040&
      Height          =   465
      Left            =   6720
      Locked          =   -1  'True
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   120
      Width           =   7575
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   2055
      Left            =   120
      TabIndex        =   13
      Top             =   1800
      Width           =   14655
      Begin VB.CommandButton Command6 
         BackColor       =   &H00C0C0FF&
         Caption         =   "&PRINT"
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
         Left            =   6480
         Style           =   1  'Graphical
         TabIndex        =   50
         Top             =   1440
         Width           =   1215
      End
      Begin VB.TextBox TXTINTAMT 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   435
         Left            =   3600
         TabIndex        =   6
         Top             =   1440
         Width           =   1215
      End
      Begin VB.CommandButton Command5 
         BackColor       =   &H00C0C0FF&
         Caption         =   "MODIFY"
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
         Left            =   12840
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   1440
         Width           =   1335
      End
      Begin VB.CommandButton Command4 
         BackColor       =   &H00FFC0C0&
         Caption         =   "INT PAID"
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
         Left            =   9840
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1440
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CommandButton Command3 
         BackColor       =   &H00C0C0FF&
         Caption         =   "SEARCH"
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
         Left            =   11280
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1440
         Width           =   1335
      End
      Begin VB.TextBox TXTDETAIL 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   660
         Left            =   8280
         TabIndex        =   4
         Top             =   600
         Width           =   6135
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
         Left            =   8040
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1440
         Width           =   1335
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C0C0FF&
         Caption         =   "PAYMENT"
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
         Left            =   6360
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   600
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
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1440
         Width           =   1215
      End
      Begin VB.TextBox TXTREC 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   435
         Left            =   1440
         TabIndex        =   5
         Top             =   1440
         Width           =   1455
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00C0C0FF&
         Caption         =   "&DETAILS"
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
         Left            =   4320
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox TXTACNO 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   495
         Left            =   120
         TabIndex        =   0
         Top             =   600
         Width           =   1695
      End
      Begin MSMask.MaskEdBox TXTDATE 
         Height          =   495
         Left            =   2040
         TabIndex        =   1
         Top             =   600
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   873
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   192
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##-???-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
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
         ForeColor       =   &H00C00000&
         Height          =   480
         Index           =   17
         Left            =   3000
         TabIndex        =   49
         Top             =   1440
         Width           =   825
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "MESSAGE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   375
         Index           =   18
         Left            =   10200
         TabIndex        =   31
         Top             =   120
         Width           =   1935
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "RECEIPT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   480
         Index           =   16
         Left            =   360
         TabIndex        =   18
         Top             =   1440
         Width           =   1665
      End
      Begin VB.Label Label1 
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
         ForeColor       =   &H00C00000&
         Height          =   375
         Index           =   2
         Left            =   480
         TabIndex        =   15
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label Label1 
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
         ForeColor       =   &H00C00000&
         Height          =   375
         Index           =   1
         Left            =   2400
         TabIndex        =   14
         Top             =   120
         Width           =   1215
      End
   End
   Begin MSDataGridLib.DataGrid DUEGRID 
      Bindings        =   "FRMDUETOREC.frx":0000
      Height          =   4695
      Left            =   240
      TabIndex        =   30
      TabStop         =   0   'False
      Top             =   5520
      Width           =   14775
      _ExtentX        =   26061
      _ExtentY        =   8281
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14737632
      ForeColor       =   8388863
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
      ColumnCount     =   19
      BeginProperty Column00 
         DataField       =   "SLNO"
         Caption         =   "SLNO"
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
         DataField       =   "ACNO"
         Caption         =   "ACNO"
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
         DataField       =   "TYPE"
         Caption         =   "TYPE"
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
         DataField       =   "ACTAMT"
         Caption         =   "ACTAMT"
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
         DataField       =   "INT"
         Caption         =   "INT"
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
         DataField       =   "REPDT"
         Caption         =   "REPDT"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "d/M/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "PAY"
         Caption         =   "PAY"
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
      BeginProperty Column07 
         DataField       =   "REC"
         Caption         =   "REC"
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
      BeginProperty Column08 
         DataField       =   "TOTAL"
         Caption         =   "TOTAL"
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
      BeginProperty Column09 
         DataField       =   "DAYS"
         Caption         =   "DAYS"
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
      BeginProperty Column10 
         DataField       =   "INTPAID"
         Caption         =   "INTPAID"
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
      BeginProperty Column11 
         DataField       =   "BALINT"
         Caption         =   "BALINT"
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
      BeginProperty Column12 
         DataField       =   "STS"
         Caption         =   "STS"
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
      BeginProperty Column13 
         DataField       =   "NAME"
         Caption         =   "NAME"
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
      BeginProperty Column14 
         DataField       =   "CSTS"
         Caption         =   "CSTS"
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
      BeginProperty Column15 
         DataField       =   "ACTREP"
         Caption         =   "ACTREP"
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
      BeginProperty Column16 
         DataField       =   "BAL"
         Caption         =   "BAL"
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
      BeginProperty Column17 
         DataField       =   "BALANCE"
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
      BeginProperty Column18 
         DataField       =   "DET"
         Caption         =   "DET"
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
            Object.Visible         =   0   'False
            ColumnWidth     =   2310.236
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   2310.236
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   2039.811
         EndProperty
         BeginProperty Column03 
            Object.Visible         =   0   'False
            ColumnWidth     =   2580.095
         EndProperty
         BeginProperty Column04 
            Object.Visible         =   0   'False
            ColumnWidth     =   1635.024
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1500.095
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1395.213
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1454.74
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   1154.835
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   810.142
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   1154.835
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   1005.165
         EndProperty
         BeginProperty Column12 
            Object.Visible         =   0   'False
            ColumnWidth     =   824.882
         EndProperty
         BeginProperty Column13 
            Object.Visible         =   0   'False
            ColumnWidth     =   3119.811
         EndProperty
         BeginProperty Column14 
            Object.Visible         =   0   'False
            ColumnWidth     =   824.882
         EndProperty
         BeginProperty Column15 
            Object.Visible         =   0   'False
            ColumnWidth     =   2580.095
         EndProperty
         BeginProperty Column16 
            Object.Visible         =   -1  'True
            ColumnWidth     =   1769.953
         EndProperty
         BeginProperty Column17 
            Object.Visible         =   0   'False
            ColumnWidth     =   1530.142
         EndProperty
         BeginProperty Column18 
            ColumnWidth     =   1874.835
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   120
      TabIndex        =   32
      Top             =   3840
      Width           =   14640
      Begin VB.TextBox TXTTAMT 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   495
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox TXTTNEWINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   450
         Left            =   8160
         Locked          =   -1  'True
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   960
         Width           =   1815
      End
      Begin VB.TextBox TXTTDAYS 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   480
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   960
         Width           =   1815
      End
      Begin VB.TextBox TXTTTOTAL 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   615
         Left            =   11520
         Locked          =   -1  'True
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   240
         Width           =   2655
      End
      Begin VB.TextBox TXTTTOTINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   495
         Left            =   11520
         Locked          =   -1  'True
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   960
         Width           =   2655
      End
      Begin VB.TextBox TXTTOLDINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   480
         Left            =   8160
         Locked          =   -1  'True
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   255
         Width           =   1815
      End
      Begin VB.TextBox TXTTFROMDT 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   480
         Left            =   4560
         Locked          =   -1  'True
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   240
         Width           =   2295
      End
      Begin VB.TextBox TXTTTODT 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   480
         Left            =   4560
         Locked          =   -1  'True
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   960
         Width           =   2295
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
         ForeColor       =   &H00FF0000&
         Height          =   270
         Index           =   3
         Left            =   120
         TabIndex        =   48
         Top             =   360
         Width           =   1065
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NEW INT:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   270
         Index           =   4
         Left            =   6960
         TabIndex        =   47
         Top             =   960
         Width           =   960
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OLD INT:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   270
         Index           =   7
         Left            =   6960
         TabIndex        =   46
         Top             =   420
         Width           =   930
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL  AMOUNT:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   660
         Index           =   8
         Left            =   10200
         TabIndex        =   45
         Top             =   240
         Width           =   1380
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TOT INT:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   270
         Index           =   12
         Left            =   10320
         TabIndex        =   44
         Top             =   1020
         Width           =   915
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DAYS:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   270
         Index           =   13
         Left            =   600
         TabIndex        =   43
         Top             =   1050
         Width           =   630
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "FROM DT:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   270
         Index           =   14
         Left            =   3360
         TabIndex        =   42
         Top             =   330
         Width           =   1020
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TO DATE:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   270
         Index           =   15
         Left            =   3360
         TabIndex        =   41
         Top             =   960
         Width           =   975
      End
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
      ForeColor       =   &H00004040&
      Height          =   270
      Index           =   11
      Left            =   5880
      TabIndex        =   17
      Top             =   240
      Width           =   735
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DUE TO RECEIPT"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000040&
      Height          =   540
      Index           =   0
      Left            =   240
      TabIndex        =   12
      Top             =   0
      Width           =   4065
   End
End
Attribute VB_Name = "FRMDUETOREC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Dim CMD As Command

Private Sub cmdexit_Click()
Unload Me

End Sub

'Private Sub COINDET()
'''FORMCOIN.txtmainamt = 0
'''FORMCOIN.Text1.Text = Val(TXTREC.Text)
'''FORMCOIN.txtmainamt.Text = Val(TXTREC.Text)
'''FORMCOIN.TXTACNO.Text = TXTACNO.Text
'''FORMCOIN.TXTTYPE.Text = "DUETO"
'''FORMCOIN.TXTPAR.Text = "DUETO REC"
'''FORMCOIN.TXTNAME = "DUETO REC"
'''FORMCOIN.RP.Caption = "Receipt"
'End Sub


Private Sub BILLPRN()
BILLAMT = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
BILLNAME = " " & TXTNAME.Text & " "
BILLPAR = "DUETO RECEIPT"
BILLACNO = TXTACNO.Text
BILLTYPE = "DUETO"
BILLADDR = TXTAREA.Text

BILLDATE = TXTDATE.Text
Call VOUBILL.PRNBILL
End Sub
Private Sub cmdok_Click()
On Error Resume Next
Dim rr As rdoResultset
'Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim DAY As rdoResultset
Dim A, B, C
Dim bi, IP
Dim rec
Dim BAL As rdoResultset
Dim TBAL

Dim BA, TOTBAL
'Call billsetting
'Call COINDET
Set INS1 = RCC.OpenResultset("select max(slno) as slno from dueTOREC")
If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
Else
SL1 = 1
End If
Set BAL = RCC.OpenResultset("select bal from dueTOrec WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='DUETO' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
Else
TBAL = 0
End If
Call BILLPRN

rec = Val(TXTREC.Text)
Set rr = RCC.OpenResultset("UPDATE DUETOREC SET CSTS='F' WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='DUETO'")

If Val(TXTINTAMT.Text) > 0 Then
If Val(TXTINTAMT.Text) <= Val(TXTTTOTINT.Text) Then
bi = Val(TXTTTOTINT.Text) - Val(TXTINTAMT.Text)
IP = Val(TXTINTAMT.Text)
Else
bi = Val(TXTTNEWINT.Text) + Val(TXTTOLDINT.Text)
IP = 0
End If
Else
bi = Val(TXTTNEWINT.Text) + Val(TXTTOLDINT.Text)
IP = 0
End If


' Val(TXTREC.Text) > 0 Then
'If Val(REC) > 0 Then


BA = Val(TXTTAMT.Text) - Val(rec)
TOTBAL = Val(BA) + Val(bi)
'End If

Set RR1 = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & SL1 & "," & Val(TXTACNO.Text) & ",'DUETO'," & Val(BA) & "," & Val(TXTINT.Text) & ",'" & TXTTFROMDT.Text & "'," & Val(TXTREC.Text) & ",'" & TXTDATE.Text & "'," & Val(TXTTDAYS.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & TXTNAME.Text & "','C',0," & TBAL & ",0," & TBAL & "," & Val(BA) & ",'" & TXTDETAIL.Text & "')")
If IP > 0 Then
Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'DUETO',0,'" & TXTNAME.Text & "'," & slblr & "," & Val(IP) & ",0,'" & fmlogin.txtUser.Text & "','DUETO INT','" & TXTDATE.Text & "','MISS INCOME A/C','DUETO INT')")
End If
If Val(rec) > 0 Then
Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'DUETO',0,'" & TXTNAME.Text & "'," & slblr & "," & Val(rec) & ",0,'" & fmlogin.txtUser.Text & "','" & TXTDETAIL.Text & "','" & TXTDATE.Text & "','DUETO A/C','DUETO A/C')")
End If
formcoin.txtmainamt.Text = Val(TXTREC.Text) + Val(TXTINTAMT.Text)

formcoin.Text1.Text = Val(TXTREC.Text) + Val(TXTINTAMT.Text)

formcoin.RP.Caption = "Receipt"



CALLGRID
Command1_Click
TXTREC.Text = 0
'Else
'MsgBox "PLEASE ENTER RECEIPT VALUE !!", vbOKOnly, "ERROR "
'TXTREC.SetFocus
'End If
formcoin.Show 1


End Sub
'Private Sub billsetting()
'BILLACTYPE = ""
'BILLACNO = ""
'BILLTYPE = ""
'BILLNAME = ""
'BILLADDR = ""
'BILLHEAD = ""
'billamount = ""
'
'
'BILLACTYPE = "DUETO REC"
'BILLACNO = TXTACNO.Text
'BILLTYPE = ""
'BILLNAME = TXTNAME.Text
'BILLADDR = txtarea.Text
'BILLHEAD = "DUETO RECEIPT"
'billamount = Val(TXTREC.Text)
''Call AMTINWORDS.amtcal
'Call MDLBILL.BILLGEN

Private Sub Command2_Click()
On Error Resume Next
Call Command1_Click
With FRMDUETOEXTRA
.TXTNAME.Text = TXTNAME.Text
.TXTACNO = TXTACNO.Text
.txtoldbal.Text = TXTTTOTAL.Text
.TXTINT.Text = TXTINT.Text
.TXTDATE.Text = Format(Date, "DD-MMM-YY")
End With
FRMDUETOEXTRA.Show 1
End Sub

Private Sub Command1_Click()
On Error Resume Next

Dim rr As rdoResultset
Dim A, B, C, D, e
Dim k, l, m, N
Dim act
Dim ADT As Date
Dim TDT As Date
Dim oldi As rdoResultset
Dim X, Y, Z
Dim uu As rdoResultset
Set uu = RCC.OpenResultset("select max(slno) as sl from duetorec where acno=" & Val(TXTACNO.Text) & " ")
Set rr = RCC.OpenResultset("SELECT * FROM DUETOREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND slno=" & uu("sl") & "")
'Set oldi = RCC.OpenResultset("select sum(BALINT) as intbal,sum(intpaid) as intpaid from duetorec where acno=" & Val(TXTACNO.Text) & "")
'k = Val(oldi("intbal")) - Val(oldi("intpaid"))

act = rr("ACTAMT")
ADT = Format(rr("REPDT"), "DD-MMM-YY")
TDT = TXTDATE.Text
D = DateDiff("D", ADT, TDT)
X = 12
Y = 30
Z = 100
A = X * Y * Z
B = 12 * Val(TXTINT.Text)
C = B / A
e = Val(act) * C * D
TXTTDAYS.Text = D
TXTTNEWINT.Text = Round(e)
TXTTAMT.Text = act
TXTTOLDINT.Text = Val(rr("balint"))
TXTTFROMDT.Text = Format(ADT, "DD-MMM-YY")
TXTTTODT.Text = Format(TDT, "DD-MMM-YY")
TXTTTOTINT.Text = Round(Val(TXTTOLDINT.Text) + Val(TXTTNEWINT.Text))
TXTTTOTAL.Text = Round(Val(TXTTAMT.Text) + Val(TXTTTOTINT.Text))
Command2.SetFocus
'
'TXTREC.Enabled = True
'TXTREC.SetFocus
End Sub

Private Sub Command3_Click()
FRMSER.TXTTYPE.Caption = "DUETO"
FRMSER.Show

End Sub

Private Sub Command4_Click()
Dim A As String
A = TXTTYPE.Text + " - " + TXTACNO.Text + " - DUETO INT PAID"

Me.MousePointer = 11
'frmmis.CBOCODE.Text = "INT PAID"
''frmmis.txtbillno.Text = Val(TXTACNO.Text)
'frmmis.TXTTYPE.Text = TXTTYPE.Text
'frmmis.txtlno.Text = TXTNAME.Text
'frmmis.txtpar.Text = A
'frmmis.Show
'frmmis.TXTAMT.SetFocus

Me.MousePointer = 1

End Sub

Private Sub Command5_Click()
'On Error Resume Next

Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT * FROM DUEMASTER WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & TXTTYPE.Text & "'")
With FRMDUETONEW
.TXTACNO.Text = rr("ACNO")
.TXTDATE.Text = Format(rr("DAT"), "DD-MMM-YY")
.CBOTYPE.Text = rr("TYPE")
.TXTNAME.Text = rr("NAME")
.TXTADDR.Text = rr("ADDR")
.TXTDET.Text = rr("DET")
.cboarea.Text = rr("AREA")
.TXTAMT.Text = rr("AMT")
'TXTINT.Text = RR("INT")
.TXTSLNO.Text = rr("SLNO")


.CMDOK.Enabled = False
.Command1.Enabled = True
.Command2.Enabled = True
.TXTAMT.Enabled = False
.TXTINT.Enabled = False
.TXTDATE.Enabled = False
End With
FRMDUETONEW.Show
End Sub





Private Sub Command6_Click()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim A, B, C, D, e
'Dim rr1 As rdoResultset
Dim RR2 As rdoResultset

Set rr = RCC.OpenResultset("select * from duemaster where acno=" & Val(TXTACNO.Text) & " and type='DUETO'")

Set RR1 = RCC.OpenResultset("SELECT SUM(REC) AS REC,SUM(PAY) AS PAY,SUM(INTPAID) AS INTPAID,SUM(BALINT) AS INT FROM DUETOREC WHERE ACNO=" & Val(TXTACNO.Text) & "")
A = RR1("REC")
B = RR1("PAY")
C = RR1("INTPAID")
D = RR1("INT")
e = B - A
f = D - C
Set RR1 = RCC.OpenResultset("SELECT max(actdt) as dt FROM DUETOREC WHERE ACNO=" & Val(TXTACNO.Text) & "")
Set RR2 = RCC.OpenResultset("select * from duetorec where actdt='" & Format(RR1("dt"), "dd-mmm-yy") & "'  and acno=" & TXTACNO.Text & "")
f = RR2("balint")

CMD.CommandText = "SELECT * FROM DUETOREC WHERE ACNO='" & TXTACNO.Text & "' ORDER BY SLNO"
Set REPDUETOST.DataSource = CMD.Execute
REPDUETOST.Sections(2).Controls("ACNO").Caption = TXTACNO.Text
REPDUETOST.Sections(2).Controls("NAME").Caption = TXTNAME.Text
REPDUETOST.Sections(2).Controls("FROMDT").Caption = TXTTFROMDT.Text
REPDUETOST.Sections(2).Controls("TODT").Caption = TXTTTODT.Text
REPDUETOST.Sections(2).Controls("ADDR").Caption = rr("ADDR")
REPDUETOST.Sections(5).Controls("ACTBAL").Caption = e
REPDUETOST.Sections(5).Controls("INTBAL").Caption = f

REPDUETOST.Sections(2).Controls("crtype").Caption = "DUETO REPORT"

REPDUETOST.Show

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
TXTDATE.Text = Format(Date, "DD-MMM-YY")
Call CALLGRID
CMDOK.Enabled = False
'Command2.Enabled = False

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next

Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO FROM DUETOREC WHERE TYPE='DUETO' AND STS='T' AND CSTS='C' AND BAL=0")
Do
Set RR1 = RCC.OpenResultset("UPDATE DUEMASTER SET STS='F' WHERE ACNO=" & rr("ACNO") & " AND TYPE='DUETO'")
Set RR2 = RCC.OpenResultset("UPDATE DUETOREC SET STS='F' WHERE TYPE='DUETO' AND ACNO=" & rr("ACNO") & "")
rr.MoveNext
Loop Until rr.EOF

End Sub



Private Sub txtacno_LostFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from duemaster where acno=" & Val(TXTACNO.Text) & " and type='DUETO'")
TXTNAME.Text = rr("NAME")
TXTTYPE.Text = rr("TYPE")
TXTAREA.Text = rr("AREA")
TXTAMT.Text = rr("AMT")
TXTINT.Text = rr("INT")
TXTDET.Text = rr("DET")
CALLGRID
'Command2.Enabled = False
CMDOK.Enabled = False
'TXTREC.Enabled = False

End Sub

Private Sub CALLGRID()
On Error Resume Next
Dim str As String
Call MDL.rdoconn
CMD.CommandText = "SELECT ACTDT,PRINCIPLE,PAY,TOTAL,REC,REPDT,DAYS,INTPAID,BALINT,BAL,DET FROM DUETOREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='DUETO'   ORDER BY SLNO"
Set DUEGRID.DataSource = CMD.Execute
DUEGRID.Refresh
'str = "SELECT ACTDT,PRINCIPLE,PAY,TOTAL,REC,REPDT,DAYS,INTPAID,BALINT,BAL,DET FROM DUETOREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='DUETO'   ORDER BY SLNO"
'ADD.RecordSource = str
'   ADD.Refresh
'
'    DUEGRID.Refresh
End Sub



Private Sub TXTINTAMT_LostFocus()
If TXTINTAMT.Text = "" Then
TXTINTAMT.Text = 0
End If

End Sub

Private Sub TXTREC_LostFocus()
If Val(TXTREC.Text) > 0 Then
If Val(TXTTTOTAL.Text) >= Val(TXTREC.Text) Then
CMDOK.Enabled = True
CMDOK.SetFocus
Else
MsgBox "PLEASE CHECK THE AMOUNT !!"
CMDOK.Enabled = False
TXTREC.Text = ""
TXTREC.SetFocus

End If
End If
End Sub



