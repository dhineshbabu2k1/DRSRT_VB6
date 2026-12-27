VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMCHANGEWF 
   BackColor       =   &H00E0E0E0&
   Caption         =   "CHANGE"
   ClientHeight    =   8130
   ClientLeft      =   135
   ClientTop       =   420
   ClientWidth     =   9795
   LinkTopic       =   "Form2"
   ScaleHeight     =   8130
   ScaleWidth      =   9795
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      Height          =   2175
      Left            =   4800
      TabIndex        =   22
      Top             =   3840
      Width           =   4935
      Begin VB.TextBox txtnetamt 
         BackColor       =   &H00FFFFFF&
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
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   9
         Text            =   " "
         Top             =   480
         Width           =   2295
      End
      Begin VB.TextBox txtpamt 
         BackColor       =   &H00FFFFFF&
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
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   10
         Text            =   " "
         Top             =   1200
         Width           =   2295
      End
      Begin VB.TextBox TXTM 
         BackColor       =   &H00FFFFFF&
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
         Left            =   2400
         TabIndex        =   7
         Text            =   "1"
         Top             =   2160
         Visible         =   0   'False
         Width           =   735
      End
      Begin MSMask.MaskEdBox txtdate 
         Height          =   375
         Left            =   2400
         TabIndex        =   8
         Top             =   2640
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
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
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "First Due Date :"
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
         Left            =   360
         TabIndex        =   26
         Top             =   2640
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Net  Amount :"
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
         Left            =   600
         TabIndex        =   25
         Top             =   480
         Width           =   1665
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Present Amount :"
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
         Left            =   120
         TabIndex        =   24
         Top             =   1200
         Width           =   2100
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Month:"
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
         TabIndex        =   23
         Top             =   2160
         Visible         =   0   'False
         Width           =   840
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Height          =   3375
      Left            =   4800
      TabIndex        =   15
      Top             =   240
      Width           =   5055
      Begin VB.TextBox txtacno 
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   0
         Text            =   " "
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox txttype 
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
         Left            =   3120
         Locked          =   -1  'True
         TabIndex        =   1
         Text            =   " "
         Top             =   240
         Width           =   1575
      End
      Begin MSMask.MaskEdBox txtamt 
         Height          =   375
         Left            =   1800
         TabIndex        =   4
         Top             =   1320
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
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
      Begin MSMask.MaskEdBox txtfrom 
         Height          =   375
         Left            =   1800
         TabIndex        =   2
         Top             =   840
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtto 
         Height          =   375
         Left            =   3600
         TabIndex        =   3
         Top             =   840
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   3
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "###"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtsingleno 
         Height          =   375
         Left            =   1800
         TabIndex        =   5
         Top             =   2040
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   3
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "###"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtsingleamt 
         Height          =   375
         Left            =   1800
         TabIndex        =   6
         Top             =   2520
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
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
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "First/Last No:"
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
         Left            =   120
         TabIndex        =   27
         Top             =   2040
         Width           =   1635
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amount:"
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
         TabIndex        =   21
         Top             =   2520
         Width           =   1020
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SLNO FROM:"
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
         Left            =   120
         TabIndex        =   20
         Top             =   840
         Width           =   1635
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "To:"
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
         Left            =   3000
         TabIndex        =   19
         Top             =   840
         Width           =   390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amount:"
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
         TabIndex        =   18
         Top             =   1320
         Width           =   1020
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AC NO:"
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
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   900
      End
      Begin VB.Label Label7 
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
         Left            =   2280
         TabIndex        =   16
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.TextBox Text1 
      Height          =   735
      Left            =   5040
      TabIndex        =   14
      Text            =   " "
      Top             =   7080
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Close"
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
      Left            =   8400
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   6840
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   840
      Top             =   3480
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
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
      RecordSource    =   "INTEREST"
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
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FRMCHANGEWF.frx":0000
      Height          =   7815
      Left            =   120
      TabIndex        =   13
      Top             =   120
      Width           =   4455
      _ExtentX        =   7858
      _ExtentY        =   13785
      _Version        =   393216
      BackColor       =   14737632
      HeadLines       =   1
      RowHeight       =   19
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   24
      BeginProperty Column00 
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
      BeginProperty Column03 
         DataField       =   "AMT"
         Caption         =   "AMT"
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
         DataField       =   "DUEDT"
         Caption         =   "DUEDT"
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
      BeginProperty Column05 
         DataField       =   "REPAMT"
         Caption         =   "REPAMT"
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
         DataField       =   "REPDT"
         Caption         =   "REPDT"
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
      BeginProperty Column08 
         DataField       =   "LATEFINE"
         Caption         =   "LATEFINE"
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
      BeginProperty Column10 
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
      BeginProperty Column11 
         DataField       =   "OLDINT"
         Caption         =   "OLDINT"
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
         DataField       =   "OLDBAL"
         Caption         =   "OLDBAL"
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
         DataField       =   "SYSOLDINT"
         Caption         =   "SYSOLDINT"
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
         DataField       =   "SYSOLDBAL"
         Caption         =   "SYSOLDBAL"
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
         DataField       =   "BALSTS"
         Caption         =   "BALSTS"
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
         DataField       =   "OLDFINE"
         Caption         =   "OLDFINE"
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
         DataField       =   "OLDDAYS"
         Caption         =   "OLDDAYS"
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
         DataField       =   "OLDTOT"
         Caption         =   "OLDTOT"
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
      BeginProperty Column19 
         DataField       =   "OLDDT"
         Caption         =   "OLDDT"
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
      BeginProperty Column20 
         DataField       =   "INTPAY"
         Caption         =   "INTPAY"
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
      BeginProperty Column21 
         DataField       =   "INTREPDT"
         Caption         =   "INTREPDT"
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
      BeginProperty Column22 
         DataField       =   "INTBALSTS"
         Caption         =   "INTBALSTS"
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
      BeginProperty Column23 
         DataField       =   "INTSTS"
         Caption         =   "INTSTS"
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
            ColumnWidth     =   615.118
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   840.189
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   -1  'True
            ColumnWidth     =   764.787
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column05 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column06 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column07 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column08 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column09 
            Object.Visible         =   0   'False
            ColumnWidth     =   464.882
         EndProperty
         BeginProperty Column10 
            Object.Visible         =   0   'False
            ColumnWidth     =   840.189
         EndProperty
         BeginProperty Column11 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column12 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column13 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column14 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column15 
            Object.Visible         =   0   'False
            ColumnWidth     =   629.858
         EndProperty
         BeginProperty Column16 
            Object.Visible         =   0   'False
            ColumnWidth     =   1289.764
         EndProperty
         BeginProperty Column17 
            Object.Visible         =   0   'False
            ColumnWidth     =   840.189
         EndProperty
         BeginProperty Column18 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column19 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column20 
            Object.Visible         =   0   'False
            ColumnWidth     =   1289.764
         EndProperty
         BeginProperty Column21 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column22 
            Object.Visible         =   0   'False
            ColumnWidth     =   900.284
         EndProperty
         BeginProperty Column23 
            Object.Visible         =   0   'False
            ColumnWidth     =   599.811
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Ok"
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
      Left            =   6360
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   6840
      Width           =   1095
   End
End
Attribute VB_Name = "FRMCHANGEWF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'DIM RE AS  rdoEnvironment
'Dim RCC As rdoConnection

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub cmdok_Click()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim MC As rdoResultset
Dim STR As String
Dim D As Date
Dim A
Dim DT As rdoResultset
Dim upd As rdoResultset
Dim MD
Dim da
Dim YEARR
Dim mon
Dim i
If Val(txtnetamt.Text) = Val(txtpamt.Text) Then
If Val(TXTAMT.Text) > 0 Then
For i = Val(txtfrom.Text) To Val(txtto.Text)
Set rr = RCC.OpenResultset("update interest set REPAMT=0, amt=" & Val(TXTAMT.Text) & ",bal=" & Val(TXTAMT.Text) & " where slno=" & Val(i) & " and type='" & TXTTYPE.Text & "' and acno=" & TXTACNO.Text)
Next i
End If
If Val(txtsingleamt.Text) > 0 Then
Set RR1 = RCC.OpenResultset("update interest set REPAMT=0, amt=" & Val(txtsingleamt.Text) & ",bal=" & Val(txtsingleamt.Text) & " where slno=" & Val(txtsingleno.Text) & " and type='" & TXTTYPE.Text & "' and acno=" & TXTACNO.Text)

End If
A = Val(TXTM.Text)
'If TXTDATE.Text <> "" Then
'D = TXTDATE.Text
MD = txtdate.Text

Set DT = RCC.OpenResultset("select * from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " order by slno", rdOpenDynamic)
DT.MoveFirst
'If DAY(mD) < 29 Then
'Do
'Set upd = RCC.OpenResultset("update interest set duedt='" & mD & "' WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & DT("SLNO") )
'
'D = Format(m, "dd-mmm-yy")
'If Month(mD) = 2 Then
'        If Year(mD) = 2004 Or Year(mD) = 2008 Or Year(mD) = 2012 Or Year(mD) = 2016 Or Year(mD) = 2020 Or Year(mD) = 2024 Or Year(mD) = 2028 Then
'        MD = Format(D + 29 * A, "dd-mmm-yy")
'        Else
'        MD = Format(D + 28 * A, "Dd-mmm-yy")
'        End If
'
'
'ElseIf Month(mD) = 1 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 3 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 4 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 5 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 6 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 7 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 8 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 9 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 10 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 11 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 12 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'End If
'
'DT.MoveNext
'Loop Until DT.EOF
'End If
'End If
'
'
'
'If TXTDATE.Text <> "" Then
'D = TXTDATE.Text
'MD = TXTDATE.Text
'Set DT = RCC.OpenResultset("select * from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " order by slno", rdOpenDynamic)
'DT.MoveFirst
'If DAY(mD) = 29 Then
'Do
'Set upd = RCC.OpenResultset("update interest set duedt='" & mD & "' WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & DT("SLNO") )
'
'D = Format(m, "dd-mmm-yy")
'If Month(mD) = 2 Then
'        If Year(mD) = 2004 Or Year(mD) = 2008 Or Year(mD) = 2012 Or Year(mD) = 2016 Or Year(mD) = 2020 Or Year(mD) = 2024 Or Year(mD) = 2028 Then
'        MD = Format(D + 30 * A, "dd-mmm-yy")
'        Else
'        MD = Format(D + 29 * A, "Dd-mmm-yy")
'        End If
'
'
'ElseIf Month(mD) = 1 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 3 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 4 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 5 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 6 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 7 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 8 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 9 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 10 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 11 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 12 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'End If
'
'DT.MoveNext
'Loop Until DT.EOF
'End If
'End If
'
'
'If TXTDATE.Text <> "" Then
'D = TXTDATE.Text
'MD = TXTDATE.Text
'Set DT = RCC.OpenResultset("select * from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " order by slno", rdOpenDynamic)
'DT.MoveFirst
'
'If DAY(mD) = 30 Then
'Do
'Set upd = RCC.OpenResultset("update interest set duedt='" & mD & "' WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & DT("SLNO") )
'
'D = Format(m, "dd-mmm-yy")
'If Month(mD) = 2 Then
'        If Year(mD) = 2004 Or Year(mD) = 2008 Or Year(mD) = 2012 Or Year(mD) = 2016 Or Year(mD) = 2020 Or Year(mD) = 2024 Or Year(mD) = 2028 Then
'        MD = Format(D + 31 * A, "dd-mmm-yy")
'        Else
'        MD = Format(D + 30 * A, "Dd-mmm-yy")
'        End If
'
'
'ElseIf Month(mD) = 1 Then
'MD = Format(D + 29 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 3 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 4 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 5 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 6 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 7 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 8 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 9 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 10 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 11 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 12 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'End If
'
'DT.MoveNext
'Loop Until DT.EOF
'End If
'End If
'
'If TXTDATE.Text <> "" Then
'D = TXTDATE.Text
'MD = TXTDATE.Text
'Set DT = RCC.OpenResultset("select * from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " order by slno", rdOpenDynamic)
'DT.MoveFirst
'
'If DAY(mD) = 31 Then
'Do
'Set upd = RCC.OpenResultset("update interest set duedt='" & mD & "' WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & DT("SLNO") )
'
'D = Format(m, "dd-mmm-yy")
'If Month(mD) = 2 Then
''MD = Format(d + 31, "dd-mmm-yy")
'    If Year(mD) = 2004 Or Year(mD) = 2008 Or Year(mD) = 2012 Or Year(mD) = 2016 Or Year(mD) = 2020 Or Year(mD) = 2024 Or Year(mD) = 2028 Then
'    MD = Format(D + 32 * A, "dd-mmm-yy")
'    Else
'    MD = Format(D + 31 * A, "Dd-mmm-yy")
'    End If
'
'ElseIf Month(mD) = 1 Then
'MD = Format(D + 28 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 3 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 4 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 5 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 6 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 7 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 8 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 9 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 10 Then
'MD = Format(D + 30 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 11 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'ElseIf Month(mD) = 12 Then
'MD = Format(D + 31 * A, "dd-mmm-yy")
'End If
'
'DT.MoveNext
'Loop Until DT.EOF
'End If
'End If

'Set MC = RCC.OpenResultset("UPDATE NEWENTRY SET MONCOL=" & Val(txtamt.Text) & " WHERE TYPE='" & txttype.Text & "' AND ACNO=" & txtacno.Text )

STR = "select * from interest where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "' order by slno"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh

txtdate.Text = "__-___-__"
txtfrom.Text = "__"
txtto.Text = "__"
txtsingleno.Text = "____"
txtsingleamt.Text = "____"
'Else
'MsgBox "Wrong entry !!"
'txtfrom.SetFocus
End If



End Sub

Private Sub Form_Load()
Dim STR As String

Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim NET As rdoResultset

Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=SAI_BABA")

TXTACNO.Text = FRMWF.TXTACNO.Text
TXTTYPE.Text = FRMWF.TXTTYPE.Text
Set rr = RCC.OpenResultset("select * from newentry where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
TXTACNO.Text = rr("acno")
TXTTYPE.Text = rr("type")
txtnetamt.Text = rr("bal")

Set RR1 = RCC.OpenResultset("select * from interest where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "' and slno=1")
txtdate.Text = Format(RR1("duedt"), "dd-mmm-yy")


STR = "select * from interest where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "' order by slno"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh
cmdok.Enabled = False

End Sub





Private Sub Form_Unload(Cancel As Integer)
If Val(Text1.Text) > 0 Then
formcoin.txtmainamt.Text = Val(Text1.Text)
formcoin.Text1.Text = Val(Text1.Text)
formcoin.TXTNAME.Text = "frmrat"
formcoin.TXTACNO.Text = TXTACNO.Text
formcoin.TXTTYPE.Text = TXTTYPE.Text
formcoin.txtpar.Text = TXTTYPE.Text & "NEW A/C"
formcoin.RP.Caption = "Payment"
formcoin.Show
End If
End Sub

Private Sub TXTAMT_LostFocus()
Dim i
Dim DIF
DIF = 1 + (Val(txtto.Text) - Val(txtfrom.Text))
i = Val(TXTAMT.Text) * DIF
txtsingleamt.Text = Val(txtnetamt.Text) - (i)
End Sub

Private Sub txtfrom_GotFocus()
cmdok.Enabled = False

End Sub

Private Sub TXTM_LostFocus()
If TXTM.Text = 0 Or TXTM.Text = "" Then
MsgBox "You must enter month !!"
TXTM.SetFocus
End If

End Sub

Private Sub txtsingleamt_Change()
Dim i, J, k, l, M
i = Val(txtfrom.Text)
J = Val(txtto.Text)
k = (J - i) + 1
l = k * Val(TXTAMT.Text)
M = Val(txtsingleamt.Text) + l
txtpamt.Text = M
End Sub

Private Sub txtsingleamt_LostFocus()
If Val(txtnetamt.Text) = Val(txtpamt.Text) Then
cmdok.Enabled = True
End If


End Sub
