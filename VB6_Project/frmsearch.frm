VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmsearch 
   BackColor       =   &H00C0FFC0&
   Caption         =   "DF/MF/WF SEARCHING"
   ClientHeight    =   9360
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   17025
   LinkTopic       =   "Form1"
   ScaleHeight     =   9360
   ScaleWidth      =   17025
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.ComboBox TXTSTS 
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
      Height          =   420
      ItemData        =   "frmsearch.frx":0000
      Left            =   11160
      List            =   "frmsearch.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   17
      Top             =   1560
      Width           =   1455
   End
   Begin VB.ComboBox TXTPH 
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
      Height          =   420
      ItemData        =   "frmsearch.frx":002B
      Left            =   1920
      List            =   "frmsearch.frx":002D
      TabIndex        =   14
      Top             =   1560
      Width           =   3135
   End
   Begin VB.ComboBox TXTREGNO 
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
      Height          =   420
      ItemData        =   "frmsearch.frx":002F
      Left            =   6600
      List            =   "frmsearch.frx":0031
      TabIndex        =   13
      Top             =   1560
      Width           =   3135
   End
   Begin VB.ComboBox TXTTYPE 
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
      Height          =   420
      ItemData        =   "frmsearch.frx":0033
      Left            =   1920
      List            =   "frmsearch.frx":0046
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1080
      Width           =   1455
   End
   Begin VB.ComboBox TXTROU 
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
      Height          =   420
      ItemData        =   "frmsearch.frx":0060
      Left            =   1920
      List            =   "frmsearch.frx":0062
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   600
      Width           =   3135
   End
   Begin VB.ComboBox TXTAREA 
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
      Height          =   420
      ItemData        =   "frmsearch.frx":0064
      Left            =   6600
      List            =   "frmsearch.frx":0066
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   600
      Width           =   3135
   End
   Begin VB.CommandButton cmdpend 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Pending"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   11880
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   840
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox TXTNAME 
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
      Height          =   420
      Left            =   5040
      TabIndex        =   3
      Top             =   1080
      Width           =   4695
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   13560
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   840
      Width           =   1575
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   10200
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   840
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   840
      Top             =   5040
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
      RecordSource    =   "NEWENTRY"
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
      Bindings        =   "frmsearch.frx":0068
      Height          =   6495
      Left            =   120
      TabIndex        =   7
      Top             =   2040
      Width           =   15615
      _ExtentX        =   27543
      _ExtentY        =   11456
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777215
      ForeColor       =   -2147483641
      HeadLines       =   1
      RowHeight       =   24
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   37
      BeginProperty Column00 
         DataField       =   "DAT"
         Caption         =   "Date"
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
      BeginProperty Column02 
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
      BeginProperty Column03 
         DataField       =   "HNAME"
         Caption         =   "Hirer Name"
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
         DataField       =   "GSO"
         Caption         =   "GSO"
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
         DataField       =   "HAREA"
         Caption         =   "Area"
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
         DataField       =   "GPIN"
         Caption         =   "GPIN"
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
         DataField       =   "GPH"
         Caption         =   "GPH"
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
         DataField       =   "ACTAMT"
         Caption         =   "Amount"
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
         DataField       =   "INT"
         Caption         =   "Interest"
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
         DataField       =   "MONTH"
         Caption         =   "Months"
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
         DataField       =   "LATE"
         Caption         =   "Fine"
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
         DataField       =   "MONCOL"
         Caption         =   "Monthly Inst."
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
      BeginProperty Column14 
         DataField       =   "PHOTO"
         Caption         =   "PHOTO"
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
         DataField       =   "MAMT"
         Caption         =   "Maturity Amt"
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
         DataField       =   "NETINT"
         Caption         =   "Net Interest"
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
         DataField       =   "HSO"
         Caption         =   "S/ O"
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
         DataField       =   "HPH"
         Caption         =   "Phone No"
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
         DataField       =   "HPIN"
         Caption         =   "HPIN"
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
         DataField       =   "GNAME"
         Caption         =   "Gua. Name"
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
         DataField       =   "NEW"
         Caption         =   "NEW"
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
         DataField       =   "MODEL"
         Caption         =   "MODEL"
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
         DataField       =   "CHASIS"
         Caption         =   "CHASIS"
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
      BeginProperty Column24 
         DataField       =   "ENG"
         Caption         =   "ENG"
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
      BeginProperty Column25 
         DataField       =   "MAKE"
         Caption         =   "MAKE"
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
      BeginProperty Column26 
         DataField       =   "REG"
         Caption         =   "REG"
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
      BeginProperty Column27 
         DataField       =   "VEH"
         Caption         =   "VEH"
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
      BeginProperty Column28 
         DataField       =   "POL"
         Caption         =   "POL"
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
      BeginProperty Column29 
         DataField       =   "VAL"
         Caption         =   "VAL"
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
      BeginProperty Column30 
         DataField       =   "INS"
         Caption         =   "INS"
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
      BeginProperty Column31 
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
      BeginProperty Column32 
         DataField       =   "BRANCH"
         Caption         =   "BRANCH"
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
      BeginProperty Column33 
         DataField       =   "REGCHARGE"
         Caption         =   "Reg. Charges"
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
      BeginProperty Column34 
         DataField       =   "HADDR"
         Caption         =   "Address"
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
      BeginProperty Column35 
         DataField       =   "GADDR"
         Caption         =   "GADDR"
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
      BeginProperty Column36 
         DataField       =   "BAL"
         Caption         =   "Balance"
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
            ColumnWidth     =   1860.095
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   675.213
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   854.929
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1904.882
         EndProperty
         BeginProperty Column04 
            Object.Visible         =   0   'False
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1665.071
         EndProperty
         BeginProperty Column06 
            Object.Visible         =   0   'False
            ColumnWidth     =   1574.929
         EndProperty
         BeginProperty Column07 
            Object.Visible         =   0   'False
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   945.071
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   689.953
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   599.811
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   420.095
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   764.787
         EndProperty
         BeginProperty Column13 
            Object.Visible         =   0   'False
            ColumnWidth     =   734.74
         EndProperty
         BeginProperty Column14 
            Object.Visible         =   0   'False
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   1154.835
         EndProperty
         BeginProperty Column16 
            ColumnWidth     =   14.74
         EndProperty
         BeginProperty Column17 
            ColumnWidth     =   1635.024
         EndProperty
         BeginProperty Column18 
            ColumnWidth     =   975.118
         EndProperty
         BeginProperty Column19 
            Object.Visible         =   0   'False
            ColumnWidth     =   1574.929
         EndProperty
         BeginProperty Column20 
            ColumnWidth     =   1769.953
         EndProperty
         BeginProperty Column21 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column22 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column23 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column24 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column25 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column26 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column27 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column28 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column29 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column30 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column31 
            ColumnWidth     =   2294.929
         EndProperty
         BeginProperty Column32 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column33 
            ColumnWidth     =   1814.74
         EndProperty
         BeginProperty Column34 
            ColumnWidth     =   1665.071
         EndProperty
         BeginProperty Column35 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column36 
            ColumnWidth     =   2294.929
         EndProperty
      EndProperty
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "STATUS :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   9960
      TabIndex        =   18
      Top             =   1560
      Width           =   1200
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "MOBILE :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   720
      TabIndex        =   16
      Top             =   1560
      Width           =   1170
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "REG NO. :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5280
      TabIndex        =   15
      Top             =   1560
      Width           =   1275
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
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
      Height          =   300
      Left            =   720
      TabIndex        =   12
      Top             =   1080
      Width           =   840
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ROUTE :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   720
      TabIndex        =   11
      Top             =   600
      Width           =   1080
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "AREA :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5400
      TabIndex        =   10
      Top             =   600
      Width           =   900
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "NAME :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   3960
      TabIndex        =   9
      Top             =   1080
      Width           =   915
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      BackStyle       =   0  'Transparent
      Caption         =   "SAI GROUP FINANCE - ALL SEARCHING"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   855
      Index           =   0
      Left            =   -240
      TabIndex        =   8
      Top             =   0
      Width           =   12015
   End
End
Attribute VB_Name = "frmsearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
'Dim RCC As rdoConnection

Private Sub cmdexit_Click()
'de.cn.close
Unload Me
'Call MDL.ena

main.Show
End Sub

Private Sub cmdok_Click()
Dim CMD As String

CMD = "select * from newentry where HNAME like '" & TXTAREA.Text & "%' and TYPE='" & TXTTYPE.Text & "' AND (BAL=0 OR STS='F')"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End Sub


Private Sub Command1_Click()
Unload Me
main.Show
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
Dim CMD As String
CMD = "select * from newentry where hname like '" & TXTAREA.Text & "%' and TYPE='" & TXTTYPE.Text & "' "
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End Sub

Private Sub Command2_Click()
On Error Resume Next
CMD.CommandText = "sELECT * FROM NEWENTRY WHERE TYPE='" & TXTTYPE.Text & "'  ORDER BY ACNO "
Set REPDF.DataSource = CMD.Execute
REPDF.Show


End Sub

Private Sub DataGrid1_DblClick()
On Error Resume Next
If DataGrid1.Columns("TYPE").Text = "MF" Then
frmsaiMF.TXTACNO.Text = DataGrid1.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
frmsaiMF.Show
ElseIf DataGrid1.Columns("TYPE").Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DataGrid1.Columns("ACNO").Text
'frmSGFrec.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
frmsgfrec.Show
ElseIf DataGrid1.Columns("TYPE").Text = "DF" Then
frmsai.TXTACNO.Text = DataGrid1.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
frmsai.Show
ElseIf DataGrid1.Columns("TYPE").Text = "WF" Then
FRMWFREP.TXTACNO.Text = DataGrid1.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
FRMWFREP.Show
End If
Unload Me

End Sub

Private Sub Form_Load()
'Dim rr As rdoResultset
Dim CMD As String
'Dim RR1 As rdoResultset
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
'Call txtROUGotFocus
'Call txtarea_GotFocus
'cmdok.Enabled = False
CMD = "select * from newentry where hNAME=''"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
TXTTYPE.Text = "ALL"
TXTSTS.Text = "ALL"
txtregGotFocus
txthphGotFocus
End Sub
Private Sub txtregGotFocus()
On Error Resume Next
Dim rr As rdoResultset
'Set rr = RCC.OpenResultset("SELECT DISTINCT reg FROM NEWENTRY WHERE (BAL=0 OR STS='F') order by reg")
Set rr = RCC.OpenResultset("SELECT DISTINCT reg FROM NEWENTRY order by reg")
TXTREGNO.CLEAR
Do
TXTREGNO.AddItem rr("reg")
rr.MoveNext
Loop Until rr.EOF
End Sub
Private Sub txthphGotFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT hph FROM NEWENTRY order by hph")
TXTPH.CLEAR
Do
TXTPH.AddItem rr("hph")
rr.MoveNext
Loop Until rr.EOF
End Sub

Private Sub TXTPH_KeyUp(KeyCode As Integer, Shift As Integer)
Sear
End Sub

Private Sub TXTREGNO_Change()
Sear
End Sub

Private Sub TXTREGNO_Click()
Sear
End Sub

Private Sub TXTREGNO_KeyUp(KeyCode As Integer, Shift As Integer)
Sear
End Sub

Private Sub txtROU_GotFocus()
On Error Resume Next
Dim rr As rdoResultset
'Call MDL.rdoconn
Set rr = RCC.OpenResultset("SELECT DISTINCT HROOT FROM NEWENTRY WHERE TYPE='" & TXTTYPE.Text & "'  order by HROOT")
TXTROU.CLEAR
Do
TXTROU.AddItem rr("HROOT")
rr.MoveNext
Loop Until rr.EOF


End Sub
Private Sub txtarea_GotFocus()
On Error Resume Next
Dim rr As rdoResultset
'Call MDL.rdoconn
Set rr = RCC.OpenResultset("SELECT DISTINCT HAREA FROM NEWENTRY WHERE HROOT='" & TXTROU.Text & "' order by harea")
TXTAREA.CLEAR
Do
TXTAREA.AddItem rr("HAREA")
rr.MoveNext
Loop Until rr.EOF


End Sub

Private Sub TXTNAME_KeyUp(KeyCode As Integer, Shift As Integer)
'On Error Resume Next
'
'Dim CMD As String
'If TXTROU.Text <> "" And TXTAREA.Text <> "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND HAREA='" & TXTAREA.Text & "' AND HROOT='" & TXTROU.Text & "' AND TYPE='" & TXTTYPE.Text & "' AND (BAL=0 OR STS='F') order by hNAME"
'ElseIf TXTROU.Text = "" And TXTAREA.Text <> "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND HAREA='" & TXTAREA.Text & "' AND TYPE='" & TXTTYPE.Text & "' AND (BAL=0 OR STS='F') order by hNAME"
'ElseIf TXTROU.Text <> "" And TXTAREA.Text = "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND HROOT='" & TXTROU.Text & "' AND TYPE='" & TXTTYPE.Text & "' AND (BAL=0 OR STS='F') order by hNAME"
'ElseIf TXTROU.Text = "" And TXTAREA.Text = "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND TYPE='" & TXTTYPE.Text & "' AND (BAL=0 OR STS='F') order by hNAME"
'End If
'
'Adodc1.RecordSource = CMD
'Adodc1.Refresh
'DataGrid1.Refresh
Sear
End Sub



Private Sub Sear()
On Local Error Resume Next

Dim CMD As String

CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%' OR HNAME ='" & TXTNAME

If Trim(TXTTYPE) <> "ALL" Then CMD = CMD & "') AND (TYPE='" & TXTTYPE
If Trim(TXTSTS) <> "ALL" Then CMD = CMD & "') AND (STS='" & Right(TXTSTS, 1)

If Trim(TXTROU) <> "" Then CMD = CMD & "') AND (HROOT='" & TXTROU
If Trim(TXTAREA) <> "" Then CMD = CMD & "') AND (HAREA='" & TXTAREA
If Trim(TXTPH) <> "" Then CMD = CMD & "') AND (hph LIKE '" & TXTPH & "%"
'If Label5 <> "DF" Then
If Trim(TXTREGNO) <> "" Then CMD = CMD & "') AND (reg LIKE '" & TXTREGNO & "%' or reg LIKE '" & StrConv(TXTREGNO, vbProperCase) & "%' OR reg LIKE '" & LCase(TXTREGNO) & "%' OR reg LIKE '" & UCase(TXTREGNO) & "%"
'End If
'If TXTROU.Text <> "" And TXTAREA.Text <> "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND HAREA='" & TXTAREA.Text & "' AND HROOT='" & TXTROU.Text & "' AND type='" & Label5 & "' AND BAL>0 order by hNAME"
'ElseIf TXTROU.Text = "" And TXTAREA.Text <> "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND HAREA='" & TXTAREA.Text & "' AND type='" & Label5 & "' AND BAL>0 order by hNAME"
'ElseIf TXTROU.Text <> "" And TXTAREA.Text = "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND HROOT='" & TXTROU.Text & "' AND type='" & Label5 & "' AND BAL>0 order by hNAME"
'ElseIf TXTROU.Text = "" And TXTAREA.Text = "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND type='" & Label5 & "' AND BAL>0 order by hNAME"
'End If

CMD = CMD & "')  order by hNAME"
'Debug.Print CMD
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End Sub

Private Sub TXTSTS_Change()
Sear
End Sub

Private Sub TXTSTS_Click()
Sear
End Sub

Private Sub TXTTYPE_Change()
Sear
End Sub

Private Sub TXTTYPE_LostFocus()
Label7.Visible = True
TXTREGNO.Visible = True
If TXTTYPE = "DF" Then
Label7.Visible = False
TXTREGNO.Visible = False
TXTREGNO = ""
End If
End Sub
