VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmsearchDF 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   Caption         =   "RADHAMMAL"
   ClientHeight    =   9360
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   17025
   LinkTopic       =   "Form1"
   ScaleHeight     =   9360
   ScaleWidth      =   17025
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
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
      ItemData        =   "frmsearchDF.frx":0000
      Left            =   6600
      List            =   "frmsearchDF.frx":0002
      TabIndex        =   14
      Top             =   1680
      Width           =   3135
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
      ItemData        =   "frmsearchDF.frx":0004
      Left            =   1920
      List            =   "frmsearchDF.frx":0006
      TabIndex        =   13
      Top             =   1680
      Width           =   3135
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
      ItemData        =   "frmsearchDF.frx":0008
      Left            =   1920
      List            =   "frmsearchDF.frx":000A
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
      ItemData        =   "frmsearchDF.frx":000C
      Left            =   6600
      List            =   "frmsearchDF.frx":000E
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   600
      Width           =   3135
   End
   Begin VB.CommandButton CMDPEND 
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
      TabIndex        =   4
      Top             =   840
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
      Height          =   495
      Left            =   1920
      TabIndex        =   2
      Top             =   1080
      Width           =   7815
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
      TabIndex        =   5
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
      TabIndex        =   3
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
      Bindings        =   "frmsearchDF.frx":0010
      Height          =   4095
      Left            =   360
      TabIndex        =   6
      Top             =   2160
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   7223
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777215
      ForeColor       =   0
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
            ColumnWidth     =   1574.929
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   675.213
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   975.118
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2445.166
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
            ColumnWidth     =   705.26
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   510.236
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   1184.882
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
            ColumnWidth     =   1124.787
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
   Begin MSComctlLib.ListView LVSEAR 
      Height          =   3495
      Left            =   360
      TabIndex        =   12
      Top             =   6360
      Width           =   14100
      _ExtentX        =   24871
      _ExtentY        =   6165
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   12
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "SL"
         Object.Width           =   1270
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "AC"
         Object.Width           =   1764
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "NAME"
         Object.Width           =   4304
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Text            =   "LOAN"
         Object.Width           =   2117
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   4
         Text            =   "COLL"
         Object.Width           =   2117
      EndProperty
      BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   5
         Text            =   "DUE"
         Object.Width           =   1270
      EndProperty
      BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   6
         Text            =   "DUE AMT"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   7
         Text            =   "TOT BAL"
         Object.Width           =   2117
      EndProperty
      BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   8
         Text            =   "LATE"
         Object.Width           =   2117
      EndProperty
      BeginProperty ColumnHeader(10) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   9
         Text            =   "PHNO"
         Object.Width           =   3351
      EndProperty
      BeginProperty ColumnHeader(11) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   10
         Text            =   "MSG DATE"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(12) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   11
         Text            =   "MSG"
         Object.Width           =   7056
      EndProperty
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
      TabIndex        =   16
      Top             =   1680
      Width           =   1275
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
      TabIndex        =   15
      Top             =   1680
      Width           =   1170
   End
   Begin VB.Label Label5 
      Caption         =   "Label5"
      Height          =   375
      Left            =   10080
      TabIndex        =   11
      Top             =   240
      Visible         =   0   'False
      Width           =   1935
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
      TabIndex        =   10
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
      TabIndex        =   9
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
      Left            =   720
      TabIndex        =   8
      Top             =   1080
      Width           =   915
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      BackStyle       =   0  'Transparent
      Caption         =   "SAI GROUP FINANCE - SEARCHING"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400040&
      Height          =   495
      Index           =   0
      Left            =   960
      TabIndex        =   7
      Top             =   0
      Width           =   8415
   End
End
Attribute VB_Name = "frmsearchDF"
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

CMD = "select * from newentry where HNAME like '" & TXTAREA.Text & "%' and type='" & Label5 & "'"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End Sub


Private Sub CMDPEND_Click()
'If Trim(TXTNAME) = "" Then Exit Sub

On Local Error Resume Next

Dim CMD As String
cmdpend.Caption = "Wait"
CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND type='" & Label5

If Trim(TXTROU) <> "" Then CMD = CMD & "' AND HROOT='" & TXTROU
If Trim(TXTAREA) <> "" Then CMD = CMD & "' AND HAREA='" & TXTAREA

'If Trim(TXTROU) <> "" Then CMD = CMD & "' AND HROOT='" & TXTROU
'If Trim(TXTAREA) <> "" Then CMD = CMD & "' AND HAREA='" & TXTAREA
If Trim(TXTPH) <> "" Then CMD = CMD & "' AND hph LIKE '" & TXTPH & "%"
If Trim(TXTREGNO) <> "" Then CMD = CMD & "' AND reg LIKE '" & TXTREGNO & "%' or reg LIKE '" & StrConv(TXTREGNO, vbProperCase) & "%' OR reg LIKE '" & LCase(TXTREGNO) & "%' OR reg LIKE '" & UCase(TXTREGNO) & "%"

'If TXTROU.Text <> "" And TXTAREA.Text <> "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND HAREA='" & TXTAREA.Text & "' AND HROOT='" & TXTROU.Text & "' AND type='" & Label5 & "' AND BAL>0 order by hNAME"
'ElseIf TXTROU.Text = "" And TXTAREA.Text <> "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND HAREA='" & TXTAREA.Text & "' AND type='" & Label5 & "' AND BAL>0 order by hNAME"
'ElseIf TXTROU.Text <> "" And TXTAREA.Text = "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND HROOT='" & TXTROU.Text & "' AND type='" & Label5 & "' AND BAL>0 order by hNAME"
'ElseIf TXTROU.Text = "" And TXTAREA.Text = "" Then
'CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND type='" & Label5 & "' AND BAL>0 order by hNAME"
'End If

CMD = CMD & "' AND BAL>0 order by hNAME"

Dim rr As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, RR3 As rdoResultset, RR4 As rdoResultset
Dim RRB As rdoResultset, upd As rdoResultset
Dim l As Double, dtB As Double

Set rr = RCC.OpenResultset(CMD)


    With LVSEAR
    .ListItems.CLEAR
        Do
Set RR1 = RCC.OpenResultset("SELECT NVL(sum(RECEIPT),0) as REC FROM DAYBOOK WHERE ACHEAD='" & Label5 & " LOAN A/C" & "' AND ACNO=" & rr!ACNO)
Set RR2 = RCC.OpenResultset("SELECT NVL(sum(AMT-REPAMT),0) as BAL FROM INTEREST WHERE DUEDT<='" & NWDT & "' AND TYPE='" & Label5 & "' AND ACNO=" & rr!ACNO)
Set RR3 = RCC.OpenResultset("SELECT * FROM TBLMSG WHERE STS='T' AND TYPE='" & Label5 & "' AND ACNO=" & rr!ACNO)
            
Set RRB = RCC.OpenResultset("select * from interest where acno=" & rr!ACNO & " and sts='T' and duedt<='" & NWDT & "' AND TYPE='" & rr!Type & "' order by slno")
If RRB.EOF = False Then
Do
dtB = 0
l = 0

dtB = DateDiff("d", RRB("duedt"), NWDT)
    If dtB < 0 Then dtB = 0

l = Round(Val(RRB!AMT * (Val(rr!LATE) / 3000)) * dtB)


Set upd = RCC.OpenResultset("update interest set bal=" & (RRB!AMT - RRB!REPAMT) + l & ",days=" & dtB & ", latefine=" & l & ",oldint=" & l & ",oldtot=" & l & " where acno=" & Val(rr!ACNO) & " AND TYPE='" & rr!Type & "' and slno=" & RRB!SLNO)

RRB.MoveNext
Loop Until RRB.EOF
End If
Set RR4 = Nothing
Set RR4 = RCC.OpenResultset("select NVL(sum(oldtot),0) as LF from interest where acno=" & Val(rr!ACNO) & " and duedt<= '" & NWDT & "' AND TYPE='" & rr!Type & "'")
            
            
            .ListItems.add , , rr.AbsolutePosition
            .ListItems(.ListItems.Count).SubItems(1) = rr!ACNO
            .ListItems(.ListItems.Count).SubItems(2) = rr!HNAME
            .ListItems(.ListItems.Count).SubItems(3) = rr!actamt
            .ListItems(.ListItems.Count).SubItems(4) = RR1!rec
            .ListItems(.ListItems.Count).SubItems(5) = Round(RR2!BAL / rr!MONCOL)
            .ListItems(.ListItems.Count).SubItems(6) = RR2!BAL
            .ListItems(.ListItems.Count).SubItems(7) = rr!MAMT - RR1!rec
            .ListItems(.ListItems.Count).SubItems(8) = RR4!LF
            .ListItems(.ListItems.Count).SubItems(9) = rr!HPH
            .ListItems(.ListItems.Count).SubItems(10) = Format(RR3!GDATE, "DDMMMYY")
            .ListItems(.ListItems.Count).SubItems(11) = RR3!msg
            rr.MoveNext
            Loop Until rr.EOF
        End With
cmdpend.Caption = "Pending"
        
        
End Sub

Private Sub Command1_Click()
Unload Me
main.Show
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
Dim CMD As String
CMD = "select * from newentry where hname like '" & TXTAREA.Text & "%' AND BAL>0 and type='" & Label5
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End Sub

Private Sub Command2_Click()
On Error Resume Next
CMD.CommandText = "sELECT * FROM NEWENTRY WHERE TYPE='" & Label5 & "' AND (STS='T' OR BAL>0) ORDER BY ACNO "
Set REPDF.DataSource = CMD.Execute
REPDF.Show


End Sub

Private Sub DataGrid1_Click()
On Error Resume Next

If Label5 = "DF" Then
frmsai.TXTACNO.Text = DataGrid1.Columns("ACNO").Text
frmsai.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
frmsai.Show
ElseIf Label5 = "MF" Then
frmsaiMF.TXTACNO.Text = DataGrid1.Columns("ACNO").Text
frmsaiMF.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
frmsaiMF.Show
ElseIf Label5 = "RAF" Then
frmsgfrec.TXTACNO.Text = DataGrid1.Columns("ACNO").Text
frmsgfrec.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
frmsgfrec.Show
ElseIf Label5 = "WF" Then
FRMWFREP.TXTACNO.Text = DataGrid1.Columns("ACNO").Text
FRMWFREP.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
FRMWFREP.Show
End If


Unload Me
End Sub

Private Sub Form_Activate()
Call txtROUGotFocus
Call txtarea_GotFocus
txthphGotFocus
txtregGotFocus
End Sub
Private Sub txtregGotFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT reg FROM NEWENTRY WHERE TYPE='" & Label5 & "' AND BAL>0 order by reg")
TXTREGNO.CLEAR
Do
TXTREGNO.AddItem rr("reg")
rr.MoveNext
Loop Until rr.EOF
End Sub
Private Sub txthphGotFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT hph FROM NEWENTRY WHERE TYPE='" & Label5 & "' AND BAL>0 order by hph")
TXTPH.CLEAR
Do
TXTPH.AddItem rr("hph")
rr.MoveNext
Loop Until rr.EOF
End Sub
Private Sub Form_Load()
'Dim rr As rdoResultset
'
Dim CMD As String
'Dim RR1 As rdoResultset
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")

'cmdok.Enabled = False
CMD = "select * from newentry where hNAME=''"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh

End Sub

Private Sub txtROUGotFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT HROOT FROM NEWENTRY WHERE TYPE='" & Label5 & "' AND BAL>0 order by HROOT")
TXTROU.CLEAR
Do
TXTROU.AddItem rr("HROOT")
rr.MoveNext
Loop Until rr.EOF


End Sub

Private Sub LVSEAR_DblClick()
On Local Error Resume Next
If Val(LVSEAR.SelectedItem.SubItems(1)) = 0 Then Exit Sub

If Label5 = "DF" Then
frmsai.TXTACNO.Text = LVSEAR.SelectedItem.SubItems(1)
frmsai.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
frmsai.Show
ElseIf Label5 = "MF" Then
frmsaiMF.TXTACNO.Text = LVSEAR.SelectedItem.SubItems(1)
frmsaiMF.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
frmsaiMF.Show
ElseIf Label5 = "RAF" Then
frmsgfrec.TXTACNO.Text = LVSEAR.SelectedItem.SubItems(1)
frmsgfrec.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
frmsgfrec.Show
ElseIf Label5 = "WF" Then
FRMWFREP.TXTACNO.Text = LVSEAR.SelectedItem.SubItems(1)
FRMWFREP.TXTTYPE.Text = DataGrid1.Columns("TYPE").Text
FRMWFREP.Show
End If
Unload Me
End Sub

Private Sub txtarea_GotFocus()
On Local Error Resume Next
Dim rr As rdoResultset
TXTAREA.Tag = TXTAREA
Set rr = RCC.OpenResultset("SELECT DISTINCT HAREA FROM NEWENTRY WHERE hroot='" & TXTROU.Text & "' and TYPE='" & Label5 & "' AND BAL>0 order by harea")
TXTAREA.CLEAR
Do
TXTAREA.AddItem rr("HAREA")
rr.MoveNext
Loop Until rr.EOF
'TXTAREA = TXTAREA.Tag

End Sub

Private Sub TXTNAME_KeyUp(KeyCode As Integer, Shift As Integer)
Sear
End Sub
Private Sub Sear()
On Local Error Resume Next

Dim CMD As String

CMD = "select * from newentry where (HNAME LIKE '" & TXTNAME.Text & "%' or HNAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAME.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAME.Text) & "%') AND (type='" & Label5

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

CMD = CMD & "') AND BAL>0 order by hNAME"
'Debug.Print CMD
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End Sub

Private Sub TXTPH_KeyUp(KeyCode As Integer, Shift As Integer)
Sear
End Sub

Private Sub TXTREGNO_Click()
Sear
End Sub

Private Sub TXTREGNO_KeyUp(KeyCode As Integer, Shift As Integer)
Sear
End Sub
