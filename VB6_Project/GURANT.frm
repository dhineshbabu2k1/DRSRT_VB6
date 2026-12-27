VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form GURANT 
   BackColor       =   &H00C0C0C0&
   Caption         =   "SAI GROUP"
   ClientHeight    =   8085
   ClientLeft      =   75
   ClientTop       =   360
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   ScaleHeight     =   8085
   ScaleWidth      =   11655
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtaddr 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   420
      Left            =   11640
      MultiLine       =   -1  'True
      TabIndex        =   12
      Top             =   960
      Width           =   7935
   End
   Begin VB.CommandButton CMDALLPRINT 
      BackColor       =   &H00E0E0E0&
      Caption         =   "All Print"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9840
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   1440
      Width           =   1695
   End
   Begin VB.CommandButton CMDALL 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&All"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9840
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   960
      Width           =   1695
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Print"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8040
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   1440
      Width           =   1695
   End
   Begin VB.ComboBox TXTMINAME 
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
      Height          =   420
      ItemData        =   "GURANT.frx":0000
      Left            =   2160
      List            =   "GURANT.frx":0002
      TabIndex        =   1
      Text            =   "Combo1"
      Top             =   1680
      Width           =   5535
   End
   Begin VB.ComboBox TXTNAME 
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
      Height          =   420
      ItemData        =   "GURANT.frx":0004
      Left            =   2160
      List            =   "GURANT.frx":0006
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   1080
      Width           =   5535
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
      Height          =   375
      Left            =   8040
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   960
      Width           =   1695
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
      Height          =   375
      Left            =   8040
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1920
      Width           =   1695
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "GURANT.frx":0008
      Height          =   6615
      Left            =   0
      TabIndex        =   4
      Top             =   2520
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   11668
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14737632
      ForeColor       =   -2147483646
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   39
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
         DataField       =   "HNAME"
         Caption         =   "PARTY NAME"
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
         DataField       =   "GNAME"
         Caption         =   "Gr. NAME"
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
      BeginProperty Column05 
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
      BeginProperty Column06 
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
      BeginProperty Column07 
         DataField       =   "HAREA"
         Caption         =   "AREA"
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
      BeginProperty Column09 
         DataField       =   "HSO"
         Caption         =   "HSO"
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
         DataField       =   "HADDR"
         Caption         =   "HADDR"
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
         DataField       =   "HPH"
         Caption         =   "HPH"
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
      BeginProperty Column13 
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
      BeginProperty Column14 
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
      BeginProperty Column15 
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
      BeginProperty Column16 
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
      BeginProperty Column17 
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
      BeginProperty Column18 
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
      BeginProperty Column19 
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
      BeginProperty Column20 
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
      BeginProperty Column21 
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
      BeginProperty Column22 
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
      BeginProperty Column23 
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
      BeginProperty Column24 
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
      BeginProperty Column25 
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
      BeginProperty Column26 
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
      BeginProperty Column27 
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
      BeginProperty Column28 
         DataField       =   "MONTH"
         Caption         =   "MONTH"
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
         DataField       =   "LATE"
         Caption         =   "LATE"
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
         DataField       =   "MONCOL"
         Caption         =   "MONCOL"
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
      BeginProperty Column32 
         DataField       =   "DAT"
         Caption         =   "DAT"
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
      BeginProperty Column34 
         DataField       =   "MAMT"
         Caption         =   "MAMT"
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
         DataField       =   "NETINT"
         Caption         =   "NETINT"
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
         DataField       =   "REGCHARGE"
         Caption         =   "REGCHARGE"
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
      BeginProperty Column37 
         DataField       =   "HROOT"
         Caption         =   "HROOT"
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
      BeginProperty Column38 
         DataField       =   "PURAMT"
         Caption         =   "PURAMT"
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
            ColumnWidth     =   659.906
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   764.787
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2025.071
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1755.213
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   2294.929
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1785.26
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1454.74
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1755.213
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   2099.906
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   2160
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   1574.929
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   1574.929
         EndProperty
         BeginProperty Column16 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column17 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column18 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column19 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column20 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column21 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column22 
            ColumnWidth     =   2415.118
         EndProperty
         BeginProperty Column23 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column24 
            ColumnWidth     =   2294.929
         EndProperty
         BeginProperty Column25 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column26 
            ColumnWidth     =   2294.929
         EndProperty
         BeginProperty Column27 
            ColumnWidth     =   1454.74
         EndProperty
         BeginProperty Column28 
            ColumnWidth     =   1214.929
         EndProperty
         BeginProperty Column29 
            ColumnWidth     =   1335.118
         EndProperty
         BeginProperty Column30 
            ColumnWidth     =   2294.929
         EndProperty
         BeginProperty Column31 
            ColumnWidth     =   734.74
         EndProperty
         BeginProperty Column32 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column33 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column34 
            ColumnWidth     =   2294.929
         EndProperty
         BeginProperty Column35 
            ColumnWidth     =   1814.74
         EndProperty
         BeginProperty Column36 
            ColumnWidth     =   1814.74
         EndProperty
         BeginProperty Column37 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column38 
            ColumnWidth     =   2294.929
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DG2 
      Bindings        =   "GURANT.frx":001D
      Height          =   5655
      Left            =   0
      TabIndex        =   8
      Top             =   2520
      Width           =   14055
      _ExtentX        =   24791
      _ExtentY        =   9975
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483639
      ForeColor       =   -2147483646
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   29
      BeginProperty Column00 
         DataField       =   "GRNAME"
         Caption         =   "GRNAME"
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
      BeginProperty Column03 
         DataField       =   "ADDR"
         Caption         =   "ADDR"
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
         DataField       =   "AREA"
         Caption         =   "AREA"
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
         DataField       =   "PH"
         Caption         =   "PH"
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
      BeginProperty Column07 
         DataField       =   "DOC1"
         Caption         =   "DOC1"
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
         DataField       =   "DOC2"
         Caption         =   "DOC2"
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
         DataField       =   "DOC3"
         Caption         =   "DOC3"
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
      BeginProperty Column11 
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
      BeginProperty Column12 
         DataField       =   "DAT"
         Caption         =   "DAT"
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
      BeginProperty Column15 
         DataField       =   "LASTDT"
         Caption         =   "LASTDT"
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
         DataField       =   "GRADDR"
         Caption         =   "GRADDR"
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
         DataField       =   "DOCDESC"
         Caption         =   "DOCDESC"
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
         DataField       =   "ROOT"
         Caption         =   "ROOT"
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
      BeginProperty Column20 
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
      BeginProperty Column21 
         DataField       =   "VAMT"
         Caption         =   "VAMT"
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
      BeginProperty Column23 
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
      BeginProperty Column24 
         DataField       =   "VINS"
         Caption         =   "VINS"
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
      BeginProperty Column26 
         DataField       =   "VEHNAME"
         Caption         =   "VEHNAME"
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
      BeginProperty Column28 
         DataField       =   "PIN"
         Caption         =   "PIN"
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
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1275.024
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   1365.165
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   1995.024
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   555.024
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   1995.024
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column16 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column17 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column18 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column19 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column20 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column21 
            ColumnWidth     =   1725.165
         EndProperty
         BeginProperty Column22 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column23 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column24 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column25 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column26 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column27 
            ColumnWidth     =   2085.166
         EndProperty
         BeginProperty Column28 
            ColumnWidth     =   1184.882
         EndProperty
      EndProperty
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "MI Name :"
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
      TabIndex        =   7
      Top             =   1680
      Width           =   1230
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFC0&
      BackStyle       =   0  'Transparent
      Caption         =   "Gurantor Details"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   855
      Index           =   0
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   12015
   End
   Begin VB.Label LBLROOT 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DF / MF Name :"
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
      Left            =   0
      TabIndex        =   5
      Top             =   1080
      Width           =   1890
   End
End
Attribute VB_Name = "GURANT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
Dim UD As rdoResultset

Dim ACNOD As Integer
Dim TYPEDET

Private Sub cmdexit_Click()
'de.cn.close
Unload Me
'Call MDL.ena

main.Show
End Sub

Private Sub CMDALL_Click()
If TXTNAME.Text <> "" Then
DG2.Visible = False
DataGrid1.Visible = True
CMD.CommandText = "select * from newentry where gname like '" & TXTNAME.Text & "%'  ORDER BY HNAME "
Set DataGrid1.DataSource = CMD.Execute
DataGrid1.Refresh
Else
DG2.Visible = True
DataGrid1.Visible = False
CMD.CommandText = "select * from FINANCE where gRname like '" & TXTMINAME.Text & "%'  ORDER BY NAME"
Set DG2.DataSource = CMD.Execute
DG2.Refresh

End If

End Sub

Private Sub CMDALLPRINT_Click()
On Error GoTo err
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim duetodet1 As rdoResultset
Dim duetodet2 As rdoResultset
Dim duet
Dim DEL As rdoResultset
Set CMD = New Command
Dim CMD1 As String
Set DEL = RCC.OpenResultset("delete from granter")
Me.MousePointer = 11

CMD.ActiveConnection = de.cn

If TXTNAME.Text <> "" Then


Set RR1 = RCC.OpenResultset("select * from newentry where gname like '" & TXTNAME.Text & "%'")
Do
Set RR2 = RCC.OpenResultset("INSERT INTO GRANTER VALUES (" & RR1("ACNO") & ",'" & RR1("TYPE") & "','" & RR1("HNAME") & "','" & RR1("HAREA") & "','" & RR1("MAKE") & "','" & RR1("REG") & "',0,0,0,0,0,'T',0)")
RR1.MoveNext
Loop Until RR1.EOF

Set RR3 = RCC.OpenResultset("SELECT * FROM GRANTER", rdOpenDynamic)
RR3.MoveFirst
Do
Set duetodet1 = RCC.OpenResultset("select sum(rec) as rec from duet where acno=" & RR3("acno") & " and type='" & RR3("type") & "'")
Set duetodet2 = RCC.OpenResultset("select sum(pay) as pay  from duet where acno=" & RR3("acno") & " and type='" & RR3("type") & "'")
'Set bal = RCC.OpenResultset("select sum(BAL) as BAL  from duet where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
Dim DP, DR
If duetodet2("PAY") > 0 Then
DP = duetodet2("PAY")
Else
DP = 0
End If
If duetodet1("REC") > 0 Then
DR = duetodet1("REC")
Else
DR = 0
End If
duet = DP - DR
Set RR4 = RCC.OpenResultset("UPDATE GRANTER SET DUETO=" & duet & " WHERE ACNO=" & RR3("ACNO") & " AND TYPE='" & RR3("TYPE") & "'")
RR3.MoveNext
Loop Until RR3.EOF
Set UD = RCC.OpenResultset("SELECT * FROM GRANTER")
Do
Call Com2
UD.MoveNext
Loop Until UD.EOF
'Dim UD1 As rdoResultset
'Set UD1 = RCc.OpenResultset("SELECT * FROM GRANTER WHERE STS='F'")
'Do
'ACNOD = UD1("acno")
'TYPEDET = UD1("type")
'Call det1
'UD1.MoveNext
'Loop Until UD1.EOF

CMD.CommandText = "select * from granter order by TYPE,acno"
CMD.CommandType = adCmdText
Set repgrnt.DataSource = CMD.Execute
repgrnt.Sections(2).Controls("name").Caption = TXTNAME.Text
repgrnt.Sections(2).Controls("dt").Caption = Format(Now, "dd-mmm-yyyy")

repgrnt.Show
ElseIf TXTMINAME.Text <> "" Then
Call miac
CMD.CommandText = "select * from migrant"
CMD.CommandType = adCmdText
Set REPGRNT1.DataSource = CMD.Execute
REPGRNT1.Sections(2).Controls("name").Caption = TXTMINAME.Text
REPGRNT1.Sections(2).Controls("dt").Caption = Format(Now, "dd-mmm-yyyy")



REPGRNT1.Show

End If
Me.MousePointer = 1

Exit Sub
err:
Resume Next

End Sub

Private Sub cmdok_Click()
If TXTNAME.Text <> "" Then
DG2.Visible = False
DataGrid1.Visible = True
CMD.CommandText = "select * from newentry where gname like '" & TXTNAME.Text & "%' and bal>0 ORDER BY HNAME "
Set DataGrid1.DataSource = CMD.Execute
DataGrid1.Refresh
Else
DG2.Visible = True
DataGrid1.Visible = False
CMD.CommandText = "select * from FINANCE where gRname like '" & TXTMINAME.Text & "%' and balance>0 ORDER BY NAME"
Set DG2.DataSource = CMD.Execute
DG2.Refresh

End If


End Sub


Private Sub Command1_Click()
Unload Me
main.Show

End Sub

Private Sub Command2_Click()
On Error GoTo err
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim duetodet1 As rdoResultset
Dim duetodet2 As rdoResultset
Dim duet
Dim DEL As rdoResultset
Set CMD = New Command
Dim CMD1 As String
Set DEL = RCC.OpenResultset("delete from granter")
Me.MousePointer = 11

CMD.ActiveConnection = de.cn

If TXTNAME.Text <> "" Then


Set RR1 = RCC.OpenResultset("select * from newentry where gname like '" & TXTNAME.Text & "%' and bal>0")
Do
Set RR2 = RCC.OpenResultset("INSERT INTO GRANTER VALUES (" & RR1("ACNO") & ",'" & RR1("TYPE") & "','" & RR1("HNAME") & "','" & RR1("HAREA") & "','" & RR1("MAKE") & "','" & RR1("REG") & "',0,0,0,0,0,'T',0)")
RR1.MoveNext
Loop Until RR1.EOF

Set RR3 = RCC.OpenResultset("SELECT * FROM GRANTER", rdOpenDynamic)
RR3.MoveFirst
Do
Set duetodet1 = RCC.OpenResultset("select sum(rec) as rec from duet where acno=" & RR3("acno") & " and type='" & RR3("type") & "'")
Set duetodet2 = RCC.OpenResultset("select sum(pay) as pay  from duet where acno=" & RR3("acno") & " and type='" & RR3("type") & "'")
'Set bal = RCC.OpenResultset("select sum(BAL) as BAL  from duet where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
Dim DP, DR
If duetodet2("PAY") > 0 Then
DP = duetodet2("PAY")
Else
DP = 0
End If
If duetodet1("REC") > 0 Then
DR = duetodet1("REC")
Else
DR = 0
End If
duet = DP - DR
Set RR4 = RCC.OpenResultset("UPDATE GRANTER SET DUETO=" & duet & " WHERE ACNO=" & RR3("ACNO") & " AND TYPE='" & RR3("TYPE") & "'")
RR3.MoveNext
Loop Until RR3.EOF
Set UD = RCC.OpenResultset("SELECT * FROM GRANTER")
Do
Call Com2
UD.MoveNext
Loop Until UD.EOF
'Dim UD1 As rdoResultset
'Set UD1 = RCc.OpenResultset("SELECT * FROM GRANTER WHERE STS='F'")
'Do
'ACNOD = UD1("acno")
'TYPEDET = UD1("type")
'Call det1
'UD1.MoveNext
'Loop Until UD1.EOF

CMD.CommandText = "select * from granter order by TYPE,acno"
CMD.CommandType = adCmdText
Set repgrnt.DataSource = CMD.Execute
repgrnt.Sections(2).Controls("name").Caption = TXTNAME.Text
repgrnt.Sections(2).Controls("dt").Caption = Format(Now, "dd-mmm-yyyy")

repgrnt.Show
ElseIf TXTMINAME.Text <> "" Then
Call miac
CMD.CommandText = "select * from migrant"
CMD.CommandType = adCmdText
Set REPGRNT1.DataSource = CMD.Execute
REPGRNT1.Sections(2).Controls("name").Caption = TXTMINAME.Text
REPGRNT1.Sections(2).Controls("dt").Caption = Format(Now, "dd-mmm-yyyy")



REPGRNT1.Show

End If
Me.MousePointer = 1

Exit Sub
err:
Resume Next


End Sub
Private Sub miac()
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim DEL As rdoResultset
Set DEL = RCC.OpenResultset("delete from migrant")
Set RR = RCC.OpenResultset("select * from finance where grname='" & TXTMINAME.Text & "' and balance>0")

Do
Set RR1 = RCC.OpenResultset("insert into migrant values (" & Val(RR("acno")) & ",'" & RR("name") & "','" & RR("root") & "','" & RR("area") & "'," & RR("balance") & ",0,'')")
RR.MoveNext
Loop Until RR.EOF
Call miac1


End Sub


Private Sub miac1()
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim A, b, C
Dim DT

Set RR3 = RCC.OpenResultset("select * from migrant order by acno ")
Do
Set RR5 = RCC.OpenResultset("select * from finmain where acno=" & Val(RR3("acno")))
A = RR5("int") + RR5("buf")
DT = Format(RR5("REPDT"), "DD-MMM-YY")
Set RR4 = RCC.OpenResultset("update migrant set LASTDT='" & DT & "',int=" & Val(A) & " where acno=" & RR3("ACNO"))
A = 0
RR3.MoveNext
Loop Until RR3.EOF
End Sub

Private Sub DataGrid1_Click()
frmsai.TXTTYPE.Text = DataGrid1.Columns(0).Text
 frmsai.TXTACNO.Text = DataGrid1.Columns(1).Text
 frmsai.Show
 frmsai.TXTACNO.SetFocus
 ' Unload Me
End Sub

Private Sub DG2_DblClick()
''de.cn.close
' FRMPAY.txtacno.Text = DG2.Columns(1).Text
' FRMPAY.Show
' FRMPAY.txtacno.SetFocus
  'Unload Me
End Sub

Private Sub Form_Load()
On Error Resume Next
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset

Call MDL.rdoconn
'
Set RR2 = RCC.OpenResultset("SELECT DISTINCT GNAME FROM NEWENTRY  ORDER BY GNAME")
TXTNAME.CLEAR

Do
TXTNAME.AddItem RR2("GNAME")
RR2.MoveNext
Loop Until RR2.EOF


Set RR1 = RCC.OpenResultset("SELECT DISTINCT GRNAME FROM FINANCE   ORDER BY GRNAME")
TXTMINAME.CLEAR

Do
TXTMINAME.AddItem RR1("GRNAME")
RR1.MoveNext
Loop Until RR1.EOF

CMD.CommandText = "select * from newentry where hNAME=''"
Set DataGrid1.DataSource = CMD.Execute
DataGrid1.Refresh


CMD.CommandText = "select * from newentry where hNAME=''"
Set DG2.DataSource = CMD.Execute
DG2.Refresh

DataGrid1.Visible = False
DG2.Visible = False




End Sub









Private Sub Form_Unload(Cancel As Integer)
'On Error Resume Next

'de.cn.close



End Sub



Private Sub Com2()
''On Error Resume Next
Dim txtfine, txtoldtot, TXTOBAL, TXTOINT, txtndays, txtdate, TXTLATE
Dim TXTNINT, txtba
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3, RR4 As rdoResultset
Dim old As rdoResultset
Dim gr As rdoResultset
Dim gupd As rdoResultset
Dim i, J, k, l, DT, P, r, per, M
txtfine = 0
Dim up1 As rdoResultset
Dim CHK As rdoResultset
txtdate = Format(Date, "dd-mmm-yy")
Dim OIN As rdoResultset
Dim TMP As rdoResultset
Dim TMP1 As rdoResultset
Dim TMP2 As rdoResultset
Dim BALAMT
Dim DUEN As rdoResultset
Dim DUENO
Call MDL.rdoconn

Set gr = RCC.OpenResultset("select * from granter WHERE STS='T' order by acno ")
ACNOD = UD("ACNO")
TYPEDET = UD("TYPE")


Set RR = RCC.OpenResultset("SELECT SUM(AMT) AS AMT FROM INTEREST WHERE ACNO=" & ACNOD & " AND TYPE='" & TYPEDET & "' AND DUEDT<='" & txtdate & "'")
Set TMP = RCC.OpenResultset("SELECT SUM(REPAMT) AS REPAMT FROM INTEREST WHERE ACNO=" & ACNOD & " AND TYPE='" & TYPEDET & "' AND DUEDT<='" & txtdate & "'")
Set TMP1 = RCC.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & ACNOD & " AND TYPE='" & TYPEDET & "'")

If RR("AMT") > 0 Then
i = Val(RR("AMT"))
Else
i = 0
End If

If TMP("REPAMT") > 0 Then
J = Val(TMP("REPAMT"))
Else
J = 0
End If
BALAMT = (i - J)
Set gr = RCC.OpenResultset("SELECT * FROM INTEREST WHERE ACNO=" & ACNOD & " AND TYPE='" & TYPEDET & "' AND SLNO=2")
M = gr("AMT")
P = BALAMT / M
DUENO = Round(P)

Set TMP2 = RCC.OpenResultset("SELECT SUM(OLDTOT) AS ODINTB FROM INTEREST WHERE ACNO=" & ACNOD & " AND TYPE='" & TYPEDET & "'")


Set gupd = RCC.OpenResultset("update granter set DUENO=" & DUENO & ",BAL=" & BALAMT & ",odint=" & TMP2("ODINTB") & ",sts='F' WHERE ACNO=" & ACNOD & " AND TYPE='" & TYPEDET & "'")

Exit Sub

End Sub

Private Sub TXTNAME_KeyUp(KeyCode As Integer, Shift As Integer)
Call TXTNAME_LostFocus
End Sub

Private Sub TXTNAME_LostFocus()
On Error Resume Next
Dim RR1 As rdoResultset
Set RR1 = RCC.OpenResultset("SELECT * FROM newentry where gname='" & TXTNAME.Text & "'")
TXTADDR.Text = RR1!gaddr
End Sub
