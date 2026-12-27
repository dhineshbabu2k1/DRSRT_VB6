VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.MDIForm main 
   BackColor       =   &H00FFC0FF&
   Caption         =   "FINANCE"
   ClientHeight    =   10695
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   18960
   Icon            =   "main.frx":0000
   LinkTopic       =   "MDIForm1"
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      BackColor       =   &H00004000&
      Height          =   11055
      Left            =   0
      ScaleHeight     =   10995
      ScaleWidth      =   18900
      TabIndex        =   0
      Top             =   0
      Width           =   18960
      Begin VB.Timer Timer1 
         Interval        =   1000
         Left            =   1800
         Top             =   4440
      End
      Begin VB.CommandButton Command43 
         Caption         =   "Command43"
         Height          =   375
         Left            =   960
         TabIndex        =   3
         Top             =   5160
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.CommandButton CMDREF 
         BackColor       =   &H00FFC0C0&
         Caption         =   "&REFRESH ALL"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   17520
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1440
         Width           =   2055
      End
      Begin VB.CommandButton Command44 
         Caption         =   "Command44"
         Height          =   495
         Left            =   840
         TabIndex        =   1
         Top             =   5880
         Visible         =   0   'False
         Width           =   1335
      End
      Begin MSDataGridLib.DataGrid DG 
         Bindings        =   "main.frx":C057
         Height          =   2535
         Left            =   7080
         TabIndex        =   4
         Top             =   7920
         Width           =   12495
         _ExtentX        =   22040
         _ExtentY        =   4471
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   19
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
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   8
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
            DataField       =   "GDATE"
            Caption         =   "DUE DATE"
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
            DataField       =   "NAM"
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
         BeginProperty Column04 
            DataField       =   "MSG"
            Caption         =   "MESSAGE"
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
            DataField       =   "DAT"
            Caption         =   "MSG DATE"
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
            DataField       =   "INF"
            Caption         =   "INF"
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   810.142
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1035.213
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1454.74
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   2970.142
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   3060.284
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1500.095
            EndProperty
            BeginProperty Column06 
            EndProperty
            BeginProperty Column07 
               ColumnWidth     =   14.74
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DGCLSAC 
         Bindings        =   "main.frx":C068
         Height          =   2895
         Left            =   120
         TabIndex        =   5
         Top             =   2160
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   5106
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777152
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   23
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   7
         BeginProperty Column00 
            DataField       =   "CLSDT"
            Caption         =   "AC CLOSE"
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
            Caption         =   "NAME"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "HAREA"
            Caption         =   "AREA"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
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
            DataField       =   "CHNO"
            Caption         =   "CHNO"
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
               ColumnWidth     =   1454.74
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   689.953
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1094.74
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   2835.213
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1995.024
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1679.811
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   2069.858
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DGCHQ 
         Bindings        =   "main.frx":C07D
         Height          =   1575
         Left            =   10200
         TabIndex        =   6
         Top             =   0
         Visible         =   0   'False
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   2778
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   22
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   8
         BeginProperty Column00 
            DataField       =   "TP"
            Caption         =   "TYPE"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "AC"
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
            DataField       =   "NAM"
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
            DataField       =   "CHQNO"
            Caption         =   "CHQNO"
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
         BeginProperty Column05 
            DataField       =   "DEBA"
            Caption         =   "DEP"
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
            DataField       =   "CHQDT"
            Caption         =   "CHQDT"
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   705.26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   810.142
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1544.882
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   824.882
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1049.953
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1124.787
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   1154.835
            EndProperty
            BeginProperty Column07 
               ColumnWidth     =   1454.74
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DGCHQDT 
         Bindings        =   "main.frx":C08E
         Height          =   1335
         Left            =   10200
         TabIndex        =   7
         Top             =   120
         Visible         =   0   'False
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   2355
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   22
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "TYPE"
            Caption         =   "TYPE"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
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
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "REC"
            Caption         =   "BAL"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "PAY"
            Caption         =   "EMI"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "TOT"
            Caption         =   "DUETO"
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
               ColumnWidth     =   705.26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   810.142
            EndProperty
            BeginProperty Column02 
            EndProperty
            BeginProperty Column03 
            EndProperty
            BeginProperty Column04 
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1544.882
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DGDUEDTDF 
         Bindings        =   "main.frx":C09F
         Height          =   1335
         Left            =   10200
         TabIndex        =   8
         Top             =   2160
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   2355
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   22
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "TYPE"
            Caption         =   "TYPE"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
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
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "REC"
            Caption         =   "BAL"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "PAY"
            Caption         =   "EMI"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "TOT"
            Caption         =   "DUETO"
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
               ColumnWidth     =   705.26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   810.142
            EndProperty
            BeginProperty Column02 
            EndProperty
            BeginProperty Column03 
            EndProperty
            BeginProperty Column04 
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1544.882
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DGDTCLS 
         Bindings        =   "main.frx":C0B0
         Height          =   1335
         Left            =   10200
         TabIndex        =   9
         Top             =   6480
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   2355
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777215
         ForeColor       =   192
         HeadLines       =   1
         RowHeight       =   22
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "TYPE"
            Caption         =   "TYPE"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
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
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "REC"
            Caption         =   "BAL"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "PAY"
            Caption         =   "EMI"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "TOT"
            Caption         =   "DUETO"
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
               ColumnWidth     =   705.26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   810.142
            EndProperty
            BeginProperty Column02 
            EndProperty
            BeginProperty Column03 
            EndProperty
            BeginProperty Column04 
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1544.882
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DGDUEDTMF 
         Bindings        =   "main.frx":C0C1
         Height          =   1335
         Left            =   10200
         TabIndex        =   106
         Top             =   3600
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   2355
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   22
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "TYPE"
            Caption         =   "TYPE"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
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
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "REC"
            Caption         =   "BAL"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "PAY"
            Caption         =   "EMI"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "TOT"
            Caption         =   "DUETO"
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
               ColumnWidth     =   705.26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   810.142
            EndProperty
            BeginProperty Column02 
            EndProperty
            BeginProperty Column03 
            EndProperty
            BeginProperty Column04 
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1544.882
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DGDUEDTWF 
         Bindings        =   "main.frx":C0D2
         Height          =   1335
         Left            =   10200
         TabIndex        =   107
         Top             =   5040
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   2355
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   22
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "TYPE"
            Caption         =   "TYPE"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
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
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "REC"
            Caption         =   "BAL"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "PAY"
            Caption         =   "EMI"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "TOT"
            Caption         =   "DUETO"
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
               ColumnWidth     =   705.26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   810.142
            EndProperty
            BeginProperty Column02 
            EndProperty
            BeginProperty Column03 
            EndProperty
            BeginProperty Column04 
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1544.882
            EndProperty
         EndProperty
      End
      Begin VB.Frame F1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   4935
         Left            =   2880
         TabIndex        =   10
         Top             =   5160
         Width           =   2895
         Begin VB.CommandButton CMDJLNEW 
            BackColor       =   &H00FFC0C0&
            Caption         =   "JEWEL LOAN"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   108
            Top             =   2520
            Width           =   2175
         End
         Begin VB.CommandButton Command1 
            BackColor       =   &H00FFC0C0&
            Caption         =   "MONTHLY FINANCE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   600
            Width           =   2175
         End
         Begin VB.CommandButton Command24 
            BackColor       =   &H00FFC0C0&
            Caption         =   "DAILY FINANCE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   120
            Width           =   2175
         End
         Begin VB.CommandButton Command2 
            BackColor       =   &H00FFC0C0&
            Caption         =   "MONTHLY INTEREST"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   2040
            Width           =   2175
         End
         Begin VB.CommandButton Command6 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&EXPENSES"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   3000
            Width           =   2175
         End
         Begin VB.CommandButton Command15 
            BackColor       =   &H00FFC0C0&
            Caption         =   "DUEBY NEW A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1800
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   3240
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.CommandButton Command26 
            BackColor       =   &H00FFC0C0&
            Caption         =   "DUE NEW A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   3480
            Width           =   2175
         End
         Begin VB.CommandButton Command38 
            BackColor       =   &H00FFC0C0&
            Caption         =   "GURANTOR ENTRY"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   3960
            Width           =   2175
         End
         Begin VB.CommandButton Command40 
            BackColor       =   &H00FFC0C0&
            Caption         =   "WEEKLY FINANCE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   1080
            Width           =   2175
         End
         Begin VB.CommandButton CMDEMP 
            BackColor       =   &H00FFC0C0&
            Caption         =   "EMPLOYEE ENTRY"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   4440
            Width           =   2175
         End
         Begin VB.CommandButton CMDSGFNEW 
            BackColor       =   &H00FFC0C0&
            Caption         =   "RAF FINANCE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   1560
            Width           =   2175
         End
      End
      Begin VB.Frame F3 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   0  'None
         Caption         =   "Frame3"
         Height          =   5415
         Left            =   2535
         TabIndex        =   57
         Top             =   5040
         Width           =   4440
         Begin VB.CommandButton Command8 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&MODIFY"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   79
            Top             =   600
            Width           =   2055
         End
         Begin VB.CommandButton Command9 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&BANK"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   78
            Top             =   1080
            Width           =   2055
         End
         Begin VB.CommandButton Command16 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&CAPITAL INVEST"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   77
            Top             =   1560
            Width           =   2055
         End
         Begin VB.CommandButton Command10 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&DAY BOOK"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   76
            Top             =   120
            Width           =   2055
         End
         Begin VB.CommandButton Command32 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&COIN VAR"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   75
            Top             =   2040
            Width           =   2055
         End
         Begin VB.CommandButton Command33 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&COIN EXCHANGE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   74
            Top             =   2520
            Width           =   2055
         End
         Begin VB.CommandButton Command34 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&COIN ALTERATION"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   73
            Top             =   3000
            Width           =   2055
         End
         Begin VB.CommandButton CMDSEA 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&SEARCH A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   72
            Top             =   3480
            Width           =   2055
         End
         Begin VB.CommandButton CMDMSGREP 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&MESSAGE REP"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   71
            Top             =   3960
            Width           =   2055
         End
         Begin VB.CommandButton CMDHH 
            BackColor       =   &H00FFC0C0&
            Caption         =   "HANDHELD"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   70
            Top             =   4440
            Width           =   2055
         End
         Begin VB.CommandButton CMDCHQREP 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&CHEQUE REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   69
            Top             =   120
            Width           =   2055
         End
         Begin VB.CommandButton CMDREGDOC 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&REGISTRATION DOC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   68
            Top             =   600
            Width           =   2055
         End
         Begin VB.CommandButton CMDCHQAC 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&CHEQUE AC REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   67
            Top             =   1080
            Width           =   2055
         End
         Begin VB.CommandButton CMDCOINREP 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&COIN REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   66
            Top             =   2520
            Width           =   2055
         End
         Begin VB.CommandButton CMDRP 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&COIN REC TO PAY *"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   65
            Top             =   1560
            Width           =   2055
         End
         Begin VB.CommandButton CMDPR 
            BackColor       =   &H00FFC0C0&
            Caption         =   "&COIN PAY TO REC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   64
            Top             =   2040
            Width           =   2055
         End
         Begin VB.CommandButton CMDWRADVREP 
            BackColor       =   &H00FFC0C0&
            Caption         =   "EMP ADV REP"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   63
            Top             =   3000
            Width           =   2055
         End
         Begin VB.CommandButton BNE 
            BackColor       =   &H00FFC0C0&
            Caption         =   "NEW BROKER"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   62
            Top             =   3480
            Width           =   2055
         End
         Begin VB.CommandButton CMDBRREP 
            BackColor       =   &H00FFC0C0&
            Caption         =   "BROKER REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   61
            Top             =   3960
            Width           =   2055
         End
         Begin VB.CommandButton CMDCES 
            BackColor       =   &H00FFC0C0&
            Caption         =   "CEASING REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   60
            Top             =   4440
            Width           =   2055
         End
         Begin VB.CommandButton Command45 
            BackColor       =   &H00FFC0C0&
            Caption         =   "SALARY"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   59
            Top             =   4920
            Width           =   2055
         End
         Begin VB.CommandButton CMDCHQACNOREP 
            BackColor       =   &H00FFC0C0&
            Caption         =   "CHEQUE REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2280
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   58
            Top             =   4920
            Width           =   2055
         End
      End
      Begin VB.Frame F2 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   4935
         Left            =   2880
         TabIndex        =   80
         Top             =   5040
         Width           =   2655
         Begin VB.CommandButton CMDJLREC 
            BackColor       =   &H00C0C0FF&
            Caption         =   "JL RECEIPT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   109
            Top             =   2520
            Width           =   2415
         End
         Begin VB.CommandButton Command3 
            BackColor       =   &H00C0C0FF&
            Caption         =   "DF RECEIP&T"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   89
            Top             =   120
            Width           =   2415
         End
         Begin VB.CommandButton Command4 
            BackColor       =   &H00C0C0FF&
            Caption         =   "MI RECEIPT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   88
            Top             =   2040
            Width           =   2415
         End
         Begin VB.CommandButton Command5 
            BackColor       =   &H00C0C0FF&
            Caption         =   "&INCOME"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   87
            Top             =   3000
            Width           =   2415
         End
         Begin VB.CommandButton Command14 
            BackColor       =   &H00C0C0FF&
            Caption         =   "DUEBY RECEIPT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   86
            Top             =   3480
            Width           =   2415
         End
         Begin VB.CommandButton Command25 
            BackColor       =   &H00C0C0FF&
            Caption         =   "DUETO RECEIPT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   85
            Top             =   3960
            Width           =   2415
         End
         Begin VB.CommandButton Command27 
            BackColor       =   &H00C0C0FF&
            Caption         =   "MF RECEIP&T"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   84
            Top             =   600
            Width           =   2415
         End
         Begin VB.CommandButton Command41 
            BackColor       =   &H00C0C0FF&
            Caption         =   "WF RECEIP&T"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   83
            Top             =   1080
            Width           =   2415
         End
         Begin VB.CommandButton CMDEMPADV 
            BackColor       =   &H00C0C0FF&
            Caption         =   "EMPLOYEE ADVANCE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   82
            Top             =   4440
            Width           =   2415
         End
         Begin VB.CommandButton CMDSGFREC 
            BackColor       =   &H00C0C0FF&
            Caption         =   "RAF RECEIP&T"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   81
            Top             =   1560
            Width           =   2415
         End
      End
      Begin VB.Frame F4 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Height          =   5775
         Left            =   2520
         TabIndex        =   31
         Top             =   4920
         Width           =   4095
         Begin VB.CommandButton CMDJLIND 
            BackColor       =   &H00C0C0FF&
            Caption         =   "JL IND"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   3240
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   111
            Top             =   5400
            Width           =   735
         End
         Begin VB.CommandButton CMDJLAR 
            BackColor       =   &H00C0C0FF&
            Caption         =   "JL AREA"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   110
            Top             =   5400
            Width           =   975
         End
         Begin VB.CommandButton Command20 
            BackColor       =   &H00C0C0FF&
            Caption         =   "MI INDIV"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   56
            Top             =   1560
            Width           =   1815
         End
         Begin VB.CommandButton Command19 
            BackColor       =   &H00C0C0FF&
            Caption         =   "MI AREA LIST"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   55
            Top             =   1560
            Width           =   1815
         End
         Begin VB.CommandButton CMDRPOREPORT 
            BackColor       =   &H00C0C0FF&
            Caption         =   "RTO REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   54
            Top             =   1080
            Width           =   1815
         End
         Begin VB.CommandButton CMDAUDITOR 
            BackColor       =   &H00C0C0FF&
            Caption         =   "DUETO INDIV"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   53
            Top             =   3360
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.CommandButton Command17 
            BackColor       =   &H00C0C0FF&
            Caption         =   "PENDING LIST"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   52
            Top             =   1080
            Width           =   1815
         End
         Begin VB.CommandButton Command23 
            BackColor       =   &H00C0C0FF&
            Caption         =   "INCOME REP"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   51
            Top             =   120
            Width           =   1815
         End
         Begin VB.CommandButton Command22 
            BackColor       =   &H00C0C0FF&
            Caption         =   "EXPENSE REP"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   50
            Top             =   600
            Width           =   1815
         End
         Begin VB.CommandButton Command21 
            BackColor       =   &H00C0C0FF&
            Caption         =   "INSURANCE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   49
            Top             =   120
            Width           =   1815
         End
         Begin VB.CommandButton Command18 
            BackColor       =   &H00C0C0FF&
            Caption         =   "MONTHLY REP"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   48
            Top             =   600
            Width           =   1815
         End
         Begin VB.CommandButton Command30 
            BackColor       =   &H00C0C0FF&
            Caption         =   "DUEBY INDIV"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   47
            Top             =   3360
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.CommandButton Command31 
            BackColor       =   &H00C0C0FF&
            Caption         =   "DF DAILY LOG"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   46
            Top             =   2040
            Width           =   1815
         End
         Begin VB.CommandButton Command35 
            BackColor       =   &H00C0C0FF&
            Caption         =   "GR REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   45
            Top             =   2040
            Width           =   1815
         End
         Begin VB.CommandButton Command39 
            BackColor       =   &H00C0C0FF&
            Caption         =   "BANK REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   44
            Top             =   2520
            Width           =   1815
         End
         Begin VB.CommandButton CMDACPER 
            BackColor       =   &H00C0C0FF&
            Caption         =   "MODIFY"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   3360
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   43
            Top             =   2280
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.CommandButton DFCP 
            BackColor       =   &H00C0C0FF&
            Caption         =   "DF CONT PEND"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   42
            Top             =   3000
            Width           =   1815
         End
         Begin VB.CommandButton CMDCLSBAL 
            BackColor       =   &H00C0C0FF&
            Caption         =   "CLOSING BAL"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   41
            Top             =   2520
            Width           =   1815
         End
         Begin VB.CommandButton CMDREMREP 
            BackColor       =   &H00C0C0FF&
            Caption         =   "REMARK REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   40
            Top             =   3480
            Width           =   1815
         End
         Begin VB.CommandButton CMRREMSEA 
            BackColor       =   &H00C0C0FF&
            Caption         =   "REMARK SEARCH"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   39
            Top             =   3000
            Width           =   1815
         End
         Begin VB.CommandButton CMDATMPEN 
            BackColor       =   &H00C0C0FF&
            Caption         =   "ATM PENDING"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   38
            Top             =   3960
            Width           =   1815
         End
         Begin VB.CommandButton CMDPINREP 
            BackColor       =   &H00C0C0FF&
            Caption         =   "ALL ATM PIN"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   37
            Top             =   3480
            Width           =   1815
         End
         Begin VB.CommandButton CMDPBPEND 
            BackColor       =   &H00C0C0FF&
            Caption         =   "PASS BOOK PEND"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   36
            Top             =   4440
            Width           =   1815
         End
         Begin VB.CommandButton CMDCOLREP 
            BackColor       =   &H00C0C0FF&
            Caption         =   "COLL REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   35
            Top             =   3960
            Width           =   1815
         End
         Begin VB.CommandButton CMDDDUEDT 
            BackColor       =   &H00C0C0FF&
            Caption         =   "DUE MSG REP"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   4920
            Width           =   1815
         End
         Begin VB.CommandButton CMDRGREP 
            BackColor       =   &H00C0C0FF&
            Caption         =   "GREEN / RED"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   4920
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.CommandButton CMDATMCOL 
            BackColor       =   &H00C0C0FF&
            Caption         =   "ATM COLL"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2160
            MaskColor       =   &H00C0FFFF&
            Style           =   1  'Graphical
            TabIndex        =   32
            Top             =   4440
            Width           =   1815
         End
      End
      Begin VB.Frame F5 
         BackColor       =   &H00FFC0FF&
         BorderStyle     =   0  'None
         Height          =   4935
         Left            =   2560
         TabIndex        =   21
         Top             =   5840
         Width           =   3015
         Begin VB.CommandButton Command37 
            BackColor       =   &H00FFFFC0&
            Caption         =   "E AND C A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   480
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   30
            Top             =   3480
            Width           =   2055
         End
         Begin VB.CommandButton Command36 
            BackColor       =   &H00FFFFC0&
            Caption         =   "AUDIT REPORT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   480
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   2520
            Width           =   2055
         End
         Begin VB.CommandButton Command28 
            BackColor       =   &H00FFFFC0&
            Caption         =   "GL PAYMENTS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   480
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   120
            Width           =   2055
         End
         Begin VB.CommandButton Command29 
            BackColor       =   &H00FFFFC0&
            Caption         =   "GL RECEIPTS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   480
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   600
            Width           =   2055
         End
         Begin VB.CommandButton Command13 
            BackColor       =   &H00FFFFC0&
            Caption         =   "E&XIT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   480
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   26
            Top             =   4320
            Width           =   2055
         End
         Begin VB.CommandButton Command12 
            BackColor       =   &H00FFFFC0&
            Caption         =   "BALANCE SHEET"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   480
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   25
            Top             =   2040
            Width           =   2055
         End
         Begin VB.CommandButton Command11 
            BackColor       =   &H00FFFFC0&
            Caption         =   "PROFIT && LOSS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   480
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   24
            Top             =   1560
            Width           =   2055
         End
         Begin VB.CommandButton Command7 
            BackColor       =   &H00FFFFC0&
            Caption         =   "RECEIPT && PAYMENT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   480
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   23
            Top             =   1080
            Width           =   2055
         End
         Begin VB.CommandButton Command42 
            BackColor       =   &H00FFFFC0&
            Caption         =   "CHEQUE AUDIT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   480
            MaskColor       =   &H00E0E0E0&
            Style           =   1  'Graphical
            TabIndex        =   22
            Top             =   3000
            Width           =   2055
         End
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "PAYMENTS"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   600
         TabIndex        =   105
         Top             =   6840
         Width           =   2655
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "RECEIPTS"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   600
         TabIndex        =   104
         Top             =   7320
         Width           =   2655
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "OTHERS"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   600
         TabIndex        =   103
         Top             =   7920
         Width           =   2655
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "REPORTS"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   600
         TabIndex        =   102
         Top             =   8400
         Width           =   2655
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "ACCOUNTS"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   600
         TabIndex        =   101
         Top             =   9000
         Width           =   2655
      End
      Begin VB.Label D 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Label8"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   615
         Left            =   16320
         TabIndex        =   100
         Top             =   6840
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.Label T 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Label8"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   615
         Left            =   16320
         TabIndex        =   99
         Top             =   7800
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.Label H 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Label8"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   615
         Left            =   16320
         TabIndex        =   98
         Top             =   8760
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "EXIT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   600
         TabIndex        =   97
         Top             =   9960
         Width           =   2655
      End
      Begin VB.Label C 
         BackStyle       =   0  'Transparent
         Caption         =   "CLEAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   600
         TabIndex        =   96
         Top             =   9480
         Width           =   2655
      End
      Begin VB.Label TXTDATE 
         Alignment       =   2  'Center
         BackColor       =   &H00004000&
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   10320
         TabIndex        =   95
         Top             =   120
         Width           =   2895
      End
      Begin VB.Label TXTTIME 
         Alignment       =   2  'Center
         BackColor       =   &H00004000&
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   10320
         TabIndex        =   94
         Top             =   720
         Width           =   2895
      End
      Begin VB.Label TXTWEEK 
         Alignment       =   2  'Center
         BackColor       =   &H00004000&
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   10320
         TabIndex        =   93
         Top             =   1320
         Width           =   2895
      End
      Begin VB.Label LBLUSR 
         Alignment       =   2  'Center
         BackColor       =   &H00004000&
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   13680
         TabIndex        =   92
         Top             =   120
         Width           =   2895
      End
      Begin VB.Label LBLSYS 
         Alignment       =   2  'Center
         BackColor       =   &H00004000&
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   13680
         TabIndex        =   91
         Top             =   720
         Width           =   2895
      End
      Begin VB.Image Image1 
         Height          =   1770
         Left            =   120
         Picture         =   "main.frx":C0E3
         Stretch         =   -1  'True
         Top             =   240
         Width           =   1875
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00004000&
         Caption         =   "RADHA AMMAAL FINANCE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   36
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   1935
         Left            =   2520
         TabIndex        =   90
         Top             =   120
         Width           =   7575
      End
   End
End
Attribute VB_Name = "main"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long

Private Function Get_CompName() As String
    ' Returns the name of the loCAL computer.
    Dim BUFFER As String * 512, Length As Long
    Length = Len(BUFFER)
    If GetComputerName(BUFFER, Length) Then
        ' this API returns non-zero if successful,
        ' and modifies the length argument
        COMPNAM = Left(BUFFER, Length)
        '1 RATSERVER (MAIN)
        '2 RAT-PC (JAI SHANKAR)
        '3 ABCD (JAI SHANKAR NEAR)
        '4 RAT (TV DOWN)
    End If
End Function

Private Sub cmdnew_Click()
Me.MousePointer = 11
frmentry.Show
Me.MousePointer = 1
End Sub

Private Sub cmdold_Click()
Me.MousePointer = 11
FRMEXTRA.Show
Me.MousePointer = 1
End Sub

Private Sub cmdrepay_Click()
Me.MousePointer = 11
FRMPAY.Show
Me.MousePointer = 1
End Sub

Private Sub extra_Click()
Me.MousePointer = 11
FRMEXTRA.Show
Me.MousePointer = 1

End Sub

Private Sub area_Click()
Me.MousePointer = 11
frmarea.Show
Me.MousePointer = 1

End Sub

Private Sub dueent_Click()
Me.MousePointer = 11
FRMDUE.Show
Me.MousePointer = 1


End Sub

Private Sub act_Click()
Me.MousePointer = 11
frmtrn.Show
Me.MousePointer = 1

End Sub

Private Sub CMDACCOUNT_Click()

End Sub


Private Sub cmdbalance_Click()

End Sub

Private Sub acwd_Click()
Me.MousePointer = 11
frmsep.Show
Me.MousePointer = 1

End Sub

Private Sub acwdet_Click()
FRMACDET.Show

End Sub

Private Sub ar_Click()
Me.MousePointer = 11
frmaudit.Show

Me.MousePointer = 1
End Sub

Private Sub awl_Click()
Me.MousePointer = 11
FRMACDET.Show
Me.MousePointer = 1
End Sub

Private Sub bne_Click()
Me.MousePointer = 11
FRMBROKER.Show
Me.MousePointer = 1

End Sub

Private Sub BR_Click()
Me.MousePointer = 11
frmbrokerrep.Show
Me.MousePointer = 1


End Sub

Private Sub brlist_Click()
Me.MousePointer = 11
frmbrlist.Show

Me.MousePointer = 1

End Sub

Private Sub ca_Click()
Me.MousePointer = 11
frmLogin.Show
Me.MousePointer = 1

End Sub

Private Sub cmddaybook_Click()


End Sub

Private Sub cmdins_Click()


End Sub

Private Sub cmdmake_Click()

End Sub

Private Sub CMDPENDING_Click()


End Sub

Private Sub CMDPERSONAL_Click()


End Sub



Private Sub cmdprn_Click()

End Sub


Private Sub CMDEARCH_Click()

End Sub

Private Sub CMDearch2_Click()

End Sub

Private Sub CMDep_Click()

End Sub

Private Sub CMDHARE_Click()

End Sub







Private Sub CMDAL_Click()

End Sub

Private Sub C_Click()
Call MDLLBL.ENABLEL
End Sub

Private Sub CMDACPER_Click()
frmacper.Show
End Sub

Private Sub CMDATMCOL_Click()
FRMATMCOL.Show
End Sub

Private Sub CMDATMPEN_Click()
On Local Error Resume Next
Dim CMD As New Command
CMD.ActiveConnection = de.cn

CMD.CommandText = "select * from ATMSTS  where STS='OUT' ORDER BY TYPE,ACNO,ODAT "
Set REPATM.DataSource = CMD.Execute
REPATM.Sections(2).Controls("LBLnam").Caption = "ALL PENDING"
REPATM.Show

End Sub

Private Sub CMDAUDITOR_Click()
frmrepDUETO.Show

End Sub

Private Sub CMDBRREP_Click()
frmbrokerrep.Show
End Sub

Private Sub CMDCHQACNOREP_Click()
FRMCHQACNOREP.Show
End Sub

Private Sub CMDEMP_Click()
FRMEMPLOYEE.Show

End Sub

Private Sub CMDEMPREP_Click()
FRMEMPREP.Show

End Sub

Private Sub CMDCHQAC_Click()
On Local Error Resume Next
Dim CMD As New Command
CMD.ActiveConnection = de.cn
'CMD.CommandText = "SELECT ROWNUM,ACNO,TYPE,HNAME,ATMNO,BN,ATMPIN,BAL,AMT,AC,TY FROM (select A.ACNO,A.TYPE,A.HNAME,A.ATMNO,A.BN,A.ATMPIN,A.BAL,B.AMT,B.ACNO AS AC,B.TYPE AS TY from NEWENTRY  A,INTEREST B where A.STS='T' and (A.ATMPIN<>'0' AND A.ATMPIN<>' ' AND A.ATMPIN IS NOT NULL) AND B.ACNO=A.ACNO AND B.TYPE=A.TYPE AND B.SLNO=2  ORDER BY BN,TYPE,ACNO) ORDER BY ROWNUM"
CMD.CommandText = "SELECT ROWNUM,ACNO,TYPE,HNAME,BAL,AMT,AC,TY,DTO,DDT FROM (select A.ACNO,A.TYPE,A.HNAME,A.BAL,B.AMT,B.ACNO AS AC,B.TYPE AS TY,C.BAL AS DTO,LPAD(B.DUEDT,2) AS DDT from NEWENTRY  A,INTEREST B,DUETOREC C where C.CSTS='C' AND C.ACNO=A.ACNO AND A.TYPE=C.DUETYP AND A.STS='T' and (A.RECTYP='CHQ') AND B.ACNO=A.ACNO AND B.TYPE=A.TYPE AND B.SLNO=2  ORDER BY BN,TYPE,ACNO) ORDER BY ROWNUM"
Set REPCHQAC.DataSource = CMD.Execute
'REPCHQAC.Sections(2).Controls("LBLnam").Caption = Trim(TXTTYPE.Text) + " - " + Trim(TXTACNO.Text) + " - " + Trim(txthname.Text)
REPCHQAC.Show

End Sub

Private Sub CMDCHQREP_Click()
FRMCHQREP.Show
End Sub

Private Sub CMDCLSBAL_Click()
FRMCLSBALREP.Show
End Sub

Private Sub CMDCOINREP_Click()
FRMCTREP.Show
End Sub

Private Sub CMDCOLREP_Click()
FRMCOLREP.Show
End Sub

Private Sub CMDDDUEDT_Click()
FRMDUEREP.Show
End Sub

Private Sub CMDEMPADV_Click()
FRMWRADV.Show
End Sub

Private Sub CMDHH_Click()
If Trim(fmlogin.txtUser.Text) <> "DRS" And Trim(fmlogin.txtUser.Text) <> "DRS" Then Exit Sub

FRMHH.Show
End Sub

Private Sub CMDJLAR_Click()
FRMJLREPAREA.Show
End Sub

Private Sub CMDJLIND_Click()
FRMREPJL.Show
End Sub

Private Sub CMDJLNEW_Click()
FRMJLNEW.Show
End Sub

Private Sub CMDJLREC_Click()
FRMJLREC.Show
End Sub

Private Sub CMDMSGREP_Click()
FRMMSGREP.Show
End Sub

Private Sub CMDPBPEND_Click()
On Local Error Resume Next
Dim CMD As New Command
CMD.ActiveConnection = de.cn


CMD.CommandText = "select * from PBSTS  where STS='OUT' ORDER BY TYPE,ACNO,ODAT "
Set REPATM.DataSource = CMD.Execute
REPATM.Sections(2).Controls("LBLnam").Caption = "ALL PASS BOOK PENDING"
REPATM.Sections(2).Controls("LBLTIT").Caption = "PASS BOOK PENDING"
REPATM.Show

End Sub

Private Sub CMDPINREP_Click()
FRMATMREP.Show
End Sub

Private Sub CMDPR_Click()
On Local Error Resume Next
Dim INPT, INPT1, SN As Boolean
If Trim(fmlogin.txtUser.Text) <> "a" And Trim(fmlogin.txtUser.Text) <> "KJ" And Trim(fmlogin.txtUser.Text) <> "DPS" And Trim(fmlogin.txtUser.Text) <> "DRS" And Trim(fmlogin.txtUser.Text) <> "DRP" And Trim(fmlogin.txtUser.Text) <> "DPT" Then Exit Sub
INPT = InputBox("Please Enter Transfer Amount", "Transfer Amount", "0")
 If Val(INPT) = 0 Then Exit Sub
If MsgBox("Sure Transfer?....", vbYesNo + 32) = vbNo Then Exit Sub
If SYSNAM = "PAYSYS" Then
SYSNAM = "PAYSYS"
TCSYSNAM = "RECSYS"
SN = False
ElseIf SYSNAM = "RECSYS" Then

INPTA = InputBox("This is Not PAYSYS. Please Enter PASSWORD", "PASSWORD")
If INPTA = "" Or INPTA <> "TRAKEY" Then Exit Sub
SYSNAM = "PAYSYS"
TCSYSNAM = "RECSYS"
SN = True
LBLRPSYS.Caption = "PAYSYS"
Else
Exit Sub
End If

LGEX = 0
formcoin.TXTACNO.Text = 0
formcoin.TXTTYPE.Text = "TRNSFR"
formcoin.txtmainamt.Text = ""
formcoin.txtmainamtrec.Text = ""
formcoin.txtmainamtpay.Text = Val(INPT)
formcoin.RP.Caption = "Payment"

formcoin.TXTNAME.Text = "frmmis"
If Val(LGEX) = 1 Then
Unload formcoin
Exit Sub
End If
formcoin.Show
End Sub

Private Sub CMDREF_Click()
Call DGCL

If fmlogin.txtUser.Text = "DRS" Then CLSACGRD

End Sub

Private Sub CMDREGDOC_Click()
FRMREGDOC.Show
End Sub

Private Sub CMDREMREP_Click()
FRMREPREM.Show
End Sub

Private Sub CMDRGREP_Click()
FRMRGREP.Show
End Sub

Private Sub CMDRP_Click()
On Local Error Resume Next
Dim INPT, INPT1, SN As Boolean
INPT = InputBox("Please Enter Transfer Amount", "Transfer Amount", "0")
If Val(INPT) = 0 Then Exit Sub
If MsgBox("Sure Transfer?....", vbYesNo + 32) = vbNo Then Exit Sub
If SYSNAM = "RECSYS" Then
'SYSNAM = "RECSYS"
TCSYSNAM = "PAYSYS"
SN = False
ElseIf SYSNAM = "PAYSYS" Then

INPTA = InputBox("This is Not RECSYS. Please Enter PASSWORD", "PASSWORD")
If INPTA = "" Or INPTA <> "TRAKEY" Then Exit Sub
SYSNAM = "RECSYS"
TCSYSNAM = "PAYSYS"
SN = True
LBLRPSYS.Caption = "RECSYS"
Else
Exit Sub
End If

LGEX = 0
formcoin.TXTACNO.Text = 0
formcoin.TXTTYPE.Text = "TRNSFR"
formcoin.txtmainamt.Text = ""
formcoin.txtmainamtrec.Text = ""
formcoin.txtmainamtpay.Text = Val(INPT)
formcoin.RP.Caption = "Payment"

formcoin.TXTNAME.Text = "frmmis"
If Val(LGEX) = 1 Then
Unload formcoin
Exit Sub
End If
formcoin.Show

End Sub

Private Sub CMDRPOREPORT_Click()
frmbrokerrep.Show

End Sub

Private Sub CMDSEA_Click()
frmsearch.Show
End Sub

Private Sub CMDsgfNEW_Click()
frmsgfnew.Show
End Sub

Private Sub CMDsgfREC_Click()
frmsgfrec.Show
End Sub

Private Sub CMDWRADVREP_Click()
FRMWRADVREP.Show
End Sub

Private Sub CMRREMSEA_Click()
FRMREMSEA.Show
End Sub

Private Sub Command1_Click()
Me.MousePointer = 11
frmrat.Show
Me.MousePointer = 1

End Sub

Private Sub Command10_Click()
Me.MousePointer = 11
frmdaysheet.Show
Me.MousePointer = 1
End Sub

Private Sub Command11_Click()
frmpl.Show

End Sub

Private Sub Command12_Click()
frmbalance.Show

End Sub

Private Sub Command13_Click()
Call MDLLBL.ENABLEL

End Sub

Private Sub Command14_Click()
FRMDUEBYREC.Show

End Sub

Private Sub Command15_Click()
FRMDUEBYNEW.Show

End Sub

Private Sub Command16_Click()
FRMACCOUNT.Show

End Sub

Private Sub Command17_Click()
FRMACDET.Show
End Sub

Private Sub Command18_Click()
FRMMONTHLYREP.Show

End Sub

Private Sub Command19_Click()
FRMMITEMP.Show
End Sub

Private Sub Command20_Click()
'frmdtdue.Show
'FRMGRANTOR.Show
FRMREPMI.Show


End Sub

Private Sub Command21_Click()
frmveh.Show

End Sub

Private Sub Command22_Click()
FRMEXPENSESREP.Show
End Sub

Private Sub Command23_Click()
FRMREPINCOME.Show
End Sub

Private Sub Command24_Click()
FRMDF.Show

End Sub

Private Sub Command25_Click()
FRMDUETOREC.Show

End Sub

Private Sub Command26_Click()
FRMDUETONEW.Show

End Sub

Private Sub Command27_Click()
Me.MousePointer = 11
frmsaiMF.Show
Me.MousePointer = 1
End Sub

Private Sub Command28_Click()
frmreppay.Show

End Sub

Private Sub Command29_Click()
frmrepreceipt.Show
End Sub

Private Sub Command30_Click()
frmrepDUEBY.Show

End Sub

Private Sub Command31_Click()
FRMLOG.Show
End Sub

Private Sub Command32_Click()
repcoin.Show
End Sub

Private Sub Command33_Click()
frmcoinch.Show
End Sub

Private Sub Command34_Click()
frmcoinpw.Show
End Sub

Private Sub Command35_Click()
GURANT.Show
End Sub

Private Sub Command36_Click()
FRMAUDITREP.Show


End Sub

Private Sub Command37_Click()
FRMEANDC.Show

End Sub

Private Sub Command38_Click()
frmgurantor.Show

End Sub


Private Sub Command39_Click()
FRMBANKREP.Show

End Sub

Private Sub Command40_Click()
FRMWF.Show

End Sub

Private Sub Command41_Click()
Me.MousePointer = 11
FRMWFREP.Show
Me.MousePointer = 1
End Sub


Private Sub Command42_Click()
FRMCHQAUDREP.Show
End Sub

Private Sub Command43_Click()
frmpl.Show
Exit Sub
Dim A1 As rdoResultset, B1 As rdoResultset, C1 As rdoResultset, D1 As rdoResultset
Dim DL As rdoResultset, RR As rdoResultset, SAVTYP

'Set DL = RCC.OpenResultset("delete from REPDAYBOOK")
Set RR = RCC.OpenResultset("SELECT DAT,BANKNAME,NVL(SUM(WD),0) AS W,NVL(SUM(dEP),0) AS D FROM IOBSB WHERE BANKNAME='SBI' GROUP BY DAT,BANKNAME ORDER BY DAT,BANKNAME")

Do

Set A1 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC,NVL(SUM(PAYMENT),0) AS PAY FROM DAYBOOK WHERE ACHEAD='BANK A/C' AND DAT='" & RR!DAT & "' AND BOOKMARK='" & RR!BANKNAME & "'")

'MsgBox rr!w & " " & rr!D & " " & A1!rec & " " & A1!pay
If RR!w <> A1!rec Or RR!D <> A1!pay Then
MsgBox RR!DAT & "  " & RR!w & " " & RR!D & " " & A1!rec & " " & A1!pay

End If
'SAVTYP = 1
'Set A1 = RCC.OpenResultset("SELECT NVL(SUM(AMT-REPAMT),0) AS DBL FROM INTEREST WHERE DUEDT<='" & NWDT & "' AND TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)
'If Val(A1!DBL) > 0 Then
'Set B1 = RCC.OpenResultset("SELECT NVL(SUM(AMT),0) AS DAMT FROM INTEREST WHERE TYPE='" & rr!Type & "' AND SLNO=2 AND ACNO=" & rr!ACNO)
'Set C1 = RCC.OpenResultset("SELECT NVL(SUM(BAL),0) AS DTO FROM DUETOREC WHERE  CSTS='C' AND DUETYP='" & rr!Type & "' AND ACNO=" & rr!ACNO)
'
'    If rr!RECTYP <> "CHQ" Then
'    Set D1 = RCC.OpenResultset("SELECT NVL(MAX(ACNO),0) AS MSGAC FROM TBLMSG WHERE STS='T' AND TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)
'
'    If Val(D1!MSGAC) > 0 Then SAVTYP = 0
'
'
'    End If
'
'
'    If SAVTYP = 1 Then Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (TYPE,ACNO,NAME,REC,PAY,TOT,ACHEAD) VALUES('" & rr!Type & "'," & rr!ACNO & ",'" & rr!HNAME & "'," & Val(A1!DBL) & "," & Val(B1!DAMT) & "," & Val(C1!DTO) & ",'" & rr!RECTYP & "')")



'End If

RR.MoveNext
Loop Until RR.EOF
End Sub

Private Sub Command44_Click()
F5.Visible = True
F5.Enabled = True

End Sub

Private Sub Command45_Click()
FRMSAL.Show
End Sub

Private Sub Command5_Click()
frmmisINCOME.Show

End Sub

Private Sub Command6_Click()
frmmis.Show


End Sub

Private Sub de_Click()
FRMDUE.Show

End Sub

Private Sub dr_Click()
FRDUE.Show

End Sub

Private Sub CMDCES_Click()
FRMSES.Show


End Sub

Private Sub Command7_Click()
FRMTRIAL.Show

End Sub

Private Sub Command8_Click()
Me.MousePointer = 11
frmacper.Show
Me.MousePointer = 1

End Sub

Private Sub Command9_Click()
Me.MousePointer = 11
frmbank.Show
Me.MousePointer = 1

End Sub

Private Sub DUELIST_Click()
Me.MousePointer = 11
frmdtdue.Show

Me.MousePointer = 1

End Sub

Private Sub exit_Click()
End

End Sub



Private Sub hda_Click()
Me.MousePointer = 11
frmratarea.Show
Me.MousePointer = 1

End Sub

Private Sub frmmake_Click()

End Sub

Private Sub maimmi_Click()



End Sub

Private Sub CMDMAIN_Click()

End Sub

Private Sub cad_Click()
Me.MousePointer = 11
FRMADDR.Show
Me.MousePointer = 1

End Sub

Private Sub ce_Click()
Me.MousePointer = 11
frmcoinch.Show
Me.MousePointer = 1


End Sub

Private Sub coin_Click()
Me.MousePointer = 11
repcoin.Show
Me.MousePointer = 1

End Sub

Private Sub gd_Click()
Me.MousePointer = 11
GURANT.Show
Me.MousePointer = 1

End Sub

Private Sub id_Click()

End Sub

Private Sub mainbank_Click()


End Sub

Private Sub mainextra_Click()
Me.MousePointer = 11
FRMEXTRA.Show
Me.MousePointer = 1


End Sub

Private Sub mainmipay_Click()


End Sub

Private Sub mainmiss_Click()



End Sub

Private Sub mainpay_Click()


End Sub

Private Sub GLP_Click()
frmreppay.Show

End Sub

Private Sub glr_Click()
frmrepreceipt.Show

End Sub

Private Sub ic_Click()
frmcal.Show


End Sub

Private Sub idt_Click()
Me.MousePointer = 11
frmveh.Show
Me.MousePointer = 1
End Sub

Private Sub mam_Click()


End Sub

Private Sub mod_Click()
Form1.Show

End Sub

Private Sub new_Click()
Me.MousePointer = 11
frmrat.Show
Me.MousePointer = 1
End Sub

Private Sub newc_Click()
Me.MousePointer = 11
frmentry.Show
Me.MousePointer = 1

End Sub

Private Sub old_Click()
Me.MousePointer = 11
FRMEXTRA.Show
Me.MousePointer = 1
End Sub

Private Sub repay_Click()
Me.MousePointer = 11
frmrepay.Show
Me.MousePointer = 1
End Sub

Private Sub Command2_Click()
Me.MousePointer = 11
frmentry.Show
Me.MousePointer = 1

End Sub

Private Sub Command3_Click()
Me.MousePointer = 11
frmsai.Show

Me.MousePointer = 1
End Sub

Private Sub Command4_Click()
Me.MousePointer = 11
FRMMIREC.Show
Me.MousePointer = 1
End Sub

Private Sub repment_Click()
Me.MousePointer = 11
FRMPAY.Show
Me.MousePointer = 1
End Sub

Private Sub sea_Click()
Me.MousePointer = 11
frmsearch.Show
Me.MousePointer = 1

End Sub

Private Sub loc_Click()
FRMLOCKER.Show

End Sub

Private Sub Image4_Click()

End Sub

Private Sub FRMAUDITOR_Click()
FRMAUDITOR.ShowWhatsThis

End Sub

Private Sub DFCP_Click()
FRMDFCONT.Show
End Sub

Private Sub DG_Click()
On Error Resume Next
If Val(DG.Columns(1).Text) = 0 Then Exit Sub
If DG.Columns(0).Text = "MF" Then
frmsaiMF.TXTACNO.Text = DG.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DG.Columns("TYPE").Text
frmsaiMF.Show
ElseIf DG.Columns(0).Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DG.Columns("ACNO").Text
'frmSGFrec.TXTTYPE.Text = DG.Columns("TYPE").Text
frmsgfrec.Show
ElseIf DG.Columns(0).Text = "DF" Then
frmsai.TXTACNO.Text = DG.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DG.Columns("TYPE").Text
frmsai.Show
ElseIf DG.Columns(0).Text = "WF" Then
FRMWFREP.TXTACNO.Text = DG.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DG.Columns("TYPE").Text
FRMWFREP.Show
ElseIf DG.Columns(0).Text = "MI" Then
FRMMIREC.TXTACNO.Text = DG.Columns(1).Text
FRMMIREC.Show
End If

End Sub

Private Sub DGCHQ_Click()
On Error Resume Next
If Val(DGCHQ.Columns(1).Text) = 0 Then Exit Sub
If DGCHQ.Columns(0).Text = "MF" Then
frmsaiMF.TXTACNO.Text = DGCHQ.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DGCHQ.Columns("TYPE").Text
frmsaiMF.Show
ElseIf DGCHQ.Columns(0).Text = "DF" Then
frmsai.TXTACNO.Text = DGCHQ.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DGCHQ.Columns("TYPE").Text
frmsai.Show
ElseIf DGCHQ.Columns(0).Text = "WF" Then
FRMWFREP.TXTACNO.Text = DGCHQ.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DGCHQ.Columns("TYPE").Text
FRMWFREP.Show
ElseIf DGCHQ.Columns(0).Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DGCHQ.Columns("ACNO").Text
'frmSGFrec.TXTTYPE.Text = DGCHQ.Columns("TYPE").Text
frmsgfrec.Show
ElseIf DGCHQ.Columns(0).Text = "MI" Then
FRMMIREC.TXTACNO.Text = DGCHQ.Columns(1).Text
FRMMIREC.Show
End If

End Sub

Private Sub DGCHQDT_DBLClick()
On Error Resume Next
If Val(DGCHQDT.Columns(1).Text) = 0 Then Exit Sub
If DGCHQDT.Columns(0).Text = "MF" Then
frmsaiMF.TXTACNO.Text = DGCHQDT.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DGCHQDT.Columns("TYPE").Text
frmsaiMF.Show
ElseIf DGCHQDT.Columns(0).Text = "DF" Then
frmsai.TXTACNO.Text = DGCHQDT.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DGCHQDT.Columns("TYPE").Text
frmsai.Show
ElseIf DGCHQDT.Columns(0).Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DGCHQDT.Columns("ACNO").Text
'frmSGFREC.TXTTYPE.Text = DGCHQDT.Columns("TYPE").Text
frmsgfrec.Show
ElseIf DGCHQDT.Columns(0).Text = "WF" Then
FRMWFREP.TXTACNO.Text = DGCHQDT.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DGCHQDT.Columns("TYPE").Text
FRMWFREP.Show
ElseIf DGCHQDT.Columns(0).Text = "MI" Then
FRMMIREC.TXTACNO.Text = DGCHQDT.Columns(1).Text
FRMMIREC.Show
End If
End Sub

Private Sub DGCLSAC_Click()
On Error Resume Next
If Val(DGCLSAC.Columns(2).Text) = 0 Then Exit Sub
If DGCLSAC.Columns(1).Text = "MF" Then
frmsaiMF.TXTACNO.Text = DGCLSAC.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DGCLSAC.Columns("TYPE").Text
frmsaiMF.Show
ElseIf DGCLSAC.Columns(1).Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DGCLSAC.Columns("ACNO").Text
'FRMSGREC.TXTTYPE.Text = DGCLSAC.Columns("TYPE").Text
frmsgfrec.Show
ElseIf DGCLSAC.Columns(1).Text = "DF" Then
frmsai.TXTACNO.Text = DGCLSAC.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DGCLSAC.Columns("TYPE").Text
frmsai.Show
ElseIf DGCLSAC.Columns(1).Text = "WF" Then
FRMWFREP.TXTACNO.Text = DGCLSAC.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DGCLSAC.Columns("TYPE").Text
FRMWFREP.Show
End If
End Sub

Private Sub DGDTCLS_dblClick()
On Error Resume Next
If Val(DGDTCLS.Columns(1).Text) = 0 Then Exit Sub
If DGDTCLS.Columns(0).Text = "MF" Then
frmsaiMF.TXTACNO.Text = DGDTCLS.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DGDTCLS.Columns("TYPE").Text
frmsaiMF.Show
ElseIf DGDTCLS.Columns(0).Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DGDTCLS.Columns("ACNO").Text
'frmSGFrec.TXTTYPE.Text = DGDTCLS.Columns("TYPE").Text
frmsgfrec.Show
ElseIf DGDTCLS.Columns(0).Text = "DF" Then
frmsai.TXTACNO.Text = DGDTCLS.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DGDTCLS.Columns("TYPE").Text
frmsai.Show
ElseIf DGDTCLS.Columns(0).Text = "WF" Then
FRMWFREP.TXTACNO.Text = DGDTCLS.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DGDTCLS.Columns("TYPE").Text
FRMWFREP.Show
ElseIf DGDTCLS.Columns(0).Text = "MI" Then
FRMMIREC.TXTACNO.Text = DGDTCLS.Columns(1).Text
FRMMIREC.Show
End If
End Sub

Private Sub DGDUEDTDF_DBLClick()
On Error Resume Next
If Val(DGDUEDTDF.Columns(1).Text) = 0 Then Exit Sub
If DGDUEDTDF.Columns(0).Text = "MF" Then
frmsaiMF.TXTACNO.Text = DGDUEDTDF.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DGDUEDTDF.Columns("TYPE").Text
frmsaiMF.Show
ElseIf DGDUEDTDF.Columns(0).Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DGDUEDTDF.Columns("ACNO").Text
'frmSGFrec.TXTTYPE.Text = DGDUEDTDF.Columns("TYPE").Text
frmsgfrec.Show
ElseIf DGDUEDTDF.Columns(0).Text = "DF" Then
frmsai.TXTACNO.Text = DGDUEDTDF.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DGDUEDTDF.Columns("TYPE").Text
frmsai.Show
ElseIf DGDUEDTDF.Columns(0).Text = "WF" Then
FRMWFREP.TXTACNO.Text = DGDUEDTDF.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DGDUEDTDF.Columns("TYPE").Text
FRMWFREP.Show
ElseIf DGDUEDTDF.Columns(0).Text = "MI" Then
FRMMIREC.TXTACNO.Text = DGDUEDTDF.Columns(1).Text
FRMMIREC.Show
End If

End Sub

Private Sub DGDUEDTMF_DblClick()
On Error Resume Next
If Val(DGDUEDTMF.Columns(1).Text) = 0 Then Exit Sub
If DGDUEDTMF.Columns(0).Text = "MF" Then
frmsaiMF.TXTACNO.Text = DGDUEDTMF.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DGDUEDTMF.Columns("TYPE").Text
frmsaiMF.Show
ElseIf DGDUEDTMF.Columns(0).Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DGDUEDTMF.Columns("ACNO").Text
'frmSGFrec.TXTTYPE.Text = DGDUEDTMF.Columns("TYPE").Text
frmsgfrec.Show
ElseIf DGDUEDTMF.Columns(0).Text = "DF" Then
frmsai.TXTACNO.Text = DGDUEDTMF.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DGDUEDTMF.Columns("TYPE").Text
frmsai.Show
ElseIf DGDUEDTMF.Columns(0).Text = "WF" Then
FRMWFREP.TXTACNO.Text = DGDUEDTMF.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DGDUEDTMF.Columns("TYPE").Text
FRMWFREP.Show
ElseIf DGDUEDTMF.Columns(0).Text = "MI" Then
FRMMIREC.TXTACNO.Text = DGDUEDTMF.Columns(1).Text
FRMMIREC.Show
End If
End Sub

Private Sub DGDUEDTWF_Click()
On Error Resume Next
If Val(DGDUEDTWF.Columns(1).Text) = 0 Then Exit Sub
If DGDUEDTWF.Columns(0).Text = "MF" Then
frmsaiMF.TXTACNO.Text = DGDUEDTWF.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DGDUEDTWF.Columns("TYPE").Text
frmsaiMF.Show
ElseIf DGDUEDTWF.Columns(0).Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DGDUEDTWF.Columns("ACNO").Text
'frmSGFrec.TXTTYPE.Text = DGDUEDTWF.Columns("TYPE").Text
frmsgfrec.Show
ElseIf DGDUEDTWF.Columns(0).Text = "DF" Then
frmsai.TXTACNO.Text = DGDUEDTWF.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DGDUEDTWF.Columns("TYPE").Text
frmsai.Show
ElseIf DGDUEDTWF.Columns(0).Text = "WF" Then
FRMWFREP.TXTACNO.Text = DGDUEDTWF.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DGDUEDTWF.Columns("TYPE").Text
FRMWFREP.Show
ElseIf DGDUEDTWF.Columns(0).Text = "MI" Then
FRMMIREC.TXTACNO.Text = DGDUEDTWF.Columns(1).Text
FRMMIREC.Show
End If
End Sub

Private Sub Label3_Click()
lblname = ""
lblname = "PAYMENTS"
Call MDLLBL.LBLENABLE
End Sub

Private Sub Label4_Click()
lblname = ""
lblname = "RECEIPTS"
Call MDLLBL.LBLENABLE

End Sub

Private Sub Label5_Click()
lblname = ""
lblname = "OTHERS"
Call MDLLBL.LBLENABLE

End Sub

Private Sub Label6_Click()
lblname = ""
lblname = "REPORTS"
Call MDLLBL.LBLENABLE

End Sub

Private Sub Label7_Click()
Dim i
'i = InputBox("ENTER PASSWORD !", Password)
'If i = "RTACCOUNTS" Then
'lblname = ""
'lblname = "ACCOUNTS"
'Call MDLLBL.LBLENABLE
'Else
'MsgBox "INVALIED PASSWORD !!"
'Call MDLLBL.ENABLEL
'End If
FRMLOGACC.Show

End Sub

Private Sub Label8_Click()
End
End Sub
Private Sub DGCL()
CMD.CommandText = "SELECT * FROM TBLMSG WHERE STS='T' AND GDATE<='" & Format(Now, "DD-MMM-YY") & "'  ORDER BY GDATE,ACNO,DAT  "
'CMD.CommandText = "SELECT A.SLNO AS REGSL,B.SALNO AS SALDETSALNO,C.SALNO AS SALVSALNO FROM REGINSV A,SALDET B,SALV C WHERE A.REGDAT>='TXTFROMDT.Value'  AND A.REGDAT<='TXTTODT.Value' AND B.SALNO=A.SLNO AND C.SALNO=A.SLNO  AND B.REGNO=0 ORDER BY REGSL"

Set DG.DataSource = CMD.Execute

DG.Refresh


'Set CMD = New Command
'CMD11.ActiveConnection = de.cn

CMD.CommandText = "SELECT * FROM CHQ WHERE (STS='DEPOSIT' OR STS='UNCLAIM') AND CHQDT<='" & Format(Now, "DD-MMM-YY") & "' ORDER BY CHQDT,SLNO"

Set DGCHQ.DataSource = CMD.Execute
DGCHQ.Refresh
'Exit Sub
CHQDUDTACGRD
'CMD.CommandText = "SELECT ROWNUM,ACNO,TYPE,HNAME,BAL,AMT,AC,TY,DTO,DDT FROM (select A.ACNO,A.TYPE,A.HNAME,A.BAL,B.AMT,B.ACNO AS AC,B.TYPE AS TY,C.BAL AS DTO,LPAD(B.DUEDT,2) AS DDT from NEWENTRY  A,INTEREST B,DUETOREC C where LPAD(B.DUEDT,2)='" & Left(NWDT, 2) & "' AND C.CSTS='C' AND C.ACNO=A.ACNO AND A.TYPE=C.DUETYP AND A.STS='T' and (A.RECTYP='CHQ') AND B.ACNO=A.ACNO AND B.TYPE=A.TYPE AND B.SLNO=2  ORDER BY BN,TYPE,ACNO) ORDER BY ROWNUM"
CMD.CommandText = "SELECT * FROM REPDAYBOOK  WHERE ACHEAD='CHQ' ORDER BY TYPE,ACNO"

Set DGCHQDT.DataSource = CMD.Execute
DGCHQDT.Refresh

CMD.CommandText = "SELECT * FROM REPDAYBOOK WHERE ACHEAD<>'CHQ' AND ACHEAD<>'DTCLS' AND TYPE='DF' ORDER BY TYPE,ACNO"

Set DGDUEDTDF.DataSource = CMD.Execute
DGDUEDTDF.Refresh

CMD.CommandText = "SELECT * FROM REPDAYBOOK WHERE ACHEAD<>'CHQ' AND ACHEAD<>'DTCLS' AND (TYPE='MF' OR TYPE='RAF') ORDER BY TYPE,ACNO"

Set DGDUEDTMF.DataSource = CMD.Execute
DGDUEDTMF.Refresh

CMD.CommandText = "SELECT * FROM REPDAYBOOK WHERE ACHEAD<>'CHQ' AND ACHEAD<>'DTCLS' AND TYPE='WF' ORDER BY TYPE,ACNO"

Set DGDUEDTWF.DataSource = CMD.Execute
DGDUEDTWF.Refresh

CMD.CommandText = "SELECT * FROM REPDAYBOOK WHERE ACHEAD='DTCLS' ORDER BY TYPE,ACNO"

Set DGDTCLS.DataSource = CMD.Execute
DGDTCLS.Refresh

End Sub
Private Sub CHQDUDTACGRD()
On Local Error Resume Next
Dim A1 As rdoResultset, B1 As rdoResultset, C1 As rdoResultset, D1 As rdoResultset, E1 As rdoResultset, DL As rdoResultset, SAVTYP
Dim RR As rdoResultset, RR1 As rdoResultset
Set DL = RCC.OpenResultset("delete from REPDAYBOOK")
Set RR = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE (BAL>0 OR STS='T')")

Do
SAVTYP = 1
Set A1 = RCC.OpenResultset("SELECT NVL(SUM(AMT-REPAMT),0) AS DBL FROM INTEREST WHERE DUEDT<='" & NWDT & "' AND TYPE='" & RR!Type & "' AND ACNO=" & RR!ACNO)
If Val(A1!DBL) > 0 Then
Set B1 = RCC.OpenResultset("SELECT NVL(SUM(AMT),0) AS DAMT FROM INTEREST WHERE TYPE='" & RR!Type & "' AND SLNO=2 AND ACNO=" & RR!ACNO)
Set C1 = RCC.OpenResultset("SELECT NVL(SUM(BAL),0) AS DTO FROM DUETOREC WHERE  CSTS='C' AND DUETYP='" & RR!Type & "' AND ACNO=" & RR!ACNO)

    If RR!RECTYP <> "CHQ" Then
    Set D1 = RCC.OpenResultset("SELECT NVL(MAX(ACNO),0) AS MSGAC FROM TBLMSG WHERE STS='T' AND TYPE='" & RR!Type & "' AND ACNO=" & RR!ACNO)
    
    If Val(D1!MSGAC) > 0 Then SAVTYP = 0
    
    
    End If

    
    If SAVTYP = 1 And RR!Type <> "DF" Then Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (TYPE,ACNO,NAME,REC,PAY,TOT,ACHEAD) VALUES('" & RR!Type & "'," & RR!ACNO & ",'" & RR!HNAME & "'," & Val(A1!DBL) & "," & Val(B1!DAMT) & "," & Val(C1!DTO) & ",'" & RR!RECTYP & "')")

Set E1 = RCC.OpenResultset("SELECT NVL(SUM(AMT-REPAMT),0) AS BAL FROM INTEREST WHERE TYPE='" & RR!Type & "' AND DUEDT<='" & NWDT & "' AND ACNO=" & Val(RR!ACNO) & " AND SLNO=(SELECT MAX(SLNO) FROM INTEREST WHERE TYPE='" & RR!Type & "' AND ACNO=" & Val(RR!ACNO) & ")")
'If Val(E1!BAL) > 0 Then Set DL = RCC.OpenResultset("insert into REPDAYBOOK1 (SLNO,ACNO,TYPE,NAME,ACHEAD,SUBHEAD,REC,PAY) values(" & SL & "," & RR1!ACNO & ",'" & RR1!Type & "','" & RR1!HNAME & "','" & RR1!LSO & "','" & RR1!ASS & "'," & RR1!PURAMT & "," & RR1!actamt & ")"): SL = SL + 1
    If Val(E1!BAL) > 0 Then Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (TYPE,ACNO,NAME,REC,PAY,TOT,ACHEAD) VALUES('" & RR!Type & "'," & RR!ACNO & ",'" & RR!HNAME & "'," & Val(A1!DBL) & "," & Val(B1!DAMT) & "," & Val(C1!DTO) & ",'DTCLS')")

End If

RR.MoveNext
Loop Until RR.EOF

Set RR = Nothing
Set RR1 = Nothing
Set A1 = Nothing
Set B1 = Nothing
Set C1 = Nothing

Set RR = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='DF' AND STS='T' ORDER BY acno")
Do

Set RR1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE TYPE='DF' AND ACNO=" & RR!ACNO & " AND RECEIPT>0 AND ACHEAD='DF LOAN A/C' ORDER BY DAT DESC")
Set A1 = RCC.OpenResultset("SELECT NVL(SUM(AMT-REPAMT),0) AS DBL FROM INTEREST WHERE DUEDT<='" & NWDT & "' AND TYPE='" & RR!Type & "' AND ACNO=" & RR!ACNO)
Set B1 = RCC.OpenResultset("SELECT NVL(SUM(AMT),0) AS DAMT FROM INTEREST WHERE TYPE='" & RR!Type & "' AND SLNO=2 AND ACNO=" & RR!ACNO)
Set C1 = RCC.OpenResultset("SELECT NVL(SUM(BAL),0) AS DTO FROM DUETOREC WHERE  CSTS='C' AND DUETYP='" & RR!Type & "' AND ACNO=" & RR!ACNO)

RDT = NWDT
If RR1.EOF = False Then
RDT = Format(RR1!DAT, "DD-MMM-YY")
    If DateDiff("D", RDT, NWDT) > 4 Then
    
        'Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,ACNO,NAME,TYPE,ACHEAD,TOT,REC,PAY,DAT,PAR,SUBHEAD) VALUES(" & SL & "," & RR!ACNO & ",'" & RR!HNAME & "','" & RR!HAREA & "','" & RR!HPH & "'," & DateDiff("D", RDT, NWDT) & "," & RR3!BAL & "," & RR4!Bint & ",'" & RR5!DDT & "','" & msg & "','" & MSGDT & "')")
        Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (TYPE,ACNO,NAME,REC,PAY,TOT,ACHEAD) VALUES('" & RR!Type & "'," & RR!ACNO & ",'" & RR!HNAME & "'," & Val(A1!DBL) & "," & Val(B1!DAMT) & "," & Val(C1!DTO) & ",'5DAYSABV')")

    End If
End If
RR.MoveNext
Loop Until RR.EOF




End Sub
Private Sub CLSACGRD()

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select ROWNUM,CLSDT,TYPE,ACNO,REG,CHNO,HAREA,HNAME from (select A.CLSDT,A.TYPE,A.ACNO,B.HNAME,B.HAREA,B.CHNO,B.REG from CLSAC A,NEWENTRY B WHERE A.ACNO=B.ACNO AND A.TYPE=B.TYPE AND A.STS<>'Green' and A.STS<>'Red' order by A.CLSDT,A.TYPE,A.ACNO)"
Set DGCLSAC.DataSource = CMD.Execute
DGCLSAC.Refresh
DGCLSAC.Visible = True
CMDRGREP.Visible = True
End Sub
Private Sub MDIForm_Load()
On Local Error Resume Next
de.cn.Open "DSN=dsnrtMF;driver=addrivernoprompt,RSN=COIN;", "RTmf", "SAI_BABA"
If de1.cn1.State <> 0 Then de1.cn1.Close
'Else
'End If
LBLUSR.Caption = fmlogin.txtUser.Text
Get_CompName
SYSNAM = "PAYSYS"
If fmlogin.txtUser = "AN" Then SYSNAM = "RECSYS"
LBLSYS = SYSNAM
Call MDLLBL.ENABLEL
MDL.rdoconn
Get_CompName
'MsgBox COMPNAM
Set SD = CreateObject("ADODB.Recordset")
Set DBCon = CreateObject("ADODB.Connection")
DBCon.Open "Provider=OraOLEDB.Oracle;Data Source=" & IIf(COMPNAM <> "MADHU", "ORCDRS", "DELLLAP") & ";User ID=rtmf;Password=sai_baba;"

'Exit Sub
If MsgBox("MAIN LIST?", vbYesNo + vbDefaultButton2) = vbYes Then Call DGCL

If fmlogin.txtUser.Text = "DRS" Then CLSACGRD

             dwLCID = GetSystemDefaultLCID()
         If SetLocaleInfo(dwLCID, LOCALE_SSHORTDATE, "dd-MMM-yyyy") _
            = False Then
            MsgBox "Failed"
            Exit Sub
         End If
         PostMessage HWND_BROADCAST, WM_SETTINGCHANGE, 0, 0

End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
On Error Resume Next
de.cn.Close

End

End Sub

Private Sub MID_Click()
formmi.Show

End Sub

Private Sub midi_Click()
Me.MousePointer = 11
FRMPAY.Show
Me.MousePointer = 1

End Sub

Private Sub midiarea_Click()
FRMAREA1.Show

End Sub

Private Sub midinew_Click()
Me.MousePointer = 11
frmentry.Show
Me.MousePointer = 1
End Sub

Private Sub mie_Click()

End Sub

Private Sub miexp_Click()
Me.MousePointer = 11
frmmis.Show
Me.MousePointer = 1
End Sub

Private Sub mm_Click()
frmmake.Show
End Sub

Private Sub MODIFY_Click()
Me.MousePointer = 11
frmacper.Show
Me.MousePointer = 1

End Sub

Private Sub odd_Click()
'Dim I
'I = InputBox("ENTER PASSWORD?", "PASSWORD")
'If I = "DAYDEL" Then
'Me.MousePointer = 11
'frmdaydel.Show
'Me.MousePointer = 1
'Else
'MsgBox "WRONG PASSWORD", vbOKOnly
'
'main.Show
'End If

End Sub

Private Sub msg_Click()
FRMMSG.Show

End Sub

Private Sub p6_Click()

End Sub

Private Sub plog_Click()
'FRMLOGIN2.Show
'.Show

End Sub

Private Sub ratdet_Click()
frmratdet.Show

End Sub

Private Sub ratrtarea_Click()
frmarea.Show

End Sub

Private Sub rp_Click()
Me.MousePointer = 11
frmsep.Show
Me.MousePointer = 1

End Sub

Private Sub sal_Click()
Me.MousePointer = 11
repareawise.Show
Me.MousePointer = 1

End Sub

Private Sub sh_Click()
Me.MousePointer = 11
frmshare.Show
Me.MousePointer = 1

End Sub


Private Sub Timer1_Timer()
txtdate.Caption = Format(Now, "DD-MMM-YY")
TXTTIME.Caption = Format(Now, "HH:MM:SS AM/PM")
TXTWEEK.Caption = Format(Now, "DDDD")
'DGCL
End Sub

Private Sub Timer2_Timer()
LBLDATE.Caption = Format(Date, "DD-MMM-YY")
LBLWEEK.Caption = Format(Date, "DDDD")
LBLTIME.Caption = Format(time, "HH:MM:SS AM/PM")
End Sub

