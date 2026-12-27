VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FRMDUEBYREC 
   BackColor       =   &H00004080&
   Caption         =   "DUE BY RECEIPT"
   ClientHeight    =   10095
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15870
   LinkTopic       =   "Form1"
   ScaleHeight     =   10095
   ScaleWidth      =   15870
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin VB.TextBox TXTGR 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   615
      Left            =   6480
      Locked          =   -1  'True
      TabIndex        =   47
      TabStop         =   0   'False
      Top             =   1920
      Visible         =   0   'False
      Width           =   7095
   End
   Begin VB.TextBox TXTNAME 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   615
      Left            =   6000
      Locked          =   -1  'True
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   120
      Width           =   7575
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFC0C0&
      Height          =   1695
      Left            =   120
      TabIndex        =   16
      Top             =   4560
      Width           =   16845
      Begin VB.TextBox TXTTTODT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   5640
         Locked          =   -1  'True
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   990
         Width           =   1815
      End
      Begin VB.TextBox TXTTFROMDT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   5640
         Locked          =   -1  'True
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   270
         Width           =   1815
      End
      Begin VB.TextBox TXTTOLDINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   240
         Width           =   1935
      End
      Begin VB.TextBox TXTTTOTINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   14160
         Locked          =   -1  'True
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   960
         Width           =   2295
      End
      Begin VB.TextBox TXTTTOTAL 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   14160
         Locked          =   -1  'True
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   240
         Width           =   2295
      End
      Begin VB.TextBox TXTTDAYS 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   1920
         Locked          =   -1  'True
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   960
         Width           =   1575
      End
      Begin VB.TextBox TXTTNEWINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   960
         Width           =   1935
      End
      Begin VB.TextBox TXTTAMT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   1920
         Locked          =   -1  'True
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TO DATE"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   15
         Left            =   3600
         TabIndex        =   32
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "FROM DT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   14
         Left            =   3600
         TabIndex        =   30
         Top             =   360
         Width           =   1530
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DAYS"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   13
         Left            =   720
         TabIndex        =   28
         Top             =   1057
         Width           =   900
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TOT INT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   12
         Left            =   12600
         TabIndex        =   26
         Top             =   1050
         Width           =   1365
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL  AMOUNT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   8
         Left            =   11280
         TabIndex        =   24
         Top             =   360
         Width           =   2820
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OLD INT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   7
         Left            =   7560
         TabIndex        =   22
         Top             =   330
         Width           =   1395
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NEW INT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   4
         Left            =   7560
         TabIndex        =   20
         Top             =   1050
         Width           =   1455
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT "
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   3
         Left            =   240
         TabIndex        =   18
         Top             =   360
         Width           =   1620
      End
   End
   Begin MSDataGridLib.DataGrid DUEGRID 
      Bindings        =   "FRMDUEBYREC11.frx":0000
      Height          =   4095
      Left            =   120
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   6360
      Width           =   20055
      _ExtentX        =   35375
      _ExtentY        =   7223
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16053441
      ForeColor       =   8388863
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
      ColumnCount     =   22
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
         DataField       =   "ACTDT"
         Caption         =   "ACTDT"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/M/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "PRINCIPLE"
         Caption         =   "OB"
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
         DataField       =   "PAY"
         Caption         =   "RECEIPT"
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
         DataField       =   "REPDT"
         Caption         =   "REPDT"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "d/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column10 
         DataField       =   "REC"
         Caption         =   "PAYMENT"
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
      BeginProperty Column12 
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
      BeginProperty Column13 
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
      BeginProperty Column16 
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
      BeginProperty Column17 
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
      BeginProperty Column18 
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
      BeginProperty Column19 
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
      BeginProperty Column20 
         DataField       =   "USR"
         Caption         =   "USR"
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
         DataField       =   "DET"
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
            Locked          =   -1  'True
            ColumnWidth     =   1289.764
         EndProperty
         BeginProperty Column06 
            Locked          =   -1  'True
            ColumnWidth     =   1154.835
         EndProperty
         BeginProperty Column07 
            Locked          =   -1  'True
            ColumnWidth     =   1590.236
         EndProperty
         BeginProperty Column08 
            Locked          =   -1  'True
            ColumnWidth     =   1349.858
         EndProperty
         BeginProperty Column09 
            Locked          =   -1  'True
            ColumnWidth     =   1379.906
         EndProperty
         BeginProperty Column10 
            Locked          =   -1  'True
            ColumnWidth     =   1409.953
         EndProperty
         BeginProperty Column11 
            Locked          =   -1  'True
            ColumnWidth     =   734.74
         EndProperty
         BeginProperty Column12 
            Locked          =   -1  'True
            ColumnWidth     =   1019.906
         EndProperty
         BeginProperty Column13 
            Locked          =   -1  'True
            ColumnWidth     =   1110.047
         EndProperty
         BeginProperty Column14 
            Locked          =   -1  'True
            ColumnWidth     =   1289.764
         EndProperty
         BeginProperty Column15 
            Object.Visible         =   0   'False
            ColumnWidth     =   824.882
         EndProperty
         BeginProperty Column16 
            Object.Visible         =   0   'False
            ColumnWidth     =   3119.811
         EndProperty
         BeginProperty Column17 
            Object.Visible         =   0   'False
            ColumnWidth     =   824.882
         EndProperty
         BeginProperty Column18 
            Object.Visible         =   0   'False
            ColumnWidth     =   2580.095
         EndProperty
         BeginProperty Column19 
            Locked          =   -1  'True
            ColumnWidth     =   1065.26
         EndProperty
         BeginProperty Column20 
            ColumnWidth     =   1065.26
         EndProperty
         BeginProperty Column21 
            Locked          =   -1  'True
            ColumnWidth     =   4784.882
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0FF&
      Height          =   2415
      Left            =   120
      TabIndex        =   12
      Top             =   2040
      Width           =   13575
      Begin VB.ComboBox TXTCOL 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   435
         ItemData        =   "FRMDUEBYREC11.frx":0011
         Left            =   4200
         List            =   "FRMDUEBYREC11.frx":001B
         TabIndex        =   7
         Text            =   "OFF"
         Top             =   1680
         Width           =   1575
      End
      Begin VB.CommandButton FRMSEA 
         BackColor       =   &H00FFC0C0&
         Caption         =   "S&EARCH"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   12000
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   52
         Top             =   1560
         Width           =   1455
      End
      Begin VB.CommandButton CMDDUETO 
         BackColor       =   &H00FFFFC0&
         Caption         =   "&DUETO"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   10560
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   51
         Top             =   1560
         Width           =   1335
      End
      Begin VB.ComboBox TXTDTYP 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         ItemData        =   "FRMDUEBYREC11.frx":0029
         Left            =   600
         List            =   "FRMDUEBYREC11.frx":003F
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   720
         Width           =   1455
      End
      Begin VB.CommandButton Command6 
         BackColor       =   &H00FFC0C0&
         Caption         =   "&PRINT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   7320
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   50
         Top             =   1560
         Width           =   1215
      End
      Begin VB.CommandButton Command4 
         BackColor       =   &H00FFC0C0&
         Caption         =   "INC"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   8640
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1560
         Width           =   855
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
         Height          =   540
         Left            =   8880
         TabIndex        =   5
         Top             =   720
         Width           =   4575
      End
      Begin VB.CommandButton CMDEXIT 
         BackColor       =   &H00FFC0C0&
         Caption         =   "E&XIT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   9600
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1560
         Width           =   855
      End
      Begin VB.CommandButton CMDOK 
         BackColor       =   &H00FFC0C0&
         Caption         =   "&SAVE"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   5880
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1560
         Width           =   1335
      End
      Begin VB.TextBox TXTREC 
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
         Height          =   615
         Left            =   2160
         TabIndex        =   6
         Top             =   1560
         Width           =   1935
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00FFC0C0&
         Caption         =   "RECEIPT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   7320
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   720
         Width           =   1455
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00FFC0C0&
         Caption         =   "DETAILS"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   5640
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   720
         Width           =   1575
      End
      Begin VB.TextBox TXTACNO 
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
         Height          =   615
         Left            =   2160
         TabIndex        =   1
         Top             =   720
         Width           =   1575
      End
      Begin MSMask.MaskEdBox TXTDATE 
         Height          =   615
         Left            =   3840
         TabIndex        =   2
         Top             =   720
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1085
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   192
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
         Mask            =   "##-???-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "MESSAGE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   375
         Index           =   18
         Left            =   9840
         TabIndex        =   49
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PAYMENT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   16
         Left            =   240
         TabIndex        =   35
         Top             =   1560
         Width           =   1785
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ACNO :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   2
         Left            =   1440
         TabIndex        =   14
         Top             =   240
         Width           =   1155
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DATE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   420
         Index           =   1
         Left            =   4200
         TabIndex        =   13
         Top             =   240
         Width           =   1050
      End
   End
   Begin MSAdodcLib.Adodc AD 
      Height          =   495
      Left            =   6600
      Top             =   8160
      Visible         =   0   'False
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   873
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
      Password        =   "sai_baba"
      RecordSource    =   "DUEBYREC"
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
      BackColor       =   &H00000080&
      BorderStyle     =   0  'None
      Height          =   1455
      Left            =   360
      TabIndex        =   36
      Top             =   720
      Width           =   13335
      Begin VB.TextBox TXTAMT 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   9360
         Locked          =   -1  'True
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   0
         Width           =   1815
      End
      Begin VB.TextBox TXTINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   12120
         Locked          =   -1  'True
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   0
         Width           =   1095
      End
      Begin VB.TextBox TXTAREA 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   120
         Width           =   6015
      End
      Begin VB.TextBox TXTTYPE 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   8640
         Locked          =   -1  'True
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   1440
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.TextBox TXTDET 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   720
         Width           =   11655
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Index           =   5
         Left            =   7680
         TabIndex        =   46
         Top             =   120
         Width           =   1560
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "INT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Index           =   6
         Left            =   11280
         TabIndex        =   45
         Top             =   120
         Width           =   690
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DETAILS :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Index           =   9
         Left            =   0
         TabIndex        =   42
         Top             =   840
         Width           =   1455
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TYPE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Index           =   10
         Left            =   7200
         TabIndex        =   41
         Top             =   1440
         Visible         =   0   'False
         Width           =   900
      End
      Begin VB.Label A 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AREA :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Index           =   2
         Left            =   120
         TabIndex        =   40
         Top             =   120
         Width           =   990
      End
   End
   Begin MSComctlLib.ListView LVDBY 
      Height          =   4335
      Left            =   13800
      TabIndex        =   53
      Top             =   120
      Width           =   6300
      _ExtentX        =   11113
      _ExtentY        =   7646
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
      NumItems        =   8
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "Sl. No."
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   1
         Text            =   "TSLNO"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "DT"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Text            =   "PAY"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   4
         Text            =   "REC"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   5
         Text            =   "PAY"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   6
         Text            =   "BAL"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   7
         Text            =   "BLNO"
         Object.Width           =   0
      EndProperty
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "GR NAME :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   480
      Index           =   17
      Left            =   4320
      TabIndex        =   48
      Top             =   1920
      Visible         =   0   'False
      Width           =   1995
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "NAME :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   480
      Index           =   11
      Left            =   4440
      TabIndex        =   34
      Top             =   120
      Width           =   1350
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "DUE BY RECEIPT"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0E0FF&
      Height          =   735
      Index           =   0
      Left            =   0
      TabIndex        =   11
      Top             =   120
      Width           =   4335
   End
End
Attribute VB_Name = "FRMDUEBYREC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rec, IP, COLBAL, CLBLNO
Dim CMD As Command

Private Sub CMDDUETO_Click()
If TXTDTYP.Text = "COL" Then Exit Sub
With FRMDUETOREC
.TXTDTYP.Text = TXTDTYP.Text
.txtacno.Text = txtacno.Text
.Show
End With
End Sub

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim BAL As rdoResultset
Dim Bin As rdoResultset
Dim TBAL
Dim DB1 As rdoResultset
Dim A, b, C
Dim bi
Dim BA, TOTBAL, DB2 As rdoResultset
If Val(TXTREC.Text) = 0 Then Exit Sub
Dim BNKSL As rdoResultset, BNKBAL As rdoResultset

If DBCB < Val(TXTREC) Then MsgBox "NO BALANCE. CHECK DAYBOOK": Exit Sub

    If fmlogin.txtUser <> "DRS" Then
 If TXTDTYP = "SHR" And Val(txtacno) = 23 Then MsgBox "DSG ONLY PAYMENT": Exit Sub
       If TXTDTYP <> "SHR" And TXTDTYP <> "COL" Then
            Set rr = RCC.OpenResultset("select * from NEWENTRY WHERE TYPE='" & TXTDTYP & "' AND ACNO=" & Val(txtacno.Text))
            If rr!STS = "F" Or Val(rr!BAL) = 0 Then MsgBox "DSG ONLY PAYMENT": Exit Sub
        End If
    End If
BA = 0
IP = 0
rec = 0
formcoin.txtmainamt.Text = Val(TXTREC.Text)
formcoin.Text1.Text = Val(TXTREC.Text)
formcoin.txtmainamtpay.Text = Val(TXTREC.Text)
formcoin.RP.Caption = "Payment"

formcoin.TXTNAME.Text = "PAY"
formcoin.txtacno.Text = txtacno.Text
formcoin.txttype.Text = txttype.Text
formcoin.txtpar.Text = "DUEBY-PAYMENT"
Set INS1 = RCC.OpenResultset("select max(slno) as slno from dueBYREC")
If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
Else
SL1 = 1
End If
Set BAL = RCC.OpenResultset("select bal from duebyrec WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
Else
TBAL = 0
End If

If Val(TXTREC.Text) > 0 Then
rec = Val(TXTREC.Text)
Set rr = RCC.OpenResultset("UPDATE DUEBYREC SET CSTS='F' WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "'")
If Val(rec) >= Val(TXTTTOTINT.Text) Then
rec = Val(TXTREC.Text) - Val(TXTTTOTINT.Text)
bi = 0
IP = Val(TXTTTOTINT.Text)
ElseIf Val(rec) < Val(TXTTTOTINT.Text) Then
bi = Val(TXTTTOTINT.Text) - Val(rec)
IP = Val(rec)
rec = 0
End If

If Val(rec) > 0 Then
BA = Val(txttamt.Text) - Val(rec)
TOTBAL = Val(BA) + Val(bi)
Else
BA = Val(txttamt.Text)
TOTBAL = Val(BA) + Val(bi)
End If

Call PRN


Set RR1 = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & SL1 & "," & Val(txtacno.Text) & ",'DUEBY'," & Val(BA) & "," & Val(TXTINT.Text) & ",'" & TXTTFROMDT.Text & "'," & Val(TXTREC.Text) & ",'" & txtdate.Text & "'," & Val(txttdays.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & TXTNAME.Text & "','C',0," & TBAL & ",0," & TBAL & "," & Val(BA) & ",'" & TXTDETAIL.Text & "','" & TXTDTYP.Text & "','" & Trim(fmlogin.txtUser.Text) & "'," & CLBLNO & ")")
If IP > 0 Then
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & TXTDTYP.Text & "',0,'" & TXTNAME.Text & "'," & SLBL & ",0," & Val(IP) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','DUEBY INT PAID','" & txtdate.Text & "','E AND C A/C','INT PAID','" & SYSNAM & "')")
'Set UPD22 = rcc.OpenResultset("UPDATE REPBILL1 SET SLNO=" & slbl & " WHERE TYPE='slbl'")
End If
If Val(rec) > 0 Then
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & TXTDTYP.Text & "',0,'" & TXTNAME.Text & "'," & SLBL & ",0," & Val(rec) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & TXTDETAIL.Text & "','" & txtdate.Text & "','DUEBY A/C','DUEBY A/C','" & SYSNAM & "')")
End If

If Right(TXTCOL, 4) = "BANK" Then
   
   GetBankDet (Mid(TXTCOL, 1, Len(TXTCOL) - 5))
    Set BNKSL = RCC.OpenResultset("SELECT NVL(MAX(sLNO),0) AS SLNO FROM IOBSB")
    Set BNKBAL = RCC.OpenResultset("select NVL(sum(DEP-wd),0) as BAL from iobsb where bankname='" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'")
    Set DB1 = RCC.OpenResultset("insert into iobsb values ('" & txtdate.Text & "','" & txttype.Text & TXTDTYP & txtacno.Text & "','" & TXTNAME & "'," & Val(TXTREC.Text) & ",0," & BNKBAL!BAL - Val(TXTREC) & ",'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'," & BNKSL!SLNO + 1 & ")")
    Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(BNKAC) & ",'" & BNKTYP & "',0,'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "',0,0," & Val(TXTREC) & ",'" & Trim(fmlogin.txtUser) & Left(Format(Now, "HH:MM AM/PM"), 5) & "','" & TXTNAME & " " & txttype.Text & TXTDTYP & txtacno.Text & "','" & txtdate.Text & "','BANK A/C','" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "','" & SYSNAM & "')")

End If
CALLGRID
Command1_Click
TXTREC.Text = 0
TXTDETAIL.Text = ""
TXTDETAIL.Enabled = True
Else
MsgBox "PLEASE ENTER RECEIPT VALUE !!", vbOKOnly, "ERROR "
TXTREC.SetFocus
End If

If Right(TXTCOL, 4) <> "BANK" Then formcoin.Show

End Sub
Private Sub PRN()
VOUAMOUNT = Val(TXTREC.Text)
VOUNAME = TXTNAME.Text
VOUPAR = TXTDETAIL.Text
If Val(rec) > 0 Then VOUPAR = Trim(VOUPAR) + " Prin " + Trim(Val(rec))
If Val(IP) > 0 Then VOUPAR = Trim(VOUPAR) + " Int " + Trim(Val(IP))
VOUACNO = txtacno.Text
VOUTYPE = Trim(TXTDTYP.Text) + " DUEBY"
VOUDATE = txtdate.Text
VOUADDR = TXTAREA.Text


Call VOUBILL.PRN
End Sub
Private Sub Command1_Click()
On Error Resume Next

Dim rr As rdoResultset
Dim A, b, C, D, e
Dim act
Dim ADT As Date
Dim TDT As Date
Dim X, Y, Z
Set rr = RCC.OpenResultset("SELECT * FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "' AND CSTS='C'")
act = rr("ACTAMT")
ADT = Format(rr("REPDT"), "DD-MMM-YY")
TDT = txtdate.Text
D = DateDiff("D", ADT, TDT)
X = 12
Y = 30
Z = 100
A = X * Y * Z
b = 12 * Val(TXTINT.Text)
C = b / A
e = Val(act) * C * D
txttdays.Text = D
TXTTNEWINT.Text = e
txttamt.Text = act
TXTTOLDINT.Text = rr("BALINT")
TXTTFROMDT.Text = Format(ADT, "DD-MMM-YY")
TXTTTODT.Text = Format(TDT, "DD-MMM-YY")
TXTTTOTINT.Text = Round(Val(TXTTOLDINT.Text) + Val(TXTTNEWINT.Text))
TXTTTOTAL.Text = Round(Val(txttamt.Text) + Val(TXTTTOTINT.Text))
Command2.Enabled = True
cmdok.Enabled = True
TXTTNEWINT.Text = Round(TXTTNEWINT.Text)
End Sub

Private Sub Command2_Click()
On Error Resume Next
Call Command1_Click
With FRMDUEBYEXTRA
.TXTNAME.Text = TXTNAME.Text
.txtacno = txtacno.Text
.txtoldbal.Text = TXTTTOTAL.Text
.TXTDTYP.Text = TXTDTYP.Text
.TXTINT.Text = TXTINT.Text
.txtdate.Text = Format(Date, "DD-MMM-YY")
End With
FRMDUEBYEXTRA.Show
End Sub

Private Sub Command3_Click()
FRMAREADUEBY.Show

End Sub

Private Sub Command4_Click()
On Error Resume Next
frmmisINCOME.CBOCODE.Text = "MISS INCOME"
frmmisINCOME.txtbillno.Text = txtacno.Text
frmmisINCOME.txtlno.Text = TXTNAME.Text
frmmisINCOME.txttype.Text = "DUEBY"
frmmisINCOME.txtpar.Text = "DUEBY-" + Trim(txtacno.Text) + " MISS INCOME"
frmmisINCOME.Show
frmmisINCOME.txtamt.SetFocus

End Sub

Private Sub Command5_Click()
'On Error Resume Next

Dim rr As rdoResultset
DUENOMODIFY = 0

Set rr = RCC.OpenResultset("SELECT * FROM DUEMASTER WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")
DUENOMODIFY = rr("ACNO")

With FRMDUE
.txtacno.Text = rr("ACNO")
.txtdate.Text = Format(rr("DAT"), "DD-MMM-YY")
.cbotype.Text = rr("TYPE")
.TXTNAME.Text = rr("NAME")
.TXTADDR.Text = rr("ADDR")
.TXTDET.Text = rr("DET")
.cboarea.Text = rr("AREA")
.txtamt.Text = rr("AMT")
'TXTINT.Text = RR("INT")
.TXTSLNO.Text = rr("SLNO")


.cmdok.Enabled = False
.Command1.Enabled = True
.Command2.Enabled = True
.txtamt.Enabled = False
.TXTINT.Enabled = False
.txtdate.Enabled = False
End With
FRMDUE.Show
FRMDUE.txtacno.Text = rr("ACNO")
FRMDUE.TXTADDR.SetFocus
txtacno.Text = rr("ACNO")

End Sub

Private Sub Command6_Click()
On Error Resume Next
Dim STR As String
Dim CMD As New Command
Set CMD = New Command
Set CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText
CMD.CommandText = "SELECT ACTDT,PRINCIPLE,PAY,TOTAL,REC,REPDT,DAYS,INTPAID,BALINT,BAL,BALANCE,DET,USR FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "'   ORDER BY SLNO"
Set REPDUEBYST.DataSource = CMD.Execute
REPDUEBYST.Sections(2).Controls("NAME").Caption = TXTNAME.Text
REPDUEBYST.Sections(2).Controls("ACNO").Caption = txtacno.Text
REPDUEBYST.Sections(2).Controls("LABEL8").Visible = False
REPDUEBYST.Sections(2).Controls("LABEL10").Visible = False
REPDUEBYST.Sections(2).Controls("ADDR").Caption = TXTAREA.Text
REPDUEBYST.Sections(5).Controls("actbal").Caption = txttamt.Text
REPDUEBYST.Sections(5).Controls("intbal").Caption = TXTTTOTINT.Text

REPDUEBYST.Show

End Sub

Private Sub DUEGRID_DblClick()

If DUEGRID.Columns(0).Text = "" Then Exit Sub

TXTDETAIL.Enabled = False
TXTDETAIL = DUEGRID.Columns("MESSAGE").Text
End Sub

Private Sub Form_Load()
Call MDL.rdoconn

DUENOMODIFY = 0

txtdate.Text = Format(Date, "DD-MMM-YY")
Command1.Enabled = False
Command2.Enabled = False
cmdok.Enabled = False
TXTDTYP = "SHR"
Dim rr8 As rdoResultset
Set rr8 = RCC.OpenResultset("SELECT DISTINCT BANKNAME FROM IOBSB ORDER BY BANKNAME")

If rr8.EOF = False Then
    Do
    TXTCOL.AddItem rr8!BANKNAME & "-BANK"
    rr8.MoveNext
    Loop Until rr8.EOF
End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
DUENOMODIFY = 0

End Sub

Private Sub FRMSEA_Click()
FRMSEARCHDUE.txttype.Text = "DUEBY"
FRMSEARCHDUE.Show
End Sub

Private Sub LVDBY_Click()

If Val(LVDBY.SelectedItem.SubItems(1)) = 0 Then Exit Sub
TXTDETAIL.Text = "CASH"
'TXTREC.Enabled = False

'TXTDETAIL.Text = LVDBY.SelectedItem.SubItems(7)
TXTREC.Text = LVDBY.SelectedItem.SubItems(6)
COLBAL = LVDBY.SelectedItem.SubItems(6)
CLBLNO = LVDBY.SelectedItem.SubItems(1)
End Sub

Private Sub LVDBY_LostFocus()
TXTDETAIL.SetFocus
End Sub

Private Sub txtacno_GotFocus()
'CALLGRID
End Sub

Private Sub TXTACNO_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txtacno_LostFocus()
On Error Resume Next
TXTDETAIL.Enabled = True
TXTDETAIL.Text = ""
TXTREC.Text = ""
'TXTDETAIL.Enabled = True
COLBAL = 0
CLBLNO = 0
'TXTREC.Enabled = True
Dim rr As rdoResultset, RR1 As rdoResultset
If Val(txtacno.Text) = 0 Then Exit Sub
Set RR1 = RCC.OpenResultset("SELECT NVL(MAX(ACTAMT),0) AS DTO FROM DUETOREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "' AND CSTS='C'")
CMDDUETO.Caption = RR1!DTO
Set rr = RCC.OpenResultset("select * from duemaster where acno=" & Val(txtacno.Text) & " and type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "'")
TXTNAME.Text = rr("NAME")
txttype.Text = rr("TYPE")
TXTAREA.Text = rr("AREA")
txtamt.Text = rr("AMT")
TXTINT.Text = rr("INT")
TXTDET.Text = rr("DET")
CALLGRID
Command1.Enabled = True
Command1_Click
'Command2.Enabled = True
'CMDOK.Enabled = True
End Sub


Private Sub CALLGRID()
On Error Resume Next
LVDBY.ListItems.CLEAR
LVDBY.Visible = False
Set CMD = New Command

CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText

If TXTDTYP.Text = "COL" Then
CMD.CommandText = "SELECT * FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "'   ORDER BY BILLNO,SLNO"
Else
CMD.CommandText = "SELECT * FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "'   ORDER BY SLNO"
End If
Set DUEGRID.DataSource = CMD.Execute
    DUEGRID.Refresh
    
If TXTDTYP.Text <> "COL" Then Exit Sub
Dim rr As rdoResultset, RR1 As rdoResultset

Set rr = RCC.OpenResultset("SELECT BILLNO,NVL(MIN(SLNO),0) AS SL,MIN(REPDT) AS PDT,MAX(REPDT) AS RDT,NVL(SUM(REC),0) AS RC,NVL(SUM(PAY),0) AS PY FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "' GROUP BY BILLNO ORDER BY SL")

LVDBY.Visible = True
       With LVDBY
        Do While rr.EOF = False
        If Val(rr!PY - rr!RC) > 0 Then
            .ListItems.add , , rr.AbsolutePosition
            .ListItems(.ListItems.Count).SubItems(1) = rr!SL
            .ListItems(.ListItems.Count).SubItems(2) = Format(rr!PDT, "DD-MMM-YY")
            .ListItems(.ListItems.Count).SubItems(3) = Format(rr!RDT, "DD-MMM-YY")
            .ListItems(.ListItems.Count).SubItems(4) = rr!PY
            .ListItems(.ListItems.Count).SubItems(5) = rr!RC
            .ListItems(.ListItems.Count).SubItems(6) = rr!PY - rr!RC
            '.ListItems(.ListItems.Count).SubItems(7) = RR!BILL
            '.ListItems(.ListItems.Count).SubItems(8) = 8
        End If
            rr.MoveNext
        Loop
        End With


End Sub

Private Sub TXTDTYP_LostFocus()
Command2.Visible = True
If TXTDTYP.Text = "DUEBY" Then Command2.Visible = False

End Sub

Private Sub TXTREC_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTREC_LostFocus()

If Val(TXTREC.Text) = 0 Then Exit Sub
    If Val(TXTTTOTAL.Text) >= Val(TXTREC.Text) And TXTDTYP.Text <> "COL" Then
    cmdok.Enabled = True
    cmdok.SetFocus
    ElseIf Val(COLBAL) >= Val(TXTREC.Text) And TXTDTYP.Text = "COL" Then
    cmdok.Enabled = True
    'CMDOK.SetFocus
    Else

    MsgBox "PLEASE CHECK THE AMOUNT !!"
    cmdok.Enabled = False
    TXTREC.Text = ""
    'TXTREC.SetFocus
    
    End If
End Sub
