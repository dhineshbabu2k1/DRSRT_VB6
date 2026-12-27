VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMJLREC 
   BackColor       =   &H00004080&
   Caption         =   "JL RECEIPT"
   ClientHeight    =   10950
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15120
   LinkTopic       =   "Form1"
   ScaleHeight     =   10950
   ScaleWidth      =   15120
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin MSDataGridLib.DataGrid DG 
      Bindings        =   "FRMJLREC.frx":0000
      Height          =   4575
      Left            =   12480
      TabIndex        =   81
      Top             =   5760
      Width           =   5655
      _ExtentX        =   9975
      _ExtentY        =   8070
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
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "CSLNO"
         Caption         =   "SL"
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
         DataField       =   "IT"
         Caption         =   "JEWEL"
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
         DataField       =   "QTY"
         Caption         =   "QUAN"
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
         DataField       =   "GRM"
         Caption         =   "GRAM"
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
            ColumnWidth     =   645.165
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2805.166
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   824.882
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   975.118
         EndProperty
      EndProperty
   End
   Begin VB.TextBox TXTACCS 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   10920
      Locked          =   -1  'True
      TabIndex        =   76
      Top             =   1200
      Width           =   1695
   End
   Begin VB.TextBox TXTLSO 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   16560
      Locked          =   -1  'True
      TabIndex        =   74
      Top             =   120
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox TXTGADDR 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   885
      Left            =   16320
      Locked          =   -1  'True
      TabIndex        =   72
      Top             =   5760
      Visible         =   0   'False
      Width           =   4335
   End
   Begin VB.TextBox GPH 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   10920
      Locked          =   -1  'True
      TabIndex        =   69
      Top             =   480
      Width           =   4335
   End
   Begin VB.TextBox GSO 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   16320
      Locked          =   -1  'True
      TabIndex        =   67
      Top             =   5400
      Visible         =   0   'False
      Width           =   4335
   End
   Begin VB.CommandButton Command7 
      BackColor       =   &H00C0C0FF&
      Caption         =   "SEARCH"
      Height          =   375
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   64
      Top             =   3960
      Visible         =   0   'False
      Width           =   2895
   End
   Begin VB.TextBox TXTPH 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   4920
      Locked          =   -1  'True
      TabIndex        =   63
      Top             =   1320
      Width           =   4095
   End
   Begin VB.TextBox TXTSO 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   4920
      Locked          =   -1  'True
      TabIndex        =   61
      Top             =   600
      Width           =   4095
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Command5"
      Height          =   495
      Left            =   0
      TabIndex        =   55
      Top             =   4440
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox TXTINTEREST 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   13560
      Locked          =   -1  'True
      TabIndex        =   51
      Top             =   1200
      Width           =   1695
   End
   Begin VB.TextBox TXTGRNAME 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   10920
      Locked          =   -1  'True
      TabIndex        =   48
      Top             =   120
      Width           =   4335
   End
   Begin VB.TextBox TXTGRAREA 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   16080
      Locked          =   -1  'True
      TabIndex        =   47
      Top             =   5880
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox TXTINT 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   17160
      Locked          =   -1  'True
      TabIndex        =   44
      Top             =   4920
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox TXTAMT1 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   16080
      Locked          =   -1  'True
      TabIndex        =   42
      Top             =   3360
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox TXTDET 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   10920
      Locked          =   -1  'True
      TabIndex        =   40
      Top             =   840
      Width           =   4335
   End
   Begin VB.TextBox TXTAREA 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   405
      Left            =   4920
      Locked          =   -1  'True
      TabIndex        =   36
      Top             =   960
      Width           =   4095
   End
   Begin VB.TextBox TXTNAME 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   32
      Top             =   120
      Width           =   7455
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFC0&
      Height          =   1335
      Left            =   120
      TabIndex        =   15
      Top             =   4320
      Width           =   14895
      Begin VB.TextBox TXTTTODT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   5160
         Locked          =   -1  'True
         TabIndex        =   30
         Top             =   600
         Width           =   1815
      End
      Begin VB.TextBox TXTTFROMDT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   3120
         Locked          =   -1  'True
         TabIndex        =   28
         Top             =   600
         Width           =   1935
      End
      Begin VB.TextBox TXTTOLDINT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   7080
         Locked          =   -1  'True
         TabIndex        =   26
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox TXTTTOTINT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   10200
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   600
         Width           =   1815
      End
      Begin VB.TextBox TXTTTOTAL 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   12120
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   600
         Width           =   2535
      End
      Begin VB.TextBox TXTTDAYS 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   20
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox TXTTNEWINT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   8640
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox TXTTAMT 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   615
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   600
         Width           =   1815
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TO DT :"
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
         Height          =   270
         Index           =   15
         Left            =   5400
         TabIndex        =   31
         Top             =   240
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "FROM DT :"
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
         Height          =   270
         Index           =   14
         Left            =   3360
         TabIndex        =   29
         Top             =   240
         Width           =   1065
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DAYS :"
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
         Height          =   270
         Index           =   13
         Left            =   2280
         TabIndex        =   27
         Top             =   240
         Width           =   675
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TOT INT :"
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
         Height          =   270
         Index           =   12
         Left            =   10560
         TabIndex        =   25
         Top             =   240
         Width           =   960
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL  AMT :"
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
         Height          =   270
         Index           =   8
         Left            =   12960
         TabIndex        =   23
         Top             =   240
         Width           =   1380
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OLD INT :"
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
         Height          =   270
         Index           =   7
         Left            =   7200
         TabIndex        =   21
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NEW INT :"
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
         Height          =   270
         Index           =   4
         Left            =   8880
         TabIndex        =   19
         Top             =   240
         Width           =   1005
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
         ForeColor       =   &H00C00000&
         Height          =   270
         Index           =   3
         Left            =   360
         TabIndex        =   17
         Top             =   240
         Width           =   1065
      End
   End
   Begin VB.TextBox TXTTYPE 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   13320
      Locked          =   -1  'True
      TabIndex        =   38
      Top             =   9960
      Visible         =   0   'False
      Width           =   4095
   End
   Begin MSAdodcLib.Adodc AD 
      Height          =   975
      Left            =   2520
      Top             =   7800
      Visible         =   0   'False
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   1720
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   2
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
      Connect         =   "DSN=dsnrtMF"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "dsnrtMF"
      OtherAttributes =   ""
      UserName        =   "RTMF"
      Password        =   "SAI_BABA"
      RecordSource    =   "JLREC"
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
      BackColor       =   &H00C0E0FF&
      Height          =   2175
      Left            =   3600
      TabIndex        =   12
      Top             =   2040
      Width           =   11415
      Begin VB.TextBox TXTMBILL 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   615
         Left            =   120
         TabIndex        =   0
         Top             =   600
         Width           =   1095
      End
      Begin VB.CommandButton FRMSEA 
         BackColor       =   &H00FFFFC0&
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
         Height          =   615
         Left            =   10200
         Style           =   1  'Graphical
         TabIndex        =   79
         Top             =   1440
         Width           =   975
      End
      Begin VB.CommandButton Command8 
         BackColor       =   &H00FFFFC0&
         Caption         =   "MIS INCOME"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   8040
         Style           =   1  'Graphical
         TabIndex        =   65
         Top             =   1440
         Width           =   975
      End
      Begin VB.TextBox TXTINTAMT 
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
         Height          =   675
         Left            =   3720
         TabIndex        =   7
         Top             =   1320
         Width           =   1215
      End
      Begin VB.CommandButton CMDPAY 
         BackColor       =   &H00FFFFC0&
         Caption         =   "&PAYMENT"
         CausesValidation=   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   5880
         Style           =   1  'Graphical
         TabIndex        =   53
         Top             =   600
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.TextBox txtdate 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   615
         Left            =   2640
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   600
         Width           =   1815
      End
      Begin VB.CommandButton Command4 
         BackColor       =   &H00FFFFC0&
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
         Height          =   615
         Left            =   9120
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   1440
         Width           =   975
      End
      Begin VB.TextBox Text1 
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
         Height          =   780
         Left            =   7440
         MultiLine       =   -1  'True
         TabIndex        =   5
         Top             =   480
         Width           =   3735
      End
      Begin VB.CommandButton Command3 
         BackColor       =   &H00FFFFC0&
         Caption         =   "&Modify"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   6960
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1440
         Width           =   975
      End
      Begin VB.CommandButton CMDEXIT 
         BackColor       =   &H00FFFFC0&
         Caption         =   "E&XIT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   6120
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1440
         Width           =   735
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00FFFFC0&
         Caption         =   "&PAYMENT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   7200
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   2160
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.CommandButton CMDOK 
         BackColor       =   &H00FFFFC0&
         Caption         =   "&SAVE"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1440
         Width           =   975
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
         Height          =   675
         Left            =   1560
         TabIndex        =   6
         Top             =   1320
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00FFFFC0&
         Caption         =   "&DETAILS"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   4560
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox TXTACNO 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   615
         Left            =   1320
         TabIndex        =   1
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "M BILL :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   375
         Index           =   25
         Left            =   240
         TabIndex        =   80
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "INT :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   480
         Index           =   20
         Left            =   3000
         TabIndex        =   54
         Top             =   1440
         Width           =   705
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "MESSAGE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   375
         Index           =   17
         Left            =   8640
         TabIndex        =   46
         Top             =   120
         Width           =   1815
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "RECEIPT :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   480
         Index           =   16
         Left            =   240
         TabIndex        =   34
         Top             =   1440
         Width           =   1545
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "ACNO :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   375
         Index           =   2
         Left            =   1440
         TabIndex        =   14
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "DATE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   375
         Index           =   1
         Left            =   3000
         TabIndex        =   13
         Top             =   240
         Width           =   1215
      End
   End
   Begin MSDataGridLib.DataGrid DUEGRID 
      Bindings        =   "FRMJLREC.frx":0011
      Height          =   4575
      Left            =   120
      TabIndex        =   35
      Top             =   5760
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   8070
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   12648384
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
         Caption         =   "R.DATE"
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
         Caption         =   "S.TOTAL"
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
         DataField       =   "BALINT"
         Caption         =   "B.INT"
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
      BeginProperty Column12 
         DataField       =   "BAL"
         Caption         =   "P.BALANCE"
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
      BeginProperty Column14 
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
      BeginProperty Column15 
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
      BeginProperty Column16 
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
      BeginProperty Column17 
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
            Locked          =   -1  'True
            Object.Visible         =   0   'False
            ColumnWidth     =   2310.236
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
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
            ColumnWidth     =   1349.858
         EndProperty
         BeginProperty Column06 
            Locked          =   -1  'True
            ColumnWidth     =   1244.976
         EndProperty
         BeginProperty Column07 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1335.118
         EndProperty
         BeginProperty Column08 
            Locked          =   -1  'True
            ColumnWidth     =   1319.811
         EndProperty
         BeginProperty Column09 
            Locked          =   -1  'True
            ColumnWidth     =   764.787
         EndProperty
         BeginProperty Column10 
            Locked          =   -1  'True
            ColumnWidth     =   824.882
         EndProperty
         BeginProperty Column11 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column12 
            Alignment       =   1
            Locked          =   -1  'True
            Object.Visible         =   -1  'True
         EndProperty
         BeginProperty Column13 
            Alignment       =   1
            Locked          =   -1  'True
            Object.Visible         =   0   'False
            ColumnWidth     =   1319.811
         EndProperty
         BeginProperty Column14 
            Object.Visible         =   0   'False
            ColumnWidth     =   824.882
         EndProperty
         BeginProperty Column15 
            Object.Visible         =   0   'False
            ColumnWidth     =   3119.811
         EndProperty
         BeginProperty Column16 
            Object.Visible         =   0   'False
            ColumnWidth     =   824.882
         EndProperty
         BeginProperty Column17 
            Object.Visible         =   0   'False
            ColumnWidth     =   2580.095
         EndProperty
         BeginProperty Column18 
            Locked          =   -1  'True
            ColumnWidth     =   2429.858
         EndProperty
      EndProperty
   End
   Begin VB.TextBox TXTMSG 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   735
      Left            =   5040
      MultiLine       =   -1  'True
      TabIndex        =   59
      Top             =   5760
      Visible         =   0   'False
      Width           =   8775
   End
   Begin MSMask.MaskEdBox TXTDUEDT 
      Height          =   615
      Left            =   1560
      TabIndex        =   57
      Top             =   5760
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1085
      _Version        =   393216
      ForeColor       =   128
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
   Begin VB.CommandButton Command6 
      BackColor       =   &H00C0E0FF&
      Caption         =   "SAVE MSG"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   13920
      Style           =   1  'Graphical
      TabIndex        =   60
      Top             =   5760
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox TXTAMT 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   10920
      Locked          =   -1  'True
      TabIndex        =   77
      Top             =   1560
      Width           =   1695
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      BackStyle       =   0  'Transparent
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
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Index           =   24
      Left            =   9480
      TabIndex        =   78
      Top             =   1560
      Width           =   1275
   End
   Begin VB.Label A 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      BackStyle       =   0  'Transparent
      Caption         =   "ACCS :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Index           =   4
      Left            =   9960
      TabIndex        =   75
      Top             =   1200
      Width           =   810
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ADDRESS :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   330
      Index           =   23
      Left            =   14880
      TabIndex        =   73
      Top             =   5760
      Visible         =   0   'False
      Width           =   1305
   End
   Begin VB.Label A 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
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
      Index           =   3
      Left            =   3840
      TabIndex        =   71
      Top             =   960
      Width           =   990
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Present Value :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   330
      Index           =   22
      Left            =   9120
      TabIndex        =   70
      Top             =   480
      Width           =   1665
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "S/O :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   330
      Index           =   21
      Left            =   15600
      TabIndex        =   68
      Top             =   5400
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "GR NAME :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   330
      Index           =   0
      Left            =   1200
      TabIndex        =   66
      Top             =   1680
      Visible         =   0   'False
      Width           =   1305
   End
   Begin VB.Label A 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      BackStyle       =   0  'Transparent
      Caption         =   "PH :"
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
      Left            =   4200
      TabIndex        =   62
      Top             =   1320
      Width           =   690
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "MESSAGE :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   375
      Left            =   3480
      TabIndex        =   58
      Top             =   5880
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "DUE DATE :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   495
      Left            =   0
      TabIndex        =   56
      Top             =   5880
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      BackStyle       =   0  'Transparent
      Caption         =   "INT :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Index           =   19
      Left            =   12840
      TabIndex        =   52
      Top             =   1200
      Width           =   570
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "GR NAME :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   330
      Index           =   18
      Left            =   9480
      TabIndex        =   50
      Top             =   120
      Width           =   1305
   End
   Begin VB.Label A 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      BackStyle       =   0  'Transparent
      Caption         =   "M BILLNO :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Index           =   1
      Left            =   15720
      TabIndex        =   49
      Top             =   120
      Visible         =   0   'False
      Width           =   1365
   End
   Begin VB.Image IMG 
      Height          =   3255
      Left            =   0
      Stretch         =   -1  'True
      Top             =   600
      Width           =   3495
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00004080&
      Caption         =   "INT :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   420
      Index           =   6
      Left            =   17400
      TabIndex        =   45
      Top             =   4440
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00004080&
      Caption         =   "AMOUNT :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   420
      Index           =   5
      Left            =   16200
      TabIndex        =   43
      Top             =   2880
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      BackStyle       =   0  'Transparent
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
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Index           =   9
      Left            =   9600
      TabIndex        =   41
      Top             =   840
      Width           =   1200
   End
   Begin VB.Label A 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      BackStyle       =   0  'Transparent
      Caption         =   "S/O :"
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
      Index           =   0
      Left            =   4080
      TabIndex        =   37
      Top             =   600
      Width           =   660
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "NAME :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   420
      Index           =   11
      Left            =   120
      TabIndex        =   33
      Top             =   120
      Width           =   1170
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00004080&
      Caption         =   "TYPE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   420
      Index           =   10
      Left            =   12240
      TabIndex        =   39
      Top             =   9960
      Visible         =   0   'False
      Width           =   960
   End
End
Attribute VB_Name = "FRMJLREC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CMD As Command
Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Local Error Resume Next
If Val(TXTREC.Text) = 0 And Val(TXTINTAMT.Text) = 0 Then Exit Sub
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim DAY As rdoResultset
Dim A, b, C
Dim bi, IP
Dim rec
Dim BAL As rdoResultset
Dim TBAL
Dim BA, TOTBAL
'Call BILLSETTING
'Call COINDET
Dim JLR As rdoResultset
Dim JLREC

Set JLR = RCC.OpenResultset("select max(BILLNO) as slno from BILLNO")
If JLR("slno") <> "" Then
JLREC = JLR("slno") + 1
Else
JLREC = 1
End If


Set INS1 = RCC.OpenResultset("select NVL(max(slno),0) as slno from JLREC")
SL1 = INS1("slno") + 1
Set BAL = RCC.OpenResultset("select bal from JLREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='JL' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
Else
TBAL = 0
End If





rec = Val(TXTREC.Text)
Set RR = RCC.OpenResultset("UPDATE JLREC SET CSTS='F' WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='JL'")
If Val(TXTINTAMT.Text) > 0 Then
If Val(TXTINTAMT.Text) <= Val(TXTTTOTINT.Text) Then
bi = Val(TXTTTOTINT.Text) - Val(TXTINTAMT.Text)
IP = Val(TXTINTAMT.Text)
End If
Else
bi = Val(TXTTTOTINT.Text)
IP = 0
End If
' Val(TXTREC.Text) > 0 Then
'If Val(REC) > 0 Then
BA = Val(TXTTAMT.Text) - Val(rec)
TOTBAL = Val(BA) + Val(bi)
'End If

'
'If Val(TXTREC.Text) > 0 Then
'REC = Val(TXTREC.Text)
'Set RR = RCC.OpenResultset("UPDATE JLREC SET CSTS='F' WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='JL'")
'If Val(REC) >= Val(TXTTTOTINT.Text) Then
'REC = Val(TXTREC.Text) - Val(TXTTTOTINT.Text)
'BI = 0
'IP = Val(TXTTTOTINT.Text)
'ElseIf Val(REC) < Val(TXTTTOTINT.Text) Then
'BI = Val(TXTTTOTINT.Text) - Val(REC)
'IP = Val(REC)
'REC = 0
'End If
'
'If Val(REC) > 0 Then
'BA = Val(TXTTAMT.Text) - Val(REC)
'TOTBAL = Val(BA) + Val(BI)
'Else
'BA = Val(TXTTAMT.Text)
'TOTBAL = Val(BA) + Val(BI)
'
'End If

Call BILLPRN
Set RR1 = RCC.OpenResultset("INSERT INTO JLREC VALUES(" & SL1 & "," & Val(TXTACNO.Text) & ",'JL'," & Val(BA) & "," & Val(TXTINT.Text) & ",'" & TXTTFROMDT.Text & "'," & Val(TXTREC.Text) & ",'" & txtdate.Text & "'," & Val(TXTTDAYS.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & TXTNAME.Text & "','C',0," & TBAL & ",0," & TBAL & "," & Val(BA) & ",'" & Text1.Text & "')")
If IP > 0 Then
Dim PR
PR = "JL - " + TXTTDAYS.Text & " - " & TXTINTEREST.Text
Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'JL LOAN A/C'," & JLREC & ",'" & TXTNAME.Text & "'," & slblr & "," & Val(IP) & ",0,'" & fmlogin.txtUser.Text & Left(Format(Now, "HH:MM AM/PM"), 5) & "','" & PR & "','" & txtdate.Text & "','MISS INCOME A/C','JL INT','" & SYSNAM & "')")
End If
If Val(rec) > 0 Then
Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'JL LOAN A/C'," & JLREC & ",'" & TXTNAME.Text & "', " & slblr & " ," & Val(rec) & ",0,'" & fmlogin.txtUser.Text & Left(Format(Now, "HH:MM AM/PM"), 5) & "','" & Trim(Text1.Text) & "','" & txtdate.Text & "','JL LOAN A/C','JL LOAN A/C','" & SYSNAM & "')")
End If

formcomcoin.txtmainamt = 0
formcomcoin.txtmainamt.Text = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
formcomcoin.TXTACNO.Text = TXTACNO.Text
formcomcoin.TXTTYPE.Text = TXTTYPE.Text
formcomcoin.txtpar.Text = TXTTYPE.Text & "RECEIPT"
formcomcoin.RP.Caption = "Receipt"
'formcomcoin.Show

'Formcoin.txtmainamt.Text = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
'formcoin.Text1.Text = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
'formcoin.RP.Caption = "Receipt"

CALLGRID
Command1_Click
TXTREC.Text = 0
TXTINTAMT.Text = 0
Text1.Text = ""

'Set JLR = RCC.OpenResultset("UPDATE BILLNO SET BILLNO=" & JLREC & " WHERE TYPE='JL'")

'Else
'MsgBox "PLEASE ENTER RECEIPT VALUE !!", vbOKOnly, "ERROR "
'TXTREC.SetFocus
''End If

CMDOK.Enabled = False
CMDEXIT.SetFocus
formcomcoin.Show 1

End Sub


Private Sub BILLPRN()
BILLAMT = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
BILLNAME = TXTNAME.Text
BILLPAR = "JL DUE AMT"
BILLACNO = TXTACNO.Text
BILLTYPE = "JL"
BILLADDR = TXTAREA.Text

BILLDATE = txtdate.Text
Call VOUBILL.PRNBILL
End Sub
Private Sub cmdpay_Click()
With FRMJLEXTRA
.TXTNAME.Text = TXTNAME.Text
.TXTACNO = TXTACNO.Text
.txtoldbal.Text = TXTTTOTAL.Text
.TXTINT.Text = TXTINT.Text
.txtdate.Text = Format(Date, "DD-MMM-YYYY")
End With
FRMJLEXTRA.Show 1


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
'BILLACTYPE = "JL REC"
'BILLACNO = txtacno.Text
'BILLTYPE = ""
'BILLNAME = txtname.Text
'BILLADDR = TXTAREA.Text
'BILLHEAD = "JL RECEIPT"
'billamount = Val(TXTREC.Text)
'Call AMTINWORDS.amtcal
'Call MDLBILL.BILLGEN
'End Sub
Private Sub Command2_Click()
On Local Error Resume Next
Call Command1_Click
With FRMJLEXTRA
.TXTNAME.Text = TXTNAME.Text
.TXTACNO = TXTACNO.Text
.txtoldbal.Text = TXTTTOTAL.Text
.TXTINT.Text = TXTINT.Text
.txtdate.Text = Format(Date, "DD-MMM-YYYY")
End With
FRMJLEXTRA.Show
End Sub

Private Sub Command1_Click()
On Local Error Resume Next

Dim RR As rdoResultset, RR1 As rdoResultset
Dim A, b, C, D, e
Dim act
Dim ADT As Date
Dim TDT As Date
Dim X, Y, Z
Set RR = RCC.OpenResultset("SELECT * FROM JLREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND CSTS='C'")
Set RR1 = RCC.OpenResultset("SELECT NVL(COUNT(SLNO),0) AS SL1,NVL(SUM(INTPAID),0) AS IP FROM JLREC WHERE ACNO=" & Val(TXTACNO.Text) & " ")
act = RR("ACTAMT")
ADT = Format(RR("REPDT"), "DD-MMM-YYYY")
TDT = txtdate.Text
D = DateDiff("D", ADT, TDT)
X = 12
Y = 30
Z = 100
A = X * Y * Z
b = 12 * Val(TXTINT.Text)
C = b / A
e = Val(act) * C * D
TXTTDAYS.Text = D

TXTTNEWINT.Text = Round(e)
If RR1!SL1 = 1 Then TXTTNEWINT.Text = Round(e) - RR1!IP
If TXTTNEWINT.Text < 0 Then TXTTNEWINT.Text = 0
TXTTAMT.Text = act
TXTTOLDINT.Text = RR("BALINT")
TXTTFROMDT.Text = Format(ADT, "DD-MMM-YYYY")
TXTTTODT.Text = Format(TDT, "DD-MMM-YYYY")
TXTTTOTINT.Text = Round(Val(TXTTOLDINT.Text) + Val(TXTTNEWINT.Text))
TXTTTOTAL.Text = Round(Val(TXTTAMT.Text) + Val(TXTTTOTINT.Text))
CMDOK.Enabled = True
TXTREC.Enabled = True
'Command2.SetFocus

End Sub

Private Sub Command3_Click()
On Local Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select * from JLnew where acno=" & Val(TXTACNO))
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM JLDET WHERE ACNO=" & Val(TXTACNO.Text) & " ORDER BY CSLNO "
CMD.CommandType = adCmdText

    Set DG.DataSource = CMD.Execute
    DG.Refresh
With FRMJLNEW
.TXTACNO.Tag = RR("SLNO")
.TXTACNO.Text = RR("acno")
.TXTNAME.Text = RR("name")
.txtaddr.Text = RR("ADDR")
'.txtdocdesc.Text = RR("DET")
.TXTGRNAME.Text = RR("GRNAME")
.txtgraddr.Text = RR("GRADDR")
.txtdoc1.Text = RR("DOC1")
.TXTLSO.Text = RR("DOC2")
.TXTACCS.Text = RR("DOC3")
.TXTSO.Text = RR("SO")
.TXTGSO.Text = RR("SO")
.TXTGPH.Text = RR("gph")
.TXTAREA.Text = RR("AREA")
.txtroot.Text = RR("ROOT")
.txtphoto.Text = RR("PHOTO")
.I1.Picture = LoadPicture(txtphoto.Text)
.txtpin.Text = RR("PIN")
.TXTPH.Text = RR("PHNO")
.TXTAMT.Text = RR("AMT")
.TXTINT.PromptInclude = False
.TXTINT.Text = RR("INT")
.TXTINT.PromptInclude = True
.cmdsave.Enabled = False
.cmdmodify.Enabled = True
    Set .DG.DataSource = CMD.Execute
    .DG.Refresh
End With

FRMJLNEW.Show

End Sub

Private Sub Command4_Click()
Dim A As String
A = TXTTYPE.Text & " - " & TXTACNO.Text + " - JL INT PAID"

Me.MousePointer = 11
frmmis.CBOCODE.Text = "INT PAID"
frmmis.txtbillno = TXTACNO.Text
frmmis.txtlno.Text = TXTNAME.Text
frmmis.TXTTYPE.Text = "JL"
frmmis.txtpar.Text = "JL INT PAID"
frmmis.Show
frmmis.TXTAMT.SetFocus

Me.MousePointer = 1

End Sub

Private Sub Command5_Click()
Dim RR As rdoResultset
Dim DAY As rdoResultset
Dim b
Set RR = RCC.OpenResultset("SELECT * FROM JLREC WHERE ACNO=10 AND TYPE='JL'  ORDER BY SLNO")
Do
b = (b + RR("PAY")) - (RR("REC") - RR("intpaid"))
Set DAY = RCC.OpenResultset("UPDATE JLREC SET BAL=" & b & ",BALANCE =" & b & " WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND REPDT='" & Format(RR("REPDT"), "DD-MMM-YYYY") & "' AND PAY=" & RR("PAY") & " AND REC=" & RR("REC") & "")
RR.MoveNext
Loop Until RR.EOF


End Sub

Private Sub Command6_Click()
Dim RR As rdoResultset
Dim SL
Dim RR1 As rdoResultset
Set RR = RCC.OpenResultset("SELECT MAX(SLNO) AS SLNO FROM MSG ")
If RR("SLNO") <> "" Then
SL = RR("SLNO") + 1
Else
SL = 1
End If
Set RR1 = RCC.OpenResultset("INSERT INTO MSG VALUES(" & SL & "," & Val(TXTACNO.Text) & ",'JL','" & TXTDUEDT.Text & "','" & TXTMSG.Text & "')")
MsgBox "MESSAGE SAVED !!"

End Sub

Private Sub Command7_Click()
FRMSER.TXTTYPE.Caption = "JL"
FRMSER.Show

End Sub

Private Sub Command8_Click()
frmmisINCOME.CBOCODE.Text = "EXTRA INT"
frmmisINCOME.txtbillno.Text = TXTACNO.Text
frmmisINCOME.txtlno.Text = TXTNAME.Text
frmmisINCOME.TXTTYPE.Text = "JL"
frmmisINCOME.txtpar.Text = "EXTRA INTEREST"
frmmisINCOME.Show
frmmisINCOME.TXTAMT.SetFocus

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
txtdate.Text = Format(Date, "DD-MMM-YYYY")
Call CALLGRID
CMDOK.Enabled = False
TXTREC.Enabled = False

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Local Error Resume Next
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Set RR = RCC.OpenResultset("SELECT DISTINCT ACNO FROM JLREC WHERE STS='T' AND CSTS='C' AND BAL=0")
Do
Set RR1 = RCC.OpenResultset("UPDATE JLNEW SET STS='F' WHERE ACNO=" & RR("ACNO") & "")
Set RR2 = RCC.OpenResultset("UPDATE JLREC SET STS='F' WHERE ACNO=" & RR("ACNO") & "")
RR.MoveNext
Loop Until RR.EOF

End Sub

Private Sub FRMSEA_Click()
FRMJLSEA.Show
End Sub

Private Sub Text2_Change()

End Sub

Private Sub txtacno_LostFocus()
On Local Error Resume Next
Dim Pic As String
Dim RR As rdoResultset
Dim u As rdoResultset
Dim uu As rdoResultset
'Call CLR
Text1.Text = ""
TXTNAME.Text = ""
TXTTYPE.Text = ""
TXTAREA.Text = ""
TXTAMT.Text = ""
TXTINTEREST.Text = ""
TXTDET.Text = ""
TXTSO.Text = ""
TXTPH.Text = ""
TXTGSO.Text = ""
GPH.Text = ""
TXTGADDR.Text = ""
TXTLSO.Text = ""
TXTACCS.Text = ""
TXTINT.Text = ""
TXTAMT.Text = ""
TXTGRNAME.Text = ""
TXTGRAREA.Text = ""
Set RR = RCC.OpenResultset("select * from JLNEW where acno=" & Val(TXTACNO.Text) & " ")
TXTNAME.Text = RR("NAME")
TXTTYPE.Text = RR("TYPE")
TXTAREA.Text = RR("AREA")
TXTAMT.Text = RR("AMT")
TXTINTEREST.Text = RR("INT")
TXTDET.Text = RR("DET")
TXTSO.Text = RR("SO")
TXTPH.Text = RR("PHNO")


TXTINT.Text = RR("INT")
TXTGRNAME.Text = RR("GRNAME")
'GSO.Text = RR("DOC2")
GSO.Text = RR("GSO")
TXTGADDR.Text = RR("GrADDR")
GPH.Text = RR("GPH")

TXTGRAREA.Text = RR("DOC2")
TXTLSO.Text = RR!doc2
TXTACCS.Text = RR!doc3
CALLGRID
Pic = RR("photo")
IMG.Picture = LoadPicture(Pic)
Set u = RCC.OpenResultset("SELECT nvl(MAX(SLNO),0) AS SL FROM MSG WHERE ACNO=" & TXTACNO.Text & " AND TYPE='JL'")
Set uu = RCC.OpenResultset("SELECT * FROM MSG WHERE SLNO=" & u("SL") & " AND ACNO=" & TXTACNO.Text & " AND TYPE='JL'")
TXTDUEDT.Text = Format(uu("DAT"), "DD-MMM-YYYY")
TXTMSG.Text = uu("MSG")

End Sub

Private Sub CALLGRID()
On Local Error Resume Next
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText
CMD.CommandText = "SELECT ACTDT,PAY,TOTAL,REC,REPDT,DAYS,INTPAID,BALINT,BAL,DET FROM JLREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='JL'   ORDER BY SLNO"
'CMD.CommandText = "SELECT ACTDT,ACTAMT,REC,REPDT,DAYS,BALINT,INTPAID,BALANCE FROM JLREC WHERE ACNO=" & Val(txtacno.Text) & " AND TYPE='JL'   ORDER BY SLNO"
    Set DUEGRID.DataSource = CMD.Execute
    DUEGRID.Refresh
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM JLDET WHERE ACNO=" & Val(TXTACNO.Text) & " ORDER BY CSLNO "
CMD.CommandType = adCmdText

    Set DG.DataSource = CMD.Execute
    DG.Refresh

End Sub

Private Sub TXTINTAMT_LostFocus()
If Val(TXTINTAMT.Text) > Val(TXTTTOTINT.Text) Then
MsgBox "PLEASE CHECK YOUR INTEREST !!"
TXTINTAMT.Text = 0
End If

End Sub

Private Sub TXTMBILL_LostFocus()
On Local Error Resume Next
Dim RR As rdoResultset
TXTACNO.Text = ""
Set RR = RCC.OpenResultset("select * from JLNEW where DOC2='" & Trim(TXTMBILL.Text) & "' ")
TXTACNO.Text = RR!ACNO
End Sub

Private Sub TXTREC_LostFocus()
If Val(TXTREC.Text) > 0 Then
If Val(TXTTTOTAL.Text) >= Val(TXTREC.Text) Then
CMDOK.Enabled = True
'cmdok.SetFocus
Else
MsgBox "PLEASE CHECK THE AMOUNT !!"
CMDOK.Enabled = False
TXTREC.Text = ""
TXTREC.SetFocus
End If
End If


End Sub

