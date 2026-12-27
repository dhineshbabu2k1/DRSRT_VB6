VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmduedet 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Due Details"
   ClientHeight    =   10950
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   15240
   LinkTopic       =   "Form2"
   ScaleHeight     =   10950
   ScaleWidth      =   15240
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   13800
      Style           =   1  'Graphical
      TabIndex        =   80
      Top             =   10200
      Width           =   1095
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H00E0E0E0&
      Height          =   975
      Left            =   0
      TabIndex        =   74
      Top             =   600
      Width           =   16335
      Begin VB.TextBox txtacno 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   3360
         TabIndex        =   1
         Text            =   " "
         Top             =   465
         Width           =   1215
      End
      Begin VB.ComboBox TXTTYPE 
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         ItemData        =   "frmduedet.frx":0000
         Left            =   960
         List            =   "frmduedet.frx":000A
         TabIndex        =   0
         Text            =   "TXTTYPE"
         Top             =   480
         Width           =   1335
      End
      Begin VB.ComboBox CB 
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
         ItemData        =   "frmduedet.frx":0016
         Left            =   7080
         List            =   "frmduedet.frx":0026
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   480
         Width           =   4455
      End
      Begin VB.TextBox TXTDATE 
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
         Left            =   5520
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   480
         Width           =   1455
      End
      Begin VB.TextBox txtbrname 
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   12960
         Locked          =   -1  'True
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Due Details"
         DragMode        =   1  'Automatic
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   390
         Index           =   0
         Left            =   0
         TabIndex        =   79
         Top             =   0
         Width           =   1590
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Type :"
         DragMode        =   1  'Automatic
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   120
         TabIndex        =   78
         Top             =   480
         Width           =   675
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "A/C No :"
         DragMode        =   1  'Automatic
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   2400
         TabIndex        =   77
         Top             =   480
         Width           =   870
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date :"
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
         Left            =   4680
         TabIndex        =   76
         Top             =   480
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Br. Name :"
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
         Index           =   3
         Left            =   11640
         TabIndex        =   75
         Top             =   480
         Width           =   1275
      End
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   17040
      Style           =   1  'Graphical
      TabIndex        =   73
      Top             =   10200
      Width           =   975
   End
   Begin VB.TextBox txtagentamt 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   5040
      TabIndex        =   22
      Text            =   " "
      Top             =   9765
      Width           =   1575
   End
   Begin VB.TextBox txtagent 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   480
      TabIndex        =   21
      Text            =   " "
      Top             =   9840
      Width           =   2535
   End
   Begin VB.TextBox TXTBILLNO 
      Height          =   375
      Left            =   240
      TabIndex        =   70
      Text            =   "0"
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox TXTLNO 
      Height          =   375
      Left            =   1440
      TabIndex        =   69
      Text            =   "0"
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox TXTTIME 
      Height          =   285
      Left            =   7800
      TabIndex        =   68
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.CommandButton CMDDEL 
      BackColor       =   &H00C0E0FF&
      Caption         =   "Delete"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   12600
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   10200
      Width           =   1095
   End
   Begin VB.TextBox words 
      Height          =   495
      Left            =   2760
      TabIndex        =   67
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t2 
      Height          =   495
      Left            =   4560
      TabIndex        =   66
      Text            =   "Text2"
      Top             =   -240
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t3 
      Height          =   495
      Left            =   4320
      TabIndex        =   65
      Text            =   "Text3"
      Top             =   -240
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t4 
      Height          =   495
      Left            =   4800
      TabIndex        =   64
      Text            =   "Text4"
      Top             =   -240
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t5 
      Height          =   495
      Left            =   4080
      TabIndex        =   63
      Text            =   "Text5"
      Top             =   -120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t6 
      Height          =   495
      Left            =   3960
      TabIndex        =   62
      Text            =   "Text6"
      Top             =   -240
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t7 
      Height          =   495
      Left            =   4920
      TabIndex        =   61
      Text            =   "Text7"
      Top             =   -120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t8 
      Height          =   495
      Left            =   3960
      TabIndex        =   60
      Text            =   "Text8"
      Top             =   -120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t9 
      Height          =   495
      Left            =   4560
      TabIndex        =   59
      Text            =   "Text9"
      Top             =   -120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   2640
      MultiLine       =   -1  'True
      TabIndex        =   58
      Top             =   -120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t1 
      Height          =   495
      Left            =   4560
      TabIndex        =   57
      Text            =   "Text1"
      Top             =   -120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox summiss 
      Height          =   495
      Left            =   4320
      TabIndex        =   56
      Text            =   "Text1"
      Top             =   -240
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox suma 
      Height          =   495
      Left            =   4920
      TabIndex        =   55
      Text            =   "Text1"
      Top             =   -120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox Text10 
      Height          =   495
      Left            =   5160
      TabIndex        =   54
      Text            =   "Text1"
      Top             =   -240
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CommandButton cmdbill 
      BackColor       =   &H00C0E0FF&
      Caption         =   "Broker Details"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11400
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   10200
      Width           =   1095
   End
   Begin VB.CommandButton CMDVOU 
      BackColor       =   &H00C0E0FF&
      Caption         =   "Print Voucher"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   15720
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   10200
      Width           =   1095
   End
   Begin VB.CommandButton CMDINTPAID 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&INT PAID"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10200
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   10200
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc Adodc2 
      Height          =   375
      Left            =   9840
      Top             =   7200
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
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
      RecordSource    =   "DUET"
      Caption         =   "Adodc2"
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
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   8400
      Top             =   3000
      Visible         =   0   'False
      Width           =   2655
      _ExtentX        =   4683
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
      Connect         =   "DSN=DSNRTMF"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "DSNRTMF"
      OtherAttributes =   ""
      UserName        =   "rtMF"
      Password        =   "SAI_BABA"
      RecordSource    =   "DUEB"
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
   Begin VB.CommandButton CMDOK 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   9000
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   10200
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "frmduedet.frx":0066
      Height          =   4215
      Left            =   6960
      TabIndex        =   43
      TabStop         =   0   'False
      Top             =   5760
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   7435
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14737632
      HeadLines       =   1
      RowHeight       =   24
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
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   19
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
      BeginProperty Column04 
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
      BeginProperty Column05 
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
      BeginProperty Column06 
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
      BeginProperty Column07 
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
      BeginProperty Column08 
         DataField       =   "OLDBAL"
         Caption         =   "A.BAL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "TOTINT"
         Caption         =   "CUR-INT"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "NET"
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
         DataField       =   "BALV"
         Caption         =   "T.BAL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "PARTIC"
         Caption         =   "PARTIC"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
      BeginProperty Column17 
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
      BeginProperty Column18 
         DataField       =   "RETDT"
         Caption         =   "RETDT"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
            ColumnWidth     =   840.189
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   840.189
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   689.953
         EndProperty
         BeginProperty Column03 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   599.811
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   629.858
         EndProperty
         BeginProperty Column06 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column07 
            Object.Visible         =   0   'False
            ColumnWidth     =   555.024
         EndProperty
         BeginProperty Column08 
            Object.Visible         =   -1  'True
            ColumnWidth     =   750.047
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   705.26
         EndProperty
         BeginProperty Column10 
            Object.Visible         =   0   'False
            ColumnWidth     =   959.811
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   689.953
         EndProperty
         BeginProperty Column12 
            Object.Visible         =   -1  'True
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   659.906
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   915.024
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   1005.165
         EndProperty
         BeginProperty Column16 
            Object.Visible         =   0   'False
            ColumnWidth     =   464.882
         EndProperty
         BeginProperty Column17 
            Object.Visible         =   0   'False
            ColumnWidth     =   840.189
         EndProperty
         BeginProperty Column18 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739.906
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmduedet.frx":007B
      Height          =   3855
      Left            =   7080
      TabIndex        =   42
      TabStop         =   0   'False
      Top             =   1800
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   6800
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14737632
      Enabled         =   -1  'True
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
      ColumnCount     =   14
      BeginProperty Column00 
         DataField       =   "DAT"
         Caption         =   "DAT"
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
      BeginProperty Column04 
         DataField       =   "REASON"
         Caption         =   "REASON"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "BALV"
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
         DataField       =   "PARTIC"
         Caption         =   "PARTIC"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "DUEBYNUM"
         Caption         =   "DUEBYNUM"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
      BeginProperty Column11 
         DataField       =   "AGENT"
         Caption         =   "AGENT"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "AGENTAMT"
         Caption         =   "AGENTAMT"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   900.284
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   840.189
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   689.953
         EndProperty
         BeginProperty Column03 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column04 
            Object.Visible         =   0   'False
            ColumnWidth     =   794.835
         EndProperty
         BeginProperty Column05 
            Locked          =   -1  'True
            ColumnWidth     =   945.071
         EndProperty
         BeginProperty Column06 
            Locked          =   -1  'True
            ColumnWidth     =   1035.213
         EndProperty
         BeginProperty Column07 
            Locked          =   -1  'True
            ColumnWidth     =   1094.74
         EndProperty
         BeginProperty Column08 
            Locked          =   -1  'True
            ColumnWidth     =   3044.977
         EndProperty
         BeginProperty Column09 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column10 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column11 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column12 
            Object.Visible         =   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column13 
            Object.Visible         =   0   'False
            ColumnWidth     =   464.882
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00E0E0E0&
      Caption         =   "DUE TO"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   3735
      Left            =   120
      TabIndex        =   41
      Top             =   5760
      Width           =   6735
      Begin VB.TextBox txtintpaid 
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
         Left            =   4080
         TabIndex        =   28
         Text            =   " "
         Top             =   1920
         Width           =   1935
      End
      Begin VB.TextBox txtnet 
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
         Height          =   450
         Left            =   4080
         Locked          =   -1  'True
         TabIndex        =   50
         Text            =   " "
         Top             =   2520
         Width           =   1935
      End
      Begin VB.TextBox txtinttot 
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
         Height          =   375
         Left            =   4080
         Locked          =   -1  'True
         TabIndex        =   49
         Text            =   " "
         Top             =   3120
         Width           =   1215
      End
      Begin VB.TextBox txtint 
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
         Left            =   4080
         TabIndex        =   20
         Text            =   "0 "
         Top             =   1440
         Width           =   1095
      End
      Begin VB.TextBox txtduetoamt 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1440
         TabIndex        =   19
         Text            =   " "
         Top             =   1320
         Width           =   1455
      End
      Begin VB.TextBox txtduetopar 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1440
         TabIndex        =   18
         Text            =   " "
         Top             =   720
         Width           =   4695
      End
      Begin VB.OptionButton duetorec 
         BackColor       =   &H00E0E0E0&
         Caption         =   "RECEIPT"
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
         Height          =   450
         Left            =   1560
         TabIndex        =   16
         Top             =   285
         Width           =   1575
      End
      Begin VB.OptionButton duetopay 
         BackColor       =   &H00E0E0E0&
         Caption         =   "PAYMENT"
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
         Left            =   3600
         TabIndex        =   17
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Total Int :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   3000
         TabIndex        =   53
         Top             =   3120
         Width           =   975
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Int Amt Paid :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   2520
         TabIndex        =   52
         Top             =   1920
         Width           =   1365
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Net Amount :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   2640
         TabIndex        =   51
         Top             =   2520
         Width           =   1320
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Interest :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   3000
         TabIndex        =   48
         Top             =   1440
         Width           =   900
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Amount :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   480
         TabIndex        =   47
         Top             =   1320
         Width           =   900
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Particulars :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   120
         TabIndex        =   44
         Top             =   840
         Width           =   1245
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "DUE BY"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   4095
      Left            =   120
      TabIndex        =   31
      Top             =   1560
      Width           =   6855
      Begin VB.OptionButton duebyrec 
         BackColor       =   &H00E0E0E0&
         Caption         =   "RECEIPT"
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
         Height          =   435
         Left            =   1920
         TabIndex        =   5
         Top             =   240
         Width           =   1935
      End
      Begin VB.TextBox txtpar 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1440
         TabIndex        =   14
         Text            =   " "
         Top             =   2880
         Width           =   5055
      End
      Begin VB.TextBox txtother 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   1440
         TabIndex        =   13
         Text            =   " "
         Top             =   2235
         Width           =   1815
      End
      Begin VB.TextBox txtduebyno 
         BackColor       =   &H80000004&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   4920
         Locked          =   -1  'True
         TabIndex        =   15
         Text            =   " "
         Top             =   3480
         Width           =   1575
      End
      Begin VB.TextBox txttot 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   39
         Text            =   " "
         Top             =   3480
         Width           =   1575
      End
      Begin VB.TextBox txttax 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4680
         TabIndex        =   12
         Text            =   " "
         Top             =   1800
         Width           =   1935
      End
      Begin VB.TextBox txthpc 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   4680
         TabIndex        =   10
         Text            =   " "
         Top             =   1200
         Width           =   1935
      End
      Begin VB.TextBox txtrashen 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4680
         TabIndex        =   8
         Text            =   " "
         Top             =   720
         Width           =   1935
      End
      Begin VB.TextBox txtins 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   1440
         TabIndex        =   11
         Text            =   " "
         Top             =   1680
         Width           =   1815
      End
      Begin VB.TextBox txthpn 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   1440
         TabIndex        =   9
         Text            =   " "
         Top             =   1080
         Width           =   1815
      End
      Begin VB.TextBox txtto 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1440
         TabIndex        =   7
         Text            =   " "
         Top             =   675
         Width           =   1695
      End
      Begin VB.OptionButton duebypay 
         BackColor       =   &H00E0E0E0&
         Caption         =   "PAYMENT"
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
         Left            =   4440
         TabIndex        =   6
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Particulars:"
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
         Height          =   315
         Left            =   120
         TabIndex        =   46
         Top             =   2880
         Width           =   1230
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Others:"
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
         Height          =   315
         Left            =   480
         TabIndex        =   45
         Top             =   2280
         Width           =   795
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Balance Amt:"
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
         Height          =   315
         Left            =   3360
         TabIndex        =   40
         Top             =   3480
         Width           =   1395
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Total:"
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
         Height          =   315
         Left            =   720
         TabIndex        =   38
         Top             =   3480
         Width           =   600
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Tax:"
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
         Height          =   315
         Left            =   4080
         TabIndex        =   37
         Top             =   1680
         Width           =   450
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "H.P.C: "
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
         Height          =   315
         Left            =   3840
         TabIndex        =   36
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Rashen Card:"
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
         Height          =   315
         Left            =   3120
         TabIndex        =   35
         Top             =   720
         Width           =   1440
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Insurance:"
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
         Height          =   315
         Left            =   120
         TabIndex        =   34
         Top             =   1680
         Width           =   1140
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "H.P.N:"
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
         Height          =   315
         Left            =   600
         TabIndex        =   33
         Top             =   1080
         Width           =   705
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "To :"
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
         Height          =   315
         Left            =   960
         TabIndex        =   32
         Top             =   720
         Width           =   390
      End
   End
   Begin VB.TextBox txtaddr 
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
      Height          =   495
      Left            =   7080
      TabIndex        =   30
      Text            =   " "
      Top             =   -360
      Width           =   4455
   End
   Begin VB.TextBox txtname 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   510
      Left            =   120
      TabIndex        =   29
      Text            =   " "
      Top             =   0
      Width           =   8175
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Agent Amt"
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
      Left            =   3600
      TabIndex        =   72
      Top             =   9840
      Width           =   1290
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Agent Name :"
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
      Left            =   1080
      TabIndex        =   71
      Top             =   9480
      Width           =   1650
   End
End
Attribute VB_Name = "frmduedet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Public rr As rdoResultset
'DIM RE AS  rdoEnvironment
Dim ww


Private Sub cal()
On Error GoTo err
Dim max As rdoResultset
Dim DUEB As rdoResultset
Dim MA
Dim rr As rdoResultset
Dim STR As String
Dim str1 As String
Dim upd As rdoResultset
Dim NT As rdoResultset
Dim ntup As rdoResultset
Dim X, Y, Z
Dim D, f, i, J, k, l
Dim A, b, C, e, g, H, q As Currency
Dim DEL As rdoResultset

Set DUEB = RCC.OpenResultset("select MAX(BAL) AS BAL from dueb where acno=" & txtacno.Text & " and type='" & txttype.Text & "'")

txtduebyno.Text = DUEB("BAL")
 STR = "select * from dueb where acno=" & txtacno.Text & " and type='" & txttype.Text & "' order by dat,duebynum"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh


str1 = "select * from duet where acno=" & txtacno.Text & " and type='" & txttype.Text & "' ORDER BY SLNO"
Adodc2.RecordSource = str1
Adodc2.Refresh
DataGrid2.Refresh

Set DEL = RCC.OpenResultset("update duet set oldint=0,totint=0 where acno=" & txtacno.Text & " and type='" & txttype.Text & "' and sts='F'")
Dim OLDBAL, TOTINT
Set rr = RCC.OpenResultset("SELECT * FROM DUET WHERE type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " AND STS='T' ", rdOpenDynamic)

rr.MoveFirst
Do
i = Val(rr("int"))
f = rr("slno")
D = DateDiff("D", rr("DAT"), txtdate.Text)
If D < 0 Then
D = 0
End If
X = 12
Y = 30
Z = 100
A = X * Y * Z
b = 12 * i
C = b / A
l = Val(rr("oldbal"))
e = l * C * D
q = Round(e)
g = Val(rr("oldbal")) + e
'g = E
H = Round(g)
Set upd = RCC.OpenResultset("UPDATE DUET SET oldint=" & Val(q) & ",DAYS=" & Val(D) & ",RETDT='" & txtdate.Text & "' WHEre slno=" & f)
'Set UPD = RCC.OpenResultset("UPDATE DUET SET oldint=" & Val(Q) & ", totint=TOTINT+" & Val(Q) & ",DAYS=" & Val(d) & ",net=" & OLDBAL & "+" & TOTINT & " ,RETDT='" & TXTTODATE.Text & "' WHEre slno=" & f )
i = 0
f = 0
D = 0
X = 0
Y = 0
Z = 0
A = 0
b = 0
C = 0
l = 0
e = 0
q = 0
g = 0
H = 0
rr.MoveNext
Loop Until rr.EOF
Dim NT1 As rdoResultset
Dim NTTOT
Dim NTUPD
Dim UPP As rdoResultset
Dim abc As rdoResultset
Dim AAA
Dim BBB

Set NT = RCC.OpenResultset("select sum(OLDint) as OLDint from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text))
TOTINT = NT("OLDINT")

Set abc = RCC.OpenResultset("select sum(TOTint) as totint from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text))
AAA = abc("TOTINT")
Set NT1 = RCC.OpenResultset("select sum(INTPAID) as N from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " AND STS='T'")
NTTOT = NT1("N")
BBB = (TOTINT + AAA) - NTTOT
If Val(BBB) > 0 Then
NTUPD = (TOTINT + AAA) - NTTOT
Else
NTUPD = 0
End If

Set max = RCC.OpenResultset("SELECT MAX(SLNO) AS SLNO FROM DUET WHERE type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text))
MA = max("SLNO")

Set UPP = RCC.OpenResultset("UPDATE DUET SET NET=0 WHERE type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text))
Set ntup = RCC.OpenResultset("UPDATE DUET SET NET=" & NTUPD & " WHERE type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " AND SLNO=" & MA)
Dim inte As rdoResultset
Dim inter As rdoResultset
Set inte = RCC.OpenResultset("select sum(NET) as totint from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " and sts='T'  and slno=(select max(slno) from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " AND STS='T')")
txtinttot.Text = inte("totint")
Set inter = RCC.OpenResultset("select sum(balv) as net  from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " AND STS='T' and slno=(select max(slno) from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " AND STS='T')")
txtnet.Text = inter("NET")
TXTINT.Enabled = False
TXTINT.BackColor = &HC0C0C0
txtintpaid.Enabled = False
txtintpaid.BackColor = &HC0C0C0
STR = "select * from dueb where acno=" & txtacno.Text & " and type='" & txttype.Text & "' order by dat,duebynum"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh


str1 = "select * from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " ORDER BY SLNO"
Adodc2.RecordSource = str1
Adodc2.Refresh
DataGrid2.Refresh

Exit Sub
err:

Resume Next
End Sub

Private Sub CB_GotFocus()
duebyrec.Enabled = True
duebypay.Enabled = True
duetorec.Enabled = True
duetopay.Enabled = True
'If TXTTYPE.Text = "KAT" Or TXTTYPE.Text = "KT" Then
cmdbill.Enabled = True
'End If

End Sub

Private Sub CB_LostFocus()
If CB.Text = "" Then
CB.SetFocus
ElseIf CB.Text = "DUEBY-PAYMENT" Then
Frame1.Enabled = True
txtpar.Text = txttype.Text
duebypay.SetFocus
txtto.SetFocus
Frame4.Enabled = False
duebyrec.Enabled = False
duetorec.Enabled = False
duetopay.Enabled = False

ElseIf CB.Text = "DUEBY-RECEIPT" Then
Frame1.Enabled = True
txtpar.Text = txttype.Text
duebyrec.SetFocus
txtto.SetFocus
Frame4.Enabled = False
duebypay.Enabled = False
duetorec.Enabled = False
duetopay.Enabled = False

ElseIf CB.Text = "DUETO-RECEIPT" Then
Frame4.Enabled = True
'txtduetopar.Text = txttype.Text
duetorec.SetFocus
txtduetopar.SetFocus
Frame1.Enabled = False
duetopay.Enabled = False
duebyrec.Enabled = False
duebypay.Enabled = False

ElseIf CB.Text = "DUETO-PAYMENT" Then
Frame4.Enabled = True
'txtduetopar.Text = txttype.Text
duetopay.SetFocus
txtduetopar.SetFocus
Frame1.Enabled = False
duetorec.Enabled = False
duebyrec.Enabled = False
duebypay.Enabled = False

End If

End Sub



Private Sub cmdbill_Click()
Me.Hide
Me.MousePointer = 11
frmbrokerdet.Show
Me.MousePointer = 1

End Sub

Private Sub CmdDel_Click()
Dim A As rdoResultset
Dim b As rdoResultset
Dim C As rdoResultset
Dim D As rdoResultset
Dim e As rdoResultset
Dim f As rdoResultset
Dim i, J, k
Dim PAS
'Call clr
PAS = InputBox("ENTER PASSWORD ?", "PASSWORD")
If PAS = "DUEKEY" Then
i = InputBox("Please enter account number :", "Delete")

J = InputBox("Please enter type (MF / DF) :", "Delete")
J = UCase(J)


k = MsgBox("Are you sure !You want to Delete acount no  " & J & " -" & i, vbOKCancel)
If k = vbOK Then
Set A = RCC.OpenResultset("DELETE FROM duet WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set b = RCC.OpenResultset("DELETE FROM dueb WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set C = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE ACNO=" & i & " AND TYPE='" & J & "' and achead='DUETO A/C'")
Set D = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE ACNO=" & i & " AND TYPE='" & J & "' and achead='DUEBY A/C'")
Set e = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE ACNO=" & i & " AND TYPE='" & J & "' and achead='MISS INCOME A/C' AND BOOKMARK='DUETO INTEREST'")
MsgBox "Records deleted !!!"
txtacno.SetFocus
Else
Call CLE
End If
CMDDEL.Enabled = False
Else
MsgBox "WRONG PASSWORD !!", vbOKOnly
CMDDEL.Enabled = False
End If

End Sub

Private Sub cmdexit_Click()
Unload Me
'frmrepay.Show
'frmrepay.txtdate.SetFocus
End Sub


Private Sub CMDINTPAID_Click()
On Error GoTo err
Dim A, b, C, D
Dim rr As rdoResultset
Dim upd As rdoResultset
Dim X, Y, Z
Dim f, i, J, k, l
Dim e, g, H, q As Currency
Dim SBAL As rdoResultset
Dim DT
A = InputBox("ENTER INTEREST :")
Set SBAL = RCC.OpenResultset("SELECT SUM(BAL) AS BAL FROM DUEB WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")
Set rr = RCC.OpenResultset("SELECT * FROM DUEB WHERE type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " AND STS='T'  AND BAL>0 ", rdOpenDynamic)
k = 0
i = A
'f = rr("slno")
DT = Format(rr("DAT"), "DD-MMM-YY")

D = DateDiff("D", DT, txtdate.Text)
'If D < 0 Then
'D = 0
'End If
X = 12
Y = 30
Z = 100
A = X * Y * Z
b = 12 * i
C = b / A
l = Val(SBAL("bal"))
e = l * C * D
q = Round(e)
k = k + q

frmmis.txtamt.Text = k
frmmis.txtbillno.Text = txtacno.Text
frmmis.txttype.Text = txttype.Text
frmmis.txtpar.Text = "DUEBY INT PAID"
frmmis.CBOCODE.Text = "INT PAID"
frmmis.txtlno.Text = TXTNAME.Text
frmmis.txtdate.Text = txtdate.Text
frmmis.Show
Exit Sub
err:
MsgBox err.Description, vbOKOnly

End Sub

Private Sub cmdok_Click()
On Error Resume Next
 
 Dim rr As rdoResultset
Dim UPD3 As rdoResultset

Dim b As rdoResultset
Dim pay As rdoResultset
Dim SL As rdoResultset
Dim q, w, e
Dim oldint As rdoResultset
Dim OLDBAL As rdoResultset
Dim C, OI, ob
Dim rec As rdoResultset
Dim inte As rdoResultset
Dim FU As rdoResultset
Dim BAL As Currency
Dim upd As rdoResultset
Dim UPD1 As rdoResultset
Dim BALAN, CBAL
Dim DEL As rdoResultset
Dim UPD22 As rdoResultset
Dim del1 As rdoResultset
Dim BIM As rdoResultset
Dim bi As rdoResultset
Dim BM, BMA
Dim NETAMTREP
Me.MousePointer = 11
If CB.Text = "DUETO-PAYMENT" Then
formcoin.txtmainamtpay.Text = Val(txtduetoamt.Text)
formcoin.RP.Caption = "Payment"
ElseIf CB.Text = "DUETO-RECEIPT" Then
formcoin.txtmainamt.Text = Val(txtintpaid.Text) + Val(txtduetoamt.Text)
formcoin.Text1.Text = Val(txtintpaid.Text) + Val(txtduetoamt.Text)

formcoin.txtmainamtrec.Text = Val(txtintpaid.Text) + Val(txtduetoamt.Text)
formcoin.RP.Caption = "Receipt"
ElseIf CB.Text = "DUEBY-PAYMENT" Then
formcoin.txtmainamt.Text = Val(TXTTOT.Text)
formcoin.Text1.Text = Val(TXTTOT.Text)
formcoin.txtmainamtpay.Text = Val(TXTTOT.Text)
formcoin.RP.Caption = "Payment"
ElseIf CB.Text = "DUEBY-RECEIPT" Then
formcoin.txtmainamt.Text = Val(TXTTOT.Text)
formcoin.Text1.Text = Val(TXTTOT.Text)
formcoin.txtmainamtrec.Text = Val(TXTTOT.Text)
formcoin.RP.Caption = "Receipt"
End If

formcoin.TXTNAME.Text = "frmduedet"
formcoin.txtacno.Text = txtacno.Text
formcoin.txttype.Text = txttype.Text
formcoin.txtpar.Text = CB.Text
'
'
NETAMTREP = Val(txtduetoamt.Text) + Val(txtintpaid.Text)
Set DEL = RCC.OpenResultset("INSERT INTO DUEB(ACNO,TYPE,BAL,STS) VALUES(" & txtacno.Text & ",'" & txttype.Text & "',0,'D')")

If txtagent.Text <> "" And Val(txtagentamt.Text) > 0 Then
Set rr = RCC.OpenResultset("Insert Into dueb values('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "','AGENT DETAILS','" & txtpar & "',0,0,'" & txttime.Text & "',0,'" & txtagent.Text & "'," & Val(txtagentamt.Text) & ",'T',0)")
End If

If duebyrec.Value = True And Val(txtto.Text) > 0 Then
Set upd = RCC.OpenResultset("SELECT SUM(BAL) AS BAL FROM DUEB WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")
BALAN = upd("BAL")
CBAL = BALAN + Val(txtto.Text)
Set UPD1 = RCC.OpenResultset("UPDATE DUEB SET BAL=0 WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")
Set rr = RCC.OpenResultset("Insert Into dueb values('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "','TO','" & txtpar & "'," & Val(txtto.Text) & ",0,'" & txttime.Text & "'," & CBAL & ",'','','T',0)")

End If

If duebyrec.Value = True And Val(TXTHPN.Text) > 0 Then
Set upd = RCC.OpenResultset("SELECT SUM(BAL) AS BAL FROM DUEB WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")
BALAN = upd("BAL")
CBAL = BALAN + Val(TXTHPN.Text)
Set UPD1 = RCC.OpenResultset("UPDATE DUEB SET BAL=0 WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")

Set rr = RCC.OpenResultset("Insert Into dueb values('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "','HPN','" & txtpar & "'," & Val(TXTHPN.Text) & ",0,'" & txttime.Text & "'," & CBAL & ",'','','T',0)")
End If

If duebyrec.Value = True And Val(txtins.Text) > 0 Then
Set upd = RCC.OpenResultset("SELECT SUM(BAL) AS BAL FROM DUEB WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")
BALAN = upd("BAL")
CBAL = BALAN + Val(txtins.Text)
Set UPD1 = RCC.OpenResultset("UPDATE DUEB SET BAL=0 WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")

Set rr = RCC.OpenResultset("Insert Into dueb values('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "','INS','" & txtpar & "'," & Val(txtins.Text) & ",0,'" & txttime.Text & "'," & CBAL & ",'','','T',0)")
End If

If duebyrec.Value = True And Val(txtother.Text) > 0 Then
Set upd = RCC.OpenResultset("SELECT SUM(BAL) AS BAL FROM DUEB WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")
BALAN = upd("BAL")
CBAL = BALAN + Val(txtother.Text)
Set UPD1 = RCC.OpenResultset("UPDATE DUEB SET BAL=0 WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")

Set rr = RCC.OpenResultset("Insert Into dueb values('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "','OTHERS','" & txtpar & "'," & Val(txtother.Text) & ",0,'" & txttime.Text & "'," & CBAL & ",'','','T'," & CBAL & ")")
End If

If duebyrec.Value = True And Val(txtrashen.Text) > 0 Then
Set upd = RCC.OpenResultset("SELECT SUM(BAL) AS BAL FROM DUEB WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")
BALAN = upd("BAL")
CBAL = BALAN + Val(txtrashen.Text)
Set UPD1 = RCC.OpenResultset("UPDATE DUEB SET BAL=0 WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")

Set rr = RCC.OpenResultset("Insert Into dueb values('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "','RASHEN','" & txtpar & "'," & Val(txtrashen.Text) & ",0,'" & txttime.Text & "'," & CBAL & ",'','','T',0)")
End If

If duebyrec.Value = True And Val(TXTHPC.Text) > 0 Then
Set upd = RCC.OpenResultset("SELECT SUM(BAL) AS BAL FROM DUEB WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")
BALAN = upd("BAL")
CBAL = BALAN + Val(TXTHPC.Text)
Set UPD1 = RCC.OpenResultset("UPDATE DUEB SET BAL=0 WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")

Set rr = RCC.OpenResultset("Insert Into dueb values('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "','HPC','" & txtpar & "'," & Val(TXTHPC.Text) & ",0,'" & txttime.Text & "'," & CBAL & ",'','','T',0)")
End If

If duebyrec.Value = True And Val(TXTTAX.Text) > 0 Then
Set upd = RCC.OpenResultset("SELECT SUM(BAL) AS BAL FROM DUEB WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")
BALAN = upd("BAL")
CBAL = BALAN + Val(TXTTAX.Text)
Set UPD1 = RCC.OpenResultset("UPDATE DUEB SET BAL=0 WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")

Set rr = RCC.OpenResultset("Insert Into dueb values('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "','TAX','" & txtpar & "'," & Val(TXTTAX.Text) & ",0,'" & txttime.Text & "'," & CBAL & ",'','','T',0)")
End If
If duebypay.Value = True And Val(TXTTOT.Text) > 0 Then
Set UPD1 = RCC.OpenResultset("UPDATE DUEB SET BAL=0 WHERE ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")

Set b = RCC.OpenResultset("select sum(rec) as rec from dueb where acno=" & txtacno.Text & " and type='" & txttype.Text & "'")
Set pay = RCC.OpenResultset("select sum(pay) as pay  from dueb where acno=" & txtacno.Text & " and type='" & txttype.Text & "'")

C = b("rec") - (pay("pay") + Val(TXTTOT.Text))

Set rr = RCC.OpenResultset("Insert Into dueb values('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "','Payment','" & txtpar & "',0," & Val(TXTTOT.Text) & ",'" & txttime.Text & "'," & Val(C) & ",'','','T'," & Val(C) & ")")
End If

If duetopay.Value = True And Val(txtduetoamt.Text) > 0 Then

Set SL = RCC.OpenResultset("select max(slno) as max from duet")
If SL("MAX") <> "" Then
q = SL("max") + 1
Else
q = 0
End If

Dim SLQ As rdoResultset
Dim SLQQ
Set SLQ = RCC.OpenResultset("select max(slno) as max from duet WHERE ACNO=" & txtacno.Text & "  AND TYPE='" & txttype.Text & "'")
If SLQ("max") > 0 Then
SLQQ = SLQ("max")
Else
SLQQ = 0
End If

'If q = "" Or q = Null Then
'q = 0
'End If
Dim BALDT As rdoResultset
Dim BD
Dim uu
Set BALDT = RCC.OpenResultset("select  MAX(BALV) AS BALV from duet WHERE SLNO=" & SLQQ)

If BALDT("BALV") <> "" Then
BD = BALDT("BALV")
Else
BD = 0
End If

uu = BD + Val(txtduetoamt.Text)
Set rr = RCC.OpenResultset("INSERT INTO DUET VALUES('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "'," & Val(txtduetoamt.Text) & ",0," & Val(uu) & ",'" & txtduetopar.Text & "'," & Val(TXTINT.Text) & ",0,0,0,'T'," & Val(q) & "," & Val(txtduetoamt.Text) & ",0,0,'" & txtdate.Text & "'," & Val(uu) & ")")
End If

If duetorec.Value = True Then
Dim NT As rdoResultset
Dim NT1 As rdoResultset
Dim max As rdoResultset
Dim TOTINT, NTTOT, MA, NTUPD
Dim abc As rdoResultset
Dim AAA
Dim BBB
Set NT = RCC.OpenResultset("select sum(OLDint) as OLDint from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text))
If NT("oldint") <> "" Then
TOTINT = NT("OLDINT")
Else
TOTINT = 0
End If
Set abc = RCC.OpenResultset("select sum(TOTint) as totint from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text))
If abc("TOTINT") <> "" Then
AAA = abc("TOTINT")
Else
AAA = 0
End If

Set NT1 = RCC.OpenResultset("select sum(INTPAID) as N from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " AND STS='T'")
If NT1("N") >= 0 Then
NTTOT = NT1("N")
Else
NTTOT = 0
End If

BBB = (TOTINT + AAA) - NTTOT
If Val(BBB) > 0 Then
NTUPD = (TOTINT + AAA) - NTTOT
Else
NTUPD = 0
End If

Set max = RCC.OpenResultset("SELECT MAX(SLNO) AS SLNO FROM DUET WHERE type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text))
MA = max("SLNO")
Dim OINT, OBAL

Set oldint = RCC.OpenResultset("select sum(totint) as oldint from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " and sts='T'")
Set OLDBAL = RCC.OpenResultset("select sum(oldBAL) as oldBAL from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " and sts='T'")
If oldint("OLDINT") >= 0 Then
OINT = oldint("OLDINT")
Else
OINT = 0
End If
If OLDBAL("OLDBAL") >= 0 Then
OBAL = OLDBAL("OLDBAL")
Else
OBAL = 0
End If

OI = Val(OINT - Val(txtintpaid.Text))
ob = Val(OBAL - Val(txtduetoamt.Text))
'bal = Val(txtnet.Text) - ((Val(txtduetoamt.Text)) + (Val(txtintpaid.Text)))
BAL = Val(OI) + Val(ob)
Set SL = RCC.OpenResultset("select max(slno) as max from duet")
q = SL("max") + 1

Set inte = RCC.OpenResultset("select min(int) as minint from duet where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " and sts='T'")
If inte("minint") <> "" Then
w = inte("minint")
Else
w = 0
End If
If w < 0 Then
w = 0
End If
'w = 3
Dim ABCU, ACTAMTT, INTAMTT
ACTAMTT = (Val(txtnet.Text) + Val(txtinttot.Text))
INTAMTT = (Val(txtduetoamt.Text) + Val(txtintpaid.Text))
ABCU = ACTAMTT - INTAMTT
Set FU = RCC.OpenResultset("UPDATE DUET SET NET=0,STS='F',TOTINT=0, OLDINT=0,OLDBAL=0 where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " and sts='T'")
Set rec = RCC.OpenResultset("INSERT INTO DUET VALUES ('" & txtdate.Text & "'," & Val(txtacno.Text) & ",'" & txttype.Text & "','" & TXTNAME.Text & "',0," & Val(txtduetoamt.Text) & "," & ABCU & ",'" & txtduetopar.Text & "'," & Val(w) & "," & Val(NTUPD) & ",0," & Val(NTUPD) & ",'T'," & q & ",0," & Val(NTUPD) & "," & Val(txtintpaid) & ",'" & txtdate.Text & "'," & ABCU & ")")
'Set REC = RCC.OpenResultset("INSERT INTO DUET VALUES ('" & TXTTODATE.Text & "'," & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "','" & TXTNAME.Text & "',0," & Val(txtduetoamt.Text) & "," & Val(bal) & ",'" & txtduetopar.Text & "'," & w & "," & Val(txtinttot.Text) & ",0," & Val(bal) & ",'T'," & Q & "," & Val(OB) & "," & Val(bal) & "," & Val(txtintpaid) & ",'" & TXTTODATE.Text & "')")

End If
Dim DDDD As rdoResultset
Dim DUT
Dim DB1 As rdoResultset
Dim DY1 As rdoResultset
Dim mis11 As rdoResultset
Dim mis2
Set BIM = RCC.OpenResultset("select max(Slno) as ma from repbill1 where type='VOU'")
If BIM("ma") <> "" Then
BM = BIM("MA") + 1
Else
BM = 1
End If

Set bi = RCC.OpenResultset("select max(Slno) as ma from repbill1 where type='BDUEBY'")
If bi("ma") <> "" Then
BMA = bi("MA") + 1
Else
BMA = 1
End If

'Set DDDD = RCC.OpenResultset("select max(Slno) as ma from repbill1 where type='BDUETO'")
'DUT = DDDD("MA") + 1

Set mis11 = RCC.OpenResultset("select max(Slno) as ma from repbill1 where type='BMISS'")
mis2 = mis11("MA") + 1


If CB.Text = "DUETO-RECEIPT" Or CB.Text = "DUEBY-RECEIPT" Then
Set DDDD = RCC.OpenResultset("select max(BILLNO) as blno from billNO where type='R'")
ElseIf CB.Text = "DUETO-PAYMENT" Or CB.Text = "DUEBY-PAYMENT" Then
Set DDDD = RCC.OpenResultset("select max(BILLNO) as blno from billNO where type='V'")
End If

If DDDD("BLNO") <> "" Then
DUT = DDDD("BLNO") + 1
Else
DUT = 1
End If


If Val(TXTTOT.Text) > 0 Then
If duebypay.Value = True Then

Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(txtlno.Text) & ",'" & TXTNAME.Text & "'," & Val(DUT) & ",0," & Val(TXTTOT.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & txtpar.Text & "','" & txtdate.Text & "','DUEBY A/C','DUEBY A/C','" & SYSNAM & "')")
ElseIf duebyrec.Value = True Then
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(txtlno.Text) & ",'" & TXTNAME.Text & "'," & Val(DUT) & "," & Val(TXTTOT.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & txtpar.Text & "','" & txtdate.Text & "','DUEBY A/C','DUEBY A/C','" & SYSNAM & "')")
End If
End If


If Val(txtduetoamt.Text) > 0 Then
If duetopay.Value = True Then

Set DY1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(txtlno.Text) & ",'" & TXTNAME.Text & "'," & (DUT) & ",0," & Val(txtduetoamt.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & txtduetopar.Text & "','" & txtdate.Text & "','DUETO A/C','DUETO A/C')")
ElseIf duetorec.Value = True Then
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(txtlno.Text) & ",'" & TXTNAME.Text & "'," & Val(DUT) & "," & Val(txtduetoamt.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & txtduetopar.Text & "','" & txtdate.Text & "','DUETO A/C','DUETO A/C')")
End If
End If

If Val(txtintpaid.Text) > 0 Then
If duetorec.Value = True Then
Set DY1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(txtlno.Text) & ",'" & TXTNAME.Text & "'," & Val(DUT) & "," & Val(txtintpaid.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','DUETO INTEREST','" & txtdate.Text & "','MISS INCOME A/C','DUETO INTEREST','" & SYSNAM & "')")
End If
End If

If Val(txtagentamt.Text) > 0 Then
Set DY1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(txtlno.Text) & ",'" & TXTNAME.Text & "'," & Val(DUT) & ",0," & Val(txtagentamt.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','AGENT AMOUNT','" & txtdate.Text & "','E AND C A/C','E and C','" & SYSNAM & "')")
End If


Set del1 = RCC.OpenResultset("DELETE FROM DUEB WHERE STS='D' AND ACNO=" & txtacno.Text & " AND TYPE='" & txttype.Text & "'")





If duebyrec.Value = True And Val(TXTTOT.Text) > 0 Then
'Set bi = RCC.OpenResultset("INSERT INTO REPBILL VALUES(" & BMA & ",'BDUEDET','" & TXTNAME.Text & "','" & txtaddr.Text & "','DUEBY A/C','" & txtdate.Text & "'," & Val(txttot.Text) & ",'" & summiss.Text & "','B'," & Val(txtacno.Text) & ",'" & txttype.Text & "')")
Dim BP
For BP = 1 To 2

Printer.PaperSize = 123
Printer.FontName = "Times new roman"
Printer.Print
Printer.FontSize = 24
Printer.Print "                        RADHA AMMAAL FINANCE                         "
Printer.FontSize = 12
Printer.Print "                    NO :52, 1st Floor Nehru Bazzar, IOB Building, Uthukottai - 602026      "
'''''Printer.FontSize = 10
Printer.Print "                                                 9789584828, 9444334828"
Printer.FontSize = 16
'Printer.Print
Printer.Print "                                                          CASH BILL                           "
Printer.FontSize = 12
Printer.Print "                                                                                                                           Date : " & txtdate.Text & " Time : " & txttime.Text & "/" & fmlogin.txtUser.Text
Printer.Print "============================================================================================================="
Printer.FontSize = 14
Printer.Print
Printer.Print "B.No : " & BMA & "                   A/C No : " & txttype.Text & " - " & txtacno.Text & "       PARTICULARS :  DUEBY A/C  -  RECEIPT                            "
Printer.FontSize = 12
Printer.Print
Printer.Print "Name & Address                                                                                           "
Printer.Print "------------------"
Printer.FontSize = 16
Printer.Print TXTNAME.Text
Printer.FontSize = 12
Printer.Print txtpar.Text & "                                                                                                       "
Printer.Print "                                                                                                                                          "
Printer.Print
Printer.FontSize = 16
Printer.FontBold = True
Printer.Print "Rupees   :      " & TXTTOT.Text
Printer.FontSize = 12
Printer.FontBold = False
Printer.Print "                              (" & summiss.Text & ")"
Printer.Print
Printer.Print
Printer.Print "Cashier Signature                                                                                                                 Remitter Signature"
Printer.Print
Printer.Print "========================================================================================================="
Printer.Print
Next
Printer.EndDoc

Set UPD22 = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & BMA & " WHERE TYPE='BDUEBY'")


ElseIf duebypay.Value = True And Val(TXTTOT.Text) > 0 Then
'Set bi = RCC.OpenResultset("INSERT INTO REPBILL VALUES(" & bm & ",'VRAT','" & TXTNAME.Text & "','" & txtaddr.Text & "','DUEBY A/C','" & txtdate.Text & "'," & Val(txttot.Text) & ",'" & summiss.Text & "','V'," & Val(txtacno.Text) & ",'" & txttype.Text & "')")

Printer.PaperSize = 123
Printer.FontName = "Times new roman"
Printer.FontSize = 24

Printer.Print "                        RADHA AMMAAL FINANCE                         "
Printer.FontSize = 12
Printer.Print "                    NO :52, 1st Floor Nehru Bazzar, IOB Building, Uthukottai - 602026      "
'''''Printer.FontSize = 10
Printer.Print "                                                     9789584828, 9444334828 "
Printer.FontSize = 16
'Printer.Print
Printer.Print "                                                          VOUCHER                           "
Printer.FontSize = 12
Printer.Print "                                                                                                                           Date : " & txtdate.Text & " Time : " & txttime.Text & "/" & fmlogin.txtUser.Text
Printer.Print "============================================================================================================="
'Printer.Print "                                                 Received from "" THE RADHA AMMAAL FINANCE"; " "
Printer.FontSize = 14
Printer.Print
Printer.Print "V.No : " & BM & "                       A/C No : " & txttype.Text & " - " & txtacno.Text & "                   PARTICULARS : DUEBY A/C - PAYMENT"
Printer.FontSize = 12
Printer.Print
Printer.Print "Name & Address                                                                                         "
Printer.Print "-----------------"
Printer.FontSize = 16
Printer.Print TXTNAME.Text & "                                                                       "
Printer.FontSize = 12
Printer.Print txtpar.Text & "                                                                                                    "
Printer.Print
Printer.FontSize = 16
Printer.FontBold = True
Printer.Print "Rupees   :     " & TXTTOT.Text
Printer.FontSize = 12
Printer.FontBold = False
Printer.Print "                            (" & summiss.Text & ")"
Printer.Print
Printer.Print
Printer.Print "Passed for Payment                                                                                                                   Received Payment"
Printer.Print
Printer.Print
Printer.Print "(Managing Director)                                                                                                                      (Signature)"
Printer.Print
Printer.Print "========================================================================================================="
Printer.Print
Printer.EndDoc
Set UPD22 = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & BM & " WHERE TYPE='VOU'")




ElseIf duetopay.Value = True And Val(txtduetoamt.Text) > 0 Then
'Set bi = RCC.OpenResultset("INSERT INTO REPBILL VALUES(" & bm & ",'VRAT','" & txtname.Text & "','" & txtaddr.Text & "','DUETO A/C','" & txtdate.Text & "'," & Val(NETAMTREP) & ",'" & suma.Text & "','V'," & Val(txtacno.Text) & ",'" & TXTTYPE.Text & "')")
Printer.PaperSize = 123
Printer.FontName = "Times new roman"
Printer.FontSize = 24
Printer.Print
'Printer.Print

Printer.Print "                        RADHA AMMAAL FINANCE                         "
Printer.FontSize = 12
Printer.Print "                    NO :52, 1st Floor Nehru Bazzar, IOB Building, Uthukottai - 602026      "
'''''Printer.FontSize = 10
Printer.Print "                                                     9789584828, 9444334828 "
Printer.FontSize = 16
'Printer.Print
Printer.Print "                                                          VOUCHER                           "
Printer.FontSize = 12
Printer.Print "                                                                                                                           Date : " & txtdate.Text & " Time : " & txttime.Text & "/" & fmlogin.txtUser.Text
Printer.Print "============================================================================================================="
'Printer.Print "                                                 Received from "" THE RADHA AMMAAL FINANCE"; " "
Printer.FontSize = 14
Printer.Print
Printer.Print "V.No : " & BM & "                       A/C No : " & txttype.Text & " - " & txtacno.Text & "                   PARTICULARS : DUETO A/C - PAYMENT"
Printer.FontSize = 12
Printer.Print
Printer.Print "Name & Address                                                                                         "
Printer.Print "-----------------"
Printer.FontSize = 16
Printer.Print TXTNAME.Text & "                                                                       "
Printer.FontSize = 12
Printer.Print txtduetopar.Text & "                                                                                                    "
Printer.Print
Printer.FontSize = 16
Printer.FontBold = True
Printer.Print "Rupees   :     " & NETAMTREP
Printer.FontSize = 12
Printer.FontBold = False
Printer.Print "                            (" & suma.Text & ")"
Printer.Print
Printer.Print
Printer.Print "Passed for Payment                                                                                                                   Received Payment"
Printer.Print
Printer.Print
Printer.Print "(Managing Director)                                                                                                                      (Signature)"
Printer.Print
Printer.Print "========================================================================================================="
Printer.Print
Printer.EndDoc
Set UPD22 = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & BM & " WHERE TYPE='VOU'")

ElseIf duetorec.Value = True And Val(NETAMTREP) > 0 Then
'Set bi = RCC.OpenResultset("INSERT INTO REPBILL VALUES(" & bm & ",'BDUEDET','" & TXTNAME.Text & "','" & txtaddr.Text & "','DUETO A/C','" & txtdate.Text & "'," & Val(NETAMTREP) & ",'" & suma.Text & "','B'," & Val(txtacno.Text) & ",'" & txttype.Text & "')")
For BP = 1 To 2

Printer.PaperSize = 123
Printer.FontName = "Times new roman"
Printer.Print

Printer.FontSize = 24
Printer.Print "                        RADHA AMMAAL FINANCE                         "
Printer.FontSize = 12
Printer.Print "                    NO :52, 1st Floor Nehru Bazzar, IOB Building, Uthukottai - 602026      "
'''''Printer.FontSize = 10
Printer.Print "                                                 9789584828, 9444334828"
Printer.FontSize = 16
'Printer.Print
Printer.Print "                                                          CASH BILL                           "
Printer.FontSize = 12
Printer.Print "                                                                                                                           Date : " & txtdate.Text & " Time : " & txttime.Text & "/" & fmlogin.txtUser.Text
Printer.Print "============================================================================================================="
Printer.FontSize = 14
Printer.Print
Printer.Print "B.No : " & DUT & "                   A/C No : " & txttype.Text & " - " & txtacno.Text & "       PARTICULARS :  DUETO A/C  -  Principle (" & txtduetoamt.Text & ") + Interest (" & txtintpaid.Text & ")                         "
Printer.FontSize = 12
Printer.Print
Printer.Print "Name & Address                                                                                           "
Printer.Print "------------------"
Printer.FontSize = 16
Printer.Print TXTNAME.Text & "                                                                           "
Printer.FontSize = 12
Printer.Print txtduetopar.Text & "                                                                                                       "
Printer.Print "                                                                                                                                          "
Printer.Print
Printer.FontSize = 16
Printer.FontBold = True
Printer.Print "Rupees   :      " & NETAMTREP
Printer.FontSize = 12
Printer.FontBold = False
Printer.Print "                              (" & suma.Text & ")"
Printer.Print
Printer.Print
Printer.Print "Cashier Signature                                                                                                                 Remitter Signature"
Printer.Print
Printer.Print "========================================================================================================="
Printer.Print
Printer.EndDoc
Next

Set UPD22 = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO= " & Val(DUT) & " WHERE TYPE='BDUETO'")


ElseIf Val(txtagentamt.Text) > 0 Then
'Set bi = RCC.OpenResultset("INSERT INTO REPBILL VALUES(" & bm & ",'VRAT','" & txtagent.Text & "','" & txtaddr.Text & "','AGENT COMMISSION','" & txtdate.Text & "'," & Val(txtagentamt.Text) & ",'" & suma.Text & "','V'," & Val(txtacno.Text) & ",'" & txttype.Text & "')")
Printer.PaperSize = 123
Printer.FontName = "Times new roman"
Printer.FontSize = 24
Printer.Print
Printer.Print
Printer.Print

Printer.Print "                        RADHA AMMAAL FINANCE                         "
Printer.FontSize = 12
Printer.Print "                    NO :52, 1st Floor Nehru Bazzar, IOB Building, Uthukottai - 602026      "
'''''Printer.FontSize = 10
Printer.Print "                                                     9789584828, 9444334828 "
Printer.FontSize = 16
'Printer.Print
Printer.Print "                                                          VOUCHER                           "
Printer.FontSize = 12
Printer.Print "                                                                                                                           Date : " & txtdate.Text & " Time : " & txttime.Text & "/" & fmlogin.txtUser.Text
Printer.Print "============================================================================================================="
'Printer.Print "                                                 Received from "" THE RADHA AMMAAL FINANCE"; " "
Printer.FontSize = 14
Printer.Print
Printer.Print "V.No : " & BM & "                       A/C No : " & txttype.Text & " - " & txtacno.Text & "                   PARTICULARS : Agent Commission"
Printer.FontSize = 12
Printer.Print
Printer.Print "Name & Address                                                                                         "
Printer.Print "-----------------"
Printer.FontSize = 16
Printer.Print txtagent.Text & "                                                                       "
Printer.FontSize = 12
Printer.Print txtpar.Text & "                                                                                                    "
Printer.Print
Printer.FontSize = 16
Printer.FontBold = True
Printer.Print "Rupees   :     " & txtagentamt.Text
Printer.FontSize = 12
Printer.FontBold = False
Printer.Print "                            (" & suma.Text & ")"
Printer.Print
Printer.Print
Printer.Print "Passed for Payment                                                                                                                   Received Payment"
Printer.Print
Printer.Print
Printer.Print "(Managing Director)                                                                                                                      (Signature)"
Printer.Print
Printer.Print "========================================================================================================="
Printer.Print
Printer.EndDoc
Set UPD22 = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & BM & " WHERE TYPE='VOU'")

End If
If Val(txtintpaid.Text) > 0 Then
Set UPD3 = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & mis2 & " WHERE TYPE='BMISS'")
End If

Call CLE

Me.MousePointer = 1
CMDDEL.Enabled = True
formcoin.Show

End Sub
Private Sub CLE()
txtagentamt.Enabled = True
txtto.Text = ""
TXTHPN.Text = ""
txtins.Text = ""
txtother.Text = ""
txtrashen.Text = ""
TXTHPC.Text = ""
TXTTAX.Text = ""
txtpar.Text = ""
TXTTOT.Text = ""
txtduebyno.Text = ""
txtduetopar.Text = ""
txtduetoamt.Text = ""
TXTINT.Text = ""
txtinttot.Text = ""
txtnet.Text = ""
txtagent.Text = ""
txtagentamt.Text = ""
txtintpaid.Text = ""
txtacno.SetFocus

End Sub

Private Sub CMDVOU_Click()
Dim rr As rdoResultset
Dim MA
Me.MousePointer = 11
Set rr = RCC.OpenResultset("SELECT MAX(SLNO) AS MA FROM REPBILL WHERE  TYPE='VRAT'")
MA = rr("MA")

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from repbill where  SLNO=" & MA & " AND TYPE='VRAT'"
CMD.CommandType = adCmdText
Set repbill.DataSource = CMD.Execute
repbill.Show
Me.MousePointer = 1

End Sub

Private Sub DEL_Click()

End Sub

Private Sub Command1_Click()
Unload Me

End Sub

Private Sub Combo1_Change()

End Sub

Private Sub Combo1_GotFocus()


End Sub

Private Sub Combo1_LostFocus()

End Sub

Private Sub Form_Load()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim STR As String
Dim str1 As String
txttime.Text = Format(Now, "HH:MM:SS")

'Call M.conn
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
txtdate.Text = Format(Now, "dd-mmm-yy")
'txttodate.Text = Format(Now, "DD-MMM-YY")

STR = "select * from dueb where acno=''"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh
duetorec.Enabled = False
duetopay.Enabled = False
duebyrec.Enabled = False
duebypay.Enabled = False

str1 = "select * from duet where acno=''"
Adodc2.RecordSource = str1
Adodc2.Refresh
DataGrid2.Refresh
'txttype.SetFocus
cmdbill.Enabled = False

End Sub

Private Sub Text17_Change()

End Sub

Private Sub Form_Unload(Cancel As Integer)
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("DELETE FROM DUET WHERE STS='D'")

End Sub

Private Sub Frame3_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub Frame6_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub txtacno_GotFocus()
Frame1.Enabled = False
Frame4.Enabled = False
cmdbill.Enabled = False

End Sub

Private Sub txtagent_GotFocus()
Call PINT
If Val(txtduetoamt.Text) > 0 Then
txtagentamt.Enabled = False
ElseIf Val(txtintpaid.Text) > 0 Then
txtagentamt.Enabled = False
ElseIf Val(TXTTOT.Text) > 0 Then
txtagentamt.Enabled = False
End If

End Sub

Private Sub txtagentamt_LostFocus()
Call AGT
If Val(txtagentamt.Text) > 0 Then
cmdok.Enabled = True
cmdok.SetFocus
End If

End Sub

Private Sub TXTDATE_KeyUp(KeyCode As Integer, Shift As Integer)
Dim i, k
If KeyCode = 13 Then
i = InputBox("PLEASE ENTER PASSWORD !!", "PASSWORD")
If i = "DAYKEY" Then
k = InputBox("Enter Date (DD-MMM-YY) !!", "Date")
txtdate.Text = k
End If
End If

End Sub

Private Sub TXTDATE_LostFocus()
Call cal
End Sub

Private Sub txtduetoamt_GotFocus()
'If duetopay.Value = True Then
'txtint.Enabled = True
'txtint.BackColor = &H80000005
'End If
'If duetorec.Value = True Then
'txtintpaid.Enabled = True
'txtintpaid.BackColor = &H80000005
'End If

End Sub

Private Sub txtduetoamt_LostFocus()
cmdok.Enabled = True

End Sub

Private Sub txtduetopar_GotFocus()
If duetorec.Value = False And duetopay.Value = False Then
MsgBox "Please select an option !!"
txtdate.SetFocus
End If
If duetorec.Value = True Or duetopay.Value = True Then
Frame1.Enabled = False
End If

End Sub

Private Sub txtint_GotFocus()
TXTINT.Text = 3
End Sub

Private Sub txtintpaid_GotFocus()
txtintpaid.Text = 0
End Sub

Private Sub txtpar_LostFocus()

TXTTOT.Text = Val(txtto.Text) + Val(TXTHPN.Text) + Val(txtins.Text) + Val(txtother.Text) + Val(txtrashen.Text) + Val(TXTHPC.Text) + Val(TXTTAX.Text)
If Val(TXTTOT.Text) <= 0 Then
MsgBox "please enter some amount !!"
txtto.SetFocus
Else
cmdok.Enabled = True
Call prin
End If

End Sub



Private Sub TXTTODATE_LostFocus()
Call cal

End Sub


Private Sub PINT()
Dim l
t1.Text = ""
t2.Text = ""
t3.Text = ""
t4.Text = ""
t5.Text = ""
t6.Text = ""
t7.Text = ""
t8.Text = ""
t9.Text = ""
words.Text = ""
suma.Text = ""
Dim A
Dim IFG
IFG = Val(txtduetoamt.Text) + Val(txtintpaid.Text)

A = Val(IFG)
l = Len(A)

If l = 1 Then
t2.Text = Right(Val(IFG), 1)
ElseIf l = 2 Then
t2.Text = Right(Val(IFG), 2)
ElseIf l = 3 Then
t2.Text = Right(Val(IFG), 2)
t3.Text = Left(Val(IFG), 1)
ElseIf l = 4 Then
t2.Text = Right(Val(IFG), 2)
t3.Text = Right(Val(IFG), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(IFG), 1)

ElseIf l = 5 Then
t2.Text = Right(Val(IFG), 2)
t3.Text = Right(Val(IFG), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(IFG), 2)
ElseIf l = 6 Then
t2.Text = Right(Val(IFG), 2)
t3.Text = Right(Val(IFG), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(IFG), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(IFG), 1)
ElseIf l = 7 Then
t2.Text = Right(Val(IFG), 2)
t3.Text = Right(Val(IFG), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(IFG), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(IFG), 2)
End If
Call tens
Call hund
Call thous
Call lak
suma.Text = t9.Text + t8.Text + t7.Text + t6.Text
End Sub


Private Sub AGT()
suma = 0
Dim l
t1.Text = ""
t2.Text = ""
t3.Text = ""
t4.Text = ""
t5.Text = ""
t6.Text = ""
t7.Text = ""
t8.Text = ""
t9.Text = ""
words.Text = ""
suma.Text = ""
Dim A
Dim IFG
IFG = Val(txtagentamt.Text)

A = Val(IFG)
l = Len(A)

If l = 1 Then
t2.Text = Right(Val(IFG), 1)
ElseIf l = 2 Then
t2.Text = Right(Val(IFG), 2)
ElseIf l = 3 Then
t2.Text = Right(Val(IFG), 2)
t3.Text = Left(Val(IFG), 1)
ElseIf l = 4 Then
t2.Text = Right(Val(IFG), 2)
t3.Text = Right(Val(IFG), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(IFG), 1)

ElseIf l = 5 Then
t2.Text = Right(Val(IFG), 2)
t3.Text = Right(Val(IFG), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(IFG), 2)
ElseIf l = 6 Then
t2.Text = Right(Val(IFG), 2)
t3.Text = Right(Val(IFG), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(IFG), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(IFG), 1)
ElseIf l = 7 Then
t2.Text = Right(Val(IFG), 2)
t3.Text = Right(Val(IFG), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(IFG), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(IFG), 2)
End If
Call tens
Call hund
Call thous
Call lak
suma.Text = t9.Text + t8.Text + t7.Text + t6.Text
End Sub

Private Sub prin()
Dim l
t1.Text = ""
t2.Text = ""
t3.Text = ""
t4.Text = ""
t5.Text = ""
t6.Text = ""
t7.Text = ""
t8.Text = ""
t9.Text = ""
words.Text = ""
summiss.Text = ""
Dim A
A = Val(TXTTOT.Text)
l = Len(A)

If l = 1 Then
t2.Text = Right(Val(TXTTOT.Text), 1)
ElseIf l = 2 Then
t2.Text = Right(Val(TXTTOT.Text), 2)
ElseIf l = 3 Then
t2.Text = Right(Val(TXTTOT.Text), 2)
t3.Text = Left(Val(TXTTOT.Text), 1)
ElseIf l = 4 Then
t2.Text = Right(Val(TXTTOT.Text), 2)
t3.Text = Right(Val(TXTTOT.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(TXTTOT.Text), 1)

ElseIf l = 5 Then
t2.Text = Right(Val(TXTTOT.Text), 2)
t3.Text = Right(Val(TXTTOT.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(TXTTOT.Text), 2)
ElseIf l = 6 Then
t2.Text = Right(Val(TXTTOT.Text), 2)
t3.Text = Right(Val(TXTTOT.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(TXTTOT.Text), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(TXTTOT.Text), 1)
ElseIf l = 7 Then
t2.Text = Right(Val(TXTTOT.Text), 2)
t3.Text = Right(Val(TXTTOT.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(TXTTOT.Text), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(TXTTOT.Text), 2)
End If
Call tens
Call hund
Call thous
Call lak
summiss.Text = t9.Text + t8.Text + t7.Text + t6.Text


End Sub
Private Sub pAGENT()
Dim l
t1.Text = ""
t2.Text = ""
t3.Text = ""
t4.Text = ""
t5.Text = ""
t6.Text = ""
t7.Text = ""
t8.Text = ""
t9.Text = ""
words.Text = ""
summiss.Text = ""
Dim A
A = Val(txtagentamt.Text)
l = Len(A)

If l = 1 Then
t2.Text = Right(Val(txtagentamt.Text), 1)
ElseIf l = 2 Then
t2.Text = Right(Val(txtagentamt.Text), 2)
ElseIf l = 3 Then
t2.Text = Right(Val(txtagentamt.Text), 2)
t3.Text = Left(Val(txtagentamt.Text), 1)
ElseIf l = 4 Then
t2.Text = Right(Val(txtagentamt.Text), 2)
t3.Text = Right(Val(txtagentamt.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(txtagentamt.Text), 1)

ElseIf l = 5 Then
t2.Text = Right(Val(txtagentamt.Text), 2)
t3.Text = Right(Val(txtagentamt.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(txtagentamt.Text), 2)
ElseIf l = 6 Then
t2.Text = Right(Val(txtagentamt.Text), 2)
t3.Text = Right(Val(txtagentamt.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(txtagentamt.Text), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(txtagentamt.Text), 1)
ElseIf l = 7 Then
t2.Text = Right(Val(txtagentamt.Text), 2)
t3.Text = Right(Val(txtagentamt.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(txtagentamt.Text), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(txtagentamt.Text), 2)
End If
Call tens
Call hund
Call thous
Call lak
summiss.Text = t9.Text + t8.Text + t7.Text + t6.Text


End Sub

Private Sub pwords()

If ww = 1 Then
words.Text = "One"
ElseIf ww = 2 Then
words.Text = "Two"
ElseIf ww = 3 Then
words.Text = "Three"
ElseIf ww = 4 Then
words.Text = "Four"
ElseIf ww = 5 Then
words.Text = "Five"
ElseIf ww = 6 Then
words.Text = "Six"
ElseIf ww = 7 Then
words.Text = "Seven"
ElseIf ww = 8 Then
words.Text = "Eight"
ElseIf ww = 9 Then
words.Text = "Nine"
ElseIf ww = 10 Then
words.Text = "Ten"
ElseIf ww = 11 Then
words.Text = "Eleven"
ElseIf ww = 12 Then
words.Text = "Twelve"
ElseIf ww = 13 Then
words.Text = "Thirteen"
ElseIf ww = 14 Then
words.Text = "Forteen"
ElseIf ww = 15 Then
words.Text = "Fivfteen"
ElseIf ww = 16 Then
words.Text = "Sixteen"
ElseIf ww = 17 Then
words.Text = "Seventeen"
ElseIf ww = 18 Then
words.Text = "Eighteen"
ElseIf ww = 19 Then
words.Text = "Ninteen"
ElseIf ww = 20 Then
words.Text = "Twenty"
ElseIf ww = 21 Then
words.Text = "Twenty One"
ElseIf ww = 22 Then
words.Text = "Twenty Two"
ElseIf ww = 23 Then
words.Text = "Twenty Three"
ElseIf ww = 24 Then
words.Text = "Twenty Four"
ElseIf ww = 25 Then
words.Text = "Twenty Five"
ElseIf ww = 26 Then
words.Text = "Twenty Six"
ElseIf ww = 27 Then
words.Text = "Twenty Seven"
ElseIf ww = 28 Then
words.Text = "Twenty Eight"
ElseIf ww = 29 Then
words.Text = "Twenty Nine"
ElseIf ww = 30 Then
words.Text = "Thirty"

ElseIf ww = 31 Then
words.Text = "Thirty One"
ElseIf ww = 32 Then
words.Text = "Thirty Two"
ElseIf ww = 33 Then
words.Text = "Thirty Three"
ElseIf ww = 34 Then
words.Text = "Thirty Four"
ElseIf ww = 35 Then
words.Text = "Thirty Five"
ElseIf ww = 36 Then
words.Text = "Thirty Six"
ElseIf ww = 37 Then
words.Text = "Thirty Seven"
ElseIf ww = 38 Then
words.Text = "Thirty Eight"
ElseIf ww = 39 Then
words.Text = "Thirty Nine"
ElseIf ww = 40 Then
words.Text = "Forty"

ElseIf ww = 41 Then
words.Text = "Forty One"
ElseIf ww = 42 Then
words.Text = "Forty Two"
ElseIf ww = 43 Then
words.Text = "Forty Three"
ElseIf ww = 44 Then
words.Text = "Forty Four"
ElseIf ww = 45 Then
words.Text = "Forty Five"
ElseIf ww = 46 Then
words.Text = "Forty Six"
ElseIf ww = 47 Then
words.Text = "Forty Seven"
ElseIf ww = 48 Then
words.Text = "Forty Eight"
ElseIf ww = 49 Then
words.Text = "Forty Nine"
ElseIf ww = 50 Then
words.Text = "Fifty"


ElseIf ww = 51 Then
words.Text = "Fifty One"
ElseIf ww = 52 Then
words.Text = "Fifty Two"
ElseIf ww = 53 Then
words.Text = "Fifty Three"
ElseIf ww = 54 Then
words.Text = "Fifty Four"
ElseIf ww = 55 Then
words.Text = "Fifty Five"
ElseIf ww = 56 Then
words.Text = "Fifty Six"
ElseIf ww = 57 Then
words.Text = "Fifty Seven"
ElseIf ww = 58 Then
words.Text = "Fifty Eight"
ElseIf ww = 59 Then
words.Text = "Fifty Nine"
ElseIf ww = 60 Then
words.Text = "Sixty"


ElseIf ww = 61 Then
words.Text = "Sixty One"
ElseIf ww = 62 Then
words.Text = "Sixty Two"
ElseIf ww = 63 Then
words.Text = "Sixty Three"
ElseIf ww = 64 Then
words.Text = "Sixty Four"
ElseIf ww = 65 Then
words.Text = "Sixty Five"
ElseIf ww = 66 Then
words.Text = "Sixty Six"
ElseIf ww = 67 Then
words.Text = "Sixty Seven"
ElseIf ww = 68 Then
words.Text = "Sixty Eight"
ElseIf ww = 69 Then
words.Text = "Sixty Nine"
ElseIf ww = 70 Then
words.Text = "Seventy"


ElseIf ww = 71 Then
words.Text = "Seventy One"
ElseIf ww = 72 Then
words.Text = "Seventy Two"
ElseIf ww = 73 Then
words.Text = "Seventy Three"
ElseIf ww = 74 Then
words.Text = "Seventy Four"
ElseIf ww = 75 Then
words.Text = "Seventy Five"
ElseIf ww = 76 Then
words.Text = "Seventy Six"
ElseIf ww = 77 Then
words.Text = "Seventy Seven"
ElseIf ww = 78 Then
words.Text = "Seventy Eight"
ElseIf ww = 79 Then
words.Text = "Seventy Nine"
ElseIf ww = 80 Then
words.Text = "Eighty"


ElseIf ww = 81 Then
words.Text = "Eighty One"
ElseIf ww = 82 Then
words.Text = "Eighty Two"
ElseIf ww = 83 Then
words.Text = "Eighty Three"
ElseIf ww = 84 Then
words.Text = "Eighty Four"
ElseIf ww = 85 Then
words.Text = "Eighty Five"
ElseIf ww = 86 Then
words.Text = "Eighty Six"
ElseIf ww = 87 Then
words.Text = "Eighty Seven"
ElseIf ww = 88 Then
words.Text = "Eighty Eight"
ElseIf ww = 89 Then
words.Text = "Eighty Nine"
ElseIf ww = 90 Then
words.Text = "Ninty"

ElseIf ww = 91 Then
words.Text = "Ninty One"
ElseIf ww = 92 Then
words.Text = "Ninty Two"
ElseIf ww = 93 Then
words.Text = "Ninty Three"
ElseIf ww = 94 Then
words.Text = "Ninty Four"
ElseIf ww = 95 Then
words.Text = "Ninty Five"
ElseIf ww = 96 Then
words.Text = "Ninty Six"
ElseIf ww = 97 Then
words.Text = "Ninty Seven"
ElseIf ww = 98 Then
words.Text = "Ninty Eight"
ElseIf ww = 99 Then
words.Text = "Ninty Nine"
End If


End Sub

Private Sub tens()
ww = 0
words.Text = ""
ww = Val(t2.Text)
Call pwords
t6.Text = words.Text + " Rupees Only"

End Sub
Private Sub hund()
If Val(t2.Text) > 0 Then
If Val(t3.Text) > 0 Then
ww = 0
words.Text = ""
ww = Val(t3.Text)
Call pwords
t7.Text = words.Text + " hundred and  "
End If
Else
If Val(t3.Text) > 0 Then
ww = 0
words.Text = ""
ww = Val(t3.Text)
Call pwords
t7.Text = words.Text + " hundred "
End If
End If

End Sub

Private Sub thous()
If Val(t4.Text) > 0 Then

ww = 0
words.Text = ""
ww = Val(t4.Text)
Call pwords
t8.Text = words.Text + " thousand "
End If

End Sub
Private Sub lak()
If Val(t5.Text) > 0 Then
ww = 0
words.Text = ""
ww = Val(t5.Text)
Call pwords
t9.Text = words.Text + " lakhs "
End If

End Sub

Private Sub TXTTYPE_GotFocus()
duebyrec.Value = False
duebypay.Value = False
duetopay.Value = False
duetorec.Value = False
TXTTOT.Text = ""
txtduetoamt.Text = ""
End Sub

Private Sub TXTTYPE_LostFocus()
On Error GoTo err
cmdok.Enabled = False
Dim rr As rdoResultset
Dim STR As String
Dim str1 As String
Set rr = RCC.OpenResultset("select * from newentry where acno=" & txtacno.Text & " and type='" & txttype.Text & "'")
TXTNAME.Text = rr("hname")
TXTADDR.Text = rr("haddr")
Call cal
If txttype.Text = "SHR" Then
Set rr = RCC.OpenResultset("select * from SHAR where acno=" & txtacno.Text & " and type='" & txttype.Text & "'")
TXTNAME.Text = rr("name")
TXTADDR.Text = rr("addr")
Call cal
End If

Frame4.Enabled = True
Frame1.Enabled = True

Exit Sub
err:
If err.Number = 40002 Then
MsgBox "Please check acount number and type !!"
txtacno.SetFocus
End If


End Sub

