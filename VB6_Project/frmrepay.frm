VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmrepay 
   BackColor       =   &H00008080&
   Caption         =   " Kubera Auto Traders"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   11010
   ScaleWidth      =   15240
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton CMDINTPAID 
      BackColor       =   &H0080C0FF&
      Caption         =   "&Int Paid"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   12600
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   74
      Top             =   2160
      Width           =   855
   End
   Begin MSMask.MaskEdBox txtdate 
      Height          =   495
      Left            =   4920
      TabIndex        =   2
      Top             =   120
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   873
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   32896
      ForeColor       =   16777215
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
   Begin VB.TextBox txtvalied 
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "d MMM yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   3
      EndProperty
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2040
      TabIndex        =   72
      TabStop         =   0   'False
      Text            =   " "
      Top             =   1440
      Width           =   1455
   End
   Begin VB.TextBox summiss 
      Height          =   495
      Left            =   5400
      TabIndex        =   71
      Text            =   "Text1"
      Top             =   4800
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox suma 
      Height          =   495
      Left            =   -480
      TabIndex        =   70
      Text            =   "Text1"
      Top             =   5280
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox t1 
      Height          =   495
      Left            =   -240
      TabIndex        =   69
      Text            =   "Text1"
      Top             =   5520
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   -480
      MultiLine       =   -1  'True
      TabIndex        =   68
      Top             =   5760
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox t9 
      Height          =   495
      Left            =   1560
      TabIndex        =   67
      Text            =   "Text9"
      Top             =   5640
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox t8 
      Height          =   495
      Left            =   1080
      TabIndex        =   66
      Text            =   "Text8"
      Top             =   6000
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox t7 
      Height          =   495
      Left            =   2280
      TabIndex        =   65
      Text            =   "Text7"
      Top             =   6600
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox t6 
      Height          =   495
      Left            =   4080
      TabIndex        =   64
      Text            =   "Text6"
      Top             =   3480
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox t5 
      Height          =   495
      Left            =   5040
      TabIndex        =   63
      Text            =   "Text5"
      Top             =   3720
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox t4 
      Height          =   495
      Left            =   1920
      TabIndex        =   62
      Text            =   "Text4"
      Top             =   4680
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox t3 
      Height          =   495
      Left            =   4200
      TabIndex        =   61
      Text            =   "Text3"
      Top             =   3600
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox t2 
      BackColor       =   &H00008080&
      Height          =   495
      Left            =   2880
      TabIndex        =   60
      Text            =   "Text2"
      Top             =   6960
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox words 
      Height          =   495
      Left            =   3000
      TabIndex        =   59
      Text            =   "Text1"
      Top             =   4800
      Visible         =   0   'False
      Width           =   5895
   End
   Begin VB.TextBox txtduetobal 
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   9720
      Locked          =   -1  'True
      TabIndex        =   56
      TabStop         =   0   'False
      Text            =   " "
      Top             =   8280
      Width           =   2055
   End
   Begin VB.TextBox txtduebybal 
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   9720
      Locked          =   -1  'True
      TabIndex        =   55
      TabStop         =   0   'False
      Text            =   " "
      Top             =   7800
      Width           =   2055
   End
   Begin VB.CommandButton cmdpbill 
      BackColor       =   &H0080C0FF&
      Caption         =   "Print Bill"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   12600
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   54
      Top             =   2640
      Width           =   855
   End
   Begin VB.CommandButton CMDSEARCH 
      BackColor       =   &H0080C0FF&
      Caption         =   "&Search"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   10680
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   53
      Top             =   2640
      Width           =   855
   End
   Begin VB.CommandButton cmdpamt 
      BackColor       =   &H0080C0FF&
      Caption         =   "Print Amt"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   11640
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   52
      Top             =   2640
      Width           =   855
   End
   Begin VB.TextBox txtlno 
      BackColor       =   &H00E0E0E0&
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
      Left            =   9120
      TabIndex        =   6
      Text            =   "0"
      Top             =   2160
      Width           =   1215
   End
   Begin VB.TextBox txtbillno 
      BackColor       =   &H00E0E0E0&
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
      Left            =   9120
      TabIndex        =   7
      Text            =   "0"
      Top             =   2640
      Width           =   1215
   End
   Begin VB.ComboBox TXTTYPE 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      ItemData        =   "frmrepay.frx":0000
      Left            =   1200
      List            =   "frmrepay.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   2160
      Width           =   2895
   End
   Begin VB.TextBox txtnetpaid 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5280
      Locked          =   -1  'True
      TabIndex        =   47
      TabStop         =   0   'False
      Top             =   8040
      Width           =   2055
   End
   Begin VB.TextBox txtnetbal 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5280
      Locked          =   -1  'True
      TabIndex        =   44
      TabStop         =   0   'False
      Top             =   8520
      Width           =   2055
   End
   Begin VB.TextBox txtnetamt 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5280
      TabIndex        =   43
      Top             =   7560
      Width           =   2055
   End
   Begin MSDataGridLib.DataGrid dg 
      Bindings        =   "frmrepay.frx":0017
      Height          =   4095
      Left            =   -240
      TabIndex        =   31
      Top             =   3360
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   7223
      _Version        =   393216
      BackColor       =   12640511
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
      ColumnCount     =   19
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
         Caption         =   "Sl No"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         Caption         =   "Due Amt"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         Caption         =   "Due Date"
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
         Caption         =   "Repay Amt"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         Caption         =   "Rep Date"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd-MMM-yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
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
      BeginProperty Column08 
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
      BeginProperty Column09 
         DataField       =   "OLDINT"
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
         DataField       =   "OLDBAL"
         Caption         =   "Old Balance"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
      BeginProperty Column12 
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
      BeginProperty Column13 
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
      BeginProperty Column14 
         DataField       =   "OLDFINE"
         Caption         =   "Bal  - Int"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
      BeginProperty Column16 
         DataField       =   "OLDTOT"
         Caption         =   "Int Balance"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "INTPAY"
         Caption         =   "Int Paid"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "BAL"
         Caption         =   "Total"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
            ColumnWidth     =   734.74
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   1005.165
         EndProperty
         BeginProperty Column02 
            Locked          =   -1  'True
            ColumnWidth     =   569.764
         EndProperty
         BeginProperty Column03 
            Locked          =   -1  'True
            ColumnWidth     =   1230.236
         EndProperty
         BeginProperty Column04 
            Locked          =   -1  'True
            ColumnWidth     =   1260.284
         EndProperty
         BeginProperty Column05 
            Locked          =   -1  'True
            ColumnWidth     =   1005.165
         EndProperty
         BeginProperty Column06 
            Locked          =   -1  'True
            ColumnWidth     =   959.811
         EndProperty
         BeginProperty Column07 
            Locked          =   -1  'True
            Object.Visible         =   0   'False
            ColumnWidth     =   884.976
         EndProperty
         BeginProperty Column08 
            Locked          =   -1  'True
            Object.Visible         =   -1  'True
            ColumnWidth     =   510.236
         EndProperty
         BeginProperty Column09 
            Locked          =   -1  'True
            ColumnWidth     =   824.882
         EndProperty
         BeginProperty Column10 
            Locked          =   -1  'True
            ColumnWidth     =   1049.953
         EndProperty
         BeginProperty Column11 
            Object.Visible         =   0   'False
            ColumnWidth     =   1725.165
         EndProperty
         BeginProperty Column12 
            Object.Visible         =   0   'False
            ColumnWidth     =   1725.165
         EndProperty
         BeginProperty Column13 
            Locked          =   -1  'True
            Object.Visible         =   0   'False
            ColumnWidth     =   734.74
         EndProperty
         BeginProperty Column14 
            Locked          =   -1  'True
            Object.Visible         =   -1  'True
            ColumnWidth     =   854.929
         EndProperty
         BeginProperty Column15 
            Locked          =   -1  'True
            Object.Visible         =   0   'False
            ColumnWidth     =   659.906
         EndProperty
         BeginProperty Column16 
            Locked          =   -1  'True
            ColumnWidth     =   1094.74
         EndProperty
         BeginProperty Column17 
            Locked          =   -1  'True
            ColumnWidth     =   705.26
         EndProperty
         BeginProperty Column18 
            Locked          =   -1  'True
            ColumnWidth     =   1035.213
         EndProperty
      EndProperty
   End
   Begin VB.TextBox inttot 
      Height          =   375
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   42
      Top             =   5280
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtpayint 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   375
      Left            =   7080
      TabIndex        =   5
      Text            =   "0"
      Top             =   2640
      Width           =   1215
   End
   Begin VB.CommandButton cmddue 
      BackColor       =   &H0080C0FF&
      Caption         =   "&Due Det"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   11640
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   2160
      Width           =   855
   End
   Begin VB.TextBox txtndays 
      Height          =   285
      Left            =   1800
      TabIndex        =   30
      Text            =   " "
      Top             =   4920
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox txtoldtot 
      Height          =   285
      Left            =   1800
      TabIndex        =   29
      Text            =   " "
      Top             =   5280
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   1920
      TabIndex        =   28
      Text            =   " "
      Top             =   5640
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox TXTNINT 
      Height          =   285
      Left            =   4680
      TabIndex        =   27
      Text            =   " "
      Top             =   5280
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox TXTOBAL 
      Height          =   285
      Left            =   4800
      TabIndex        =   26
      Top             =   4560
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox TXTOINT 
      Height          =   285
      Left            =   5640
      TabIndex        =   25
      Top             =   3720
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox txtacno 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1200
      TabIndex        =   1
      Text            =   " "
      Top             =   2640
      Width           =   2895
   End
   Begin VB.TextBox txtamtpaid 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   375
      Left            =   7080
      TabIndex        =   4
      Text            =   " "
      Top             =   2160
      Width           =   1215
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H0080C0FF&
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   10680
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   2160
      Width           =   855
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H0080C0FF&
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
      Height          =   420
      Left            =   13560
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   2520
      Width           =   855
   End
   Begin VB.TextBox txthso 
      BackColor       =   &H00008080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   480
      Locked          =   -1  'True
      TabIndex        =   23
      TabStop         =   0   'False
      Text            =   " "
      Top             =   360
      Width           =   3855
   End
   Begin VB.TextBox txthaddr 
      BackColor       =   &H00008080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   480
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   22
      TabStop         =   0   'False
      Text            =   "frmrepay.frx":0028
      Top             =   600
      Width           =   3855
   End
   Begin VB.TextBox txtactamt 
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   9600
      Locked          =   -1  'True
      TabIndex        =   21
      TabStop         =   0   'False
      Text            =   " "
      Top             =   240
      Width           =   2175
   End
   Begin VB.TextBox txtint 
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   9600
      Locked          =   -1  'True
      TabIndex        =   20
      TabStop         =   0   'False
      Text            =   " "
      Top             =   600
      Width           =   2175
   End
   Begin VB.TextBox txtmonth 
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   9600
      Locked          =   -1  'True
      TabIndex        =   19
      TabStop         =   0   'False
      Text            =   " "
      Top             =   960
      Width           =   2175
   End
   Begin VB.TextBox txtlate 
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   9600
      Locked          =   -1  'True
      TabIndex        =   18
      TabStop         =   0   'False
      Text            =   " "
      Top             =   1320
      Width           =   2175
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H0080C0FF&
      Caption         =   "&Details"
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
      Left            =   4200
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2520
      Width           =   1335
   End
   Begin VB.TextBox txtamt 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1320
      TabIndex        =   17
      Top             =   6360
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtfine 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4440
      TabIndex        =   16
      Top             =   6360
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtcint 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   8160
      Width           =   2055
   End
   Begin VB.TextBox txtcbal 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1320
      TabIndex        =   14
      Top             =   7680
      Width           =   2055
   End
   Begin VB.TextBox txtctot 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   8640
      Width           =   2055
   End
   Begin VB.TextBox txttot 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   7320
      Locked          =   -1  'True
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   1680
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.TextBox txtba 
      Height          =   615
      Left            =   5880
      TabIndex        =   11
      Text            =   " "
      Top             =   5880
      Visible         =   0   'False
      Width           =   1335
   End
   Begin MSAdodcLib.Adodc ad 
      Height          =   330
      Left            =   3960
      Top             =   4440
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
      Connect         =   "DSN=DSNKUBERA"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "DSNKUBERA"
      OtherAttributes =   ""
      UserName        =   "KUBERA"
      Password        =   "KAT"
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
   Begin VB.TextBox txthname 
      BackColor       =   &H00008080&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   420
      Left            =   480
      Locked          =   -1  'True
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   0
      Width           =   3855
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Veh. Valied Date :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   0
      TabIndex        =   73
      Top             =   1440
      Width           =   1860
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Due to Bal :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   8280
      TabIndex        =   58
      Top             =   8400
      Width           =   1215
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Due By Bal :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   8280
      TabIndex        =   57
      Top             =   7920
      Width           =   1305
   End
   Begin VB.Line Line5 
      BorderColor     =   &H00FFFFFF&
      BorderStyle     =   3  'Dot
      X1              =   5640
      X2              =   5640
      Y1              =   2160
      Y2              =   3360
   End
   Begin VB.Line Line4 
      BorderColor     =   &H00FFFFFF&
      BorderStyle     =   3  'Dot
      X1              =   10560
      X2              =   10560
      Y1              =   2040
      Y2              =   3240
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "L.No :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   8520
      TabIndex        =   51
      Top             =   2280
      Width           =   540
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bill No :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   8400
      TabIndex        =   50
      Top             =   2760
      Width           =   690
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Type"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   480
      TabIndex        =   49
      Top             =   2160
      Width           =   570
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Amt Paid :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   3840
      TabIndex        =   48
      Top             =   8160
      Width           =   1170
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Balance :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   3960
      TabIndex        =   46
      Top             =   8640
      Width           =   1080
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Net Amt :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   3840
      TabIndex        =   45
      Top             =   7680
      Width           =   1050
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Int :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   6480
      TabIndex        =   41
      Top             =   2640
      Width           =   435
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A/C No "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   240
      TabIndex        =   40
      Top             =   2640
      Width           =   855
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Act Amt :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   5880
      TabIndex        =   39
      Top             =   2160
      Width           =   1035
   End
   Begin VB.Label lblactamt 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Actual Amount :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   7800
      TabIndex        =   38
      Top             =   240
      Width           =   1620
   End
   Begin VB.Label lblint 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Rate of Interest :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   7680
      TabIndex        =   37
      Top             =   600
      Width           =   1740
   End
   Begin VB.Label lblmonth 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "No of Months :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   7920
      TabIndex        =   36
      Top             =   960
      Width           =   1530
   End
   Begin VB.Label lbllate 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Late Payment Int :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   7560
      TabIndex        =   35
      Top             =   1320
      Width           =   1875
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00C0E0FF&
      X1              =   -360
      X2              =   13680
      Y1              =   2040
      Y2              =   2040
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cur Amt :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   120
      TabIndex        =   34
      Top             =   7680
      Width           =   1080
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cur Int :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   360
      TabIndex        =   33
      Top             =   8160
      Width           =   915
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   480
      TabIndex        =   32
      Top             =   8640
      Width           =   720
   End
End
Attribute VB_Name = "frmrepay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ww
Dim TOT
'Dim inttot
Dim CMD As Command
Dim RE As rdoEnvironment
Dim RC As rdoConnection
Private Sub ok2()
On Error GoTo err

Dim rr As rdoResultset
Dim i, J, k, l, DT, P, r, per, m, net
Dim ac, rp, AA, sl
Dim up As rdoResultset
Dim REPAMT


inttot.Text = Val(txtpayint.Text)
TOT = Val(txtamtpaid.Text)
Set rr = RC.OpenResultset("select * from interest where acno=" & Val(txtacno.Text) & " and balsts='T' AND TYPE=" & "'" & TXTTYPE.Text & "'")
i = rr("oldbal")
If TOT >= i Then
TOT = TOT - i
J = rr("slno")
Set up = RC.OpenResultset("update interest set oldbal=0,repdt=" & "'" & TXTDATE.Text & "', olddt=" & "'" & TXTDATE.Text & "', repamt=repamt+" & i & ", bal=bal-" & i & ",balsts='F'  where acno=" & Val(txtacno.Text) & "  AND TYPE=" & "'" & TXTTYPE.Text & "' and slno=" & J & "")
ElseIf i > 0 And TOT < i Then
REPAMT = i - TOT
J = rr("slno")
Set up = RC.OpenResultset("update interest set balsts='T',oldbal=oldbal-" & TOT & ",repdt=" & "'" & TXTDATE.Text & "', olddt=" & "'" & TXTDATE.Text & "', repamt=repamt+" & TOT & ", bal=bal-" & TOT & " where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' and slno=" & J & "")
TOT = 0
End If
Call part3




'err:
'If err.Number = 40009 Then
'Call part3
'End If







End Sub
Private Sub part3()
Dim rr As rdoResultset
Dim rr1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3 As rdoResultset
Dim old As rdoResultset
Dim up1 As rdoResultset
Dim rr4 As rdoResultset
Dim CHK
Dim i, J, k, l, DT, P, r, per, m, net
Dim ac, rp, AA, sl


If TOT > 0 Then
'Set RR = RC.OpenResultset("select * from interest where acno=" & Val(txtacno.Text) & " and sts='T' and duedt<=" & "'" & txtdate.Text & "' AND TYPE=" & "'" & TXTTYPE.Text & "' order by slno", rdOpenDynamic)
Set rr = RC.OpenResultset("select * from interest where acno=" & Val(txtacno.Text) & " and sts='T'  AND TYPE=" & "'" & TXTTYPE.Text & "' order by slno", rdOpenDynamic)
rr.MoveFirst
CHK = Val(rr("AMT"))
If TOT >= CHK Then
Do
DT = 0
P = 0
r = 0
per = 0
i = 0
J = 0
k = 0
l = 0
m = 0
net = 0
ac = 0
rp = 0
P = Val(rr("amt"))
DT = DateDiff("d", rr("duedt"), TXTDATE.Text)
    If DT >= 0 Then
    r = Val(TXTLATE.Text)
    per = r / 100
    i = P * per
    J = i / 30
    k = J * DT
    l = Round(k)

    net = l + P
    ac = Val(TOT)
        If ac >= P Then
        TOT = ac - P
        rp = P
        m = rr("slno")
        Set rr1 = RC.OpenResultset("update interest set BALSTS='F', days=" & DT & ", latefine=" & l & ",repamt=REPAMT+" & P & ",repdt=" & "'" & TXTDATE.Text & "',sts='F',BAL=bal-" & P & ",OLDINT=" & l & ",OLDBAL=0,SYSOLDINT=" & l & ",SYSOLDBAL=0 where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' and slno=" & m & "")
        End If
    Else
    ac = Val(TOT)
    If ac >= P Then
    TOT = ac - P
    rp = P
    m = rr("slno")

    Set rr1 = RC.OpenResultset("update interest set BALSTS='F', days=0, latefine=0,repamt=REPAMT+" & P & ",repdt=" & "'" & TXTDATE.Text & "',sts='F',BAL=0,OLDINT=0,OLDBAL=0,SYSOLDINT=0,SYSOLDBAL=0 where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' and slno=" & m & "")
    End If
    End If
rr.MoveNext
Loop Until rr.EOF
End If
End If


If TOT > 0 Then
Set rr2 = RC.OpenResultset("select min(slno) as mi from interest where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' and sts='T'")

Dim MINI
MINI = rr2("mi")

Set RR3 = RC.OpenResultset("select * from interest where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' and sts='T' and SLNO=" & MINI & "")

DT = DateDiff("d", RR3("duedt"), TXTDATE.Text)
P = Val(RR3("amt"))
If DT >= 0 Then
r = Val(TXTLATE.Text)
per = r / 100
i = P * per
J = i / 30
k = J * DT
l = Round(k)
ac = P - TOT
Set rr = RC.OpenResultset("update interest set days=" & DT & ", latefine=" & l & ",oldint=" & l & ", repdt=" & "'" & TXTDATE.Text & "',repamt=repamt+" & Val(TOT) & ",bal=BAL-" & Val(TOT) & ",oldbal=" & Val(ac) & ",sysoldbal=" & Val(ac) & ",sts='F',balsts='T' where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' and slno=" & MINI & "")
Else
ac = P - TOT
Set rr = RC.OpenResultset("update interest set days=0, latefine=0,oldint=0, repdt=" & "'" & TXTDATE.Text & "',repamt=repamt+" & Val(TOT) & ",bal=BAL-" & Val(TOT) & ",oldbal=" & Val(ac) & ",sysoldbal=" & Val(ac) & ",sts='F',balsts='T' where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' and slno=" & MINI & "")
End If
End If
TOT = 0

Set RR3 = RC.OpenResultset("select sum(latefine) as s from interest where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
txtfine.Text = RR3("s")
Set rr4 = RC.OpenResultset("select sum(amt) as a from interest where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
txtamt.Text = rr4("a")
txttot.Text = Val(txtamt.Text) + Val(txtfine.Text)

End Sub


Private Sub cmddue_Click()
frmduedet.Show
frmduedet.txtacno.Text = txtacno.Text
frmduedet.TXTTYPE.Text = TXTTYPE.Text
frmduedet.txtacno.SetFocus
End Sub

Private Sub CMDINTPAID_Click()
Me.MousePointer = 11
frmmis.Show
Me.MousePointer = 1

End Sub

Private Sub cmdok_Click()
Dim rr As rdoResultset
Dim rr1 As rdoResultset
Dim RR3 As rdoResultset
Dim rr4 As rdoResultset
Dim netb As rdoResultset
Dim billamt As rdoResultset
Dim billint As rdoResultset
'On Error GoTo err

Dim i, J, k, l
Dim P
'Call dueadd
Call ok2
inttot.Text = Val(txtpayint.Text)

Set rr = RC.OpenResultset("select * from interest where  acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' and OLDfine >= 0 and duedt<=" & "'" & TXTDATE.Text & "' ORDER BY SLNO", rdOpenDynamic)

rr.MoveFirst
Do
If Val(inttot.Text) > 0 Then
i = rr("OLDfine")
If i > 0 Then
If Val(inttot.Text) >= Val(i) Then
inttot.Text = Val(inttot.Text) - i
J = rr("SLNO")
Set rr1 = RC.OpenResultset("UPDATE INTEREST SET INTREPDT=" & "'" & TXTDATE.Text & "',INTPAY=INTPAY+" & i & ",OLDfine=0,OLDTOT=OLDTOT-" & i & ",BAL=BAL-" & i & ",IntbAlsts='F' WHERE ACNO=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' AND SLNO=" & J & "")
ElseIf Val(inttot.Text) < i Then
k = i - Val(inttot.Text)
J = rr("SLNO")
Set rr1 = RC.OpenResultset("UPDATE INTEREST SET INTBALSTS='T',INTREPDT=" & "'" & TXTDATE.Text & "',INTPAY=INTPAY+" & Val(inttot.Text) & ",oldfine=OLDfine-" & Val(inttot.Text) & ",OLDTOT=OLDTOT-" & Val(inttot) & ",BAL=BAL-" & Val(inttot.Text) & "  WHERE ACNO=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' AND SLNO=" & J & "")
inttot.Text = 0
End If
End If

Call NEWINT
End If
rr.MoveNext
Loop Until rr.EOF

Call NEWINTCAL
Dim day As rdoResultset
Dim DAY1 As rdoResultset
Dim m As rdoResultset
Dim MA As rdoResultset
Dim MAP, MAI

Set m = RC.OpenResultset("select max(slno) as max from repbill where type='BRATP'")
MAP = m("max") + 1

Set MA = RC.OpenResultset("select max(slno) as max from repbill where type='BRATI'")
MAI = MA("max") + 1

If TXTTYPE.Text = "RAT" Then
Set day = RC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & "," & "'" & TXTTYPE.Text & "'," & Val(txtlno.Text) & "," & "'" & txthname.Text & "'," & Val(txtbillno.Text) & "," & Val(txtamtpaid.Text) & ",0,'T'," & "'" & TXTTYPE.Text & "'," & "'" & TXTDATE.Text & "','RAT LOAN A/C','RAT LOAN A/C')")
Set billamt = RC.OpenResultset("insert into repbill values(" & Val(MAP) & ",'BRATP'," & "'" & txthname.Text & "'," & "'" & txthaddr.Text & "','TOWARDS RAT PRINCIPLE'," & "'" & TXTDATE.Text & "'," & txtamtpaid.Text & "," & "'" & suma.Text & "','T'," & Val(txtacno.Text) & ",'RAT')")
ElseIf TXTTYPE.Text = "RT" Then
Set day = RC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & "," & "'" & TXTTYPE.Text & "'," & Val(txtlno.Text) & "," & "'" & txthname.Text & "'," & Val(txtbillno.Text) & "," & Val(txtamtpaid.Text) & ",0,'T'," & "'" & TXTTYPE.Text & "'," & "'" & TXTDATE.Text & "','RT LOAN A/C','RT LOAN A/C')")
Set billamt = RC.OpenResultset("insert into repbill values(" & Val(MAP) & ",'BRATP'," & "'" & txthname.Text & "'," & "'" & txthaddr.Text & "','TOWARDS RT PRINCIPLE'," & "'" & TXTDATE.Text & "'," & txtamtpaid.Text & "," & "'" & suma.Text & "','T'," & Val(txtacno.Text) & ",'RT')")
End If


If Val(txtpayint.Text) > 0 Then
If TXTTYPE.Text = "RAT" Then
Set DAY1 = RC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & "," & "'" & TXTTYPE.Text & "'," & Val(txtlno.Text) & "," & "'" & txthname.Text & "'," & Val(txtbillno.Text) & "," & Val(txtpayint.Text) & ",0,'T','RAT INTEREST'," & "'" & TXTDATE.Text & "','MISS INCOME A/C','RAT INTEREST')")
Set billint = RC.OpenResultset("insert into repbill values(" & Val(MAI) & ",'BRATI'," & "'" & txthname.Text & "'," & "'" & txthaddr.Text & "','TOWARDS RAT INTEREST'," & "'" & TXTDATE.Text & "'," & Val(txtpayint.Text) & "," & "'" & summiss.Text & "','B'," & Val(txtacno.Text) & ",'RAT INT')")
ElseIf TXTTYPE.Text = "RT" Then
Set DAY1 = RC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & "," & "'" & TXTTYPE.Text & "'," & Val(txtlno.Text) & "," & "'" & txthname.Text & "'," & Val(txtbillno.Text) & "," & Val(txtpayint.Text) & ",0,'T','RT INTEREST'," & "'" & TXTDATE.Text & "','MISS INCOME A/C','RT INTEREST')")
Set billint = RC.OpenResultset("insert into repbill values(" & Val(MAI) & ",'BRATI'," & "'" & txthname.Text & "'," & "'" & txthaddr.Text & "','TOWARDS RT INTEREST'," & "'" & TXTDATE.Text & "'," & Val(txtpayint.Text) & "," & "'" & summiss.Text & "','B'," & Val(txtacno.Text) & ",'RT INT')")
End If
End If
Dim STR As String
STR = "select * From interest where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' ORDER BY SLNO"
ad.RecordSource = STR
ad.Refresh
dg.Refresh
Call netcal
Set netb = RC.OpenResultset("update newentry set bal=" & Val(txtnetbal.Text) & " where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "'")





cmdok.Enabled = False
txtamtpaid.Text = ""
txtpayint.Text = ""
txtacno.SetFocus
Exit Sub
err:
MsgBox err.Description
TXTDATE.SetFocus

End Sub

Private Sub dueadd()
Dim i
Dim rr1 As rdoResultset
Dim rr As rdoResultset
Dim NAME As String

If Val(txtamtpaid.Text) > Val(txtcbal.Text) Then
Set rr = RC.OpenResultset("select * from newentry where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
NAME = rr("hname")

i = Val(txtamtpaid.Text) - Val(txtcbal.Text)
Set rr1 = RC.OpenResultset("insert into dueBY values(" & "'" & TXTDATE.Text & "'," & Val(txtacno.Text) & "," & "'" & TXTTYPE.Text & "'," & "'" & NAME & "','','Extra amount paid'," & i & ",0,0,0,'',0,'T')")
txtamtpaid.Text = Val(txtcbal.Text)
End If
End Sub

Private Sub NEWINT()
On Error GoTo err

Dim RR3 As rdoResultset
Dim i, J, k
Dim rr1 As rdoResultset
Dim rr4 As rdoResultset
Set RR3 = RC.OpenResultset("select * from interest where acno=" & Val(txtacno.Text) & " and OLDint>=0 and duedt<=" & "'" & TXTDATE.Text & "' AND TYPE=" & "'" & TXTTYPE.Text & "' ORDER BY SLNO", rdOpenDynamic)
RR3.MoveFirst
i = RR3("OLDint")
If i > 0 Then
    If Val(inttot.Text) > 0 Then
        If Val(inttot.Text) >= Val(i) Then
        inttot.Text = Val(inttot.Text) - i
        J = RR3("SLNO")
        Set rr4 = RC.OpenResultset("UPDATE INTEREST SET INTBALSTS='F',INTREPDT=" & "'" & TXTDATE.Text & "',INTPAY=INTPAY+" & i & ",OLDINT=0,OLDTOT=OLDTOT-" & i & ",BAL=BAL-" & i & " WHERE ACNO=" & Val(txtacno.Text) & " AND SLNO=" & J & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
        ElseIf Val(inttot.Text) < i Then
        k = i - Val(inttot.Text)
        J = RR3("SLNO")
        Set rr1 = RC.OpenResultset("UPDATE INTEREST SET INTREPDT=" & "'" & TXTDATE.Text & "',INTPAY=INTPAY+" & Val(inttot.Text) & ",OLDINT=OLDINT-" & Val(inttot.Text) & ",OLDTOT=OLDTOT-" & Val(inttot.Text) & ",BAL=BAL-" & Val(inttot.Text) & ",INTBALSTS='T' WHERE ACNO=" & Val(txtacno.Text) & " AND SLNO=" & J & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
        inttot.Text = 0
        End If
End If
End If
Dim balance As rdoResultset
Set balance = RC.OpenResultset("update newentry set bal=" & Val(txtnetbal.Text) & " where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
Exit Sub
'err:
'If err.Number = 40009 Then
'Resume Next
'End If



End Sub
Private Sub NEWINTCAL()
On Error GoTo err

Dim RR3 As rdoResultset
Dim i, J, k
Dim rr1 As rdoResultset
Dim rr4 As rdoResultset

 If Val(inttot.Text) > 0 Then
Set RR3 = RC.OpenResultset("select * from interest where acno=" & Val(txtacno.Text) & " and OLDint>0 and duedt<=" & "'" & TXTDATE.Text & "' AND TYPE=" & "'" & TXTTYPE.Text & "' ORDER BY SLNO", rdOpenDynamic)
RR3.MoveFirst
    Do
            i = RR3("OLDint")
            If Val(inttot.Text) >= Val(i) Then
            J = RR3("SLNO")
            Set rr4 = RC.OpenResultset("UPDATE INTEREST SET INTBALSTS='F',INTREPDT=" & "'" & TXTDATE.Text & "',INTPAY=INTPAY+" & i & ",OLDINT=0,OLDTOT=OLDTOT-" & i & ",BAL=BAL-" & i & " WHERE ACNO=" & Val(txtacno.Text) & " AND SLNO=" & J & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
            inttot.Text = Val(inttot.Text) - i
            Else
            k = i - Val(inttot.Text)
            J = RR3("SLNO")

            Set rr1 = RC.OpenResultset("UPDATE INTEREST SET INTREPDT=" & "'" & TXTDATE.Text & "',INTPAY=INTPAY+" & Val(inttot.Text) & ",OLDINT=OLDINT-" & Val(inttot.Text) & ",OLDTOT=OLDTOT-" & Val(inttot.Text) & ",BAL=BAL-" & Val(inttot.Text) & ",INTBALSTS='T' WHERE ACNO=" & Val(txtacno.Text) & " AND SLNO=" & J & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
            inttot.Text = 0
        End If
        RR3.MoveNext
Loop Until RR3.EOF
End If


Exit Sub
'err:
'If err.Number = 40009 Then
'Resume Next
'End If



End Sub

Private Sub CMDOK_GotFocus()
cmdpamt.Enabled = True
cmdpbill.Enabled = True
End Sub

Private Sub cmdok_LostFocus()
CMDSEARCH.Enabled = True

End Sub

Private Sub cmdpamt_Click()
Call PRINT_BILL1

End Sub

Private Sub cmdpbill_Click()
Call PRINT_BILL

End Sub

Private Sub CMDSEARCH_Click()
Me.MousePointer = 11
frmarea.Show
Me.MousePointer = 1

End Sub

Private Sub Command1_Click()
Unload Me
main.Show

End Sub

Private Sub Command2_Click()
On Error GoTo err
Dim rr As rdoResultset
Dim rr1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3, rr4 As rdoResultset
Dim old As rdoResultset
Dim i, J, k, l, DT, P, r, per, m
txtfine.Text = 0
Dim up1 As rdoResultset


Set up1 = RC.OpenResultset("update interest set oldfine=0,intpay=0,repamt=0,latefine=0,days=0,oldtot=0,oldint=0,oldbal=0,sysoldint=0,sysoldbal=0 where acno=" & Val(txtacno.Text) & " and sts='T' AND TYPE=" & "'" & TXTTYPE.Text & "'")


Set rr = RC.OpenResultset("select * from interest where acno=" & Val(txtacno.Text) & " and balsts='T' AND TYPE=" & "'" & TXTTYPE.Text & "' order by slno", rdOpenDynamic)
rr.MoveFirst
Do
txtoldtot.Text = ""
TXTOBAL.Text = ""
TXTOINT.Text = ""
txtndays.Text = ""
DT = 0
P = 0
r = 0
per = 0
i = 0
J = 0
k = 0
l = 0
m = 0
If rr("duedt") > rr("repdt") Then
DT = DateDiff("d", rr("duedt"), TXTDATE.Text)
Else
DT = DateDiff("d", rr("repdt"), TXTDATE.Text)
End If

    If DT < 0 Then
    DT = 0
    End If

P = Val(rr("oldbal"))
r = Val(TXTLATE.Text)
per = r / 100
i = P * per
J = i / 30
k = J * DT
l = Round(k)
m = rr("slno")
TXTOINT.Text = rr("oldint")
TXTNINT.Text = l
txtoldtot.Text = Val(TXTOINT.Text) + Val(TXTNINT.Text)
TXTOBAL.Text = rr("oldbal")
txtndays.Text = DT
Dim ot, bal
bal = rr("oldbal")
ot = Val(txtoldtot.Text)
txtba.Text = Val(bal) + Val(ot)
Dim TOT, rep, BA
TOT = rr("amt")
rep = rr("repamt")
BA = TOT - rep


Set rr1 = RC.OpenResultset("update interest set bal=" & BA & " + " & ot & ", oldfine=" & Val(TXTNINT.Text) & ",olddays=" & Val(txtndays.Text) & ",oldtot=" & Val(txtoldtot.Text) & " where acno=" & Val(txtacno.Text) & " and slno=" & m & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
rr.MoveNext
Loop Until rr.EOF
Call det1

Call netcal

Exit Sub
'err:
'If err.Number = 40009 Then
Call det1
Call netcal
Else
'MsgBox err.Description
TXTDATE.SetFocus
'End If

End Sub
Private Sub det1()
On Error GoTo err
Dim rr As rdoResultset
Dim rr1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3, rr4 As rdoResultset
Dim old As rdoResultset
Dim i, J, k, l, DT, P, r, per, m
txtfine.Text = 0
Dim up1 As rdoResultset
txtamt.Text = ""
txtfine.Text = ""
txttot.Text = ""
Dim STR As String
Set rr = RC.OpenResultset("select * from interest where acno=" & Val(txtacno.Text) & " and sts='T' and duedt<=" & "'" & TXTDATE.Text & "' AND TYPE=" & "'" & TXTTYPE.Text & "' order by slno", rdOpenDynamic)

rr.MoveFirst
Do
DT = 0
P = 0
r = 0
per = 0
i = 0
J = 0
k = 0
l = 0
m = 0

DT = DateDiff("d", rr("duedt"), TXTDATE.Text)
    If DT < 0 Then
    DT = 0
    End If

P = Val(rr("amt"))
r = Val(TXTLATE.Text)
per = r / 100
i = P * per
J = i / 30
k = J * DT
l = Round(k)
m = rr("slno")
Dim TOT, rep, BA
TOT = rr("amt")
rep = rr("repamt")
BA = TOT - rep


Set rr1 = RC.OpenResultset("update interest set bal=" & BA & "+" & l & ",days=" & DT & ", latefine=" & l & ",oldint=" & l & ",oldtot=" & l & " where acno=" & Val(txtacno.Text) & " and slno=" & m & " AND TYPE=" & "'" & TXTTYPE.Text & "'")

rr.MoveNext
Loop Until rr.EOF
Set RR3 = RC.OpenResultset("select sum(latefine) as s from interest where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' and sts='T' and duedt<=" & "'" & TXTDATE.Text & "'")

txtfine.Text = RR3("s")
Set rr4 = RC.OpenResultset("select sum(amt) as a from interest where acno=" & Val(txtacno.Text) & " and sts='T' and duedt<=" & "'" & TXTDATE.Text & "' AND TYPE=" & "'" & TXTTYPE.Text & "'")

txtamt.Text = rr4("a")
txttot.Text = Val(txtamt.Text) + Val(txtfine.Text)

'dim str As String
STR = "select * From interest where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "' ORDER BY SLNO"
ad.RecordSource = STR
ad.Refresh
dg.Refresh


txtcbal.Text = Val(txtamt.Text) + Val(txtba.Text)
txtcint.Text = Val(txtfine.Text)
txtctot.Text = Val(txtcbal.Text) + Val(txtcint.Text)

Command2.Enabled = False
txtamtpaid.SetFocus

Exit Sub
err:
'If err.Number = 40009 Then
STR = "select * From interest where acno=" & Val(txtacno.Text) & " and type=" & "'" & TXTTYPE.Text & "' order by slno"
ad.RecordSource = STR
ad.Refresh
dg.Refresh
'End If

End Sub


Private Sub Form_Load()

Set RE = rdoEnvironments(0)
Set RC = RE.OpenConnection("DSNKUBERA", rdDriverNoPrompt, False, "uid=KUBERA;pwd=KAT")
'txtdate.Text = Format(Date, "dd-mmm-yy")
DE.CN.Open "DSN=DSNKUBERA;driver=addrivernoprompt,RSN=DUE;", "KUBERA", "KAT"

Dim STR As String
STR = "select * From interest where acno='' "
ad.RecordSource = STR
ad.Refresh
dg.Refresh
Command2.Enabled = False
cmdok.Enabled = False
cmddue.Enabled = False
cmdpamt.Enabled = False
cmdpbill.Enabled = False

End Sub
Private Sub PRINT_BILL()
Dim MA As rdoResultset
Dim m
Dim rr As rdoResultset

Set MA = RC.OpenResultset("select max(slno) as max from repbill where type='BRATI'")
m = MA("MAX")
Set CMD = New Command
CMD.ActiveConnection = DE.CN
CMD.CommandText = "select * from repbill where SLNO=" & m & "  AND TYPE='BRATI'"
CMD.CommandType = adCmdText
Set repbill3.DataSource = CMD.Execute
repbill3.Show
Exit Sub
End Sub
Private Sub PRINT_BILL1()
Dim MA As rdoResultset
Dim m
Dim rr As rdoResultset

Set MA = RC.OpenResultset("select max(slno) as max from repbill where type='BRATP' AND STS='T'")
m = MA("MAX")
Set CMD = New Command
CMD.ActiveConnection = DE.CN
CMD.CommandText = "select * from repbill where SLNO=" & m & " AND TYPE='BRATP' AND STS='T'"
CMD.CommandType = adCmdText
Set repbill3.DataSource = CMD.Execute
repbill3.Show
Exit Sub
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
A = Val(txtamtpaid.Text)
l = Len(A)

If l = 1 Then
t2.Text = Right(Val(txtamtpaid.Text), 1)
ElseIf l = 2 Then
t2.Text = Right(Val(txtamtpaid.Text), 2)
ElseIf l = 3 Then
t2.Text = Right(Val(txtamtpaid.Text), 2)
t3.Text = Left(Val(txtamtpaid.Text), 1)
ElseIf l = 4 Then
t2.Text = Right(Val(txtamtpaid.Text), 2)
t3.Text = Right(Val(txtamtpaid.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(txtamtpaid.Text), 1)

ElseIf l = 5 Then
t2.Text = Right(Val(txtamtpaid.Text), 2)
t3.Text = Right(Val(txtamtpaid.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(txtamtpaid.Text), 2)
ElseIf l = 6 Then
t2.Text = Right(Val(txtamtpaid.Text), 2)
t3.Text = Right(Val(txtamtpaid.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(txtamtpaid.Text), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(txtamtpaid.Text), 1)
ElseIf l = 7 Then
t2.Text = Right(Val(txtamtpaid.Text), 2)
t3.Text = Right(Val(txtamtpaid.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(txtamtpaid.Text), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(txtamtpaid.Text), 2)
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
A = Val(txtpayint.Text)
l = Len(A)

If l = 1 Then
t2.Text = Right(Val(txtpayint.Text), 1)
ElseIf l = 2 Then
t2.Text = Right(Val(txtpayint.Text), 2)
ElseIf l = 3 Then
t2.Text = Right(Val(txtpayint.Text), 2)
t3.Text = Left(Val(txtpayint.Text), 1)
ElseIf l = 4 Then
t2.Text = Right(Val(txtpayint.Text), 2)
t3.Text = Right(Val(txtpayint.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(txtpayint.Text), 1)

ElseIf l = 5 Then
t2.Text = Right(Val(txtpayint.Text), 2)
t3.Text = Right(Val(txtpayint.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(Val(txtpayint.Text), 2)
ElseIf l = 6 Then
t2.Text = Right(Val(txtpayint.Text), 2)
t3.Text = Right(Val(txtpayint.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(txtpayint.Text), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(txtpayint.Text), 1)
ElseIf l = 7 Then
t2.Text = Right(Val(txtpayint.Text), 2)
t3.Text = Right(Val(txtpayint.Text), 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(Val(txtpayint.Text), 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(Val(txtpayint.Text), 2)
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



Private Sub Text2_Change()

End Sub

Private Sub Text3_Change()

End Sub

Private Sub Form_Unload(Cancel As Integer)
Dim rr As rdoResultset
Dim rr1 As rdoResultset

DE.CN.Close
Set rr = RC.OpenResultset("UPDATE REPBILL SET STS='F' WHERE TYPE='BRATP'")
Set rr = RC.OpenResultset("UPDATE REPBILL SET STS='F' WHERE TYPE='BRATI'")

End Sub

Private Sub txtacno_LostFocus()
On Error GoTo err
Dim rr As rdoResultset
Dim rr1 As rdoResultset
Dim min As rdoResultset
Dim A As Integer
Dim X, Y, Z, m, N, O, P
Dim STR As String

If txtacno.Text = "" Then
Command2.Enabled = False
MsgBox "You must enter an account number !!"
txtacno.SetFocus
Else
Command2.Enabled = True
Set rr = RC.OpenResultset("select * from newentry where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
txthname.Text = rr("hname")
txthso.Text = rr("hso")
txthaddr.Text = rr("haddr")

TXTACTAMT.Text = rr("actamt")
TXTINT.Text = rr("int")
TXTMONTH.Text = rr("month")
TXTLATE.Text = rr("late")
txtvalied.Text = rr("val")

End If
txtnetamt.Text = ""
txtnetpaid.Text = ""
txtnetbal.Text = ""
txtcbal.Text = ""
txtcint.Text = ""
txtctot.Text = ""
cmddue.Enabled = True


Exit Sub
'err:
'If err.Number = 94 Then
'Resume Next
'ElseIf err.Number = 40009 Then
'MsgBox "Account number not found !! "
'txtacno.SetFocus
'End If

End Sub
Private Sub netcal()
On Error GoTo err
Dim rr As rdoResultset
Dim rr1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3 As rdoResultset
Dim i, J, k, l, m, N


Set rr = RC.OpenResultset("select sum(amt) as sumamt from interest where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
Set rr1 = RC.OpenResultset("select sum(repamt) as sumrep from interest where acno=" & Val(txtacno.Text) & " AND TYPE=" & "'" & TXTTYPE.Text & "'")
i = rr("sumamt")
J = rr1("sumrep")
k = Val(i) - Val(J)
txtnetamt.Text = i
txtnetpaid.Text = J
txtnetbal.Text = k

Set rr2 = RC.OpenResultset("select sum(BAL) as sumbal from interest where acno=" & Val(txtacno.Text) & " and duedt<= " & "'" & TXTDATE.Text & "' AND TYPE=" & "'" & TXTTYPE.Text & "'")
Set RR3 = RC.OpenResultset("select sum(oldtot) as sumtot from interest where acno=" & Val(txtacno.Text) & " and duedt<= " & "'" & TXTDATE.Text & "' AND TYPE=" & "'" & TXTTYPE.Text & "'")
l = rr2("sumbal")
m = RR3("sumtot")
N = l - m
txtcbal.Text = N
txtcint.Text = m
txtctot.Text = Val(txtcbal.Text) + Val(txtcint.Text)
Exit Sub
err:
'Resume Next
'MsgBox err.Description, vbOKOnly, "ERROR READING...."
'txtacno.SetFocus

End Sub

Private Sub txtamtpaid_GotFocus()
If TXTTYPE.Text = "" Or txtacno.Text = "" Then
TXTTYPE.SetFocus
End If

End Sub

Private Sub txtamtpaid_LostFocus()
If txtamtpaid.Text = "" Then
cmdok.Enabled = False
Else
cmdok.Enabled = True
txtpayint.SetFocus
End If
Call PINT
CMDSEARCH.Enabled = False

End Sub

Private Sub txtdate_GotFocus()
Command2.Enabled = True
cmdok.Enabled = False
Call pdueby


End Sub
Private Sub pdueby()
On Error GoTo err

Dim B As rdoResultset
Dim pay As rdoResultset
Dim C

Set B = RC.OpenResultset("select sum(rec) as rec from dueby where acno=" & txtacno.Text & " and type=" & "'" & TXTTYPE.Text & "'")
Set pay = RC.OpenResultset("select sum(pay) as pay  from dueby where acno=" & txtacno.Text & " and type=" & "'" & TXTTYPE.Text & "'")
C = B("rec") - (pay("pay"))
txtduebybal.Text = C
Call pdueto
Exit Sub
'err:
'If err.Number = 94 Then
'txtduebybal.Text = 0
Call pdueto
'End If

End Sub
Private Sub pdueto()
On Error GoTo err
Dim B As rdoResultset
Dim pay As rdoResultset
Dim bal As rdoResultset
Dim INS  As rdoResultset
Dim del As rdoResultset
Dim C, D
Set INS = RC.OpenResultset("insert into dueto (bal,acno,type,pay,rec,sts) values(0," & txtacno.Text & "," & "'" & TXTTYPE.Text & "',0,0,'D')")
Set B = RC.OpenResultset("select sum(rec) as rec from dueto where acno=" & txtacno.Text & " and type=" & "'" & TXTTYPE.Text & "'")
Set pay = RC.OpenResultset("select sum(pay) as pay  from dueto where acno=" & txtacno.Text & " and type=" & "'" & TXTTYPE.Text & "'")
'Set bal = rc.OpenResultset("select sum(BAL) as BAL  from dueto where acno=" & TXTACNO.Text & " and type=" & "'" & TXTTYPE.Text & "'")
C = pay("pay") - (B("rec"))
'd = bal("BAL")
txtduetobal.Text = C
Set del = RC.OpenResultset("DELETE FROM DUETO WHERE STS='D'")
Exit Sub
err:
'If err.Number = 94 Then
'txtduetobal.Text = 0
TXTDATE.SetFocus
'End If

End Sub

Private Sub TXTDATE_LostFocus()
If TXTDATE.Text = "__-___-__" Then
TXTDATE.SetFocus
End If

End Sub

Private Sub txtpayint_LostFocus()
If txtamtpaid.Text = "" And txtpayint.Text = "" Then
'MsgBox "You Must Enter an Amount !", vbOKOnly
cmdok.Enabled = False

End If
Call prin

End Sub

Private Sub TXTTYPE_GotFocus()
cmddue.Enabled = False
End Sub



