VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmdue 
   BackColor       =   &H00FFFFC0&
   Caption         =   "Kubera Auto Traders"
   ClientHeight    =   8880
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10965
   LinkTopic       =   "Form1"
   ScaleHeight     =   8880
   ScaleWidth      =   10965
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtdate 
      BackColor       =   &H00808000&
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
      ForeColor       =   &H00800000&
      Height          =   450
      Left            =   2760
      TabIndex        =   34
      Top             =   840
      Width           =   4095
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   4080
      TabIndex        =   33
      Text            =   "Text1"
      Top             =   8160
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox DUETOT 
      BackColor       =   &H00808000&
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
      ForeColor       =   &H00800000&
      Height          =   450
      Left            =   5400
      Locked          =   -1  'True
      TabIndex        =   31
      TabStop         =   0   'False
      Top             =   7440
      Width           =   1935
   End
   Begin VB.TextBox DUETOINT 
      BackColor       =   &H00808000&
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
      ForeColor       =   &H00800000&
      Height          =   450
      Left            =   5400
      Locked          =   -1  'True
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   6960
      Width           =   1935
   End
   Begin VB.TextBox DUETOBAL 
      BackColor       =   &H00808000&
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
      ForeColor       =   &H00800000&
      Height          =   450
      Left            =   5400
      Locked          =   -1  'True
      TabIndex        =   27
      TabStop         =   0   'False
      Top             =   6480
      Width           =   1935
   End
   Begin VB.OptionButton duetopay 
      BackColor       =   &H00808000&
      Caption         =   "Due To Payment"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   375
      Left            =   360
      TabIndex        =   26
      Top             =   5160
      Width           =   3135
   End
   Begin VB.TextBox txtint 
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
      ForeColor       =   &H00800000&
      Height          =   420
      Left            =   1680
      TabIndex        =   1
      Text            =   "0"
      Top             =   2760
      Width           =   1815
   End
   Begin VB.TextBox txtbalance 
      BackColor       =   &H00808000&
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
      ForeColor       =   &H00800000&
      Height          =   450
      Left            =   10080
      Locked          =   -1  'True
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   7440
      Width           =   1935
   End
   Begin VB.TextBox DUEBYTOT 
      BackColor       =   &H00808000&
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
      ForeColor       =   &H00800000&
      Height          =   450
      Left            =   9480
      Locked          =   -1  'True
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   6480
      Width           =   1935
   End
   Begin VB.TextBox DUETOTOT 
      BackColor       =   &H00808000&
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
      ForeColor       =   &H00800000&
      Height          =   450
      Left            =   9480
      Locked          =   -1  'True
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   6960
      Width           =   1935
   End
   Begin VB.OptionButton dueby 
      BackColor       =   &H00808000&
      Caption         =   "Due By"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   375
      Left            =   360
      TabIndex        =   3
      Top             =   4200
      Width           =   2175
   End
   Begin VB.OptionButton dueto 
      BackColor       =   &H00808000&
      Caption         =   "Due To"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   375
      Left            =   360
      TabIndex        =   7
      Top             =   4680
      Width           =   2175
   End
   Begin VB.TextBox txtdesc 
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
      ForeColor       =   &H00800000&
      Height          =   1530
      Left            =   480
      MultiLine       =   -1  'True
      TabIndex        =   4
      Top             =   6240
      Width           =   3015
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   4680
      Top             =   5040
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Password        =   "sai_baba"
      RecordSource    =   "DUE"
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
      Bindings        =   "frmdue.frx":0000
      Height          =   3855
      Left            =   3840
      TabIndex        =   14
      Top             =   2160
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   6800
      _Version        =   393216
      BackColor       =   8421376
      ForeColor       =   -2147483635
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
      ColumnCount     =   9
      BeginProperty Column00 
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
      BeginProperty Column01 
         DataField       =   "DAT"
         Caption         =   "Date"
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
      BeginProperty Column02 
         DataField       =   "NAME"
         Caption         =   "Name"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "DUETO"
         Caption         =   "Due To"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "DUETOBAL"
         Caption         =   "Due To Bal"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "DUEBY"
         Caption         =   "Due By"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
      BeginProperty Column07 
         DataField       =   "DUEBYBAL"
         Caption         =   "Due By Bal"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
         DataField       =   "DESCR"
         Caption         =   "Description"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
            ColumnWidth     =   840.189
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   959.811
         EndProperty
         BeginProperty Column02 
            Locked          =   -1  'True
            ColumnWidth     =   1319.811
         EndProperty
         BeginProperty Column03 
            Locked          =   -1  'True
            ColumnWidth     =   1005.165
         EndProperty
         BeginProperty Column04 
            Locked          =   -1  'True
            Object.Visible         =   -1  'True
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column05 
            Locked          =   -1  'True
            ColumnWidth     =   794.835
         EndProperty
         BeginProperty Column06 
            Object.Visible         =   0   'False
            ColumnWidth     =   464.882
         EndProperty
         BeginProperty Column07 
            Locked          =   -1  'True
            Object.Visible         =   -1  'True
            ColumnWidth     =   1035.213
         EndProperty
         BeginProperty Column08 
            Locked          =   -1  'True
            ColumnWidth     =   1289.764
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtname 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00808000&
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
      ForeColor       =   &H00800000&
      Height          =   450
      Left            =   8760
      TabIndex        =   13
      Top             =   120
      Width           =   3735
   End
   Begin VB.TextBox txtamt 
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
      ForeColor       =   &H00800000&
      Height          =   420
      Left            =   1680
      TabIndex        =   2
      Text            =   " "
      Top             =   3360
      Width           =   1815
   End
   Begin VB.TextBox TXTADDR 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00808000&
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
      ForeColor       =   &H00800000&
      Height          =   930
      Left            =   8760
      TabIndex        =   11
      Top             =   600
      Width           =   3735
   End
   Begin VB.TextBox txtacno 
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
      ForeColor       =   &H00800000&
      Height          =   450
      Left            =   1680
      TabIndex        =   0
      Top             =   2160
      Width           =   1815
   End
   Begin VB.CommandButton cmdexit 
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
      Height          =   495
      Left            =   2040
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   7800
      UseMaskColor    =   -1  'True
      Width           =   1455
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
      Left            =   480
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   7800
      UseMaskColor    =   -1  'True
      Width           =   1455
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total :"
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
      Height          =   240
      Left            =   4440
      TabIndex        =   32
      Top             =   7440
      Width           =   675
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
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
      ForeColor       =   &H00800000&
      Height          =   240
      Left            =   4200
      TabIndex        =   30
      Top             =   6960
      Width           =   900
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Due to Bal :"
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
      Height          =   240
      Left            =   3960
      TabIndex        =   28
      Top             =   6480
      Width           =   1215
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Interest :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   300
      Left            =   360
      TabIndex        =   25
      Top             =   2760
      Width           =   1110
   End
   Begin VB.Label lbldue 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Due By"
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
      Height          =   240
      Left            =   7800
      TabIndex        =   24
      Top             =   7800
      Width           =   765
   End
   Begin VB.Label lbldueby 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Due By"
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
      Height          =   240
      Left            =   7920
      TabIndex        =   23
      Top             =   7560
      Width           =   765
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Balance :"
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
      Height          =   240
      Left            =   8880
      TabIndex        =   22
      Top             =   7560
      Width           =   990
   End
   Begin VB.Label LBLDUETO 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Due To"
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
      Height          =   240
      Left            =   7440
      TabIndex        =   21
      Top             =   7320
      Width           =   780
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dut By Tot :"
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
      Height          =   240
      Left            =   7920
      TabIndex        =   19
      Top             =   6480
      Width           =   1215
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dut To Tot :"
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
      Height          =   240
      Left            =   7920
      TabIndex        =   17
      Top             =   6960
      Width           =   1230
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Decription "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   300
      Left            =   480
      TabIndex        =   15
      Top             =   5880
      Width           =   1320
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Amount :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   300
      Left            =   360
      TabIndex        =   12
      Top             =   3360
      Width           =   1095
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A/C No :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   300
      Left            =   360
      TabIndex        =   10
      Top             =   2160
      Width           =   1005
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00800000&
      X1              =   -120
      X2              =   12720
      Y1              =   1680
      Y2              =   1680
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00800000&
      X1              =   -120
      X2              =   12720
      Y1              =   1680
      Y2              =   1680
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Due Entry"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0FF&
      Height          =   645
      Left            =   120
      TabIndex        =   9
      Top             =   600
      Width           =   2385
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "KUBERA AUTO TRADERS"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   630
      Left            =   1440
      TabIndex        =   8
      Top             =   0
      Width           =   6975
   End
End
Attribute VB_Name = "frmdue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim re As rdoEnvironment
Dim rc As rdoConnection

Private Sub cmdexit_Click()
Unload Me
main.Show

End Sub

Private Sub cmdok_Click()
On Error GoTo err
Dim RR1 As rdoResultset
Dim rr As rdoResultset
Dim upd As rdoResultset
Dim RR2 As rdoResultset

Dim i, J, k, l
If dueto.Value = True Then
Set rr = rc.OpenResultset("SELECT SUM(DUEBY) AS DUEBYB FROM DUE WHERE ACNO=" & Val(txtacno.Text) & " AND DUEBYSTS='T'")
Set RR1 = rc.OpenResultset("SELECT SUM(DUEBYBAL) AS DUEBYBA FROM DUE WHERE ACNO=" & Val(txtacno.Text) & " AND DUEBYSTS='T'")
i = Val(rr("DUEBYB")) + Val(RR1("DUEBYBA"))

If Val(txtamt.Text) > Val(i) Then
J = Val(txtamt.Text) - Val(i)
Set upd = rc.OpenResultset("UPDATE DUE SET duebybal=0,DUEBYSTS='F' WHERE ACNO=" & Val(txtacno.Text) & "")
Set RR1 = rc.OpenResultset("insert into due values(" & Val(txtacno.Text) & "," & "'" & TXTNAME.Text & "'," & "'" & txtdesc.Text & "'," & Val(i) & ",0," & "'" & txtdate.Text & "','T',0," & Val(J) & ",0,0,0,'F','T')")
ElseIf Val(txtamt.Text) < Val(i) Then
J = Val(i) - Val(txtamt.Text)
Set upd = rc.OpenResultset("UPDATE DUE SET DUEBYSTS='F' WHERE ACNO=" & Val(txtacno.Text) & "")
Set RR1 = rc.OpenResultset("insert into due values(" & Val(txtacno.Text) & "," & "'" & TXTNAME.Text & "'," & "'" & txtdesc.Text & "'," & Val(txtamt.Text) & ",0," & "'" & txtdate.Text & "','T'," & Val(J) & ",0,0,0,0,'T','F')")
ElseIf Val(txtamt.Text) = Val(i) Then
Set RR1 = rc.OpenResultset("insert into due values(" & Val(txtacno.Text) & "," & "'" & TXTNAME.Text & "'," & "'" & txtdesc.Text & "'," & Val(txtamt.Text) & ",0," & "'" & txtdate.Text & "','F',0,0,0,0,0,'F','F')")
End If
End If
If dueby.Value = True Then
Set RR1 = rc.OpenResultset("insert into due values(" & Val(txtacno.Text) & "," & "'" & TXTNAME.Text & "'," & "'" & txtdesc.Text & "',0," & Val(txtamt.Text) & "," & "'" & txtdate.Text & "','T',0,0,0,0,0,'T','F')")
End If

If duetopay.Value = True Then
Call INSDUE
End If
Call duedet
txtacno.Text = ""
TXTNAME.Text = ""
txtaddr.Text = ""
txtdesc.Text = ""
txtamt.Text = ""
txtacno.SetFocus

Exit Sub
err:
Resume Next




End Sub

Private Sub CMDOK_GotFocus()
If dueto.Value = False And dueby.Value = False And duetopay.Value = False Then
MsgBox "Please select an option !!"
txtdesc.SetFocus
End If

End Sub

Private Sub Form_Load()
Dim STR As String
Set re = rdoEnvironments(0)
Set rc = re.OpenConnection("DSNKUBERA", rdDriverNoPrompt, False, "uid=KUBERA;pwd=KAT")
txtdate.Text = Format(Date, "dd-mmm-yy")
STR = "select * from due where acno=''"
Adodc1.RecordSource = STR
Adodc1.Refresh

DataGrid1.Refresh
cmdok.Enabled = False
LBLDUETO.Visible = False
lbldueby.Visible = False
lbldue.Visible = False


End Sub

Private Sub txtacno_GotFocus()
'Call duedet
DUETOBAL.Text = 0
DUETOTOT.Text = 0
DUETOT.Text = 0

End Sub

Private Sub txtacno_LostFocus()
'On Error GoTo err
Dim rr As rdoResultset
Dim STR As String

Set rr = rc.OpenResultset("select * from newentry where acno=" & Val(txtacno.Text) & "")
TXTNAME.Text = rr("hname")
txtaddr.Text = rr("hADDR")
STR = "select * from due where acno=" & txtacno.Text & " order by dat"
Adodc1.RecordSource = STR
Adodc1.Refresh

DataGrid1.Refresh
LBLDUETO.Visible = False
lbldueby.Visible = False
lbldue.Visible = False

Call duedet
Exit Sub
err:
If err.Number = 40009 Then
MsgBox "A/C No not found !!"
txtacno.SetFocus
End If

End Sub
Private Sub duedet()
On Error GoTo err
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim AB As rdoResultset
Dim i, J, k, l, m
Dim P, q, r, X, Y, Z
Dim RR2 As rdoResultset
Dim a, B, C, D, E, f, ro
Dim STR As String
DUETOINT.Text = 0
DUETOT = 0

Set rr = rc.OpenResultset("select sum(dueto) as duetotot from due where acno=" & Val(txtacno.Text) & "")
Set RR1 = rc.OpenResultset("select sum(dueby) as duebytot from due where acno=" & Val(txtacno.Text) & "")

Set RR2 = rc.OpenResultset("select sum(duetobal) as duetoba from due where acno=" & Val(txtacno.Text) & " and duetosts='T'")
m = RR2("DUETOBA")
If m > 0 Then
DUETOBAL.Text = m
Set AB = rc.OpenResultset("SELECT * FROM DUE WHERE ACNO=" & Val(txtacno.Text) & " AND DUETOSTS='T'", rdOpenDynamic)
AB.MoveFirst
Do
P = Val(AB("DUETOBAL"))
Text1.Text = Format(AB("DAT"), "DD-MMM-YY")
X = 12
Y = 30
Z = 100
a = X * Y * Z
B = 12 * Val(txtint.Text)
C = B / a
D = DateDiff("d", AB("DAT"), txtdate.Text)

E = P * C * D
ro = Round(E)
DUETOINT.Text = Val(DUETOINT.Text) + ro
DUETOT.Text = Val(DUETOBAL.Text) + Val(DUETOINT.Text)
AB.MoveNext
Loop Until AB.EOF

End If

i = rr("duetotot")
J = RR1("duebytot")
k = i - J
l = J - i
If k > 0 Then
lbldueby.Visible = False
lbldue.Visible = False
LBLDUETO.Visible = True
txtbalance.Text = k
ElseIf l >= 0 Then
lbldueby.Visible = True
LBLDUETO.Visible = False
lbldue.Visible = False
txtbalance.Text = l
Else
lbldue.Visible = True
LBLDUETO.Visible = False
lbldueby.Visible = False
txtbalance.Text = 0
End If
DUETOTOT.Text = i
DUEBYTOT.Text = J
STR = "select * from due where acno=" & txtacno.Text & " order by dat"
Adodc1.RecordSource = STR
Adodc1.Refresh

Exit Sub
err:
If err.Number = 94 Then
Set rr = rc.OpenResultset("INSERT INTO DUE (DUETO,DUEBY,DUETOBAL,DUEBYBAL) VALUES (0,0,0,0)")
End If

End Sub
Private Sub INSDUE()
Dim STR As String
On Error GoTo err
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim AB As rdoResultset
Dim i, J, k, l, m
Dim P, q, r, X, Y, Z
Dim RR2 As rdoResultset
Dim a, B, C, D, E, f, ro, TOT, net
DUETOINT.Text = 0
DUETOT = 0
TOT = Val(txtamt.Text)
Set rr = rc.OpenResultset("select sum(dueto) as duetotot from due where acno=" & Val(txtacno.Text) & "")
Set RR1 = rc.OpenResultset("select sum(dueby) as duebytot from due where acno=" & Val(txtacno.Text) & "")

Set RR2 = rc.OpenResultset("select sum(duetobal) as duetoba from due where acno=" & Val(txtacno.Text) & " and duetosts='T'")
m = RR2("DUETOBA")
If m > 0 Then
DUETOBAL.Text = m
Set AB = rc.OpenResultset("SELECT * FROM DUE WHERE ACNO=" & Val(txtacno.Text) & " AND DUETOSTS='T'", rdOpenDynamic)
AB.MoveFirst
Do
P = Val(AB("DUETOBAL"))
Text1.Text = Format(AB("DAT"), "DD-MMM-YY")
X = 12
Y = 30
Z = 100
a = X * Y * Z
B = 12 * Val(txtint.Text)
C = B / a
D = DateDiff("d", AB("DAT"), txtdate.Text)

E = P * C * D
ro = Round(E)
net = ro + P
If Val(TOT) >= Val(net) Then
TOT = TOT - net
Set rr = rc.OpenResultset("UPDATE DUE SET  DUETOBAL=0, INT=" & E & ",INTAMT=" & Val(net) & ",DAYS=" & Val(D) & ",DUETOSTS='F',STS='F' WHERE ACNO=" & txtacno.Text & " AND DUETOBAL=" & AB("DUETOBAL") & "")
Else
MsgBox "Full Payment only !! Please check !!!"
txtamt.SetFocus
End If

DUETOINT.Text = Val(DUETOINT.Text) + ro
DUETOT.Text = Val(DUETOBAL.Text) + Val(DUETOINT.Text)
AB.MoveNext
Loop Until AB.EOF

End If

i = rr("duetotot")
J = RR1("duebytot")
k = i - J
l = J - i
If k > 0 Then
lbldueby.Visible = False
lbldue.Visible = False
LBLDUETO.Visible = True
txtbalance.Text = k
ElseIf l >= 0 Then
lbldueby.Visible = True
LBLDUETO.Visible = False
lbldue.Visible = False
txtbalance.Text = l
Else
lbldue.Visible = True
LBLDUETO.Visible = False
lbldueby.Visible = False
txtbalance.Text = 0
End If
DUETOTOT.Text = i
DUEBYTOT.Text = J
STR = "select * from due where acno=" & txtacno.Text & " order by dat"
Adodc1.RecordSource = STR
Adodc1.Refresh

Exit Sub
err:
If err.Number = 94 Then
Set rr = rc.OpenResultset("INSERT INTO DUE (DUETO,DUEBY,DUETOBAL,DUEBYBAL) VALUES (0,0,0,0)")
End If
End Sub

Private Sub txtdesc_LostFocus()
cmdok.Enabled = True

End Sub
