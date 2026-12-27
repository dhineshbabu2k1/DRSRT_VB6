VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMDUETOREC 
   BackColor       =   &H00000080&
   Caption         =   "DUE TO RECEIPT"
   ClientHeight    =   10005
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13290
   LinkTopic       =   "Form1"
   ScaleHeight     =   10005
   ScaleWidth      =   13290
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin MSAdodcLib.Adodc add 
      Height          =   735
      Left            =   5040
      Top             =   7080
      Visible         =   0   'False
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1296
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
      Connect         =   "DSN=dsnrtMF"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "dsnrtMF"
      OtherAttributes =   ""
      UserName        =   "rtMF"
      Password        =   "SAI_BABA"
      RecordSource    =   "duetorec"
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
      Caption         =   "Frame2"
      Height          =   3615
      Left            =   13440
      TabIndex        =   35
      Top             =   0
      Width           =   7095
      Begin VB.TextBox TXTINT 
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
         Height          =   495
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   3000
         Width           =   4095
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
         Height          =   495
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   2280
         Width           =   4095
      End
      Begin VB.TextBox TXTTYPE 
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
         Height          =   495
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   1680
         Width           =   4095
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
         Height          =   855
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   720
         Width           =   4935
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
         Height          =   495
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   120
         Width           =   4935
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00004080&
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
         Index           =   6
         Left            =   840
         TabIndex        =   45
         Top             =   2880
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00004080&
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
         Index           =   5
         Left            =   120
         TabIndex        =   43
         Top             =   2280
         Width           =   1275
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00004080&
         Caption         =   "TYPE :"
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
         Index           =   10
         Left            =   600
         TabIndex        =   41
         Top             =   1680
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00004080&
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
         Left            =   120
         TabIndex        =   39
         Top             =   960
         Width           =   1200
      End
      Begin VB.Label A 
         AutoSize        =   -1  'True
         BackColor       =   &H00004080&
         Caption         =   "AREA :"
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
         Index           =   0
         Left            =   480
         TabIndex        =   37
         Top             =   120
         Width           =   795
      End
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
      Height          =   735
      Left            =   6840
      Locked          =   -1  'True
      TabIndex        =   32
      TabStop         =   0   'False
      Top             =   120
      Width           =   6255
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFC0C0&
      Height          =   1695
      Left            =   120
      TabIndex        =   15
      Top             =   3600
      Width           =   16620
      Begin VB.TextBox TXTTTODT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         Left            =   5640
         Locked          =   -1  'True
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   1080
         Width           =   1815
      End
      Begin VB.TextBox TXTTFROMDT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         Left            =   5640
         Locked          =   -1  'True
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   360
         Width           =   1815
      End
      Begin VB.TextBox TXTTOLDINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   360
         Width           =   1815
      End
      Begin VB.TextBox TXTTTOTINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         Left            =   14400
         Locked          =   -1  'True
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   360
         Width           =   1815
      End
      Begin VB.TextBox TXTTTOTAL 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         Left            =   14400
         Locked          =   -1  'True
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   1080
         Width           =   1815
      End
      Begin VB.TextBox TXTTDAYS 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   960
         Width           =   1815
      End
      Begin VB.TextBox TXTTNEWINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   1080
         Width           =   1815
      End
      Begin VB.TextBox TXTTAMT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   240
         Width           =   1815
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
         Left            =   3960
         TabIndex        =   31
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
         Left            =   3840
         TabIndex        =   29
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
         Left            =   240
         TabIndex        =   27
         Top             =   960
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
         Left            =   12840
         TabIndex        =   25
         Top             =   360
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
         TabIndex        =   23
         Top             =   1200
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
         Left            =   7680
         TabIndex        =   21
         Top             =   360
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
         TabIndex        =   19
         Top             =   1080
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
         Left            =   120
         TabIndex        =   17
         Top             =   360
         Width           =   1620
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0FFFF&
      Height          =   2295
      Left            =   120
      TabIndex        =   12
      Top             =   1200
      Width           =   13335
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
         ItemData        =   "FRMDUETOREC11.frx":0000
         Left            =   3600
         List            =   "FRMDUETOREC11.frx":000A
         TabIndex        =   7
         Text            =   "OFF"
         Top             =   1560
         Width           =   1575
      End
      Begin VB.CommandButton FRMSEA 
         BackColor       =   &H00FFFFC0&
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
         Left            =   11760
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   50
         Top             =   1440
         Width           =   1455
      End
      Begin VB.CommandButton CMDDUEBY 
         BackColor       =   &H00C0E0FF&
         Caption         =   "&DUEBY"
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
         Left            =   10320
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   49
         Top             =   1440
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
         ItemData        =   "FRMDUETOREC11.frx":0018
         Left            =   120
         List            =   "FRMDUETOREC11.frx":002E
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   720
         Width           =   1455
      End
      Begin VB.CommandButton Command6 
         BackColor       =   &H00FFFFC0&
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
         Left            =   6360
         Style           =   1  'Graphical
         TabIndex        =   48
         Top             =   1440
         Width           =   1215
      End
      Begin VB.CommandButton Command4 
         BackColor       =   &H00FFFFC0&
         Caption         =   "INTPAID"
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
         Left            =   7680
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1440
         Width           =   1575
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
         Height          =   660
         Left            =   8760
         TabIndex        =   5
         Top             =   600
         Width           =   4455
      End
      Begin VB.CommandButton CMDEXIT 
         BackColor       =   &H00FFFFC0&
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
         Left            =   9360
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1440
         Width           =   855
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00FFFFC0&
         Caption         =   "PAYMENT"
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
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   240
         Width           =   1815
      End
      Begin VB.CommandButton CMDOK 
         BackColor       =   &H00FFFFC0&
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
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1440
         Width           =   975
      End
      Begin VB.TextBox TXTREC 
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
         Height          =   675
         Left            =   1680
         TabIndex        =   6
         Top             =   1440
         Width           =   1815
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00FFFFC0&
         Caption         =   "&DETAILS"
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
         Left            =   5160
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox TXTACNO 
         BackColor       =   &H00FFFFFF&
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
         Height          =   735
         Left            =   1680
         TabIndex        =   1
         Top             =   600
         Width           =   1455
      End
      Begin MSMask.MaskEdBox TXTDATE 
         Height          =   735
         Left            =   3240
         TabIndex        =   2
         Top             =   600
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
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
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   375
         Index           =   18
         Left            =   10080
         TabIndex        =   47
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "RECEIPT :"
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
         Height          =   480
         Index           =   16
         Left            =   120
         TabIndex        =   34
         Top             =   1560
         Width           =   1665
      End
      Begin VB.Label Label1 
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
         Height          =   375
         Index           =   2
         Left            =   840
         TabIndex        =   14
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label Label1 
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
         Height          =   375
         Index           =   1
         Left            =   3240
         TabIndex        =   13
         Top             =   120
         Width           =   1215
      End
   End
   Begin MSDataGridLib.DataGrid DUEGRID 
      Bindings        =   "FRMDUETOREC11.frx":004D
      Height          =   4815
      Left            =   0
      TabIndex        =   46
      TabStop         =   0   'False
      Top             =   5400
      Width           =   18855
      _ExtentX        =   33258
      _ExtentY        =   8493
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
         Caption         =   "PRINCIPLE"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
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
      BeginProperty Column08 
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
      BeginProperty Column09 
         DataField       =   "REPDT"
         Caption         =   "REPDT"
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
      BeginProperty Column10 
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
      BeginProperty Column13 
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
      BeginProperty Column19 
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
            ColumnWidth     =   1244.976
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1154.835
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1124.787
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   1275.024
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   1379.906
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   1244.976
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   659.906
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   1140.095
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   1019.906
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
            ColumnWidth     =   1140.095
         EndProperty
         BeginProperty Column19 
            ColumnWidth     =   1214.929
         EndProperty
         BeginProperty Column20 
            ColumnWidth     =   1124.787
         EndProperty
         BeginProperty Column21 
            ColumnWidth     =   4935.118
         EndProperty
      EndProperty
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
      Left            =   5160
      TabIndex        =   33
      Top             =   247
      Width           =   1350
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DUE TO RECEIPT"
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
      Height          =   540
      Index           =   0
      Left            =   120
      TabIndex        =   11
      Top             =   240
      Width           =   4065
   End
End
Attribute VB_Name = "FRMDUETOREC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rec, IP
Dim CMD As Command

Private Sub CMDDUETO_Click()

End Sub

Private Sub CMDDUEBY_Click()
With FRMDUEBYREC
.TXTDTYP.Text = TXTDTYP.Text
.txtacno.Text = txtacno.Text
.Show
End With

End Sub

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
'On Local Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset, INS1 As rdoResultset, DB1 As rdoResultset
Dim A, b, C
Dim bi
Dim BAL As rdoResultset
Dim TBAL
Dim BIM As rdoResultset
Dim bil As rdoResultset
Dim VOU, BILL
If Val(TXTREC.Text) = 0 Then Exit Sub
Dim BNKSL As rdoResultset, BNKBAL As rdoResultset

Set BIM = RCC.OpenResultset("select max(Slno) as ma from repbilL1 where type='VOU'")
VOU = BIM("MA") + 1
Set bil = RCC.OpenResultset("select max(Slno) as ma from repbill1 where type='BMISS'")
BILL = bil("MA") + 1

Dim BA, TOTBAL
formcoin.txtname.Text = "REC"
formcoin.txtmainamtrec.Text = Val(TXTREC.Text)
formcoin.RP.Caption = "Receipt"
'formCoin.txtname.Text = "frmduedet"
formcoin.txtacno.Text = txtacno.Text
formcoin.TXTTYPE.Text = TXTDTYP.Text
formcoin.txtpar.Text = "DUETO-RECEIPT"
IP = 0
rec = 0
Set INS1 = RCC.OpenResultset("select max(slno) as slno from dueTOREC")
If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
Else
SL1 = 1
End If
Set BAL = RCC.OpenResultset("select bal from dueTOrec WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
Else
TBAL = 0
End If

If Left(TXTDETAIL.Text, 14) = "CEASING CHG RL" Then
'DET = Trim(DET)
Set DB1 = RCC.OpenResultset("UPDATE SEA SET STS='F',DAT='" & TXTDATE.Text & "' , TIM='" & Left(Format(Now, "HH:MM AM/PM"), 5) & "' whERE  TYPE='" & Trim(TXTDTYP.Text) & "' and STS='T' AND ACNO=" & Val(txtacno.Text))
msg = "RELEASED"
End If

If Val(TXTREC.Text) > 0 Then
rec = Val(TXTREC.Text)
Set DB1 = RCC.OpenResultset("UPDATE DUETOREC SET CSTS='F' WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "'")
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
BA = Val(TXTTAMT.Text) - Val(rec)
TOTBAL = Val(BA) + Val(bi)
Else
BA = Val(TXTTAMT.Text)

TOTBAL = Val(BA) + Val(bi)

End If
Call BILLPRN

Set DB1 = RCC.OpenResultset("UPDATE HHCOL SET SAVSTS='YES' WHERE TYPE='" & TXTDTYP.Text & "' AND ACNO=" & Val(txtacno.Text))

Set DB1 = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & SL1 & "," & Val(txtacno.Text) & ",'DUETO'," & Val(BA) & "," & Val(TXTINT.Text) & ",'" & TXTTFROMDT.Text & "'," & Val(TXTREC.Text) & ",'" & TXTDATE.Text & "'," & Val(TXTTDAYS.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & txtname.Text & "','C',0," & TBAL & ",0," & TBAL & "," & Val(BA) & ",'" & TXTDETAIL.Text & "','" & TXTDTYP.Text & "','" & Trim(fmlogin.txtUser.Text) & "')")
If IP > 0 Then
'Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & TXTDTYP.Text & "',0,'" & txtname.Text & "'," & slblr & "," & Val(IP) & ",0,'','DUETO INT PAID','" & TXTDATE.Text & "','MISS INCOME','DUETO INT','" & SYSNAM & "')")
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & TXTDTYP.Text & "',0,'" & txtname.Text & "'," & slblr & "," & Val(IP) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','DUETO INTEREST','" & TXTDATE.Text & "','MISS INCOME A/C','MISS INCOME','" & SYSNAM & "')")
'Set UPD22 = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & BILL & " WHERE TYPE='BMISS'")
End If
If Val(rec) > 0 Then
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & TXTDTYP.Text & "',0,'" & txtname.Text & "'," & slblr & "," & Val(rec) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & TXTDETAIL.Text & "','" & TXTDATE.Text & "','DUETO A/C','DUETO A/C','" & SYSNAM & "')")
'Set UPD22 = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & BILL & " WHERE TYPE='BMISS'")
End If
If Right(TXTCOL, 4) = "BANK" Then
   
   GetBankDet (Mid(TXTCOL, 1, Len(TXTCOL) - 5))
    Set BNKSL = RCC.OpenResultset("SELECT NVL(MAX(sLNO),0) AS SLNO FROM IOBSB")
    Set BNKBAL = RCC.OpenResultset("select NVL(sum(DEP-wd),0) as BAL from iobsb where bankname='" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'")
    Set DB1 = RCC.OpenResultset("insert into iobsb values ('" & TXTDATE.Text & "','" & TXTTYPE.Text & TXTDTYP & txtacno.Text & "','" & txtname & "',0," & Val(TXTREC.Text) & "," & BNKBAL!BAL + Val(TXTREC.Text) & ",'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'," & BNKSL!SLNO + 1 & ")")
    Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(BNKAC) & ",'" & BNKTYP & "',0,'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "',0,0," & Val(TXTREC.Text) & ",'" & Trim(fmlogin.txtUser) & Left(Format(Now, "HH:MM AM/PM"), 5) & "','" & txtname & " " & TXTTYPE.Text & TXTDTYP & txtacno.Text & "','" & TXTDATE.Text & "','BANK A/C','" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "','" & SYSNAM & "')")

End If
'CALLGRID
Command1_Click
TXTREC.Text = 0
TXTDETAIL.Text = ""
Else
MsgBox "PLEASE ENTER RECEIPT VALUE !!", vbOKOnly, "ERROR "
TXTREC.SetFocus
End If
If Right(TXTCOL, 4) <> "BANK" Then formcoin.Show

End Sub
Private Sub BILLPRN()
BILLAMT = Val(TXTREC.Text)
BILLNAME = txtname.Text
BILLPAR = TXTDETAIL.Text
If Val(rec) > 0 Then BILLPAR = Trim(BILLPAR) + " Prin " + Trim(Val(rec))
If Val(IP) > 0 Then BILLPAR = Trim(BILLPAR) + " Int " + Trim(Val(IP))
BILLACNO = txtacno.Text
BILLTYPE = Trim(TXTDTYP.Text) + " DUETO"
BILLADDR = TXTAREA.Text
'BILLADDR = TXTAREA.Text

BILLDATE = TXTDATE.Text
Call VOUBILL.PRNBILL
End Sub
Private Sub Command2_Click()
On Error Resume Next
Call Command1_Click
With FRMDUETOEXTRA
.txtname.Text = txtname.Text
.txtacno = txtacno.Text
.txtoldbal.Text = TXTTTOTAL.Text
.TXTDTYP.Text = TXTDTYP.Text
.TXTINT.Text = TXTINT.Text
.TXTDATE.Text = Format(Date, "DD-MMM-YY")
End With
FRMDUETOEXTRA.Show 1
End Sub

Private Sub Command1_Click()
On Error Resume Next

Dim rr As rdoResultset
Dim A, b, C, D, e
Dim act
Dim ADT As Date
Dim TDT As Date
Dim X, Y, Z
Set rr = RCC.OpenResultset("SELECT * FROM DUETOREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "' AND CSTS='C'")
act = rr("ACTAMT")
ADT = Format(rr("REPDT"), "DD-MMM-YY")
TDT = TXTDATE.Text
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
TXTTAMT.Text = act
TXTTOLDINT.Text = rr("BALINT")
TXTTFROMDT.Text = Format(ADT, "DD-MMM-YY")
TXTTTODT.Text = Format(TDT, "DD-MMM-YY")
TXTTTOTINT.Text = Round(Val(TXTTOLDINT.Text) + Val(TXTTNEWINT.Text))
TXTTTOTAL.Text = Round(Val(TXTTAMT.Text) + Val(TXTTTOTINT.Text))
'Command2.SetFocus
Call CALLGRID

'TXTREC.Enabled = True
'TXTREC.SetFocus
End Sub

Private Sub Command3_Click()
'FRMAREADUETO.Show

End Sub

Private Sub Command4_Click()
Dim A As String
A = TXTTYPE.Text + " - " + txtacno.Text + " - INT PAID"

Me.MousePointer = 11
frmmis.CBOCODE.Text = "INT PAID"
frmmis.txtbillno.Text = Val(txtacno.Text)
frmmis.TXTTYPE.Text = TXTTYPE.Text
frmmis.txtlno.Text = txtname.Text
frmmis.txtpar.Text = A
frmmis.Show

frmmis.TXTAMT.SetFocus

Me.MousePointer = 1

End Sub

Private Sub Command5_Click()
'On Error Resume Next

Dim rr As rdoResultset
DUENOMODIFY = 0

Set rr = RCC.OpenResultset("SELECT * FROM DUEMASTER WHERE ACNO=" & txtacno.Text & " AND TYPE='" & TXTTYPE.Text & "'")
DUENOMODIFY = rr("ACNO")

With FRMDUE
.txtacno.Text = rr("ACNO")
.TXTDATE.Text = Format(rr("DAT"), "DD-MMM-YY")
.cbotype.Text = rr("TYPE")
.txtname.Text = rr("NAME")
.TXTADDR.Text = rr("ADDR")
.TXTDET.Text = rr("DET")
.cboarea.Text = rr("AREA")
.TXTAMT.Text = rr("AMT")
'TXTINT.Text = RR("INT")
.TXTSLNO.Text = rr("SLNO")


.CMDOK.Enabled = False
.Command1.Enabled = True
.Command2.Enabled = True
.TXTAMT.Enabled = False
.TXTINT.Enabled = False
.TXTDATE.Enabled = False
End With
FRMDUE.Show
End Sub

Private Sub Command6_Click()
On Error Resume Next
Dim STR As String
Dim CMD As New Command
Set CMD = New Command
Set CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText
CMD.CommandText = "SELECT ACTDT,PRINCIPLE,PAY,TOTAL,REC,REPDT,DAYS,INTPAID,BALINT,BAL,BALANCE,DET,USR FROM DUETOREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "'   ORDER BY SLNO"
Set REPDUETOST.DataSource = CMD.Execute
REPDUETOST.Sections(2).Controls("NAME").Caption = txtname.Text
REPDUETOST.Sections(2).Controls("ACNO").Caption = txtacno.Text
REPDUETOST.Sections(2).Controls("LABEL8").Visible = False
REPDUETOST.Sections(2).Controls("LABEL10").Visible = False
REPDUETOST.Sections(2).Controls("ADDR").Caption = TXTAREA.Text
REPDUETOST.Sections(5).Controls("actbal").Caption = TXTTAMT.Text
REPDUETOST.Sections(5).Controls("intbal").Caption = TXTTTOTINT.Text

REPDUETOST.Show

End Sub

Private Sub DUEGRID_DblClick()
If Trim(Left(DUEGRID.Columns("Det").Text, 11)) = "CEASING CHG" Then TXTDETAIL.Text = "CEASING CHG RL"

End Sub

Private Sub Form_Load()
Me.Height = Me.Width / 2 - Me.Height / 2

DUENOMODIFY = 0

Call MDL.rdoconn

TXTDATE.Text = Format(Date, "DD-MMM-YY")
Call CALLGRID
CMDOK.Enabled = False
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
FRMSEARCHDUE.TXTTYPE.Text = "DUETO"
FRMSEARCHDUE.Show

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
'TXTDETAIL.Text = ""

On Error Resume Next
Dim rr As rdoResultset, RR1 As rdoResultset
Dim CHK As rdoResultset, RCQ As rdoResultset, RESP
If Val(txtacno.Text) = 0 Then Exit Sub
Set RR1 = RCC.OpenResultset("SELECT NVL(MAX(ACTAMT),0) AS DBY FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUEBY' AND DUETYP='" & TXTDTYP.Text & "' AND CSTS='C'")
CMDDUEBY.Caption = RR1!DBY


Set rr = RCC.OpenResultset("select * from duemaster where acno=" & Val(txtacno.Text) & " and type='DUETO' AND DUETYP='" & TXTDTYP.Text & "'")
txtname.Text = rr("NAME")
TXTTYPE.Text = rr("TYPE")
TXTAREA.Text = rr("AREA")
TXTAMT.Text = rr("AMT")
TXTINT.Text = rr("INT")
TXTDET.Text = rr("DET")
CALLGRID
'Command2.Enabled = False
CMDOK.Enabled = False
Command1_Click



'TXTREC.Enabled = False

End Sub

Private Sub CALLGRID()
On Error Resume Next
Dim STR As String

STR = "SELECT ACTDT,PRINCIPLE,PAY,TOTAL,REC,REPDT,DAYS,INTPAID,BALINT,BAL,BALANCE,DET,USR FROM DUETOREC WHERE ACNO=" & Val(txtacno.Text) & " AND type='DUETO' AND DUETYP='" & TXTDTYP.Text & "'   ORDER BY SLNO"
add.RecordSource = STR
   add.Refresh

DUEGRID.Refresh
End Sub

Private Sub TXTDTYP_LostFocus()
Command2.Visible = True
If TXTDTYP.Text = "DUETO" Then Command2.Visible = False

End Sub

Private Sub TXTREC_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTREC_LostFocus()
If Val(TXTREC.Text) > 0 Then
    If Val(TXTTTOTAL.Text) >= Val(TXTREC.Text) Then
    CMDOK.Enabled = True
    'TXTCOL.SetFocus
    Else
    MsgBox "PLEASE CHECK THE AMOUNT !!"
    CMDOK.Enabled = False
    TXTREC.Text = ""
    'TXTREC.SetFocus
    
    End If
End If
End Sub
