VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmpersonal 
   BackColor       =   &H00C0C0C0&
   Caption         =   "MODIFY PERSONAL DETAILS"
   ClientHeight    =   9315
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14985
   LinkTopic       =   "Form1"
   ScaleHeight     =   9315
   ScaleWidth      =   14985
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdGOld 
      BackColor       =   &H008080FF&
      Caption         =   "&Old"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   16200
      Style           =   1  'Graphical
      TabIndex        =   157
      Top             =   120
      Width           =   735
   End
   Begin VB.CommandButton cmdOld 
      BackColor       =   &H008080FF&
      Caption         =   "&Old"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   12480
      Style           =   1  'Graphical
      TabIndex        =   156
      Top             =   120
      Width           =   1095
   End
   Begin VB.ComboBox txtdept 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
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
      Height          =   360
      ItemData        =   "frmpersonal.frx":0000
      Left            =   11520
      List            =   "frmpersonal.frx":0002
      TabIndex        =   152
      Text            =   "0"
      Top             =   7200
      Width           =   3375
   End
   Begin VB.TextBox TXTSALDT 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   14520
      MaxLength       =   2
      TabIndex        =   31
      Top             =   3840
      Width           =   495
   End
   Begin VB.ComboBox txtINTRNM 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000000&
      Height          =   360
      ItemData        =   "frmpersonal.frx":0004
      Left            =   16200
      List            =   "frmpersonal.frx":0006
      TabIndex        =   138
      Text            =   "0"
      Top             =   9840
      Width           =   2775
   End
   Begin VB.TextBox txtINTRMOB 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   16200
      MaxLength       =   20
      TabIndex        =   140
      Text            =   "0"
      Top             =   10320
      Width           =   2775
   End
   Begin VB.TextBox TXTGRACNO 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   16200
      MaxLength       =   20
      TabIndex        =   46
      Top             =   6720
      Width           =   2775
   End
   Begin VB.ComboBox TXTRECTYP 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000000&
      Height          =   360
      ItemData        =   "frmpersonal.frx":0008
      Left            =   16200
      List            =   "frmpersonal.frx":0018
      Style           =   2  'Dropdown List
      TabIndex        =   51
      Top             =   9120
      Width           =   2775
   End
   Begin VB.TextBox TXTRETIFSC 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   16200
      MaxLength       =   20
      TabIndex        =   50
      Text            =   "0"
      Top             =   8640
      Width           =   2775
   End
   Begin VB.TextBox txtRETNM 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   16200
      MaxLength       =   20
      TabIndex        =   49
      Text            =   "0"
      Top             =   8160
      Width           =   2775
   End
   Begin VB.TextBox TXTCUSBNAC 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   12240
      MaxLength       =   25
      TabIndex        =   35
      Text            =   "NIL"
      Top             =   4800
      Width           =   2775
   End
   Begin VB.ComboBox TXTREGAREA 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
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
      Height          =   360
      ItemData        =   "frmpersonal.frx":0031
      Left            =   16320
      List            =   "frmpersonal.frx":0033
      TabIndex        =   40
      Top             =   4080
      Width           =   1815
   End
   Begin VB.ComboBox txttamt 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000000&
      Height          =   360
      ItemData        =   "frmpersonal.frx":0035
      Left            =   9255
      List            =   "frmpersonal.frx":0037
      TabIndex        =   19
      Top             =   4800
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox TXTEXTDOC 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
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
      Height          =   360
      ItemData        =   "frmpersonal.frx":0039
      Left            =   16320
      List            =   "frmpersonal.frx":004F
      TabIndex        =   36
      Top             =   2640
      Width           =   1815
   End
   Begin VB.ComboBox TXTEXTRUR 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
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
      Height          =   360
      ItemData        =   "frmpersonal.frx":0085
      Left            =   16320
      List            =   "frmpersonal.frx":009B
      TabIndex        =   37
      Top             =   3120
      Width           =   1815
   End
   Begin VB.TextBox TXTEXTNAM 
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
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   16320
      TabIndex        =   39
      Text            =   " "
      Top             =   3600
      Width           =   1815
   End
   Begin VB.ComboBox TXTGBN 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000000&
      Height          =   360
      ItemData        =   "frmpersonal.frx":00D8
      Left            =   17760
      List            =   "frmpersonal.frx":0178
      Style           =   2  'Dropdown List
      TabIndex        =   45
      Top             =   6360
      Width           =   1215
   End
   Begin VB.TextBox TXTGATMNO 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   16200
      MaxLength       =   25
      TabIndex        =   42
      Top             =   5280
      Width           =   2775
   End
   Begin VB.TextBox TXTGATMPIN 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   16200
      MaxLength       =   4
      TabIndex        =   43
      Top             =   5760
      Width           =   2775
   End
   Begin VB.TextBox TXTGCL 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   16200
      TabIndex        =   44
      Top             =   6240
      Width           =   735
   End
   Begin VB.ComboBox TXTRETBN 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000000&
      Height          =   360
      ItemData        =   "frmpersonal.frx":0288
      Left            =   16200
      List            =   "frmpersonal.frx":0328
      Style           =   2  'Dropdown List
      TabIndex        =   47
      Top             =   7200
      Width           =   2775
   End
   Begin VB.TextBox TXTRETBNAC 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   16200
      MaxLength       =   24
      TabIndex        =   48
      Top             =   7680
      Width           =   2775
   End
   Begin VB.CommandButton CMDGPHO 
      Caption         =   "GUARANTOR"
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
      Left            =   14280
      TabIndex        =   118
      Top             =   120
      Width           =   1815
   End
   Begin VB.CommandButton CMDPIN 
      BackColor       =   &H00C0FFC0&
      Caption         =   "&Pin"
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
      Left            =   13080
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   3840
      Width           =   375
   End
   Begin VB.ComboBox TXTBN 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000000&
      Height          =   360
      ItemData        =   "frmpersonal.frx":0438
      Left            =   13800
      List            =   "frmpersonal.frx":04DB
      Style           =   2  'Dropdown List
      TabIndex        =   34
      Top             =   4320
      Width           =   1215
   End
   Begin VB.TextBox TXTATMNO 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   12240
      MaxLength       =   25
      TabIndex        =   29
      Top             =   3360
      Width           =   2775
   End
   Begin VB.TextBox TXTATMPIN 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   12240
      MaxLength       =   6
      TabIndex        =   30
      Top             =   3840
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox TXTCL 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   12240
      TabIndex        =   33
      Text            =   " "
      Top             =   4320
      Width           =   735
   End
   Begin VB.ComboBox txtins 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000000&
      Height          =   360
      ItemData        =   "frmpersonal.frx":05F0
      Left            =   6840
      List            =   "frmpersonal.frx":05F2
      TabIndex        =   18
      Top             =   4800
      Width           =   1335
   End
   Begin VB.ComboBox txtmake 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000000&
      Height          =   360
      ItemData        =   "frmpersonal.frx":05F4
      Left            =   2880
      List            =   "frmpersonal.frx":05F6
      TabIndex        =   17
      Top             =   4800
      Width           =   2895
   End
   Begin VB.ComboBox txtnew 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000000&
      Height          =   360
      ItemData        =   "frmpersonal.frx":05F8
      Left            =   960
      List            =   "frmpersonal.frx":0605
      TabIndex        =   16
      Top             =   4800
      Width           =   975
   End
   Begin VB.TextBox TXTLE 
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
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   13800
      Locked          =   -1  'True
      TabIndex        =   109
      Text            =   " "
      Top             =   6720
      Width           =   1095
   End
   Begin VB.CommandButton CMDCUS 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Customer"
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
      Left            =   10920
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   108
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmddet 
      BackColor       =   &H00E0E0E0&
      Caption         =   "DueDetails"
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
      Left            =   12360
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   105
      Top             =   6240
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exit"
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
      Left            =   13800
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   104
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton CMDEDIT 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Modify"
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
      Left            =   10920
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   103
      Top             =   6240
      Width           =   1215
   End
   Begin VB.TextBox txtacno 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   420
      Left            =   13200
      Locked          =   -1  'True
      TabIndex        =   102
      Top             =   5280
      Width           =   1575
   End
   Begin VB.TextBox txtdate 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "dd-MMM-yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   3
      EndProperty
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   11880
      TabIndex        =   101
      Top             =   5760
      Width           =   2895
   End
   Begin VB.TextBox txttype 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   420
      Left            =   11880
      Locked          =   -1  'True
      TabIndex        =   100
      Top             =   5280
      Width           =   1215
   End
   Begin VB.PictureBox Picture3 
      Height          =   4575
      Left            =   18480
      ScaleHeight     =   4515
      ScaleWidth      =   2355
      TabIndex        =   98
      Top             =   2040
      Visible         =   0   'False
      Width           =   2415
      Begin VB.PictureBox Picture1 
         AutoRedraw      =   -1  'True
         Height          =   5535
         Left            =   480
         ScaleHeight     =   5475
         ScaleWidth      =   6075
         TabIndex        =   99
         Top             =   2400
         Width           =   6135
      End
   End
   Begin VB.FileListBox File1 
      Height          =   2625
      Left            =   11880
      TabIndex        =   97
      Top             =   10200
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.CommandButton CMDPHO 
      Caption         =   "CUSTOMER"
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
      Left            =   9960
      TabIndex        =   96
      Top             =   120
      Width           =   2415
   End
   Begin MSComDlg.CommonDialog CD1 
      Left            =   4200
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox PHOTO 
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
      ForeColor       =   &H00800000&
      Height          =   420
      Left            =   19080
      Locked          =   -1  'True
      TabIndex        =   52
      Text            =   " "
      Top             =   8160
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      DragMode        =   1  'Automatic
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
      Height          =   4575
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   9615
      Begin VB.TextBox txtaadh 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   6120
         MaxLength       =   20
         TabIndex        =   7
         Text            =   "0"
         Top             =   1800
         Width           =   2175
      End
      Begin VB.TextBox txtpan 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   6120
         MaxLength       =   20
         TabIndex        =   8
         Text            =   "0"
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox txtGPAN 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   6120
         MaxLength       =   20
         TabIndex        =   15
         Text            =   "0"
         Top             =   3720
         Width           =   2175
      End
      Begin VB.TextBox txtGAADH 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   6120
         MaxLength       =   20
         TabIndex        =   14
         Text            =   "0"
         Top             =   3240
         Width           =   2175
      End
      Begin VB.ComboBox TXTNM 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   6720
         TabIndex        =   95
         Top             =   4200
         Width           =   2775
      End
      Begin VB.TextBox txtgpin 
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   3480
         TabIndex        =   13
         Top             =   4080
         Width           =   1455
      End
      Begin VB.TextBox txtgtel 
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   960
         TabIndex        =   12
         Top             =   4080
         Width           =   1935
      End
      Begin VB.TextBox txtgso 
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   5640
         TabIndex        =   10
         Top             =   2760
         Width           =   3495
      End
      Begin VB.TextBox txtgaddr 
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
         ForeColor       =   &H00800000&
         Height          =   735
         Left            =   960
         MultiLine       =   -1  'True
         TabIndex        =   11
         Top             =   3240
         Width           =   3975
      End
      Begin VB.TextBox txtgname 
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   960
         TabIndex        =   9
         Top             =   2760
         Width           =   3975
      End
      Begin VB.TextBox txtroot 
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   960
         TabIndex        =   2
         Text            =   " "
         Top             =   1920
         Width           =   855
      End
      Begin VB.TextBox txtarea 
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   5520
         TabIndex        =   3
         Text            =   " "
         Top             =   1320
         Width           =   3495
      End
      Begin VB.TextBox txthtel 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   5520
         TabIndex        =   4
         Text            =   " "
         Top             =   840
         Width           =   3495
      End
      Begin VB.TextBox txthaddr 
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
         ForeColor       =   &H00800000&
         Height          =   975
         Left            =   960
         MultiLine       =   -1  'True
         TabIndex        =   38
         Text            =   "frmpersonal.frx":0618
         Top             =   840
         Width           =   3855
      End
      Begin VB.TextBox txthso 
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   5520
         TabIndex        =   1
         Text            =   " "
         Top             =   360
         Width           =   3495
      End
      Begin VB.TextBox txthname 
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   960
         TabIndex        =   0
         Top             =   360
         Width           =   3855
      End
      Begin VB.TextBox txthpin 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   2400
         TabIndex        =   6
         Text            =   " "
         Top             =   1920
         Width           =   2415
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Aadhaar"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   4920
         TabIndex        =   147
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label39 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PAN No"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   4920
         TabIndex        =   146
         Top             =   2280
         Width           =   840
      End
      Begin VB.Label Label54 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PAN No"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   5160
         TabIndex        =   145
         Top             =   3720
         Width           =   840
      End
      Begin VB.Label Label53 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Aadhaar"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   5160
         TabIndex        =   144
         Top             =   3240
         Width           =   855
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "RTO Office :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   5160
         TabIndex        =   94
         Top             =   4200
         Width           =   1455
      End
      Begin VB.Label lblgpin 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pin :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   2880
         TabIndex        =   93
         Top             =   4080
         Width           =   495
      End
      Begin VB.Label lblgtel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tel :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   360
         TabIndex        =   92
         Top             =   4080
         Width           =   480
      End
      Begin VB.Label lblgso 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S/o :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   5040
         TabIndex        =   91
         Top             =   2760
         Width           =   480
      End
      Begin VB.Label lblgaddr 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Address :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   0
         TabIndex        =   90
         Top             =   3240
         Width           =   1035
      End
      Begin VB.Label lblgname 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   120
         TabIndex        =   89
         Top             =   2760
         Width           =   780
      End
      Begin VB.Label Label11 
         BackColor       =   &H00004000&
         BackStyle       =   0  'Transparent
         Caption         =   "Guarantor Details"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   0
         TabIndex        =   88
         Top             =   2280
         Width           =   2055
      End
      Begin VB.Label Label10 
         BackColor       =   &H00004000&
         BackStyle       =   0  'Transparent
         Caption         =   "Hirer Details"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   0
         TabIndex        =   87
         Top             =   0
         Width           =   1575
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Route:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   120
         TabIndex        =   82
         Top             =   1920
         Width           =   720
      End
      Begin VB.Label lblarea 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   4920
         TabIndex        =   79
         Top             =   1200
         Width           =   645
      End
      Begin VB.Label lblhtel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tel :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   4920
         TabIndex        =   78
         Top             =   720
         Width           =   480
      End
      Begin VB.Label lblhso 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S/o :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   4920
         TabIndex        =   77
         Top             =   360
         Width           =   480
      End
      Begin VB.Label lblhaddr 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Address :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   0
         TabIndex        =   76
         Top             =   840
         Width           =   1035
      End
      Begin VB.Label lblhname 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   120
         TabIndex        =   75
         Top             =   360
         Width           =   780
      End
      Begin VB.Label lblpin 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pin :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   1920
         TabIndex        =   74
         Top             =   1920
         Width           =   495
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Amount Details"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1215
      Left            =   120
      TabIndex        =   63
      Top             =   8040
      Width           =   14295
      Begin VB.TextBox TXTDC 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   4560
         Locked          =   -1  'True
         TabIndex        =   85
         Text            =   " "
         Top             =   720
         Width           =   2175
      End
      Begin VB.TextBox txttotamt 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   8520
         Locked          =   -1  'True
         TabIndex        =   83
         Text            =   " "
         Top             =   720
         Width           =   2175
      End
      Begin VB.TextBox txtmoncol 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   8520
         Locked          =   -1  'True
         TabIndex        =   68
         Text            =   " "
         Top             =   240
         Width           =   2175
      End
      Begin VB.TextBox txtlate 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   67
         Text            =   " "
         Top             =   720
         Width           =   2175
      End
      Begin VB.TextBox txtmonth 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   11760
         Locked          =   -1  'True
         TabIndex        =   66
         Text            =   " "
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox txtint 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   11760
         Locked          =   -1  'True
         TabIndex        =   65
         Text            =   " "
         Top             =   240
         Width           =   1695
      End
      Begin VB.TextBox txtactamt 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   64
         Text            =   " "
         Top             =   240
         Width           =   3495
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "D.C :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3960
         TabIndex        =   86
         Top             =   720
         Width           =   540
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Amount :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   6960
         TabIndex        =   84
         Top             =   720
         Width           =   1500
      End
      Begin VB.Label lblmoncol 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Monthly payment :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   6600
         TabIndex        =   73
         Top             =   240
         Width           =   1905
      End
      Begin VB.Label lbllate 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Late Pay int :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   120
         TabIndex        =   72
         Top             =   720
         Width           =   1350
      End
      Begin VB.Label lblmonth 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Months :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   10800
         TabIndex        =   71
         Top             =   720
         Width           =   915
      End
      Begin VB.Label lblint 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Interest :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   10800
         TabIndex        =   70
         Top             =   240
         Width           =   930
      End
      Begin VB.Label lblactamt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Loan Amount :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   120
         TabIndex        =   69
         Top             =   240
         Width           =   1485
      End
   End
   Begin VB.Frame Frame2 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   2775
      Left            =   120
      TabIndex        =   53
      Top             =   5280
      Width           =   10455
      Begin VB.TextBox txtpuramt 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   9000
         TabIndex        =   154
         Text            =   " "
         Top             =   960
         Width           =   1335
      End
      Begin VB.ComboBox txtbranch 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00000000&
         Height          =   360
         ItemData        =   "frmpersonal.frx":061A
         Left            =   4680
         List            =   "frmpersonal.frx":061C
         TabIndex        =   28
         Top             =   2280
         Width           =   2055
      End
      Begin VB.ComboBox txtveh 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00000000&
         Height          =   360
         ItemData        =   "frmpersonal.frx":061E
         Left            =   1080
         List            =   "frmpersonal.frx":0628
         TabIndex        =   24
         Top             =   1800
         Width           =   2535
      End
      Begin VB.TextBox txtamt 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   7800
         TabIndex        =   26
         Text            =   " "
         Top             =   1800
         Width           =   2055
      End
      Begin VB.TextBox txtpol 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   1080
         TabIndex        =   27
         Text            =   " "
         Top             =   2280
         Width           =   2535
      End
      Begin VB.TextBox txtreg 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   1080
         TabIndex        =   22
         Text            =   " "
         Top             =   960
         Width           =   3615
      End
      Begin VB.TextBox txtchasis 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   1080
         TabIndex        =   20
         Text            =   " "
         Top             =   480
         Width           =   3615
      End
      Begin VB.TextBox txteng 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   6720
         TabIndex        =   21
         Text            =   " "
         Top             =   480
         Width           =   3615
      End
      Begin VB.TextBox txtmodel 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   6720
         TabIndex        =   23
         Text            =   " "
         Top             =   960
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker txtval 
         Height          =   375
         Left            =   4680
         TabIndex        =   25
         Top             =   1800
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   193396737
         CurrentDate     =   41048
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pur Amt :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   7995
         TabIndex        =   155
         Top             =   960
         Width           =   960
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00004000&
         BackStyle       =   0  'Transparent
         Caption         =   "Insurance Details"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   120
         TabIndex        =   81
         Top             =   1440
         Width           =   1770
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00004000&
         BackStyle       =   0  'Transparent
         Caption         =   "Vehicle Details"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   120
         TabIndex        =   80
         Top             =   120
         Width           =   1530
      End
      Begin VB.Label lblval 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valid  :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3720
         TabIndex        =   62
         Top             =   1800
         Width           =   720
      End
      Begin VB.Label lblamt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amt      :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   6840
         TabIndex        =   61
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label lblbranch 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Branch :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3720
         TabIndex        =   60
         Top             =   2280
         Width           =   855
      End
      Begin VB.Label lblmodel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Model :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   5880
         TabIndex        =   59
         Top             =   960
         Width           =   795
      End
      Begin VB.Label lblchasis 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ch. No :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   120
         TabIndex        =   58
         Top             =   480
         Width           =   840
      End
      Begin VB.Label lbleng 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Eng No :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   5640
         TabIndex        =   57
         Top             =   480
         Width           =   885
      End
      Begin VB.Label lblreg 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Reg :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   480
         TabIndex        =   56
         Top             =   960
         Width           =   555
      End
      Begin VB.Label lblveh 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ins Sts :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   120
         TabIndex        =   55
         Top             =   1800
         Width           =   825
      End
      Begin VB.Label lblpol 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Po No  :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   120
         TabIndex        =   54
         Top             =   2280
         Width           =   810
      End
   End
   Begin MSComCtl2.DTPicker TXTREGDT 
      Height          =   375
      Left            =   16320
      TabIndex        =   41
      Top             =   4560
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   16777215
      CalendarTitleBackColor=   16777215
      Format          =   193396737
      CurrentDate     =   41048
   End
   Begin VB.Label Label55 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dept :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   10680
      TabIndex        =   153
      Top             =   7200
      Width           =   630
   End
   Begin VB.Label lblchq 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   10320
      TabIndex        =   151
      Top             =   4440
      Width           =   120
   End
   Begin VB.Label Label40 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cheque :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   9825
      TabIndex        =   150
      Top             =   4080
      Width           =   900
   End
   Begin VB.Label lblcash 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   10320
      TabIndex        =   149
      Top             =   3720
      Width           =   120
   End
   Begin VB.Label lblcashq 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cash :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   10080
      TabIndex        =   148
      Top             =   3360
      Width           =   645
   End
   Begin VB.Label Label35 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sal Dt :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   13740
      TabIndex        =   143
      Top             =   3840
      Width           =   765
   End
   Begin VB.Label Label38 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Name :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   142
      Top             =   9840
      Width           =   735
   End
   Begin VB.Label Label37 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mobile :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   141
      Top             =   10320
      Width           =   855
   End
   Begin VB.Label Label36 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "INTRODUCER DETAILS"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   16200
      TabIndex        =   139
      Top             =   9480
      Width           =   2700
   End
   Begin VB.Label Label34 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bank AC :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   137
      Top             =   6720
      Width           =   1065
   End
   Begin VB.Label Label33 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Collection :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   136
      Top             =   9120
      Width           =   1140
   End
   Begin VB.Label Label32 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "IFSC :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   135
      Top             =   8640
      Width           =   660
   End
   Begin VB.Label Label31 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "AC Name :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   134
      Top             =   8160
      Width           =   1125
   End
   Begin VB.Label Label30 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "AC No :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   11040
      TabIndex        =   133
      Top             =   4800
      Width           =   825
   End
   Begin VB.Label Label29 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   15600
      TabIndex        =   132
      Top             =   4560
      Width           =   645
   End
   Begin VB.Label Label28 
      BackStyle       =   0  'Transparent
      Caption         =   "Reg Area"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15120
      TabIndex        =   131
      Top             =   4080
      Width           =   1095
   End
   Begin VB.Label lbltamt 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Reg Nam :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   7920
      TabIndex        =   130
      Top             =   4800
      Visible         =   0   'False
      Width           =   1395
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Doc Type"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15240
      TabIndex        =   129
      Top             =   3120
      Width           =   975
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Doc"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15720
      TabIndex        =   128
      Top             =   2640
      Width           =   405
   End
   Begin VB.Label Label19 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "EXTRA DOC"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   15840
      TabIndex        =   127
      Top             =   2400
      Width           =   1395
   End
   Begin VB.Label Label20 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Name"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15600
      TabIndex        =   126
      Top             =   3600
      Width           =   600
   End
   Begin VB.Label Label21 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bank :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   17040
      TabIndex        =   125
      Top             =   6240
      Width           =   675
   End
   Begin VB.Label Label22 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ATM No :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   124
      Top             =   5280
      Width           =   1050
   End
   Begin VB.Label Label23 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ATM Pin :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   123
      Top             =   5760
      Width           =   1065
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Chq Leaf :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   122
      Top             =   6240
      Width           =   1065
   End
   Begin VB.Label Label25 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "GUAR ATM DETAILS"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   16320
      TabIndex        =   121
      Top             =   4920
      Width           =   2385
   End
   Begin VB.Label Label26 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Ret Bank :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   120
      Top             =   7200
      Width           =   1110
   End
   Begin VB.Label Label27 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bank AC :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   15000
      TabIndex        =   119
      Top             =   7680
      Width           =   1065
   End
   Begin VB.Image txtGphoto 
      Height          =   1815
      Left            =   14160
      Stretch         =   -1  'True
      Top             =   600
      Width           =   2775
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bank :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   13080
      TabIndex        =   117
      Top             =   4320
      Width           =   675
   End
   Begin VB.Label Label15 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ATM No :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   11040
      TabIndex        =   116
      Top             =   3360
      Width           =   1050
   End
   Begin VB.Label Label14 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ATM Pin :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   11040
      TabIndex        =   115
      Top             =   3840
      Width           =   1065
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Chq Leaf :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   11040
      TabIndex        =   114
      Top             =   4320
      Width           =   1065
   End
   Begin VB.Label lblins 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Ins Comp  :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   5760
      TabIndex        =   113
      Top             =   4800
      Width           =   1155
   End
   Begin VB.Label lblnew 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "N / O  :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   120
      TabIndex        =   112
      Top             =   4800
      Width           =   735
   End
   Begin VB.Label lblmake 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Make  :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   2040
      TabIndex        =   111
      Top             =   4800
      Width           =   810
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Last Mod :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   12240
      TabIndex        =   110
      Top             =   6720
      Width           =   1125
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A/C No :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   10920
      TabIndex        =   107
      Top             =   5280
      Width           =   885
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   11160
      TabIndex        =   106
      Top             =   5760
      Width           =   630
   End
   Begin VB.Image Picture2 
      Height          =   2415
      Left            =   0
      Stretch         =   -1  'True
      Top             =   0
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Image txtphoto 
      Height          =   2655
      Left            =   9960
      Stretch         =   -1  'True
      Top             =   600
      Width           =   3735
   End
End
Attribute VB_Name = "frmpersonal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'DIM RE AS  rdoEnvironment
'Dim RCC As rdoConnection
Dim rr As rdoResultset

Private Sub Command1_Click()

End Sub

Private Sub cmdGOld_Click()
On Error Resume Next
CD1.Filter = "Image Files (*.jpg,*.jpeg,*.bmp,*.png) | *.jpg;*.jpeg;*.bmp;*.png"

CD1.InitDir = App.path & "\Photos"
CD1.ShowOpen




 'SavePicture Picture1.Picture, App.Path & "\Picture\" & "Snapshot1.jpg"
    Dim maxp
    maxp = Trim(txttype) & "-G-" & Trim(txtacno)
    Kill App.path & "\Photos\" & maxp & ".jpg"
    'SavePicture Me.Picture5.Picture, App.Path & "\Photos\" & MAXP & ".jpg"
    FileCopy CD1.Filename, App.path & "\Photos\" & maxp & ".jpg"
    
    'SavePicture Picture1.Picture, "D:\Photos\" & MAXP & ".jpg"
    'Dim max As String
    'max = Maxnum + 1
    'MAIN.txtphoto.Text = "D:\Photos\" & MAXP & ".jpg"
 PICLOC = App.path & "\Photos\" & maxp & ".jpg"
 
 txtGphoto.Picture = LoadPicture(PICLOC)
'TXTPHOtoto.Text = CD1.FileName
'PICLOC = CD1.FileName

'Dim pic
'pic = PICLOC
'MIAN.Picture1.Visible = False
''MIAN.Picture2.Visible = false
'MIAN.Picture3.Visible = False
'
'MIAN.Picture1.Picture = LoadPicture(pic)
'Unload Me
End Sub

Private Sub cmdold_Click()
On Error Resume Next
CD1.Filter = "Image Files (*.jpg,*.jpeg,*.bmp,*.png) | *.jpg;*.jpeg;*.bmp;*.png"
CD1.InitDir = App.path & "\Photos"
CD1.ShowOpen




 'SavePicture Picture1.Picture, App.Path & "\Picture\" & "Snapshot1.jpg"
    Dim maxp
    maxp = Trim(txttype) & "-" & Trim(txtacno)
    Kill App.path & "\Photos\" & maxp & ".jpg"
    'SavePicture Me.Picture5.Picture, App.Path & "\Photos\" & MAXP & ".jpg"
    FileCopy CD1.Filename, App.path & "\Photos\" & maxp & ".jpg"
    
    'SavePicture Picture1.Picture, "D:\Photos\" & MAXP & ".jpg"
    'Dim max As String
    'max = Maxnum + 1
    'MAIN.txtphoto.Text = "D:\Photos\" & MAXP & ".jpg"
 PICLOC = App.path & "\Photos\" & maxp & ".jpg"
txtphoto.Picture = LoadPicture(PICLOC)

 
'TXTPHOtoto.Text = CD1.FileName
'PICLOC = CD1.FileName

'Dim pic
'pic = PICLOC
'MIAN.Picture1.Visible = False
''MIAN.Picture2.Visible = false
'MIAN.Picture3.Visible = False
'
'MIAN.Picture1.Picture = LoadPicture(pic)
'Unload Me
End Sub

Private Sub Form_Load()
On Local Error Resume Next

Dim A As String

Call MDL.rdoconn
Dim RR0 As rdoResultset

TXTREGAREAGotFocus
TXTGBN.Text = "NA"
TXTRETBN.Text = "NA"
Dim rr As rdoResultset
Set RR1 = RCC.OpenResultset("SELECT DISTINCT INTRNM FROM NEWENTRY ORDER BY INTRNM")
Do
txtINTRNM.AddItem RR1!INTRNM
RR1.MoveNext
Loop Until RR1.EOF

Set RR1 = RCC.OpenResultset("SELECT DISTINCT DEPT FROM NEWENTRY ORDER BY DEPT")
Do
txtdept.AddItem RR1!DEPT
RR1.MoveNext
Loop Until RR1.EOF
'txttamtGotFocus
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
If frmacper.cbotype.Text = "MI" Then
Set rr = RCC.OpenResultset("select * from FINANCE where acno=" & frmacper.txtacno.Text)
'txttype.Text = "MI"
lblnew.Caption = "Doc 1"
lblmodel.Caption = "Doc 2"
lblchasis.Caption = "Doc 3"

txtacno.Text = rr("acno")
txthname.Text = rr("name")
txthaddr.Text = rr("addr")
TXTAREA.Text = rr("area")
TXTROOT.Text = rr("root")
photo.Text = rr("PHOTO")

TXTGNAME.Text = rr("GRNAME")
txtgaddr.Text = rr("GRADDR")

txtdate.Text = Format(rr("dat"), "dd-mmm-yyyy")
TXTACTAMT.Text = rr("amt")
TXTINT.Text = rr("int")
txtamt.Text = rr("BALANCE")
TXTNEW.Text = rr("DOC1")
TXTMODEL.Text = rr("model")
txtmake.Text = rr("make")
txtreg.Text = rr("reg")
TXTVEH.Text = rr("vehname")
txtbranch.Text = rr("branch")
txtins.Text = rr("vins")
txtpol.Text = rr("pol")
txtval.Value = Format(rr("val"), "dd-mmm-yyyy")
txtchasis.Text = rr("DOC3")
A = rr("photo")
txtphoto.Picture = LoadPicture(A)
Picture1.Picture = LoadPicture(A)
Picture2.Picture = LoadPicture(A)
Picture3.Picture = LoadPicture(A)
Else
Set rr = RCC.OpenResultset("select * from newentry where acno=" & frmacper.txtacno.Text & " AND TYPE='" & frmacper.cbotype.Text & "'")
lblnew.Caption = "New/Old"
lblmodel.Caption = "Model"
lblchasis.Caption = "Chasis"
txttotamt.Text = rr("MAMT")
TXTDC.Text = rr("Regcharge")
TXTROOT.Text = rr("hroot")

txttype.Text = rr("type")
txtacno.Text = rr("acno")
txtdate.Text = Format(rr("dat"), "dd-mmm-yyyy")
txtHpin = rr("hpin")
TXTACTAMT.Text = rr("actamt")
TXTINT.Text = rr("int")
TXTMONTH.Text = rr("month")
TXTLATE.Text = rr("late")
photo.Text = rr("PHOTO")
TXTMONCOL.Text = rr("moncol")
'txtphoto.Picture = LoadPicture(rr("picture"))
TXTNEW.Text = rr("new")
If TXTNEW.Text = "" Or TXTNEW.Text = "DOC" Then
Frame2.Visible = False
Else
Frame2.Visible = True
End If

TXTMODEL.Text = rr("model")
txtchasis.Text = rr("chasis")
txteng.Text = rr("eng")
txtmake.Text = rr("make")
txtreg.Text = rr("reg")
TXTVEH.Text = rr("veh")
txtpol.Text = rr("pol")
TXTAREA.Text = rr("harea")
txtval.Value = Format(rr("val"), "dd-mmm-yyyy")
txtins.Text = rr("ins")
txtamt.Text = rr("amt")
TXTNM.Text = rr("nmE")
txtbranch.Text = rr("branch")
txthname.Text = rr("hname")
TXTHSO.Text = rr("hso")
txthaddr.Text = rr("haddr")
txthtel.Text = rr("hph")
TXTGNAME.Text = rr("gname")
txtgso.Text = rr("gso")
txtgaddr.Text = rr("gaddr")
txtgpin.Text = rr("gpin")
txtgtel.Text = rr("gph")
TXTLE.Text = rr("LE")
TXTATMNO.Text = rr!ATMNO
TXTATMPIN.Text = rr!ATMPIN
TXTCL.Text = rr!cl
TXTBN.Text = rr!BN

TXTEXTDOC = rr!EXTDOC
TXTEXTRUR = rr!EXTRUR
TXTEXTNAM = rr!EXTNAM
TXTGATMNO = rr!GATMNO
TXTGATMPIN = rr!GATMPIN
TXTGCL = rr!GCL
TXTGBN.Text = rr!GBN
TXTRETBN.Text = rr!RETBN
TXTRETBNAC = rr!RETBNAC
TXTREGAREA = rr!REGAREA
TXTREGDT = Format(rr!REGDT, "dd-mmm-yyyy")
TXTCUSBNAC = rr!CUSBNAC
txtRETNM = rr!RETNM
TXTRETIFSC = rr!RETIFSC
TXTRECTYP = rr!RECTYP
TXTGRACNO = rr!GRACNO
txtINTRNM = rr!INTRNM
txtINTRMOB = rr!INTRMOB
txtaadh = rr!aadh
txtpan = rr!pan
txtGAADH = rr!gaadh
txtGPAN = rr!gpan
TXTSALDT = rr!SALdt
txtdept = rr!DEPT
txtpuramt = rr!puramt

Set RR1 = RCC.OpenResultset("SELECT nvl(sum(wd),0) as chq FROM iobsb where PAR LIKE '" & txttype.Text & "-" & txtacno.Text & "%' AND  wd>0 and dat='" & txtdate.Text & "'")
lblcash.Caption = Val(TXTACTAMT.Text) - RR1!CHQ
lblchq.Caption = RR1!CHQ

'A = rr("photo")
A = App.path & "\PHOTOS\" & Trim(frmacper.cbotype.Text) & "-" & Val(txtacno) & ".jpg"
txtphoto.Picture = LoadPicture(A)
txtGphoto.Picture = LoadPicture(App.path & "\PHOTOS\" & Trim(frmacper.cbotype.Text) & "-G-" & Val(txtacno) & ".jpg")
Picture1.Picture = LoadPicture(A)
Picture2.Picture = LoadPicture(A)
Picture3.Picture = LoadPicture(A)
    If txttype.Text = "DF" Then
    lblmonth.Caption = "Days :"
    lblmoncol.Caption = "Daily Payment :"
    Frame2.Visible = False
    ElseIf txttype.Text = "MF" Then
    ElseIf txttype.Text = "WF" Then
    lblmonth.Caption = "Weeks :"
    lblmoncol.Caption = "Weekly Payment :"
    End If
End If
Exit Sub
End Sub
Private Sub CMDCUS_Click()
Dim CMD As Command
Dim STR As String
Dim TMPIMG As RptImage
STR = "SELECT * FROM DAYBOOK"
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = STR
CMD.CommandType = adCmdText

Set REPCUSDET.DataSource = CMD.Execute
Set TMPIMG = REPCUSDET.Sections(2).Controls("Image1")
Set TMPIMG.Picture = LoadPicture(App.path & "\PHOTOS\" & Trim(txttype.Text) & Val(txtacno) & ".jpg")
REPCUSDET.Sections(2).Controls("lbltyp").Caption = txttype.Text
REPCUSDET.Sections(2).Controls("lblNO").Caption = txtacno.Text
REPCUSDET.Sections(2).Controls("lblamt").Caption = TXTACTAMT.Text
REPCUSDET.Sections(2).Controls("lbldat").Caption = Format(txtdate.Text, "DD-MMM-YY")
If txttype.Text = "DF" Then
REPCUSDET.Sections(2).Controls("lblcdat").Caption = Format(DateAdd("D", Val(TXTMONTH.Text), txtdate.Text), "DD-MMM-YY")
ElseIf txttype.Text = "MF" Then
REPCUSDET.Sections(2).Controls("lblcdat").Caption = Format(DateAdd("M", Val(TXTMONTH.Text), txtdate.Text), "DD-MMM-YY")
End If
REPCUSDET.Sections(2).Controls("lblnam").Caption = txthname.Text
REPCUSDET.Sections(2).Controls("lblso").Caption = TXTHSO.Text
REPCUSDET.Sections(2).Controls("lbladdr").Caption = txthaddr.Text
REPCUSDET.Sections(2).Controls("lblphno").Caption = txthtel.Text
REPCUSDET.Sections(2).Controls("lblPIN").Caption = txtHpin.Text
REPCUSDET.Sections(2).Controls("lblgnam").Caption = TXTGNAME.Text
REPCUSDET.Sections(2).Controls("lblgso").Caption = txtgso.Text
REPCUSDET.Sections(2).Controls("lblgaddr").Caption = txtgaddr.Text
REPCUSDET.Sections(2).Controls("lblgphno").Caption = txtgtel.Text
REPCUSDET.Sections(2).Controls("lblGPIN").Caption = txtgpin.Text
REPCUSDET.Sections(2).Controls("lblDM").Caption = lblmonth.Caption
REPCUSDET.Sections(2).Controls("lblDM1").Caption = TXTMONTH.Text

REPCUSDET.Show

End Sub

Private Sub cmddet_Click()
On Error GoTo err
Dim DOC As rdoResultset
Set DOC = RCC.OpenResultset("SELECT * FROM FINANCE WHERE ACNO=" & txtacno.Text)
FRMDOC1.PICDOC1.Picture = LoadPicture(DOC("DOC1"))
FRMDOC1.Show
Exit Sub
err:
If err.Number = 53 Then
MsgBox "File not found !!"
txtacno.SetFocus
End If

End Sub

Private Sub CMDedit_Click()
On Local Error Resume Next
Dim rr As rdoResultset
If frmacper.cbotype.Text = "MI" Then
Set rr = RCC.OpenResultset("UPDATE FINANCE SET DOC1='" & TXTNEW.Text & "' ,ROOT='" & TXTROOT.Text & "', DOC2='" & TXTMODEL.Text & "',DOC3='" & txtchasis.Text & "',NAME='" & txthname.Text & "',ADDR='" & txthaddr.Text & "',AREA='" & TXTAREA.Text & "',PHOTO='" & photo.Text & "',GRNAME='" & TXTGNAME.Text & "',GRADDR='" & txtgaddr.Text & "' WHERE ACNO=" & frmacper.txtacno.Text)
Else
If Trim(TXTEXTDOC) = "" Then TXTEXTDOC = 0
If Trim(TXTEXTRUR) = "" Then TXTEXTRUR = 0
If Trim(TXTEXTNAM) = "" Then TXTEXTNAM = 0
If Trim(TXTGATMNO) = "" Then TXTGATMNO = 0
If Trim(TXTGATMPIN) = "" Then TXTGATMPIN = 0
If Trim(TXTGCL) = "" Then TXTGCL = 0
If Trim(TXTRETBNAC) = "" Then TXTRETBNAC = 0
If Trim(txtINTRNM) = "" Then txtINTRNM = 0
Set rr = RCC.OpenResultset("update newentry set" _
& " hname='" & txthname.Text & "',NME='" & TXTNM.Text & "', HROOT='" & TXTROOT.Text & "',photo='" & photo.Text & "',hso='" & TXTHSO.Text & "',haddr='" & txthaddr.Text & "',hph='" & txthtel.Text & "',hpin='" & txtHpin.Text & "',gname='" & TXTGNAME.Text & "',gso='" & txtgso.Text & "',harea='" & TXTAREA.Text & "',gaddr='" & txtgaddr.Text & "',gpin='" & txtgpin.Text & "',gph='" & txtgtel.Text & "',new='" & TXTNEW.Text & "',model='" & TXTMODEL.Text & "',chasis='" & txtchasis.Text & "',eng='" & txteng.Text & "',make='" & txtmake.Text & "',reg='" & txtreg.Text & "',veh='" & TXTVEH.Text & "',pol='" & txtpol.Text & "',val='" & txtval.Value & "',ins='" & txtins.Text & "',amt=" & txtamt.Text & ",branch='" & txtbranch.Text & "',VALD='" & txtval.Value & "',LE='" & Trim(fmlogin.txtUser.Text) & "',ATMNO='" & _
 TXTATMNO.Text & "',ATMPIN='" & Trim(TXTATMPIN.Text) & "',CL=" & Val(TXTCL.Text) & ",BN='" & TXTBN.Text & "',EXTDOC='" & Trim(TXTEXTDOC) & "',EXTRUR='" & Trim(TXTEXTRUR) & "',EXTNAM='" & Trim(TXTEXTNAM) & "',GATMNO='" & Trim(TXTGATMNO) & "',GATMPIN=" & Val(TXTGATMPIN) & ",GCL=" & Val(TXTGCL) & ",GBN='" & Trim(TXTGBN) & "',RETBN='" & Trim(TXTRETBN) & "',RETBNAC='" & Trim(TXTRETBNAC) & "',REGAREA='" & Trim(TXTREGAREA) & "',REGDT='" & TXTREGDT.Value & "',CUSBNAC='" & TXTCUSBNAC & "', RETNM='" & txtRETNM & "', RETIFSC='" & TXTRETIFSC & "', RECTYP='" & TXTRECTYP & "', GRACNO ='" & TXTGRACNO & "', INTRNM='" & txtINTRNM & "', INTRMOB='" & txtINTRMOB & "',aadh='" & txtaadh & "',pan='" & txtpan & "',gaadh='" & txtGAADH & "',gpan='" & txtGPAN & "',SALDT=" & Val(TXTSALDT) & ",DEPT='" & Trim(txtdept) & "',PURAMT=" & Val(txtpuramt) & " where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text))
End If
MsgBox "Modification Over !!", vbOKOnly, "KAT"
Call Form_Load

End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub CMDGPHO_Click()
MODCG = "G"
Set frmPictureMod.mypicture = Picture1
Set Picture1.Picture = Picture2.Picture
frmPictureMod.Show vbModal
'FrmPicDS.LBLCG = "GUARANTOR"
'FrmPicDS.Caption = txttype & "-G-" & Val(txtacno)
'FrmPicDS.Show vbModal
End Sub

Private Sub cmdpho_Click()
'
MODCG = "C"
Set frmPictureMod.mypicture = Picture1
Set Picture1.Picture = Picture2.Picture
frmPictureMod.Show vbModal
'
'FrmPicDS.LBLCG = "CUSTOMER"
'FrmPicDS.Caption = txttype & "-" & Val(txtacno)
'FrmPicDS.Show vbModal

End Sub

Private Sub CMDPIN_Click()

If fmlogin.txtUser = "DRS" Then TXTATMPIN.Visible = True: Exit Sub
Dim PAS
PAS = InputBox("PLEASE ENTER PASSWORD !!", "PASSWORD")
If PAS = "ATMKEY" Then TXTATMPIN.Visible = True

End Sub

Private Sub txttamtGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset
'TXTTAMT.Tag = TXTTAMT
'TXTTAMT.CLEAR
'If TXTNEW.Text = "DOC" Then
Set rr = RCC.OpenResultset("select  distinct TAILORAMT from newentry  order by TAILORAMT")
Do
txttamt.AddItem rr!TAILORAMT
rr.MoveNext
Loop Until rr.EOF
'TXTTAMT = TXTTAMT.Tag
'End If
'lbltamt.Visible = True
'txttamt.BorderStyle = 1

End Sub
Private Sub TXTREGAREAGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select  distinct REGAREA from newentry  order by REGAREA")
TXTREGAREA.CLEAR
Do
TXTREGAREA.AddItem rr!REGAREA
rr.MoveNext
Loop Until rr.EOF

'txteng.BorderStyle = 0
'lblmake.Visible = True
'End If

End Sub


Private Sub PHOTO_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
CD1.ShowOpen
photo.Text = CD1.Filename
End If
End Sub

Private Sub TXTATMNO_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If


End Sub

Private Sub TXTATMPIN_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If


End Sub
Private Sub TXTCL_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If


End Sub


Private Sub txtchasis_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
CD1.ShowOpen
txtchasis.Text = CD1.Filename
End If
End Sub

Private Sub TXTGATMNO_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If


End Sub

Private Sub TXTGATMPIN_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If


End Sub
Private Sub TXTGCL_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If


End Sub

Private Sub txtINTRNM_LostFocus()
If Trim(txtINTRNM) = "" Then Exit Sub
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from newentry where INTRNM='" & Trim(txtINTRNM) & "' order by INTRNM")
txtINTRMOB.Text = rr("INTRMOB")
End Sub
Private Sub txtmake_GotFocus()
On Error Resume Next
Dim rr As rdoResultset, A
A = txtmake.Text
'If txteng.Text = " " Then
'txteng.SetFocus
'Else

txtmake.CLEAR
If TXTNEW.Text = "DOC" Then
txtmake.AddItem "ATM"
txtmake.AddItem "REG"
txtmake.AddItem "UNREG"
txtmake.AddItem "BOND"
Else
Set rr = RCC.OpenResultset("select  distinct make from newentry WHERE NEW<>'OLD' order by make")
End If
Do
txtmake.AddItem rr("make")
rr.MoveNext
Loop Until rr.EOF
txtmake.Text = A

'txteng.BorderStyle = 0
'lblmake.Visible = True
'End If

End Sub

Private Sub txtmake_LostFocus()
Dim A
A = txtins.Text
txtins.CLEAR
txtins.AddItem "ALLIANZ"
txtins.AddItem "NATIONAL"
txtins.AddItem "NEW INDIA ASSURANCE"
txtins.AddItem "ORIENTAL"
txtins.AddItem "UNITED"

If txtmake.Text = "" Then
txtmake.Text = 0
Exit Sub
ElseIf txtmake.Text = "REG" Or txtmake.Text = "UNREG" Then
txtins.CLEAR
txtins.AddItem "HOUSE"
txtins.AddItem "LAND"
ElseIf txtmake.Text = "ATM" Then
txtins.CLEAR
txtins.AddItem "CHQ"
txtins.AddItem "BOND"
ElseIf txtmake.Text = "BOND" Then
txtins.CLEAR
txtins.AddItem "CHQ"
txtins.AddItem "ON DEMAND"
End If
txtins.Text = A

End Sub

Private Sub txtmodel_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
CD1.ShowOpen
TXTMODEL.Text = CD1.Filename
End If

End Sub

Private Sub txtnew_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
CD1.ShowOpen
TXTNEW.Text = CD1.Filename
End If

End Sub



Private Sub txtnew_LostFocus()
If txttype.Text = "DF" Then Exit Sub
If TXTNEW.Text = "" Or TXTNEW.Text = "DOC" Then
Frame2.Visible = False
Else
Frame2.Visible = True
End If

End Sub

Private Sub TXTNM_GotFocus()
On Error Resume Next

Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select DISTINCT NME  from NEWENTRY  order by NME")
TXTNM.CLEAR
Do
TXTNM.AddItem rr("NME")
rr.MoveNext
Loop Until rr.EOF
End Sub

Private Sub TXTRETBNAC_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTSALDT_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If
End Sub


