VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FRMDF 
   BackColor       =   &H00C0FFFF&
   Caption         =   "DAILY FINANCE"
   ClientHeight    =   10950
   ClientLeft      =   75
   ClientTop       =   360
   ClientWidth     =   15090
   LinkTopic       =   "Form1"
   ScaleHeight     =   10950
   ScaleWidth      =   15090
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.ComboBox txtmake 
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
      ItemData        =   "FRMDF.frx":0000
      Left            =   13200
      List            =   "FRMDF.frx":0002
      TabIndex        =   24
      Top             =   1920
      Width           =   1695
   End
   Begin VB.ComboBox txtnew 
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
      ItemData        =   "FRMDF.frx":0004
      Left            =   9960
      List            =   "FRMDF.frx":0011
      TabIndex        =   23
      Top             =   1920
      Width           =   1575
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
      ItemData        =   "FRMDF.frx":0024
      Left            =   12000
      List            =   "FRMDF.frx":00C7
      Style           =   2  'Dropdown List
      TabIndex        =   36
      Top             =   6840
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
      Left            =   10440
      MaxLength       =   25
      TabIndex        =   33
      Top             =   5880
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
      Left            =   10440
      MaxLength       =   6
      TabIndex        =   34
      Top             =   6360
      Width           =   2775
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
      Left            =   10440
      TabIndex        =   35
      Top             =   6840
      Width           =   735
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   615
      Left            =   1680
      TabIndex        =   128
      Top             =   120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.PictureBox Picture3 
      Height          =   2055
      Left            =   15120
      ScaleHeight     =   1995
      ScaleWidth      =   1515
      TabIndex        =   126
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
      Begin VB.PictureBox Picture1 
         AutoRedraw      =   -1  'True
         Height          =   5535
         Left            =   -1920
         ScaleHeight     =   5475
         ScaleWidth      =   6075
         TabIndex        =   127
         Top             =   -720
         Width           =   6135
      End
   End
   Begin VB.FileListBox File1 
      Height          =   2625
      Left            =   12000
      TabIndex        =   125
      Top             =   10320
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0FFFF&
      Height          =   2055
      Left            =   8760
      TabIndex        =   119
      Top             =   7440
      Width           =   6015
      Begin VB.TextBox txtcash 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   960
         TabIndex        =   41
         Top             =   1560
         Width           =   1575
      End
      Begin VB.TextBox TXTCHAMT 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   3480
         Locked          =   -1  'True
         TabIndex        =   42
         Top             =   1560
         Width           =   2295
      End
      Begin VB.TextBox TXTCHNO 
         BackColor       =   &H00E0E0E0&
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
         Height          =   540
         Left            =   3480
         TabIndex        =   40
         Top             =   840
         Width           =   2295
      End
      Begin VB.ComboBox TXTCHBANK 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Height          =   390
         ItemData        =   "FRMDF.frx":01DC
         Left            =   3480
         List            =   "FRMDF.frx":01F5
         Style           =   2  'Dropdown List
         TabIndex        =   38
         Top             =   240
         Width           =   2295
      End
      Begin VB.ComboBox TXTCHTYPE 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   435
         ItemData        =   "FRMDF.frx":021A
         Left            =   960
         List            =   "FRMDF.frx":0224
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   240
         Width           =   1575
      End
      Begin MSMask.MaskEdBox TXTCHDT 
         Height          =   495
         Left            =   960
         TabIndex        =   39
         Top             =   840
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   873
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   12582912
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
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
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cash"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   480
         TabIndex        =   134
         Top             =   1560
         Width           =   450
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Chq"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   3000
         TabIndex        =   133
         Top             =   1560
         Width           =   375
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bank :"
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
         Left            =   2640
         TabIndex        =   124
         Top             =   240
         Width           =   675
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CH DT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   120
         TabIndex        =   123
         Top             =   840
         Width           =   750
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CH NO :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   2640
         TabIndex        =   122
         Top             =   840
         Width           =   780
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Type :"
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
         TabIndex        =   121
         Top             =   240
         Width           =   645
      End
   End
   Begin VB.ComboBox TXTTYPE 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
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
      Height          =   450
      ItemData        =   "FRMDF.frx":0232
      Left            =   1320
      List            =   "FRMDF.frx":0239
      Locked          =   -1  'True
      Style           =   1  'Simple Combo
      TabIndex        =   0
      Text            =   "DF"
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox TXTDF 
      Height          =   375
      Left            =   360
      Locked          =   -1  'True
      TabIndex        =   116
      Top             =   120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox TXTTAMT 
      Height          =   375
      Left            =   3000
      TabIndex        =   114
      Text            =   "0"
      Top             =   7920
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00C0FFFF&
      Height          =   1095
      Left            =   8760
      TabIndex        =   112
      Top             =   9720
      Width           =   6375
      Begin VB.CommandButton CMDDELETE 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Delete"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   4440
         MaskColor       =   &H00C000C0&
         Style           =   1  'Graphical
         TabIndex        =   45
         Top             =   240
         Width           =   1575
      End
      Begin VB.CommandButton cmdexit 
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
         Height          =   615
         Left            =   2520
         MaskColor       =   &H00C000C0&
         Style           =   1  'Graphical
         TabIndex        =   44
         Top             =   240
         UseMaskColor    =   -1  'True
         Width           =   1695
      End
      Begin VB.CommandButton cmdok 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Save "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   480
         MaskColor       =   &H00C000C0&
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0FFFF&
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
      ForeColor       =   &H00000000&
      Height          =   9135
      Left            =   240
      TabIndex        =   73
      Top             =   1680
      Width           =   8295
      Begin VB.ComboBox txtaadh0 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   510
         Left            =   1200
         TabIndex        =   6
         Top             =   240
         Visible         =   0   'False
         Width           =   6135
      End
      Begin MSDataListLib.DataCombo txtAadh 
         Height          =   510
         Left            =   1560
         TabIndex        =   5
         Top             =   600
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   900
         _Version        =   393216
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.ComboBox txtGAADHA 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Height          =   510
         Left            =   3000
         TabIndex        =   17
         Top             =   6960
         Visible         =   0   'False
         Width           =   5655
      End
      Begin VB.TextBox txtGphoto 
         BackColor       =   &H00E0E0E0&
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
         Height          =   480
         Left            =   6000
         Locked          =   -1  'True
         TabIndex        =   137
         Top             =   5400
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.ComboBox TXTHNAME 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Height          =   510
         Left            =   1560
         TabIndex        =   7
         Top             =   1200
         Width           =   6135
      End
      Begin VB.CommandButton cmdpho 
         Caption         =   "Photo"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   6240
         TabIndex        =   13
         Top             =   4200
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.TextBox txtHpin 
         BackColor       =   &H00E0E0E0&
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
         Height          =   450
         Left            =   6240
         TabIndex        =   15
         Top             =   4800
         Width           =   1455
      End
      Begin VB.ComboBox TXTGNAME 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Height          =   510
         Left            =   1560
         TabIndex        =   18
         Top             =   6480
         Width           =   5655
      End
      Begin VB.ComboBox txtroot 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   510
         ItemData        =   "FRMDF.frx":0241
         Left            =   1560
         List            =   "FRMDF.frx":0243
         TabIndex        =   10
         Top             =   3000
         Width           =   6135
      End
      Begin VB.ComboBox TXTAREA 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         Height          =   510
         Left            =   1560
         TabIndex        =   11
         Top             =   3600
         Width           =   6135
      End
      Begin VB.TextBox txthso 
         BackColor       =   &H00E0E0E0&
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
         Height          =   480
         Left            =   1560
         TabIndex        =   8
         Text            =   " "
         Top             =   1800
         Width           =   6135
      End
      Begin VB.TextBox txthaddr 
         BackColor       =   &H00E0E0E0&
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
         Height          =   480
         Left            =   1560
         MultiLine       =   -1  'True
         TabIndex        =   9
         Text            =   "FRMDF.frx":0245
         Top             =   2400
         Width           =   6135
      End
      Begin VB.TextBox txthtel 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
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
         Height          =   450
         Left            =   1560
         TabIndex        =   14
         Text            =   " "
         Top             =   4800
         Width           =   3975
      End
      Begin VB.TextBox txtgaddr 
         BackColor       =   &H00E0E0E0&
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
         Height          =   495
         Left            =   1560
         MultiLine       =   -1  'True
         TabIndex        =   20
         Top             =   7680
         Width           =   5655
      End
      Begin VB.TextBox txtgtel 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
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
         Height          =   495
         Left            =   1560
         TabIndex        =   21
         Top             =   8280
         Width           =   3855
      End
      Begin VB.TextBox txtgso 
         BackColor       =   &H00E0E0E0&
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
         Height          =   480
         Left            =   1560
         TabIndex        =   19
         Top             =   7080
         Width           =   5655
      End
      Begin VB.TextBox txtphoto 
         BackColor       =   &H00E0E0E0&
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
         Height          =   480
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   4200
         Visible         =   0   'False
         Width           =   4575
      End
      Begin MSMask.MaskEdBox txtgpin 
         Height          =   495
         Left            =   6240
         TabIndex        =   22
         Top             =   8280
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   873
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   12582912
         PromptInclude   =   0   'False
         MaxLength       =   6
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "######"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo txtGAadh 
         Height          =   510
         Left            =   1560
         TabIndex        =   16
         Top             =   5880
         Width           =   5655
         _ExtentX        =   9975
         _ExtentY        =   900
         _Version        =   393216
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Aadhaar :"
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
         Left            =   360
         TabIndex        =   139
         Top             =   5880
         Width           =   1050
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Aadhaar :"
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
         TabIndex        =   138
         Top             =   600
         Width           =   1050
      End
      Begin VB.Label lblarea 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area :"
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
         TabIndex        =   95
         Top             =   3600
         Width           =   630
      End
      Begin VB.Label lblhname 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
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
         TabIndex        =   87
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label lblhaddr 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Address :"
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
         TabIndex        =   86
         Top             =   2280
         Width           =   990
      End
      Begin VB.Label lblhso 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S/o :"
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
         TabIndex        =   85
         Top             =   1800
         Width           =   435
      End
      Begin VB.Label lblhpin 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pin :"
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
         Left            =   5640
         TabIndex        =   84
         Top             =   4800
         Width           =   480
      End
      Begin VB.Label lblhtel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tel :"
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
         TabIndex        =   83
         Top             =   4800
         Width           =   450
      End
      Begin VB.Label lblgname 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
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
         TabIndex        =   82
         Top             =   6480
         Width           =   735
      End
      Begin VB.Label lblgaddr 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Address :"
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
         Left            =   360
         TabIndex        =   81
         Top             =   7680
         Width           =   990
      End
      Begin VB.Label lblgso 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S/o :"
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
         Left            =   840
         TabIndex        =   80
         Top             =   7080
         Width           =   435
      End
      Begin VB.Label lblgpin 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pin :"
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
         Left            =   5520
         TabIndex        =   79
         Top             =   8280
         Width           =   480
      End
      Begin VB.Label lblgtel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tel :"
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
         Left            =   840
         TabIndex        =   78
         Top             =   8400
         Width           =   450
      End
      Begin VB.Label lblghed 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Guarantor Details"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   360
         Left            =   3000
         TabIndex        =   77
         Top             =   5280
         Width           =   2940
      End
      Begin VB.Label lblhhed 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Hirer Details"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   480
         Left            =   3480
         TabIndex        =   76
         Top             =   120
         Width           =   2100
      End
      Begin VB.Label lblroot 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Route :"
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
         Left            =   360
         TabIndex        =   75
         Top             =   3000
         Width           =   735
      End
      Begin VB.Label Lblphoto 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Photo :"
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
         Left            =   360
         TabIndex        =   74
         Top             =   4200
         Visible         =   0   'False
         Width           =   720
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00C0FFFF&
      Height          =   2655
      Left            =   8760
      TabIndex        =   57
      Top             =   2760
      Width           =   6015
      Begin VB.TextBox TXTMONCOL 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   525
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   29
         Top             =   1440
         Width           =   1335
      End
      Begin VB.TextBox TXTDOCCHARGE 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   525
         Left            =   4440
         TabIndex        =   30
         Top             =   1440
         Width           =   1335
      End
      Begin VB.TextBox txtnetint 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   510
         Left            =   4440
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   2040
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox txtmamt 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   480
         Left            =   1440
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   2040
         Width           =   1335
      End
      Begin MSMask.MaskEdBox TXTLATE 
         Height          =   450
         Left            =   4440
         TabIndex        =   28
         Top             =   840
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   794
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
         MaxLength       =   4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#.##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtmonth 
         Height          =   450
         Left            =   1440
         TabIndex        =   27
         Top             =   840
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   794
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
         PromptInclude   =   0   'False
         MaxLength       =   4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtint 
         Height          =   450
         Left            =   4440
         TabIndex        =   26
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   794
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
         PromptInclude   =   0   'False
         MaxLength       =   6
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "######"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtactamt 
         Height          =   450
         Left            =   1440
         TabIndex        =   25
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   794
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
         PromptInclude   =   0   'False
         MaxLength       =   7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#######"
         PromptChar      =   "_"
      End
      Begin VB.Label lblnetint 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Net Int :"
         Enabled         =   0   'False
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
         Left            =   3480
         TabIndex        =   120
         Top             =   2040
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label lblmamt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "M. Amt :"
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
         TabIndex        =   118
         Top             =   2040
         Width           =   975
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Interest :"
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
         TabIndex        =   117
         Top             =   240
         Width           =   930
      End
      Begin VB.Label lblregcharge 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Doc. Charges :"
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
         Left            =   2880
         TabIndex        =   92
         Top             =   1440
         Width           =   1515
      End
      Begin VB.Label lblactamt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Loan Amt :"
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
         Left            =   240
         TabIndex        =   61
         Top             =   240
         Width           =   1155
      End
      Begin VB.Label lblmonth 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Days :"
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
         TabIndex        =   60
         Top             =   840
         Width           =   660
      End
      Begin VB.Label lbllate 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Late Pay Int :"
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
         Left            =   3000
         TabIndex        =   59
         Top             =   840
         Width           =   1380
      End
      Begin VB.Label lblmoncol 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Daily :"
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
         TabIndex        =   58
         Top             =   1440
         Width           =   705
      End
   End
   Begin VB.TextBox TXTTIME 
      Height          =   495
      Left            =   4320
      TabIndex        =   111
      Text            =   "Text1"
      Top             =   4800
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox TXTBILLNO 
      Alignment       =   2  'Center
      BackColor       =   &H00E0E0E0&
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
      Height          =   495
      Left            =   13200
      TabIndex        =   4
      Text            =   " "
      Top             =   840
      Width           =   1335
   End
   Begin VB.TextBox TXTLNO 
      Alignment       =   2  'Center
      BackColor       =   &H00E0E0E0&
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
      Height          =   495
      Left            =   9720
      TabIndex        =   3
      Text            =   " "
      Top             =   840
      Width           =   1815
   End
   Begin VB.TextBox BILLDOC 
      Height          =   495
      Left            =   2760
      TabIndex        =   109
      Text            =   "Text8"
      Top             =   4200
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text10 
      Height          =   495
      Left            =   3240
      TabIndex        =   108
      Text            =   "Text1"
      Top             =   4080
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   3000
      TabIndex        =   107
      Text            =   "Text2"
      Top             =   4200
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text3 
      Height          =   495
      Left            =   2760
      TabIndex        =   106
      Text            =   "Text3"
      Top             =   3960
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text4 
      Height          =   495
      Left            =   2400
      TabIndex        =   105
      Text            =   "Text4"
      Top             =   4560
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text5 
      Height          =   495
      Left            =   3000
      TabIndex        =   104
      Text            =   "Text5"
      Top             =   3720
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text6 
      Height          =   495
      Left            =   2400
      TabIndex        =   103
      Text            =   "Text6"
      Top             =   3960
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text7 
      Height          =   495
      Left            =   3000
      TabIndex        =   102
      Text            =   "Text7"
      Top             =   3960
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text8 
      Height          =   495
      Left            =   3000
      TabIndex        =   101
      Text            =   "Text8"
      Top             =   3600
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text9 
      Height          =   495
      Left            =   2880
      TabIndex        =   100
      Text            =   "Text9"
      Top             =   3720
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   2640
      MultiLine       =   -1  'True
      TabIndex        =   99
      Top             =   3840
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox pwords 
      Height          =   495
      Left            =   2760
      TabIndex        =   98
      Text            =   "Text1"
      Top             =   3960
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox mamtval 
      Height          =   285
      Left            =   2520
      TabIndex        =   94
      Text            =   "Text1"
      Top             =   3840
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.TextBox words 
      Height          =   375
      Left            =   17880
      TabIndex        =   93
      Text            =   "Text1"
      Top             =   3120
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.TextBox txtacno 
      Alignment       =   2  'Center
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C000C0&
      Height          =   525
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   840
      Width           =   1455
   End
   Begin MSComDlg.CommonDialog CD1 
      Left            =   1320
      Top             =   3120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame f2 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Vehicle Details"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C000C0&
      Height          =   7575
      Left            =   17880
      TabIndex        =   62
      Top             =   960
      Visible         =   0   'False
      Width           =   4575
      Begin VB.TextBox TXTVAL 
         Height          =   375
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   115
         Text            =   "01-JAN-70"
         Top             =   4080
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.TextBox txttailor 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00C00000&
         Height          =   375
         Left            =   1560
         TabIndex        =   56
         Text            =   "0"
         Top             =   6600
         Width           =   2775
      End
      Begin VB.ComboBox txtins 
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
         ForeColor       =   &H00C00000&
         Height          =   360
         ItemData        =   "FRMDF.frx":0247
         Left            =   1560
         List            =   "FRMDF.frx":025A
         TabIndex        =   52
         Text            =   "0"
         Top             =   4560
         Width           =   2775
      End
      Begin VB.ComboBox txtveh 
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
         ForeColor       =   &H00C00000&
         Height          =   360
         ItemData        =   "FRMDF.frx":0298
         Left            =   1560
         List            =   "FRMDF.frx":02A2
         TabIndex        =   50
         Text            =   "0"
         Top             =   3120
         Width           =   2775
      End
      Begin VB.ComboBox txtbranch 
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
         ForeColor       =   &H00C00000&
         Height          =   360
         ItemData        =   "FRMDF.frx":02AE
         Left            =   1560
         List            =   "FRMDF.frx":02B0
         TabIndex        =   54
         Text            =   "0"
         Top             =   5520
         Width           =   2775
      End
      Begin VB.TextBox txtpuramt 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00C00000&
         Height          =   375
         Left            =   1560
         TabIndex        =   55
         Text            =   "0"
         Top             =   6000
         Width           =   2775
      End
      Begin VB.TextBox txteng 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00C00000&
         Height          =   375
         Left            =   1560
         TabIndex        =   48
         Text            =   " 0"
         Top             =   1680
         Width           =   2775
      End
      Begin VB.TextBox txtchasis 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00C00000&
         Height          =   375
         Left            =   1560
         TabIndex        =   47
         Text            =   "0"
         Top             =   1200
         Width           =   2775
      End
      Begin VB.TextBox txtreg 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00C00000&
         Height          =   375
         Left            =   1560
         TabIndex        =   49
         Text            =   "0"
         Top             =   2640
         Width           =   2775
      End
      Begin VB.TextBox txtpol 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00C00000&
         Height          =   375
         Left            =   1560
         TabIndex        =   51
         Text            =   "0"
         Top             =   3600
         Width           =   2775
      End
      Begin VB.TextBox txtamt 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00C00000&
         Height          =   375
         Left            =   1560
         TabIndex        =   53
         Text            =   "0"
         Top             =   5040
         Width           =   2775
      End
      Begin MSMask.MaskEdBox txtmodel 
         Height          =   375
         Left            =   1560
         TabIndex        =   46
         Top             =   720
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   12582912
         PromptInclude   =   0   'False
         MaxLength       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "0"
         PromptChar      =   "_"
      End
      Begin VB.Label lbltno 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tailor No"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   240
         TabIndex        =   113
         Top             =   6600
         Width           =   960
      End
      Begin VB.Label lblpuramt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pur. Amount "
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   120
         TabIndex        =   110
         Top             =   6000
         Width           =   1305
      End
      Begin VB.Label lblpol 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Policy No"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   360
         TabIndex        =   72
         Top             =   3600
         Width           =   960
      End
      Begin VB.Label lblveh 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ins. Name"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   240
         TabIndex        =   71
         Top             =   3120
         Width           =   1035
      End
      Begin VB.Label lblreg 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Reg. No"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   240
         TabIndex        =   70
         Top             =   2640
         Width           =   840
      End
      Begin VB.Label lbleng 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Engine No"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   360
         TabIndex        =   69
         Top             =   1680
         Width           =   1050
      End
      Begin VB.Label lblchasis 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Chasis No "
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   360
         TabIndex        =   68
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label lblmodel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Model"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   720
         TabIndex        =   67
         Top             =   720
         Width           =   660
      End
      Begin VB.Label lblbranch 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Branch"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   480
         TabIndex        =   66
         Top             =   5520
         Width           =   720
      End
      Begin VB.Label lblamt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ins .Amt "
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   360
         TabIndex        =   65
         Top             =   5040
         Width           =   915
      End
      Begin VB.Label lblins 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Insurance"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   360
         TabIndex        =   64
         Top             =   4560
         Width           =   990
      End
      Begin VB.Label lblval 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valied Up to"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   285
         Left            =   120
         TabIndex        =   63
         Top             =   4080
         Width           =   1245
      End
   End
   Begin MSMask.MaskEdBox TXTDATE 
      Height          =   495
      Left            =   6360
      TabIndex        =   2
      Top             =   840
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   873
      _Version        =   393216
      BackColor       =   14737632
      ForeColor       =   12582912
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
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
   Begin VB.Label lblnew 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "New or Old"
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
      Left            =   8640
      TabIndex        =   136
      Top             =   1920
      Width           =   1140
   End
   Begin VB.Label lblmake 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Make / Color"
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
      Left            =   11640
      TabIndex        =   135
      Top             =   1920
      Width           =   1350
   End
   Begin VB.Label Label14 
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
      Left            =   11280
      TabIndex        =   132
      Top             =   6840
      Width           =   675
   End
   Begin VB.Label Label13 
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
      Left            =   9240
      TabIndex        =   131
      Top             =   5880
      Width           =   1050
   End
   Begin VB.Label Label12 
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
      Left            =   9240
      TabIndex        =   130
      Top             =   6360
      Width           =   1065
   End
   Begin VB.Label Label11 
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
      Left            =   9240
      TabIndex        =   129
      Top             =   6840
      Width           =   1065
   End
   Begin VB.Image Picture2 
      Height          =   2415
      Left            =   8400
      Stretch         =   -1  'True
      Top             =   3840
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00404040&
      BorderWidth     =   2
      X1              =   -120
      X2              =   18120
      Y1              =   1560
      Y2              =   1560
   End
   Begin VB.Label LBLACCS 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ACCS :"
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
      Left            =   11880
      TabIndex        =   97
      Top             =   840
      Width           =   1035
   End
   Begin VB.Label LBLLSO 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "L.S.O :"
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
      Left            =   8640
      TabIndex        =   96
      Top             =   840
      Width           =   960
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "New Customer Details - Daily Finance"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   3840
      TabIndex        =   91
      Top             =   0
      Width           =   5865
   End
   Begin VB.Label Label3 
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
      Left            =   5640
      TabIndex        =   90
      Top             =   840
      Width           =   645
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A/C No :"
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
      Left            =   3000
      TabIndex        =   89
      Top             =   840
      Width           =   945
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Type :"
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
      TabIndex        =   88
      Top             =   840
      Width           =   690
   End
End
Attribute VB_Name = "FRMDF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ww, BNKAC, BNKTYP
Dim DELNO
Dim CMD As New Command


'Public rr As rdoResultset


Private Sub cmdDelete_Click()
Dim A As rdoResultset
Dim b As rdoResultset
Dim C As rdoResultset
Dim D As rdoResultset
Dim e As rdoResultset
Dim f As rdoResultset
Dim rr As rdoResultset
Dim i, J, k
Dim PAS
Call CLR
PAS = InputBox("ENTER PASSWORD ?", "PASSWORD")
If PAS = "DFKEY" Then
i = InputBox("Please enter account number :", "Delete")

J = InputBox("Please enter type (DF) :", "Delete")
J = UCase(J)


k = MsgBox("Are you sure !You want to Delete acount no  " & J & " -" & i, vbOKCancel)
If k = vbOK Then
Set A = RCC.OpenResultset("DELETE FROM NEWENTRY WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set b = RCC.OpenResultset("DELETE FROM INTEREST WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set C = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE ACNO=" & i & " AND TYPE='" & J & "'")
'Set D = RCC.OPENResultset("DELETE FROM DUEB WHERE ACNO=" & i & " AND TYPE='" & J & "'")
'Set e = RCC.OPENResultset("DELETE FROM DUET WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set rr = RCC.OpenResultset("DELETE FROM DUEMASTER WHERE ACNO=" & i & " AND DUETYP='DF' ")
Set rr = RCC.OpenResultset("DELETE FROM DUEBYREC WHERE ACNO=" & i & " AND TYPE='DUEBY' AND DUETYP='DF' ")
Set rr = RCC.OpenResultset("DELETE FROM DUETOREC WHERE ACNO=" & i & " AND TYPE='DUETO' AND DUETYP='DF' ")
Set rr = RCC.OpenResultset("DELETE FROM atmsts where acno=" & Val(i) & " and TYPE='" & J & "'")
Set rr = RCC.OpenResultset("DELETE FROM PBSTS where acno=" & Val(i) & " and TYPE='" & J & "'")


Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND ACHEAD='DUEBY A/C' AND TYPE='DF' ")
Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND ACHEAD='INT PAID A/C' AND TYPE='DF'  AND BOOKMARK='INT PAID'")

Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND ACHEAD='DUETO A/C' AND TYPE='DF' ")
Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND ACHEAD='MISS INCOME A/C' AND TYPE='DF'  AND BOOKMARK='DUETO INT'")

MsgBox "Records deleted !!!"
txttype.SetFocus
DELNO = Val(i)
Else
Call CLR
DELNO = 0
CMDDELETE.Enabled = False
End If
Else
MsgBox "WRONG PASSWORD !!", vbOKOnly
CMDDELETE.Enabled = False
End If

End Sub

Private Sub cmddue_Click()
On Error GoTo err

Dim rr As rdoResultset
Dim MA
Dim TP As rdoResultset
'de.cn.Close
Me.MousePointer = 11
Set rr = RCC.OpenResultset("SELECT MAX(ACNO) AS AC FROM NEWENTRY where type='" & txttype.Text & "'")
Set TP = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & rr("AC") & " AND TYPE='" & txttype.Text & "'")

'frmduedet.txtacno.Text = RR("AC")
'frmduedet.TXTTYPE.Text = tp("TYPE")
''frmduedet.txtlno.SetFocus

'frmduedet.Show
Me.MousePointer = 1
Exit Sub
err:
If err.Number = 40009 Then
MsgBox "Please select type"
txttype.SetFocus
Else
MsgBox err.Description
'cmddue.SetFocus
End If


End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub BILLPRN()
BILLAMT = Val(TXTDOCCHARGE.Text) + Val(TXTINT.Text)
BILLNAME = txthname.Text
BILLPAR = "Int : " + Trim(TXTINT.Text) + " & Doc : " + Trim(TXTDOCCHARGE.Text)
BILLACNO = txtacno.Text
BILLTYPE = "DF NEW"
BILLADDR = TXTAREA.Text

BILLDATE = txtdate.Text
Call VOUBILL.PRNBILL
End Sub

Private Sub PRN()
VOUAMOUNT = Val(txtmamt.Text)
VOUNAME = txthname.Text
VOUPAR = "DF NEW ACCOUNT"
VOUACNO = txtacno.Text
VOUTYPE = "DF"
VOUADDR = TXTAREA.Text

VOUDATE = txtdate.Text
Call VOUBILL.PRN
End Sub

Private Sub cmdok_Click()
On Error GoTo err
If Val(TXTACTAMT.Text) = 0 Or Val(TXTINT.Text) = 0 Or Val(TXTMONTH.Text) = 0 Or Val(TXTMONCOL.Text) = 0 Or TXTCHTYPE.Text = "" Then Exit Sub

If Val(txtAadh) = 0 Or Val(txtGAadh) = 0 Or Trim(txtAadh) = 0 Or Trim(txtGAadh) = 0 Or Trim(txtAadh) = "" Or Trim(txtGAadh) = "" Or Trim(txtGAadh) = 0 Or Left(Trim(txtAadh), 1) = 0 Or Left(Trim(txtGAadh), 1) = 0 Then MsgBox "CHECK PARTY/GUARONTOR AADHAAR NUMBER": Exit Sub

Dim UPD22 As rdoResultset
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim i, J, k, l, M, N, O
Dim D As Date
Dim P, r
Dim X, Y, Z, A, b, C, e, f, g
Dim upd As rdoResultset
Dim max As rdoResultset
Dim max1 As rdoResultset
Dim years As rdoResultset
Dim DS As rdoResultset
D = txtdate.Text
Dim SL
Dim BAL
Dim SL2 As Double, SL3 As Double, SL4 As Double
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim INS1 As rdoResultset, DB2 As rdoResultset


Set DB2 = RCC.OpenResultset("SELECT NVL(sum(receipt-PAYMENT),0) as BAL FROM  DAYBOOK")
If DB2!BAL < Val(txtcash) Then MsgBox "NO BALANCE. CHECK DAYBOOK": Exit Sub

TXTTYPE_LostFocus


Set RR3 = RCC.OpenResultset("select max(slno) as slno from duemaster ")
If RR3("slno") <> "" Then
SL3 = RR3("slno") + 1
Else
SL3 = 1
End If
Set INS1 = RCC.OpenResultset("select max(slno) as slno from dueBYREC ")
If INS1("slno") <> "" Then
SL2 = INS1("slno") + 1
Else
SL2 = 1
End If
Set RR4 = RCC.OpenResultset("select max(slno) as slno from dueTOREC ")
If RR4("slno") <> "" Then
SL4 = RR4("slno") + 1
Else
SL4 = 1
End If

If TXTCHTYPE.Text = "CH" Then
Dim SLNO As rdoResultset
Dim rr10 As rdoResultset

Dim dep As rdoResultset
Dim wd As rdoResultset
Dim DB1 As rdoResultset

Set SLNO = RCC.OpenResultset("SELECT MAX(sLNO) AS SLNO FROM IOBSB")
If SLNO("slno") <> "" Then

SL = SLNO("SLNO") + 1
Else
SL = 1
End If
Dim SL1
Dim SLN As rdoResultset
Set SLN = RCC.OpenResultset("SELECT MAX(sLNO) AS slno1 FROM IOBSB where bankname='" & TXTCHBANK.Text & "'")
If SLN("slno1") <> "" Then

SL1 = Val(SLN("SLNO1"))
Else
SL1 = 1
End If


If TXTCHTYPE.Text = "CH" Then
Set dep = RCC.OpenResultset("select bal from iobsb where bankname='" & TXTCHBANK.Text & "' and slno=" & SL1)

Dim IO, OI, KK, FF, HH
Dim AAA, BBB, ccc, ddd

'If dep("BAL") <> "" Then
AAA = Val(TXTCHAMT.Text)
'If Val(AAA) > Val(dep("BAL")) Then
'MsgBox "Check Bank Balance"
'Exit Sub
'Else
BBB = Val(dep("BAL")) - Val(AAA)
'End If
'
'Else
'MsgBox "Check Bank Balance"
'Exit Sub
'End If
Set rr10 = RCC.OpenResultset("insert into iobsb values ('" & TXTCHDT.Text & "','DF-" & txtacno.Text & "-" & txthname.Text & "','" & txtchno.Text & "'," & Val(AAA) & ",0," & Val(BBB) & ",'" & TXTCHBANK.Text & "'," & SL & ")")
'Call BILLPRN
Set DB1 = RCC.OpenResultset("insert into daybook values (" & BNKAC & ",'" & BNKTYP & "'," & Val(SL) & ",'" & Trim(TXTCHBANK.Text) + "-" + Trim(txtchno.Text) & "'," & SLBL & "," & Val(AAA) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & "DF" + "-" + Trim(txtacno.Text) & "','" & txtdate.Text & "','BANK A/C','" & TXTCHBANK.Text & "-" & txtchno & "','" & SYSNAM & "')")
End If
Else
End If
Me.MousePointer = 11

txtacno.Enabled = False

M = txtdate.Text
txtpuramt.Text = 0
Set rr = RCC.OpenResultset("INSERT INTO newentry values" _
& " ('" & txttype.Text & "'," & Val(txtacno.Text) & ",'" & txthname.Text & "','" & TXTHSO.Text & "','" & txthaddr.Text & "','" & txthtel.Text & "','" & txtHpin.Text & "','" & TXTGNAME.Text & "','" & txtgso.Text & "','" & TXTAREA.Text & "','" & txtgaddr.Text & "','" & txtgpin.Text & "','" & txtgtel.Text & "','" & TXTNEW.Text & "','" & TXTMODEL.Text & "','" & txtchasis.Text & "','" & txteng.Text & "','" & txtmake.Text & "','" & txtreg.Text & "','" & TXTVEH.Text & "','" & txtpol.Text & "','" & txtval.Text & "','" & txtins.Text & "'," & txtamt.Text & ",'" & txtbranch.Text & "'," & TXTACTAMT.Text & "," & Val(TXTINT.Text) & "," _
& " " & TXTMONTH.Text & "," & TXTLATE.Text & "," & TXTMONCOL.Text & ",'T','" & txtdate.Text & "','" & txtphoto.Text & "'," & Val(txtmamt.Text) & "," & Val(txtnetint.Text) & "," & Val(TXTDOCCHARGE.Text) & "," & Val(txtmamt.Text) & ",'" & TXTROOT.Text & "'," & txtpuramt.Text & ",'" & txtlno.Text & "','" & txtbillno.Text & "','" & txtval.Text & "','" & txttailor.Text & "'," & Val(txttamt.Text) & "," & TXTDOCCHARGE.Text & ",'','" & TXTCHTYPE.Text & "','" & txtchno.Text & "','" & TXTCHDT.Text & "','" & TXTCHBANK.Text & "','" & Trim(fmlogin.txtUser.Text) & "',' ','" & TXTATMNO.Text & "','" & Trim(TXTATMPIN.Text) & "'," & Val(TXTCL.Text) & ",'" & TXTBN.Text & "','0','0','0','0','0','0','0','0','0','0','" & txtdate & "','0','0','0','0','0','0','0','" & txtAadh & "','0','0','" & txtGAadh & "','0','0')")
'Set rr = RCC.OpenResultset("INSERT INTO DUEMASTER VALUES(" & SL3 & "," & Val(TXTACNO.Text) & ",'" & TXTDATE.Text & "','DUEBY', '" & txthname.Text & "','" & txthaddr.Text & "','DF A/C',0,0,'T','" & TXTAREA.Text & "','" & TXTROOT.Text & "','" & txthso.Text & "','DF')")
Set rr = RCC.OpenResultset("INSERT INTO DUEMASTER VALUES(" & SL3 & "," & Val(txtacno.Text) & ",'" & txtdate.Text & "','DUEBY', '" & txthname.Text & "','" & txthaddr.Text & "','DF A/C',0,0,'T','" & TXTAREA.Text & "','" & TXTROOT.Text & "','" & TXTHSO.Text & "','DF')")
Set rr = RCC.OpenResultset("INSERT INTO DUEMASTER VALUES(" & SL3 & "," & Val(txtacno.Text) & ",'" & txtdate.Text & "','DUETO', '" & txthname.Text & "','" & txthaddr.Text & "','DF A/C',0,3,'T','" & TXTAREA.Text & "','" & TXTROOT.Text & "','" & TXTHSO.Text & "','DF')")
Set rr = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & SL2 & "," & Val(txtacno.Text) & ",'DUEBY',0,0,'" & txtdate.Text & "',0,'" & txtdate.Text & "',0,0,0,0,'T','" & txthname.Text & "','C',0,0,0,0,0,'DF A/C','DF','" & Trim(fmlogin.txtUser.Text) & "'," & SL2 & ")")
Set rr = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & SL4 & "," & Val(txtacno.Text) & ",'DUETO',0,3,'" & txtdate.Text & "',0,'" & txtdate.Text & "',0,0,0,0,'T','" & txthname.Text & "','C',0,0,0,0,0,'DF A/C','DF','" & Trim(fmlogin.txtUser.Text) & "')")
'If DAY(M) < 29 Then

For i = 1 To Val(TXTMONTH.Text)
'd = Format(M, "dd-mmm-yy")
'If Month(M) = 2 Then

 '   If Year(M) = 2004 Then
  '  M = Format(d + 29, "dd-mmm-yy")
   ' Else
    'M = Format(d + 28, "Dd-mmm-yy")
    'End If

M = Format(D + 1, "dd-mmm-yy")
D = M
'D = D + 1
Set RR1 = RCC.OpenResultset("insert into interest (REPAMT,type,acno,amt,duedt,slno,sts,intsts,intbalsts,balsts,bal) values(0,'" & txttype.Text & "'," & Val(txtacno.Text) & "," & Val(TXTMONCOL.Text) & ",'" & M & "'," & i & ",'T','T','F','F'," & Val(TXTMONCOL.Text) & ")")
Next i


P = Val(TXTACTAMT)
r = Val(TXTINT)
Y = 0
X = 0
Z = 0
N = 0
C = P
A = C / Val(TXTMONTH)
b = Round(A)
e = b * Val(TXTMONTH)
If C >= e Then
f = C - e
g = f + A
J = Round(g)
Set upd = RCC.OpenResultset("update interest set bal=" & J & ", amt=" & J & " where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & "  and slno=1")

ElseIf C < e Then
f = e - C
g = A - f
J = Round(g)
Set max1 = RCC.OpenResultset("select max(slno) as max from interest where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text))
Set upd = RCC.OpenResultset("update interest set bal=" & J & ", amt=" & J & " where type='" & txttype.Text & "' AND acno=" & Val(txtacno.Text) & " and slno='" & max1("max") & "'")
Set rr = RCC.OpenResultset("update interest set oldtot=0,oldint=0,latefine=0,oldbal=0,repamt=0,sysoldint=0,sysoldbal=0,sts='T' WHERE ACNO=" & Val(txtacno) & " AND TYPE='" & txttype.Text & "' ")
End If
Dim BIM As rdoResultset
Dim bi As rdoResultset
Dim BM, BMA

Dim DYY As rdoResultset
Dim DY1 As rdoResultset
Dim int1 As rdoResultset
Dim int2 As rdoResultset
'Set bim = RCC.OPENResultset("select max(Slno) as ma from repbilL where type='VRAT'")
'bm = bim("MA") + 1
'Set bi = RCC.OPENResultset("select max(Slno) as ma from repbill where type='BMISS'")
'BMA = bim("MA") + 1
Dim VOU, BILL
'Set BIM = RCC.OPENResultset("select max(Slno) as ma from repbilL1 where type='VOU'")
'VOU = BIM("MA") + 1
'Set bi = RCC.OPENResultset("select max(Slno) as ma from repbill1 where type='BMISS'")
'BILL = bi("MA") + 1
'Call BILLNUMBER.BILLNOGEN
'\\ mohan edit added billprn
'Call BILLPRN
Call PRN
Set DYY = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(txtlno.Text) & ",'" & txthname.Text & "'," & SLBL & ",0," & Val(txtmamt.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "'  ,'" & Trim(txtlno.Text) + " - " + Trim(txtbillno.Text) & "','" & txtdate.Text & "','DF LOAN A/C','DF LOAN A/C','" & SYSNAM & "')")
Set int1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(txtlno.Text) & ",'" & txthname.Text & "'," & SLBL & "," & Val(TXTINT.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','DF INTEREST','" & txtdate.Text & "','MISS INCOME A/C','DF INTEREST','" & SYSNAM & "')")

If Val(TXTDOCCHARGE.Text) > 0 Then
BILLAMT = Val(TXTDOCCHARGE.Text)
Set int1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(txtlno.Text) & ",'" & txthname.Text & "'," & SLBL & "," & Val(TXTDOCCHARGE.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','DOCUMENT CHARGE','" & txtdate.Text & "','MISS INCOME A/C','DOCUMENT CHARGE','" & SYSNAM & "')")
End If
txttype.Text = "DF"
FRMCHANGE.txtacno.Text = txtacno.Text
FRMCHANGE.txttype.Text = txttype.Text
FRMCHANGE.Text1.Text = (Val(txtmamt.Text) - (Val(TXTDOCCHARGE.Text) + Val(TXTINT.Text)))

FRMCHANGE.txtamt.Text = "DFDAILY"

Me.MousePointer = 1
txtdate.Text = Format(Now, "DD-MMM-YY")
FRMCHANGE.txtacno.Text = txtacno.Text
FRMCHANGE.txttype.Text = txttype.Text

'formcoin.txtmainamt = 0
If TXTCHTYPE.Text = "CASH" Then
formcoin.txtmainamt.Text = Val(TXTACTAMT.Text) - (Val(TXTDOCCHARGE.Text) + Val(TXTINT.Text))
formcoin.Text1.Text = Val(TXTACTAMT.Text) - (Val(TXTDOCCHARGE.Text) + Val(TXTINT.Text))
ElseIf TXTCHTYPE.Text = "CH" Then
formcoin.txtmainamt.Text = Val(txtcash.Text)
formcoin.Text1.Text = Val(txtcash.Text)
End If
formcoin.TXTNAME.Text = "PAY"
formcoin.txtacno.Text = txtacno.Text
formcoin.txttype.Text = txttype.Text
formcoin.txtpar.Text = txttype.Text & "NEW A/C"
formcoin.RP.Caption = "Payment"
'formcoin.Show
Call CLR
formcoin.Show 1
Unload Me
Exit Sub

err:
Me.MousePointer = 1
MsgBox err.Description, vbDefaultButton2, "Finance"
txthname.SetFocus

End Sub



Private Sub CMDOK_GotFocus()
On Error GoTo err
Dim DT As Date


DT = txtdate.Text
txtdate.Text = Format(DT, "dd-mmm-yy")
Exit Sub
err:
MsgBox "Please check your date !!"
txtdate.SetFocus


End Sub

Private Sub cmdpay_Click()
'DE1.CN1.Close

Me.MousePointer = 11
frmsai.Show
Me.MousePointer = 1

End Sub



Private Sub Command2_Click()

End Sub

Private Sub cmdpho_Click()
'FrmPicDS.LBLCG = "CUSTOMER"
'FrmPicDS.Caption = TXTTYPE & "-" & Val(txtacno)
'FrmPicDS.Show vbModal
MODCG = "C"
Set frmPicturedf.mypicture = Picture1
Set Picture1.Picture = Picture2.Picture
frmPicturedf.Show vbModal


End Sub
Private Sub cmdGphoClick()
'
'FrmPicDS.LBLCG = "GUARANTOR"
'FrmPicDS.Caption = txttype & "-G-" & Val(txtacno)
'FrmPicDS.Show vbModal

''maxp = Trim(TXTTYPE) & "-G-" & Val(txtacno)
MODCG = "G"
Set frmPicturedf.mypicture = Picture1
Set Picture1.Picture = Picture2.Picture
frmPicturedf.Show vbModal
''txtphoto = PICLOC


End Sub

Private Sub Command1_Click()
On Local Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Set rr = RCC.OpenResultset("select * from newentry order by acno")
Dim A, b, C, D
Do
A = Len(rr("PHOTO"))
b = A - 2
C = Right(rr("PHOTO"), b)
D = "g:" + Trim(C)
Set RR1 = RCC.OpenResultset("update newentry set photo='" & D & "'  where acno=" & rr("acno") & " and type= '" & rr("type") & "'")
rr.MoveNext
Loop Until rr.EOF
End Sub

Private Sub txtaadh_LostFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select  * from newentry where aadh='" & txtAadh.Text & "'")

txthname = rr!HNAME
TXTHSO.Text = rr("HSO")
txthaddr.Text = rr("HADDR")
TXTROOT.Text = rr("hROOT")
TXTAREA.Text = rr("hAREA")
txthtel.Text = rr("Hph")
txtphoto.Text = rr("PHOTO")
txtHpin.Text = rr("HPIN")

txtGAadh = rr!gaadh
txtgaadh_LostFocus
End Sub

Private Sub TXTCHBANK_LostFocus()
BNKAC = 0
BNKTYP = "S/B"


If TXTCHBANK.Text = "IOB" Then
BNKAC = 750
BNKTYP = "C/A"
ElseIf TXTCHBANK.Text = "AB" Then
BNKAC = 2050
BNKTYP = "C/A"
End If

End Sub
Private Sub Form_Load()
On Local Error Resume Next
Dim root As rdoResultset
Dim rr As rdoResultset
Dim RR1 As rdoResultset
'Call M.conn
Call MDL.rdoconn

''FORMCOIN.txtname.Text = "frmVAF"

'de1.CN1 .Open "DSN=DSNVAF;driver=addrivernoprompt,RSN=finance;", "VAF", "sai_baba"
DELNO = 0
txttime.Text = Format(Now, "HH:MM:SS")
    
TXTBN.Text = "NA"
txtdate.Text = Format(Now, "DD-MMM-YY")
TXTCHDT.Text = Format(Now, "DD-MMM-YY")

bind_dc "SELECT distinct AADH FROM newentry  order by AADH", "AADH", txtAadh, "AADH"
bind_dc "SELECT distinct GAADH FROM newentry  order by GAADH", "GAADH", txtGAadh, "GAADH"
'
'Set rr = Nothing
'Set rr = RCC.OpenResultset("select distinct AADH from newentry  order by AADH")
'Do
'txtAadh.AddItem rr!AADH
'rr.MoveNext
'Loop Until rr.EOF

'Set rr = Nothing
'Set rr = RCC.OpenResultset("select distinct GAADH from newentry  order by GAADH")
'Do
'txtGAadh.AddItem rr!gaadh
'rr.MoveNext
'Loop Until rr.EOF

Set root = RCC.OpenResultset("SELECT DISTINCT HROOT FROM NEWENTRY ORDER BY HROOT")
Do
TXTROOT.AddItem root("HROOT")
root.MoveNext
Loop Until root.EOF
'txthname.Text = UCase(txthname.Text)
'"C:\Program Files\Intel\Createshare\program\StaRTer.exe" -regargs "\\Commands\Snapshot"
Exit Sub
err:
If err.Number = 94 Then
txtacno.Text = 1
End If
If err.Number = 40009 Then
Resume Next
End If

End Sub
Private Sub CLR()
'Frame1. = False
'Frame3. = False
txtmamt.Text = ""
'lblnetint. = False
'txtnetint.Text = ""
'lblactamt. = False
TXTACTAMT.Text = ""
'lblint. = False
TXTINT.Text = "___.___"
'lblmonth. = False
TXTMONTH.Text = "__"
'lbllate. = False
TXTLATE.Text = "0.00"
'lblmoncol. = False
TXTMONCOL.Text = ""
'cmdok.Enabled = False
'LBLLSO. = False
'LBLACCS. = False
txtlno.Text = ""
txtbillno.Text = ""
txtphoto.Text = ""
'Lblphoto. = False
'lblpuramt. = False
txtchno.Text = ""
'TXTCHBANK.Text = ""
txtpuramt.Text = ""
'Frame2. = False
'lblnew. = False
'txtnew.Text = ""
''lblmodel. = False
'txtmodel.Text = ""
''lblchasis. = False
'txtchasis.Text = ""
''lbleng. = False
'txteng.Text = ""
''lblmake. = False
'txtmake.Text = ""
''lblreg. = False
'txtreg.Text = ""
''lblveh. = False
'txtveh.Text = ""
''lblpol. = False
'txtpol.Text = ""
''lblarea. = False
''lblroot. = False
'
''TXTAREA.Text = ""
''lblval. = False
'txtval.Text = "__-___-__"
''lblins. = False
'txtins.Text = ""
''lblamt. = False
'TXTAMT.Text = ""
''lblbranch. = False
'txtbranch.Text = ""
''lblhhed. = False
''lblhname. = False
'txthname.Text = ""
''lblhso. = False
'txthso.Text = ""
''lblhaddr. = False
'txthaddr.Text = ""
''lblhtel. = False
'txthtel.Text = ""
''lblhpin. = False
'txtHpin.Text = ""
''lblghed. = False
''lblgname. = False
''TXTGNAME. = False
''lblgso. = False
'txtgso.Text = ""
''lblgaddr. = False
'txtgaddr.Text = ""
''lblgpin. = False
'txtgpin.Text = ""
''lblgtel. = False
'txtgtel.Text = ""
'TXTLNO.Text = ""
'TXTBILLNO.Text = ""
''lblmamt. = False
'TXTTYPE.SetFocus
'
''txtlno.SetFocus
End Sub

Private Sub Form_Unload(Cancel As Integer)
''FORMCOIN.txtname.Text = ""

End Sub

Private Sub txtactamt_KeyPress(KeyAscii As Integer)
'If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0


End Sub

Private Sub TXTAMT_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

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

Private Sub txtcash_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txtcash_LostFocus()
If TXTCHTYPE.Text = "CH" Then TXTCHAMT.Text = Val(TXTACTAMT.Text) - Val(TXTDOCCHARGE.Text) - Val(TXTINT.Text) - Val(txtcash.Text)
End Sub


Private Sub TXTCL_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If


End Sub

Private Sub txtbranch_LostFocus()
If txtbranch.Text = "" Then
txtbranch.SetFocus
End If

End Sub

Private Sub TXTCHTYPE_GotFocus()
TXTCHBANK.Enabled = True
TXTCHDT.Enabled = True
txtchno.Enabled = True
txtcash.Enabled = True
txtcash.Text = 0
End Sub

Private Sub TXTCHTYPE_LostFocus()
If TXTCHTYPE.Text = "CASH" Then
TXTCHBANK.Enabled = False
TXTCHDT.Enabled = False
txtchno.Enabled = False
txtcash.Enabled = False
cmdok.SetFocus
End If
End Sub

Private Sub txtdate_GotFocus()
If txttype.Text = "" Then
txttype.SetFocus
End If
If DELNO > 0 Then
txtacno.Text = DELNO
End If
End Sub

Private Sub TXTDATE_KeyUp(KeyCode As Integer, Shift As Integer)
'If KeyCode = 13 Then
'Call KE
'End If
End Sub
Private Sub KE()
'Dim m, K
'm = InputBox("ENTER PASSWORD ?", "PASSWORD")
'If m = "DAYKEY" Then
'K = InputBox("ENTER DATE", "DATE (DD-MMM-YY)")
'txtdate.Text = K
'End If

End Sub
Private Sub txtdoccharge_GotFocus()
pwords.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text5.Text = ""
Text6.Text = ""
Text7.Text = ""
Text8.Text = ""
Text9.Text = ""
txtsum.Text = ""
BILLDOC.Text = ""

End Sub
Private Sub DOC()
Dim l
Dim b, C, D
pwords.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text5.Text = ""
Text6.Text = ""
Text7.Text = ""
Text8.Text = ""
Text9.Text = ""
txtsum.Text = ""
BILLDOC.Text = ""
b = Val(TXTDOCCHARGE.Text)
C = Val(txtnetint.Text)
D = b + C

l = Len(D)

If l = 1 Then
Text2.Text = Right(D, 1)
ElseIf l = 2 Then
Text2.Text = Right(D, 2)
ElseIf l = 3 Then
Text2.Text = Right(D, 2)
Text3.Text = Left(D, 1)
ElseIf l = 4 Then
Text2.Text = Right(D, 2)
Text3.Text = Right(D, 3)
Text3.Text = Left(Text3.Text, 1)
Text4.Text = Left(D, 1)

ElseIf l = 5 Then
Text2.Text = Right(D, 2)
Text3.Text = Right(D, 3)
Text3.Text = Left(Text3.Text, 1)
Text4.Text = Left(D, 2)
ElseIf l = 6 Then
Text2.Text = Right(D, 2)
Text3.Text = Right(D, 3)
Text3.Text = Left(Text3.Text, 1)
Text4.Text = Right(D, 5)
Text4.Text = Left(Text4.Text, 2)
Text5.Text = Left(D, 1)
ElseIf l = 7 Then
Text2.Text = Right(D, 2)
Text3.Text = Right(D, 3)
Text3.Text = Left(Text3.Text, 1)
Text4.Text = Right(D, 5)
Text4.Text = Left(Text4.Text, 2)
Text5.Text = Left(D, 2)
End If
Call tens
Call hund
Call thous
Call lak
BILLDOC.Text = Text9.Text + Text8.Text + Text7.Text + Text6.Text


End Sub

Private Sub txtdoccharge_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtdoccharge_LostFocus()
Dim l

If TXTDOCCHARGE.Text = "" Then
TXTDOCCHARGE.SetFocus
End If
l = Len(txtmamt.Text)

If l = 1 Then
Text2.Text = Right(txtmamt.Text, 1)
ElseIf l = 2 Then
Text2.Text = Right(txtmamt.Text, 2)
ElseIf l = 3 Then
Text2.Text = Right(txtmamt.Text, 2)
Text3.Text = Left(txtmamt.Text, 1)
ElseIf l = 4 Then
Text2.Text = Right(txtmamt.Text, 2)
Text3.Text = Right(txtmamt.Text, 3)
Text3.Text = Left(Text3.Text, 1)
Text4.Text = Left(txtmamt.Text, 1)

ElseIf l = 5 Then
Text2.Text = Right(txtmamt.Text, 2)
Text3.Text = Right(txtmamt.Text, 3)
Text3.Text = Left(Text3.Text, 1)
Text4.Text = Left(txtmamt.Text, 2)
ElseIf l = 6 Then
Text2.Text = Right(txtmamt.Text, 2)
Text3.Text = Right(txtmamt.Text, 3)
Text3.Text = Left(Text3.Text, 1)
Text4.Text = Right(txtmamt.Text, 5)
Text4.Text = Left(Text4.Text, 2)
Text5.Text = Left(txtmamt.Text, 1)
ElseIf l = 7 Then
Text2.Text = Right(txtmamt.Text, 2)
Text3.Text = Right(txtmamt.Text, 3)
Text3.Text = Left(Text3.Text, 1)
Text4.Text = Right(txtmamt.Text, 5)
Text4.Text = Left(Text4.Text, 2)
Text5.Text = Left(txtmamt.Text, 2)
End If
Call tens
Call hund
Call thous
Call lak
txtsum.Text = Text9.Text + Text8.Text + Text7.Text + Text6.Text


End Sub

Private Sub txtgaadh_LostFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE Gaadh='" & txtGAadh.Text & "'")
TXTGNAME = rr!gname
txtgaddr.Text = rr("GADDR")
txtgtel.Text = rr("gph")
txtgso.Text = rr("GSO")
txtgpin.Text = rr("GPIN")
txtgtel.Text = rr("GPH")
End Sub

Private Sub txtint_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtlate_KeyPress(KeyAscii As Integer)
'If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtmake_LostFocus()
If txtmake.Text = "" Then
txtmake.SetFocus
End If

End Sub

Private Sub txtmamt_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtmonth_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtHpin_LostFocus()
'txtHpin.Text = ""
'TXTGNAME.SetFocus

End Sub

Private Sub txtpuramt_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtpuramt_LostFocus()
If Val(txtpuramt.Text) <= 0 Then
'txtpuramt.SetFocus
End If

End Sub

Private Sub txtROOT_LostFocus()
On Error Resume Next

Dim rr As rdoResultset
TXTROOT.Text = UCase(TXTROOT.Text)
TXTAREA.Tag = TXTAREA
Set rr = RCC.OpenResultset("select  distinct harea from newentry where hroot='" & TXTROOT.Text & "' order by harea")
TXTAREA.CLEAR

Do
TXTAREA.AddItem rr("harea")
rr.MoveNext
Loop Until rr.EOF
TXTAREA = TXTAREA.Tag



End Sub
Private Sub TXTAREA_LostFocus()

If TXTAREA.Text = "" Then
TXTAREA.SetFocus
Else
TXTAREA.Text = UCase(TXTAREA.Text)
End If
If txtphoto.Text = "" Then
txtphoto.Text = "G:\DANDAM.jpg"
End If

End Sub



Private Sub txthtel_LostFocus()
On Error Resume Next
Dim rr As rdoResultset
txtHpin.Text = ""
Set rr = RCC.OpenResultset("select MAX(hpin) AS HPIN from newentry where harea='" & TXTAREA.Text & "'")
txtHpin.Text = rr("hpin")


End Sub

Private Sub txtint_GotFocus()
If Val(TXTACTAMT) <= 0 Then
'txtactamt.SetFocus
End If
End Sub

Private Sub txtlate_GotFocus()
'cmdok.Enabled = True
End Sub

Private Sub cal()
On Error GoTo err
Dim ZZ, NN As Currency
Dim Y
Dim P, r, N
Dim X, A, b, C, Z
Dim inte
P = Val(TXTACTAMT)
'r = 0
Y = P + r
Z = Val(TXTMONTH)
A = Y / Z
b = Round(A)
TXTMONCOL.Text = b
txtmamt.Text = Round(Y)
txtnetint.Text = Round(r)
Exit Sub
err:
MsgBox "Please check your entries !!"
'txtactamt.SetFocus

End Sub
Private Sub txtlate_LostFocus()

If Right(TXTLATE.Text, 2) = "__" Then
'TXTLATE.SetFocus
ElseIf Right(TXTLATE.Text, 1) = "_" Then
'TXTLATE.SetFocus
Else
Call cal
End If

End Sub

Private Sub txtmodel_GotFocus()
If TXTNEW.Text = "" Then
'txtnew.SetFocus
Else
End If
End Sub
Private Sub txtmake_GotFocus()
On Error Resume Next
Dim rr As rdoResultset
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

End Sub

Private Sub txtphoto_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
CD1.ShowOpen
txtphoto.Text = CD1.Filename
End If

End Sub

Private Sub txtregcharge_GotFocus()


End Sub

Private Sub TXTTYPE_LostFocus()
On Error GoTo err
Dim rr As rdoResultset
If DELNO > 0 Then
txtacno.Text = DELNO
Else
Set rr = RCC.OpenResultset("select max(acno) as max from newentry where type='" & txttype.Text & "'")
txtacno.Text = rr("max") + 1
End If
txtnetint.Text = ""
Exit Sub
err:
If err.Number = 94 Then
txtacno.Text = 1
End If


End Sub

Private Sub txtbranch_GotFocus()
On Error Resume Next
Dim rr As rdoResultset

txtbranch.CLEAR
Set rr = RCC.OpenResultset("select  distinct BRANCH from newentry order by BRANCH")
Do
txtbranch.AddItem rr("BRANCH")
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub pwo()

If ww = 1 Then
pwords.Text = "One"
ElseIf ww = 2 Then
pwords.Text = "Two"
ElseIf ww = 3 Then
pwords.Text = "Three"
ElseIf ww = 4 Then
pwords.Text = "Four"
ElseIf ww = 5 Then
pwords.Text = "Five"
ElseIf ww = 6 Then
pwords.Text = "Six"
ElseIf ww = 7 Then
pwords.Text = "Seven"
ElseIf ww = 8 Then
pwords.Text = "Eight"
ElseIf ww = 9 Then
pwords.Text = "Nine"
ElseIf ww = 10 Then
pwords.Text = "Ten"
ElseIf ww = 11 Then
pwords.Text = "Eleven"
ElseIf ww = 12 Then
pwords.Text = "Twelve"
ElseIf ww = 13 Then
pwords.Text = "ThiRTeen"
ElseIf ww = 14 Then
pwords.Text = "FoRTeen"
ElseIf ww = 15 Then
pwords.Text = "Fivfteen"
ElseIf ww = 16 Then
pwords.Text = "Sixteen"
ElseIf ww = 17 Then
pwords.Text = "Seventeen"
ElseIf ww = 18 Then
pwords.Text = "Eighteen"
ElseIf ww = 19 Then
pwords.Text = "Ninteen"
ElseIf ww = 20 Then
pwords.Text = "Twenty"
ElseIf ww = 21 Then
pwords.Text = "Twenty One"
ElseIf ww = 22 Then
pwords.Text = "Twenty Two"
ElseIf ww = 23 Then
pwords.Text = "Twenty Three"
ElseIf ww = 24 Then
pwords.Text = "Twenty Four"
ElseIf ww = 25 Then
pwords.Text = "Twenty Five"
ElseIf ww = 26 Then
pwords.Text = "Twenty Six"
ElseIf ww = 27 Then
pwords.Text = "Twenty Seven"
ElseIf ww = 28 Then
pwords.Text = "Twenty Eight"
ElseIf ww = 29 Then
pwords.Text = "Twenty Nine"
ElseIf ww = 30 Then
pwords.Text = "ThiRTy"

ElseIf ww = 31 Then
pwords.Text = "ThiRTy One"
ElseIf ww = 32 Then
pwords.Text = "ThiRTy Two"
ElseIf ww = 33 Then
pwords.Text = "ThiRTy Three"
ElseIf ww = 34 Then
pwords.Text = "ThiRTy Four"
ElseIf ww = 35 Then
pwords.Text = "ThiRTy Five"
ElseIf ww = 36 Then
pwords.Text = "ThiRTy Six"
ElseIf ww = 37 Then
pwords.Text = "ThiRTy Seven"
ElseIf ww = 38 Then
pwords.Text = "ThiRTy Eight"
ElseIf ww = 39 Then
pwords.Text = "ThiRTy Nine"
ElseIf ww = 40 Then
pwords.Text = "FoRTy"

ElseIf ww = 41 Then
pwords.Text = "FoRTy One"
ElseIf ww = 42 Then
pwords.Text = "FoRTy Two"
ElseIf ww = 43 Then
pwords.Text = "FoRTy Three"
ElseIf ww = 44 Then
pwords.Text = "FoRTy Four"
ElseIf ww = 45 Then
pwords.Text = "FoRTy Five"
ElseIf ww = 46 Then
pwords.Text = "FoRTy Six"
ElseIf ww = 47 Then
pwords.Text = "FoRTy Seven"
ElseIf ww = 48 Then
pwords.Text = "FoRTy Eight"
ElseIf ww = 49 Then
pwords.Text = "FoRTy Nine"
ElseIf ww = 50 Then
pwords.Text = "Fifty"


ElseIf ww = 51 Then
pwords.Text = "Fifty One"
ElseIf ww = 52 Then
pwords.Text = "Fifty Two"
ElseIf ww = 53 Then
pwords.Text = "Fifty Three"
ElseIf ww = 54 Then
pwords.Text = "Fifty Four"
ElseIf ww = 55 Then
pwords.Text = "Fifty Five"
ElseIf ww = 56 Then
pwords.Text = "Fifty Six"
ElseIf ww = 57 Then
pwords.Text = "Fifty Seven"
ElseIf ww = 58 Then
pwords.Text = "Fifty Eight"
ElseIf ww = 59 Then
pwords.Text = "Fifty Nine"
ElseIf ww = 60 Then
pwords.Text = "Sixty"


ElseIf ww = 61 Then
pwords.Text = "Sixty One"
ElseIf ww = 62 Then
pwords.Text = "Sixty Two"
ElseIf ww = 63 Then
pwords.Text = "Sixty Three"
ElseIf ww = 64 Then
pwords.Text = "Sixty Four"
ElseIf ww = 65 Then
pwords.Text = "Sixty Five"
ElseIf ww = 66 Then
pwords.Text = "Sixty Six"
ElseIf ww = 67 Then
pwords.Text = "Sixty Seven"
ElseIf ww = 68 Then
pwords.Text = "Sixty Eight"
ElseIf ww = 69 Then
pwords.Text = "Sixty Nine"
ElseIf ww = 70 Then
pwords.Text = "Seventy"


ElseIf ww = 71 Then
pwords.Text = "Seventy One"
ElseIf ww = 72 Then
pwords.Text = "Seventy Two"
ElseIf ww = 73 Then
pwords.Text = "Seventy Three"
ElseIf ww = 74 Then
pwords.Text = "Seventy Four"
ElseIf ww = 75 Then
pwords.Text = "Seventy Five"
ElseIf ww = 76 Then
pwords.Text = "Seventy Six"
ElseIf ww = 77 Then
pwords.Text = "Seventy Seven"
ElseIf ww = 78 Then
pwords.Text = "Seventy Eight"
ElseIf ww = 79 Then
pwords.Text = "Seventy Nine"
ElseIf ww = 80 Then
pwords.Text = "Eighty"


ElseIf ww = 81 Then
pwords.Text = "Eighty One"
ElseIf ww = 82 Then
pwords.Text = "Eighty Two"
ElseIf ww = 83 Then
pwords.Text = "Eighty Three"
ElseIf ww = 84 Then
pwords.Text = "Eighty Four"
ElseIf ww = 85 Then
pwords.Text = "Eighty Five"
ElseIf ww = 86 Then
pwords.Text = "Eighty Six"
ElseIf ww = 87 Then
pwords.Text = "Eighty Seven"
ElseIf ww = 88 Then
pwords.Text = "Eighty Eight"
ElseIf ww = 89 Then
pwords.Text = "Eighty Nine"
ElseIf ww = 90 Then
pwords.Text = "Ninty"

ElseIf ww = 91 Then
pwords.Text = "Ninty One"
ElseIf ww = 92 Then
pwords.Text = "Ninty Two"
ElseIf ww = 93 Then
pwords.Text = "Ninty Three"
ElseIf ww = 94 Then
pwords.Text = "Ninty Four"
ElseIf ww = 95 Then
pwords.Text = "Ninty Five"
ElseIf ww = 96 Then
pwords.Text = "Ninty Six"
ElseIf ww = 97 Then
pwords.Text = "Ninty Seven"
ElseIf ww = 98 Then
pwords.Text = "Ninty Eight"
ElseIf ww = 99 Then
pwords.Text = "Ninty Nine"
End If


End Sub

Private Sub tens()
ww = 0
pwords.Text = ""
ww = Val(Text2.Text)
Call pwo
Text6.Text = pwords.Text + " Rupees Only"

End Sub
Private Sub hund()
If Val(Text2.Text) > 0 Then
If Val(Text3.Text) > 0 Then
ww = 0
pwords.Text = ""
ww = Val(Text3.Text)
Call pwo
Text7.Text = pwords.Text + " hundred and  "
End If
Else
If Val(Text3.Text) > 0 Then
ww = 0
pwords.Text = ""
ww = Val(Text3.Text)
Call pwo
Text7.Text = pwords.Text + " hundred "
End If
End If
End Sub

Private Sub thous()
If Val(Text4.Text) > 0 Then

ww = 0
pwords.Text = ""
ww = Val(Text4.Text)
Call pwo
Text8.Text = pwords.Text + " thousand "
End If

End Sub
Private Sub lak()
If Val(Text5.Text) > 0 Then
ww = 0
pwords.Text = ""
ww = Val(Text5.Text)
Call pwo
Text9.Text = pwords.Text + " lakhs "
End If

End Sub

