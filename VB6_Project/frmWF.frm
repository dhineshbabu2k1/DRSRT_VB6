VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FRMWF 
   BackColor       =   &H00FFC0FF&
   Caption         =   "SAI GROUP  FINANCE"
   ClientHeight    =   9555
   ClientLeft      =   75
   ClientTop       =   360
   ClientWidth     =   16395
   LinkTopic       =   "Form1"
   ScaleHeight     =   9555
   ScaleWidth      =   16395
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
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
      Left            =   0
      Locked          =   -1  'True
      TabIndex        =   140
      Top             =   0
      Visible         =   0   'False
      Width           =   4575
   End
   Begin VB.CommandButton CMDDUE 
      Caption         =   "&DUEDET"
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
      Left            =   14760
      TabIndex        =   135
      Top             =   7920
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txttamt 
      Alignment       =   2  'Center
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
      ForeColor       =   &H00000000&
      Height          =   420
      Left            =   12600
      TabIndex        =   36
      Top             =   4320
      Width           =   1815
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
      ForeColor       =   &H00000000&
      Height          =   360
      ItemData        =   "frmWF.frx":0000
      Left            =   9000
      List            =   "frmWF.frx":0002
      TabIndex        =   35
      Top             =   4320
      Width           =   1815
   End
   Begin VB.ComboBox TXTNAM 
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
      ForeColor       =   &H00000000&
      Height          =   450
      ItemData        =   "frmWF.frx":0004
      Left            =   9000
      List            =   "frmWF.frx":0006
      TabIndex        =   37
      Top             =   4800
      Width           =   5415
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
      ItemData        =   "frmWF.frx":0008
      Left            =   9720
      List            =   "frmWF.frx":00AB
      Style           =   2  'Dropdown List
      TabIndex        =   49
      Top             =   8640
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
      Left            =   8160
      MaxLength       =   25
      TabIndex        =   46
      Top             =   7680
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
      Left            =   8160
      MaxLength       =   6
      TabIndex        =   47
      Top             =   8160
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
      Left            =   8160
      TabIndex        =   48
      Top             =   8640
      Width           =   735
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFC0FF&
      ForeColor       =   &H8000000E&
      Height          =   2175
      Left            =   7080
      TabIndex        =   117
      Top             =   5280
      Width           =   7335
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
         Height          =   435
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   42
         Top             =   1200
         Width           =   1575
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
         Height          =   435
         Left            =   5400
         TabIndex        =   43
         Top             =   1200
         Width           =   1575
      End
      Begin VB.TextBox txtnetint 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   5400
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   1680
         Width           =   1575
      End
      Begin VB.TextBox txtmamt 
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   2280
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   1680
         Width           =   1575
      End
      Begin MSMask.MaskEdBox TXTLATE 
         Height          =   375
         Left            =   5400
         TabIndex        =   41
         Top             =   720
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
         MaxLength       =   4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   2280
         TabIndex        =   40
         Top             =   720
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
         PromptInclude   =   0   'False
         MaxLength       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtint 
         Height          =   375
         Left            =   5400
         TabIndex        =   39
         Top             =   240
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
         MaxLength       =   7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "###.###"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtactamt 
         Height          =   375
         Left            =   2280
         TabIndex        =   38
         Top             =   240
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
         PromptInclude   =   0   'False
         MaxLength       =   7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#######"
         PromptChar      =   "_"
      End
      Begin VB.Label lblmoncol 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Weekly Collection"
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
         Left            =   240
         TabIndex        =   125
         Top             =   1200
         Width           =   1845
      End
      Begin VB.Label lbllate 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Late Pay int"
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
         Left            =   4080
         TabIndex        =   124
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label lblmonth 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Weeks"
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
         Left            =   1320
         TabIndex        =   123
         Top             =   720
         Width           =   705
      End
      Begin VB.Label lblint 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Interest"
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
         Left            =   4440
         TabIndex        =   122
         Top             =   240
         Width           =   795
      End
      Begin VB.Label lblactamt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Loan Amount"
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
         Left            =   720
         TabIndex        =   121
         Top             =   240
         Width           =   1350
      End
      Begin VB.Label lblregcharge 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Doc. Charges"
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
         TabIndex        =   120
         Top             =   1200
         Width           =   1365
      End
      Begin VB.Label lblnetint 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Net Int :"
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
         Left            =   4440
         TabIndex        =   119
         Top             =   1680
         Width           =   855
      End
      Begin VB.Label lblmamt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "M. Amt :"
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
         Left            =   1200
         TabIndex        =   118
         Top             =   1680
         Width           =   915
      End
   End
   Begin VB.CommandButton CMDOK 
      Caption         =   "&SAVE"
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
      TabIndex        =   55
      Top             =   9120
      Width           =   1215
   End
   Begin VB.CommandButton CMDDELETE 
      Caption         =   "&DELETE"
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
      Left            =   9720
      TabIndex        =   57
      Top             =   9120
      Width           =   1215
   End
   Begin VB.CommandButton CMDEXIT 
      Caption         =   "&EXIT"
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
      Left            =   8400
      TabIndex        =   56
      Top             =   9120
      Width           =   1215
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00FFC0FF&
      Height          =   2655
      Left            =   11040
      TabIndex        =   112
      Top             =   7560
      Width           =   3375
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
         Left            =   600
         TabIndex        =   54
         Top             =   2160
         Width           =   1095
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
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   137
         Top             =   2160
         Width           =   1095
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
         ItemData        =   "frmWF.frx":01C0
         Left            =   960
         List            =   "frmWF.frx":01D9
         Style           =   2  'Dropdown List
         TabIndex        =   52
         Top             =   1200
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
         ItemData        =   "frmWF.frx":01FE
         Left            =   960
         List            =   "frmWF.frx":0208
         Style           =   2  'Dropdown List
         TabIndex        =   50
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtchno 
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
         TabIndex        =   53
         Top             =   1680
         Width           =   2295
      End
      Begin MSMask.MaskEdBox TXTCHDT 
         Height          =   375
         Left            =   960
         TabIndex        =   51
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   12582912
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##-???-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label11 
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
         Left            =   120
         TabIndex        =   139
         Top             =   2160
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
         Left            =   1680
         TabIndex        =   138
         Top             =   2160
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
         Left            =   120
         TabIndex        =   116
         Top             =   1200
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
         TabIndex        =   115
         Top             =   720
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
         Left            =   120
         TabIndex        =   114
         Top             =   1680
         Width           =   780
      End
      Begin VB.Label Label10 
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
         TabIndex        =   113
         Top             =   240
         Width           =   645
      End
   End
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
      ItemData        =   "frmWF.frx":0216
      Left            =   12600
      List            =   "frmWF.frx":0218
      TabIndex        =   23
      Top             =   960
      Width           =   1815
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
      ItemData        =   "frmWF.frx":021A
      Left            =   9000
      List            =   "frmWF.frx":0227
      TabIndex        =   22
      Top             =   960
      Width           =   1815
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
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
      Height          =   3015
      Left            =   7560
      TabIndex        =   100
      Top             =   1320
      Visible         =   0   'False
      Width           =   7095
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
         ForeColor       =   &H00000000&
         Height          =   360
         Left            =   5040
         TabIndex        =   32
         Top             =   1560
         Width           =   1815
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
         ForeColor       =   &H00000000&
         Height          =   360
         Left            =   5040
         TabIndex        =   31
         Text            =   " "
         Top             =   1080
         Width           =   1815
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
         ForeColor       =   &H00000000&
         Height          =   360
         Left            =   1440
         TabIndex        =   27
         Text            =   " "
         Top             =   1920
         Width           =   1815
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
         ForeColor       =   &H00000000&
         Height          =   360
         Left            =   1440
         TabIndex        =   25
         Text            =   " "
         Top             =   720
         Width           =   1815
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
         ForeColor       =   &H00000000&
         Height          =   360
         Left            =   1440
         TabIndex        =   26
         Text            =   " "
         Top             =   1320
         Width           =   1815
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
         ForeColor       =   &H00000000&
         Height          =   360
         Left            =   1440
         TabIndex        =   28
         Top             =   2520
         Width           =   1815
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
         ForeColor       =   &H00000000&
         Height          =   360
         ItemData        =   "frmWF.frx":023A
         Left            =   5040
         List            =   "frmWF.frx":023C
         TabIndex        =   29
         Top             =   120
         Width           =   1815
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
         ForeColor       =   &H00000000&
         Height          =   360
         ItemData        =   "frmWF.frx":023E
         Left            =   5040
         List            =   "frmWF.frx":0248
         TabIndex        =   30
         Top             =   600
         Width           =   1815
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
         ForeColor       =   &H00000000&
         Height          =   360
         Left            =   5040
         TabIndex        =   34
         Text            =   " "
         Top             =   2520
         Width           =   1815
      End
      Begin MSMask.MaskEdBox txtmodel 
         Height          =   360
         Left            =   1440
         TabIndex        =   24
         Top             =   120
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
         PromptInclude   =   0   'False
         MaxLength       =   4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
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
      Begin MSComCtl2.DTPicker txtval 
         Height          =   375
         Left            =   5040
         TabIndex        =   33
         Top             =   2040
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
         Format          =   186843137
         CurrentDate     =   41048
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3600
         TabIndex        =   111
         Top             =   2040
         Width           =   1275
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3960
         TabIndex        =   110
         Top             =   1560
         Width           =   915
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3960
         TabIndex        =   109
         Top             =   120
         Width           =   720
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   240
         TabIndex        =   108
         Top             =   120
         Width           =   660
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   240
         TabIndex        =   107
         Top             =   720
         Width           =   1095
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   240
         TabIndex        =   106
         Top             =   1320
         Width           =   1050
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   360
         TabIndex        =   105
         Top             =   1920
         Width           =   840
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3840
         TabIndex        =   104
         Top             =   600
         Width           =   1035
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3720
         TabIndex        =   103
         Top             =   1080
         Width           =   960
      End
      Begin VB.Label lblpuramt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pur. Amt "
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
         Left            =   240
         TabIndex        =   102
         Top             =   2520
         Width           =   945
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
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3960
         TabIndex        =   101
         Top             =   2520
         Width           =   960
      End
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
      Height          =   375
      Left            =   5400
      TabIndex        =   12
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.FileListBox File1 
      Height          =   2625
      Left            =   9600
      TabIndex        =   99
      Top             =   6120
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.PictureBox Picture3 
      Height          =   2055
      Left            =   10560
      ScaleHeight     =   1995
      ScaleWidth      =   1515
      TabIndex        =   97
      Top             =   480
      Visible         =   0   'False
      Width           =   1575
      Begin VB.PictureBox Picture1 
         AutoRedraw      =   -1  'True
         Height          =   5535
         Left            =   0
         ScaleHeight     =   5475
         ScaleWidth      =   6075
         TabIndex        =   98
         Top             =   360
         Width           =   6135
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1515
      Left            =   120
      TabIndex        =   90
      Top             =   480
      Width           =   6600
      Begin VB.ComboBox txttype 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   450
         ItemData        =   "frmWF.frx":0254
         Left            =   840
         List            =   "frmWF.frx":025B
         Locked          =   -1  'True
         Style           =   1  'Simple Combo
         TabIndex        =   0
         Text            =   "WF"
         Top             =   120
         Width           =   855
      End
      Begin VB.TextBox txtacno 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   26.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   570
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   720
         Width           =   1455
      End
      Begin VB.TextBox TXTLNO 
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
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   5160
         TabIndex        =   1
         Text            =   " "
         Top             =   120
         Width           =   1215
      End
      Begin VB.TextBox TXTBILLNO 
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
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   5160
         TabIndex        =   2
         Text            =   " "
         Top             =   720
         Width           =   1335
      End
      Begin MSMask.MaskEdBox TXTDATE 
         Height          =   375
         Left            =   2640
         TabIndex        =   96
         Top             =   120
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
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
         ForeColor       =   &H00800000&
         Height          =   285
         Left            =   1920
         TabIndex        =   95
         Top             =   120
         Width           =   630
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Type :"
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
         Height          =   285
         Left            =   120
         TabIndex        =   94
         Top             =   120
         Width           =   645
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A/C NO :"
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
         Height          =   285
         Left            =   120
         TabIndex        =   93
         Top             =   720
         Width           =   945
      End
      Begin VB.Label LBLLSO 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "REF :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   4320
         TabIndex        =   92
         Top             =   240
         Width           =   495
      End
      Begin VB.Label LBLACCS 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "APPROVED :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   3720
         TabIndex        =   91
         Top             =   840
         Width           =   1380
      End
   End
   Begin VB.TextBox TXTTIME 
      Height          =   495
      Left            =   120
      TabIndex        =   89
      Text            =   "Text1"
      Top             =   4440
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox BILLDOC 
      Height          =   495
      Left            =   13680
      TabIndex        =   88
      Text            =   "Text8"
      Top             =   6000
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text10 
      Height          =   495
      Left            =   13920
      TabIndex        =   87
      Text            =   "Text1"
      Top             =   5880
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   13920
      TabIndex        =   86
      Text            =   "Text2"
      Top             =   6000
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text3 
      Height          =   495
      Left            =   13680
      TabIndex        =   85
      Text            =   "Text3"
      Top             =   5760
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text4 
      Height          =   495
      Left            =   14280
      TabIndex        =   84
      Text            =   "Text4"
      Top             =   4920
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text5 
      Height          =   495
      Left            =   13920
      TabIndex        =   83
      Text            =   "Text5"
      Top             =   5520
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text6 
      Height          =   495
      Left            =   13320
      TabIndex        =   82
      Text            =   "Text6"
      Top             =   5760
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text7 
      Height          =   495
      Left            =   13920
      TabIndex        =   81
      Text            =   "Text7"
      Top             =   5760
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text8 
      Height          =   495
      Left            =   13920
      TabIndex        =   80
      Text            =   "Text8"
      Top             =   5400
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text9 
      Height          =   495
      Left            =   13800
      TabIndex        =   79
      Text            =   "Text9"
      Top             =   5520
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   13560
      MultiLine       =   -1  'True
      TabIndex        =   78
      Top             =   5640
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox pwords 
      Height          =   495
      Left            =   13680
      TabIndex        =   77
      Text            =   "Text1"
      Top             =   5760
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox mamtval 
      Height          =   285
      Left            =   13440
      TabIndex        =   75
      Text            =   "Text1"
      Top             =   5640
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.TextBox words 
      Height          =   375
      Left            =   3360
      TabIndex        =   74
      Text            =   "Text1"
      Top             =   3360
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFC0FF&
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
      ForeColor       =   &H00800000&
      Height          =   9015
      Left            =   120
      TabIndex        =   58
      Top             =   1920
      Width           =   6615
      Begin VB.ComboBox txtgaadha 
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
         Left            =   1440
         TabIndex        =   16
         Top             =   5640
         Visible         =   0   'False
         Width           =   5055
      End
      Begin VB.ComboBox txtaadha 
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
         Left            =   1200
         TabIndex        =   5
         Top             =   0
         Visible         =   0   'False
         Width           =   5055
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
         Left            =   1200
         TabIndex        =   6
         Top             =   960
         Width           =   5055
      End
      Begin VB.TextBox txtHpin 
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
         Left            =   1200
         TabIndex        =   14
         Top             =   5040
         Width           =   5055
      End
      Begin VB.ComboBox TXTGNAME 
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
         Left            =   1440
         TabIndex        =   17
         Top             =   6600
         Width           =   5055
      End
      Begin VB.ComboBox txtroot 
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
         ItemData        =   "frmWF.frx":0263
         Left            =   1200
         List            =   "frmWF.frx":0265
         TabIndex        =   9
         Top             =   3120
         Width           =   5055
      End
      Begin VB.ComboBox TXTAREA 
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
         Left            =   1200
         TabIndex        =   10
         Top             =   3600
         Width           =   5055
      End
      Begin VB.TextBox txthso 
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
         Left            =   1200
         TabIndex        =   7
         Text            =   " "
         Top             =   1560
         Width           =   5055
      End
      Begin VB.TextBox txthaddr 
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
         Height          =   960
         Left            =   1200
         MultiLine       =   -1  'True
         TabIndex        =   8
         Text            =   "frmWF.frx":0267
         Top             =   2040
         Width           =   5055
      End
      Begin VB.TextBox txthtel 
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
         Left            =   1200
         TabIndex        =   13
         Text            =   " "
         Top             =   4560
         Width           =   5055
      End
      Begin VB.TextBox txtgaddr 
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
         Left            =   1440
         MultiLine       =   -1  'True
         TabIndex        =   19
         Top             =   7560
         Width           =   5055
      End
      Begin VB.TextBox txtgtel 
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
         Height          =   375
         Left            =   1440
         TabIndex        =   20
         Top             =   8160
         Width           =   3015
      End
      Begin VB.TextBox txtgso 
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
         Left            =   1440
         TabIndex        =   18
         Top             =   7080
         Width           =   5055
      End
      Begin VB.TextBox txtphoto 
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   4080
         Visible         =   0   'False
         Width           =   3975
      End
      Begin MSMask.MaskEdBox txtgpin 
         Height          =   375
         Left            =   5160
         TabIndex        =   21
         Top             =   8160
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   0
         PromptInclude   =   0   'False
         MaxLength       =   6
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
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
      Begin MSDataListLib.DataCombo txtAadh 
         Height          =   510
         Left            =   1200
         TabIndex        =   3
         Top             =   360
         Width           =   5055
         _ExtentX        =   8916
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
      Begin MSDataListLib.DataCombo txtGAadh 
         Height          =   510
         Left            =   1440
         TabIndex        =   15
         Top             =   6000
         Width           =   5055
         _ExtentX        =   8916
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
         Left            =   240
         TabIndex        =   142
         Top             =   6120
         Width           =   990
      End
      Begin VB.Label Label36 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Aadhaar :"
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
         Left            =   0
         TabIndex        =   141
         Top             =   480
         Width           =   990
      End
      Begin VB.Label lblarea 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area :"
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
         Left            =   360
         TabIndex        =   76
         Top             =   3600
         Width           =   630
      End
      Begin VB.Label lblhname 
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
         Left            =   240
         TabIndex        =   72
         Top             =   960
         Width           =   735
      End
      Begin VB.Label lblhaddr 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Address :"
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
         TabIndex        =   71
         Top             =   2160
         Width           =   960
      End
      Begin VB.Label lblhso 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S/o :"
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
         Left            =   600
         TabIndex        =   70
         Top             =   1560
         Width           =   450
      End
      Begin VB.Label lblhpin 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pin :"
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
         Left            =   600
         TabIndex        =   69
         Top             =   5040
         Width           =   450
      End
      Begin VB.Label lblhtel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tel :"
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
         TabIndex        =   68
         Top             =   4680
         Width           =   465
      End
      Begin VB.Label lblgname 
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
         Left            =   600
         TabIndex        =   67
         Top             =   6600
         Width           =   735
      End
      Begin VB.Label lblgaddr 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Address :"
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
         Left            =   360
         TabIndex        =   66
         Top             =   7560
         Width           =   960
      End
      Begin VB.Label lblgso 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S/o :"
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
         Left            =   840
         TabIndex        =   65
         Top             =   7080
         Width           =   450
      End
      Begin VB.Label lblgpin 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pin :"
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
         Left            =   4560
         TabIndex        =   64
         Top             =   8160
         Width           =   450
      End
      Begin VB.Label lblgtel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tel :"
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
         Left            =   720
         TabIndex        =   63
         Top             =   8160
         Width           =   465
      End
      Begin VB.Label lblghed 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "GURANTOR DETAILS"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   480
         Left            =   1440
         TabIndex        =   62
         Top             =   5520
         Width           =   4455
      End
      Begin VB.Label lblhhed 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PARTY DETAILS"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   480
         Left            =   1440
         TabIndex        =   61
         Top             =   0
         Width           =   3420
      End
      Begin VB.Label lblroot 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Route :"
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
         Left            =   360
         TabIndex        =   60
         Top             =   3120
         Width           =   750
      End
      Begin VB.Label Lblphoto 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Photo :"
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
         Left            =   360
         TabIndex        =   59
         Top             =   4080
         Visible         =   0   'False
         Width           =   705
      End
   End
   Begin MSComDlg.CommonDialog CD1 
      Left            =   1320
      Top             =   1920
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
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
      Left            =   7680
      TabIndex        =   136
      Top             =   960
      Width           =   1140
   End
   Begin VB.Label lbltamt 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tr. Amt"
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
      Left            =   11520
      TabIndex        =   134
      Top             =   4320
      Width           =   780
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   7680
      TabIndex        =   133
      Top             =   4320
      Width           =   990
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "RTO Office :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   7200
      TabIndex        =   132
      Top             =   4920
      Width           =   1275
   End
   Begin VB.Label Label15 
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
      Left            =   9000
      TabIndex        =   131
      Top             =   8640
      Width           =   675
   End
   Begin VB.Label Label14 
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
      Left            =   6960
      TabIndex        =   130
      Top             =   7680
      Width           =   1050
   End
   Begin VB.Label Label13 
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
      Left            =   6960
      TabIndex        =   129
      Top             =   8160
      Width           =   1065
   End
   Begin VB.Label Label12 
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
      Left            =   6960
      TabIndex        =   128
      Top             =   8640
      Width           =   1065
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "VEHICLE DETAILS"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   330
      Left            =   9840
      TabIndex        =   127
      Top             =   600
      Width           =   2610
   End
   Begin VB.Label lblmake 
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
      Left            =   11040
      TabIndex        =   126
      Top             =   960
      Width           =   975
   End
   Begin VB.Image Picture2 
      Height          =   2415
      Left            =   7080
      Stretch         =   -1  'True
      Top             =   2520
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "New Customer Details - Weekly Finance"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   540
      Left            =   2040
      TabIndex        =   73
      Top             =   -120
      Width           =   8250
   End
End
Attribute VB_Name = "FRMWF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ww
Dim DELNO
Dim CMD As New Command


'Public rr As rdoResultset
'DIM RE AS  rdoEnvironment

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
If PAS = "WFKEY" Then
i = InputBox("Please enter account number :", "Delete")

J = InputBox("Please enter type (WF) :", "Delete")
J = UCase(J)


k = MsgBox("Are you sure !You want to Delete acount no  " & J & " -" & i, vbOKCancel)
If k = vbOK Then
Set A = RCC.OpenResultset("DELETE FROM NEWENTRY WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set b = RCC.OpenResultset("DELETE FROM INTEREST WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set C = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set D = RCC.OpenResultset("DELETE FROM DUEB WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set e = RCC.OpenResultset("DELETE FROM DUET WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set rr = RCC.OpenResultset("DELETE FROM DUEMASTER WHERE ACNO=" & i & " AND DUETYP='WF' ")
Set rr = RCC.OpenResultset("DELETE FROM DUEBYREC WHERE ACNO=" & i & " AND TYPE='DUEBY' AND DUETYP='WF' ")
Set rr = RCC.OpenResultset("DELETE FROM DUETOREC WHERE ACNO=" & i & " AND TYPE='DUETO' AND DUETYP='WF' ")
Set rr = RCC.OpenResultset("DELETE FROM atmsts where acno=" & Val(i) & " and TYPE='" & J & "'")
Set rr = RCC.OpenResultset("DELETE FROM PBSTS where acno=" & Val(i) & " and TYPE='" & J & "'")

Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND ACHEAD='DUEBY A/C' AND TYPE='WF' ")
Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND ACHEAD='INT PAID A/C' AND TYPE='WF'  AND BOOKMARK='INT PAID'")

Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND ACHEAD='DUETO A/C' AND TYPE='WF' ")
Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND ACHEAD='MISS INCOME A/C' AND TYPE='WF'  AND BOOKMARK='DUETO INT'")
MsgBox "Records deleted !!!"
TXTTYPE.SetFocus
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
''de.cn.close
'cmdok.Enabled = True

Me.MousePointer = 11
Set rr = RCC.OpenResultset("SELECT MAX(ACNO) AS AC FROM NEWENTRY where type='" & TXTTYPE.Text & "'")
Set TP = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & rr("AC") & " AND TYPE='" & TXTTYPE.Text & "'")

frmduedet.TXTACNO.Text = rr("AC")
frmduedet.TXTTYPE.Text = TP("TYPE")
'frmduedet.txtlno.SetFocus

frmduedet.Show
Me.MousePointer = 1
Exit Sub
err:
If err.Number = 40009 Then
MsgBox "Please select type"
TXTTYPE.SetFocus
Else
MsgBox err.Description
CMDDUE.SetFocus
End If


End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub


Private Sub PRN()
VOUAMOUNT = Val(txtmamt.Text)
VOUNAME = txthname.Text
VOUPAR = "WF NEW ACCOUNT"
VOUACNO = TXTACNO.Text
VOUTYPE = "WF"
VOUADDR = TXTAREA.Text
VOUDATE = TXTDATE.Text
Call VOUBILL.PRN
End Sub


Private Sub BILLPRN()
BILLAMT = Val(TXTDOCCHARGE.Text) + Val(txtnetint.Text)
BILLNAME = txthname.Text
BILLPAR = "Int : " + Trim(txtnetint.Text) + " & Doc : " + Trim(TXTDOCCHARGE.Text)
BILLACNO = TXTACNO.Text
BILLTYPE = "WF NEW"
BILLADDR = TXTAREA.Text

BILLDATE = TXTDATE.Text
Call VOUBILL.PRNBILL
End Sub

Private Sub bank()
On Error Resume Next

Dim SL
Dim BAL
Dim A, b
If TXTCHTYPE.Text = "CH" Then
Dim SLNO As rdoResultset
Dim rr As rdoResultset

Dim dep As rdoResultset
Dim wd As rdoResultset
Dim DY1 As rdoResultset

Set SLNO = RCC.OpenResultset("SELECT MAX(sLNO) AS SLNO FROM IOBSB")
If SLNO("slno") <> "" Then

SL = SLNO("SLNO") + 1
Else
SL = 1
End If




Set dep = RCC.OpenResultset("select sum(dep) as dep from iobsb where bankname='" & TXTCHBANK.Text & "'")
Set wd = RCC.OpenResultset("select sum(wd) as wd from iobsb where bankname='" & TXTCHBANK.Text & "'")

Dim IO, OI, KK, FF, HH
Dim AAA, BBB, ccc, ddd

If dep("dep") <> "" Then
A = Val(dep("dep")) + Val(TXTACTAMT.Text)
Else
A = 1
End If

If wd("wd") <> "" Then
BAL = A - Val(wd("wd"))
Else
BAL = 1
End If


'Set RR = RCC.OpenResultset("insert into iobsb values ('" & TXTCHDT.Text & "','WF-" & txtacno.Text & "','" & TXTCHNO.Text & "'," & Val(txtactamt.Text) & ",0" & BAL & ",'" & TXTCHBANK.Text & "'," & SL & ")")
'Set DY1 = RCC.OpenResultset("insert into daybook values (" & txtacno.Text & ",'" & txttype.Text & "'," & Val(SL) & ",'" & txthname.Text & "'," & slblr & "," & Val(txtactamt.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(SYSNAM, 1)  & Trim(Format(Now, "HH:MM")) & "','" & TXTCHNO.Text & "','" & TXTDATE.Text & "','BANK A/C','" & TXTCHBANK.Text & "','" & SYSNAM & "')")
End If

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

Dim DS As rdoResultset, DB2 As rdoResultset


Set DB2 = RCC.OpenResultset("SELECT NVL(sum(receipt-PAYMENT),0) as BAL FROM  DAYBOOK")
If DB2!BAL < Val(txtcash) Then MsgBox "NO BALANCE. CHECK DAYBOOK": Exit Sub

D = TXTDATE.Text
TXTACNO.Enabled = False
Dim SL
Dim SL2 As Double, SL3 As Double, SL4 As Double
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim INS1 As rdoResultset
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
Dim DY1 As rdoResultset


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
AAA = TXTCHAMT.Text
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
Set rr10 = RCC.OpenResultset("insert into iobsb values ('" & TXTCHDT.Text & "','WF-" & TXTACNO.Text & "-" & txthname.Text & "','" & txtchno.Text & "'," & Val(txtcash.Text) & ",0," & Val(BBB) & ",'" & TXTCHBANK.Text & "'," & SL & ")")
'Call BILLPRN
Set DY1 = RCC.OpenResultset("insert into daybook values (" & BNKAC & ",'" & BNKTYP & "'," & Val(SL) & ",'" & Trim(TXTCHBANK.Text) + "-" + Trim(txtchno.Text) & "'," & SLBL & "," & Val(AAA) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & "WF" + "-" + Trim(TXTACNO.Text) & "','" & TXTDATE.Text & "','BANK A/C','" & TXTCHBANK & "-" & TXTCHBANK.Text & "','" & SYSNAM & "')")
End If
Else
End If
Me.MousePointer = 11

TXTACNO.Enabled = False


'FORMCOIN.txtmainamt = 0

'FORMCOIN.txtmainamt.Text = Val(txtdoccharge.Text) + Val(txtnetint.Text)
'FORMCOIN.txtacno.Text = txtacno.Text
'FORMCOIN.txttype.Text = txttype.Text
'FORMCOIN.txtpar.Text = "Doc charge & Interest"
'FORMCOIN.txtname = "frmchange"
'FORMCOIN.RP.Caption = "Receipt"
M = TXTDATE.Text
Set rr = RCC.OpenResultset("INSERT INTO newentry values ('" & TXTTYPE.Text & "'," _
& Val(TXTACNO.Text) & ",'" & txthname.Text & "','" & TXTHSO.Text & "','" & txthaddr.Text & "','" & txthtel.Text & "','" & txtHpin.Text & "','" & TXTGNAME.Text & "','" & txtgso.Text & "','" & TXTAREA.Text & "','" & txtgaddr.Text & "','" & txtgpin.Text & "','" & txtgtel.Text & "','" & TXTNEW.Text & "','" & TXTMODEL.Text & "','" & txtchasis.Text & "','" & txteng.Text & "','" & txtmake.Text & "','" & txtreg.Text & "','" & TXTVEH.Text & "','" & txtpol.Text & "','" & txtval.Value & "','" & txtins.Text & "'," & Val(TXTAMT.Text) & ",'" & txtbranch.Text & "'," & Val(TXTACTAMT.Text) & "," & Round(Val(TXTINT.Text), 2) & "," & _
 Val(TXTMONTH.Text) & "," & Val(TXTLATE.Text) & "," & Val(TXTMONCOL.Text) & ",'T','" & TXTDATE.Text & "','" & txtphoto.Text & "'," & Val(txtmamt.Text) & "," & Val(txtnetint.Text) & "," & Val(TXTDOCCHARGE.Text) & "," & Val(txtmamt.Text) & ",'" & TXTROOT.Text & "'," & Val(txtpuramt.Text) & ",'" & txtlno.Text & "','" & txtbillno.Text & "','" & txtval.Value & "','" & txttailor.Text & "'," & Val(TXTTAMT.Text) & "," & Val(TXTDOCCHARGE.Text) & ",'" & TXTNAM.Text & "','" & TXTCHTYPE.Text & "','" & txtchno.Text & "','" & TXTCHDT.Text & "','" & TXTCHBANK.Text & "','" & Trim(fmlogin.txtUser.Text) & "',' ','" & TXTATMNO.Text & "','" & Trim(TXTATMPIN.Text) & "'," & Val(TXTCL.Text) & ",'" & TXTBN.Text & "','0','0','0','0','0','0','0','0','0','0','" & TXTDATE & "','0','0','0','0','0','0','0','" & txtAadh & "','0','0','" & txtGAadh & "','0','0')")
Set rr = RCC.OpenResultset("INSERT INTO DUEMASTER VALUES(" & SL3 & "," & Val(TXTACNO.Text) & ",'" & TXTDATE.Text & "','DUEBY', '" & txthname.Text & "','" & txthaddr.Text & "','WF A/C',0,0,'T','" & TXTAREA.Text & "','" & TXTROOT.Text & "','" & TXTHSO.Text & "','WF')")
Set rr = RCC.OpenResultset("INSERT INTO DUEMASTER VALUES(" & SL3 & "," & Val(TXTACNO.Text) & ",'" & TXTDATE.Text & "','DUETO', '" & txthname.Text & "','" & txthaddr.Text & "','WF A/C',0,3,'T','" & TXTAREA.Text & "','" & TXTROOT.Text & "','" & TXTHSO.Text & "','WF')")
Set rr = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & SL2 & "," & Val(TXTACNO.Text) & ",'DUEBY',0,0,'" & TXTDATE.Text & "',0,'" & TXTDATE.Text & "',0,0,0,0,'T','" & txthname.Text & "','C',0,0,0,0,0,'WF A/C','WF','" & Trim(fmlogin.txtUser.Text) & "'," & SL2 & ")")
Set rr = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & SL4 & "," & Val(TXTACNO.Text) & ",'DUETO',0,3,'" & TXTDATE.Text & "',0,'" & TXTDATE.Text & "',0,0,0,0,'T','" & txthname.Text & "','C',0,0,0,0,0,'WF A/C','WF','" & Trim(fmlogin.txtUser.Text) & "')")
Call bank
Dim DD
For i = 1 To Val(TXTMONTH.Text)
DD = DateAdd("d", 7, M)
D = Format(DD, "dd-mmm-yy")
M = DD

Set RR1 = RCC.OpenResultset("insert into interest (REPAMT,type,acno,amt,duedt,slno,sts,intsts,intbalsts,balsts,bal) values(0,'" & TXTTYPE.Text & "'," & Val(TXTACNO.Text) & "," & Val(TXTMONCOL.Text) & ",'" & Format(M, "dd-mmm-yy") & "'," & i & ",'T','T','F','F'," & Val(TXTMONCOL.Text) & ")")
Next i

P = Val(TXTACTAMT)
r = Val(TXTINT)
Y = r / 100
X = (P * Y) / 52
Z = ((X * Val(TXTMONTH)))
N = Round(Z)
C = Round(N) + P
A = C / Val(TXTMONTH)
b = Round(A)
e = b * Val(TXTMONTH)
If C > e Then
f = C - e
g = f + A
J = Round(g)
Set upd = RCC.OpenResultset("update interest set bal=" & J & ", amt=" & J & " where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & "  and slno=1")

ElseIf C < e Then
f = e - C
g = A - f
J = Round(g)
Set max1 = RCC.OpenResultset("select max(slno) as max from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set upd = RCC.OpenResultset("update interest set bal=" & J & ", amt=" & J & " where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and slno='" & max1("max") & "'")
Set rr = RCC.OpenResultset("update interest set oldtot=0,oldint=0,latefine=0,oldbal=0,repamt=0,sysoldint=0,sysoldbal=0,sts='T' WHERE ACNO=" & Val(TXTACNO) & " AND TYPE='" & TXTTYPE.Text & "' ")
End If
Dim BIM As rdoResultset
Dim bi As rdoResultset
Dim BM, BMA

Dim DYY As rdoResultset
'Dim DY1 As rdoResultset
Dim int1 As rdoResultset
Dim int2 As rdoResultset
'Set bim = RCC.OpenResultset("select max(Slno) as ma from repbilL where type='VRAT'")
'bm = bim("MA") + 1
'Set bi = RCC.OpenResultset("select max(Slno) as ma from repbill where type='BMISS'")
'BMA = bim("MA") + 1

If TXTTYPE.Text = "DF" Then
Dim PDIN, PDUJ
'Call PRN
'PDIN = "RT INTEREST" + " - " + txtint.Text
'pduj = txttype.Text + " - " + TXTLNO.Text + " - " + TXTBILLNO.Text
''On Error Resume Next
'Set dYY = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(TXTLNO.Text) & ",'" & txthname.Text & "'," & SLBL & ",0," & Val(txtmamt.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(SYSNAM, 1)  & Trim(Format(Now, "HH:MM")) & "','" & pduj & "','" & TXTDATE.Text & "','DF LOAN A/C','DF LOAN A/C','" & SYSNAM & "')")
'Call VOUBILL.PRNBILL
'Set int1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "'," & Val(TXTLNO.Text) & ",'" & txthname.Text & "'," & SLBL & "," & Val(txtnetint.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(SYSNAM, 1)  & Trim(Format(Now, "HH:MM")) & "','" & PDIN & "','" & TXTDATE.Text & "','MISS INCOME A/C','DF INTEREST','" & SYSNAM & "')")
'
''Set bi = RCC.OpenResultset("INSERT INTO REPBILL VALUES(" & bm & ",'VRAT','" & txthname.Text & "','" & txthaddr.Text & "',' RT A/C','" & txtdate.Text & "'," & Val(txtmamt.Text) & ",'" & txtsum.Text & "','V'," & Val(txtacno.Text) & ",'" & txttype.Text & "')")
ElseIf TXTTYPE.Text = "WF" Then

PDIN = "WF INTEREST" + " - " + TXTINT.Text
PDUJ = TXTTYPE.Text + " - " + txtlno.Text + " - " + txtbillno.Text
Call PRN
Set DYY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "'," & Val(txtlno.Text) & ",'" & txthname.Text & "','" & SLBL & "',0," & Val(txtmamt.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & PDUJ & "','" & TXTDATE.Text & "','WF LOAN A/C','WF LOAN A/C','" & SYSNAM & "')")
'Call BILLPRN

Set int2 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "'," & Val(txtlno.Text) & ",'" & txthname.Text & "','" & SLBL & "'," & Val(txtnetint.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & PDIN & "','" & TXTDATE.Text & "','MISS INCOME A/C','WF INTEREST','" & SYSNAM & "')")
'Set bi = RCC.OpenResultset("INSERT INTO REPBILL VALUES(" & bm & ",'VRAT','" & txthname.Text & "','" & txthaddr.Text & "','RT A/C','" & txtdate.Text & "'," & Val(txtmamt.Text) & ",'" & txtsum.Text & "','V'," & Val(txtacno.Text) & ",'" & txttype.Text & "')")
End If

If Val(TXTDOCCHARGE.Text) > 0 Then
Set DY1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "'," & Val(txtlno.Text) & ",'" & txthname.Text & "'," & SLBL & "," & Val(TXTDOCCHARGE.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','DOCUMENT CHARGE','" & TXTDATE.Text & "','MISS INCOME A/C','DOCUMENT CHARGE','" & SYSNAM & "')")

Dim DOCINT
Dim DOCUMENT
Dim ADDD
Dim BDDD
Dim CDDD

Dim INTEREST
DOCUMENT = "Document &  "
INTEREST = " - Interest  "
ADDD = "("
BDDD = "+"
CDDD = ")"

DOCINT = DOCUMENT + TXTTYPE.Text + INTEREST + ADDD + TXTDOCCHARGE.Text + BDDD + txtnetint.Text + CDDD
Dim vdocc

Call DOC
vdocc = Val(TXTDOCCHARGE.Text) + Val(txtnetint.Text)
End If
        

FRMCHANGEWF.TXTACNO.Text = TXTACNO.Text
FRMCHANGEWF.TXTTYPE.Text = TXTTYPE.Text
If TXTCHTYPE.Text = "CASH" Then
FRMCHANGEWF.Text1.Text = Val(TXTACTAMT.Text) - Val(TXTDOCCHARGE.Text)
ElseIf TXTCHTYPE.Text = "CH" Then
FRMCHANGEWF.Text1.Text = Val(txtcash.Text)
End If



'cmdpho_Click
'cmdGphoClick


'cmddue.SetFocus

Me.MousePointer = 1
TXTDATE.Text = Format(Now, "DD-MMM-YY")
Call CLR

FRMCHANGEWF.Show

Unload Me
Exit Sub

err:
Me.MousePointer = 1
MsgBox err.Description, vbDefaultButton2, "Auto Finance"
txthname.SetFocus

End Sub



Private Sub CMDOK_GotFocus()
On Error GoTo err
Dim DT As Date


DT = TXTDATE.Text
TXTDATE.Text = Format(DT, "dd-mmm-yy")
Exit Sub
err:
MsgBox "Please check your date !!"
TXTDATE.SetFocus


End Sub



Private Sub cmdpay_Click()
'de.cn.close

Me.MousePointer = 11
frmsai.Show
Me.MousePointer = 1

End Sub



Private Sub cmdprn_Click()

End Sub

Private Sub cmdprn1_Click()

End Sub

Private Sub cmdpho_Click()
'FrmPicDS.LBLCG = "CUSTOMER"
'FrmPicDS.Caption = txttype & "-" & Val(txtacno)
'FrmPicDS.Show vbModal

MODCG = "C"
Set frmPicturewf.mypicture = Picture1
Set Picture1.Picture = Picture2.Picture
frmPicturewf.Show vbModal


End Sub
Private Sub cmdGphoClick()

MODCG = "G"
Set frmPicturewf.mypicture = Picture1
Set Picture1.Picture = Picture2.Picture
frmPicturewf.Show vbModal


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
On Error Resume Next

Dim root As rdoResultset
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Call MDL.rdoconn
DELNO = 0
txttime.Text = Format(Now, "HH:MM:SS")

TXTCHDT.Text = Format(Now, "DD-MMM-YY")
TXTBN.Text = "NA"

TXTDATE.Text = Format(Now, "DD-MMM-YY")
txtval.Value = Format(Now, "DD-MMM-YY")
Set root = RCC.OpenResultset("SELECT DISTINCT HROOT FROM NEWENTRY ORDER BY HROOT")
Do
TXTROOT.AddItem root("HROOT")
root.MoveNext
Loop Until root.EOF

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
Exit Sub
err:
If err.Number = 94 Then
TXTACNO.Text = 1
End If
If err.Number = 40009 Then
Resume Next
End If

End Sub
Private Sub CLR()
'Frame1.Visible = False
'Frame3.Visible = False
txtmamt.Text = ""
'lblnetint.Visible = False
'txtnetint.Text = ""
'lblactamt.Visible = False
TXTACTAMT.Text = ""
'lblint.Visible = False
TXTINT.Text = "___.___"
'lblmonth.Visible = False
TXTMONTH.Text = "__"
''lbllate.Visible = False
TXTLATE.Text = "0.00"
'lblmoncol.Visible = False
TXTMONCOL.Text = ""
'cmdok.Enabled = False
'LBLLSO.Visible = False
'LBLACCS.Visible = False
txtlno.Text = ""
txtbillno.Text = ""
txtphoto.Text = ""
'Lblphoto.Visible = False
'lblpuramt.Visible = False
txtpuramt.Text = ""
'Frame2.Visible = False
'lblnew.Visible = False
TXTNEW.Text = ""
'lblmodel.Visible = False
'lbltno.Visible = False
txttailor.Text = ""
TXTMODEL.Text = ""
TXTTAMT.Text = ""
'lbltamt.Visible = False
'lblchasis.Visible = False
txtchasis.Text = ""
'lbleng.Visible = False
txteng.Text = ""
'lblmake.Visible = False
txtmake.Text = ""
'lblreg.Visible = False
txtreg.Text = ""
'lblveh.Visible = False
TXTVEH.Text = ""
''lblpol.Visible = False
txtpol.Text = ""
'lblarea.Visible = False
'LBLROOT.Visible = False

'TXTAREA.Text = ""
'lblval.Visible = False
'txtval.value = "__-___-__"
'lblins.Visible = False
txtins.Text = ""
'lblamt.Visible = False
TXTAMT.Text = ""
'lblbranch.Visible = False
txtbranch.Text = ""
'lblhhed.Visible = False
'lblhname.Visible = False
txthname.Text = ""
'lblhso.Visible = False
TXTHSO.Text = ""
'lbltno.Visible = False
txttailor.Text = ""
'lbltamt.Visible = False
TXTTAMT.Text = ""
'lblhaddr.Visible = False
txthaddr.Text = ""
'lblhtel.Visible = False
txthtel.Text = ""
'lblhpin.Visible = False
txtHpin.Text = ""
'lblghed.Visible = False
'lblgname.Visible = False
'TXTGNAME.Visible = False
'lblgso.Visible = False
txtgso.Text = ""
'lblgaddr.Visible = False
txtgaddr.Text = ""
'lblgpin.Visible = False
txtgpin.Text = ""
'lblgtel.Visible = False
txtgtel.Text = ""
txtlno.Text = ""
txtbillno.Text = ""
'lblmamt.Visible = False
TXTTYPE.SetFocus

'txtlno.SetFocus
End Sub

Private Sub Form_Unload(Cancel As Integer)
'''FORMCOIN.txtname.Text = ""
'de.cn.close

End Sub

Private Sub Text1_Change()

End Sub

Private Sub txtactamt_GotFocus()
'lblactamt.Visible = True
'TXTACTAMT.BorderStyle = 1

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
If TXTCHTYPE.Text = "CH" Then TXTCHAMT.Text = Val(TXTACTAMT.Text) - Val(TXTDOCCHARGE.Text) - Val(txtcash.Text)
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
txtbranch.Text = 0
End If
End Sub

Private Sub txtchasis_LostFocus()
If txtchasis.Text = "" Then
txtchasis.Text = 0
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
CMDOK.SetFocus
End If
End Sub

Private Sub txtdate_GotFocus()

If DELNO > 0 Then
TXTACNO.Text = DELNO
End If
End Sub

Private Sub TXTDATE_KeyUp(KeyCode As Integer, Shift As Integer)
'If KeyCode = 13 Then
'Call KE
'End If
End Sub
Private Sub KE()
Dim MD, k
MD = InputBox("ENTER PASSWORD ?", "PASSWORD")
If MD = "DAYKEY" Then
k = InputBox("ENTER DATE", "DATE (DD-MMM-YY)")
TXTDATE.Text = k
End If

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
CMDOK.Enabled = True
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
TXTDOCCHARGE.Text = 0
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

Private Sub txteng_LostFocus()
If txteng.Text = "" Then
txteng.Text = 0
End If
End Sub

Private Sub txtgaadh_LostFocus()
On Error Resume Next

Dim rr As rdoResultset

Set rr = RCC.OpenResultset("select * from newentry where gaadh='" & txtGAadh.Text & "'")
TXTGNAME = rr!gname
txtgaddr.Text = rr("gaddr")
txtgso.Text = rr("gso")
txtgpin.Text = rr("gpin")
txtgtel.Text = rr("gph")


End Sub

Private Sub txtins_LostFocus()

If txtins.Text = "" Then
txtins.Text = 0
End If

End Sub

Private Sub txtint_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtlate_KeyPress(KeyAscii As Integer)
'If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub


Private Sub txtlno_Change()
0
End Sub

Private Sub txtmake_LostFocus()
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

End Sub

Private Sub txtmamt_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtmodel_LostFocus()
If TXTMODEL.Text = "" Then
TXTMODEL.Text = 0
End If

End Sub

Private Sub txtmonth_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtHpin_GotFocus()
'lblhpin.Visible = True
'txtHpin.BorderStyle = 1

End Sub

Private Sub txtHpin_LostFocus()
'txtHpin.Text = ""
'txtHpin.BorderStyle = 0
'TXTGNAME.Visible = True
'lblgname.Visible = True
'TXTGNAME.SetFocus

End Sub



Private Sub TXTNAM_GotFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT NME FROM NEWENTRY ORDER BY NME")
TXTNAM.CLEAR
Do
TXTNAM.AddItem rr("NME")
rr.MoveNext
Loop Until rr.EOF
End Sub

Private Sub txtnew_LostFocus()
If TXTNEW.Text = "" Then TXTNEW.Text = "DOC"
If TXTNEW.Text = "DOC" Then
lblmake = "Doc Type"
Frame2.Visible = False
'lbltamt = "Reg Nam :"
lbltamt.Visible = False
TXTTAMT.Visible = False
TXTNAM = 0
TXTNAM.Visible = False
Label5 = ""

Else
lblmake = "Make"
Frame2.Visible = True
'lbltamt = "Tr. Amt :"
lbltamt.Visible = True
TXTTAMT.Visible = True
TXTNAM.Visible = True
Label5 = "RTO Office :"
End If


End Sub

Private Sub txtpuramt_GotFocus()

'lblpuramt.Visible = True
'txtpuramt.BorderStyle = 1

End Sub

Private Sub txtpuramt_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtpuramt_LostFocus()
If txtpuramt.Text = "" Then
txtpuramt.Text = 0
End If
'txtpuramt.BorderStyle = 0

End Sub

Private Sub TXTREG_LostFocus()
If txtreg.Text = "" Then
txtreg.Text = 0
End If
End Sub

Private Sub txtROOT_GotFocus()
'lblroot.Visible = True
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

Private Sub txtgaddr_GotFocus()
'lblgaddr.Visible = True
'txtgaddr.BorderStyle = 1

End Sub

Private Sub txtgaddr_LostFocus()
'txtgaddr.BorderStyle = 0

End Sub

Private Sub txtgnameGotFocus()
On Error GoTo err
Dim rr As rdoResultset
'lblgso.Visible = False

Set rr = RCC.OpenResultset("select  distinct GNAME from newentry order by GNAME")
TXTGNAME.CLEAR

Do
TXTGNAME.AddItem rr("GNAME")
rr.MoveNext
Loop Until rr.EOF
TXTGNAME.Text = UCase(TXTGNAME.Text)
'Lblphoto.Visible = True
err:
If err.Number = 40009 Then
Resume Next
End If
lblgname.Visible = True

End Sub


Private Sub txthtel_GotFocus()
If txtphoto.Text = "" Then
txtphoto.Text = "G:\DANDAM.jpg"
End If
'lblhtel.Visible = True
'txthtel.BorderStyle = 1

End Sub
Private Sub txthtel_LostFocus()
On Error Resume Next
Dim rr As rdoResultset
txtHpin.Text = ""
'txthtel.BorderStyle = 0
Set rr = RCC.OpenResultset("select MAX(hpin) AS HPIN from newentry where harea='" & TXTAREA.Text & "'")
txtHpin.Text = rr("hpin")


End Sub


Private Sub cal()
On Error GoTo err
Dim ZZ, NN As Currency
Dim Y
Dim P, r, N
Dim X, A, b, C, Z
Dim inte
P = Val(TXTACTAMT)
r = Val(TXTINT)
Y = r / 100
X = (P * Y) / 52
Z = ((X * Val(TXTMONTH)))
N = Round(Z)
inte = N + P
A = inte / Val(TXTMONTH)
b = Round(A)
TXTMONCOL.Text = b
txtmamt.Text = Round(inte)
txtnetint.Text = Round(N)
Exit Sub
err:
MsgBox "Please check your entries !!"
TXTACTAMT.SetFocus

End Sub
Private Sub txtlate_LostFocus()

If Right(TXTLATE.Text, 2) = "__" Then
TXTLATE.SetFocus
ElseIf Right(TXTLATE.Text, 1) = "_" Then
TXTLATE.SetFocus
Else
TXTLATE.BorderStyle = 0
'lblmoncol.Visible = True
'lblmonth.Visible = True
'lblnetint.Visible = True
'lblmamt.Visible = True
'lblregcharge.Visible = True
Call cal
End If

End Sub

Private Sub txtmonth_GotFocus()
If Right(TXTINT.Text, 3) = "___" Then
TXTINT.SetFocus
ElseIf Right(TXTINT.Text, 2) = "__" Then
TXTINT.SetFocus
ElseIf Right(TXTINT.Text, 1) = "_" Then
TXTINT.SetFocus
Else
''txtint.BorderStyle = 0
''txtmonth.BorderStyle = 1
'''lblmonth.Visible = True
End If
End Sub

Private Sub txtmonth_LostFocus()

'TXTMONTH.BorderStyle = 0

End Sub

'Private Sub txtnew_GotFocus()
'lblnew.Visible = True
'txtnew.Visible = True
'TXTMAKE.Visible = False
'TXTVEH.Visible = False
'txtbranch.Visible = False
'txtins.Visible = False

'End Sub
'Private Sub txtmodel_GotFocus()
'If txtnew.Text = "" Then
'txtnew.SetFocus
'Else
''lblmodel.Visible = True
''TXTMODEL.BorderStyle = 1
'End If
'End Sub
'Private Sub txtchasis_GotFocus()
'If txtmodel.Text = "" Then
'txtmodel.SetFocus
'Else
''TXTMODEL.BorderStyle = 0
''lblchasis.Visible = True
''txtchasis.BorderStyle = 1
'End If
'
'''End Sub
''Private Sub txteng_GotFocus()
''
''If txtchasis.Text = " " Then
''txtchasis.SetFocus
'Else
'txtchasis.BorderStyle = 0
'lbleng.Visible = True
'txteng.BorderStyle = 1
'TXTMAKE.Visible = True
'lblmake.Visible = True

'End If
'
'End Sub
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

'txteng.BorderStyle = 0
'lblmake.Visible = True
'End If
End Sub

Private Sub txtphoto_GotFocus()

'Lblphoto.Visible = True
'txtphoto.BorderStyle = 1

End Sub

Private Sub txtphoto_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
CD1.ShowOpen
txtphoto.Text = CD1.Filename
End If

End Sub

Private Sub txtphoto_LostFocus()
txtphoto.BorderStyle = 0


End Sub

'Private Sub txtreg_GotFocus()
'If txtmake.Text = "" Then
'txtmake.SetFocus
'Else
''lblreg.Visible = True
''txtreg.BorderStyle = 1
''TXTVEH.Visible = True
'
'End If
'End Sub

Private Sub txtregcharge_GotFocus()


End Sub

Private Sub txttailor_GotFocus()
'lbltno.Visible = True
'txttailor.BorderStyle = 1
'txttailor.Visible = True

End Sub

Private Sub txttailor_LostFocus()
If txttailor.Text = "" Then
txttailor.Text = 0
End If
'txttailor.BorderStyle = 0
End Sub

Private Sub txttamt_GotFocus()
'lbltamt.Visible = True
'txttamt.BorderStyle = 1

End Sub

Private Sub txttamt_LostFocus()
If TXTTAMT.Text = "" Then
TXTTAMT.Text = 0
End If

'txttamt.BorderStyle = 0
'Frame3.Visible = True
'txtactamt.SetFocus


End Sub

Private Sub TXTTYPE_LostFocus()
On Error GoTo err
Dim rr As rdoResultset
If DELNO > 0 Then
TXTACNO.Text = DELNO
Else
Set rr = RCC.OpenResultset("select max(acno) as max from newentry where type='" & TXTTYPE.Text & "'")
If rr("MAX") <> "" Then
TXTACNO.Text = rr("max") + 1
Else
TXTACNO.Text = 1
End If

End If
'txtnetint.Text = ""

Exit Sub
err:
If err.Number = 94 Then
TXTACNO.Text = 1
End If


End Sub

'Private Sub txtveh_GotFocus()
'If txtreg.Text = " " Then
'txtreg.SetFocus
'Else
''
''
''txtreg.BorderStyle = 0
''lblveh.Visible = True
'End If
'End Sub
Private Sub txtpol_GotFocus()
'lblpol.Visible = True
'txtpol.BorderStyle = 1

End Sub
Private Sub txtval_GotFocus()
'lblval.Visible = True
'txtval.BorderStyle = 1
'txtins.Visible = True
'lblins.Visible = True

End Sub
Private Sub txtins_GotFocus()
'lblins.Visible = True

End Sub
Private Sub txtamt_GotFocus()
'lblamt.Visible = True
'txtamt.BorderStyle = 1
'txtbranch.Visible = True
'lblbranch.Visible = True

End Sub
Private Sub txtbranch_GotFocus()
On Error Resume Next

'lblbranch.Visible = True
Dim rr As rdoResultset

txtbranch.CLEAR
Set rr = RCC.OpenResultset("select  distinct BRANCH from newentry order by BRANCH")
Do
txtbranch.AddItem rr("BRANCH")
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub txtpol_LostFocus()
'txtpol.BorderStyle = 0
If txtpol.Text = "" Then
txtpol.Text = 0
End If

End Sub
'Private Sub txtval_LostFocus()
''On Error GoTo ERR
'Dim D As Date
'If txtval.Text = "__-___-__" Then
'txtval.Text = Format(Now, "DD-MMM-YY")
'End If
'
'Exit Sub
'
'
'
'End Sub
Private Sub TXTAMT_LostFocus()
If TXTAMT.Text = "" Then
TXTAMT.Text = 0
End If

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
pwords.Text = "Thirteen"
ElseIf ww = 14 Then
pwords.Text = "Forteen"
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
pwords.Text = "Thirty"

ElseIf ww = 31 Then
pwords.Text = "Thirty One"
ElseIf ww = 32 Then
pwords.Text = "Thirty Two"
ElseIf ww = 33 Then
pwords.Text = "Thirty Three"
ElseIf ww = 34 Then
pwords.Text = "Thirty Four"
ElseIf ww = 35 Then
pwords.Text = "Thirty Five"
ElseIf ww = 36 Then
pwords.Text = "Thirty Six"
ElseIf ww = 37 Then
pwords.Text = "Thirty Seven"
ElseIf ww = 38 Then
pwords.Text = "Thirty Eight"
ElseIf ww = 39 Then
pwords.Text = "Thirty Nine"
ElseIf ww = 40 Then
pwords.Text = "Forty"

ElseIf ww = 41 Then
pwords.Text = "Forty One"
ElseIf ww = 42 Then
pwords.Text = "Forty Two"
ElseIf ww = 43 Then
pwords.Text = "Forty Three"
ElseIf ww = 44 Then
pwords.Text = "Forty Four"
ElseIf ww = 45 Then
pwords.Text = "Forty Five"
ElseIf ww = 46 Then
pwords.Text = "Forty Six"
ElseIf ww = 47 Then
pwords.Text = "Forty Seven"
ElseIf ww = 48 Then
pwords.Text = "Forty Eight"
ElseIf ww = 49 Then
pwords.Text = "Forty Nine"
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

Private Sub txtveh_LostFocus()
If TXTVEH.Text = "" Then
TXTVEH.Text = 0
End If
End Sub
