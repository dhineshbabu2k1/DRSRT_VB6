VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmentry 
   BackColor       =   &H00C0FFFF&
   Caption         =   "SAI GROUP FINANCE"
   ClientHeight    =   10950
   ClientLeft      =   180
   ClientTop       =   465
   ClientWidth     =   16980
   LinkTopic       =   "Form2"
   ScaleHeight     =   10950
   ScaleWidth      =   16980
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.TextBox txttype 
      Height          =   495
      Left            =   5640
      TabIndex        =   72
      Text            =   "MI"
      Top             =   120
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.FileListBox File1 
      Height          =   2625
      Left            =   0
      TabIndex        =   70
      Top             =   7080
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.PictureBox Picture3 
      Height          =   2055
      Left            =   13800
      ScaleHeight     =   1995
      ScaleWidth      =   1515
      TabIndex        =   68
      Top             =   7200
      Visible         =   0   'False
      Width           =   1575
      Begin VB.PictureBox Picture1 
         AutoRedraw      =   -1  'True
         Height          =   5535
         Left            =   -1440
         ScaleHeight     =   5475
         ScaleWidth      =   6075
         TabIndex        =   69
         Top             =   -1440
         Width           =   6135
      End
   End
   Begin VB.TextBox TXTTIME 
      Height          =   285
      Left            =   2640
      TabIndex        =   52
      Text            =   "Text10"
      Top             =   720
      Visible         =   0   'False
      Width           =   1215
   End
   Begin MSComDlg.CommonDialog CD1 
      Left            =   840
      Top             =   240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox words 
      Height          =   495
      Left            =   -120
      TabIndex        =   43
      Text            =   "Text1"
      Top             =   1920
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   -120
      TabIndex        =   42
      Text            =   "Text2"
      Top             =   1680
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text3 
      Height          =   495
      Left            =   0
      TabIndex        =   41
      Text            =   "Text3"
      Top             =   5160
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox Text4 
      Height          =   495
      Left            =   0
      TabIndex        =   40
      Text            =   "Text4"
      Top             =   360
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text5 
      Height          =   495
      Left            =   0
      TabIndex        =   39
      Text            =   "Text5"
      Top             =   1560
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text6 
      Height          =   495
      Left            =   0
      TabIndex        =   38
      Text            =   "Text6"
      Top             =   5640
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox Text7 
      Height          =   495
      Left            =   0
      TabIndex        =   37
      Text            =   "Text7"
      Top             =   2160
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text8 
      Height          =   495
      Left            =   0
      TabIndex        =   36
      Text            =   "Text8"
      Top             =   4800
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox Text9 
      Height          =   495
      Left            =   -360
      TabIndex        =   35
      Text            =   "Text9"
      Top             =   5160
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   0
      MultiLine       =   -1  'True
      TabIndex        =   34
      Top             =   5280
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Height          =   495
      Left            =   0
      TabIndex        =   33
      Text            =   "Text1"
      Top             =   1680
      Visible         =   0   'False
      Width           =   1695
   End
   Begin MSMask.MaskEdBox TXTDATE 
      Height          =   615
      Left            =   10560
      TabIndex        =   56
      Top             =   0
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   1085
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   8421504
      ForeColor       =   14737632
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      ForeColor       =   &H00E0E0E0&
      Height          =   5415
      Left            =   120
      TabIndex        =   44
      Top             =   720
      Width           =   19695
      Begin VB.TextBox TXTLE 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   435
         Left            =   12960
         TabIndex        =   82
         Text            =   " "
         Top             =   2040
         Width           =   2535
      End
      Begin VB.TextBox TXTRETDAT 
         BackColor       =   &H00FFFFC0&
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
         ForeColor       =   &H00800000&
         Height          =   450
         Left            =   13800
         TabIndex        =   20
         Top             =   1560
         Width           =   1695
      End
      Begin VB.TextBox TXTMON 
         BackColor       =   &H00FFFFC0&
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
         ForeColor       =   &H00800000&
         Height          =   450
         Left            =   12960
         TabIndex        =   19
         Top             =   1560
         Width           =   735
      End
      Begin VB.CheckBox CHKRET 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Ret Months :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   11040
         TabIndex        =   18
         Top             =   1560
         Width           =   1815
      End
      Begin VB.ComboBox TXTMAK 
         BackColor       =   &H00FFFFC0&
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
         Left            =   12960
         TabIndex        =   17
         Top             =   1080
         Width           =   2535
      End
      Begin VB.ComboBox TXTREG 
         BackColor       =   &H00FFFFC0&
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
         Left            =   12960
         TabIndex        =   16
         Top             =   600
         Width           =   2535
      End
      Begin VB.ComboBox TXTPROP 
         BackColor       =   &H00FFFFC0&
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
         ItemData        =   "frmentry.frx":0000
         Left            =   12960
         List            =   "frmentry.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   120
         Width           =   2535
      End
      Begin VB.TextBox TXTGPH 
         BackColor       =   &H00FFFFC0&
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
         Height          =   495
         Left            =   7080
         MaxLength       =   20
         TabIndex        =   13
         Top             =   3480
         Width           =   3735
      End
      Begin VB.ComboBox txtgrname 
         BackColor       =   &H00FFFFC0&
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
         Left            =   7080
         TabIndex        =   10
         Top             =   1680
         Width           =   3735
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         Height          =   2055
         Left            =   11040
         TabIndex        =   73
         Top             =   2520
         Width           =   4575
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
            Left            =   3000
            Locked          =   -1  'True
            TabIndex        =   84
            Top             =   1560
            Width           =   1095
         End
         Begin VB.ComboBox TXTCHTYPE 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            ItemData        =   "frmentry.frx":001C
            Left            =   1680
            List            =   "frmentry.frx":0026
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   120
            Width           =   2415
         End
         Begin VB.ComboBox TXTCHBANK 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0C0&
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
            ItemData        =   "frmentry.frx":0034
            Left            =   1680
            List            =   "frmentry.frx":0041
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   600
            Width           =   2415
         End
         Begin VB.TextBox TXTCHNO 
            BackColor       =   &H00FFC0C0&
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
            Left            =   1680
            TabIndex        =   23
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtcash 
            BackColor       =   &H00FFC0C0&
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
            Left            =   1080
            TabIndex        =   25
            Top             =   1560
            Width           =   975
         End
         Begin MSMask.MaskEdBox TXTCHDT 
            Height          =   375
            Left            =   2880
            TabIndex        =   24
            Top             =   1080
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   661
            _Version        =   393216
            BackColor       =   16761024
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
            Left            =   2400
            TabIndex        =   85
            Top             =   1560
            Width           =   375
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
            Left            =   240
            TabIndex        =   77
            Top             =   240
            Width           =   645
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "CH NO/DT :"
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
            Left            =   240
            TabIndex        =   76
            Top             =   1200
            Width           =   1140
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "CASH :"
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
            Left            =   240
            TabIndex        =   75
            Top             =   1560
            Width           =   675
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
            Left            =   240
            TabIndex        =   74
            Top             =   720
            Width           =   675
         End
      End
      Begin VB.CommandButton cmdpho 
         BackColor       =   &H00C0C0FF&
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
         Left            =   9720
         Style           =   1  'Graphical
         TabIndex        =   71
         Top             =   1200
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox TXTACCS 
         BackColor       =   &H00FFFFC0&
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
         Left            =   3600
         TabIndex        =   6
         Text            =   " "
         Top             =   4200
         Width           =   1455
      End
      Begin VB.TextBox TXTLSO 
         BackColor       =   &H00FFFFC0&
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
         Left            =   1320
         TabIndex        =   5
         Text            =   " "
         Top             =   4200
         Width           =   1335
      End
      Begin VB.CommandButton cmdmodify 
         BackColor       =   &H00C0C0FF&
         Caption         =   "&Modify"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   9960
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   4800
         Width           =   1215
      End
      Begin VB.CommandButton DEL 
         BackColor       =   &H00C0C0FF&
         Caption         =   "&Delete"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   11400
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   4800
         Width           =   1215
      End
      Begin VB.TextBox txtpin 
         BackColor       =   &H00FFFFC0&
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
         Height          =   450
         Left            =   1320
         MultiLine       =   -1  'True
         TabIndex        =   3
         Top             =   3000
         Width           =   3735
      End
      Begin MSMask.MaskEdBox TXTINT 
         Height          =   495
         Left            =   5040
         TabIndex        =   27
         Top             =   4800
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   873
         _Version        =   393216
         BackColor       =   12648384
         ForeColor       =   8388608
         MaxLength       =   4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#.##"
         PromptChar      =   "_"
      End
      Begin VB.TextBox txtaddr 
         BackColor       =   &H00FFFFC0&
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
         Height          =   1050
         Left            =   1320
         MultiLine       =   -1  'True
         TabIndex        =   2
         Top             =   1800
         Width           =   3735
      End
      Begin VB.ComboBox txtroot 
         BackColor       =   &H00FFFFC0&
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
         Left            =   7080
         TabIndex        =   7
         Top             =   120
         Width           =   3735
      End
      Begin VB.ComboBox txtarea 
         BackColor       =   &H00FFFFC0&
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
         Left            =   7080
         TabIndex        =   8
         Top             =   600
         Width           =   3735
      End
      Begin VB.TextBox txtgraddr 
         BackColor       =   &H00FFFFC0&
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
         Height          =   810
         Left            =   7080
         MultiLine       =   -1  'True
         TabIndex        =   12
         Top             =   2640
         Width           =   3735
      End
      Begin VB.CommandButton cmdexit 
         BackColor       =   &H00C0C0FF&
         Caption         =   "&Exit"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   8520
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   4800
         Width           =   1215
      End
      Begin VB.CommandButton cmdsave 
         BackColor       =   &H00C0C0FF&
         Caption         =   "&Save "
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   7080
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   4800
         Width           =   1215
      End
      Begin VB.TextBox TXTGSO 
         BackColor       =   &H00FFFFC0&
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
         Height          =   450
         Left            =   7080
         TabIndex        =   11
         Top             =   2160
         Width           =   3735
      End
      Begin VB.TextBox TXTSO 
         BackColor       =   &H00FFFFC0&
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
         Height          =   450
         Left            =   1320
         TabIndex        =   1
         Text            =   " "
         Top             =   1200
         Width           =   3735
      End
      Begin VB.TextBox txtdoc1 
         BackColor       =   &H00FFFFC0&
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
         Height          =   495
         Left            =   7080
         TabIndex        =   14
         Text            =   " "
         Top             =   4080
         Width           =   3735
      End
      Begin VB.TextBox txtphoto 
         BackColor       =   &H00FFFFC0&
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
         Height          =   405
         Left            =   7080
         Locked          =   -1  'True
         TabIndex        =   9
         Text            =   " "
         Top             =   1200
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.TextBox txtph 
         BackColor       =   &H00FFFFC0&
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
         Height          =   450
         Left            =   1320
         MultiLine       =   -1  'True
         TabIndex        =   4
         Top             =   3600
         Width           =   3735
      End
      Begin VB.TextBox txtacno 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   435
         Left            =   1320
         TabIndex        =   32
         Text            =   " "
         Top             =   120
         Width           =   3735
      End
      Begin VB.TextBox txtname 
         BackColor       =   &H00FFFFC0&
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
         Height          =   450
         Left            =   1320
         TabIndex        =   0
         Text            =   " "
         Top             =   600
         Width           =   3735
      End
      Begin MSMask.MaskEdBox TXTAMT 
         Height          =   495
         Left            =   1920
         TabIndex        =   26
         Top             =   4800
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   873
         _Version        =   393216
         BackColor       =   12648384
         ForeColor       =   8388608
         PromptInclude   =   0   'False
         MaxLength       =   6
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "######"
         PromptChar      =   "_"
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "LAST MODIFY :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   11280
         TabIndex        =   83
         Top             =   2160
         Width           =   1530
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "MAK/LAND/FLAT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   10995
         TabIndex        =   81
         Top             =   1080
         Width           =   1845
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DOC / RC BOOK :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   11160
         TabIndex        =   80
         Top             =   120
         Width           =   1650
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "UNREG / REG NO :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   11040
         TabIndex        =   79
         Top             =   600
         Width           =   1785
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Phone :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   5880
         TabIndex        =   78
         Top             =   3600
         Width           =   690
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ACCS :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   2925
         TabIndex        =   67
         Top             =   4260
         Width           =   645
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "LSO :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   720
         TabIndex        =   66
         Top             =   4200
         Width           =   510
      End
      Begin VB.Label lblacno 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A/C No :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   390
         TabIndex        =   65
         Top             =   120
         Width           =   780
      End
      Begin VB.Label lblphoto 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Photo :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   6360
         TabIndex        =   64
         Top             =   1200
         Visible         =   0   'False
         Width           =   645
      End
      Begin VB.Label lblph 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Phone :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   480
         TabIndex        =   63
         Top             =   3720
         Width           =   690
      End
      Begin VB.Label lblarea 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   6480
         TabIndex        =   62
         Top             =   600
         Width           =   540
      End
      Begin VB.Label lbladdr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Address :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   285
         TabIndex        =   61
         Top             =   1920
         Width           =   855
      End
      Begin VB.Label lblname 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   450
         TabIndex        =   60
         Top             =   720
         Width           =   660
      End
      Begin VB.Label lblgrname 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Gr. Name :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   6000
         TabIndex        =   59
         Top             =   1680
         Width           =   1005
      End
      Begin VB.Label lblgraddr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Gr. Address :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   5760
         TabIndex        =   58
         Top             =   3000
         Width           =   1200
      End
      Begin VB.Label lblroot 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Route :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   6375
         TabIndex        =   57
         Top             =   120
         Width           =   645
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PHOTO"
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
         Left            =   17040
         TabIndex        =   55
         Top             =   120
         Width           =   810
      End
      Begin VB.Image I1 
         Height          =   4215
         Left            =   15840
         Stretch         =   -1  'True
         Top             =   480
         Width           =   3255
      End
      Begin VB.Label LPIN 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pin:"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   840
         TabIndex        =   53
         Top             =   3120
         Width           =   360
      End
      Begin VB.Label lbldoc1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Particulars :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   5880
         TabIndex        =   49
         Top             =   4200
         Width           =   1065
      End
      Begin VB.Label lbldoc2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S/O :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   6540
         TabIndex        =   48
         Top             =   2160
         Width           =   450
      End
      Begin VB.Label lbldoc3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S/O :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   270
         Left            =   660
         TabIndex        =   47
         Top             =   1320
         Width           =   450
      End
      Begin VB.Label lblint 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Interest"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   390
         Left            =   3840
         TabIndex        =   46
         Top             =   4800
         Width           =   1035
      End
      Begin VB.Label lblamt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Loan Amt"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   390
         Left            =   360
         TabIndex        =   45
         Top             =   4800
         Width           =   1350
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00FFFFFF&
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   20640
         Y1              =   4680
         Y2              =   4680
      End
      Begin VB.Image Picture2 
         Height          =   4215
         Left            =   15840
         Stretch         =   -1  'True
         Top             =   480
         Width           =   3255
      End
   End
   Begin MSDataGridLib.DataGrid grid 
      Height          =   3855
      Left            =   120
      TabIndex        =   54
      Top             =   6240
      Width           =   14655
      _ExtentX        =   25850
      _ExtentY        =   6800
      _Version        =   393216
      BackColor       =   16761087
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   22
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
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
         DataField       =   ""
         Caption         =   ""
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
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00800000&
      BackStyle       =   0  'Transparent
      Caption         =   "New Customer Entry"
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
      Height          =   330
      Index           =   2
      Left            =   2880
      TabIndex        =   51
      Top             =   0
      Width           =   2415
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00800000&
      BackStyle       =   0  'Transparent
      Caption         =   "Monthly Interest"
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
      Height          =   330
      Index           =   0
      Left            =   6660
      TabIndex        =   50
      Top             =   0
      Width           =   1935
   End
End
Attribute VB_Name = "frmentry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CHKRET_Click()
If CHKRET.Value = 0 Then
TXTMON.Text = ""
TXTRETDAT.Text = ""
TXTMON.Enabled = False
TXTRETDAT.Enabled = False
ElseIf CHKRET.Value = 1 Then
TXTMON.Enabled = True
TXTRETDAT.Enabled = True
End If

End Sub

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub CMDMODIFY_Click()
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("UPDATE MINEW SET  LE='" & Trim(fmlogin.txtUser.Text) & "', RETDAT='" & TXTRETDAT.Text & "',GPH='" & TXTGPH.Text & "', SO='" & TXTSO.Text & "' , GSO='" & txtgso.Text & "' , NAME='" & TXTNAME.Text & "',ADDR='" & TXTADDR.Text & "', DET='" & txtdoc1.Text & "',AREA='" & TXTAREA.Text & "',ROOT='" & TXTROOT.Text & "',PHNO='" & TXTPH.Text & "',PIN='" & txtpin.Text & "',PHOTO='" & txtphoto.Text & "',GRNAME='" & txtgrname.Text & "',GRADDR='" & txtgraddr.Text & "',DOC1='" & txtdoc1.Text & "',DOC2='" & TXTLSO.Text & "',DOC3='" & TXTACCS.Text & "' WHERE ACNO=" & Val(txtacno.Text))
MsgBox "RECORD UPDATED !"
Call CLEAR
Call CALLGRID
cmdmodify.Enabled = False
CMDSAVE.Enabled = False
txtamt.Enabled = False
TXTINT.Enabled = False
TXTNAME.Enabled = False
End Sub

Private Sub billsetting()
BILLACNO = ""
BILLTYPE = ""
BILLNAME = ""
BILLADDR = ""
BILLHEAD = ""
BILLAMT = ""


BILLACNO = txtacno.Text
BILLTYPE = "MI"
BILLNAME = TXTNAME.Text
BILLADDR = TXTAREA.Text
BILLHEAD = "MI - NEW LOAN "
BILLAMT = Val(txtamt.Text)

End Sub

Private Sub COINDET()

End Sub


Private Sub PRN()
VOUAMOUNT = Val(txtamt.Text)
VOUNAME = TXTNAME.Text
VOUPAR = "MI NEW ACCOUNT"
VOUACNO = txtacno.Text
VOUTYPE = "MI"
VOUADDR = TXTAREA.Text

VOUDATE = txtdate.Text
Call VOUBILL.PRN
End Sub

Private Sub cmdpho_Click()

MODCG = "C"
Set frmPicturemi.mypicture = Picture1
Set Picture1.Picture = Picture2.Picture
frmPicturemi.Show vbModal


'FrmPicDS.LBLCG = "CUSTOMER"
'FrmPicDS.Caption = "MI-" & Val(txtacno)
'FrmPicDS.Show vbModal

End Sub

Private Sub CMDSAVE_Click()
On Error GoTo err
Dim rr As rdoResultset
Dim SL, SL1
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim DB1 As rdoResultset
Call COINDET
'Call billsetting
Call PRN

Set RR1 = RCC.OpenResultset("select NVL(max(slno),0) as slno from MINEW ")
If RR1("slno") <> "" Then
SL = RR1("slno") + 1
Else
SL = 1
End If
Set INS1 = RCC.OpenResultset("select NVL(max(slno),0) as slno from MIREC ")
If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
Else
SL1 = 1
End If

Set rr = RCC.OpenResultset("INSERT INTO minew VALUES(" & SL & "," & Val(txtacno.Text) & ",'" & txtdate.Text & "','MI', '" & TXTNAME.Text & "','" & TXTADDR.Text & "','" & txtdoc1.Text & "'," & Val(txtamt.Text) & "," & Val(TXTINT.Text) & ",'T','" & TXTAREA.Text & "','" & TXTROOT.Text & "','" & TXTPH.Text & "','" & txtpin.Text & "','" & txtphoto.Text & "','" & txtgrname.Text & "','" & txtgraddr.Text & "','" & txtdoc1.Text & "','" & TXTLSO.Text & "','" & TXTACCS.Text & "','" & TXTSO.Text & "','" & txtgso.Text & "','" & Trim(TXTGPH.Text) & "','" & Trim(TXTPROP.Text) & "','" & Trim(txtreg.Text) & "','" & Trim(TXTMAK.Text) & "','" & Trim(TXTRETDAT.Text) & "','" & Trim(fmlogin.txtUser.Text) & "',' ')")


If Val(txtamt.Text) > 0 Then
Set INS = RCC.OpenResultset("INSERT INTO MIREC VALUES(" & SL1 & "," & Val(txtacno.Text) & ",'MI'," & txtamt.Text & "," & Val(TXTINT.Text) & ",'" & txtdate.Text & "',0,'" & txtdate.Text & "',0,0,0," & txtamt.Text & ",'T','" & TXTNAME.Text & "','C',0,0," & txtamt.Text & "," & txtamt.Text & "," & txtamt.Text & ",'" & txtdoc1.Text & "','" & Trim(fmlogin.txtUser.Text) & "')")

Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'MI LOAN A/C',0,'" & TXTNAME.Text & "'," & SLBL & ",0," & Val(txtamt.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & txtdoc1.Text & "','" & txtdate.Text & "','MI LOAN A/C','MI LOAN A/C','" & SYSNAM & "')")

End If

If TXTCHTYPE.Text = "CH" Then
Set dep = RCC.OpenResultset("select bal from iobsb where bankname='" & TXTCHBANK.Text & "' and slno=(select NVL(MAX(SLNO),0) from iobsb where bankname='" & TXTCHBANK.Text & "')")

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
Set rr10 = RCC.OpenResultset("insert into iobsb values ('" & TXTCHDT.Text & "','MI-" & txtacno.Text & "-" & txthname.Text & "','" & txtchno.Text & "'," & Val(AAA) & ",0," & Val(BBB) & ",'" & TXTCHBANK.Text & "'," & SL & ")")
Call PRN
Set DB1 = RCC.OpenResultset("insert into daybook values (" & txtacno.Text & ",'" & txttype.Text & "'," & Val(SL) & ",'" & Trim(TXTCHBANK.Text) + "-" + Trim(txtchno.Text) & "',0," & Val(AAA) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & "MI" + "-" + Trim(txtacno.Text) & "','" & txtdate.Text & "','BANK A/C','" & TXTCHBANK.Text & "','" & SYSNAM & "')")
'End If

End If

cmdpho_Click
Call ACNO
Call AREA
Call CALLGRID
CMDSAVE.Enabled = False
cmdexit.SetFocus
If TXTCHTYPE.Text = "CH" Then
TXTCHAMT.Text = Val(txtamt.Text) - Val(txtcash.Text)
Else
formcoin.txtmainamt.Text = Val(txtamt.Text)
End If
formcoin.txtacno.Text = txtacno.Text
'formcoin.TXTTYPE.Text = TXTTYPE.Text
formcoin.Text1.Text = Val(txtamt.Text)
formcoin.RP.Caption = "Payment"
formcoin.Show
Call CLEAR

If TXTCHTYPE <> "CH" Then
formcoin.Show
Else
If Val(txtcash) > 0 Then formcoin.Show
End If

Exit Sub
err:
MsgBox err.Description
End Sub
Private Sub CLEAR()
'txtacno.Text = ""
TXTNAME.Text = ""
TXTADDR.Text = ""
'txtdocdesc.Text = ""
txtgrname.Text = ""
txtgraddr.Text = ""
txtdoc1.Text = ""
txtgso.Text = ""
TXTSO.Text = ""
TXTLSO.Text = ""
TXTACCS.Text = ""
TXTGPH.Text = ""
'txtdocdesc.Text = ""
TXTAREA.Text = ""
TXTROOT.Text = ""
txtphoto.Text = ""
txtpin.Text = ""
TXTPH.Text = ""
txtamt.Text = "_______"
TXTINT.Text = "_.__"
CHKRET.Value = 0
TXTRETDAT.Text = ""
TXTRETDAT.Enabled = False
TXTMON.Text = ""
TXTMON.Enabled = False

TXTNAME.SetFocus

End Sub

Private Sub ACNO()
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select max(acno) as acno from MINEW where type='MI' ")
If rr("acno") <> "" Then
txtacno.Text = rr("acno") + 1
Else
txtacno.Text = 1
End If
'TXTDATE.Text = Format(Date, "dd-mmm-yy")
'TXTNAME.SetFocus
End Sub


Private Sub Command1_Click()
End Sub

Private Sub DEL_Click()
Dim rr As rdoResultset

Dim i, J, k
Dim PAS
PAS = InputBox("ENTER PASSWORD ?", "PASSWORD")
If PAS = "MIKEY" Then
i = InputBox("Please enter account number :", "Delete")

k = MsgBox("Are you sure !You want to Delete acount no  " & J & " -" & i, vbOKCancel)
If k = vbOK Then



Set rr = RCC.OpenResultset("DELETE FROM miNEW WHERE ACNO=" & i & " AND TYPE='MI'")
Set rr = RCC.OpenResultset("DELETE FROM MIREC WHERE ACNO=" & i & " AND TYPE='MI'")



Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND ACHEAD='MI LOAN A/C' AND TYPE='MI LOAN A/C'")
Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND TYPE='MI LOAN A/C' AND ACHEAD='MISS INCOME A/C'")
Set rr = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND TYPE='MI EXTRA' AND ACHEAD='MI LOAN A/C'")


Call CLEAR

MsgBox "Records deleted !!!"
DELNO = Val(i)

Else

DELNO = 0
'cmdDelete.Enabled = False
End If
Else
MsgBox "WRONG PASSWORD !!", vbOKOnly
'cmdDelete.Enabled = False




End If






'Call CALLGRID
txtacno.Text = Val(i)

Call AREA
Call CALLGRID

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
Call ACNO
Call AREA
Call CALLGRID
txtdate.Text = Format(Date, "DD-MMM-YY")


End Sub
Private Sub AREA()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select DISTINCT root from minew ORDER BY ROOT")
TXTROOT.CLEAR
Do
TXTROOT.AddItem rr("root")
rr.MoveNext
Loop Until rr.EOF
End Sub

Function CALLGRID()
On Error Resume Next
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT ACNO,NAME,AREA,DAT,AMT,INT FROM minew ORDER BY acno "
CMD.CommandType = adCmdText

    Set GRID.DataSource = CMD.Execute
    GRID.Refresh
End Function

Private Sub GRID_DblClick()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from minew where acno=" & GRID.Columns(0).Text)
txtacno.Tag = rr("SLNO")
txtacno.Text = rr("acno")
TXTNAME.Text = rr("name")
TXTADDR.Text = rr("ADDR")
txtdocdesc.Text = rr("DET")
txtgrname.Text = rr("GRNAME")
txtgraddr.Text = rr("GRADDR")
txtdoc1.Text = rr("DOC1")
'TXTDOC2.Text = RR("DOC2")
TXTLSO.Text = rr("DOC2")
TXTACCS.Text = rr("DOC3")
TXTSO.Text = rr("so")
txtgso.Text = rr("Gso")
TXTGPH.Text = rr("GPH")
TXTAREA.Text = rr("AREA")
TXTROOT.Text = rr("ROOT")
txtphoto.Text = rr("PHOTO")
'I1.Picture = LoadPicture(txtphoto.Text)
txtpin.Text = rr("PIN")
TXTPH.Text = rr("PHNO")
txtamt.Text = rr("AMT")
txtamt.Enabled = True
TXTINT.Enabled = True
TXTNAME.Enabled = True
TXTINT.PromptInclude = False
TXTINT.Text = rr("INT")
TXTINT.PromptInclude = True
CMDave.Enabled = False
cmdmodify.Enabled = True
TXTPROP.Text = rr!PROP
txtreg.Text = rr!REG
TXTMAK.Text = rr!MAK
TXTRETDAT.Text = rr!RETDAT

End Sub

Private Sub TXTAMT_LostFocus()
If TXTCHTYPE.Text = "CH" Then TXTCHAMT.Text = Val(txtamt.Text) - Val(txtcash.Text)
End Sub

Private Sub TXTAREA_LostFocus()
On Local Error Resume Next
'If txtphoto.Text = " " Then
txtphoto.Text = App.path & "\PHOTOS\" & "MI-" & Val(txtacno) & ".JPG"
'End If

End Sub

Private Sub txtcash_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTCHTYPE_LostFocus()
If TXTCHTYPE.Text = "CASH" Then txtamt.SetFocus

End Sub

Private Sub txtgrname_GotFocus()
On Error Resume Next

'If txtphoto.Text = "" Then
'txtphoto.Text = "G:\DANDAM.jpg"
'End If

Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select distinct grname from minew order by grname")
txtgrname.CLEAR
Do
txtgrname.AddItem rr("grname")
rr.MoveNext
Loop Until rr.EOF


End Sub

Private Sub TXTGRNAME_LostFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from minew where grname='" & txtgrname.Text & "'")
txtgraddr.Text = rr("graddr")
'TXTDOC2.Text = RR("doc2")
txtgso.Text = rr("GSO")

End Sub

Private Sub TXTMON_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub TXTMON_LostFocus()
On Error Resume Next

Dim DT As Date
DT = txtdate.Text
TXTRETDAT.Text = Format(DateAdd("m", Val(TXTMON.Text), DateSerial(Year(DT), Month(DT), DAY(DT))), "DD-MMM-YY")

End Sub

Private Sub txtname_GotFocus()
'CMDave.Enabled = True

End Sub

Private Sub txtphoto_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
CD1.ShowOpen
txtphoto.Text = CD1.Filename
End If

End Sub

Private Sub txtphoto_LostFocus()
On Error Resume Next
I1.Picture = LoadPicture(txtphoto.Text)

End Sub

Private Sub txtregGotFocus()
On Error Resume Next

Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select distinct REG from minew order by REG")
txtreg.CLEAR
'txtgrname.AddItem "REG"
'txtgrname.AddItem "UN-REG"
Do
txtreg.AddItem rr("REG")
rr.MoveNext
Loop Until rr.EOF

End Sub
Private Sub TXTMAKGotFocus()
On Error Resume Next

Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select distinct MAK from minew order by MAK")
TXTMAK.CLEAR
'txtgrname.AddItem "REG"
'txtgrname.AddItem "UN-REG"
Do
TXTMAK.AddItem rr("MAK")
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub TXTPROP_LostFocus()
If TXTPROP.Text = "RC BOOK" Then
txtregGotFocus
Else
txtreg.CLEAR
txtreg.AddItem "REG"
txtreg.AddItem "UN-REG"
End If
End Sub

Private Sub TXTREG_LostFocus()
If TXTPROP.Text = "RC BOOK" Then
TXTMAKGotFocus
Else
TXTMAK.CLEAR
TXTMAK.AddItem "FLAT"
TXTMAK.AddItem "LAND"
End If
End Sub

Private Sub txtROOT_LostFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select DISTINCT AREA from minew WHERE ROOT='" & TXTROOT.Text & "' ORDER  BY AREA")
TXTAREA.CLEAR
Do
TXTAREA.AddItem rr("AREA")
rr.MoveNext
Loop Until rr.EOF
End Sub
