VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FRMJLNEW 
   BackColor       =   &H00C0E0FF&
   Caption         =   "Jewel Loan"
   ClientHeight    =   10950
   ClientLeft      =   180
   ClientTop       =   465
   ClientWidth     =   15120
   LinkTopic       =   "Form2"
   ScaleHeight     =   10950
   ScaleWidth      =   15120
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.TextBox txttype 
      Height          =   495
      Left            =   13800
      TabIndex        =   69
      Text            =   "JL"
      Top             =   120
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.FileListBox File1 
      Height          =   2625
      Left            =   0
      TabIndex        =   68
      Top             =   7080
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.PictureBox Picture3 
      Height          =   2055
      Left            =   13800
      ScaleHeight     =   1995
      ScaleWidth      =   1515
      TabIndex        =   66
      Top             =   7200
      Visible         =   0   'False
      Width           =   1575
      Begin VB.PictureBox Picture1 
         AutoRedraw      =   -1  'True
         Height          =   5535
         Left            =   -1440
         ScaleHeight     =   5475
         ScaleWidth      =   6075
         TabIndex        =   67
         Top             =   -1440
         Width           =   6135
      End
   End
   Begin VB.TextBox TXTTIME 
      Height          =   285
      Left            =   2640
      TabIndex        =   50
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
      TabIndex        =   42
      Text            =   "Text1"
      Top             =   1920
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   -120
      TabIndex        =   41
      Text            =   "Text2"
      Top             =   1680
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text3 
      Height          =   495
      Left            =   0
      TabIndex        =   40
      Text            =   "Text3"
      Top             =   5160
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox Text4 
      Height          =   495
      Left            =   0
      TabIndex        =   39
      Text            =   "Text4"
      Top             =   360
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text5 
      Height          =   495
      Left            =   0
      TabIndex        =   38
      Text            =   "Text5"
      Top             =   1560
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text6 
      Height          =   495
      Left            =   0
      TabIndex        =   37
      Text            =   "Text6"
      Top             =   5640
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox Text7 
      Height          =   495
      Left            =   0
      TabIndex        =   36
      Text            =   "Text7"
      Top             =   2160
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text8 
      Height          =   495
      Left            =   0
      TabIndex        =   35
      Text            =   "Text8"
      Top             =   4800
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox Text9 
      Height          =   495
      Left            =   -360
      TabIndex        =   34
      Text            =   "Text9"
      Top             =   3000
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   0
      MultiLine       =   -1  'True
      TabIndex        =   33
      Top             =   3360
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Height          =   495
      Left            =   0
      TabIndex        =   32
      Text            =   "Text1"
      Top             =   1680
      Visible         =   0   'False
      Width           =   1695
   End
   Begin MSMask.MaskEdBox TXTDATE 
      Height          =   495
      Left            =   10560
      TabIndex        =   54
      Top             =   0
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   873
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   8421504
      ForeColor       =   14737632
      MaxLength       =   11
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##-???-####"
      PromptChar      =   "_"
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H00E0E0E0&
      Height          =   5295
      Left            =   360
      TabIndex        =   43
      Top             =   720
      Width           =   19695
      Begin VB.TextBox TXTTOTQTY 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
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
         Height          =   435
         Left            =   6840
         TabIndex        =   84
         Text            =   " "
         Top             =   3120
         Width           =   735
      End
      Begin VB.TextBox TXTTOTGRM 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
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
         Height          =   435
         Left            =   8520
         TabIndex        =   81
         Text            =   " "
         Top             =   3120
         Width           =   855
      End
      Begin VB.CommandButton CMDADD 
         BackColor       =   &H00C0C0FF&
         Caption         =   "Add"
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
         Left            =   9480
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   2640
         Width           =   1095
      End
      Begin VB.TextBox TXTQTY 
         BackColor       =   &H00C0FFC0&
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
         Left            =   6840
         TabIndex        =   13
         Top             =   2640
         Width           =   735
      End
      Begin VB.ComboBox TXTIT 
         BackColor       =   &H00C0FFC0&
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
         Left            =   6840
         TabIndex        =   12
         Top             =   2160
         Width           =   3735
      End
      Begin VB.TextBox TXTINTRS 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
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
         Height          =   555
         Left            =   4440
         TabIndex        =   77
         Text            =   " "
         Top             =   4680
         Width           =   855
      End
      Begin VB.TextBox TXTGPH 
         BackColor       =   &H00C0FFC0&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   435
         Left            =   6840
         MaxLength       =   20
         TabIndex        =   18
         Top             =   3600
         Width           =   3735
      End
      Begin VB.ComboBox txtgrname 
         BackColor       =   &H00C0FFC0&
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
         Left            =   6840
         TabIndex        =   11
         Top             =   1680
         Width           =   3735
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         Height          =   4455
         Left            =   19440
         TabIndex        =   70
         Top             =   360
         Visible         =   0   'False
         Width           =   3735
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
            ItemData        =   "FRMJLNEW.frx":0000
            Left            =   1200
            List            =   "FRMJLNEW.frx":000A
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   480
            Width           =   2295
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
            ItemData        =   "FRMJLNEW.frx":0018
            Left            =   1200
            List            =   "FRMJLNEW.frx":0025
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   1200
            Width           =   2295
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
            Height          =   540
            Left            =   1200
            TabIndex        =   22
            Top             =   2040
            Width           =   2295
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
            Height          =   540
            Left            =   1320
            TabIndex        =   24
            Top             =   3600
            Width           =   1575
         End
         Begin MSMask.MaskEdBox TXTCHDT 
            Height          =   495
            Left            =   1320
            TabIndex        =   23
            Top             =   2880
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   873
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
            TabIndex        =   75
            Top             =   600
            Width           =   645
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
            Left            =   240
            TabIndex        =   74
            Top             =   2280
            Width           =   780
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
            Left            =   360
            TabIndex        =   73
            Top             =   3000
            Width           =   750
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
            TabIndex        =   72
            Top             =   1320
            Width           =   675
         End
         Begin VB.Label Label10 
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
            Left            =   360
            TabIndex        =   71
            Top             =   3600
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
         Left            =   9480
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1200
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox TXTACCS 
         BackColor       =   &H00C0FFC0&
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
         Top             =   4200
         Width           =   1455
      End
      Begin VB.TextBox TXTLSO 
         BackColor       =   &H00C0FFC0&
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
         Left            =   8040
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   4680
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
         Left            =   9360
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   4680
         Width           =   1215
      End
      Begin VB.TextBox txtpin 
         BackColor       =   &H00C0FFC0&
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
         Left            =   3600
         TabIndex        =   26
         Top             =   4680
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
         BackColor       =   &H00C0FFC0&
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
         BackColor       =   &H00C0FFC0&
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
         Left            =   6840
         TabIndex        =   7
         Text            =   "txtroot"
         Top             =   120
         Width           =   3735
      End
      Begin VB.ComboBox txtarea 
         BackColor       =   &H00C0FFC0&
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
         Left            =   6840
         TabIndex        =   8
         Text            =   "txtarea"
         Top             =   600
         Width           =   3735
      End
      Begin VB.TextBox txtgraddr 
         BackColor       =   &H00C0FFC0&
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
         Height          =   465
         Left            =   12240
         TabIndex        =   17
         Text            =   "AA"
         Top             =   4680
         Visible         =   0   'False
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
         Left            =   6720
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   4680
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
         Left            =   5400
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   4680
         Width           =   1215
      End
      Begin VB.TextBox TXTGSO 
         BackColor       =   &H00C0FFC0&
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
         Left            =   12240
         TabIndex        =   16
         Text            =   "AA"
         Top             =   4200
         Visible         =   0   'False
         Width           =   3735
      End
      Begin VB.TextBox TXTSO 
         BackColor       =   &H00C0FFC0&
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
         Top             =   1200
         Width           =   3735
      End
      Begin VB.TextBox txtdoc1 
         BackColor       =   &H00C0FFC0&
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
         Left            =   6840
         TabIndex        =   19
         Text            =   " "
         Top             =   4080
         Width           =   3735
      End
      Begin VB.TextBox txtphoto 
         BackColor       =   &H00C0FFC0&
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
         Left            =   6840
         Locked          =   -1  'True
         TabIndex        =   9
         Text            =   " "
         Top             =   1200
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.TextBox txtph 
         BackColor       =   &H00C0FFC0&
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
         TabIndex        =   31
         Text            =   " "
         Top             =   120
         Width           =   3735
      End
      Begin VB.TextBox txtname 
         BackColor       =   &H00C0FFC0&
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
         Top             =   600
         Width           =   3735
      End
      Begin MSMask.MaskEdBox TXTAMT 
         Height          =   495
         Left            =   1320
         TabIndex        =   25
         Top             =   4680
         Width           =   1335
         _ExtentX        =   2355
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
      Begin MSDataGridLib.DataGrid DG 
         Bindings        =   "FRMJLNEW.frx":0038
         Height          =   4935
         Left            =   14040
         TabIndex        =   83
         Top             =   240
         Width           =   5655
         _ExtentX        =   9975
         _ExtentY        =   8705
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
      Begin MSMask.MaskEdBox TXTGRM 
         Height          =   375
         Left            =   8520
         TabIndex        =   14
         Top             =   2640
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         _Version        =   393216
         BackColor       =   12648384
         ForeColor       =   8388608
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##.##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total  :"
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
         TabIndex        =   82
         Top             =   3120
         Width           =   630
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Quantity :"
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
         Left            =   5775
         TabIndex        =   80
         Top             =   2640
         Width           =   900
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Grams :"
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
         Left            =   7680
         TabIndex        =   79
         Top             =   2700
         Width           =   720
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Jewel Name :"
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
         Left            =   5505
         TabIndex        =   78
         Top             =   2160
         Width           =   1215
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Present Value :"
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
         Left            =   5400
         TabIndex        =   76
         Top             =   3600
         Width           =   1365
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
         TabIndex        =   65
         Top             =   4260
         Width           =   645
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "M BILL :"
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
         Left            =   435
         TabIndex        =   64
         Top             =   4200
         Width           =   795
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
         TabIndex        =   63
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
         Left            =   6120
         TabIndex        =   62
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
         TabIndex        =   61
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
         Left            =   6240
         TabIndex        =   60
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
         TabIndex        =   59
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
         TabIndex        =   58
         Top             =   720
         Width           =   660
      End
      Begin VB.Label lblgrname 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Old Loan Date :"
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
         Left            =   5325
         TabIndex        =   57
         Top             =   1680
         Width           =   1440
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
         Left            =   10680
         TabIndex        =   56
         Top             =   4800
         Visible         =   0   'False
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
         Left            =   6135
         TabIndex        =   55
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
         Left            =   11880
         TabIndex        =   53
         Top             =   240
         Width           =   810
      End
      Begin VB.Image I1 
         Height          =   4215
         Left            =   10680
         Stretch         =   -1  'True
         Top             =   600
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
         TabIndex        =   51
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
         Left            =   5640
         TabIndex        =   48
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
         Left            =   11700
         TabIndex        =   47
         Top             =   4200
         Visible         =   0   'False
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
         TabIndex        =   46
         Top             =   1320
         Width           =   450
      End
      Begin VB.Label lblint 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "INT :"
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
         Left            =   2760
         TabIndex        =   45
         Top             =   4680
         Width           =   480
      End
      Begin VB.Label lblamt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Loan Amt :"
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
         Left            =   240
         TabIndex        =   44
         Top             =   4800
         Width           =   1005
      End
      Begin VB.Image Picture2 
         Height          =   4215
         Left            =   10680
         Stretch         =   -1  'True
         Top             =   600
         Width           =   3255
      End
   End
   Begin MSDataGridLib.DataGrid grid 
      Height          =   3855
      Left            =   360
      TabIndex        =   52
      Top             =   6120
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
      Caption         =   "Jewel Loan Entry"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Index           =   0
      Left            =   6210
      TabIndex        =   49
      Top             =   0
      Width           =   2835
   End
End
Attribute VB_Name = "FRMJLNEW"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CMDADD_Click()
On Local Error Resume Next
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim INS As rdoResultset
Dim RESP
RESP = MsgBox("Are You Sure Add", vbYesNo, "Jewel Name")
If RESP = vbNo Or Trim(TXTIT.Text) = "" Then Exit Sub
Set RR = RCC.OpenResultset("select nvl(max(slno),0)+1 as SL from JLDET ")
Set RR1 = RCC.OpenResultset("select nvl(max(slno),0)+1 as CSL,nvl(SUM(QTY),0)+1 as Q1,nvl(SUM(GRM),0)+1 as G1 from JLDET WHERE acno=" & Val(TXTACNO))
Set INS = RCC.OpenResultset("insert into JLDET values (" & RR!SL & "," & RR1!CSL & "," & Val(TXTACNO.Text) & ",'" & TXTIT.Text & "'," & Val(TXTQTY.Text) & "," & Val(TXTGRM.Text) & ",'T')")

TXTTOTQTY.Text = RR1!Q1
TXTTOTGRM.Text = RR1!G1
TXTIT.Text = ""
TXTQTY.Text = ""
TXTGRM.Text = "00.00"

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM JLDET WHERE ACNO=" & Val(TXTACNO.Text) & " ORDER BY CSLNO "
CMD.CommandType = adCmdText

    Set DG.DataSource = CMD.Execute
    DG.Refresh

End Sub

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub CMDMODIFY_Click()
On Local Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("UPDATE JLNEW SET   GPH='" & TXTGPH & "', SO='" & TXTSO.Text & "' , GSO='" & TXTGSO.Text & "' , NAME='" & TXTNAME.Text & "',ADDR='" & txtaddr.Text & "', DET='" & txtdoc1.Text & "',AREA='" & TXTAREA.Text & "',ROOT='" & txtroot.Text & "',PHNO='" & TXTPH.Text & "',PIN='" & txtpin.Text & "',PHOTO='" & txtphoto.Text & "',GRNAME='" & TXTGRNAME.Text & "',GRADDR='" & txtgraddr.Text & "',DOC1='" & txtdoc1.Text & "',DOC2='" & TXTLSO.Text & "',DOC3='" & TXTACCS.Text & "' WHERE acno=" & Val(TXTACNO))
MsgBox "RECORD UPDATED !"
Call CLEAR
Call CALLGRID
cmdmodify.Enabled = False
cmdsave.Enabled = False
TXTAMT.Enabled = False
TXTINT.Enabled = False
TXTNAME.Enabled = False
End Sub

Private Sub billsetting()
BILLACNO = ""
BILLTYPE = ""
BILLNAME = ""
BILLADDR = ""
BILLHEAD = ""
billamount = ""


BILLACNO = TXTACNO.Text
BILLTYPE = "JL"
BILLNAME = TXTNAME.Text
BILLADDR = TXTAREA.Text
BILLHEAD = "JL - NEW LOAN "
billamount = Val(TXTAMT.Text)

End Sub

Private Sub COINDET()

End Sub


Private Sub PRN()
VOUAMOUNT = Val(TXTAMT.Text)
VOUNAME = TXTNAME.Text
VOUPAR = "JL NEW ACCOUNT"
VOUACNO = TXTACNO.Text
VOUTYPE = "JL"
VOUADDR = TXTAREA.Text

VOUDATE = txtdate.Text
Call VOUBILL.PRN
End Sub

Private Sub cmdpho_Click()
On Local Error Resume Next
'TypAcNum = TXTTYPE & txtacno
'frmPictureMod.Show vbModal
'txtphoto.Text = PICLOC
'txthtel.SetFocus
FrmPicDS.LBLCG = "CUSTOMER"
FrmPicDS.Caption = TXTTYPE & Val(TXTACNO)
FrmPicDS.Show vbModal
End Sub

Private Sub CMDSAVE_Click()
On Error GoTo ERR
Dim RR As rdoResultset
Dim SL, SL1
Dim INS As rdoResultset
Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim DAY As rdoResultset
Call COINDET
'Call billsetting
Call PRN
Call BILLPRN

Set RR1 = RCC.OpenResultset("select nvl(max(slno),0) as slno from JLNEW ")
'If RR1("slno") <> "" Then
SL = RR1("slno") + 1
'Else
'SL = 1
'End If
Set INS1 = RCC.OpenResultset("select nvl(max(slno),0) as slno from JLNEW ")
'If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
'Else
'SL1 = 1
'End If

Set RR = RCC.OpenResultset("INSERT INTO JLnew VALUES(" & SL & "," & Val(TXTACNO.Text) & ",'" & txtdate.Text & "','JL', '" & TXTNAME.Text & "','" & txtaddr.Text & "','" & txtdoc1.Text & "'," & Val(TXTAMT.Text) & "," & Val(TXTINT.Text) & ",'T','" & TXTAREA.Text & "','" & txtroot.Text & "','" & TXTPH.Text & "','" & txtpin.Text & "','" & txtphoto.Text & "','" & TXTGRNAME.Text & "','" & txtgraddr.Text & "','" & txtdoc1.Text & "','" & TXTLSO.Text & "','" & TXTACCS.Text & "','" & TXTSO.Text & "','" & TXTGSO.Text & "','" & Trim(TXTGPH.Text) & "','0','0','0','" & NWDT & "','0','0')")


If Val(TXTAMT.Text) > 0 Then
Set INS = RCC.OpenResultset("INSERT INTO JLREC VALUES(" & SL1 & "," & Val(TXTACNO.Text) & ",'JL'," & TXTAMT.Text & "," & TXTINT.Text & ",'" & txtdate.Text & "',0,'" & txtdate.Text & "',0,0," & Val(TXTINTRS.Text) & "," & TXTAMT.Text & ",'T','" & TXTNAME.Text & "','C',0,0," & TXTAMT.Text & "," & TXTAMT.Text & "," & TXTAMT.Text & ",'" & txtdoc1.Text & "','0')")
'Set R1 = RCC.OpenResultset("INSERT INTO JLREC VALUES(" & SL1 & "," & Val(txtacno.Text) & ",'JL'," & Val(BA) & "," & Val(TXTINT.Text) & ",'" & TXTTFROMDT.Text & "'," & Val(TXTREC.Text) & ",'" & TXTDATE.Text & "'," & Val(TXTTDAYS.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & txtname.Text & "','C',0," & TBAL & ",0," & TBAL & "," & Val(BA) & ",'" & Text1.Text & "')")

Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'JL LOAN A/C',0,'" & TXTNAME.Text & "'," & SLBL & ",0," & Val(TXTAMT.Text) & ",'" & fmlogin.txtUser.Text & Left(Format(Now, "HH:MM AM/PM"), 5) & "','" & txtdoc1.Text & "','" & txtdate.Text & "','JL LOAN A/C','JL LOAN A/C','" & SYSNAM & "')")
    If Val(TXTINTRS.Text) > 0 Then
'
'    Set RR1 = RCC.OpenResultset("INSERT INTO JLREC VALUES(" & SL1 & "," & Val(txtacno.Text) & ",'JL'," & Val(BA) & "," & Val(TXTINT.Text) & ",'" & TXTTFROMDT.Text & "'," & Val(TXTREC.Text) & ",'" & TXTDATE.Text & "'," & Val(TXTTDAYS.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & txtname.Text & "','C',0," & TBAL & ",0," & TBAL & "," & Val(BA) & ",'" & Text1.Text & "')")
'    PR = "JL - " + TXTTDAYS.Text & " - " & TXTINTEREST.Text
    Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'JL LOAN A/C',0,'" & TXTNAME.Text & "'," & SLBL & "," & Val(TXTINTRS.Text) & ",0,'" & fmlogin.txtUser.Text & Left(Format(Now, "HH:MM AM/PM"), 5) & "','NEW A/C INT','" & txtdate.Text & "','MISS INCOME A/C','JL INT','" & SYSNAM & "')")
    End If
End If

If TXTCHTYPE.Text = "CH" Then
Set dep = RCC.OpenResultset("select bal from iobsb where bankname='" & TXTCHBANK.Text & "' and slno=" & SL1 & "")

Dim IO, OI, KK, FF, HH
Dim AAA, BBB, ccc, ddd

If dep("BAL") <> "" Then
AAA = Val(TXTACTAMT.Text) - (Val(TXTDOCCHARGE.Text) + Val(TXTINT.Text) + Val(txtcash.Text))
If Val(AAA) > Val(dep("BAL")) Then
MsgBox "Check Bank Balance"
Exit Sub
Else
BBB = Val(dep("BAL")) - Val(AAA)
End If

Else
MsgBox "Check Bank Balance"
Exit Sub
Set rr10 = RCC.OpenResultset("insert into iobsb values ('" & TXTCHDT.Text & "','DF - " & TXTACNO.Text & "','" & TXTCHNO.Text & "'," & Val(AAA) & ",0," & Val(BBB) & ",'" & TXTCHBANK.Text & "'," & SL & ")")
Call PRN
Set DAY = RCC.OpenResultset("insert into daybook values (" & TXTACNO.Text & ",'" & TXTTYPE.Text & "'," & Val(SL) & ",'" & Trim(TXTCHBANK.Text) + "-" + Trim(TXTCHNO.Text) & "'," & slblr & "," & Val(AAA) & ",0,'" & fmlogin.txtUser.Text & "','" & "JL" + "-" + Trim(TXTACNO.Text) & "','" & txtdate.Text & "','BANK A/C','" & TXTCHBANK.Text & "','" & SYSNAM & "')")
End If

End If

cmdpho_Click
Call ACNO
Call AREA
Call CALLGRID
cmdsave.Enabled = False
CMDEXIT.SetFocus
'formcoin.txtmainamt.Text = Val(TXTAMT.Text) - Val(TXTINTRS.Text)
'formcoin.txtacno.Text = txtacno.Text
''formcoin.TXTTYPE.Text = TXTTYPE.Text
'formcoin.Text1.Text = Val(TXTAMT.Text) - Val(TXTINTRS.Text)
'formcoin.RP.Caption = "Payment"
'formcoin.Show
formcomcoin.txtmainamt.Text = Val(TXTAMT.Text) - Val(TXTINTRS.Text)
formcomcoin.Text1.Text = Val(TXTAMT.Text) - Val(TXTINTRS.Text)
formcomcoin.RP.Caption = "Payment"
formcomcoin.TXTTYPE = TXTTYPE.Text
formcomcoin.TXTACNO = TXTACNO.Text
Call CLEAR
formcomcoin.Show

Exit Sub
ERR:
MsgBox ERR.Description
End Sub
Private Sub BILLPRN()
BILLAMT = Val(TXTINTRS.Text)
BILLNAME = TXTNAME.Text
BILLPAR = "JL INT"
BILLACNO = TXTACNO.Text
BILLTYPE = "JL"
BILLADDR = TXTAREA.Text

BILLDATE = txtdate.Text
Call VOUBILL.PRNBILL
End Sub
Private Sub CLEAR()
'txtacno.Text = ""
TXTNAME.Text = ""
txtaddr.Text = ""
'txtdocdesc.Text = ""
TXTGRNAME.Text = ""
'txtgraddr.Text = ""
txtdoc1.Text = ""
'TXTGSO.Text = ""
TXTSO.Text = ""
TXTLSO.Text = ""
TXTACCS.Text = ""
TXTGPH.Text = ""
'txtdocdesc.Text = ""
TXTAREA.Text = ""
txtroot.Text = ""
txtphoto.Text = ""
txtpin.Text = ""
TXTPH.Text = ""
TXTAMT.Text = "_______"
TXTINT.Text = "_.__"
TXTNAME.SetFocus

End Sub

Private Sub ACNO()
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select max(acno) as acno from JLNEW where type='JL' ")
If RR("acno") <> "" Then
TXTACNO.Text = RR("acno") + 1
Else
TXTACNO.Text = 1
End If
'TXTDATE.Text = Format(Date, "dd-mmm-YYYY")
'TXTNAME.SetFocus
End Sub


Private Sub Command1_Click()
End Sub

Private Sub DEL_Click()
Dim RR As rdoResultset

Dim i, J, k
Dim PAS
PAS = InputBox("ENTER PASSWORD ?", "PASSWORD")
If PAS = "JLKEY" Then
i = InputBox("Please enter account number :", "Delete")

k = MsgBox("Are you sure !You want to Delete acount no  " & J & " -" & i & "", vbOKCancel)
If k = vbOK Then

Set RR = RCC.OpenResultset("DELETE FROM JLNEW WHERE ACNO=" & i & " AND TYPE='JL'")
Set RR = RCC.OpenResultset("DELETE FROM JLREC WHERE ACNO=" & i & " AND TYPE='JL'")
Set RR = RCC.OpenResultset("DELETE FROM JLdet WHERE ACNO=" & i & " ")
Set RR = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND ACHEAD='JL LOAN A/C' AND TYPE='JL LOAN A/C'")
Set RR = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND TYPE='JL LOAN A/C' AND ACHEAD='MISS INCOME A/C'")
Set RR = RCC.OpenResultset("DELETE FROM daybook WHERE ACNO=" & i & " AND TYPE='JL EXTRA' AND ACHEAD='JL LOAN A/C'")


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
TXTACNO.Text = Val(i)

Call AREA
Call CALLGRID

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
Call ACNO
Call AREA
Call CALLGRID
txtdate.Text = Format(Date, "DD-MMM-YYYY")
TXTCHTYPE.Text = "CASH"
Call txtITGotFocus
End Sub
Private Sub AREA()
On Local Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select DISTINCT root from JLnew ORDER BY ROOT")
txtroot.CLEAR
Do
txtroot.AddItem RR("root")
RR.MoveNext
Loop Until RR.EOF
End Sub

Function CALLGRID()
On Local Error Resume Next
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT ACNO,NAME,AREA,DAT,AMT,INT FROM JLnew ORDER BY acno "
CMD.CommandType = adCmdText

    Set grid.DataSource = CMD.Execute
    grid.Refresh
End Function

Private Sub grid_DblClick()
On Local Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select * from JLnew where acno=" & grid.Columns(0).Text & "")
TXTACNO.Tag = RR("SLNO")
TXTACNO.Text = RR("acno")
TXTNAME.Text = RR("name")
txtaddr.Text = RR("ADDR")
txtdocdesc.Text = RR("DET")
TXTGRNAME.Text = RR("GRNAME")
txtgraddr.Text = RR("GRADDR")
txtdoc1.Text = RR("DOC1")
'TXTDOC2.Text = RR("DOC2")
TXTLSO.Text = RR("DOC2")
TXTACCS.Text = RR("DOC3")
TXTSO.Text = RR("so")
TXTGSO.Text = RR("Gso")
TXTGPH.Text = RR("GPH")
TXTAREA.Text = RR("AREA")
txtroot.Text = RR("ROOT")
txtphoto.Text = RR("PHOTO")
I1.Picture = LoadPicture(txtphoto.Text)
txtpin.Text = RR("PIN")
TXTPH.Text = RR("PHNO")
TXTAMT.Text = RR("AMT")
TXTAMT.Enabled = True
TXTINT.Enabled = True
TXTNAME.Enabled = True
TXTINT.PromptInclude = False
TXTINT.Text = RR("INT")
TXTINT.PromptInclude = True
CMDave.Enabled = False
cmdmodify.Enabled = True

End Sub

Private Sub TXTAREA_LostFocus()

If txtphoto.Text = " " Then
txtphoto.Text = "D:\DANDAM.jpg"
End If

End Sub

Private Sub TXTCHTYPE_LostFocus()
If TXTCHTYPE.Text = "CASH" Then cmdsave.SetFocus
End Sub

Private Sub TXTGPH_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub TXTGRM_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtgrname_GotFocus()
On Local Error Resume Next

If txtphoto.Text = "" Then
txtphoto.Text = "D:\DANDAM.jpg"
End If

Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select distinct grname from JLnew order by grname")
TXTGRNAME.CLEAR
Do
TXTGRNAME.AddItem RR("grname")
RR.MoveNext
Loop Until RR.EOF


End Sub
Private Sub txtITGotFocus()
On Local Error Resume Next

Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select distinct IT from JLDET order by IT")
TXTIT.CLEAR
Do
TXTIT.AddItem RR("IT")
RR.MoveNext
Loop Until RR.EOF


End Sub

Private Sub TXTGRNAME_LostFocus()
On Local Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select * from JLnew where grname='" & TXTGRNAME.Text & "'")
txtgraddr.Text = RR("graddr")
'TXTDOC2.Text = RR("doc2")
TXTGSO.Text = RR("GSO")

End Sub

Private Sub txtint_LostFocus()
TXTINTRS.Text = 0
If Val(TXTAMT.Text) = 0 Then Exit Sub
TXTINTRS.Text = Val(TXTAMT.Text) * (Val(TXTINT.Text) / 100)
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
On Local Error Resume Next
I1.Picture = LoadPicture(txtphoto.Text)

End Sub

Private Sub TXTQTY_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtROOT_LostFocus()
On Local Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select DISTINCT AREA from JLnew WHERE ROOT='" & txtroot.Text & "' ORDER  BY AREA")
TXTAREA.CLEAR
Do
TXTAREA.AddItem RR("AREA")
RR.MoveNext
Loop Until RR.EOF
End Sub
