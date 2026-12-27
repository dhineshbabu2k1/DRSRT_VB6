VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMMIREC 
   BackColor       =   &H00000080&
   Caption         =   "MI RECEIPT"
   ClientHeight    =   10950
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   10950
   ScaleWidth      =   15240
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text6 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      TabIndex        =   92
      Top             =   3720
      Visible         =   0   'False
      Width           =   4095
   End
   Begin VB.TextBox TXTRETDAT 
      Appearance      =   0  'Flat
      BackColor       =   &H000000FF&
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
      Left            =   17520
      Locked          =   -1  'True
      TabIndex        =   90
      Top             =   3000
      Width           =   2295
   End
   Begin VB.TextBox TXTMAK 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Left            =   17520
      Locked          =   -1  'True
      TabIndex        =   88
      Top             =   2640
      Width           =   3135
   End
   Begin VB.TextBox TXTREG 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Left            =   17520
      Locked          =   -1  'True
      TabIndex        =   86
      Top             =   2280
      Width           =   3015
   End
   Begin VB.TextBox TXTPROP 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Left            =   17520
      Locked          =   -1  'True
      TabIndex        =   84
      Top             =   1920
      Width           =   3135
   End
   Begin VB.CommandButton CMDMSGREP 
      BackColor       =   &H00FFFFC0&
      Caption         =   "MSG REP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   13920
      Style           =   1  'Graphical
      TabIndex        =   83
      Top             =   6240
      Width           =   1095
   End
   Begin VB.TextBox TXTADDR 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      TabIndex        =   81
      Top             =   600
      Width           =   4095
   End
   Begin VB.TextBox TXTROU 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      TabIndex        =   80
      Top             =   960
      Width           =   4095
   End
   Begin VB.TextBox TXTAMT 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Left            =   16560
      Locked          =   -1  'True
      TabIndex        =   77
      Top             =   1200
      Width           =   1695
   End
   Begin VB.TextBox TXTACCS 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      TabIndex        =   76
      Top             =   480
      Width           =   1695
   End
   Begin VB.TextBox TXTLSO 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Width           =   1695
   End
   Begin VB.TextBox TXTGADDR 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Left            =   10800
      Locked          =   -1  'True
      TabIndex        =   72
      Top             =   840
      Width           =   4335
   End
   Begin VB.TextBox GPH 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Left            =   10800
      Locked          =   -1  'True
      TabIndex        =   69
      Top             =   1680
      Width           =   4335
   End
   Begin VB.TextBox GSO 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Left            =   10800
      Locked          =   -1  'True
      TabIndex        =   67
      Top             =   480
      Width           =   4335
   End
   Begin VB.CommandButton Command7 
      BackColor       =   &H00C0C0FF&
      Caption         =   "SEARCH"
      Height          =   375
      Left            =   15360
      Style           =   1  'Graphical
      TabIndex        =   64
      Top             =   5520
      Visible         =   0   'False
      Width           =   2895
   End
   Begin VB.TextBox TXTPH 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Top             =   1680
      Width           =   4095
   End
   Begin VB.TextBox TXTSO 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Top             =   120
      Width           =   4095
   End
   Begin VB.CommandButton CMDMSG 
      BackColor       =   &H00C0E0FF&
      Caption         =   "SAVE"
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
      Left            =   13920
      Style           =   1  'Graphical
      TabIndex        =   60
      Top             =   5760
      Width           =   1095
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
      Width           =   7695
   End
   Begin MSMask.MaskEdBox TXTDUEDT 
      Height          =   615
      Left            =   1560
      TabIndex        =   57
      Top             =   5760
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
      BackColor       =   &H00000080&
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
      Left            =   16560
      Locked          =   -1  'True
      TabIndex        =   51
      Top             =   840
      Width           =   1695
   End
   Begin VB.TextBox TXTGRNAME 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Left            =   10800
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
      Left            =   16320
      Locked          =   -1  'True
      TabIndex        =   47
      Top             =   7320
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
      Left            =   17400
      Locked          =   -1  'True
      TabIndex        =   44
      Top             =   6360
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
      Left            =   16320
      Locked          =   -1  'True
      TabIndex        =   42
      Top             =   4800
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox TXTDET 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      TabIndex        =   40
      Top             =   1560
      Width           =   4095
   End
   Begin VB.TextBox TXTAREA 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Top             =   1320
      Width           =   4095
   End
   Begin VB.TextBox TXTNAME 
      Appearance      =   0  'Flat
      BackColor       =   &H00000080&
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
      Width           =   3135
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFC0C0&
      Height          =   1335
      Left            =   120
      TabIndex        =   15
      Top             =   4320
      Width           =   14895
      Begin VB.TextBox TXTTTODT 
         Alignment       =   2  'Center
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
         Left            =   5040
         Locked          =   -1  'True
         TabIndex        =   30
         Top             =   600
         Width           =   1815
      End
      Begin VB.TextBox TXTTFROMDT 
         Alignment       =   2  'Center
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
         Left            =   3120
         Locked          =   -1  'True
         TabIndex        =   28
         Top             =   600
         Width           =   1935
      End
      Begin VB.TextBox TXTTOLDINT 
         Alignment       =   2  'Center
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
         Left            =   6960
         Locked          =   -1  'True
         TabIndex        =   26
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox TXTTTOTINT 
         Alignment       =   2  'Center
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
         Left            =   10200
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   600
         Width           =   1815
      End
      Begin VB.TextBox TXTTTOTAL 
         Alignment       =   2  'Center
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
         Left            =   12120
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   600
         Width           =   2535
      End
      Begin VB.TextBox TXTTDAYS 
         Alignment       =   2  'Center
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
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   20
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox TXTTNEWINT 
         Alignment       =   2  'Center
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
         Left            =   8640
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox TXTTAMT 
         Alignment       =   2  'Center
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
         Left            =   7080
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
      Connect         =   "DSN=DSNRTMF"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "DSNRTMF"
      OtherAttributes =   ""
      UserName        =   "rtMF"
      Password        =   "SAI_BABA"
      RecordSource    =   "MIREC"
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
      BackColor       =   &H00C0C0FF&
      Height          =   2175
      Left            =   3600
      TabIndex        =   12
      Top             =   2040
      Width           =   11415
      Begin VB.ComboBox TXTCOL 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         ItemData        =   "frmmirec.frx":0000
         Left            =   3720
         List            =   "frmmirec.frx":000A
         TabIndex        =   7
         Text            =   "OFF"
         Top             =   1440
         Width           =   1455
      End
      Begin VB.CommandButton CMDREM 
         BackColor       =   &H0000FF00&
         Caption         =   "REMARKS"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   8280
         Style           =   1  'Graphical
         TabIndex        =   95
         Top             =   1680
         Width           =   1095
      End
      Begin VB.CommandButton CMDPRT 
         BackColor       =   &H00FFFFC0&
         Caption         =   "PRINT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   10200
         Style           =   1  'Graphical
         TabIndex        =   94
         Top             =   1680
         Width           =   975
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
         Height          =   375
         Left            =   10200
         Style           =   1  'Graphical
         TabIndex        =   79
         Top             =   1200
         Width           =   975
      End
      Begin VB.CommandButton Command8 
         BackColor       =   &H00FFFFC0&
         Caption         =   "MIS INC"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   8280
         Style           =   1  'Graphical
         TabIndex        =   65
         Top             =   1200
         Width           =   1095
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
         Height          =   480
         Left            =   2400
         TabIndex        =   6
         Top             =   1440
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
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   53
         Top             =   600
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
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   1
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
         Left            =   9480
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   1440
         Width           =   615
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
         Height          =   660
         Left            =   6720
         MultiLine       =   -1  'True
         TabIndex        =   4
         Top             =   480
         Width           =   4455
      End
      Begin VB.CommandButton Command3 
         BackColor       =   &H00FFFFC0&
         Caption         =   "&MODIFY"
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
         Left            =   7080
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1440
         Width           =   1095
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
         Left            =   6240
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
         TabIndex        =   3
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
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1440
         Width           =   855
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
         Height          =   480
         Left            =   600
         TabIndex        =   5
         Top             =   1440
         Width           =   1215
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
         Left            =   3720
         Style           =   1  'Graphical
         TabIndex        =   2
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
         Left            =   120
         TabIndex        =   0
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "INT"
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
         Left            =   1920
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
         Caption         =   "REC"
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
         Left            =   0
         TabIndex        =   34
         Top             =   1440
         Width           =   705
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
         Left            =   240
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
         Left            =   1920
         TabIndex        =   13
         Top             =   240
         Width           =   1215
      End
   End
   Begin MSDataGridLib.DataGrid DUEGRID 
      Bindings        =   "frmmirec.frx":0018
      Height          =   3975
      Left            =   120
      TabIndex        =   35
      Top             =   6600
      Width           =   15015
      _ExtentX        =   26485
      _ExtentY        =   7011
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
      ColumnCount     =   20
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
      BeginProperty Column19 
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
            ColumnWidth     =   1620.284
         EndProperty
         BeginProperty Column19 
            Locked          =   -1  'True
            ColumnWidth     =   3435.024
         EndProperty
      EndProperty
   End
   Begin VB.Label LBLINF 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "NA"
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
      Left            =   12960
      TabIndex        =   96
      Top             =   6000
      Width           =   855
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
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
      Index           =   29
      Left            =   15240
      TabIndex        =   93
      Top             =   3720
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      Caption         =   "RETURN DATE :"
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
      Index           =   28
      Left            =   15240
      TabIndex        =   91
      Top             =   3000
      Width           =   1890
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      Caption         =   "MAK/LAND/FLAT :"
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
      Index           =   27
      Left            =   15240
      TabIndex        =   89
      Top             =   2640
      Width           =   2220
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      Caption         =   "UNREG / REG NO :"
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
      Index           =   26
      Left            =   15240
      TabIndex        =   87
      Top             =   2280
      Width           =   2160
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      Caption         =   "DOC / RC BOOK :"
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
      Index           =   25
      Left            =   15240
      TabIndex        =   85
      Top             =   1920
      Width           =   2025
   End
   Begin VB.Label A 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      Caption         =   "ROUTE :"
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
      Index           =   5
      Left            =   3600
      TabIndex        =   82
      Top             =   960
      Width           =   1200
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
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
      Left            =   15120
      TabIndex        =   78
      Top             =   1200
      Width           =   1275
   End
   Begin VB.Label A 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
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
      Left            =   15600
      TabIndex        =   75
      Top             =   480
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
      Left            =   9360
      TabIndex        =   73
      Top             =   840
      Width           =   1305
   End
   Begin VB.Label A 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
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
      Top             =   1320
      Width           =   990
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PHNO :"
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
      Left            =   9840
      TabIndex        =   70
      Top             =   1680
      Width           =   855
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
      Left            =   10080
      TabIndex        =   68
      Top             =   480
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
      Top             =   1680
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
      Width           =   1575
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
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
      Left            =   15840
      TabIndex        =   52
      Top             =   840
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
      Left            =   9360
      TabIndex        =   50
      Top             =   120
      Width           =   1305
   End
   Begin VB.Label A 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      Caption         =   "LSO :"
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
      Width           =   615
   End
   Begin VB.Image IMG 
      Height          =   3615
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
      Left            =   17640
      TabIndex        =   45
      Top             =   5880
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
      Left            =   16440
      TabIndex        =   43
      Top             =   4320
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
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
      Left            =   15240
      TabIndex        =   41
      Top             =   1560
      Width           =   1200
   End
   Begin VB.Label A 
      AutoSize        =   -1  'True
      BackColor       =   &H00000080&
      Caption         =   "ADDR :"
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
      Left            =   3720
      TabIndex        =   37
      Top             =   600
      Width           =   1065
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
Attribute VB_Name = "FRMMIREC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CMD As Command
Private Sub cmdexit_Click()
Unload Me

End Sub


Private Sub CMDMSGREP_Click()
On Error Resume Next

CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM TBLMSG WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='MI' ORDER BY GDATE,ACNO,DAT  "
CMD.CommandType = adCmdText
Set RPTMSG.DataSource = CMD.Execute
RPTMSG.Show

End Sub



Private Sub cmdok_Click()
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim DB1 As rdoResultset
Dim A, b, C
Dim bi, IP
Dim rec
Dim BAL As rdoResultset
Dim TBAL
Dim BA, TOTBAL
'Call BILLSETTING
'Call COINDET
Dim MIR As rdoResultset
Dim MIREC
If Val(TXTREC.Text) = 0 Then Exit Sub
Dim BNKSL As rdoResultset, BNKBAL As rdoResultset

If Trim(txtmsg.Text) <> "" Then
MsgBox "MESSAGE AVAILABLE. PLEASE CANCEL MESSAGE.", 16
Exit Sub
End If

Set MIR = RCC.OpenResultset("select max(BILLNO) as slno from BILLNO")
If MIR("slno") <> "" Then
MIREC = MIR("slno") + 1
Else
MIREC = 1
End If


Set INS1 = RCC.OpenResultset("select max(slno) as slno from MIREC")
If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
Else
SL1 = 1
End If
Set BAL = RCC.OpenResultset("select bal from MIREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='MI' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
Else
TBAL = 0
End If


rec = Val(TXTREC.Text)
Set rr = RCC.OpenResultset("UPDATE MIREC SET CSTS='F' WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='MI'")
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

Call BILLPRN
Set RR1 = RCC.OpenResultset("INSERT INTO MIREC VALUES(" & SL1 & "," & Val(TXTACNO.Text) & ",'MI'," & Val(BA) & "," & Val(TXTINT.Text) & ",'" & TXTTFROMDT.Text & "'," & Val(TXTREC.Text) & ",'" & TXTDATE.Text & "'," & Val(TXTTDAYS.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & TXTNAME.Text & "','C',0," & TBAL & ",0," & TBAL & "," & Val(BA) & ",'" & Text1.Text & "','" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "')")
If IP > 0 Then
Dim PR
PR = "MI - " + TXTTDAYS.Text + " - " + TXTINTEREST.Text
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'MI LOAN A/C'," & MIREC & ",'" & TXTNAME.Text & "'," & slblr & "," & Val(IP) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & " " & Trim(TXTCOL.Text) & "','MI INTEREST','" & TXTDATE.Text & "','MISS INCOME A/C','MI INTEREST','" & SYSNAM & "')")
End If
If Val(rec) > 0 Then
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'MI LOAN A/C'," & MIREC & ",'" & TXTNAME.Text & "', " & slblr & " ," & Val(rec) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & " " & Trim(TXTCOL.Text) & "','" & Trim(Text1.Text) & "','" & TXTDATE.Text & "','MI LOAN A/C','MI LOAN A/C','" & SYSNAM & "')")
End If

If Right(TXTCOL, 4) = "BANK" Then
   
   GetBankDet (Mid(TXTCOL, 1, Len(TXTCOL) - 5))
    Set BNKSL = RCC.OpenResultset("SELECT NVL(MAX(sLNO),0) AS SLNO FROM IOBSB")
    Set BNKBAL = RCC.OpenResultset("select NVL(sum(DEP-wd),0) as BAL from iobsb where bankname='" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'")
    Set DB1 = RCC.OpenResultset("insert into iobsb values ('" & TXTDATE.Text & "','" & TXTTYPE.Text & TXTACNO.Text & "','" & TXTNAME & "',0," & Val(TXTREC.Text) + Val(TXTINTAMT) & "," & BNKBAL!BAL + Val(TXTREC.Text) + Val(TXTINTAMT) & ",'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'," & BNKSL!SLNO + 1 & ")")
    Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(BNKAC) & ",'" & BNKTYP & "',0,'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "',0,0," & Val(TXTREC.Text) + Val(TXTINTAMT) & ",'" & Trim(fmlogin.txtUser) & Left(Format(Now, "HH:MM AM/PM"), 5) & "','" & TXTNAME & " " & TXTTYPE.Text & TXTACNO.Text & "','" & TXTDATE.Text & "','BANK A/C','" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "','" & SYSNAM & "')")

End If
formcoin.txtmainamt.Text = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
formcoin.Text1.Text = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
formcoin.RP.Caption = "Receipt"

CALLGRID
Command1_Click
TXTREC.Text = 0
TXTINTAMT.Text = 0
Text1.Text = ""

CMDOK.Enabled = False
CMDEXIT.SetFocus
If Right(TXTCOL, 4) <> "BANK" Then formcoin.Show 1

End Sub


Private Sub BILLPRN()
BILLAMT = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
BILLNAME = TXTNAME.Text
BILLPAR = Text1.Text
If Val(TXTREC.Text) > 0 Then BILLPAR = Trim(BILLPAR) + " Prin " + Trim(Val(TXTREC.Text))
If Val(TXTINTAMT.Text) > 0 Then BILLPAR = Trim(BILLPAR) + " Int " + Trim(Val(TXTINTAMT.Text))
BILLACNO = TXTACNO.Text
BILLTYPE = "MI"
BILLADDR = TXTAREA.Text

BILLDATE = TXTDATE.Text
Call VOUBILL.PRNBILL
End Sub
Private Sub cmdpay_Click()
With FRMMIEXTRA
.TXTNAME.Text = TXTNAME.Text
.TXTACNO = TXTACNO.Text
.txtoldbal.Text = TXTTTOTAL.Text
.TXTINT.Text = TXTINT.Text
.TXTDATE.Text = Format(Date, "DD-MMM-YY")
End With
FRMMIEXTRA.Show 1


End Sub

Private Sub CMDPRT_Click()
On Error Resume Next

CMD.CommandText = "SELECT * FROM MIREC WHERE ACNO=" & Val(TXTACNO.Text) & "   ORDER BY REPDT,SLNO"
Set REPDUETOST.DataSource = CMD.Execute
REPDUETOST.Sections(2).Controls("ACNO").Caption = Val(TXTACNO.Text)
REPDUETOST.Sections(2).Controls("NAME").Caption = TXTNAME.Text
REPDUETOST.Sections(2).Controls("FROMDT").Caption = "ALL"
REPDUETOST.Sections(2).Controls("TODT").Caption = "ALL"
REPDUETOST.Sections(2).Controls("ADDR").Caption = TXTADDR.Text
REPDUETOST.Sections(5).Controls("ACTBAL").Caption = TXTTAMT.Text
REPDUETOST.Sections(5).Controls("INTBAL").Caption = TXTTTOTINT.Text

REPDUETOST.Sections(2).Controls("crtype").Caption = "MI REPORT"

REPDUETOST.Show

End Sub

Private Sub CMDREM_Click()
On Error Resume Next
If Val(TXTACNO.Text) = 0 Then Exit Sub
Dim rr As rdoResultset, INPT
If CMDREM.BackColor = vbRed Then
Set rr = RCC.OpenResultset("select * from MINEW where acno=" & Val(TXTACNO.Text))
MsgBox rr!REM, 32
Else
INPT = InputBox("PLEASE ENTER REMARKS!", "REMARKS")
    If INPT = "" Then Exit Sub
Set rr = RCC.OpenResultset("UPDATE MINEW SET REM='" & INPT & "' where acno=" & Val(TXTACNO.Text))
MsgBox "REMARKS ADDED", 32
CMDREM.BackColor = vbRed
End If

End Sub

'Private Sub billsetting()
'BILLACTYPE = ""
'BILLACNO = ""
'BILLTYPE = ""
'BILLNAME = ""
'BILLADDR = ""
'BILLHEAD = ""
'billamt = ""
'
'
'BILLACTYPE = "MI REC"
'BILLACNO = txtacno.Text
'BILLTYPE = ""
'BILLNAME = txtname.Text
'BILLADDR = TXTAREA.Text
'BILLHEAD = "MI RECEIPT"
'billamt = Val(TXTREC.Text)
'Call AMTINWORDS.amtcal
'Call MDLBILL.BILLGEN
'End Sub
Private Sub Command2_Click()
'On Error Resume Next
Call Command1_Click
With FRMMIEXTRA
.TXTNAME.Text = TXTNAME.Text
.TXTACNO = TXTACNO.Text
.txtoldbal.Text = TXTTTOTAL.Text
.TXTINT.Text = TXTINT.Text
.TXTDATE.Text = Format(Date, "DD-MMM-YY")
End With
FRMMIEXTRA.Show
End Sub

Private Sub Command1_Click()
On Error Resume Next

Dim rr As rdoResultset
Dim A, b, C, D, e
Dim act
Dim ADT As Date
Dim TDT As Date
Dim X, Y, Z
Set rr = RCC.OpenResultset("SELECT * FROM MIREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND CSTS='C'")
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
e = Round(Val(act) * C * D)
TXTTDAYS.Text = D
TXTTNEWINT.Text = e
TXTTAMT.Text = act
TXTTOLDINT.Text = rr("BALINT")
TXTTFROMDT.Text = Format(ADT, "DD-MMM-YY")
TXTTTODT.Text = Format(TDT, "DD-MMM-YY")
TXTTTOTINT.Text = Round(Val(TXTTOLDINT.Text) + Val(TXTTNEWINT.Text))
TXTTTOTAL.Text = Round(Val(TXTTAMT.Text) + Val(TXTTTOTINT.Text))
CMDOK.Enabled = True
TXTREC.Enabled = True
'Command2.SetFocus

End Sub

Private Sub Command3_Click()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from minew where acno=" & Val(TXTACNO.Text))
With frmentry
.TXTACNO.Tag = rr("SLNO")
.TXTACNO.Text = rr("acno")
.TXTNAME.Text = rr("name")
.TXTADDR.Text = rr("ADDR")
'.txtdocdesc.Text = RR("DET")
.txtgrname.Text = rr("GRNAME")
.txtgraddr.Text = rr("GRADDR")
.txtdoc1.Text = rr("DOC1")
.TXTLSO.Text = rr("DOC2")
.TXTACCS.Text = rr("DOC3")
.TXTSO.Text = rr("SO")
.txtgso.Text = rr("GSO")
.TXTGPH.Text = rr("gph")
.TXTAREA.Text = rr("AREA")
.TXTROOT.Text = rr("ROOT")
.txtphoto.Text = rr("PHOTO")
.I1.Picture = LoadPicture(txtphoto.Text)
.txtpin.Text = rr("PIN")
.TXTPH.Text = rr("PHNO")
.TXTAMT.Text = rr("AMT")
.TXTINT.PromptInclude = False
.TXTINT.Text = rr("INT")
.TXTPROP.Text = rr!PROP
.txtreg.Text = rr!REG
.TXTMAK.Text = rr!MAK
.TXTRETDAT.Text = rr!RETDAT
.TXTLE.Text = rr!le
.TXTINT.PromptInclude = True
.CMDSAVE.Enabled = False
.cmdmodify.Enabled = True
.Show
End With


End Sub

Private Sub Command4_Click()
Dim A As String
A = TXTTYPE.Text + " - " + TXTACNO.Text + " - MI INT PAID"

Me.MousePointer = 11
frmmis.CBOCODE.Text = "INT PAID"
frmmis.txtbillno = TXTACNO.Text
frmmis.txtlno.Text = TXTNAME.Text
frmmis.TXTTYPE.Text = "MI"
frmmis.txtpar.Text = "MI INT PAID"
frmmis.Show
frmmis.TXTAMT.SetFocus
frmmis.txtbillno = TXTACNO.Text
Me.MousePointer = 1

End Sub

Private Sub Command5_Click()
Dim rr As rdoResultset
Dim DB1 As rdoResultset
Dim b
Set rr = RCC.OpenResultset("SELECT * FROM MIREC WHERE ACNO=10 AND TYPE='MI'  ORDER BY SLNO")
Do
b = (b + rr("PAY")) - (rr("REC") - rr("intpaid"))
Set DB1 = RCC.OpenResultset("UPDATE MIREC SET BAL=" & b & ",BALANCE =" & b & " WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "' AND REPDT='" & Format(rr("REPDT"), "DD-MMM-YY") & "' AND PAY=" & rr("PAY") & " AND REC=" & rr("REC"))
rr.MoveNext
Loop Until rr.EOF


End Sub

Private Sub CMDMSG_Click()
On Error Resume Next
If Trim(txtmsg.Text) = "" Then Exit Sub
'Dim RR As rdoResultset
Dim SL, i, INF

Dim RR1 As rdoResultset
i = MsgBox(Trim(txtmsg.Text) + ". You want to enter new message !", vbOKCancel, "Message")
If i = vbOK Then
'Set RR = RCC.OpenResultset("SELECT MAX(SLNO) AS SLNO FROM MSG ")
'If RR("SLNO") <> "" Then
'SL = RR("SLNO") + 1
'Else
'SL = 1
'End If
INF = InputBox("ENTER INFORMED PERSON NAME !! (DRS/DSG/VEN/VK/SD)")

If INF = "DRS" Then
Else
Exit Sub
End If
Set RR1 = RCC.OpenResultset("UPDATE TBLMSG SET STS='F' WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='MI'")
Set RR1 = RCC.OpenResultset("insert into tblmsG  values(" & Val(TXTACNO.Text) & ",'MI','" & TXTDATE.Text & "','" & txtmsg.Text & "','T','" & Format(TXTDUEDT.Text, "DD-MMM-YY") & "','" & TXTNAME.Text & "','" & INF & "','" & fmlogin.txtUser & "')")

'Set RR1 = RCC.OpenResultset("INSERT INTO MSG VALUES(" & SL & "," & Val(TXTACNO.Text) & ",'MI','" & TXTDUEDT.Text & "','" & txtmsg.Text & "')")
MsgBox "MESSAGE SAVED !!"
CMDMSG.BackColor = vbRed
Else
Set RR1 = RCC.OpenResultset("UPDATE TBLMSG SET STS='F' WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='MI'")
MsgBox "MESSAGE CANCELLED !!", 32
txtmsg.Text = ""
CMDMSG.BackColor = vbGreen
End If
End Sub

Private Sub Command7_Click()
FRMSER.TXTTYPE.Caption = "MI"
FRMSER.Show

End Sub

Private Sub Command8_Click()
frmmisINCOME.CBOCODE.Text = "EXTRA INT"
frmmisINCOME.txtbillno.Text = TXTACNO.Text
frmmisINCOME.txtlno.Text = TXTNAME.Text
frmmisINCOME.TXTTYPE.Text = "MI"
frmmisINCOME.txtpar.Text = "EXTRA INTEREST"
frmmisINCOME.Show
frmmisINCOME.TXTAMT.SetFocus

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
TXTDATE.Text = Format(Date, "DD-MMM-YY")
Call CALLGRID
CMDOK.Enabled = False
TXTREC.Enabled = False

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
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO FROM MIREC WHERE STS='T' AND CSTS='C' AND BAL=0")
Do
Set RR1 = RCC.OpenResultset("UPDATE MINEW SET STS='F' WHERE ACNO=" & rr("ACNO"))
Set RR2 = RCC.OpenResultset("UPDATE MIREC SET STS='F' WHERE ACNO=" & rr("ACNO"))
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub FRMSEA_Click()
FRMSEARCHMI.Show
End Sub

Private Sub TXTACNO_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txtacno_LostFocus()
On Error Resume Next
Dim Pic As String
Dim rr As rdoResultset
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
txtgso.Text = ""
GPH.Text = ""
txtgaddr.Text = ""
TXTLSO.Text = ""
TXTACCS.Text = ""
TXTINT.Text = ""
TXTAMT.Text = ""
txtgrname.Text = ""
TXTGRAREA.Text = ""
Set rr = RCC.OpenResultset("select * from MINEW where acno=" & Val(TXTACNO.Text))
TXTNAME.Text = rr("NAME")
TXTTYPE.Text = rr("TYPE")
TXTADDR.Text = rr("ADDR")
TXTAREA.Text = rr("AREA")
TXTROU.Text = rr("ROOT")
TXTAMT.Text = rr("AMT")
TXTINTEREST.Text = rr("INT")
TXTDET.Text = rr("DET")
TXTSO.Text = rr("SO")
TXTPH.Text = rr("PHNO")


TXTINT.Text = rr("INT")
txtgrname.Text = rr("GRNAME")
'GSO.Text = RR("DOC2")
GSO.Text = rr("GSO")
txtgaddr.Text = rr("GrADDR")
GPH.Text = rr("GPH")

TXTGRAREA.Text = rr("DOC2")
TXTLSO.Text = rr!doc2
TXTACCS.Text = rr!doc3
TXTPROP.Text = rr!PROP
txtreg.Text = rr!REG
TXTMAK.Text = rr!MAK
TXTRETDAT.Text = rr!RETDAT
CMDREM.BackColor = vbGreen

If rr!REM <> " " Then CMDREM.BackColor = vbRed

CALLGRID
'pic = RR("photo")
img.Picture = LoadPicture("")
img.Picture = LoadPicture(App.path & "\PHOTOS\MI-" & Val(TXTACNO) & ".jpg")
txtmsg.Text = ""
CMDMSG.BackColor = vbGreen
'Set u = RCC.OpenResultset("SELECT nvl(MAX(SLNO),0) AS SL FROM MSG WHERE ACNO=" & TXTACNO.Text & " AND TYPE='MI'")
Set uu = RCC.OpenResultset("SELECT * FROM TBLMSG WHERE ACNO=" & TXTACNO.Text & " AND TYPE='MI' ORDER BY GDATE DESC")
TXTDUEDT.Text = Format(uu("GDATE"), "DD-MMM-YY")
txtmsg.Text = uu("MSG")
LBLINF.Caption = uu!INF
If uu.EOF = False Then CMDMSG.BackColor = vbRed

End Sub

Private Sub CALLGRID()
On Error Resume Next
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText
CMD.CommandText = "SELECT ACTDT,PAY,TOTAL,REC,REPDT,DAYS,INTPAID,BALINT,BAL,USR,DET FROM MIREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='MI'   ORDER BY SLNO"

'CMD.CommandText = "SELECT ACTDT,ACTAMT,REC,REPDT,DAYS,BALINT,INTPAID,BALANCE FROM MIREC WHERE ACNO=" & Val(txtacno.Text) & " AND TYPE='MI'   ORDER BY SLNO"
    Set DUEGRID.DataSource = CMD.Execute
   

    DUEGRID.Refresh
End Sub

Private Sub TXTINTAMT_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTINTAMT_LostFocus()
If Val(TXTINTAMT.Text) > Val(TXTTTOTINT.Text) Then
MsgBox "PLEASE CHECK YOUR INTEREST !!"
TXTINTAMT.Text = 0
End If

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
If Val(TXTTAMT.Text) >= Val(TXTREC.Text) Then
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

