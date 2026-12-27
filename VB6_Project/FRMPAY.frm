VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMPAY 
   BackColor       =   &H00C0C0C0&
   Caption         =   "RF"
   ClientHeight    =   7950
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   13.5
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   7950
   ScaleWidth      =   11880
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame3 
      BackColor       =   &H00C0C0C0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3855
      Left            =   360
      TabIndex        =   55
      Top             =   240
      Width           =   9495
      Begin VB.TextBox txtinterest 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000000&
         Height          =   480
         Left            =   7680
         Locked          =   -1  'True
         TabIndex        =   78
         TabStop         =   0   'False
         Top             =   2400
         Width           =   1455
      End
      Begin VB.CommandButton cmdint 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Interest"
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
         Left            =   2880
         MaskColor       =   &H00800000&
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox txtinst 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000000&
         Height          =   480
         Left            =   7680
         Locked          =   -1  'True
         TabIndex        =   76
         TabStop         =   0   'False
         Top             =   3000
         Width           =   1455
      End
      Begin VB.TextBox txttotal 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000000&
         Height          =   480
         Left            =   4800
         Locked          =   -1  'True
         TabIndex        =   74
         TabStop         =   0   'False
         Top             =   3000
         Width           =   1695
      End
      Begin VB.TextBox txtprinciple 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000000&
         Height          =   480
         Left            =   4800
         Locked          =   -1  'True
         TabIndex        =   72
         TabStop         =   0   'False
         Top             =   2400
         Width           =   1695
      End
      Begin VB.TextBox txtint 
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   4
         Text            =   " "
         Top             =   1680
         Width           =   1455
      End
      Begin VB.TextBox txtpay 
         BackColor       =   &H00E0E0E0&
         BeginProperty DataFormat 
            Type            =   1
            Format          =   """$""#,##0.00;(""$""#,##0.00)"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   2
         EndProperty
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
         Left            =   1200
         TabIndex        =   3
         Text            =   "0"
         Top             =   1200
         Width           =   1455
      End
      Begin VB.TextBox txtacno 
         BackColor       =   &H00E0E0E0&
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   1200
         TabIndex        =   0
         Text            =   " "
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox txtwit 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   64
         Text            =   " "
         Top             =   2280
         Width           =   2535
      End
      Begin VB.TextBox txtreg 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   63
         Text            =   " "
         Top             =   2760
         Width           =   2535
      End
      Begin VB.TextBox txtmake 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   62
         Text            =   " "
         Top             =   3240
         Width           =   2535
      End
      Begin VB.TextBox txtname 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   4800
         Locked          =   -1  'True
         TabIndex        =   58
         Text            =   " "
         Top             =   240
         Width           =   3615
      End
      Begin VB.TextBox txtaddr 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000000&
         Height          =   975
         Left            =   4800
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   57
         Text            =   "FRMPAY.frx":0000
         Top             =   720
         Width           =   3615
      End
      Begin VB.TextBox txtarea 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000000&
         Height          =   420
         Left            =   4800
         Locked          =   -1  'True
         TabIndex        =   56
         Text            =   " "
         Top             =   1800
         Width           =   3615
      End
      Begin MSMask.MaskEdBox txtdate 
         Height          =   375
         Left            =   1200
         TabIndex        =   1
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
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
         Mask            =   "##-&&&-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Int :"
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
         Left            =   6960
         TabIndex        =   79
         Top             =   2400
         Width           =   435
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ins :"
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
         Left            =   6960
         TabIndex        =   77
         Top             =   3120
         Width           =   465
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tot :"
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
         Left            =   4200
         TabIndex        =   75
         Top             =   3000
         Width           =   465
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Prn :"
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
         Left            =   4200
         TabIndex        =   73
         Top             =   2400
         Width           =   510
      End
      Begin VB.Label LINT 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Int :"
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
         Left            =   720
         TabIndex        =   71
         Top             =   1680
         Width           =   375
      End
      Begin VB.Label lblpay 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " Amount :"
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
         TabIndex        =   70
         Top             =   1200
         Width           =   960
      End
      Begin VB.Label lblacno 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A/C No :"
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
         Left            =   240
         TabIndex        =   69
         Top             =   240
         Width           =   870
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date :"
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
         TabIndex        =   68
         Top             =   720
         Width           =   630
      End
      Begin VB.Label l1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Wit :"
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
         Left            =   360
         TabIndex        =   67
         Top             =   2280
         Width           =   465
      End
      Begin VB.Label l3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Make :"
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
         TabIndex        =   66
         Top             =   3240
         Width           =   705
      End
      Begin VB.Label l2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Reg :"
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
         Left            =   240
         TabIndex        =   65
         Top             =   2760
         Width           =   570
      End
      Begin VB.Label l4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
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
         Left            =   3960
         TabIndex        =   61
         Top             =   240
         Width           =   750
      End
      Begin VB.Label l5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Addr :"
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
         Left            =   4080
         TabIndex        =   60
         Top             =   720
         Width           =   630
      End
      Begin VB.Label l6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area :"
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
         Left            =   4080
         TabIndex        =   59
         Top             =   1800
         Width           =   630
      End
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "A/C Report"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11040
      Style           =   1  'Graphical
      TabIndex        =   54
      Top             =   1920
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton cmdpost 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Post"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10680
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   53
      Top             =   1320
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton cmdmsg 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Message"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10920
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   52
      Top             =   1680
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton CMDINTPAID 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Int Paid"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6840
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   51
      Top             =   4200
      Width           =   1455
   End
   Begin VB.TextBox TXTNB 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5760
      TabIndex        =   50
      Text            =   "0"
      Top             =   600
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox TXTTIME 
      Height          =   495
      Left            =   7920
      TabIndex        =   49
      Text            =   "Text1"
      Top             =   360
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.CommandButton cmdmonint 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Monthly Int"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10440
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   720
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox summiss 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3000
      TabIndex        =   48
      Text            =   "Text1"
      Top             =   6240
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1200
      TabIndex        =   47
      Text            =   "Text1"
      Top             =   7920
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtsum 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1200
      MultiLine       =   -1  'True
      TabIndex        =   46
      Top             =   6480
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t9 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5880
      TabIndex        =   45
      Text            =   "Text9"
      Top             =   7680
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t8 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6240
      TabIndex        =   44
      Text            =   "Text8"
      Top             =   7680
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t7 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   360
      TabIndex        =   43
      Text            =   "Text7"
      Top             =   7320
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t5 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4200
      TabIndex        =   42
      Text            =   "Text5"
      Top             =   7920
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t4 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7680
      TabIndex        =   41
      Text            =   "Text4"
      Top             =   7560
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t3 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6720
      TabIndex        =   40
      Text            =   "Text3"
      Top             =   7560
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox t2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4200
      TabIndex        =   39
      Text            =   "Text2"
      Top             =   6240
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox words 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   840
      TabIndex        =   38
      Text            =   "Text1"
      Top             =   7440
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.CommandButton CMDEXTRA 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Extra Amt"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2400
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4200
      Width           =   1575
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   3240
      Top             =   7320
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
      Connect         =   "DSN=DSNRF"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "DSNRF"
      OtherAttributes =   ""
      UserName        =   "RF"
      Password        =   "SAI_BABA"
      RecordSource    =   "FINMAIN"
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
      Bindings        =   "FRMPAY.frx":0002
      Height          =   4575
      Left            =   120
      TabIndex        =   37
      Top             =   4800
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   8070
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14737632
      HeadLines       =   1
      RowHeight       =   19
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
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
      ColumnCount     =   19
      BeginProperty Column00 
         DataField       =   "ACNO"
         Caption         =   "ACNO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "dd-MMM-yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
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
      BeginProperty Column02 
         DataField       =   "AREA"
         Caption         =   "AREA"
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
         DataField       =   "ACTDT"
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
      BeginProperty Column04 
         DataField       =   "ACTINT"
         Caption         =   "ACTINT"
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
      BeginProperty Column06 
         DataField       =   "REPDT"
         Caption         =   "REPDT"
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
      BeginProperty Column07 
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
      BeginProperty Column08 
         DataField       =   "ACT"
         Caption         =   "PAYMENT"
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
         DataField       =   "REPAMT"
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
      BeginProperty Column10 
         DataField       =   "ACTAMT"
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
      BeginProperty Column11 
         DataField       =   "INT"
         Caption         =   "NEW INT"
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
         DataField       =   "BUF"
         Caption         =   "OLD INT"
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
         DataField       =   "TOTAMT"
         Caption         =   "TOTAMT"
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
      BeginProperty Column15 
         DataField       =   "NETTOT"
         Caption         =   "NETTOT"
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
      BeginProperty Column17 
         DataField       =   "NETBAL"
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
      BeginProperty Column18 
         DataField       =   "PSTS"
         Caption         =   "PSTS"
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
            ColumnWidth     =   915.024
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   959.811
         EndProperty
         BeginProperty Column04 
            Object.Visible         =   0   'False
            ColumnWidth     =   915.024
         EndProperty
         BeginProperty Column05 
            Object.Visible         =   0   'False
            ColumnWidth     =   464.882
         EndProperty
         BeginProperty Column06 
            Object.Visible         =   -1  'True
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   750.047
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   1094.74
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   1170.142
         EndProperty
         BeginProperty Column10 
            Object.Visible         =   -1  'True
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   945.071
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   959.811
         EndProperty
         BeginProperty Column13 
            Object.Visible         =   0   'False
            ColumnWidth     =   824.882
         EndProperty
         BeginProperty Column14 
            Object.Visible         =   0   'False
            ColumnWidth     =   1665.071
         EndProperty
         BeginProperty Column15 
            Object.Visible         =   0   'False
            ColumnWidth     =   1665.071
         EndProperty
         BeginProperty Column16 
            ColumnWidth     =   1065.26
         EndProperty
         BeginProperty Column17 
         EndProperty
         BeginProperty Column18 
            Object.Visible         =   0   'False
            ColumnWidth     =   464.882
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdsearch 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Search"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10440
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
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
      Left            =   4560
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   4200
      Width           =   1695
   End
   Begin VB.CommandButton cmdsave 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   720
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4200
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
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   4800
      TabIndex        =   11
      Text            =   "0 "
      Top             =   7800
      Visible         =   0   'False
      Width           =   615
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
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   3240
      TabIndex        =   10
      Text            =   "0"
      Top             =   7320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtactamt 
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
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   8520
      Locked          =   -1  'True
      TabIndex        =   29
      Text            =   " "
      Top             =   8040
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      Caption         =   "Payment Amount"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   255
      Left            =   1080
      TabIndex        =   23
      Top             =   7080
      Width           =   10575
      Begin VB.TextBox Text4 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   840
         TabIndex        =   36
         Text            =   "Text1"
         Top             =   0
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.TextBox txtbuf 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         TabIndex        =   35
         Text            =   "Text1"
         Top             =   720
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.TextBox txtact 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   720
         TabIndex        =   34
         Text            =   "Text1"
         Top             =   360
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.TextBox txtmiss 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   0
         TabIndex        =   33
         Text            =   "Text1"
         Top             =   840
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.TextBox txttot 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   0  'None
         BeginProperty DataFormat 
            Type            =   1
            Format          =   """$""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   2
         EndProperty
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
         Height          =   375
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   27
         Text            =   " "
         Top             =   4080
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtlastdt 
         BackColor       =   &H00800000&
         BorderStyle     =   0  'None
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "d MMM yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   3
         EndProperty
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
         Height          =   255
         Left            =   7560
         Locked          =   -1  'True
         TabIndex        =   24
         Text            =   " "
         Top             =   4320
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.TextBox txtrem 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   0  'None
         BeginProperty DataFormat 
            Type            =   1
            Format          =   """$""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   2
         EndProperty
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
         Height          =   375
         Left            =   8640
         Locked          =   -1  'True
         TabIndex        =   21
         Text            =   " "
         Top             =   4080
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.TextBox txtcurint 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   0  'None
         BeginProperty DataFormat 
            Type            =   1
            Format          =   """$""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   2
         EndProperty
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
         Height          =   375
         Left            =   5640
         Locked          =   -1  'True
         TabIndex        =   20
         Text            =   " "
         Top             =   4080
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtday 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   0  'None
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0;(0)"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   1
         EndProperty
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
         Height          =   375
         Left            =   3960
         Locked          =   -1  'True
         TabIndex        =   18
         Text            =   " "
         Top             =   4080
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtbal 
         BackColor       =   &H00800000&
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
         Height          =   255
         Left            =   7560
         Locked          =   -1  'True
         TabIndex        =   17
         Text            =   " "
         Top             =   4680
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.Line Line5 
         BorderColor     =   &H00FFFFFF&
         BorderStyle     =   3  'Dot
         X1              =   4320
         X2              =   4320
         Y1              =   0
         Y2              =   3960
      End
      Begin VB.Label lbltot 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Amount"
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
         Height          =   240
         Left            =   8400
         TabIndex        =   28
         Top             =   3120
         Visible         =   0   'False
         Width           =   1380
      End
      Begin VB.Label lblrem1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Remaining"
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
         Height          =   240
         Left            =   8760
         TabIndex        =   26
         Top             =   3240
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.Label lbllastdt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Last Payment Date :"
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
         Height          =   240
         Left            =   5040
         TabIndex        =   25
         Top             =   4320
         Visible         =   0   'False
         Width           =   2085
      End
      Begin VB.Label lblrem 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Balance"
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
         Height          =   240
         Left            =   8880
         TabIndex        =   22
         Top             =   3480
         Visible         =   0   'False
         Width           =   870
      End
      Begin VB.Label lblday 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "No of Days"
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
         Height          =   240
         Left            =   4080
         TabIndex        =   19
         Top             =   3480
         Visible         =   0   'False
         Width           =   1170
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   10560
         Y1              =   3840
         Y2              =   3840
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00FFFFFF&
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   10560
         Y1              =   3960
         Y2              =   3960
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00FFFFFF&
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   10800
         Y1              =   5400
         Y2              =   5400
      End
      Begin VB.Line Line4 
         BorderColor     =   &H00FFFFFF&
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   10560
         Y1              =   5280
         Y2              =   5280
      End
      Begin VB.Label lblint 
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
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   6120
         TabIndex        =   16
         Top             =   3600
         Visible         =   0   'False
         Width           =   900
      End
      Begin VB.Label lblbal 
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
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   6120
         TabIndex        =   15
         Top             =   4680
         Visible         =   0   'False
         Width           =   990
      End
      Begin VB.Label lblarea 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area :"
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
         Height          =   240
         Left            =   5160
         TabIndex        =   14
         Top             =   2040
         Width           =   630
      End
      Begin VB.Label lbladdr 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Address :"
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
         Height          =   240
         Left            =   4800
         TabIndex        =   13
         Top             =   840
         Width           =   1005
      End
      Begin VB.Label lblname 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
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
         Height          =   240
         Left            =   5040
         TabIndex        =   12
         Top             =   480
         Width           =   750
      End
   End
   Begin VB.Image img 
      Height          =   3855
      Left            =   10200
      Stretch         =   -1  'True
      Top             =   240
      Width           =   3855
   End
   Begin VB.Label Label6 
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
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   4560
      TabIndex        =   32
      Top             =   7800
      Visible         =   0   'False
      Width           =   690
   End
   Begin VB.Label Label5 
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
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   3360
      TabIndex        =   31
      Top             =   8400
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label lblactamt 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Actual Amount :"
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
      Left            =   6960
      TabIndex        =   30
      Top             =   8640
      Visible         =   0   'False
      Width           =   1605
   End
End
Attribute VB_Name = "FRMPAY"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CMD As Command
Dim RE As rdoEnvironment
Dim RCC As rdoConnection

Private Sub cmddetails_Click()
Me.MousePointer = 11
frmacper.Show
Me.MousePointer = 1
End Sub




Private Sub cmdexit_Click()
Unload Me
'main.Show




End Sub


Private Sub CMDEXTRA_Click()
Me.MousePointer = 11
FRMEXTRA.Show
FRMEXTRA.TXTACNO.Text = Val(TXTACNO.Text)
FRMEXTRA.TXTPAY.SetFocus
Me.MousePointer = 1
End Sub

Private Sub cmdint_Click()
Dim STR As String

Call cal1
STR = "select * from finmain where acno=" & Val(TXTACNO.Text) & " AND PSTS='P' order by ACTdt,REPDT"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh
cmdint.Enabled = False
End Sub

Private Sub cmdint_GotFocus()
On Error GoTo ERR

Dim RR As rdoResultset
    
Set RR = RCC.OpenResultset("select * from tblmsg where acno=" & Val(TXTACNO.Text) & "")

If Val(TXTACNO.Text) = Val(RR("acno")) Then
cmdmsg.BackColor = vbRed
End If
Exit Sub
ERR:
If ERR.Number = 40009 Then
cmdmsg.BackColor = &HE0E0E0
End If
End Sub

Private Sub CMDINTPAID_Click()
Dim A As String
A = TXTACNO.Text + " - MI INTPAID"

Me.MousePointer = 11
'frmmis.CBOCODE.Text = "INT PAID"
frmmis.TXTBILLNO.Text = Val(TXTACNO.Text)
frmmis.TXTTYPE.Text = "MI"
frmmis.TXTLNO.Text = TXTNAME.Text
frmmis.TXTPAR.Text = A
frmmis.Show
frmmis.TXTAMT.SetFocus

Me.MousePointer = 1

End Sub

Private Sub cmdmonint_Click()
Dim BAL, i, C, E, f, G, J, P, q, r, H As Currency
Dim X, Y, Z, D
Dim dat As Date
Dim INBAL As rdoResultset
Dim MAINUP As rdoResultset
Dim RR As rdoResultset
Me.MousePointer = 11
P = 0
q = 0
r = 0
Dim upd As rdoResultset
Dim CASH As rdoResultset
Dim newc As rdoResultset
Dim AAA As rdoResultset
Dim A
Dim B
A = InputBox("ENTER PASSWORD !!")
If A = "KEY" Then
Me.MousePointer = 11
Set AAA = RCC.OpenResultset("select * from finance WHERE BALANCE>0", rdOpenDynamic)
AAA.MoveFirst
Do

Set RR = RCC.OpenResultset("select * from finmain where acno=" & AAA("acno") & " and sts='C'", rdOpenStatic)
TXTBUF.Text = RR("BUF")
i = 0
G = 0
H = 0
BAL = 0
RR.MoveFirst
Do Until RR.EOF
Text4.Text = Format(RR("ACTDT"), "DD-MMM-YY")
X = 12
Y = 30
Z = 100
A = X * Y * Z
B = 12 * RR("ACTINT")

C = B / A
D = DateDiff("d", RR("ACTDT"), TXTDATE.Text)

E = Val(RR("ACTamt")) * C * D

f = E + Val(RR("ACTamt"))
H = H + Val(RR("ACTamt"))
Dim NB, tm
TXTNB.Text = Val(RR("NETBAL"))
NB = Val(TXTNB.Text) + Round(Val(E))
tm = Round(RR("BUF") + Val(E))
i = f - Val(TXTPAY.Text)
'Set newc = RCc.OpenResultset("update FINMAIN set nettot=nettot+" & Round(Val(f)) & " , int= " & Round(Val(E)) & ",DAYS=" & Val(D) & ", psts='P',netbal=" & NB & " ,repamt=0 ,repdt=" & "'" & txtdate.Text & "',totamt=" & Round(Val(f)) & ",name=" & "'" & AAA("NAME") & "',area=" & "'" & AAA("AREA") & "',actamt=" & Val(H) & ",actint=" & rr("ACTINT") & ",sts='C',buf=" & tm & " WHERE ACNO=" & rr("ACNO") & " and sts='C' ")
Set upd = RCC.OpenResultset("UPDATE FINMAIN SET PSTS='P', DAYS=" & Val(D) & ", int= " & Round(Val(E)) & ", NETBAL=" & Round(Val(f)) + Val(TXTBUF.Text) & ",totamt=" & Round(Val(f)) + Val(TXTBUF.Text) & ", sts='C',nettot=nettot+" & Val(f) & "  WHERE ACNO=" & RR("ACNO") & " and sts='C' AND ACTAMT=" & RR("ACTAMT") & " AND ACTDT=" & "'" & Text4.Text & "' ")


i = i + f
G = G + E

RR.MoveNext
Text4.Text = " "
TXTNB.Text = ""
NB = ""
E = 0
f = 0
Loop
AAA.MoveNext
Loop Until AAA.EOF

Me.MousePointer = 1
MsgBox "Process Over", vbOKOnly
Unload Me
Else
MsgBox "SORRY, WRONG ENTRY !!", vbOKOnly
TXTACNO.SetFocus
End If

Me.MousePointer = 1

End Sub

Private Sub cmdprn_Click()
Call PRINT_BILL
End Sub

Private Sub cmdprn1_Click()
Call PRINT_BILL1

End Sub

Private Sub CMDMSG_Click()
On Error GoTo ERR
Dim RR As rdoResultset
Dim rr1 As rdoResultset

Dim i, k
Dim J
Set RR = RCC.OpenResultset("select msg from tblmsg where acno=" & Val(TXTACNO.Text) & " and type='MI'")
J = RR("msg")
i = MsgBox(J + "You want to enter new message !", vbOKCancel, "Message")
If i = vbOK Then
k = InputBox("Enter new message", "Message")
Set rr1 = RCC.OpenResultset("update tblmsg set msg=" & "'" & k & "',dat=" & "'" & TXTDATE.Text & "' where acno=" & Val(TXTACNO.Text) & " and type='MI'")
End If

Exit Sub
ERR:
k = InputBox("Enter new message", "Message")
If k <> "" Then
Set rr1 = RCC.OpenResultset("insert into tblmsG (acno,type,dat,msg) values(" & Val(TXTACNO.Text) & ",'MI'," & "'" & TXTDATE.Text & "'," & "'" & k & "')")
End If



End Sub

Private Sub cmdpost_Click()
Dim A
FRMADDR.Command1.Enabled = False

FRMADDR.List1.AddItem Val(TXTACNO.Text)
FRMADDR.CBOTYPE.Text = "MI"
 FRMADDR.Show
End Sub
Private Sub PRN1()
Dim RR As rdoResultset

Printer.PaperSize = 127
amountinrupees = Val(TXTPAY.Text)
Call amtinwords.PINT
Set RR = RCC.OpenResultset("select max(blno) as blno from bill where type='R'")
If RR("BLNO") <> "" Then
SLBL = RR("BLNO") + 1
Else
SLBL = 1
End If

Printer.FontName = "VERANDA"
Printer.FontSize = 18
Printer.Print "             RT AUTO TRADERS                                          "
Printer.FontSize = 10
Printer.Print "                     No: 54/1,Thiruveallur Road, Uthukottai - 602 026.                       "
Printer.FontSize = 10
Printer.Print "                              Ph No : 9585213213,9791315939"
Printer.FontSize = 16
Printer.Print "                                CASH BILL                                                            "
Printer.FontSize = 12
Printer.Print "_________________________________________________________________________________"
Printer.Print "DI A/C NO : " & TXTACNO.Text & "           Bill No :  " & SLBL & "           Date : " & Format(TXTDATE.Text, "dd-mmm-yy") & "     "

Printer.Print "_________________________________________________________________________________"
'Printer.Print "                                                                                "
'Printer.FontSize = 14
Printer.FontSize = 10
Printer.Print
Printer.Print "Name         : " & TXTNAME.Text & ", " & TXTAREA.Text & " "
Printer.Print "Particulars  :  MI RECEIPT"

Printer.FontSize = 14
Printer.FontName = " VERDANA"
Printer.Print


Printer.Print "Rupees : " & TXTPAY.Text & " "
Printer.FontSize = 10
Printer.Print "         ( " & suma & " )"
'Printer.FontSize = 12
Printer.FontBold = False
'Printer.Print "( " & suma & ")"
Printer.Print
Printer.Print
Printer.Print "Authorized Signature                                               Customer Signature"
Printer.Print
Printer.Print "========================================================================================================="
Printer.Print
Printer.EndDoc

Set RR = RCC.OpenResultset("UPDATE BILL SET BLNO=" & SLBL & " WHERE TYPE='R'")

End Sub
Private Sub cmdSave_Click()
'On Error GoTo err
Dim UPD22 As rdoResultset

Dim RR As rdoResultset
Dim MA As rdoResultset
Dim STR As String
Dim billamt As rdoResultset
Dim billint As rdoResultset
Dim m As rdoResultset
Dim MAP, MAI



Dim A, B, C
Call cal
'formcoin.txtmainamt.Text = 0
'formcoin.txtmainamt.Text = Val(TXTPAY.Text)
'formcoin.txtacno.Text = txtacno.Text
'formcoin.txttype.Text = "MI"
'formcoin.txtpar.Text = "MI-RECEIPT"
'formcoin.RP.Caption = "Receipt"
'formcoin.txtname.Text = "FRMPAY"
Call PRN1
Set RR = RCC.OpenResultset("INSERT INTO LOANREP VALUES(" & TXTACNO.Text & "," & "'" & TXTNAME.Text & "'," & "'" & TXTAREA.Text & "'," & TXTINT.Text & "," & txtactamt.Text & "," & TXTBAL.Text & "," & "'" & txtlastdt.Text & "'," & "'" & TXTDATE.Text & "'," & TXTPAY.Text & "," & TXTDAY.Text & "," & TXTCURINT.Text & "," & TXTREM.Text & ",'T'," & "'" & Val(TXTTOT.Text) & "')")
Dim DAY As rdoResultset
Dim DAY1 As rdoResultset

Set m = RCC.OpenResultset("select max(slno) as max from repbill1 where type='BMI' ")
If m("max") <> "" Then
MAP = m("max") + 1
Else
MAP = 1
End If

Set MA = RCC.OpenResultset("select max(slno) as max from repbill1 where type='BMISS'")
If MA("max") <> "" Then
MAI = MA("max") + 1
Else
MAI = 1
End If
If A > 0 Then
Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'MI INTEREST'," & Val(TXTLNO.Text) & "," & "'" & TXTNAME.Text & "'," & MAI & "," & Val(TXTMISS.Text) & ",0,'T','MI INTEREST'," & "'" & TXTDATE.Text & "','MISS INCOME A/C','MI INTEREST')")
Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'MI LOAN A/C'," & Val(TXTLNO.Text) & "," & "'" & TXTNAME.Text & "'," & MAP & "," & Val(A) & ",0,'T',''," & "'" & TXTDATE.Text & "','MI LOAN A/C','MI LOAN A/C')")
'Set billamt = rc.OpenResultset("insert into repbill values(" & Val(MAP) & ",'BMIP'," & "'" & txtname.Text & "'," & "'" & txtaddr.Text & "','MI PRINCIPLE'," & "'" & txtdate.Text & "'," & Val(A) & "," & "'" & suma.Text & "','B'," & Val(txtacno.Text) & ",'MI')")
ElseIf A <= 0 Then
Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'MI INTEREST'," & Val(TXTLNO.Text) & "," & "'" & TXTNAME.Text & "'," & MAI & "," & Val(TXTPAY.Text) & ",0,'T','MI INTEREST'," & "'" & TXTDATE.Text & "','MISS INCOME A/C','MI INTEREST')")
'Set billint = rc.OpenResultset("insert into repbill values(" & Val(MAI) & ",'BMII'," & "'" & txtname.Text & "'," & "'" & txtaddr.Text & "','MI INTEREST'," & "'" & txtdate.Text & "'," & Val(txtpay.Text) & "," & "'" & txtsum.Text & "','B'," & Val(txtacno.Text) & ",'MI')")

End If

If Val(TXTMISS.Text) > 0 And Val(A) > 0 Then
Printer.PaperSize = 127
End If
Call CLR
TXTACNO.SetFocus

STR = "select * from finmain where acno=" & Val(TXTACNO.Text) & " AND PSTS='P' order by ACTdt,REPDT"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh
L1.Visible = False
L2.Visible = False
L3.Visible = False
L4.Visible = False
L5.Visible = False
L6.Visible = False
img.Refresh

''formcoin.Show

Exit Sub
ERR:
MsgBox "Sorry ! Wrong entry !! ", vbOKOnly, "KAT FC"
TXTPAY.Text = ""
TXTPAY.SetFocus
End Sub
Private Sub PRINT_BILL()
Dim MA As rdoResultset
Dim m
Dim RR As rdoResultset

Set MA = RCC.OpenResultset("select max(slno) as max from repbill where type='BMII' AND TYP='MI' AND STS='B'")
m = MA("MAX")
Set CMD = New Command
CMD.ActiveConnection = DE.CN
CMD.CommandText = "select * from repbill where SLNO=" & m & "  AND TYP='MI' AND TYPE='BMII'"
CMD.CommandType = adCmdText
Set repbill3.DataSource = CMD.Execute
repbill3.Show
Exit Sub
End Sub
Private Sub PRINT_BILL1()
Dim MA As rdoResultset
Dim m
Dim RR As rdoResultset

Set MA = RCC.OpenResultset("select max(slno) as max from repbill where type='BMIP' AND TYP='MI' AND STS='B'")
m = MA("MAX")
Set CMD = New Command
CMD.ActiveConnection = DE.CN
CMD.CommandText = "select * from repbill where SLNO=" & m & " AND TYP='MI' AND TYPE='BMIP'"
CMD.CommandType = adCmdText
Set repbill3.DataSource = CMD.Execute
repbill3.Show
Exit Sub
End Sub



Private Sub CMDSEARCH_Click()
Me.MousePointer = 11
FRMAREA1.Show
Me.MousePointer = 1

End Sub

Private Sub Command1_Click()
On Error Resume Next
Dim RR As rdoResultset
Dim DET As rdoResultset
Dim rr1 As rdoResultset
Dim RR2 As rdoResultset
Dim rr3 As rdoResultset
Dim rr4 As rdoResultset
Dim INST1 As rdoResultset
Dim INST2 As rdoResultset
Dim INST3 As rdoResultset
Dim abc As rdoResultset
Dim def As rdoResultset
Dim act, PINT, rec
Dim u As rdoResultset
Dim U1 As rdoResultset
Dim U2 As rdoResultset
Dim U3 As rdoResultset
Dim U4 As rdoResultset
Dim DTC As rdoResultset
Dim DT
Dim LATEFINE
Dim A, B, C, D, E, f, G
Dim SL As Integer
Call MDL.rdoconn
Dim ca As rdoResultset
Me.MousePointer = 11
Set DET = RCC.OpenResultset("DELETE FROM miDETCUS")
'If TXTTYPE.Text = "KAT" Then
SL = 1
Set rr1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND BOOKMARK='MI LOAN A/C' AND ACNO=" & Val(TXTACNO.Text) & "")
Do
Set INST1 = RCC.OpenResultset("INSERT INTO MIDETCUS (SLNO,DAT,ACNO,TYPE,REC,PAY)  VALUES(" & SL & "," & "'" & Format(rr1("DAT"), "DD-MMM-YY") & "'," & rr1("ACNO") & ",'MI'," & rr1("RECEIPT") & "," & rr1("PAYMENT") & ")")
rr1.MoveNext
SL = SL + 1

Loop Until rr1.EOF


Set rr4 = RCC.OpenResultset("SELECT *  FROM DAYBOOK WHERE ACHEAD='MISS INCOME A/C' AND BOOKMARK='MI INTEREST' AND  ACNO=" & Val(TXTACNO.Text) & " ")
Do
Set ca = RCC.OpenResultset("SELECT MAX(SLNO) AS SLNO FROM MIDETCUS WHERE DAT=" & "'" & Format(rr4("DAT"), "DD-MMM-YY") & "'")
Set DTC = RCC.OpenResultset("SELECT SUM(RECEIPT) AS RECEIPT FROM DAYBOOK WHERE DAT=" & "'" & Format(rr4("DAT"), "DD-MMM-YY") & "' AND ACHEAD='MISS INCOME A/C' AND BOOKMARK='MI INTEREST' AND  ACNO=" & Val(TXTACNO.Text) & "")
If ca("SLNO") > 0 Then
Set INST2 = RCC.OpenResultset("UPDATE MIDETCUS SET LATE=" & DTC("RECEIPT") & ",MIINT=" & DTC("RECEIPT") & " WHERE SLNO=" & ca("SLNO") & " AND DAT=" & "'" & Format(rr4("DAT"), "DD-MMM-YY") & "'")
Else
Set INST2 = RCC.OpenResultset("INSERT INTO MIDETCUS (DAT,MIINT) VALUES(" & "'" & Format(rr4("DAT"), "DD-MMM-YY") & "'," & rr4("RECEIPT") & ")")
End If

rr4.MoveNext
Loop Until rr4.EOF
Set abc = RCC.OpenResultset("select max(REPdt) as duedt from FINMAIN where acno=" & Val(TXTACNO.Text) & "")

Set def = RCC.OpenResultset("select * from FINANCE where acno=" & Val(TXTACNO.Text) & " ")

Set u = RCC.OpenResultset("SELECT * FROM MIDETCUS WHERE MIINT>0")
Do
Set U1 = RCC.OpenResultset("SELECT SUM(DAYS) AS DAYS,SUM(INTPAID) AS INTPAID FROM FINMAIN WHERE REPDT=" & "'" & Format(u("DAT"), "DD-MMM-YY") & "' AND ACNO=" & TXTACNO.Text & "")
Set U2 = RCC.OpenResultset("UPDATE MIDETCUS SET DAYS=" & U1("DAYS") & " WHERE DAT=" & "'" & Format(u("DAT"), "DD-MMM-YY") & "' AND MIINT=" & u("MIINT") & "")
u.MoveNext
Loop Until u.EOF

Set U3 = RCC.OpenResultset("SELECT * FROM MIDETCUS ORDER BY DAT")
SL = 1
Do
Set U4 = RCC.OpenResultset("UPDATE MIDETCUS SET SLNO=" & SL & " WHERE DAT=" & "'" & Format(U3("DAT"), "DD-MMM-YY") & "'")
U3.MoveNext
SL = SL + 1
Loop Until U3.EOF

Set CMD = New Command
CMD.ActiveConnection = DE.CN
CMD.CommandText = "select * from MIDETcus ORDER BY SLNO "
CMD.CommandType = adCmdText
Set REPMICUSTOMER.DataSource = CMD.Execute
REPMICUSTOMER.Sections(2).Controls("LBLname").Caption = TXTNAME.Text
REPMICUSTOMER.Sections(2).Controls("LBLacno").Caption = TXTACNO.Text
REPMICUSTOMER.Sections(2).Controls("LBLtype").Caption = "MI"
'REPMICUSTOMER.Sections(2).Controls("curbal").Caption = txttot.Text
REPMICUSTOMER.Sections(2).Controls("curint").Caption = txtinterest.Text
REPMICUSTOMER.Sections(2).Controls("loan").Caption = txtprinciple.Text
REPMICUSTOMER.Sections(2).Controls("net").Caption = txttotal.Text
REPMICUSTOMER.Sections(2).Controls("expdt").Caption = Format(abc("duedt"), "dd-mmm-yyyy")
REPMICUSTOMER.Sections(2).Controls("loandt").Caption = Format(def("dat"), "dd-mmm-yyyy")
REPMICUSTOMER.Sections(2).Controls("month").Caption = txtinst.Text
'REPMICUSTOMER.Sections(2).Controls("latefine").Caption = def("late")
'REPMICUSTOMER.Sections(2).Controls("intper").Caption = def("int")
REPMICUSTOMER.Sections(2).Controls("dt").Caption = Format(Now, "dd-mm-yy")



'REPCUSTOMER.Sections(2).Controls("LBLTO").Caption = txttodt.Text
REPMICUSTOMER.Show
Me.MousePointer = 1
End Sub

Private Sub Form_Load()
'On Error Resume Next
Dim STR As String
Dim RR As rdoResultset
Dim rr1 As rdoResultset
Set RE = rdoEnvironments(0)
Set RCC = RE.OpenConnection("DSNRT", rdDriverNoPrompt, False, "UID=RT;pwd=sai_baba")
Call CLR
Call MDL.rdoconn
TXTTIME.Text = Format(Now, "HH:MM:SS")

'de.cn.open "DSN=DSNRF;driver=addrivernoprompt,RSN=finance;", "RT", "KAT"

STR = "select * from finmain where acno=''"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh
cmdSave.Enabled = False
'CMDPRN.Enabled = False
'CMDPRN1.Enabled = False
CMDEXTRA.Enabled = False
cmdint.Enabled = False
cmdmonint.Enabled = False

TXTDATE.Text = Format(Now, "DD-MMM-YY")
L1.Visible = False
L2.Visible = False
L3.Visible = False
L4.Visible = False
L5.Visible = False
L6.Visible = False

Set RR = RCC.OpenResultset("UPDATE FINANCE SET STS='F' WHERE BALANCE=0")
Exit Sub


End Sub


Private Sub CLR()
img.Refresh
TXTMISS.Text = ""
TXTNAME.Text = ""
TXTADDR.Text = ""
TXTAREA.Text = ""
TXTINT.Text = ""
txtlastdt.Text = ""
txtactamt.Text = ""
TXTBAL.Text = ""
TXTDATE.Text = "__-___-__"
TXTPAY.Text = ""
TXTDAY.Text = ""
TXTCURINT.Text = ""
TXTREM.Text = ""
TXTTOT.Text = ""


cmdSave.Enabled = False

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next

'de.cn.close
'formcoin.txtname.Text = ""

End Sub

Private Sub Frame2_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub Picture1_Click()

End Sub

Private Sub txtacno_GotFocus()
Call CLR
cmdSave.Enabled = False

End Sub
Private Sub pho()
On Error GoTo ERR
Dim RR As rdoResultset
Dim AAA As String

Set RR = RCC.OpenResultset("select * from finance where acno=" & Val(TXTACNO.Text) & " and sts='T'")
AAA = RR("photo")
img.Picture = LoadPicture(AAA)
'Exit Sub
ERR:
Resume Next
End Sub
Private Sub txtacno_LostFocus()
Dim RR As rdoResultset
Dim STR As String
Dim AAA As String
On Error Resume Next

 TXTDATE.Text = Format(Now, "dD-MMM-YY")
Set RR = RCC.OpenResultset("select * from finance where acno=" & TXTACNO.Text & " and sts='T'")
L1.Visible = True
L2.Visible = True
L3.Visible = True
L4.Visible = True
L5.Visible = True
L6.Visible = True
 TXTINT.Text = RR("int")
 TXTNAME.Text = RR("name")
 txtwit.Text = RR("grname")
 txtreg.Text = RR("reg")
 txtmake.Text = RR("make")
  TXTADDR.Text = RR("addr")
 TXTAREA.Text = RR("area")
 txtactamt.Text = RR("amt")
 TXTBAL.Text = RR("balance")
 txtlastdt.Text = Format(RR("lastdt"), "DD-MMM-YYYY")
 STR = "select * from finmain where acno=" & Val(TXTACNO.Text) & " AND PSTS='P' order by ACTdt,REPDT"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh
'CMDSEARCH.Enabled = False
cmdint.Enabled = True
CMDEXTRA.Enabled = True

Call pho
 'Exit Sub
'ERR:
' MsgBox "This number does not exist !!", vbOKOnly, "KAT FC"

'txtacno.Text = ""
'CMDSEARCH.SetFocus
 STR = "select * from finmain where acno=''"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh

Call abc
Call calcall

 
 End Sub
Private Sub abc()
Dim RR As rdoResultset
Dim STR As String
Dim AAA As String
On Error GoTo error
 TXTDATE.Text = Format(Now, "dD-MMM-YY")
Set RR = RCC.OpenResultset("select * from finance where acno=" & TXTACNO.Text & "")
L1.Visible = True
L2.Visible = True
L3.Visible = True
L4.Visible = True
L5.Visible = True
L6.Visible = True
TXTACNO.Text = RR("acno")
 TXTINT.Text = RR("int")
 TXTNAME.Text = RR("name")
 txtwit.Text = RR("grname")
 txtreg.Text = RR("reg")
 txtmake.Text = RR("make")
  TXTADDR.Text = RR("addr")
 TXTAREA.Text = RR("area")
 txtactamt.Text = RR("amt")
 TXTBAL.Text = RR("balance")
 txtlastdt.Text = Format(RR("lastdt"), "DD-MMM-YYYY")
'CMDSEARCH.Enabled = False
CMDEXTRA.Enabled = True
 STR = "select * from finmain where acno=" & Val(TXTACNO.Text) & " AND PSTS='P' order by ACTdt,REPDT"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh
 Exit Sub
'Exit Sub
error:
If ERR.Number = 94 Then
Resume Next
Else
MsgBox "This number does not exist !!", vbOKOnly, "KAT FC"

End If

End Sub

Private Sub txtbillno_LostFocus()
cmdint.Enabled = True

End Sub

Private Sub txtdate_GotFocus()
If TXTPAY.Text = " " Then
MsgBox "Please enter an Amount !!", vbCritical, "KAT FC"
TXTPAY.SetFocus
End If

End Sub

Private Sub TXTMINT_Click()

End Sub

Private Sub TXTDATE_LostFocus()
If TXTDATE.Text = "__-___-__" Then
TXTDATE.SetFocus
Else
cmdmonint.Enabled = True
cmdint.Enabled = True
cmdSave.Enabled = True
End If

End Sub

Private Sub TXTPAY_GotFocus()
'cmdsave.Enabled = True
TXTPAY.BackColor = &HFFFFFF
TXTPAY.BorderStyle = 1
End Sub


Private Sub calcall()
Dim rrr As rdoResultset
Dim RRR1 As rdoResultset
Dim RRR2 As rdoResultset
Dim QQ, ww, EE

Set rrr = RCC.OpenResultset("select sum(actAMT) as act from finmain where acno=" & Val(TXTACNO.Text) & " and sts='C'")
txtprinciple.Text = rrr("ACT")

Set RRR1 = RCC.OpenResultset("select sum(BUF) as BUF from finmain where acno=" & Val(TXTACNO.Text) & " and sts='C'")
Set RRR2 = RCC.OpenResultset("select sum(INT) as INT from finmain where acno=" & Val(TXTACNO.Text) & " and sts='C'")
If Val(RRR1("BUF")) > 0 Then
QQ = RRR1("BUF")
Else
QQ = 0
End If

If Val(RRR2("INT")) > 0 Then
ww = RRR2("INT")
Else
ww = 0
End If
EE = QQ + ww
txtinterest.Text = Val(EE)
txttotal.Text = Val(txtprinciple.Text) + Val(txtinterest.Text)
Dim P, q, r, s, T, www, v, k, u, B, aq

If Val(txtinterest.Text) > 0 Then
P = 12
q = 100
r = 30
s = P * q * r
T = 12 * Val(TXTINT.Text)
www = T / s
v = Val(txtprinciple.Text) * www * 30
k = Round(v)
End If
If Val(k) > 0 Then
u = Val(txtinterest.Text) / k
Else
u = 0
End If
aq = Round(u)
txtinst.Text = Val(aq)


End Sub
Private Sub cal()
Dim A, B, BAL, i, C, E, f, G, J, P, q, r, H As Currency
Dim X, Y, Z, D
Dim dat As Date
Dim INBAL As rdoResultset
Dim MAINUP As rdoResultset
Dim RR As rdoResultset
P = 0
q = 0
r = 0
Dim upd As rdoResultset
Dim intt
Dim CASH As rdoResultset
Dim newc As rdoResultset
Set RR = RCC.OpenResultset("select * from finmain where acno=" & TXTACNO.Text & " and sts='C'", rdOpenStatic)
TXTBUF.Text = RR("BUF")
i = 0
G = 0
intt = 0
H = 0
BAL = 0
RR.MoveFirst
Do Until RR.EOF
Text4.Text = Format(RR("ACTDT"), "DD-MMM-YY")
X = 12
Y = 30
Z = 100
A = X * Y * Z
B = 12 * Val(TXTINT.Text)
C = B / A
D = DateDiff("d", RR("ACTDT"), TXTDATE.Text)

E = Val(RR("ACTamt")) * C * D

f = E + Val(RR("ACTamt"))
H = H + Val(RR("ACTamt"))
'i = f - Val(TXTPAY.Text)
Set upd = RCC.OpenResultset("UPDATE FINMAIN SET PSTS='P', REPDT=" & "'" & TXTDATE.Text & "', DAYS=" & Val(D) & ", int= " & Round(Val(E)) & ", NETBAL=" & Round(Val(f)) + Val(TXTBUF.Text) & ",totamt=" & Round(Val(f)) + Val(TXTBUF.Text) & ", sts='P',nettot=nettot+" & Val(f) & "  WHERE ACNO=" & RR("ACNO") & " and sts='C' AND ACTAMT=" & RR("ACTAMT") & " AND ACTDT=" & "'" & Text4.Text & "' ")
i = i + f
G = G + E
intt = intt + E
RR.MoveNext
Text4.Text = " "
E = 0
f = 0
Loop
TXTDAY.Text = D
TXTCURINT.Text = G

TXTTOT.Text = Round(Val(i))

BAL = Round(G) + Round(Val(TXTBUF.Text))
TXTMISS.Text = Round(Val(BAL))
TXTREM.Text = Round(Val(TXTBUF.Text)) + Round(Val(i)) - Val(TXTPAY.Text)
If Val(TXTPAY.Text) < Val(BAL) Then
P = Round(Val(BAL)) - Round(Val(TXTPAY.Text))
TXTBUF.Text = Round(Val(P))
q = Val(i) - Round(Val(TXTPAY.Text))
TXTBAL.Text = Round(Val(q))

'Set INBAL = RCc.OpenResultset("INSERT INTO FINMAIN (intpaid,ACNO,NAME,AREA,TOTAMT,REPDT,REPAMT,NETBAL,STS,ACTDT) VALUES (" & Val(TXTPAY.Text) & "," & txtacno.Text & "," & "'" & txtname.Text & "'," & "'" & txtarea.Text & "'," & Round(Val(txttot.Text)) & "," & "'" & txtdate.Text & "'," & Round(Val(TXTPAY.Text)) & "," & Round(Val(TXTREM.Text)) & " ,'D'," & "'" & txtdate.Text & "')")
Set MAINUP = RCC.OpenResultset("UPDATE FINANCE SET BALANCE=" & TXTREM.Text & " , LASTDT=" & "'" & TXTDATE.Text & "' WHERE ACNO=" & TXTACNO.Text & "")
Set CASH = RCC.OpenResultset("INSERT INTO FINCASH VALUES(" & TXTACNO.Text & "," & "'" & TXTNAME.Text & "',0," & Val(TXTPAY.Text) & "," & "'" & TXTAREA.Text & "'," & "'" & TXTDATE.Text & "','INCOME')")
Set newc = RCC.OpenResultset("INSERT INTO FINMAIN(INTPAID,PSTS,NETBAL,REPAMT,REPDT,TOTAMT,ACNO,NAME,AREA,ACTDT,ACTAMT,ACTINT,STS,BUF) VALUES (" & Val(TXTPAY.Text) & ",'P'," & Round(Val(TXTREM.Text)) & " ," & Round(Val(TXTPAY.Text)) & "," & "'" & TXTDATE.Text & "'," & Round(Val(TXTTOT.Text)) & "," & TXTACNO.Text & "," & "'" & TXTNAME.Text & "'," & "'" & TXTAREA.Text & "'," & "'" & TXTDATE.Text & "'," & Val(H) & "," & Val(TXTINT.Text) & ",'C'," & Val(P) & ")")
Dim ABCD
ElseIf Val(TXTPAY.Text) >= Val(BAL) Then
ABCD = (intt) + Round(Val(TXTBUF.Text))
P = Round(Val(TXTBUF.Text)) + Round(Val(i))
q = P - Round(Val(TXTPAY.Text))

'Set INBAL = RCc.OpenResultset("INSERT INTO FINMAIN (intpaid,ACNO,NAME,AREA,TOTAMT,REPDT,REPAMT,NETBAL,STS,ACTDT) VALUES (" & Round(ABCD) & "," & txtacno.Text & "," & "'" & txtname.Text & "'," & "'" & txtarea.Text & "'," & Val(I) & "," & "'" & txtdate.Text & "'," & Val(TXTPAY.Text) & "," & Round(Val(q)) & " ,'D'," & "'" & txtdate.Text & "')")
Set MAINUP = RCC.OpenResultset("UPDATE FINANCE SET BALANCE=" & Val(q) & " , LASTDT=" & "'" & TXTDATE.Text & "' WHERE ACNO=" & TXTACNO.Text & "")
Set CASH = RCC.OpenResultset("INSERT INTO FINCASH VALUES(" & TXTACNO.Text & "," & "'" & TXTNAME.Text & "',0," & Val(TXTPAY.Text) & "," & "'" & TXTAREA.Text & "'," & "'" & TXTDATE.Text & "','INCOME')")
Set newc = RCC.OpenResultset("INSERT INTO FINMAIN(INTPAID,PSTS,REPAMT,NETBAL,REPDT,TOTAMT,ACNO,NAME,AREA,ACTDT,ACTAMT,ACTINT,STS,BUF) VALUES (" & Round(ABCD) & ",'P'," & Val(TXTPAY.Text) & "," & Round(Val(q)) & " ," & "'" & TXTDATE.Text & "'," & Round(Val(i)) & "," & TXTACNO.Text & "," & "'" & TXTNAME.Text & "'," & "'" & TXTAREA.Text & "'," & "'" & TXTDATE.Text & "'," & Val(q) & "," & Val(TXTINT.Text) & ",'C',0)")

End If

End Sub

Private Sub cal1()
Dim A, B, BAL, i, C, E, f, G, J, P, q, r, H As Currency
Dim X, Y, Z, D
Dim dat As Date
Dim INBAL As rdoResultset
Dim MAINUP As rdoResultset
Dim RR As rdoResultset
P = 0
q = 0
r = 0
Dim upd As rdoResultset
Dim intt
Dim CASH As rdoResultset
Dim newc As rdoResultset
Set RR = RCC.OpenResultset("select * from finmain where acno=" & TXTACNO.Text & " and sts='C'", rdOpenStatic)
TXTBUF.Text = RR("BUF")
i = 0
G = 0
intt = 0
H = 0
BAL = 0
RR.MoveFirst
Do Until RR.EOF
Text4.Text = Format(RR("ACTDT"), "DD-MMM-YY")
X = 12
Y = 30
Z = 100
A = X * Y * Z
B = 12 * Val(TXTINT.Text)
C = B / A
D = DateDiff("d", RR("ACTDT"), TXTDATE.Text)

E = Val(RR("ACTamt")) * C * D

f = E + Val(RR("ACTamt"))
H = H + Val(RR("ACTamt"))
'Set upd = RCc.OpenResultset("UPDATE FINMAIN SET PSTS='P', REPDT=" & "'" & txtdate.Text & "', DAYS=" & Val(D) & ", int= " & Round(Val(E)) & ", totamt=" & Round(Val(f)) & ", nettot=nettot+" & Val(f) & "  WHERE ACNO=" & rr("ACNO") & " and sts='C' AND ACTAMT=" & rr("ACTAMT") & " AND ACTDT=" & "'" & Text4.Text & "' ")
Set upd = RCC.OpenResultset("UPDATE FINMAIN SET PSTS='P', REPDT=" & "'" & TXTDATE.Text & "', DAYS=" & Val(D) & ", int= " & Round(Val(E)) & ", NETBAL=" & Round(Val(f)) + Val(TXTBUF.Text) & ",totamt=" & Round(Val(f)) + Val(TXTBUF.Text) & ",nettot=nettot+" & Val(f) & "  WHERE ACNO=" & RR("ACNO") & " and sts='C' AND ACTAMT=" & RR("ACTAMT") & " AND ACTDT=" & "'" & Text4.Text & "' ")

i = i + f
G = G + E
intt = intt + E
RR.MoveNext
Text4.Text = " "
txtinterest.Text = Round(Val(intt))
txttotal.Text = Val(txtprinciple.Text) + Val(txtinterest.Text)

E = 0
f = 0
Loop
End Sub

Private Sub txtpay_LostFocus()
If Val(TXTPAY.Text) >= 0 Then
cmdint.Enabled = True
cmdSave.Enabled = True
cmdmonint.Enabled = True
Else
cmdSave.Enabled = False
cmdmonint.Enabled = False
cmdint.Enabled = True
End If
End Sub

