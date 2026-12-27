VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmsgfrec 
   BackColor       =   &H00FFFFC0&
   Caption         =   "Repayment"
   ClientHeight    =   10950
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   18960
   LinkTopic       =   "Form2"
   ScaleHeight     =   10950
   ScaleWidth      =   18960
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin VB.CommandButton CMDBRDET 
      BackColor       =   &H00E0E0E0&
      Caption         =   "BR"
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
      Left            =   19200
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   188
      Top             =   3360
      Width           =   495
   End
   Begin VB.CommandButton CMDRC 
      BackColor       =   &H00E0E0E0&
      Caption         =   "RC"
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
      Left            =   18600
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   187
      Top             =   3960
      Width           =   495
   End
   Begin VB.CommandButton CMDINS 
      BackColor       =   &H00E0E0E0&
      Caption         =   "INS"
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
      Left            =   18600
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   186
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox TXTHSO 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   495
      Left            =   12480
      Locked          =   -1  'True
      TabIndex        =   183
      TabStop         =   0   'False
      Top             =   0
      Width           =   6495
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFC0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   495
      Left            =   240
      Locked          =   -1  'True
      TabIndex        =   17
      TabStop         =   0   'False
      Text            =   "RAF RECEIPT"
      Top             =   0
      Width           =   2775
   End
   Begin VB.CommandButton CMDCHQ 
      BackColor       =   &H00FFC0FF&
      Caption         =   "CHQ"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   17640
      Style           =   1  'Graphical
      TabIndex        =   177
      Top             =   4560
      Width           =   855
   End
   Begin VB.CommandButton CMDTRA 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Due By Tra"
      Height          =   675
      Left            =   19800
      Style           =   1  'Graphical
      TabIndex        =   176
      Top             =   3960
      Width           =   495
   End
   Begin VB.CommandButton CMDDB 
      BackColor       =   &H00C0FFC0&
      Caption         =   "DB"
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
      Left            =   19800
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   175
      Top             =   3360
      Width           =   855
   End
   Begin VB.CommandButton CMDRG 
      BackColor       =   &H00C0E0FF&
      Caption         =   "Red Green"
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
      Left            =   18600
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   174
      Top             =   4560
      Width           =   975
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Command7"
      Height          =   855
      Left            =   480
      TabIndex        =   173
      Top             =   360
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton CMDPB 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Book"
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
      Left            =   17880
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   170
      Top             =   3360
      Width           =   615
   End
   Begin VB.CommandButton CMDATMOUT 
      BackColor       =   &H00C0FFC0&
      Caption         =   "OUT"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   16485
      Style           =   1  'Graphical
      TabIndex        =   156
      Top             =   6360
      Width           =   855
   End
   Begin VB.CommandButton CMDATMIN 
      BackColor       =   &H00C0FFC0&
      Caption         =   "IN"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   17445
      Style           =   1  'Graphical
      TabIndex        =   157
      Top             =   6360
      Width           =   855
   End
   Begin VB.CommandButton CMDATMREP 
      BackColor       =   &H00C0FFC0&
      Caption         =   "REP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   18405
      Style           =   1  'Graphical
      TabIndex        =   158
      Top             =   6360
      Width           =   855
   End
   Begin VB.CommandButton CMDPBREP 
      BackColor       =   &H00FFFF80&
      Caption         =   "REP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   18405
      Style           =   1  'Graphical
      TabIndex        =   161
      Top             =   6960
      Width           =   855
   End
   Begin VB.CommandButton CMDPBIN 
      BackColor       =   &H00FFFF80&
      Caption         =   "IN"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   17445
      Style           =   1  'Graphical
      TabIndex        =   160
      Top             =   6960
      Width           =   855
   End
   Begin VB.CommandButton CMDPBOUT 
      BackColor       =   &H00FFFF80&
      Caption         =   "OUT"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   16485
      Style           =   1  'Graphical
      TabIndex        =   159
      Top             =   6960
      Width           =   855
   End
   Begin VB.CommandButton CMDPIN 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&Pin"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   19440
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   163
      Top             =   6960
      Width           =   615
   End
   Begin VB.TextBox TXTCL 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Enabled         =   0   'False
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
      Height          =   435
      Left            =   19320
      Locked          =   -1  'True
      TabIndex        =   166
      TabStop         =   0   'False
      Top             =   5760
      Width           =   735
   End
   Begin VB.TextBox TXTATMNO 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Enabled         =   0   'False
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
      Height          =   435
      Left            =   16485
      Locked          =   -1  'True
      TabIndex        =   165
      TabStop         =   0   'False
      Top             =   7560
      Width           =   3735
   End
   Begin VB.TextBox TXTBN 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Enabled         =   0   'False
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
      Height          =   435
      Left            =   19320
      Locked          =   -1  'True
      TabIndex        =   164
      TabStop         =   0   'False
      Top             =   6360
      Width           =   1095
   End
   Begin VB.CommandButton CMDALLPIN 
      BackColor       =   &H00C0E0FF&
      Caption         =   "All Pin"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   19320
      Style           =   1  'Graphical
      TabIndex        =   162
      Top             =   5280
      Width           =   855
   End
   Begin VB.CommandButton CMDREM 
      BackColor       =   &H0000FF00&
      Caption         =   "Rmrk"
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
      Left            =   17880
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   149
      Top             =   3960
      Width           =   615
   End
   Begin VB.CommandButton CMDCTA 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&COL EandC"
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
      Left            =   17160
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   148
      Top             =   3960
      Width           =   615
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
      Height          =   495
      Left            =   17160
      Style           =   1  'Graphical
      TabIndex        =   147
      Top             =   3360
      Width           =   615
   End
   Begin VB.CommandButton CMDDEL1 
      BackColor       =   &H000000FF&
      Caption         =   "DEL ONE"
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
      Left            =   16440
      Style           =   1  'Graphical
      TabIndex        =   146
      Top             =   3960
      Width           =   615
   End
   Begin VB.TextBox TXTLP 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   420
      Left            =   16560
      TabIndex        =   144
      Top             =   4680
      Width           =   975
   End
   Begin VB.CommandButton CMDDTA 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Auto DTo"
      Enabled         =   0   'False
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
      Left            =   16440
      Style           =   1  'Graphical
      TabIndex        =   142
      Top             =   3360
      Width           =   615
   End
   Begin VB.CommandButton CMDMAIN 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Main Sheet"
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
      Left            =   6720
      Style           =   1  'Graphical
      TabIndex        =   140
      Top             =   3960
      Width           =   975
   End
   Begin VB.CommandButton Command6 
      BackColor       =   &H00C0FFC0&
      Caption         =   "DueTo"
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
      Left            =   11040
      Style           =   1  'Graphical
      TabIndex        =   139
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton Command5 
      BackColor       =   &H00C0FFC0&
      Caption         =   "DueBy"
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
      Left            =   11040
      Style           =   1  'Graphical
      TabIndex        =   138
      Top             =   3960
      Width           =   975
   End
   Begin VB.TextBox TXTDUETOBALANCE 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   495
      Left            =   12120
      TabIndex        =   137
      Top             =   3360
      Width           =   1455
   End
   Begin VB.TextBox TXTDUETOINT 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   495
      Left            =   13680
      TabIndex        =   136
      Top             =   3360
      Width           =   975
   End
   Begin VB.TextBox TXTDUETOTOT 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   495
      Left            =   14760
      TabIndex        =   135
      Top             =   3360
      Width           =   1575
   End
   Begin VB.TextBox TXTDUEBYTOT 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   495
      Left            =   14760
      TabIndex        =   134
      Top             =   3960
      Width           =   1575
   End
   Begin VB.TextBox TXTDUEBYBAL1 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   495
      Left            =   12120
      TabIndex        =   133
      Top             =   3960
      Width           =   1455
   End
   Begin VB.TextBox TXTDUEBYINT 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   495
      Left            =   13680
      TabIndex        =   132
      Top             =   3960
      Width           =   975
   End
   Begin VB.CommandButton CMDSETL 
      BackColor       =   &H0080FF80&
      Caption         =   "&Settle"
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
      Left            =   9960
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   131
      Top             =   3960
      Width           =   975
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00C0E0FF&
      Height          =   2655
      Left            =   4440
      TabIndex        =   93
      Top             =   600
      Width           =   15975
      Begin VB.TextBox TXTRCSTS 
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   495
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   189
         TabStop         =   0   'False
         Text            =   " "
         Top             =   2040
         Width           =   4815
      End
      Begin VB.TextBox txtvalied 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   13200
         Locked          =   -1  'True
         TabIndex        =   184
         TabStop         =   0   'False
         Top             =   1680
         Width           =   2295
      End
      Begin VB.TextBox TXTWSO 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   7560
         Locked          =   -1  'True
         TabIndex        =   179
         TabStop         =   0   'False
         Text            =   " "
         Top             =   720
         Width           =   3975
      End
      Begin VB.TextBox txtins 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   13200
         Locked          =   -1  'True
         TabIndex        =   155
         TabStop         =   0   'False
         Top             =   1200
         Width           =   2295
      End
      Begin VB.TextBox txtmake 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   13200
         Locked          =   -1  'True
         TabIndex        =   153
         TabStop         =   0   'False
         Top             =   720
         Width           =   2295
      End
      Begin VB.TextBox TXTNEW 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   13200
         Locked          =   -1  'True
         TabIndex        =   151
         TabStop         =   0   'False
         Top             =   240
         Width           =   2295
      End
      Begin VB.TextBox TXTVEH 
         BackColor       =   &H0000C0C0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   495
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   112
         TabStop         =   0   'False
         Text            =   " "
         Top             =   5880
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.TextBox TXTPHNO 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   1200
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   111
         TabStop         =   0   'False
         Text            =   "frmsgfrec.frx":0000
         Top             =   1560
         Width           =   3375
      End
      Begin VB.TextBox txtaaamt 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   7560
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   110
         TabStop         =   0   'False
         Text            =   "frmsgfrec.frx":0002
         Top             =   2160
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox TXTMODEL 
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   495
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   109
         TabStop         =   0   'False
         Text            =   " "
         Top             =   10440
         Width           =   4815
      End
      Begin VB.TextBox TXTLOANAMT 
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   615
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   108
         TabStop         =   0   'False
         Text            =   " "
         Top             =   5160
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.TextBox TXTWNAME 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   7560
         Locked          =   -1  'True
         TabIndex        =   107
         TabStop         =   0   'False
         Top             =   240
         Width           =   3975
      End
      Begin VB.TextBox txthaddr 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   930
         Left            =   1200
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   106
         TabStop         =   0   'False
         Text            =   "frmsgfrec.frx":0004
         Top             =   120
         Width           =   4815
      End
      Begin VB.TextBox TXTWADDR 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   930
         Left            =   7560
         TabIndex        =   105
         Top             =   1200
         Width           =   3975
      End
      Begin VB.TextBox txtfdate 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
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
         Height          =   450
         Left            =   17160
         Locked          =   -1  'True
         TabIndex        =   104
         TabStop         =   0   'False
         Top             =   1680
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.TextBox txttdays 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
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
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   450
         Left            =   17160
         TabIndex        =   103
         TabStop         =   0   'False
         Top             =   1200
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.TextBox txtldue 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   450
         Left            =   17160
         Locked          =   -1  'True
         TabIndex        =   102
         TabStop         =   0   'False
         Top             =   720
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.TextBox TXTAREA 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   3120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   101
         TabStop         =   0   'False
         Text            =   "frmsgfrec.frx":0006
         Top             =   1080
         Width           =   2895
      End
      Begin VB.TextBox TXTROOT 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   1200
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   100
         TabStop         =   0   'False
         Text            =   "frmsgfrec.frx":0008
         Top             =   1080
         Width           =   1095
      End
      Begin VB.TextBox TXTTDT 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   450
         Left            =   17160
         Locked          =   -1  'True
         TabIndex        =   99
         TabStop         =   0   'False
         Top             =   2160
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.TextBox txtlateint 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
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
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   10800
         Locked          =   -1  'True
         TabIndex        =   98
         TabStop         =   0   'False
         Top             =   2160
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox TXTWPHNO 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "d MMM yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   7560
         TabIndex        =   97
         TabStop         =   0   'False
         Top             =   2160
         Width           =   3975
      End
      Begin VB.TextBox TXTPINCODE 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   5040
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   96
         TabStop         =   0   'False
         Text            =   "frmsgfrec.frx":000A
         Top             =   1560
         Width           =   975
      End
      Begin VB.TextBox txtaint 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   450
         Left            =   9120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   95
         TabStop         =   0   'False
         Text            =   "frmsgfrec.frx":000C
         Top             =   2160
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox TXTTOT 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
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
         Height          =   450
         Left            =   17160
         Locked          =   -1  'True
         TabIndex        =   94
         TabStop         =   0   'False
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label45 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RC Book"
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
         TabIndex        =   190
         Top             =   2040
         Width           =   990
      End
      Begin VB.Label Label43 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valid :"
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
         Height          =   330
         Left            =   12240
         TabIndex        =   185
         Top             =   1680
         Width           =   720
      End
      Begin VB.Label Label36 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S / O :"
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
         Height          =   330
         Left            =   6840
         TabIndex        =   180
         Top             =   720
         Width           =   660
      End
      Begin VB.Label Label39 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Reg / Ins :"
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
         Height          =   330
         Left            =   11895
         TabIndex        =   154
         Top             =   1200
         Width           =   1080
      End
      Begin VB.Label Label38 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mak / Col :"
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
         Height          =   330
         Left            =   11805
         TabIndex        =   152
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label37 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "New / Old :"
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
         Height          =   330
         Left            =   11760
         TabIndex        =   150
         Top             =   240
         Width           =   1260
      End
      Begin VB.Label lblmonth 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Veh. No :"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   0
         TabIndex        =   129
         Top             =   5760
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ph. No :"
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
         Height          =   330
         Left            =   240
         TabIndex        =   128
         Top             =   1560
         Width           =   870
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amt :"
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
         Height          =   330
         Left            =   6840
         TabIndex        =   127
         Top             =   2160
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lbladdr 
         Alignment       =   1  'Right Justify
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
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   120
         TabIndex        =   126
         Top             =   240
         Width           =   1035
      End
      Begin VB.Label lbllate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "L. Date :"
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
         Left            =   16080
         TabIndex        =   125
         Top             =   1680
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label lblint 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "L.Due Dt :"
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
         Left            =   15840
         TabIndex        =   124
         Top             =   720
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.Label lblactamt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Wit Name :"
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
         Height          =   330
         Left            =   6240
         TabIndex        =   123
         Top             =   240
         Width           =   1245
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Months :"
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
         Left            =   16005
         TabIndex        =   122
         Top             =   1200
         Visible         =   0   'False
         Width           =   990
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   6120
         TabIndex        =   121
         Top             =   1200
         Width           =   1335
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pending Amt :"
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
         Left            =   15360
         TabIndex        =   120
         Top             =   240
         Visible         =   0   'False
         Width           =   1605
      End
      Begin VB.Label Label23 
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
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   2400
         TabIndex        =   119
         Top             =   1080
         Width           =   645
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "C. Date :"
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
         Left            =   16080
         TabIndex        =   118
         Top             =   2160
         Visible         =   0   'False
         Width           =   945
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "L.Int :"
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
         Height          =   375
         Left            =   10080
         TabIndex        =   117
         Top             =   2160
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label27 
         Alignment       =   1  'Right Justify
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
         ForeColor       =   &H00800000&
         Height          =   330
         Left            =   6480
         TabIndex        =   116
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pin"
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
         Height          =   330
         Left            =   4560
         TabIndex        =   115
         Top             =   1560
         Width           =   375
      End
      Begin VB.Label Label29 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Int :"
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
         Height          =   375
         Left            =   8640
         TabIndex        =   114
         Top             =   2160
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Route :"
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
         Height          =   330
         Left            =   360
         TabIndex        =   113
         Top             =   1080
         Width           =   780
      End
      Begin VB.Line Line1 
         X1              =   6120
         X2              =   6120
         Y1              =   120
         Y2              =   2640
      End
      Begin VB.Line Line2 
         X1              =   11640
         X2              =   11640
         Y1              =   120
         Y2              =   2640
      End
   End
   Begin VB.TextBox TXTREF 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000040&
      Height          =   375
      Left            =   6720
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   90
      TabStop         =   0   'False
      Text            =   "frmsgfrec.frx":000E
      Top             =   10200
      Width           =   2655
   End
   Begin VB.TextBox TXTAPPR 
      Appearance      =   0  'Flat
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
      ForeColor       =   &H00000040&
      Height          =   375
      Left            =   11880
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   89
      TabStop         =   0   'False
      Text            =   "frmsgfrec.frx":0010
      Top             =   10200
      Width           =   2175
   End
   Begin VB.CommandButton Command4 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Mis Income"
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
      Left            =   9960
      Style           =   1  'Graphical
      TabIndex        =   88
      Top             =   3360
      Width           =   975
   End
   Begin VB.TextBox txtmsg 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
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
      Height          =   1020
      Left            =   15480
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   86
      Top             =   5280
      Width           =   3735
   End
   Begin VB.CommandButton CMDMSG 
      BackColor       =   &H00E0E0E0&
      Caption         =   "MSG"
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
      Left            =   8880
      Style           =   1  'Graphical
      TabIndex        =   85
      Top             =   3360
      Width           =   975
   End
   Begin VB.TextBox inttot 
      Height          =   495
      Left            =   9240
      Locked          =   -1  'True
      TabIndex        =   77
      Top             =   7800
      Visible         =   0   'False
      Width           =   4575
   End
   Begin VB.Frame frmsave 
      BackColor       =   &H00E0E0E0&
      Height          =   4095
      Left            =   600
      TabIndex        =   71
      Top             =   10800
      Width           =   7095
      Begin VB.CommandButton cmdsaveex 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Exit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1320
         MaskColor       =   &H00C0E0FF&
         Style           =   1  'Graphical
         TabIndex        =   72
         Top             =   3360
         Width           =   2175
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ACNO :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   435
         Left            =   240
         TabIndex        =   76
         Top             =   480
         Width           =   1320
      End
      Begin VB.Label LNAME 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   435
         Left            =   1920
         TabIndex        =   75
         Top             =   1080
         Width           =   120
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NAME :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   435
         Left            =   240
         TabIndex        =   74
         Top             =   1080
         Width           =   1320
      End
      Begin VB.Label LBLACNO 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   435
         Left            =   1920
         TabIndex        =   73
         Top             =   480
         Width           =   120
      End
   End
   Begin VB.TextBox summiss 
      Height          =   495
      Left            =   9120
      TabIndex        =   70
      Text            =   "Text1"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox suma 
      Height          =   495
      Left            =   9360
      TabIndex        =   69
      Text            =   "Text1"
      Top             =   6360
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t1 
      Height          =   495
      Left            =   9240
      TabIndex        =   68
      Text            =   "Text1"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   9240
      MultiLine       =   -1  'True
      TabIndex        =   67
      Top             =   6480
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t9 
      Height          =   495
      Left            =   9360
      TabIndex        =   66
      Text            =   "Text9"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t8 
      Height          =   495
      Left            =   9360
      TabIndex        =   65
      Text            =   "Text8"
      Top             =   6600
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t7 
      Height          =   495
      Left            =   9240
      TabIndex        =   64
      Text            =   "Text7"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t6 
      Height          =   495
      Left            =   9240
      TabIndex        =   63
      Text            =   "Text6"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t5 
      Height          =   495
      Left            =   9240
      TabIndex        =   62
      Text            =   "Text5"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox t4 
      Height          =   495
      Left            =   9360
      TabIndex        =   61
      Text            =   "Text4"
      Top             =   6360
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox t3 
      Height          =   495
      Left            =   9240
      TabIndex        =   60
      Text            =   "Text3"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t2 
      Height          =   495
      Left            =   9240
      TabIndex        =   59
      Text            =   "Text2"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox words 
      Height          =   495
      Left            =   9120
      TabIndex        =   58
      Text            =   "Text1"
      Top             =   6360
      Visible         =   0   'False
      Width           =   1455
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
      Left            =   9480
      TabIndex        =   57
      Text            =   "0"
      Top             =   6600
      Visible         =   0   'False
      Width           =   735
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
      Left            =   9360
      TabIndex        =   56
      Text            =   "0"
      Top             =   6600
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox txtndays 
      Height          =   495
      Left            =   9480
      TabIndex        =   55
      Text            =   " "
      Top             =   7200
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtoldtot 
      Height          =   495
      Left            =   9840
      TabIndex        =   54
      Text            =   " "
      Top             =   7560
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   9840
      TabIndex        =   53
      Text            =   " "
      Top             =   7560
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox TXTNINT 
      Height          =   495
      Left            =   10440
      TabIndex        =   52
      Text            =   " "
      Top             =   7560
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox TXTOBAL 
      Height          =   495
      Left            =   10080
      TabIndex        =   51
      Top             =   7320
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox TXTOINT 
      Height          =   495
      Left            =   11280
      TabIndex        =   50
      Top             =   6120
      Visible         =   0   'False
      Width           =   1455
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
      Left            =   10680
      TabIndex        =   49
      Top             =   7440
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
      Left            =   9840
      TabIndex        =   48
      Top             =   7320
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtba 
      Height          =   495
      Left            =   10800
      TabIndex        =   47
      Text            =   " "
      Top             =   7680
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox TXTLATE 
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
      Left            =   10800
      Locked          =   -1  'True
      TabIndex        =   46
      TabStop         =   0   'False
      Text            =   " "
      Top             =   7680
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox TXTACTAMT 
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
      Left            =   10200
      Locked          =   -1  'True
      TabIndex        =   45
      TabStop         =   0   'False
      Text            =   " "
      Top             =   7200
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox TXTINT 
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
      Left            =   10200
      Locked          =   -1  'True
      TabIndex        =   44
      TabStop         =   0   'False
      Text            =   " "
      Top             =   7440
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox TXTMONTH 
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
      Left            =   8160
      Locked          =   -1  'True
      TabIndex        =   43
      TabStop         =   0   'False
      Text            =   " "
      Top             =   5400
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txttime 
      Height          =   615
      Left            =   9600
      TabIndex        =   42
      Text            =   " "
      Top             =   6240
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0C0FF&
      Height          =   3615
      Left            =   120
      TabIndex        =   36
      Top             =   3480
      Width           =   4335
      Begin VB.CommandButton CMDHAND 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Hand"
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
         Left            =   1440
         MaskColor       =   &H00C0C0FF&
         Style           =   1  'Graphical
         TabIndex        =   171
         Top             =   3120
         Width           =   975
      End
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
         ItemData        =   "frmsgfrec.frx":0012
         Left            =   120
         List            =   "frmsgfrec.frx":001C
         TabIndex        =   5
         Text            =   "OFF"
         Top             =   2520
         Width           =   2295
      End
      Begin VB.ComboBox TXTTYPE 
         BackColor       =   &H00C0E0FF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         ItemData        =   "frmsgfrec.frx":002A
         Left            =   840
         List            =   "frmsgfrec.frx":003A
         Style           =   2  'Dropdown List
         TabIndex        =   143
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton Command1 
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
         Height          =   375
         Left            =   3000
         MaskColor       =   &H00C0E0FF&
         Style           =   1  'Graphical
         TabIndex        =   141
         Top             =   3120
         Width           =   1215
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00E0E0E0&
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
         Height          =   495
         Left            =   2760
         MaskColor       =   &H00C0E0FF&
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   840
         Width           =   1455
      End
      Begin VB.TextBox txtamtpaid 
         BackColor       =   &H00C0E0FF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   495
         Left            =   600
         TabIndex        =   3
         Text            =   "0"
         Top             =   1920
         Width           =   1815
      End
      Begin VB.TextBox txtpayint 
         BackColor       =   &H00C0E0FF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   495
         Left            =   3000
         TabIndex        =   4
         Text            =   "0"
         Top             =   1920
         Width           =   1215
      End
      Begin VB.CommandButton cmdok 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Save"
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
         Left            =   3000
         MaskColor       =   &H00C0C0FF&
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   2520
         Width           =   1215
      End
      Begin VB.TextBox TXTACNO 
         BackColor       =   &H00C0E0FF&
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   2760
         TabIndex        =   0
         Top             =   240
         Width           =   1455
      End
      Begin MSMask.MaskEdBox TXTDATE 
         Height          =   495
         Left            =   840
         TabIndex        =   1
         Top             =   840
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   873
         _Version        =   393216
         BackColor       =   12640511
         ForeColor       =   0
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
      Begin VB.Label LBLHHCOL 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   120
         TabIndex        =   172
         Top             =   3120
         Width           =   675
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A/C No "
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
         Left            =   1800
         TabIndex        =   41
         Top             =   240
         Width           =   885
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Type"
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
         TabIndex        =   40
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date"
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
         TabIndex        =   39
         Top             =   840
         Width           =   525
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Act"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   120
         TabIndex        =   38
         Top             =   1920
         Width           =   375
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Int"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   2640
         TabIndex        =   37
         Top             =   1920
         Width           =   285
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00C0FFC0&
      Height          =   3735
      Left            =   120
      TabIndex        =   19
      Top             =   7080
      Width           =   4335
      Begin VB.TextBox TXTDUEBYBAL 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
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
         ForeColor       =   &H000000FF&
         Height          =   420
         Left            =   3000
         Locked          =   -1  'True
         TabIndex        =   83
         Top             =   1440
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtduetobal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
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
         ForeColor       =   &H000000FF&
         Height          =   420
         Left            =   3000
         Locked          =   -1  'True
         TabIndex        =   81
         Top             =   600
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox TXTAAINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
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
         Height          =   540
         Left            =   1485
         Locked          =   -1  'True
         TabIndex        =   27
         TabStop         =   0   'False
         Text            =   " "
         Top             =   6000
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.TextBox txtctot 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H000000FF&
         Height          =   435
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   1680
         Width           =   1455
      End
      Begin VB.TextBox txtcbal 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H000000FF&
         Height          =   420
         Left            =   1440
         TabIndex        =   25
         Top             =   720
         Width           =   1455
      End
      Begin VB.TextBox txtcint 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H000000FF&
         Height          =   435
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   1200
         Width           =   1455
      End
      Begin VB.TextBox txtnetamt 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00000000&
         Height          =   420
         Left            =   1440
         TabIndex        =   23
         Top             =   2160
         Width           =   1455
      End
      Begin VB.TextBox txtnetbal 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00000000&
         Height          =   420
         Left            =   3000
         Locked          =   -1  'True
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   2640
         Width           =   1215
      End
      Begin VB.TextBox txtnetpaid 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00000000&
         Height          =   420
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   2640
         Width           =   1455
      End
      Begin VB.TextBox txtpdays 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H000000FF&
         Height          =   435
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Due By Bal"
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
         TabIndex        =   84
         Top             =   1080
         Visible         =   0   'False
         Width           =   1245
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Due To Bal"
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
         TabIndex        =   82
         Top             =   240
         Visible         =   0   'False
         Width           =   1245
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Due To Int :"
         Enabled         =   0   'False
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
         Left            =   0
         TabIndex        =   35
         Top             =   6120
         Visible         =   0   'False
         Width           =   1260
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total :"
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
         Left            =   600
         TabIndex        =   34
         Top             =   1680
         Width           =   705
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cur Int :"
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
         TabIndex        =   33
         Top             =   1200
         Width           =   945
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cur Amt :"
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
         Left            =   240
         TabIndex        =   32
         Top             =   720
         Width           =   1110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Net Amt :"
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
         Left            =   240
         TabIndex        =   31
         Top             =   2160
         Width           =   1080
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Balance"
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
         Left            =   3120
         TabIndex        =   30
         Top             =   2280
         Width           =   855
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amt Paid :"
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
         TabIndex        =   29
         Top             =   2640
         Width           =   1170
      End
      Begin VB.Label Label30 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Months :"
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
         TabIndex        =   28
         Top             =   240
         Width           =   990
      End
   End
   Begin VB.TextBox TYPED 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   495
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.CommandButton CMDSEARCH 
      BackColor       =   &H00FFFF80&
      Caption         =   "Sea&rch"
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
      Left            =   6720
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton DUEDET 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Due Details"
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
      Left            =   5640
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   3360
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Day Book"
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
      Left            =   8880
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3960
      Width           =   975
   End
   Begin VB.CommandButton CMDDEL 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Delete"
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
      Left            =   4560
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   3960
      Width           =   975
   End
   Begin VB.CommandButton CMDPOST 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Modify"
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
      Left            =   5640
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   3960
      Width           =   975
   End
   Begin VB.CommandButton CMDINTPAID 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Int Paid"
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
      Left            =   4560
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton CMDCC 
      BackColor       =   &H00E0E0E0&
      Caption         =   "C C"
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
      Left            =   7800
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton CMDBC 
      BackColor       =   &H00E0E0E0&
      Caption         =   "B.C."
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
      Left            =   7800
      MaskColor       =   &H00C0E0FF&
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   3960
      Width           =   975
   End
   Begin VB.TextBox TXTMACNO 
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   495
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   600
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txthname 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   495
      Left            =   4560
      Locked          =   -1  'True
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   0
      Width           =   6495
   End
   Begin MSDataGridLib.DataGrid DG1 
      Height          =   5535
      Left            =   4560
      TabIndex        =   130
      Top             =   4560
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   9763
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   24
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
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
   Begin VB.Label Label44 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bank AC :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   15465
      TabIndex        =   182
      Top             =   8160
      Width           =   1035
   End
   Begin VB.Label LBLCUSBNAC 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   16485
      TabIndex        =   181
      Top             =   8160
      Width           =   3795
   End
   Begin VB.Label lblso 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "S / O :"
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
      Left            =   11760
      TabIndex        =   178
      Top             =   120
      Width           =   660
   End
   Begin VB.Image GIMG 
      Height          =   2175
      Left            =   15480
      Stretch         =   -1  'True
      Top             =   8640
      Width           =   4095
   End
   Begin VB.Label Label42 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PASS :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   15495
      TabIndex        =   169
      Top             =   6960
      Width           =   975
   End
   Begin VB.Label Label41 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ATM :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   15525
      TabIndex        =   168
      Top             =   6360
      Width           =   855
   End
   Begin VB.Label Label40 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CARD :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   15480
      TabIndex        =   167
      Top             =   7560
      Width           =   1005
   End
   Begin VB.Label Label35 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Last Paid"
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
      Left            =   15480
      TabIndex        =   145
      Top             =   4680
      Width           =   1020
   End
   Begin VB.Label Label34 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "REF"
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
      Height          =   330
      Left            =   6120
      TabIndex        =   92
      Top             =   10200
      Width           =   450
   End
   Begin VB.Label Label33 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "APPROVED"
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
      Height          =   330
      Left            =   10320
      TabIndex        =   91
      Top             =   10200
      Width           =   1365
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "NAME :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   555
      Left            =   3000
      TabIndex        =   87
      Top             =   0
      Width           =   1305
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
      Left            =   10080
      TabIndex        =   80
      Top             =   6480
      Visible         =   0   'False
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
      Left            =   9960
      TabIndex        =   79
      Top             =   6960
      Visible         =   0   'False
      Width           =   690
   End
   Begin VB.Label lblbc 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   " "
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
      TabIndex        =   78
      Top             =   3120
      Width           =   75
   End
   Begin VB.Image img 
      Height          =   2775
      Left            =   0
      Stretch         =   -1  'True
      Top             =   600
      Width           =   4335
   End
End
Attribute VB_Name = "frmsgfrec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim A123, B123, C123
Dim INTCALINT
Dim ww
Dim TOT, HH As Double
'Dim inttot
'Dim CMD As Command
Private Sub ok2()
On Error GoTo err

Dim rr As rdoResultset
Dim i, J, k, l, DT, P, r, per, M, NET
Dim ac, RP, AA, SL
Dim up As rdoResultset
Dim REPAMT


inttot.Text = Val(txtpayint.Text)
TOT = Val(txtamtpaid.Text)
Set rr = RCC.OpenResultset("select * from interest where acno=" & Val(TXTACNO.Text) & " and balsts='T' AND TYPE='" & TXTTYPE.Text & "'")
i = rr("oldbal")
If TOT >= i Then
TOT = TOT - i
J = rr("slno")
Set up = RCC.OpenResultset("update interest set  USR='" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "',oldbal=0,repdt='" & TXTDATE.Text & "', olddt='" & TXTDATE.Text & "', repamt=repamt+" & i & ", bal=bal-" & i & ",balsts='F'  where acno=" & Val(TXTACNO.Text) & "  AND TYPE='" & TXTTYPE.Text & "' and slno=" & J)
ElseIf i > 0 And TOT < i Then
REPAMT = i - TOT
J = rr("slno")
Set up = RCC.OpenResultset("update interest set  USR='" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "',balsts='T',oldbal=oldbal-" & TOT & ",repdt='" & TXTDATE.Text & "', olddt='" & TXTDATE.Text & "', repamt=repamt+" & TOT & ", bal=bal-" & TOT & " where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and slno=" & J)
TOT = 0
End If
Call part3




err:
If err.Number = 40009 Then
Call part3
End If







End Sub
Private Sub part3()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim old As rdoResultset
Dim up1 As rdoResultset
Dim RR4 As rdoResultset
Dim CHK, MINI
Dim i, J, k, l, DT, P, r, per, M, NET
Dim ac, RP, AA, SL


If TOT > 0 Then
'Set RR = RCC.OpenResultset("select * from interest where acno=" & Val(txtacno.Text) & " and sts='T' and duedt<='" & txtdate.Text & "' AND TYPE='" & TXTTYPE.Text & "' order by slno", rdOpenDynamic)
Set rr = RCC.OpenResultset("select * from interest where acno=" & Val(TXTACNO.Text) & " and sts='T'  AND TYPE='" & TXTTYPE.Text & "' order by slno", rdOpenDynamic)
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
M = 0
NET = 0
ac = 0
RP = 0
P = Val(rr("amt"))
DT = DateDiff("d", rr("duedt"), TXTDATE.Text)
    If DT >= 0 Then
    r = Val(TXTLATE.Text)
    per = r / 100
    i = P * per
    J = i / 30
    k = J * DT
    l = Round(k)

    NET = l + P
    ac = Val(TOT)
        If ac >= P Then
        TOT = ac - P
        RP = P
        M = rr("slno")
        Set RR1 = RCC.OpenResultset("update intereST SET USR='" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "', BALSTS='F', days=" & DT & ", latefine=" & l & ",repamt=REPAMT+" & P & ",repdt='" & TXTDATE.Text & "',sts='F',BAL=bal-" & P & ",OLDINT=" & l & ",OLDBAL=0,SYSOLDINT=" & l & ",SYSOLDBAL=0 where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and slno=" & M)
        ElseIf ac < P And ac > 0 Then
        TOT = ac - P
        RP = P
        M = rr("slno")
        Set RR1 = RCC.OpenResultset("update intereST SET USR='" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "', BALSTS='T', days=" & DT & ", latefine=" & l & ",repamt=REPAMT+" & ac & ",repdt='" & TXTDATE.Text & "',sts='F',BAL=bal-" & ac & ",OLDINT=" & l & ",OLDBAL=" & P - ac & ",SYSOLDINT=" & l & ",SYSOLDBAL=0 where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and slno=" & M)
        rr.MoveLast
        End If
    Else
    ac = Val(TOT)
        If ac >= P Then
        Set RR2 = RCC.OpenResultset("select NVL(min(slno),0) as mi from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and sts='T'")
    
        MINI = RR2("mi")
        M = rr("slno")
    
                If MINI = M Then
                TOT = ac - P
                RP = P
            
                Set RR1 = RCC.OpenResultset("update intereST SET USR='" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "', BALSTS='F', days=0, latefine=0,repamt=REPAMT+" & P & ",repdt='" & TXTDATE.Text & "',sts='F',BAL=0,OLDINT=0,OLDBAL=0,SYSOLDINT=0,SYSOLDBAL=0 where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and slno=" & M)
                End If
        ElseIf ac < P And ac > 0 Then
        Set RR2 = RCC.OpenResultset("select NVL(min(slno),0) as mi from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and sts='T'")
    
        MINI = RR2("mi")
        M = rr("slno")
    
                If MINI = M Then
                TOT = ac - P
                RP = P
            
                Set RR1 = RCC.OpenResultset("update intereST SET USR='" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "', BALSTS='T', days=0, latefine=0,repamt=REPAMT+" & ac & ",repdt='" & TXTDATE.Text & "',sts='F',BAL=0,OLDINT=0,OLDBAL=" & P - ac & ",SYSOLDINT=0,SYSOLDBAL=0 where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and slno=" & M)
                End If

        End If
    End If
rr.MoveNext
Loop Until rr.EOF
End If
End If


If TOT > 0 Then
Set RR2 = RCC.OpenResultset("select NVL(min(slno),0) as mi from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and sts='T'")

MINI = RR2("mi")

Set RR3 = RCC.OpenResultset("select * from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and sts='T' and SLNO=" & MINI)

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
Set rr = RCC.OpenResultset("update interest set  USR='" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "',days=" & DT & ", latefine=" & l & ",oldint=" & l & ", repdt='" & TXTDATE.Text & "',repamt=repamt+" & Val(TOT) & ",bal=BAL-" & Val(TOT) & ",oldbal=" & Val(ac) & ",sysoldbal=" & Val(ac) & ",sts='F',balsts='T' where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and slno=" & MINI)
Else
ac = P - TOT
Set rr = RCC.OpenResultset("update interest set  USR='" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "',days=0, latefine=0,oldint=0, repdt='" & TXTDATE.Text & "',repamt=repamt+" & Val(TOT) & ",bal=BAL-" & Val(TOT) & ",oldbal=" & Val(ac) & ",sysoldbal=" & Val(ac) & ",sts='F',balsts='T' where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and slno=" & MINI)
End If
End If
TOT = 0

Set RR3 = RCC.OpenResultset("select NVL(sum(latefine),0) as s from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
txtfine.Text = RR3("s")
Set RR4 = RCC.OpenResultset("select NVL(sum(amt),0) as a from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
TXTAMT.Text = RR4("a")
TXTTOT.Text = Val(TXTAMT.Text) + Val(txtfine.Text)

End Sub


Private Sub CMDALLPIN_Click()
On Local Error Resume Next
Dim PAS, DL As rdoResultset, rr As rdoResultset, R1 As rdoResultset, CMD As New Command

If fmlogin.txtUser <> "DRS" Then
PAS = InputBox("PLEASE ENTER PASSWORD !!", "PASSWORD")
If PAS <> "ATMKEY" Then MsgBox "WRONG": Exit Sub
End If
Set DL = RCC.OpenResultset("delete from REPDAYBOOK")

Set rr = RCC.OpenResultset("SELECT ROWNUM,ACNO,TYPE,HNAME,ATMNO,BN,ATMPIN,BAL,AMT,AC,TY,DTO FROM (select A.ACNO,A.TYPE,A.HNAME,A.ATMNO,A.BN,A.ATMPIN,A.BAL,B.AMT,B.ACNO AS AC,B.TYPE AS TY,C.BAL AS DTO from NEWENTRY  A,INTEREST B,DUETOREC C where C.CSTS='C' AND C.ACNO=A.ACNO AND A.TYPE=C.DUETYP AND A.STS='T' and (A.ATMPIN<>'0' AND A.ATMPIN<>' ' AND A.ATMPIN IS NOT NULL) AND B.ACNO=A.ACNO AND B.TYPE=A.TYPE AND B.SLNO=2  ORDER BY BN,TYPE,ACNO) ORDER BY ROWNUM")

Do

Set R1 = RCC.OpenResultset("SELECT NVL(MAX(ACNO),0) AS AC FROM ATMSTS WHERE STS='OUT' AND TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)

If R1!ac = 0 Then
Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,TYPE,ACNO,NAME,ACHEAD,SUBHEAD,REC,PAY,TOT,SUBTOT,STS) VALUES(" & rr!ROWNUM & ",'" & rr!ty & "'," & rr!ac & ",'" & rr!HNAME & "','" & rr!ATMNO & "','" & rr!BN & "'," & rr!ATMPIN & "," & rr!BAL & "," & rr!AMT & "," & rr!DTO & ",'')")
Else
Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,TYPE,ACNO,NAME,ACHEAD,SUBHEAD,REC,PAY,TOT,SUBTOT,STS) VALUES(" & rr!ROWNUM & ",'" & rr!ty & "'," & rr!ac & ",'" & rr!HNAME & "','" & rr!ATMNO & "','" & rr!BN & "'," & rr!ATMPIN & "," & rr!BAL & "," & rr!AMT & "," & rr!DTO & ",'OUT')")
End If
rr.MoveNext
Loop Until rr.EOF

'Exit Sub

CMD.ActiveConnection = de.cn
'CMD.CommandText = "SELECT ROWNUM,ACNO,TYPE,HNAME,ATMNO,BN,ATMPIN,BAL,AMT,AC,TY,DTO FROM (select A.ACNO,A.TYPE,A.HNAME,A.ATMNO,A.BN,A.ATMPIN,A.BAL,B.AMT,B.ACNO AS AC,B.TYPE AS TY,C.BAL AS DTO from NEWENTRY  A,INTEREST B,DUETOREC C where C.CSTS='C' AND C.ACNO=A.ACNO AND A.TYPE=C.DUETYP AND A.STS='T' and (A.ATMPIN<>'0' AND A.ATMPIN<>' ' AND A.ATMPIN IS NOT NULL) AND B.ACNO=A.ACNO AND B.TYPE=A.TYPE AND B.SLNO=2  ORDER BY BN,TYPE,ACNO) ORDER BY ROWNUM"
CMD.CommandText = "SELECT * FROM REPDAYBOOK ORDER BY SLNO"
Set REPATMPIN.DataSource = CMD.Execute
'REPATMPIN.Sections(2).Controls("LBLnam").Caption = Trim(TXTTYPE.Text) + " - " + Trim(TXTACNO.Text) + " - " + Trim(txthname.Text)
REPATMPIN.Show



End Sub

Private Sub CMDATMOUT_Click()
On Local Error Resume Next
Dim NAM
NAM = InputBox("PLEASE ENTER NAME", "NAME", "HEMA")
If NAM = "" Then Exit Sub
Dim RR0 As rdoResultset
Dim rr As rdoResultset
Set RR0 = RCC.OpenResultset("select NVL(MAX(SLNO),0)+1 AS SL1 from ATMSTS where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set rr = RCC.OpenResultset("INSERT INTO ATMSTS VALUES (" & RR0!SL1 & "," & Val(TXTACNO.Text) & " ,'" & TXTTYPE.Text & "','" & Format(Now, "DD-MMM-YY") & "','" & Format(Now, "HH:MM AM/PM") & "','" & Left(Trim(fmlogin.txtUser.Text) + "-" + Trim(NAM), 150) & "','','','OUT')")
MsgBox "SUCCESSFULLY OUT", 32
CMDATMOUT.Enabled = False
CMDATMOUT.BackColor = vbRed
CMDATMIN.Enabled = True
End Sub

Private Sub CMDATMIN_Click()
On Local Error Resume Next

Dim rr As rdoResultset
Set rr = RCC.OpenResultset("UPDATE ATMSTS SET STS='IN',IDAT='" & Format(Now, "DD-MMM-YY") & "',ITIM='" & Format(Now, "HH:MM AM/PM") & "' where type='" & Trim(TXTTYPE.Text) & "' AND acno=" & Val(TXTACNO.Text) & "  AND STS='OUT'")
CMDATMIN.Enabled = False
CMDATMOUT.BackColor = vbGreen
MsgBox "SUCCESSFULLY IN", 32

End Sub

Private Sub CMDATMREP_Click()
On Local Error Resume Next
Set CMD = New Command
CMD.ActiveConnection = de.cn

If Trim(TXTTYPE.Text) = "" Or Val(TXTACNO.Text) = 0 Or Trim(txthname.Text) = "" Then Exit Sub
CMD.CommandText = "select * from ATMSTS  where type='" & Trim(TXTTYPE.Text) & "' AND acno=" & Val(TXTACNO.Text) & "  ORDER BY ODAT "
CMD.CommandType = adCmdText
Set REPATM.DataSource = CMD.Execute
REPATM.Sections(2).Controls("LBLnam").Caption = Trim(TXTTYPE.Text) + " - " + Trim(TXTACNO.Text) + " - " + Trim(txthname.Text)
REPATM.Show

End Sub

Private Sub CMDBRDET_Click()
With frmbrokerdet
.TXTACNO.Text = Val(TXTACNO.Text)
.TXTTYPE.Text = TXTTYPE.Text
.txtcname.Text = txthname.Text
.txtcaddr.Text = txthaddr.Text
.txtbrname.Text = TXTRCSTS.Text
.LBLDBY.Caption = TXTDUEBYTOT.Text


.Show
End With

End Sub

Private Sub CMDCC_Click()
On Local Error Resume Next
If Val(TXTACNO.Text) = 0 Then Exit Sub
Dim rr As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, RR3 As rdoResultset, RR4 As rdoResultset
Dim ADT As Date, TDT As Date, DY, DTOI, DTNI, DTTI, REA, A As String
Dim bi As rdoResultset, BIM As rdoResultset
Dim b, C, CEZAMT, CEZNAM As String
'LGEX = 0
If Val(txtnetbal.Text) = 0 Then
MsgBox "Please click details"
TXTACNO.SetFocus
Else
    If CMDCC.BackColor <> vbRed Then
    
    With FRMSEI
    .LBLTYP.Caption = TXTTYPE.Text
    .LBLACNO.Caption = Val(TXTACNO.Text)
    .CMDSEI.Enabled = True
    .lblhname = txthname
'    If Val(LGEX) = 1 Then
'    Unload FRMSEI
'    Exit Sub
'    End If
    .Show 1
    End With
    Else
    
    FRMDUETOREC.TXTDETAIL.Text = "CEASING CHG RL"
    FRMDUETOREC.TXTACNO.Text = TXTACNO.Text
    FRMDUETOREC.TXTDTYP.Text = TXTTYPE.Text
    
'        If Val(LGEX) = 1 Then
'        Unload FRMDUETOREC
'        Exit Sub
'        End If
        FRMDUETOREC.Show
    '.CMDREA.Enabled = True
    End If
Call ces
Exit Sub

Set RR1 = RCC.OpenResultset("SELECT NVL(MAX(SLNO),0)+1 AS SL FROM SEA WHERE  TYPE='" & Trim(TXTTYPE.Text) & "' AND ACNO=" & Val(TXTACNO.Text))
b = RR1("SL") + 1


'A = InputBox("ENTER Ceasing = C or Realese = R", "CEASING")
    If CMDCC.BackColor <> vbRed Then
    CEZAMT = InputBox("CEASING CHARGES. RS :", "CEASING CHARGES AMOUNT RS")
    If Val(CEZAMT) = 0 Then Exit Sub
    CEZNAM = InputBox("CEASING PERSON NAME :", "CEASING PERSON NAME")
    If CEZNAM = "" Then Exit Sub
        'Set bi = RcC.OpenResultset("select nvl(max(Slno),0)+1 as ma from repbill1 where type='BMISS'")
        'Set BIM = RCC.OpenResultset("select nvl(max(Slno),0)+1 as ma from repbill1 where type='VOU'")
            
            Set rr = RCC.OpenResultset("INSERT INTO SEA VALUES (" & Val(TXTACNO.Text) & " ,'" & Trim(TXTTYPE.Text) & "','" & txthname.Text & "','" & TXTDATE.Text & "','T','" & TXTVEH.Text & "','" & TXTMODEL.Text & "'," & Val(txtnetbal.Text) & ",'" & txtmake.Text & "','" & txttime.Text & "'," & b & ",'','0',' ')")
            'FRMINCOME.Show
            'FRMINCOME.txtbillno.Text = Val(txtacno.Text)
            'FRMINCOME.txttype.Text = txttype.Text
            'FRMINCOME.txtlno.Text = txthname.Text
            'FRMINCOME.CBOCODE.Text = "CEASING CHG"
            'FRMINCOME.TXTPAR.SetFocus
            Set rr = RCC.OpenResultset("insert into miss values('CEASING CHG','" & TXTDATE.Text & "','" & CEZNAM & "'," & Val(CEZAMT) & ",'T')")
            Set rr = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & Trim(TXTTYPE.Text) & "'," & Val(TXTACNO.Text) & ",'" & Trim(txthname.Text) & "',0," & Val(CEZAMT) & ",0,'" & Trim(fmlogin.txtUser.Text) + " " + Trim(TXTCOL.Text) & "','" & "SEIZED " + Trim(CEZNAM) & "','" & TXTDATE.Text & "','MISS INCOME A/C','CEASING CHG','" & SYSNAM & "')")
            'Set RR = RcC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & bi("MA") & " WHERE TYPE='BMISS'")
    
    Set RR2 = RCC.OpenResultset("select NVL(max(slno),0)+1 as sl1 from DUETOREC")
    Set RR3 = RCC.OpenResultset("SELECT * FROM DUETOREC WHERE ACNO=" & Val(TXTACNO.Text) & "  and DUEtyp='" & Trim(TXTTYPE.Text) & "' AND CSTS='C'")
    Set RR4 = RCC.OpenResultset("SELECT * FROM duemaster WHERE ACNO=" & Val(TXTACNO.Text) & "  and DUEtyp='" & Trim(TXTTYPE.Text) & "' and typE='DUETO'")
    ADT = Format(RR3!REPDT, "DD-MMM-YY")
    TDT = TXTDATE.Text
    DY = DateDiff("D", ADT, TDT)
    DTOI = RR3("BALINT")
    DTNI = Round(((Val(RR3("ACTAMT")) * (RR4!Int / 100)) / 30) * DY)
    DTTI = DTOI + DTNI
    Set rr = RCC.OpenResultset("UPDATE DUETOREC SET CSTS='F' WHERE  DUETYP='" & Trim(TXTTYPE.Text) & "' AND ACNO=" & Val(TXTACNO.Text))
    'Set RR = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & RR2!SL1 & "," & Val(TXTACNO.Text) & ",'" & TRIM(txttype.Text) & "'," & RR3!actamt & "," & Val(RR4!Int) & ",'" & ADT & "',0,'" & TXTDATE.Text & "'," & Val(DY) & "," & DTTI & ",0," & DTTI + RR3("ACTAMT") & ",'T','" & txthname.Text & "','C',0," & RR3!bal & "," & CEZAMT & "," & RR3!bal + CEZAMT & "," & RR3!actamt & ",'" & "CEASING CHG" + Trim(CEZNAM) & "','DUETO','" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "')")
    Set rr = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & RR2!SL1 & "," & Val(TXTACNO.Text) & ",'DUETO'," & Val(Val(RR3!actamt) + Val(CEZAMT)) & "," & Val(RR4!Int) & ",'" & ADT & "',0,'" & TXTDATE.Text & "'," & Val(DY) & "," & DTTI & ",0," & Val(Val(DTTI) + Val(RR3("ACTAMT")) + Val(CEZAMT)) & ",'T','" & txthname.Text & "','C',0," & RR3!BAL & "," & Val(CEZAMT) & "," & Val(Val(RR3!BAL) + Val(CEZAMT)) & "," & Val(Val(RR3!actamt) + Val(CEZAMT)) & ",'" & "CEASING CHG" + Trim(CEZNAM) & "','" & Trim(TXTTYPE) & "','" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "')")
    Set rr = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & Trim(TXTTYPE.Text) & "',0,'" & txthname.Text & "',0,0," & Val(CEZAMT) & ",'" & Trim(fmlogin.txtUser.Text) + " " + Trim(TXTCOL.Text) & "','" & "CEASING CHG" + Trim(CEZNAM) & "','" & TXTDATE.Text & "','DUETO A/C','DUETO A/C','" & SYSNAM & "')")
    'Set RR = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & Val(BIM!MA) & " WHERE TYPE='VOU'")
    
    Else
        REA = MsgBox("Are You Sure !! Continue !! With Out Receiving Dueto Amount", vbYesNo)
        If REA = vbNo Then Exit Sub

    Set rr = RCC.OpenResultset("UPDATE SEA SET STS='F',DAT='" & TXTDATE.Text & "' , TIM='" & txttime.Text & "' whERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='" & Trim(TXTTYPE.Text) & "'  and STS='T'")
    MsgBox "RELEASED !!"
    End If

End If
Call ces


End Sub

Private Sub CMDCHQ_Click()
If Val(TXTACNO) = 0 Then Exit Sub
FRMCHQ.TXTTP = TXTTYPE
FRMCHQ.TXTAC = Val(TXTACNO)

FRMCHQ.Show

End Sub

Private Sub CMDDB_Click()
frmdaysheet.Show
End Sub

Private Sub CMDHAND_Click()

On Local Error Resume Next
HH = 1
Dim INS As rdoResultset, rr As rdoResultset, RR1 As rdoResultset

Set rr = RCC.OpenResultset("select * from HHCOL WHERE SAVSTS='NO' AND STS='YES' AND TYPE='RAF' ORDER BY TYPE,ACNO")

Set RR1 = RCC.OpenResultset("select NVL(SUM(COL),0) AS CL from HHCOL WHERE SAVSTS='NO' AND STS='YES' AND TYPE='RAF'")
If rr.EOF = True Then Exit Sub

Do

TXTACNO.Text = rr!ACNO
txtacno_LostFocus
Command2_Click
txtamtpaid.Text = rr!COL
txtpayint.Text = 0
TXTCOL.Text = rr!agnt

cmdok_Click

'Set INS = RCC.OpenResultset("UPDATE HHCOL SET SAVSTS='YES' WHERE TYPE='" & RR!Type & "' AND ACNO=" & RR!ACNO)

rr.MoveNext
Loop Until rr.EOF
HH = 0

MsgBox "COMPLETED"

formcoin.TXTNAME.Text = "REC"
formcoin.txtmainamt = 0
formcoin.txtmainamt.Text = Val(RR1!cl)
formcoin.TXTACNO.Text = 0
formcoin.TXTTYPE.Text = "RAF"
formcoin.txtpar.Text = "RAF RECEIPT"
formcoin.RP.Caption = "Receipt"
formcoin.Show
End Sub



Private Sub CMDPB_Click()
On Local Error Resume Next
Set CMD = New Command
CMD.ActiveConnection = de.cn
Dim RR3 As rdoResultset, RR4 As rdoResultset, RR5 As rdoResultset, RR6 As rdoResultset, rr7 As rdoResultset
Dim INS As rdoResultset, rr As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, DUENO, PGCNT, FDNO, TDNO, FPG, TPG

If Trim(TXTTYPE.Text) = "" Or Val(TXTACNO.Text) = 0 Or Trim(txthname.Text) = "" Then Exit Sub
Set RR3 = RCC.OpenResultset("select * from NEWENTRY where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))

Set RR4 = RCC.OpenResultset("select NVL(MAX(AMT),0) AS EMI from INTEREST where SLNO=1 AND type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set RR5 = RCC.OpenResultset("select NVL(MAX(AMT),0) AS EMI from INTEREST where SLNO=2 AND type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set rr7 = RCC.OpenResultset("select NVL(MAX(SLNO),0) AS SL from INTEREST where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set RR6 = RCC.OpenResultset("select NVL(MAX(AMT),0) AS EMI,max(duedt) as Cdt from INTEREST where SLNO=" & rr7!SL & " AND type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))

CMD.CommandText = "select * from NEWENTRY where type='" & Trim(TXTTYPE.Text) & "' AND acno=" & Val(TXTACNO.Text)
CMD.CommandType = adCmdText
Set REPPB.DataSource = CMD.Execute
REPPB.Show 1

CMD.CommandText = "select * from NEWENTRY where type='" & Trim(TXTTYPE.Text) & "' AND acno=" & Val(TXTACNO.Text)
CMD.CommandType = adCmdText
With REPPB2
Set .DataSource = CMD.Execute
.Sections(2).Controls!lbldt.Caption = "Loan : " & RR3!DAT
.Sections(2).Controls!lblCdt.Caption = "End : " & RR6!CDT
.Sections(2).Controls!lblamt.Caption = RR3!MAMT

If Val(RR4!EMI) = Val(RR5!EMI) = Val(RR6!EMI) Then
'.Sections(2).Controls!LBLFM.Caption = "1TO23"
'.Sections(2).Controls!LBLFPM.Caption = "50000"
'.Sections(2).Controls!LBLTM.Caption = 24
'.Sections(2).Controls!LBLTPM.Caption = 42000
ElseIf Val(RR4!EMI) = Val(RR5!EMI) Then
.Sections(2).Controls!LBLFM.Caption = "1 To " & rr7!SL - 1
.Sections(2).Controls!LBLFPM.Caption = RR4!EMI
.Sections(2).Controls!LBLTM.Caption = rr7!SL
.Sections(2).Controls!LBLTPM.Caption = RR6!EMI
ElseIf Val(RR5!EMI) = Val(RR6!EMI) Then
.Sections(2).Controls!LBLFM.Caption = 1
.Sections(2).Controls!LBLFPM.Caption = RR4!EMI
.Sections(2).Controls!LBLTM.Caption = "2 To " & rr7!SL
.Sections(2).Controls!LBLTPM.Caption = RR6!EMI
End If
.Show 1
End With



Set rr = RCC.OpenResultset("select NVL(COUNT(SLNO),0) AS CNT from INTEREST where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))

Set INS = RCC.OpenResultset("delete from repdaybook")
PGCNT = 1
If Val(rr!CNT) = 0 Then Exit Sub

If Val(rr!CNT) < 31 Then
For DUENO = 1 To 15
Set RR1 = RCC.OpenResultset("select * from INTEREST where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & DUENO)
Set RR2 = RCC.OpenResultset("select * from INTEREST where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & DUENO + 15)
    If RR2.EOF = False Then
    Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,PAY,REC,ACHEAD,SUBHEAD) VALUES(" & RR1!SLNO & "," & RR2!SLNO & "," & RR1!AMT & "," & RR2!AMT & ",'" & Format(RR1!DUEDT, "DD-MM-YY") & "','" & Format(RR2!DUEDT, "DD-MM-YY") & "')")
    ElseIf RR1.EOF = False And RR2.EOF = True Then
    Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,PAY,ACHEAD) VALUES(" & RR1!SLNO & "," & DUENO + 15 & "," & RR1!AMT & ",'" & Format(RR1!DUEDT, "DD-MM-YY") & "')")
    ElseIf RR1.EOF = True And RR2.EOF = True Then
    Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO) VALUES(" & DUENO & "," & DUENO + 15 & ")")
    
    End If

Next
    CMD.CommandText = "select * from REPDAYBOOK order by slno"
    CMD.CommandType = adCmdText
    Set REPPBDUE.DataSource = CMD.Execute
    REPPBDUE.Sections(2).Controls!LBLP1.Caption = "1"
    REPPBDUE.Sections(2).Controls!LBLP2.Caption = "2"
    REPPBDUE.Show 1
ElseIf Val(rr!CNT) > 29 And Val(rr!CNT) < 61 Then
'FDNO = 45
'TDNO = 0
'For PGCNT = 1 To 2
Do
If PGCNT = 1 Then
FPG = 4
TPG = 1
FDNO = 45
TDNO = 0
ElseIf PGCNT = 2 Then
FPG = 2
TPG = 3
FDNO = 15
TDNO = 30
End If
    
    For DUENO = 1 To 15
    Set RR1 = RCC.OpenResultset("select * from INTEREST where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & FDNO + DUENO)
    Set RR2 = RCC.OpenResultset("select * from INTEREST where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & TDNO + DUENO)
        If RR1.EOF = True And RR2.EOF = True Then
        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO) VALUES(" & DUENO & "," & TDNO + DUENO & ")")
        ElseIf RR1.EOF = False And RR2.EOF = True Then
        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,PAY,ACHEAD) VALUES(" & RR1!SLNO & "," & TDNO + DUENO & "," & RR1!AMT & ",'" & Format(RR1!DUEDT, "DD-MM-YY") & "')")
        ElseIf RR2.EOF = False And RR1.EOF = True Then
        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,REC,SUBHEAD) VALUES(" & FDNO + DUENO & "," & RR2!SLNO & "," & RR2!AMT & ",'" & Format(RR2!DUEDT, "DD-MM-YY") & "')")
        ElseIf RR2.EOF = False Then
        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,PAY,REC,ACHEAD,SUBHEAD) VALUES(" & RR1!SLNO & "," & RR2!SLNO & "," & RR1!AMT & "," & RR2!AMT & ",'" & Format(RR1!DUEDT, "DD-MM-YY") & "','" & Format(RR2!DUEDT, "DD-MM-YY") & "')")
        End If
        
        
'        If RR2.EOF = False Then
'        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,PAY,REC,ACHEAD,SUBHEAD) VALUES(" & RR1!slno & "," & RR2!slno & "," & RR1!AMT & "," & RR2!AMT & ",'" & Format(RR1!DUEDT, "DD-MM-YY") & "','" & Format(RR2!DUEDT, "DD-MM-YY") & "')")
'        ElseIf RR1.EOF = False And RR2.EOF = True Then
'        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,PAY,ACHEAD) VALUES(" & RR1!slno & "," & TDNO + DUENO & "," & RR1!AMT & ",'" & Format(RR1!DUEDT, "DD-MM-YY") & "')")
'        ElseIf RR1.EOF = True And RR2.EOF = True Then
'        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO) VALUES(" & DUENO & "," & TDNO + DUENO & ")")
'
'        End If
    Next DUENO
    CMD.CommandText = "select * from REPDAYBOOK order by slno"
    CMD.CommandType = adCmdText
    Set REPPBDUE.DataSource = CMD.Execute
    REPPBDUE.Sections(2).Controls!LBLP1.Caption = FPG
    REPPBDUE.Sections(2).Controls!LBLP2.Caption = TPG
    REPPBDUE.Show 1
Set INS = RCC.OpenResultset("delete from repdaybook")
PGCNT = PGCNT + 1
Loop Until Val(PGCNT) > 2
'FDNO = 15
'TDNO = 30
'Next PGCNT

ElseIf Val(rr!CNT) > 59 And Val(rr!CNT) < 121 Then
'FDNO = 45
'TDNO = 0
'For PGCNT = 1 To 2
Do
If PGCNT = 1 Then
FPG = 8
TPG = 1
FDNO = 105
TDNO = 0
ElseIf PGCNT = 2 Then
FPG = 2
TPG = 7
FDNO = 15
TDNO = 90
ElseIf PGCNT = 3 Then
FPG = 6
TPG = 3
FDNO = 75
TDNO = 30
ElseIf PGCNT = 4 Then
FPG = 4
TPG = 5
FDNO = 45
TDNO = 60
End If
    
    For DUENO = 1 To 15
    Set RR1 = RCC.OpenResultset("select * from INTEREST where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & FDNO + DUENO)
    Set RR2 = RCC.OpenResultset("select * from INTEREST where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & TDNO + DUENO)
        If RR1.EOF = True And RR2.EOF = True Then
        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO) VALUES(" & DUENO & "," & TDNO + DUENO & ")")
        ElseIf RR1.EOF = False And RR2.EOF = True Then
        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,PAY,ACHEAD) VALUES(" & RR1!SLNO & "," & TDNO + DUENO & "," & RR1!AMT & ",'" & Format(RR1!DUEDT, "DD-MM-YY") & "')")
        ElseIf RR2.EOF = False And RR1.EOF = True Then
        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,REC,SUBHEAD) VALUES(" & FDNO + DUENO & "," & RR2!SLNO & "," & RR2!AMT & ",'" & Format(RR2!DUEDT, "DD-MM-YY") & "')")
        ElseIf RR2.EOF = False Then
        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,PAY,REC,ACHEAD,SUBHEAD) VALUES(" & RR1!SLNO & "," & RR2!SLNO & "," & RR1!AMT & "," & RR2!AMT & ",'" & Format(RR1!DUEDT, "DD-MM-YY") & "','" & Format(RR2!DUEDT, "DD-MM-YY") & "')")
        End If
        
        
'        If RR2.EOF = False Then
'        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,PAY,REC,ACHEAD,SUBHEAD) VALUES(" & RR1!slno & "," & RR2!slno & "," & RR1!AMT & "," & RR2!AMT & ",'" & Format(RR1!DUEDT, "DD-MM-YY") & "','" & Format(RR2!DUEDT, "DD-MM-YY") & "')")
'        ElseIf RR1.EOF = False And RR2.EOF = True Then
'        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO,PAY,ACHEAD) VALUES(" & RR1!slno & "," & TDNO + DUENO & "," & RR1!AMT & ",'" & Format(RR1!DUEDT, "DD-MM-YY") & "')")
'        ElseIf RR1.EOF = True And RR2.EOF = True Then
'        Set INS = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,LNO) VALUES(" & DUENO & "," & TDNO + DUENO & ")")
'
'        End If
    Next DUENO
    CMD.CommandText = "select * from REPDAYBOOK order by slno"
    CMD.CommandType = adCmdText
    REPPBDUE.Sections(2).Controls!LBLP1.Caption = FPG
    REPPBDUE.Sections(2).Controls!LBLP2.Caption = TPG
    Set REPPBDUE.DataSource = CMD.Execute
    REPPBDUE.Show 1
Set INS = RCC.OpenResultset("delete from repdaybook")
PGCNT = PGCNT + 1
Loop Until Val(PGCNT) > 4
'FDNO = 15
'TDNO = 30
'Next PGCNT
End If

End Sub
Private Sub CMDPBOUT_Click()
On Local Error Resume Next
Dim NAM
NAM = InputBox("PLEASE ENTER NAME", "PASS BOOK OUT", "HEMA")
If NAM = "" Then Exit Sub
Dim RR0 As rdoResultset
Dim rr As rdoResultset
Set RR0 = RCC.OpenResultset("select NVL(MAX(SLNO),0)+1 AS SL1 from PBSTS where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set rr = RCC.OpenResultset("INSERT INTO PBSTS VALUES (" & RR0!SL1 & "," & Val(TXTACNO.Text) & " ,'" & TXTTYPE.Text & "','" & Format(Now, "DD-MMM-YY") & "','" & Format(Now, "HH:MM AM/PM") & "','" & Left(Trim(fmlogin.txtUser.Text) + "-" + Trim(NAM), 150) & "','','','OUT')")
MsgBox "SUCCESSFULLY OUT", 32
CMDPBOUT.Enabled = False
CMDPBOUT.BackColor = vbRed
CMDPBIN.Enabled = True
End Sub
Private Sub CMDPBIN_Click()
On Local Error Resume Next

Dim rr As rdoResultset
Set rr = RCC.OpenResultset("UPDATE PBSTS SET STS='IN',IDAT='" & Format(Now, "DD-MMM-YY") & "',ITIM='" & Format(Now, "HH:MM AM/PM") & "' where type='" & Trim(TXTTYPE.Text) & "' AND acno=" & Val(TXTACNO.Text) & "  AND STS='OUT'")
CMDPBIN.Enabled = False
CMDPBOUT.BackColor = vbGreen
MsgBox "SUCCESSFULLY IN", 32

End Sub

Private Sub CMDPBREP_Click()
On Local Error Resume Next

If Trim(TXTTYPE.Text) = "" Or Val(TXTACNO.Text) = 0 Or Trim(txthname.Text) = "" Then Exit Sub
CMD.CommandText = "select * from PBSTS  where type='" & Trim(TXTTYPE.Text) & "' AND acno=" & Val(TXTACNO.Text) & "  ORDER BY ODAT "
Set REPATM.DataSource = CMD.Execute
REPATM.Sections(2).Controls("LBLnam").Caption = Trim(TXTTYPE.Text) + " - " + Trim(TXTACNO.Text) + " - " + Trim(txthname.Text)
REPATM.Sections(2).Controls("LBLTIT").Caption = "PASS BOOK REPORT"
REPATM.Show

End Sub

Private Sub CMDPIN_Click()
On Error Resume Next
Dim PAS, rr As rdoResultset
Set rr = RCC.OpenResultset("select * from NEWENTRY where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
If fmlogin.txtUser = "DRS" Then MsgBox rr!ATMPIN, 32: Exit Sub
PAS = InputBox("PLEASE ENTER PASSWORD !!", "PASSWORD")
If PAS = "ATMKEY" Then
MsgBox rr!ATMPIN, 32
Else
MsgBox "WRONG PASSWORD", 16
End If

End Sub


Private Sub CMDBC_Click()
On Error GoTo err
Dim rr As rdoResultset
Dim A As String
Dim b, C, D, BCAMT
Dim DD As Date

A = "B.C."

Set rr = RCC.OpenResultset("select * from daybook where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND PAYMENT>0 AND ACHEAD='E AND C A/C' and bookmark='BC'")
DD = rr("dat")
b = Format(DD, "dd-mmm-yy")

C = rr("PAYMENT")
MsgBox "Already " & rr!par & "  Rs. " & C & "  Issued on " & b & "  "
CMDBC.BackColor = vbRed
CMDBC.Enabled = False
TXTACNO.SetFocus

Exit Sub
err:
If err.Number = 40009 Then
Me.MousePointer = 11

frmmis.CBOCODE.Text = "BC"
frmmis.txtbillno.Text = Val(TXTACNO.Text)
frmmis.TXTTYPE.Text = TXTTYPE.Text
frmmis.txtlno.Text = txthname.Text
frmmis.txtpar.Text = A
frmmis.Show
frmmis.TXTAMT.SetFocus

Me.MousePointer = 1
Else
MsgBox err.Description
TXTACNO.SetFocus
End If

End Sub

Private Sub CMDCCold_Click()
Dim rr As rdoResultset
Dim A As String
If Val(txtnetbal.Text) = 0 Then
MsgBox "Please click details"
TXTACNO.SetFocus
Else
A = InputBox("ENTER Ceasing = C (Or) Realise = R")
    If A = "C" Or A = "c" Then
    Set rr = RCC.OpenResultset("INSERT INTO SEA VALUES (" & Val(TXTACNO.Text) & " ,'" & TXTTYPE.Text & "','" & txthname.Text & "','" & TXTDATE.Text & "','T','" & TXTVEH.Text & "','" & TXTMODEL.Text & "'," & Val(txtnetbal.Text) & ",'','" & txttime.Text & "')")
    ElseIf A = "R" Or A = "r" Then
    Set rr = RCC.OpenResultset("UPDATE SEA SET STS='F',DAT='" & TXTDATE.Text & "' , TIM='" & txttime.Text & "'  WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
    Else
    MsgBox "Wrong Entry"
    End If
End If
Call ces


End Sub

Private Sub CMDCLS_Click()
'Frame1.Visible = False

End Sub

Private Sub CMDCTA_Click()
'On Error Resume Next
'Dim A As String
'A = TXTTYPE.Text + " - " + TXTACNO.Text + " - COLL TA"
'
'Me.MousePointer = 11
'frmmis.CBOCODE.Text = "COLLECTION - TA"
'frmmis.txtbillno.Text = Val(TXTACNO.Text)
'frmmis.TXTTYPE.Text = TXTTYPE.Text
'frmmis.txtlno.Text = txthname.Text
'frmmis.txtpar.Text = "COLL TA"
'frmmis.Show
'frmmis.TXTAMT.SetFocus
'
'Me.MousePointer = 1

Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset


Dim ADT As Date, TDT As Date, DY, DTOI, DTNI, DTTI, TAAMT, TANAM
TAAMT = InputBox("COLLECTION TA AMOUNT. RS :", "COLL TA AMOUNT")
If Trim(TAAMT) = "" Or Val(TAAMT) = 0 Then Exit Sub
TANAM = InputBox("COLLECTED STAFF NAME :", "COLL STAFF NAME")
If Trim(TANAM) = "" Then Exit Sub


    Set RR2 = RCC.OpenResultset("select NVL(max(slno),0)+1 as sl1 from DUETOREC")
    Set RR3 = RCC.OpenResultset("SELECT * FROM DUETOREC WHERE DUEtyp='" & Trim(TXTTYPE.Text) & "'   AND CSTS='C' AND ACNO=" & Val(TXTACNO.Text))
    Set RR4 = RCC.OpenResultset("SELECT * FROM duemaster WHERE ACNO=" & Val(TXTACNO.Text) & "  and DUEtyp='" & Trim(TXTTYPE.Text) & "'   and TYPE='DUETO'")
    
If RR4.EOF = True Then Exit Sub
Me.MousePointer = 11
    ADT = Format(RR3("REPDT"), "DD-MMM-YY")
    TDT = TXTDATE.Text
    DY = DateDiff("D", ADT, TDT)
    DTOI = RR3("BALINT")
    DTNI = Round((Val(RR3("ACTAMT")) * (RR4!Int / 100)) / 30) * DY
    DTTI = DTOI + DTNI
    Set rr = RCC.OpenResultset("UPDATE DUETOREC SET CSTS='F' WHERE ACNO=" & Val(TXTACNO.Text) & " AND duetyp='" & Trim(TXTTYPE.Text) & "'")
    'Set RR = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & RR2!SL1 & "," & Val(TXTACNO.Text) & ",'" & TRIM(txttype.Text) & "'," & RR3!actamt & "," & Val(RR4!Int) & ",'" & ADT & "',0,'" & TXTDATE.Text & "'," & Val(DY) & "," & DTTI & ",0," & DTTI + RR3("ACTAMT") & ",'T','" & txthname.Text & "','C',0," & RR3!bal & "," & TAAMT & "," & RR3!bal + TAAMT & "," & RR3!actamt & ",'" & "COLL EandC " + Trim(TANAM) & "','DUETO','" & Trim(fmlogin.txtUser.Text) & "')")
    Set rr = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & RR2!SL1 & "," & Val(TXTACNO.Text) & ",'DUETO'," & Val(Val(RR3!actamt) + Val(TAAMT)) & "," & Val(RR4!Int) & ",'" & ADT & "',0,'" & TXTDATE.Text & "'," & Val(DY) & "," & DTTI & ",0," & Val(Val(DTTI) + Val(RR3("ACTAMT")) + Val(TAAMT)) & ",'T','" & txthname.Text & "','C',0," & RR3!BAL & "," & Val(TAAMT) & "," & Val(Val(RR3!BAL) + Val(TAAMT)) & "," & Val(Val(RR3!actamt) + Val(TAAMT)) & ",'" & "COLL EandC " + Trim(TANAM) & "','" & Trim(TXTTYPE.Text) & "','" & Trim(fmlogin.txtUser.Text) & "')")
    'Call PRN
    Set rr = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & Trim(TXTTYPE.Text) & "',0,'" & txthname.Text & "'," & Val(TXTACNO.Text) & ",0," & Val(TAAMT) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & "COLL TA " & Trim(TANAM) & "','" & TXTDATE.Text & "','DUETO A/C','DUETO A/C','" & SYSNAM & "')")
    
Set rr = RCC.OpenResultset("insert into miss values('COLL EandC','" & TXTDATE.Text & "','" & Trim(TANAM) & "'," & Val(TAAMT) & ",'T','INCOME')")
'Call VOUBILL.PRNBILL
Set rr = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & Trim(TXTTYPE.Text) & "',0,'" & txthname.Text & "'," & Val(TXTACNO.Text) & "," & Val(TAAMT) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "' ,'" & "COLL EandC " + Trim(TANAM) & "','" & TXTDATE.Text & "','MISS INCOME A/C','COLL EandC','" & SYSNAM & "')")

Me.MousePointer = 1
'formcoin.txtmainamt.Text = Val(TAAMT)
'formcoin.Text1.Text = Val(TAAMT)
'formcoin.RP.Caption = "Payment"
'formcoin.Show

End Sub
Private Sub COL()
Dim rr As rdoResultset, RR1 As rdoResultset
CMDCTA.BackColor = &HE0E0E0
CMDINTPAID.BackColor = &HE0E0E0
Set rr = RCC.OpenResultset("select * from daybook where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and par like '%COLL TA%' AND PAYMENT>0 AND ACHEAD='E AND C A/C' and bookmark='COLLECTION - TA'")
If rr.EOF = False Then CMDCTA.BackColor = vbRed

Set RR1 = RCC.OpenResultset("select * from daybook where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND PAYMENT>0 AND ACHEAD='E AND C A/C' and bookmark='INT PAID'")
If RR1.EOF = False Then CMDINTPAID.BackColor = vbRed

End Sub

Private Sub CmdDel_Click()
Dim A As rdoResultset
Dim b As rdoResultset
Dim C As rdoResultset
Dim D As rdoResultset
Dim e As rdoResultset
Dim del1 As rdoResultset
Dim del2 As rdoResultset

Dim f As rdoResultset
Dim i, J, k
Dim AA
AA = InputBox("Enter Password !!", " Password")
If AA = "DELKEY" Then
i = InputBox("Please enter account number :", "Delete")

J = InputBox("Please enter type (RAF) :", "Delete")
J = UCase(J)


k = MsgBox("Are you sure !You want to Delete acount no  " & J & " -" & i, vbOKCancel)
If k = vbOK Then
Set A = RCC.OpenResultset("UPDATE INTEREST SET OLDTOT=0,OLDINT=0,STS='T',BALSTS='F',REPDT='',REPAMT=0,BAL=AMT,DAYS=0 WHERE ACNO=" & i & " AND TYPE='" & J & "'")
Set C = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE ACNO=" & i & " AND TYPE='" & J & "' AND RECEIPT>0 AND ACHEAD='RAF LOAN A/C'")
Set C = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE ACNO=" & i & " AND TYPE='" & J & "' AND RECEIPT>0 AND ACHEAD='MISS INCOME A/C' and bookmark='RAF INTEREST'")
MsgBox "Records deleted !!!"
TXTTYPE.SetFocus
End If
Else
MsgBox "WRONG PASSWORD !!", vbOKOnly
End If

'cmddelete.Enabled = False

End Sub

Private Sub CMDEC_Click()
'Dim A As String
'A = TXTTYPE.Text + " - " + TXTACNO.Text + " - E & C"
'
'Me.MousePointer = 11
'frmmis.CBOCODE.Text = "E and C"
'frmmis.txtbillno.Text = Val(TXTACNO.Text)
'frmmis.TXTTYPE.Text = TXTTYPE.Text
'frmmis.txtlno.Text = txthname.Text
'frmmis.TXTPAR.Text = A
'frmmis.Show
'frmmis.txtamt.SetFocus
'
'Me.MousePointer = 1

End Sub

Private Sub CMDDUEDET_Click()
frmduedet.Show
End Sub

Private Sub CMDDEL1_Click()
On Error GoTo err
If Val(TXTACNO.Text) = 0 Then Exit Sub
If Trim(fmlogin.txtUser.Text) <> "DRS" Then Exit Sub
Dim AC1, TYP, KK, LL, PWD, PAMT, IAMT, PBAL, IBAL, CHQSTS As String
PWD = InputBox("Enter Password!!", " Password")

If PWD <> "DELKEY" Then Exit Sub
TYP = InputBox("Please Enter Type (RAF) :", "Delete", TXTTYPE.Text)
If Trim(TYP) = "" Or Trim(TYP) <> "RAF" Then Exit Sub
AC1 = InputBox("Please Enter Account Number :", "Delete", Val(TXTACNO.Text))
If Val(AC1) = 0 Or AC1 = "" Then Exit Sub
Dim DL As rdoResultset, rr As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, RR3 As rdoResultset, RR4 As rdoResultset
Set rr = RCC.OpenResultset("select * from newentry where acno=" & AC1 & " AND TYPE='" & TYP & "' AND STS='T'")
If rr.EOF = True Then Exit Sub
Set RR1 = RCC.OpenResultset("select NVL(SUM(RECEIPT),0) AS PR from DAYBOOK where acno=" & AC1 & " AND TYPE='" & TYP & "' AND DAT='" & TXTDATE.Text & "' AND ACHEAD='" & Trim(TXTTYPE.Text) + " LOAN A/C" & "'")
Set RR2 = RCC.OpenResultset("select NVL(SUM(RECEIPT),0) AS INTR from DAYBOOK where acno=" & AC1 & " AND TYPE='" & TYP & "' AND DAT='" & TXTDATE.Text & "' AND ACHEAD='MISS INCOME A/C' AND BOOKMARK='" & Trim(TXTTYPE.Text) + " INTEREST" & "' AND PAR='" & Trim(TXTTYPE.Text) + " INTEREST" & "'")

If Val(RR1!PR) + Val(RR2!intr) = 0 Then Exit Sub

Set RR3 = RCC.OpenResultset("select * from DAYBOOK where acno=" & AC1 & " AND TYPE='" & TYP & "' AND DAT='" & TXTDATE.Text & "' AND ACHEAD='" & Trim(TXTTYPE.Text) + " LOAN A/C" & "'")

If Right(RR3!STS, 3) = "CHQ" Then MsgBox "CHEQUE TRANSACTION. NOT DELETE": Exit Sub

Set RR3 = Nothing
Set RR3 = RCC.OpenResultset("select * from DAYBOOK where acno=" & AC1 & " AND TYPE='" & TYP & "' AND DAT='" & TXTDATE.Text & "' AND ACHEAD='MISS INCOME A/C' AND BOOKMARK='" & Trim(TXTTYPE.Text) + " INTEREST" & "' AND PAR='" & Trim(TXTTYPE.Text) + " INTEREST" & "'")

If RR3.EOF = False Then If Right(RR3!STS, 3) = "CHQ" Then MsgBox "CHEQUE TRANSACTION. NOT DELETE": Exit Sub

LL = MsgBox("Are You Sure Today Transactions Delete!!. Account Number: " & TXTTYPE.Text & " - " & TXTACNO.Text & " and Amount Rs. " & Val(RR1!PR) + Val(RR2!intr), vbYesNo)
If LL = vbNo Then Exit Sub

Set DL = RCC.OpenResultset("DELETE from DAYBOOK where acno=" & AC1 & " AND TYPE='" & TYP & "' AND DAT='" & TXTDATE.Text & "' AND ACHEAD='" & Trim(TXTTYPE.Text) + " LOAN A/C" & "'")
Set DL = RCC.OpenResultset("DELETE from DAYBOOK where acno=" & AC1 & " AND TYPE='" & TYP & "' AND DAT='" & TXTDATE.Text & "' AND ACHEAD='MISS INCOME A/C' AND BOOKMARK='" & Trim(TXTTYPE.Text) + " INTEREST" & "' AND PAR='" & Trim(TXTTYPE.Text) + " INTEREST" & "'")

Set RR3 = Nothing
Set RR3 = RCC.OpenResultset("select * from INTEREST where acno=" & AC1 & " AND TYPE='" & TYP & "' AND REPAMT>0 ORDER BY SLNO DESC")
If RR3.EOF = False Then
PBAL = Val(RR1!PR)
Do
If Val(PBAL) >= Val(RR3!REPAMT) Then
Set DL = RCC.OpenResultset("UPDATE INTEREST SET REPAMT=0,REPDT='',STS='T',BALSTS='F',USR='',OLDBAL=0 where acno=" & AC1 & " AND TYPE='" & TYP & "' AND SLNO=" & RR3!SLNO)
PBAL = Val(PBAL) - Val(RR3!REPAMT)
ElseIf Val(PBAL) < Val(RR3!REPAMT) Then
Set DL = RCC.OpenResultset("UPDATE INTEREST SET REPAMT=REPAMT-" & PBAL & ",STS='F',BALSTS='T',USR='',OLDBAL=" & Val(PBAL) & " where acno=" & AC1 & " AND TYPE='" & TYP & "' AND SLNO=" & RR3!SLNO)
PBAL = Val(PBAL) - Val(RR3!REPAMT)
End If

RR3.MoveNext
Loop Until PBAL <= 0
End If

Set RR4 = RCC.OpenResultset("select * from INTEREST where acno=" & AC1 & " AND TYPE='" & TYP & "' AND INTPAY>0 ORDER BY SLNO DESC")
If RR4.EOF = False Then
IBAL = Val(RR2!intr)
Do
If Val(IBAL) >= Val(RR4!intpay) Then
Set DL = RCC.OpenResultset("UPDATE INTEREST SET intpay=0 where acno=" & AC1 & " AND TYPE='" & TYP & "' AND SLNO=" & RR4!SLNO)
IBAL = Val(IBAL) - Val(RR4!intpay)
ElseIf Val(IBAL) < Val(RR4!intpay) Then
Set DL = RCC.OpenResultset("UPDATE INTEREST SET intpay=intpay-" & IBAL & " where acno=" & AC1 & " AND TYPE='" & TYP & "' AND SLNO=" & RR4!SLNO)
IBAL = Val(IBAL) - Val(RR4!intpay)
End If

RR4.MoveNext
Loop Until IBAL <= 0
End If
MsgBox "Successfully Deleted!!", 32
formcoin.txtmainamt.Text = Val(Val(RR1!PR) + Val(RR2!intr))
formcoin.Text1.Text = Val(Val(RR1!PR) + Val(RR2!intr))
formcoin.RP.Caption = "Payment"
formcoin.Show
TXTACNO.Text = ""
err:
If err Then Resume Next

End Sub

Private Sub CMDDTA_Click()
On Error Resume Next
If Val(TXTACNO.Text) = 0 Then Exit Sub
Dim RR0 As rdoResultset
Set RR0 = RCC.OpenResultset("select NVL(count(SLNO),0) AS SL1  from duemaster where acno=" & Val(TXTACNO.Text) & " and type='DUETO' AND DUETYP='" & TXTTYPE.Text & "'")
If Val(RR0!SL1) > 0 Then Exit Sub
Dim rr As rdoResultset, RR3 As rdoResultset, RR4 As rdoResultset
Dim SL3 As Double, SL4 As Double
Set RR4 = RCC.OpenResultset("select max(slno) as slno from dueTOREC ")
If RR4("slno") <> "" Then
SL4 = RR4("slno") + 1
Else
SL4 = 1
End If

Set RR3 = RCC.OpenResultset("select max(slno) as slno from duemaster ")
If RR3("slno") <> "" Then
SL3 = RR3("slno") + 1
Else
SL3 = 1
End If
Set rr = RCC.OpenResultset("INSERT INTO DUEMASTER VALUES(" & SL3 & "," & Val(TXTACNO.Text) & ",'" & TXTDATE.Text & "','DUETO', '" & txthname.Text & "','" & txthaddr.Text & "','" & Trim(TXTTYPE.Text) + " A/C" & "',0,3,'T','" & TXTAREA.Text & "','" & TXTROOT.Text & "','" & TXTHSO.Text & "','" & TXTTYPE.Text & "')")
Set rr = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & SL4 & "," & Val(TXTACNO.Text) & ",'DUETO',0,3,'" & TXTDATE.Text & "',0,'" & TXTDATE.Text & "',0,0,0,0,'T','" & txthname.Text & "','C',0,0,0,0,0,'" & Trim(TXTTYPE.Text) + " A/C" & "','" & TXTTYPE.Text & "','" & Trim(fmlogin.txtUser.Text) & "')")
MsgBox "DUETO ACCOUNT CREATED"
CMDDTA.Enabled = False
Call Command6_Click

End Sub

Private Sub CMDINTPAID_Click()
On Error GoTo err
Dim rr As rdoResultset
Dim A As String
Dim b, C, D, BCAMT
Dim DD As Date

A = TXTTYPE.Text + " - " + TXTACNO.Text + " - INT PAID"

Set rr = RCC.OpenResultset("select * from daybook where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND PAYMENT>0 AND ACHEAD='E AND C A/C' and bookmark='INT PAID'")
DD = rr("dat")
b = Format(DD, "dd-mmm-yy")

C = rr("PAYMENT")
MsgBox "Already " & rr!par & "  Rs. " & C & "  Issued on " & b & "  "
CMDINTPAID.BackColor = vbRed
CMDINTPAID.Enabled = False
TXTACNO.SetFocus

Exit Sub
err:
If err.Number = 40009 Then

Me.MousePointer = 11
frmmis.CBOCODE.Text = "INT PAID"
frmmis.txtbillno.Text = Val(TXTACNO.Text)
frmmis.TXTTYPE.Text = TXTTYPE.Text
frmmis.txtlno.Text = txthname.Text
frmmis.txtpar.Text = A
frmmis.Show

frmmis.TXTAMT.SetFocus

Me.MousePointer = 1
Else
MsgBox err.Description
End If
End Sub

Private Sub CMDMSG_Click()
On Error GoTo err
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim DAT As Date
Dim i, k, l, INF, FORDT As Date
Dim J


Set rr = RCC.OpenResultset("select msg from tblmsg where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & "  ORDER BY GDATE DESC")
txtmsg.Text = rr("msg")
If rr("MSG") <> "" Then
J = rr("msg")
Else
J = ""
End If

i = MsgBox(Trim(J) + ". You want to enter new message !", vbOKCancel, "Message")
If i = vbOK Then
l = InputBox("ENTER DUE DATE (DD-MMM-YYYY) !!", "DATE", Format(Now, "DD-MMM-YY"))
k = InputBox("Enter new message", "Message")

If l <> "" Then
DAT = Format(l, "DD-MMM-YY")
Else
DAT = TXTDATE.Text
End If
'FORDT = Format(l, "DD-MMM-YY")
'If DAT = FORDT Then
'Else
'MsgBox "DATE ERROR"
'End If
INF = InputBox("ENTER INFORMED PERSON NAME !! (DRS/DSG/VEN/VK/SD)")

        If INF = "DRS" Then
        Else
        Exit Sub
        End If

    If k <> "" Then
    Set RR1 = RCC.OpenResultset("UPDATE TBLMSG SET STS='F' WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
    Set RR1 = RCC.OpenResultset("insert into tblmsG  values(" & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "','" & TXTDATE.Text & "','" & k & "','T','" & Format(l, "DD-MMM-YY") & "','" & txthname.Text & "','" & INF & "','" & fmlogin.txtUser & "')")
    MsgBox "MESSAGE SAVED !!"
    txtmsg.Text = k
    End If
Else
Set RR1 = RCC.OpenResultset("UPDATE TBLMSG SET STS='F' WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
End If
Exit Sub
err:

l = InputBox("ENTER DUE DATE (DD-MMM-YYYY) !!", "DATE", Format(Now, "DD-MMM-YY"))
k = InputBox("Enter new message", "Message")

If l <> "" Then
DAT = Format(l, "DD-MMM-YY")
Else
DAT = TXTDATE.Text
End If
INF = InputBox("ENTER INFORMED PERSON NAME !! (DRS/DSG/VEN/VK/SD)")

If INF = "DRS" Then
Else
Exit Sub
End If

If k <> "" Then
Set RR1 = RCC.OpenResultset("UPDATE TBLMSG SET STS='F' WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set RR1 = RCC.OpenResultset("insert into tblmsG  values(" & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "','" & TXTDATE.Text & "','" & k & "','T','" & Format(l, "DD-MMM-YY") & "','" & txthname.Text & "','" & INF & "','" & fmlogin.txtUser & "')")
MsgBox "MESSAGE SAVED !!"
End If


txtmsg.Text = k




End Sub


Private Sub BILLPRN()
Dim RAF As rdoResultset
Dim RAF1 As rdoResultset
Set RAF1 = RCC.OpenResultset("select nvl( SUM(AMT-REPAMT),0) as BAl from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set RAF = RCC.OpenResultset("select nvl(max(slno),0) as sl from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and STS='F'")
BILLAMT = Val(txtamtpaid.Text) + Val(txtpayint.Text)
BILLNAME = txthname.Text


If Val(RAF!SL) > 0 Then BILLPAR = "Installment : " + Trim(RAF("SL")) + ". Prin :" + Trim(txtamtpaid.Text)
If Val(RAF1!BAL) = 0 Then BILLPAR = "Final Installment. Prin :" + Trim(txtamtpaid.Text)
'ElseIf Val(RAF!SL) > 2 And Val(txtpayint.Text) > 0 Then
'BILLPAR = "Installment : " + Trim(RAF("SL")) + ". Prin :" + Trim(txtamtpaid.Text) + " & Fine :" + Trim(txtpayint.Text)
'End If
If Val(txtpayint.Text) > 0 Then BILLPAR = Trim(BILLPAR) + " & Fine :" + Trim(txtpayint.Text)

BILLACNO = TXTACNO.Text
BILLTYPE = "RAF"
BILLADDR = TXTAREA.Text

BILLDATE = TXTDATE.Text
Call VOUBILL.PRNBILL
End Sub

Private Sub CMDMSGREP_Click()
On Error Resume Next

CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM TBLMSG WHERE type='" & Trim(TXTTYPE.Text) & "' AND acno=" & Val(TXTACNO.Text) & "  ORDER BY GDATE,ACNO,DAT  "
CMD.CommandType = adCmdText
Set RPTMSG.DataSource = CMD.Execute
RPTMSG.Show

End Sub

Private Sub cmdok_Click()
On Error Resume Next
Dim UPD22 As rdoResultset
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim netb As rdoResultset, BNKSL As rdoResultset, BNKBAL As rdoResultset
Dim BILLAMT As rdoResultset
Dim billint As rdoResultset
'On Error GoTo err

Dim i, J, k, l
Dim P
'Call dueadd




If Trim(txtmsg.Text) <> "" Then
MsgBox "MESSAGE AVAILABLE. PLEASE CANCEL MESSAGE.", 16
Exit Sub
End If

frmsave.Visible = False
frmsave.Enabled = False

Call ok2
formcoin.TXTNAME.Text = "REC"
formcoin.txtmainamt = 0
formcoin.txtmainamt.Text = Val(txtamtpaid.Text) + Val(txtpayint.Text)
formcoin.TXTACNO.Text = TXTACNO.Text
formcoin.TXTTYPE.Text = TXTTYPE.Text
formcoin.txtpar.Text = TXTTYPE.Text & "RECEIPT"
formcoin.RP.Caption = "Receipt"

inttot.Text = Val(txtpayint.Text)
Dim BIMM As rdoResultset
Dim BIM As rdoResultset
Dim bi As rdoResultset
Dim SLRR As rdoResultset
Set SLRR = RCC.OpenResultset("select NVL(max(BILLNO),0)+1 as blno from billNO where type='R'")
slblr = SLRR("BLNO")

Dim BRAT, BRT, BMISS
Set BIM = RCC.OpenResultset("select max(Slno) as ma from repbill1 where type='BRAT'")
BRAT = BIM("MA") + 1
Set bi = RCC.OpenResultset("select max(Slno) as ma from repbill1 where type='BRT'")
BRT = bi("MA") + 1
Set rr = RCC.OpenResultset("select * from interest where  type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and OLDfine >= 0 and duedt<='" & TXTDATE.Text & "' ORDER BY SLNO", rdOpenDynamic)
Set BIMM = RCC.OpenResultset("select max(Slno) as ma from repbilL1 where type='BMISS'")
BMISS = BIMM("MA") + 1

rr.MoveFirst
Do
If Val(inttot.Text) > 0 Then
i = rr("OLDfine")
If i > 0 Then
If Val(inttot.Text) >= Val(i) Then
inttot.Text = Val(inttot.Text) - i
J = rr("SLNO")
Set RR1 = RCC.OpenResultset("UPDATE interest SET USR='" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "', INTREPDT='" & TXTDATE.Text & "',INTPAY=INTPAY+" & i & ",OLDfine=0,OLDTOT=OLDTOT-" & i & ",BAL=BAL-" & i & ",IntbAlsts='F' WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & J)
ElseIf Val(inttot.Text) < i Then
k = i - Val(inttot.Text)
J = rr("SLNO")
Set RR1 = RCC.OpenResultset("UPDATE interest SET USR='" & Trim(fmlogin.txtUser.Text) + "-" + Trim(TXTCOL.Text) & "', INTBALSTS='T',INTREPDT='" & TXTDATE.Text & "',INTPAY=INTPAY+" & Val(inttot.Text) & ",oldfine=OLDfine-" & Val(inttot.Text) & ",OLDTOT=OLDTOT-" & Val(inttot) & ",BAL=BAL-" & Val(inttot.Text) & "  WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND SLNO=" & J)
inttot.Text = 0
End If
End If

Call NEWINT
End If
rr.MoveNext
Loop Until rr.EOF

Call NEWINTCAL
Dim DB1 As rdoResultset
Dim DY1 As rdoResultset
Dim M As rdoResultset
Dim MA As rdoResultset
Dim MAP, MAI
'If TXTTYPE.Text = "HP" Then

'Set m = RCC.OpenResultset("select max(slno) as max from repbillRAT where type='BRATP'")
'MAP = m("max") + 1
'
'Set MA = RCC.OpenResultset("select max(slno) as max from repbillRAT where type='BRATI'")
'MAI = MA("max") + 1
'ElseIf txttype.Text = "RAF" Then
'
'Set m = RCC.OpenResultset("select max(slno) as max from repbillRAT where type='BRTP'")
'MAP = m("max") + 1
'
'Set MA = RCC.OpenResultset("select max(slno) as max from repbillRAT where type='BRTI'")
'MAI = MA("max") + 1
'End If
Dim INST As rdoResultset
Dim DTTD As rdoResultset
Dim VEH As rdoResultset
Dim INS, DUEDTT, VEHN
Dim DUDT As Date

Set INST = RCC.OpenResultset("SELECT MAX(SLNO) AS SLNO FROM INTEREST WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND STS='F'")
INS = INST("SLNO")
Set DTTD = RCC.OpenResultset("SELECT DUEDT FROM INTEREST WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & "  AND SLNO=" & INS)
DUDT = DTTD("DUEDT")

DUEDTT = Format(DUDT, "DD-MMM-YY")
Set VEH = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
VEHN = VEH("reg")
If HH = 0 Then Call BILLPRN
If Val(txtamtpaid.Text) = Val(txtnetbal.Text) Then
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "'," & Val(txtlno.Text) & ",'" & txthname.Text & "'," & slblr & "," & Val(txtamtpaid.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & " " & Trim(TXTCOL.Text) & "','" & Trim(TXTROOT) & " A/C CLOSED" & "','" & TXTDATE.Text & "','RAF LOAN A/C','RAF LOAN A/C','" & SYSNAM & "')")
If Val(txtamtpaid.Text) > 0 Then Set DB1 = RCC.OpenResultset("INSERT INTO CLSAC VALUES (0,'" & Trim(TXTTYPE.Text) & "'," & Val(TXTACNO.Text) & ",'" & TXTDATE.Text & "','NIL','','" & fmlogin.txtUser.Text & "')")
Else
Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "'," & Val(txtlno.Text) & ",'" & txthname.Text & "'," & slblr & "," & Val(txtamtpaid.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & " " & Trim(TXTCOL.Text) & "','" & Trim(TXTROOT) & " " & Trim(TXTTYPE.Text) & " COLL" & "','" & TXTDATE.Text & "','RAF LOAN A/C','RAF LOAN A/C','" & SYSNAM & "')")
End If


If Val(txtpayint.Text) > 0 Then
'Call VOUBILL.PRNBILL
Set DY1 = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "'," & Val(txtlno.Text) & ",'" & txthname.Text & "'," & slblr & "," & Val(txtpayint.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & " " & Trim(TXTCOL.Text) & "','RAF INTEREST','" & TXTDATE.Text & "','MISS INCOME A/C','RAF INTEREST','" & SYSNAM & "')")

End If
If Right(TXTCOL, 4) = "BANK" Then
GetBankDet (Mid(TXTCOL, 1, Len(TXTCOL) - 5))
    Set BNKSL = RCC.OpenResultset("SELECT NVL(MAX(sLNO),0) AS SLNO FROM IOBSB")
    Set BNKBAL = RCC.OpenResultset("select NVL(sum(DEP-wd),0) as BAL from iobsb where bankname='" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'")
    Set DB1 = RCC.OpenResultset("insert into iobsb values ('" & TXTDATE.Text & "','" & TXTTYPE.Text & TXTACNO.Text & "','" & txthname & "',0," & Val(txtamtpaid) + Val(txtpayint) & "," & BNKBAL!BAL + Val(txtamtpaid) + Val(txtpayint) & ",'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "'," & BNKSL!SLNO + 1 & ")")
    Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(BNKAC) & ",'" & BNKTYP & "',0,'" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "',0,0," & Val(txtamtpaid) + Val(txtpayint) & ",'" & Trim(fmlogin.txtUser) & Left(Format(Now, "HH:MM AM/PM"), 5) & "','" & txthname & " " & TXTTYPE.Text & TXTACNO.Text & "','" & TXTDATE.Text & "','BANK A/C','" & Mid(TXTCOL, 1, Len(TXTCOL) - 5) & "','" & SYSNAM & "')")


End If


Dim STR As String
STR = "select SLNO,AMT,DUEDT,REPAMT,REPDT,INTPAY,USR From interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " ORDER BY SLNO"
'AD.RecordSource = str
'AD.Refresh
'dg.Refresh
CMD.CommandText = STR
Set DG1.DataSource = CMD.Execute
DG1.Refresh
Dim RAF As rdoResultset
Set RAF = RCC.OpenResultset("select nvl(min(slno),0) as sl from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and sts='T'")
If Val(RAF!SL) > 2 Then DG1.Row = (RAF("SL")) - 2
DG1.Columns(0).Width = 720
DG1.Columns(1).Width = 1440
DG1.Columns(2).Width = 2160
DG1.Columns(3).Width = 1440
DG1.Columns(4).Width = 2160
DG1.Columns(5).Width = 900
DG1.Columns(6).Width = 1440

Call netcal
Set netb = RCC.OpenResultset("update newentry set bal=" & Val(txtnetbal.Text) & " where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set netb = RCC.OpenResultset("UPDATE HHCOL SET SAVSTS='YES' WHERE TYPE='RAF' AND ACNO=" & Val(TXTACNO.Text))


CMDOK.Enabled = False

formcoin.txtmainamt.Text = Val(txtamtpaid.Text) + Val(txtpayint.Text)
formcoin.TXTNAME.Text = "REC"

formcoin.Text1.Text = Val(txtamtpaid.Text) + Val(txtpayint.Text)
formcoin.RP.Caption = "Receipt"
'TXTACNO.Text = ""
txtamtpaid.Text = ""
txtpayint.Text = ""
LBLHHCOL.Caption = 0
CMDDTA.Enabled = False
If HH = 0 Then If Right(TXTCOL, 4) <> "BANK" Then formcoin.Show 1

'ERR:
'MsgBox ERR.Description
'TXTDATE.SetFocus
End Sub

Private Sub dueadd()
Dim i
Dim RR1 As rdoResultset
Dim rr As rdoResultset
Dim name As String

If Val(txtamtpaid.Text) > Val(txtcbal.Text) Then
Set rr = RCC.OpenResultset("select * from newentry where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
name = rr("hname")

i = Val(txtamtpaid.Text) - Val(txtcbal.Text)
Set RR1 = RCC.OpenResultset("insert into dueB values('" & TXTDATE.Text & "'," & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "','" & name & "','','Extra amount paid'," & i & ",0,0,0,'',0,'T')")
txtamtpaid.Text = Val(txtcbal.Text)
End If
End Sub

Private Sub NEWINT()
On Error GoTo err

Dim RR3 As rdoResultset
Dim i, J, k
Dim RR1 As rdoResultset
Dim RR4 As rdoResultset
Set RR3 = RCC.OpenResultset("select * from interest where acno=" & Val(TXTACNO.Text) & " and OLDint>=0 and duedt<='" & TXTDATE.Text & "' AND TYPE='" & TXTTYPE.Text & "' ORDER BY SLNO", rdOpenDynamic)
RR3.MoveFirst
i = RR3("OLDint")
If i > 0 Then
    If Val(inttot.Text) > 0 Then
        If Val(inttot.Text) >= Val(i) Then
        inttot.Text = Val(inttot.Text) - i
        J = RR3("SLNO")
        Set RR4 = RCC.OpenResultset("UPDATE INTEREST SET INTBALSTS='F',INTREPDT='" & TXTDATE.Text & "',INTPAY=INTPAY+" & i & ",OLDINT=0,OLDTOT=OLDTOT-" & i & ",BAL=BAL-" & i & " WHERE ACNO=" & Val(TXTACNO.Text) & " AND SLNO=" & J & " AND TYPE='" & TXTTYPE.Text & "'")
        ElseIf Val(inttot.Text) < i Then
        k = i - Val(inttot.Text)
        J = RR3("SLNO")
        Set RR1 = RCC.OpenResultset("UPDATE INTEREST SET INTREPDT='" & TXTDATE.Text & "',INTPAY=INTPAY+" & Val(inttot.Text) & ",OLDINT=OLDINT-" & Val(inttot.Text) & ",OLDTOT=OLDTOT-" & Val(inttot.Text) & ",BAL=BAL-" & Val(inttot.Text) & ",INTBALSTS='T' WHERE ACNO=" & Val(TXTACNO.Text) & " AND SLNO=" & J & " AND TYPE='" & TXTTYPE.Text & "'")
        inttot.Text = 0
        End If
End If
End If
Dim balance As rdoResultset
Set balance = RCC.OpenResultset("update newentry set bal=" & Val(txtnetbal.Text) & " where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Exit Sub
err:
If err.Number = 40009 Then
Resume Next
End If



End Sub
Private Sub NEWINTCAL()
On Error GoTo err

Dim RR3 As rdoResultset
Dim i, J, k
Dim RR1 As rdoResultset
Dim RR4 As rdoResultset

 If Val(inttot.Text) > 0 Then
Set RR3 = RCC.OpenResultset("select * from interest where acno=" & Val(TXTACNO.Text) & " and OLDint>0 and duedt<='" & TXTDATE.Text & "' AND TYPE='" & TXTTYPE.Text & "' ORDER BY SLNO", rdOpenDynamic)
RR3.MoveFirst
    Do
            i = RR3("OLDint")
            If Val(inttot.Text) >= Val(i) Then
            J = RR3("SLNO")
            Set RR4 = RCC.OpenResultset("UPDATE INTEREST SET INTBALSTS='F',INTREPDT='" & TXTDATE.Text & "',INTPAY=INTPAY+" & i & ",OLDINT=0,OLDTOT=OLDTOT-" & i & ",BAL=BAL-" & i & " WHERE ACNO=" & Val(TXTACNO.Text) & " AND SLNO=" & J & " AND TYPE='" & TXTTYPE.Text & "'")
            inttot.Text = Val(inttot.Text) - i
            Else
            k = i - Val(inttot.Text)
            J = RR3("SLNO")

            Set RR1 = RCC.OpenResultset("UPDATE INTEREST SET INTREPDT='" & TXTDATE.Text & "',INTPAY=INTPAY+" & Val(inttot.Text) & ",OLDINT=OLDINT-" & Val(inttot.Text) & ",OLDTOT=OLDTOT-" & Val(inttot.Text) & ",BAL=BAL-" & Val(inttot.Text) & ",INTBALSTS='T' WHERE ACNO=" & Val(TXTACNO.Text) & " AND SLNO=" & J & " AND TYPE='" & TXTTYPE.Text & "'")
            inttot.Text = 0
        End If
        RR3.MoveNext
Loop Until RR3.EOF
End If


Exit Sub
err:
If err.Number = 40009 Then
Resume Next
End If



End Sub

Private Sub CMDOK_GotFocus()
'cmdpamt.Enabled = True
'cmdpbill.Enabled = True
End Sub

Private Sub cmdok_LostFocus()
'CMDEARCH.Enabled = True
'TXTACNO.SetFocus
End Sub

Private Sub cmdpamt_Click()
'Call PRINT_BILL1

End Sub

Private Sub cmdpbill_Click()
Call PRINT_BILL

End Sub

Private Sub cmdpost_Click()
'Dim A
'FRMADDR.Command1.Enabled = False
'
'FRMADDR.List1.AddItem Val(TXTACNO.Text)
'A = TXTTYPE.Text
'
'FRMADDR.CBOTYPE.Text = A
' FRMADDR.Show
Me.MousePointer = 11
frmacper.TXTACNO.Text = TXTACNO.Text
frmacper.cbotype.Text = TXTTYPE.Text

frmpersonal.Show
'frmacper.Show
Me.MousePointer = 1
End Sub

Private Sub CMDaveexit_Click()
frmsave.Enabled = False

End Sub

Private Sub cmdrec_Click()
frmsave.Visible = True
frmsave.Enabled = True
LBLACNO.Caption = TXTACNO.Text
LNAME.Caption = txthname.Text

End Sub

Private Sub CMDaveex_Click()
frmsave.Visible = False

End Sub

Private Sub CMDEARCH_Click()
'Me.MousePointer = 11
'frmarea.Show
'Me.MousePointer = 1

End Sub

Private Sub cmdins_Click()
Dim iResult As Double, iPath As String, Filename
Filename = "G:\SAI_GROUP_DOC\INS\" & Trim(TXTTYPE.Text) + Trim(Val(TXTACNO.Text)) & ".PDF"

If Dir(Filename) = "" Then Exit Sub
iPath = "C:\Program Files (x86)\Adobe\Reader 11.0\Reader\AcroRd32.exe " & Filename
iResult = Shell(iPath, vbMaximizedFocus)

End Sub
Private Sub CMDRC_Click()
Dim iResult As Double, iPath As String, Filename
Filename = "G:\SAI_GROUP_DOC\RC\" & Trim(TXTTYPE.Text) + Trim(Val(TXTACNO.Text)) & ".PDF"

If Dir(Filename) = "" Then Exit Sub
iPath = "C:\Program Files (x86)\Adobe\Reader 11.0\Reader\AcroRd32.exe " & Filename
iResult = Shell(iPath, vbMaximizedFocus)

End Sub

Private Sub CMDREM_Click()
On Error Resume Next
If Val(TXTACNO.Text) = 0 Then Exit Sub
Dim rr As rdoResultset, INPT
If CMDREM.BackColor = vbRed Then
Set rr = RCC.OpenResultset("select * from newentry where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
MsgBox rr!REM, 32
Else
INPT = InputBox("PLEASE ENTER REMARKS!", "REMARKS")
    If INPT = "" Then Exit Sub
Set rr = RCC.OpenResultset("UPDATE  newentry SET REM='" & INPT & "' where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
MsgBox "REMARKS ADDED", 32
CMDREM.BackColor = vbRed
End If
End Sub

Private Sub CMDRG_Click()
On Local Error Resume Next
If fmlogin.txtUser.Text <> "DRS" Then Exit Sub
If Val(TXTACNO.Text) = 0 Or CMDRG.BackColor <> &HE0E0E0 Then Exit Sub
Dim rr As rdoResultset, RGSTS
Set rr = RCC.OpenResultset("SELECT * FROM CLSAC WHERE  TYPE='" & Trim(TXTTYPE.Text) & "' AND ACNO=" & Val(TXTACNO.Text))
If rr.EOF = True Then Exit Sub
RGSTS = MsgBox("If Status GREEN Click YES." + Chr(13) & "If Status RED Click NO", vbYesNoCancel)
If RGSTS = vbCancel Then Exit Sub

If RGSTS = vbYes Then
Set rr = RCC.OpenResultset("UPDATE CLSAC SET STS='Green',UPDT='" & Format(Now, "DD-MMM-YY") & "' WHERE  TYPE='" & Trim(TXTTYPE.Text) & "' AND ACNO=" & Val(TXTACNO.Text))
CMDRG.BackColor = vbGreen
ElseIf RGSTS = vbNo Then
Set rr = RCC.OpenResultset("UPDATE CLSAC SET STS='Red',UPDT='" & Format(Now, "DD-MMM-YY") & "' WHERE  TYPE='" & Trim(TXTTYPE.Text) & "' AND ACNO=" & Val(TXTACNO.Text))
CMDRG.BackColor = vbRed
End If

End Sub

Private Sub CMDSEARCH_Click()
With frmsearchDF
.Label6.Visible = True
.Label7.Visible = True
.TXTPH.Visible = True
.TXTREGNO.Visible = True
.Label5 = "RAF"
.Show 1
End With
TXTACNO.SetFocus

End Sub

Private Sub CMDSETL_Click()
On Error Resume Next
Dim COLI
If Val(TXTACNO.Text) = 0 Or TXTTYPE.Text = "" Then Exit Sub
COLI = InputBox("PLEASE ENTER COLLECTION AMOUNT !!", "COLLECTION", 0)
If COLI = vbCancel Then Exit Sub

Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim ACHEAD
Dim rrr As rdoResultset
Dim SL
Dim SLN As rdoResultset
Dim DEL As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim b As rdoResultset
Dim C As rdoResultset
Dim D As rdoResultset
Dim AA, bb, CC, DD, EE, LFAMT
Dim PTOT, rtot

Dim RR3 As rdoResultset
Set DEL = RCC.OpenResultset("delete from repsetl")

ACHEAD = Trim(TXTTYPE.Text) + " LOAN A/C"

Set RR5 = RCC.OpenResultset("select * from newentry where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))

Set rr = RCC.OpenResultset("select * from daybook where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and achead='" & ACHEAD & "' ORDER BY DAT")
SL = 1
Do
Set RR1 = RCC.OpenResultset("INSERT INTO repsetl VALUES(" & SL & ",'" & Format(rr("DAT"), "DD-MMM-YY") & "'," & Val(rr("RECEIPT")) & "," & Val(rr("PAYMENT")) & ",'T')")
rr.MoveNext
SL = SL + 1
Loop Until rr.EOF
Set RR4 = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOk WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='" & ACHEAD & "'")
'Set B = rcc.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOKV WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='DUETO A/C'")
'If B("REC") <> "" Then
'AA = B("REC")
'Else
'AA = 0
'End If
'If B("PAY") <> "" Then
'BB = B("PAY")
'Else
'BB = 0
'End If
CC = txtduetobal.Text
Set b = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='DUEBY A/C'")
AA = 0
bb = 0
If b("REC") <> "" Then
AA = b("REC")
Else
AA = 0
End If
If b("PAY") <> "" Then
bb = b("PAY")
Else
bb = 0
End If
DD = AA - bb
Set rrr = RCC.OpenResultset("select * from newentry where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set RR3 = RCC.OpenResultset("select sum(oldtot) as sumtot from interest where acno=" & Val(TXTACNO.Text) & " and  TYPE=" & "'" & TXTTYPE.Text & "'")
If RR3("SUMTOT") <> "" Then
LFAMT = RR3("SUMTOT")
Else
LFAMT = 0
End If
'PTOT = Val(RR4!pay) + LFAMT + CC + Val(txtduetobal)
PTOT = Val(RR4!pay) + LFAMT + CC + Val(TXTDUETOTOT.Text)
rtot = RR4("rec")
Set CMD = New Command
CMD.ActiveConnection = de.cn
Dim BL
Dim tb
Dim RB
'rtot = Val(rtot) + Val(INTPAID.Text)
rtot = Val(rtot)
tb = Val(PTOT) - Val(rtot)
'BL = Val(PTOT) + Val(TXTGC.Text) + Val(txtcc.Text) + Val(TXTOC.Text)
BL = Val(PTOT) + COLI
CMD.CommandText = "select * from interest where acno=" & rrr("acno") & " and type='" & rrr("type") & "' order by slno"
CMD.CommandType = adCmdText
Set repset2.DataSource = CMD.Execute
repset2.Sections(5).Controls("DUEBY").Caption = TXTDUEBYTOT.Text
repset2.Sections(5).Controls("DUETO").Caption = TXTDUETOBALANCE.Text
repset2.Sections(5).Controls("PAY").Caption = RR4("PAY")
repset2.Sections(5).Controls("REC").Caption = RR4("REC")
'repset2.Sections(5).Controls("GC").Caption = TXTGC.Text
'repset2.Sections(5).Controls("CC").Caption = txtcc.Text
repset2.Sections(5).Controls("OC").Caption = COLI
'repset2.Sections(5).Controls("BAL").Caption = BL
repset2.Sections(5).Controls("DUETOLF").Caption = TXTDUETOINT.Text
repset2.Sections(2).Controls("NAME").Caption = rrr("HNAME")
repset2.Sections(2).Controls("ADDR").Caption = rrr("HADDR")
repset2.Sections(2).Controls("GNAME").Caption = rrr("GNAME")
repset2.Sections(2).Controls("acno").Caption = rrr("acno")
repset2.Sections(2).Controls("actype").Caption = rrr("type")
repset2.Sections(2).Controls("lblint").Caption = rrr("int")
repset2.Sections(2).Controls("LABEL2").Caption = "RADHA AMMAAL FINANCE"
repset2.Sections(5).Controls("rtot").Caption = rtot
repset2.Sections(2).Controls("dat").Caption = Format(Date, "dd-mmm-yy")
'repset2.Sections(5).Controls("intpaid").Caption = Val(INTPAID.Text)
repset2.Sections(5).Controls("pt").Caption = PTOT
repset2.Sections(5).Controls("LF").Caption = LFAMT
'repset2.Sections(2).Controls("txtprn").Caption = RR5!actamt - RR5!Int
repset2.Sections(2).Controls("txtprn").Caption = RR5!actamt
repset2.Sections(5).Controls("PTOT").Caption = BL
repset2.Sections(5).Controls("totbal").Caption = BL - rtot
repset2.Sections(5).Controls("totrec").Caption = rtot
repset2.Sections(5).Controls("totpay").Caption = BL
'repset2.Sections(2).Controls(24).Caption = CBOTYPE.Text
repset2.Show

End Sub

Private Sub CMDSETL2_Click()
'With FRMSETL
'.TXTTYPE.Text = TXTTYPE.Text
'.txtacno.Text = txtacno.Text
'.Show
'End With
'on error resume next
Dim COLI
COLI = InputBox("PLEASE ENTER COLLECTION AMOUNT !!", "COLLECTION", 0)
If COLI = vbCancel Then
Exit Sub
End If
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim ACHEAD
Dim rrr As rdoResultset
Dim SL
Dim SLN As rdoResultset
Dim DEL As rdoResultset
Dim A As rdoResultset
Dim b As rdoResultset
Dim C As rdoResultset
Dim D As rdoResultset
Dim AA, bb, CC, DD, EE, LFAMT
Dim PTOT, rtot

Dim RR3 As rdoResultset
Set DEL = RCC.OpenResultset("delete from repsetl")





ACHEAD = Trim(TXTTYPE.Text) + " LOAN A/C"



Set rr = RCC.OpenResultset("select * from daybook where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and achead='" & ACHEAD & "' ORDER BY DAT")
SL = 1
Do
Set RR1 = RCC.OpenResultset("INSERT INTO REPSETL VALUES(" & SL & ",'" & Format(rr("DAT"), "DD-MMM-YY") & "'," & Val(rr("RECEIPT")) & "," & Val(rr("PAYMENT")) & ",'T')")
rr.MoveNext
SL = SL + 1
Loop Until rr.EOF
Set A = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='" & ACHEAD & "'")
Set b = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='DUETO A/C'")
If b("REC") <> "" Then
AA = b("REC")
Else
AA = 0
End If
If b("PAY") <> "" Then
bb = b("PAY")
Else
bb = 0
End If
CC = 0
Set b = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='DUEBY A/C'")
AA = 0
bb = 0
If b("REC") <> "" Then
AA = b("REC")
Else
AA = 0
End If
If b("PAY") <> "" Then
bb = b("PAY")
Else
bb = 0
End If
DD = 0
Set rrr = RCC.OpenResultset("select * from newentry where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set RR3 = RCC.OpenResultset("select sum(oldtot) as sumtot from interest where acno=" & Val(TXTACNO.Text) & " and  TYPE='" & TXTTYPE.Text & "'")
If RR3("SUMTOT") <> "" Then
LFAMT = RR3("SUMTOT")
Else
LFAMT = 0
End If
PTOT = A("PAY") + LFAMT + CC
rtot = A("rec") + DD
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from repsetl order by slno"
CMD.CommandType = adCmdText

Set repsetl.DataSource = CMD.Execute
'repsetl.Sections(5).Controls("DUEBY").Caption = DD
'repsetl.Sections(5).Controls("DUETO").Caption = CC
repsetl.Sections(5).Controls("PAY").Caption = A("PAY")
repsetl.Sections(5).Controls("REC").Caption = A("REC")

repsetl.Sections(2).Controls("NAME").Caption = rrr("HNAME")
repsetl.Sections(2).Controls("ADDR").Caption = rrr("HADDR")
repsetl.Sections(2).Controls("GNAME").Caption = rrr("GNAME")
repsetl.Sections(2).Controls("acno").Caption = rrr("acno")
repsetl.Sections(2).Controls("actype").Caption = rrr("type")
repsetl.Sections(5).Controls("rtot").Caption = rtot
repsetl.Sections(2).Controls("dat").Caption = Format(Date, "dd-mmm-yy")

repsetl.Sections(5).Controls("LF").Caption = LFAMT
repsetl.Sections(5).Controls("PTOT").Caption = PTOT
repsetl.Sections(5).Controls("totbal").Caption = PTOT - rtot


'REPSETL.Sections(2).Controls(24).Caption = CBOTYPE.Text
repsetl.Show
End Sub

Private Sub CMDTRA_Click()
On Local Error Resume Next

If Val(txtnetbal.Text) > 0 Or Val(TXTDUEBYBAL1.Text) = 0 Then Exit Sub
If Trim(fmlogin.txtUser.Text) <> "DRS" Then Exit Sub
'Dim RESP
'RESP = MsgBox("Are You Sure!! Continue!!", vbYesNo)
'If RESP = vbNo Then Exit Sub

If MsgBox("Are You Sure!! Continue!!", vbYesNo) = vbNo Then Exit Sub

Dim rr As rdoResultset, RR0 As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, RR3 As rdoResultset
Dim ADT As Date, TDT As Date, DY, DBOI, DBNI, DBTI, DBAMT, BM

    Set RR0 = RCC.OpenResultset("select NVL(max(slno),0)+1 as sl1 from DUEBYREC")
    Set RR1 = RCC.OpenResultset("SELECT * FROM DUEBYREC WHERE ACNO=" & Val(TXTACNO.Text) & "  and DUEtyp='" & Trim(TXTTYPE.Text) & "'   AND CSTS='C'")
    DBAMT = Val(TXTDUEBYBAL1.Text)
    
TDT = TXTDATE.Text
                Set RR2 = RCC.OpenResultset("SELECT * FROM duemaster WHERE ACNO=" & Val(TXTACNO.Text) & "  and DUEtyp='" & Trim(TXTTYPE.Text) & "'  and typE='DUEBY'")
                ADT = Format(RR1!REPDT, "DD-MMM-YY")
                DY = DateDiff("D", ADT, TDT)
                DBOI = RR1("BALINT")
                DBNI = Round((Val(RR1("ACTAMT")) * (RR2!Int / 3000)) * DY)
                DBTI = DBOI + DBNI
                Set rr = RCC.OpenResultset("UPDATE DUEBYREC SET CSTS='F' WHERE  DUEtyp='" & Trim(TXTTYPE.Text) & "' AND ACNO=" & Val(TXTACNO.Text))
                Set rr = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & RR0!SL1 & "," & Val(TXTACNO.Text) & ",'DUEBY'," & Val(Val(RR1!actamt) - Val(DBAMT)) & "," & Val(RR2!Int) & ",'" & ADT & "'," & Val(DBAMT) & ",'" & TXTDATE.Text & "'," & Val(DY) & "," & DBTI & ",0," & Val(Val(DBTI) + Val(RR1("ACTAMT")) - Val(DBAMT)) & ",'T','" & Trim(RR2!name) & "','C',0," & RR1!BAL & ",0," & Val(Val(RR1!BAL) - Val(DBAMT)) & "," & Val(Val(RR1!actamt) - Val(DBAMT)) & ",'Transfer To SHR 23','" & Trim(TXTTYPE.Text) & "','" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "'," & RR0!SL1 & ")")
                Set rr = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'" & TXTTYPE.Text & "',0,'" & Trim(RR2!name) & "',0,0," & Val(DBAMT) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','Transfer To SHR 23','" & TXTDATE.Text & "','DUEBY A/C','DUEBY A/C','" & SYSNAM & "')")
                
                DY = 0
                DBOI = 0
                DBNI = 0
                DBTI = 0
    
  'Set RR0 = Nothing
  Set RR1 = Nothing
  
    'Set RR0 = RCC.OpenResultset("select NVL(max(slno),0)+1 as sl1 from DUEBYREC")
    Set RR1 = RCC.OpenResultset("SELECT * FROM DUEBYREC WHERE ACNO=23  and DUEtyp='SHR' AND CSTS='C'")
                
                Set RR3 = RCC.OpenResultset("SELECT * FROM duemaster WHERE ACNO=23  and DUEtyp='SHR'   and typE='DUEBY'")
                ADT = Format(RR1!REPDT, "DD-MMM-YY")
                DY = DateDiff("D", ADT, TDT)
                DBOI = RR1("BALINT")
                DBNI = Round((Val(RR1("ACTAMT")) * (RR3!Int / 3000)) * DY)
                DBTI = DBOI + DBNI
                Set rr = RCC.OpenResultset("UPDATE DUEBYREC SET CSTS='F' WHERE ACNO=23 AND DUEtyp='SHR'")
                Set rr = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & RR0!SL1 + 1 & ",23,'DUEBY'," & Val(Val(RR1!actamt) + Val(DBAMT)) & "," & Val(RR3!Int) & ",'" & ADT & "',0,'" & TXTDATE.Text & "'," & Val(DY) & "," & DBTI & ",0," & Val(Val(DBTI) + Val(RR1("ACTAMT")) + Val(DBAMT)) & ",'T','" & Trim(RR3!name) & "','C',0," & RR1!BAL & "," & Val(DBAMT) & "," & Val(Val(RR1!BAL) + Val(DBAMT)) & "," & Val(Val(RR1!actamt) + Val(DBAMT)) & ",'" & "Transfer From " + Trim(TXTTYPE.Text) & " " & Trim(TXTACNO.Text) & "','SHR','" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "'," & RR0!SL1 + 1 & ")")

                Set rr = RCC.OpenResultset("insert into daybook values (23,'SHR',0,'" & Trim(RR3!name) & "',0," & Val(DBAMT) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & "Transfer From " + Trim(TXTTYPE.Text) & " " & Trim(TXTACNO.Text) & "','" & TXTDATE.Text & "','DUEBY A/C','DUEBY A/C','" & SYSNAM & "')")
                

'CMDTRA.Visible = False
MsgBox "TRANSFERD"

End Sub

Private Sub Command1_Click()
Unload Me
'main.Show

End Sub

Private Sub Command2_Click()
On Error GoTo err
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset, CHK As rdoResultset
Dim old As rdoResultset
Dim i, J, k, l, DT, P, r, per, M
txtfine.Text = 0
Dim up1 As rdoResultset

Dim RESP


Set RR4 = RCC.OpenResultset("select * from atmsts where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " ORDER BY SLNO DESC")

If RR4.EOF = True Then
CMDATMOUT.Enabled = True
CMDATMOUT.BackColor = vbGreen
ElseIf RR4!STS = "OUT" Then
CMDATMOUT.BackColor = vbRed
CMDATMIN.Enabled = True
ElseIf RR4!STS = "IN" Then
CMDATMOUT.Enabled = True
CMDATMOUT.BackColor = vbGreen
End If
Set RR5 = RCC.OpenResultset("select * from PBsts where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " ORDER BY SLNO DESC")

If RR5.EOF = True Then
CMDPBOUT.Enabled = True
CMDPBOUT.BackColor = vbGreen
ElseIf RR5!STS = "OUT" Then
CMDPBOUT.BackColor = vbRed
CMDPBIN.Enabled = True
ElseIf RR5!STS = "IN" Then
CMDPBOUT.Enabled = True
CMDPBOUT.BackColor = vbGreen
End If

Set CHK = RCC.OpenResultset("SELECT BAL FROM NEWENTRY WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
''''Set up1 = RCC.OpenResultset("update interest set oldfine=0,intpay=0,repamt=0,latefine=0,days=0,oldtot=0,oldint=0,oldbal=0,sysoldint=0,sysoldbal=0 where acno=" & Val(txtacno.Text) & " and sts='T' AND TYPE='" & TXTTYPE.Text & "'")
Set up1 = RCC.OpenResultset("update interest set oldfine=0,intpay=0,latefine=0,days=0,oldtot=0,oldint=0,oldbal=0,sysoldint=0,sysoldbal=0 where acno=" & Val(TXTACNO.Text) & " and sts='T' AND TYPE='" & TXTTYPE.Text & "'")

Set RR3 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS LP FROM DAYBOOK WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='" & TXTTYPE.Text + " LOAN A/C" & "' and receipt>0 and dat=(SELECT max(dat) FROM DAYBOOK WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='" & TXTTYPE.Text + " LOAN A/C" & "' and receipt>0)")
TXTLP.Text = RR3!LP
Set rr = RCC.OpenResultset("select * from interest where acno=" & Val(TXTACNO.Text) & " and balsts='T' AND TYPE='" & TXTTYPE.Text & "' order by slno", rdOpenDynamic)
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
M = 0
If rr("duedt") > rr("repdt") Then
DT = DateDiff("d", rr("duedt"), TXTDATE.Text)
Else
DT = DateDiff("d", rr("repdt"), TXTDATE.Text)
End If
txtpdays.Text = DT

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
M = rr("slno")
TXTOINT.Text = rr("oldint")
TXTNINT.Text = l
txtoldtot.Text = Val(TXTOINT.Text) + Val(TXTNINT.Text)
TXTOBAL.Text = rr("oldbal")
txtndays.Text = DT
Dim ot, BAL
BAL = rr("oldbal")
ot = Val(txtoldtot.Text)
txtba.Text = Val(BAL) + Val(ot)
Dim TOT, rep, BA
TOT = rr("amt")
rep = rr("repamt")
BA = TOT - rep

Set RR1 = RCC.OpenResultset("update interest set bal=" & BA & " + " & ot & ", oldfine=" & Val(TXTNINT.Text) & ",olddays=" & Val(txtndays.Text) & ",oldtot=" & Val(txtoldtot.Text) & " where acno=" & Val(TXTACNO.Text) & " and slno=" & M & " AND TYPE='" & TXTTYPE.Text & "'")
rr.MoveNext
Loop Until rr.EOF
Call det1

Call netcal


Exit Sub
err:
If err.Number = 40009 Then
Call det1
Call netcal


Else
MsgBox err.Description
TXTACNO.SetFocus
'txtdate.SetFocus
End If
txtamtpaid.SetFocus
End Sub
Private Sub det1()
On Error GoTo err
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3, RR4 As rdoResultset
Dim old As rdoResultset
Dim i, J, k, l, DT As Double, P, r, per, M, TOT, rep, BA
txtfine.Text = 0
Dim up1 As rdoResultset
TXTAMT.Text = ""
txtfine.Text = ""
TXTTOT.Text = ""
Dim STR As String
Set rr = RCC.OpenResultset("select * from interest where acno=" & Val(TXTACNO.Text) & " and sts='T' and duedt<='" & TXTDATE.Text & "' AND TYPE='" & TXTTYPE.Text & "' order by slno", rdOpenDynamic)
    If rr.EOF = False Then
        rr.MoveFirst
        Do
        'DT = 0
'        P = 0
 '       R = 0
  '      PER = 0
   '     I = 0
    '    J = 0
     '   K = 0
 '      l = 0
       ' M = 0
        'If IsNull(RR!dueDt) = True Then
        DT = DateDiff("d", rr("duedt"), TXTDATE.Text)
            If Val(DT) < 0 Then DT = 0
        'txtpdays.Text = DT
        
        'P = Val(RR("amt"))
        'R = Val(TXTLATE.Text)
        'PER = Val(Val(TXTLATE.Text)) / 100
        'I = Val(Val(RR("amt"))) * Val(Val(Val(TXTLATE.Text)) / 100)
        'J = Val(Val(Val(RR("amt"))) * Val(Val(Val(TXTLATE.Text)) / 100)) / 30
        'K = Val(Val(Val(Val(RR("amt"))) * Val(Val(Val(TXTLATE.Text)) / 100)) / 30) * DT
'        l = Round(Val(Val(Val(Val(RR("amt"))) * Val(Val(Val(TXTLATE.Text)) / 100)) / 30) * DT)
        'M = RR("slno")
 '       TOT = RR("amt")
'        rep = RR("repamt")
  '      BA = RR("amt") - RR("repamt")
        
        
        Set RR1 = RCC.OpenResultset("update interest set bal=" & rr("amt") - rr("repamt") + Round(Val(Val(Val(Val(rr("amt"))) * Val(Val(Val(TXTLATE.Text)) / 100)) / 30) * DT) & ",days=" & DT & ", latefine=" & Round(Val(Val(Val(Val(rr("amt"))) * Val(Val(Val(TXTLATE.Text)) / 100)) / 30) * DT) & ",oldint=" & Round(Val(Val(Val(Val(rr("amt"))) * Val(Val(Val(TXTLATE.Text)) / 100)) / 30) * DT) & ",oldtot=" & Round(Val(Val(Val(Val(rr("amt"))) * Val(Val(Val(TXTLATE.Text)) / 100)) / 30) * DT) & " where acno=" & Val(TXTACNO.Text) & " and slno=" & rr!SLNO & " AND TYPE='" & TXTTYPE.Text & "'")
        
        rr.MoveNext
        Loop Until rr.EOF
    End If
Set RR3 = RCC.OpenResultset("select nvl(sum(latefine),0) as s from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and sts='T' and duedt<='" & TXTDATE.Text & "'")

txtfine.Text = RR3("s")
Set RR4 = RCC.OpenResultset("select nvl(sum(amt),0) as a from interest where acno=" & Val(TXTACNO.Text) & " and sts='T' and duedt<='" & TXTDATE.Text & "' AND TYPE='" & TXTTYPE.Text & "'")

TXTAMT.Text = RR4("a")
'txttot.Text = Val(txtamt.Text) + Val(txtfine.Text)

'Dim STR As String
STR = "select SLNO,AMT,DUEDT,REPAMT,REPDT,INTPAY,USR From interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " ORDER BY SLNO"
'AD.RecordSource = str
'AD.Refresh
'dg.Refresh
CMD.CommandText = STR
Set DG1.DataSource = CMD.Execute
DG1.Refresh


Dim RAF As rdoResultset
Set RAF = RCC.OpenResultset("select nvl(min(slno),0) as sl from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and sts='T'")
If Val(RAF!SL) > 2 Then DG1.Row = (RAF("SL")) - 2

DG1.Refresh
DG1.Columns(0).Width = 720
DG1.Columns(1).Width = 1440
DG1.Columns(2).Width = 2160
DG1.Columns(3).Width = 1440
DG1.Columns(4).Width = 2160
DG1.Columns(5).Width = 900
DG1.Columns(6).Width = 1440
Set rr = RCC.OpenResultset("select * from interest where acno=" & Val(TXTACNO.Text) & " and sts='T' and duedt<='" & TXTDATE.Text & "' AND TYPE='" & TXTTYPE.Text & "' order by slno", rdOpenDynamic)

DT = DateDiff("d", rr("duedt"), TXTDATE.Text)
    If DT < 0 Then DT = 0
txtpdays.Text = Round(DT / 30)

txtcbal.Text = Val(TXTAMT.Text) + Val(txtba.Text)
txtcint.Text = Val(txtfine.Text)
txtctot.Text = Val(txtcbal.Text) + Val(txtcint.Text)
TXTTOT.Text = Val(txtctot.Text)
Command2.Enabled = False
txtamtpaid.SetFocus

Exit Sub
err:
If err.Number = 40009 Then
STR = "select SLNO,AMT,DUEDT,REPAMT,REPDT,INTPAY,USR From interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " order by slno"
'AD.RecordSource = str
'AD.Refresh
'dg.Refresh
CMD.CommandText = STR
Set DG1.DataSource = CMD.Execute
DG1.Refresh
DG1.Columns(0).Width = 720
DG1.Columns(1).Width = 1440
DG1.Columns(2).Width = 2160
DG1.Columns(3).Width = 1440
DG1.Columns(4).Width = 2160
DG1.Columns(5).Width = 900
DG1.Columns(6).Width = 1440
Set RAF = RCC.OpenResultset("select nvl(min(slno),0) as sl from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and sts='T'")
If RAF!SL <> "" Then If Val(RAF!SL) > 2 Then DG1.Row = Val(RAF!SL) - 2

End If

End Sub
'Call gridslnogen


Private Sub gridslnogen()
On Error Resume Next

Dim RAF As rdoResultset
 Set RAF = RCC.OpenResultset("select nvl(min(slno),0) as sl from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and sts='T'")
If Val(RAF!SL) > 2 Then DG1.Row = (RAF("SL")) - 2


DG1.Refresh
DG1.Columns(0).Width = 720
DG1.Columns(1).Width = 1440
DG1.Columns(2).Width = 2160
DG1.Columns(3).Width = 1440
DG1.Columns(4).Width = 2160
DG1.Columns(5).Width = 900
DG1.Columns(6).Width = 1440

End Sub

Private Sub Command2_GotFocus()
On Error GoTo err

txtamtpaid.Text = ""
txtpayint.Text = ""
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from tblmsg where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND STS='T'")
If Val(TXTACNO.Text) = Val(rr("acno")) Then
txtmsg.Text = Trim(rr!GDATE) + " " + rr("MSG") & " " & Trim(rr!INF)


CMDMSG.BackColor = vbRed
End If
Exit Sub
err:
If err.Number = 40009 Then
CMDMSG.BackColor = &HE0E0E0
txtmsg.Text = ""

End If




End Sub

Private Sub Command3_Click()
On Error Resume Next
Dim rr As rdoResultset
Dim DET As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim INST1 As rdoResultset
Dim INST2 As rdoResultset
Dim INST3 As rdoResultset
Dim abc As rdoResultset
Dim def As rdoResultset
Dim act, PINT, rec
Dim DTC As rdoResultset
Dim DT
Dim LATEFINE
Dim A, b, C, D, e, f, g, BAL
Dim SL As Integer
'Call MDL.rdoconn
Dim ca As rdoResultset
Me.MousePointer = 11
Set DET = RCC.OpenResultset("DELETE FROM RATDETCUS")
SL = 1

Set RR1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE ACHEAD='RAF LOAN A/C' AND BOOKMARK='RAF LOAN A/C' AND ACNO=" & Val(TXTACNO.Text) & " AND TYPE='RAF' ORDER BY DAT")
BAL = RR1!PAYMENT
Do
BAL = BAL - RR1!RECEIPT
Set INST1 = RCC.OpenResultset("INSERT INTO RATDETCUS (SLNO,DAT,ACNO,TYPE,REC,NAME,PRINCE)  VALUES(" & SL & ",'" & Format(RR1("DAT"), "DD-MMM-YY") & "'," & RR1("ACNO") & ",'" & RR1("TYPE") & "'," & RR1("RECEIPT") & ",'" & RR1!STS & "'," & BAL & ")")
RR1.MoveNext
SL = SL + 1

Loop Until RR1.EOF


Set DET = RCC.OpenResultset("SELECT MIN(DAT) AS DAT FROM DAYBOOK WHERE ACHEAD='MISS INCOME A/C' AND BOOKMARK='RAF INTEREST' AND  ACNO=" & Val(TXTACNO.Text) & " AND TYPE='RAF'")
g = Format(DET("DAT"), "DD-MMM-YY")


Set RR4 = RCC.OpenResultset("SELECT *  FROM DAYBOOK WHERE DAT>'" & g & "' AND ACHEAD='MISS INCOME A/C' AND BOOKMARK='RAF INTEREST' AND  ACNO=" & Val(TXTACNO.Text) & " AND TYPE='RAF'")
Do
Set ca = RCC.OpenResultset("SELECT MAX(SLNO) AS SLNO FROM RATDETCUS WHERE DAT='" & Format(RR4("DAT"), "DD-MMM-YY") & "'")
Set DTC = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as RECEIPT FROM DAYBOOK WHERE DAT='" & Format(RR4("DAT"), "DD-MMM-YY") & "' AND ACHEAD='MISS INCOME A/C' AND BOOKMARK='RAF INTEREST' AND  ACNO=" & Val(TXTACNO.Text) & " AND TYPE='RAF'")
Set INST2 = RCC.OpenResultset("UPDATE RATDETCUS SET LATE=" & DTC("RECEIPT") & " WHERE SLNO=" & ca("SLNO") & " AND DAT='" & Format(RR4("DAT"), "DD-MMM-YY") & "'")
RR4.MoveNext
Loop Until RR4.EOF

Set abc = RCC.OpenResultset("select max(duedt) as duedt from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))

Set def = RCC.OpenResultset("select * from newentry where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))



Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from RATDETcus ORDER BY dat "
CMD.CommandType = adCmdText
Set REPCUSTOMER.DataSource = CMD.Execute
REPCUSTOMER.Sections(2).Controls("LBLacno").Caption = TXTACNO.Text
REPCUSTOMER.Sections(2).Controls("LBLtype").Caption = TXTTYPE.Text
REPCUSTOMER.Sections(2).Controls("LBLNAM").Caption = txthname.Text



'REPCUSTOMER.Sections(4).Controls("LBLTO").Caption = txtTODT.VALUE
REPCUSTOMER.Show
Me.MousePointer = 1
End Sub




Private Sub Command2_KeyPress(KeyAscii As Integer)
'If KeyCode = 13 Then
'cmdrec.Enabled = True
'End If

End Sub

Private Sub Command5_Click()
Me.MousePointer = 11
FRMDUEBYREC.TXTACNO.Text = TXTACNO.Text
FRMDUEBYREC.TXTDTYP.Text = TXTTYPE.Text
FRMDUEBYREC.Show
'FRMDUEBYREC.TXTTYPE.Text = TXTTYPE.Text
Me.MousePointer = 1

End Sub

Private Sub Command6_Click()
Me.MousePointer = 11
FRMDUETOREC.TXTACNO.Text = TXTACNO.Text
FRMDUETOREC.TXTDTYP.Text = TXTTYPE.Text
FRMDUETOREC.Show
Me.MousePointer = 1

End Sub

Private Sub DUETOBAL()
On Local Error Resume Next

Dim BAL As rdoResultset
Dim bal1 As rdoResultset
Dim TBAL, bi
TXTDUETOBALANCE.Text = 0
txtduetobal.Text = 0
TXTDUETOINT.Text = 0
TXTDUETOTOT.Text = 0
Dim A, b, C, D, e
Dim act
Dim ADT As Date
Dim TDT As Date
Dim X, Y, Z

Set bal1 = RCC.OpenResultset("select INT from dueMASTER WHERE ACNO=" & Val(TXTACNO.Text) & " AND DUETYP='" & TXTTYPE.Text & "' and TYPE='DUETO'")
Set BAL = RCC.OpenResultset("select bal,balint,REPDT from dueTOrec WHERE ACNO=" & Val(TXTACNO.Text) & " AND DUETYP='" & TXTTYPE.Text & "' and TYPE='DUETO' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
Else
TBAL = 0
End If
If BAL("balint") <> "" Then
bi = BAL("balint")
Else
bi = 0
End If
ADT = Format(BAL("REPDT"), "DD-MMM-YYyy")
TDT = TXTDATE.Text
D = DateDiff("D", ADT, TDT)
X = 12
Y = 30
Z = 100
A = X * Y * Z
b = 12 * Val(bal1!Int)
C = b / A
e = Val(BAL!BAL) * C * D


txtduetobal.Text = 0
TXTDUETOBALANCE.Text = TBAL
TXTDUETOINT.Text = Round(bi + e)
TXTDUETOTOT.Text = TBAL + Round(bi + e)


End Sub
Private Sub DUEBYBAL()
On Local Error Resume Next
Dim BAL As rdoResultset
Dim bal1 As rdoResultset
Dim TBAL, bi
'TXTDUEBYBALANCE.Text = 0
TXTDUEBYBAL1.Text = 0
TXTDUEBYINT.Text = 0
TXTDUEBYTOT.Text = 0
Dim A, b, C, D, e
Dim act
Dim ADT As Date
Dim TDT As Date
Dim X, Y, Z

Set bal1 = RCC.OpenResultset("select INT from dueMASTER WHERE ACNO=" & Val(TXTACNO.Text) & " AND DUETYP='" & TXTTYPE.Text & "' and TYPE='DUEBY'")
Set BAL = RCC.OpenResultset("select bal,balint,REPDT from dueBYrec WHERE ACNO=" & Val(TXTACNO.Text) & " AND DUETYP='" & TXTTYPE.Text & "' and TYPE='DUEBY' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
Else
TBAL = 0
End If
If BAL("balint") <> "" Then
bi = BAL("balint")
Else
bi = 0
End If
ADT = Format(BAL("REPDT"), "DD-MMM-YYyy")
TDT = TXTDATE.Text
D = DateDiff("D", ADT, TDT)
X = 12
Y = 30
Z = 100
A = X * Y * Z
b = 12 * Val(bal1!Int)
C = b / A
e = Val(BAL!BAL) * C * D


TXTDUEBYBAL1.Text = TBAL
'TXTDUEBYBALANCE.Text = TBAL
TXTDUEBYINT.Text = Round(bi + e)
TXTDUEBYTOT.Text = TBAL + Round(bi + e)


End Sub

Private Sub Command4_Click()
'Frame1.Visible = True
frmmisINCOME.CBOCODE.Text = "MISS INCOME"
frmmisINCOME.txtbillno = TXTACNO.Text
frmmisINCOME.TXTTYPE.Text = TXTTYPE.Text
frmmisINCOME.txtlno.Text = txthname.Text
frmmisINCOME.txtpar.Text = "EXTRA INTEREST"
frmmisINCOME.Show
End Sub

Private Sub Command7_Click()
'On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Set rr = RCC.OpenResultset("SELECT SUM(PAYMENT-RECEIPT) AS S,ACNO FROM DAYBOOK WHERE ACHEAD='RAF LOAN A/C' GROUP BY ACNO ORDER BY ACNO")
Do
If Val(rr!s) > 0 Then
txtacno_GotFocus
TXTACNO.Text = rr!ACNO
txtacno_LostFocus
txtdate_GotFocus
txtamtpaid.Text = rr!s
txtpayint.Text = 0
'cmdok_Click
End If
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub Command8_Click()

End Sub

Private Sub DUEDET_Click()
frmduedet.TXTACNO.Text = Val(TXTACNO.Text)
frmduedet.TXTTYPE.Text = TXTTYPE.Text

frmduedet.Show

End Sub

Private Sub CMDMAIN_Click()
On Error Resume Next
Dim CMD As Command
Dim STR As String
Dim TMPIMG As RptImage
STR = "SELECT * FROM DAYBOOK"
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from interest where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "' order by slno"
CMD.CommandType = adCmdText
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from newentry where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))

Set REPMAINSHEET.DataSource = CMD.Execute
Set TMPIMG = REPMAINSHEET.Sections(2).Controls("Image1")
Set TMPIMG.Picture = LoadPicture(App.path & "\PHOTOS\RAF" & "-" & Val(TXTACNO) & ".jpg")
Set TMPIMG = REPMAINSHEET.Sections(2).Controls("Image2")
Set TMPIMG.Picture = LoadPicture(App.path & "\PHOTOS\RAF-G-" & Val(TXTACNO) & ".jpg")
REPMAINSHEET.Sections(2).Controls("lbltyp").Caption = TXTTYPE.Text
REPMAINSHEET.Sections(2).Controls("lblNO").Caption = TXTACNO.Text
REPMAINSHEET.Sections(2).Controls("lblamt").Caption = TXTACTAMT.Text
REPMAINSHEET.Sections(2).Controls("amt").Caption = "(" + Trim(txtnetamt.Text) + ")"

REPMAINSHEET.Sections(2).Controls("lbldat").Caption = Format(rr!DAT, "DD-MMM-YY")
'If TXTTYPE.Text = "DF" Then
REPMAINSHEET.Sections(2).Controls("lblcdat").Caption = rr!Int 'Format(DateAdd("D", Val(TXTMONTH.Text), TXTDATE.Text), "DD-MMM-YY")
'ElseIf TXTTYPE.Text = "RAF" Then
'REPMAINSHEET.Sections(2).Controls("lblcdat").Caption = Format(DateAdd("M", Val(TXTMONTH.Text), TXTDATE.Text), "DD-MMM-YY")
'End If
REPMAINSHEET.Sections(2).Controls("lblnam").Caption = txthname.Text
REPMAINSHEET.Sections(2).Controls("lblso").Caption = TXTHSO.Text
REPMAINSHEET.Sections(2).Controls("lbladdr").Caption = txthaddr.Text
REPMAINSHEET.Sections(2).Controls("lblphno").Caption = rr("hph")
REPMAINSHEET.Sections(2).Controls("lblPIN").Caption = rr("hpin")
REPMAINSHEET.Sections(2).Controls("lblgnam").Caption = rr("gname")
REPMAINSHEET.Sections(2).Controls("lblgso").Caption = rr("gso")
REPMAINSHEET.Sections(2).Controls("lblgaddr").Caption = rr("gaddr")
REPMAINSHEET.Sections(2).Controls("lblgphno").Caption = rr("gph")
REPMAINSHEET.Sections(2).Controls("lblGPIN").Caption = rr("gpin")
REPMAINSHEET.Sections(2).Controls("vno").Caption = rr("reg")

REPMAINSHEET.Sections(2).Controls("vname").Caption = rr("make")
REPMAINSHEET.Sections(2).Controls("vmodel").Caption = rr("model")
REPMAINSHEET.Sections(2).Controls("LBLCHNO").Caption = rr!CHASIS
REPMAINSHEET.Sections(2).Controls("LBLENGNO").Caption = rr!ENG
REPMAINSHEET.Show

End Sub
Private Sub Form_Load()
'On Error GoTo err
Dim rr As rdoResultset
main.Enabled = False
'Frame1.Visible = False
Call MDL.rdoconn
'txtdate.Text = Format(Date, "dd-mmm-yy")
'de.cn.open "DSN=uktha;driver=addrivernoprompt,RSN=DUE;", "raj", "sai_baba"

'Dim STR As String
'str = "select * From interest where acno='' "
'ad.RecordSource = str
''ad.Refresh
'dg.Refresh
Dim rr8 As rdoResultset
Set rr8 = RCC.OpenResultset("SELECT DISTINCT BANKNAME FROM IOBSB ORDER BY BANKNAME")

If rr8.EOF = False Then
    Do
    TXTCOL.AddItem rr8!BANKNAME & "-BANK"
    rr8.MoveNext
    Loop Until rr8.EOF
End If

txttime.Text = Format(Now, "hh:mm:ss")

Command2.Enabled = False
CMDOK.Enabled = False
'cmddue.Enabled = False
'cmdpamt.Enabled = False
'cmdpbill.Enabled = False
TXTDATE.Text = Format(Now, "DD-MMM-YY")
Set rr = RCC.OpenResultset("UPDATE NEWENTRY SET STS='F' WHERE BAL=0")
frmsave.Visible = False
frmsave.Enabled = False

TXTTYPE.Text = "RAF"

HH = 0
Exit Sub
err:
If err.Number = 3705 Then
'de.cn.close
End If

End Sub
Private Sub PRINT_BILL()
'Dim MA As rdoResultset
'Dim m
'Dim RR As rdoResultset
'If TXTTYPE.Text = "HP" Then
'Set MA = RCC.OpenResultset("select max(slno) as max from repbillRAT where type='BRATI'")
'm = MA("MAX")
'Set CMD = New Command
'CMD.ActiveConnection = DE1.CN1
'CMD.CommandText = "select * from repbillRAT where SLNO=" & m & "  AND TYPE='BRATI'"
'CMD.CommandType = adCmdText
'Set repbill4.DataSource = CMD.Execute
'repbill4.Show
'ElseIf TXTTYPE.Text = "RAF" Then
'Set MA = RCC.OpenResultset("select max(slno) as max from repbillRAT where type='BRTI'")
'm = MA("MAX")
'Set CMD = New Command
'CMD.ActiveConnection = DE1.CN1
'CMD.CommandText = "select * from repbillRAT where SLNO=" & m & "  AND TYPE='BRTI'"
'CMD.CommandType = adCmdText
'Set repbill4.DataSource = CMD.Execute
'repbill4.Show
'End If
'Exit Sub
'End Sub
'Private Sub PRINT_BILL1()
'Dim MA As rdoResultset
'Dim m
'Dim RR As rdoResultset
'If TXTTYPE.Text = "HP" Then
'Set MA = RCC.OpenResultset("select max(slno) as max from repbillRAT where type='BRATP' AND STS='T'")
'm = MA("MAX")
'Set CMD = New Command
'CMD.ActiveConnection = DE1.CN1
'CMD.CommandText = "select * from repbillRAT where SLNO=" & m & " AND TYPE='BRATP' AND STS='T'"
'CMD.CommandType = adCmdText
'Set repbill4.DataSource = CMD.Execute
'repbill4.Show
'ElseIf TXTTYPE.Text = "RAF" Then
'Set MA = RCC.OpenResultset("select max(slno) as max from repbillRAT where type='BRTP' AND STS='T'")
'm = MA("MAX")
'Set CMD = New Command
'CMD.ActiveConnection = DE1.CN1
'CMD.CommandText = "select * from repbillRAT where SLNO=" & m & " AND TYPE='BRTP' AND STS='T'"
'CMD.CommandType = adCmdText
'Set repbill4.DataSource = CMD.Execute
'repbill4.Show
'End If
'Exit Sub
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



Private Sub Form_Unload(Cancel As Integer)
On Error GoTo err
Dim rr As rdoResultset
Dim RR1 As rdoResultset
'Set RR = RCC.OpenResultset("UPDATE REPBILL SET STS='F' WHERE TYPE='BRATP'")
'Set RR = RCC.OpenResultset("UPDATE REPBILL SET STS='F' WHERE TYPE='BRATI'")
'de.cn.close
'''FORMCOIN.txtname.Text = ""
main.Enabled = True
Exit Sub

err:
Unload Me
main.Enabled = True
End Sub

Private Sub LBLHHCOL_Click()
FRMHHCOL.Show
End Sub

Private Sub txtaaamt_GotFocus()
TXTACNO.SetFocus
End Sub

Private Sub txtacno_GotFocus()
img.Refresh
CMDBC.Enabled = True
CMDINTPAID.Enabled = True
Command2.Enabled = True
CMDDTA.Enabled = False
CMDATMOUT.Enabled = False
'CMDATMOUT.BackColor = vbRed
CMDATMIN.Enabled = False
CMDPBOUT.Enabled = False
'CMDPBOUT.BackColor = vbRed
CMDPBIN.Enabled = False

End Sub
Private Sub calldetails()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from newentry where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
txtfdate.Text = Format(rr("dat"), "dd-mm-yy")
TXTTDAYS.Text = rr("month")
Set rr = RCC.OpenResultset("select duedt from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and slno=" & rr("month"))
txtldue.Text = Format(rr("duedt"), "dd-mm-yy")

TYPED.Text = TXTTYPE.Text

End Sub

Private Sub TXTACNO_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txtacno_LostFocus()
On Error GoTo err
If Val(TXTACNO.Text) = 0 Then Exit Sub
CMDRG.BackColor = &HE0E0E0
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim min As rdoResultset
Dim A As Integer
Dim X, Y, Z, M, N, O, P
Dim STR As String
Dim Pic As String
Dim CK As rdoResultset
Dim se As rdoResultset
Dim RCs As rdoResultset
Dim RR0 As rdoResultset
Dim RR3 As rdoResultset
'CMDDTA.Enabled = True
Command2_GotFocus
Set RR3 = RCC.OpenResultset("SELECT * FROM CLSAC WHERE acno=" & Val(TXTACNO.Text) & " AND TYPE='" & Trim(TXTTYPE.Text) & "' and (sts='Green' or sts='Red') ")
If RR3.EOF = False Then
    If RR3!STS = "Red" Then
    CMDRG.BackColor = vbRed
    ElseIf RR3!STS = "Green" Then
    CMDRG.BackColor = vbGreen
    End If
End If
Set RR0 = RCC.OpenResultset("select NVL(count(SLNO),0) AS SL1  from duemaster where acno=" & Val(TXTACNO.Text) & " and type='DUETO' AND DUETYP='" & TXTTYPE.Text & "'")
If Val(RR0!SL1) = 0 Then CMDDTA.Enabled = True
txtmsg.Text = ""
INS
RC
Call calldetails
Call DUETOBAL
Call DUEBYBAL

Set CK = RCC.OpenResultset("SELECT BAL FROM NEWENTRY WHERE  type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))

Command2.Enabled = False
If CK("BAL") = 0 Then
MsgBox "ACCOUNT CLOSED !!", vbOKOnly
'TXTTYPE.SetFocus
'Exit Sub
'TXTACNO.SetFocus
ElseIf TXTACNO.Text = "" Then
'Command2.Enabled = False
MsgBox "You must enter an account number !!"
TXTTYPE.SetFocus
Exit Sub
Else
Command2.Enabled = True
End If
Set rr = RCC.OpenResultset("select * from newentry where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
txthname.Text = rr("hname")
TXTHSO.Text = rr("hso")
txthaddr.Text = rr("haddr")
TXTWNAME.Text = rr("GNAME")
TXTWSO = rr("Gso")
TXTREF.Text = rr("LSO")
TXTAPPR.Text = rr("ASS")
'TXTMAKE.Text = rr("MAKE")
TXTPHNO.Text = rr("hph")
TXTVEH.Text = rr("REG")
txtaaamt.Text = rr("ACTAMT")
TXTWADDR.Text = rr("GADDR")
TXTWPHNO.Text = rr("GPH")
txtlateint.Text = rr("LATE")
TXTINT.Text = rr("INT")
TXTACTAMT.Text = rr("ACTAMT")
TXTAREA.Text = rr("HAREA")
TXTROOT.Text = rr("HROOT")
txtaint.Text = rr("int")
TXTINT.Text = rr("INT")
TXTMONTH.Text = rr("MONTH")
TXTLATE.Text = rr("LATE")
TXTPINCODE.Text = rr("HPIN")

TXTNEW.Text = rr("new")
txtmake.Text = rr("make")
If Trim(TXTNEW.Text) = "NEW" Or Trim(TXTNEW.Text) = "OLD" Then
txtins.Text = rr!REG
ElseIf Trim(TXTNEW.Text) = "" Then
ElseIf Trim(TXTNEW.Text) = "DOC" Then
txtins.Text = rr!INS
End If

'TXTMODEL.Text = RR("MODEL")
txtvalied.Text = rr("val")
'TXTTDT.Text = Format(RR1("DUEDT"), "DD-MMM-YY")
'pic = RR("photo")
img.Picture = LoadPicture("")
img.Picture = LoadPicture(App.path & "\PHOTOS\RAF" & "-" & Val(TXTACNO) & ".jpg")
GIMG.Picture = LoadPicture("")
GIMG.Picture = LoadPicture(App.path & "\PHOTOS\RAF-G-" & Val(TXTACNO) & ".jpg")

TXTATMNO.Text = rr!ATMNO
LBLCUSBNAC = rr!CUSBNAC
TXTCL.Text = rr!cl
TXTBN.Text = rr!BN
txtnetamt.Text = ""
txtnetpaid.Text = ""
txtnetbal.Text = ""
txtcbal.Text = ""
txtcint.Text = ""
txtctot.Text = ""
TXTAAINT.Text = ""
'cmddue.Enabled = True
'TXTDATE.Text = Format(Now, "DD-MMM-YY")
Call RCSTS
Call ces
CMDREM.BackColor = vbGreen

If rr!REM <> " " Then CMDREM.BackColor = vbRed
TXTDATE.SetFocus

Exit Sub
err:
If err.Number = 94 Or err.Number = 71 Or err.Number = 53 Or err.Number = 40009 Then
Resume Next
'ElseIf ERR.Number = 71 Then
'Resume Next
''txtacno.SetFocus
'ElseIf ERR.Number = 40009 Then
Else
MsgBox err.Description
'txtacno.SetFocus
End If
End Sub
Private Sub INS()
CMDINS.BackColor = vbGreen
Dim Filename
Filename = "G:\SAI_GROUP_DOC\INS\" & Trim(TXTTYPE.Text) + Trim(Val(TXTACNO.Text)) & ".PDF"
If Dir(Filename) = "" Then CMDINS.BackColor = vbWhite

End Sub
Private Sub RC()
CMDRC.BackColor = vbGreen
Dim Filename
Filename = "G:\SAI_GROUP_DOC\RC\" & Trim(TXTTYPE.Text) + Trim(Val(TXTACNO.Text)) & ".PDF"
If Dir(Filename) = "" Then CMDRC.BackColor = vbWhite

End Sub
Private Sub RCSTS()
On Error GoTo err
Dim RCs As rdoResultset

Set RCs = RCC.OpenResultset("SELECT givedt,BNAME FROM BROKERDET WHERE cACNO=" & TXTACNO.Text & " AND TYPE='" & TXTTYPE.Text & "' order by detno desc")
TXTRCSTS.Text = RCs("BNAME")
Exit Sub
err:
TXTRCSTS.Text = "Not Entered"
End Sub
Private Sub ces()
On Error GoTo err
Dim se As rdoResultset, RD As rdoResultset
Dim DTD
Set RD = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM SEA WHERE acno=" & Val(TXTACNO.Text) & " and type='" & Trim(TXTTYPE.Text) & "'  and STS='T'")
DTD = Format(RD("DAT"), "DD-MMM-YY")
'TXTDT.Caption = Format(DTD, "DD-MMM-YY")

'Set RD = RcC.OpenResultset("SELECT NVL(COUNT(SLNO),0) AS CNT1 FROM SEA WHERE acno=" & Val(txtacno.Text) & " and type='" & Trim(txttype.Text) & "' AND SZNAM<>'OFFICE'")
'LBLCCCNT.Caption = RD!CNT1

Set se = RCC.OpenResultset("select * from sea where acno=" & Val(TXTACNO.Text) & " and type='" & Trim(TXTTYPE.Text) & "' AND DAT='" & DTD & "' AND slno=(SELECT NVL(MAX(SLNO),0) FROM SEA WHERE acno=" & Val(TXTACNO.Text) & " and type='" & Trim(TXTTYPE.Text) & "')")
If se("sts") = "T" Then
CMDCC.BackColor = vbRed
ElseIf se("STS") = "F" Then
CMDCC.BackColor = vbGreen
End If
Exit Sub
err:
CMDCC.BackColor = &HE0E0E0


End Sub
Private Sub netcal()
On Error GoTo err
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim i, J, k, l, M, N


Set rr = RCC.OpenResultset("select MAMT as sumamt from NEWENTRY where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set RR1 = RCC.OpenResultset("select sum(repamt) as sumrep from interest where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
i = rr("sumamt")
J = RR1("sumrep")
k = Val(i) - Val(J)
txtnetamt.Text = i
txtnetpaid.Text = J
txtnetbal.Text = k

Set RR2 = RCC.OpenResultset("select sum(bal) as sumbal from interest where acno=" & Val(TXTACNO.Text) & " and duedt<= '" & TXTDATE.Text & "' AND TYPE='" & TXTTYPE.Text & "'")
Set RR3 = RCC.OpenResultset("select sum(oldtot) as sumtot from interest where acno=" & Val(TXTACNO.Text) & " and duedt<= '" & TXTDATE.Text & "' AND TYPE='" & TXTTYPE.Text & "'")
l = RR2("sumbal")
M = RR3("sumtot")
N = l - M
txtcbal.Text = N
txtcint.Text = M
txtctot.Text = Val(txtcbal.Text) + Val(txtcint.Text)
Exit Sub
err:
Resume Next
'MsgBox err.Description, vbOKOnly, "ERROR READING...."
'txtacno.SetFocus

End Sub

Private Sub txtamtpaid_GotFocus()
txtpayint.Text = ""
If TXTTYPE.Text = "" Or TXTACNO.Text = "" Then
TXTTYPE.SetFocus
End If

End Sub
Private Sub CALU()
On Error GoTo err
Dim rr As rdoResultset
A123 = Val(txtamtpaid.Text)
Set rr = RCC.OpenResultset("SELECT OLDBAL,OLDTOT FROM INTEREST WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & TXTTYPE.Text & "' AND BALSTS='T' ORDER BY SLNO")
B123 = rr("OLDBAL")
If A123 <= B123 Then
C123 = C123 + rr("OLDTOT")
txtpayint.Text = 0
A123 = 0
Else
C123 = C123 + rr("OLDTOT")
A123 = A123 - B123
Call ABCDE
End If
Exit Sub
err:
If err.Number = 40009 Then
B123 = 0
C123 = C123
Call ABCDE
End If

End Sub

Private Sub GGG()
C123 = 0
'On Error GoTo ERR
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT SUM(OLDTOT) AS OLDTOT FROM INTEREST WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & TXTTYPE.Text & "' AND STS='F' AND OLDTOT>0 AND BALSTS='F' ORDER BY SLNO")

If rr("OLDTOT") > 0 Then
C123 = rr("OLDTOT")
End If
'ERR:
'C123 = C123



Call CALU
End Sub
Private Sub ABCDE()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT AMT,OLDTOT FROM INTEREST WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & TXTTYPE.Text & "' AND STS='T' ORDER BY SLNO")

Do
'B123 = B123 + RR("AMT")
If A123 > 0 Then
C123 = C123 + rr("OLDTOT")
txtpayint.Text = 0

Else
txtpayint.Text = 0
End If
A123 = A123 - rr("AMT")
rr.MoveNext
Loop Until rr.EOF

'Call GGG
End Sub


Private Sub txtamtpaid_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTAMTPAID_LostFocus()
'On Error GoTo ERR
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Call GGG

Dim i, J, k, l, M
If Val(txtamtpaid.Text) > Val(txtnetbal.Text) Then
MsgBox "Please check the amount !!", vbOKOnly
txtamtpaid.SetFocus
ElseIf txtamtpaid.Text = "" Then
CMDOK.Enabled = False
Else
CMDOK.Enabled = True
txtpayint.SetFocus
End If
Call PINT
txtpayint.Text = 0


'CMDEARCH.Enabled = False

End Sub

Private Sub txtdate_GotFocus()
If Val(TXTACNO.Text) = 0 Then Exit Sub
'On Error GoTo err
Command2.Enabled = True
CMDOK.Enabled = False
Call pdueby
Call bc
Call COL
'TXTACNO.SetFocus

Exit Sub
err:

If err.Number = 5 Then
'txtacno.SetFocus
Else
MsgBox err.Description, vbOKOnly
'txtacno.SetFocus

End If


End Sub
Private Sub bc()
On Error GoTo err
Dim rr As rdoResultset
Dim A As String
Dim b, C, D
Dim DD As Date

A = TXTTYPE.Text + " - " + TXTACNO.Text + " - B.C."

'Set RR = RCC.OpenResultset("select * from daybook where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and par like '%B.C.%' AND PAYMENT>0 AND ACHEAD='E AND C A/C' and bookmark='BC'")
Set rr = RCC.OpenResultset("select * from daybook where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND PAYMENT>0 AND ACHEAD='E AND C A/C' and bookmark='BC'")
DD = rr("dat")
b = Format(DD, "dd-mmm-yy")
C = rr("PAYMENT")
CMDBC.BackColor = vbRed
lblbc.Caption = C

Exit Sub
err:
If err.Number = 40009 Then
CMDBC.BackColor = &HE0E0E0
lblbc.Caption = ""
End If


End Sub
Private Sub pdueby()
On Error GoTo err

Dim b As rdoResultset
Dim pay As rdoResultset
Dim C

Set b = RCC.OpenResultset("select sum(rec) as rec from dueb where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
Set pay = RCC.OpenResultset("select sum(pay) as pay  from dueb where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
C = b("rec") - (pay("pay"))
'txtduebybal.Text = C
Call pdueto
Exit Sub
err:
If err.Number = 94 Then
'txtduebybal.Text = 0
Call pdueto
Else
MsgBox err.Description
TXTACNO.SetFocus
End If

End Sub
Private Sub pdueto()
On Error Resume Next
Dim b As rdoResultset
Dim pay As rdoResultset
Dim BAL As rdoResultset
Dim INS  As rdoResultset
Dim DEL As rdoResultset
Dim duec As rdoResultset
Dim dueo As rdoResultset
Dim duecur, dueold
Dim PAY1 As rdoResultset
Dim C, D
Set INS = RCC.OpenResultset("insert into duet (bal,acno,type,pay,rec,sts) values(0," & TXTACNO.Text & ",'" & TXTTYPE.Text & "',0,0,'D')")

Set b = RCC.OpenResultset("select sum(rec) as rec from duet where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
Set pay = RCC.OpenResultset("select sum(pay) as pay  from duet where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
'Set bal = RCC.OpenResultset("select sum(BAL) as BAL  from duet where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
Set PAY1 = RCC.OpenResultset("select sum(pay) as pay ,SUM(REC) AS REC from dueB where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")

C = pay("pay") - (b("rec"))
'd = bal("BAL")
txtduetobal.Text = 0

txtduetobal.Text = C
Set DEL = RCC.OpenResultset("DELETE FROM DUET WHERE STS='D'")
''Set duec = RCC.OpenResultset("select sum(totint) as totint from duet where acno=" & txtacno.Text & " and type='" & TXTTYPE.Text & "'")
Set dueo = RCC.OpenResultset("select sum(oldint) as oldint  from duet where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
''TXTAAINT.Text = duec("totint") ' + dueo("oldint")
Set duec = RCC.OpenResultset("select sum(NET) as totint from duet where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and sts='T'")
TXTAAINT.Text = duec("totint")
TXTDUEBYBAL.Text = 0
TXTDUEBYBAL = Val(PAY1("REC")) - Val(PAY1("PAY"))



Exit Sub
err:
If err.Number = 94 Then
'txtduetobal.Text = 0
TXTDATE.SetFocus
Else
MsgBox err.Description
TXTDATE.SetFocus
End If

End Sub

Private Sub TXTDATE_KeyUp(KeyCode As Integer, Shift As Integer)
'Dim i, k
'If KeyCode = 13 Then
'i = InputBox("PLEASE ENTER PASSWORD !!", "PASSWORD")
'If i = "DAYKEY" Then
'k = InputBox("Enter Date (DD-MMM-YY) !!", "Date")
'TXTDATE.Text = k
'End If
'End If

End Sub

Private Sub TXTDATE_LostFocus()
If TXTDATE.Text = "__-___-__" Then
TXTDATE.SetFocus
End If

End Sub

Private Sub txtpayint_GotFocus()

txtpayint.Text = Val(txtcint.Text)

End Sub

Private Sub txtpayint_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub tx()

End Sub

Private Sub TXTTYPE_LostFocus()
If TXTTYPE.Text = "DF" Then
Unload Me
frmsai.Show
ElseIf TXTTYPE.Text = "MF" Then
Unload Me
frmsaiMF.Show
ElseIf TXTTYPE.Text = "WF" Then
Unload Me
FRMWFREP.Show
End If

End Sub

