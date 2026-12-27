VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form formcoin 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "COIN VARIATION - DENOMINATION"
   ClientHeight    =   11040
   ClientLeft      =   60
   ClientTop       =   435
   ClientWidth     =   16305
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   11040
   ScaleWidth      =   16305
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FF8080&
      Caption         =   "E&xit"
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
      Left            =   12840
      Style           =   1  'Graphical
      TabIndex        =   114
      Top             =   8400
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FF8080&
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
      Left            =   12840
      Style           =   1  'Graphical
      TabIndex        =   113
      Top             =   7800
      Width           =   2055
   End
   Begin VB.CommandButton Command5 
      Appearance      =   0  'Flat
      BackColor       =   &H00FF8080&
      Caption         =   "Key"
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
      Left            =   12840
      Style           =   1  'Graphical
      TabIndex        =   119
      Top             =   9000
      Width           =   2055
   End
   Begin VB.CommandButton Command4 
      BackColor       =   &H00FFC0FF&
      Caption         =   "Change"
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
      Left            =   12840
      MaskColor       =   &H00FFC0FF&
      Style           =   1  'Graphical
      TabIndex        =   118
      Top             =   9600
      Width           =   2055
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00FFC0FF&
      Caption         =   "clear"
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
      Left            =   12840
      MaskColor       =   &H00FFC0FF&
      Style           =   1  'Graphical
      TabIndex        =   117
      Top             =   10200
      Width           =   2055
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FF8080&
      BorderStyle     =   0  'None
      Caption         =   "Frame3"
      Height          =   7095
      Left            =   12720
      TabIndex        =   75
      Top             =   480
      Width           =   2415
      Begin VB.TextBox txtloc 
         BackColor       =   &H00FF8080&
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
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   122
         TabStop         =   0   'False
         Text            =   " "
         Top             =   6480
         Width           =   1935
      End
      Begin VB.TextBox txtacno 
         BackColor       =   &H00FF8080&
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
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   495
         Left            =   240
         Locked          =   -1  'True
         TabIndex        =   78
         TabStop         =   0   'False
         Text            =   " "
         Top             =   1440
         Width           =   1695
      End
      Begin VB.TextBox txttype 
         BackColor       =   &H00FF8080&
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
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   240
         Locked          =   -1  'True
         TabIndex        =   77
         TabStop         =   0   'False
         Text            =   " "
         Top             =   3360
         Width           =   1695
      End
      Begin VB.TextBox txtpar 
         BackColor       =   &H00FF8080&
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
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   735
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   76
         TabStop         =   0   'False
         Text            =   " "
         Top             =   4920
         Width           =   2055
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Locker"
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
         Index           =   0
         Left            =   600
         TabIndex        =   121
         Top             =   6000
         Width           =   825
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A/C No "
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
         Index           =   40
         Left            =   600
         TabIndex        =   81
         Top             =   840
         Width           =   930
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Type "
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
         Index           =   41
         Left            =   720
         TabIndex        =   80
         Top             =   2760
         Width           =   660
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Particulars"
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
         Index           =   42
         Left            =   360
         TabIndex        =   79
         Top             =   4440
         Width           =   1290
      End
   End
   Begin VB.Frame FRAME1 
      BackColor       =   &H00C00000&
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
      Height          =   9615
      Left            =   120
      TabIndex        =   30
      Top             =   480
      Width           =   12375
      Begin VB.TextBox txtlock 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   124
         TabStop         =   0   'False
         Text            =   "1"
         Top             =   8640
         Width           =   1215
      End
      Begin VB.TextBox totlock 
         BackColor       =   &H00C00000&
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
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   123
         TabStop         =   0   'False
         Text            =   " "
         Top             =   8640
         Width           =   2055
      End
      Begin VB.TextBox tot500 
         BackColor       =   &H00C00000&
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
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   74
         TabStop         =   0   'False
         Text            =   " "
         Top             =   1800
         Width           =   2055
      End
      Begin VB.TextBox tot2 
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   73
         TabStop         =   0   'False
         Text            =   " "
         Top             =   2520
         Width           =   2055
      End
      Begin VB.TextBox tot5 
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   72
         TabStop         =   0   'False
         Text            =   " "
         Top             =   6120
         Width           =   2055
      End
      Begin VB.TextBox tot10 
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   71
         TabStop         =   0   'False
         Text            =   " "
         Top             =   5400
         Width           =   2055
      End
      Begin VB.TextBox tot20 
         BackColor       =   &H00C00000&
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
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   70
         TabStop         =   0   'False
         Text            =   " "
         Top             =   4680
         Width           =   2055
      End
      Begin VB.TextBox tot50 
         BackColor       =   &H00C00000&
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
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   69
         TabStop         =   0   'False
         Text            =   " "
         Top             =   3960
         Width           =   2055
      End
      Begin VB.TextBox tot100 
         BackColor       =   &H00C00000&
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
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   68
         TabStop         =   0   'False
         Text            =   " "
         Top             =   3240
         Width           =   2055
      End
      Begin VB.TextBox tot1000 
         BackColor       =   &H00C00000&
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
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   67
         TabStop         =   0   'False
         Text            =   " "
         Top             =   1080
         Width           =   2055
      End
      Begin VB.TextBox tot1 
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   66
         TabStop         =   0   'False
         Text            =   " "
         Top             =   6840
         Width           =   2055
      End
      Begin VB.TextBox tot50p 
         BackColor       =   &H00C00000&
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
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   65
         TabStop         =   0   'False
         Text            =   " "
         Top             =   360
         Width           =   2055
      End
      Begin VB.TextBox tot25p 
         BackColor       =   &H00C00000&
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
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   64
         TabStop         =   0   'False
         Text            =   " "
         Top             =   7800
         Width           =   2055
      End
      Begin VB.TextBox txt25p 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   63
         TabStop         =   0   'False
         Text            =   "1"
         Top             =   7800
         Width           =   1215
      End
      Begin VB.TextBox txt50p 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   62
         TabStop         =   0   'False
         Text            =   "2000"
         Top             =   360
         Width           =   1215
      End
      Begin VB.TextBox txt1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   61
         TabStop         =   0   'False
         Text            =   "1"
         Top             =   6840
         Width           =   1215
      End
      Begin VB.TextBox txt1000 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   60
         TabStop         =   0   'False
         Text            =   "1000"
         Top             =   1080
         Width           =   1215
      End
      Begin VB.TextBox txt100 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   59
         TabStop         =   0   'False
         Text            =   "100"
         Top             =   3240
         Width           =   1215
      End
      Begin VB.TextBox txt50 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   58
         TabStop         =   0   'False
         Text            =   "50"
         Top             =   3960
         Width           =   1215
      End
      Begin VB.TextBox txt20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   57
         TabStop         =   0   'False
         Text            =   "20"
         Top             =   4680
         Width           =   1215
      End
      Begin VB.TextBox txt10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   56
         TabStop         =   0   'False
         Text            =   "10"
         Top             =   5400
         Width           =   1215
      End
      Begin VB.TextBox txt5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   55
         TabStop         =   0   'False
         Text            =   "5"
         Top             =   6120
         Width           =   1215
      End
      Begin VB.TextBox txt2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   54
         TabStop         =   0   'False
         Text            =   "200"
         Top             =   2520
         Width           =   1215
      End
      Begin VB.TextBox txt500 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C00000&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   53
         TabStop         =   0   'False
         Text            =   "500"
         Top             =   1800
         Width           =   1215
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00000080&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         ForeColor       =   &H00C00000&
         Height          =   9255
         Left            =   8400
         TabIndex        =   31
         Top             =   240
         Width           =   3495
         Begin VB.TextBox t25p 
            BackColor       =   &H00000080&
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
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   131
            TabStop         =   0   'False
            Text            =   " "
            Top             =   7560
            Width           =   855
         End
         Begin VB.TextBox ballock 
            BackColor       =   &H00000080&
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
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   129
            TabStop         =   0   'False
            Text            =   " "
            Top             =   8400
            Width           =   1935
         End
         Begin VB.TextBox t1000 
            BackColor       =   &H00000080&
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
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   128
            TabStop         =   0   'False
            Text            =   " "
            Top             =   840
            Width           =   855
         End
         Begin VB.TextBox t50p 
            BackColor       =   &H00000080&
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
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   52
            TabStop         =   0   'False
            Text            =   " "
            Top             =   120
            Width           =   855
         End
         Begin VB.TextBox t1 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   51
            TabStop         =   0   'False
            Text            =   " "
            Top             =   6600
            Width           =   855
         End
         Begin VB.TextBox tlock 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   50
            TabStop         =   0   'False
            Text            =   " "
            Top             =   8400
            Width           =   855
         End
         Begin VB.TextBox t100 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   49
            TabStop         =   0   'False
            Text            =   " "
            Top             =   3000
            Width           =   855
         End
         Begin VB.TextBox t50 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   48
            TabStop         =   0   'False
            Text            =   " "
            Top             =   3720
            Width           =   855
         End
         Begin VB.TextBox t20 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   47
            TabStop         =   0   'False
            Text            =   " "
            Top             =   4440
            Width           =   855
         End
         Begin VB.TextBox t10 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   46
            TabStop         =   0   'False
            Text            =   " "
            Top             =   5160
            Width           =   855
         End
         Begin VB.TextBox t5 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   45
            TabStop         =   0   'False
            Text            =   " "
            Top             =   5880
            Width           =   855
         End
         Begin VB.TextBox t2 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   44
            TabStop         =   0   'False
            Text            =   " "
            Top             =   2280
            Width           =   855
         End
         Begin VB.TextBox t500 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   43
            TabStop         =   0   'False
            Text            =   " "
            Top             =   1560
            Width           =   855
         End
         Begin VB.TextBox bal500 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   42
            TabStop         =   0   'False
            Text            =   " "
            Top             =   1560
            Width           =   1935
         End
         Begin VB.TextBox bal2 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   41
            TabStop         =   0   'False
            Text            =   " "
            Top             =   2280
            Width           =   1935
         End
         Begin VB.TextBox bal5 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   40
            TabStop         =   0   'False
            Text            =   " "
            Top             =   5880
            Width           =   1935
         End
         Begin VB.TextBox bal10 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   39
            TabStop         =   0   'False
            Text            =   " "
            Top             =   5160
            Width           =   1935
         End
         Begin VB.TextBox bal20 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   38
            TabStop         =   0   'False
            Text            =   " "
            Top             =   4440
            Width           =   1935
         End
         Begin VB.TextBox bal50 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   37
            TabStop         =   0   'False
            Text            =   " "
            Top             =   3720
            Width           =   1935
         End
         Begin VB.TextBox bal100 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   36
            TabStop         =   0   'False
            Text            =   " "
            Top             =   3000
            Width           =   1935
         End
         Begin VB.TextBox bal1000 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   35
            TabStop         =   0   'False
            Text            =   " "
            Top             =   840
            Width           =   1935
         End
         Begin VB.TextBox bal1 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   34
            TabStop         =   0   'False
            Text            =   " "
            Top             =   6600
            Width           =   1935
         End
         Begin VB.TextBox bal50p 
            BackColor       =   &H00000080&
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
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   33
            TabStop         =   0   'False
            Text            =   " "
            Top             =   120
            Width           =   1935
         End
         Begin VB.TextBox bal25p 
            BackColor       =   &H00000080&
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
               Name            =   "Palatino Linotype"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   495
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   32
            TabStop         =   0   'False
            Text            =   " "
            Top             =   7560
            Width           =   1935
         End
      End
      Begin MSMask.MaskEdBox msk1000 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   """$""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   2
         EndProperty
         Height          =   540
         Left            =   2760
         TabIndex        =   1
         Top             =   1080
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk50p 
         Height          =   540
         Left            =   2760
         TabIndex        =   0
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk1 
         Height          =   540
         Left            =   2760
         TabIndex        =   9
         Top             =   6840
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&#########"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk2 
         Height          =   540
         Left            =   2760
         TabIndex        =   3
         Top             =   2520
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk5 
         Height          =   540
         Left            =   2760
         TabIndex        =   8
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk10 
         Height          =   540
         Left            =   2760
         TabIndex        =   7
         Top             =   5400
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk20 
         Height          =   540
         Left            =   2760
         TabIndex        =   6
         Top             =   4680
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk50 
         Height          =   540
         Left            =   2760
         TabIndex        =   5
         Top             =   3960
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk100 
         Height          =   540
         Left            =   2760
         TabIndex        =   4
         Top             =   3240
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk500 
         Height          =   540
         Left            =   2760
         TabIndex        =   2
         Top             =   1800
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk25p 
         Height          =   540
         Left            =   2760
         TabIndex        =   10
         Top             =   7800
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&#########"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msklock 
         Height          =   540
         Left            =   2760
         TabIndex        =   11
         Top             =   8640
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   953
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   12582912
         ForeColor       =   16777215
         PromptInclude   =   0   'False
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&#########"
         PromptChar      =   "_"
      End
      Begin VB.Label L12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Locker"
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
         Height          =   300
         Left            =   0
         TabIndex        =   127
         Top             =   8640
         Width           =   825
      End
      Begin VB.Label LL12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   126
         Top             =   8640
         Width           =   135
      End
      Begin VB.Label E12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   125
         Top             =   8640
         Width           =   195
      End
      Begin VB.Label E11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   116
         Top             =   7800
         Width           =   195
      End
      Begin VB.Label E2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   115
         Top             =   1800
         Width           =   195
      End
      Begin VB.Label E3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   112
         Top             =   3240
         Width           =   195
      End
      Begin VB.Label E4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   111
         Top             =   3960
         Width           =   195
      End
      Begin VB.Label E5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   110
         Top             =   4680
         Width           =   195
      End
      Begin VB.Label E6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   109
         Top             =   5400
         Width           =   195
      End
      Begin VB.Label E7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   108
         Top             =   6120
         Width           =   195
      End
      Begin VB.Label E8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   107
         Top             =   2520
         Width           =   195
      End
      Begin VB.Label E9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   106
         Top             =   6840
         Width           =   195
      End
      Begin VB.Label E10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   420
         Left            =   5040
         TabIndex        =   105
         Top             =   360
         Width           =   195
      End
      Begin VB.Label E1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   5040
         TabIndex        =   104
         Top             =   1080
         Width           =   195
      End
      Begin VB.Label LL11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   103
         Top             =   7800
         Width           =   135
      End
      Begin VB.Label LL6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   102
         Top             =   5400
         Width           =   135
      End
      Begin VB.Label LL7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   101
         Top             =   6120
         Width           =   135
      End
      Begin VB.Label LL8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   100
         Top             =   2520
         Width           =   135
      End
      Begin VB.Label LL9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   99
         Top             =   6840
         Width           =   135
      End
      Begin VB.Label LL10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   420
         Left            =   2400
         TabIndex        =   98
         Top             =   360
         Width           =   135
      End
      Begin VB.Label LL2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   97
         Top             =   1800
         Width           =   135
      End
      Begin VB.Label LL3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   96
         Top             =   3240
         Width           =   135
      End
      Begin VB.Label LL4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   95
         Top             =   3960
         Width           =   135
      End
      Begin VB.Label LL5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   94
         Top             =   4680
         Width           =   135
      End
      Begin VB.Label LL1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2400
         TabIndex        =   93
         Top             =   1080
         Width           =   135
      End
      Begin VB.Label L10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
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
         Left            =   240
         TabIndex        =   92
         Top             =   360
         Width           =   435
      End
      Begin VB.Label L11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Alt."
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
         Left            =   240
         TabIndex        =   91
         Top             =   7800
         Width           =   525
      End
      Begin VB.Label L2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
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
         Left            =   240
         TabIndex        =   90
         Top             =   1800
         Width           =   435
      End
      Begin VB.Label L3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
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
         Left            =   240
         TabIndex        =   89
         Top             =   3240
         Width           =   435
      End
      Begin VB.Label L4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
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
         Left            =   240
         TabIndex        =   88
         Top             =   3960
         Width           =   435
      End
      Begin VB.Label L5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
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
         Left            =   240
         TabIndex        =   87
         Top             =   4680
         Width           =   435
      End
      Begin VB.Label L6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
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
         Left            =   240
         TabIndex        =   86
         Top             =   5280
         Width           =   435
      End
      Begin VB.Label L7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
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
         Left            =   240
         TabIndex        =   85
         Top             =   6120
         Width           =   435
      End
      Begin VB.Label L8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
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
         Left            =   240
         TabIndex        =   84
         Top             =   2520
         Width           =   435
      End
      Begin VB.Label L9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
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
         Left            =   240
         TabIndex        =   83
         Top             =   6840
         Width           =   435
      End
      Begin VB.Label L1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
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
         Left            =   240
         TabIndex        =   82
         Top             =   1080
         Width           =   435
      End
   End
   Begin VB.TextBox txtpr 
      Height          =   615
      Left            =   480
      TabIndex        =   29
      Text            =   " "
      Top             =   1920
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtcoinalter 
      Height          =   375
      Left            =   2640
      TabIndex        =   28
      Text            =   " "
      Top             =   1320
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.TextBox txtexchange 
      Height          =   615
      Left            =   2280
      TabIndex        =   27
      Text            =   "0"
      Top             =   2640
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtdate 
      Height          =   495
      Left            =   360
      TabIndex        =   26
      Text            =   " "
      Top             =   3000
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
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
         Name            =   "Palatino Linotype"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   735
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   24
      TabStop         =   0   'False
      Text            =   " "
      Top             =   10200
      Width           =   2655
   End
   Begin VB.TextBox txtmainamtrec 
      Height          =   615
      Left            =   9840
      TabIndex        =   23
      Text            =   "0 "
      Top             =   960
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtmainamtpay 
      Height          =   615
      Left            =   9720
      TabIndex        =   22
      Text            =   "0"
      Top             =   1080
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtname 
      Height          =   375
      Left            =   9840
      TabIndex        =   21
      Text            =   " "
      Top             =   2760
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.TextBox txtmainamt 
      Height          =   495
      Left            =   9840
      TabIndex        =   20
      Text            =   "0 "
      Top             =   2160
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox baltot 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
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
         Name            =   "Palatino Linotype"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   735
      Left            =   8640
      Locked          =   -1  'True
      TabIndex        =   18
      TabStop         =   0   'False
      Text            =   " "
      Top             =   10080
      Width           =   3495
   End
   Begin VB.TextBox tottot 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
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
         Name            =   "Palatino Linotype"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   735
      Left            =   5160
      Locked          =   -1  'True
      TabIndex        =   15
      TabStop         =   0   'False
      Text            =   " "
      Top             =   10080
      Width           =   3015
   End
   Begin VB.TextBox txtlocker 
      Height          =   375
      Left            =   720
      Locked          =   -1  'True
      TabIndex        =   130
      Text            =   " "
      Top             =   840
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Label RP 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      Height          =   300
      Left            =   9600
      TabIndex        =   120
      Top             =   360
      Width           =   90
   End
   Begin VB.Label lab 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Act Amt :"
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
      Index           =   39
      Left            =   240
      TabIndex        =   25
      Top             =   10320
      Width           =   1125
   End
   Begin VB.Label lab 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      Index           =   38
      Left            =   6840
      TabIndex        =   19
      Top             =   10680
      Width           =   90
   End
   Begin VB.Label lab 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "BALANCE (Rs)"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   480
      Index           =   37
      Left            =   9000
      TabIndex        =   17
      Top             =   0
      Width           =   2565
   End
   Begin VB.Label lab 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total :"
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
      Index           =   36
      Left            =   4320
      TabIndex        =   16
      Top             =   10320
      Width           =   765
   End
   Begin VB.Label lab 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total (Rs.)"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   480
      Index           =   24
      Left            =   5880
      TabIndex        =   14
      Top             =   0
      Width           =   1680
   End
   Begin VB.Label lab 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Number"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   480
      Index           =   23
      Left            =   3120
      TabIndex        =   13
      Top             =   0
      Width           =   1365
   End
   Begin VB.Label lab 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Rupees"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   480
      Index           =   22
      Left            =   1200
      TabIndex        =   12
      Top             =   0
      Width           =   1215
   End
End
Attribute VB_Name = "formcoin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mainamt As Currency

Private Sub Command1_Click()
'On Error GoTo err

Dim RR1 As rdoResultset, CSTS
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim rr7 As rdoResultset
Dim rr8 As rdoResultset
Dim rr9 As rdoResultset
Dim rr10 As rdoResultset
Dim rr11 As rdoResultset
If RP.Caption = "Payment" Or RP.Caption = "Receipt" Then Set RR1 = RCC.OpenResultset("INSERT INTO COINDET VALUES((SELECT MAX(SLNO)+1 FROM COINDET),'RF','" & Trim(txttype.Text) & "'," & Val(txtacno.Text) & ",'" & SYSNAM & "','" & Trim(fmlogin.txtUser.Text) & "','" & Format(Now, "DD-MMM-YYYY") & "','" & Format(Now, "HH:MM:SS") & "','" & Trim(RP.Caption) & "',0," & Val(msk1000.Text) & "," & Val(msk500.Text) & "," & Val(msk100.Text) & "," & Val(msk50.Text) & "," & Val(msk20.Text) & "," & Val(msk10.Text) & "," & Val(msk5.Text) & "," & Val(msk2.Text) & "," & Val(msk1.Text) & "," & Val(msk50p.Text) & "," & Val(msklock.Text) & "," & Val(msk25p.Text) & "," & Val(Text1.Text) & ")")

If formcoin.RP.Caption = "Payment" Then
'If Val(tottot.Text) = Val(txtmainamt.Text) Then
'If TXTNAME.Text = "frmbank" Or TXTNAME.Text = "purchase" Or TXTNAME.Text = "payment" Or TXTNAME.Text = "frmsai" Or TXTNAME.Text = "FRMEXTRA" Or TXTNAME.Text = "duetonew" Or TXTNAME.Text = "LOCKER-PAY" Then
t1000.Text = Val(t1000.Text) - Val(msk1000.Text)
t500.Text = Val(t500.Text) - Val(msk500.Text)
t100.Text = Val(t100.Text) - Val(msk100.Text)
t50.Text = Val(t50.Text) - Val(msk50.Text)
t20.Text = Val(t20.Text) - Val(msk20.Text)
t10.Text = Val(t10.Text) - Val(msk10.Text)
t5.Text = Val(t5.Text) - Val(msk5.Text)
t2.Text = Val(t2.Text) - Val(msk2.Text)
t1.Text = Val(t1.Text) - Val(msk1.Text)
t50p.Text = Val(t50p.Text) - Val(msk50p.Text)
t25p.Text = Val(t25p.Text) - Val(msk25p.Text)

Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk1000), 1) = "-", Abs(Val(msk1000)), -Val(msk1000)) & "  where SYSNAM='" & SYSNAM & "' AND slno=1")
Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk500), 1) = "-", Abs(Val(msk500)), -Val(msk500)) & "  where SYSNAM='" & SYSNAM & "' AND slno=2")
Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk100), 1) = "-", Abs(Val(msk100)), -Val(msk100)) & "  where SYSNAM='" & SYSNAM & "' AND slno=3")
Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk50), 1) = "-", Abs(Val(msk50)), -Val(msk50)) & "  where SYSNAM='" & SYSNAM & "' AND slno=4")
Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk20), 1) = "-", Abs(Val(msk20)), -Val(msk20)) & "  where SYSNAM='" & SYSNAM & "' AND slno=5")
Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk10), 1) = "-", Abs(Val(msk10)), -Val(msk10)) & "  where SYSNAM='" & SYSNAM & "' AND slno=6")
Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk5), 1) = "-", Abs(Val(msk5)), -Val(msk5)) & "  where SYSNAM='" & SYSNAM & "' AND slno=7")
Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk2), 1) = "-", Abs(Val(msk2)), -Val(msk2)) & "  where SYSNAM='" & SYSNAM & "' AND slno=8")
Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk1), 1) = "-", Abs(Val(msk1)), -Val(msk1)) & "  where SYSNAM='" & SYSNAM & "' AND slno=9")
Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk50p), 1) = "-", Abs(Val(msk50p)), -Val(msk50p)) & "  where SYSNAM='" & SYSNAM & "' AND slno=10")
Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',num=num+" & IIf(Left(Val(msk25p), 1) = "-", Abs(Val(msk25p)), -Val(msk25p)) & "  where SYSNAM='" & SYSNAM & "' AND slno=11")
'
'Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot1000.Text) & ", num=num -" & Val(msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=1")
'Set RR2 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot500.Text) & ", num=num -" & Val(msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=2")
'Set RR3 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot100.Text) & ", num=num -" & Val(msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=3")
'Set RR4 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot50.Text) & ", num=num -" & Val(msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=4")
'Set RR5 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot20.Text) & ", num=num -" & Val(msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=5")
'Set RR6 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot10.Text) & ", num=num -" & Val(msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=6")
'Set RR7 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot5.Text) & ", num=num -" & Val(msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=7")
'Set rr8 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot2.Text) & ", num=num -" & Val(msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=8")
'Set rr9 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot1.Text) & ", num=num -" & Val(msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=9")
'Set rr10 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot50p.Text) & ", num=num -" & Val(msk50p.Text) & ", net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=10")
'Set rr11 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot25p.Text) & ", num=num -" & Val(msk25p.Text) & ", net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=11")
    
        If txttype.Text = "TRNSFR" And Val(txtacno.Text) = 0 Then
        Set RR1 = RCC.OpenResultset("INSERT INTO COINDET VALUES((SELECT MAX(SLNO)+1 FROM COINDET),'RF','TRNSFR'," & Val(txtacno.Text) & ",'" & TCSYSNAM & "','" & Trim(fmlogin.txtUser.Text) & "','" & Format(Now, "DD-MMM-YYYY") & "','" & Format(Now, "HH:MM:SS") & "','Receipt',0," & Val(msk1000.Text) & "," & Val(msk500.Text) & "," & Val(msk100.Text) & "," & Val(msk50.Text) & "," & Val(msk20.Text) & "," & Val(msk10.Text) & "," & Val(msk5.Text) & "," & Val(msk2.Text) & "," & Val(msk1.Text) & "," & Val(msk50p.Text) & "," & Val(msklock.Text) & "," & Val(msk25p.Text) & "," & Val(Text1.Text) & ")")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk1000.Text) & " where slno=1 AND SYSNAM='" & TCSYSNAM & "'")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk500.Text) & " where slno=2 AND SYSNAM='" & TCSYSNAM & "'")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk100.Text) & " where slno=3 AND SYSNAM='" & TCSYSNAM & "'")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk50.Text) & " where slno=4 AND SYSNAM='" & TCSYSNAM & "'")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk20.Text) & " where slno=5 AND SYSNAM='" & TCSYSNAM & "'")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk10.Text) & " where slno=6 AND SYSNAM='" & TCSYSNAM & "'")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk5.Text) & " where slno=7 AND SYSNAM='" & TCSYSNAM & "'")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk2.Text) & " where slno=8 AND SYSNAM='" & TCSYSNAM & "'")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk1.Text) & " where slno=9 AND SYSNAM='" & TCSYSNAM & "'")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk50p.Text) & " where slno=10 AND SYSNAM='" & TCSYSNAM & "'")
        Set RR1 = RCC.OpenResultset("update coin SET num=num +" & Val(msk25p.Text) & " where slno=11 AND SYSNAM='" & TCSYSNAM & "'")
        
        VOUACNO = 0
        VOUAMOUNT = Val(Text1.Text)
        VOUNAME = "TRANSFER"
        VOUTYPE = "TRANSFER"
        VOUDATE = NWDT
        VOUADDR = ""

        CSTS = ""
        If Val(msk50p.Text) > 0 Then CSTS = CSTS & " 2000X" & Val(msk50p.Text) & ". "
        If Val(msk1000.Text) > 0 Then CSTS = CSTS & " 1000X" & Val(msk1000.Text) & ". "
        If Val(msk500.Text) > 0 Then CSTS = CSTS & " 500X" & Val(msk500.Text) & ". "
        If Val(msk100.Text) > 0 Then CSTS = CSTS & " 100X" & Val(msk100.Text) & ". "
        If Val(msk50.Text) > 0 Then CSTS = CSTS & " 50X" & Val(msk50.Text) & ". "
        If Val(msk20.Text) > 0 Then CSTS = CSTS & " 20X" & Val(msk20.Text) & ". "
        If Val(msk10.Text) > 0 Then CSTS = CSTS & " 10X" & Val(msk10.Text) & ". "
        If Val(msk5.Text) > 0 Then CSTS = CSTS & " 5X" & Val(msk5.Text) & ". "
        If Val(msk2.Text) > 0 Then CSTS = CSTS & " 200X" & Val(msk2.Text) & ". "
        If Val(msk1.Text) > 0 Then CSTS = CSTS & " 1X" & Val(msk1.Text) & ". "
        If Val(msk25p.Text) > 0 Then CSTS = CSTS & " ALTX" & Val(msk25p.Text) & ". "

        VOUPAR = CSTS
        Call VOUBILL.PRN

        End If




'Unload Me
Call CLEAR
'MsgBox "ok"
'End If
End If


If formcoin.RP.Caption = "Receipt" Then
'If TXTNAME.Text = "LOCKER-REC" Or TXTNAME.Text = "receipt" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "oldtyresale" Or TXTNAME.Text = "frmsai" Or TXTNAME.Text = "duebynew" Or TXTNAME.Text = "frmchange" Or TXTNAME.Text = "duetonew" Then
bal1000.Text = Val(bal1000.Text) + Val(tot1000.Text)
bal500.Text = Val(bal500.Text) + Val(tot500.Text)
bal100.Text = Val(bal100.Text) + Val(tot100.Text)
bal50.Text = Val(bal50.Text) + Val(tot50.Text)
bal10.Text = Val(bal10.Text) + Val(tot10.Text)
bal20.Text = Val(bal20.Text) + Val(tot20.Text)
bal5.Text = Val(bal5.Text) + Val(tot5.Text)
bal2.Text = Val(bal2.Text) + Val(tot2.Text)
bal1.Text = Val(bal1.Text) + Val(tot1.Text)
bal50p.Text = Val(bal50p.Text) + Val(tot50p.Text)
bal25p.Text = Val(bal25p.Text) + Val(tot25p.Text)


t1000.Text = Val(t1000.Text) + Val(msk1000.Text)
t500.Text = Val(t500.Text) + Val(msk500.Text)
t100.Text = Val(t100.Text) + Val(msk100.Text)
t50.Text = Val(t50.Text) + Val(msk50.Text)
t20.Text = Val(t20.Text) + Val(msk20.Text)
t10.Text = Val(t10.Text) + Val(msk10.Text)
t5.Text = Val(t5.Text) + Val(msk5.Text)
t2.Text = Val(t2.Text) + Val(msk2.Text)
t1.Text = Val(t1.Text) + Val(msk1.Text)
t50p.Text = Val(t50p.Text) + Val(msk50p.Text)
t25p.Text = Val(t25p.Text) + Val(msk25p.Text)

Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & (msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=1")
Set RR2 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & (msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=2")
Set RR3 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ", num=num +" & (msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=3")
Set RR4 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & (msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=4")
Set RR5 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & (msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=5")
Set RR6 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & (msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=6")
Set rr7 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & (msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=7")
Set rr8 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & (msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=8")
Set rr9 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & (msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=9")
Set rr10 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & (msk50p.Text) & ", net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=10")
Set rr11 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & (msk25p.Text) & ", net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=11")

Call CLEAR
End If



''''''
''''''
''''''If Val(tottot.Text) = Val(txtmainamtpay.Text) Then
''''''If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
''''''bal1000.Text = Val(bal1000.Text) - Val(tot1000.Text)
''''''bal500.Text = Val(bal500.Text) - Val(tot500.Text)
''''''bal100.Text = Val(bal100.Text) - Val(tot100.Text)
''''''bal50.Text = Val(bal50.Text) - Val(tot50.Text)
''''''bal10.Text = Val(bal10.Text) - Val(tot10.Text)
''''''bal20.Text = Val(bal20.Text) - Val(tot20.Text)
''''''bal5.Text = Val(bal5.Text) - Val(tot5.Text)
''''''bal2.Text = Val(bal2.Text) - Val(tot2.Text)
''''''bal1.Text = Val(bal1.Text) - Val(tot1.Text)
''''''bal50p.Text = Val(bal50p.Text) - Val(tot50p.Text)
''''''bal25p.Text = Val(bal25p.Text) - Val(tot25p.Text)
''''''
''''''
''''''t1000.Text = Val(t1000.Text) - Val(msk1000.Text)
''''''t500.Text = Val(t500.Text) - Val(msk500.Text)
''''''t100.Text = Val(t100.Text) - Val(msk100.Text)
''''''t50.Text = Val(t50.Text) - Val(msk50.Text)
''''''t20.Text = Val(t20.Text) - Val(msk20.Text)
''''''t10.Text = Val(t10.Text) - Val(msk10.Text)
''''''t5.Text = Val(t5.Text) - Val(msk5.Text)
''''''t2.Text = Val(t2.Text) - Val(msk2.Text)
''''''t1.Text = Val(t1.Text) - Val(msk1.Text)
''''''t50p.Text = Val(t50p.Text) - Val(msk50p.Text)
''''''t25p.Text = Val(t25p.Text) - Val(msk25p.Text)
''''''
''''''Set rr1 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot1000.Text) & ", num=num -" & Val(msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=1")
''''''Set rr2 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot500.Text) & ", num=num -" & Val(msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=2")
''''''Set RR3 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot100.Text) & ", num=num -" & Val(msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=3")
''''''Set rr4 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot50.Text) & ", num=num -" & Val(msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=4")
''''''Set rr5 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot20.Text) & ", num=num -" & Val(msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=5")
''''''Set rr6 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot10.Text) & ", num=num -" & Val(msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=6")
''''''Set rr7 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot5.Text) & ", num=num -" & Val(msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=7")
''''''Set rr8 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot2.Text) & ", num=num -" & Val(msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=8")
''''''Set rr9 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot1.Text) & ", num=num -" & Val(msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=9")
''''''Set rr10 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot50p.Text) & ",num=num -" & Val(msk50p.Text)) & ", net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=10")
''''''Set rr11 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot25p.Text) & ", num=num -" & Val(msk25p.Text)) & ", net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=11")
'''''''Unload Me
''''''Call Clear
'''''''MsgBox "Ok"
''''''End If
''''''End If
''''''
''''''If Val(tottot.Text) = Val(txtmainamtrec.Text) Then
''''''If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
''''''bal1000.Text = Val(bal1000.Text) + Val(tot1000.Text)
''''''bal500.Text = Val(bal500.Text) + Val(tot500.Text)
''''''bal100.Text = Val(bal100.Text) + Val(tot100.Text)
''''''bal50.Text = Val(bal50.Text) + Val(tot50.Text)
''''''bal10.Text = Val(bal10.Text) + Val(tot10.Text)
''''''bal20.Text = Val(bal20.Text) + Val(tot20.Text)
''''''bal5.Text = Val(bal5.Text) + Val(tot5.Text)
''''''bal2.Text = Val(bal2.Text) + Val(tot2.Text)
''''''bal1.Text = Val(bal1.Text) + Val(tot1.Text)
''''''bal50p.Text = Val(bal50p.Text) + Val(tot50p.Text)
''''''bal25p.Text = Val(bal25p.Text) + Val(tot25p.Text)
''''''
''''''
''''''t1000.Text = Val(t1000.Text) + Val(msk1000.Text)
''''''t500.Text = Val(t500.Text) + Val(msk500.Text)
''''''t100.Text = Val(t100.Text) + Val(msk100.Text)
''''''t50.Text = Val(t50.Text) + Val(msk50.Text)
''''''t20.Text = Val(t20.Text) + Val(msk20.Text)
''''''t10.Text = Val(t10.Text) + Val(msk10.Text)
''''''t5.Text = Val(t5.Text) + Val(msk5.Text)
''''''t2.Text = Val(t2.Text) + Val(msk2.Text)
''''''t1.Text = Val(t1.Text) + Val(msk1.Text)
''''''t50p.Text = Val(t50p.Text) + Val(msk50p.Text)
''''''t25p.Text = Val(t25p.Text) + Val(msk25p.Text)
''''''
''''''Set rr1 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & (msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=1")
''''''Set rr2 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & (msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=2")
''''''Set RR3 = rcc.openResultset("update coin set  dat='" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ",num=num +" & msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=3")
''''''Set rr4 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & (msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=4")
''''''Set rr5 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & (msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=5")
''''''Set rr6 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & (msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=6")
''''''Set rr7 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & (msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=7")
''''''Set rr8 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & (msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=8")
''''''Set rr9 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & (msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=9")
''''''Set rr10 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & (msk50p.Text) & ", net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=10")
''''''Set rr11 = rcc.openResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & (msk25p.Text) & ", net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where SYSNAM='"& SYSNAM &"' AND slno=11")
'''''''Unload Me
'''''''MsgBox "Ok"
''''''Call Clear
''''''
'''''''Else
'''''''MsgBox "wrong entry !!"
'''''''msk1000.SetFocus
'''''''tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)
'''''''baltot.Text = Val(bal1000.Text) + Val(bal500.Text) + Val(bal100.Text) + Val(bal50.Text) + Val(bal20.Text) + Val(bal10.Text) + Val(bal5.Text) + Val(bal2.Text) + Val(bal1.Text) + Val(bal50p.Text) + Val(bal25p.Text)
''''''
''''''End If
''''''End If

If Val(txtexchange.Text) > 0 Then
Call coinexc

End If
If Val(txtlocker.Text) > 0 Then
Call coinlocker

End If
If Val(txtcoinalter.Text) > 0 Or Val(txtcoinalter.Text) < 0 Then
Call coinalt
End If


'Command2.Enabled = True
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)
baltot.Text = Val(bal1000.Text) + Val(bal500.Text) + Val(bal100.Text) + Val(bal50.Text) + Val(bal20.Text) + Val(bal10.Text) + Val(bal5.Text) + Val(bal2.Text) + Val(bal1.Text) + Val(bal50p.Text) + Val(bal25p.Text)

msk1000.ForeColor = &HFFFFFF
msk500.ForeColor = &HFFFFFF
msk100.ForeColor = &HFFFFFF
msk50.ForeColor = &HFFFFFF
msk20.ForeColor = &HFFFFFF
msk10.ForeColor = &HFFFFFF
msk5.ForeColor = &HFFFFFF
msk2.ForeColor = &HFFFFFF
msk1.ForeColor = &HFFFFFF
msk50p.ForeColor = &HFFFFFF
msk25p.ForeColor = &HFFFFFF
msklock.ForeColor = &HFFFFFF

tot1000.ForeColor = &HFFFFFF
tot500.ForeColor = &HFFFFFF
tot100.ForeColor = &HFFFFFF
tot50.ForeColor = &HFFFFFF
tot20.ForeColor = &HFFFFFF
tot10.ForeColor = &HFFFFFF
tot5.ForeColor = &HFFFFFF
tot2.ForeColor = &HFFFFFF
tot1.ForeColor = &HFFFFFF
tot50p.ForeColor = &HFFFFFF
tot25p.ForeColor = &HFFFFFF
totlock.ForeColor = &HFFFFFF

LL1.ForeColor = &HFFFFFF
LL2.ForeColor = &HFFFFFF
LL3.ForeColor = &HFFFFFF
LL4.ForeColor = &HFFFFFF
LL5.ForeColor = &HFFFFFF
LL6.ForeColor = &HFFFFFF
LL7.ForeColor = &HFFFFFF
LL8.ForeColor = &HFFFFFF
LL9.ForeColor = &HFFFFFF
LL10.ForeColor = &HFFFFFF
LL11.ForeColor = &HFFFFFF
LL12.ForeColor = &HFFFFFF

E1.ForeColor = &HFFFFFF
E2.ForeColor = &HFFFFFF
E3.ForeColor = &HFFFFFF
E4.ForeColor = &HFFFFFF
E5.ForeColor = &HFFFFFF
E6.ForeColor = &HFFFFFF
E7.ForeColor = &HFFFFFF
E8.ForeColor = &HFFFFFF
E9.ForeColor = &HFFFFFF
E10.ForeColor = &HFFFFFF
E11.ForeColor = &HFFFFFF
E12.ForeColor = &HFFFFFF

Command1.Enabled = False
Command2.Enabled = True
Command2.SetFocus
        SYSNAM = "PAYSYS"
        If fmlogin.txtUser = "AN" Then SYSNAM = "RECSYS"

Exit Sub
err:
MsgBox err.Description, vbOKCancel
Command1.Enabled = False
Command2.SetFocus
        SYSNAM = "PAYSYS"
        If fmlogin.txtUser = "AN" Then SYSNAM = "RECSYS"


End Sub
Private Sub coinalt()

Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim rr7 As rdoResultset
Dim rr8 As rdoResultset
Dim rr9 As rdoResultset
Dim RR12 As rdoResultset

Dim rr10 As rdoResultset
Dim rr11 As rdoResultset
If txtpr.Text = "Rec" And Val(tottot.Text) > 0 And Val(tottot.Text) = Val(Text1.Text) Then
bal1000.Text = Val(bal1000.Text) + Val(tot1000.Text)
bal500.Text = Val(bal500.Text) + Val(tot500.Text)
bal100.Text = Val(bal100.Text) + Val(tot100.Text)
bal50.Text = Val(bal50.Text) + Val(tot50.Text)
bal10.Text = Val(bal10.Text) + Val(tot10.Text)
bal20.Text = Val(bal20.Text) + Val(tot20.Text)
bal5.Text = Val(bal5.Text) + Val(tot5.Text)
bal2.Text = Val(bal2.Text) + Val(tot2.Text)
bal1.Text = Val(bal1.Text) + Val(tot1.Text)
bal50p.Text = Val(bal50p.Text) + Val(tot50p.Text)
bal25p.Text = Val(bal25p.Text) + Val(tot25p.Text)


t1000.Text = Val(t1000.Text) + Val(msk1000.Text)
t500.Text = Val(t500.Text) + Val(msk500.Text)
t100.Text = Val(t100.Text) + Val(msk100.Text)
t50.Text = Val(t50.Text) + Val(msk50.Text)
t20.Text = Val(t20.Text) + Val(msk20.Text)
t10.Text = Val(t10.Text) + Val(msk10.Text)
t5.Text = Val(t5.Text) + Val(msk5.Text)
t2.Text = Val(t2.Text) + Val(msk2.Text)
t1.Text = Val(t1.Text) + Val(msk1.Text)
t50p.Text = Val(t50p.Text) + Val(msk50p.Text)
t25p.Text = Val(t25p.Text) + Val(msk25p.Text)

Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & (msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=1")
Set RR2 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & (msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=2")
Set RR3 = RCC.OpenResultset("update coin set  dat='" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ",num=num +" & (msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=3")
Set RR4 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & (msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=4")
Set RR5 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & (msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=5")
Set RR6 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & (msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=6")
Set rr7 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & (msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=7")
Set rr8 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & (msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=8")
Set rr9 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & (msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=9")
Set rr10 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & (msk50p.Text) & ", net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=10")
Set rr11 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & (msk25p.Text) & ", net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=11")
'Unload Me
'MsgBox "Ok"

Call CLEAR
ElseIf txtpr.Text = "Pay" And Val(tottot.Text) > 0 And Val(tottot.Text) = Val(Text1.Text) Then
bal1000.Text = Val(bal1000.Text) - Val(tot1000.Text)
bal500.Text = Val(bal500.Text) - Val(tot500.Text)
bal100.Text = Val(bal100.Text) - Val(tot100.Text)
bal50.Text = Val(bal50.Text) - Val(tot50.Text)
bal10.Text = Val(bal10.Text) - Val(tot10.Text)
bal20.Text = Val(bal20.Text) - Val(tot20.Text)
bal5.Text = Val(bal5.Text) - Val(tot5.Text)
bal2.Text = Val(bal2.Text) - Val(tot2.Text)
bal1.Text = Val(bal1.Text) - Val(tot1.Text)
bal50p.Text = Val(bal50p.Text) - Val(tot50p.Text)
bal25p.Text = Val(bal25p.Text) - Val(tot25p.Text)


t1000.Text = Val(t1000.Text) - Val(msk1000.Text)
t500.Text = Val(t500.Text) - Val(msk500.Text)
t100.Text = Val(t100.Text) - Val(msk100.Text)
t50.Text = Val(t50.Text) - Val(msk50.Text)
t20.Text = Val(t20.Text) - Val(msk20.Text)
t10.Text = Val(t10.Text) - Val(msk10.Text)
t5.Text = Val(t5.Text) - Val(msk5.Text)
t2.Text = Val(t2.Text) - Val(msk2.Text)
t1.Text = Val(t1.Text) - Val(msk1.Text)
t50p.Text = Val(t50p.Text) - Val(msk50p.Text)
t25p.Text = Val(t25p.Text) - Val(msk25p.Text)

Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot1000.Text) & ", num=num -" & Val(msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=1")
Set RR2 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot500.Text) & ", num=num -" & Val(msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=2")
Set RR3 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot100.Text) & ", num=num -" & Val(msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=3")
Set RR4 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot50.Text) & ", num=num -" & Val(msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=4")
Set RR5 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot20.Text) & ", num=num -" & Val(msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=5")
Set RR6 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot10.Text) & ", num=num -" & Val(msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=6")
Set rr7 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot5.Text) & ", num=num -" & Val(msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=7")
Set rr8 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot2.Text) & ", num=num -" & Val(msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=8")
Set rr9 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot1.Text) & ", num=num -" & Val(msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=9")
Set rr10 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot50p.Text) & ",num=num -" & Val(msk50p.Text) & ", net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=10")
Set rr11 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',pay=pay+" & Val(tot25p.Text) & ", num=num -" & Val(msk25p.Text) & ", net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=11")
'Unload Me

Call CLEAR
'MsgBox "Ok"

Else
MsgBox "Please check your amount !!", vbOKOnly
msk1000.SetFocus
End If

End Sub
Private Sub coinexc()

Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim rr7 As rdoResultset
Dim rr8 As rdoResultset
Dim rr9 As rdoResultset
Dim rr10 As rdoResultset
Dim rr11 As rdoResultset
If Val(tottot.Text) = 0 Then
bal1000.Text = Val(bal1000.Text) + Val(tot1000.Text)
bal500.Text = Val(bal500.Text) + Val(tot500.Text)
bal100.Text = Val(bal100.Text) + Val(tot100.Text)
bal50.Text = Val(bal50.Text) + Val(tot50.Text)
bal10.Text = Val(bal10.Text) + Val(tot10.Text)
bal20.Text = Val(bal20.Text) + Val(tot20.Text)
bal5.Text = Val(bal5.Text) + Val(tot5.Text)
bal2.Text = Val(bal2.Text) + Val(tot2.Text)
bal1.Text = Val(bal1.Text) + Val(tot1.Text)
bal50p.Text = Val(bal50p.Text) + Val(tot50p.Text)
bal25p.Text = Val(bal25p.Text) + Val(tot25p.Text)


t1000.Text = Val(t1000.Text) + Val(msk1000.Text)
t500.Text = Val(t500.Text) + Val(msk500.Text)
t100.Text = Val(t100.Text) + Val(msk100.Text)
t50.Text = Val(t50.Text) + Val(msk50.Text)
t20.Text = Val(t20.Text) + Val(msk20.Text)
t10.Text = Val(t10.Text) + Val(msk10.Text)
t5.Text = Val(t5.Text) + Val(msk5.Text)
t2.Text = Val(t2.Text) + Val(msk2.Text)
t1.Text = Val(t1.Text) + Val(msk1.Text)
t50p.Text = Val(t50p.Text) + Val(msk50p.Text)
t25p.Text = Val(t25p.Text) + Val(msk25p.Text)

Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & (msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=1")
Set RR2 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & (msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=2")
Set RR3 = RCC.OpenResultset("update coin set  dat='" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ",num=num +" & (msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=3")
Set RR4 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & (msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=4")
Set RR5 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & (msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=5")
Set RR6 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & (msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=6")
Set rr7 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & (msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=7")
Set rr8 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & (msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=8")
Set rr9 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & (msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=9")
Set rr10 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & (msk50p.Text) & ", net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=10")
Set rr11 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & (msk25p.Text) & ", net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=11")
'Unload Me
'MsgBox "Ok"
Call CLEAR
Else
MsgBox "Please check your amount !!", vbOKOnly
msk1000.SetFocus
End If

End Sub

Private Sub coinlocker()

Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim rr7 As rdoResultset
Dim rr8 As rdoResultset
Dim rr9 As rdoResultset
Dim rr10 As rdoResultset
Dim rr11 As rdoResultset
Dim RR12 As rdoResultset

If Val(tottot.Text) = 0 Then
bal1000.Text = Val(bal1000.Text) + Val(tot1000.Text)
bal500.Text = Val(bal500.Text) + Val(tot500.Text)
bal100.Text = Val(bal100.Text) + Val(tot100.Text)
bal50.Text = Val(bal50.Text) + Val(tot50.Text)
bal10.Text = Val(bal10.Text) + Val(tot10.Text)
bal20.Text = Val(bal20.Text) + Val(tot20.Text)
bal5.Text = Val(bal5.Text) + Val(tot5.Text)
bal2.Text = Val(bal2.Text) + Val(tot2.Text)
bal1.Text = Val(bal1.Text) + Val(tot1.Text)
bal50p.Text = Val(bal50p.Text) + Val(tot50p.Text)
bal25p.Text = Val(bal25p.Text) + Val(tot25p.Text)
ballock.Text = Val(ballock.Text) + Val(totlock.Text)


t1000.Text = Val(t1000.Text) + Val(msk1000.Text)
t500.Text = Val(t500.Text) + Val(msk500.Text)
t100.Text = Val(t100.Text) + Val(msk100.Text)
t50.Text = Val(t50.Text) + Val(msk50.Text)
t20.Text = Val(t20.Text) + Val(msk20.Text)
t10.Text = Val(t10.Text) + Val(msk10.Text)
t5.Text = Val(t5.Text) + Val(msk5.Text)
t2.Text = Val(t2.Text) + Val(msk2.Text)
t1.Text = Val(t1.Text) + Val(msk1.Text)
t50p.Text = Val(t50p.Text) + Val(msk50p.Text)
t25p.Text = Val(t25p.Text) + Val(msk25p.Text)
'tlock.Text = Val(tlock.Text) + Val(msklock.Text)


Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & (msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=1")
Set RR2 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & (msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=2")
Set RR3 = RCC.OpenResultset("update coin set  dat='" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ",num=num +" & (msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=3")
Set RR4 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & (msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=4")
Set RR5 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & (msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=5")
Set RR6 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & (msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=6")
Set rr7 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & (msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=7")
Set rr8 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & (msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=8")
Set rr9 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & (msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=9")
Set rr10 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & (msk50p.Text) & ", net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=10")
Set rr11 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & (msk25p.Text) & ", net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=11")
Set RR12 = RCC.OpenResultset("update coin set locker=locker+" & Val(msklock.Text) & " where SYSNAM='" & SYSNAM & "'")


'Unload Me
'MsgBox "Ok"
Call CLEAR
Else
MsgBox "Please check your amount !!", vbOKOnly
msk1000.SetFocus
End If

End Sub

Private Sub Command1_GotFocus()
'Call NETTOTAL
If TXTNAME.Text = "FrmExchange" Or TXTNAME.Text = "FrmLocker" Or TXTNAME.Text = "Frmalt" Then Exit Sub

If Val(bal1000) < 0 Or Val(bal500) < 0 Or Val(bal100) < 0 Or Val(bal50) < 0 Or Val(bal10) < 0 Or Val(bal20) < 0 Or Val(bal5) < 0 Or Val(bal2) < 0 Or Val(bal1) < 0 Or Val(bal50p) < 0 Or Val(bal25p) < 0 Then
MsgBox "WRONG ENTRY !!"
msk50p.SetFocus
Exit Sub
End If
If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then

If Val(msk25p.Text) > Val(t25p.Text) Then
MsgBox "WRONG ENTRY !!"
msk25p.SetFocus
End If
End If

If Val(txtmainamtpay.Text) > 0 Then
If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
If Val(msk25p.Text) > Val(t25p.Text) Then
MsgBox "WRONG ENTRY !!"
msk25p.Text = ""
msk25p.SetFocus
End If
End If
End If

If Val(txtexchange.Text) = 0 And Val(txtlocker.Text) = 0 And Val(tottot.Text) <> Val(Text1.Text) Then
MsgBox "Please check your entries !!", vbOKOnly
msk1000.SetFocus
End If
End Sub

Private Sub Command2_Click()

Unload Me


End Sub
Private Sub CLEAR()
msk1000.Text = ""
msk500.Text = ""
msk100.Text = ""
msk50.Text = ""
msk20.Text = ""
msk10.Text = ""
msk5.Text = ""
msk2.Text = ""
msk1.Text = ""
msk50p.Text = ""
msk25p.Text = ""


End Sub



Private Sub Command3_Click()
Dim A As rdoResultset
Set A = RCC.OpenResultset("update coin set num=0,total=0,rec=0,pay=0,net=0")
Unload Me

End Sub

Private Sub Command4_Click()
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim upd As rdoResultset

Dim rr7 As rdoResultset
Dim rr8 As rdoResultset
Dim rr9 As rdoResultset
Dim rr10 As rdoResultset
Dim rr11 As rdoResultset
bal1000.Text = Val(bal1000.Text) + Val(tot1000.Text)
bal500.Text = Val(bal500.Text) + Val(tot500.Text)
bal100.Text = Val(bal100.Text) + Val(tot100.Text)
bal50.Text = Val(bal50.Text) + Val(tot50.Text)
bal10.Text = Val(bal10.Text) + Val(tot10.Text)
bal20.Text = Val(bal20.Text) + Val(tot20.Text)
bal5.Text = Val(bal5.Text) + Val(tot5.Text)
bal2.Text = Val(bal2.Text) + Val(tot2.Text)
bal1.Text = Val(bal1.Text) + Val(tot1.Text)
bal50p.Text = Val(bal50p.Text) + Val(tot50p.Text)
bal25p.Text = Val(bal25p.Text) + Val(tot25p.Text)


t1000.Text = Val(t1000.Text) + Val(msk1000.Text)
t500.Text = Val(t500.Text) + Val(msk500.Text)
t100.Text = Val(t100.Text) + Val(msk100.Text)
t50.Text = Val(t50.Text) + Val(msk50.Text)
t20.Text = Val(t20.Text) + Val(msk20.Text)
t10.Text = Val(t10.Text) + Val(msk10.Text)
t5.Text = Val(t5.Text) + Val(msk5.Text)
t2.Text = Val(t2.Text) + Val(msk2.Text)
t1.Text = Val(t1.Text) + Val(msk1.Text)
t50p.Text = Val(t50p.Text) + Val(msk50p.Text)
t25p.Text = Val(t25p.Text) + Val(msk25p.Text)

Set RR1 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & (msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=1")
Set RR2 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & (msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=2")
Set RR3 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ", num=num +" & (msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=3")
Set RR4 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & (msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=4")
Set RR5 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & (msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=5")
Set RR6 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & (msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=6")
Set rr7 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & (msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=7")
Set rr8 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & (msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=8")
Set rr9 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & (msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=9")
Set rr10 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & (msk50p.Text) & ", net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=10")
Set rr11 = RCC.OpenResultset("update coin set dat='" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & (msk25p.Text) & ", net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where SYSNAM='" & SYSNAM & "' AND slno=11")

Call CLEAR
Set upd = RCC.OpenResultset("update coin set rec=0,total=0")

End Sub

Private Sub Command5_Click()
Command3.Visible = True
Command4.Visible = True

End Sub

Private Sub Form_Load()
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim rr7 As rdoResultset
Dim rr8 As rdoResultset
Dim rr9 As rdoResultset
Dim rr10 As rdoResultset
Dim rr11 As rdoResultset
Dim RR12 As rdoResultset

Dim DT As Date
Dim DAT
Dim AB As rdoResultset
'Command2.Enabled = False

Call MDL.rdoconn

Command3.Visible = False
Command4.Visible = False

Command2.Enabled = False

Set AB = RCC.OpenResultset("select * from coin")
txtdate.Text = Format(Now, "dd-mmm-yy")

DT = AB("dat")
DAT = Format(DT, "dd-mmm-yy")
txtloc = AB("locker")

Set RR1 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=1")
bal1000.Text = RR1("net")
t1000.Text = RR1("num")

Set RR2 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=2")
bal500.Text = RR2("num") * RR2("amt")

t500.Text = RR2("num")
Set RR3 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=3")
bal100.Text = RR3("num") * RR3("amt")
t100.Text = RR3("num")
Set RR4 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=4")
bal50.Text = RR4("num") * RR4("amt")
t50.Text = RR4("num")

Set RR5 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=5")
bal20.Text = RR5("num") * RR5("amt")
t20.Text = RR5("num")
Set RR6 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=6")
bal10.Text = RR6("num") * RR6("amt")
t10.Text = RR6("num")

Set rr7 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=7")
bal5.Text = rr7("num") * rr7("amt")
t5.Text = rr7("num")

Set rr8 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=8")
bal2.Text = rr8("num") * 200
t2.Text = rr8("num")

Set rr9 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=9")
bal1.Text = rr9("num") * rr9("amt")
t1.Text = rr9("num")

Set rr10 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=10")
bal50p.Text = rr10("num") * 2000
t50p.Text = rr10("num")

Set rr11 = RCC.OpenResultset("select * from coin where SYSNAM='" & SYSNAM & "' AND slno=11")
bal25p.Text = rr11("num") * 1
t25p.Text = rr11("num")

Set RR12 = RCC.OpenResultset("select * from coin")
ballock.Text = Val(RR12("locker"))


baltot.Text = Val(bal1000.Text) + Val(bal500.Text) + Val(bal100.Text) + Val(bal50.Text) + Val(bal20.Text) + Val(bal10.Text) + Val(bal5.Text) + Val(bal2.Text) + Val(bal1.Text) + Val(bal50p.Text) + Val(bal25p.Text)
L1.ForeColor = &HFFFFFF
L1.ForeColor = &HFFFFFF
L2.ForeColor = &HFFFFFF
L3.ForeColor = &HFFFFFF
L4.ForeColor = &HFFFFFF
L5.ForeColor = &HFFFFFF
L6.ForeColor = &HFFFFFF
L7.ForeColor = &HFFFFFF
L8.ForeColor = &HFFFFFF
L9.ForeColor = &HFFFFFF
L10.ForeColor = &HFFFFFF
L11.ForeColor = &HFFFFFF

t1000.ForeColor = &HFFC0FF
t500.ForeColor = &HFFC0FF
t100.ForeColor = &HFFC0FF
t50.ForeColor = &HFFC0FF
t20.ForeColor = &HFFC0FF
t10.ForeColor = &HFFC0FF
t5.ForeColor = &HFFC0FF
t2.ForeColor = &HFFC0FF
t1.ForeColor = &HFFC0FF
t50p.ForeColor = &HFFC0FF
t25p.ForeColor = &HFFC0FF



txt1000.ForeColor = &HFFFFFF
txt500.ForeColor = &HFFFFFF
txt100.ForeColor = &HFFFFFF
txt50.ForeColor = &HFFFFFF
txt20.ForeColor = &HFFFFFF
txt10.ForeColor = &HFFFFFF
txt5.ForeColor = &HFFFFFF
txt2.ForeColor = &HFFFFFF
txt1.ForeColor = &HFFFFFF
txt50p.ForeColor = &HFFFFFF
txt25p.ForeColor = &HFFFFFF

bal1000.ForeColor = &HFFC0FF
bal500.ForeColor = &HFFC0FF
bal100.ForeColor = &HFFC0FF
bal50.ForeColor = &HFFC0FF
bal20.ForeColor = &HFFC0FF
bal10.ForeColor = &HFFC0FF
bal5.ForeColor = &HFFC0FF
bal2.ForeColor = &HFFC0FF
bal1.ForeColor = &HFFC0FF
bal50p.ForeColor = &HFFC0FF
bal25p.ForeColor = &HFFC0FF



msk1000.ForeColor = &HFFFFFF
msk500.ForeColor = &HFFFFFF
msk100.ForeColor = &HFFFFFF
msk50.ForeColor = &HFFFFFF
msk20.ForeColor = &HFFFFFF
msk10.ForeColor = &HFFFFFF
msk5.ForeColor = &HFFFFFF
msk2.ForeColor = &HFFFFFF
msk1.ForeColor = &HFFFFFF
msk50p.ForeColor = &HFFFFFF
msk25p.ForeColor = &HFFFFFF

tot1000.ForeColor = &HFFFFFF
tot500.ForeColor = &HFFFFFF
tot100.ForeColor = &HFFFFFF
tot50.ForeColor = &HFFFFFF
tot20.ForeColor = &HFFFFFF
tot10.ForeColor = &HFFFFFF
tot5.ForeColor = &HFFFFFF
tot2.ForeColor = &HFFFFFF
tot1.ForeColor = &HFFFFFF
tot50p.ForeColor = &HFFFFFF
tot25p.ForeColor = &HFFFFFF

LL1.ForeColor = &HFFFFFF
LL2.ForeColor = &HFFFFFF
LL3.ForeColor = &HFFFFFF
LL4.ForeColor = &HFFFFFF
LL5.ForeColor = &HFFFFFF
LL6.ForeColor = &HFFFFFF
LL7.ForeColor = &HFFFFFF
LL8.ForeColor = &HFFFFFF
LL9.ForeColor = &HFFFFFF
LL10.ForeColor = &HFFFFFF
LL11.ForeColor = &HFFFFFF

E1.ForeColor = &HFFFFFF
E2.ForeColor = &HFFFFFF
E3.ForeColor = &HFFFFFF
E4.ForeColor = &HFFFFFF
E5.ForeColor = &HFFFFFF
E6.ForeColor = &HFFFFFF
E7.ForeColor = &HFFFFFF
E8.ForeColor = &HFFFFFF
E9.ForeColor = &HFFFFFF
E10.ForeColor = &HFFFFFF
E11.ForeColor = &HFFFFFF

End Sub

Private Sub Form_Unload(Cancel As Integer)
If TXTNAME.Text = "frmchange" Then
'FRMCHANGE.Show
ElseIf TXTNAME.Text = "frmsai" Then
frmsai.Show
ElseIf TXTNAME.Text = "frmentry" Then
'frmentry.Show
ElseIf TXTNAME.Text = "FRMEXTRA" Or TXTNAME.Text = "FRMPAY" Then
'FRMPAY.Show
ElseIf TXTNAME.Text = "frmmis" Then
'frmmis.CBOCODE.SetFocus
'FRMEXP.Show
ElseIf TXTNAME.Text = "frmbank" Then
'frmbank.Show
ElseIf TXTNAME.Text = "BROKER" Then
ElseIf TXTNAME.Text = "frmsaiMF" Then
End If
        SYSNAM = "PAYSYS"
        If fmlogin.txtUser = "AN" Then SYSNAM = "RECSYS"




End Sub

Private Sub msk1_GotFocus()
L9.ForeColor = &HFFFFFF
msk1.ForeColor = &HFFFFFF
LL9.ForeColor = &HFFFFFF
tot1.ForeColor = &HFFFFFF
E9.ForeColor = &HFFFFFF
t1.ForeColor = &HFFFFFF
bal1.ForeColor = &HFFFFFF
txt1.ForeColor = &HFFFFFF

End Sub

Private Sub msk1_LostFocus()
If msk1.Text = "" Then
msk1.Text = 0

End If
If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then

If Val(msk1.Text) > Val(t1.Text) Then
MsgBox "WRONG ENTRY !!"
msk1.SetFocus
End If
End If

If Val(txtmainamtpay.Text) > 0 Then
If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
If Val(msk1.Text) > Val(t1.Text) Then
MsgBox "WRONG ENTRY !!"
msk1.Text = ""
msk1.SetFocus
End If
End If
End If
If formcoin.RP.Caption = "Receipt" Then
bal1.Text = (Val(t1.Text) + Val(msk1.Text)) * Val(txt1.Text)
Else
bal1.Text = (Val(t1.Text) - Val(msk1.Text)) * Val(txt1.Text)
End If
tot1.Text = Val(txt1.Text) * Val(msk1.Text)

tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)
End Sub

Private Sub msk10_GotFocus()
L6.ForeColor = &HFFFFFF
msk10.ForeColor = &HFFFFFF
LL6.ForeColor = &HFFFFFF
tot10.ForeColor = &HFFFFFF
E6.ForeColor = &HFFFFFF
t10.ForeColor = &HFFFFFF
bal10.ForeColor = &HFFFFFF
txt10.ForeColor = &HFFFFFF

End Sub

Private Sub msk10_LostFocus()
If msk10.Text = "" Then
msk10.Text = 0
End If
If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then

If Val(msk10.Text) > Val(t10.Text) Then
MsgBox "WRONG ENTRY !!"
msk10.SetFocus
End If
End If


If Val(txtmainamtpay.Text) > 0 Then
If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
If Val(msk10.Text) > Val(t10.Text) Then
MsgBox "WRONG ENTRY !!"
msk10.Text = ""
msk10.SetFocus
End If
End If
End If
If formcoin.RP.Caption = "Receipt" Then
bal10.Text = (Val(t10.Text) + Val(msk10.Text)) * Val(txt10.Text)
Else
bal10.Text = (Val(t10.Text) - Val(msk10.Text)) * Val(txt10.Text)
End If
tot10.Text = Val(txt10.Text) * Val(msk10.Text)

tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)
End Sub

Private Sub msk100_GotFocus()
L3.ForeColor = &HFFFFFF
msk100.ForeColor = &HFFFFFF
LL3.ForeColor = &HFFFFFF
tot100.ForeColor = &HFFFFFF
E3.ForeColor = &HFFFFFF
t100.ForeColor = &HFFFFFF
bal100.ForeColor = &HFFFFFF
txt100.ForeColor = &HFFFFFF

End Sub

Private Sub msk100_LostFocus()
If msk100.Text = "" Then
msk100.Text = 0
End If

If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then
If Val(msk100.Text) > Val(t100.Text) Then
MsgBox "WRONG ENTRY !!"
msk100.SetFocus
End If
End If
If Val(txtmainamtpay.Text) > 0 Then
If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
If Val(msk100.Text) > Val(t100.Text) Then
MsgBox "WRONG ENTRY !!"
msk100.Text = ""
msk100.SetFocus
End If
End If
End If
If formcoin.RP.Caption = "Receipt" Then
bal100.Text = (Val(t100.Text) + Val(msk100.Text)) * Val(txt100.Text)

Else
bal100.Text = (Val(t100.Text) - Val(msk100.Text)) * Val(txt100.Text)

End If
tot100.Text = Val(txt100.Text) * Val(msk100.Text)

tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)
End Sub

Private Sub msk1000_GotFocus()
L1.ForeColor = &HFFFFFF
msk1000.ForeColor = &HFFFFFF
LL1.ForeColor = &HFFFFFF
tot1000.ForeColor = &HFFFFFF
E1.ForeColor = &HFFFFFF
t1000.ForeColor = &HFFFFFF
bal1000.ForeColor = &HFFFFFF
txt1000.ForeColor = &HFFFFFF


End Sub

Private Sub msk1000_LostFocus()
If msk1000.Text = "" Then
msk1000.Text = 0
End If

If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then
If Val(msk1000.Text) > Val(t1000.Text) Then
MsgBox "WRONG ENTRY !!"
msk1000.Text = ""
msk1000.SetFocus
End If
End If

If Val(txtmainamtpay.Text) > 0 Then
If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
If Val(msk1000.Text) > Val(t1000.Text) Then
MsgBox "WRONG ENTRY !!"
msk1000.Text = ""
msk1000.SetFocus
End If
End If
End If
If formcoin.RP.Caption = "Receipt" Then
bal1000.Text = (Val(t1000.Text) + Val(msk1000.Text)) * Val(txt1000.Text)
Else
bal1000.Text = (Val(t1000.Text) - Val(msk1000.Text)) * Val(txt1000.Text)
End If

tot1000.Text = Val(txt1000.Text) * Val(msk1000.Text)
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)
'Call NETTOTAL

End Sub

Private Sub msk2_GotFocus()
L8.ForeColor = &HFFFFFF
msk2.ForeColor = &HFFFFFF
LL8.ForeColor = &HFFFFFF
tot2.ForeColor = &HFFFFFF
E8.ForeColor = &HFFFFFF
t2.ForeColor = &HFFFFFF
bal2.ForeColor = &HFFFFFF
txt2.ForeColor = &HFFFFFF

End Sub

Private Sub msk2_LostFocus()
If msk2.Text = "" Then
msk2.Text = 0

End If
If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then
If Val(msk2.Text) > Val(t2.Text) Then
MsgBox "WRONG ENTRY !!"
msk2.SetFocus
End If
End If
If Val(txtmainamtpay.Text) > 0 Then
If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
If Val(msk2.Text) > Val(t2.Text) Then
MsgBox "WRONG ENTRY !!"
msk2.Text = ""
msk2.SetFocus
End If
End If
End If

If formcoin.RP.Caption = "Receipt" Then
bal2.Text = (Val(t2.Text) + Val(msk2.Text)) * Val(txt2.Text)
Else
bal2.Text = (Val(t2.Text) - Val(msk2.Text)) * Val(txt2.Text)
End If
tot2.Text = Val(txt2.Text) * Val(msk2.Text)

'Call NETTOTAL
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)

End Sub

Private Sub msk20_GotFocus()
L5.ForeColor = &HFFFFFF
msk20.ForeColor = &HFFFFFF
LL5.ForeColor = &HFFFFFF
tot20.ForeColor = &HFFFFFF
E5.ForeColor = &HFFFFFF
t20.ForeColor = &HFFFFFF
bal20.ForeColor = &HFFFFFF
txt20.ForeColor = &HFFFFFF

End Sub

Private Sub msk20_LostFocus()
If msk20.Text = "" Then
msk20.Text = 0
End If
If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then

If Val(msk20.Text) > Val(t20.Text) Then
MsgBox "WRONG ENTRY !!"
msk20.SetFocus
End If
End If
 If Val(txtmainamtpay.Text) > 0 Then
 If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
If Val(msk20.Text) > Val(t20.Text) Then
MsgBox "WRONG ENTRY !!"
msk20.Text = ""
msk20.SetFocus
End If
End If
End If

If formcoin.RP.Caption = "Receipt" Then
bal20.Text = (Val(t20.Text) + Val(msk20.Text)) * Val(txt20.Text)

Else
bal20.Text = (Val(t20.Text) - Val(msk20.Text)) * Val(txt20.Text)

End If

tot20.Text = Val(txt20.Text) * Val(msk20.Text)

'Call NETTOTAL
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)

End Sub

Private Sub msk25p_GotFocus()
L11.ForeColor = &HFFFFFF
msk25p.ForeColor = &HFFFFFF
LL11.ForeColor = &HFFFFFF
tot25p.ForeColor = &HFFFFFF
E11.ForeColor = &HFFFFFF
t25p.ForeColor = &HFFFFFF
bal25p.ForeColor = &HFFFFFF
txt25p.ForeColor = &HFFFFFF

End Sub

Private Sub msk25p_LostFocus()
If msk25p.Text = "" Then
msk25p.Text = 0
End If

If formcoin.RP.Caption = "Receipt" Then
bal25p.Text = (Val(t25p.Text) + Val(msk25p.Text)) * Val(txt25p.Text)

Else
bal25p.Text = (Val(t25p.Text) - Val(msk25p.Text)) * Val(txt25p.Text)

End If
tot25p.Text = Val(txt25p.Text) * Val(msk25p.Text)

'Call NETTOTAL
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)

End Sub

Private Sub msk5_GotFocus()
L7.ForeColor = &HFFFFFF
msk5.ForeColor = &HFFFFFF
LL7.ForeColor = &HFFFFFF
tot5.ForeColor = &HFFFFFF
E7.ForeColor = &HFFFFFF
t5.ForeColor = &HFFFFFF
bal5.ForeColor = &HFFFFFF
txt5.ForeColor = &HFFFFFF

End Sub

Private Sub msk5_LostFocus()
If msk5.Text = "" Then
msk5.Text = 0
End If
If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then

If Val(msk5.Text) > Val(t5.Text) Then
MsgBox "WRONG ENTRY !!"
msk5.SetFocus
End If
End If

If Val(txtmainamtpay.Text) > 0 Then
If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
If Val(msk5.Text) > Val(t5.Text) Then
MsgBox "WRONG ENTRY !!"
msk5.Text = ""
msk5.SetFocus
End If
End If
End If
If formcoin.RP.Caption = "Receipt" Then
bal5.Text = (Val(t5.Text) + Val(msk5.Text)) * Val(txt5.Text)
Else
bal5.Text = (Val(t5.Text) - Val(msk5.Text)) * Val(txt5.Text)
End If
tot5.Text = Val(txt5.Text) * Val(msk5.Text)

'Call NETTOTAL
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)

End Sub

Private Sub msk50_GotFocus()
L4.ForeColor = &HFFFFFF
msk50.ForeColor = &HFFFFFF
LL4.ForeColor = &HFFFFFF
tot50.ForeColor = &HFFFFFF
E4.ForeColor = &HFFFFFF
t50.ForeColor = &HFFFFFF
bal50.ForeColor = &HFFFFFF
txt50.ForeColor = &HFFFFFF

End Sub

Private Sub msk50_LostFocus()
If msk50.Text = "" Then
msk50.Text = 0
End If
If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then
If Val(msk50.Text) > Val(t50.Text) Then
MsgBox "WRONG ENTRY !!"
msk50.SetFocus
End If
End If

If Val(txtmainamtpay.Text) > 0 Then
If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
If Val(msk50.Text) > Val(t50.Text) Then
MsgBox "WRONG ENTRY !!"
msk50.Text = ""
msk50.SetFocus
End If
End If
End If
If formcoin.RP.Caption = "Receipt" Then
bal50.Text = (Val(t50.Text) + Val(msk50.Text)) * Val(txt50.Text)
Else
bal50.Text = (Val(t50.Text) - Val(msk50.Text)) * Val(txt50.Text)
End If
tot50.Text = Val(txt50.Text) * Val(msk50.Text)
'Call NETTOTAL
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)

End Sub

Private Sub msk500_GotFocus()
L2.ForeColor = &HFFFFFF
msk500.ForeColor = &HFFFFFF
LL2.ForeColor = &HFFFFFF
tot500.ForeColor = &HFFFFFF
E2.ForeColor = &HFFFFFF
t500.ForeColor = &HFFFFFF
bal500.ForeColor = &HFFFFFF
txt500.ForeColor = &HFFFFFF

End Sub

Private Sub msk500_LostFocus()
If msk500.Text = "" Then
msk500.Text = 0
End If
If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then
If Val(msk500.Text) > Val(t500.Text) Then
MsgBox "WRONG ENTRY !!"
msk500.SetFocus
End If
End If


If Val(txtmainamtpay.Text) > 0 Then
If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
If Val(msk500.Text) > Val(t500.Text) Then
MsgBox "WRONG ENTRY !!"
msk500.Text = ""
msk500.SetFocus
End If
End If
End If
If formcoin.RP.Caption = "Receipt" Then
bal500.Text = (Val(t500.Text) + Val(msk500.Text)) * Val(txt500.Text)
Else
bal500.Text = (Val(t500.Text) - Val(msk500.Text)) * Val(txt500.Text)
End If
tot500.Text = Val(txt500.Text) * Val(msk500.Text)

'Call NETTOTAL
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)

End Sub

Private Sub msk50p_GotFocus()
L10.ForeColor = &HFFFFFF
msk50p.ForeColor = &HFFFFFF
LL10.ForeColor = &HFFFFFF
tot50p.ForeColor = &HFFFFFF
E10.ForeColor = &HFFFFFF
t50p.ForeColor = &HFFFFFF
bal50p.ForeColor = &HFFFFFF
txt50p.ForeColor = &HFFFFFF
If Val(txtmainamt.Text) > 0 Then
Text1.Text = Val(txtmainamt.Text)
ElseIf Val(txtmainamtpay.Text) > 0 Then
Text1.Text = Val(txtmainamtpay.Text)
ElseIf Val(txtmainamtrec.Text) > 0 Then
Text1.Text = Val(txtmainamtrec.Text)
End If
End Sub

Private Sub msk50p_LostFocus()
If msk50p.Text = "" Then
msk50p.Text = 0
End If
If TXTNAME.Text = "frmrat" Or TXTNAME.Text = "frmentry" Or TXTNAME.Text = "FRMEXTRA" Then

If Val(msk50p.Text) > Val(t50p.Text) Then
MsgBox "WRONG ENTRY !!"
msk50p.SetFocus
End If
End If
If Val(txtmainamtpay.Text) > 0 Then
    If TXTNAME.Text = "frmmis" Or TXTNAME.Text = "frmbank" Or TXTNAME.Text = "frmduedet" Then
        If Val(msk50p.Text) > Val(t50p.Text) Then
        MsgBox "WRONG ENTRY !!"
        msk50p.Text = ""
        msk50p.SetFocus
        End If
    End If
End If
If formcoin.RP.Caption = "Receipt" Then
bal50p.Text = (Val(t50p.Text) + Val(msk50p.Text)) * 2000
Else
bal50p.Text = (Val(t50p.Text) - Val(msk50p.Text)) * 2000
End If
tot50p.Text = 2000 * Val(msk50p.Text)

'Call NETTOTAL
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)

End Sub

Private Sub msklock_GotFocus()
L12.ForeColor = &HFFFFFF
msklock.ForeColor = &HFFFFFF
LL12.ForeColor = &HFFFFFF
totlock.ForeColor = &HFFFFFF
E12.ForeColor = &HFFFFFF
tlock.ForeColor = &HFFFFFF
ballock.ForeColor = &HFFFFFF
txtlock.ForeColor = &HFFFFFF
End Sub

Private Sub msklock_LostFocus()

If fmlogin.txtUser <> "DRS" Or txttype.Text = "TRNSFR" Then msklock = 0


If Val(txtlocker.Text) > 0 Then
totlock.Text = Val(txtlock.Text) * Val(msklock.Text)
tottot.Text = Val(totlock.Text) + Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)
Else
txtlocker.Text = 0
End If
If formcoin.RP.Caption = "Receipt" Then
ballock.Text = (Val(tlock.Text) + Val(msklock.Text)) * Val(txtlock.Text)
Else
ballock.Text = (Val(tlock.Text) - Val(msklock.Text)) * Val(txtlock.Text)
End If

totlock.Text = Val(txtlock.Text) * Val(msklock.Text)

Call NETTOTAL
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text) + Val(msklock.Text)

End Sub

Private Sub NETTOTAL()
baltot.Text = Val(totlock.Text) + Val(bal1000.Text) + Val(bal500.Text) + Val(bal100.Text) + Val(bal50.Text) + Val(bal20.Text) + Val(bal10.Text) + Val(bal5.Text) + Val(bal2.Text) + Val(bal1.Text) + Val(bal50p.Text) + Val(bal25p.Text)

End Sub

Private Sub totlock_GotFocus()
Command1.Enabled = True
End Sub

