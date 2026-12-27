VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form formcoin1 
   BackColor       =   &H00400000&
   Caption         =   "COIN WAR"
   ClientHeight    =   7020
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9270
   LinkTopic       =   "Form1"
   ScaleHeight     =   7020
   ScaleWidth      =   9270
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtlocker 
      Height          =   375
      Left            =   -600
      Locked          =   -1  'True
      TabIndex        =   118
      Text            =   " "
      Top             =   0
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   855
      Left            =   9480
      TabIndex        =   73
      Top             =   4680
      Width           =   2295
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00400040&
      Height          =   1935
      Left            =   120
      TabIndex        =   66
      Top             =   4920
      Width           =   9015
      Begin VB.CommandButton Command3 
         BackColor       =   &H0080C0FF&
         Caption         =   "&Clear"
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
         Left            =   3840
         MaskColor       =   &H00FFC0FF&
         Style           =   1  'Graphical
         TabIndex        =   128
         Top             =   1200
         Width           =   975
      End
      Begin VB.CommandButton Command4 
         BackColor       =   &H0080C0FF&
         Caption         =   "&Change"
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
         Left            =   5040
         MaskColor       =   &H00FFC0FF&
         Style           =   1  'Graphical
         TabIndex        =   127
         Top             =   1200
         Width           =   1095
      End
      Begin VB.CommandButton Command5 
         Appearance      =   0  'Flat
         BackColor       =   &H0080C0FF&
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
         Left            =   2520
         Style           =   1  'Graphical
         TabIndex        =   126
         Top             =   1200
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H0080C0FF&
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
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   125
         Top             =   1200
         Width           =   975
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H0080C0FF&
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
         Left            =   1440
         Style           =   1  'Graphical
         TabIndex        =   124
         Top             =   1200
         Width           =   975
      End
      Begin VB.TextBox tottot 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00FFFFC0&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   121
         TabStop         =   0   'False
         Text            =   " "
         Top             =   120
         Width           =   1815
      End
      Begin VB.TextBox baltot 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00FFFFC0&
         Height          =   375
         Left            =   6840
         Locked          =   -1  'True
         TabIndex        =   120
         TabStop         =   0   'False
         Text            =   " "
         Top             =   120
         Width           =   2055
      End
      Begin VB.TextBox Text1 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00FFFFC0&
         Height          =   375
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   119
         TabStop         =   0   'False
         Text            =   " "
         Top             =   120
         Width           =   1575
      End
      Begin VB.TextBox txtloc 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00FFFFC0&
         Height          =   375
         Left            =   4560
         Locked          =   -1  'True
         TabIndex        =   110
         TabStop         =   0   'False
         Text            =   " "
         Top             =   600
         Width           =   1935
      End
      Begin VB.TextBox txtacno 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00FFFFC0&
         Height          =   375
         Left            =   840
         Locked          =   -1  'True
         TabIndex        =   69
         TabStop         =   0   'False
         Text            =   " "
         Top             =   600
         Width           =   1095
      End
      Begin VB.TextBox txttype 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00FFFFC0&
         Height          =   375
         Left            =   2520
         Locked          =   -1  'True
         TabIndex        =   68
         TabStop         =   0   'False
         Text            =   " "
         Top             =   600
         Width           =   1095
      End
      Begin VB.TextBox txtpar 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00FFFFC0&
         Height          =   735
         Left            =   6480
         Locked          =   -1  'True
         TabIndex        =   67
         TabStop         =   0   'False
         Text            =   " "
         Top             =   960
         Width           =   2055
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFC0FF&
         Height          =   240
         Index           =   36
         Left            =   2880
         TabIndex        =   123
         Top             =   120
         Width           =   675
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Act Amt :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFC0FF&
         Height          =   240
         Index           =   39
         Left            =   0
         TabIndex        =   122
         Top             =   120
         Width           =   915
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Locker"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   0
         Left            =   3720
         TabIndex        =   109
         Top             =   600
         Width           =   720
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A/C No "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   40
         Left            =   0
         TabIndex        =   72
         Top             =   600
         Width           =   810
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Type "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   41
         Left            =   1920
         TabIndex        =   71
         Top             =   600
         Width           =   615
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Particulars"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   42
         Left            =   6840
         TabIndex        =   70
         Top             =   600
         Width           =   1125
      End
   End
   Begin VB.Frame FRAME1 
      BackColor       =   &H00400040&
      BorderStyle     =   0  'None
      Height          =   4815
      Left            =   120
      TabIndex        =   21
      Top             =   120
      Width           =   9015
      Begin VB.TextBox txtlock 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   112
         TabStop         =   0   'False
         Text            =   "1"
         Top             =   4440
         Width           =   615
      End
      Begin VB.TextBox totlock 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   111
         TabStop         =   0   'False
         Text            =   " "
         Top             =   4440
         Width           =   1575
      End
      Begin VB.TextBox t25p 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   5520
         Locked          =   -1  'True
         TabIndex        =   108
         TabStop         =   0   'False
         Text            =   " "
         Top             =   3840
         Width           =   855
      End
      Begin VB.TextBox tot500 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   65
         TabStop         =   0   'False
         Text            =   " "
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox tot2 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   64
         TabStop         =   0   'False
         Text            =   " "
         Top             =   2760
         Width           =   1575
      End
      Begin VB.TextBox tot5 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   63
         TabStop         =   0   'False
         Text            =   " "
         Top             =   2400
         Width           =   1575
      End
      Begin VB.TextBox tot10 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   62
         TabStop         =   0   'False
         Text            =   " "
         Top             =   2040
         Width           =   1575
      End
      Begin VB.TextBox tot20 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   61
         TabStop         =   0   'False
         Text            =   " "
         Top             =   1680
         Width           =   1575
      End
      Begin VB.TextBox tot50 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   60
         TabStop         =   0   'False
         Text            =   " "
         Top             =   1320
         Width           =   1575
      End
      Begin VB.TextBox tot100 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   59
         TabStop         =   0   'False
         Text            =   " "
         Top             =   960
         Width           =   1575
      End
      Begin VB.TextBox tot1000 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   58
         TabStop         =   0   'False
         Text            =   " "
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox tot1 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   57
         TabStop         =   0   'False
         Text            =   " "
         Top             =   3120
         Width           =   1575
      End
      Begin VB.TextBox tot50p 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   56
         TabStop         =   0   'False
         Text            =   " "
         Top             =   3480
         Width           =   1575
      End
      Begin VB.TextBox tot25p 
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   3720
         Locked          =   -1  'True
         TabIndex        =   55
         TabStop         =   0   'False
         Text            =   " "
         Top             =   3840
         Width           =   1575
      End
      Begin VB.TextBox txt25p 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   54
         TabStop         =   0   'False
         Text            =   "1"
         Top             =   3840
         Width           =   615
      End
      Begin VB.TextBox txt50p 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   53
         TabStop         =   0   'False
         Text            =   "50"
         Top             =   3480
         Width           =   615
      End
      Begin VB.TextBox txt1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   52
         TabStop         =   0   'False
         Text            =   "1"
         Top             =   3120
         Width           =   615
      End
      Begin VB.TextBox txt1000 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   51
         TabStop         =   0   'False
         Text            =   "1000"
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txt100 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   50
         TabStop         =   0   'False
         Text            =   "100"
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox txt50 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   49
         TabStop         =   0   'False
         Text            =   "50"
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox txt20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   48
         TabStop         =   0   'False
         Text            =   "20"
         Top             =   1680
         Width           =   615
      End
      Begin VB.TextBox txt10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   47
         TabStop         =   0   'False
         Text            =   "10"
         Top             =   2040
         Width           =   615
      End
      Begin VB.TextBox txt5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   46
         TabStop         =   0   'False
         Text            =   "5"
         Top             =   2400
         Width           =   615
      End
      Begin VB.TextBox txt2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   45
         TabStop         =   0   'False
         Text            =   "2"
         Top             =   2760
         Width           =   615
      End
      Begin VB.TextBox txt500 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00400040&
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
         ForeColor       =   &H00C0FFFF&
         Height          =   375
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   44
         TabStop         =   0   'False
         Text            =   "500"
         Top             =   600
         Width           =   615
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00400040&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         ForeColor       =   &H8000000E&
         Height          =   4575
         Left            =   5400
         TabIndex        =   22
         Top             =   240
         Width           =   3495
         Begin VB.TextBox ballock 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   117
            TabStop         =   0   'False
            Text            =   " "
            Top             =   4200
            Width           =   1935
         End
         Begin VB.TextBox t1000 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   116
            TabStop         =   0   'False
            Text            =   " "
            Top             =   0
            Width           =   855
         End
         Begin VB.TextBox t50p 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   43
            TabStop         =   0   'False
            Text            =   " "
            Top             =   3240
            Width           =   855
         End
         Begin VB.TextBox t1 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   42
            TabStop         =   0   'False
            Text            =   " "
            Top             =   2880
            Width           =   855
         End
         Begin VB.TextBox tlock 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   41
            TabStop         =   0   'False
            Text            =   " "
            Top             =   4200
            Width           =   855
         End
         Begin VB.TextBox t100 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   40
            TabStop         =   0   'False
            Text            =   " "
            Top             =   720
            Width           =   855
         End
         Begin VB.TextBox t50 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   39
            TabStop         =   0   'False
            Text            =   " "
            Top             =   1080
            Width           =   855
         End
         Begin VB.TextBox t20 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   38
            TabStop         =   0   'False
            Text            =   " "
            Top             =   1440
            Width           =   855
         End
         Begin VB.TextBox t10 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   37
            TabStop         =   0   'False
            Text            =   " "
            Top             =   1800
            Width           =   855
         End
         Begin VB.TextBox t5 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   36
            TabStop         =   0   'False
            Text            =   " "
            Top             =   2160
            Width           =   855
         End
         Begin VB.TextBox t2 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   35
            TabStop         =   0   'False
            Text            =   " "
            Top             =   2520
            Width           =   855
         End
         Begin VB.TextBox t500 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   34
            TabStop         =   0   'False
            Text            =   " "
            Top             =   360
            Width           =   855
         End
         Begin VB.TextBox bal500 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   33
            TabStop         =   0   'False
            Text            =   " "
            Top             =   360
            Width           =   1935
         End
         Begin VB.TextBox bal2 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   32
            TabStop         =   0   'False
            Text            =   " "
            Top             =   2520
            Width           =   1935
         End
         Begin VB.TextBox bal5 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   31
            TabStop         =   0   'False
            Text            =   " "
            Top             =   2160
            Width           =   1935
         End
         Begin VB.TextBox bal10 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   30
            TabStop         =   0   'False
            Text            =   " "
            Top             =   1800
            Width           =   1935
         End
         Begin VB.TextBox bal20 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   29
            TabStop         =   0   'False
            Text            =   " "
            Top             =   1440
            Width           =   1935
         End
         Begin VB.TextBox bal50 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   28
            TabStop         =   0   'False
            Text            =   " "
            Top             =   1080
            Width           =   1935
         End
         Begin VB.TextBox bal100 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   27
            TabStop         =   0   'False
            Text            =   " "
            Top             =   720
            Width           =   1935
         End
         Begin VB.TextBox bal1000 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   26
            TabStop         =   0   'False
            Text            =   " "
            Top             =   0
            Width           =   1935
         End
         Begin VB.TextBox bal1 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   25
            TabStop         =   0   'False
            Text            =   " "
            Top             =   2880
            Width           =   1935
         End
         Begin VB.TextBox bal50p 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   24
            TabStop         =   0   'False
            Text            =   " "
            Top             =   3240
            Width           =   1935
         End
         Begin VB.TextBox bal25p 
            BackColor       =   &H00400040&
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
            ForeColor       =   &H00C0FFFF&
            Height          =   375
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   23
            TabStop         =   0   'False
            Text            =   " "
            Top             =   3600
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
         Height          =   375
         Left            =   2040
         TabIndex        =   0
         Top             =   240
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   2040
         TabIndex        =   9
         Top             =   3480
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   2040
         TabIndex        =   8
         Top             =   3120
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox msk2 
         Height          =   375
         Left            =   2040
         TabIndex        =   7
         Top             =   2760
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   2040
         TabIndex        =   6
         Top             =   2400
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   2040
         TabIndex        =   5
         Top             =   2040
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   2040
         TabIndex        =   4
         Top             =   1680
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   2040
         TabIndex        =   3
         Top             =   1320
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   2040
         TabIndex        =   2
         Top             =   960
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   2040
         TabIndex        =   1
         Top             =   600
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   1800
         TabIndex        =   10
         Top             =   3840
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Height          =   375
         Left            =   1800
         TabIndex        =   11
         Top             =   4440
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         BorderStyle     =   0
         BackColor       =   4194368
         ForeColor       =   12648447
         PromptInclude   =   0   'False
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "&#########"
         PromptChar      =   "_"
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rupees"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   22
         Left            =   360
         TabIndex        =   132
         Top             =   0
         Width           =   825
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Number"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   23
         Left            =   1920
         TabIndex        =   131
         Top             =   0
         Width           =   825
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total (Rs.)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   24
         Left            =   3840
         TabIndex        =   130
         Top             =   0
         Width           =   1110
      End
      Begin VB.Label lab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "BALANCE (Rs)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   37
         Left            =   6960
         TabIndex        =   129
         Top             =   0
         Width           =   1545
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
         ForeColor       =   &H00C0FFFF&
         Height          =   300
         Left            =   0
         TabIndex        =   115
         Top             =   4440
         Width           =   825
      End
      Begin VB.Label LL12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   300
         Left            =   1680
         TabIndex        =   114
         Top             =   4440
         Width           =   120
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   113
         Top             =   4440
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   106
         Top             =   3840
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   105
         Top             =   600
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   104
         Top             =   960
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   103
         Top             =   1320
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   102
         Top             =   1680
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   101
         Top             =   2040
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   100
         Top             =   2400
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   99
         Top             =   2760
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   98
         Top             =   3120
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   97
         Top             =   3480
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
         ForeColor       =   &H00C0FFFF&
         Height          =   360
         Left            =   3240
         TabIndex        =   96
         Top             =   240
         Width           =   195
      End
      Begin VB.Label LL11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   300
         Left            =   1680
         TabIndex        =   95
         Top             =   3840
         Width           =   120
      End
      Begin VB.Label LL6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   300
         Left            =   1680
         TabIndex        =   94
         Top             =   2040
         Width           =   120
      End
      Begin VB.Label LL7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   300
         Left            =   1680
         TabIndex        =   93
         Top             =   2400
         Width           =   120
      End
      Begin VB.Label LL8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   300
         Left            =   1680
         TabIndex        =   92
         Top             =   2760
         Width           =   120
      End
      Begin VB.Label LL9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   300
         Left            =   1680
         TabIndex        =   91
         Top             =   3120
         Width           =   120
      End
      Begin VB.Label LL10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   300
         Left            =   1680
         TabIndex        =   90
         Top             =   3480
         Width           =   120
      End
      Begin VB.Label LL2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   180
         Left            =   1680
         TabIndex        =   89
         Top             =   600
         Width           =   120
      End
      Begin VB.Label LL3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   300
         Left            =   1680
         TabIndex        =   88
         Top             =   960
         Width           =   120
      End
      Begin VB.Label LL4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   180
         Left            =   1680
         TabIndex        =   87
         Top             =   1320
         Width           =   120
      End
      Begin VB.Label LL5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   180
         Left            =   1680
         TabIndex        =   86
         Top             =   1680
         Width           =   120
      End
      Begin VB.Label LL1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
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
         Height          =   180
         Left            =   1680
         TabIndex        =   85
         Top             =   240
         Width           =   120
      End
      Begin VB.Label L10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ps."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   84
         Top             =   3480
         Width           =   345
      End
      Begin VB.Label L11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Alt."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   83
         Top             =   3840
         Width           =   345
      End
      Begin VB.Label L2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   82
         Top             =   600
         Width           =   360
      End
      Begin VB.Label L3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   81
         Top             =   960
         Width           =   360
      End
      Begin VB.Label L4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   80
         Top             =   1320
         Width           =   360
      End
      Begin VB.Label L5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   79
         Top             =   1680
         Width           =   360
      End
      Begin VB.Label L6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   78
         Top             =   2040
         Width           =   360
      End
      Begin VB.Label L7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   77
         Top             =   2400
         Width           =   360
      End
      Begin VB.Label L8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   76
         Top             =   2760
         Width           =   360
      End
      Begin VB.Label L9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   75
         Top             =   3120
         Width           =   360
      End
      Begin VB.Label L1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   74
         Top             =   240
         Width           =   360
      End
   End
   Begin VB.TextBox txtpr 
      Height          =   615
      Left            =   480
      TabIndex        =   20
      Text            =   " "
      Top             =   1920
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtcoinalter 
      Height          =   375
      Left            =   2640
      TabIndex        =   19
      Text            =   " "
      Top             =   1320
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.TextBox txtexchange 
      Height          =   615
      Left            =   2280
      TabIndex        =   18
      Text            =   "0"
      Top             =   2640
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtdate 
      Height          =   495
      Left            =   360
      TabIndex        =   17
      Text            =   " "
      Top             =   3000
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtmainamtrec 
      Height          =   615
      Left            =   9840
      TabIndex        =   16
      Text            =   "0 "
      Top             =   960
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtmainamtpay 
      Height          =   615
      Left            =   9720
      TabIndex        =   15
      Text            =   "0"
      Top             =   1080
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtname 
      Height          =   375
      Left            =   9840
      TabIndex        =   14
      Text            =   " "
      Top             =   2760
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.TextBox txtmainamt 
      Height          =   495
      Left            =   9840
      TabIndex        =   13
      Text            =   "0 "
      Top             =   2160
      Visible         =   0   'False
      Width           =   1695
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
      TabIndex        =   107
      Top             =   360
      Width           =   90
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
      Left            =   6600
      TabIndex        =   12
      Top             =   7440
      Width           =   90
   End
End
Attribute VB_Name = "formcoin1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mainamt As Currency
Dim RE As rdoEnvironment
Dim RC As rdoConnection

Private Sub Command1_Click()
'On Error GoTo err

Dim rr1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3 As rdoResultset
Dim rr4 As rdoResultset
Dim rr5 As rdoResultset
Dim rr6 As rdoResultset
Dim rr7 As rdoResultset
Dim rr8 As rdoResultset
Dim rr9 As rdoResultset
Dim rr10 As rdoResultset
Dim rr11 As rdoResultset
If Val(tottot.Text) = Val(txtmainamt.Text) Then
If txtname.Text = "BROKER" Or txtname.Text = "frmrat" Or txtname.Text = "FRMEXTRA" Or txtname.Text = "frmentry" Or txtname.Text = "LOCKER-PAY" Then
'bal1000.Text = Val(bal1000.Text) - Val(tot1000.Text)
'bal500.Text = Val(bal500.Text) - Val(tot500.Text)
'bal100.Text = Val(bal100.Text) - Val(tot100.Text)
'bal50.Text = Val(bal50.Text) - Val(tot50.Text)
'bal10.Text = Val(bal10.Text) - Val(tot10.Text)
'bal20.Text = Val(bal20.Text) - Val(tot20.Text)
'bal5.Text = Val(bal5.Text) - Val(tot5.Text)
'bal2.Text = Val(bal2.Text) - Val(tot2.Text)
'bal1.Text = Val(bal1.Text) - Val(tot1.Text)
'bal50p.Text = Val(bal50p.Text) - Val(tot50p.Text)
'bal25p.Text = Val(bal25p.Text) - Val(tot25p.Text)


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

Set rr1 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot1000.Text) & ", num=num -" & msk1000.Text & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where slno=1")
Set rr2 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot500.Text) & ", num=num -" & msk500.Text & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where slno=2")
Set RR3 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot100.Text) & ", num=num -" & msk100.Text & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where slno=3")
Set rr4 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot50.Text) & ", num=num -" & msk50.Text & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where slno=4")
Set rr5 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot20.Text) & ", num=num -" & msk20.Text & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where slno=5")
Set rr6 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot10.Text) & ", num=num -" & msk10.Text & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where slno=6")
Set rr7 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot5.Text) & ", num=num -" & msk5.Text & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where slno=7")
Set rr8 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot2.Text) & ", num=num -" & msk2.Text & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where slno=8")
Set rr9 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot1.Text) & ", num=num -" & msk1.Text & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where slno=9")
Set rr10 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot50p.Text) & ", num=num -" & msk50p.Text & " , net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where slno=10")
Set rr11 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot25p.Text) & ", num=num -" & msk25p.Text & " , net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where slno=11")
'Unload Me
Call Clear
'MsgBox "ok"
ElseIf txtname.Text = "LOCKER-REC" Or txtname.Text = "frmsai" Or txtname.Text = "FRMPAY" Or txtname.Text = "frmchange" Then
'bal1000.Text = Val(bal1000.Text) + Val(tot1000.Text)
'bal500.Text = Val(bal500.Text) + Val(tot500.Text)
'bal100.Text = Val(bal100.Text) + Val(tot100.Text)
'bal50.Text = Val(bal50.Text) + Val(tot50.Text)
'bal10.Text = Val(bal10.Text) + Val(tot10.Text)
'bal20.Text = Val(bal20.Text) + Val(tot20.Text)
'bal5.Text = Val(bal5.Text) + Val(tot5.Text)
'bal2.Text = Val(bal2.Text) + Val(tot2.Text)
'bal1.Text = Val(bal1.Text) + Val(tot1.Text)
'bal50p.Text = Val(bal50p.Text) + Val(tot50p.Text)
'bal25p.Text = Val(bal25p.Text) + Val(tot25p.Text)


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

Set rr1 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & msk1000.Text & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where slno=1")
Set rr2 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & msk500.Text & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where slno=2")
Set RR3 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ", num=num +" & msk100.Text & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where slno=3")
Set rr4 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & msk50.Text & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where slno=4")
Set rr5 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & msk20.Text & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where slno=5")
Set rr6 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & msk10.Text & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where slno=6")
Set rr7 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & msk5.Text & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where slno=7")
Set rr8 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & msk2.Text & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where slno=8")
Set rr9 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & msk1.Text & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where slno=9")
Set rr10 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & msk50p.Text & " , net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where slno=10")
Set rr11 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & msk25p.Text & " , net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where slno=11")

Call Clear
End If
End If


If Val(tottot.Text) = Val(txtmainamtpay.Text) Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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

Set rr1 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot1000.Text) & ", num=num -" & Val(msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where slno=1")
Set rr2 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot500.Text) & ", num=num -" & Val(msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where slno=2")
Set RR3 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot100.Text) & ", num=num -" & Val(msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where slno=3")
Set rr4 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot50.Text) & ", num=num -" & Val(msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where slno=4")
Set rr5 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot20.Text) & ", num=num -" & Val(msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where slno=5")
Set rr6 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot10.Text) & ", num=num -" & Val(msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where slno=6")
Set rr7 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot5.Text) & ", num=num -" & Val(msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where slno=7")
Set rr8 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot2.Text) & ", num=num -" & Val(msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where slno=8")
Set rr9 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot1.Text) & ", num=num -" & Val(msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where slno=9")
Set rr10 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot50p.Text) & ",num=num -" & Val(msk50p.Text) & " , net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where slno=10")
Set rr11 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot25p.Text) & ", num=num -" & Val(msk25p.Text) & " , net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where slno=11")
'Unload Me
Call Clear
'MsgBox "Ok"
End If
End If

If Val(tottot.Text) = Val(txtmainamtrec.Text) Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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

Set rr1 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & msk1000.Text & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where slno=1")
Set rr2 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & msk500.Text & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where slno=2")
Set RR3 = RC.OpenResultset("update coin set  dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ",num=num +" & msk100.Text & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where slno=3")
Set rr4 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & msk50.Text & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where slno=4")
Set rr5 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & msk20.Text & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where slno=5")
Set rr6 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & msk10.Text & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where slno=6")
Set rr7 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & msk5.Text & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where slno=7")
Set rr8 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & msk2.Text & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where slno=8")
Set rr9 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & msk1.Text & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where slno=9")
Set rr10 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & msk50p.Text & " , net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where slno=10")
Set rr11 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & msk25p.Text & " , net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where slno=11")
'Unload Me
'MsgBox "Ok"
Call Clear

'Else
'MsgBox "wrong entry !!"
'msk1000.SetFocus
'tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)
'baltot.Text = Val(bal1000.Text) + Val(bal500.Text) + Val(bal100.Text) + Val(bal50.Text) + Val(bal20.Text) + Val(bal10.Text) + Val(bal5.Text) + Val(bal2.Text) + Val(bal1.Text) + Val(bal50p.Text) + Val(bal25p.Text)

End If
End If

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

'msk1000.ForeColor = &HFF8080
'msk500.ForeColor = &HFF8080
'msk100.ForeColor = &HFF8080
'msk50.ForeColor = &HFF8080
'msk20.ForeColor = &HFF8080
'msk10.ForeColor = &HFF8080
'msk5.ForeColor = &HFF8080
'msk2.ForeColor = &HFF8080
'msk1.ForeColor = &HFF8080
'msk50p.ForeColor = &HFF8080
'msk25p.ForeColor = &HFF8080
'msklock.ForeColor = &HFF8080
'
'tot1000.ForeColor = &HFF8080
'tot500.ForeColor = &HFF8080
'tot100.ForeColor = &HFF8080
'tot50.ForeColor = &HFF8080
'tot20.ForeColor = &HFF8080
'tot10.ForeColor = &HFF8080
'tot5.ForeColor = &HFF8080
'tot2.ForeColor = &HFF8080
'tot1.ForeColor = &HFF8080
'tot50p.ForeColor = &HFF8080
'tot25p.ForeColor = &HFF8080
'totlock.ForeColor = &HFF8080
'
'LL1.ForeColor = &HFF8080
'LL2.ForeColor = &HFF8080
'LL3.ForeColor = &HFF8080
'LL4.ForeColor = &HFF8080
'LL5.ForeColor = &HFF8080
'LL6.ForeColor = &HFF8080
'LL7.ForeColor = &HFF8080
'LL8.ForeColor = &HFF8080
'LL9.ForeColor = &HFF8080
'LL10.ForeColor = &HFF8080
'LL11.ForeColor = &HFF8080
'LL12.ForeColor = &HFF8080
'
'E1.ForeColor = &HFF8080
'E2.ForeColor = &HFF8080
'E3.ForeColor = &HFF8080
'E4.ForeColor = &HFF8080
'E5.ForeColor = &HFF8080
'E6.ForeColor = &HFF8080
'E7.ForeColor = &HFF8080
'E8.ForeColor = &HFF8080
'E9.ForeColor = &HFF8080
'E10.ForeColor = &HFF8080
'E11.ForeColor = &HFF8080
'E12.ForeColor = &HFF8080

Command1.Enabled = False
Command2.SetFocus
Exit Sub
err:
MsgBox err.Description, vbOKCancel
Command1.Enabled = False
Command2.SetFocus

End Sub
Private Sub coinalt()

Dim rr1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3 As rdoResultset
Dim rr4 As rdoResultset
Dim rr5 As rdoResultset
Dim rr6 As rdoResultset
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

Set rr1 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & msk1000.Text & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where slno=1")
Set rr2 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & msk500.Text & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where slno=2")
Set RR3 = RC.OpenResultset("update coin set  dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ",num=num +" & msk100.Text & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where slno=3")
Set rr4 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & msk50.Text & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where slno=4")
Set rr5 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & msk20.Text & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where slno=5")
Set rr6 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & msk10.Text & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where slno=6")
Set rr7 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & msk5.Text & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where slno=7")
Set rr8 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & msk2.Text & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where slno=8")
Set rr9 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & msk1.Text & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where slno=9")
Set rr10 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & msk50p.Text & " , net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where slno=10")
Set rr11 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & msk25p.Text & " , net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where slno=11")
'Unload Me
'MsgBox "Ok"

Call Clear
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

Set rr1 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot1000.Text) & ", num=num -" & Val(msk1000.Text) & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where slno=1")
Set rr2 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot500.Text) & ", num=num -" & Val(msk500.Text) & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where slno=2")
Set RR3 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot100.Text) & ", num=num -" & Val(msk100.Text) & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where slno=3")
Set rr4 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot50.Text) & ", num=num -" & Val(msk50.Text) & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where slno=4")
Set rr5 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot20.Text) & ", num=num -" & Val(msk20.Text) & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where slno=5")
Set rr6 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot10.Text) & ", num=num -" & Val(msk10.Text) & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where slno=6")
Set rr7 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot5.Text) & ", num=num -" & Val(msk5.Text) & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where slno=7")
Set rr8 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot2.Text) & ", num=num -" & Val(msk2.Text) & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where slno=8")
Set rr9 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot1.Text) & ", num=num -" & Val(msk1.Text) & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where slno=9")
Set rr10 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot50p.Text) & ",num=num -" & Val(msk50p.Text) & " , net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where slno=10")
Set rr11 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',pay=pay+" & Val(tot25p.Text) & ", num=num -" & Val(msk25p.Text) & " , net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where slno=11")
'Unload Me

Call Clear
'MsgBox "Ok"

Else
MsgBox "Please check your amount !!", vbOKOnly
msk1000.SetFocus
End If

End Sub
Private Sub coinexc()

Dim rr1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3 As rdoResultset
Dim rr4 As rdoResultset
Dim rr5 As rdoResultset
Dim rr6 As rdoResultset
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

Set rr1 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & msk1000.Text & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where slno=1")
Set rr2 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & msk500.Text & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where slno=2")
Set RR3 = RC.OpenResultset("update coin set  dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ",num=num +" & msk100.Text & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where slno=3")
Set rr4 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & msk50.Text & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where slno=4")
Set rr5 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & msk20.Text & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where slno=5")
Set rr6 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & msk10.Text & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where slno=6")
Set rr7 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & msk5.Text & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where slno=7")
Set rr8 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & msk2.Text & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where slno=8")
Set rr9 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & msk1.Text & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where slno=9")
Set rr10 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & msk50p.Text & " , net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where slno=10")
Set rr11 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & msk25p.Text & " , net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where slno=11")
'Unload Me
'MsgBox "Ok"
Call Clear
Else
MsgBox "Please check your amount !!", vbOKOnly
msk1000.SetFocus
End If

End Sub

Private Sub coinlocker()

Dim rr1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3 As rdoResultset
Dim rr4 As rdoResultset
Dim rr5 As rdoResultset
Dim rr6 As rdoResultset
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


Set rr1 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & msk1000.Text & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where slno=1")
Set rr2 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & msk500.Text & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where slno=2")
Set RR3 = RC.OpenResultset("update coin set  dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ",num=num +" & msk100.Text & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where slno=3")
Set rr4 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & msk50.Text & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where slno=4")
Set rr5 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & msk20.Text & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where slno=5")
Set rr6 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & msk10.Text & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where slno=6")
Set rr7 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & msk5.Text & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where slno=7")
Set rr8 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & msk2.Text & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where slno=8")
Set rr9 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & msk1.Text & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where slno=9")
Set rr10 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & msk50p.Text & " , net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where slno=10")
Set rr11 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & msk25p.Text & " , net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where slno=11")
Set RR12 = RC.OpenResultset("update coin set locker=locker+" & Val(msklock.Text) & "")


'Unload Me
'MsgBox "Ok"
Call Clear
Else
MsgBox "Please check your amount !!", vbOKOnly
msk1000.SetFocus
End If

End Sub

Private Sub Command1_GotFocus()
'Call NETTOTAL
If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then

If Val(msk25p.Text) > Val(t25p.Text) Then
MsgBox "WRONG ENTRY !!"
msk25p.SetFocus
End If
End If

If Val(txtmainamtpay.Text) > 0 Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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
Private Sub Clear()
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
Set A = RC.OpenResultset("update coin set num=0,total=0,rec=0,pay=0,net=0")
Unload Me

End Sub

Private Sub Command4_Click()
Dim rr1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3 As rdoResultset
Dim rr4 As rdoResultset
Dim rr5 As rdoResultset
Dim rr6 As rdoResultset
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

Set rr1 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1000.Text) & ", num=num +" & msk1000.Text & " ,net=" & Val(bal1000.Text) & " ,total=" & Val(tot1000.Text) & " where slno=1")
Set rr2 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot500.Text) & ", num=num +" & msk500.Text & " ,net=" & Val(bal500.Text) & " ,total=" & Val(tot500.Text) & " where slno=2")
Set RR3 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot100.Text) & ", num=num +" & msk100.Text & " ,net=" & Val(bal100.Text) & " ,total=" & Val(tot100.Text) & " where slno=3")
Set rr4 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50.Text) & ", num=num +" & msk50.Text & " ,net=" & Val(bal50.Text) & " ,total=" & Val(tot50.Text) & " where slno=4")
Set rr5 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot20.Text) & ", num=num +" & msk20.Text & " ,net=" & Val(bal20.Text) & " ,total=" & Val(tot20.Text) & " where slno=5")
Set rr6 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot10.Text) & ", num=num +" & msk10.Text & " ,net=" & Val(bal10.Text) & " ,total=" & Val(tot10.Text) & " where slno=6")
Set rr7 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot5.Text) & ", num=num +" & msk5.Text & " ,net=" & Val(bal5.Text) & " ,total=" & Val(tot5.Text) & " where slno=7")
Set rr8 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot2.Text) & ", num=num +" & msk2.Text & " ,net=" & Val(bal2.Text) & " ,total=" & Val(tot2.Text) & " where slno=8")
Set rr9 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot1.Text) & ", num=num +" & msk1.Text & " ,net=" & Val(bal1.Text) & " ,total=" & Val(tot1.Text) & " where slno=9")
Set rr10 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot50p.Text) & ", num=num +" & msk50p.Text & " , net=" & Val(bal50p.Text) & " ,total=" & Val(tot50p.Text) & " where slno=10")
Set rr11 = RC.OpenResultset("update coin set dat=" & "'" & txtdate.Text & "',rec=rec+" & Val(tot25p.Text) & ", num=num +" & msk25p.Text & " , net=" & Val(bal25p.Text) & " ,total=" & Val(tot25p.Text) & " where slno=11")

Call Clear
Set upd = RC.OpenResultset("update coin set rec=0,total=0")

End Sub

Private Sub Command5_Click()
Command3.Visible = True
Command4.Visible = True

End Sub

Private Sub Form_Load()
Dim rr1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3 As rdoResultset
Dim rr4 As rdoResultset
Dim rr5 As rdoResultset
Dim rr6 As rdoResultset
Dim rr7 As rdoResultset
Dim rr8 As rdoResultset
Dim rr9 As rdoResultset
Dim rr10 As rdoResultset
Dim rr11 As rdoResultset
Dim RR12 As rdoResultset

Dim dt As Date
Dim dat
Dim AB As rdoResultset
'Command2.Enabled = False

Set RE = rdoEnvironments(0)
Set RC = RE.OpenConnection("DSNKUBERA", rdDriverNoPrompt, False, "UID=KUBERA;pwd=KAT")

Command3.Visible = False
Command4.Visible = False



Set AB = RC.OpenResultset("select * from coin")
txtdate.Text = Format(Now, "dd-mmm-yy")

dt = AB("dat")
dat = Format(dt, "dd-mmm-yy")
txtloc = AB("locker")

If dat = txtdate.Text Then
Set rr1 = RC.OpenResultset("select * from coin where slno=1")
bal1000.Text = rr1("net")
t1000.Text = rr1("num")

Set rr2 = RC.OpenResultset("select * from coin where slno=2")
bal500.Text = rr2("num") * rr2("amt")

t500.Text = rr2("num")
Set RR3 = RC.OpenResultset("select * from coin where slno=3")
bal100.Text = RR3("num") * RR3("amt")
t100.Text = RR3("num")
Set rr4 = RC.OpenResultset("select * from coin where slno=4")
bal50.Text = rr4("num") * rr4("amt")
t50.Text = rr4("num")

Set rr5 = RC.OpenResultset("select * from coin where slno=5")
bal20.Text = rr5("num") * rr5("amt")
t20.Text = rr5("num")
Set rr6 = RC.OpenResultset("select * from coin where slno=6")
bal10.Text = rr6("num") * rr6("amt")
t10.Text = rr6("num")

Set rr7 = RC.OpenResultset("select * from coin where slno=7")
bal5.Text = rr7("num") * rr7("amt")
t5.Text = rr7("num")

Set rr8 = RC.OpenResultset("select * from coin where slno=8")
bal2.Text = rr8("num") * rr8("amt")
t2.Text = rr8("num")

Set rr9 = RC.OpenResultset("select * from coin where slno=9")
bal1.Text = rr9("num") * rr9("amt")
t1.Text = rr9("num")

Set rr10 = RC.OpenResultset("select * from coin where slno=10")
bal50p.Text = rr10("num") * 0.5
t50p.Text = rr10("num")

Set rr11 = RC.OpenResultset("select * from coin where slno=11")
bal25p.Text = rr11("num") * 1
t25p.Text = rr11("num")

Set RR12 = RC.OpenResultset("select * from coin")
ballock.Text = Val(RR12("locker"))


baltot.Text = Val(bal1000.Text) + Val(bal500.Text) + Val(bal100.Text) + Val(bal50.Text) + Val(bal20.Text) + Val(bal10.Text) + Val(bal5.Text) + Val(bal2.Text) + Val(bal1.Text) + Val(bal50p.Text) + Val(bal25p.Text)
ElseIf txtdate.Text <> dat Then
Dim ob, CB, pay, REC
Dim ss As rdoResultset
Dim bal As rdoResultset
Dim upd As rdoResultset
Dim sr As rdoResultset
Dim sp As rdoResultset

Set ss = RC.OpenResultset("select * from coin")
Set sr = RC.OpenResultset("select sum(rec) as rec from coin")
Set sp = RC.OpenResultset("select sum(pay) as pay from coin")
ob = ss("ob") + sr("rec") - sp("pay")
Set bal = RC.OpenResultset("select sum(net) as net from coin")
CB = bal("net")
Set upd = RC.OpenResultset("update coin set ob=" & Val(ob) & ",rec1=" & sr("rec") & ",pay1=" & sp("pay") & ",rec=0,pay=0,cb=" & CB & "")
Set rr1 = RC.OpenResultset("select * from coin where slno=1")
bal1000.Text = rr1("net")
t1000.Text = rr1("num")

Set rr2 = RC.OpenResultset("select * from coin where slno=2")
bal500.Text = rr2("net")
t500.Text = rr2("num")
Set RR3 = RC.OpenResultset("select * from coin where slno=3")
bal100.Text = RR3("net")
t100.Text = RR3("num")
Set rr4 = RC.OpenResultset("select * from coin where slno=4")
bal50.Text = rr4("net")
t50.Text = rr4("num")

Set rr5 = RC.OpenResultset("select * from coin where slno=5")
bal20.Text = rr5("net")
t20.Text = rr5("num")
Set rr6 = RC.OpenResultset("select * from coin where slno=6")
bal10.Text = rr6("net")
t10.Text = rr6("num")

Set rr7 = RC.OpenResultset("select * from coin where slno=7")
bal5.Text = rr7("net")
t5.Text = rr7("num")

Set rr8 = RC.OpenResultset("select * from coin where slno=8")
bal2.Text = rr8("net")
t2.Text = rr8("num")

Set rr9 = RC.OpenResultset("select * from coin where slno=9")
bal1.Text = rr9("net")
t1.Text = rr9("num")

Set rr10 = RC.OpenResultset("select * from coin where slno=10")
bal50p.Text = rr10("net")
t50p.Text = rr10("num")

Set rr11 = RC.OpenResultset("select * from coin where slno=11")
bal25p.Text = rr11("net")
t25p.Text = rr11("num")
baltot.Text = Val(bal1000.Text) + Val(bal500.Text) + Val(bal100.Text) + Val(bal50.Text) + Val(bal20.Text) + Val(bal10.Text) + Val(bal5.Text) + Val(bal2.Text) + Val(bal1.Text) + Val(bal50p.Text) + Val(bal25p.Text)

End If
'L1.ForeColor = &HFF8080
'L1.ForeColor = &HFF8080
'L2.ForeColor = &HFF8080
'L3.ForeColor = &HFF8080
'L4.ForeColor = &HFF8080
'L5.ForeColor = &HFF8080
'L6.ForeColor = &HFF8080
'L7.ForeColor = &HFF8080
'L8.ForeColor = &HFF8080
'L9.ForeColor = &HFF8080
'L10.ForeColor = &HFF8080
'L11.ForeColor = &HFF8080
'
't1000.ForeColor = &HFFC0FF
't500.ForeColor = &HFFC0FF
't100.ForeColor = &HFFC0FF
't50.ForeColor = &HFFC0FF
't20.ForeColor = &HFFC0FF
't10.ForeColor = &HFFC0FF
't5.ForeColor = &HFFC0FF
't2.ForeColor = &HFFC0FF
't1.ForeColor = &HFFC0FF
't50p.ForeColor = &HFFC0FF
't25p.ForeColor = &HFFC0FF

'
'
'txt1000.ForeColor = &HFF8080
'txt500.ForeColor = &HFF8080
'txt100.ForeColor = &HFF8080
'txt50.ForeColor = &HFF8080
'txt20.ForeColor = &HFF8080
'txt10.ForeColor = &HFF8080
'txt5.ForeColor = &HFF8080
'txt2.ForeColor = &HFF8080
'txt1.ForeColor = &HFF8080
'txt50p.ForeColor = &HFF8080
'txt25p.ForeColor = &HFF8080
'
'bal1000.ForeColor = &HFFC0FF
'bal500.ForeColor = &HFFC0FF
'bal100.ForeColor = &HFFC0FF
'bal50.ForeColor = &HFFC0FF
'bal20.ForeColor = &HFFC0FF
'bal10.ForeColor = &HFFC0FF
'bal5.ForeColor = &HFFC0FF
'bal2.ForeColor = &HFFC0FF
'bal1.ForeColor = &HFFC0FF
'bal50p.ForeColor = &HFFC0FF
'bal25p.ForeColor = &HFFC0FF
'
'
'
'msk1000.ForeColor = &HFF8080
'msk500.ForeColor = &HFF8080
'msk100.ForeColor = &HFF8080
'msk50.ForeColor = &HFF8080
'msk20.ForeColor = &HFF8080
'msk10.ForeColor = &HFF8080
'msk5.ForeColor = &HFF8080
'msk2.ForeColor = &HFF8080
'msk1.ForeColor = &HFF8080
'msk50p.ForeColor = &HFF8080
'msk25p.ForeColor = &HFF8080
'
'tot1000.ForeColor = &HFF8080
'tot500.ForeColor = &HFF8080
'tot100.ForeColor = &HFF8080
'tot50.ForeColor = &HFF8080
'tot20.ForeColor = &HFF8080
'tot10.ForeColor = &HFF8080
'tot5.ForeColor = &HFF8080
'tot2.ForeColor = &HFF8080
'tot1.ForeColor = &HFF8080
'tot50p.ForeColor = &HFF8080
'tot25p.ForeColor = &HFF8080
'
'LL1.ForeColor = &HFF8080
'LL2.ForeColor = &HFF8080
'LL3.ForeColor = &HFF8080
'LL4.ForeColor = &HFF8080
'LL5.ForeColor = &HFF8080
'LL6.ForeColor = &HFF8080
'LL7.ForeColor = &HFF8080
'LL8.ForeColor = &HFF8080
'LL9.ForeColor = &HFF8080
'LL10.ForeColor = &HFF8080
'LL11.ForeColor = &HFF8080
'
'E1.ForeColor = &HFF8080
'E2.ForeColor = &HFF8080
'E3.ForeColor = &HFF8080
'E4.ForeColor = &HFF8080
'E5.ForeColor = &HFF8080
'E6.ForeColor = &HFF8080
'E7.ForeColor = &HFF8080
'E8.ForeColor = &HFF8080
'E9.ForeColor = &HFF8080
'E10.ForeColor = &HFF8080
'E11.ForeColor = &HFF8080

End Sub

Private Sub Form_Unload(Cancel As Integer)
If txtname.Text = "frmchange" Then
FRMCHANGE.Show
ElseIf txtname.Text = "frmsai" Then
frmsai.Show
ElseIf txtname.Text = "frmentry" Then
frmentry.Show
ElseIf txtname.Text = "FRMEXTRA" Or txtname.Text = "FRMPAY" Then
FRMPAY.Show
ElseIf txtname.Text = "frmmis" Then
'frmmis.CBOCODE.SetFocus
frmmis.Show
ElseIf txtname.Text = "frmbank" Then
frmbank.Show
ElseIf txtname.Text = "BROKER" Then
frmbrokerdet.Show
End If
End Sub

Private Sub msk1_GotFocus()
'L9.ForeColor = &H800000
'msk1.ForeColor = &H800000
'LL9.ForeColor = &H800000
'tot1.ForeColor = &H800000
'E9.ForeColor = &H800000
't1.ForeColor = &H800000
'bal1.ForeColor = &H800000
'txt1.ForeColor = &H800000

End Sub

Private Sub msk1_LostFocus()
If msk1.Text = "" Then
msk1.Text = "0"

End If
If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then

If Val(msk1.Text) > Val(t1.Text) Then
MsgBox "WRONG ENTRY !!"
msk1.SetFocus
End If
End If

If Val(txtmainamtpay.Text) > 0 Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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
'L6.ForeColor = &H800000
'msk10.ForeColor = &H800000
'LL6.ForeColor = &H800000
'tot10.ForeColor = &H800000
'E6.ForeColor = &H800000
't10.ForeColor = &H800000
'bal10.ForeColor = &H800000
'txt10.ForeColor = &H800000

End Sub

Private Sub msk10_LostFocus()
If msk10.Text = "" Then
msk10.Text = "0"
End If
If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then

If Val(msk10.Text) > Val(t10.Text) Then
MsgBox "WRONG ENTRY !!"
msk10.SetFocus
End If
End If


If Val(txtmainamtpay.Text) > 0 Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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
'L3.ForeColor = &H800000
'msk100.ForeColor = &H800000
'LL3.ForeColor = &H800000
'tot100.ForeColor = &H800000
'E3.ForeColor = &H800000
't100.ForeColor = &H800000
'bal100.ForeColor = &H800000
'txt100.ForeColor = &H800000

End Sub

Private Sub msk100_LostFocus()
If msk100.Text = "" Then
msk100.Text = "0"
End If

If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then
If Val(msk100.Text) > Val(t100.Text) Then
MsgBox "WRONG ENTRY !!"
msk100.SetFocus
End If
End If
If Val(txtmainamtpay.Text) > 0 Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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
'L1.ForeColor = &H800000
'msk1000.ForeColor = &H800000
'LL1.ForeColor = &H800000
'tot1000.ForeColor = &H800000
'E1.ForeColor = &H800000
't1000.ForeColor = &H800000
'bal1000.ForeColor = &H800000
'txt1000.ForeColor = &H800000



If Val(txtmainamt.Text) > 0 Then
Text1.Text = Val(txtmainamt.Text)
ElseIf Val(txtmainamtpay.Text) > 0 Then
Text1.Text = Val(txtmainamtpay.Text)
ElseIf Val(txtmainamtrec.Text) > 0 Then
Text1.Text = Val(txtmainamtrec.Text)
End If

End Sub

Private Sub msk1000_LostFocus()
If msk1000.Text = "" Then
msk1000.Text = "0"
End If

If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then
If Val(msk1000.Text) > Val(t1000.Text) Then
MsgBox "WRONG ENTRY !!"
msk1000.Text = ""
msk1000.SetFocus
End If
End If

If Val(txtmainamtpay.Text) > 0 Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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
'L8.ForeColor = &H800000
'msk2.ForeColor = &H800000
'LL8.ForeColor = &H800000
'tot2.ForeColor = &H800000
'E8.ForeColor = &H800000
't2.ForeColor = &H800000
'bal2.ForeColor = &H800000
'txt2.ForeColor = &H800000

End Sub

Private Sub msk2_LostFocus()
If msk2.Text = "" Then
msk2.Text = "0"

End If
If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then
If Val(msk2.Text) > Val(t2.Text) Then
MsgBox "WRONG ENTRY !!"
msk2.SetFocus
End If
End If
If Val(txtmainamtpay.Text) > 0 Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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
'L5.ForeColor = &H800000
'msk20.ForeColor = &H800000
'LL5.ForeColor = &H800000
'tot20.ForeColor = &H800000
'E5.ForeColor = &H800000
't20.ForeColor = &H800000
'bal20.ForeColor = &H800000
'txt20.ForeColor = &H800000

End Sub

Private Sub msk20_LostFocus()
If msk20.Text = "" Then
msk20.Text = "0"
End If
If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then

If Val(msk20.Text) > Val(t20.Text) Then
MsgBox "WRONG ENTRY !!"
msk20.SetFocus
End If
End If
 If Val(txtmainamtpay.Text) > 0 Then
 If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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
'L11.ForeColor = &H800000
'msk25p.ForeColor = &H800000
'LL11.ForeColor = &H800000
'tot25p.ForeColor = &H800000
'E11.ForeColor = &H800000
't25p.ForeColor = &H800000
'bal25p.ForeColor = &H800000
'txt25p.ForeColor = &H800000

End Sub

Private Sub msk25p_LostFocus()
If msk25p.Text = "" Then
msk25p.Text = "0"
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
'L7.ForeColor = &H800000
'msk5.ForeColor = &H800000
'LL7.ForeColor = &H800000
'tot5.ForeColor = &H800000
'E7.ForeColor = &H800000
't5.ForeColor = &H800000
'bal5.ForeColor = &H800000
'txt5.ForeColor = &H800000

End Sub

Private Sub msk5_LostFocus()
If msk5.Text = "" Then
msk5.Text = "0"
End If
If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then

If Val(msk5.Text) > Val(t5.Text) Then
MsgBox "WRONG ENTRY !!"
msk5.SetFocus
End If
End If

If Val(txtmainamtpay.Text) > 0 Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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
'L4.ForeColor = &H800000
'msk50.ForeColor = &H800000
'LL4.ForeColor = &H800000
'tot50.ForeColor = &H800000
'E4.ForeColor = &H800000
't50.ForeColor = &H800000
'bal50.ForeColor = &H800000
'txt50.ForeColor = &H800000

End Sub

Private Sub msk50_LostFocus()
If msk50.Text = "" Then
msk50.Text = "0"
End If
If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then
If Val(msk50.Text) > Val(t50.Text) Then
MsgBox "WRONG ENTRY !!"
msk50.SetFocus
End If
End If

If Val(txtmainamtpay.Text) > 0 Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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
'L2.ForeColor = &H800000
'msk500.ForeColor = &H800000
'LL2.ForeColor = &H800000
'tot500.ForeColor = &H800000
'E2.ForeColor = &H800000
't500.ForeColor = &H800000
'bal500.ForeColor = &H800000
'txt500.ForeColor = &H800000

End Sub

Private Sub msk500_LostFocus()
If msk500.Text = "" Then
msk500.Text = "0"
End If
If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then
If Val(msk500.Text) > Val(t500.Text) Then
MsgBox "WRONG ENTRY !!"
msk500.SetFocus
End If
End If


If Val(txtmainamtpay.Text) > 0 Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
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
'L10.ForeColor = &H800000
'msk50p.ForeColor = &H800000
'LL10.ForeColor = &H800000
'tot50p.ForeColor = &H800000
'E10.ForeColor = &H800000
't50p.ForeColor = &H800000
'bal50p.ForeColor = &H800000
'txt50p.ForeColor = &H800000

End Sub

Private Sub msk50p_LostFocus()
If msk50p.Text = "" Then
msk50p.Text = "0"
End If
If txtname.Text = "frmrat" Or txtname.Text = "frmentry" Or txtname.Text = "FRMEXTRA" Then

If Val(msk50p.Text) > Val(t50p.Text) Then
MsgBox "WRONG ENTRY !!"
msk50p.SetFocus
End If
End If
If Val(txtmainamtpay.Text) > 0 Then
If txtname.Text = "frmmis" Or txtname.Text = "frmbank" Or txtname.Text = "frmduedet" Then
If Val(msk50p.Text) > Val(t50p.Text) Then
MsgBox "WRONG ENTRY !!"
msk50p.Text = ""
msk50p.SetFocus
End If
End If
End If
If formcoin.RP.Caption = "Receipt" Then
bal50p.Text = (Val(t50p.Text) + Val(msk50p.Text)) * 0.5
Else
bal50p.Text = (Val(t50p.Text) - Val(msk50p.Text)) * 0.5
End If
tot50p.Text = 0.5 * Val(msk50p.Text)

'Call NETTOTAL
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)

End Sub

Private Sub msklock_GotFocus()
'L12.ForeColor = &H800000
'msklock.ForeColor = &H800000
'LL12.ForeColor = &H800000
'totlock.ForeColor = &H800000
'E12.ForeColor = &H800000
'tlock.ForeColor = &H800000
'ballock.ForeColor = &H800000
'txtlock.ForeColor = &H800000
End Sub

Private Sub msklock_LostFocus()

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
tottot.Text = Val(tot1000.Text) + Val(tot500.Text) + Val(tot100.Text) + Val(tot50.Text) + Val(tot20.Text) + Val(tot10.Text) + Val(tot5.Text) + Val(tot2.Text) + Val(tot1.Text) + Val(tot50p.Text) + Val(tot25p.Text)

End Sub

Private Sub NETTOTAL()
baltot.Text = Val(totlock.Text) + Val(bal1000.Text) + Val(bal500.Text) + Val(bal100.Text) + Val(bal50.Text) + Val(bal20.Text) + Val(bal10.Text) + Val(bal5.Text) + Val(bal2.Text) + Val(bal1.Text) + Val(bal50p.Text) + Val(bal25p.Text)

End Sub

Private Sub totlock_GotFocus()
Command1.Enabled = True
End Sub

