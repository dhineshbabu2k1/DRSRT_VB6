VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMDUEBYREC 
   BackColor       =   &H00C0E0FF&
   Caption         =   "DUE BY RECEIPT"
   ClientHeight    =   10200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15195
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   12
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   10200
   ScaleWidth      =   15195
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.TextBox TXTINTPER 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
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
      Height          =   375
      Left            =   8160
      Locked          =   -1  'True
      TabIndex        =   55
      TabStop         =   0   'False
      Top             =   1080
      Width           =   6615
   End
   Begin VB.TextBox TXTAREA1 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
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
      Height          =   375
      Left            =   8160
      Locked          =   -1  'True
      TabIndex        =   53
      TabStop         =   0   'False
      Top             =   600
      Width           =   6615
   End
   Begin VB.TextBox TXTROOT 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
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
      Height          =   375
      Left            =   8160
      Locked          =   -1  'True
      TabIndex        =   51
      TabStop         =   0   'False
      Top             =   120
      Width           =   6615
   End
   Begin VB.TextBox TXTgr 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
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
      Height          =   375
      Left            =   240
      Locked          =   -1  'True
      TabIndex        =   47
      TabStop         =   0   'False
      Top             =   1080
      Width           =   6615
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00000080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4455
      Left            =   15360
      TabIndex        =   36
      Top             =   0
      Width           =   5055
      Begin VB.TextBox TXTAMT 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   2760
         Width           =   1815
      End
      Begin VB.TextBox TXTINT 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   3600
         Width           =   1815
      End
      Begin VB.TextBox TXTAREA 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   360
         Width           =   2655
      End
      Begin VB.TextBox TXTTYPE 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   1920
         Width           =   2175
      End
      Begin VB.TextBox TXTDET 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   1200
         Width           =   2415
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   480
         Index           =   5
         Left            =   240
         TabIndex        =   46
         Top             =   2760
         Width           =   1950
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "INT :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   480
         Index           =   6
         Left            =   240
         TabIndex        =   45
         Top             =   3720
         Width           =   855
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DETAILS :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   480
         Index           =   9
         Left            =   240
         TabIndex        =   42
         Top             =   1200
         Width           =   1815
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TYPE :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   480
         Index           =   10
         Left            =   240
         TabIndex        =   41
         Top             =   1920
         Width           =   1110
      End
      Begin VB.Label A 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AREA :"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   480
         Index           =   2
         Left            =   240
         TabIndex        =   40
         Top             =   360
         Width           =   1230
      End
   End
   Begin VB.TextBox TXTNAME 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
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
      Left            =   360
      Locked          =   -1  'True
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   600
      Width           =   6735
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Left            =   240
      TabIndex        =   16
      Top             =   3480
      Width           =   14760
      Begin VB.TextBox TXTTTODT 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   4560
         Locked          =   -1  'True
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   1080
         Width           =   2295
      End
      Begin VB.TextBox TXTTFROMDT 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   4560
         Locked          =   -1  'True
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   360
         Width           =   2295
      End
      Begin VB.TextBox TXTTOLDINT 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   8160
         Locked          =   -1  'True
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   450
         Width           =   1815
      End
      Begin VB.TextBox TXTTTOTINT 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   11520
         Locked          =   -1  'True
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   1080
         Width           =   2655
      End
      Begin VB.TextBox TXTTTOTAL 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00800000&
         Height          =   495
         Left            =   11520
         Locked          =   -1  'True
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   330
         Width           =   2655
      End
      Begin VB.TextBox TXTTDAYS 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   960
         Width           =   1815
      End
      Begin VB.TextBox TXTTNEWINT 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   8160
         Locked          =   -1  'True
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   1170
         Width           =   1815
      End
      Begin VB.TextBox TXTTAMT 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TO DATE"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   270
         Index           =   15
         Left            =   3360
         TabIndex        =   32
         Top             =   1050
         Width           =   915
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "FROM DT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   270
         Index           =   14
         Left            =   3360
         TabIndex        =   30
         Top             =   330
         Width           =   960
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DAYS"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   270
         Index           =   13
         Left            =   600
         TabIndex        =   28
         Top             =   1050
         Width           =   570
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TOT INT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   270
         Index           =   12
         Left            =   10200
         TabIndex        =   26
         Top             =   1020
         Width           =   855
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL  AMOUNT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   660
         Index           =   8
         Left            =   10200
         TabIndex        =   24
         Top             =   240
         Width           =   1380
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OLD INT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   270
         Index           =   7
         Left            =   6960
         TabIndex        =   22
         Top             =   420
         Width           =   870
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NEW INT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   270
         Index           =   4
         Left            =   6960
         TabIndex        =   20
         Top             =   1140
         Width           =   900
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT "
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   270
         Index           =   3
         Left            =   240
         TabIndex        =   18
         Top             =   360
         Width           =   1005
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   240
      TabIndex        =   13
      Top             =   1440
      Width           =   14775
      Begin VB.CommandButton Command6 
         BackColor       =   &H00FFC0C0&
         Caption         =   "&PRINT"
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
         Left            =   3840
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   56
         Top             =   1560
         Width           =   1095
      End
      Begin VB.TextBox TXTINTAMT 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   615
         Left            =   7680
         TabIndex        =   6
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox TXTACNO 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   615
         Left            =   240
         TabIndex        =   0
         Top             =   600
         Width           =   1815
      End
      Begin VB.CommandButton Command5 
         BackColor       =   &H00FFC0C0&
         Caption         =   "MODIFY"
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
         Left            =   12360
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   1560
         Width           =   1095
      End
      Begin VB.CommandButton Command4 
         BackColor       =   &H00C0C0FF&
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
         Height          =   495
         Left            =   7200
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1560
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton Command3 
         BackColor       =   &H00FFC0C0&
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
         Height          =   495
         Left            =   9600
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1560
         Width           =   1095
      End
      Begin VB.TextBox TXTDETAIL 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   540
         Left            =   9240
         TabIndex        =   4
         Top             =   600
         Width           =   4455
      End
      Begin VB.CommandButton CMDEXIT 
         BackColor       =   &H00FFC0C0&
         Caption         =   "E&XIT"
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
         Left            =   5640
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1560
         Width           =   1095
      End
      Begin VB.CommandButton CMDOK 
         BackColor       =   &H00FFC0C0&
         Caption         =   "&SAVE"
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
         Left            =   2040
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1560
         Width           =   1095
      End
      Begin VB.TextBox TXTREC 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   615
         Left            =   6240
         TabIndex        =   5
         Top             =   600
         Width           =   1335
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00FFC0C0&
         Caption         =   "RECEIPT"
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
         Left            =   240
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1560
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00FFC0C0&
         Caption         =   "DETAILS"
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
         Left            =   4440
         MaskColor       =   &H00FFFFC0&
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   600
         Width           =   975
      End
      Begin MSMask.MaskEdBox TXTDATE 
         Height          =   615
         Left            =   2280
         TabIndex        =   1
         Top             =   600
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1085
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   192
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Palatino Linotype"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##-???-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "INTEREST"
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
         Index           =   17
         Left            =   7800
         TabIndex        =   50
         Top             =   240
         Width           =   1005
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ACNO :"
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
         Index           =   2
         Left            =   600
         TabIndex        =   49
         Top             =   240
         Width           =   720
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "MESSAGE :"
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
         Height          =   375
         Index           =   18
         Left            =   10200
         TabIndex        =   48
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PAYMENT :"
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
         Index           =   16
         Left            =   6240
         TabIndex        =   35
         Top             =   240
         Width           =   1125
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DATE :"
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
         Index           =   1
         Left            =   2880
         TabIndex        =   14
         Top             =   240
         Width           =   675
      End
   End
   Begin MSAdodcLib.Adodc AD 
      Height          =   495
      Left            =   6600
      Top             =   8160
      Visible         =   0   'False
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   873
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
      Connect         =   "DSN=DSNRT"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "DSNRT"
      OtherAttributes =   ""
      UserName        =   "RT"
      Password        =   "SAI_BABA"
      RecordSource    =   "DUEBYREC"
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
   Begin MSDataGridLib.DataGrid DUEGRID 
      Bindings        =   "FRMDUEBYREC.frx":0000
      Height          =   4815
      Left            =   360
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   5280
      Width           =   14775
      _ExtentX        =   26061
      _ExtentY        =   8493
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777215
      ForeColor       =   8388863
      HeadLines       =   1
      RowHeight       =   22
      FormatLocked    =   -1  'True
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
      ColumnCount     =   9
      BeginProperty Column00 
         DataField       =   "REPDT"
         Caption         =   "REPDT"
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
         DataField       =   "REC"
         Caption         =   "REC"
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
      BeginProperty Column03 
         DataField       =   "TOTAL"
         Caption         =   "TOTAL"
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
      BeginProperty Column05 
         DataField       =   "BALINT"
         Caption         =   "BALINT"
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
      BeginProperty Column07 
         DataField       =   "BAL"
         Caption         =   "BAL"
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
            ColumnWidth     =   1590.236
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1395.213
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1379.906
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1365.165
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1140.095
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1665.071
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1409.953
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   2984.882
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "INT % :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   270
      Index           =   20
      Left            =   7440
      TabIndex        =   54
      Top             =   1080
      Width           =   705
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "AREA :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   270
      Index           =   19
      Left            =   7440
      TabIndex        =   52
      Top             =   600
      Width           =   660
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ROOT :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   270
      Index           =   11
      Left            =   7440
      TabIndex        =   34
      Top             =   120
      Width           =   705
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DUE BY RECEIPT"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   540
      Index           =   0
      Left            =   360
      TabIndex        =   12
      Top             =   0
      Width           =   4035
   End
End
Attribute VB_Name = "FRMDUEBYREC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CMD As Command
Private Sub cmdexit_Click()
Unload Me

End Sub
'Private Sub billsetting()
'BILLACTYPE = ""
'BILLACNO = ""
'BILLTYPE = ""
'BILLNAME = ""
'BILLADDR = ""
'BILLHEAD = ""
'billamount = ""
'
'
'BILLACTYPE = "DUEBY REC"
'BILLACNO = TXTACNO.Text
'BILLTYPE = ""
'BILLNAME = TXTNAME.Text
'BILLADDR = TXTAREA.Text
'BILLHEAD = "DUEBY RECEIPT"
'billamount = Val(TXTREC.Text)
''Call AMTINWORDS.amtcal
''Call MDLBILL.BILLGEN
'End Sub

'Private Sub COINDET()
'''FORMCOIN.txtmainamt = 0
'''FORMCOIN.Text1.Text = Val(TXTREC.Text)
'''FORMCOIN.txtmainamt.Text = Val(TXTREC.Text)
'''FORMCOIN.TXTACNO.Text = TXTACNO.Text
'''FORMCOIN.TXTTYPE.Text = "DUEBY"
'''FORMCOIN.TXTPAR.Text = "DUEBY"
'''FORMCOIN.TXTNAME = "DUEBY REC"
'''FORMCOIN.RP.Caption = "Payment"
'End Sub


Private Sub PRN()
VOUAMOUNT = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
VOUNAME = TXTNAME.Text
VOUPAR = TXTDETAIL.Text
VOUACNO = TXTACNO.Text
VOUTYPE = "DUEBY"
VOUADDR = TXTAREA.Text
VOUDATE = TXTDATE.Text
Call VOUBILL.PRNBILL
End Sub



Private Sub BILLPRN()
BILLAMT = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
BILLNAME = " " & TXTNAME.Text & " "
BILLPAR = "DUEBY AMT"
BILLACNO = TXTACNO.Text
BILLTYPE = "DUEBY"
BILLADDR = TXTAREA.Text

BILLDATE = TXTDATE.Text
Call VOUBILL.PRNBILL
End Sub
Private Sub cmdok_Click()
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim INS1 As rdoResultset
Dim BAL As rdoResultset
Dim TBAL
Dim DAY As rdoResultset
Dim A, B, C
Dim bi, IP
Dim rec
Dim BA, TOTBAL
BA = 0
'If Val(TXTTAMT.Text) > 0 Then
'Call billsetting
'Call COINDET
Call BILLPRN

Set INS1 = RCC.OpenResultset("select max(slno) as slno from dueBYREC")
If INS1("slno") <> "" Then
SL1 = INS1("slno") + 1
Else
SL1 = 1
End If
Set BAL = RCC.OpenResultset("select bal from duebyrec WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='DUEBY' and csts='C'")
If BAL("bal") <> "" Then
TBAL = BAL("bal")
Else
TBAL = 0
End If

'If Val(TXTREC.Text) > 0 Then
'REC = Val(TXTREC.Text)
'Set RR = RCC.OpenResultset("UPDATE DUEBYREC SET CSTS='F' WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='DUEBY'")
'If Val(REC) >= Val(TXTTTOTINT.Text) Then
'REC = Val(TXTREC.Text) - Val(TXTTTOTINT.Text)
'BI = 0
'IP = Val(TXTTTOTINT.Text)
'ElseIf Val(REC) < Val(TXTTTOTINT.Text) Then
'BI = Val(TXTTTOTINT.Text) - Val(REC)
'IP = Val(REC)
'REC = 0
'End If
'
'If Val(REC) > 0 Then
'BA = Val(TXTTAMT.Text) - Val(REC)
'TOTBAL = Val(BA) + Val(BI)
'Else
'BA = Val(TXTTAMT.Text)
'TOTBAL = Val(BA) + Val(BI)
'End If
'



rec = Val(TXTREC.Text)
Set rr = RCC.OpenResultset("UPDATE DUEBYREC SET CSTS='F' WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='DUEBY'")
If Val(TXTINTAMT.Text) > 0 Then
If Val(TXTINTAMT.Text) <= Val(TXTTTOTINT.Text) Then
bi = Val(TXTTTOTINT.Text) - Val(TXTINTAMT.Text)
IP = Val(TXTINTAMT.Text)

Else
bi = Val(TXTTNEWINT.Text) + Val(TXTTOLDINT.Text)
IP = 0
End If
Else
bi = Val(TXTTNEWINT.Text) + Val(TXTTOLDINT.Text)
IP = 0

End If
' Val(TXTREC.Text) > 0 Then
'If Val(REC) > 0 Then
BA = Val(TXTTAMT.Text) - Val(rec)
TOTBAL = Val(BA) + Val(bi)
'End If
'End If


Set RR1 = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & SL1 & "," & Val(TXTACNO.Text) & ",'DUEBY'," & Val(BA) & "," & Val(TXTINT.Text) & ",'" & TXTTFROMDT.Text & "'," & Val(TXTREC.Text) & ",'" & TXTDATE.Text & "'," & Val(TXTTDAYS.Text) & "," & bi & "," & IP & "," & TOTBAL & ",'T','" & TXTNAME.Text & "','C',0," & TBAL & ",0," & TBAL & "," & Val(BA) & ",'" & TXTDETAIL.Text & "')")
If IP > 0 Then
BMA = 0
'Call PRN
Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'DUEBY',0,'" & TXTNAME.Text & "'," & SLBL & ",0," & Val(IP) & ",'" & fmlogin.txtUser.Text & "','DUEBY INT','" & TXTDATE.Text & "','E AND C A/C','INT PAID')")
End If
If Val(rec) > 0 Then
'Call PRN
Set DAY = RCC.OpenResultset("insert into daybook values (" & Val(TXTACNO.Text) & ",'DUEBY',0,'" & TXTNAME.Text & "'," & SLBL & ",0," & Val(rec) & ",'" & fmlogin.txtUser.Text & "','" & TXTDETAIL.Text & "','" & TXTDATE.Text & "','DUEBY A/C','DUEBY A/C')")
End If
formcoin.txtmainamt.Text = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
formcoin.Text1.Text = Val(TXTREC.Text) + Val(TXTINTAMT.Text)
formcoin.RP.Caption = "Payment"



'Call grid
Command1_Click
TXTREC.Text = 0
'Else
'MsgBox "PLEASE ENTER RECEIPT VALUE !!", vbOKOnly, "ERROR "
'TXTREC.SetFocus
'End If
formcoin.Show 1
'Else
'MsgBox "NO BALANCE !!"
'cmdok.Enabled = False
'End If

End Sub

Private Sub Command1_Click()
On Error Resume Next

Dim rr As rdoResultset
Dim A, B, C, D, e
Dim act
Dim ADT As Date
Dim RR1 As rdoResultset
Dim u, V, w
Dim TDT As Date
Dim X, Y, Z
Dim uu As rdoResultset

Set uu = RCC.OpenResultset("select max(slno) as sl from duebyrec where acno=" & Val(TXTACNO.Text) & " ")

Set rr = RCC.OpenResultset("SELECT * FROM DUEBYREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND slno=" & uu("sl") & "")
act = rr("ACTAMT")
ADT = Format(rr("REPDT"), "DD-MMM-YY")
TDT = TXTDATE.Text
D = DateDiff("D", ADT, TDT)
X = 12
Y = 30
Z = 100
A = X * Y * Z
B = 12 * Val(TXTINT.Text)
C = B / A
e = Val(act) * C * D
TXTTDAYS.Text = D
TXTTNEWINT.Text = e
TXTTAMT.Text = act
Set RR1 = RCC.OpenResultset("SELECT BALINT FROM DUEBYREC WHERE ACNO=" & Val(TXTACNO.Text) & " and cSTS='C'")
'If RR1("INTPAID") <> "" Then
'U = RR1("INTPAID")
'Else
'U = O
'End If

If RR1("BALINT") <> "" Then
V = RR1("BALINT")
Else
V = O
End If
w = V - u
TXTTOLDINT.Text = Round(V)
TXTTFROMDT.Text = Format(ADT, "DD-MMM-YY")
TXTTTODT.Text = Format(TDT, "DD-MMM-YY")
TXTTTOTINT.Text = Round(Val(TXTTOLDINT.Text) + Val(TXTTNEWINT.Text))
TXTTTOTAL.Text = Round(Val(TXTTAMT.Text) + Val(TXTTTOTINT.Text))
Command2.Enabled = True
CMDOK.Enabled = False
TXTTNEWINT.Text = Round(TXTTNEWINT.Text)
End Sub

Private Sub Command2_Click()
On Error Resume Next
Call Command1_Click
With FRMDUEBYEXTRA
.TXTNAME.Text = TXTNAME.Text
.TXTACNO = TXTACNO.Text
.txtoldbal.Text = TXTTTOTAL.Text
.TXTINT.Text = TXTINT.Text
.TXTDATE.Text = Format(Date, "DD-MMM-YY")
End With
FRMDUEBYEXTRA.Show
End Sub

Private Sub Command3_Click()
FRMSER.TXTTYPE.Caption = "DUEBY"
FRMSER.Show

End Sub

Private Sub Command4_Click()
Dim A As String
A = TXTTYPE.Text + " - " + TXTACNO.Text + " - DUEBY INT PAID"

Me.MousePointer = 11
frmmis.CBOCODE.Text = "INT PAID"
frmmis.txtbillno.Text = Val(TXTACNO.Text)
frmmis.TXTTYPE.Text = TXTTYPE.Text
frmmis.txtlno.Text = TXTNAME.Text
frmmis.txtpar.Text = A
frmmis.Show
frmmis.TXTAMT.SetFocus

Me.MousePointer = 1

End Sub

Private Sub Command5_Click()
On Error Resume Next

Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT * FROM DUEMASTER WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & TXTTYPE.Text & "'")
With FRMDUEBYNEW
.TXTACNO.Text = rr("ACNO")
.TXTDATE.Text = Format(rr("DAT"), "DD-MMM-YY")
.CBOTYPE.Text = rr("TYPE")
.TXTNAME.Text = rr("NAME")
.TXTADDR.Text = rr("ADDR")
.TXTDET.Text = rr("DET")
.cboarea.Text = rr("AREA")
.TXTAMT.Text = rr("AMT")
'TXTINT.Text = RR("INT")
.TXTSLNO.Text = rr("SLNO")


.CMDOK.Enabled = False
.Command1.Enabled = True
.Command2.Enabled = True
.TXTAMT.Enabled = False
.TXTINT.Enabled = False
.TXTDATE.Enabled = False
End With
FRMDUEBYNEW.Show
FRMDUEBYNEW.TXTACNO.Text = rr("ACNO")
FRMDUEBYNEW.TXTADDR.SetFocus
End Sub

Private Sub Command6_Click()
Dim A, B, C, D, e
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from duemaster where acno=" & Val(TXTACNO.Text) & " and type='DUEBY'")

Set RR1 = RCC.OpenResultset("SELECT SUM(REC) AS REC,SUM(PAY) AS PAY,SUM(INTPAID) AS INTPAID,SUM(BALINT) AS INT FROM DUEbyREC WHERE ACNO=" & Val(TXTACNO.Text) & "")
A = RR1("REC")
B = RR1("PAY")
C = RR1("INTPAID")
D = RR1("INT")
e = B - A
'F = D - C
Set RR1 = RCC.OpenResultset("SELECT max(actdt) as dt FROM DUEbyREC WHERE ACNO=" & Val(TXTACNO.Text) & "")
Set RR2 = RCC.OpenResultset("select * from duebyrec where actdt='" & Format(RR1("dt"), "dd-mmm-yy") & "'  and acno=" & TXTACNO.Text & "")
f = RR2("balint")
CMD.CommandText = "SELECT * FROM DUEBYREC WHERE ACNO='" & TXTACNO.Text & "' ORDER BY SLNO"
Set REPDUETOST.DataSource = CMD.Execute
REPDUETOST.Sections(2).Controls("ACNO").Caption = TXTACNO.Text
REPDUETOST.Sections(2).Controls("NAME").Caption = TXTNAME.Text
REPDUETOST.Sections(2).Controls("FROMDT").Caption = TXTTFROMDT.Text
REPDUETOST.Sections(2).Controls("TODT").Caption = TXTTTODT.Text
REPDUETOST.Sections(2).Controls("ADDR").Caption = rr("ADDR")
REPDUETOST.Sections(5).Controls("ACTBAL").Caption = e
REPDUETOST.Sections(5).Controls("INTBAL").Caption = f

REPDUETOST.Sections(2).Controls("crtype").Caption = "DUEBY REPORT"

REPDUETOST.Show
End Sub

Private Sub Form_Load()
Call MDL.rdoconn
TXTDATE.Text = Format(Date, "DD-MMM-YY")
Command1.Enabled = False
Command2.Enabled = True
CMDOK.Enabled = False

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next

Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO FROM DUEBYREC WHERE TYPE='DUEBY' AND STS='T' AND CSTS='C' AND BAL=0")
Do
Set RR1 = RCC.OpenResultset("UPDATE DUEMASTER SET STS='F' WHERE ACNO=" & rr("ACNO") & " AND TYPE='DUEBY'")
Set RR2 = RCC.OpenResultset("UPDATE DUEBYREC SET STS='F' WHERE TYPE='DUEBY' AND ACNO=" & rr("ACNO") & "")
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub txtacno_LostFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from duemaster where acno=" & Val(TXTACNO.Text) & " and type='DUEBY'")
TXTNAME.Text = rr("NAME")
TXTTYPE.Text = rr("TYPE")
TXTAREA.Text = rr("AREA")
TXTAMT.Text = rr("AMT")
TXTINT.Text = rr("INT")
TXTDET.Text = rr("DET")
TXTAREA1.Text = rr("AREA")
TXTINTPER.Text = rr("INT")
TXTgr.Text = rr("addr")

CALLGRID
Command1.Enabled = True
'Command2.Enabled = True
'CMDOK.Enabled = True
End Sub


Private Sub CALLGRID()
'On Error Resume Next
Set CMD = New Command

CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText

CMD.CommandText = "SELECT ACTDT,PRINCIPLE,PAY AS REC,TOTAL,REC AS PAY,REPDT,DAYS,INTPAID,BALINT,BAL,DET FROM DUEBYREC WHERE ACNO=" & Val(TXTACNO.Text) & " AND TYPE='DUEBY'   ORDER BY SLNO"
    Set DUEGRID.DataSource = CMD.Execute
    DUEGRID.Refresh
End Sub

Private Sub TXTINTAMT_LostFocus()
If Val(TXTINTAMT.Text) > 0 Then
CMDOK.Enabled = True
CMDOK.SetFocus
End If

End Sub

Private Sub TXTREC_LostFocus()
If Val(TXTREC.Text) > 0 Then
If Val(TXTTTOTAL.Text) >= Val(TXTREC.Text) Then
CMDOK.Enabled = True
'Cmdok.SetFocus
Else
MsgBox "PLEASE CHECK THE AMOUNT !!"
CMDOK.Enabled = False
TXTREC.Text = ""
'TXTREC.SetFocus

End If
End If
End Sub

