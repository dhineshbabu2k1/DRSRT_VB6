VERSION 5.00
Begin VB.Form FRMEXTRA 
   BackColor       =   &H00C0C0C0&
   Caption         =   "RF"
   ClientHeight    =   8085
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11400
   LinkTopic       =   "Form1"
   ScaleHeight     =   8085
   ScaleWidth      =   11400
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.TextBox TXTTIME 
      Height          =   285
      Left            =   960
      TabIndex        =   49
      Text            =   "Text1"
      Top             =   1560
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox words 
      Height          =   495
      Left            =   0
      TabIndex        =   48
      Text            =   "Text1"
      Top             =   960
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox t2 
      Height          =   495
      Left            =   1440
      TabIndex        =   47
      Text            =   "Text2"
      Top             =   960
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox t3 
      Height          =   495
      Left            =   3240
      TabIndex        =   46
      Text            =   "Text3"
      Top             =   960
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t4 
      Height          =   495
      Left            =   4800
      TabIndex        =   45
      Text            =   "Text4"
      Top             =   960
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t5 
      Height          =   495
      Left            =   6360
      TabIndex        =   44
      Text            =   "Text5"
      Top             =   960
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox t6 
      Height          =   495
      Left            =   8760
      TabIndex        =   43
      Text            =   "Text6"
      Top             =   960
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox t7 
      Height          =   495
      Left            =   7680
      TabIndex        =   42
      Text            =   "Text7"
      Top             =   960
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox t8 
      Height          =   495
      Left            =   9960
      TabIndex        =   41
      Text            =   "Text8"
      Top             =   960
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox t9 
      Height          =   495
      Left            =   9720
      TabIndex        =   40
      Text            =   "Text9"
      Top             =   240
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   8400
      MultiLine       =   -1  'True
      TabIndex        =   39
      Top             =   240
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox t1 
      Height          =   495
      Left            =   6000
      TabIndex        =   38
      Text            =   "Text1"
      Top             =   240
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox txtdate 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   330
      Left            =   1800
      TabIndex        =   2
      Text            =   " "
      Top             =   5400
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Payment Amount"
      ForeColor       =   &H00E0E0E0&
      Height          =   4335
      Left            =   120
      TabIndex        =   7
      Top             =   2160
      Width           =   10575
      Begin VB.TextBox txtlastdt 
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFF00&
         Height          =   255
         Left            =   6360
         Locked          =   -1  'True
         TabIndex        =   19
         Text            =   " "
         Top             =   4800
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.TextBox TXTDOC1 
         BackColor       =   &H00C0C0C0&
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
         ForeColor       =   &H00FFFF00&
         Height          =   735
         Left            =   4320
         Locked          =   -1  'True
         TabIndex        =   18
         Text            =   " "
         Top             =   3240
         Visible         =   0   'False
         Width           =   6015
      End
      Begin VB.TextBox txtbal 
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFF00&
         Height          =   255
         Left            =   6840
         Locked          =   -1  'True
         TabIndex        =   17
         Text            =   " "
         Top             =   3720
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.TextBox txtname 
         BackColor       =   &H00C0C0C0&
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
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   16
         Text            =   " "
         Top             =   120
         Width           =   3975
      End
      Begin VB.TextBox txtacno 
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
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   0
         Text            =   " "
         Top             =   2280
         Width           =   1695
      End
      Begin VB.TextBox txtaddr 
         BackColor       =   &H00C0C0C0&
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
         Height          =   855
         Left            =   1200
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   15
         Text            =   "FRMEXTRA.frx":0000
         Top             =   600
         Width           =   3975
      End
      Begin VB.TextBox txtarea 
         BackColor       =   &H00C0C0C0&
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
         Height          =   375
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   14
         Text            =   " "
         Top             =   1560
         Width           =   3975
      End
      Begin VB.TextBox TXTPAY 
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
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   1680
         TabIndex        =   1
         Text            =   " "
         Top             =   2760
         Width           =   1695
      End
      Begin VB.CommandButton cmdsave 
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
         Left            =   7440
         MaskColor       =   &H00FFC0FF&
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   2520
         Width           =   1215
      End
      Begin VB.CommandButton cmdexit 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Exit"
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
         Left            =   9000
         MaskColor       =   &H00FFC0FF&
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   2520
         Width           =   1215
      End
      Begin VB.TextBox txtint 
         BackColor       =   &H00C0C0C0&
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
         ForeColor       =   &H00FFFF00&
         Height          =   255
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   13
         Text            =   " "
         Top             =   3960
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.TextBox txtactamt 
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFF00&
         Height          =   255
         Left            =   7920
         Locked          =   -1  'True
         TabIndex        =   12
         Text            =   " "
         Top             =   3480
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.TextBox TXTDOC2 
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFF00&
         Height          =   375
         Left            =   4320
         Locked          =   -1  'True
         TabIndex        =   11
         Text            =   " "
         Top             =   3600
         Visible         =   0   'False
         Width           =   6015
      End
      Begin VB.TextBox TXTDOC3 
         BackColor       =   &H00FF8080&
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
         ForeColor       =   &H00FFFF00&
         Height          =   375
         Left            =   4320
         Locked          =   -1  'True
         TabIndex        =   10
         Text            =   " "
         Top             =   3480
         Visible         =   0   'False
         Width           =   6015
      End
      Begin VB.TextBox txtgraddr 
         BackColor       =   &H00C0C0C0&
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
         Height          =   855
         Left            =   6480
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   9
         Text            =   "FRMEXTRA.frx":0002
         Top             =   600
         Width           =   3975
      End
      Begin VB.TextBox txtgrname 
         BackColor       =   &H00C0C0C0&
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
         Left            =   6480
         Locked          =   -1  'True
         TabIndex        =   8
         Text            =   " "
         Top             =   120
         Width           =   3975
      End
      Begin VB.TextBox txtbillno 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   405
         Left            =   5400
         TabIndex        =   4
         Text            =   " "
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox txtlno 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   405
         Left            =   5400
         TabIndex        =   3
         Text            =   " "
         Top             =   2280
         Width           =   855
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
         ForeColor       =   &H00FFFF00&
         Height          =   240
         Left            =   4440
         TabIndex        =   34
         Top             =   3480
         Visible         =   0   'False
         Width           =   2085
      End
      Begin VB.Label lblrem 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Remaining Balance"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFF00&
         Height          =   240
         Left            =   6960
         TabIndex        =   33
         Top             =   3480
         Visible         =   0   'False
         Width           =   2040
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00FFFF00&
         BorderStyle     =   3  'Dot
         X1              =   -1800
         X2              =   10560
         Y1              =   2040
         Y2              =   2040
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
         Left            =   720
         TabIndex        =   32
         Top             =   2280
         Width           =   870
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
         ForeColor       =   &H00FFFF00&
         Height          =   240
         Left            =   8520
         TabIndex        =   31
         Top             =   3480
         Visible         =   0   'False
         Width           =   1605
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
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   5160
         TabIndex        =   30
         Top             =   3960
         Visible         =   0   'False
         Width           =   900
      End
      Begin VB.Label lblpay 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amount :"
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
         TabIndex        =   29
         Top             =   2760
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
         ForeColor       =   &H00FFFF00&
         Height          =   240
         Left            =   5520
         TabIndex        =   28
         Top             =   3600
         Visible         =   0   'False
         Width           =   990
      End
      Begin VB.Label lblarea 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area :"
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
         Height          =   300
         Left            =   360
         TabIndex        =   27
         Top             =   1560
         Width           =   735
      End
      Begin VB.Label lbladdr 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Address :"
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
         Height          =   300
         Left            =   0
         TabIndex        =   26
         Top             =   600
         Width           =   1155
      End
      Begin VB.Label lblname 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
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
         Height          =   300
         Left            =   240
         TabIndex        =   25
         Top             =   120
         Width           =   855
      End
      Begin VB.Label lblgrname 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Gr. Name :"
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
         Height          =   300
         Left            =   5160
         TabIndex        =   24
         Top             =   120
         Width           =   1305
      End
      Begin VB.Label lblgraddr 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Gr. Addr :"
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
         Height          =   300
         Left            =   5280
         TabIndex        =   23
         Top             =   600
         Width           =   1185
      End
      Begin VB.Label lbldate 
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
         Left            =   960
         TabIndex        =   22
         Top             =   3240
         Width           =   630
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
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4560
         TabIndex        =   21
         Top             =   2760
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
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4800
         TabIndex        =   20
         Top             =   2400
         Width           =   540
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FF8080&
      BackStyle       =   0  'Transparent
      Caption         =   "SAI GROUP FINANCE"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   495
      Index           =   0
      Left            =   465
      TabIndex        =   37
      Top             =   120
      Width           =   4365
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      Caption         =   "Extra Amount for Old Customer "
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   465
      Index           =   1
      Left            =   3000
      TabIndex        =   36
      Top             =   1560
      Width           =   5865
   End
   Begin VB.Label lbldt 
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
      ForeColor       =   &H00404040&
      Height          =   375
      Left            =   6780
      TabIndex        =   35
      Top             =   240
      Width           =   4455
   End
End
Attribute VB_Name = "FRMEXTRA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
Dim CMD As Command
Dim RCC As rdoConnection
Dim ww

Private Sub cmddetails_Click()
Me.MousePointer = 11
frmacper.Show
Me.MousePointer = 1


End Sub

Private Sub cmdexit_Click()
Unload Me
main.Show
End Sub

Private Sub CMDPRINT_Click()
Call PRINT_BILL
End Sub


Private Sub CMDAVE_Click()
'On Error GoTo err
Dim UPD22 As rdoResultset
Dim VOU

Dim bi As rdoResultset
Dim BIM As rdoResultset
Dim rr As rdoResultset
Dim MA As rdoResultset
Dim sa As rdoResultset
''FORMCOIN.txtmainamt = 0

''FORMCOIN.txtname.Text = "FRMEXTRA"
''FORMCOIN.txtmainamt.Text = Val(TXTPAY.Text)
''FORMCOIN.txtacno.Text = txtacno.Text
''FORMCOIN.txttype.Text = "MI"
''FORMCOIN.txtpar.Text = "MI-EXTRA AMT"
''FORMCOIN.RP.Caption = "Payment"

Set rr = RCC.OpenResultset("INSERT INTO FINMAIN (days,int,NETBAL,act,intpaid,psts,BUF,ACNO,NAME,AREA,ACTDT,ACTAMT,ACTINT,STS) VALUES(0,0,0," & Val(TXTPAY.Text) & ",0,'P',0," & txtacno.Text & ",'" & TXTNAME.Text & "','" & TXTAREA.Text & "','" & txtdate.Text & "'," & TXTPAY.Text & "," & Val(TXTINT.Text) & ",'C')")
Set sa = RCC.OpenResultset("update finance set amt=amt+" & TXTPAY.Text & ",BALANCE=BALANCE+" & TXTPAY.Text & " where acno=" & txtacno.Text)
Set MA = RCC.OpenResultset("INSERT INTO FINCASH VALUES (" & txtacno.Text & ",'" & TXTNAME.Text & "'," & TXTPAY.Text & ",0,'" & TXTAREA.Text & "','" & txtdate.Text & "','EXP')")
'Call PRINT_BILL
Dim DB1 As rdoResultset

If Val(TXTPAY.Text) > 0 Then
Set BIM = RCC.OpenResultset("select max(Slno) as ma from repbill1 where type='VOU'")
If BIM("MA") <> "" Then
VOU = BIM("MA") + 1
Else
VOU = 1
End If

Set DB1 = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'MI LOAN A/C'," & Val(txtlno.Text) & ",'" & TXTNAME.Text & "'," & VOU & ",0," & Val(TXTPAY.Text) & ",'T','','" & txtdate.Text & "','MI LOAN A/C','MI LOAN A/C','" & SYSNAM & "')")
End If
Printer.PaperSize = 123
Printer.FontName = "Times new roman"
Printer.FontSize = 24
Printer.Print "                        RADHA AMMAAL FINANCE                         "
Printer.FontSize = 12
Printer.Print "                    NO :52, 1st Floor Nehru Bazzar, IOB Building, Uthukottai - 602026      "
'''''Printer.FontSize = 10
Printer.Print "                                                        9789584828, 9444334828"
Printer.FontSize = 16
'Printer.Print
Printer.Print "                                                          VOUCHER                           "
Printer.FontSize = 12
Printer.Print "                                                                                                                           Date : " & txtdate.Text & " Time : " & txttime.Text & "/" & fmlogin.txtUser.Text
Printer.Print "============================================================================================================="
'Printer.Print "                                                 Received from "" THE RADHA AMMAAL FINANCE"; " "
Printer.FontSize = 14
Printer.Print
Printer.Print "V.No : " & VOU & "                       A/C No : MI - " & txtacno.Text
Printer.FontSize = 12
Printer.Print
Printer.Print "Name & Address                                                                                          "
Printer.Print "---------------------"
Printer.FontSize = 16
Printer.Print TXTNAME.Text & "                                                                       "
Printer.FontSize = 12
Printer.Print TXTADDR.Text & "                                                                                                    Particulars : MI NEW A/C"
Printer.Print
Printer.FontSize = 16
Printer.FontBold = True
Printer.Print "Rupees   :     " & TXTPAY.Text
Printer.FontSize = 12
Printer.FontBold = False
Printer.Print "                            (" & txtsum.Text & ")"
Printer.Print
Printer.Print
Printer.Print "Passed for Payment                                                                                                                   Received Payment"
Printer.Print
Printer.Print
Printer.Print "(Managing Director)                                                                                                                      (Signature)"
Printer.Print
Printer.Print "========================================================================================================="
Printer.Print
Printer.EndDoc
Set UPD22 = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & VOU & " WHERE TYPE='VOU'")

'Set bi = RCC.OpenResultset("INSERT INTO REPBILL VALUES(" & bm & ",'VRAT','" & TXTNAME.Text & "','" & txtaddr.Text & "',' MI A/C','" & txtdate.Text & "'," & Val(TXTPAY.Text) & ",'" & txtsum.Text & "','V'," & Val(txtacno.Text) & ",'MI')")
'Call PRINT_BILL
Call CLR
Unload Me
'FRMPAY.Show
'''FORMCOIN.Show

Exit Sub

Exit Sub
err:
MsgBox "Sorry ! Wrong entry !! "
TXTPAY.Text = ""
TXTPAY.SetFocus
End Sub
Private Sub PRINT_BILL()

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from repbill where TYPE='VRAT' AND acno=" & Val(txtacno.Text) & " AND AMT=" & Val(TXTPAY.Text) & " AND DAT='" & txtdate.Text & "'"
CMD.CommandType = adCmdText
Set repbill.DataSource = CMD.Execute
repbill.Show
Exit Sub

End Sub


Private Sub Command1_Click()
Call PRINT_BILL
End Sub

Private Sub Form_Load()
Call MDL.rdoconn
''FORMCOIN.txtname.Text = "FRMEXTRA"
''FORMCOIN.txtmainamt.Text = Val(TXTPAY.Text)
''FORMCOIN.txtacno.Text = txtacno.Text
''FORMCOIN.txttype.Text = "MI"
''FORMCOIN.txtpar.Text = "MI-EXTRA AMT"

''FORMCOIN.RP.Caption = "Payment"

'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
''de.cn.open "DSN=DSNRF;driver=addrivernoprompt,RSN=finance;", "RT", "KAT
txtdate.Text = Format(Now, "dd-mmm-yy")
Call CLR
lbldt.Caption = Format(Now, "dddd-mmmm-yyyy, hh:mm:ss")
txttime.Text = Format(Now, "HH:MM:SS")

Exit Sub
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

Private Sub CLR()
'lblname.ForeColor = &H80000012
'lbladdr.ForeColor = &H80000012
'TXTPAY.BackColor = &HFFFFC0
TXTPAY.BorderStyle = 0
'txtdate.BackColor = &HFFFFC0
txtdate.BorderStyle = 0
txtlno.BorderStyle = 0
txtbillno.BorderStyle = 0
'lblgrname.ForeColor = &H80000012
'lblgraddr.ForeColor = &H80000012
'lblarea.ForeColor = &H80000012
'lblint.ForeColor = &H80000012
'lblactamt.ForeColor = &H80000012
'lblbal.ForeColor = &H80000012
'lblpay.ForeColor = &H80000012
'lbllastdt.ForeColor = &H80000012
'lblrem.ForeColor = &H80000012
'lbldate.ForeColor = &H80000012
'CMDave.Enabled = False
TXTNAME.Text = ""
TXTADDR.Text = ""
TXTAREA.Text = ""
TXTINT.Text = ""
TXTACTAMT.Text = ""
txtgrname.Text = ""
txtdate.Text = ""
txtgraddr.Text = ""
TXTBAL.Text = ""
TXTPAY.Text = ""
txtdoc1.Text = ""
TXTDOC2.Text = ""
TXTDOC3.Text = ""
txtlastdt.Text = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)
''de.cn.close

End Sub


Private Sub txtacno_LostFocus()
On Error GoTo err
Dim RR1 As rdoResultset
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("select * from finance where acno=" & txtacno.Text)
'lblname.ForeColor = &H80000012
'lbladdr.ForeColor = &H80000012
'lblarea.ForeColor = &H80000012
'lblgrname.ForeColor = &H80000012
'lblgraddr.ForeColor = &H80000012
'lblrem.ForeColor = &H80000012
'lblint.ForeColor = &H80000012
'lblactamt.ForeColor = &H80000012
'lblbal.ForeColor = &H80000012
'lbllastdt.ForeColor = &H80000012
 TXTNAME.Text = rr("name")
' txtdoc1.Text = RR("DOC1")
' txtdoc2.Text = RR("DOC2")
' txtdoc3.Text = RR("DOC3")
  TXTADDR.Text = rr("addr")
 TXTAREA.Text = rr("area")
 txtgrname.Text = rr("grname")
 txtgraddr.Text = rr("graddr")
  TXTINT.Text = rr("int")
 TXTACTAMT.Text = rr("amt")
 TXTBAL.Text = rr("balance")
 txtlastdt.Text = Format(rr("lastdt"), "DD-MMM-YyyY")
'lblpay.ForeColor = &H80000012
'txtacno.BackColor = &HFFC0C0
txtacno.BorderStyle = 0
'txtacno.ForeColor = &H80000012
Set RR1 = RCC.OpenResultset("update finance set sts='T' WHERE ACNO=" & txtacno.Text)

 Exit Sub
err:
If err.Number = 94 Then
Resume Next
Else
    MsgBox "This number does not exist !!", vbOKOnly, "MFC"
   Call CLR
   txtacno.Text = ""
   
   txtacno.SetFocus
  End If
  
    End Sub


Private Sub txtbillno_GotFocus()
'txtbillno.BackColor = &HFFFFFF
txtbillno.BorderStyle = 1

End Sub

Private Sub txtbillno_LostFocus()
'txtbillno.BackColor = &HFFC0C0
txtbillno.BorderStyle = 0
End Sub

Private Sub txtdate_GotFocus()
'txtdate.BackColor = &HFFFFFF
txtdate.SetFocus
txtdate.BorderStyle = 1

End Sub

Private Sub TXTDATE_LostFocus()
'txtdate.BackColor = &HFFC0C0
txtdate.BorderStyle = 0
'txtdate.ForeColor = &H80000012

End Sub

Private Sub txtlno_GotFocus()
'txtlno.BackColor = &HFFFFFF
txtlno.BorderStyle = 1

End Sub

Private Sub txtlno_LostFocus()
'txtlno.BackColor = &HFFC0C0
txtlno.BorderStyle = 0
End Sub

Private Sub TXTPAY_GotFocus()
'TXTPAY.BackColor = &HFFC0C0
TXTPAY.BorderStyle = 1
words.Text = ""
t1.Text = ""
t2.Text = ""
t3.Text = ""
t4.Text = ""
t5.Text = ""
t6.Text = ""
t7.Text = ""
t8.Text = ""
t9.Text = ""
txtsum.Text = ""

End Sub

Private Sub TXTPAY_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

End Sub

Private Sub txtpay_LostFocus()
'CMDave.Enabled = True
'TXTPAY.BackColor = &HFFFFC0
TXTPAY.BorderStyle = 0
'TXTPAY.ForeColor = &H80000012
'lbldate.ForeColor = &H80000012
txtdate.Text = Format(Now, "dd-mmm-yy")

Dim l
l = Len(TXTPAY.Text)

If l = 1 Then
t2.Text = Right(TXTPAY.Text, 1)
ElseIf l = 2 Then
t2.Text = Right(TXTPAY.Text, 2)
ElseIf l = 3 Then
t2.Text = Right(TXTPAY.Text, 2)
t3.Text = Left(TXTPAY.Text, 1)
ElseIf l = 4 Then
t2.Text = Right(TXTPAY.Text, 2)
t3.Text = Right(TXTPAY.Text, 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(TXTPAY.Text, 1)

ElseIf l = 5 Then
t2.Text = Right(TXTPAY.Text, 2)
t3.Text = Right(TXTPAY.Text, 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(TXTPAY.Text, 2)
ElseIf l = 6 Then
t2.Text = Right(TXTPAY.Text, 2)
t3.Text = Right(TXTPAY.Text, 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(TXTPAY.Text, 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(TXTPAY.Text, 1)
ElseIf l = 7 Then
t2.Text = Right(TXTPAY.Text, 2)
t3.Text = Right(TXTPAY.Text, 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(TXTPAY.Text, 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(TXTPAY.Text, 2)
End If
Call tens
Call hund
Call thous
Call lak
txtsum.Text = t9.Text + t8.Text + t7.Text + t6.Text
txtdate.Text = Format(Now, "DD-MMM-YY")

End Sub


