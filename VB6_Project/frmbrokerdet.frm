VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmbrokerdet 
   BackColor       =   &H00FFFFFF&
   Caption         =   "BROKER"
   ClientHeight    =   9285
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13290
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   9285
   ScaleWidth      =   13290
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame3 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Amount Paid to Broker"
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
      Height          =   3015
      Left            =   120
      TabIndex        =   34
      Top             =   2400
      Width           =   11295
      Begin VB.TextBox TXTDETAILS 
         Alignment       =   1  'Right Justify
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
         Height          =   420
         Left            =   840
         TabIndex        =   6
         Top             =   2280
         Width           =   975
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Delete"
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
         Left            =   9120
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   2280
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CommandButton cmdold 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Return"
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
         Height          =   375
         Left            =   8040
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   2280
         Width           =   975
      End
      Begin VB.CommandButton Command2 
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
         Height          =   375
         Left            =   10320
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   2280
         Width           =   855
      End
      Begin VB.CommandButton cmdnew 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Issue"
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
         Height          =   375
         Left            =   6960
         MaskColor       =   &H00E0E0E0&
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   2280
         Width           =   975
      End
      Begin VB.OptionButton optoffice 
         BackColor       =   &H00E0E0E0&
         Caption         =   "OFFICE"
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
         Height          =   375
         Left            =   7200
         TabIndex        =   50
         Top             =   2400
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.OptionButton OPTBROKER 
         BackColor       =   &H00E0E0E0&
         Caption         =   "BROKER"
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
         Height          =   375
         Left            =   7320
         TabIndex        =   17
         Top             =   2400
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.TextBox txttotal 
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
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   435
         Left            =   4560
         Locked          =   -1  'True
         TabIndex        =   47
         Top             =   2400
         Width           =   1695
      End
      Begin VB.TextBox txtrto2 
         Alignment       =   1  'Right Justify
         BeginProperty DataFormat 
            Type            =   0
            Format          =   """$""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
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
         Left            =   9360
         TabIndex        =   12
         Top             =   1080
         Width           =   1575
      End
      Begin VB.TextBox txtrto1 
         Alignment       =   1  'Right Justify
         BeginProperty DataFormat 
            Type            =   0
            Format          =   """$""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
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
         Left            =   9360
         TabIndex        =   11
         Top             =   360
         Width           =   1575
      End
      Begin VB.TextBox txtother 
         Alignment       =   1  'Right Justify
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
         Height          =   420
         Left            =   4560
         TabIndex        =   10
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox txtcc 
         Alignment       =   1  'Right Justify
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
         Height          =   420
         Left            =   4560
         TabIndex        =   9
         Top             =   1320
         Width           =   975
      End
      Begin VB.TextBox txtagri 
         Alignment       =   1  'Right Justify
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
         Height          =   420
         Left            =   4560
         TabIndex        =   8
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox txtrashen 
         Alignment       =   1  'Right Justify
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
         Height          =   420
         Left            =   4560
         TabIndex        =   7
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox txtnoc 
         Alignment       =   1  'Right Justify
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
         Height          =   420
         Left            =   840
         TabIndex        =   5
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox txthpc 
         Alignment       =   1  'Right Justify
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
         Height          =   420
         Left            =   840
         TabIndex        =   4
         Top             =   1320
         Width           =   975
      End
      Begin VB.TextBox txthpn 
         Alignment       =   1  'Right Justify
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
         Height          =   420
         Left            =   840
         TabIndex        =   3
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox TXTTO 
         Alignment       =   1  'Right Justify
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
         Left            =   840
         TabIndex        =   2
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox txtslno 
         Alignment       =   1  'Right Justify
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
         Left            =   8280
         TabIndex        =   53
         Top             =   2400
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label LBLTAX 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   1920
         TabIndex        =   80
         Top             =   2280
         Width           =   765
      End
      Begin VB.Label LBLOTHER 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   5640
         TabIndex        =   79
         Top             =   1800
         Width           =   765
      End
      Begin VB.Label LBLCC 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   5640
         TabIndex        =   78
         Top             =   1320
         Width           =   765
      End
      Begin VB.Label LBLAGRI 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   5640
         TabIndex        =   77
         Top             =   840
         Width           =   765
      End
      Begin VB.Label LBLRASHEN 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   5640
         TabIndex        =   76
         Top             =   360
         Width           =   765
      End
      Begin VB.Label LBLNOC 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   1920
         TabIndex        =   75
         Top             =   1800
         Width           =   765
      End
      Begin VB.Label LBLHPC 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   1920
         TabIndex        =   74
         Top             =   1320
         Width           =   765
      End
      Begin VB.Label LBLHPN 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   1920
         TabIndex        =   73
         Top             =   840
         Width           =   765
      End
      Begin VB.Label LBLTO 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   1920
         TabIndex        =   72
         Top             =   360
         Width           =   765
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TAX :"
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
         Height          =   300
         Index           =   2
         Left            =   60
         TabIndex        =   55
         Top             =   2400
         Width           =   675
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sl No"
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
         Height          =   300
         Index           =   0
         Left            =   6960
         TabIndex        =   52
         Top             =   2520
         Visible         =   0   'False
         Width           =   660
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00000080&
         BorderStyle     =   3  'Dot
         X1              =   6840
         X2              =   11280
         Y1              =   1800
         Y2              =   1800
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL :"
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
         Height          =   300
         Index           =   16
         Left            =   3240
         TabIndex        =   48
         Top             =   2520
         Width           =   990
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "R.T.O 1st Date :"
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
         Height          =   300
         Index           =   17
         Left            =   7200
         TabIndex        =   44
         Top             =   360
         Width           =   1965
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "R.T.O 2nd Date :"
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
         Height          =   300
         Index           =   19
         Left            =   7200
         TabIndex        =   43
         Top             =   1080
         Width           =   2040
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00000080&
         BorderStyle     =   3  'Dot
         X1              =   6840
         X2              =   6840
         Y1              =   120
         Y2              =   3000
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00000080&
         BorderStyle     =   3  'Dot
         X1              =   6720
         X2              =   6720
         Y1              =   120
         Y2              =   3000
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "FC :"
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
         Height          =   300
         Index           =   15
         Left            =   3255
         TabIndex        =   42
         Top             =   1800
         Width           =   510
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CC :"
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
         Height          =   300
         Index           =   9
         Left            =   3255
         TabIndex        =   41
         Top             =   1320
         Width           =   525
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AGRI :"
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
         Height          =   300
         Index           =   10
         Left            =   3255
         TabIndex        =   40
         Top             =   840
         Width           =   840
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "FAM  RATION :"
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
         Height          =   300
         Index           =   11
         Left            =   2295
         TabIndex        =   39
         Top             =   360
         Width           =   2820
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NOC :"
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
         Height          =   300
         Index           =   7
         Left            =   60
         TabIndex        =   38
         Top             =   1920
         Width           =   720
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "HPC :"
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
         Height          =   300
         Index           =   12
         Left            =   60
         TabIndex        =   37
         Top             =   1440
         Width           =   705
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "HPN :"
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
         Height          =   300
         Index           =   13
         Left            =   60
         TabIndex        =   36
         Top             =   960
         Width           =   705
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TO :"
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
         Height          =   300
         Index           =   14
         Left            =   60
         TabIndex        =   35
         Top             =   480
         Width           =   510
      End
   End
   Begin VB.TextBox TXTTIME 
      Height          =   375
      Left            =   9480
      TabIndex        =   69
      Text            =   "Text1"
      Top             =   6240
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox TXTSUM 
      Height          =   495
      Left            =   1320
      TabIndex        =   68
      Text            =   "Text8"
      Top             =   6720
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text4 
      Height          =   495
      Left            =   480
      TabIndex        =   67
      Text            =   "Text8"
      Top             =   6360
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox BILLDOC 
      Height          =   495
      Left            =   5880
      TabIndex        =   66
      Text            =   "Text8"
      Top             =   6840
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text10 
      Height          =   495
      Left            =   5280
      TabIndex        =   65
      Text            =   "Text1"
      Top             =   6600
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   3480
      TabIndex        =   64
      Text            =   "Text2"
      Top             =   6480
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text3 
      Height          =   495
      Left            =   6600
      TabIndex        =   63
      Text            =   "Text3"
      Top             =   6360
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text5 
      Height          =   495
      Left            =   3000
      TabIndex        =   62
      Text            =   "Text5"
      Top             =   6840
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text6 
      Height          =   495
      Left            =   3000
      TabIndex        =   61
      Text            =   "Text6"
      Top             =   6360
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text7 
      Height          =   495
      Left            =   2640
      TabIndex        =   60
      Text            =   "Text7"
      Top             =   6000
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text8 
      Height          =   495
      Left            =   5160
      TabIndex        =   59
      Text            =   "Text8"
      Top             =   6000
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text9 
      Height          =   495
      Left            =   5760
      TabIndex        =   58
      Text            =   "Text9"
      Top             =   6360
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox pwords 
      Height          =   495
      Left            =   3480
      TabIndex        =   57
      Text            =   "Text1"
      Top             =   7080
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox mamtval 
      Height          =   285
      Left            =   3840
      TabIndex        =   56
      Text            =   "Text1"
      Top             =   7560
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Customer Details"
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
      Height          =   2295
      Left            =   5520
      TabIndex        =   22
      Top             =   0
      Width           =   5895
      Begin VB.TextBox txtbrname 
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   3480
         Locked          =   -1  'True
         TabIndex        =   70
         TabStop         =   0   'False
         Top             =   1800
         Width           =   2295
      End
      Begin VB.TextBox txttype 
         Alignment       =   1  'Right Justify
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox txtcaddr 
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
         ForeColor       =   &H00800000&
         Height          =   855
         Left            =   2760
         Locked          =   -1  'True
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   840
         Width           =   3015
      End
      Begin VB.TextBox txtcname 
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   2760
         Locked          =   -1  'True
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   360
         Width           =   3015
      End
      Begin VB.TextBox txtmodel 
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox txtmake 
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   1800
         Width           =   1215
      End
      Begin VB.TextBox txtreg 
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox txtacno 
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
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Br. Name :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   195
         Index           =   3
         Left            =   2520
         TabIndex        =   71
         Top             =   1920
         Width           =   915
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ac No :"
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
         Height          =   300
         Index           =   8
         Left            =   240
         TabIndex        =   33
         Top             =   360
         Width           =   885
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Reg No :"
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
         Height          =   300
         Index           =   6
         Left            =   240
         TabIndex        =   32
         Top             =   840
         Width           =   1065
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Model :"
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
         Height          =   300
         Index           =   5
         Left            =   240
         TabIndex        =   31
         Top             =   1320
         Width           =   885
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Make :"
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
         Height          =   300
         Index           =   4
         Left            =   240
         TabIndex        =   30
         Top             =   1800
         Width           =   810
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Broker Details"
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
      Height          =   2295
      Left            =   120
      TabIndex        =   18
      Top             =   0
      Width           =   5295
      Begin VB.TextBox txtbno 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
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
         Left            =   4680
         Locked          =   -1  'True
         TabIndex        =   54
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox txtdate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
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
         Left            =   3360
         Locked          =   -1  'True
         TabIndex        =   49
         Top             =   1680
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.ComboBox cbodate 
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
         ForeColor       =   &H00000080&
         Height          =   420
         ItemData        =   "frmbrokerdet.frx":0000
         Left            =   1200
         List            =   "frmbrokerdet.frx":000A
         Locked          =   -1  'True
         Style           =   1  'Simple Combo
         TabIndex        =   1
         Text            =   "cbodate"
         Top             =   1680
         Width           =   1935
      End
      Begin VB.TextBox txtbaddr 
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
         ForeColor       =   &H00000080&
         Height          =   735
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   19
         Top             =   840
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.ComboBox cbobroker 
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
         ForeColor       =   &H00000080&
         Height          =   420
         ItemData        =   "frmbrokerdet.frx":0020
         Left            =   1200
         List            =   "frmbrokerdet.frx":0022
         TabIndex        =   0
         Text            =   "cbobroker"
         Top             =   360
         Width           =   3495
      End
      Begin VB.Label LBLDBY 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   360
         Left            =   3480
         TabIndex        =   82
         Top             =   1200
         Width           =   1380
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Due By Bal"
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
         Index           =   18
         Left            =   3480
         TabIndex        =   81
         Top             =   840
         Width           =   1350
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date :"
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
         Height          =   300
         Index           =   20
         Left            =   240
         TabIndex        =   45
         Top             =   1680
         Width           =   750
      End
      Begin VB.Label Label1 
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
         ForeColor       =   &H00000080&
         Height          =   300
         Index           =   1
         Left            =   120
         TabIndex        =   21
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label2 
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
         ForeColor       =   &H00000080&
         Height          =   300
         Left            =   120
         TabIndex        =   20
         Top             =   960
         Width           =   1155
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmbrokerdet.frx":0024
      Height          =   3135
      Left            =   120
      TabIndex        =   51
      Top             =   5520
      Width           =   17775
      _ExtentX        =   31353
      _ExtentY        =   5530
      _Version        =   393216
      BackColor       =   14737632
      ForeColor       =   8388608
      HeadLines       =   1
      RowHeight       =   15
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   27
      BeginProperty Column00 
         DataField       =   "RCSTS"
         Caption         =   "RC BOOK"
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
         DataField       =   "DETNO"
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
      BeginProperty Column02 
         DataField       =   "CACNO"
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
      BeginProperty Column03 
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
      BeginProperty Column04 
         DataField       =   "REGNO"
         Caption         =   "REGNO"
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
         DataField       =   "TON"
         Caption         =   "T.O"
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
         DataField       =   "HPN"
         Caption         =   "HPN"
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
         DataField       =   "HPC"
         Caption         =   "HPC"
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
         DataField       =   "NOC"
         Caption         =   "NOC"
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
         DataField       =   "RASHEN"
         Caption         =   "RASHEN"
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
         DataField       =   "AGRI"
         Caption         =   "AGRI"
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
         DataField       =   "CC"
         Caption         =   "CC TAX"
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
         DataField       =   "OTHER"
         Caption         =   "OTHER"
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
      BeginProperty Column14 
         DataField       =   "BNAME"
         Caption         =   "Br. NAME"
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
         DataField       =   "BADDR"
         Caption         =   "Br. ADDR"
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
         DataField       =   "GIVEDT"
         Caption         =   "GIVEDT"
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
         DataField       =   "RECDT"
         Caption         =   "RECEIVED DT"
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
         DataField       =   "CNAME"
         Caption         =   "Party Name"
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
         DataField       =   "CADDR"
         Caption         =   "Party Address"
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
      BeginProperty Column20 
         DataField       =   "MODEL"
         Caption         =   "MODEL"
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
      BeginProperty Column21 
         DataField       =   "MAKE"
         Caption         =   "MAKE"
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
      BeginProperty Column22 
         DataField       =   "BNO"
         Caption         =   "Br No"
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
      BeginProperty Column23 
         DataField       =   "RTO1"
         Caption         =   "RTO 1 Dt"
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
      BeginProperty Column24 
         DataField       =   "RTO2"
         Caption         =   "RTO 2 Dt"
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
      BeginProperty Column25 
         DataField       =   "RTO3"
         Caption         =   "RTO3"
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
      BeginProperty Column26 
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   1140.095
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   689.953
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   764.787
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   764.787
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1544.882
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   810.142
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   659.906
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   750.047
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   750.047
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   629.858
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   615.118
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   689.953
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   884.976
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column16 
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column17 
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column18 
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column19 
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column20 
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column21 
            ColumnWidth     =   1739.906
         EndProperty
         BeginProperty Column22 
            ColumnWidth     =   840.189
         EndProperty
         BeginProperty Column23 
         EndProperty
         BeginProperty Column24 
         EndProperty
         BeginProperty Column25 
            Object.Visible         =   0   'False
         EndProperty
         BeginProperty Column26 
            Object.Visible         =   0   'False
            ColumnWidth     =   464.882
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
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
      ForeColor       =   &H00000080&
      Height          =   300
      Index           =   21
      Left            =   7680
      TabIndex        =   46
      Top             =   2880
      Width           =   90
   End
End
Attribute VB_Name = "frmbrokerdet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim RE As rdoEnvironment
'Dim RC As rdoConnection
Dim ww, broker As New CAtCmpCbo

Private Sub cbobroker_LostFocus()
On Error Resume Next

Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR0 As rdoResultset, RR01 As rdoResultset, RR2 As rdoResultset, rr11 As rdoResultset, RR21 As rdoResultset, RR5 As rdoResultset, RR6 As rdoResultset, BIM As rdoResultset

Set rr = RCC.OpenResultset("SELECT * FROM BROKER WHERE NAME='" & cbobroker.Text & "'")
txtbaddr.Text = rr("ADDR")
txtbno.Text = rr("brno")
Dim STR As String
Call ADCON

Set RR1 = RCC.OpenResultset("SELECT NVL(MAX(DETNO),0) AS SL FROM BROKERDET WHERE RECDT IS NULL AND TYPE='" & txttype.Text & "' AND CACNO=" & Val(txtacno.Text))
If Val(RR1!SL) = 0 Then
cbodate.Text = "ISSUED"
cmdnew.Enabled = True
Else
cbodate.Text = "RETURNED"
cmdold.Enabled = True
End If


If cbodate.Text = "ISSUED" Then
Set RR1 = Nothing
'Dim RR1 As rdoResultset
Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(PAY),0) AS AMT FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND DUETYP='" & txttype.Text & "' AND DET='TO'")
Set RR2 = RCC.OpenResultset("SELECT NVL(SUM(PAY),0) AS AMT FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND DUETYP='" & txttype.Text & "' AND DET='HPN'")
Set RR3 = RCC.OpenResultset("SELECT NVL(SUM(PAY),0) AS AMT FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND DUETYP='" & txttype.Text & "' AND DET='HPC'")
Set RR4 = RCC.OpenResultset("SELECT NVL(SUM(PAY),0) AS AMT FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND DUETYP='" & txttype.Text & "' AND DET='FC'")
Set RR5 = RCC.OpenResultset("SELECT NVL(SUM(PAY),0) AS AMT FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND DUETYP='" & txttype.Text & "' AND DET='Family Card'")
Set RR6 = RCC.OpenResultset("SELECT NVL(SUM(PAY),0) AS AMT FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND DUETYP='" & txttype.Text & "' AND DET='Agri'")
Set RR7 = RCC.OpenResultset("SELECT NVL(SUM(PAY),0) AS AMT FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND DUETYP='" & txttype.Text & "' AND DET='TAX'")
Set rr8 = RCC.OpenResultset("SELECT NVL(SUM(PAY),0) AS AMT FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND DUETYP='" & txttype.Text & "' AND DET='CC'")
Set rr9 = RCC.OpenResultset("SELECT NVL(SUM(PAY),0) AS AMT FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & " AND DUETYP='" & txttype.Text & "' AND DET='NOC'")
LBLTO.Caption = RR1!AMT
LBLHPN.Caption = RR2!AMT
LBLHPC.Caption = RR3!AMT
LBLNOC.Caption = rr9!AMT
LBLRASHEN.Caption = RR5!AMT
LBLAGRI.Caption = RR6!AMT
LBLCC.Caption = rr8!AMT
LBLOTHER.Caption = RR4!AMT 'FC
LBLDETAILS.Caption = RR7!AMT 'TAX
End If


End Sub
Private Sub ADDC()



End Sub
Private Sub cbodate_LostFocus()
Dim detn As rdoResultset
Set detn = RCC.OpenResultset("select nvl(max(detno),0) as maxdet from brokerdet")
txtslno.Text = detn("maxdet") + 1

If cbodate.Text = "ISSUED" Then
TXTTO.Enabled = True
txthpn.Enabled = True
txthpc.Enabled = True
txtnoc.Enabled = True
txtrashen.Enabled = True
txtagri.Enabled = True
txtcc.Enabled = True
txtother.Enabled = True
txttotal.Enabled = True
TXTDETAILS.Enabled = True

'txtslno.Locked = True
ElseIf cbodate.Text = "RETURNED" Then
TXTTO.Enabled = False
txthpn.Enabled = False
txthpc.Enabled = False
txtnoc.Enabled = False
txtrashen.Enabled = False
txtagri.Enabled = False
txtcc.Enabled = False
txtother.Enabled = False
txttotal.Enabled = False
TXTDETAILS.Enabled = False
'txtslno.Text = ""
'txtslno.Enabled = True
'txtslno.Locked = False

End If

End Sub

Private Sub cmdnew_Click()
On Error Resume Next
'If OFCNAM = "OTHER" Then
'MsgBox "HERE NOT IN USE", 16
'Exit Sub
'End If


If Val(txtacno.Text) = 0 Then Exit Sub
'If Val(txttotal.Text) = 0 Then Exit Sub
'If Val(TXTTO.Text) > Val(LBLTO.Caption) Then Exit Sub
'If Val(txthpn.Text) > Val(LBLHPN.Caption) Then Exit Sub
'If Val(txthpc.Text) > Val(LBLHPC.Caption) Then Exit Sub
'If Val(txtnoc.Text) > Val(LBLNOC.Caption) Then Exit Sub
'If Val(TXTDETAILS.Text) > Val(LBLTAX.Caption) Then Exit Sub
'If Val(txtrashen.Text) > Val(LBLRASHEN.Caption) Then Exit Sub
'If Val(txtagri.Text) > Val(LBLAGRI.Caption) Then Exit Sub
'If Val(txtcc.Text) > Val(LBLCC.Caption) Then Exit Sub
'If Val(txtother.Text) > Val(LBLOTHER.Caption) Then Exit Sub


Dim STR As String
Dim rr As rdoResultset, RR0 As rdoResultset, RR01 As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, rr11 As rdoResultset, RR21 As rdoResultset, RR5 As rdoResultset, RR6 As rdoResultset, BIM As rdoResultset, BMA As rdoResultset

Dim ADT As Date, TDT As Date, DY, DBYI, DBNI, DBTI, DTOI, DTNI, DTTI, DBAMT, DTAMT, BM
Dim GDT As String, RECDT As String, RCSTS As String, BRDET As String, RESP, acn
Dim UPD22 As rdoResultset

Me.MousePointer = 11
cmdnew.Enabled = False
'LGEX = 0
formcoin.txtmainamtpay.Text = Val(txttotal.Text)
formcoin.RP.Caption = "Payment"

formcoin.TXTNAME.Text = "frmduedet"
formcoin.txtacno.Text = txtacno.Text
formcoin.txttype.Text = txttype.Text
formcoin.txtpar.Text = "BROKER-PAYMENT"
'If Val(LGEX) = 1 Then
'Unload formcoin
'Exit Sub
'End If

'Set BIM = RCC.OpenResultset("select NVL(max(Slno),0) as ma from repbill1 where type='VOU'")
'BM = BIM!MA + 1
'If cbodate.Text = "ISSUED" Then
GDT = txtdate.Text
RECDT = ""
'ElseIf cbodate.Text = "RETURNED" Then
'GDT = ""
'RECDT = TXTDATE.Text
'End If

'If OPTBROKER.Value = True Then
RCSTS = "BROKER"
'ElseIf optoffice.Value = True Then
'RCSTS = "OFFICE"
'End If
BRDET = "BR"
If Val(TXTTO.Text) > 0 Then BRDET = BRDET + ",T" + Trim(TXTTO.Text)
If Val(txthpn.Text) > 0 Then BRDET = BRDET + ",HN" + Trim(txthpn.Text)
If Val(txthpc.Text) > 0 Then BRDET = BRDET + ",HC" + Trim(txthpc.Text)
If Val(txtnoc.Text) > 0 Then BRDET = BRDET + ",N" + Trim(txtnoc.Text)
If Val(TXTDETAILS.Text) > 0 Then BRDET = BRDET + ",TX" + Trim(txtother.Text)
If Val(txtrashen.Text) > 0 Then BRDET = BRDET + ",R" + Trim(txtrashen.Text)
If Val(txtagri.Text) > 0 Then BRDET = BRDET + ",A" + Trim(txtagri.Text)
If Val(txtcc.Text) > 0 Then BRDET = BRDET + ",C" + Trim(txtcc.Text)
If Val(txtother.Text) > 0 Then BRDET = BRDET + ",F" + Trim(txtother.Text)

    Set RR0 = RCC.OpenResultset("select NVL(max(slno),0)+1 as sl1 from DUEBYREC")
    Set RR1 = RCC.OpenResultset("SELECT * FROM DUEBYREC WHERE ACNO=" & Val(txtacno.Text) & "  and DUETYP='" & Trim(txttype.Text) & "'   AND CSTS='C'")
    
    If Val(txttotal.Text) <= Val(RR1!actamt) Then
    DBAMT = txttotal.Text
    DTAMT = 0
    Else
    DBAMT = Val(RR1!actamt)
    DTAMT = Val(txttotal.Text) - Val(DBAMT)
        RESP = MsgBox(Trim(txttotal.Text) + " (TOT) - " + Trim(RR1!actamt) + " (DUEBY BAL) = " + Trim(DTAMT) + " CREDIT TO DUETO A/C. CONTINUE", vbYesNo + 32)
        
        If RESP = vbNo Then Exit Sub
    
    End If
    
TDT = txtdate.Text
            If Val(DBAMT) > 0 Then
                Set RR2 = RCC.OpenResultset("SELECT * FROM duemaster WHERE ACNO=" & Val(txtacno.Text) & "  and type='DUEBY'   and duetyp='" & Trim(txttype.Text) & "'")
                ADT = Format(RR1!REPDT, "DD-MMM-YY")
                DY = DateDiff("D", ADT, TDT)
                DBOI = RR1("BALINT")
                DBNI = Round(((Val(RR1("ACTAMT")) * (RR2!Int / 100)) / 30) * DY)
                DBTI = DBOI + DBNI
                Set rr = RCC.OpenResultset("UPDATE DUEBYREC SET CSTS='F' WHERE  DUETYP='" & Trim(txttype.Text) & "' AND ACNO=" & Val(txtacno.Text))
                Set rr = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & RR0!SL1 & "," & Val(txtacno.Text) & ",'DUEBY'," & Val(Val(RR1!actamt) - Val(DBAMT)) & "," & Val(RR2!Int) & ",'" & ADT & "'," & Val(DBAMT) & ",'" & txtdate.Text & "'," & Val(DY) & "," & DBTI & ",0," & Val(Val(DBTI) + Val(RR1("ACTAMT")) - Val(DBAMT)) & ",'T','" & txtcname.Text & "','C',0," & RR1!BAL & ",0," & Val(Val(RR1!BAL) - Val(DBAMT)) & "," & Val(Val(RR1!actamt) - Val(DBAMT)) & ",'" & Trim(Left(cbobroker.Text, 6)) + BRDET & "','" & txttype & "','" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "',0)")
                Set rr = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "',0,'" & txtcname.Text & "',0,0," & Val(DBAMT) & ",'" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "','" & BRDET & "','" & txtdate.Text & "','DUEBY A/C','DUEBY A/C','" & TSNM & "')")
            'BM = BM + 1
            End If
            
            If Val(DTAMT) > 0 Then
            Set RR01 = RCC.OpenResultset("select NVL(max(slno),0)+1 as sl1 from DUEBYREC")
            Set rr11 = RCC.OpenResultset("SELECT * FROM DUETOREC WHERE ACNO=" & Val(txtacno.Text) & "  and DUETYP='" & Trim(txttype.Text) & "'   AND CSTS='C'")
            Set RR21 = RCC.OpenResultset("SELECT * FROM duemaster WHERE ACNO=" & Val(txtacno.Text) & "  and DUETYP='" & Trim(txttype.Text) & "'   and TYPE='DUETO'")
            ADT = Format(rr11!REPDT, "DD-MMM-YY")
            DY = DateDiff("D", ADT, TDT)
            DTOI = rr11("BALINT")
            DTNI = Round(((Val(rr11("ACTAMT")) * (RR21!Int / 100)) / 30) * DY)
            DTTI = DTOI + DTNI
            Set rr = RCC.OpenResultset("UPDATE DUETOREC SET CSTS='F' WHERE  DUETYP='" & Trim(txttype.Text) & "' AND ACNO=" & Val(txtacno.Text))
            Set rr = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & RR01!SL1 & "," & Val(txtacno.Text) & ",'DUETO'," & Val(Val(rr11!actamt) + Val(DTAMT)) & "," & Val(RR21!Int) & ",'" & ADT & "',0,'" & txtdate.Text & "'," & Val(DY) & "," & DTTI & ",0," & Val(Val(DTTI) + Val(rr11("ACTAMT")) + Val(DTAMT)) & ",'T','" & txtcname.Text & "','C',0," & rr11!BAL & "," & Val(DTAMT) & "," & Val(Val(rr11!BAL) + Val(DTAMT)) & "," & Val(Val(rr11!actamt) + Val(DTAMT)) & ",'" & Trim(Left(cbobroker.Text, 6)) + BRDET & "','" & Trim(txttype.Text) & "','" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "' )")
            Set rr = RCC.OpenResultset("insert into daybook values (" & Val(txtacno.Text) & ",'" & txttype.Text & "',0,'" & txtcname.Text & "',0,0," & Val(DTAMT) & ",'" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "','" & BRDET & "','" & txtdate.Text & "','DUETO A/C','DUETO A/C','" & TSNM & "')")
                    
            End If
    
    'End If
'Exit Sub
Set rr = RCC.OpenResultset("insert into brokerdet values('" & cbobroker.Text & "','" & txtbaddr.Text & "','" & GDT & "','" & RECDT & "','" & txttype.Text & "'," & txtacno.Text & ",'" & txtcname.Text & "','" & txtcaddr.Text & "','" & txtreg.Text & "','" & txtmodel.Text & "','" & txtmake.Text & "'," & Val(TXTTO.Text) & "," & Val(txthpn.Text) & "," & Val(txthpc.Text) & "," & Val(txtbno.Text) & "," & Val(txtnoc.Text) & "," & Val(txtrashen.Text) & "," & Val(txtagri.Text) & "," & Val(txtcc.Text) & "," & Val(txtother.Text) & "," & Val(txttotal.Text) & ",'" & txtrto1.Text & "','" & txtrto2.Text & "','','" & RCSTS & "','T'," & Val(txtslno.Text) & "," & Val(TXTDETAILS.Text) & ")")

txtbrname.Text = cbobroker.Text
    
    
Call ADCON
'If Val(txttotal.Text) > 0 Then
'
'End If
Me.MousePointer = 1


If Val(txttotal.Text) > 0 Then
    
    If Trim(cbobroker.Text) = "MURALI J" Or Trim(cbobroker.Text) = "Sekar BR" Or Trim(cbobroker.Text) = "Nagaraj BR" Then
    'If Trim(cbobroker.Text) = "MURALI J" Then
       acn = 14
        
        If Trim(cbobroker.Text) = "Sekar BR" Then acn = 39
        If Trim(cbobroker.Text) = "Nagaraj BR" Then acn = 40

        ADT = Format(Now, "DD-MMM-YY")
        DY = DateDiff("D", ADT, TDT)
        DBOI = 0
        DBNI = 0
        DBTI = 0
                
        Set RR1 = Nothing
        Set RR2 = Nothing
        Set RR1 = RCC.OpenResultset("SELECT * FROM DUEBYREC WHERE ACNO=" & acn & "  and DUETYP='SHR'   AND CSTS='C'")
        Set RR2 = RCC.OpenResultset("SELECT * FROM duemaster WHERE ACNO=" & acn & "  and DUETYP='SHR'   and TYPE='DUEBY'")
        ADT = Format(RR1!REPDT, "DD-MMM-YY")
        DY = DateDiff("D", ADT, TDT)
        DBOI = RR1("BALINT")
        DBNI = Round(((Val(RR1("ACTAMT")) * (RR2!Int / 100)) / 30) * DY)
        DBTI = DBOI + DBNI
        Set rr = RCC.OpenResultset("UPDATE DUEBYREC SET CSTS='F' WHERE ACNO=" & acn & " AND DUETYP='SHR' AND CSTS='C'")
        
        Set rr = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & RR0!SL1 + 2 & "," & acn & ",'DUEBY'," & Val(Val(RR1!actamt) + Val(txttotal.Text)) & "," & Val(RR2!Int) & ",'" & ADT & "',0,'" & txtdate.Text & "'," & Val(DY) & "," & DBTI & ",0," & Val(DBTI) + Val(RR1!actamt) + Val(txttotal.Text) & ",'T','" & RR2!name & "','C',0," & Val(RR1!BAL) & "," & Val(txttotal.Text) & "," & Val(Val(RR1!BAL) + Val(txttotal.Text)) & "," & Val(Val(RR1!actamt) + Val(txttotal.Text)) & ",'" & Trim(txttype.Text) + Trim(txtacno.Text) + BRDET & "','SHR','" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "',0 )")
        
        'Set BMA = RCC.OpenResultset("select NVL(max(Slno),0)+1 as ma from repbill1 where type='BDUEBY'")
        Set rr = RCC.OpenResultset("insert into daybook values (" & acn & ",'SHR',0,'" & RR2!name & "',0," & Val(txttotal.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "','" & Trim(txttype.Text) + Trim(txtacno.Text) + BRDET & "','" & txtdate.Text & "','DUEBY A/C','DUEBY A/C','" & TSNM & "')")
        'Set RR = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & Val(BMA!MA) & " WHERE TYPE='BDUEBY'")

    
    Else
    'Dim BIM As rdoResultset
    
'''If Right(Printer.DeviceName, 16) = "TVS MSP 250 Gold" Then
'''Printer.PaperSize = 122
'''ElseIf Right(Printer.DeviceName, 15) = "TVS HD 250 Gold" Then
'''Printer.PaperSize = 122
'''End If
'''
'''    Printer.FontName = "Times new roman"
'''    Printer.FontSize = 24
'''    If txttype.Text = "RT" Then
'''    Printer.Print "                                RAJA TRADERS"
'''    Printer.FontSize = 12
'''    Printer.Print "                                                    No: 18/1, Nagalapuram Road, Uthukottai - 602 026.      "
'''    Else
'''    Printer.Print "                        RAJA AUTO TRADERS                         "
'''    Printer.FontSize = 12
'''    Printer.Print "                                                    No: 18, Nagalapuram Road, Uthukottai - 602 026.      "
'''    End If
'''    '''''Printer.FontSize = 10
'''    Printer.Print "                                       Ph No : 27630750 Cell : 9443068125, 9791315900, 9445680666"
'''    Printer.FontSize = 16
'''    'Printer.Print
'''    Printer.Print "                                                          VOUCHER                           "
'''    Printer.FontSize = 12
'''    Printer.Print "============================================================================================================="
'''    'Printer.Print "                                                 Received from "" THE RAJA AUTO TRADERS"; " "
'''    Printer.FontSize = 14
'''    Printer.Print "V.No : " & BM & "                       A/C No : " & txttype.Text & " - " & txtacno.Text & "                   NAME :   " & txtcname.Text & "   "
'''    Printer.FontSize = 12
'''    Printer.Print "Details                                                                                          "
'''    Printer.Print "-------------"
'''    Printer.FontSize = 10
'''    Printer.Print "TO   : " & TXTTO.Text & "       RATION  :" & txtrashen.Text & "                       BR.NAME : " & cbobroker.Text & "                                                                       "
'''    Printer.Print "HPN  : " & txthpn.Text & "          AGRI  : " & txtagri.Text & "                           REG. NO : " & txtreg.Text & ""
'''    Printer.Print "HPC  : " & txthpc.Text & "            CC  :" & txtcc.Text & "                      MAKE     : " & txtmake.Text & ""
'''    Printer.Print "NOC  : " & txtnoc.Text & "        FC  : " & txtother.Text & "                      MODEL   : " & txtmodel.Text & ""
'''    Printer.Print "TAX  : " & TXTDETAILS.Text & ""
'''    Printer.FontSize = 12
'''    Printer.Print "DETAILS :  DUEBY : " & DBAMT & " + DUETO : " & DTAMT & "                                                                                                    "
'''    Printer.Print
'''    Printer.FontSize = 16
'''    Printer.FontBold = True
'''    Printer.Print "Rupees   :     " & txttotal.Text & ""
'''    Printer.FontSize = 12
'''    Printer.FontBold = False
'''    'Printer.Print "                            (" & BILLDOC.Text & ")"
'''    'Printer.Print
'''    'Printer.Print
'''    Printer.Print "Passed for Payment                                                                                                                   Received Payment"
'''    Printer.Print
'''    Printer.Print
'''    Printer.Print "(Managing Director)                                                                                                                      (Signature)"
'''    Printer.Print "========================================================================================================="
'''    Printer.EndDoc
'''
    formcoin.Show
    End If
'''Set RR = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & BM & " WHERE TYPE='VOU'")

End If
Call CLR


End Sub
Private Sub CLR()
TXTTO.Text = ""
txthpn.Text = ""
txthpc.Text = ""
txtnoc.Text = ""
txtrashen.Text = ""
txtagri.Text = ""
txtcc.Text = ""
txtother.Text = ""
TXTDETAILS.Text = ""
txttotal.Text = ""
txtrto1.Text = ""
txtrto2.Text = ""

End Sub
Private Sub stsval()
If OPTBROKER.Value = False And optoffice.Value = False Then
MsgBox "Please select RC BOOK STATUS !!"
OPTBROKER.SetFocus
End If
End Sub
Private Sub cmdnew_GotFocus()
Call stsval
End Sub

Private Sub cmdold_Click()
Dim rr  As rdoResultset
Dim BRN As String

Dim RCSTS As String

Dim STR As String

BRN = cbobroker.Text
RCSTS = cbobroker.Text

cmdold.Enabled = False

Set rr = RCC.OpenResultset("update brokerdet set BNAME='" & BRN & "', sts='F', recdt='" & txtdate.Text & "', rto1= '" & txtrto1.Text & "',rto2='" & txtrto2.Text & "',rto3='',rcsts='" & RCSTS & "' where   type='" & txttype.Text & "' and cacno=" & Val(txtacno.Text))

Call CLR
txtbrname.Text = cbobroker.Text


Call ADCON
End Sub
Private Sub ADCON()
Dim STR As String
'CMD11.CommandText = "SELECT * FROM BROKERdet WHERE bNAME='" & cbobroker.Text & "'"

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM BROKERdet WHERE bNAME='" & cbobroker.Text & "'"
CMD.CommandType = adCmdText
'Adodc1.RecordSource = str
'Adodc1.Refresh
Set DataGrid1.DataSource = CMD.Execute
DataGrid1.Refresh

End Sub
Private Sub cmdold_GotFocus()
Call stsval

End Sub

Private Sub Command1_Click()
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("delete from brokerdet where   bname='" & txtbrname.Text & "' and type='" & txttype.Text & "'and cacno=" & txtacno.Text & " ")
Unload Me
'frmsai.txtbrname.Text = ""
'frmsai.TXTRCSTS.Text = ""

End Sub

Private Sub Command2_Click()
Unload Me

End Sub


Private Sub Command3_Click()



End Sub

Private Sub Form_Activate()
On Local Error Resume Next
Dim DET As rdoResultset
Set DET = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & Val(txtacno.Text) & " AND TYPE='" & txttype.Text & "'")
txtmodel.Text = DET("MODEL")
txtreg.Text = DET("REG")
txtmake.Text = DET("MAKE")
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 39 Or KeyAscii = 34 Or KeyAscii = 59 Then KeyAscii = 0
End Sub

Private Sub Form_Load()
On Error Resume Next
Dim rr As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, RR3 As rdoResultset, RR4 As rdoResultset, RR5 As rdoResultset, RR6 As rdoResultset, RR7 As rdoResultset, rr8 As rdoResultset, rr9 As rdoResultset
Dim detn As rdoResultset
Dim STR As String
'LGEX = 0
Call MDL.rdoconn
'If Val(LGEX) = 1 Then
'Exit Sub
'End If
broker.Init cbobroker
'Set RE = rdoEnvironments(0)
'Set RC = RE.OpenConnection("uktha", rdDriverNoPrompt, False, "uid=raj;pwd=sai_baba")
Set rr = RCC.OpenResultset("select DISTINCT NAME from broker WHERE BRNO>0 ORDER BY NAME ")
Do
cbobroker.AddItem rr("name")
rr.MoveNext
Loop Until rr.EOF


txtdate.Text = Format(Now, "dd-mmm-yy")
STR = "SELECT * FROM BROKERdet WHERE bNAME=''"
Adodc1.RecordSource = STR
Adodc1.Refresh
DataGrid1.Refresh

Exit Sub

End Sub

Private Sub Form_Unload(Cancel As Integer)
'frmsai.Show

End Sub

Private Sub txtagri_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txtagri_LostFocus()
If cbodate.Text <> "ISSUED" Then Exit Sub
Call ADDI

    If Val(txtagri.Text) > Val(LBLAGRI.Caption) Then
    'MsgBox "AGRI ERROR", 16
    If MsgBox("AGRI ERROR. ADD DUETO ?....", vbYesNo + 32) = vbNo Then txtrashen = 0
    'fmlogin.Command1.Enabled = False
    'fmlogin.txtUser.Locked = True
    'fmlogin.Show 1
    'EXIT SUB
    End If

End Sub

Private Sub TXTCC_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txtcc_LostFocus()
If cbodate.Text <> "ISSUED" Then Exit Sub
Call ADDI

    If Val(txtcc.Text) > Val(LBLCC.Caption) Then
    'MsgBox "CC ERROR", 16
    If MsgBox("CC ERROR. ADD DUETO ?....", vbYesNo + 32) = vbNo Then txtrashen = 0
    'fmlogin.Command1.Enabled = False
    'fmlogin.txtUser.Locked = True
    'fmlogin.Show 1
    'EXIT SUB
    End If

End Sub

Private Sub TXTDETAILS_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTDETAILS_LostFocus()
If cbodate.Text <> "ISSUED" Then Exit Sub
Call ADDI

    If Val(TXTDETAILS.Text) > Val(LBLTAX.Caption) Then
    'MsgBox "TAX ERROR", 16
    If MsgBox("TAX ERROR. ADD DUETO ?....", vbYesNo + 32) = vbNo Then txtrashen = 0
    'fmlogin.Command1.Enabled = False
    'fmlogin.txtUser.Locked = True
    'fmlogin.Show 1
    'EXIT SUB
    End If

End Sub

Private Sub TXTHPC_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txthpc_LostFocus()
If cbodate.Text <> "ISSUED" Then Exit Sub
Call ADDI

    If Val(txthpc.Text) > Val(LBLHPC.Caption) Then
    'MsgBox "HPC ERROR", 16
    If MsgBox("HPC ERROR. ADD DUETO ?....", vbYesNo + 32) = vbNo Then txtrashen = 0
    'fmlogin.Command1.Enabled = False
    'fmlogin.txtUser.Locked = True
    'fmlogin.Show 1
    'EXIT SUB
    End If


End Sub

Private Sub TXTHPN_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txthpn_LostFocus()
If cbodate.Text <> "ISSUED" Then Exit Sub
Call ADDI

    If Val(txthpn.Text) > Val(LBLHPN.Caption) Then
    'MsgBox "HPN ERROR", 16
    If MsgBox("HPN ERROR. ADD DUETO ?....", vbYesNo + 32) = vbNo Then txtrashen = 0
    'fmlogin.Command1.Enabled = False
    'fmlogin.txtUser.Locked = True
    'fmlogin.Show 1
    'EXIT SUB
    End If

End Sub

Private Sub TXTNOC_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTNOC_LostFocus()
If cbodate.Text <> "ISSUED" Then Exit Sub
Call ADDI

    If Val(txtnoc.Text) > Val(LBLNOC.Caption) Then
    'MsgBox "NOC ERROR", 16
    If MsgBox("NOC ERROR. ADD DUETO ?....", vbYesNo + 32) = vbNo Then txtrashen = 0
    'fmlogin.Command1.Enabled = False
    'fmlogin.txtUser.Locked = True
    'fmlogin.Show 1
    'EXIT SUB
    End If

End Sub

Private Sub txtother_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txtother_LostFocus()
If cbodate.Text <> "ISSUED" Then Exit Sub
Call ADDI

    If Val(txtother.Text) > Val(LBLOTHER.Caption) Then
   ' MsgBox "FC ERROR", 16
    If MsgBox("FC ERROR. ADD DUETO ?....", vbYesNo + 32) = vbNo Then txtrashen = 0
    'fmlogin.Command1.Enabled = False
    'fmlogin.txtUser.Locked = True
    'fmlogin.Show 1
    'EXIT SUB
    End If


End Sub
Private Sub ADDI()

    txttotal.Text = Val(TXTTO.Text) + Val(txthpn.Text) + Val(txthpc.Text) + Val(txtnoc.Text) + Val(txtrashen.Text) + Val(txtagri.Text) + Val(txtcc.Text) + Val(txtother.Text) + Val(TXTDETAILS.Text)

End Sub

Private Sub txtrashen_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txtrashen_LostFocus()
If cbodate.Text <> "ISSUED" Then Exit Sub
Call ADDI

    If Val(txtrashen.Text) > Val(LBLRASHEN.Caption) Then
    'MsgBox "RATION ERROR", 16
    If MsgBox("RATION ERROR. ADD DUETO ?....", vbYesNo + 32) = vbNo Then txtrashen = 0

    'fmlogin.Command1.Enabled = False
    'fmlogin.txtUser.Locked = True
    'fmlogin.Show 1
    'EXIT SUB
    End If

End Sub

Private Sub TXTTO_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub txtto_LostFocus()
If cbodate.Text <> "ISSUED" Then Exit Sub
Call ADDI

    If Val(TXTTO.Text) > Val(LBLTO.Caption) Then
    'MsgBox "TO ERROR", 16
    If MsgBox("TO ERROR. ADD DUETO ?....", vbYesNo + 32) = vbNo Then txtrashen = 0
    'fmlogin.Command1.Enabled = False
    'fmlogin.txtUser.Locked = True
    'fmlogin.Show 1
    'EXIT SUB
    End If
    
End Sub
