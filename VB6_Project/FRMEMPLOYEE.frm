VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDatGrd.ocx"
Begin VB.Form FRMEMPLOYEE 
   BackColor       =   &H00FFFFFF&
   Caption         =   "WORKERS DETAILS"
   ClientHeight    =   7785
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14055
   LinkTopic       =   "Form1"
   ScaleHeight     =   7785
   ScaleWidth      =   14055
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin MSDataGridLib.DataGrid GRID 
      Height          =   6375
      Left            =   7200
      TabIndex        =   24
      Top             =   480
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   11245
      _Version        =   393216
      ForeColor       =   10485760
      HeadLines       =   1
      RowHeight       =   19
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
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
   Begin VB.Frame Frame2 
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   120
      TabIndex        =   20
      Top             =   5520
      Width           =   6975
      Begin VB.CommandButton CMDRES 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Resign"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   5760
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CMDDELETE 
         BackColor       =   &H00FFFFFF&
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
         Height          =   615
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton cmdEDIT 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Edit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   1800
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CMDEXIT 
         BackColor       =   &H00FFFFFF&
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
         Height          =   615
         Left            =   4440
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CMDSAVE 
         BackColor       =   &H00FFFFFF&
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
         Height          =   615
         Left            =   480
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00800000&
      BorderStyle     =   0  'None
      Height          =   6375
      Left            =   120
      TabIndex        =   14
      Top             =   480
      Width           =   6975
      Begin VB.TextBox TXTSAL 
         Appearance      =   0  'Flat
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
         Height          =   360
         Left            =   2760
         TabIndex        =   8
         Top             =   4680
         Width           =   2175
      End
      Begin VB.TextBox TXTDOJ 
         Appearance      =   0  'Flat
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
         Height          =   360
         Left            =   2760
         TabIndex        =   7
         Top             =   4200
         Width           =   4095
      End
      Begin VB.ComboBox TXTDESG 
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
         ItemData        =   "FRMEMPLOYEE.frx":0000
         Left            =   2760
         List            =   "FRMEMPLOYEE.frx":002E
         TabIndex        =   3
         Top             =   2280
         Width           =   4095
      End
      Begin VB.ComboBox TXTAREA 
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
         TabIndex        =   5
         Top             =   3240
         Width           =   4095
      End
      Begin VB.TextBox TXTSLNO 
         Appearance      =   0  'Flat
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
         Height          =   300
         Left            =   2760
         TabIndex        =   0
         Top             =   120
         Width           =   2175
      End
      Begin VB.ComboBox TXTROOT 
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
         TabIndex        =   4
         Top             =   2760
         Width           =   4095
      End
      Begin VB.TextBox TXTADDR 
         Appearance      =   0  'Flat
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
         Height          =   1215
         Left            =   2760
         TabIndex        =   2
         Top             =   960
         Width           =   4095
      End
      Begin VB.TextBox TXTPHNO 
         Appearance      =   0  'Flat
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
         Height          =   360
         Left            =   2760
         TabIndex        =   6
         Top             =   3720
         Width           =   4095
      End
      Begin VB.TextBox TXTCNAME 
         Appearance      =   0  'Flat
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
         Height          =   360
         Left            =   2760
         TabIndex        =   1
         Top             =   480
         Width           =   4095
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SALARY :"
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
         Left            =   1560
         TabIndex        =   27
         Top             =   4800
         Width           =   1020
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DATE OF JOINING :"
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
         Left            =   480
         TabIndex        =   26
         Top             =   4320
         Width           =   2070
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AREA :"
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
         Left            =   1800
         TabIndex        =   25
         Top             =   3360
         Width           =   750
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "EMPLOYEE ID :"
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
         Left            =   960
         TabIndex        =   23
         Top             =   120
         Width           =   1635
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DESIGNATION :"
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
         Left            =   840
         TabIndex        =   19
         Top             =   2400
         Width           =   1680
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ADDRESS :"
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
         Left            =   1320
         TabIndex        =   18
         Top             =   1440
         Width           =   1230
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PH NO :"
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
         Left            =   1680
         TabIndex        =   17
         Top             =   3840
         Width           =   840
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ROUTE :"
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
         Left            =   1680
         TabIndex        =   16
         Top             =   2880
         Width           =   930
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "EMPLOYEE NAME :"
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
         Left            =   480
         TabIndex        =   15
         Top             =   600
         Width           =   2055
      End
   End
   Begin VB.Label LBLDATE 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      Left            =   11760
      TabIndex        =   22
      Top             =   120
      Width           =   75
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "WORKERS DETAILS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   2040
      TabIndex        =   21
      Top             =   0
      Width           =   4095
   End
End
Attribute VB_Name = "FRMEMPLOYEE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdDelete_Click()
On Error Resume Next
Set rr = RCC.OpenResultset("delete from employee where slno=" & Val(TXTSLNO.Text))
Call CLEAR
Call SLNOGEN
Call DESG
End Sub

Private Sub CMDedit_Click()
On Error Resume Next
Set rr = RCC.OpenResultset("update EMPLOYEE set name='" & TXTCNAME.Text & "',desg='" & TXTDESG.Text & "',addr='" & TXTADDR.Text & "',root='" & TXTROOT.Text & "',area='" & TXTAREA.Text & "',phno='" & TXTPHNO.Text & "',DOJ='" & TXTDOJ.Text & "',SAL=" & Val(TXTSAL.Text) & " where slno=" & Val(TXTSLNO.Text))
Call CLEAR
Call SLNOGEN
Call DESG
End Sub

Private Sub cmdexit_Click()
Unload Me

End Sub
Private Sub SLNOGEN()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT NVL(MAX(SLNO),0)+1 AS SLNO FROM EMPLOYEE")
TXTSLNO.Text = rr("SLNO")


End Sub

Private Sub CMDRES_Click()
If fmlogin.txtUser.Text <> "DRS" Then Exit Sub
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("update EMPLOYEE set sts='F' where slno=" & Val(TXTSLNO.Text))
CGRID
End Sub

Private Sub CMDSAVE_Click()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("INSERT INTO EMPLOYEE VALUES(" & Val(TXTSLNO.Text) & ",'" & TXTCNAME.Text & "','" & TXTDESG.Text & "','" & TXTADDR.Text & "','" & TXTROOT.Text & "','" & TXTAREA.Text & "','" & TXTPHNO.Text & "','" & TXTDOJ.Text & "'," & Val(TXTSAL.Text) & ",'T')")
Call CLEAR
Call SLNOGEN
Call DESG

TXTCNAME.SetFocus
End Sub
Private Sub CLEAR()
TXTCNAME.Text = ""
TXTDESG.Text = ""
TXTADDR.Text = ""
TXTPHNO.Text = ""
TXTDOJ.Text = ""
TXTSAL.Text = ""
CMDSAVE.Enabled = True
'TXTAREA.CLEAR
Call root
Call AREA
Call CGRID

End Sub
Private Sub CGRID()
CMD.CommandText = "SELECT * FROM EMPLOYEE ORDER BY SLNO"
Set GRID.DataSource = CMD.Execute
GRID.Refresh
End Sub
Private Sub DataGrid1_Click()

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
Call root
Call SLNOGEN
Call CGRID
LBLDATE.Caption = Format(Date, "DD-MMM-YY")
Call DESG
Call AREA
End Sub
Private Sub root()
On Error Resume Next
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("SELECT DISTINCT ROOT FROM EMPLOYEE  ORDER BY ROOT")
TXTROOT.CLEAR
Do
TXTROOT.AddItem rr("ROOT")
rr.MoveNext
Loop Until rr.EOF
End Sub
Private Sub AREA()
On Error Resume Next
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("SELECT DISTINCT AREA FROM EMPLOYEE  ORDER BY AREA")
TXTAREA.CLEAR
Do
TXTAREA.AddItem rr("AREA")
rr.MoveNext
Loop Until rr.EOF
End Sub
Private Sub DESG()
On Error Resume Next
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("SELECT DISTINCT DESG FROM EMPLOYEE ORDER BY DESG")
TXTDESG.CLEAR

Do
TXTDESG.AddItem rr("DESG")
rr.MoveNext
Loop Until rr.EOF
End Sub

Private Sub GRID_Click()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select * from employee where slno=" & GRID.Columns(0).Text)
TXTSLNO.Text = rr("slno")
TXTCNAME.Text = rr("name")
TXTAREA.Text = rr("area")
TXTROOT.Text = rr("root")
TXTDESG.Text = rr("desg")
TXTADDR.Text = rr("addr")
TXTPHNO.Text = rr("phno")
TXTDOJ.Text = rr("DOJ")
TXTSAL.Text = rr("SAL")

CMDSAVE.Enabled = False
End Sub

Private Sub Text2_Change()

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

End Sub

Private Sub txtROOT_LostFocus()
'Call AREA

End Sub

Private Sub TXTSAL_KeyPress(KeyAscii As Integer)
On Local Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub
