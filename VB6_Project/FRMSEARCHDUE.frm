VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FRMSEARCHDUE 
   BackColor       =   &H00FFFFC0&
   Caption         =   "DUE SEARCHING"
   ClientHeight    =   9360
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   17025
   LinkTopic       =   "Form1"
   ScaleHeight     =   9360
   ScaleWidth      =   17025
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.ComboBox TXTDUETYP 
      BackColor       =   &H00FFFFFF&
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
      ItemData        =   "FRMSEARCHDUE.frx":0000
      Left            =   3480
      List            =   "FRMSEARCHDUE.frx":0016
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   1080
      Width           =   1695
   End
   Begin VB.ComboBox TXTTYPE 
      BackColor       =   &H00FFFFFF&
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
      ItemData        =   "FRMSEARCHDUE.frx":0039
      Left            =   1920
      List            =   "FRMSEARCHDUE.frx":0043
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1080
      Width           =   1455
   End
   Begin VB.ComboBox TXTROU 
      BackColor       =   &H00FFFFFF&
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
      ItemData        =   "FRMSEARCHDUE.frx":0055
      Left            =   1920
      List            =   "FRMSEARCHDUE.frx":0057
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   600
      Width           =   3135
   End
   Begin VB.ComboBox TXTAREA 
      BackColor       =   &H00FFFFFF&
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
      ItemData        =   "FRMSEARCHDUE.frx":0059
      Left            =   6600
      List            =   "FRMSEARCHDUE.frx":005B
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   600
      Width           =   3135
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&REPORT"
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
      Left            =   11880
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox TXTNAME 
      BackColor       =   &H00FFFFFF&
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
      Left            =   6600
      TabIndex        =   3
      Top             =   1080
      Width           =   3135
   End
   Begin VB.CommandButton Command1 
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
      Height          =   615
      Left            =   13560
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   840
      Width           =   1575
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&OK"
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
      Left            =   10200
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   840
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   840
      Top             =   5040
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
      Connect         =   "DSN=DSNRTMF"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "DSNRTMF"
      OtherAttributes =   ""
      UserName        =   "rtMF"
      Password        =   "SAI_BABA"
      RecordSource    =   "DUEMASTER"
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
      Bindings        =   "FRMSEARCHDUE.frx":005D
      Height          =   6855
      Left            =   120
      TabIndex        =   12
      Top             =   1680
      Width           =   15615
      _ExtentX        =   27543
      _ExtentY        =   12091
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777215
      ForeColor       =   0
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
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "DAT"
         Caption         =   "DATE"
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
         DataField       =   "DUETYP"
         Caption         =   "DUETYPE"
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
      BeginProperty Column04 
         DataField       =   "AMT"
         Caption         =   "AMT"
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
      BeginProperty Column06 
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
      BeginProperty Column07 
         DataField       =   "SO"
         Caption         =   "SO"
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
            ColumnWidth     =   1484.787
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1230.236
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1470.047
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2865.26
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1260.284
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1950.236
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   3119.811
         EndProperty
      EndProperty
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TYPE :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   720
      TabIndex        =   11
      Top             =   1080
      Width           =   840
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ROUTE :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   720
      TabIndex        =   10
      Top             =   600
      Width           =   1080
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "AREA :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5400
      TabIndex        =   9
      Top             =   600
      Width           =   900
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "NAME :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5400
      TabIndex        =   8
      Top             =   1080
      Width           =   915
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      BackStyle       =   0  'Transparent
      Caption         =   "SAI GROUP FINANCE - ALL SEARCHING"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   855
      Index           =   0
      Left            =   -240
      TabIndex        =   7
      Top             =   0
      Width           =   12015
   End
End
Attribute VB_Name = "FRMSEARCHDUE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
'Dim RCC As rdoConnection

Private Sub cmdexit_Click()
'de.cn.close
Unload Me
'Call MDL.ena

main.Show
End Sub

Private Sub cmdok_Click()
Dim CMD As String

CMD = "select * from DUEMASTER where NAME like '" & TXTAREA.Text & "%' and TYPE='" & TXTTYPE.Text & "'"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End Sub


Private Sub Command1_Click()
Unload Me
main.Show
End Sub


Private Sub Command2_Click()
On Error Resume Next
CMD.CommandText = "sELECT * FROM DUEMASTER WHERE TYPE='" & TXTTYPE.Text & "' AND DUETYP='" & TXTDUETYP.Text & "'  ORDER BY ACNO "
Set REPDF.DataSource = CMD.Execute
REPDF.Show


End Sub

Private Sub DataGrid1_DblClick()
On Error Resume Next
If TXTTYPE.Text = "DUETO" Then
FRMDUETOREC.TXTACNO.Text = DataGrid1.Columns("ACNO").Text
FRMDUETOREC.TXTDTYP.Text = DataGrid1.Columns("DUETYPE").Text
FRMDUETOREC.Show
ElseIf TXTTYPE.Text = "DUEBY" Then
FRMDUEBYREC.TXTACNO.Text = DataGrid1.Columns("ACNO").Text
FRMDUEBYREC.TXTDTYP.Text = DataGrid1.Columns("DUETYPE").Text
FRMDUEBYREC.Show
End If
Unload Me

End Sub

Private Sub Form_Load()
Dim rr As rdoResultset
Dim CMD As String
Dim RR1 As rdoResultset
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
'Call txtROUGotFocus
'Call txtarea_GotFocus
'cmdok.Enabled = False
CMD = "select * from DUEMASTER where name=''"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
'TXTTYPE.Text = "DF"
TXTDUETYP.Text = "SHR"
End Sub

Private Sub txtROU_GotFocus()
On Error Resume Next
Dim rr As rdoResultset
Call MDL.rdoconn
Set rr = RCC.OpenResultset("SELECT DISTINCT ROOT FROM DUEMASTER WHERE TYPE='" & TXTTYPE.Text & "'  order by ROOT")
TXTROU.CLEAR
Do
TXTROU.AddItem rr("ROOT")
rr.MoveNext
Loop Until rr.EOF


End Sub
Private Sub txtarea_GotFocus()
On Error Resume Next
Dim rr As rdoResultset
Call MDL.rdoconn
Set rr = RCC.OpenResultset("SELECT DISTINCT AREA FROM DUEMASTER WHERE ROOT='" & TXTROU.Text & "' and TYPE='" & TXTTYPE.Text & "' AND ROOT='" & TXTROU.Text & "' order by AREA ")
TXTAREA.CLEAR
Do
TXTAREA.AddItem rr("AREA ")
rr.MoveNext
Loop Until rr.EOF


End Sub

Private Sub TXTNAME_KeyUp(KeyCode As Integer, Shift As Integer)
On Error Resume Next

Dim CMD As String
If TXTROU.Text <> "" And TXTAREA.Text <> "" Then
CMD = "select * from DUEMASTER where (NAME LIKE '" & TXTNAME.Text & "%' or NAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAME.Text) & "%' OR NAME LIKE '" & UCase(TXTNAME.Text) & "%') AND AREA ='" & TXTAREA.Text & "' AND ROOT='" & TXTROU.Text & "' AND TYPE='" & TXTTYPE.Text & "' AND DUETYP='" & TXTDUETYP.Text & "' order by name"
ElseIf TXTROU.Text = "" And TXTAREA.Text <> "" Then
CMD = "select * from DUEMASTER where (NAME LIKE '" & TXTNAME.Text & "%' or NAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAME.Text) & "%' OR NAME LIKE '" & UCase(TXTNAME.Text) & "%') AND AREA ='" & TXTAREA.Text & "' AND TYPE='" & TXTTYPE.Text & "' AND DUETYP='" & TXTDUETYP.Text & "' order by name"
ElseIf TXTROU.Text <> "" And TXTAREA.Text = "" Then
CMD = "select * from DUEMASTER where (NAME LIKE '" & TXTNAME.Text & "%' or NAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAME.Text) & "%' OR NAME LIKE '" & UCase(TXTNAME.Text) & "%') AND ROOT='" & TXTROU.Text & "' AND TYPE='" & TXTTYPE.Text & "' AND DUETYP='" & TXTDUETYP.Text & "' order by name"
ElseIf TXTROU.Text = "" And TXTAREA.Text = "" Then
CMD = "select * from DUEMASTER where (NAME LIKE '" & TXTNAME.Text & "%' or NAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAME.Text) & "%' OR NAME LIKE '" & UCase(TXTNAME.Text) & "%') AND TYPE='" & TXTTYPE.Text & "' AND DUETYP='" & TXTDUETYP.Text & "' order by name"
End If

Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End Sub

