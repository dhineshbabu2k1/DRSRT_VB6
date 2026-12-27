VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FRMAREA1 
   BackColor       =   &H00C0C0C0&
   Caption         =   "RF"
   ClientHeight    =   8085
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12855
   ForeColor       =   &H00FF0000&
   LinkTopic       =   "Form3"
   ScaleHeight     =   8085
   ScaleWidth      =   12855
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboreg 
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
      ItemData        =   "FRMAREA1.frx":0000
      Left            =   4800
      List            =   "FRMAREA1.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1080
      Width           =   2295
   End
   Begin VB.ComboBox txtroot 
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
      ItemData        =   "FRMAREA1.frx":0004
      Left            =   1680
      List            =   "FRMAREA1.frx":0006
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1080
      Width           =   1695
   End
   Begin VB.ComboBox txtarea 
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
      ItemData        =   "FRMAREA1.frx":0008
      Left            =   1680
      List            =   "FRMAREA1.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1680
      Width           =   5415
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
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
      Left            =   7680
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1560
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Back"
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
      Left            =   9480
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1560
      Width           =   1455
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   2400
      Top             =   6720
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
      RecordSource    =   "FINANCE"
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
      Bindings        =   "FRMAREA1.frx":000C
      Height          =   5655
      Left            =   0
      TabIndex        =   5
      Top             =   2520
      Width           =   12615
      _ExtentX        =   22251
      _ExtentY        =   9975
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   12640511
      ForeColor       =   -2147483646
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
      ColumnCount     =   18
      BeginProperty Column00 
         DataField       =   "ACNO"
         Caption         =   "ACNO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   """$""#,##0.00"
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
         DataField       =   "BALANCE"
         Caption         =   "BALANCE"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#,##0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "INT"
         Caption         =   "INT"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "ADDR"
         Caption         =   "ADDR"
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
         DataField       =   "GRNAME"
         Caption         =   "GRNAME"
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
         DataField       =   "PH"
         Caption         =   "PH"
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
      BeginProperty Column08 
         DataField       =   "PHOTO"
         Caption         =   "PHOTO"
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
         DataField       =   "DOC1"
         Caption         =   "DOC1"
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
         DataField       =   "DOC2"
         Caption         =   "DOC2"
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
         DataField       =   "DOC3"
         Caption         =   "DOC3"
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
      BeginProperty Column13 
         DataField       =   "DAT"
         Caption         =   "DAT"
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
         DataField       =   "LASTDT"
         Caption         =   "LASTDT"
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
         DataField       =   "GRADDR"
         Caption         =   "GRADDR"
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
         DataField       =   "DOCDESC"
         Caption         =   "DOCDESC"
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
            ColumnWidth     =   810.142
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2445.166
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            ColumnWidth     =   1305.071
         EndProperty
         BeginProperty Column03 
            Alignment       =   1
            ColumnWidth     =   675.213
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   3195.213
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   2775.118
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1604.976
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1874.835
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   14.74
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   1200.189
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   1140.095
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   1349.858
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   959.811
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   1635.024
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   14.74
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   1035.213
         EndProperty
         BeginProperty Column16 
            ColumnWidth     =   1454.74
         EndProperty
         BeginProperty Column17 
            ColumnWidth     =   14.74
         EndProperty
      EndProperty
   End
   Begin VB.Label Label2 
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
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   3600
      TabIndex        =   9
      Top             =   1080
      Width           =   1065
   End
   Begin VB.Label LBLROOT 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Root :"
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
      Left            =   840
      TabIndex        =   8
      Top             =   1080
      Width           =   750
   End
   Begin VB.Label LBLAREA 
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
      Left            =   720
      TabIndex        =   7
      Top             =   1680
      Width           =   735
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      BackStyle       =   0  'Transparent
      Caption         =   "SAI GROUP FINANCE"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   855
      Left            =   240
      TabIndex        =   6
      Top             =   0
      Width           =   12015
   End
End
Attribute VB_Name = "FRMAREA1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection

Private Sub cmdexit_Click()
'de.cn.close
Unload Me
'Call MDL.ena

main.Show
End Sub



Private Sub cmdok_Click()
Dim CMD As String
If cboreg.Text = "" Then
If TXTAREA.Text = "" Then
CMD = "select * from finance where root = '" & TXTROOT.Text & "' AND STS='T' AND BALANCE>0 order by name"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
Else
CMD = "select * from finance where root = '" & TXTROOT.Text & "' AND AREA = '" & TXTAREA.Text & "' AND STS='T' AND BALANCE>0 order by name"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End If
Else
CMD = "select * from finance where reg = '" & cboreg.Text & "' AND STS='T' AND BALANCE>0 order by name"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End If

End Sub


Private Sub Command1_Click()
Unload Me
'FRMPAY.Show
End Sub

Private Sub DataGrid1_DblClick()
' FRMPAY.txtacno.Text = DataGrid1.Columns(0).Text
' FRMPAY.Show
' 'Unload Me
 
End Sub

Private Sub Form_Load()
On Error Resume Next
Dim rr As rdoResultset
Dim CMD As String
Dim RR1 As rdoResultset
Dim RR4 As rdoResultset
cboreg.Text = ""

Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
TXTAREA.CLEAR

cmdok.Enabled = False
CMD = "select * from finance where NAME=''"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh


Set RR1 = RCC.OpenResultset("select distinct root from finance WHERE BALANCE>0 order by root")
Do
TXTROOT.AddItem RR1("root")
RR1.MoveNext
Loop Until RR1.EOF

Set RR4 = RCC.OpenResultset("select reg from finance WHERE BALANCE>0 order by reg")
Do
cboreg.AddItem RR4("reg")
RR4.MoveNext
Loop Until RR4.EOF




End Sub




Private Sub txtarea_GotFocus()
cmdok.Enabled = True
End Sub

Private Sub txtROOT_LostFocus()
On Error GoTo ERR
Dim rr As rdoResultset


Set rr = RCC.OpenResultset("select  distinct area from finance where root='" & TXTROOT.Text & "' order by area")
TXTAREA.CLEAR

Do
TXTAREA.AddItem rr("area")
rr.MoveNext
Loop Until rr.EOF
Exit Sub
ERR:
If ERR.Number = 40009 Then
Resume Next
End If

End Sub

Private Sub txtname_GotFocus()
cmdok.Enabled = True
End Sub


