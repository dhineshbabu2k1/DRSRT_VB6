VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FRMREMSEA 
   BackColor       =   &H00C0FFFF&
   Caption         =   "REMARK REPORT"
   ClientHeight    =   8970
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   16470
   LinkTopic       =   "Form1"
   ScaleHeight     =   8970
   ScaleWidth      =   16470
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.ComboBox TXTNAM 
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
      ItemData        =   "FRMREMSEA.frx":0000
      Left            =   3600
      List            =   "FRMREMSEA.frx":0013
      TabIndex        =   1
      Top             =   720
      Width           =   5175
   End
   Begin VB.CommandButton CMDSEA 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&SEARCH"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   13080
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   600
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.ComboBox TXTTYP 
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
      ItemData        =   "FRMREMSEA.frx":002C
      Left            =   1320
      List            =   "FRMREMSEA.frx":003F
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   720
      Width           =   975
   End
   Begin VB.CommandButton CMDREP 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&REPORT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   8880
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   600
      Width           =   1815
   End
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&EXIT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   10800
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   600
      Width           =   1935
   End
   Begin MSDataGridLib.DataGrid DG 
      Bindings        =   "FRMREMSEA.frx":0058
      Height          =   7935
      Left            =   120
      TabIndex        =   7
      Top             =   1320
      Width           =   12615
      _ExtentX        =   22251
      _ExtentY        =   13996
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777215
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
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
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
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
      BeginProperty Column03 
         DataField       =   "REM"
         Caption         =   "REMARK"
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
            ColumnWidth     =   1035.213
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2865.26
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   7455.119
         EndProperty
      EndProperty
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "NAME :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000040&
      Height          =   375
      Left            =   2400
      TabIndex        =   8
      Top             =   720
      Width           =   1095
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "TYPE :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000040&
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   720
      Width           =   1095
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "REMARK REPORT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   3735
   End
End
Attribute VB_Name = "FRMREMSEA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
On Error Resume Next
Unload Me
End Sub

Private Sub cmdrep_Click()
On Error Resume Next
If TXTTYP.Text = "ALL" Then
CMD.CommandText = "SELECT ACNO,TYPE,REM,HNAME AS NAME,HSO AS FNAM,HADDR AS ADDR,HROOT AS ROU,HAREA AS AREA FROM NEWENTRY WHERE REM<>' ' AND (HNAME LIKE '" & TXTNAM.Text & "%' or HNAME LIKE '" & StrConv(TXTNAM.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAM.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAM.Text) & "%') union SELECT ACNO,TYPE,REM,NAME,SO AS FNAM,ADDR,ROOT AS ROU,AREA FROM MINEW WHERE REM<>' ' AND (NAME LIKE '" & TXTNAM.Text & "%' or NAME LIKE '" & StrConv(TXTNAM.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAM.Text) & "%' OR NAME LIKE '" & UCase(TXTNAM.Text) & "%') order by NAME"
ElseIf TXTTYP.Text = "MI" Then
CMD.CommandText = "SELECT ACNO,TYPE,REM,NAME,SO AS FNAM,ADDR,ROOT AS ROU,AREA FROM MINEW WHERE REM<>' ' AND (NAME LIKE '" & TXTNAM.Text & "%' or NAME LIKE '" & StrConv(TXTNAM.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAM.Text) & "%' OR NAME LIKE '" & UCase(TXTNAM.Text) & "%') ORDER BY NAME"
Else
CMD.CommandText = "SELECT ACNO,TYPE,REM,HNAME AS NAME,HSO AS FNAM,HADDR AS ADDR,HROOT AS ROU,HAREA AS AREA FROM NEWENTRY WHERE TYPE='" & TXTTYP.Text & "' AND REM<>' ' AND (HNAME LIKE '" & TXTNAM.Text & "%' or HNAME LIKE '" & StrConv(TXTNAM.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAM.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAM.Text) & "%') ORDER BY HNAME "
End If

CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText
Set RPTREM.DataSource = CMD.Execute
RPTREM.Show
End Sub

Private Sub DG_DBLClick()
On Error Resume Next
If Val(DG.Columns(1).Text) = 0 Then Exit Sub
If DG.Columns(0).Text = "MF" Then
frmsaiMF.TXTACNO.Text = DG.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DG.Columns("TYPE").Text
frmsaiMF.Show
ElseIf DG.Columns(0).Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DG.Columns("ACNO").Text
'frmSGFrec.TXTTYPE.Text = DG.Columns("TYPE").Text
frmsgfrec.Show
ElseIf DG.Columns(0).Text = "DF" Then
frmsai.TXTACNO.Text = DG.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DG.Columns("TYPE").Text
frmsai.Show
ElseIf DG.Columns(0).Text = "WF" Then
FRMWFREP.TXTACNO.Text = DG.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DG.Columns("TYPE").Text
FRMWFREP.Show
ElseIf DG.Columns(0).Text = "MI" Then
FRMMIREC.TXTACNO.Text = DG.Columns(1).Text
FRMMIREC.Show
End If
Unload Me


End Sub

Private Sub Form_Load()
On Error Resume Next
Call MDL.rdoconn
'If Val(LGEX) = 1 Then
'Exit Sub
'End If
TXTTYP.Text = "ALL"
TXTNAMGotFocus
End Sub


Private Sub TXTNAMGotFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT HNAME AS NAME FROM NEWENTRY WHERE REM<>' ' union SELECT DISTINCT NAME FROM MINEW WHERE REM<>' ' order by NAME")
TXTNAM.CLEAR
Do
TXTNAM.AddItem rr("NAME")
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub TXTNAM_KeyUp(KeyCode As Integer, Shift As Integer)
On Error Resume Next
If TXTTYP.Text = "ALL" Then
CMD.CommandText = "SELECT ACNO,TYPE,REM,HNAME AS NAME,HSO AS FNAM,HADDR AS ADDR,HROOT AS ROU,HAREA AS AREA FROM NEWENTRY WHERE REM<>' ' AND (HNAME LIKE '" & TXTNAM.Text & "%' or HNAME LIKE '" & StrConv(TXTNAM.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAM.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAM.Text) & "%') union SELECT ACNO,TYPE,REM,NAME,SO AS FNAM,ADDR,ROOT AS ROU,AREA FROM MINEW WHERE REM<>' ' AND (NAME LIKE '" & TXTNAM.Text & "%' or NAME LIKE '" & StrConv(TXTNAM.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAM.Text) & "%' OR NAME LIKE '" & UCase(TXTNAM.Text) & "%') order by NAME"
ElseIf TXTTYP.Text = "MI" Then
CMD.CommandText = "SELECT ACNO,TYPE,REM,NAME,SO AS FNAM,ADDR,ROOT AS ROU,AREA FROM MINEW WHERE REM<>' ' AND (NAME LIKE '" & TXTNAM.Text & "%' or NAME LIKE '" & StrConv(TXTNAM.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAM.Text) & "%' OR NAME LIKE '" & UCase(TXTNAM.Text) & "%') ORDER BY NAME"
Else
CMD.CommandText = "SELECT ACNO,TYPE,REM,HNAME AS NAME,HSO AS FNAM,HADDR AS ADDR,HROOT AS ROU,HAREA AS AREA FROM NEWENTRY WHERE TYPE='" & TXTTYP.Text & "' AND REM<>' ' AND (HNAME LIKE '" & TXTNAM.Text & "%' or HNAME LIKE '" & StrConv(TXTNAM.Text, vbProperCase) & "%' OR HNAME LIKE '" & LCase(TXTNAM.Text) & "%' OR HNAME LIKE '" & UCase(TXTNAM.Text) & "%') ORDER BY HNAME "
End If

Set DG.DataSource = CMD.Execute

DG.Refresh

End Sub
