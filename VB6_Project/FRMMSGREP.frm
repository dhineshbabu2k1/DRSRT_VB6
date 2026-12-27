VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMMSGREP 
   BackColor       =   &H00C0FFC0&
   Caption         =   "MESSAGE LIST REPORT"
   ClientHeight    =   8970
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   16470
   LinkTopic       =   "Form1"
   ScaleHeight     =   8970
   ScaleWidth      =   16470
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CommandButton CMDSEA 
      BackColor       =   &H00FFC0FF&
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
      Left            =   9600
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   480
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
      ItemData        =   "FRMMSGREP.frx":0000
      Left            =   2400
      List            =   "FRMMSGREP.frx":0013
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   720
      Width           =   2175
   End
   Begin VB.CommandButton CMDREP 
      BackColor       =   &H00FFC0FF&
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
      Left            =   11640
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   480
      Width           =   1815
   End
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00FFC0FF&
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
      Left            =   13680
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   480
      Width           =   1935
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   375
      Left            =   4680
      TabIndex        =   1
      Top             =   720
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   126812161
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   375
      Left            =   7200
      TabIndex        =   2
      Top             =   720
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   126812161
      CurrentDate     =   41048
   End
   Begin MSDataGridLib.DataGrid DG 
      Bindings        =   "FRMMSGREP.frx":002C
      Height          =   7935
      Left            =   120
      TabIndex        =   10
      Top             =   1320
      Width           =   15975
      _ExtentX        =   28178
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
      ColumnCount     =   9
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
         DataField       =   "GDATE"
         Caption         =   "DUE DATE"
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
         DataField       =   "NAM"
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
         DataField       =   "MSG"
         Caption         =   "MESSAGE"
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
         DataField       =   "DAT"
         Caption         =   "MSG DATE"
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
         DataField       =   "INF"
         Caption         =   "INF"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   16393
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "USR"
         Caption         =   "USER"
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
            ColumnWidth     =   810.142
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1035.213
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1454.74
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   3360.189
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   3060.284
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1500.095
         EndProperty
         BeginProperty Column06 
         EndProperty
         BeginProperty Column07 
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   14.74
         EndProperty
      EndProperty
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
      TabIndex        =   9
      Top             =   720
      Width           =   2055
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "MESSAGE REPORT"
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
      TabIndex        =   8
      Top             =   120
      Width           =   3735
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "FROM DATE :"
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
      Left            =   4800
      TabIndex        =   7
      Top             =   240
      Width           =   2055
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "TO DATE :"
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
      Left            =   7560
      TabIndex        =   6
      Top             =   240
      Width           =   1575
   End
End
Attribute VB_Name = "FRMMSGREP"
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

CMD.ActiveConnection = de.cn
If TXTTYP.Text = "ALL" Then
CMD.CommandText = "SELECT * FROM TBLMSG WHERE STS='T' AND GDATE>='" & Trim(TXTFROMDT.Value) & "' AND GDATE<='" & Trim(TXTTODT.Value) & "'  ORDER BY GDATE,ACNO,DAT "
ElseIf TXTTYP.Text = "MI" Then
CMD.CommandText = "SELECT * FROM TBLMSG WHERE STS='T' AND GDATE>='" & Trim(TXTFROMDT.Value) & "' AND GDATE<='" & Trim(TXTTODT.Value) & "' AND TYPE='" & TXTTYP.Text & "'  ORDER BY GDATE,ACNO,DAT  "
Else
CMD.CommandText = "SELECT * FROM TBLMSG WHERE STS='T' AND GDATE>='" & Trim(TXTFROMDT.Value) & "' AND GDATE<='" & Trim(TXTTODT.Value) & "' AND TYPE='" & TXTTYP.Text & "' and ACNO NOT IN  (SELECT ACNO FROM NEWENTRY WHERE STS='F' AND TYPE='" & TXTTYP.Text & "') ORDER BY GDATE,ACNO,DAT  "
End If
CMD.CommandType = adCmdText
Set RPTMSG.DataSource = CMD.Execute
RPTMSG.Show
End Sub

Private Sub CMDSEA_Click()
On Error Resume Next
If TXTTYP.Text = "ALL" Then
CMD.CommandText = "SELECT * FROM TBLMSG WHERE STS='T' AND GDATE>='" & Trim(TXTFROMDT.Value) & "' AND GDATE<='" & Trim(TXTTODT.Value) & "'  ORDER BY GDATE,ACNO,DAT"
ElseIf TXTTYP.Text = "MI" Then
CMD.CommandText = "SELECT * FROM TBLMSG WHERE STS='T' AND GDATE>='" & Trim(TXTFROMDT.Value) & "' AND GDATE<='" & Trim(TXTTODT.Value) & "' AND TYPE='" & TXTTYP.Text & "'  ORDER BY GDATE,ACNO,DAT  "
Else
CMD.CommandText = "SELECT * FROM TBLMSG WHERE STS='T' AND GDATE>='" & Trim(TXTFROMDT.Value) & "' AND GDATE<='" & Trim(TXTTODT.Value) & "' AND TYPE='" & TXTTYP.Text & "' and ACNO NOT IN  (SELECT ACNO FROM NEWENTRY WHERE STS='F' AND TYPE='" & TXTTYP.Text & "') ORDER BY GDATE,ACNO,DAT  "
End If
Set DG.DataSource = CMD.Execute

DG.Refresh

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
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub
