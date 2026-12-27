VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FRMHHCOL 
   BackColor       =   &H00C0FFC0&
   Caption         =   "HANDHELD COLLECTION LIST"
   ClientHeight    =   8580
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12885
   LinkTopic       =   "Form1"
   ScaleHeight     =   8580
   ScaleWidth      =   12885
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CMDREPORT 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&REPORT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   11520
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   120
      Width           =   1215
   End
   Begin MSDataGridLib.DataGrid DG 
      Bindings        =   "FRMHHCOL.frx":0000
      Height          =   7815
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   12615
      _ExtentX        =   22251
      _ExtentY        =   13785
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
         DataField       =   "NM"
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
         DataField       =   "OB"
         Caption         =   "OB"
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
      BeginProperty Column04 
         DataField       =   "COL"
         Caption         =   "COLL"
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
         DataField       =   "CB"
         Caption         =   "CB"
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
         DataField       =   "COMM"
         Caption         =   "COMMENTS"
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
         DataField       =   "AGNT"
         Caption         =   "USR"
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
            ColumnWidth     =   929.764
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2970.142
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1200.189
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1200.189
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1200.189
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   2729.764
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   750.047
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   14.74
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "FRMHHCOL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CMDREPORT_Click()
On Local Error Resume Next
Set CMD = New Command
CMD.ActiveConnection = de.cn

CMD.CommandText = "select * from HHCOL WHERE SAVSTS='NO' ORDER BY TYPE,ACNO "
CMD.CommandType = adCmdText
Set REPOUT.DataSource = CMD.Execute
REPOUT.Show
End Sub

Private Sub DG_DBLClick()
On Local Error Resume Next
If Val(DG.Columns(1).Text) = 0 Then Exit Sub
If DG.Columns(0).Text = "MF" Then
frmsaiMF.TXTACNO.Text = DG.Columns("ACNO").Text
'frmsaiMF.TXTTYPE.Text = DG.Columns("TYPE").Text
frmsaiMF.LBLHHCOL.Caption = DG.Columns("COLL").Text
frmsaiMF.Show
ElseIf DG.Columns(0).Text = "RAF" Then
frmsgfrec.TXTACNO.Text = DG.Columns("ACNO").Text
'frmSGFrec.TXTTYPE.Text = DG.Columns("TYPE").Text
frmsgfrec.LBLHHCOL.Caption = DG.Columns("COLL").Text
frmsaiMF.Show
ElseIf DG.Columns(0).Text = "DF" Then
frmsai.TXTACNO.Text = DG.Columns("ACNO").Text
'frmsai.TXTTYPE.Text = DG.Columns("TYPE").Text
frmsai.LBLHHCOL.Caption = DG.Columns("COLL").Text
frmsai.Show
ElseIf DG.Columns(0).Text = "WF" Then
FRMWFREP.TXTACNO.Text = DG.Columns("ACNO").Text
'FRMWFREP.TXTTYPE.Text = DG.Columns("TYPE").Text
FRMWFREP.LBLHHCOL.Caption = DG.Columns("COLL").Text
FRMWFREP.Show
End If
Unload Me
End Sub

Private Sub Form_Load()
On Local Error Resume Next
MDL.rdoconn
CMD.CommandText = "select * from HHCOL WHERE SAVSTS='NO' ORDER BY TYPE,ACNO "

Set DG.DataSource = CMD.Execute

DG.Refresh

End Sub
