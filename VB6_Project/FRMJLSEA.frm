VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FRMJLSEA 
   BackColor       =   &H00C0FFC0&
   Caption         =   "JEWEL LOAN - SEARCH"
   ClientHeight    =   8520
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   20250
   LinkTopic       =   "Form3"
   ScaleHeight     =   8520
   ScaleWidth      =   20250
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtname 
      BackColor       =   &H00C0FFFF&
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
      Left            =   1680
      TabIndex        =   2
      Top             =   1560
      Width           =   5415
   End
   Begin VB.ComboBox cboreg 
      BackColor       =   &H00C0FFFF&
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
      Left            =   11040
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1200
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.ComboBox TXTROU 
      BackColor       =   &H00C0FFFF&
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
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1080
      Width           =   1455
   End
   Begin VB.ComboBox txtarea 
      BackColor       =   &H00C0FFFF&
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
      Left            =   4080
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1080
      Width           =   3015
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H8000000B&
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
      Left            =   7440
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   960
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H8000000B&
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
      Left            =   7440
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1560
      Visible         =   0   'False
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
      Connect         =   "DSN=dsnrtMF"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "dsnrtMF"
      OtherAttributes =   ""
      UserName        =   "RTMF"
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
      Bindings        =   "FRMJLSEA.frx":0000
      Height          =   7815
      Left            =   120
      TabIndex        =   6
      Top             =   2040
      Width           =   20295
      _ExtentX        =   35798
      _ExtentY        =   13785
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483637
      ForeColor       =   0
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
         DataField       =   "AMT"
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
         DataField       =   "PHNO"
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
         Caption         =   "S/O"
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
         Caption         =   "HS/O"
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
   Begin VB.Label Label3 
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
      Height          =   300
      Left            =   720
      TabIndex        =   11
      Top             =   1440
      Width           =   855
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
      Height          =   300
      Left            =   9840
      TabIndex        =   10
      Top             =   1200
      Visible         =   0   'False
      Width           =   1065
   End
   Begin VB.Label LBLROOT 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Route :"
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
      Left            =   840
      TabIndex        =   9
      Top             =   1080
      Width           =   900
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
      Height          =   300
      Left            =   3240
      TabIndex        =   8
      Top             =   1080
      Width           =   735
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00808000&
      Caption         =   "JEWEL LOAN - SEARCH"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   36
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   855
      Index           =   0
      Left            =   240
      TabIndex        =   7
      Top             =   0
      Width           =   21255
   End
End
Attribute VB_Name = "FRMJLSEA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim RE As rdoEnvironment
Dim RC As rdoConnection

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
'CMD = "select * from JLNEW where root = '" & TXTROU.Text & "' AND STS='T'  order by name"
CMD = "select * from JLNEW where root = '" & TXTROU.Text & "' order by name"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
Else
'CMD = "select * from JLNEW where root = '" & TXTROU.Text & "' AND AREA = '" & txtarea.Text & "' AND STS='T'  order by name"
CMD = "select * from JLNEW where root = '" & TXTROU.Text & "' AND AREA = '" & TXTAREA.Text & "' order by name"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End If
Else
'CMD = "select * from JLNEW where ACNO = '" & cboreg.Text & "' AND STS='T' order by name"
CMD = "select * from JLNEW where ACNO = '" & cboreg.Text & "' AND order by name"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
End If

End Sub


Private Sub Command1_Click()
Unload Me
End Sub

Private Sub DataGrid1_DblClick()
On Local Error Resume Next
Dim RR As rdoResultset


Set RR = RC.OpenResultset("SELECT BAL FROM JLREC WHERE ACNO='" & DataGrid1.Columns(0).Text & "' AND CSTS='C'")
If RR("BAL") > 0 Then

 FRMJLREC.TXTACNO.Text = DataGrid1.Columns(0).Text
 FRMJLREC.Show
 'Unload Me
 Else
 MsgBox "ACCOUNT CLOSED !!"
 End If
 Unload Me
 
End Sub

Private Sub Form_Load()
On Local Error Resume Next
Dim RR As rdoResultset
Dim CMD As String
Dim RR1 As rdoResultset
Dim RR4 As rdoResultset
'cboreg.Text = ""
Call MDL.rdoconn
'Set RE = rdoEnvironments(0)
'Set RC = RE.OpenConnection("DSNAAT", rdDriverNoPrompt, False, "uid=AAT;pwd=sai_baba")
TXTAREA.CLEAR

CMDOK.Enabled = False
CMD = "select * from finance where NAME=''"
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh
Call BAL

Set RR1 = RC.OpenResultset("select distinct root from JLNEW order by root")
Do
TXTROU.AddItem RR1("root")
RR1.MoveNext
Loop Until RR1.EOF

Set RR4 = RC.OpenResultset("select ACNO from JLNEW order by ACNO")
Do
cboreg.AddItem RR4("ACNO")
RR4.MoveNext
Loop Until RR4.EOF




End Sub

Private Sub BAL()
On Local Error Resume Next
Dim BAL As rdoResultset
Dim TBAL
Dim RR1 As rdoResultset

Dim RR As rdoResultset
Set RR = RC.OpenResultset("SELECT DISTINCT ACNO FROM JLNEW WHERE ACNO>0 ORDER BY ACNO")
Do
Set BAL = RC.OpenResultset("select bal from JLREC WHERE ACNO=" & Val(RR("ACNO")) & " AND TYPE='JL' and csts='C'")
If BAL("bal") = 0 Then
TBAL = 0
Set RR1 = RC.OpenResultset("UPDATE JLNEW SET STS='F' WHERE ACNO=" & RR("ACNO") & "")
End If
RR.MoveNext
Loop Until RR.EOF

End Sub


Private Sub txtarea_GotFocus()
CMDOK.Enabled = True
End Sub

Private Sub TXTROU_LostFocus()
On Local Error Resume Next
Dim RR As rdoResultset


'Set rr = RC.OpenResultset("select distinct area from JLNEW where root='" & TXTROU.Text & "' AND STS='T' order by area")
Set RR = RC.OpenResultset("select distinct area from JLNEW where root='" & TXTROU.Text & "' order by area")
TXTAREA.CLEAR

Do
TXTAREA.AddItem RR("area")
RR.MoveNext
Loop Until RR.EOF
Exit Sub
'err:
'If err.Number = 40009 Then
'Resume Next
'End If

End Sub

Private Sub txtname_GotFocus()
CMDOK.Enabled = True
End Sub
Private Sub TXTNAME_KeyUp(KeyCode As Integer, Shift As Integer)
On Local Error Resume Next

Dim CMD As String
If TXTROU.Text <> "" And TXTAREA.Text <> "" Then
CMD = "select * from JLNEW where (NAME LIKE '" & TXTNAME.Text & "%' or NAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAME.Text) & "%' OR NAME LIKE '" & UCase(TXTNAME.Text) & "%') AND AREA='" & TXTAREA.Text & "' AND ROOT='" & TXTROU.Text & "' order by NAME"
ElseIf TXTROU.Text = "" And TXTAREA.Text <> "" Then
CMD = "select * from JLNEW where (NAME LIKE '" & TXTNAME.Text & "%' or NAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAME.Text) & "%' OR NAME LIKE '" & UCase(TXTNAME.Text) & "%') AND AREA='" & TXTAREA.Text & "' order by NAME"
ElseIf TXTROU.Text <> "" And TXTAREA.Text = "" Then
CMD = "select * from JLNEW where (NAME LIKE '" & TXTNAME.Text & "%' or NAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAME.Text) & "%' OR NAME LIKE '" & UCase(TXTNAME.Text) & "%') AND ROOT='" & TXTROU.Text & "' order by NAME"
ElseIf TXTROU.Text = "" And TXTAREA.Text = "" Then
CMD = "select * from JLNEW where (NAME LIKE '" & TXTNAME.Text & "%' or NAME LIKE '" & StrConv(TXTNAME.Text, vbProperCase) & "%' OR NAME LIKE '" & LCase(TXTNAME.Text) & "%' OR NAME LIKE '" & UCase(TXTNAME.Text) & "%') order by NAME"
End If
Adodc1.RecordSource = CMD
Adodc1.Refresh
DataGrid1.Refresh

End Sub
