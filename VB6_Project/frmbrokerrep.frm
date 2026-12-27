VERSION 5.00
Begin VB.Form frmbrokerrep 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "BROKER REPORT"
   ClientHeight    =   3855
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5415
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3855
   ScaleWidth      =   5415
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   255
      Left            =   600
      TabIndex        =   6
      Top             =   240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H80000000&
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
      Left            =   3120
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2760
      Width           =   975
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H80000000&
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
      Left            =   1800
      MaskColor       =   &H00E0E0E0&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2760
      Width           =   975
   End
   Begin VB.ComboBox cboname 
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
      ItemData        =   "frmbrokerrep.frx":0000
      Left            =   1800
      List            =   "frmbrokerrep.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1680
      Width           =   2775
   End
   Begin VB.ComboBox cbotype 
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
      ItemData        =   "frmbrokerrep.frx":0024
      Left            =   1800
      List            =   "frmbrokerrep.frx":002E
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   840
      Width           =   2775
   End
   Begin VB.Label Label2 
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
      Left            =   840
      TabIndex        =   3
      Top             =   1680
      Width           =   855
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Type :"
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
      TabIndex        =   1
      Top             =   840
      Width           =   735
   End
End
Attribute VB_Name = "frmbrokerrep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RE As rdoEnvironment
Dim RC As rdoConnection
Dim CMD As Command



Private Sub CBOTYPE_LostFocus()
On Error Resume Next
Dim rr As rdoResultset

If cbotype.Text = "Broker Name" Then
Set rr = RCC.OpenResultset("select distinct bname from brokerdet where bno>0 order by bname")
cboname.CLEAR
cboname.AddItem "ALL"
Do
cboname.AddItem rr("bname")
rr.MoveNext
Loop Until rr.EOF
ElseIf cbotype.Text = "RC Book" Then
cboname.CLEAR

cboname.AddItem "BROKER"
cboname.AddItem "OFFICE"
cboname.AddItem "CUSTOMER"
cboname.AddItem "ALL"
End If


End Sub

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Error Resume Next
Dim AB As rdoResultset, CD As rdoResultset, SL As rdoResultset, SL1 As rdoResultset, SL2 As rdoResultset
Dim SLNO

Set CMD = New Command
CMD.ActiveConnection = de.cn

'Set AB = RC.OpenResultset("select distinct acno,type from newentry where bal=0 order by acno,type")
'Do
'Set CD = RC.OpenResultset("delete from brokerdet where cacno=" & AB!acno & " and type='" & AB!TYPE & "'")
'AB.MoveNext
'Loop Until AB.EOF

If cboname.Text = "ALL" And cbotype = "RC Book" Then

CMD.CommandText = "select ROWNUM,TYPE,CACNO,CNAME,givedt,regno,TOTAL from (select * from BROKERDET  ORDER BY RCSTS)"
CMD.CommandType = adCmdText
Set REPBROKER.DataSource = CMD.Execute
REPBROKER.Sections(2).Controls("BRNAME").Caption = cboname.Text

REPBROKER.Show
ElseIf cbotype = "RC Book" Then

'CMD.CommandText = "select * from BROKERDET WHERE RCSTS='" & cboname.Text & "' ORDER BY CACNO"
CMD.CommandText = "select ROWNUM,TYPE,CACNO,CNAME,givedt,regno,TOTAL from (select * from BROKERDET WHERE RCSTS='" & cboname.Text & "' ORDER BY CACNO)"
CMD.CommandType = adCmdText
Set REPBROKER.DataSource = CMD.Execute
REPBROKER.Sections(2).Controls("BRNAME").Caption = cboname.Text

REPBROKER.Show
End If

'Set SL2 = RC.OpenResultset("UPDATE BROKERDET SET OTHER=0")

If cbotype = "Broker Name" And cboname = "ALL" Then
SLNO = 1
'Set SL = RC.OpenResultset("select * from BROKERDET ORDER BY givedt")
'Do
'Set SL1 = RC.OpenResultset("UPDATE BROKERDET SET OTHER=" & SLNO & " WHERE CACNO=" & SL("CACNO") & " AND BNO=" & SL("BNO") )
'SL.MoveNext
'SLNO = SLNO + 1
'Loop Until SL.EOF

'CMD.CommandText = "select * from BROKERDET ORDER BY givedt"
CMD.CommandText = "select ROWNUM,TYPE,CACNO,CNAME,givedt,regno,TOTAL from (select * from BROKERDET  ORDER BY givedt)"
CMD.CommandType = adCmdText
Set REPBROKER.DataSource = CMD.Execute
REPBROKER.Sections(2).Controls("BRNAME").Caption = cboname.Text

REPBROKER.Show
ElseIf cbotype = "Broker Name" Then
SLNO = 1

'Set SL = RC.OpenResultset("select * from BROKERDET WHERE BNAME='" & cboname.Text & "' ORDER BY CACNO")
'Do
'Set SL1 = RC.OpenResultset("UPDATE BROKERDET SET OTHER=" & SLNO & " WHERE CACNO=" & SL("CACNO") & " AND BNO=" & SL("BNO") )
'SL.MoveNext
'SLNO = SLNO + 1
'Loop Until SL.EOF

'CMD.CommandText = "select * from BROKERDET WHERE BNAME='" & cboname.Text & "'  ORDER BY givedt"
CMD.CommandText = "select ROWNUM,TYPE,CACNO,CNAME,givedt,regno,TOTAL from (select * from BROKERDET WHERE bnamE='" & cboname.Text & "' ORDER BY GIVEDT)"
CMD.CommandType = adCmdText
Set REPBROKER.DataSource = CMD.Execute
REPBROKER.Sections(2).Controls("BRNAME").Caption = cboname.Text

REPBROKER.Show
End If
End Sub

Private Sub Form_Load()
Call MDL.rdoconn



End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

End Sub
