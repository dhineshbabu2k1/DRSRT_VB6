VERSION 5.00
Begin VB.Form frmbrlist 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RAT"
   ClientHeight    =   2805
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4635
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2805
   ScaleWidth      =   4635
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CBOORDER 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      ItemData        =   "frmbrrep.frx":0000
      Left            =   1560
      List            =   "frmbrrep.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   840
      Width           =   2415
   End
   Begin VB.ComboBox cbotype 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      ItemData        =   "frmbrrep.frx":001A
      Left            =   1560
      List            =   "frmbrrep.frx":0027
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   2415
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Broker List"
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
      Left            =   1440
      TabIndex        =   0
      Top             =   1680
      Width           =   2295
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Order :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   480
      TabIndex        =   4
      Top             =   960
      Width           =   720
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Type :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   480
      TabIndex        =   2
      Top             =   360
      Width           =   675
   End
End
Attribute VB_Name = "frmbrlist"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CMD As Command
Private Sub Command1_Click()
'On Local Error Resume Next
Dim RR As rdoResultset, RR1 As rdoResultset, AB As rdoResultset, RR2 As rdoResultset
Dim D
Dim filename, FINS, FRC
Me.MousePointer = 11
Set AB = RCC.OpenResultset("delete from brlist")
If cbotype.Text = "MI" Then
Set RR = RCC.OpenResultset("SELECT * FROM FINANCE WHERE BALANCE>0 ORDER BY ACNO")
Do

Set RR1 = RCC.OpenResultset("INSERT INTO BRLIST (ACNO,ROOT,AREA,NAME,STS) VALUES(" & RR!ACNO & ",'" & RR("ROOT") & "','" & RR("AREA") & "','" & RR("NAME") & "','T')")
RR.MoveNext
Loop Until RR.EOF

Else

Set RR = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='" & cbotype.Text & "' AND BAL>0 ORDER BY ACNO")
Do
FINS = "Y"
filename = "G:\SAI_GROUP_DOC\INS\" & Trim(cbotype.Text) + Trim(Val(RR!ACNO)) & ".PDF"
If Dir(filename) = "" Then FINS = ""
FRC = "Y"
filename = "G:\SAI_GROUP_DOC\RC\" & Trim(cbotype.Text) + Trim(Val(RR!ACNO)) & ".PDF"
If Dir(filename) = "" Then FRC = ""

D = Format(RR("vald"), "dd-mmm-yy")
'Set RR1 = RCC.OpenResultset("INSERT INTO BRLIST (ACNO,ROOT,AREA,NAME,VALIED,STS,regno) VALUES(" & RR!acno & ",'" & RR("hROOT") & "','" & RR("hAREA") & "','" & RR("hNAME") & "','" & d & "','T','" & RR("reg") & "')")
Set RR1 = RCC.OpenResultset("INSERT INTO BRLIST (ACNO,ROOT,AREA,NAME,VALIED,STS,BRNAME) VALUES(" & RR!ACNO & ",'" & RR("hROOT") & "','" & RR("hAREA") & "','" & RR("hNAME") & "','" & D & "','" & FRC & "','" & FINS & "')")
RR.MoveNext
Loop Until RR.EOF

'Set RR3 = RCC.OpenResultset("SELECT * FROM BROKERDET ORDER BY CACNO")
'Do
'Set RR2 = RCC.OpenResultset("UPDATE BRLIST SET BRNAME='" & RR3("BNAME") & "' WHERE ACNO=" & RR3("CACNO"))
'RR3.MoveNext
'Loop Until RR3.EOF
'End If


Set CMD = New Command

Dim ora As rdoResultset, asl As Integer, updora As rdoResultset

CMD.ActiveConnection = de.cn
If CBOORDER.Text = "ACNO" Then
Set ora = RCC.OpenResultset("select * from brlist order by acno")
asl = 1
Do
Set updora = RCC.OpenResultset("update brlist set slno=" & asl & " where acno=" & ora!ACNO)
asl = asl + 1
ora.MoveNext
Loop Until ora.EOF

CMD.CommandText = "SELECT * FROM BRLIST ORDER BY slno"
ElseIf CBOORDER.Text = "AREA" Then

Set ora = RCC.OpenResultset("select * from brlist order by root,area")
asl = 1
Do
Set updora = RCC.OpenResultset("update brlist set slno=" & asl & " where acno=" & ora!ACNO)
asl = asl + 1
ora.MoveNext
Loop Until ora.EOF
CMD.CommandText = "SELECT * FROM BRLIST ORDER BY slno"
End If

CMD.CommandType = adCmdText
Set REPBRLIST.DataSource = CMD.Execute
REPBRLIST.Sections(2).Controls("LBLTYPE").Caption = cbotype.Text


REPBRLIST.Show

Me.MousePointer = 1



End Sub

Private Sub Form_Load()
'LGEX = 0
Call MDL.rdoconn
'If Val(LGEX) = 1 Then
'Exit Sub
'End If

'de.cn.open "dsn=uktha;driver=addrivernoprompt,rsn=daybook;", "raj", "sai_baba"

End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

End Sub
