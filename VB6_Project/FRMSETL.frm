VERSION 5.00
Begin VB.Form FRMSETL 
   BackColor       =   &H00E0E0E0&
   Caption         =   "SAI GROUP"
   ClientHeight    =   3915
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5445
   LinkTopic       =   "Form2"
   ScaleHeight     =   3915
   ScaleWidth      =   5445
   StartUpPosition =   3  'Windows Default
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
      Height          =   615
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Report"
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
      Left            =   1680
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2760
      Width           =   1215
   End
   Begin VB.ComboBox TXTTYPE 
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
      ItemData        =   "FRMSETL.frx":0000
      Left            =   2040
      List            =   "FRMSETL.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1200
      Width           =   2295
   End
   Begin VB.TextBox txtacno 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2040
      TabIndex        =   1
      Text            =   " "
      Top             =   1800
      Width           =   2295
   End
   Begin VB.Label Label9 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Type"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   285
      Left            =   1200
      TabIndex        =   4
      Top             =   1200
      Width           =   570
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A/C No "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   285
      Left            =   960
      TabIndex        =   3
      Top             =   1800
      Width           =   855
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Setelement Report"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5415
   End
End
Attribute VB_Name = "FRMSETL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error Resume Next

Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim ACHEAD
Dim rrr As rdoResultset
Dim SL
Dim SLN As rdoResultset
Dim DEL As rdoResultset
Dim A As rdoResultset
Dim b As rdoResultset
Dim C As rdoResultset
Dim D As rdoResultset
Dim AA, bb, CC, DD, EE, LFAMT
Dim PTOT, rtot

Dim RR3 As rdoResultset
Set DEL = RCC.OpenResultset("delete from repsetl")





ACHEAD = Trim(TXTTYPE.Text) + " LOAN A/C"



Set RR = RCC.OpenResultset("select * from daybook where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " and achead='" & ACHEAD & "' ORDER BY DAT")
SL = 1
Do
Set RR1 = RCC.OpenResultset("INSERT INTO REPSETL VALUES(" & SL & ",'" & Format(RR("DAT"), "DD-MMM-YY") & "'," & Val(RR("RECEIPT")) & "," & Val(RR("PAYMENT")) & ",'T')")
RR.MoveNext
SL = SL + 1
Loop Until RR.EOF
Set A = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='" & ACHEAD & "'")
Set b = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='DUETO A/C'")
If b("REC") <> "" Then
AA = b("REC")
Else
AA = 0
End If
If b("PAY") <> "" Then
bb = b("PAY")
Else
bb = 0
End If
CC = 0
Set b = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as PAY,NVL(sum(receipt),0) as REC FROM DAYBOOK WHERE type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text) & " AND ACHEAD='DUEBY A/C'")
AA = 0
bb = 0
If b("REC") <> "" Then
AA = b("REC")
Else
AA = 0
End If
If b("PAY") <> "" Then
bb = b("PAY")
Else
bb = 0
End If
DD = 0
Set rrr = RCC.OpenResultset("select * from newentry where type='" & TXTTYPE.Text & "' AND acno=" & Val(TXTACNO.Text))
Set RR3 = RCC.OpenResultset("select sum(oldtot) as sumtot from interest where acno=" & Val(TXTACNO.Text) & " and  TYPE='" & TXTTYPE.Text & "'")
If RR3("SUMTOT") <> "" Then
LFAMT = RR3("SUMTOT")
Else
LFAMT = 0
End If
PTOT = A("PAY") + LFAMT + CC
rtot = A("rec") + DD
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from repsetl order by slno"
CMD.CommandType = adCmdText

Set repsetl.DataSource = CMD.Execute
'repsetl.Sections(5).Controls("DUEBY").Caption = DD
'repsetl.Sections(5).Controls("DUETO").Caption = CC
repsetl.Sections(5).Controls("PAY").Caption = A("PAY")
repsetl.Sections(5).Controls("REC").Caption = A("REC")

repsetl.Sections(2).Controls("NAME").Caption = rrr("HNAME")
repsetl.Sections(2).Controls("ADDR").Caption = rrr("HADDR")
repsetl.Sections(2).Controls("GNAME").Caption = rrr("GNAME")
repsetl.Sections(2).Controls("acno").Caption = rrr("acno")
repsetl.Sections(2).Controls("actype").Caption = rrr("type")
repsetl.Sections(5).Controls("rtot").Caption = rtot
repsetl.Sections(2).Controls("dat").Caption = Format(Date, "dd-mmm-yy")

repsetl.Sections(5).Controls("LF").Caption = LFAMT
repsetl.Sections(5).Controls("PTOT").Caption = PTOT
repsetl.Sections(5).Controls("totbal").Caption = PTOT - rtot


'REPSETL.Sections(2).Controls(24).Caption = CBOTYPE.Text
repsetl.Show
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Load()
Call MDL.rdoconn

End Sub
