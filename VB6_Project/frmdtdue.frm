VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmdtdue 
   BackColor       =   &H00C0C0C0&
   Caption         =   "RF"
   ClientHeight    =   4560
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4545
   LinkTopic       =   "Form1"
   ScaleHeight     =   4560
   ScaleWidth      =   4545
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboroot 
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
      ItemData        =   "frmdtdue.frx":0000
      Left            =   1440
      List            =   "frmdtdue.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1560
      Width           =   2175
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Full A/C"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   3
      Top             =   3480
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Today's "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2400
      TabIndex        =   4
      Top             =   2880
      Width           =   1215
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2400
      TabIndex        =   5
      Top             =   3480
      Width           =   1215
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Full Area"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   2
      Top             =   2880
      Width           =   1335
   End
   Begin MSMask.MaskEdBox TXTDATE 
      Height          =   375
      Left            =   1440
      TabIndex        =   0
      Top             =   840
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   661
      _Version        =   393216
      BackColor       =   16777215
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##-&&&-##"
      PromptChar      =   "_"
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      Caption         =   "Root :"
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
      Left            =   600
      TabIndex        =   8
      Top             =   1560
      Width           =   630
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   4560
      Y1              =   2640
      Y2              =   2640
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "DUE LIST"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1440
      TabIndex        =   7
      Top             =   0
      Width           =   1365
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      Caption         =   "Date :"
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
      Left            =   600
      TabIndex        =   6
      Top             =   840
      Width           =   630
   End
End
Attribute VB_Name = "frmdtdue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CMD As Command

Private Sub cmdexit_Click()
'de.cn.close
Unload Me

End Sub

Private Sub cmdok_Click()
On Error Resume Next

Dim RR As rdoResultset
Dim AB As rdoResultset
Dim CD As rdoResultset
Dim Y As rdoResultset
Dim Z As rdoResultset
Dim X As rdoResultset
Dim DEL As rdoResultset
Dim l As rdoResultset
Dim D As rdoResultset
Dim SU
Dim O, P
Dim SL, dc, DL
Dim RR1 As rdoResultset
Dim upd As rdoResultset
Dim rrr As rdoResultset
Call MDL.rdoconn
Set DEL = RCC.OpenResultset("DELETE FROM DUELIST")
Set rrr = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM INTEREST WHERE STS='T' AND DUEDT<='" & txtdate.Text & "'")
Do
Set RR1 = RCC.OpenResultset("select * from newentry where acno=" & rrr("acno") & " and type='" & rrr("type") & "'")
If RR1("hroot") = CBOROOT.Text Then
Set upd = RCC.OpenResultset("insert into duelist(acno,type,root,area,name) values(" & rrr("acno") & " ,'" & rrr("type") & "','" & RR1("hroot") & "','" & RR1("harea") & "','" & RR1("hname") & "')")
End If
rrr.MoveNext
Loop Until rrr.EOF

Set RR = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM duelist")

Do
Set AB = RCC.OpenResultset("SELECT HNAME,HROOT,HAREA FROM NEWENTRY WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "'")
Set CD = RCC.OpenResultset("SELECT * FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND STS='T'")
Set X = RCC.OpenResultset("SELECT MAX(REPDT) AS REPDT FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "'")
Set Y = RCC.OpenResultset("SELECT SUM(AMT) AS AMT FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND DUEDT<='" & txtdate.Text & "' AND STS='T'")
Set l = RCC.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND DUEDT<='" & txtdate.Text & "' AND BALSTS='T'")
If Y("AMT") > 0 Then
O = Val(Y("AMT"))
Else
O = 0
End If
If l("OLDBAL") > 0 Then
P = Val(l("OLDBAL"))
Else
P = 0
End If


SU = O + P
DL = SU / CD("amt")
dc = Round(DL)

Set D = RCC.OpenResultset("SELECT MAX(DUEDT) AS DUEDT FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND DUEDT<='" & txtdate.Text & "' AND STS='T' ")

Set Z = RCC.OpenResultset("update duelist set mamt=" & CD("AMT") & ",lastdt='" & Format(X("REPDT"), "DD-MMM-YY") & "',duedt='" & Format(D("DUEDT"), "DD-MMM-YY") & "',bal=" & SU & ",dueno=" & dc & " where acno=" & RR("acno") & " and type='" & RR("type") & "'")

RR.MoveNext
Loop Until RR.EOF


Dim slrd As rdoResultset
Dim RRD As rdoResultset

Set RRD = RCC.OpenResultset("select * from DUELIST  where root='" & CBOROOT.Text & "' order by ROOT,AREA ")
 SL = 1
Do
Set slrd = RCC.OpenResultset("update duelist set slno=" & SL & " where acno=" & RRD("acno") & " and type='" & RRD("type") & "'")
RRD.MoveNext
SL = SL + 1
Loop Until RRD.EOF

Set CMD = New Command

 CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from DUELIST   where root='" & CBOROOT.Text & "' order by slno"
CMD.CommandType = adCmdText
Set REPDUELIST.DataSource = CMD.Execute
Me.MousePointer = 1

REPDUELIST.Show

End Sub

Private Sub Command1_Click()
'On Error Resume Next
Dim RR As rdoResultset
Dim AB As rdoResultset
Dim CD As rdoResultset
Dim Y As rdoResultset
Dim Z As rdoResultset
Dim X As rdoResultset
Dim DEL As rdoResultset
Dim l As rdoResultset
Dim D As rdoResultset
Dim SU
Dim O, P
Dim SL, dc, DL

Call MDL.rdoconn
Set DEL = RCC.OpenResultset("DELETE FROM DUELIST")

Set RR = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM INTEREST WHERE STS='T' AND DUEDT='" & txtdate.Text & "'")
Do
Set AB = RCC.OpenResultset("SELECT HNAME,HROOT,HAREA FROM NEWENTRY WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "'")
Set CD = RCC.OpenResultset("SELECT * FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND STS='T'")
Set X = RCC.OpenResultset("SELECT MAX(REPDT) AS REPDT FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "'")
Set Y = RCC.OpenResultset("SELECT SUM(AMT) AS AMT FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND DUEDT<='" & txtdate.Text & "' AND STS='T'")
Set l = RCC.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND DUEDT<='" & txtdate.Text & "' AND BALSTS='T'")
If Y("AMT") > 0 Then
O = Val(Y("AMT"))
Else
O = 0
End If
If l("OLDBAL") > 0 Then
P = Val(l("OLDBAL"))
Else
P = 0
End If


SU = O + P
DL = SU / CD("amt")
dc = Round(DL)
Set D = RCC.OpenResultset("SELECT MAX(DUEDT) AS DUEDT FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND DUEDT='" & txtdate.Text & "' AND STS='T' ")

Set Z = RCC.OpenResultset("INSERT INTO DUELIST VALUES (" & RR("ACNO") & ",'" & RR("TYPE") & "'," & CD("AMT") & ",'" & Format(X("REPDT"), "DD-MMM-YY") & "','" & Format(D("DUEDT"), "DD-MMM-YY") & "'," & SU & ",'" & AB("HROOT") & "','" & AB("HAREA") & "','" & AB("HNAME") & "',0," & dc & ")")
RR.MoveNext
Loop Until RR.EOF

Dim slrd As rdoResultset
Dim RRD As rdoResultset

Set RRD = RCC.OpenResultset("select * from DUELIST  order by ROOT,AREA ")
 SL = 1
Do
Set slrd = RCC.OpenResultset("update duelist set slno=" & SL & " where acno=" & RRD("acno") & " and type='" & RRD("type") & "'")
RRD.MoveNext
SL = SL + 1
Loop Until RRD.EOF


Set CMD = New Command
 CMD.ActiveConnection = de.cn

CMD.CommandText = "select * from DUELIST  order by slno "

CMD.CommandType = adCmdText
Set REPDUELIST.DataSource = CMD.Execute
Me.MousePointer = 1

REPDUELIST.Show

End Sub

Private Sub Command2_Click()
Dim RR As rdoResultset
Dim AB As rdoResultset
Dim CD As rdoResultset
Dim Y As rdoResultset
Dim Z As rdoResultset
Dim X As rdoResultset
Dim DEL As rdoResultset
Dim l As rdoResultset
Dim D As rdoResultset
Dim SU
Dim O, P
Dim SL, dc, DL
Dim RR1 As rdoResultset
Dim upd As rdoResultset
Dim rrr As rdoResultset
Call MDL.rdoconn
Set DEL = RCC.OpenResultset("DELETE FROM DUELIST")
Set rrr = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM INTEREST WHERE STS='T' AND DUEDT<='" & txtdate.Text & "'")
Do
Set RR1 = RCC.OpenResultset("select * from newentry where acno=" & rrr("acno") & " and type='" & rrr("type") & "'")
If RR1("hroot") = CBOROOT.Text Then
Set upd = RCC.OpenResultset("insert into duelist(acno,type,root,area,name) values(" & rrr("acno") & " ,'" & rrr("type") & "','" & RR1("hroot") & "','" & RR1("harea") & "','" & RR1("hname") & "')")
End If
rrr.MoveNext
Loop Until rrr.EOF

Set RR = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM duelist")

Do
Set AB = RCC.OpenResultset("SELECT HNAME,HROOT,HAREA FROM NEWENTRY WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "'")
Set CD = RCC.OpenResultset("SELECT * FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND STS='T'")
Set X = RCC.OpenResultset("SELECT MAX(REPDT) AS REPDT FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "'")
Set Y = RCC.OpenResultset("SELECT SUM(AMT) AS AMT FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND DUEDT<='" & txtdate.Text & "' AND STS='T'")
Set l = RCC.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND DUEDT<='" & txtdate.Text & "' AND BALSTS='T'")
If Y("AMT") > 0 Then
O = Val(Y("AMT"))
Else
O = 0
End If
If l("OLDBAL") > 0 Then
P = Val(l("OLDBAL"))
Else
P = 0
End If


SU = O + P
DL = SU / CD("amt")
dc = Round(DL)

Set D = RCC.OpenResultset("SELECT MAX(DUEDT) AS DUEDT FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='" & RR("TYPE") & "' AND DUEDT<='" & txtdate.Text & "' AND STS='T' ")

Set Z = RCC.OpenResultset("update duelist set mamt=" & CD("AMT") & ",lastdt='" & Format(X("REPDT"), "DD-MMM-YY") & "',duedt='" & Format(D("DUEDT"), "DD-MMM-YY") & "',bal=" & SU & ",dueno=" & dc & " where acno=" & RR("acno") & " and type='" & RR("type") & "'")

RR.MoveNext
Loop Until RR.EOF


Dim slrd As rdoResultset
Dim RRD As rdoResultset

Set RRD = RCC.OpenResultset("select * from DUELIST  where root='" & CBOROOT.Text & "' order by type,acno ")
 SL = 1
Do
Set slrd = RCC.OpenResultset("update duelist set slno=" & SL & " where acno=" & RRD("acno") & " and type='" & RRD("type") & "'")
RRD.MoveNext
SL = SL + 1
Loop Until RRD.EOF

Set CMD = New Command

 CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from DUELIST   where root='" & CBOROOT.Text & "' order by slno"
CMD.CommandType = adCmdText
Set REPDUELIST.DataSource = CMD.Execute
Me.MousePointer = 1

REPDUELIST.Show

End Sub

Private Sub Form_Load()
On Error Resume Next

Dim RR As rdoResultset


'de.cn.open "dsn=uktha;addrivernoprompt,rsn=daybook;", "raj", "sai_baba"
txtdate.Text = Format(Now, "dd-mmm-yy")
Call MDL.rdoconn
Set RR = RCC.OpenResultset("select distinct hroot from newentry order by hroot")
CBOROOT.CLEAR

Do
CBOROOT.AddItem RR("hroot")
RR.MoveNext
Loop Until RR.EOF

End Sub
