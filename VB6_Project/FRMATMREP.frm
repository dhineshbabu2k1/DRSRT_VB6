VERSION 5.00
Begin VB.Form FRMATMREP 
   BackColor       =   &H00FFFFC0&
   Caption         =   "ATM REPORT"
   ClientHeight    =   5445
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4005
   LinkTopic       =   "Form1"
   ScaleHeight     =   5445
   ScaleWidth      =   4005
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox TXTSALDT 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   405
      ItemData        =   "FRMATMREP.frx":0000
      Left            =   2640
      List            =   "FRMATMREP.frx":0002
      TabIndex        =   8
      Text            =   "ALL"
      Top             =   3360
      Width           =   1215
   End
   Begin VB.CommandButton CMDCLR 
      BackColor       =   &H00FFC0C0&
      Caption         =   "&CLEAR"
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
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1320
      Width           =   1095
   End
   Begin VB.CommandButton CMDDEL 
      BackColor       =   &H00C0FFC0&
      Caption         =   "&REMOVE"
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
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   720
      Width           =   1095
   End
   Begin VB.ListBox LSTBN 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4620
      ItemData        =   "FRMATMREP.frx":0004
      Left            =   240
      List            =   "FRMATMREP.frx":0006
      TabIndex        =   5
      Top             =   720
      Width           =   2295
   End
   Begin VB.CommandButton CMDADD 
      BackColor       =   &H00FFC0FF&
      Caption         =   "&ADD"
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
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
   Begin VB.ComboBox TXTNM 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   405
      ItemData        =   "FRMATMREP.frx":0008
      Left            =   1320
      List            =   "FRMATMREP.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&EXIT"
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
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4800
      Width           =   855
   End
   Begin VB.CommandButton CMDOK 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&VIEW"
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
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4200
      Width           =   855
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "SAL DT :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2640
      TabIndex        =   9
      Top             =   2880
      Width           =   1095
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "NAME :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   975
   End
End
Attribute VB_Name = "FRMATMREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CMDADD_Click()
If TXTNM = "ALL" Then Exit Sub
Dim BN
If Val(LSTBN.ListCount) = 0 Then
LSTBN.AddItem TXTNM
Else
For BN = 1 To LSTBN.ListCount
LSTBN.ListIndex = BN - 1

If LSTBN.Text = TXTNM Then Exit Sub
Next
LSTBN.AddItem TXTNM

End If

End Sub

Private Sub cmdclr_Click()
LSTBN.CLEAR
End Sub

Private Sub CmdDel_Click()
LSTBN.RemoveItem (LSTBN.ListIndex)
End Sub

Private Sub cmdok_Click()
On Local Error Resume Next
Dim PAS, DL As rdoResultset, rr As rdoResultset, R1 As rdoResultset, CMD As New Command, BN, LBN


Set DL = RCC.OpenResultset("delete from REPDAYBOOK")

If TXTNM = "ALL" Then
    If TXTSALDT = "ALL" Then
    Set rr = RCC.OpenResultset("SELECT ROWNUM,ACNO,TYPE,HNAME,ATMNO,BN,ATMPIN,BAL,AMT,AC,TY,DTO FROM (select A.ACNO,A.TYPE,A.HNAME,A.ATMNO,A.BN,A.ATMPIN,A.BAL,B.AMT,B.ACNO AS AC,B.TYPE AS TY,C.BAL AS DTO from NEWENTRY  A,INTEREST B,DUETOREC C where C.CSTS='C' AND C.ACNO=A.ACNO AND A.TYPE=C.DUETYP AND A.STS='T' and (A.ATMPIN<>'0' AND A.ATMPIN<>' ' AND A.ATMPIN IS NOT NULL) AND B.ACNO=A.ACNO AND B.TYPE=A.TYPE AND B.SLNO=2  ORDER BY BN,TYPE,ACNO) ORDER BY ROWNUM")
    Else
    Set rr = RCC.OpenResultset("SELECT ROWNUM,ACNO,TYPE,HNAME,ATMNO,BN,ATMPIN,BAL,AMT,AC,TY,DTO FROM (select A.ACNO,A.TYPE,A.HNAME,A.ATMNO,A.BN,A.ATMPIN,A.BAL,B.AMT,B.ACNO AS AC,B.TYPE AS TY,C.BAL AS DTO from NEWENTRY  A,INTEREST B,DUETOREC C where C.CSTS='C' AND C.ACNO=A.ACNO AND A.TYPE=C.DUETYP AND A.STS='T' and (A.ATMPIN<>'0' AND A.ATMPIN<>' ' AND A.ATMPIN IS NOT NULL) AND B.ACNO=A.ACNO AND B.TYPE=A.TYPE AND B.SLNO=2 AND A.SALDT=" & Val(TXTSALDT) & " ORDER BY BN,TYPE,ACNO) ORDER BY ROWNUM")
    End If

Else
LBN = " AND ("
    If Val(LSTBN.ListCount) = 0 Then
    Exit Sub
    ElseIf Val(LSTBN.ListCount) = 1 Then
    LSTBN.ListIndex = 0
    LBN = LBN & "A.BN='" & LSTBN.Text & "')"
    Else
        For BN = 1 To LSTBN.ListCount
        LSTBN.ListIndex = BN - 1
        LBN = LBN & "A.BN='" & LSTBN.Text & "' OR "
        Next
A = Len(LBN)
LBN = Left(LBN, A - 3) & ")"
'Debug.Print LBN
    End If
    If TXTSALDT = "ALL" Then
    Set rr = RCC.OpenResultset("SELECT ROWNUM,ACNO,TYPE,HNAME,ATMNO,BN,ATMPIN,BAL,AMT,AC,TY,DTO FROM (select A.ACNO,A.TYPE,A.HNAME,A.ATMNO,A.BN,A.ATMPIN,A.BAL,B.AMT,B.ACNO AS AC,B.TYPE AS TY,C.BAL AS DTO from NEWENTRY  A,INTEREST B,DUETOREC C where C.CSTS='C' AND C.ACNO=A.ACNO AND A.TYPE=C.DUETYP AND A.STS='T' and (A.ATMPIN<>'0' AND A.ATMPIN<>' ' AND A.ATMPIN IS NOT NULL) " & LBN & " AND B.ACNO=A.ACNO AND B.TYPE=A.TYPE AND B.SLNO=2  ORDER BY BN,TYPE,ACNO) ORDER BY ROWNUM")
    Else
    Set rr = RCC.OpenResultset("SELECT ROWNUM,ACNO,TYPE,HNAME,ATMNO,BN,ATMPIN,BAL,AMT,AC,TY,DTO FROM (select A.ACNO,A.TYPE,A.HNAME,A.ATMNO,A.BN,A.ATMPIN,A.BAL,B.AMT,B.ACNO AS AC,B.TYPE AS TY,C.BAL AS DTO from NEWENTRY  A,INTEREST B,DUETOREC C where C.CSTS='C' AND C.ACNO=A.ACNO AND A.TYPE=C.DUETYP AND A.STS='T' and (A.ATMPIN<>'0' AND A.ATMPIN<>' ' AND A.ATMPIN IS NOT NULL) " & LBN & " AND B.ACNO=A.ACNO AND B.TYPE=A.TYPE AND B.SLNO=2 AND A.SALDT=" & Val(TXTSALDT) & " ORDER BY BN,TYPE,ACNO) ORDER BY ROWNUM")
    End If

End If
If fmlogin.txtUser <> "DRS" Then
PAS = InputBox("PLEASE ENTER PASSWORD !!", "PASSWORD")
If PAS <> "ATMKEY" Then Exit Sub
End If

Do

Set R1 = RCC.OpenResultset("SELECT NVL(MAX(ACNO),0) AS AC FROM ATMSTS WHERE STS='OUT' AND TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)

If R1!ac = 0 Then
Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,TYPE,ACNO,NAME,ACHEAD,SUBHEAD,par,PAY,TOT,SUBTOT,STS) VALUES(" & rr!ROWNUM & ",'" & rr!ty & "'," & rr!ac & ",'" & rr!HNAME & "','" & rr!ATMNO & "','" & rr!BN & "','" & rr!ATMPIN & "'," & rr!BAL & "," & rr!AMT & "," & rr!DTO & ",'')")
Else
Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,TYPE,ACNO,NAME,ACHEAD,SUBHEAD,par,PAY,TOT,SUBTOT,STS) VALUES(" & rr!ROWNUM & ",'" & rr!ty & "'," & rr!ac & ",'" & rr!HNAME & "','" & rr!ATMNO & "','" & rr!BN & "','" & rr!ATMPIN & "'," & rr!BAL & "," & rr!AMT & "," & rr!DTO & ",'OUT')")
End If
rr.MoveNext
Loop Until rr.EOF

'Exit Sub

CMD.ActiveConnection = de.cn
'CMD.CommandText = "SELECT ROWNUM,ACNO,TYPE,HNAME,ATMNO,BN,ATMPIN,BAL,AMT,AC,TY,DTO FROM (select A.ACNO,A.TYPE,A.HNAME,A.ATMNO,A.BN,A.ATMPIN,A.BAL,B.AMT,B.ACNO AS AC,B.TYPE AS TY,C.BAL AS DTO from NEWENTRY  A,INTEREST B,DUETOREC C where C.CSTS='C' AND C.ACNO=A.ACNO AND A.TYPE=C.DUETYP AND A.STS='T' and (A.ATMPIN<>'0' AND A.ATMPIN<>' ' AND A.ATMPIN IS NOT NULL) AND B.ACNO=A.ACNO AND B.TYPE=A.TYPE AND B.SLNO=2  ORDER BY BN,TYPE,ACNO) ORDER BY ROWNUM"
CMD.CommandText = "SELECT * FROM REPDAYBOOK ORDER BY SLNO"
Set REPATMPIN.DataSource = CMD.Execute
'REPATMPIN.Sections(2).Controls("LBLnam").Caption = Trim(TXTTYPE.Text) + " - " + Trim(TXTACNO.Text) + " - " + Trim(txthname.Text)
REPATMPIN.Show

End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub Form_Load()
On Local Error Resume Next
MDL.rdoconn
TXTNMGotFocus
TXTNM.Text = "ALL"
End Sub



Private Sub TXTNMGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT BN FROM NEWENTRY ORDER BY BN")
TXTNM.AddItem "ALL"
Do
TXTNM.AddItem rr!BN
rr.MoveNext
Loop Until rr.EOF

Set rr = RCC.OpenResultset("select DISTINCT SALdt from NEWENTRY WHERE SALDT>0 ORDER BY SALdt")
TXTSALDT.AddItem "ALL"
Do
TXTSALDT.AddItem rr!SALdt
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub TXTSALDT_KeyPress(KeyAscii As Integer)
On Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If
End Sub
