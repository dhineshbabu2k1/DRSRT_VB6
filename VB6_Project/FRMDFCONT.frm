VERSION 5.00
Begin VB.Form FRMDFCONT 
   BackColor       =   &H00FFFFC0&
   Caption         =   "DF CONTINUE PEND"
   ClientHeight    =   2055
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3375
   LinkTopic       =   "Form1"
   ScaleHeight     =   2055
   ScaleWidth      =   3375
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00C0C0FF&
      Caption         =   "E&XIT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1920
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton CMDREP 
      BackColor       =   &H00C0C0FF&
      Caption         =   "&VIEW"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   600
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1440
      Width           =   1215
   End
   Begin VB.TextBox TXTDAY 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1440
      TabIndex        =   1
      Top             =   840
      Width           =   1695
   End
   Begin VB.ComboBox CBOTYPE 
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
      ItemData        =   "FRMDFCONT.frx":0000
      Left            =   1440
      List            =   "FRMDFCONT.frx":0007
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   1695
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "DAYS :"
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
      TabIndex        =   5
      Top             =   840
      Width           =   750
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "AREA :"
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
      Top             =   240
      Width           =   750
   End
End
Attribute VB_Name = "FRMDFCONT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub cmdrep_Click()
'On Error Resume Next
Dim DEL As rdoResultset
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim rr7 As rdoResultset
Dim SL, NDT As Date, RDT As Date, msg, MSGDT
MousePointer = 11
Set DEL = RCC.OpenResultset("DELETE FROM REPDAYBOOK")
If cbotype.Text = "ALL" Then
Set RR = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='DF' AND STS='T' ORDER BY acno")
Else
Set RR = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='DF' AND STS='T' AND HROOT='" & cbotype.Text & "'  ORDER BY acno")
End If
'NWDT = Format(Now, "DD-MMM-YY")
SL = 1
Do
Set RR1 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE TYPE='DF' AND ACNO=" & RR!ACNO & " AND RECEIPT>0 AND ACHEAD='DF LOAN A/C' ORDER BY DAT DESC")
'Set rr2 = RCC.OpenResultset("SELECT nvl(AMT,0) as DLY FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='DF' AND SLNO=2")
Set RR3 = RCC.OpenResultset("SELECT nvl(sum(amt-repamt),0) as bal FROM INTEREST WHERE ACNO=" & RR("ACNO") & " AND TYPE='DF' ")
Set RR4 = RCC.OpenResultset("select nvl(sum(oldtot),0) as bint from interest where acno=" & Val(RR("acno")) & " and duedt<= '" & Format(Now, "dd-mmm-yy") & "' AND TYPE='" & RR("type") & "'")
Set RR5 = RCC.OpenResultset("select max(duedt) as ddt from interest where ACNO=" & RR("ACNO") & " AND TYPE='DF'  ")
msg = ""
MSGDT = ""
Set RR6 = RCC.OpenResultset("SELECT * FROM TBLMSG WHERE TYPE='DF' AND STS='T' AND ACNO=" & Val(RR("acno")))

If RR6.EOF = False Then
msg = Trim(RR6!msg) & " " & Trim(RR6!INF)
MSGDT = RR6!GDATE
End If
RDT = NWDT
If RR1.EOF = False Then
RDT = Format(RR1!DAT, "DD-MMM-YY")
    If DateDiff("D", RDT, NWDT) > Val(TXTDAY.Text) Then
    
    Set DEL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,ACNO,NAME,TYPE,ACHEAD,TOT,REC,PAY,DAT,PAR,SUBHEAD) VALUES(" & SL & "," & RR!ACNO & ",'" & RR!HNAME & "','" & RR!HAREA & "','" & RR!HPH & "'," & DateDiff("D", RDT, NWDT) & "," & RR3!BAL & "," & RR4!Bint & ",'" & RR5!DDT & "','" & msg & "','" & MSGDT & "')")
    SL = SL + 1
    End If
End If
RR.MoveNext
Loop Until RR.EOF


SL = 1
Set rr7 = RCC.OpenResultset("SELECT * FROM REPDAYBOOK  ORDER BY TOT DESC,acno")
Do
Set DEL = RCC.OpenResultset("UPDATE REPDAYBOOK SET SLNO=" & SL & " WHERE ACNO=" & rr7!ACNO & " AND TOT=" & rr7!TOT)
SL = SL + 1
rr7.MoveNext
Loop Until rr7.EOF
MousePointer = 1


CMD.CommandText = "select * from REPDAYBOOK ORDER BY SLNO"
CMD.CommandType = adCmdText
Set REPDFCONT.DataSource = CMD.Execute
REPDFCONT.Sections(2).Controls("ROOT").Caption = cbotype.Text
REPDFCONT.Show

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
CBOTYPEGotFocus
cbotype.Text = "ALL"
End Sub
Private Sub CBOTYPEGotFocus()
On Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("SELECT DISTINCT HROOT FROM NEWENTRY ORDER BY HROOT")
cbotype.CLEAR
cbotype.AddItem "ALL"
Do
cbotype.AddItem RR("HROOT")
RR.MoveNext
Loop Until RR.EOF

End Sub

Private Sub TXTACNO_Change()

End Sub

Private Sub TXTACNO_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub
