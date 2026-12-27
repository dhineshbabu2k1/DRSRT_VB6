VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMATMCOL 
   BackColor       =   &H00FFFFC0&
   Caption         =   "COLLECTION ATM REPORT"
   ClientHeight    =   2325
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4845
   LinkTopic       =   "Form1"
   ScaleHeight     =   2325
   ScaleWidth      =   4845
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&EXIT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1440
      Width           =   1035
   End
   Begin VB.CommandButton CMDOK 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&VIEW"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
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
      TabIndex        =   2
      Top             =   1440
      Width           =   975
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   1920
      TabIndex        =   0
      Top             =   240
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   873
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   102105089
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   1920
      TabIndex        =   1
      Top             =   840
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   873
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   102105089
      CurrentDate     =   41048
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "To :"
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
      Left            =   1320
      TabIndex        =   5
      Top             =   840
      Width           =   570
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "From :"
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
      Left            =   960
      TabIndex        =   4
      Top             =   240
      Width           =   930
   End
End
Attribute VB_Name = "FRMATMCOL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdok_Click()
On Local Error Resume Next
Dim rr As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, RR3 As rdoResultset, RR4 As rdoResultset, RR5 As rdoResultset, RR6 As rdoResultset, DEL As rdoResultset
Me.MousePointer = 11
Set DEL = RCC.OpenResultset("DELETE FROM repdaybook")

Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ATMPIN<>'0' AND ATMPIN<>' ' AND ATMPIN IS NOT NULL ORDER BY ACNO")

Do

Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC,MAX(DAT) AS CDT FROM DAYBOOK WHERE RECEIPT>0 AND ACHEAD='" & rr!Type & " LOAN A/C" & "' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACNO=" & rr!ACNO)
Set RR2 = RCC.OpenResultset("SELECT NVL(SUM(AMT),0) AS EMI FROM INTEREST WHERE TYPE='" & rr!Type & "' AND SLNO=2 AND ACNO=" & rr!ACNO)
Set RR3 = RCC.OpenResultset("SELECT NVL(SUM(AMT-REPAMT),0) AS PND FROM INTEREST WHERE TYPE='" & rr!Type & "' AND DUEDT<='" & TXTTODT.Value & "' AND ACNO=" & rr!ACNO)
Set RR4 = RCC.OpenResultset("SELECT NVL(SUM(AMT-REPAMT),0) AS TPND FROM INTEREST WHERE TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)
Set RR5 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS DB FROM DAYBOOK WHERE ACHEAD='DUEBY A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)

If RR1!rec > 0 Then Set DEL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (TYPE,ACNO,NAME,REC,DAT,PAY,SUBTOT,TOT,SUBTOTREC) VALUES('" & rr!Type & "'," & rr!ACNO & ",'" & rr!HNAME & "'," & RR2!EMI & ",'" & RR1!CDT & "'," & RR1!rec & "," & RR3!PND & "," & RR4!TPND & "," & RR5!DB & ")")

rr.MoveNext
Loop Until rr.EOF

Set rr = Nothing
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE STS='T' AND ATMPIN<>'0' AND ATMPIN<>' ' AND ATMPIN IS NOT NULL   ORDER BY ACNO")


Do

Set RR6 = RCC.OpenResultset("SELECT NVL(MAX(ACNO),0) AS AC FROM REPDAYBOOK WHERE TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)

If RR6!ac = 0 Then
    Set RR1 = RCC.OpenResultset("SELECT MAX(DAT) AS CDT FROM DAYBOOK WHERE RECEIPT>0 AND ACHEAD='" & rr!Type & " LOAN A/C" & "' AND ACNO=" & rr!ACNO)
    Set RR2 = RCC.OpenResultset("SELECT NVL(SUM(AMT),0) AS EMI FROM INTEREST WHERE TYPE='" & rr!Type & "' AND SLNO=2 AND ACNO=" & rr!ACNO)
    Set RR3 = RCC.OpenResultset("SELECT NVL(SUM(AMT-REPAMT),0) AS PND FROM INTEREST WHERE TYPE='" & rr!Type & "' AND DUEDT<='" & TXTTODT.Value & "' AND ACNO=" & rr!ACNO)
    Set RR4 = RCC.OpenResultset("SELECT NVL(SUM(AMT-REPAMT),0) AS TPND FROM INTEREST WHERE TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)
    Set RR5 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS DB FROM DAYBOOK WHERE ACHEAD='DUEBY A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)
    
    Set DEL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (TYPE,ACNO,NAME,REC,DAT,SUBTOT,TOT,SUBTOTREC) VALUES('" & rr!Type & "'," & rr!ACNO & ",'" & rr!HNAME & "'," & RR2!EMI & ",'" & RR1!CDT & "'," & RR3!PND & "," & RR4!TPND & "," & RR5!DB & ")")
End If
rr.MoveNext
Loop Until rr.EOF


'CMD.CommandText = "select * from repreceipts order by dat"
CMD.CommandText = "SELECT ROWNUM,TYPE,ACNO,NAME,REC,DAT,PAY,SUBTOT,TOT,SUBTOTREC FROM (select * from REPDAYBOOK order by TYPE,ACNO) ORDER BY ROWNUM"
CMD.CommandType = adCmdText
Set REPATMCOL.DataSource = CMD.Execute
REPATMCOL.Sections(2).Controls("LBLF").Caption = TXTFROMDT.Value
REPATMCOL.Sections(2).Controls("LBLT").Caption = TXTTODT.Value
REPATMCOL.Show

Me.MousePointer = 1

End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub Form_Load()
'On LOCAL Error Resume Next
MDL.rdoconn

TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
'On LOCAL Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub


