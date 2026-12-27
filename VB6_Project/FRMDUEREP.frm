VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMDUEREP 
   BackColor       =   &H00C0FFFF&
   Caption         =   "DUE DATE REPORT"
   ClientHeight    =   1545
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5490
   LinkTopic       =   "Form1"
   ScaleHeight     =   1545
   ScaleWidth      =   5490
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox TXTROU 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      ItemData        =   "FRMDUEREP.frx":0000
      Left            =   4080
      List            =   "FRMDUEREP.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1800
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00FFC0C0&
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
      Top             =   720
      Width           =   1035
   End
   Begin VB.CommandButton CMDOK 
      BackColor       =   &H00FFC0C0&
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
      Top             =   720
      Width           =   975
   End
   Begin MSComCtl2.DTPicker TXTDT 
      Height          =   495
      Left            =   1920
      TabIndex        =   0
      Top             =   120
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
      Format          =   61800449
      CurrentDate     =   41048
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Route :"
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
      Left            =   3000
      TabIndex        =   5
      Top             =   1800
      Visible         =   0   'False
      Width           =   1020
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date :"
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
      Top             =   120
      Width           =   825
   End
End
Attribute VB_Name = "FRMDUEREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SL
Private Sub cmdok1_Click()
On Error Resume Next
Me.MousePointer = 11

If TXTROU.Text = "ALL" Then
CMD.CommandText = "select distinct A.TYPE,A.ACNO,A.HNAME,A.HAREA,A.HPH,sum(b.amt-b.repamt) as bal FROM NEWENTRY A,INTEREST B WHERE A.ACNO=B.ACNO AND (A.TYPE='MF' OR A.TYPE='WF') AND (B.TYPE='MF' OR B.TYPE='WF') AND B.DUEDT<='" & TXTDT.Value & "' AND A.STS='T' group by A.TYPE,A.ACNO,A.HNAME,A.HAREA,A.HPH order by a.type,a.acno"
Else
CMD.CommandText = "select distinct A.TYPE,A.ACNO,A.HNAME,A.HAREA,A.HPH,sum(b.amt-b.repamt) as bal FROM NEWENTRY A,INTEREST B WHERE A.ACNO=B.ACNO AND (A.TYPE='MF' OR A.TYPE='WF') AND (B.TYPE='MF' OR B.TYPE='WF') AND B.DUEDT<='" & TXTDT.Value & "' AND A.STS='T' AND  A.HROOT='" & TXTROU.Text & "' group by A.TYPE,A.ACNO,A.HNAME,A.HAREA,A.HPH order by a.type,a.acno"
End If


CMD.CommandType = adCmdText

Set REPDUEDT.DataSource = CMD.Execute
REPDUEDT.Sections(2).Controls("LBLNAM").Caption = Trim(TXTDT.Value) + " - " + Trim(TXTROU.Text)
REPDUEDT.Show

Me.MousePointer = 1


End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub cmdok_Click()
On Error Resume Next
Dim rr As rdoResultset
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
Dim dc, DL

'LGEX = 0
'Call MDL.rdoconn
'If Val(LGEX) = 1 Then
'Exit Sub
'End If

Set DEL = RCC.OpenResultset("DELETE FROM DUELIST")

Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM INTEREST WHERE STS='T' AND DUEDT='" & TXTDT.Value & "' AND (TYPE='WF' OR TYPE='MF')  ORDER BY ACNO")
Do
Set AB = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "'")
Set CD = RCC.OpenResultset("SELECT * FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "' AND STS='T'")
Set X = RCC.OpenResultset("SELECT MAX(REPDT) AS REPDT FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "'")
Set Y = RCC.OpenResultset("SELECT NVL(SUM(AMT),0) AS AMT1 FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "' AND DUEDT<='" & TXTDT.Value & "' AND STS='T'")
Set l = RCC.OpenResultset("SELECT NVL(SUM(OLDBAL),0) AS OLDBAL1 FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "' AND DUEDT<='" & TXTDT.Value & "' AND BALSTS='T'")
'O = Val(Y("AMT1"))
'P = Val(l("OLDBAL1"))

SU = Val(Y("AMT1")) + Val(l("OLDBAL1"))
DL = SU / CD("amt")
dc = Round(DL)
Set D = RCC.OpenResultset("SELECT MAX(DUEDT) AS DUEDT FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "' AND DUEDT='" & TXTDT.Value & "' AND STS='T' ")

Set Z = RCC.OpenResultset("INSERT INTO DUELIST VALUES (" & rr("ACNO") & ",'" & rr("TYPE") & "'," & CD("AMT") & ",'" & Format(X("REPDT"), "DD-MMM-YY") & "','" & Format(D("DUEDT"), "DD-MMM-YY") & "'," & SU & ",'" & AB!HPH & "','" & AB("HAREA") & "','" & AB("HNAME") & "',0," & dc & ",0,0,0,0)")
rr.MoveNext
Loop Until rr.EOF

Dim slrd As rdoResultset
Dim RRD As rdoResultset

Set RRD = RCC.OpenResultset("select * from DUELIST  order by TYPE,ACNO ")
SL = 1
Do
Set slrd = RCC.OpenResultset("update duelist set slno=" & SL & " where acno=" & RRD("acno") & " AND TYPE='" & RRD("TYPE") & "'")
RRD.MoveNext
SL = SL + 1
Loop Until RRD.EOF

Call PENDMSGDUE
Set CMD = New Command
 CMD.ActiveConnection = de.cn

CMD.CommandText = "select * from DUELIST  order by slno "

CMD.CommandType = adCmdText
Set REPDUETD.DataSource = CMD.Execute
REPDUETD.Sections(2).Controls("LBLROU").Caption = Trim(TXTDT.Value) + " DUE LIST"
Me.MousePointer = 1

REPDUETD.Show

End Sub
Private Sub PENDMSGDUE()
On Error Resume Next
Dim rr As rdoResultset
Dim AB As rdoResultset
Dim CD As rdoResultset
Dim Y As rdoResultset
Dim Z As rdoResultset
Dim X As rdoResultset
Dim DEL As rdoResultset
Dim RR1 As rdoResultset
Dim l As rdoResultset
Dim D As rdoResultset
Dim SU
Dim O, P
Dim dc, DL
Dim INF As rdoResultset, DT As rdoResultset, DAT As Date, CO, NTD, CNDY, DY, OINT, NINT, TINT

Set Z = RCC.OpenResultset("INSERT INTO DUELIST (SLNO) VALUES (" & SL & ")")
SL = SL + 1
Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE,MSG FROM TBLMSG WHERE STS='T' AND GDATE<='" & TXTDT.Value & "' AND (TYPE='WF' OR TYPE='MF' OR TYPE='DF' OR TYPE='MI') ")
If rr.EOF = False Then
    Do
If rr!Type = "MI" Then
    Set AB = RCC.OpenResultset("SELECT * FROM MINEW WHERE ACNO=" & rr("ACNO"))
    If AB.EOF = False Then
    Set X = RCC.OpenResultset("SELECT * FROM MIREC WHERE ACNO=" & Val(rr!ACNO) & " AND CSTS='C'")
    ADT = Format(X("REPDT"), "DD-MMM-YY")
    TDT = Format(Now, "DD-MMM-YY")
    DY = DateDiff("D", ADT, TDT)
    OINT = X("BALINT")
    NINT = Round(((Val(X("ACTAMT")) * (AB!Int / 100)) / 30) * DY)
    TINT = OINT + NINT
    End If
        
Set Z = RCC.OpenResultset("INSERT INTO DUELIST VALUES (" & rr("ACNO") & ",'" & rr!Type & "'," & X("ACTAMT") & ",'" & Format(X("REPDT"), "DD-MMM-YY") & "','" & Format(X("repdt"), "DD-MMM-YY") & "'," & TINT + X("ACTAMT") & ",'" & Left(Trim(AB!PHNO) & " " & Trim(rr!msg), 150) & "','" & AB("AREA") & "','" & AB("NAME") & "',1000,0,0,0,0,0)")

Else
            Set AB = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "'")
            
        Set RR1 = RCC.OpenResultset("SELECT NVL(MAX(ACNO),0) AS SL FROM DUELIST WHERE ACNO='" & rr!ACNO & "' ")
        If Val(RR1!SL) = 0 Then
            
            Set CD = RCC.OpenResultset("SELECT * FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "' AND STS='T'")
            Set X = RCC.OpenResultset("SELECT MAX(REPDT) AS REPDT FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "'")
            Set Y = RCC.OpenResultset("SELECT NVL(SUM(AMT),0) AS AMT1 FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "' AND DUEDT<='" & TXTDT.Value & "' AND STS='T'")
            Set l = RCC.OpenResultset("SELECT NVL(SUM(OLDBAL),0) AS OLDBAL1 FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "' AND DUEDT<='" & TXTDT.Value & "' AND BALSTS='T'")
            'O = Val(Y("AMT1"))
            'P = Val(l("OLDBAL1"))
            SU = Val(Y("AMT1")) + Val(l("OLDBAL1"))
            DL = SU / CD("amt")
            dc = Round(DL)
            Set D = RCC.OpenResultset("SELECT MAX(DUEDT) AS DUEDT FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr("TYPE") & "' AND DUEDT='" & TXTDT.Value & "' AND STS='T' ")
            
            Set Z = RCC.OpenResultset("INSERT INTO DUELIST VALUES (" & rr("ACNO") & ",'" & rr!Type & "'," & CD("AMT") & ",'" & Format(X("REPDT"), "DD-MMM-YY") & "','" & Format(D("DUEDT"), "DD-MMM-YY") & "'," & SU & ",'" & Left(Trim(AB!HPH) & " " & Trim(rr!msg), 150) & "','" & AB("HAREA") & "','" & AB("HNAME") & "',1000," & dc & ",0,0,0,0)")
            'Set Z = rcc.OpenResultset("INSERT INTO DUELIST VALUES (" & RR("ACNO") & ",'" & AB("hph") & "'," & CD("AMT") & ",'" & Format(X("REPDT"), "DD-MMM-YY") & "','" & Format(d("DUEDT"), "DD-MMM-YY") & "'," & SU & ",'" & Left(Trim(RR!MSG), 75) & "','" & AB("HAREA") & "','" & AB("HNAME") & "',1000," & dc & ",0,0,0,0)")
        Else
            Set Z = RCC.OpenResultset("update duelist set ROOT='" & Left(Trim(AB!HPH) & " " & Trim(rr!msg), 150) & "' where acno=" & rr("acno") & "  AND TYPE='" & rr("TYPE") & "'")
        End If
End If


    rr.MoveNext
    Loop Until rr.EOF

Dim slrd As rdoResultset
Dim RRD As rdoResultset

Set RRD = RCC.OpenResultset("select * from DUELIST WHERE SLNO=1000 order by TYPE,ACNO ")
'SL = 1
Do
Set slrd = RCC.OpenResultset("update duelist set slno=" & SL & " where acno=" & RRD("acno") & "  AND TYPE='" & RRD("TYPE") & "' ")
RRD.MoveNext
SL = SL + 1
Loop Until RRD.EOF


End If
End Sub

Private Sub Form_Load()
On Error Resume Next
MDL.rdoconn
TXTDT.Value = Format(Now, "DD-MMM-YYYY")
End Sub


