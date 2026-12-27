VERSION 5.00
Begin VB.Form FRMLOG 
   BackColor       =   &H00E0E0E0&
   Caption         =   "DAILY LOG SHEET"
   ClientHeight    =   3990
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7140
   LinkTopic       =   "Form1"
   ScaleHeight     =   3990
   ScaleWidth      =   7140
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CMDCLSDAC 
      Caption         =   "CLOSED AC"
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
      Left            =   4440
      TabIndex        =   3
      Top             =   2520
      Width           =   2175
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
      ItemData        =   "FRMDAILYREP.frx":0000
      Left            =   1680
      List            =   "FRMDAILYREP.frx":0007
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1200
      Width           =   4935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "DAILY LOG SHEET"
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
      Top             =   2520
      Width           =   2775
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
      Left            =   720
      TabIndex        =   2
      Top             =   1320
      Width           =   750
   End
End
Attribute VB_Name = "FRMLOG"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CBOTYPEGotFocus()
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT HROOT FROM NEWENTRY ORDER BY HROOT")
cbotype.CLEAR
cbotype.AddItem "ALL"
Do
cbotype.AddItem rr("HROOT")
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub CMDCLSDAC_Click()
On Error Resume Next
Me.MousePointer = 11
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim SL
Dim SL2, SL3, SL4, msg, MSGDT
Dim RR23 As rdoResultset
Dim RR2 As rdoResultset
Dim DEL As rdoResultset
Set DEL = RCC.OpenResultset("delete from logsheet")
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim RR7 As rdoResultset
Dim rr8 As rdoResultset
Dim PHNO
Dim cldt, oldint
Dim D
If cbotype.Text = "ALL" Then
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='DF' AND STS='T' ORDER BY acno")
Else
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='DF' AND STS='T' AND HROOT='" & cbotype.Text & "'  ORDER BY acno")
End If
SL = 1

Do

Set RR5 = RCC.OpenResultset("SELECT AMT FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='DF' AND SLNO=2")

Set RR2 = RCC.OpenResultset("SELECT SUM(AMT) AS AMT ,SUM(OLDBAL) AS OLD FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='DF' AND STS='T' AND DUEDT<='" & Format(Date, "DD-MMM-YY") & "'")
Set RR23 = RCC.OpenResultset("SELECT SUM(OLDINT) AS INT FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='DF' ")
If RR23("int") <> "" Then
oldint = RR23("int")
Else
oldint = 0
End If


Set RR6 = RCC.OpenResultset("SELECT SUM(OLDBAL) AS OLD FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='DF'  ")
Set RR7 = RCC.OpenResultset("select max(duedt) as duedt from interest where ACNO=" & rr("ACNO") & " AND TYPE='DF'  ")
D = DateDiff("d", Format(Date, "DD-MMM-YY"), Format(RR7("duedt"), "DD-MMM-YY"))
If D <= 0 Then
cldt = Format(RR7("duedt"), "dd-mmm-yy")
Else
cldt = ""
End If

If RR2("AMT") <> "" Then

SL2 = RR2("AMT")
Else
SL2 = 0
End If
If RR6("OLD") <> "" Then
SL3 = RR6("OLD")
Else
SL3 = 0
End If


SL4 = SL2 + SL3
Dim RR3 As rdoResultset
Dim ENT
Set RR3 = RCC.OpenResultset("select sum(oldtot) as sumtot from interest where acno=" & Val(rr("acno")) & " and duedt<= '" & Format(Now, "dd-mmm-yy") & "' AND TYPE='" & rr("type") & "'")
If RR3("SUMTOT") <> "" Then
ENT = RR3("SUMTOT")
Else
ENT = 0
End If

msg = ""
MSGDT = ""
Set rr8 = RCC.OpenResultset("SELECT * FROM TBLMSG WHERE TYPE='DF' AND STS='T' AND ACNO=" & Val(rr("acno")))

If rr8.EOF = False Then
msg = Trim(rr8!msg) & " " & Trim(rr8!INF)
MSGDT = rr8!GDATE
End If
Set RR1 = RCC.OpenResultset("INSERT INTO LOGSHEET VALUES(" & SL & "," & Val(rr("ACNO")) & ",'" & rr("HNAME") & "','" & rr("HAREA") & "'," & RR5("AMT") & "," & SL4 & ",'" & rr("HPH") & "','" & cldt & "'," & Val(ENT) & ",'" & msg & "','" & MSGDT & "')")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF
Call inttcalcu

CMD.CommandText = "SELECT * FROM LOGSHEET WHERE CLDT IS NOT NULL ORDER BY SLNO"
Set REPLOG1.DataSource = CMD.Execute
REPLOG1.Sections(2).Controls("ROOT").Caption = cbotype.Text
REPLOG1.Sections(2).Controls("Label1").Caption = Format(Date, "DD-mmm-yy")
REPLOG1.Show
Me.MousePointer = 1
End Sub

Private Sub Command1_Click()
On Error Resume Next
Me.MousePointer = 11
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim SL, msg, MSGDT
Dim RR23 As rdoResultset
Dim RR2 As rdoResultset
Dim DEL As rdoResultset
Set DEL = RCC.OpenResultset("delete from logsheet")
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim RR7 As rdoResultset
Dim rr8 As rdoResultset
Dim cldt, oldint
Dim D
If cbotype.Text = "ALL" Then
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='DF' AND STS='T'  ORDER BY acno")
Else
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='DF' AND STS='T' AND HROOT='" & cbotype.Text & "'  ORDER BY acno")
End If
SL = 1

Do

Set RR5 = RCC.OpenResultset("SELECT AMT FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='DF' AND SLNO=2")

Set RR2 = RCC.OpenResultset("SELECT SUM(AMT) AS AMT ,SUM(OLDBAL) AS OLD FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='DF' AND STS='T' AND DUEDT<='" & Format(Date, "DD-MMM-YY") & "'")
Set RR23 = RCC.OpenResultset("SELECT SUM(OLDINT) AS INT,NVL(SUM(AMT-REPAMT),0) AS TBAL FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='DF' ")
If RR23("int") <> "" Then
oldint = RR23("int")
Else
oldint = 0
End If

Set RR6 = RCC.OpenResultset("SELECT SUM(OLDBAL) AS OLD FROM INTEREST WHERE ACNO=" & rr("ACNO") & " AND TYPE='DF' AND DUEDT<='" & Format(Date, "DD-MMM-YY") & "'  ")
Set RR7 = RCC.OpenResultset("select max(duedt) as duedt from interest where ACNO=" & rr("ACNO") & " AND TYPE='DF'  ")
D = DateDiff("d", Format(Date, "DD-MMM-YY"), Format(RR7("duedt"), "DD-MMM-YY"))
If D <= 0 Then
cldt = Format(RR7("duedt"), "dd-mmm-yy")
Else
cldt = ""
End If

If RR2("AMT") <> "" Then

SL2 = RR2("AMT")
Else
SL2 = 0
End If
If RR6("OLD") <> "" Then
SL3 = RR6("OLD")
Else
SL3 = 0
End If


SL4 = SL2 + SL3
Dim RR3 As rdoResultset
Dim ENT
Set RR3 = RCC.OpenResultset("select sum(oldtot) as sumtot from interest where acno=" & Val(rr("acno")) & " and duedt<= '" & Format(Now, "dd-mmm-yy") & "' AND TYPE='" & rr("type") & "'")
If RR3("SUMTOT") <> "" Then
ENT = RR3("SUMTOT")
Else
ENT = 0
End If
Set rr8 = RCC.OpenResultset("SELECT * FROM TBLMSG WHERE TYPE='DF' AND STS='T' AND ACNO=" & Val(rr("acno")))

If rr8.EOF = False Then
msg = Trim(rr8!msg) & " " & Trim(rr8!INF)
MSGDT = rr8!GDATE
End If


Set RR1 = RCC.OpenResultset("INSERT INTO LOGSHEET VALUES(" & SL & "," & Val(rr("ACNO")) & ",'" & rr("HNAME") & "','" & rr("HAREA") & "'," & RR5("AMT") & "," & SL4 & ",'" & rr("HPH") & "','" & cldt & "'," & Val(RR23!TBAL) & ",'" & msg & "','" & MSGDT & "')")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF
'Call inttcalcu

CMD.CommandText = "SELECT * FROM LOGSHEET ORDER BY SLNO"
Set REPLOG.DataSource = CMD.Execute
REPLOG.Sections(2).Controls("ROOT").Caption = cbotype.Text
REPLOG.Sections(2).Controls("Label1").Caption = Format(Date, "DD-mmm-yy")
REPLOG.Show
Me.MousePointer = 1
End Sub
Private Sub calcu2()
On Error Resume Next

Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3, RR4 As rdoResultset
Dim old As rdoResultset
Dim i, J, k, l, DT, P, r, per, M
tfine = 0
Dim up1 As rdoResultset
'TXTAMT.Text = ""
'txtfine.Text = ""
'txttot.Text = ""
Dim STR As String
Dim bb As rdoResultset
Dim DAT
DAT = Format(Now, "dd-mmm-yy")
Set bb = RCC.OpenResultset("select * from logsheet order by acno")
Do
Set rr = RCC.OpenResultset("select * from interest where acno=" & bb("acno") & " and sts='T' and duedt<='" & DAT & "' AND TYPE='DF' order by slno", rdOpenDynamic)
Set RR2 = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & bb("ACNO") & " AND TYPE='DF'")

rr.MoveFirst
Do
DT = 0
P = 0
r = 0
per = 0
i = 0
J = 0
k = 0
l = 0
M = 0

DT = DateDiff("d", rr("duedt"), DAT)
    If DT < 0 Then
    DT = 0
    End If
pdays = DT

P = Val(rr("amt"))
r = Val(RR2("LATE"))
per = r / 100
i = P * per
J = i / 30
k = J * DT
l = Round(k)
M = rr("slno")
Dim TOT, rep, BA
TOT = rr("amt")
rep = rr("repamt")
BA = TOT - rep


Set RR1 = RCC.OpenResultset("update interest set bal=" & BA & "+" & l & ",days=" & DT & ", latefine=" & l & ",oldint=" & l & ",oldtot=" & l & " where acno=" & bb("acno") & " and slno=" & M & " AND TYPE='DF'")

rr.MoveNext
Loop Until rr.EOF

Set RR3 = RCC.OpenResultset("select sum(oldtot) as sumtot from interest where acno=" & Val(bb("acno")) & " AND TYPE='DF'")
If RR3("SUMTOT") <> "" Then
EMI = RR3("SUMTOT")
Else
EMI = 0
End If
Set upd = RCC.OpenResultset("UPDATE LOGSHEET SET EINT=" & EMI & " WHERE ACNO=" & bb("ACNO"))
bb.MoveNext
Loop Until bb.EOF

End Sub
Private Sub inttcalcu()
On Error Resume Next

Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3, RR4 As rdoResultset
Dim old As rdoResultset
Dim i, J, k, l, DT, P, r, per, M
fine = 0
Dim up1 As rdoResultset
Dim CHK As rdoResultset
Dim bb As rdoResultset
DAT = Format(Now, "DD-MMM-YY")
Set bb = RCC.OpenResultset("select * from logsheet order by acno")
Do
Set CHK = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & Val(bb("ACNO")) & " AND TYPE='DF'")
''''Set up1 = RCC.OpenResultset("update interest set oldfine=0,intpay=0,repamt=0,latefine=0,days=0,oldtot=0,oldint=0,oldbal=0,sysoldint=0,sysoldbal=0 where acno=" & Val(BB("ACNO")) & " and sts='T' AND TYPE='" & DF & "'")
Set up1 = RCC.OpenResultset("update interest set oldfine=0,intpay=0,latefine=0,days=0,oldtot=0,oldint=0,oldbal=0,sysoldint=0,sysoldbal=0 where acno=" & Val(bb("ACNO")) & " and sts='T' AND TYPE='DF'")
pdays = 0
Set rr = RCC.OpenResultset("select * from interest where acno=" & Val(bb("ACNO")) & " and balsts='T' AND TYPE='DF' order by slno", rdOpenDynamic)
rr.MoveFirst
Do

Toldtot = ""
OBAL = ""
TOINT = ""
ndays = ""
DT = 0
P = 0
r = 0
per = 0
i = 0
J = 0
k = 0
l = 0
M = 0
If rr("duedt") > rr("repdt") Then
DT = DateDiff("d", rr("duedt"), DAT)
Else
DT = DateDiff("d", rr("repdt"), DAT)
End If
pdays = DT

    If DT < 0 Then
    DT = 0
    End If

P = Val(rr("oldbal"))
r = Val(CHK("INT"))
per = r / 100
i = P * per
J = i / 30
k = J * DT
l = Round(k)
M = rr("slno")
OINT = rr("oldint")
NINT = l
OLDTOT = Val(OINT) + Val(NINT)
OBAL = rr("oldbal")
ndays = DT
Dim ot, BAL
BAL = rr("oldbal")
ot = Val(OLDTOT)
BA = Val(BAL) + Val(ot)
Dim TOT, rep
TOT = rr("amt")
rep = rr("repamt")
BA = TOT - rep

Set RR1 = RCC.OpenResultset("update interest set bal=" & BA & " + " & ot & ", oldfine=" & Val(NINT) & ",olddays=" & Val(ndays) & ",oldtot=" & Val(OLDTOT) & " where acno=" & Val(bb("ACNO")) & " and slno=" & M & " AND TYPE='" & DF & "'")
rr.MoveNext
Loop Until rr.EOF

bb.MoveNext
Loop Until bb.EOF
Call calcu2
End Sub
Private Sub INTCAL()
On Error Resume Next

Dim rr As rdoResultset
Dim DT, P, r, per, i, J, k, l, M
Dim DAT As Date
Dim RR2 As rdoResultset
Dim RR1 As rdoResultset
Set rr = RCC.OpenResultset("SELECT * FROM LOGSHEET order by acno")
DAT = Format(Now, "DD-MMM-YY")
Dim grandtot
ot = 0

Do
Set RR1 = RCC.OpenResultset("select * from interest where acno=" & Val(rr("acno")) & " and sts='T' and duedt<='" & Format(DAT, "dd-mmm-yy") & "' AND TYPE='DF'  order by slno", rdOpenDynamic)
RR1.MoveFirst

Do

DT = 0
P = 0
r = 0
per = 0
i = 0
J = 0
k = 0
l = 0
M = 0
If RR1("duedt") > RR1("repdt") Then
DT = DateDiff("d", RR1("duedt"), DAT)
Else
DT = DateDiff("d", RR1("repdt"), DAT)
End If

    If DT < 0 Then
    DT = 0
    End If

P = Val(RR1("AMT"))
r = 3
per = r / 100
i = P * per
J = i / 30
k = J * DT
If k <> "" Then
l = Round(k)
Else
l = 0
End If

M = rr("slno")
Dim OINT, NINT, OLDTOT, OBAL
OINT = 0
NINT = Round(Val(l))
OLDTOT = Val(OINT) + Val(NINT)
'TXTOBAL.Text = RR("oldbal")
'BAL = RR("oldbal")
ot = ot + Val(OLDTOT)

RR1.MoveNext
Loop Until RR1.EOF
grandtot = ot
ot = 0

Set RR2 = RCC.OpenResultset("select * from interest where acno=" & Val(rr("acno")) & " and balsts='T' AND TYPE='DF' order by slno", rdOpenDynamic)
RR2.MoveFirst
Do

DT = 0
P = 0
r = 0
per = 0
i = 0
J = 0
k = 0
l = 0
M = 0
If RR2("duedt") > RR2("repdt") Then
DT = DateDiff("d", RR2("duedt"), DAT)
Else
DT = DateDiff("d", RR2("repdt"), DAT)
End If

    If DT < 0 Then
    DT = 0
    End If

P = Val(RR2("oldbal"))
r = 3
per = r / 100
i = P * per
J = i / 30
k = J * DT
If k <> "" Then
l = Round(k)
Else
l = 0
End If

M = rr("slno")
OINT = RR2("oldint")
NINT = l
OLDTOT = Val(OINT) + Val(NINT)
'TXTOBAL.Text = RR("oldbal")
'BAL = RR("oldbal")
ot = ot + Val(OLDTOT)
RR2.MoveNext
Loop Until RR2.EOF
Set RR3 = RCC.OpenResultset("select sum(oldtot) as sumtot from interest where acno=" & Val(rr("acno")) & " and duedt<= '" & Format(Now, "dd-mmm-yy") & "' AND TYPE='DF' and sts='F'")

grandtot = grandtot + ot + Val(RR3("SUMTOT"))
Set upd = RCC.OpenResultset("UPDATE LOGSHEET SET EINT=" & grandtot & " WHERE ACNO=" & rr("ACNO"))


rr.MoveNext
ot = 0
grandtot = 0


Loop Until rr.EOF

End Sub

Private Sub Command2_Click()

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
CBOTYPEGotFocus
cbotype.Text = "ALL"
End Sub
