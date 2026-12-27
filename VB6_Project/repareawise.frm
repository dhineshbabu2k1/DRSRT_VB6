VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form repareawise 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Area Wise Report"
   ClientHeight    =   3525
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3525
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox Combo 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "repareawise.frx":0000
      Left            =   1320
      List            =   "repareawise.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   960
      Width           =   2655
   End
   Begin VB.ComboBox CBOFROM 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "repareawise.frx":0022
      Left            =   1200
      List            =   "repareawise.frx":0029
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1560
      Width           =   1215
   End
   Begin VB.ComboBox CBOTO 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "repareawise.frx":0037
      Left            =   3120
      List            =   "repareawise.frx":003E
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1560
      Width           =   1335
   End
   Begin VB.ComboBox CBOTYPE 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "repareawise.frx":004C
      Left            =   1320
      List            =   "repareawise.frx":004E
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   480
      Width           =   2655
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Ok"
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
      Left            =   1200
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2280
      Width           =   975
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
      Height          =   495
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2280
      Width           =   1035
   End
   Begin VB.Timer tm 
      Interval        =   100
      Left            =   600
      Top             =   2520
   End
   Begin MSComctlLib.ProgressBar PB 
      Height          =   255
      Left            =   600
      TabIndex        =   10
      Top             =   3000
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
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
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   240
      TabIndex        =   6
      Top             =   960
      Width           =   675
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      Caption         =   "No From :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   120
      TabIndex        =   9
      Top             =   1560
      Width           =   1020
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      Caption         =   "To :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   2640
      TabIndex        =   8
      Top             =   1560
      Width           =   420
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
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
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   240
      TabIndex        =   7
      Top             =   480
      Width           =   630
   End
End
Attribute VB_Name = "repareawise"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection
Dim CMD As Command

Private Sub CBOTYPE_LostFocus()
On Error Resume Next
Dim rr As rdoResultset
CBOFROM.CLEAR
CBOTO.CLEAR
CBOFROM.AddItem "All"
CBOTO.AddItem "All"

Set rr = RCC.OpenResultset("select distinct noins from repacdet order by noins")
Do
CBOFROM.AddItem rr("noins")
CBOTO.AddItem rr("noins")
rr.MoveNext
Loop Until rr.EOF
End Sub

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Error Resume Next

Dim DEL As rdoResultset
Dim BALA As rdoResultset
Dim BAL As rdoResultset

Dim rr As rdoResultset
Dim ac, TP
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim INF As rdoResultset
Dim P, r, b As Currency
Dim DT As rdoResultset
Dim AREA As rdoResultset
Dim A
Dim DAT
Dim LASTPAID
Dim INS As rdoResultset
Dim INS1 As rdoResultset
Dim INF1 As rdoResultset
Dim RA, AR, SL
Dim root, ARE
Dim ROO As rdoResultset
Dim INST As rdoResultset
Dim MAK, REG, FAT, PH, CO, PE
Dim CON As rdoResultset
Dim PEN As rdoResultset
Dim SSB
Dim DATT
Dim DATTT
Set DEL = RCC.OpenResultset("delete  from repacdet")
SL = 1
DATT = Format(Now, "dd-MMM-YY")
DATTT = Format(Now - 31, "DD-MMM-YY")
If Combo.Text = "KAT/KT" Then
Set ROO = RCC.OpenResultset("SELECT DISTINCT HROOT,HAREA FROM NEWENTRY WHERE BAL>0 AND DAT<='" & DATTT & "' and hroot='" & CBOTYPE.Text & "'")
Do
PB.Value = PB.Value + 0.001
Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM NEWENTRY WHERE BAL>0 AND DAT<='" & DATTT & "' AND HROOT='" & CBOTYPE.Text & "' AND HAREA='" & ROO("HAREA") & "'")
Do
ac = rr("ACNO")
TP = rr("TYPE")

Set pay = RCC.OpenResultset("SELECT SUM(amt) AS PAY FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "'  AND DUEDT<'" & DATT & "' AND STS='T'")
Set BALA = RCC.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "' AND BALSTS='T'")

If pay("PAY") > 0 Then
P = pay("PAY")
Else
P = 0
End If
If BALA("OLDBAL") > 0 Then
P = P + BALA("OLDBAL")
End If



Set rec = RCC.OpenResultset("SELECT SUM(amt) AS REC FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "' AND STS='T'")
Set BAL = RCC.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "' AND BALSTS='T'")

If rec("REC") > 0 Then
b = rec("REC")
Else
b = 0
End If
If BAL("OLDBAL") > 0 Then
b = b + BAL("OLDBAL")
End If
If TP = "KAT" Then
Set DT = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & ac & " AND TYPE='" & TP & "' AND RECEIPT>0 AND ACHEAD='KAT LOAN A/C' AND  STS='T'")
DAT = Format(DT("DAT"), "DD-MMM-YY")
ElseIf TP = "KT" Then
Set DT = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & ac & " AND TYPE='" & TP & "' AND RECEIPT>0 AND ACHEAD='KT LOAN A/C' AND  STS='T'")
DAT = Format(DT("DAT"), "DD-MMM-YY")
End If
Dim wit
Dim model
Set INF = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & ac & " AND TYPE='" & TP & "'")
wit = INF("gname")
RA = INF("MONCOL")
AR = INF("HNAME")
MAK = INF("MAKE")
FAT = INF("HSO")
REG = INF("REG")
PH = INF("HPH")
model = INF("model")
Set CON = RCC.OpenResultset("SELECT MAX(AMT) AS AMT FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "'")
If CON("amt") > 0 Then
AMT = CON("AMT")
Else
AMT = 0
End If

If P > 0 Then
CO = P / AMT
End If


Set INS1 = RCC.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,SLNO,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS,wit,dueto,lastpaid) VALUES ('" & model & "'," & P & ",'" & ROO("HROOT") & "','" & ROO("HAREA") & "'," & SL & ",'" & FAT & "','" & PH & "','" & MAK & "','" & REG & "'," & Round(CO) & "," & ac & ",'" & TP & "','" & AR & "'," & b & ",'" & DAT & "'," & AMT & ",'T','" & wit & "',0,0)")
CO = 0
rr.MoveNext
PB.Value = PB.Value + 0.001

Loop Until rr.EOF
ROO.MoveNext
SL = SL + 1
Loop Until ROO.EOF

Dim duetodet1 As rdoResultset
Dim duetodet2 As rdoResultset
Dim duet
Dim ABCD As rdoResultset
Dim EFD As rdoResultset
Dim REP1 As rdoResultset
Dim LASTDATE
Dim SL1
SL1 = 1
Set ABCD = RCC.OpenResultset("select * from REPACDET where sts='T' ORDER BY SLNO ")
Do
Set duetodet1 = RCC.OpenResultset("select sum(rec) as rec from duet where acno=" & ABCD("acno") & " and type='" & ABCD("type") & "'")
Set duetodet2 = RCC.OpenResultset("select sum(pay) as pay  from duet where acno=" & ABCD("acno") & " and type='" & ABCD("type") & "'")
'Set bal = RCC.OpenResultset("select sum(BAL) as BAL  from duet where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
If duetodet2("pay") >= 0 And duetodet1("rec") >= 0 Then
duet = duetodet2("pay") - (duetodet1("rec"))
Else
duet = 0
End If

LASTDATE = Format(ABCD("lastdue"), "dd-mmm-yy")
Set REP1 = RCC.OpenResultset("SELECT REPAMT FROM INTEREST WHERE acno=" & ABCD("acno") & " and type='" & ABCD("type") & "' AND REPDT='" & LASTDATE & "'")
If REP1("REPAMT") > 0 Then
LASTPAID = REP1("REPAMT")
Else
LASTPAID = 0
End If
Set EFD = RCC.OpenResultset("UPDATE REPACDET SET LASTPAID=" & LASTPAID & ",dueto=" & Round(duet) & ",SL1=" & SL1 & " WHERE ROOT='" & ABCD("ROOT") & "' AND ACNO=" & ABCD("ACNO") & " AND TYPE='" & ABCD("TYPE") & "' AND AREA='" & ABCD("AREA") & "'")
SL1 = SL1 + 1
ABCD.MoveNext
duet = 0
LASTPAID = 0
Loop Until ABCD.EOF
Set CMD = New Command
CMD.ActiveConnection = de.cn
If Combo.Text = "KAT/KT" Then
CMD.CommandText = "select * from REPACDET WHERE STS='T' and noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & "  ORDER BY sl1, noins desc "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
'REPACDET.Sections(2).Controls(10).Caption = "KAT or KT A/C TRANSACTIONS"
REPACDET.Show
Else
CMD.CommandText = "select * from REPACDET WHERE STS='T' and noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & " ORDER BY sl1, noins desc "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
'REPACDET.Sections(2).Controls(10).Caption = "KAT or KT A/C TRANSACTIONS"
REPACDET.Show
End If

ElseIf Combo.Text = "CLOSED A/C" Then
Dim bb As rdoResultset
Dim BBA, BBB
Dim CC As rdoResultset
Dim DUED
Dim TODT
Set bb = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM NEWENTRY  WHERE BAL>0 AND HROOT='" & CBOTYPE.Text & "'")
Do

ac = bb("ACNO")
TP = bb("TYPE")
Set CC = RCC.OpenResultset("SELECT MAX(DUEDT) AS DUEDT FROM INTEREST WHERE STS='T' AND ACNO=" & ac & " AND TYPE='" & TP & "'")
DUED = CC("DUEDT")
TODT = Date
If DUED <= TODT Then
PB.Value = PB.Value + 0.001
Set pay = RCC.OpenResultset("SELECT SUM(amt) AS PAY FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "'   AND STS='T'")
Set BALA = RCC.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "' AND BALSTS='T'")

If pay("PAY") > 0 Then
P = pay("PAY")
Else
P = 0
End If
If BALA("OLDBAL") > 0 Then
P = P + BALA("OLDBAL")
End If



Set rec = RCC.OpenResultset("SELECT SUM(amt) AS REC FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "' AND STS='T'")
Set BAL = RCC.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "' AND BALSTS='T'")

If rec("REC") > 0 Then
b = rec("REC")
Else
b = 0
End If
If BAL("OLDBAL") > 0 Then
b = b + BAL("OLDBAL")
End If
If TP = "KAT" Then
Set DT = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & ac & " AND TYPE='" & TP & "' AND RECEIPT>0 AND ACHEAD='KAT LOAN A/C' AND  STS='T'")
DAT = Format(DT("DAT"), "DD-MMM-YY")
ElseIf TP = "KT" Then
Set DT = RCC.OpenResultset("SELECT MAX(REPDT) AS DAT FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "' AND  STS='F'")
DAT = Format(DT("DAT"), "DD-MMM-YY")
End If

Set INF = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & ac & " AND TYPE='" & TP & "'")
Dim AROOT, AAREA
wit = INF("gname")
RA = INF("MONCOL")
AR = INF("HNAME")
MAK = INF("MAKE")
FAT = INF("HSO")
REG = INF("REG")
PH = INF("HPH")
AROOT = INF("HROOT")
AAREA = INF("HAREA")
model = INF("model")
Set CON = RCC.OpenResultset("SELECT MAX(AMT) AS AMT FROM INTEREST WHERE ACNO=" & ac & " AND TYPE='" & TP & "'")
If CON("amt") > 0 Then
AMT = CON("AMT")
Else
AMT = 0
End If

If P > 0 Then
CO = P / AMT
End If


Set INS1 = RCC.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,SLNO,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS,wit,dueto,lastpaid) VALUES ('" & model & "'," & P & ",'" & AROOT & "','" & AAREA & "'," & SL & ",'" & FAT & "','" & PH & "','" & MAK & "','" & REG & "'," & Round(CO) & "," & ac & ",'" & TP & "','" & AR & "'," & b & ",'" & DAT & "'," & AMT & ",'T','" & wit & "',0,0)")
CO = 0
PB.Value = PB.Value + 0.001


SL = SL + 1
End If

bb.MoveNext
Loop Until bb.EOF


SL1 = 1
Set ABCD = RCC.OpenResultset("select * from REPACDET where sts='T' ORDER BY SLNO ")
Do
Set duetodet1 = RCC.OpenResultset("select sum(rec) as rec from duet where acno=" & ABCD("acno") & " and type='" & ABCD("type") & "'")
Set duetodet2 = RCC.OpenResultset("select sum(pay) as pay  from duet where acno=" & ABCD("acno") & " and type='" & ABCD("type") & "'")
'Set bal = RCC.OpenResultset("select sum(BAL) as BAL  from duet where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
If duetodet2("pay") >= 0 And duetodet1("rec") >= 0 Then
duet = duetodet2("pay") - (duetodet1("rec"))
Else
duet = 0
End If

LASTDATE = Format(ABCD("lastdue"), "dd-mmm-yy")
Set REP1 = RCC.OpenResultset("SELECT REPAMT FROM INTEREST WHERE acno=" & ABCD("acno") & " and type='" & ABCD("type") & "' AND REPDT='" & LASTDATE & "'")
If REP1("REPAMT") > 0 Then
LASTPAID = REP1("REPAMT")
Else
LASTPAID = 0
End If
Set EFD = RCC.OpenResultset("UPDATE REPACDET SET LASTPAID=" & LASTPAID & ",dueto=" & Round(duet) & ",SL1=" & SL1 & " WHERE ROOT='" & ABCD("ROOT") & "' AND ACNO=" & ABCD("ACNO") & " AND TYPE='" & ABCD("TYPE") & "' AND AREA='" & ABCD("AREA") & "'")
SL1 = SL1 + 1
ABCD.MoveNext
duet = 0
LASTPAID = 0
Loop Until ABCD.EOF
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from REPACDET WHERE STS='T' and noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & " ORDER BY sl1, noins desc "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
'REPACDET.Sections(2).Controls(10).Caption = "KAT or KT A/C TRANSACTIONS"
REPACDET.Show
End If



Exit Sub
ERR:
If ERR.Number = 380 Then
PB.Value = 0
ElseIf ERR.Number = 40009 Then
MsgBox "List not found !!"
End If

End Sub

Private Sub Form_Load()
Dim rr As rdoResultset
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")

'de.cn.open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook;", "RT", "KAT"
Set rr = RCC.OpenResultset("select distinct hroot from newentry order by hroot")
CBOTYPE.CLEAR
Do
CBOTYPE.AddItem rr("hroot")
rr.MoveNext
Loop Until rr.EOF



End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

End Sub

