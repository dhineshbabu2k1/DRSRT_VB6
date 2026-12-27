VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FRMACDET 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Kubera "
   ClientHeight    =   3195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      ItemData        =   "FRMACDET.frx":0000
      Left            =   3240
      List            =   "FRMACDET.frx":0007
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1080
      Width           =   1335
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
      ItemData        =   "FRMACDET.frx":0015
      Left            =   1560
      List            =   "FRMACDET.frx":001C
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Timer tm 
      Interval        =   100
      Left            =   240
      Top             =   1320
   End
   Begin MSComctlLib.ProgressBar pb 
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   2520
      Width           =   4455
      _ExtentX        =   7858
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   1
      Max             =   10000
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00C0E0FF&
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
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1680
      Width           =   1035
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00C0E0FF&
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
      Left            =   1560
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1680
      Width           =   975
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
      ItemData        =   "FRMACDET.frx":002A
      Left            =   1560
      List            =   "FRMACDET.frx":0031
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   360
      Width           =   3015
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      ForeColor       =   &H0080FFFF&
      Height          =   240
      Left            =   2760
      TabIndex        =   8
      Top             =   1080
      Width           =   420
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      ForeColor       =   &H0080FFFF&
      Height          =   240
      Left            =   480
      TabIndex        =   7
      Top             =   1080
      Width           =   1020
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      ForeColor       =   &H0080FFFF&
      Height          =   240
      Left            =   840
      TabIndex        =   5
      Top             =   360
      Width           =   675
   End
End
Attribute VB_Name = "FRMACDET"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RE As rdoEnvironment
Dim RCc As rdoConnection
Dim CMD As Command

Private Sub CBOTYPE_LostFocus()
On Error Resume Next
Dim rr As rdoResultset
CBOFROM.Clear
CBOTO.Clear
CBOFROM.AddItem "All"
CBOTO.AddItem "All"

Set rr = RCc.OpenResultset("select distinct noins from repacdet order by noins")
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
'On Error Resume Next
 On Error GoTo err
Dim del As rdoResultset
Dim BALA As rdoResultset
Dim BAL As rdoResultset

Dim rr As rdoResultset
Dim ac, tp
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim INF As rdoResultset
Dim P, r, B As Currency
Dim dt As rdoResultset
Dim area As rdoResultset
Dim A
Dim dat
Dim ins As rdoResultset
Dim INS1 As rdoResultset
Dim INF1 As rdoResultset
Dim RA, ar, SL
Dim root, are
Dim ROO As rdoResultset
Dim INST As rdoResultset
Dim MAK, REG, FAT, PH, CO, pe
Dim CON As rdoResultset
Dim pen As rdoResultset
Dim SSB
Dim DATT
Dim DATTT
Set del = RCc.OpenResultset("delete  from repacdet")
SL = 1
DATT = Format(Now, "dd-MMM-YY")
DATTT = Format(Now - 31, "DD-MMM-YY")
Set ROO = RCc.OpenResultset("SELECT DISTINCT HROOT,HAREA FROM NEWENTRY WHERE BAL>0 AND DAT<=" & "'" & DATTT & "'")
Do
pb.Value = pb.Value + 5
Set rr = RCc.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM NEWENTRY WHERE BAL>0 AND DAT<=" & "'" & DATTT & "' AND HROOT=" & "'" & ROO("HROOT") & "' AND HAREA=" & "'" & ROO("HAREA") & "'")
Do
ac = rr("ACNO")
tp = rr("TYPE")

Set pay = RCc.OpenResultset("SELECT SUM(amt) AS PAY FROM INTEREST WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "'  AND DUEDT<" & "'" & DATT & "' AND STS='T'")
Set BALA = RCc.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "' AND BALSTS='T'")

If pay("PAY") > 0 Then
P = pay("PAY")
Else
P = 0
End If
If BALA("OLDBAL") > 0 Then
P = P + BALA("OLDBAL")
End If



Set rec = RCc.OpenResultset("SELECT SUM(amt) AS REC FROM INTEREST WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "' AND STS='T'")
Set BAL = RCc.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "' AND BALSTS='T'")

If rec("REC") > 0 Then
B = rec("REC")
Else
B = 0
End If
If BAL("OLDBAL") > 0 Then
B = B + BAL("OLDBAL")
End If
If tp = "KAT" Then
Set dt = RCc.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "' AND RECEIPT>0 AND ACHEAD='KAT LOAN A/C' AND  STS='T'")
dat = Format(dt("DAT"), "DD-MMM-YY")
ElseIf tp = "KT" Then
Set dt = RCc.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "' AND RECEIPT>0 AND ACHEAD='KT LOAN A/C' AND  STS='T'")
dat = Format(dt("DAT"), "DD-MMM-YY")
End If
Dim wit
Dim model
Set INF = RCc.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "'")
wit = INF("gname")
RA = INF("MONCOL")
ar = INF("HNAME")
MAK = INF("MAKE")
FAT = INF("HSO")
REG = INF("REG")
PH = INF("HPH")
model = INF("model")
Set CON = RCc.OpenResultset("SELECT MAX(AMT) AS AMT FROM INTEREST WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "'")
If CON("amt") > 0 Then
amt = CON("AMT")
Else
amt = 0
End If

If P > 0 Then
CO = P / amt
End If

Dim nt As rdoResultset
Dim ntd As Date
Set nt = RCc.OpenResultset("select min(duedt) as duedt from interest where acno=" & ac & " and type='" & tp & "' and sts='T'")
If nt("DUEDT") <> "" Then
ntd = nt("DUEDT")
Else
ntd = ""
End If

Set INS1 = RCc.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,SLNO,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS,wit) VALUES (" & "'" & model & "'," & P & "," & "'" & ROO("HROOT") & "'," & "'" & ROO("HAREA") & "'," & SL & "," & "'" & FAT & "'," & "'" & PH & "'," & "'" & MAK & "'," & "'" & REG & "'," & Round(CO) & "," & ac & "," & "'" & tp & "'," & "'" & ar & "'," & B & "," & "'" & dat & "'," & amt & ",'T'," & "'" & wit & "','" & Format(ntd, "DD-MMM-YY") & "')")
CO = 0
rr.MoveNext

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
Dim lastdate
Dim SL1
SL1 = 1
Set ABCD = RCc.OpenResultset("select * from REPACDET where sts='T' ORDER BY SLNO ")
Do
Set duetodet1 = RCc.OpenResultset("select sum(rec) as rec from duet where acno=" & ABCD("acno") & " and type=" & "'" & ABCD("type") & "'")
Set duetodet2 = RCc.OpenResultset("select sum(pay) as pay  from duet where acno=" & ABCD("acno") & " and type=" & "'" & ABCD("type") & "'")
'Set bal = rc.OpenResultset("select sum(BAL) as BAL  from duet where acno=" & TXTACNO.Text & " and type=" & "'" & TXTTYPE.Text & "'")
If duetodet2("pay") >= 0 And duetodet1("rec") >= 0 Then
duet = duetodet2("pay") - (duetodet1("rec"))
Else
duet = 0
End If

lastdate = Format(ABCD("lastdue"), "dd-mmm-yy")
Set REP1 = RCc.OpenResultset("SELECT REPAMT FROM INTEREST WHERE acno=" & ABCD("acno") & " and type=" & "'" & ABCD("type") & "' AND REPDT=" & "'" & lastdate & "'")
If REP1("REPAMT") > 0 Then
LASTPAID = REP1("REPAMT")
Else
LASTPAID = 0
End If
Set EFD = RCc.OpenResultset("UPDATE REPACDET SET LASTPAID=" & LASTPAID & ",dueto=" & Round(duet) & ",SL1=" & SL1 & " WHERE ROOT=" & "'" & ABCD("ROOT") & "' AND ACNO=" & ABCD("ACNO") & " AND TYPE=" & "'" & ABCD("TYPE") & "' AND AREA=" & "'" & ABCD("AREA") & "'")
SL1 = SL1 + 1
ABCD.MoveNext
duet = 0
LASTPAID = 0
Loop Until ABCD.EOF



Set CMD = New Command
CMD.ActiveConnection = DE.CN
If CBOFROM.Text = "All" Or CBOTO.Text = "All" Then
CMD.CommandText = "select * from REPACDET WHERE STS='T' ORDER BY SL1 "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
REPACDET.Show
Else
CMD.CommandText = "select * from REPACDET WHERE STS='T' and noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & " ORDER BY SL1 "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
REPACDET.Show
End If



Exit Sub
err:
If err.Number = 380 Then
pb.Value = 0
ElseIf err.Number = 40009 Then
MsgBox "List not found !!"
End If

End Sub

Private Sub Form_Load()
On Error GoTo err
Set RE = rdoEnvironments(0)
Set RCc = RE.OpenConnection("DSNKUBERA", rdDriverNoPrompt, False, "uid=KUBERA;pwd=KAT")

'de.cn.open "dsn=DSNKUBERA;driver=addrivernoprompt,rsn=daybook;", "KUBERA", "KAT"
Exit Sub

err:
If err.Number = 3705 Then
'de.cn.close

End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next


'de.cn.close

End Sub
