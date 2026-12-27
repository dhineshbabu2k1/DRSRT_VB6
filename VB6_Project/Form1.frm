VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FRMACDET 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "KAT"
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
      ItemData        =   "Form1.frx":0000
      Left            =   3240
      List            =   "Form1.frx":0007
      TabIndex        =   2
      Text            =   "CBOTO"
      Top             =   1080
      Width           =   975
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
      ItemData        =   "Form1.frx":0015
      Left            =   1560
      List            =   "Form1.frx":001C
      TabIndex        =   1
      Text            =   "CBOFROM"
      Top             =   1080
      Width           =   855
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
      TabIndex        =   4
      Top             =   1680
      Width           =   1035
   End
   Begin VB.CommandButton cmdok 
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
      ItemData        =   "Form1.frx":0029
      Left            =   1560
      List            =   "Form1.frx":0030
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   360
      Width           =   2535
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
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
      Height          =   240
      Left            =   2760
      TabIndex        =   8
      Top             =   1080
      Width           =   420
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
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
      Height          =   240
      Left            =   480
      TabIndex        =   7
      Top             =   1080
      Width           =   1020
   End
   Begin VB.Label Label3 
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
Dim RC As rdoConnection
Dim CMD As Command

Private Sub CBOTYPE_LostFocus()
On Error Resume Next

Dim RR As rdoResultset
CBOFROM.CLEAR
CBOTO.CLEAR
CBOFROM.AddItem "All"
CBOTO.AddItem "All"

Set RR = RC.OpenResultset("select distinct noins from repacdet order by noins")
Do
CBOFROM.AddItem RR("noins")
CBOTO.AddItem RR("noins")
RR.MoveNext
Loop Until RR.EOF

End Sub

Private Sub cmdexit_Click()
Unload Me

End Sub
Private Sub cmdok_Click()
On Error Resume Next
Dim del As rdoResultset
Dim BALA As rdoResultset
Dim BAL As rdoResultset

Dim RR As rdoResultset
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
'On Error Resume Next
Set del = RC.OpenResultset("delete from repacdet")
SL = 1
DATT = Format(Now, "dd-MMM-YY")
DATTT = Format(Now - 31, "DD-MMM-YY")
Set ROO = RC.OpenResultset("SELECT DISTINCT HROOT,HAREA FROM NEWENTRY WHERE BAL>0 AND DAT<=" & "'" & DATTT & "'")
Do
pb.Value = pb.Value + 5
Set RR = RC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM NEWENTRY WHERE BAL>0 AND DAT<=" & "'" & DATTT & "' AND HROOT=" & "'" & ROO("HROOT") & "' AND HAREA=" & "'" & ROO("HAREA") & "'")
Do
ac = RR("ACNO")
tp = RR("TYPE")

Set pay = RC.OpenResultset("SELECT SUM(amt) AS PAY FROM INTEREST WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "'  AND DUEDT<" & "'" & DATT & "' AND STS='T'")
Set BALA = RC.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "' AND BALSTS='T'")

If pay("PAY") > 0 Then
P = pay("PAY")
Else
P = 0
End If
If BALA("OLDBAL") > 0 Then
P = P + BALA("OLDBAL")
End If



Set rec = RC.OpenResultset("SELECT SUM(amt) AS REC FROM INTEREST WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "' AND STS='T'")
Set BAL = RC.OpenResultset("SELECT SUM(OLDBAL) AS OLDBAL FROM INTEREST WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "' AND BALSTS='T'")

If rec("REC") > 0 Then
B = rec("REC")
Else
B = 0
End If
If BAL("OLDBAL") > 0 Then
B = B + BAL("OLDBAL")
End If
If tp = "KAT" Then
Set dt = RC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "' AND RECEIPT>0 AND ACHEAD='KAT LOAN A/C' AND  STS='T'")
dat = Format(dt("DAT"), "DD-MMM-YY")
ElseIf tp = "KT" Then
Set dt = RC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "' AND RECEIPT>0 AND ACHEAD='KT LOAN A/C' AND  STS='T'")
dat = Format(dt("DAT"), "DD-MMM-YY")
End If
Dim wit
Dim model
Set INF = RC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "'")
wit = INF("gname")
RA = INF("MONCOL")
ar = INF("HNAME")
MAK = INF("MAKE")
FAT = INF("HSO")
REG = INF("REG")
PH = INF("HPH")
model = INF("model")
Set CON = RC.OpenResultset("SELECT MAX(AMT) AS AMT FROM INTEREST WHERE ACNO=" & ac & " AND TYPE=" & "'" & tp & "'")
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
Set nt = RC.OpenResultset("select min(duedt) as duedt from interest where acno=" & ac & " and type='" & tp & "' and sts='T'")
If nt("DUEDT") <> "" Then
ntd = nt("DUEDT")
Else
ntd = ""
End If

Set INS1 = RC.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,sl1,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS,wit) VALUES (" & "'" & model & "'," & P & "," & "'" & ROO("HROOT") & "'," & "'" & ROO("HAREA") & "'," & SL & "," & "'" & FAT & "'," & "'" & PH & "'," & "'" & MAK & "'," & "'" & REG & "'," & Round(CO) & "," & ac & "," & "'" & tp & "'," & "'" & ar & "'," & B & "," & "'" & Format(ntd, "dd-mmm-yy") & "'," & amt & ",'T'," & "'" & wit & "')")
CO = 0
RR.MoveNext

Loop Until RR.EOF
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
Set ABCD = RC.OpenResultset("select * from REPACDET where sts='T' ORDER BY sl1 ")
Do
Set duetodet1 = RC.OpenResultset("select sum(rec) as rec from duet where acno=" & ABCD("acno") & " and type=" & "'" & ABCD("type") & "'")
Set duetodet2 = RC.OpenResultset("select sum(pay) as pay  from duet where acno=" & ABCD("acno") & " and type=" & "'" & ABCD("type") & "'")
'Set bal = rc.OpenResultset("select sum(BAL) as BAL  from duet where acno=" & TXTACNO.Text & " and type=" & "'" & TXTTYPE.Text & "'")
If duetodet2("pay") >= 0 And duetodet1("rec") >= 0 Then
duet = duetodet2("pay") - (duetodet1("rec"))
Else
duet = 0
End If

lastdate = Format(ABCD("lastdue"), "dd-mmm-yy")
Set REP1 = RC.OpenResultset("SELECT REPAMT FROM INTEREST WHERE acno=" & ABCD("acno") & " and type=" & "'" & ABCD("type") & "' AND REPDT=" & "'" & lastdate & "'")
If REP1("REPAMT") > 0 Then
LASTPAID = REP1("REPAMT")
Else
LASTPAID = 0
End If
Set EFD = RC.OpenResultset("UPDATE REPACDET SET LASTPAID=" & LASTPAID & ",dueto=" & Round(duet) & ",SL1=" & SL1 & " WHERE ROOT=" & "'" & ABCD("ROOT") & "' AND ACNO=" & ABCD("ACNO") & " AND TYPE=" & "'" & ABCD("TYPE") & "' AND AREA=" & "'" & ABCD("AREA") & "'")
SL1 = SL1 + 1
ABCD.MoveNext
duet = 0
LASTPAID = 0
Loop Until ABCD.EOF



Set CMD = New Command
CMD.ActiveConnection = DE.CN
If CBOFROM.Text = "All" Or CBOTO.Text = "All" Then



Set RR = RC.OpenResultset("SELECT * FROM REPACDET WHERE STS='T' ORDER BY ACNO")
SL = 1
Do
Set rr1 = RC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & RR("ACNO") & "")
SL = SL + 1
RR.MoveNext
Loop Until RR.EOF




CMD.CommandText = "select * from REPACDET WHERE STS='T' ORDER BY SL1 "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
REPACDET.Show
Else

Set RR2 = RC.OpenResultset("DELETE FROM REPACDET WHERE NOINS<" & Val(CBOFROM.Text) & " AND NOINS>" & Val(CBOTO.Text) & "")


Set RR = RC.OpenResultset("SELECT * FROM REPACDET WHERE noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & "  ORDER BY noins,ACNO ")
SL = 1
Do
Set rr1 = RC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & RR("ACNO") & "")
SL = SL + 1
RR.MoveNext
Loop Until RR.EOF
CMD.CommandText = "select * from REPACDET WHERE STS='T' and noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & " ORDER BY sl1, NOINS,ACNO "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
REPACDET.Show
End If


Exit Sub
ERR:
If ERR.Number = 380 Then
pb.Value = 0
ElseIf ERR.Number = 40009 Then
MsgBox "List not found !!"
End If

End Sub

Private Sub Form_Load()
'On Error GoTo err
Set RE = rdoEnvironments(0)
Set RC = RE.OpenConnection("DSNKUBERA", rdDriverNoPrompt, False, "uid=KUBERA;pwd=KAT")

'de.cn.open "dsn=uktha;driver=addrivernoprompt,rsn=daybook;", "raj", "sai_baba"
Exit Sub

ERR:
If ERR.Number = 3705 Then
'de.cn.close

End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
'On Error Resume Next


'de.cn.close

End Sub

