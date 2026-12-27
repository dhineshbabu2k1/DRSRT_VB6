VERSION 5.00
Begin VB.Form FRMGRANTOR 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RADHAMMAL"
   ClientHeight    =   3195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tm 
      Interval        =   100
      Left            =   240
      Top             =   1320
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
      Left            =   3120
      TabIndex        =   2
      Top             =   1680
      Width           =   1035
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
      Left            =   1560
      TabIndex        =   1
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
      ItemData        =   "FRMGRANTOR.frx":0000
      Left            =   1680
      List            =   "FRMGRANTOR.frx":0002
      TabIndex        =   0
      Text            =   "CBOTYPE"
      Top             =   720
      Width           =   2535
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "GR NAME :"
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
      Left            =   360
      TabIndex        =   3
      Top             =   720
      Width           =   1170
   End
End
Attribute VB_Name = "FRMGRANTOR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'DIM RE AS  rdoEnvironment
''DIM RC AS   rdoConnection
Dim CMD As Command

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
'On Error Resume Next
Set DEL = RCC.OpenResultset("delete from repacdet")
SL = 1
DATT = Format(Now, "dd-MMM-YY")
DATTT = Format(Now - 31, "DD-MMM-YY")
'Set ROO = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM NEWENTRY WHERE BAL>0 AND DAT<='" & DATTT & "' AND GNAME='" & CBOTYPE.Text & "'")
'Do
'pb.Value = pb.Value + 0.001
Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM NEWENTRY WHERE BAL>0 AND DAT<='" & DATTT & "' AND GNAME='" & CBOTYPE.Text & "'")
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

Dim NT As rdoResultset
Dim NTD As Date
Set NT = RCC.OpenResultset("select min(duedt) as duedt from interest where acno=" & ac & " and type='" & TP & "' and sts='T'")
If NT("DUEDT") <> "" Then
NTD = NT("DUEDT")
Else
NTD = ""
End If

Set INS1 = RCC.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,sl1,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS,wit) VALUES ('" & model & "'," & P & ",'" & INF("HROOT") & "','" & INF("HAREA") & "'," & SL & ",'" & FAT & "','" & PH & "','" & MAK & "','" & REG & "'," & Round(CO) & "," & ac & ",'" & TP & "','" & AR & "'," & b & ",'" & Format(NTD, "dd-mmm-yy") & "'," & AMT & ",'T','" & wit & "')")
CO = 0
rr.MoveNext

Loop Until rr.EOF
'ROO.MoveNext
'SL = SL + 1
'Loop Until ROO.EOF



Dim duetodet1 As rdoResultset
Dim duetodet2 As rdoResultset
Dim duet
Dim ABCD As rdoResultset
Dim EFD As rdoResultset
Dim REP1 As rdoResultset
Dim LASTDATE
Dim SL1
SL1 = 1
Set ABCD = RCC.OpenResultset("select * from REPACDET where sts='T' ORDER BY sl1 ")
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



Set rr = RCC.OpenResultset("SELECT * FROM REPACDET WHERE STS='T' ORDER BY ACNO")
SL = 1
Do
Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & rr("ACNO"))
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF




CMD.CommandText = "select * from REPACDET WHERE STS='T' ORDER BY SL1 "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
REPACDET.Sections(2).Controls("GRNAME").Caption = CBOTYPE.Text

REPACDET.Show
'Else
'
'Set RR2 = RCC.OpenResultset("DELETE FROM REPACDET WHERE NOINS<" & Val(CBOFROM.Text) & " AND NOINS>" & Val(CBOTO.Text) )
'
'
'Set RR = RCC.OpenResultset("SELECT * FROM REPACDET WHERE noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & "  ORDER BY noins,ACNO ")
'SL = 1
'Do
'Set rr1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & RR("ACNO") )
'SL = SL + 1
'RR.MoveNext
'Loop Until RR.EOF
'CMD.CommandText = "select * from REPACDET WHERE STS='T' and noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & " ORDER BY sl1, NOINS,ACNO "
'CMD.CommandType = adCmdText
'Set REPACDET.DataSource = CMD.Execute
'REPACDET.Show
'End If


Exit Sub
ERR:
If ERR.Number = 380 Then
'pb.Value = 0
ElseIf ERR.Number = 40009 Then
MsgBox "List not found !!"
End If

End Sub

Private Sub Form_Load()
'On Error GoTo err
Call MDL.rdoconn
'Set RC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")

'On Error Resume Next

Dim rr As rdoResultset
'CBOFROM.CLEAR
'CBOTO.CLEAR
'CBOFROM.AddItem "All"
'CBOTO.AddItem "All"

Set rr = RCC.OpenResultset("select distinct GNAME from NEWENTRY order by GNAME")
Do
CBOTYPE.AddItem rr("GNAME")
'CBOTO.AddItem RR("noins")
rr.MoveNext
Loop Until rr.EOF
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

