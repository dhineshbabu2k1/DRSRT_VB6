VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form FRMACDET 
   BackColor       =   &H00FFFFC0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "PENDING LIST"
   ClientHeight    =   5535
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5865
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5535
   ScaleWidth      =   5865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox txtarea 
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
      ItemData        =   "FRMACDETAILS.frx":0000
      Left            =   1560
      List            =   "FRMACDETAILS.frx":0013
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2040
      Width           =   2895
   End
   Begin VB.CommandButton CMDMSG 
      BackColor       =   &H00FFC0C0&
      Caption         =   "&MSG"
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
      Left            =   240
      MaskColor       =   &H000080FF&
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   3240
      Width           =   1095
   End
   Begin VB.ComboBox TXTTYPE 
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
      ItemData        =   "FRMACDETAILS.frx":0037
      Left            =   1560
      List            =   "FRMACDETAILS.frx":0044
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   4200
      Width           =   1335
   End
   Begin VB.CommandButton CMDVI 
      BackColor       =   &H00FFC0FF&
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
      Height          =   375
      Left            =   2760
      MaskColor       =   &H000080FF&
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4680
      Width           =   855
   End
   Begin VB.ComboBox TXTACNO 
      Enabled         =   0   'False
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
      ItemData        =   "FRMACDETAILS.frx":0054
      Left            =   3120
      List            =   "FRMACDETAILS.frx":0056
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   4200
      Width           =   1335
   End
   Begin VB.ListBox LSTACNO 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4545
      ItemData        =   "FRMACDETAILS.frx":0058
      Left            =   4560
      List            =   "FRMACDETAILS.frx":005A
      TabIndex        =   15
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton CMDCLR 
      BackColor       =   &H00FFC0FF&
      Caption         =   "&CLR"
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
      Left            =   3720
      MaskColor       =   &H000080FF&
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4680
      Width           =   735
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
      Left            =   1560
      MaskColor       =   &H000080FF&
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton CMDERROR 
      BackColor       =   &H000000FF&
      Caption         =   "&IF ERR"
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
      Left            =   0
      MaskColor       =   &H000080FF&
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   2880
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.ComboBox TXTWIS 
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
      ItemData        =   "FRMACDETAILS.frx":005C
      Left            =   1560
      List            =   "FRMACDETAILS.frx":006F
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1440
      Width           =   2895
   End
   Begin VB.ComboBox TXTROU 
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
      ItemData        =   "FRMACDETAILS.frx":0093
      Left            =   1560
      List            =   "FRMACDETAILS.frx":00A0
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   840
      Width           =   2895
   End
   Begin VB.ComboBox CBOTO 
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
      ItemData        =   "FRMACDETAILS.frx":00B0
      Left            =   3360
      List            =   "FRMACDETAILS.frx":00B2
      TabIndex        =   5
      Top             =   2640
      Width           =   1095
   End
   Begin VB.ComboBox CBOFROM 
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
      ItemData        =   "FRMACDETAILS.frx":00B4
      Left            =   1560
      List            =   "FRMACDETAILS.frx":00B6
      TabIndex        =   4
      Top             =   2640
      Width           =   1095
   End
   Begin VB.Timer tm 
      Interval        =   100
      Left            =   240
      Top             =   2160
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00FFC0C0&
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
      Left            =   3360
      MaskColor       =   &H000080FF&
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   3240
      Width           =   1035
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00FFC0C0&
      Caption         =   "&OK"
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
      MaskColor       =   &H000080FF&
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3240
      Width           =   1095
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
      ItemData        =   "FRMACDETAILS.frx":00B8
      Left            =   1560
      List            =   "FRMACDETAILS.frx":00C8
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   2895
   End
   Begin MSComctlLib.ProgressBar PB 
      Height          =   255
      Left            =   1560
      TabIndex        =   20
      Top             =   3840
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "Area :"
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
      Left            =   600
      TabIndex        =   22
      Top             =   2040
      Width           =   855
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "Wise :"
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
      Left            =   600
      TabIndex        =   18
      Top             =   1440
      Width           =   885
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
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
      Left            =   480
      TabIndex        =   17
      Top             =   840
      Width           =   1020
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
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
      Left            =   2760
      TabIndex        =   16
      Top             =   2640
      Width           =   570
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "No From :"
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
      Left            =   120
      TabIndex        =   14
      Top             =   2640
      Width           =   1425
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "Type :"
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
      Left            =   600
      TabIndex        =   13
      Top             =   240
      Width           =   900
   End
End
Attribute VB_Name = "FRMACDET"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'DIM RE AS  rdoEnvironment
''DIM RC AS   rdoConnection
'Dim CMD As Command

Private Sub CBOTYPELostFocus()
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

Private Sub CBOFROM_LostFocus()
If CBOFROM.Text = "All" Then
CBOTO.Text = "All"
End If

End Sub
Private Sub CBOt_LostFocus()
If CBOTO.Text = "All" Then
CBOFROM.Text = "All"
End If

End Sub

Private Sub CMDADD_Click()
On Error Resume Next
If CBOTYPE.Text = "" Or Val(TXTACNO.Text) = 0 Then Exit Sub
'CBOTYPE.Enabled = False
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim INS As rdoResultset
Set rr = RCC.OpenResultset("SELECT NVL(MAX(SLNO),0)+1 AS SL FROM REPACDET1")
Set RR1 = RCC.OpenResultset("SELECT * FROM REPACDET WHERE ACNO=" & TXTACNO.Text & " AND TYPE='" & TXTTYPE.Text & "'")
Set INS = RCC.OpenResultset("INSERT INTO REPACDET1 VALUES('" & Trim(RR1!root) & "','" & Trim(RR1!AREA) & "'," & Val(RR1!ACNO) & ",'" & Trim(RR1!Type) & "','" & Trim(RR1!name) & "'," & Val(RR1!BAL) & ",'" & LASTDUE & "'," & Val(RR1!MINS) & "," & Val(rr!SL) & "," & Val(RR1!PEND) & ",'" & Trim(RR1!FAT) & "','" & Trim(RR1!PH) & "','" & Trim(RR1!MAKE) & "','" & Trim(RR1!REG) & "'," & Val(RR1!NOINS) & ",'" & Trim(RR1!STS) & "'," & Val(rr!SL) & ",'" & Trim(RR1!wit) & "'," & Val(RR1!dueto) & "," & Val(RR1!LASTPAID) & ",'" & Trim(RR1!model) & "') ")
LSTACNO.AddItem Trim(TXTTYPE.Text) + " - " + Trim(TXTACNO.Text)
End Sub

Private Sub cmdclr_Click()
On Error Resume Next
Set DEL = RCC.OpenResultset("delete from REPACDET1")
'CBOTYPE.Enabled = True
LSTACNO.CLEAR
End Sub

Private Sub CMDERROR_Click()
On Error Resume Next
Dim DEL As rdoResultset
Dim BALA As rdoResultset
Dim BAL As rdoResultset

Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim INF As rdoResultset
Dim P, r, b As Currency
Dim DT As rdoResultset
Dim AREA As rdoResultset
Dim INS As rdoResultset
Dim INS1 As rdoResultset
Dim INF1 As rdoResultset
Dim RR0 As rdoResultset
Dim ac, TP, A, DAT, RA, AR, SL, root, ARE, MAK, REG, FAT, PH, CO, PE, SSB, DATT, AMT, NTD, CNDY
Dim ROO As rdoResultset
Dim INST As rdoResultset
Dim CON As rdoResultset
Dim PEN As rdoResultset
'On Error Resume Next
Set DEL = RCC.OpenResultset("delete from repacdet")
'Set DEL = RCC.OpenResultset("delete from tempmi1")
SL = 1
Dim DATTT As Date
DATTT = Format(Now, "dd-MMM-YY")
'DATTT = Format(Now - 31, "DD-MMM-YY")

If CBOTYPE.Text = "ALL" Then
    If TXTROU.Text = "ALL" Then
        If TXTWIS.Text = "ACNO" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 ORDER BY TYPE,ACNO,HROOT,HAREA")
        ElseIf TXTWIS.Text = "ROUTE" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 ORDER BY TYPE,HROOT,HAREA,ACNO")
        ElseIf TXTWIS.Text = "AREA" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 ORDER BY TYPE,HAREA,ACNO")
        Else
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 ORDER BY TYPE,ACNO,HROOT,HAREA")
        End If
    Else
        If TXTWIS.Text = "ACNO" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        ElseIf TXTWIS.Text = "ROUTE" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' ORDER BY TYPE,HROOT,HAREA,ACNO")
        ElseIf TXTWIS.Text = "AREA" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' ORDER BY TYPE,HAREA,ACNO")
        Else
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        End If
    End If
Else
    If TXTROU.Text = "ALL" Then
        If TXTWIS.Text = "ACNO" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        ElseIf TXTWIS.Text = "ROUTE" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,HROOT,HAREA,ACNO")
        ElseIf TXTWIS.Text = "AREA" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,HAREA,ACNO")
        Else
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        End If
    Else
        If TXTWIS.Text = "ACNO" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        ElseIf TXTWIS.Text = "ROUTE" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,HROOT,HAREA,ACNO")
        ElseIf TXTWIS.Text = "AREA" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,HAREA,ACNO")
        Else
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        End If
    End If
End If



PB.Value = PB.Value + 0.01
'Set RR = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM NEWENTRY WHERE BAL>0 AND DAT<='" & DATTT & "' AND HROOT='" & ROO("HROOT") & "' AND HAREA='" & ROO("HAREA") & "'")
Do
'ac = RR("ACNO")
'TP = RR("TYPE")

Set pay = RCC.OpenResultset("SELECT NVL(SUM(amt),0) AS PAY1 FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "'  AND DUEDT<'" & DATTT & "' AND STS='T'")
Set BALA = RCC.OpenResultset("SELECT NVL(SUM(OLDBAL),0) AS OLDBAL FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND BALSTS='T'")

'P = pay!PAY1
'P = pay!PAY1 + BALA!OLDBAL

Set rec = RCC.OpenResultset("SELECT NVL(SUM(amt),0) AS REC1 FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND STS='T'")
Set BAL = RCC.OpenResultset("SELECT NVL(SUM(OLDBAL),0) AS OLDBALR FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND BALSTS='T'")

'b = rec!rec1
'b = rec!rec1 + BAL!OLDBALR

'If RR!TYPe = "MF" Then
Set DT = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND RECEIPT>0 AND ACHEAD='" & Trim(rr!Type) + " LOAN A/C" & "'")
DAT = Format(DT("DAT"), "DD-MMM-YY")
'ElseIf RR!TYPe = "WF" Then
'Set DT = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & RR!acno & " AND TYPE='" & RR!TYPe & "' AND RECEIPT>0 AND ACHEAD='WF LOAN A/C'")
'dat = Format(DT("DAT"), "DD-MMM-YY")
'ElseIf RR!TYPe = "DF" Then
'Set DT = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & RR!acno & " AND TYPE='" & RR!TYPe & "' AND RECEIPT>0 AND ACHEAD='DF LOAN A/C'")
'dat = Format(DT("DAT"), "DD-MMM-YY")
'End If
'Dim WIT
'Dim MODEL
Set INF = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "'")
'WIT = INF("gname")
'RA = INF("MONCOL")
'AR = INF("HNAME")
'MAK = INF("MAKE")
'FAT = INF("HSO")
'REG = INF("REG")
'PH = INF("HPH")
'MODEL = INF("GPH")
Set CON = RCC.OpenResultset("SELECT nvl(MIN(AMT),0) AS AMT FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND SLNO=1")
'AMT = CON("AMT")

If Val(pay!PAY1 + BALA!OLDBAL) > 0 Then CO = Val(pay!PAY1 + BALA!OLDBAL) / CON!AMT
Set CON1 = RCC.OpenResultset("SELECT DUEDT FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND SLNO=(SELECT MAX(SLNO) FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' )")
LSTDUEDT = Format(CON1!DUEDT, "DD-MMM-YY")
CLSSTS = ""
If LSTDUEDT <= DATTT Then CLSSTS = LSTDUEDT

Dim NT As rdoResultset
'Dim NTD As Date
Set NT = RCC.OpenResultset("select min(DUEDT) as duedt from interest where acno=" & rr!ACNO & " and type='" & rr!Type & "' and sts='T'")
NTD = ""
If NT("DUEDT") <> "" Then NTD = NT("DUEDT")
If CBOFROM.Text = "All" Or CBOTO.Text = "All" Then
'Set INS1 = RCC.OpenResultset("INSERT INTO REPACDET(sl1,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS) VALUES (" & SL & "," & Round(CO) & "," & RR!ACNO & ",'" & RR!Type & "','" & INF!HNAME & "'," & rec!rec1 + BAL!OLDBALR & ",'" & Format(dat, "dd-mmm-yy") & "'," & CON!AMT & ",'T')")
Set INS1 = RCC.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,sl1,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS,wit) VALUES ('" & INF!GPH & "'," & pay!PAY1 + BALA!OLDBAL & ",'" & rr("HROOT") & "','" & rr("HAREA") & "'," & SL & ",'" & INF!HSO & "','" & INF!HPH & "','" & CLSSTS & "','" & INF!REG & "'," & Round(CO) & "," & rr!ACNO & ",'" & rr!Type & "','" & INF!HNAME & "'," & rec!rec1 + BAL!OLDBALR & ",'" & Format(DAT, "dd-mmm-yy") & "'," & CON!AMT & ",'T','" & INF!gname & "')")
SL = SL + 1
Else
    If Val(Round(CO)) >= Val(CBOFROM.Text) And Val(Round(CO)) <= Val(CBOTO.Text) Then
        Set INS1 = RCC.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,sl1,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS,wit) VALUES ('" & INF!GPH & "'," & pay!PAY1 + BALA!OLDBAL & ",'" & rr("HROOT") & "','" & rr("HAREA") & "'," & SL & ",'" & INF!HSO & "','" & INF!HPH & "','" & CLSSTS & "','" & INF!REG & "'," & Round(CO) & "," & rr!ACNO & ",'" & rr!Type & "','" & INF!HNAME & "'," & rec!rec1 + BAL!OLDBALR & ",'" & Format(DAT, "dd-mmm-yy") & "'," & CON!AMT & ",'T','" & INF!gname & "')")
        CO = 0
        SL = SL + 1
    End If
End If
rr.MoveNext

Loop Until rr.EOF



Dim DTO As rdoResultset, DTONEW As rdoResultset
'Dim duetodet2 As rdoResultset
Dim duet
Dim ABCD As rdoResultset
Dim EFD As rdoResultset
Dim REP1 As rdoResultset
Dim LASTDATE
'Dim SL1
'SL1 = 1
Set ABCD = RCC.OpenResultset("select * from REPACDET where sts='T' ORDER BY sl1 ")
Do
Set DTO = RCC.OpenResultset("select NVL(sum(PAY-rec),0) as BAL from duet where acno=" & ABCD("acno") & " and type='" & ABCD("type") & "'")
Set DTONEW = RCC.OpenResultset("select NVL(sum(PAY-rec),0) as BAL from dueTOREC where acno=" & ABCD("acno") & " and DUEtyp='" & ABCD("type") & "'")
'Set duetodet2 = RCC.OpenResultset("select NVL(sum(pay),0) as pay  from duet where acno=" & ABCD("acno") & " and type='" & ABCD("type") & "'")
'Set bal = RCC.OpenResultset("select sum(BAL) as BAL  from duet where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
'DUET = DTO!BAL
LASTDATE = Format(ABCD("lastdue"), "dd-mmm-yy")
Set REP1 = RCC.OpenResultset("SELECT NVL(MAX(REPAMT),0) AS REPAMT1 FROM INTEREST WHERE acno=" & ABCD("acno") & " and type='" & ABCD("type") & "' AND REPDT>='" & LASTDATE & "'")
Set RR0 = RCC.OpenResultset("SELECT MAX(DAT) AS DAT1 FROM DAYBOOK WHERE acno=" & ABCD("acno") & " and type='" & ABCD("type") & "' AND ACHEAD='" & Trim(ABCD("type")) + " LOAN A/C" & "' AND PAYMENT>0")
CNDY = 0

CNDY = DateDiff("D", RR0!DAT1, DATTT)
If Val(CNDY) < 0 Then CNDY = 0


'If REP1("REPAMT") > 0 Then
'LASTPAID = REP1("REPAMT1")
'Else
'LASTPAID = 0
'End If
'Set EFD = RCC.OpenResultset("UPDATE REPACDET SET LASTPAID=" & REP1!REPAMT1 & ",dueto=" & Round(DTO!BAL + DTONEW!BAL) & ",SL1=" & ABCD!SL1 & " WHERE  ACNO=" & ABCD("ACNO") & " AND TYPE='" & ABCD("TYPE") & "' ")
Set EFD = RCC.OpenResultset("UPDATE REPACDET SET LASTPAID=" & RR0!DAT & ",dueto=" & Round(DTO!BAL + DTONEW!BAL) & ",SL1=" & ABCD!SL1 & " WHERE  ACNO=" & ABCD("ACNO") & " AND TYPE='" & ABCD("TYPE") & "' ")
'SL1 = SL1 + 1
ABCD.MoveNext
'DUET = 0
'LASTPAID = 0
Loop Until ABCD.EOF



Set CMD = New Command
CMD.ActiveConnection = de.cn

If TXTWIS.Text = "DUE" Or TXTWIS.Text = "AMOUNT" Then
'Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=0 ")
    If TXTWIS.Text = "DUE" Then
    Set rr = RCC.OpenResultset("SELECT * FROM REPACDET ORDER BY TYPE,NOINS DESC,ROOT,AREA,ACNO")
    ElseIf TXTWIS.Text = "AMOUNT" Then
    Set rr = RCC.OpenResultset("SELECT * FROM REPACDET ORDER BY TYPE,PEND DESC,NOINS DESC,ROOT,AREA,ACNO")
    End If

SL = 1
Do
Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr!Type & "'")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF

End If
'If CBOFROM.Text = "All" Or CBOTO.Text = "All" Then
'
'''Set rr2 = RCC.OpenResultset("DELETE FROM REPACDET WHERE NOINS=0")
''Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=0 ")
''
''Set RR = RCC.OpenResultset("SELECT * FROM REPACDET ORDER BY ACNO")
''
''SL = 1
''Do
''Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & RR("ACNO") )
''SL = SL + 1
''RR.MoveNext
''Loop Until RR.EOF
''
'
'
'
'CMD.CommandText = "select * from REPACDET  ORDER BY SL1 "
'Else
'
'Set RR2 = RCC.OpenResultset("DELETE FROM REPACDET WHERE NOINS<" & Val(CBOFROM.Text) & " AND NOINS>" & Val(CBOTO.Text) )
'
'
'Set RR = RCC.OpenResultset("SELECT * FROM REPACDET WHERE noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & "  ORDER BY noins,ACNO ")
'SL = 1
'Do
'Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & RR("ACNO") )
'SL = SL + 1
'RR.MoveNext
'Loop Until RR.EOF
'CMD.CommandText = "select * from REPACDET WHERE STS='T' and noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & " ORDER BY sl1, NOINS,ACNO "
'CMD.CommandType = adCmdText
'Set REPACDET.DataSource = CMD.Execute
'REPACDET.Show
'End If
CMD.CommandText = "select * from REPACDET  ORDER BY SL1 "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
REPACDET.Sections(2).Controls("lbltyp").Caption = CBOTYPE.Text
REPACDET.Sections(2).Controls("lblrou").Caption = TXTROU.Text
REPACDET.Sections(2).Controls("lblwis").Caption = TXTWIS.Text
REPACDET.Show
PB.Value = 0

End Sub

Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub CMDMSG_Click()
On Error Resume Next
Dim DEL As rdoResultset
Dim rr As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim rr7 As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset, CON As rdoResultset
Dim INF As rdoResultset, DT As rdoResultset, DAT As Date, SL, CO, NTD, CNDY, DY, OINT, NINT, TINT
Dim rr8 As rdoResultset
    
Set DEL = RCC.OpenResultset("delete from repacdet")
TXTACNO.Enabled = True
SL = 1
Dim DATTT As Date, ADT As Date, TDT As Date
DATTT = Format(Now, "dd-MMM-YY")

Set rr = RCC.OpenResultset("SELECT * FROM TBLMSG WHERE STS='T' AND GDATE='" & DATTT & "' ORDER BY TYPE,ACNO")

PB.Value = PB.Value + 0.01
Do
If rr!Type = "MI" Then
Set RR4 = RCC.OpenResultset("SELECT * FROM MINEW WHERE ACNO=" & rr!ACNO & "  ")
    If RR4.EOF = False Then
    Set RR5 = RCC.OpenResultset("SELECT * FROM MIREC WHERE ACNO=" & Val(rr!ACNO) & " AND CSTS='C'")
    ADT = Format(RR5("REPDT"), "DD-MMM-YY")
    TDT = DATTT
    DY = DateDiff("D", ADT, TDT)
    OINT = RR5("BALINT")
    NINT = Round(((Val(RR5("ACTAMT")) * (RR4!Int / 100)) / 30) * DY)
    TINT = OINT + NINT
    Set DEL = RCC.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,sl1,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,WIT,LASTPAID,DUETO) VALUES ('" & RR4!GPH & "'," & Val(RR5!actamt) + TINT & ",'" & RR4("ROOT") & "','" & RR4("AREA") & "'," & SL & ",'" & RR4!SO & "','" & RR4!PHNO & "','','',0," & rr!ACNO & ",'MI','" & RR4!name & "'," & Val(RR5!actamt) & ",'" & RR4!RETDAT & "'," & TINT & ",'" & RR4!GRNAME & "',0,0)")
    SL = SL + 1
    End If
Else
Set RR4 = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND BAL>0  ")
    If RR4.EOF = False Then
    
    Set pay = RCC.OpenResultset("SELECT NVL(SUM(amt),0) AS PAY1 FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "'  AND DUEDT<'" & DATTT & "' AND STS='T'")
    Set RR6 = RCC.OpenResultset("SELECT NVL(SUM(OLDBAL),0) AS OLDBAL FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND BALSTS='T'")
    Set rec = RCC.OpenResultset("SELECT NVL(SUM(amt),0) AS REC1 FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND STS='T'")
    Set rr7 = RCC.OpenResultset("SELECT NVL(SUM(OLDBAL),0) AS OLDBALR FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND BALSTS='T'")
    Set DT = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND RECEIPT>0 AND ACHEAD='" & Trim(rr!Type) + " LOAN A/C" & "'")
    DAT = Format(DT("DAT"), "DD-MMM-YY")
    Set INF = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "'")
    Set CON = RCC.OpenResultset("SELECT nvl(MIN(AMT),0) AS AMT FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND SLNO=1")
    CO = 0
    If Val(pay!PAY1 + RR6!OLDBAL) > 0 Then CO = Val(pay!PAY1 + RR6!OLDBAL) / CON!AMT
    Set CON1 = RCC.OpenResultset("SELECT DUEDT FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND SLNO=(SELECT MAX(SLNO) FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' )")
    LSTDUEDT = Format(CON1!DUEDT, "DD-MMM-YY")
    CLSSTS = ""
    If LSTDUEDT <= DATTT Then CLSSTS = LSTDUEDT
    
    Set rr8 = RCC.OpenResultset("select min(DUEDT) as duedt from interest where acno=" & rr!ACNO & " and type='" & rr!Type & "' and sts='T'")
    
    Set RR5 = RCC.OpenResultset("select NVL(sum(PAY-rec),0) as BAL from dueTOREC where acno=" & rr!ACNO & " and DUEtyp='" & rr!Type & "'")
    
    Set RR0 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE acno=" & rr!ACNO & " and type='" & rr!Type & "' AND ACHEAD='" & Trim(rr!Type) + " LOAN A/C" & "' AND RECEIPT>0 order by dat desc")
    CNDY = 0
    If RR0.EOF = False Then
    CNDY = Val(DateDiff("D", RR0!DAT, DATTT))
    If Val(CNDY) < 0 Then CNDY = 0
    End If

    NTD = ""
    If rr8("DUEDT") <> "" Then NTD = rr8("DUEDT")
        Set DEL = RCC.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,sl1,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,WIT,LASTPAID,DUETO) VALUES ('" & INF!GPH & "'," & pay!PAY1 + RR6!OLDBAL & ",'" & RR4("HROOT") & "','" & RR4("HAREA") & "'," & SL & ",'" & INF!HSO & "','" & INF!HPH & "','" & CLSSTS & "','" & INF!REG & "'," & Round(CO) & "," & rr!ACNO & ",'" & rr!Type & "','" & INF!HNAME & "'," & rec!rec1 + rr7!OLDBALR & ",'" & DAT & "'," & CON!AMT & ",'" & INF!gname & "'," & CNDY & "," & RR5!BAL & ")")
        SL = SL + 1
    End If

End If
rr.MoveNext

Loop Until rr.EOF






Set CMD = New Command
CMD.ActiveConnection = de.cn

If TXTWIS.Text = "DUE" Or TXTWIS.Text = "AMOUNT" Then
'Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=0 ")
    If TXTWIS.Text = "DUE" Then
    Set rr = RCC.OpenResultset("SELECT * FROM REPACDET ORDER BY TYPE,NOINS DESC,ROOT,AREA,ACNO")
    ElseIf TXTWIS.Text = "AMOUNT" Then
    Set rr = RCC.OpenResultset("SELECT * FROM REPACDET ORDER BY TYPE,PEND DESC,NOINS DESC,ROOT,AREA,ACNO")
    End If

SL = 1
Do
Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr!Type & "'")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF

End If

'If CBOFROM.Text = "All" Or CBOTO.Text = "All" Then
'
'''Set RR4 = RCC.OpenResultset("DELETE FROM REPACDET WHERE NOINS=0")
''Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=0 ")
''
''Set RR = RCC.OpenResultset("SELECT * FROM REPACDET ORDER BY ACNO")
''
''SL = 1
''Do
''Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & RR("ACNO") )
''SL = SL + 1
''RR.MoveNext
''Loop Until RR.EOF
''
'
'
'
'CMD.CommandText = "select * from REPACDET  ORDER BY SL1 "
'Else
'
'Set RR4 = RCC.OpenResultset("DELETE FROM REPACDET WHERE NOINS<" & Val(CBOFROM.Text) & " AND NOINS>" & Val(CBOTO.Text) )
'
'
'Set RR = RCC.OpenResultset("SELECT * FROM REPACDET WHERE noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & "  ORDER BY noins,ACNO ")
'SL = 1
'Do
'Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & RR("ACNO") )
'SL = SL + 1
'RR.MoveNext
'Loop Until RR.EOF
'CMD.CommandText = "select * from REPACDET WHERE STS='T' and noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & " ORDER BY sl1, NOINS,ACNO "
'CMD.CommandType = adCmdText
'Set REPACDET.DataSource = CMD.Execute
'REPACDET.Show
'End If
CMD.CommandText = "select * from REPACDET  ORDER BY SL1 "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
REPACDET.Sections(2).Controls("lbltyp").Caption = "MSG REP"
REPACDET.Sections(2).Controls("lblrou").Caption = TXTROU.Text
REPACDET.Sections(2).Controls("lblwis").Caption = TXTWIS.Text
REPACDET.Show
PB.Value = 0

Exit Sub
err:
If err.Number = 380 Then
PB.Value = 0
Exit Sub
ElseIf err.Number = 40009 Then
MsgBox "List not found !!"
Exit Sub
Else
MsgBox err.Description
Exit Sub
End If

End Sub

Private Sub cmdok_Click()
On Error GoTo err
Dim DEL As rdoResultset
Dim BALA As rdoResultset
Dim BAL As rdoResultset
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim INF As rdoResultset
Dim P, r, b As Currency
Dim DT As rdoResultset
Dim AREA As rdoResultset
Dim INS As rdoResultset
Dim INS1 As rdoResultset
Dim INF1 As rdoResultset
Dim ac, TP, A, DAT, RA, AR, SL, root, ARE, MAK, REG, FAT, PH, CO, PE, SSB, DATT, AMT, NTD, CNDY
Dim ROO As rdoResultset
Dim INST As rdoResultset
Dim CON As rdoResultset
Dim PEN As rdoResultset
'On Error Resume Next
Set DEL = RCC.OpenResultset("delete from repacdet")
'Set DEL = RCC.OpenResultset("delete from tempmi1 ")
TXTACNO.Enabled = True
SL = 1
Dim DATTT As Date
DATTT = Format(Now, "dd-MMM-YY")
'DATTT = Format(Now - 31, "DD-MMM-YY")

If CBOTYPE.Text = "ALL" Then
'TXTACNO.Enabled = False

    If TXTROU.Text = "ALL" Then
        If TXTWIS.Text = "ACNO" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 ORDER BY TYPE,ACNO,HROOT,HAREA")
        ElseIf TXTWIS.Text = "ROUTE" Then
            If txtarea = "ALL" Then
            Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 ORDER BY TYPE,HROOT,HAREA,ACNO")
            Else
            Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE HAREA='" & txtarea & "' AND BAL>0 ORDER BY TYPE,HROOT,HAREA,ACNO")
            End If
        ElseIf TXTWIS.Text = "AREA" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 ORDER BY TYPE,HAREA,ACNO")
        Else
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 ORDER BY TYPE,ACNO,HROOT,HAREA")
        End If
    Else
        If TXTWIS.Text = "ACNO" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        ElseIf TXTWIS.Text = "ROUTE" Then
            If txtarea = "ALL" Then
            Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' ORDER BY TYPE,HROOT,HAREA,ACNO")
            Else
            Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE HAREA='" & txtarea & "' AND BAL>0 AND HROOT='" & TXTROU.Text & "' ORDER BY TYPE,HROOT,HAREA,ACNO")
            End If
        ElseIf TXTWIS.Text = "AREA" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' ORDER BY TYPE,HAREA,ACNO")
        Else
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        End If
    End If
Else
    If TXTROU.Text = "ALL" Then
        If TXTWIS.Text = "ACNO" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        ElseIf TXTWIS.Text = "ROUTE" Then
            If txtarea = "ALL" Then
            Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,HROOT,HAREA,ACNO")
            Else
            Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE HAREA='" & txtarea & "' AND BAL>0 AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,HROOT,HAREA,ACNO")
        End If
        ElseIf TXTWIS.Text = "AREA" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,HAREA,ACNO")
        Else
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        End If
    Else
        If TXTWIS.Text = "ACNO" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        ElseIf TXTWIS.Text = "ROUTE" Then
            If txtarea = "ALL" Then
            Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,HROOT,HAREA,ACNO")
            Else
            Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE HAREA='" & txtarea & "' AND BAL>0 AND HROOT='" & TXTROU.Text & "' AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,HROOT,HAREA,ACNO")
            End If
        ElseIf TXTWIS.Text = "AREA" Then
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,HAREA,ACNO")
        Else
        Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 AND HROOT='" & TXTROU.Text & "' AND TYPE='" & CBOTYPE.Text & "' ORDER BY TYPE,ACNO,HROOT,HAREA")
        End If
    End If
End If



PB.Value = PB.Value + 0.01
'Set RR = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM NEWENTRY WHERE BAL>0 AND DAT<='" & DATTT & "' AND HROOT='" & ROO("HROOT") & "' AND HAREA='" & ROO("HAREA") & "'")
Do
'ac = RR("ACNO")
'TP = RR("TYPE")

Set pay = RCC.OpenResultset("SELECT NVL(SUM(amt),0) AS PAY1 FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "'  AND DUEDT<'" & DATTT & "' AND STS='T'")
Set BALA = RCC.OpenResultset("SELECT NVL(SUM(OLDBAL),0) AS OLDBAL FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND BALSTS='T'")

'P = pay!PAY1
'P = pay!PAY1 + BALA!OLDBAL

Set rec = RCC.OpenResultset("SELECT NVL(SUM(amt),0) AS REC1 FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND STS='T'")
Set BAL = RCC.OpenResultset("SELECT NVL(SUM(OLDBAL),0) AS OLDBALR FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND BALSTS='T'")

'b = rec!rec1
'b = rec!rec1 + BAL!OLDBALR

'If RR!TYPe = "MF" Then
Set DT = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND RECEIPT>0 AND ACHEAD='" & Trim(rr!Type) + " LOAN A/C" & "'")
DAT = Format(DT("DAT"), "DD-MMM-YY")
'ElseIf RR!TYPe = "WF" Then
'Set DT = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & RR!acno & " AND TYPE='" & RR!TYPe & "' AND RECEIPT>0 AND ACHEAD='WF LOAN A/C'")
'dat = Format(DT("DAT"), "DD-MMM-YY")
'ElseIf RR!TYPe = "DF" Then
'Set DT = RCC.OpenResultset("SELECT MAX(DAT) AS DAT FROM DAYBOOK WHERE ACNO=" & RR!acno & " AND TYPE='" & RR!TYPe & "' AND RECEIPT>0 AND ACHEAD='DF LOAN A/C'")
'dat = Format(DT("DAT"), "DD-MMM-YY")
'End If
'Dim WIT
'Dim MODEL
Set INF = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "'")
'WIT = INF("gname")
'RA = INF("MONCOL")
'AR = INF("HNAME")
'MAK = INF("MAKE")
'FAT = INF("HSO")
'REG = INF("REG")
'PH = INF("HPH")
'MODEL = INF("GPH")
Set CON = RCC.OpenResultset("SELECT nvl(MIN(AMT),0) AS AMT FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND SLNO=1")
'AMT = CON("AMT")
CO = 0
If Val(pay!PAY1 + BALA!OLDBAL) > 0 Then CO = Val(pay!PAY1 + BALA!OLDBAL) / CON!AMT
Set CON1 = RCC.OpenResultset("SELECT DUEDT FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' AND SLNO=(SELECT MAX(SLNO) FROM INTEREST WHERE ACNO=" & rr!ACNO & " AND TYPE='" & rr!Type & "' )")
LSTDUEDT = Format(CON1!DUEDT, "DD-MMM-YY")
CLSSTS = ""
If LSTDUEDT <= DATTT Then CLSSTS = LSTDUEDT

Dim NT As rdoResultset
'Dim NTD As Date
Set NT = RCC.OpenResultset("select min(DUEDT) as duedt from interest where acno=" & rr!ACNO & " and type='" & rr!Type & "' and sts='T'")
NTD = ""
If NT("DUEDT") <> "" Then NTD = NT("DUEDT")
If CBOFROM.Text = "All" Or CBOTO.Text = "All" Then
'Set INS1 = RCC.OpenResultset("INSERT INTO REPACDET(sl1,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS) VALUES (" & SL & "," & Round(CO) & "," & RR!ACNO & ",'" & RR!Type & "','" & INF!HNAME & "'," & rec!rec1 + BAL!OLDBALR & ",'" & Format(dat, "dd-mmm-yy") & "'," & CON!AMT & ",'T')")
Set INS1 = RCC.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,sl1,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS,wit) VALUES ('" & INF!GPH & "'," & pay!PAY1 + BALA!OLDBAL & ",'" & rr("HROOT") & "','" & rr("HAREA") & "'," & SL & ",'" & INF!HSO & "','" & INF!HPH & "','" & CLSSTS & "','" & INF!REG & "'," & Round(CO) & "," & rr!ACNO & ",'" & rr!Type & "','" & INF!HNAME & "'," & rec!rec1 + BAL!OLDBALR & ",'" & Format(DAT, "dd-mmm-yy") & "'," & CON!AMT & ",'T','" & INF!gname & "')")
SL = SL + 1
Else
    If Val(Round(CO)) >= Val(CBOFROM.Text) And Val(Round(CO)) <= Val(CBOTO.Text) Then
        Set INS1 = RCC.OpenResultset("INSERT INTO REPACDET(model,PEND,ROOT,AREA,sl1,FAT,PH,MAKE,REG,NOINS,ACNO,TYPE,NAME,BAL,LASTDUE,MINS,STS,wit) VALUES ('" & INF!GPH & "'," & pay!PAY1 + BALA!OLDBAL & ",'" & rr("HROOT") & "','" & rr("HAREA") & "'," & SL & ",'" & INF!HSO & "','" & INF!HPH & "','" & CLSSTS & "','" & INF!REG & "'," & Round(CO) & "," & rr!ACNO & ",'" & rr!Type & "','" & INF!HNAME & "'," & rec!rec1 + BAL!OLDBALR & ",'" & Format(DAT, "dd-mmm-yy") & "'," & CON!AMT & ",'T','" & INF!gname & "')")
        CO = 0
        SL = SL + 1
    End If
End If
rr.MoveNext

Loop Until rr.EOF



Dim DTO As rdoResultset, DTONEW As rdoResultset
'Dim duetodet2 As rdoResultset
Dim duet
Dim ABCD As rdoResultset
Dim EFD As rdoResultset
'Dim REP1 As rdoResultset
'Dim LASTDATE
'Dim SL1
'SL1 = 1
Set ABCD = RCC.OpenResultset("select * from REPACDET where sts='T' ORDER BY sl1 ")
Do
Set DTO = RCC.OpenResultset("select NVL(sum(PAY-rec),0) as BAL from duet where acno=" & ABCD("acno") & " and type='" & ABCD("type") & "'")
Set DTONEW = RCC.OpenResultset("select NVL(sum(ACTAMT),0) as BAL from dueTOREC where CSTS='C' AND acno=" & ABCD("acno") & " and DUEtyp='" & ABCD("type") & "'")
'Set duetodet2 = RCC.OpenResultset("select NVL(sum(pay),0) as pay  from duet where acno=" & ABCD("acno") & " and type='" & ABCD("type") & "'")
'Set bal = RCC.OpenResultset("select sum(BAL) as BAL  from duet where acno=" & TXTACNO.Text & " and type='" & TXTTYPE.Text & "'")
'DUET = DTO!BAL
'LASTDATE = Format(ABCD("lastdue"), "dd-mmm-yy")
'Set REP1 = RCC.OpenResultset("SELECT NVL(MAX(REPAMT),0) AS REPAMT1 FROM INTEREST WHERE acno=" & ABCD("acno") & " and type='" & ABCD("type") & "' AND REPDT>='" & LASTDATE & "'")
'If REP1("REPAMT") > 0 Then
'LASTPAID = REP1("REPAMT1")
'Else
'LASTPAID = 0
'End If

'Set RR0 = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE acno=" & ABCD("acno") & " and type='" & ABCD("type") & "' AND ACHEAD='" & Trim(ABCD("type")) + " LOAN A/C" & "' AND RECEIPT>0 order by dat desc")
'CNDY = 0
'If RR0.EOF = False Then
'CNDY = Val(DateDiff("D", RR0!DAT, DATTT))
'If Val(CNDY) < 0 Then CNDY = 0
'End If


Dim RRB As rdoResultset
Dim RRB1 As rdoResultset
Dim RRB2 As rdoResultset
Dim RRB3 As rdoResultset
Dim RRB4 As rdoResultset
Dim OLDB As rdoResultset
Dim i, J, k, l, dtB, PBB, RB, per, M, LF
LF = 0
Dim up1 As rdoResultset

Dim STR As String
Set RRB2 = RCC.OpenResultset("select MAX(ACNO) AS AC1 from interest where acno=" & ABCD("acno") & " and sts='T' and duedt<='" & DATTT & "' AND TYPE='" & ABCD("type") & "'")
Set RRB = RCC.OpenResultset("select * from interest where acno=" & ABCD("acno") & " and sts='T' and duedt<='" & DATTT & "' AND TYPE='" & ABCD("type") & "' order by slno", rdOpenDynamic)
If IsNull(RRB2!AC1) = True Then
Else
RRB.MoveFirst
Do
dtB = 0
PBB = 0
RB = 0
per = 0
i = 0
J = 0
k = 0
l = 0
M = 0

dtB = DateDiff("d", RRB("duedt"), DATTT)
    If dtB < 0 Then
    dtB = 0
    End If

PBB = Val(RRB("amt"))
RB = Val(INF!LATE)
per = RB / 100
i = PBB * per
J = i / 30
k = J * dtB
l = Round(k)


M = RRB("slno")
Dim TOT, rep, BA
TOT = RRB("amt")
rep = RRB("repamt")
BA = TOT - rep


Set RRB1 = RCC.OpenResultset("update interest set bal=" & BA & "+" & l & ",days=" & dtB & ", latefine=" & l & ",oldint=" & l & ",oldtot=" & l & " where acno=" & Val(ABCD("acno")) & " and slno=" & M & " AND TYPE='" & ABCD("type") & "'")

RRB.MoveNext
Loop Until RRB.EOF
Set RRB3 = RCC.OpenResultset("select sum(oldtot) as S from interest where acno=" & Val(ABCD("acno")) & " and duedt<= '" & DATTT & "' AND TYPE='" & ABCD("type") & "'")

LF = RRB3("s")
End If

Set EFD = RCC.OpenResultset("UPDATE REPACDET SET LASTPAID=" & LF & ",dueto=" & Round(DTO!BAL + DTONEW!BAL) & ",SL1=" & ABCD!SL1 & " WHERE  ACNO=" & ABCD("ACNO") & " AND TYPE='" & ABCD("TYPE") & "' ")
'SL1 = SL1 + 1
ABCD.MoveNext
'DUET = 0
'LASTPAID = 0
Loop Until ABCD.EOF



Set CMD = New Command
CMD.ActiveConnection = de.cn

If TXTWIS.Text = "DUE" Or TXTWIS.Text = "AMOUNT" Then
'Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=0 ")
    If TXTWIS.Text = "DUE" Then
    Set rr = RCC.OpenResultset("SELECT * FROM REPACDET ORDER BY TYPE,NOINS DESC,ROOT,AREA,ACNO")
    ElseIf TXTWIS.Text = "AMOUNT" Then
    Set rr = RCC.OpenResultset("SELECT * FROM REPACDET ORDER BY TYPE,PEND DESC,NOINS DESC,ROOT,AREA,ACNO")
    End If

SL = 1
Do
Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & rr("ACNO") & " AND TYPE='" & rr!Type & "'")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF

End If

'If CBOFROM.Text = "All" Or CBOTO.Text = "All" Then
'
'''Set rr2 = RCC.OpenResultset("DELETE FROM REPACDET WHERE NOINS=0")
''Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=0 ")
''
''Set RR = RCC.OpenResultset("SELECT * FROM REPACDET ORDER BY ACNO")
''
''SL = 1
''Do
''Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & RR("ACNO") )
''SL = SL + 1
''RR.MoveNext
''Loop Until RR.EOF
''
'
'
'
'CMD.CommandText = "select * from REPACDET  ORDER BY SL1 "
'Else
'
'Set RR2 = RCC.OpenResultset("DELETE FROM REPACDET WHERE NOINS<" & Val(CBOFROM.Text) & " AND NOINS>" & Val(CBOTO.Text) )
'
'
'Set RR = RCC.OpenResultset("SELECT * FROM REPACDET WHERE noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & "  ORDER BY noins,ACNO ")
'SL = 1
'Do
'Set RR1 = RCC.OpenResultset("UPDATE REPACDET SET SL1=" & SL & " WHERE ACNO=" & RR("ACNO") )
'SL = SL + 1
'RR.MoveNext
'Loop Until RR.EOF
'CMD.CommandText = "select * from REPACDET WHERE STS='T' and noins>=" & Val(CBOFROM.Text) & " and noins<=" & Val(CBOTO.Text) & " ORDER BY sl1, NOINS,ACNO "
'CMD.CommandType = adCmdText
'Set REPACDET.DataSource = CMD.Execute
'REPACDET.Show
'End If
CMD.CommandText = "select * from REPACDET  ORDER BY SL1 "
CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
REPACDET.Sections(2).Controls("lbltyp").Caption = CBOTYPE
REPACDET.Sections(2).Controls("lblrou").Caption = TXTROU & " " & IIf(txtarea <> "ALL", txtarea, "")
REPACDET.Sections(2).Controls("lblwis").Caption = TXTWIS
REPACDET.Show
PB.Value = 0

Exit Sub
err:
If err.Number = 380 Then
PB.Value = 0
Exit Sub
ElseIf err.Number = 40009 Then
MsgBox "List not found !!"
Exit Sub
Else
MsgBox err.Description
Exit Sub
End If

End Sub

Private Sub Command1_Click()

End Sub

Private Sub CMDVI_Click()
On Error Resume Next
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from REPACDET1 ORDER BY SLNO "

'CMD.CommandText = "select * from REPACDET WHERE ACNO IN (SELECT ACNO FROM TEMPMI1) ORDER BY SL1 "

CMD.CommandType = adCmdText
Set REPACDET.DataSource = CMD.Execute
REPACDET.Sections(2).Controls("lbltyp").Caption = "ALL"
REPACDET.Sections(2).Controls("lblrou").Caption = TXTROU.Text
REPACDET.Sections(2).Controls("lblwis").Caption = TXTWIS.Text
REPACDET.Show
End Sub

Private Sub Form_Load()
'On Error GoTo err
'Set RC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=SAI_BABA")

'de.cn.open "dsn=uktha;driver=addrivernoprompt,rsn=daybook;", "raj", "sai_baba"
On Local Error Resume Next

Dim RR1 As rdoResultset, DEL As rdoResultset
Set DEL = RCC.OpenResultset("delete from REPACDET1")
Dim PEN As rdoResultset
TXTROU.CLEAR
TXTROU.AddItem "ALL"
Set RR1 = RCC.OpenResultset("select distinct HROOT from NEWENTRY order by hROOT")
Do
TXTROU.AddItem RR1!HROOT
RR1.MoveNext
Loop Until RR1.EOF
TXTROU.Text = "ALL"
Call CBOTYPELostFocus
CBOTYPE.Text = "ALL"
TXTWIS.Text = "ACNO"
CBOFROM.Text = "All"
CBOTO.Text = "All"
'TXTAREA = "ALL"
Exit Sub

err:
If err.Number = 3705 Then
'de.cn.close

End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
'On Error Resume Next


'de.cn.close

End Sub

Private Sub txtacno_GotFocus()
On Error Resume Next
Dim RR1 As rdoResultset
TXTACNO.CLEAR
'If CBOTYPE.Text <> "ALL" Then
Set RR1 = RCC.OpenResultset("select distinct ACNO from REPACDET where type='" & TXTTYPE.Text & "' order by ACNO")
Do
TXTACNO.AddItem RR1!ACNO
RR1.MoveNext
Loop Until RR1.EOF
'TXTACNO.Enabled = True
'End If

End Sub

Private Sub TXTROU_LostFocus()
TXTWIS_LostFocus
End Sub

Private Sub TXTWIS_LostFocus()
On Local Error Resume Next
Dim rr As rdoResultset
If TXTWIS = "ROUTE" Then
    txtarea.CLEAR
    If TXTROU = "ALL" Then
    Set rr = RCC.OpenResultset("select distinct HAREA from NEWENTRY  order by HAREA")
    Else
    Set rr = RCC.OpenResultset("select distinct HAREA from NEWENTRY where HROOT='" & TXTROU & "' order by HAREA")
    End If
    txtarea.AddItem "ALL"
    Do
    txtarea.AddItem rr!HAREA
    rr.MoveNext
    Loop Until rr.EOF

    txtarea = "ALL"
End If

End Sub

