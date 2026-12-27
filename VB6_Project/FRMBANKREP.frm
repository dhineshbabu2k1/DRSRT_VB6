VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMBANKREP 
   BackColor       =   &H8000000A&
   Caption         =   "BANK REPORT"
   ClientHeight    =   4425
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6765
   LinkTopic       =   "Form1"
   ScaleHeight     =   4425
   ScaleWidth      =   6765
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command42 
      Caption         =   "Command42"
      Height          =   615
      Left            =   4920
      TabIndex        =   9
      Top             =   2400
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton CMDOK 
      Caption         =   "OK"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1200
      TabIndex        =   3
      Top             =   3600
      Width           =   1335
   End
   Begin VB.CommandButton CMDEXIT 
      Caption         =   "EXIT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3120
      TabIndex        =   4
      Top             =   3600
      Width           =   1335
   End
   Begin VB.ComboBox TXTEXTYPE 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      ItemData        =   "FRMBANKREP.frx":0000
      Left            =   2880
      List            =   "FRMBANKREP.frx":0002
      TabIndex        =   0
      Top             =   720
      Width           =   3615
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   2880
      TabIndex        =   1
      Top             =   1560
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
      Format          =   167378945
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   2880
      TabIndex        =   2
      Top             =   2520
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
      Format          =   167378945
      CurrentDate     =   41048
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "BANK REPORT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1680
      TabIndex        =   8
      Top             =   0
      Width           =   3735
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "BANK NAME  :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   7
      Top             =   720
      Width           =   1815
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "FROM DATE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   6
      Top             =   1680
      Width           =   1935
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "TO DATE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   5
      Top             =   2640
      Width           =   1695
   End
End
Attribute VB_Name = "FRMBANKREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Local Error Resume Next
Dim SL, BAL, DL As rdoResultset, RR As rdoResultset, R1 As rdoResultset
SL = 1
BAL = 0
Set DL = RCC.OpenResultset("delete from REPDAYBOOK")
If TXTEXTYPE.Text = "All" Then
Set RR = RCC.OpenResultset("SELECT * FROM IOBSB WHERE dat>='" & TXTFROMDT.Value & "' AND dat<='" & TXTTODT.Value & "'  ORDER BY dat,slno")
Set R1 = RCC.OpenResultset("SELECT NVL(SUM(dep-wd),0) AS bal from iobsb where dat<'" & TXTFROMDT.Value & "' ")
Else
Set RR = RCC.OpenResultset("SELECT * FROM IOBSB WHERE bankname='" & TXTEXTYPE.Text & "' AND dat>='" & TXTFROMDT.Value & "' AND dat<='" & TXTTODT.Value & "' order by dat,slno")
Set R1 = RCC.OpenResultset("SELECT NVL(SUM(dep-wd),0) AS bal from iobsb where dat<'" & TXTFROMDT.Value & "' and bankname='" & TXTEXTYPE.Text & "'")
End If

'Set R1 = RCC.OpenResultset("SELECT NVL(SUM(dep-wd),0) AS bal from iobsb where dat<'" & TXTFROMDT.Value & "' and bankname='" & TXTEXTYPE.Text & "'")
If R1!BAL <> 0 Then
BAL = R1!BAL
Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,name,TOT) VALUES(" & SL & ",'Opening Balance'," & BAL & ")")
SL = SL + 1
End If

If RR.EOF = False Then
    Do
    
    BAL = BAL + (RR!dep - RR!wd)
    Set DL = RCC.OpenResultset("INSERT INTO REPDAYBOOK (SLNO,dat,name,par,rec,pay,TOT) VALUES(" & SL & ",'" & RR!DAT & "','" & RR!chno & "','" & RR!par & "'," & RR!dep & "," & RR!wd & "," & BAL & ")")
    
    SL = SL + 1
    RR.MoveNext
    Loop Until RR.EOF
End If


CMD.CommandText = "SELECT * FROM repdaybook order by slno "
'CMD.ActiveConnection = DE.CN
Set repbank.DataSource = CMD.Execute
repbank.Sections(2).Controls("bank").Caption = TXTEXTYPE.Text
repbank.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
repbank.Sections(2).Controls("TODT").Caption = TXTTODT.Value

repbank.Show
Exit Sub
If TXTEXTYPE.Text = "All" Then
CMD.CommandText = "SELECT * FROM IOBSB WHERE dat>='" & TXTFROMDT.Value & "' AND dat<='" & TXTTODT.Value & "'  ORDER BY dat,slno"
Else
CMD.CommandText = "SELECT * FROM IOBSB WHERE bankname='" & TXTEXTYPE.Text & "' AND dat>='" & TXTFROMDT.Value & "' AND dat<='" & TXTTODT.Value & "' order by dat,slno "
End If
'CMD.ActiveConnection = DE.CN
Set repbank.DataSource = CMD.Execute
repbank.Sections(2).Controls("bank").Caption = TXTEXTYPE.Text
repbank.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
repbank.Sections(2).Controls("TODT").Caption = TXTTODT.Value

repbank.Show

End Sub

Private Sub Command42_Click()
Dim BAL
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Set RR = RCC.OpenResultset("SELECT * FROM iobsb where bankname='IOB' ORDER BY DAT,SLNO")
BAL = 0
Do
BAL = Val(BAL) + Val(RR!dep) - Val(RR!wd)
Set RR1 = RCC.OpenResultset("UPDATE IOBSB SET BAL=" & BAL & " WHERE banknamE='IOB' AND SLNO=" & RR!SLNO & " AND  DAT='" & RR!DAT & "' ")

RR.MoveNext
Loop Until RR.EOF

End Sub

Private Sub Form_Load()
On Error Resume Next
Call MDL.rdoconn
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("SELECT DISTINCT BOOKMARK FROM daybook where achead='BANK A/C' ORDER BY bookmark")
TXTEXTYPE.CLEAR
TXTEXTYPE.AddItem "All"
Do
TXTEXTYPE.AddItem RR("bookmark")
RR.MoveNext
Loop Until RR.EOF
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub




