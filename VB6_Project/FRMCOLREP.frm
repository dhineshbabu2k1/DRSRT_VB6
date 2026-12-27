VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMCOLREP 
   BackColor       =   &H00C0FFC0&
   Caption         =   "COLLECTION STAFF REPORT"
   ClientHeight    =   3300
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5490
   LinkTopic       =   "Form1"
   ScaleHeight     =   3300
   ScaleWidth      =   5490
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox TXTWIS 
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
      ItemData        =   "FRMCOLREP.frx":0000
      Left            =   1920
      List            =   "FRMCOLREP.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2040
      Width           =   2295
   End
   Begin VB.ComboBox TXTCOL 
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
      ItemData        =   "FRMCOLREP.frx":001A
      Left            =   1920
      List            =   "FRMCOLREP.frx":001C
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   2295
   End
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
      TabIndex        =   5
      Top             =   2640
      Width           =   1035
   End
   Begin VB.ComboBox TXTTYP 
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
      ItemData        =   "FRMCOLREP.frx":001E
      Left            =   360
      List            =   "FRMCOLREP.frx":002E
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2640
      Visible         =   0   'False
      Width           =   855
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
      TabIndex        =   4
      Top             =   2640
      Width           =   975
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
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
      Format          =   103219201
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   1920
      TabIndex        =   2
      Top             =   1440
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
      Format          =   103219201
      CurrentDate     =   41048
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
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
      Left            =   840
      TabIndex        =   10
      Top             =   2040
      Width           =   885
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
      TabIndex        =   9
      Top             =   1440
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
      TabIndex        =   8
      Top             =   840
      Width           =   930
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Name :"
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
      Left            =   840
      TabIndex        =   7
      Top             =   240
      Width           =   1020
   End
End
Attribute VB_Name = "FRMCOLREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdok_Click()
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim DEL As rdoResultset
Me.MousePointer = 11
Dim SL
If TXTWIS.Text = "DATE" Then
Set DEL = RCC.OpenResultset("DELETE FROM repreceipts")

    If TXTCOL.Text = "ALL" Then
        Set rr = RCC.OpenResultset("SELECT DISTINCT DAT FROM DAYBOOK WHERE  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND (ACHEAD='DF LOAN A/C' OR ACHEAD='MF LOAN A/C' OR ACHEAD='WF LOAN A/C' OR ACHEAD='MI LOAN A/C') AND RECEIPT >0 ORDER BY DAT")
    Else
        Set rr = RCC.OpenResultset("SELECT DISTINCT DAT FROM DAYBOOK WHERE  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND (ACHEAD='DF LOAN A/C' OR ACHEAD='MF LOAN A/C' OR ACHEAD='WF LOAN A/C' OR ACHEAD='MI LOAN A/C') AND RECEIPT >0  AND SUBSTR(sts,-3)='" & TXTCOL.Text & "' ORDER BY DAT")
    End If
Do
If TXTCOL.Text = "ALL" Then
Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC FROM DAYBOOK WHERE ACHEAD='DF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
Set RR2 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC FROM DAYBOOK WHERE ACHEAD='MF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
Set RR3 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC FROM DAYBOOK WHERE ACHEAD='WF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
Set RR4 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
Else
Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC FROM DAYBOOK WHERE ACHEAD='DF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "' AND SUBSTR(sts,-3)='" & TXTCOL.Text & "' ")
Set RR2 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC FROM DAYBOOK WHERE ACHEAD='MF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "' AND SUBSTR(sts,-3)='" & TXTCOL.Text & "' ")
Set RR3 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC FROM DAYBOOK WHERE ACHEAD='WF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "' AND SUBSTR(sts,-3)='" & TXTCOL.Text & "' ")
Set RR4 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "' AND SUBSTR(sts,-3)='" & TXTCOL.Text & "' ")
End If

Set DEL = RCC.OpenResultset("INSERT INTO REPRECEIPTS VALUES('" & Format(rr("DAT"), "DD-MMM-YY") & "',0," & Val(RR1!rec) & ",0," & Val(RR2!rec) & ",0," & Val(RR3!rec) & ",0," & Val(RR4!rec) & ",0," & Val(RR1!rec) + Val(RR2!rec) + Val(RR3!rec) + Val(RR4!rec) & ",0,0,0,0,0,0,0,0,0)")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF
CMD.CommandText = "select * from repreceipts order by dat"
CMD.CommandType = adCmdText
Set REPCOLALL.DataSource = CMD.Execute
REPCOLALL.Sections(2).Controls("LBLUSR").Caption = TXTCOL.Text
REPCOLALL.Sections(2).Controls(5).Caption = TXTTODT.Value
REPCOLALL.Sections(2).Controls(3).Caption = TXTFROMDT.Value
REPCOLALL.Show


Else

Dim STR As String
If TXTCOL.Text = "ALL" Then
STR = "SELECT * FROM DAYBOOK  WHERE DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND (ACHEAD='DF LOAN A/C' OR ACHEAD='MF LOAN A/C' OR ACHEAD='WF LOAN A/C' OR ACHEAD='MI LOAN A/C') AND RECEIPT >0 ORDER BY DAT,TYPE,ACNO"
Else
STR = "SELECT * FROM DAYBOOK  WHERE DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND (ACHEAD='DF LOAN A/C' OR ACHEAD='MF LOAN A/C' OR ACHEAD='WF LOAN A/C' OR ACHEAD='MI LOAN A/C') AND RECEIPT >0 AND SUBSTR(sts,-3)='" & TXTCOL.Text & "' ORDER BY DAT,TYPE,ACNO"
End If
'Set CMD = New Command
'CMD.ActiveConnection = de.cn

CMD.CommandText = STR
CMD.CommandType = adCmdText
Set REPMI2.DataSource = CMD.Execute
'REPMI.Sections(2).Controls("TODT").Caption = TXTTODT.VALUE
'REPMI.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.VALUE
REPMI2.Sections(2).Controls("ACTYPE").Caption = Trim(TXTCOL.Text) + " - " + Trim(TXTFROMDT.Value) + " To " + Trim(TXTTODT.Value)
REPMI2.Show


End If



Me.MousePointer = 1


End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub Form_Load()
On Error Resume Next
MDL.rdoconn

Dim RR1 As rdoResultset
TXTCOL.AddItem "ALL"
Set RR1 = RCC.OpenResultset("select distinct SUBSTR(sts,-3) AS STS from daybook WHERE SUBSTR(sts,-2)<>'AM' AND SUBSTR(sts,-2)<>'PM' order by sts")
Do
'If Trim(Right(RR1!sts, 2)) = "PM" Then
'ElseIf Trim(Right(RR1!sts, 2)) = "AM" Then
'Else
TXTCOL.AddItem RR1!STS
'End If
RR1.MoveNext
Loop Until RR1.EOF
TXTCOL.Text = "ALL"
TXTTYP.Text = "ALL"
TXTWIS.Text = "DATE"
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub


