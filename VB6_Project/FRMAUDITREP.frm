VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMAUDITREP 
   Caption         =   "AUDIT REPORT"
   ClientHeight    =   4275
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5490
   LinkTopic       =   "Form1"
   ScaleHeight     =   4275
   ScaleWidth      =   5490
   StartUpPosition =   3  'Windows Default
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
      ItemData        =   "FRMAUDITREP.frx":0000
      Left            =   2400
      List            =   "FRMAUDITREP.frx":0013
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1320
      Width           =   1815
   End
   Begin VB.ComboBox TXTTYP 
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
      ItemData        =   "FRMAUDITREP.frx":002C
      Left            =   2400
      List            =   "FRMAUDITREP.frx":003F
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   720
      Width           =   1815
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
      Left            =   2040
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3240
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
      Left            =   3360
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3240
      Width           =   1035
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   2400
      TabIndex        =   2
      Top             =   1920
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
      Format          =   58654721
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   2400
      TabIndex        =   3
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
      Format          =   58654721
      CurrentDate     =   41048
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Route :"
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
      Left            =   1440
      TabIndex        =   9
      Top             =   1320
      Width           =   750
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
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   1560
      TabIndex        =   8
      Top             =   720
      Width           =   675
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "To Date :"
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
      Left            =   1320
      TabIndex        =   7
      Top             =   2640
      Width           =   975
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "From Date :"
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
      Left            =   1080
      TabIndex        =   6
      Top             =   2040
      Width           =   1215
   End
End
Attribute VB_Name = "FRMAUDITREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim SL
Dim DEL As rdoResultset
Set DEL = RCC.OpenResultset("DELETE FROM AUDITREP")
Set DEL = RCC.OpenResultset("DELETE FROM repreceipts")
If TXTTYP.Text = "ALL" Then

'    If TXTTYP.Text = "ALL" Then
    Set rr = RCC.OpenResultset("SELECT DISTINCT DAT FROM DAYBOOK WHERE  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' ORDER BY DAT")
 '   Else
  '  Set RR = RCC.OpenResultset("SELECT DISTINCT DAT FROM DAYBOOK WHERE  DAT>='" & txtFROMDT.VALUE & "' AND DAT<='" & txtTODT.VALUE & "' ORDER BY DAT")
   ' End If
Do
Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC,NVL(SUM(PAYMENT),0) AS PAY FROM DAYBOOK WHERE ACHEAD='DF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
Set RR2 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC,NVL(SUM(PAYMENT),0) AS PAY FROM DAYBOOK WHERE ACHEAD='MF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
Set RR3 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC,NVL(SUM(PAYMENT),0) AS PAY FROM DAYBOOK WHERE ACHEAD='WF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
Set RR4 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC,NVL(SUM(PAYMENT),0) AS PAY FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
Set DEL = RCC.OpenResultset("INSERT INTO REPRECEIPTS VALUES('" & Format(rr("DAT"), "DD-MMM-YY") & "'," & Val(RR1!pay) & "," & Val(RR1!rec) & "," & Val(RR2!pay) & "," & Val(RR2!rec) & "," & Val(RR3!pay) & "," & Val(RR3!rec) & "," & Val(RR4!pay) & "," & Val(RR4!rec) & "," & Val(RR1!pay) + Val(RR2!pay) + Val(RR3!pay) + Val(RR4!pay) & "," & Val(RR1!rec) + Val(RR2!rec) + Val(RR3!rec) + Val(RR4!rec) & ",0,0,0,0,0,0,0,0,0)")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF

CMD.CommandText = "select * from repreceipts order by dat"
CMD.CommandType = adCmdText
Set REPMONSUM.DataSource = CMD.Execute
REPMONSUM.Sections(2).Controls(5).Caption = TXTTODT.Value
REPMONSUM.Sections(2).Controls(3).Caption = TXTFROMDT.Value
REPMONSUM.Show



Else
    If TXTROU.Text = "ALL" Then
    Set rr = RCC.OpenResultset("SELECT DISTINCT DAT FROM DAYBOOK WHERE ACHEAD='" & Trim(TXTTYP.Text) + " LOAN A/C" & "' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' ORDER BY DAT")
    Else
        If TXTTYP.Text = "MI" Then
        Set rr = RCC.OpenResultset("SELECT DISTINCT DAT FROM DAYBOOK WHERE ACHEAD='" & Trim(TXTTYP.Text) + " LOAN A/C" & "' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACNO IN (SELECT ACNO FROM MINEW WHERE ROOT='" & TXTROU.Text & "') ORDER BY DAT")
        Else
        Set rr = RCC.OpenResultset("SELECT DISTINCT DAT FROM DAYBOOK WHERE ACHEAD='" & Trim(TXTTYP.Text) + " LOAN A/C" & "' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' AND ACNO IN (SELECT ACNO FROM NEWENTRY WHERE TYPE='DF' AND HROOT='" & TXTROU.Text & "') ORDER BY DAT")
        End If
    End If
SL = 1

Do
Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC,NVL(SUM(PAYMENT),0) AS PAY FROM DAYBOOK WHERE ACHEAD='" & Trim(TXTTYP.Text) + " LOAN A/C" & "' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
Set DEL = RCC.OpenResultset("INSERT INTO AUDITREP VALUES(" & SL & ",'" & Format(rr("DAT"), "DD-MMM-YY") & "'," & Val(RR1("PAY")) & "," & Val(RR1("REC")) & ",0)")
SL = SL + 1
rr.MoveNext
Loop Until rr.EOF
CMD.CommandText = "SELECT * FROM AUDITREP ORDER BY SLNO"
Set REPAUDITREP.DataSource = CMD.Execute
 REPAUDITREP.Sections(2).Controls("LABEL2").Caption = Trim(TXTTYP.Text) & " " & Trim(TXTROU.Text) + " AUDIT REPORT"
 REPAUDITREP.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.Value
 REPAUDITREP.Sections(2).Controls("TODT").Caption = TXTTODT.Value
REPAUDITREP.Show
End If


End Sub


Private Sub Form_Load()
Call MDL.rdoconn
txtROUGotFocus
TXTTYP.Text = "ALL"
TXTROU.Text = "ALL"
TXTFROMDT.Value = DateAdd("M", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("M", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub
Private Sub txtROUGotFocus()
On Error Resume Next
Dim rr As rdoResultset
Call MDL.rdoconn
Set rr = RCC.OpenResultset("SELECT DISTINCT HROOT AS HROOT FROM NEWENTRY UNION SELECT DISTINCT ROOT AS HROOT FROM MINEW order by HROOT")
TXTROU.CLEAR
TXTROU.AddItem "ALL"
Do
TXTROU.AddItem rr("HROOT")
rr.MoveNext
Loop Until rr.EOF


End Sub



Private Sub TXTTYP_LostFocus()
TXTROU.Locked = False
If TXTTYP.Text = "ALL" Then
TXTROU.Text = "ALL"
TXTROU.Locked = True

End If
End Sub
