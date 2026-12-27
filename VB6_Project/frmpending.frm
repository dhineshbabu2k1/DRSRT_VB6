VERSION 5.00
Begin VB.Form frmpending 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "SAI GROUP"
   ClientHeight    =   2970
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4785
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2970
   ScaleWidth      =   4785
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      TabIndex        =   4
      Top             =   2040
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
      Left            =   960
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2040
      Width           =   975
   End
   Begin VB.TextBox TXTFROMDT 
      BackColor       =   &H00E0E0E0&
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
      TabIndex        =   1
      Text            =   " "
      Top             =   720
      Width           =   2295
   End
   Begin VB.ComboBox CBOTYPE 
      BackColor       =   &H00E0E0E0&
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
      ItemData        =   "frmpending.frx":0000
      Left            =   1560
      List            =   "frmpending.frx":0025
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   3015
   End
   Begin VB.TextBox TXTTODT 
      BackColor       =   &H00E0E0E0&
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
      TabIndex        =   2
      Text            =   " "
      Top             =   1320
      Width           =   2295
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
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
      Left            =   240
      TabIndex        =   8
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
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
      Left            =   480
      TabIndex        =   7
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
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
      Left            =   720
      TabIndex        =   6
      Top             =   240
      Width           =   675
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "dd-mmm-yy format"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   1920
      TabIndex        =   5
      Top             =   1800
      Width           =   1515
   End
End
Attribute VB_Name = "frmpending"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection
Dim CMD As Command

Private Sub cmdok_Click()
Dim DEL As rdoResultset
Set CMD = New Command

CMD.ActiveConnection = de.cn
If CBOTYPE.Text = "DF LOAN A/C" Then
Set DEL = RCC.OpenResultset("DELETE FROM SEPERATE")
Call DF
CMD.CommandText = "SELECT * FROM SEPERATE ORDER BY SLNO"
CMD.CommandType = adCmdText

Set REPPENDING.DataSource = CMD.Execute
REPPENDING.Sections(2).Controls(13).Caption = TXTTODT.Text
REPPENDING.Sections(2).Controls(10).Caption = TXTFROMDT.Text
REPPENDING.Sections(2).Controls(11).Caption = CBOTYPE.Text
REPPENDING.Show
End If

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
de.cn.Open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook;", "RT", "KAT"
TXTFROMDT.Text = "01-" + Right(Format(Now, "DD-MMM-YY"), 6)
End Sub
Private Sub txtfromdt_LostFocus()
On Error Resume Next
Dim DD As Date
DD = TXTFROMDT.Text
TXTTODT.Text = Format(DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Text), Month(TXTFROMDT.Text), 1)) - 1, "DD-MMM-YY")

End Sub


Private Sub DF()
Dim rr As rdoResultset
Dim pay As rdoResultset
Dim rec As rdoResultset
Dim BAL, b As Currency
Dim INS As rdoResultset
Dim SL
Dim DET As rdoResultset
Dim PP As rdoResultset
Dim MD

Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO FROM DAYBOOK WHERE ACHEAD='DF LOAN A/C' AND STS='T' AND DAT<'" & TXTFROMDT.Text & "'")
'RR.MoveFirst
SL = 1
Do
Set pay = RCC.OpenResultset("SELECT NVL(sum(PAYMENT),0) as P FROM DAYBOOK WHERE ACNO=" & rr("ACNO") & " AND ACHEAD='DF LOAN A/C'")
Set rec = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as R FROM DAYBOOK WHERE ACNO=" & rr("ACNO") & " AND ACHEAD='DF LOAN A/C'")
b = pay("P") - rec("R")
If b > 0 Then
BAL = b
End If
Set DET = RCC.OpenResultset("SELECT * FROM DAYBOOK WHERE ACNO=" & rr("ACNO") & " AND ACHEAD='DF LOAN A/C' ORDER BY DAT", rdOpenDynamic)
DET.MoveLast
MD = Format(DET("DAT"), "DD-MMM-YY")
Set INS = RCC.OpenResultset("INSERT INTO SEPERATE VALUES (" & SL & ", " & DET("LNO") & " ," & DET("BILLNO") & "," & DET("ACNO") & ",'" & DET("TYPE") & "','" & DET("NAME") & "',''," & BAL & ",0,0," & BAL & ",'" & MD & "')")
SL = SL + 1
b = 0
BAL = 0
rr.MoveNext
Loop Until rr.EOF


End Sub

