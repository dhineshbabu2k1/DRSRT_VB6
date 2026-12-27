VERSION 5.00
Begin VB.Form frmdaydel 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "RF"
   ClientHeight    =   2880
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4170
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2880
   ScaleWidth      =   4170
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TXTDATE 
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
      Locked          =   -1  'True
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   480
      Width           =   2415
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Exit"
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
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1440
      Width           =   1095
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Ok"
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
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1440
      Width           =   1095
   End
   Begin VB.Label l1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Please Wait ........."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   2280
      Width           =   3735
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Date :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   975
   End
End
Attribute VB_Name = "frmdaydel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection

Private Sub cmdexit_Click()
Unload Me

End Sub
Private Sub UNL()
L1.Visible = False
MsgBox txtdate.Text & " DAY RECORDS ARE DELETED !!"
Unload Me
End Sub

Private Sub cmdok_Click()
Debug.Print "Please Wait....."
Call DELE
Call UNL

End Sub
Private Sub DELE()
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim RR4 As rdoResultset
Dim RR5 As rdoResultset
Dim RR6 As rdoResultset
Dim RR7 As rdoResultset
Dim rr8 As rdoResultset
Dim rr9 As rdoResultset
Dim rr10 As rdoResultset
Dim rr11 As rdoResultset
Dim rr As rdoResultset
Dim RR12 As rdoResultset
Dim RR13 As rdoResultset
On Error Resume Next



Dim DT As Date
Dim DD
'TM.Enabled = True
Dim A As rdoResultset
Dim b As rdoResultset

Me.MousePointer = 11
Set RR1 = RCC.OpenResultset("DELETE FROM DAYBOOK WHERE DAT='" & txtdate.Text & "'")
Set RR2 = RCC.OpenResultset("DELETE FROM DUEB WHERE DAT='" & txtdate.Text & "'")
'Set rr3 = RCC.OpenResultset("DELETE FROM DUET WHERE DAT='" & txtdate.Text & "'")
Set RR4 = RCC.OpenResultset("DELETE FROM FINANCE WHERE DAT='" & txtdate.Text & "'")
Set RR5 = RCC.OpenResultset("DELETE FROM FINCASH WHERE DAT='" & txtdate.Text & "'")
Set RR5 = RCC.OpenResultset("DELETE FROM FINLOAN WHERE ACTDT='" & txtdate.Text & "'")

Set RR6 = RCC.OpenResultset("DELETE FROM FINMAIN WHERE REPDT='" & txtdate.Text & "'")
Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO FROM FINMAIN")
Do
Set RR7 = RCC.OpenResultset("SELECT MAX(ACTDT) AS ACTDT FROM FINMAIN WHERE ACNO=" & rr("ACNO"))
DT = RR7("ACTDT")
DD = Format(DT, "DD-MMM-YY")

Set rr8 = RCC.OpenResultset("UPDATE FINMAIN SET STS='C' WHERE ACNO=" & rr("ACNO") & " AND ACTDT='" & DD & "' AND STS='P'")
rr.MoveNext
Loop Until rr.EOF

Dim C As rdoResultset

Set A = RCC.OpenResultset("SELECT DISTINCT ACNO,TYPE FROM DUET ORDER BY ACNO,TYPE")
Do
Set b = RCC.OpenResultset("SELECT MAX(RETDT) AS ACTDT FROM DUET WHERE ACNO=" & A("ACNO") & " AND TYPE='" & A("TYPE") & "'")
DT = b("ACTDT")
DD = Format(DT, "DD-MMM-YY")

Set C = RCC.OpenResultset("UPDATE DUET SET STS='T' WHERE ACNO=" & A("ACNO") & " AND TYPE='" & A("TYPE") & "' AND RETDT='" & DD & "' ")
A.MoveNext
Loop Until A.EOF


Set rr9 = RCC.OpenResultset("UPDATE INTEREST SET STS='T',BALSTS='F',REPDT='',REPAMT=0,OLDBAL=0,OLDTOT=AMT WHERE REPDT='" & txtdate.Text & "'")
Set rr10 = RCC.OpenResultset("DELETE FROM IOBSB WHERE DAT='" & txtdate.Text & "'")
Set rr11 = RCC.OpenResultset("DELETE FROM LOANREP WHERE REPDT='" & txtdate.Text & "'")
Set RR12 = RCC.OpenResultset("DELETE FROM MISS WHERE DAT='" & txtdate.Text & "'")

Set RR13 = RCC.OpenResultset("DELETE FROM NEWENTRY WHERE DAT='" & txtdate.Text & "'")
Me.MousePointer = 1

End Sub

Private Sub Form_Load()
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
L1.Visible = False
txtdate.Text = Format("DD-MMM-YY")

End Sub

Private Sub Timer1_Timer()
End Sub

