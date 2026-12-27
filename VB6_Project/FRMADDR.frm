VERSION 5.00
Begin VB.Form FRMADDR 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RF"
   ClientHeight    =   5655
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5550
   ClipControls    =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5655
   ScaleWidth      =   5550
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox List1 
      BackColor       =   &H00E0E0E0&
      Height          =   2700
      Left            =   1560
      TabIndex        =   13
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Day Sheet"
      Height          =   495
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton cmdmodify 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Modify"
      Height          =   495
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4200
      Width           =   1215
   End
   Begin VB.CommandButton CMDSAVE 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Save"
      Height          =   495
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2040
      Width           =   1215
   End
   Begin VB.ComboBox CBOTYPE 
      BackColor       =   &H00E0E0E0&
      Height          =   360
      ItemData        =   "FRMADDR.frx":0000
      Left            =   1320
      List            =   "FRMADDR.frx":000D
      TabIndex        =   0
      Text            =   "CBOTYPE"
      Top             =   720
      Width           =   3255
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&OK"
      Height          =   495
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1320
      Width           =   1215
   End
   Begin VB.TextBox txtto 
      BackColor       =   &H00E0E0E0&
      Height          =   495
      Left            =   1320
      TabIndex        =   2
      Text            =   " "
      Top             =   2040
      Width           =   2055
   End
   Begin VB.TextBox txtfrom 
      BackColor       =   &H00E0E0E0&
      Height          =   495
      Left            =   1320
      TabIndex        =   1
      Text            =   " "
      Top             =   1320
      Width           =   2055
   End
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&EXIT"
      Height          =   495
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4920
      Width           =   1215
   End
   Begin VB.CommandButton CMDOK 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Print"
      Height          =   495
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Type :"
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
      Height          =   300
      Left            =   480
      TabIndex        =   10
      Top             =   720
      Width           =   735
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "From :"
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
      Height          =   300
      Left            =   480
      TabIndex        =   9
      Top             =   1320
      Width           =   780
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "To :"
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
      Height          =   300
      Left            =   720
      TabIndex        =   8
      Top             =   2040
      Width           =   465
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ACNO"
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
      Height          =   300
      Left            =   480
      TabIndex        =   7
      Top             =   2760
      Width           =   750
   End
End
Attribute VB_Name = "FRMADDR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection
Dim CMD As Command


Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub CMDMODIFY_Click()
Me.MousePointer = 11
frmacper.Show
frmacper.TXTACNO.Text = frmsai.TXTACNO.Text
frmacper.CBOTYPE.Text = frmsai.TXTTYPE.Text

Me.MousePointer = 1
End Sub

Private Sub cmdok_Click()

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM repadd order by acno"
CMD.CommandType = adCmdText

Set REPADDR.DataSource = CMD.Execute
REPADDR.Show

Exit Sub

End Sub

Private Sub CMDAVE_Click()
On Error Resume Next
Dim rr As rdoResultset
Dim upd  As rdoResultset
Dim UYT As rdoResultset
Dim i
Dim DELT1 As rdoResultset
Dim DEL As rdoResultset
Dim name, SO, ADDR, ACNO, TYP, pin
Dim RR1   As rdoResultset
Dim RR2 As rdoResultset
Dim AB As rdoResultset
Dim INST, TOTBAL, acdt, TODT, REG
Set DEL = RCC.OpenResultset("delete from repadd")
Set DELT1 = RCC.OpenResultset("delete from repadd1")
Dim RRL As rdoResultset
Dim RR5 As rdoResultset
Dim GH As rdoResultset
Dim abc, XYZ, l
Dim inter As rdoResultset
Dim intr
Dim MD
If CBOTYPE.Text = "KAT" Or CBOTYPE.Text = "KT" Then
i = 0
Do
List1.ListIndex = i
TODT = Format(Date, "dd-mmm-yy")
Set rr = RCC.OpenResultset("select * from newentry where acno=" & List1.Text & " and type='" & CBOTYPE.Text & "'")
Set AB = RCC.OpenResultset("select max(duedt) as actdt from interest where acno=" & List1.Text & " and type='" & CBOTYPE.Text & "'")
Set GH = RCC.OpenResultset("SELECT AMT FROM INTEREST WHERE ACNO=" & List1.Text & " and TYPE='" & CBOTYPE.Text & "' AND SLNO=2")
Set inter = RCC.OpenResultset("select sum(oldbal) as net  from duet where acno=" & Val(List1.Text) & " and type='" & CBOTYPE.Text & "' AND STS='T'")
If inter("net") > 0 Then
intr = inter("NET")
Else
intr = 0
End If

Set RRL = RCC.OpenResultset("select sum(amt) as a from interest where acno=" & List1.Text & " and  duedt<='" & TODT & "' AND TYPE='" & CBOTYPE.Text & "'")
If RRL("A") > 0 Then
abc = RRL("A")
Else
abc = 0
End If

Set RR5 = RCC.OpenResultset("select sum(REPamt) as B from interest where acno=" & List1.Text & " and  duedt<='" & TODT & "' AND TYPE='" & CBOTYPE.Text & "'")
If RR5("B") > 0 Then
XYZ = RR5("B")
Else
XYZ = 0
End If

l = RRL("A") - RR5("B")
MD = Val(l) + Val(intr)
REG = rr("reg")
INST = GH("AMT")
TOTBAL = rr("bal")
acdt = Format(AB("ACTdt"), "dd-mmm-yy")
name = rr("HNAME")
SO = rr("HSO")
ADDR = rr("HADDR")
ACNO = rr("ACNO")
TYP = rr("TYPE")
pin = rr("hpin")

Set upd = RCC.OpenResultset("INSERT INTO REPADD VALUES(" & ACNO & ",'" & TYP & "','" & name & "','" & SO & "','" & ADDR & "','" & pin & "'," & INST & "," & l & ",'" & TODT & "','" & acdt & "','" & REG & "'," & intr & "," & MD & ")")
i = i + 1
Loop Until i = List1.ListCount
List1.CLEAR
txtfrom.Text = ""
txtto.Text = ""

End If

If CBOTYPE.Text = "MI" Then
i = 0
Do
Dim RRBUF As rdoResultset
Dim RRINT As rdoResultset
Dim BUF, MIINT, TOTB
List1.ListIndex = i
Set rr = RCC.OpenResultset("select * from FINANCE where acno=" & List1.Text)
Set UYT = RCC.OpenResultset("SELECT SUM(ACTAMT) AS ACT FROM FINMAIN WHERE ACNO=" & List1.Text & " AND STS='C'")
Set RRBUF = RCC.OpenResultset("SELECT SUM(BUF) AS BUF FROM FINMAIN WHERE ACNO=" & List1.Text & " AND STS='C'")
Set RRINT = RCC.OpenResultset("SELECT SUM(INT) AS INT FROM FINMAIN WHERE ACNO=" & List1.Text & " AND STS='C'")
If Val(RRBUF("BUF")) > 0 Then
BUF = Val(RRBUF("BUF"))
Else
BUF = 0
End If

If Val(RRINT("INT")) > 0 Then
MIINT = Val(RRINT("INT"))
Else
MIINT = 0
End If

TOTB = Round(BUF) + Round(MIINT)

REG = rr("reg")
TOTBAL = UYT("ACT")
TODT = Format(Date, "dd-mmm-yy")
name = rr("NAME")
SO = ""
ADDR = rr("ADDR")
ACNO = rr("ACNO")
TYP = "MI"
pin = rr("pin")
Set upd = RCC.OpenResultset("INSERT INTO REPADD VALUES(" & ACNO & ",'" & TYP & "','" & name & "','" & SO & "','" & ADDR & "','" & pin & "'," & TOTB & "," & TOTBAL & ",'" & TODT & "','','" & REG & "',0,0)")

i = i + 1
Loop Until i = List1.ListCount
List1.CLEAR
txtfrom.Text = ""
txtto.Text = ""

End If
cmdok.Enabled = True

Exit Sub

End Sub

Private Sub Command1_Click()
Dim i

If Val(txtfrom.Text) > 0 And txtto.Text = "" Then
List1.AddItem txtfrom.Text

ElseIf Val(txtfrom.Text) > 0 And Val(txtto.Text) > 0 Then
i = Val(txtfrom.Text)
Do
List1.AddItem i
i = i + 1
Loop Until i > Val(txtto.Text)

End If

End Sub

Private Sub Command2_Click()
Me.MousePointer = 11
frmdaysheet.Show
Me.MousePointer = 1
End Sub

Private Sub Form_Load()
On Error GoTo ERR
List1.CLEAR
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")

'de.cn.open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook;", "RT", "KAT"
cmdok.Enabled = False

Exit Sub
ERR:
'de.cn.close
'de.cn.open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook;", "RT", "KAT"

End Sub

Private Sub Label4_Click()

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next
'de.cn.close

End Sub

