VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmyearpay 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "SAI GROUP"
   ClientHeight    =   3480
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3480
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.OptionButton OPTRT 
      BackColor       =   &H00E0E0E0&
      Caption         =   "DF"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2640
      TabIndex        =   8
      Top             =   360
      Width           =   1455
   End
   Begin VB.OptionButton optrat 
      BackColor       =   &H00E0E0E0&
      Caption         =   "MF"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   7
      Top             =   360
      Width           =   1335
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
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2760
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
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2760
      Width           =   975
   End
   Begin MSMask.MaskEdBox txtfromdt 
      Height          =   375
      Left            =   1800
      TabIndex        =   0
      Top             =   960
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      BackColor       =   16777215
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##-&&&-##"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txttodt 
      Height          =   375
      Left            =   1800
      TabIndex        =   1
      Top             =   1680
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      BackColor       =   16777215
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##-&&&-##"
      PromptChar      =   "_"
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
      Height          =   240
      Left            =   480
      TabIndex        =   6
      Top             =   960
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
      Height          =   240
      Left            =   720
      TabIndex        =   5
      Top             =   1680
      Width           =   975
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFC0&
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
      Height          =   195
      Left            =   1800
      TabIndex        =   4
      Top             =   2160
      Width           =   1515
   End
End
Attribute VB_Name = "frmyearpay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CMD As Command
'DIM RE AS  rdoEnvironment
Dim RCC As rdoConnection


Private Sub cmdexit_Click()
Unload Me


End Sub
Private Sub UPD1()
Dim rr As rdoResultset
Dim INS As rdoResultset
Dim DT
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='KAT' AND BAL>0", rdOpenDynamic)
rr.MoveFirst
Do
DT = Format(rr("DAT"), "DD-MMM-YY")
Set INS = RCC.OpenResultset("INSERT INTO REPYEARPAY (INT,MONTH,NAME,DAT,ACNO,TYPE) values( " & rr("NETINT") & "," & rr("MONTH") & ",'" & rr("HNAME") & "','" & DT & "'," & rr("acno") & ",'KAT')")
rr.MoveNext
Loop Until rr.EOF
End Sub

Private Sub UPD2()
On Error Resume Next
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE TYPE='KAT' AND BAL>0 AND DAT>='" & TXTFROMDT.Text & "' AND DAT<='" & TXTTODT.Text & "'", rdOpenDynamic)
rr.MoveFirst
Do
Set INS = RCC.OpenResultset("UPDATE REPYEARPAY SET PAYMENT=" & rr("ACTAMT") & " WHERE ACNO=" & rr("ACNO") & " AND TYPE='KAT'")
rr.MoveNext
Loop Until rr.EOF


End Sub

Private Sub UPD3()
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim i, k, l, M, N
Dim INS As rdoResultset

Set RR1 = RCC.OpenResultset("SELECT * FROM REPYEARPAY", rdOpenDynamic)
RR1.MoveFirst
Do
Set rr = RCC.OpenResultset("SELECT COUNT(DUEDT) AS DUEDT FROM INTEREST WHERE DUEDT>='" & TXTFROMDT.Text & "' AND DUEDT<='" & TXTTODT.Text & "' AND ACNO=" & RR1("ACNO") & " AND TYPE='KAT'")
i = RR1("INT")
J = RR1("MONTH")
k = i / J
l = Round(k)
M = rr("DUEDT")
If M = 0 Then
N = 0
Else
N = M * l
End If

Set INS = RCC.OpenResultset("UPDATE REPYEARPAY SET YEAR1=" & N & ",CNO=" & M & ",STS='T' where acno=" & RR1("acno") & " and type='" & RR1("TYPE") & "'")
RR1.MoveNext
Loop Until RR1.EOF


End Sub
Private Sub UPD4()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim i, k, l, M, N
Dim INS As rdoResultset

Set RR1 = RCC.OpenResultset("SELECT * FROM REPYEARPAY", rdOpenDynamic)
RR1.MoveFirst
Do
Set rr = RCC.OpenResultset("SELECT COUNT(DUEDT) AS BALDUE FROM INTEREST WHERE DUEDT>='" & TXTTODT.Text & "' AND ACNO=" & RR1("ACNO") & " AND TYPE='KAT'")
i = RR1("INT")
J = RR1("MONTH")
k = i / J
l = Round(k)
M = rr("BALDUE")
If M = 0 Then
N = 0
Else
N = M * l
End If

Set INS = RCC.OpenResultset("UPDATE REPYEARPAY SET YEAR2=" & N & ",BALNO=" & M & ",STS='T' where acno=" & RR1("acno") & " and type='" & RR1("TYPE") & "'")
RR1.MoveNext
Loop Until RR1.EOF


End Sub
Private Sub cmdok_Click()
Dim rr As rdoResultset
Dim INS As rdoResultset
Dim DEL As rdoResultset
Dim DUE As rdoResultset
Dim BBB As rdoResultset
Dim ccc As rdoResultset
Dim ddd As rdoResultset

Dim i, J, k, M, N, l, O, P, DT, AA
Set DEL = RCC.OpenResultset("DELETE FROM REPYEARPAY")
Call UPD1
Call UPD2
Call UPD3
Call UPD4
Set CMD = New Command

CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM REPYEARPAY ORDER BY DAT"
CMD.CommandType = adCmdText

Set repyearpay.DataSource = CMD.Execute
repyearpay.Sections(2).Controls(4).Caption = TXTTODT.Text
repyearpay.Sections(2).Controls(2).Caption = TXTFROMDT.Text
repyearpay.Show



End Sub

Private Sub Form_Load()
Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")

'de.cn.open "dsn=DSNRF;driver=addrivernoprompt,rsn=daybook;", "RT", "KAT"

End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

'.Show

End Sub

