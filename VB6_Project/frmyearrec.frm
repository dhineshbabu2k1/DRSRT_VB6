VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmyearrec 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Yearly Payments"
   ClientHeight    =   3195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4305
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   4305
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Top             =   2400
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
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2400
      Width           =   1035
   End
   Begin MSMask.MaskEdBox txtfromdt 
      Height          =   615
      Left            =   1800
      TabIndex        =   0
      Top             =   360
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1085
      _Version        =   393216
      BackColor       =   16777215
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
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
      Height          =   615
      Left            =   1800
      TabIndex        =   1
      Top             =   1080
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1085
      _Version        =   393216
      BackColor       =   16777215
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##-&&&-##"
      PromptChar      =   "_"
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
      TabIndex        =   6
      Top             =   1800
      Width           =   1515
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFC0&
      BackStyle       =   0  'Transparent
      Caption         =   "To Date :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   360
      TabIndex        =   5
      Top             =   1200
      Width           =   1005
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFC0&
      BackStyle       =   0  'Transparent
      Caption         =   "From Date :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   360
      TabIndex        =   4
      Top             =   480
      Width           =   1305
   End
End
Attribute VB_Name = "frmyearrec"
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


Private Sub cmdok_Click()
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim DEL As rdoResultset
Dim DT
Set DEL = RCC.OpenResultset("DELETE FROM REPYEARREC")

Set RR1 = RCC.OpenResultset("SELECT * FROM INTEREST WHERE REPDT>='" & TXTFROMDT.Text & "' AND REPDT<='" & TXTTODT.Text & "'  AND REPAMT>0 ORDER BY repDT", rdOpenDynamic)
RR1.MoveFirst
Do
DT = Format(RR1("REPDT"), "DD-MMM-YY")
Set RR2 = RCC.OpenResultset("SELECT HNAME FROM NEWENTRY WHERE ACNO=" & RR1("ACNO") & " AND TYPE='" & RR1("TYPE") & "'")

Set rr = RCC.OpenResultset("INSERT INTO REPYEARREC VALUES(" & RR1("ACNO") & ",'" & RR1("TYPE") & "','" & RR2("HNAME") & "'," & RR1("REpamt") & ",'" & DT & "','T')")
DT = ""
RR1.MoveNext
Loop Until RR1.EOF

Set CMD = New Command

CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT * FROM repyearrec order by dat"
CMD.CommandType = adCmdText

Set REPYEARREC.DataSource = CMD.Execute
REPYEARREC.Sections(2).Controls(3).Caption = TXTTODT.Text
REPYEARREC.Sections(2).Controls(1).Caption = TXTFROMDT.Text
REPYEARREC.Show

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
