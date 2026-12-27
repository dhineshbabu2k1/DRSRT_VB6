VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FRMREPINCOME 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "INCOME REPORT"
   ClientHeight    =   3675
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   5070
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3675
   ScaleWidth      =   5070
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CMDEXIT 
      BackColor       =   &H00FFFFC0&
      Caption         =   "&EXIT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2640
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFC0&
      Caption         =   "&REPORT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1680
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2640
      Width           =   1215
   End
   Begin VB.ComboBox CBOTYPE 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   390
      ItemData        =   "FRMREPINCOME.frx":0000
      Left            =   1680
      List            =   "FRMREPINCOME.frx":0002
      TabIndex        =   0
      Text            =   "ALL"
      Top             =   840
      Width           =   3135
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   1680
      TabIndex        =   1
      Top             =   1320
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
      Format          =   60489729
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   1680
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
      Format          =   60489729
      CurrentDate     =   41048
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TO DATE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   480
      TabIndex        =   8
      Top             =   2040
      Width           =   1020
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "FROM DATE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   120
      TabIndex        =   7
      Top             =   1440
      Width           =   1335
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A/C HEAD :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   360
      TabIndex        =   6
      Top             =   840
      Width           =   1095
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "INCOME REPORT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   420
      Left            =   1440
      TabIndex        =   5
      Top             =   240
      Width           =   2790
   End
End
Attribute VB_Name = "FRMREPINCOME"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me
End Sub
Private Sub Command1_Click()
'Dim CMD As Command
Dim STR As String
If CBOTYPE.Text = "ALL" Then
STR = "SELECT * FROM DAYBOOK  WHERE ACHEAD='MISS INCOME A/C' AND DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "' ORDER BY DAT,TYPE,ACNO"
Else
STR = "SELECT * FROM DAYBOOK  WHERE ACHEAD='MISS INCOME A/C' AND BOOKMARK='" & CBOTYPE.Text & "' AND  DAT>='" & TXTFROMDT.Value & "' AND DAT<='" & TXTTODT.Value & "'  ORDER BY DAT,TYPE,ACNO"
End If
'Set CMD = New Command
'CMD.ActiveConnection = de.cn

CMD.CommandText = STR
CMD.CommandType = adCmdText
Set REPMI2.DataSource = CMD.Execute
'REPMI.Sections(2).Controls("TODT").Caption = TXTTODT.VALUE
'REPMI.Sections(2).Controls("FROMDT").Caption = TXTFROMDT.VALUE
REPMI2.Sections(2).Controls("ACTYPE").Caption = Trim(CBOTYPE.Text) + " - MIS INC" + " - " + Trim(TXTFROMDT.Value) + " To " + Trim(TXTTODT.Value)

REPMI2.Show
'Me.MousePointer = 1
End Sub
Private Sub Form_Load()
On Error Resume Next
Call MDL.rdoconn
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("SELECT DISTINCT BOOKMARK FROM DAYBOOK WHERE ACHEAD='MISS INCOME A/C' order by BOOKMARK")
CBOTYPE.CLEAR
CBOTYPE.AddItem "ALL"
Do
CBOTYPE.AddItem RR("BOOKMARK")
RR.MoveNext
Loop Until RR.EOF
CBOTYPE.Text = "ALL"
TXTFROMDT.Value = DateAdd("m", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub


