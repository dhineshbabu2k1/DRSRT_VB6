VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmratdet 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RF"
   ClientHeight    =   3600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4875
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   4875
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "KAT"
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
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00E0E0E0&
      Caption         =   "KT"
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
      Left            =   3840
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   2640
      Width           =   855
   End
   Begin VB.CommandButton CMDRT 
      BackColor       =   &H00E0E0E0&
      Caption         =   "KT"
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
      Left            =   3840
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1920
      Width           =   855
   End
   Begin VB.CommandButton CMDRAT 
      BackColor       =   &H00E0E0E0&
      Caption         =   "KAT"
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
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1920
      Width           =   975
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H00FF80FF&
      Height          =   1575
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   4215
      Begin MSMask.MaskEdBox txtfromdt 
         Height          =   375
         Left            =   1440
         TabIndex        =   2
         Top             =   240
         Width           =   1935
         _ExtentX        =   3413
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
         Left            =   1440
         TabIndex        =   3
         Top             =   840
         Width           =   1935
         _ExtentX        =   3413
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
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00000080&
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
         Left            =   360
         TabIndex        =   5
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00000080&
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
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      Caption         =   "DATE WISE REPORT:"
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
      Left            =   120
      TabIndex        =   6
      Top             =   2760
      Width           =   2325
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      Caption         =   "A/C NO WISE REPORT :"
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
      Left            =   120
      TabIndex        =   0
      Top             =   1920
      Width           =   2535
   End
End
Attribute VB_Name = "frmratdet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CMD As Command
Private Sub ratdet()
On Error Resume Next
Dim RR As rdoResultset
Dim DET As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim INST1 As rdoResultset
Dim INST2 As rdoResultset
Dim INST3 As rdoResultset
Dim act, PINT, rec
Dim DT
Dim SL As Integer
Call MDL.rdoconn
Set DET = RCC.OpenResultset("DELETE FROM RATDET")
Set RR = RCC.OpenResultset("select distinct acno from daybook where dat>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' AND ACHEAD='KAT LOAN A/C'")
SL = 1
Do
Set RR1 = RCC.OpenResultset("SELECT NAME,DAT,PAYMENT FROM  daybook where dat>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' AND ACHEAD='KAT LOAN A/C' AND BOOKMARK='KAT LOAN A/C' AND ACNO=" & RR("ACNO") & " AND TYPE='KAT' ")
If RR1("PAYMENT") > 0 Then
DT = Format(RR1("dat"), "dd-mmm-yy")
Set RR2 = RCC.OpenResultset("SELECT DAT,RECEIPT FROM  daybook where ACHEAD='MISS INCOME A/C' AND BOOKMARK='KAT INTEREST' AND DAT='" & DT & "' AND ACNO=" & RR("ACNO") & " AND TYPE='KAT'")
act = RR1("PAYMENT") - RR2("RECEIPT")
rec = RR2("RECEIPT")
Set INST1 = RCC.OpenResultset("INSERT INTO RATDET VALUES(" & SL & ",'" & DT & "'," & RR("ACNO") & ",'KAT'," & act & "," & rec & ",0,'T','" & RR1("NAME") & "')")

Else
act = 0
rec = 0
End If


Set RR3 = RCC.OpenResultset("SELECT NAME,DAT,RECEIPT FROM DAYBOOK WHERE dat>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' AND ACHEAD='KAT LOAN A/C' AND ACNO=" & RR("ACNO") & " AND TYPE='KAT'")
Do
Set INST2 = RCC.OpenResultset("INSERT INTO RATDET (SLNO,ACNO,TYPE,DAT,REC,NAME) VALUES(" & SL & "," & RR("ACNO") & ",'KAT','" & Format(RR3("DAT"), "dd-mmm-yy") & "'," & RR3("RECEIPT") & ",'" & RR3("NAME") & "')")
RR3.MoveNext
Loop Until RR3.EOF
SL = SL + 1
RR.MoveNext
Loop Until RR.EOF



End Sub
Private Sub CMDRAT_Click()
Me.MousePointer = 11
Call ratdet

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from RATDET ORDER BY slNO,dat "
CMD.CommandType = adCmdText
Set repratdet.DataSource = CMD.Execute
repratdet.Sections(2).Controls("LBLFROM").Caption = TXTFROMDT.Text
repratdet.Sections(2).Controls("LBLTO").Caption = TXTTODT.Text
repratdet.Show
Me.MousePointer = 1

End Sub

Private Sub CMDRT_Click()
Me.MousePointer = 11
Call RTDET
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from RATDET ORDER BY slNO,dat "
CMD.CommandType = adCmdText
Set repratdet.DataSource = CMD.Execute
repratdet.Sections(2).Controls("LBLFROM").Caption = TXTFROMDT.Text
repratdet.Sections(2).Controls("LBLTO").Caption = TXTTODT.Text
repratdet.Show
Me.MousePointer = 1


End Sub
Private Sub RTDET()
On Error Resume Next
Dim RR As rdoResultset
Dim DET As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
Dim RR3 As rdoResultset
Dim INST1 As rdoResultset
Dim INST2 As rdoResultset
Dim INST3 As rdoResultset
Dim act, PINT, rec
Dim DT
Dim SL As Integer
Call MDL.rdoconn
Set DET = RCC.OpenResultset("DELETE FROM RATDET")

Set RR = RCC.OpenResultset("select distinct acno from daybook where dat>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' AND ACHEAD='KT LOAN A/C'")
SL = 1
Do
Set RR1 = RCC.OpenResultset("SELECT NAME,DAT,PAYMENT FROM  daybook where dat>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' AND ACHEAD='KT LOAN A/C' AND BOOKMARK='KT LOAN A/C' AND ACNO=" & RR("ACNO") & " AND TYPE='KT' ")
If RR1("PAYMENT") > 0 Then
DT = Format(RR1("dat"), "dd-mmm-yy")
Set RR2 = RCC.OpenResultset("SELECT DAT,RECEIPT FROM  daybook where ACHEAD='MISS INCOME A/C' AND BOOKMARK='KT INTEREST' AND DAT='" & DT & "' AND ACNO=" & RR("ACNO") & " AND TYPE='KT'")
act = RR1("PAYMENT") - RR2("RECEIPT")
rec = RR2("RECEIPT")
Set INST1 = RCC.OpenResultset("INSERT INTO RATDET VALUES(" & SL & ",'" & DT & "'," & RR("ACNO") & ",'KT'," & act & "," & rec & ",0,'T','" & RR1("NAME") & "')")

Else
act = 0
rec = 0
End If


Set RR3 = RCC.OpenResultset("SELECT NAME,DAT,RECEIPT FROM DAYBOOK WHERE dat>='" & TXTFROMDT.Text & "' and dat<='" & TXTTODT.Text & "' AND ACHEAD='KT LOAN A/C' AND ACNO=" & RR("ACNO") & " AND TYPE='KT'")
Do
Set INST2 = RCC.OpenResultset("INSERT INTO RATDET (SLNO,ACNO,TYPE,DAT,REC,NAME) VALUES(" & SL & "," & RR("ACNO") & ",'KT','" & Format(RR3("DAT"), "dd-mmm-yy") & "'," & RR3("RECEIPT") & ",'" & RR3("NAME") & "')")
RR3.MoveNext
Loop Until RR3.EOF
SL = SL + 1
RR.MoveNext
Loop Until RR.EOF


End Sub

Private Sub Command1_Click()
Me.MousePointer = 11
Call ratdet

Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from RATDET ORDER BY DAT,SLNO "
CMD.CommandType = adCmdText
Set repratdet.DataSource = CMD.Execute
repratdet.Sections(2).Controls("LBLFROM").Caption = TXTFROMDT.Text
repratdet.Sections(2).Controls("LBLTO").Caption = TXTTODT.Text
repratdet.Show
Me.MousePointer = 1

End Sub

Private Sub Command2_Click()
Unload Me

End Sub

Private Sub Command3_Click()
Me.MousePointer = 11
Call RTDET
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from RATDET ORDER BY DAT,SLNO "
CMD.CommandType = adCmdText
Set repratdet.DataSource = CMD.Execute
repratdet.Sections(2).Controls("LBLFROM").Caption = TXTFROMDT.Text
repratdet.Sections(2).Controls("LBLTO").Caption = TXTTODT.Text
repratdet.Show
Me.MousePointer = 1

End Sub


Private Sub Form_Load()
'de.cn.open "DSN=DSNRF;driver=addrivernoprompt,RSN=COIN;", "RT", "KAT"

TXTFROMDT.Text = "01-" + Right(Format(Now, "DD-MMM-YY"), 6)
End Sub
Private Sub txtfromdt_LostFocus()
On Error Resume Next
Dim DD As Date
DD = TXTFROMDT.Text
TXTTODT.Text = Format(DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Text), Month(TXTFROMDT.Text), 1)) - 1, "DD-MMM-YY")

End Sub

Private Sub Form_Unload(Cancel As Integer)
'de.cn.close

End Sub

