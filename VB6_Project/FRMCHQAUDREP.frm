VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMCHQAUDREP 
   Caption         =   "CHEQUE AUDIT REPORT"
   ClientHeight    =   2070
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5490
   LinkTopic       =   "Form1"
   ScaleHeight     =   2070
   ScaleWidth      =   5490
   StartUpPosition =   3  'Windows Default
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
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1440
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
      Left            =   3600
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1440
      Width           =   1035
   End
   Begin MSComCtl2.DTPicker TXTFROMDT 
      Height          =   495
      Left            =   2400
      TabIndex        =   0
      Top             =   120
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
      Format          =   60424193
      CurrentDate     =   41048
   End
   Begin MSComCtl2.DTPicker TXTTODT 
      Height          =   495
      Left            =   2400
      TabIndex        =   1
      Top             =   720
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
      Format          =   60424193
      CurrentDate     =   41048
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
      TabIndex        =   5
      Top             =   840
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
      TabIndex        =   4
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "FRMCHQAUDREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdexit_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
On Local Error Resume Next
Dim RR As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, RR3 As rdoResultset, RR4 As rdoResultset, R1 As rdoResultset, R2 As rdoResultset, R3 As rdoResultset, R4 As rdoResultset
Dim SL ', DFNEW As Double, DFCOL As Double, MFNEW As Double, MFCOL As Double, WFNEW As Double, WFCOL As Double
Dim DEL As rdoResultset
Set DEL = RCC.OpenResultset("DELETE FROM repreceipts")

For i = CDate(TXTFROMDT) To CDate(TXTTODT)

Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(WD),0) AS NEW FROM IOBSB WHERE (SUBSTR(PAR,1,3)='DF-') AND WD>0 AND DAT='" & i & "'")
Set RR2 = RCC.OpenResultset("SELECT NVL(SUM(WD),0) AS NEW FROM IOBSB WHERE (SUBSTR(PAR,1,3)='MF-') AND WD>0 AND DAT='" & i & "'")
Set RR3 = RCC.OpenResultset("SELECT NVL(SUM(WD),0) AS NEW FROM IOBSB WHERE (SUBSTR(PAR,1,3)='WF-') AND WD>0 AND DAT='" & i & "'")
Set RR4 = RCC.OpenResultset("SELECT NVL(SUM(WD),0) AS NEW FROM IOBSB WHERE (SUBSTR(PAR,1,3)='MI-') AND WD>0 AND DAT='" & i & "'")

Set R1 = RCC.OpenResultset("SELECT NVL(SUM(DEP),0) AS COL FROM IOBSB WHERE (SUBSTR(PAR,1,2)='DF') AND DEP>0 AND DAT='" & i & "'")
Set R2 = RCC.OpenResultset("SELECT NVL(SUM(DEP),0) AS COL FROM IOBSB WHERE (SUBSTR(PAR,1,2)='MF') AND DEP>0 AND DAT='" & i & "'")
Set R3 = RCC.OpenResultset("SELECT NVL(SUM(DEP),0) AS COL FROM IOBSB WHERE (SUBSTR(PAR,1,2)='WF') AND DEP>0 AND DAT='" & i & "'")
Set R4 = RCC.OpenResultset("SELECT NVL(SUM(DEP),0) AS COL FROM IOBSB WHERE (SUBSTR(PAR,1,2)='MI') AND DEP>0 AND DAT='" & i & "'")


'Set RR2 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC,NVL(SUM(PAYMENT),0) AS PAY FROM DAYBOOK WHERE ACHEAD='MF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
'Set RR3 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC,NVL(SUM(PAYMENT),0) AS PAY FROM DAYBOOK WHERE ACHEAD='WF LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
'Set RR4 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT),0) AS REC,NVL(SUM(PAYMENT),0) AS PAY FROM DAYBOOK WHERE ACHEAD='MI LOAN A/C' AND DAT='" & Format(rr("DAT"), "DD-MMM-YY") & "'")
If Val(RR1!NEW) <> 0 Or Val(R1!COL) <> 0 Or Val(RR2!NEW) <> 0 Or Val(R2!COL) <> 0 Or Val(RR3!NEW) <> 0 Or Val(R3!COL) <> 0 Or Val(RR4!NEW) <> 0 Or Val(R4!COL) <> 0 Then
Set DEL = RCC.OpenResultset("INSERT INTO REPRECEIPTS (DAT,RATLOAN,RTLOAN,MILOAN,IOBSB,IOBCA,DUEBY,DUETO,RATINT,RTINT,MIINT) VALUES ('" & i & "'," & Val(RR1!NEW) & "," & Val(R1!COL) & "," & Val(RR2!NEW) & "," & Val(R2!COL) & "," & Val(RR3!NEW) & "," & Val(R3!COL) & "," & Val(RR4!NEW) & "," & Val(R4!COL) & "," & Val(RR1!NEW) + Val(RR2!NEW) + Val(RR3!NEW) + Val(RR4!NEW) & "," & Val(R1!COL) + Val(R2!COL) + Val(R3!COL) + Val(R4!COL) & ")")
SL = SL + 1
End If
Next

CMD.CommandText = "select * from repreceipts order by dat"
CMD.CommandType = adCmdText
Set REPMONSUM.DataSource = CMD.Execute
REPMONSUM.Sections(2).Controls("Label7").Caption = "CHEQUE REPORT"
REPMONSUM.Sections(2).Controls(5).Caption = TXTTODT.Value
REPMONSUM.Sections(2).Controls(3).Caption = TXTFROMDT.Value
REPMONSUM.Show

End Sub


Private Sub Form_Load()
Call MDL.rdoconn
TXTFROMDT.Value = DateAdd("M", 0, DateSerial(Year(Now), Month(Now), 1))
TXTTODT.Value = DateAdd("M", 1, DateSerial(Year(Now), Month(Now), 1)) - 1
End Sub


Private Sub txtfromdt_LostFocus()
On Error Resume Next
TXTTODT.Value = DateAdd("m", 1, DateSerial(Year(TXTFROMDT.Value), Month(TXTFROMDT.Value), 1)) - 1

End Sub
