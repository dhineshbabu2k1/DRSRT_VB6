VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form FRMEMPREM 
   BackColor       =   &H00C0E0FF&
   Caption         =   "EMPLOYEE REMARKS ENTRY"
   ClientHeight    =   10950
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14175
   LinkTopic       =   "Form1"
   ScaleHeight     =   10950
   ScaleWidth      =   14175
   WindowState     =   2  'Maximized
   Begin VB.ComboBox TXTNAM 
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      ItemData        =   "FRMEMPREM.frx":0000
      Left            =   5040
      List            =   "FRMEMPREM.frx":0002
      TabIndex        =   2
      Top             =   1320
      Width           =   5895
   End
   Begin VB.TextBox TXTUSR 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   600
      Left            =   8880
      TabIndex        =   5
      Top             =   2760
      Width           =   2055
   End
   Begin VB.TextBox TXTREM 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   600
      Left            =   5040
      MaxLength       =   150
      TabIndex        =   3
      Top             =   2040
      Width           =   5895
   End
   Begin VB.TextBox TXTTIM 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   600
      Left            =   5040
      TabIndex        =   4
      Top             =   2760
      Width           =   2055
   End
   Begin VB.TextBox TXTSLNO 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   600
      Left            =   5040
      TabIndex        =   0
      Top             =   600
      Width           =   1815
   End
   Begin VB.TextBox TXTDAT 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   600
      Left            =   8880
      TabIndex        =   1
      Top             =   600
      Width           =   2055
   End
   Begin VB.CommandButton CMDJC 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Print"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   9120
      MaskColor       =   &H00E0E0E0&
      Picture         =   "FRMEMPREM.frx":0004
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   1560
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton CMDDEL 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Delete"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7440
      MaskColor       =   &H00C0C0FF&
      Picture         =   "FRMEMPREM.frx":0706
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   3480
      Width           =   1095
   End
   Begin VB.CommandButton CMDMOD 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Modify"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   6240
      MaskColor       =   &H00E0E0E0&
      Picture         =   "FRMEMPREM.frx":0E08
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3480
      Width           =   1095
   End
   Begin VB.CommandButton CMDSAV 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   5040
      MaskColor       =   &H00E0E0E0&
      Picture         =   "FRMEMPREM.frx":150A
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3480
      Width           =   1095
   End
   Begin VB.CommandButton cmdClear 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Clear"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   8640
      MaskColor       =   &H00C0C0FF&
      Picture         =   "FRMEMPREM.frx":1C0C
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   3480
      Width           =   1095
   End
   Begin VB.CommandButton CMDREPORT 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Report"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   11160
      MaskColor       =   &H00E0E0E0&
      Picture         =   "FRMEMPREM.frx":230E
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   600
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid GRID 
      Height          =   5055
      Left            =   120
      TabIndex        =   13
      Top             =   4560
      Width           =   17055
      _ExtentX        =   30083
      _ExtentY        =   8916
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777152
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   22
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CD1 
      Left            =   12480
      Top             =   -360
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton QuitButton 
      BackColor       =   &H00FFFFFF&
      Cancel          =   -1  'True
      Caption         =   "Quit"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   9840
      Picture         =   "FRMEMPREM.frx":2A10
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   3480
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "USER :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Index           =   5
      Left            =   7530
      TabIndex        =   25
      Top             =   2760
      Width           =   1170
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "REMARKS :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Index           =   4
      Left            =   2760
      TabIndex        =   24
      Top             =   2040
      Width           =   2055
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "NAME :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Index           =   3
      Left            =   2760
      TabIndex        =   23
      Top             =   1320
      Width           =   2295
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TIME :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Index           =   8
      Left            =   2760
      TabIndex        =   22
      Top             =   2760
      Width           =   1140
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DATE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Index           =   2
      Left            =   7440
      TabIndex        =   21
      Top             =   600
      Width           =   1230
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "SERIAL NO :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Index           =   18
      Left            =   2715
      TabIndex        =   20
      Top             =   600
      Width           =   2220
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "EMPLOYEE REMARKS ENTRY"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Index           =   0
      Left            =   3360
      TabIndex        =   19
      Top             =   0
      Width           =   9255
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "TYPE :"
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
      Index           =   10
      Left            =   18720
      TabIndex        =   18
      Top             =   2880
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "DATE :"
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
      Index           =   1
      Left            =   19200
      TabIndex        =   17
      Top             =   7560
      Visible         =   0   'False
      Width           =   795
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "STATUS :"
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
      Index           =   14
      Left            =   16320
      TabIndex        =   16
      Top             =   480
      Visible         =   0   'False
      Width           =   1440
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F = REDEEM"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   420
      Index           =   13
      Left            =   16320
      TabIndex        =   15
      Top             =   960
      Visible         =   0   'False
      Width           =   1875
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "T = LIVE"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   420
      Index           =   12
      Left            =   16320
      TabIndex        =   14
      Top             =   1320
      Visible         =   0   'False
      Width           =   1275
   End
End
Attribute VB_Name = "FRMEMPREM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClear_Click()
Call CLR
Call SLNO
End Sub

Private Sub cmddel_Click()
On Local Error Resume Next
Dim RESP
Dim RR As rdoResultset
RESP = MsgBox("Are You Sure !! Continue !!", vbYesNo)
If RESP = vbNo Then Exit Sub
Set RR = RCC.OpenResultset("DELETE from EMPREM WHERE SLNO=" & Val(TXTSLNO.Text))
Call CALLGRID
Call CLR
Call SLNO

End Sub

Private Sub CMDMOD_Click()
On Local Error Resume Next
Dim RESP
If TXTUSR.Text = "" Or Val(TXTTIM.Text) = 0 Then Exit Sub
Dim RR As rdoResultset
RESP = MsgBox("Are You Sure !! Continue !!", vbYesNo)
If RESP = vbNo Then Exit Sub
Set RR = RCC.OpenResultset("UPDATE EMPREM SET NAM='" & TXTNAM.Text & "',REM='" & TXTREM.Text & "', TIM=" & Val(TXTTIM.Text) & " WHERE SLNO=" & Val(TXTSLNO.Text))
Call CALLGRID
Call CLR
Call SLNO

End Sub

Private Sub CMDSAV_Click()
On Local Error Resume Next
Dim RESP
If Trim(TXTNAM.Text) = "" Or TXTUSR.Text = "" Or Val(TXTTIM.Text) = 0 Then Exit Sub
Dim RR As rdoResultset
Dim RRI As rdoResultset
RESP = MsgBox("Are You Sure !! Continue !!", vbYesNo)
If RESP = vbNo Then Exit Sub
Set RR = RCC.OpenResultset("select nvl(max(SLNO),0) as AC1 from EMPREM WHERE slno=" & Val(TXTSLNO.Text))
If Val(RR!AC1) > 0 Then
MsgBox "THIS ENTRY ALREADY ADDED. PLEASE CLICK MODIFY", 16
Exit Sub
End If
Set RRI = RCC.OpenResultset("INSERT INTO EMPREM VALUES(" & Val(TXTSLNO.Text) & ",0,'" & Trim(TXTNAM.Text) & "','" & TXTDAT.Text & "','" & TXTTIM.Text & "','" & Trim(TXTREM.Text) & "','" & Trim(TXTUSR.Text) & "','T')")
Call CALLGRID
Call CLR
Call SLNO
End Sub
Private Sub CLR()
On Local Error Resume Next
TXTDAT.Text = Format(Now, "DD-MMM-YY")
'TXTUSR.Text = ""
'TXTTYP.Text = ""
TXTNAM.Text = ""
TXTREM.Text = ""
'TXTTIM.Text = ""
CMDMOD.Enabled = False
CMDDEL.Enabled = False
'TXTUSR.Locked = False
End Sub

Private Sub Form_Load()
On Local Error Resume Next
Call MDL.rdoconn
'If Val(LGEX) = 1 Then
'Exit Sub
'End If

Call SLNO
Call TXTNAMGotFocus
TXTDAT.Text = Format(Now, "DD-MMM-YY")
TXTUSR.Text = Trim(fmlogin.txtUser.Text)
TXTTIM.Text = Format(Now, "HH:MM AM/PM")
Call CALLGRID
End Sub
Private Sub SLNO()
On Local Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select nvl(max(SLNO),0)+1 as SLNO1 from EMPREM ")
TXTSLNO.Text = RR("SLNO1")
End Sub
Function CALLGRID()
On Local Error Resume Next
'Set CMD = New Command
'CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT SLNO,DAT,TIM,NAM,REM,ENT from EMPREM ORDER BY SLNO DESC "
'CMD.CommandText = "SELECT SLNO AS IDLNO,USR,TYP,ACNO,NAM,TIM,PAYSTS,PAYTIM,PAYUSER,PAYTIM from EMPREM WHERE SANUSR='" & TXTSANUSR.Text & "' AND PAYSTS='NO' AND DAT='" & TXTDAT.Text & "' ORDER BY SLNO DESC "
'CMD.CommandType = adCmdText

    Set GRID.DataSource = CMD.Execute
    GRID.Refresh
End Function

Private Sub GRID_DblClick()
On Local Error Resume Next
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Set RR = RCC.OpenResultset("select * from EMPREM where SLNO='" & Trim(GRID.Columns("SLNO").Text) & "' ")
TXTSLNO.Text = RR!SLNO
TXTDAT.Text = Format(RR!DAT, "DD-MMM-YY")
TXTNAM.Text = RR!NAM
TXTREM.Text = RR!REM
TXTUSR.Text = RR!ENT
TXTTIM.Text = RR!TIM
CMDMOD.Enabled = True
CMDDEL.Enabled = True
TXTUSR.Locked = True
End Sub


Private Sub QuitButton_Click()
Unload Me
End Sub


Private Sub TXTNAMGotFocus()
On Local Error Resume Next
Dim RR As rdoResultset

Set RR = RCC.OpenResultset("SELECT DISTINCT NAME FROM EMPLOYEE ORDER BY NAME")
TXTNAM.CLEAR
Do
TXTNAM.AddItem RR("NAME")
RR.MoveNext
Loop Until RR.EOF


End Sub


Private Sub TXTUSR_GotFocus()
On Local Error Resume Next
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("select USERID from PASSWORD ORDER BY USERID")
TXTUSR.CLEAR
Do
TXTUSR.AddItem RR("USERID")
RR.MoveNext
Loop Until RR.EOF

End Sub
