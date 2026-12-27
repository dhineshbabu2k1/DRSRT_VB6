VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMCHQ 
   BackColor       =   &H00C0FFC0&
   Caption         =   "CHEQUE ENTRY"
   ClientHeight    =   10950
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14175
   LinkTopic       =   "Form1"
   ScaleHeight     =   10950
   ScaleWidth      =   14175
   WindowState     =   2  'Maximized
   Begin VB.ComboBox TXTCHQNO 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      ItemData        =   "FRMCHQ.frx":0000
      Left            =   1680
      List            =   "FRMCHQ.frx":0002
      TabIndex        =   4
      Top             =   2160
      Width           =   5055
   End
   Begin VB.ComboBox TXTAC 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      ItemData        =   "FRMCHQ.frx":0004
      Left            =   2400
      List            =   "FRMCHQ.frx":0006
      TabIndex        =   3
      Top             =   1560
      Width           =   1335
   End
   Begin VB.ComboBox TXTSTS 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      ItemData        =   "FRMCHQ.frx":0008
      Left            =   4680
      List            =   "FRMCHQ.frx":001B
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2760
      Width           =   2055
   End
   Begin VB.TextBox TXTAMT 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   465
      Left            =   1680
      MaxLength       =   150
      TabIndex        =   5
      Top             =   2760
      Width           =   2055
   End
   Begin VB.ComboBox TXTDEBR 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      ItemData        =   "FRMCHQ.frx":004A
      Left            =   8520
      List            =   "FRMCHQ.frx":004C
      TabIndex        =   10
      Top             =   2760
      Width           =   5895
   End
   Begin VB.ComboBox TXTDEBA 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      ItemData        =   "FRMCHQ.frx":004E
      Left            =   8520
      List            =   "FRMCHQ.frx":0064
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   2160
      Width           =   5895
   End
   Begin VB.ComboBox TXTDRBR 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      ItemData        =   "FRMCHQ.frx":0084
      Left            =   8520
      List            =   "FRMCHQ.frx":0086
      TabIndex        =   8
      Top             =   1560
      Width           =   5895
   End
   Begin VB.ComboBox TXTDRBA 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      ItemData        =   "FRMCHQ.frx":0088
      Left            =   8520
      List            =   "FRMCHQ.frx":008A
      TabIndex        =   7
      Top             =   960
      Width           =   5895
   End
   Begin VB.ComboBox TXTTP 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      ItemData        =   "FRMCHQ.frx":008C
      Left            =   1680
      List            =   "FRMCHQ.frx":009C
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1560
      Width           =   735
   End
   Begin VB.TextBox TXTSLNO 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   465
      Left            =   1680
      TabIndex        =   0
      Top             =   960
      Width           =   2055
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
      Left            =   7680
      MaskColor       =   &H00C0C0FF&
      Picture         =   "FRMCHQ.frx":00B1
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3360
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
      Left            =   6480
      MaskColor       =   &H00E0E0E0&
      Picture         =   "FRMCHQ.frx":07B3
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3360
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
      Left            =   5280
      MaskColor       =   &H00E0E0E0&
      Picture         =   "FRMCHQ.frx":0EB5
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3360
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
      Left            =   8880
      MaskColor       =   &H00C0C0FF&
      Picture         =   "FRMCHQ.frx":15B7
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   3360
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid GRID 
      Height          =   5055
      Left            =   120
      TabIndex        =   16
      Top             =   4320
      Width           =   14295
      _ExtentX        =   25215
      _ExtentY        =   8916
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777152
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   22
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Calibri"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Calibri"
         Size            =   11.25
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
      Left            =   10080
      Picture         =   "FRMCHQ.frx":1CB9
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   3360
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker TXTDT 
      Height          =   615
      Left            =   16440
      TabIndex        =   25
      Top             =   3000
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   1085
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   150601729
      CurrentDate     =   41039
   End
   Begin MSComCtl2.DTPicker TXTCHQDT 
      Height          =   465
      Left            =   4680
      TabIndex        =   1
      Top             =   960
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   820
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   150601729
      CurrentDate     =   41039
   End
   Begin VB.Label LBLNAM 
      BackStyle       =   0  'Transparent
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
      Height          =   375
      Left            =   3960
      TabIndex        =   34
      Top             =   1680
      Width           =   2775
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "AC NO. :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   5
      Left            =   420
      TabIndex        =   33
      Top             =   1560
      Width           =   1110
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "STS :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   16
      Left            =   3840
      TabIndex        =   32
      Top             =   2760
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "AMOUNT :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   15
      Left            =   120
      TabIndex        =   31
      Top             =   2760
      Width           =   1410
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "BRANCH :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   11
      Left            =   7080
      TabIndex        =   30
      Top             =   2760
      Width           =   1290
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DEPOSIT :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   9
      Left            =   7080
      TabIndex        =   29
      Top             =   2160
      Width           =   1275
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "BRANCH :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   7
      Left            =   7080
      TabIndex        =   28
      Top             =   1560
      Width           =   1290
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DRAWEE :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   2
      Left            =   7080
      TabIndex        =   27
      Top             =   960
      Width           =   1320
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CHQ :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   6
      Left            =   3840
      TabIndex        =   26
      Top             =   960
      Width           =   735
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CHQ NO. :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   4
      Left            =   240
      TabIndex        =   24
      Top             =   2160
      Width           =   1320
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "SL NO. :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   18
      Left            =   495
      TabIndex        =   23
      Top             =   960
      Width           =   1035
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "CHEQUE ENTRY"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Index           =   0
      Left            =   4320
      TabIndex        =   22
      Top             =   120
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
      TabIndex        =   21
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
      TabIndex        =   20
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
      TabIndex        =   19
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
      TabIndex        =   18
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
      TabIndex        =   17
      Top             =   1320
      Visible         =   0   'False
      Width           =   1275
   End
End
Attribute VB_Name = "FRMCHQ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CMDCLEAR_Click()
Call CLR
Call SLNO
End Sub

Private Sub CmdDel_Click()
On Local Error Resume Next
Dim rr As rdoResultset
If MsgBox("Are You Sure !! Continue !!", vbYesNo) = vbNo Then Exit Sub
Set rr = RCC.OpenResultset("DELETE from CHQ WHERE SLNO=" & Val(TXTSLNO.Text))
Call CALLGRID
Call CLR
Call SLNO

End Sub

Private Sub CMDJC_Click()

End Sub

Private Sub CMDMOD_Click()
On Local Error Resume Next
Dim rr As rdoResultset
If MsgBox("Updated Only Claim Status Only", vbYesNo) = vbNo Then Exit Sub
Set rr = RCC.OpenResultset("UPDATE CHQ SET STS='" & Trim(TXTSTS.Text) & "',USR='" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "' WHERE SLNO=" & Val(TXTSLNO.Text))
If TXTSTS <> "UNCLAIM" Then Set rr = RCC.OpenResultset("UPDATE CHQ SET CBDT='" & NWDT & "' WHERE SLNO=" & Val(TXTSLNO.Text))

Call CALLGRID
Call CLR
Call SLNO

End Sub

Private Sub CMDREPORT_Click()

End Sub

Private Sub CMDSAV_Click()
On Local Error Resume Next


If Trim(LBLNAM.Caption) = "" Or Val(txtamt.Text) = 0 Or Val(TXTAC.Text) = 0 Or Trim(TXTCHQNO.Text) = "" Or Trim(TXTDRBA.Text) = "" Or Trim(TXTDRBR.Text) = "" Or Trim(TXTDEBR.Text) = "" Then Exit Sub

If Len(Trim(TXTCHQNO.Text)) <> 6 Then MsgBox "CHEQUE NUMBER 6 DIGIT ONLY ACCEPTED. NOT SAVED", 16: Exit Sub

Dim rr As rdoResultset
Dim RRI As rdoResultset
If MsgBox("Are You Sure !! Continue !!", vbYesNo) = vbNo Then Exit Sub

Set rr = RCC.OpenResultset("select nvl(max(SLNO),0) as AC1 from CHQ WHERE chqno='" & Trim(TXTCHQNO.Text) & "'")
If Val(rr!AC1) > 0 Then MsgBox "THIS CHEQUE NUMBER ALREADY SAVED.", 16: Exit Sub

Set rr = RCC.OpenResultset("select nvl(max(SLNO),0) as AC1 from CHQ WHERE slno=" & Val(TXTSLNO.Text))
If Val(rr!AC1) > 0 Then MsgBox "THIS ENTRY ALREADY SAVED. PLEASE CLICK MODIFY", 16: Exit Sub
'End If
'SLNO
Set RRI = RCC.OpenResultset("INSERT INTO CHQ VALUES(" & Val(TXTSLNO.Text) & ",'" & TXTDT.Value & "','" & TXTTP.Text & "'," & Val(TXTAC.Text) & ",'" & TXTCHQDT.Value & "','" & Trim(LBLNAM.Caption) & "','" & Trim(TXTCHQNO.Text) & "'," & Val(txtamt.Text) & ",'" & Trim(TXTSTS.Text) & "','" & Trim(TXTDRBA.Text) & "','" & Trim(TXTDRBR.Text) & "','" & Trim(TXTDEBA.Text) & "','" & Trim(TXTDEBR.Text) & "','','" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "')")
Call CALLGRID
Call CLR
Call SLNO
End Sub
Private Sub CLR()
On Local Error Resume Next
TXTDT.Value = Format(Now, "DD-MMM-YY")
LBLNAM.Caption = ""
TXTCHQNO.Text = ""
txtamt.Text = ""
TXTDRBA.Text = ""
TXTDRBR.Text = ""
CMDMOD.Enabled = False
CMDDEL.Enabled = False
End Sub

Private Sub Form_Load()
On Local Error Resume Next
Call MDL.rdoconn
'If Val(LGEX) = 1 Then
'Exit Sub
'End If

Call SLNO
TXTTP.Text = "MF"

TXTDRBAGotFocus
TXTDRBRGotFocus
'TXTDEBAGotFocus
TXTDEBRGotFocus
TXTCHQNOGotFocus
TXTDEBA.Text = "IOB"
TXTDEBR.Text = "UTHUKKOTTAI"
TXTDT.Value = Format(Now, "DD-MMM-YY")
TXTCHQDT.Value = Format(Now, "DD-MMM-YY")
TXTSTS.Text = "UNCLAIM"
Call CALLGRID

End Sub
Private Sub SLNO()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("select nvl(max(SLNO),0)+1 as SLNO1 from CHQ ")
TXTSLNO.Text = rr("SLNO1")
End Sub
Function CALLGRID()
On Local Error Resume Next
CMD.ActiveConnection = de.cn
CMD.CommandText = "SELECT DT,CHQNO,CHQDT,TP,AC,NAM,AMT,STS,DRBA,DEBA,SLNO from CHQ WHERE STS='UNCLAIM' OR STS='BOUNCE' OR STS='DEPOSIT' ORDER  BY SLNO DESC "
'CMD.CommandText = "SELECT SLNO AS IDLNO,USR,TYP,ACNO,NAM,TIM,PAYSTS,PAYTIM,PAYUSER,PAYTIM from CHQ WHERE SANUSR='" & TXTSANUSR.Text & "' AND PAYSTS='NO' AND DAT='" & TXTDT.VALUE & "' ORDER BY SLNO DESC "

CMD.CommandType = adCmdText

    Set GRID.DataSource = CMD.Execute
    GRID.Refresh
    GRID.Columns(0).Width = 1250
    GRID.Columns(1).Width = 1000
    GRID.Columns(2).Width = 1250
    GRID.Columns(3).Width = 500
    GRID.Columns(4).Width = 1000
    GRID.Columns(5).Width = 2200
    GRID.Columns(6).Width = 1000
    GRID.Columns(7).Width = 1000
    GRID.Columns(8).Width = 1000
    GRID.Columns(9).Width = 2500
    GRID.Columns(10).Width = 1000

End Function

Private Sub GRID_DblClick()
On Local Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Set rr = RCC.OpenResultset("select * from CHQ where SLNO='" & Trim(GRID.Columns("SLNO").Text) & "' ")
TXTSLNO.Text = rr!SLNO
TXTDT.Value = Format(rr!DT, "DD-MMM-YY")
TXTCHQDT.Value = Format(rr!CHQdt, "DD-MMM-YY")
LBLNAM.Caption = rr!NAM
TXTCHQNO.Text = rr!CHQNO
txtamt.Text = rr!AMT
TXTSTS.Text = rr!STS
TXTDRBA.Text = rr!DRBA
TXTDRBR.Text = rr!DRBR
TXTDEBA.Text = rr!DEBA
TXTDEBR.Text = rr!DEBR
TXTDEBR.Text = rr!DEBR
TXTTP.Text = rr!TP
TXTAC.Text = rr!ac
If rr!STS <> "CLAIMED" Then
CMDMOD.Enabled = True
CMDDEL.Enabled = True
End If
End Sub


Private Sub QuitButton_Click()
Unload Me
End Sub


Private Sub TXTAMT_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTBILLNO_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If
End Sub

Private Sub TXTAC_LostFocus()
On Local Error Resume Next
LBLNAM.Caption = ""
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT HNAME FROM NEWENTRY WHERE (STS='T' OR BAL>0) AND TYPE='" & TXTTP.Text & "' AND ACNO=" & Val(TXTAC.Text))
LBLNAM.Caption = rr!HNAME

End Sub

Private Sub TXTCHQNO_KeyPress(KeyAscii As Integer)
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTAC_GotFocus()
On Local Error Resume Next
TXTAC.Tag = TXTAC.Text
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT ACNO FROM NEWENTRY WHERE TYPE='" & TXTTP.Text & "' AND (STS='T' OR BAL>0)  ORDER BY ACNO")
TXTAC.CLEAR
Do
TXTAC.AddItem rr!ACNO
rr.MoveNext
Loop Until rr.EOF
TXTAC.Text = TXTAC.Tag

End Sub
Private Sub TXTDRBAGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT DRBA FROM CHQ ORDER BY DRBA")
'TXTDRBA.CLEAR
Do
TXTDRBA.AddItem rr!DRBA
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub TXTDRBRGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT DRBR FROM CHQ ORDER BY DRBR")
'TXTDRBR.CLEAR
Do
TXTDRBR.AddItem rr!DRBR
rr.MoveNext
Loop Until rr.EOF

End Sub
Private Sub TXTDEBAGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT DEBA FROM CHQ ORDER BY DEBA")
'TXTDEBA.CLEAR
Do
TXTDEBA.AddItem rr!DEBA
rr.MoveNext
Loop Until rr.EOF

End Sub
Private Sub TXTDEBRGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT DEBR FROM CHQ ORDER BY DEBR")
'TXTDEBR.CLEAR
Do
TXTDEBR.AddItem rr!DEBR
rr.MoveNext
Loop Until rr.EOF

End Sub
Private Sub TXTCHQNOGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT CHQNO FROM CHQ ORDER BY CHQNO")
'TXTCHQNO.CLEAR
Do
TXTCHQNO.AddItem rr!CHQNO
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub TXTSTS_gotfocus()
Dim CDT As Date, NDT As Date
CDT = Format(TXTCHQDT.Value, "DD-MMM-YY")
NDT = Format(Now, "DD-MMM-YY")
TXTSTS.Locked = True
If CDT <= NDT Then TXTSTS.Locked = False

'If CDT = NDT Then TXTSTS.Locked = True
'If CDT < NDT Then TXTSTS.Locked = False

End Sub


