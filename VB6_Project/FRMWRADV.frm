VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FRMWRADV 
   BackColor       =   &H00C0FFFF&
   Caption         =   "WORKER ADVANCE / RETURN ENTRY"
   ClientHeight    =   9750
   ClientLeft      =   60
   ClientTop       =   1155
   ClientWidth     =   15240
   ScaleHeight     =   14464.11
   ScaleMode       =   0  'User
   ScaleWidth      =   43567.31
   WindowState     =   2  'Maximized
   Begin VB.OptionButton OPTADVRET 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Advance &Return"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12120
      TabIndex        =   3
      Top             =   720
      Width           =   2895
   End
   Begin VB.OptionButton OPTADV 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Advance"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10200
      TabIndex        =   2
      Top             =   720
      Width           =   1815
   End
   Begin MSComCtl2.DTPicker TXTDAT 
      Height          =   495
      Left            =   5280
      TabIndex        =   14
      Top             =   720
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   873
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   164560897
      CurrentDate     =   41039
   End
   Begin VB.CommandButton CMDREP 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&REPORT"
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
      Left            =   10320
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   1920
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.ComboBox TXTNAM 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      ItemData        =   "FRMWRADV.frx":0000
      Left            =   2400
      List            =   "FRMWRADV.frx":0002
      TabIndex        =   0
      Top             =   1320
      Width           =   3975
   End
   Begin VB.TextBox TXTAMT 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   11160
      MaxLength       =   50
      TabIndex        =   4
      Top             =   1320
      Width           =   1095
   End
   Begin VB.CommandButton CMDED 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&EDIT"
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
      Left            =   12720
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1920
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton CMDDEL 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&DELETE"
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
      Left            =   13920
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1920
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton CMDCLR 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&CLEAR"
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
      Left            =   9120
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1920
      Width           =   1095
   End
   Begin VB.CommandButton CMDEX 
      BackColor       =   &H00C0E0FF&
      Caption         =   "E&XIT"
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
      Left            =   11520
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   1920
      Width           =   1095
   End
   Begin VB.TextBox TXTDET 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   2400
      MaxLength       =   30
      TabIndex        =   1
      Top             =   1920
      Width           =   5055
   End
   Begin VB.TextBox TXTLNNO2 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   16200
      TabIndex        =   18
      Top             =   120
      Width           =   2055
   End
   Begin VB.TextBox TXTSLNO 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   2400
      TabIndex        =   12
      Top             =   720
      Width           =   1695
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Command3"
      Height          =   855
      Left            =   9720
      TabIndex        =   13
      Top             =   12960
      Visible         =   0   'False
      Width           =   1575
   End
   Begin MSDataGridLib.DataGrid DG 
      Height          =   7575
      Left            =   360
      TabIndex        =   11
      Top             =   2640
      Width           =   18375
      _ExtentX        =   32411
      _ExtentY        =   13361
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   12640511
      ForeColor       =   12582912
      HeadLines       =   1
      RowHeight       =   24
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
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
            ColumnWidth     =   2657.96
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2487.786
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton CMDSAV 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&SAVE"
      Default         =   -1  'True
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
      Left            =   7920
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1920
      Width           =   1095
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "New Bal:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   12360
      TabIndex        =   27
      Top             =   1320
      Width           =   1455
   End
   Begin VB.Label LBLNBAL 
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   13920
      TabIndex        =   26
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Adv / Ret :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   8160
      TabIndex        =   25
      Top             =   720
      Width           =   1815
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Amt:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   9960
      TabIndex        =   24
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label LBLBAL 
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   9120
      TabIndex        =   23
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label LBLEMPID 
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   6600
      TabIndex        =   22
      Top             =   1320
      Width           =   855
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Old Bal:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   7680
      TabIndex        =   21
      Top             =   1320
      Width           =   1455
   End
   Begin VB.Label Label13 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Details :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   480
      TabIndex        =   20
      Top             =   1920
      Width           =   1815
   End
   Begin VB.Label Label15 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Emp Name :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   120
      TabIndex        =   19
      Top             =   1320
      Width           =   2175
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "WORKER ADVANCE / RETURN ENTRY"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4560
      TabIndex        =   17
      Top             =   0
      Width           =   7695
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Serial No :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   240
      TabIndex        =   16
      Top             =   720
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Date :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   4320
      TabIndex        =   15
      Top             =   720
      Width           =   975
   End
End
Attribute VB_Name = "FRMWRADV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim BMA
Private Sub CMDCLR_Click()
TXTDAT.Value = Format(Now, "DD-MMM-YYYY")
'LBLEMPID.Text = ""
'TXTNAM.Caption = ""
TXTDET.Text = ""
TXTAMT.Text = ""

'OPTADV.Enabled = True
'OPTADVRET.Enabled = True
Call SLNO
Call GRID
TXTNAM.SetFocus
End Sub

Private Sub CmdDel_Click()
On Local Error Resume Next
Dim rr As rdoResultset
Dim R2 As rdoResultset
Dim i, A
i = MsgBox("SURE DELETE", vbYesNo)
If i = vbYes Then
Set rr = RCC.OpenResultset("delete from WRADV where SLNO=" & Val(txtslno.Text))
    If OPTADV.Value = True Then
    Set R2 = RCC.OpenResultset("delete from DAYBOOK where acno= " & Val(txtslno.Text) & " and lno= " & Val(txtslno.Text) & " AND BILLNO=" & Val(txtslno.Text) & " AND ACHEAD ='EMP ADVANCE A/C' AND BOOKMARK='EMPADV'  ")
    'Set R2 = RcC.OpenResultset("delete from DAYBOOK where acno= " & Val(TXTSLNO.Text) & " and lno= " & Val(TXTSLNO.Text) & " AND BILLNO=" & Val(TXTSLNO.Text) & " AND ACHEAD ='EMP ADVANCE A/C' AND BOOKMARK='EMPADVRET' ")
    ElseIf OPTADVRET.Value = True Then
    Set R2 = RCC.OpenResultset("delete from DAYBOOK where acno= " & Val(txtslno.Text) & " and lno= " & Val(txtslno.Text) & " AND BILLNO=" & Val(txtslno.Text) & " AND ACHEAD ='EMP ADVANCE A/C' AND BOOKMARK='EMPADVRET' ")
    End If
    A = Val(txtslno.Text)
Call CMDCLR_Click
txtslno.Text = Val(A)
MsgBox "DELETED"
Else
End If
'ERR: If ERR Then
'MsgBox ERR.Description
'Resume Next
'End If
End Sub

Private Sub CMDed_Click()
On Local Error Resume Next
'Dim DAT
'For J = 1 To Len(TXTDAT.Value)
'DAT = Mid(TXTDAT.Value, J, 1)
'If DAT = "_" Then
'MsgBox "Check Date Format. Date Format is DD/MON/YYYY"
'Exit Sub
'End If
'next j
Dim rr As rdoResultset
Dim R2 As rdoResultset
Dim i
i = MsgBox("SURE UPDATE", vbYesNo)
If i = vbYes Then
    If OPTADV.Value = True Then
    ADV = Val(TXTAMT.Text)
    ADVRET = 0
    Set R2 = RCC.OpenResultset("update daybook set name='" & Trim(TXTNAM.Text) & "',receipt=0,payment=" & Val(TXTAMT.Text) & " where acno= " & Val(txtslno.Text) & " and lno= " & Val(txtslno.Text) & " AND ACHEAD ='EMP ADVANCE A/C' AND BOOKMARK='EMPADV'")
    ElseIf OPTADVRET.Value = True Then
    ADV = 0
    ADVRET = Val(TXTAMT.Text)
    Set R2 = RCC.OpenResultset("update daybook set name='" & Trim(TXTNAM.Text) & "',receipt=" & Val(TXTAMT.Text) & ",payment=0 where acno= " & Val(txtslno.Text) & " and lno= " & Val(txtslno.Text) & "  AND ACHEAD ='EMP ADVANCE A/C' AND BOOKMARK='EMPADVRET'")
    End If
Set rr = RCC.OpenResultset("update WRADV set DAT='" & TXTDAT.Value & "',empid='" & Trim(LBLEMPID.Caption) & "',nam='" & Trim(TXTNAM.Text) & "',adv=" & Val(ADV) & ",advret=" & Val(ADVRET) & " where SLNO=" & Val(txtslno.Text))
Call CMDCLR_Click
MsgBox "UPDATED"
Else
End If
'ERR: If ERR Then
'MsgBox ERR.Description
'Resume Next
'End If
End Sub

Private Sub CMDEX_Click()
Unload Me
End Sub

Private Sub cmdrep_Click()
On Local Error Resume Next
'CMD.CommandText = "select * from WRADV ORDER BY SLNO"
'
'Set RPTWRADV.DataSource = CMD.Execute
'RPTWRADV.Sections(2).Controls("LBLFDT").Caption = ""
'RPTWRADV.Sections(2).Controls("LBLTDT").Caption = ""
'RPTWRADV.Show
FRMWRADVREP.Show
End Sub

Private Sub CMDSAV_Click()
On Local Error Resume Next
Dim DAT, ADV, ADVRET
'For J = 1 To Len(TXTDAT.Value)
'DAT = Mid(TXTDAT.Value, J, 1)
'If DAT = "_" Then
'MsgBox "Check Date Format. Date Format is DD/MON/YYYY"
'Exit Sub
'End If
'next j
Dim rr As rdoResultset
Dim R1 As rdoResultset
Dim R2 As rdoResultset
Dim R3 As rdoResultset
If Val(LBLEMPID.Caption) = 0 Then Exit Sub
Set R1 = RCC.OpenResultset("select max(SLNO) as SLNO1 from WRADV where SLNO = " & Val(txtslno.Text))
If R1("SLNO1") <> "" Then
Exit Sub
End If
Dim i
i = MsgBox("SURE SAVE", vbYesNo)
If i = vbNo Then Exit Sub
    If OPTADV.Value = True Then
    Set RR3 = RCC.OpenResultset("select NVL(max(Slno),0)+1 as ma from repbill11 where type='VOU'")
    BMA = RR3("MA")
    ADV = Val(TXTAMT.Text)
    ADVRET = 0
    Set R2 = RCC.OpenResultset("insert into dayBOOK values(" & Val(LBLEMPID.Caption) & ",'ADVANCE'," & Val(txtslno.Text) & ",'" & Trim(TXTNAM.Text) & "'," & Val(RR3!MA) & ",0," & Val(TXTAMT.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & Trim(TXTDET.Text) + " Advance" & "','" & TXTDAT.Value & "','EMP ADVANCE A/C','EMPADV','" & SYSNAM & "')")
    LBLBAL.Caption = Val(LBLBAL.Caption) + Val(TXTAMT.Text)

    Set rr = RCC.OpenResultset("UPDATE REPBILL11 SET SLNO=" & RR3!MA & " WHERE TYPE='VOU'")
    formcoin.txtmainamt.Text = Val(TXTAMT.Text)
    formcoin.RP.Caption = "Payment"
    formcoin.TXTNAME.Text = "payment"
   ' Call callprint
   Call VOUPRN

    ElseIf OPTADVRET.Value = True Then
    Set RR3 = RCC.OpenResultset("select NVL(max(Slno),0)+1 as ma from repbill11 where type='BMISS'")
    BMA = RR3("MA")
    ADV = 0
    ADVRET = Val(TXTAMT.Text)
    Set R2 = RCC.OpenResultset("insert into dayBOOK values(" & Val(LBLEMPID.Caption) & ",'ADVANCE'," & Val(txtslno.Text) & ",'" & Trim(TXTNAM.Text) & "'," & Val(RR3!MA) & "," & Val(TXTAMT.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & Trim(TXTDET.Text) + " Return" & "','" & TXTDAT.Value & "','EMP ADVANCE A/C','EMPADVRET','" & SYSNAM & "')")
    LBLBAL.Caption = Val(LBLBAL.Caption) - Val(TXTAMT.Text)

    Set rr = RCC.OpenResultset("UPDATE REPBILL11 SET SLNO=" & RR3!MA & " WHERE TYPE='VOU'")
    formcoin.txtmainamt.Text = Val(TXTAMT.Text)
    formcoin.RP.Caption = "Receipt"
    formcoin.TXTNAME.Text = "receipt"
    'Call callprintcb
    Call BILPRN
    End If
Set rr = RCC.OpenResultset("insert into WRADV values(" & Val(txtslno.Text) & ",'" & TXTDAT.Value & "','" & Trim(LBLEMPID.Caption) & "','" & Trim(TXTNAM.Text) & "','" & Trim(TXTDET.Text) & "'," & Val(ADV) & "," & Val(ADVRET) & "," & Val(LBLNBAL.Caption) & ",'" & Trim(fmlogin.txtUser.Text) + " " + Trim(Format(Now, "HH:MM")) & "')")
formcoin.txttype.Text = "EMP ADVANCE"
formcoin.txtacno.Text = LBLEMPID.Caption
formcoin.txtpar.Text = TXTNAM.Text

Call CMDCLR_Click

'MsgBox "SAVED"
formcoin.Show

'ERR: If ERR Then
'MsgBox ERR.Description
'Resume Next
'End If
End Sub
Private Sub VOUPRN()
VOUACNO = " EMPID  " & LBLEMPID.Caption
VOUAMOUNT = Val(TXTAMT.Text)
VOUNAME = TXTNAM.Text
VOUPAR = TXTDET.Text
VOUTYPE = "EMP ADV A/C"
VOUDATE = Format(Now, "DD-mmm-yyyy")
VOUADDR = ""
Call VOUBILL.PRN
End Sub
Private Sub BILPRN()
BILLACNO = " EMPID  " & LBLEMPID.Caption
BILLAMT = Val(TXTAMT.Text)
BILLNAME = TXTNAM.Text
BILLPAR = TXTDET.Text
BILLTYPE = "EMP ADV A/C"
BILLDATE = Format(Now, "DD-mmm-yyyy")
BILLADDR = ""
Call VOUBILL.PRNBILL
End Sub
Private Sub callprint()
On Local Error Resume Next
'billamt = 0
'billamt = Val(TXTAMT.Text)
'Call MDLAMTINWORDS.amtcal
'Dim DAY As rdoResultset
'Set BI = RcC.OpenResultset("select max(Slno) as ma from repbill11 where type='VOU'")
'BMA = BI("MA") + 1

Printer.PaperSize = 134
'Printer.ScaleMode = ScaleModeConstants.vbTwips
'
'Printer.ScaleWidth = 13104
'Printer.ScaleHeight = 8640
Printer.FontName = "Times new roman"
Printer.FontSize = 16
Printer.Print "                                        RADHAMMAL TYRE RE-TREADS                         "
Printer.FontSize = 12
Printer.Print "                                                    No : 37, Nehru Bazaar, (IOB Backside) Uthukottai - 602 026      "
Printer.Print "                                                       Ph No : 044 - 27630666, 9751808001, 9171251006, 9789584828"
Printer.FontSize = 16
Printer.Print "                                                          VOUCHER                           "
Printer.FontSize = 12
Printer.Print "                                                                                                    Date : " & main.txtdate & "/" & main.TXTTIME & fmlogin.txtUser.Text
Printer.Print "============================================================================================================="
Printer.FontSize = 14
Printer.Print
Printer.Print "V.No : " & BMA & "                                                           TYPE :  EMP ADV EMPID  " & LBLEMPID.Caption & "                          "
Printer.FontSize = 12
'Printer.Print "                                                                                                              " & COMEXP.Text
Printer.Print "NAME      :" & TXTNAM.Text & "       "
Printer.Print "                                                                                                                                                            "
Printer.Print "DETAILS   :" & TXTDET.Text & "                                                                           "
Printer.Print "                                                                                                                                          "
Printer.FontSize = 16
Printer.FontBold = True
Printer.Print "Rupees   :      " & TXTAMT.Text
Printer.FontSize = 12
Printer.FontBold = False
Printer.Print "                              "
'Printer.Print "                              (" & inwords(TXTAMT.Text) & ")"
Printer.Print
Printer.Print "(Managing Director)                                                                                                                 Receiver Signature"
Printer.Print "========================================================================================================="
Printer.EndDoc
'Set DAY = RcC.OpenResultset("UPDATE REPBILL11 SET SLNO=" & BMA & " WHERE TYPE='BEC'")



End Sub
Private Sub callprintcb()
On Local Error Resume Next
'billamt = 0
'billamt = Val(TXTAMT.Text)
'Call MDLAMTINWORDS.amtcal
'Dim DAY As rdoResultset
'Set BI = RcC.OpenResultset("select max(Slno) as ma from repbill11 where type='VOU'")
'BMA = BI("MA") + 1
Dim BP
For BP = 1 To 2
Printer.PaperSize = 134
'Printer.ScaleMode = ScaleModeConstants.vbTwips
'
'Printer.ScaleWidth = 13104
'Printer.ScaleHeight = 8640
Printer.FontName = "Times new roman"
Printer.FontSize = 16
Printer.Print "                                        RADHAMMAL TYRE RE-TREADS                         "
Printer.FontSize = 12
Printer.Print "                                                    No : 37, Nehru Bazaar, (IOB Backside) Uthukottai - 602 026      "
Printer.Print "                                                       Ph No : 044 - 27630666, 9751808001, 9171251006, 9789584828"
Printer.FontSize = 16
Printer.Print "                                                          CASH BILL                           "
Printer.FontSize = 12
Printer.Print "                                                                                                    Date : " & main.txtdate.Caption & "/" & main.txtdate.Caption & fmlogin.txtUser.Text
Printer.Print "============================================================================================================="
Printer.FontSize = 14
Printer.Print
Printer.Print "B.No : " & BMA & "                                                           TYPE :  EMP ADV EMPID  " & LBLEMPID.Caption & "                          "
Printer.FontSize = 12
'Printer.Print "                                                                                                              " & COMEXP.Text
Printer.Print "NAME      :" & TXTNAM.Text & "       "
Printer.Print "                                                                                                                                                            "
Printer.Print "DETAILS   :" & TXTDET.Text & "  RETURN                                                                         "
Printer.Print "                                                                                                                                          "
Printer.FontSize = 16
Printer.FontBold = True
Printer.Print "Rupees   :      " & TXTAMT.Text
Printer.FontSize = 12
Printer.FontBold = False
Printer.Print "                              "
'Printer.Print "                              (" & inwords(TXTAMT.Text) & ")"
Printer.Print
Printer.Print "Cashier Signature                                                                                                                 Remitter Signature"
Printer.Print "========================================================================================================="
Printer.EndDoc
Next
'Set DAY = RcC.OpenResultset("UPDATE REPBILL11 SET SLNO=" & BMA & " WHERE TYPE='BEC'")


End Sub

Private Sub DG_DBLClick()
On Local Error Resume Next
'Dim RR As rdoResultset
'Set RR = RcC.OpenResultset("SELECT * FROM WRADV WHERE SLNO=" & Val(DG.Columns(0).Text) )
'TXTSLNO.Text = RR("SLNO")
'TXTDAT.Value = Format(RR("DAT"), "DD-MMM-YYYY")
'LBLEMPID.Text = RR("empid")
'Call LBLEMPID_LostFocus
'TXTDET.Text = RR("det")
'If Val(RR("adv")) = 0 Then
''OPTADVRET.Value = True
'TXTAMT.Text = RR("advret")
'ElseIf Val(RR("advret")) = 0 Then
''OPTADV.Value = True
'TXTAMT.Text = RR("adv")
'End If
'OPTADV.Enabled = False
'OPTADVRET.Enabled = False
'ERR: If ERR.Number = 6160 Or ERR.Number = 3265 Then
'Resume Next
'ElseIf ERR Then
'MsgBox ERR.Description
'Resume Next
'End If
End Sub

Private Sub Form_Load()
On Local Error Resume Next
Call MDL.rdoconn
TXTDAT.Value = Format(Now, "DD-MMM-YYYY")
OPTADV.Value = True
Call SLNO
'Call GRID
TXTEMPNAMGotFocus
'Call Admin
End Sub
Private Sub Admin()
On Local Error Resume Next
'If Val(MAIN.TXTSLNO.Text) = 1 Then
'Else
'    If LOGIN.TXTSAV.Text = "Y" Then
'    CMDSAV.Visible = True
'    Else
'    CMDSAV.Visible = False
'    End If
'    If LOGIN.TXTEDIT.Text = "Y" Then
'    CMDED.Visible = True
'    Else
'    CMDED.Visible = False
'    End If
'    If LOGIN.TXTDEL.Text = "Y" Then
'    CMDDEL.Visible = True
'    Else
'    CMDDEL.Visible = False
'    End If
'End If
End Sub
Private Sub SLNO()
On Local Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT NVL(MAX(SLNO),0) + 1 AS SLNO1 FROM WRADV")
'If RR("SLNO1") <> "" Then
txtslno.Text = rr!SLNO1
'Else
'TXTSLNO.Text = 1
'End If
'ERR: If ERR Then
'MsgBox ERR.Description
'Resume Next
'End If
End Sub
Private Sub GRID()
Dim FDT As Date
FDT = DateAdd("m", -2, DateSerial(Year(Now), Month(Now), 1))


CMD.CommandText = "select SLNO,DAT,DET,ADV,ADVRET,BAL,USR FROM WRADV WHERE EMPID=" & Val(LBLEMPID.Caption) & " AND DAT>='" & FDT & "'ORDER BY SLNO"
Set DG.DataSource = CMD.Execute
'DG.ReBind
DG.Refresh
End Sub

Private Sub TXTADDR_LostFocus()
TXTADDR.Text = StrConv(Trim(TXTADDR.Text), vbProperCase)
End Sub

Private Sub TXTCTYP_Change()

End Sub

Private Sub TXTEID_Change()

End Sub


Private Sub OPTADV_Click()
TXTAMT_LostFocus
End Sub

Private Sub OPTADVRET_Click()
TXTAMT_LostFocus
End Sub

Private Sub TXTAMT_KeyPress(KeyAscii As Integer)
On Local Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Or KeyAscii = 46 Then
Else
KeyAscii = 0
Beep
End If
'ERR: If ERR Then
'MsgBox ERR.Description
'Resume Next
'End If
End Sub

Private Sub TXTAMT_LostFocus()
CMDSAV.Enabled = True
If OPTADVRET.Value = True Then
    If Val(LBLBAL.Caption) < Val(TXTAMT.Text) Then CMDSAV.Enabled = False
End If
If OPTADV.Value = True Then
LBLNBAL.Caption = Val(LBLBAL.Caption) + Val(TXTAMT.Text)
ElseIf OPTADVRET.Value = True Then
LBLNBAL.Caption = Val(LBLBAL.Caption) - Val(TXTAMT.Text)
End If

On Local Error Resume Next
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("SELECT NVL(SUM(SAL),0) AS SL FROM EMPLOYEE WHERE SLNO=" & Val(LBLEMPID))
If Val(rr!SL) < Val(LBLNBAL) Then CMDSAV.Enabled = False

End Sub

Private Sub TXTdet_LostFocus()
TXTDET.Text = StrConv(Trim(TXTDET.Text), vbProperCase)

End Sub

Private Sub TXTEMPNAMGotFocus()
On Local Error Resume Next
Dim rr As rdoResultset

Set rr = RCC.OpenResultset("SELECT DISTINCT NAME FROM EMPLOYEE WHERE STS='T' ORDER BY NAME")
TXTNAM.CLEAR
Do
TXTNAM.AddItem rr("NAME")
rr.MoveNext
Loop Until rr.EOF

End Sub
Private Sub TXTNAM_LostFocus()
On Local Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Dim RR2 As rdoResultset
LBLEMPID.Caption = 0
Set rr = RCC.OpenResultset("SELECT * FROM empLOYEE WHERE NAME='" & Trim(TXTNAM.Text) & "'")
If rr.EOF = True Then Exit Sub
LBLEMPID.Caption = rr("SLNO")
Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(ADV)-SUM(ADVRET),0) AS BAL FROM WRADV WHERE EMPID=" & Val(LBLEMPID.Caption))
LBLBAL.Caption = Val(RR1("BAL"))
'ERR: If ERR Then
'MsgBox ERR.Description
'Resume Next
'End If
GRID
End Sub

Private Sub TXTPH_Change()

End Sub

