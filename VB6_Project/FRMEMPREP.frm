VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDatGrd.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form FRMEMPREP 
   BackColor       =   &H00C0C0C0&
   Caption         =   "EMP "
   ClientHeight    =   9045
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12240
   LinkTopic       =   "Form1"
   ScaleHeight     =   9045
   ScaleWidth      =   12240
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame3 
      BackColor       =   &H00E0E0E0&
      Height          =   975
      Left            =   8160
      TabIndex        =   22
      Top             =   3480
      Width           =   4335
      Begin VB.CommandButton COMOK 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&OK"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         MaskColor       =   &H00808080&
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton COMEXTI 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&EXIT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1680
         MaskColor       =   &H00808080&
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&REPORT"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3000
         MaskColor       =   &H00808080&
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      Height          =   1815
      Left            =   480
      TabIndex        =   21
      Top             =   3000
      Width           =   6975
      Begin VB.TextBox TXTPAY 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1920
         TabIndex        =   25
         Top             =   360
         Width           =   1695
      End
      Begin VB.TextBox TXTBAL 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   4800
         TabIndex        =   24
         Top             =   360
         Width           =   1695
      End
      Begin VB.TextBox TXTREC 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1920
         TabIndex        =   23
         Top             =   960
         Width           =   1695
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL ADVANCE :"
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
         Left            =   0
         TabIndex        =   28
         Top             =   360
         Width           =   1890
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "BALANCE :"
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
         Left            =   3720
         TabIndex        =   27
         Top             =   360
         Width           =   1080
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL RETURN :"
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
         TabIndex        =   26
         Top             =   960
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      ForeColor       =   &H00000000&
      Height          =   2055
      Left            =   480
      TabIndex        =   8
      Top             =   840
      Width           =   14415
      Begin VB.TextBox TXTDECDEC 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   8400
         TabIndex        =   30
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox TXTSALBAL 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   8400
         TabIndex        =   29
         Top             =   1320
         Width           =   1695
      End
      Begin VB.ComboBox TXTNO 
         Height          =   315
         Left            =   1080
         TabIndex        =   1
         Top             =   120
         Width           =   1215
      End
      Begin VB.ComboBox TXTTYPE 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         ItemData        =   "FRMEMPREP.frx":0000
         Left            =   840
         List            =   "FRMEMPREP.frx":000D
         TabIndex        =   2
         Top             =   840
         Width           =   2175
      End
      Begin VB.TextBox TXTNAME 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3120
         TabIndex        =   16
         Top             =   120
         Width           =   3735
      End
      Begin VB.TextBox TXTDETAIL 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   4200
         TabIndex        =   3
         Top             =   840
         Width           =   1695
      End
      Begin VB.TextBox TXTAMT 
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   4200
         TabIndex        =   4
         Top             =   1440
         Width           =   1695
      End
      Begin MSMask.MaskEdBox TXTMOBILE 
         Height          =   375
         Left            =   10920
         TabIndex        =   10
         Top             =   120
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   661
         _Version        =   393216
         ForeColor       =   4194304
         PromptInclude   =   0   'False
         MaxLength       =   45
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#############################################"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TXTDOB 
         Height          =   375
         Left            =   8520
         TabIndex        =   18
         Top             =   120
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         ForeColor       =   4194304
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##-???-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TXTDAT 
         Height          =   375
         Left            =   840
         TabIndex        =   19
         Top             =   1440
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         ForeColor       =   4194304
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##-???-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SALARY DEDECTION :"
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
         Left            =   6120
         TabIndex        =   32
         Top             =   840
         Width           =   2205
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SALARY BALANCE :"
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
         Left            =   6240
         TabIndex        =   31
         Top             =   1440
         Width           =   1935
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   12720
         Y1              =   720
         Y2              =   720
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DATE OF BIRTH :"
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
         Left            =   6840
         TabIndex        =   17
         Top             =   120
         Width           =   1695
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NAME :"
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
         Left            =   2400
         TabIndex        =   15
         Top             =   120
         Width           =   735
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DETAILS :"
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
         Left            =   3120
         TabIndex        =   14
         Top             =   960
         Width           =   990
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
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
         Left            =   120
         TabIndex        =   13
         Top             =   1440
         Width           =   675
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT :"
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
         Left            =   3120
         TabIndex        =   12
         Top             =   1440
         Width           =   1065
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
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
         Left            =   120
         TabIndex        =   11
         Top             =   960
         Width           =   615
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "MOBILE :"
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
         Left            =   9960
         TabIndex        =   0
         Top             =   120
         Width           =   915
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00404040&
         BackStyle       =   0  'Transparent
         Caption         =   "REG NO :"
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
         TabIndex        =   9
         Top             =   120
         Width           =   900
      End
   End
   Begin MSDataGridLib.DataGrid DG 
      Height          =   4680
      Left            =   240
      TabIndex        =   20
      Top             =   5040
      Width           =   12675
      _ExtentX        =   22357
      _ExtentY        =   8255
      _Version        =   393216
      BackColor       =   14737632
      ForeColor       =   4210752
      HeadLines       =   1
      RowHeight       =   19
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
   Begin VB.Label LBLTME 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFC0&
      Height          =   495
      Left            =   10680
      TabIndex        =   7
      Top             =   120
      Width           =   1695
   End
   Begin VB.Label LBLDATE 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFC0&
      Height          =   495
      Left            =   2040
      TabIndex        =   6
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "EMPLOYEE"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   5280
      TabIndex        =   5
      Top             =   120
      Width           =   4215
   End
End
Attribute VB_Name = "FRMEMPREP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub COMEXTI_Click()
Unload Me

End Sub

Private Sub Command1_Click()
FRMEMPREP.Show

End Sub

Private Sub COMOK_Click()
Call MDL.rdoconn
Dim RR As rdoResultset
Set RR = RCC.OpenResultset("INSERT INTO EMPY VALUES(" & TXTNO.Text & ",'" & TXTNAME.Text & "'," & TXTMOBILE.Text & ",'" & TXTTYPE.Text & "'," & TXTAMT.Text & ",'" & TXTDAT.Text & "','" & TXTDETAIL.Text & "'," & TXTREC.Text & "," & TXTPAY.Text & "," & TXTBAL.Text & ",'" & Format(TXTDOB.Text, "DD-MMM-YY") & "'," & TXTSALBAL.Text & "," & TXTDECDEC.Text & ")")
Call grid
Call CLR

End Sub

Private Sub Form_Load()
On Error Resume Next
Dim RR As rdoResultset
Call MDL.rdoconn
Set RR = RCC.OpenResultset("SELECT DISTINCT NO FROM EMPLOYEE ORDER BY NO")
Do
TXTNO.AddItem RR("NO")
RR.MoveNext
Loop Until RR.EOF
LBLDATE.Caption = Format(Now, "dd-mmm-yy")
LBLTME.Caption = Format(Now, "hh:mm:ss am/pm")
TXTDAT.Text = Format(Now, "DD-MMM-YY")


End Sub

Private Sub TXTAMT_LostFocus()
Call cal
End Sub
Private Sub cal()

Dim RR1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3 As rdoResultset

Set RR1 = RCC.OpenResultset("select sum(AMT) as rec from empy where no=" & Val(TXTNO.Text) & " and type='RETURN'")
If RR1("rec") <> "" Then
TXTREC.Text = RR1("rec")
Else
TXTREC.Text = 0
End If

Set rr2 = RCC.OpenResultset("select sum(AMT) as pay from empy where no=" & Val(TXTNO.Text) & "  and type='ADVANCE'")
If rr2("pay") <> "" Then
TXTPAY.Text = rr2("pay")
Else
TXTPAY.Text = 0
End If

Set RR3 = RCC.OpenResultset("select sum(AMT) as pay from empy where no=" & Val(TXTNO.Text) & "  and type='SALARY'")
'If rr3("DECDEC") <> "" Then
'TXTDECDEC.Text = rr3("DECDEC")
'Else
'TXTDECDEC.Text = 0
'End If


If TXTSALBAL.Text = "SALARY" Then
TXTSALBAL.Text = Val(TXTAMT.Text) - Val(TXTDECDEC.Text)
ElseIf TXTTYPE.Text = "ADVANCE" Then
TXTPAY.Text = Val(TXTPAY.Text) + Val(TXTAMT.Text)
ElseIf TXTTYPE.Text = "RETURN" Then
TXTREC.Text = Val(TXTREC.Text) + Val(TXTAMT.Text)
End If


TXTBAL.Text = Val(TXTPAY.Text) - Val(TXTREC.Text)


Call grid
End Sub

Private Sub TXTDECDEC_LostFocus()
TXTSALBAL.Text = Val(TXTAMT.Text) - Val(TXTDECDEC.Text)
Call cal
End Sub

Private Sub TXTNO_LostFocus()
On Error Resume Next
Dim RR As rdoResultset
Dim RR1 As rdoResultset
Dim rr2 As rdoResultset
Dim RR3 As rdoResultset

Set RR = RCC.OpenResultset("SELECT * FROM EMPLOYEE WHERE NO='" & TXTNO.Text & "'")
TXTDOB.Text = Format(RR("DOB"), "dd-mmm-yy")
TXTNAME.Text = RR("NAME")
TXTMOBILE.Text = RR("MOBILENO")
Call cal
End Sub

Private Sub grid()
Dim STR As String
STR = "SELECT TYPE,DETAIL,AMT,REC,BAL,DOB FROM EMPY WHERE NO='" & TXTNO.Text & "' ORDER BY NAME"
CMD.CommandText = STR
Set DG.DataSource = CMD.Execute
DG.Refresh
End Sub
Private Sub CLR()
TXTNO.Text = ""
TXTNAME.Text = ""
TXTDOB.Text = "__-___-__"
TXTDETAIL.Text = ""
TXTAMT.Text = ""
TXTREC.Text = ""
TXTPAY.Text = ""
TXTBAL.Text = ""
TXTSALBAL.Text = ""
TXTDECDEC.Text = ""
TXTNO.SetFocus
End Sub

Private Sub TXTREC_LostFocus()
TXTBAL.Text = Val(TXTPAY.Text) - Val(TXTREC.Text)
Call cal

End Sub


