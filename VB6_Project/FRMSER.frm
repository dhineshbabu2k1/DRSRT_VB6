VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FRMSER 
   Caption         =   "Form1"
   ClientHeight    =   9660
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10650
   LinkTopic       =   "Form1"
   ScaleHeight     =   9660
   ScaleWidth      =   10650
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin MSDataGridLib.DataGrid DG 
      Height          =   9135
      Left            =   240
      TabIndex        =   3
      Top             =   1560
      Width           =   14775
      _ExtentX        =   26061
      _ExtentY        =   16113
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   24
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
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
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command1 
      Caption         =   "OK"
      Height          =   615
      Left            =   9840
      TabIndex        =   2
      Top             =   600
      Width           =   1335
   End
   Begin VB.TextBox TXTNAME 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   1680
      TabIndex        =   1
      Top             =   600
      Width           =   7935
   End
   Begin VB.Label TXTTYPE 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "NAME :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   360
      TabIndex        =   0
      Top             =   720
      Width           =   1095
   End
End
Attribute VB_Name = "FRMSER"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub DG_Click()
On Error Resume Next

If TXTTYPE.Caption = "MI" Then
FRMMIREC.TXTACNO.Text = dg.Columns("ACNO").Text
FRMMIREC.Show

'FRMDUEBYREC.txtacno.SetFocus

ElseIf TXTTYPE.Caption = "DUETO" Then
FRMDUETOREC.TXTACNO.Text = dg.Columns("ACNO").Text
FRMDUETOREC.Show
'FRMDUEBYREC.txtacno.SetFocus


ElseIf TXTTYPE.Caption = "DUEBY" Then
FRMDUEBYREC.TXTACNO.Text = dg.Columns("ACNO").Text
FRMDUEBYREC.Show

'FRMDUEBYREC.txtacno.SetFocus
End If
Unload Me

End Sub

Private Sub TXTNAME_KeyUp(KeyCode As Integer, Shift As Integer)
On Error Resume Next

If TXTTYPE.Caption = "MI" Then
CMD.CommandText = "SELECT NAME,ACNO,ADDR,DET,AREA,ROOT,DAT,GRNAME,GRADDR,AMT FROM MINEW WHERE NAME LIKE '" & TXTNAME.Text & "%' ORDER BY ACNO"
Set dg.DataSource = CMD.Execute
dg.Refresh

ElseIf TXTTYPE.Caption = "DUETO" Then
CMD.CommandText = "SELECT NAME,ACNO,ADDR,DET,AREA,ROOT,DAT,AMT FROM DUEMASTER WHERE  TYPE='DUETO' AND NAME LIKE '" & TXTNAME.Text & "%' ORDER BY ACNO"
Set dg.DataSource = CMD.Execute
dg.Refresh


ElseIf TXTTYPE.Caption = "DUEBY" Then
CMD.CommandText = "SELECT NAME,ACNO,ADDR,DET,AREA,ROOT,DAT,AMT FROM DUEMASTER WHERE  TYPE='DUEBY' AND NAME LIKE '" & TXTNAME.Text & "%' ORDER BY ACNO"
Set dg.DataSource = CMD.Execute
dg.Refresh




End If
End Sub
