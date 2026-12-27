VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMACCOUNT 
   BackColor       =   &H00E0E0E0&
   Caption         =   "SAI GROUP FINANCE"
   ClientHeight    =   10515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8745
   LinkTopic       =   "Form1"
   ScaleHeight     =   10515
   ScaleWidth      =   8745
   StartUpPosition =   2  'CenterScreen
   Begin MSDataGridLib.DataGrid DG 
      Height          =   3495
      Left            =   240
      TabIndex        =   15
      Top             =   6720
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   6165
      _Version        =   393216
      ForeColor       =   8388608
      HeadLines       =   1
      RowHeight       =   19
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
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0C0C0&
      Height          =   975
      Left            =   240
      TabIndex        =   14
      Top             =   5640
      Width           =   8175
      Begin VB.CommandButton Command6 
         BackColor       =   &H00E0E0E0&
         Caption         =   "CAPITAL REP"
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
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "FULL REP"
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
         Left            =   5520
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton CMDREP 
         BackColor       =   &H00E0E0E0&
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
         Left            =   4200
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton CMDEXIT 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&EXIT"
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
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton CMDCLEAR 
         BackColor       =   &H00E0E0E0&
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
         Left            =   1440
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton CMDOK 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&OK"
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
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton CMDDELETE 
         BackColor       =   &H00C0E0FF&
         Caption         =   "&DELETE"
         Enabled         =   0   'False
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
         Left            =   4200
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   840
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton CMDUPDATE 
         BackColor       =   &H00C0E0FF&
         Caption         =   "&UPDATE"
         Enabled         =   0   'False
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
         Left            =   1680
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   840
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Height          =   4335
      Left            =   240
      TabIndex        =   9
      Top             =   1200
      Width           =   8055
      Begin VB.ComboBox TXTTYPE 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   480
         ItemData        =   "FRMACCOUNT.frx":0000
         Left            =   2880
         List            =   "FRMACCOUNT.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   480
         Width           =   3735
      End
      Begin VB.ComboBox TXTNAME 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   480
         ItemData        =   "FRMACCOUNT.frx":0020
         Left            =   2880
         List            =   "FRMACCOUNT.frx":0033
         TabIndex        =   2
         Text            =   "TXTNAME"
         Top             =   1680
         Width           =   3735
      End
      Begin VB.TextBox TXTDESC 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   1215
         Left            =   2880
         MultiLine       =   -1  'True
         TabIndex        =   3
         Top             =   2280
         Width           =   3735
      End
      Begin VB.ComboBox COMEXP 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   480
         ItemData        =   "FRMACCOUNT.frx":0087
         Left            =   2880
         List            =   "FRMACCOUNT.frx":009A
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   1080
         Width           =   3735
      End
      Begin MSMask.MaskEdBox TXTAMOUNT 
         Height          =   495
         Left            =   2880
         TabIndex        =   4
         Top             =   3600
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   873
         _Version        =   393216
         ForeColor       =   8388608
         PromptInclude   =   0   'False
         MaxLength       =   7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#######"
         PromptChar      =   "_"
      End
      Begin VB.Label TXTACNO 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   960
         TabIndex        =   24
         Top             =   1800
         Width           =   735
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ACNO :"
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
         Height          =   255
         Left            =   0
         TabIndex        =   23
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "TYPE :"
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
         Height          =   255
         Left            =   240
         TabIndex        =   21
         Top             =   480
         Width           =   2415
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT"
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
         Height          =   495
         Left            =   240
         TabIndex        =   13
         Top             =   3720
         Width           =   2415
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "DESC :"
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
         Height          =   495
         Left            =   360
         TabIndex        =   12
         Top             =   2400
         Width           =   2175
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "NAME :"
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
         Height          =   255
         Left            =   1800
         TabIndex        =   11
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "TYPE OF EXPENSES :"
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
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   1200
         Width           =   2415
      End
   End
   Begin MSMask.MaskEdBox TXTDATE 
      Height          =   495
      Left            =   240
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   600
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   873
      _Version        =   393216
      BorderStyle     =   0
      Appearance      =   0
      BackColor       =   14737632
      ForeColor       =   8388608
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Palatino Linotype"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##-???-##"
      PromptChar      =   "_"
   End
   Begin VB.Label LBLTIME 
      BackStyle       =   0  'Transparent
      Caption         =   "Label5"
      ForeColor       =   &H00000080&
      Height          =   495
      Left            =   5040
      TabIndex        =   19
      Top             =   720
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "ACCOUNTS ENTRY"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   495
      Left            =   2280
      TabIndex        =   8
      Top             =   0
      Width           =   3735
   End
End
Attribute VB_Name = "FRMACCOUNT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim BMA

Private Sub CMDCLEAR_Click()
Call CLEAR
Call GRIDVIEW
End Sub

Private Sub cmdDelete_Click()
On Error Resume Next

Dim rr As rdoResultset
Set rr = RCC.OpenResultset("DELETE FROM ACC WHERE TYPEEXP='" & COMEXP.Text & "'")
MsgBox "1 ROW DELETED"
Call CLEAR
Call GRIDVIEW
End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub


Private Sub PRN()
VOUAMOUNT = Val(TXTAMOUNT.Text)
VOUNAME = TXTNAME.Text
VOUPAR = TXTDESC.Text
VOUACNO = TXTACNO.Caption
VOUTYPE = COMEXP.Text
'VOUADDR = txtarea.Text
VOUADDR = ""
VOUDATE = txtdate.Text
Call VOUBILL.PRN
End Sub

Private Sub cmdok_Click()
'On Error GoTo ERR
'MOHAN
Dim rr As rdoResultset
Dim DB1 As rdoResultset
Dim bi As rdoResultset
Dim i As String
BMA = 0
'Set bi = RCc.OpenResultset("select max(Slno) as ma from repbill11 where type='BEC'")
'If bi("MA") <> "" Then
'BMA = bi("MA") + 1
'Else
'BMA = 1
'End If
If TXTTYPE.Text = "RECEIPT" Then
formcoin.txtmainamtrec.Text = Val(TXTAMOUNT.Text)
formcoin.RP.Caption = "Receipt"
ElseIf TXTTYPE.Text = "PAYMENT" Then
formcoin.txtmainamtpay.Text = Val(TXTAMOUNT.Text)
formcoin.RP.Caption = "Payment"
End If

If TXTTYPE.Text = "RECEIPT" Then
Call PRN
Set rr = RCC.OpenResultset("INSERT INTO ACC(TYPEEXP,NAME,DESCRIPTION,EDATE,AMOUNT,paytype,acno) VALUES('" & COMEXP.Text & "','" & TXTNAME.Text & "','" & TXTDESC.Text & "','" & txtdate.Text & "'," & Val(TXTAMOUNT.Text) & ",'" & TXTTYPE.Text & "','" & Val(TXTACNO.Caption) & "')")

Set DB1 = RCC.OpenResultset("insert into daybook values ('" & Val(TXTACNO.Caption) & "','" & COMEXP.Text & "',0,'" & TXTNAME.Text & "'," & SLBL & "," & Val(TXTAMOUNT.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & TXTDESC.Text & "','" & txtdate.Text & "','" & COMEXP.Text & "','" & COMEXP.Text & "','" & SYSNAM & "')")

ElseIf TXTTYPE.Text = "PAYMENT" Then
Call VOUBILL.PRNBILL

Set rr = RCC.OpenResultset("INSERT INTO ACC(TYPEEXP,NAME,DESCRIPTION,EDATE,AMOUNT,paytype,ACNO) VALUES('" & COMEXP.Text & "','" & TXTNAME.Text & "','" & TXTDESC.Text & "','" & txtdate.Text & "'," & Val(TXTAMOUNT.Text) & ",'" & TXTTYPE.Text & "'," & Val(TXTACNO.Caption) & ")")

Set DB1 = RCC.OpenResultset("insert into daybook values (0,'" & COMEXP.Text & "',0,'" & TXTNAME.Text & "'," & slblr & ",0," & Val(TXTAMOUNT.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & TXTDESC.Text & "','" & txtdate.Text & "','" & COMEXP.Text & "','" & COMEXP.Text & "','" & SYSNAM & "')")
'i = MsgBox("Do You Want a Print Out!", vbYesNo)
'If i = vbYes Then
'Call callprint
'Else
'End If
End If
formcoin.Show
Call CLEAR
Call GRIDVIEW
Call exprep
txtdate.Text = Format(Date, "DD-MMM-YY")
'Set DB1 = RCc.OpenResultset("UPDATE REPBILL11 SET SLNO=" & BMA & " WHERE TYPE='BEC'")

COMEXP.SetFocus
CMDOK.Enabled = False

Exit Sub
ERR:
MsgBox ERR.Description, vbOKOnly
End Sub
Private Sub callprint()
On Error Resume Next

txtamtinwords = 0
txtamtinwords = Val(TXTAMOUNT.Text)
Call MDLAMTINWORDS.AMTWORDS


Printer.PaperSize = 123
Printer.FontName = "Times new roman"
Printer.FontSize = 24

Printer.Print "                        KARNNA HARDWARES                         "
Printer.FontSize = 12
Printer.Print "                                                    No : 166, T.N.Housing Board Main Road, Tiruvallur - 602 001      "
Printer.Print "                                                      Ph No : 27661140, 27662915"
Printer.FontSize = 16
Printer.Print
Printer.Print "                                                          VOUCHER                           "
Printer.FontSize = 12
Printer.Print "                                                                                                                           Date : " & txtdate.Text & "/" & LBLTIME.Caption
Printer.Print "============================================================================================================="
Printer.FontSize = 14
Printer.Print
Printer.Print "V.No : " & BMA & "                                                           PARTICULARS :  EXPENSES                            "
Printer.FontSize = 12
Printer.Print "                                                                                                              " & COMEXP.Text
Printer.Print "NAME      :" & TXTNAME.Text & "       "
Printer.Print "                                                                                                                                                            "
Printer.Print "DETAILS   :" & TXTDESC.Text & "                                                                           "
Printer.Print "                                                                                                                                          "
Printer.Print
Printer.FontSize = 16
Printer.FontBold = True
Printer.Print "Rupees   :      " & TXTAMOUNT.Text
Printer.FontSize = 12
Printer.FontBold = False
Printer.Print "                              (" & sumamt & ")"
Printer.Print
Printer.Print
Printer.Print "Cashier Signature                                                                                                                 Remitter Signature"
Printer.Print
Printer.Print "========================================================================================================="
Printer.Print
Printer.EndDoc


End Sub

Private Sub cmdrep_Click()
'On Error Resume Next
Call MDL.rdoconn
Dim rr As rdoResultset
Dim BAL
Dim rec, pay

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM  DAYBOOK WHERE BOOKMARK='" & COMEXP.Text & "' and name='" & TXTNAME.Text & "'")
If rr("rec") <> "" Then
rec = rr("rec")
Else
rec = 0
End If
If rr("pay") <> "" Then
pay = rr("pay")
Else
pay = 0
End If
BAL = rec - pay

CMD.CommandText = "SELECT * FROM DAYBOOK  WHERE BOOKMARK='" & COMEXP.Text & "' and name='" & TXTNAME.Text & "' ORDER BY DAT"
CMD.CommandType = adCmdText
Set REPMI.DataSource = CMD.Execute
REPMI.Sections(2).Controls("ACTYPE").Caption = COMEXP.Text
REPMI.Sections(5).Controls("BAL").Caption = BAL

REPMI.Show


End Sub

Private Sub CMDUPDATE_Click()
On Error Resume Next

Dim rr As rdoResultset
Set rr = RCC.OpenResultset("UPDATE ACC SET NAME='" & TXTNAME.Text & "',DESCRIPTION='" & TXTDESC.Text & "',EDATE='" & txtdate.Text & "',AMOUNT='" & TXTAMOUNT.Text & "' WHERE TYPEEXP='" & COMEXP.Text & "'")
MsgBox "1 ROW UPDATED"
Call CLEAR
Call GRIDVIEW
End Sub
Private Sub COMEXP_LostFocus()
On Error Resume Next
''Dim RR1 As rdoResultset
''Set RR1 = RCC.OpenResultset("SELECT NAME,DESCRIPTION,EDATE,AMOUNT FROM ACC WHERE TYPEEXP='" & COMEXP.Text & "'")
''TXTNAME.Text = RR1("NAME")
''TXTDESC.Text = RR1("DESCRIPTION")
''TXTDATE.Text = RR1("EDATE")
''TXTAMOUNT.Text = RR1("AMOUNT")
CMDOK.Enabled = False

End Sub

Private Sub Command1_Click()

Call MDL.rdoconn
Dim rr As rdoResultset


Dim BAL
Dim rec, pay

Set rr = RCC.OpenResultset("SELECT NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM  DAYBOOK WHERE BOOKMARK='" & COMEXP.Text & "' ")
If rr("rec") <> "" Then
rec = rr("rec")
Else
rec = 0
End If
If rr("pay") <> "" Then
pay = rr("pay")
Else
pay = 0
End If
BAL = rec - pay
CMD.CommandText = "SELECT * FROM DAYBOOK  WHERE BOOKMARK='" & COMEXP.Text & "' ORDER BY acno"
CMD.CommandType = adCmdText
Set REPMI.DataSource = CMD.Execute
REPMI.Sections(2).Controls("ACTYPE").Caption = COMEXP.Text
REPMI.Sections(5).Controls("BAL").Caption = BAL

REPMI.Show

End Sub

Private Sub Command6_Click()
On Error Resume Next
Call MDL.rdoconn
Dim rr As rdoResultset


Dim BAL
Dim rec, pay

Set rr = RCC.OpenResultset("SELECT  NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM  DAYBOOK WHERE BOOKMARK='CAPITAL A/C' ")
If rr("rec") <> "" Then
rec = rr("rec")
Else
rec = 0
End If
If rr("pay") <> "" Then
pay = rr("pay")
Else
pay = 0
End If
BAL = rec - pay
'CMD.CommandText = "SELECT DISTINCT ACNO,name, NVL(sum(receipt),0) as REC,NVL(sum(PAYMENT),0) as PAY FROM  DAYBOOK WHERE BOOKMARK='CAPITAL A/C' GROUP BY ACNO,name order by acno"
CMD.CommandText = "SELECT DISTINCT ACNO,name, (SUM(RECEIPT)-SUM(PAYMENT)) AS REC FROM  DAYBOOK WHERE BOOKMARK='CAPITAL A/C' GROUP BY ACNO,name order by acno"
CMD.CommandType = adCmdText
Set REPMI1.DataSource = CMD.Execute
REPMI1.Sections(2).Controls("ACTYPE").Caption = COMEXP.Text
REPMI1.Sections(5).Controls("BAL").Caption = BAL

REPMI1.Sections(5).Controls("receipt").Caption = rec
REPMI1.Sections(5).Controls("payment").Caption = pay

REPMI1.Show
End Sub

Private Sub DG_Click()
On Error Resume Next

COMEXP.Text = DG.Columns(0).Text
TXTNAME.Text = DG.Columns(1).Text
TXTDESC.Text = DG.Columns(2).Text
txtdate.Text = DG.Columns(3).Text
TXTAMOUNT.Text = DG.Columns(4).Text
TXTACNO.Caption = DG.Columns(5).Text
End Sub
Private Sub exprep()
On Error Resume Next
'
'Dim RR As rdoResultset
'COMEXP.CLEAR
'Set RR = RCC.OpenResultset("select distinct typeexp from ACC")
'Do Until RR.EOF
'COMEXP.AddItem RR("typeexp")
'RR.MoveNext
'Loop
End Sub
Private Sub Form_Load()
On Error Resume Next

Call MDL.rdoconn
'Call CLEAR

txtdate.Text = Format(Date, "DD-MMM-YY")
LBLTIME.Caption = Format(time, "HH:MM AM/PM")
Call GRIDVIEW
Call exprep
End Sub
Private Sub CLEAR()
'COMEXP.Text = ""
TXTNAME.Text = ""
TXTDESC.Text = ""
'TXTDATE.Text = "__-___-__"
TXTAMOUNT.Text = "_______"
'COMEXP.SetFocus
End Sub

Private Sub GRIDVIEW()
On Error Resume Next

CMD.CommandText = "SELECT * FROM ACC WHERE TYPEEXP='CAPITAL A/C' OR TYPEEXP='FURNITURE A/C' OR TYPEEXP='VEHICLE A/C' OR TYPEEXP='ADVANCE A/C' OR TYPEEXP='COMPANY DEPOSIT A/C' ORDER BY TYPEEXP"

Set DG.DataSource = CMD.Execute
DG.Refresh
End Sub

Private Sub TXTAMOUNT_KeyPress(KeyAscii As Integer)
CMDOK.Enabled = True

End Sub

Private Sub txtname_GotFocus()
On Error Resume Next
Dim rr As rdoResultset
Set rr = RCC.OpenResultset("SELECT DISTINCT NAME FROM DAYBOOK WHERE ACHEAD='" & COMEXP.Text & "' ORDER BY NAME")
TXTNAME.CLEAR
Do
TXTNAME.AddItem rr("NAME")
rr.MoveNext
Loop Until rr.EOF

End Sub

Private Sub TXTNAME_LostFocus()
On Error Resume Next
Dim rr As rdoResultset
Dim RR1 As rdoResultset
Set rr = RCC.OpenResultset("SELECT   NVL(MAX(ACNO),0) AS AC1 FROM DAYBOOK WHERE ACHEAD='" & COMEXP.Text & "' AND NAME='" & TXTNAME.Text & "' ")
If Val(rr("AC1")) > 0 Then
TXTACNO.Caption = rr("AC1")
Else
Set RR1 = RCC.OpenResultset("SELECT  NVL(MAX(ACNO),0)+1 AS AC1 FROM DAYBOOK WHERE ACHEAD='" & COMEXP.Text & "'  ")
TXTACNO.Caption = RR1!AC1
End If


End Sub
