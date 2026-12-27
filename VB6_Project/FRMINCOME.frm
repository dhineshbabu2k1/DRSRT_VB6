VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FRMINCOME 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RF"
   ClientHeight    =   5310
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8130
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5310
   ScaleWidth      =   8130
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TXTTIME 
      Height          =   285
      Left            =   1080
      TabIndex        =   28
      Text            =   "Text1"
      Top             =   240
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0C0&
      Height          =   3975
      Left            =   360
      TabIndex        =   20
      Top             =   1200
      Width           =   6375
      Begin VB.ComboBox CBOCODE 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         ItemData        =   "FRMINCOME.frx":0000
         Left            =   1440
         List            =   "FRMINCOME.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   360
         Width           =   3975
      End
      Begin VB.TextBox TXTPAR 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1335
         Left            =   1440
         MultiLine       =   -1  'True
         TabIndex        =   4
         Top             =   1800
         Width           =   3975
      End
      Begin VB.TextBox txtamt 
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
         TabIndex        =   5
         Text            =   " "
         Top             =   3240
         Width           =   2415
      End
      Begin VB.TextBox txtbillno 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1440
         TabIndex        =   1
         Text            =   "0"
         Top             =   840
         Width           =   1335
      End
      Begin VB.TextBox txtlno 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1440
         TabIndex        =   3
         Text            =   " "
         Top             =   1320
         Width           =   3975
      End
      Begin VB.TextBox txttype 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3840
         TabIndex        =   2
         Text            =   " "
         Top             =   840
         Width           =   1575
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Code :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   600
         TabIndex        =   26
         Top             =   360
         Width           =   690
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Particulars :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   25
         Top             =   2040
         Width           =   1245
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amount :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   480
         TabIndex        =   24
         Top             =   3360
         Width           =   900
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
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
         Height          =   240
         Left            =   600
         TabIndex        =   23
         Top             =   960
         Width           =   765
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name :"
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
         Left            =   600
         TabIndex        =   22
         Top             =   1440
         Width           =   750
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Type :"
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
         Left            =   3120
         TabIndex        =   21
         Top             =   840
         Width           =   675
      End
   End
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
      Left            =   6960
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2400
      Width           =   1095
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
      Left            =   6960
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3120
      Width           =   1095
   End
   Begin VB.TextBox words 
      Height          =   495
      Left            =   0
      TabIndex        =   18
      Text            =   "Text1"
      Top             =   720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox t2 
      Height          =   495
      Left            =   1440
      TabIndex        =   17
      Text            =   "Text2"
      Top             =   720
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox t3 
      Height          =   495
      Left            =   3240
      TabIndex        =   16
      Text            =   "Text3"
      Top             =   720
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t4 
      Height          =   495
      Left            =   4800
      TabIndex        =   15
      Text            =   "Text4"
      Top             =   720
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox t5 
      Height          =   495
      Left            =   6360
      TabIndex        =   14
      Text            =   "Text5"
      Top             =   720
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox t6 
      Height          =   495
      Left            =   8760
      TabIndex        =   13
      Text            =   "Text6"
      Top             =   720
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox t7 
      Height          =   495
      Left            =   7680
      TabIndex        =   12
      Text            =   "Text7"
      Top             =   720
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox t8 
      Height          =   495
      Left            =   9960
      TabIndex        =   11
      Text            =   "Text8"
      Top             =   720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox t9 
      Height          =   495
      Left            =   9720
      TabIndex        =   10
      Text            =   "Text9"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtsum 
      Height          =   495
      Left            =   8400
      MultiLine       =   -1  'True
      TabIndex        =   9
      Top             =   0
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox t1 
      Height          =   495
      Left            =   6000
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   1815
   End
   Begin MSMask.MaskEdBox txtdate 
      Height          =   495
      Left            =   2880
      TabIndex        =   19
      Top             =   360
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   873
      _Version        =   393216
      BackColor       =   14737632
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
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "MISS INCOME"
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
      Height          =   360
      Left            =   2640
      TabIndex        =   27
      Top             =   0
      Width           =   2040
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   7320
      Y1              =   960
      Y2              =   960
   End
End
Attribute VB_Name = "FRMINCOME"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ww
'DIM RE AS  rdoEnvironment
Dim CMD As Command

Dim RCC As rdoConnection

Private Sub cmdexit_Click()
Unload Me
End Sub
Private Sub PRINT_BILL()

Dim MA As rdoResultset
Dim MD
Dim rr As rdoResultset

Set MA = RCC.OpenResultset("select max(slno) as max from repbill where type='BMISS'")
MD = MA("MAX")
Set CMD = New Command
CMD.ActiveConnection = de.cn
CMD.CommandText = "select * from repbill where SLNO=" & MD & "  AND TYPE='BMISS'"
CMD.CommandType = adCmdText
Set repbill.DataSource = CMD.Execute
repbill.Show
Exit Sub
End Sub

Private Sub PRINT_BILL1()
Dim rr As rdoResultset
Dim MA

Set CMD = New Command
CMD.ActiveConnection = de.cn
Set rr = RCC.OpenResultset("SELECT MAX(SLNO) AS MA FROM REPBILL WHERE TYPE='VRAT'")
MA = rr("MA")

CMD.CommandText = "select * from repbill where SLNO=" & MA & "  AND TYPE='VRAT'"
CMD.CommandType = adCmdText
Set repbill.DataSource = CMD.Execute
repbill.Show
Exit Sub
End Sub

Private Sub cmdok_Click()
Dim UPD22 As rdoResultset

Dim BIM As rdoResultset
Dim BM
Dim bi As rdoResultset
Dim rr As rdoResultset
''FORMCOIN.txtname.Text = ""
''de.cn.open "DSN=DSNRF;driver=addrivernoprompt,RSN=finance;", "RT", "KAT"
'''FORMCOIN.txtmainamt.Text = Val(txtamt.Text)
''FORMCOIN.txtmainamt.Text = ""
''FORMCOIN.txtmainamtpay.Text = ""
''FORMCOIN.txtmainamtrec.Text = ""
'If CBOCODE.Text = "MISS INCOME" Then
''FORMCOIN.txtmainamtrec.Text = Val(txtamt.Text)
''FORMCOIN.RP.Caption = "Receipt"
'Else
'''FORMCOIN.txtmainamtpay.Text = Val(txtamt.Text)
'''FORMCOIN.RP.Caption = "Payment"
'End If

''FORMCOIN.txtname.Text = "frmmis"

Set rr = RCC.OpenResultset("insert into miss values('" & CBOCODE.Text & "','" & txtdate.Text & "','" & txtpar.Text & "'," & Val(txtamt.Text) & ",'T')")
Dim DB1 As rdoResultset
'If Val(txtamt.Text) > 0 Then
Dim BMA
Set bi = RCC.OpenResultset("select max(Slno) as ma from repbill1 where type='BMISS'")
BMA = bi("MA") + 1
Set BIM = RCC.OpenResultset("select max(Slno) as ma from repbill1 where type='VOU'")
BM = BIM("MA") + 1


Set DB1 = RCC.OpenResultset("insert into daybook values (" & txtbillno.Text & ",'" & txttype.Text & "'," & Val(txtbillno.Text) & ",'" & txtlno.Text & "'," & BMA & "," & Val(txtamt.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Left(Format(Now, "HH:MM AM/PM"), 5) & Left(SYSNAM, 1) & "','" & txtpar.Text & "','" & txtdate.Text & "','MISS INCOME A/C','" & CBOCODE.Text & "','" & SYSNAM & "')")

Dim BP
For BP = 1 To 2

Printer.PaperSize = 123
'Printer.PaperSize = 40

Printer.FontName = "Times new roman"
Printer.Print
Printer.Print
Printer.Print
Printer.Print
Printer.Print
Printer.Print
'Printer.FontSize = 24
'Printer.Print "                        RADHA AMMAAL FINANCE                         "
Printer.FontSize = 12
'Printer.Print "                    NO :52, 1st Floor Nehru Bazzar, IOB Building, Uthukottai - 602026      "
''''''''''Printer.FontSize = 10
Printer.Print "                                                     9789584828, 9444334828 "
Printer.FontSize = 16
'Printer.Print
Printer.Print "                                                          CASH BILL                           "
Printer.FontSize = 12
Printer.Print "                                                                                                                           Date : " & txtdate.Text & " Time : " & txttime.Text & "/" & fmlogin.txtUser.Text
Printer.Print "============================================================================================================="
Printer.FontSize = 14
Printer.Print
Printer.Print "B.No : " & BMA & "                   A/C No : " & txttype.Text & " - " & txtbillno.Text & "       PARTICULARS :MISS INCOME                            "
Printer.FontSize = 12
Printer.Print
Printer.Print "Details                                                                                           "
Printer.Print "-----------"
Printer.FontSize = 16
Printer.Print txtlno.Text & "                                                                           "
Printer.FontSize = 12
Printer.Print txtpar.Text & "                                                                                                       "
Printer.Print "                                                                                                                                          "
Printer.Print
Printer.FontSize = 16
Printer.FontBold = True
Printer.Print "Rupees   :      " & txtamt.Text
Printer.FontSize = 12
Printer.FontBold = False
Printer.Print "                              (" & txtsum.Text & ")"
Printer.Print
Printer.Print
Printer.Print "Cashier Signature                                                                                                                 Remitter Signature"
Printer.Print
Printer.Print "========================================================================================================="
Printer.Print
Printer.EndDoc
Next

Set UPD22 = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & BMA & " WHERE TYPE='BMISS'")


'Call PRINT_BILL
'Else
''Set bi = RCC.OpenResultset("INSERT INTO REPBILL VALUES(" & bm & ",'VRAT','" & txtlno.Text & "','" & TXTPAR.Text & "','" & CBOCODE.Text & "' ,'" & txtdate.Text & "'," & Val(txtamt.Text) & ",'" & txtsum.Text & "','V'," & Val(txtbillno.Text) & ",'" & txttype.Text & "')")
'
''Printer.PaperSize = 123
'Printer.PaperSize =127
'Printer.FontName = "Times new roman"
'Printer.Print
'Printer.Print
'Printer.Print
'
'Printer.FontSize = 24
'Printer.Print "                        RADHA AMMAAL FINANCE                         "
'Printer.FontSize = 12
'Printer.Print "                    NO :52, 1st Floor Nehru Bazzar, IOB Building, Uthukottai - 602026      "
''''''Printer.FontSize = 10
'Printer.Print "                                                     9789584828, 9444334828 "
'Printer.FontSize = 16
''Printer.Print
'Printer.Print "                                                          VOUCHER                           "
'Printer.FontSize = 12
'Printer.Print "                                                                                                                           Date : " & txtdate.Text & " Time : " & TXTTIME.Text & "/" & fmlogin.txtUser.Text
'Printer.Print "============================================================================================================="
'Printer.Print "                                                 Received from "" THE RADHA AMMAAL FINANCE"; " "
'Printer.FontSize = 14
'Printer.Print
'Printer.Print "V.No : " & bm & "                       A/C No : " & txttype.Text & " - " & txtbillno.Text & "                   PARTICULARS : " & CBOCODE.Text
'Printer.FontSize = 12
'Printer.Print
'Printer.Print "Details  ( E AND C A/C)                                                                                         "
'Printer.Print "-------------"
'Printer.FontSize = 16
'Printer.Print  txtlno.Text & "                                                                       "
'Printer.FontSize = 12
'Printer.Print  TXTPAR.Text & "                                                                                                    "
'Printer.Print
'Printer.FontSize = 16
'Printer.FontBold = True
'Printer.Print "Rupees   :     " & txtamt.Text
'Printer.FontSize = 12
'Printer.FontBold = False
'Printer.Print "                            (" & txtsum.Text & ")"
'Printer.Print
'Printer.Print
'Printer.Print "Passed for Payment                                                                                                                  Received Payment"
'Printer.Print
'Printer.Print
'Printer.Print "(Managing Director)                                                                                                                       (Signature)"
'Printer.Print
'Printer.Print "========================================================================================================="
'Printer.Print
'Printer.EndDoc
'Set UPD22 = RCc.OpenResultset("UPDATE REPBILL1 SET SLNO=" & bm & " WHERE TYPE='VOU'")
'
'
'
'End If

txtbillno.Text = ""
txtlno.Text = ""
txtpar.Text = ""
txtamt.Text = ""
'CBOCODE.SetFocus
'''FORMCOIN.Show
Me.Hide

End Sub

Private Sub Form_Load()
On Error GoTo err
txttime.Text = Format(Now, "HH:MM:SS")

Call MDL.rdoconn
'Set RCC = RE.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "UID=RTMF;pwd=sai_baba")
txtdate.Text = Format(Now, "dd-mmm-yy")
'de.cn.open "DSN=DSNRF;driver=addrivernoprompt,RSN=finance;", "RT", "KAT"
err:
If err.Number = 3705 Then
'de.cn.close
'de.cn.open "DSN=DSNRF;driver=addrivernoprompt,RSN=finance;", "RT", "KAT"

End If
'main.Enabled = False

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo err
'main.Enabled = True
'de.cn.close
err:
Unload Me
'main.Enabled = True


End Sub
Private Sub pwords()

If ww = 1 Then
words.Text = "One"
ElseIf ww = 2 Then
words.Text = "Two"
ElseIf ww = 3 Then
words.Text = "Three"
ElseIf ww = 4 Then
words.Text = "Four"
ElseIf ww = 5 Then
words.Text = "Five"
ElseIf ww = 6 Then
words.Text = "Six"
ElseIf ww = 7 Then
words.Text = "Seven"
ElseIf ww = 8 Then
words.Text = "Eight"
ElseIf ww = 9 Then
words.Text = "Nine"
ElseIf ww = 10 Then
words.Text = "Ten"
ElseIf ww = 11 Then
words.Text = "Eleven"
ElseIf ww = 12 Then
words.Text = "Twelve"
ElseIf ww = 13 Then
words.Text = "Thirteen"
ElseIf ww = 14 Then
words.Text = "Forteen"
ElseIf ww = 15 Then
words.Text = "Fivfteen"
ElseIf ww = 16 Then
words.Text = "Sixteen"
ElseIf ww = 17 Then
words.Text = "Seventeen"
ElseIf ww = 18 Then
words.Text = "Eighteen"
ElseIf ww = 19 Then
words.Text = "Ninteen"
ElseIf ww = 20 Then
words.Text = "Twenty"
ElseIf ww = 21 Then
words.Text = "Twenty One"
ElseIf ww = 22 Then
words.Text = "Twenty Two"
ElseIf ww = 23 Then
words.Text = "Twenty Three"
ElseIf ww = 24 Then
words.Text = "Twenty Four"
ElseIf ww = 25 Then
words.Text = "Twenty Five"
ElseIf ww = 26 Then
words.Text = "Twenty Six"
ElseIf ww = 27 Then
words.Text = "Twenty Seven"
ElseIf ww = 28 Then
words.Text = "Twenty Eight"
ElseIf ww = 29 Then
words.Text = "Twenty Nine"
ElseIf ww = 30 Then
words.Text = "Thirty"

ElseIf ww = 31 Then
words.Text = "Thirty One"
ElseIf ww = 32 Then
words.Text = "Thirty Two"
ElseIf ww = 33 Then
words.Text = "Thirty Three"
ElseIf ww = 34 Then
words.Text = "Thirty Four"
ElseIf ww = 35 Then
words.Text = "Thirty Five"
ElseIf ww = 36 Then
words.Text = "Thirty Six"
ElseIf ww = 37 Then
words.Text = "Thirty Seven"
ElseIf ww = 38 Then
words.Text = "Thirty Eight"
ElseIf ww = 39 Then
words.Text = "Thirty Nine"
ElseIf ww = 40 Then
words.Text = "Forty"

ElseIf ww = 41 Then
words.Text = "Forty One"
ElseIf ww = 42 Then
words.Text = "Forty Two"
ElseIf ww = 43 Then
words.Text = "Forty Three"
ElseIf ww = 44 Then
words.Text = "Forty Four"
ElseIf ww = 45 Then
words.Text = "Forty Five"
ElseIf ww = 46 Then
words.Text = "Forty Six"
ElseIf ww = 47 Then
words.Text = "Forty Seven"
ElseIf ww = 48 Then
words.Text = "Forty Eight"
ElseIf ww = 49 Then
words.Text = "Forty Nine"
ElseIf ww = 50 Then
words.Text = "Fifty"


ElseIf ww = 51 Then
words.Text = "Fifty One"
ElseIf ww = 52 Then
words.Text = "Fifty Two"
ElseIf ww = 53 Then
words.Text = "Fifty Three"
ElseIf ww = 54 Then
words.Text = "Fifty Four"
ElseIf ww = 55 Then
words.Text = "Fifty Five"
ElseIf ww = 56 Then
words.Text = "Fifty Six"
ElseIf ww = 57 Then
words.Text = "Fifty Seven"
ElseIf ww = 58 Then
words.Text = "Fifty Eight"
ElseIf ww = 59 Then
words.Text = "Fifty Nine"
ElseIf ww = 60 Then
words.Text = "Sixty"


ElseIf ww = 61 Then
words.Text = "Sixty One"
ElseIf ww = 62 Then
words.Text = "Sixty Two"
ElseIf ww = 63 Then
words.Text = "Sixty Three"
ElseIf ww = 64 Then
words.Text = "Sixty Four"
ElseIf ww = 65 Then
words.Text = "Sixty Five"
ElseIf ww = 66 Then
words.Text = "Sixty Six"
ElseIf ww = 67 Then
words.Text = "Sixty Seven"
ElseIf ww = 68 Then
words.Text = "Sixty Eight"
ElseIf ww = 69 Then
words.Text = "Sixty Nine"
ElseIf ww = 70 Then
words.Text = "Seventy"


ElseIf ww = 71 Then
words.Text = "Seventy One"
ElseIf ww = 72 Then
words.Text = "Seventy Two"
ElseIf ww = 73 Then
words.Text = "Seventy Three"
ElseIf ww = 74 Then
words.Text = "Seventy Four"
ElseIf ww = 75 Then
words.Text = "Seventy Five"
ElseIf ww = 76 Then
words.Text = "Seventy Six"
ElseIf ww = 77 Then
words.Text = "Seventy Seven"
ElseIf ww = 78 Then
words.Text = "Seventy Eight"
ElseIf ww = 79 Then
words.Text = "Seventy Nine"
ElseIf ww = 80 Then
words.Text = "Eighty"


ElseIf ww = 81 Then
words.Text = "Eighty One"
ElseIf ww = 82 Then
words.Text = "Eighty Two"
ElseIf ww = 83 Then
words.Text = "Eighty Three"
ElseIf ww = 84 Then
words.Text = "Eighty Four"
ElseIf ww = 85 Then
words.Text = "Eighty Five"
ElseIf ww = 86 Then
words.Text = "Eighty Six"
ElseIf ww = 87 Then
words.Text = "Eighty Seven"
ElseIf ww = 88 Then
words.Text = "Eighty Eight"
ElseIf ww = 89 Then
words.Text = "Eighty Nine"
ElseIf ww = 90 Then
words.Text = "Ninty"

ElseIf ww = 91 Then
words.Text = "Ninty One"
ElseIf ww = 92 Then
words.Text = "Ninty Two"
ElseIf ww = 93 Then
words.Text = "Ninty Three"
ElseIf ww = 94 Then
words.Text = "Ninty Four"
ElseIf ww = 95 Then
words.Text = "Ninty Five"
ElseIf ww = 96 Then
words.Text = "Ninty Six"
ElseIf ww = 97 Then
words.Text = "Ninty Seven"
ElseIf ww = 98 Then
words.Text = "Ninty Eight"
ElseIf ww = 99 Then
words.Text = "Ninty Nine"
End If


End Sub

Private Sub tens()
ww = 0
words.Text = ""
ww = Val(t2.Text)
Call pwords
t6.Text = words.Text + " Rupees Only"

End Sub
Private Sub hund()
If Val(t2.Text) > 0 Then
If Val(t3.Text) > 0 Then
ww = 0
words.Text = ""
ww = Val(t3.Text)
Call pwords
t7.Text = words.Text + " hundred and  "
End If
Else
If Val(t3.Text) > 0 Then
ww = 0
words.Text = ""
ww = Val(t3.Text)
Call pwords
t7.Text = words.Text + " hundred "
End If
End If

End Sub

Private Sub thous()
If Val(t4.Text) > 0 Then

ww = 0
words.Text = ""
ww = Val(t4.Text)
Call pwords
t8.Text = words.Text + " thousand "
End If

End Sub
Private Sub lak()
If Val(t5.Text) > 0 Then
ww = 0
words.Text = ""
ww = Val(t5.Text)
Call pwords
t9.Text = words.Text + " lakhs "
End If

End Sub


Private Sub txtamt_GotFocus()
words.Text = ""
t1.Text = ""
t2.Text = ""
t3.Text = ""
t4.Text = ""
t5.Text = ""
t6.Text = ""
t7.Text = ""
t8.Text = ""
t9.Text = ""
txtsum.Text = ""
End Sub

Private Sub TXTAMT_KeyPress(KeyAscii As Integer)
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub TXTAMT_LostFocus()
Dim l
Dim A
A = Val(txtamt.Text)
l = Len(A)

If l = 1 Then
t2.Text = Right(A, 1)
ElseIf l = 2 Then
t2.Text = Right(A, 2)
ElseIf l = 3 Then
t2.Text = Right(A, 2)
t3.Text = Left(A, 1)
ElseIf l = 4 Then
t2.Text = Right(A, 2)
t3.Text = Right(A, 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(A, 1)

ElseIf l = 5 Then
t2.Text = Right(A, 2)
t3.Text = Right(A, 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Left(A, 2)
ElseIf l = 6 Then
t2.Text = Right(A, 2)
t3.Text = Right(A, 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(A, 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(A, 1)
ElseIf l = 7 Then
t2.Text = Right(A, 2)
t3.Text = Right(A, 3)
t3.Text = Left(t3.Text, 1)
t4.Text = Right(A, 5)
t4.Text = Left(t4.Text, 2)
t5.Text = Left(A, 2)
End If
Call tens
Call hund
Call thous
Call lak
txtsum.Text = t9.Text + t8.Text + t7.Text + t6.Text

End Sub

Private Sub txtbillno_LostFocus()
If txtbillno.Text = 0 Then
txtbillno.Text = 0
'TXTPAR.Text = CBOCODE.Text
End If

End Sub

