VERSION 5.00
Begin VB.Form FRMSEI 
   BackColor       =   &H00C0FFC0&
   Caption         =   "SEIZED"
   ClientHeight    =   4455
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7545
   LinkTopic       =   "Form2"
   ScaleHeight     =   4455
   ScaleWidth      =   7545
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox TXTKEY 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   555
      ItemData        =   "FRMSEI.frx":0000
      Left            =   2640
      List            =   "FRMSEI.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2400
      Width           =   4095
   End
   Begin VB.ComboBox TXTSEZNAM 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   555
      ItemData        =   "FRMSEI.frx":0017
      Left            =   2640
      List            =   "FRMSEI.frx":002A
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   3120
      Width           =   4095
   End
   Begin VB.TextBox TXTSEZAMT 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   2640
      TabIndex        =   1
      Top             =   1800
      Width           =   2175
   End
   Begin VB.TextBox TXTDAT 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   2640
      TabIndex        =   0
      Top             =   1200
      Width           =   2175
   End
   Begin VB.CommandButton CMDEX 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&EXIT"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   5520
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3840
      Width           =   1215
   End
   Begin VB.CommandButton CMDREA 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&RELEASE"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   3960
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3840
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton CMDSEI 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&SEIZE"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3840
      Width           =   1215
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "WITH KEY :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   600
      TabIndex        =   15
      Top             =   2400
      Width           =   1785
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CHARGE RS :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   360
      TabIndex        =   14
      Top             =   1800
      Width           =   2070
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ACNO :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1320
      TabIndex        =   13
      Top             =   600
      Width           =   1155
   End
   Begin VB.Label LBLTYP 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "TYPE"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2640
      TabIndex        =   12
      Top             =   600
      Width           =   855
   End
   Begin VB.Label LBLHNAME 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TYPE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   240
      TabIndex        =   11
      Top             =   3480
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.Label LBLACNO 
      BackStyle       =   0  'Transparent
      Caption         =   "ACNO"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3720
      TabIndex        =   10
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PERSON :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   960
      TabIndex        =   9
      Top             =   3120
      Width           =   1500
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DATE :"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1440
      TabIndex        =   8
      Top             =   1200
      Width           =   1050
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "SEIZE ENTRY DETAILS"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   720
      TabIndex        =   7
      Top             =   0
      Width           =   6135
   End
End
Attribute VB_Name = "FRMSEI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CMDEX_Click()
Unload Me
End Sub

Private Sub CMDREA_Click()
On Error Resume Next
Dim REA
        REA = MsgBox("Are You Sure !! Continue !! With Out Receiving Dueto Amount", vbYesNo)
        If REA = vbNo Then Exit Sub

    Set rr = RCC.OpenResultset("UPDATE SEA SET STS='F',DAT='" & TXTDAT.Text & "' , TIM='" & Trim(Format(Now, "HH:MM")) & "' whERE ACNO=" & Val(LBLACNO.Caption) & " AND TYPE='" & Trim(LBLTYP.Caption) & "'  and STS='T'")
    MsgBox "RELEASED !!"
Unload Me

End Sub

Private Sub CMDSEI_Click()
On Local Error Resume Next



If Trim(TXTSEZAMT.Text) = "" Then
MsgBox "CHECK CHARGES"
Exit Sub
End If
Dim rr As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, RR3 As rdoResultset
Dim RR4 As rdoResultset, bi As rdoResultset, BIM As rdoResultset
Dim ADT As Date, TDT As Date, DY, DTOI, DTNI, DTTI
Dim DBOI, DBNI, DBTI, DBAMT
TDT = TXTDAT.Text

        'Set bi = RCC.OpenResultset("select nvl(max(Slno),0)+1 as ma from repbill1 where type='BMISS'")
        'Set BIM = RCC.OpenResultset("select nvl(max(Slno),0)+1 as ma from repbill1 where type='VOU'")
            
'            If TXTSEZNAM = "SUMO" Or TXTSEZNAM = "OFFICE" Or TXTSEZNAM = "CUSTOMER" Then
'            Set rr = RCC.OpenResultset("insert into miss values('CEASING CHG','" & TXTDAT.Text & "','" & Trim(TXTSEZNAM.Text) & "'," & Val(TXTSEZAMT.Text) & ",'T','SEIZE')")
'            Set rr = RCC.OpenResultset("insert into daybook values (" & Val(LBLACNO.Caption) & ",'" & Trim(LBLTYP.Caption) & "'," & Val(LBLACNO.Caption) & ",'" & lblhname & "',0," & Val(TXTSEZAMT.Text) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Trim(Format(Now, "HH:MM")) & "','" & "SEIZED " & Trim(TXTSEZNAM.Text) & "','" & TXTDAT.Text & "','MISS INCOME A/C','CEASING CHG','" & TSNM & "')")
'            'Set RR = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & bi("MA") & " WHERE TYPE='BMISS'")
'            Else
'            Set RR = RCC.OpenResultset("INSERT INTO SEA VALUES (" & Val(LBLACNO.Caption) & " ,'" & Trim(LBLTYP.Caption) & "','"& LBLHNAME &"','" & TXTDAT.Text & "','T','" & frmsai.TXTVEH.Text & "','" & frmsai.txtmodel.Text & "'," & Val(frmsai.txtnetbal.Text) & ",'" & frmsai.txtmake.Text & "','" & MAIN.l2.Caption & "'," & RR1!SL & ",'" & TXTSEZNAM.Text & "','0','" & TXTKEY.Text & "')")
    
            Set RR0 = RCC.OpenResultset("select NVL(max(slno),0)+1 as sl1 from DUEBYREC")
            Set RR1 = RCC.OpenResultset("SELECT * FROM DUEBYREC WHERE ACNO=2  and DUEtyp='COL' AND CSTS='C'")
            Set RR2 = RCC.OpenResultset("SELECT * FROM duemaster WHERE ACNO=" & Val(LBLACNO) & "  and DUETYP='" & Trim(LBLTYP.Caption) & "' and typE='DUEBY'")
                
                
                'If LBLTYP = "RF" Then
                    If Val(TXTSEZAMT) < 201 Then MsgBox "LOW AMOUNT": Exit Sub
                DBAMT = Val(TXTSEZAMT)
                'ElseIf LBLTYP = "RT" Then
                    'If Val(TXTSEZAMT) < 301 Then MsgBox "LOW AMOUNT": Exit Sub
                'DBAMT = 300
                'End If
                ADT = Format(RR1!REPDT, "DD-MMM-YY")
                DY = DateDiff("D", ADT, TDT)
                DBOI = RR1("BALINT")
                DBNI = Round(((Val(RR1("ACTAMT")) * (RR2!Int / 100)) / 30) * DY)
                DBTI = DBOI + DBNI
                
                Set rr = RCC.OpenResultset("UPDATE DUEBYREC SET CSTS='F' WHERE  DUETYP='COL' AND ACNO=2")
                Set rr = RCC.OpenResultset("INSERT INTO DUEBYREC VALUES(" & RR0!SL1 + 1 & ",2,'DUEBY'," & Val(Val(RR1!actamt) + Val(DBAMT)) & "," & Val(RR2!Int) & ",'" & ADT & "',0,'" & TDT & "'," & Val(DY) & "," & DBTI & ",0," & Val(Val(DBTI) + Val(RR1("ACTAMT")) + Val(DBAMT)) & ",'T','" & Trim(RR2!name) & "','C',0," & RR1!BAL & "," & Val(DBAMT) & "," & Val(Val(RR1!BAL) + Val(DBAMT)) & "," & Val(Val(RR1!actamt) + Val(DBAMT)) & ",'" & "SEIZED " & Trim(TXTSEZNAM) & "','COL','" & Trim(fmlogin.txtUser.Text) & " " & Trim(Format(Now, "HH:MM")) & "'," & RR0!SL1 + 1 & ")")
                Set rr = RCC.OpenResultset("insert into daybook values (2,'COL',0,'" & Trim(RR2!name) & "',0," & Val(DBAMT) & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Trim(Format(Now, "HH:MM")) & "','" & "SEIZED " & Trim(TXTSEZNAM) & "','" & TDT & "','DUEBY A/C','DUEBY A/C','" & TSNM & "')")

                'Set rr = RCC.OpenResultset("insert into miss values('CEASING CHG','" & TXTDAT.Text & "','" & Trim(TXTSEZNAM.Text) & "'," & Val(TXTSEZAMT.Text) - DBAMT & ",'T')")
                'Set rr = RCC.OpenResultset("insert into daybook values (" & Val(LBLACNO.Caption) & ",'" & Trim(LBLTYP.Caption) & "'," & Val(LBLACNO.Caption) & ",'" & lblhname & "',0," & Val(TXTSEZAMT.Text) - DBAMT & ",0,'" & Trim(fmlogin.txtUser.Text) & " " & Trim(Format(Now, "HH:MM")) & "','" & "SEIZED " & Trim(TXTSEZNAM.Text) & "','" & TXTDAT.Text & "','MISS INCOME A/C','CEASING CHG','" & TSNM & "')")
                
            'Set RR = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & bi("MA") & " WHERE TYPE='BMISS'")
            'End If
            Set RR1 = Nothing
            Set RR1 = RCC.OpenResultset("SELECT NVL(MAX(SLNO),0)+1 AS SL FROM SEA WHERE ACNO=" & Val(LBLACNO.Caption) & " AND TYPE='" & Trim(LBLTYP.Caption) & "'")

            'Set RR = RCC.OpenResultset("INSERT INTO SEA VALUES (" & Val(LBLACNO.Caption) & " ,'" & Trim(LBLTYP.Caption) & "','"& LBLHNAME &"','" & TXTDAT.Text & "','T','" & frmsai.TXTVEH.Text & "','" & frmsai.txtmodel.Text & "'," & Val(frmsai.txtnetbal.Text) & ",'" & frmsai.txtmake.Text & "','" & main.L2.Caption & "'," & RR1!SL & ",'" & TXTSEZNAM.Text & "','0','" & TXTKEY.Text & "')")
            Set rr = RCC.OpenResultset("INSERT INTO SEA VALUES (" & Val(LBLACNO.Caption) & " ,'" & Trim(LBLTYP.Caption) & "','" & LBLHNAME & "','" & TXTDAT.Text & "','T','0','0',0,'0','" & Trim(Format(Now, "HH:MM")) & "'," & RR1!SL & ",'" & TXTSEZNAM.Text & "','0','" & TXTKEY.Text & "')")
            'Set rr = RCC.OpenResultset("INSERT INTO SEA VALUES (" & Val(LBLACNO.Caption) & " ,'" & Trim(LBLTYP.Caption) & "','"& LBLHNAME &"','" & TXTDAT.Text & "','T','0','0',0,'0','" & Trim(Format(Now, "HH:MM")) & "','" & TXTSEZNAM.Text & "','0','" & TXTKEY.Text & "')")
    Set RR2 = Nothing
    Set RR2 = RCC.OpenResultset("select NVL(max(slno),0)+1 as sl1 from DUETOREC")
    Set RR3 = RCC.OpenResultset("SELECT * FROM DUETOREC WHERE ACNO=" & Val(LBLACNO.Caption) & "  and DUEtyp='" & Trim(LBLTYP.Caption) & "'   AND CSTS='C'")
    Set RR4 = RCC.OpenResultset("SELECT * FROM duemaster WHERE ACNO=" & Val(LBLACNO.Caption) & "  and DUEtyp='" & Trim(LBLTYP.Caption) & "'   and typE='DUETO'")
    ADT = Format(RR3!REPDT, "DD-MMM-YY")
    DY = DateDiff("D", ADT, TDT)
    DTOI = RR3("BALINT")
    DTNI = Round(((Val(RR3("ACTAMT")) * (RR4!Int / 100)) / 30) * DY)
    DTTI = DTOI + DTNI
    Set rr = RCC.OpenResultset("UPDATE DUETOREC SET CSTS='F' WHERE ACNO=" & Val(LBLACNO.Caption) & " AND DUEtyp='" & Trim(LBLTYP.Caption) & "'")
    'Set RR = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & RR2!SL1 & "," & Val(LBLACNO.CAPTION) & ",'" & TRIM(LBLTYP.CAPTION) & "'," & RR3!actamt & "," & Val(RR4!Int) & ",'" & ADT & "',0,'" & TXTDATE.Text & "'," & Val(DY) & "," & DTTI & ",0," & DTTI + RR3("ACTAMT") & ",'T','" & txthname.Text & "','C',0," & RR3!bal & "," & txtsEZAMT.text & "," & RR3!bal + txtsEZAMT.text & "," & RR3!actamt & ",'" & "CEASING CHG" + Trim(txtseznam.text) & "','DUETO','" & Trim(fmlogin.txtUser.Text) & " " & Trim(Format(Now, "HH:MM")) & "')")
    Set rr = RCC.OpenResultset("INSERT INTO DUETOREC VALUES(" & RR2!SL1 & "," & Val(LBLACNO.Caption) & ",'DUETO'," & Val(Val(RR3!actamt) + Val(TXTSEZAMT.Text)) & "," & Val(RR4!Int) & ",'" & ADT & "',0,'" & TXTDAT.Text & "'," & Val(DY) & "," & DTTI & ",0," & Val(Val(DTTI) + Val(RR3("ACTAMT")) + Val(TXTSEZAMT.Text)) & ",'T','" & LBLHNAME & "','C',0," & RR3!BAL & "," & Val(TXTSEZAMT.Text) & "," & Val(Val(RR3!BAL) + Val(TXTSEZAMT.Text)) & "," & Val(Val(RR3!actamt) + Val(TXTSEZAMT.Text)) & ",'" & "CEASING CHG " + Trim(TXTSEZNAM.Text) & "','" & Trim(LBLTYP) & "','" & Trim(fmlogin.txtUser.Text) & " " & Trim(Format(Now, "HH:MM")) & "')")
    Set rr = RCC.OpenResultset("insert into daybook values (" & Val(LBLACNO.Caption) & ",'" & Trim(LBLTYP.Caption) & "',0,'" & LBLHNAME & "',0,0," & Val(TXTSEZAMT.Text) & ",'" & Trim(fmlogin.txtUser.Text) & " " & Trim(Format(Now, "HH:MM")) & "','" & "CEASING CHG " + Trim(TXTSEZNAM.Text) & "','" & TXTDAT.Text & "','DUETO A/C','DUETO A/C','" & TSNM & "')")
    'Set RR = RCC.OpenResultset("UPDATE REPBILL1 SET SLNO=" & Val(BIM!MA) & " WHERE TYPE='VOU'")
Unload Me

End Sub

Private Sub Form_Load()
TXTDAT.Text = Format(Now, "DD-MMM-YY")
'LGEX = 0
Call MDL.rdoconn
'If Val(LGEX) = 1 Then
'Exit Sub
'End If
TXTKEY.Text = "YES"
TXTSEZNAM.Text = "SUMO"
End Sub
Private Sub TXTSEZAMT_KeyPress(KeyAscii As Integer)
On Local Error Resume Next
If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = 8 Then
Else
KeyAscii = 0
Beep
End If

End Sub

Private Sub TXTSEZAMT_LostFocus()
If Val(TXTSEZAMT.Text) Then TXTSEZNAM.Text = "OFFICE"
End Sub
