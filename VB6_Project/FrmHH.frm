VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{48CD706D-45EF-498E-A692-A47A77914F95}#1.0#0"; "JwldButn.ocx"
Object = "{309900D4-4049-4757-A780-A6F6B4B1488D}#1.0#0"; "ChitsCollectionOCX4_1.ocx"
Begin VB.Form FRMHH 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Hand Collection V.4.1 "
   ClientHeight    =   3690
   ClientLeft      =   45
   ClientTop       =   540
   ClientWidth     =   5850
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   ScaleHeight     =   3690
   ScaleWidth      =   5850
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFC0C0&
      Height          =   2850
      Left            =   -105
      TabIndex        =   16
      Top             =   840
      Width           =   7755
      Begin JeweledBut.JeweledButton cmdDownload 
         Height          =   495
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   873
         TX              =   "&PC to Handheld"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":0000
         BC              =   12632256
         FC              =   0
      End
      Begin JeweledBut.JeweledButton cmdUpload 
         Height          =   495
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   873
         TX              =   "&Handheld to PC"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":001C
         BC              =   12632256
         FC              =   0
      End
      Begin JeweledBut.JeweledButton cmdExit 
         Height          =   495
         Left            =   120
         TabIndex        =   7
         Top             =   2160
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   873
         TX              =   "&Exit"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":0038
         BC              =   12632256
         FC              =   0
      End
      Begin JeweledBut.JeweledButton CmdRep 
         Height          =   495
         Left            =   120
         TabIndex        =   4
         Top             =   1560
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   873
         TX              =   "&View Data's"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":0054
         BC              =   12632256
         FC              =   0
      End
      Begin ChitsCollectionOCX4_1.ChitsCollection DS_Chits_obj 
         Height          =   495
         Left            =   1200
         TabIndex        =   23
         Top             =   -240
         Visible         =   0   'False
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   873
      End
      Begin JeweledBut.JeweledButton gprschk 
         Height          =   495
         Left            =   4440
         TabIndex        =   21
         Top             =   1080
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   873
         TX              =   "GPRS"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":0070
         BC              =   12632256
         FC              =   0
      End
      Begin JeweledBut.JeweledButton JeweledButton2 
         Height          =   495
         Left            =   4200
         TabIndex        =   20
         Top             =   1800
         Visible         =   0   'False
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   873
         TX              =   "File Updation"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":008C
         BC              =   12632256
         FC              =   0
      End
      Begin JeweledBut.JeweledButton settings 
         Height          =   495
         Left            =   4440
         TabIndex        =   22
         Top             =   360
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   873
         TX              =   "Settings"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":00A8
         BC              =   12632256
         FC              =   0
      End
      Begin JeweledBut.JeweledButton CmdDel 
         Height          =   495
         Left            =   2280
         TabIndex        =   5
         Top             =   360
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   873
         TX              =   "&Delete"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":00C4
         BC              =   12632256
         FC              =   0
      End
      Begin JeweledBut.JeweledButton cmbpalm 
         Height          =   495
         Left            =   2520
         TabIndex        =   1
         Top             =   240
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   873
         TX              =   "&Get Palmid"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":00E0
         BC              =   12632256
         FC              =   0
      End
      Begin JeweledBut.JeweledButton cmdHelp 
         Height          =   495
         Left            =   2520
         TabIndex        =   17
         Top             =   2040
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   873
         TX              =   "&Help"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":00FC
         BC              =   12632256
         FC              =   0
      End
      Begin JeweledBut.JeweledButton serial 
         Height          =   495
         Left            =   2520
         TabIndex        =   18
         Top             =   840
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   873
         TX              =   "Get &MAC ID"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":0118
         BC              =   12632256
         FC              =   0
      End
      Begin JeweledBut.JeweledButton JeweledButton1 
         Height          =   495
         Left            =   2520
         TabIndex        =   19
         Top             =   1440
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   873
         TX              =   "File Creation"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":0134
         BC              =   12632256
         FC              =   0
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFC0C0&
      Height          =   1305
      Left            =   0
      TabIndex        =   9
      Top             =   -120
      Width           =   7785
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame3"
         Height          =   795
         Left            =   0
         TabIndex        =   12
         Top             =   120
         Width           =   9000
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Palmtec Data Transfer Utility for Hand Collection V.4.1"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   435
            Left            =   0
            TabIndex        =   13
            Top             =   240
            Width           =   5940
         End
         Begin VB.Image Image1 
            Height          =   405
            Left            =   6960
            Stretch         =   -1  'True
            Top             =   45
            Visible         =   0   'False
            Width           =   375
         End
      End
      Begin VB.TextBox txtMasterFile 
         Height          =   375
         Left            =   1710
         TabIndex        =   11
         Top             =   2115
         Visible         =   0   'False
         Width           =   5415
      End
      Begin MSComDlg.CommonDialog cdgMain 
         Left            =   360
         Top             =   3960
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin JeweledBut.JeweledButton cmdBrowse 
         Height          =   375
         Left            =   7230
         TabIndex        =   10
         Top             =   2115
         Visible         =   0   'False
         Width           =   405
         _ExtentX        =   714
         _ExtentY        =   661
         TX              =   "...."
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FOCUSR          =   -1  'True
         MPTR            =   0
         MICON           =   "FrmHH.frx":0150
         BC              =   12632256
         FC              =   0
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select Master File"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   105
         TabIndex        =   15
         Top             =   2190
         Visible         =   0   'False
         Width           =   1545
      End
      Begin VB.Label lblPort 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   2760
         Visible         =   0   'False
         Width           =   45
      End
   End
   Begin JeweledBut.JeweledButton cmdSetPort 
      Height          =   375
      Left            =   1695
      TabIndex        =   0
      Top             =   480
      Visible         =   0   'False
      Width           =   645
      _ExtentX        =   1138
      _ExtentY        =   661
      TX              =   "&Set Port"
      ENAB            =   -1  'True
      BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      FOCUSR          =   -1  'True
      MPTR            =   0
      MICON           =   "FrmHH.frx":016C
      BC              =   12632256
      FC              =   0
   End
   Begin JeweledBut.JeweledButton cmdRecover 
      Height          =   375
      Left            =   255
      TabIndex        =   8
      Top             =   360
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      TX              =   "&Recover"
      ENAB            =   -1  'True
      BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      FOCUSR          =   -1  'True
      MPTR            =   0
      MICON           =   "FrmHH.frx":0188
      BC              =   12632256
      FC              =   0
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Select COM Port"
      Height          =   255
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Visible         =   0   'False
      Width           =   945
   End
End
Attribute VB_Name = "FRMHH"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'/* Modified On: 18/10/2010  By: Sarika                             */'
'/*-----------------------------------------------------------------*/'
'/*   Included Date and Time Setting in Downloading       */'

'/*   Removed the Recover Option                                    */'
'/*-----------------------------------------------------------------*/'
Public fileselect As String

Option Explicit


Dim TransferPath As String
Dim MasterFile As String
Dim boolPortOpen As Boolean
Dim msg As String

Private Sub cboPort_Change()

End Sub

Private Sub cmdBrowse_Click()
On Error GoTo CatchError
Dim strMasterFile As String
    cdgMain.CancelError = False
    cdgMain.DialogTitle = "Select Input File"
    'cdgMain.Filter = "DAT Files(*.*)|*.MST"
    cdgMain.Filter = "[*.MST]|*.MST"
    cdgMain.DefaultExt = ".MST"
    cdgMain.InitDir = App.path
    cdgMain.ShowOpen
    strMasterFile = cdgMain.FileTitle
    If strMasterFile <> "" Then
        txtMasterFile.Text = strMasterFile
        If CopyMasterFile(cdgMain.Filename, strMasterFile) <> True Then
            MsgBox "Source file cannot copy" & vbCrLf & _
                "Please copy Master File ", vbInformation, gblstrPrjTitle
            Exit Sub
        End If
    Else
        txtMasterFile.SetFocus
    End If
    Exit Sub
CatchError:
    
End Sub

Private Sub CmdDel_Click()
On Local Error Resume Next
Dim DL As rdoResultset, rr As rdoResultset, ITY, IAC


IAC = InputBox("Please enter account number :", "Delete")
If Val(IAC) = 0 Then Exit Sub

ITY = InputBox("Please enter type (DF/WF/MF/SGF) :", "Delete")
If ITY <> "DF" And ITY <> "WF" And ITY <> "MF" And ITY <> "SGF" Then Exit Sub

Set rr = RCC.OpenResultset("SELECT NVL(MAX(ACNO),0) AS AC FROM HHCOL WHERE TYPE='" & ITY & "' AND ACNO=" & IAC)
If Val(rr!ac) = 0 Then Exit Sub
If MsgBox("Are you sure delete!. " & ITY & IAC, vbYesNo) = vbNo Then Exit Sub


Set DL = RCC.OpenResultset("UPDATE HHCOL SET SAVSTS='YES' WHERE TYPE='" & ITY & "' AND ACNO=" & IAC)
MsgBox "DELETED"
End Sub

Private Sub cmdDownload_Click()
On Error GoTo CatchError

If cmdDownload.Caption <> "&PC to Handheld" Then Exit Sub
cmdDownload.Caption = "Please Wait..."
cmdDownload.Enabled = False

Dim FileObj, DUEDAT, PDAMT
Dim UPFile, QryStr As String


Kill App.path & "\Data\Master.MST"
QryStr = ""

Dim DL As rdoResultset, rr As rdoResultset, RR2 As rdoResultset

Set DL = RCC.OpenResultset("delete from HHCOL")
'Dim RR2 As rdoResultset
'Dim RR3 As rdoResultset
Set rr = RCC.OpenResultset("SELECT * FROM NEWENTRY WHERE BAL>0 OR STS='T'")
'DUEDAT = "01-01-2010"
'PDAMT = 0
Do
DUEDAT = "01-01-2010"

'Set RR1 = New ADODB.Recordset
'Set RR2 = Nothing
'Set RR1 = RCC.OpenResultset("SELECT * From CUSTOMERMASTER  Where CUSTCODE = " & RR!custcode )

Set RR2 = RCC.OpenResultset("SELECT NVL(SUM(AMT-REPAMT),0) AS PAID,NVL(SUM(AMT),0) AS LNAMT, MAX(REPDT) AS DT FROM INTEREST WHERE TYPE='" & rr!Type & "' AND ACNO=" & rr!ACNO)

'If RR2!AMT1 <> "" Then PDAMT = Val(RR2!AMT1)
If RR2!DT <> "" Then DUEDAT = Format(RR2!DT, "DD-MM-YY")

'A = Trim(RR!LoanAmount) + "," + Trim(RR!LoanNo) + "," + Trim(Left(RR1!CustName, 31)) + "," + Trim(Left(RR1!CustOffAdd, 31)) + "," + Trim(Left(RR1!Off_AreaName, 31)) + ",," + Trim(Val(RR!LoanAmount) - Val(PDAMT)) + "," + Trim(PDAMT) + "," + Trim(DUEDAT) + ",0"
Set FileObj = CreateObject("Scripting.FileSystemObject")
Set UPFile = FileObj.OpenTextFile(App.path & "\Data\Master.MST", 8, True)

'QryStr = Trim(RR!loanamount) + "," + Trim(RR!LoanNo) + "," + UCase(Trim(Left(Replace(RR1!custaliasName, ",", "-"), 31))) + "," + Trim(Left(Replace(RR1!CustOffAdd, ",", "-"), 31)) + "," + Trim(Left(Replace(RR1!Off_AreaName, ",", "-"), 31)) + ",," + Trim(Val(RR!loanamount) - Val(PDAMT)) + "," + Trim(PDAMT) + ",0," + Trim(DUEDAT) + ",0"
'QryStr = Trim(rr!Type) + "," + Left(Trim(rr!Type), 1) & Trim(rr!ACNO) + "," + UCase(Trim(Left(Replace(rr!HNAME, ",", "-"), 31))) + "," + Trim(Left(Replace(rr!HAREA, ",", "-"), 31)) + "," + Trim(Left(Replace(rr!HROOT, ",", "-"), 31)) + ",0," + Trim(RR2!PAID) + "," + Trim(Val(RR2!LNAMT) - Val(RR2!PAID)) + ",0," + Trim(DUEDAT) + ",0"
QryStr = Trim(rr!Type) + "," + Left(Trim(rr!Type), 1) & Trim(rr!ACNO) + "," + UCase(Left(Trim(Replace(rr!HNAME, ",", "-")), 31)) + "," + Left(Trim(Replace(rr!HAREA, ",", "-")), 31) + "," + Right(Trim(Replace(rr!HPH, ",", "-")), 10) + ",0," + Trim(RR2!PAID) + "," + Trim(Val(RR2!LNAMT) - Val(RR2!PAID)) + ",0," + Trim(DUEDAT) + ",0"
UPFile.WriteLine (QryStr)
UPFile.Close
Set UPFile = Nothing
QryStr = ""
DUEDAT = "01-01-2010"
'PDAMT = 0
rr.MoveNext
Loop Until rr.EOF



  '  If txtMasterFile.Text <> "" Then
  '  fileselect = txtMasterFile.Text
  'TransferPath = CreateTransferPath(App.Path & "\InputData")
        cmdUpload.Enabled = False
        cmdDownload.Enabled = False
        CMDREP.Enabled = False
        CMDDEL.Enabled = False
        CMDEXIT.Enabled = False
        cmdBrowse.Enabled = False
        cmbpalm.Enabled = False
        serial.Enabled = False
        JeweledButton1.Enabled = False
        JeweledButton2.Enabled = False
        If DS_Chits_obj.GetDevices = True Then
            Mode = "USB"
         
            If DS_Chits_obj.Transfer("Check", TransferPath, msg) = True Then
               ' If UploadPending(TransferPath & "\STATUS.DAT") = True Then
               If DS_Chits_obj.UploadPending(TransferPath & "\STATUS.DAT") = True Then
                   ' MsgBox "Collection does not uploded. Cannot download at this time", vbInformation, gblstrPrjTitle
                   
                    txtMasterFile.Text = ""
                    If Mode = "USB" Then
                        DS_Chits_obj.DisconnectUSB
                    End If
                    
                    cmdUpload.Enabled = True
                    cmdDownload.Enabled = True
                    CMDREP.Enabled = True
                    CMDDEL.Enabled = True
                    CMDEXIT.Enabled = True
                    cmdBrowse.Enabled = True
                    cmbpalm.Enabled = True
                    serial.Enabled = True
                    JeweledButton1.Enabled = True
        JeweledButton2.Enabled = True
        cmdDownload.Caption = "&PC to Handheld"

                    Exit Sub
                   
                End If
            Else
                
                MsgBox "STATUS.DAT file not Uploaded", vbInformation, gblstrPrjTitle
                If Mode = "USB" Then
                    DS_Chits_obj.DisconnectUSB
                End If
                cmdUpload.Enabled = True
                cmdDownload.Enabled = True
                CMDREP.Enabled = True
                CMDDEL.Enabled = True
                JeweledButton1.Enabled = True
                JeweledButton2.Enabled = True
                CMDEXIT.Enabled = True
                cmdBrowse.Enabled = True
                cmbpalm.Enabled = True
                serial.Enabled = True
                cmdDownload.Caption = "&PC to Handheld"

                Exit Sub
            End If
            
            If DS_Chits_obj.Transfer("Download", TransferPath, fileselect, msg) = True Then
                'If DS_Chits_obj.Transfer("Download", TransferPath, msg) = True Then
                Call DS_Chits_obj.WriteToUSB("SHUTDOWN")
                MsgBox "Data Downloaded successfully", vbInformation, gblstrPrjTitle
            Else
                MsgBox "Downloading Data Aborted " & vbCrLf & msg, vbInformation, gblstrPrjTitle
            End If
            
            txtMasterFile.Text = ""
        Else
            Mode = ""
            MsgBox "Device not Found ", vbInformation, gblstrPrjTitle
        End If
        
        If Mode = "USB" Then
            DS_Chits_obj.DisconnectUSB
        End If
        cmdUpload.Enabled = True
        cmdDownload.Enabled = True
        CMDREP.Enabled = True
        CMDDEL.Enabled = True
        CMDEXIT.Enabled = True
        cmdBrowse.Enabled = True
        cmbpalm.Enabled = True
        serial.Enabled = True
        JeweledButton1.Enabled = True
        JeweledButton2.Enabled = True
'    Else
'        MsgBox "Master file does not exists", vbInformation, gblstrPrjTitle
'        txtMasterFile.Text = ""
'        txtMasterFile.SetFocus
'    End If
cmdDownload.Caption = "&PC to Handheld"
    Exit Sub
CatchError:

End Sub

Private Sub cmdexit_Click()
On Error Resume Next
 Unload Me
End Sub

Private Sub cmdrep_Click()
FRMHHCOL.Show
End Sub

Private Sub cmdUpload_Click()
On Error GoTo ERR

         dwLCID = GetSystemDefaultLCID()
         If SetLocaleInfo(dwLCID, LOCALE_SSHORTDATE, "dd-MM-yyyy") _
            = False Then
            MsgBox "Failed"
            Exit Sub
         End If
         PostMessage HWND_BROADCAST, WM_SETTINGCHANGE, 0, 0

Dim inth1 As Integer
    Dim tmpTransferPath As String
    tmpTransferPath = TransferPath
    TransferPath = CreateTransferPath(App.path & "\Data")
    
    If DS_Chits_obj.GetDevices = True Then
        Mode = "USB"
        cmdUpload.Enabled = False
        cmdDownload.Enabled = False
        CMDREP.Enabled = False
        CMDDEL.Enabled = False
        CMDEXIT.Enabled = False
        cmdBrowse.Enabled = False
        cmbpalm.Enabled = False
        serial.Enabled = False
        JeweledButton1.Enabled = False
        JeweledButton2.Enabled = False
        If DS_Chits_obj.Transfer("Upload", TransferPath, msg) = True Then
            MsgBox "Data Uploaded successfully", vbInformation, gblstrPrjTitle
        Else
            MsgBox "Uploading Data Aborted " & vbCrLf & msg, vbInformation, gblstrPrjTitle
        End If
    Else
        Mode = ""
        MsgBox "Device not Found ", vbInformation, gblstrPrjTitle
    End If
    
    If Mode = "USB" Then
        DS_Chits_obj.DisconnectUSB
    End If
    cmdUpload.Enabled = True
    cmdDownload.Enabled = True
    CMDEXIT.Enabled = True
    CMDREP.Enabled = True
    CMDDEL.Enabled = True
    cmdBrowse.Enabled = True
    cmbpalm.Enabled = True
    serial.Enabled = True
    JeweledButton1.Enabled = True
        JeweledButton2.Enabled = True
    TransferPath = tmpTransferPath
             dwLCID = GetSystemDefaultLCID()
         If SetLocaleInfo(dwLCID, LOCALE_SSHORTDATE, "dd-MMM-yyyy") _
            = False Then
            MsgBox "Failed"
            Exit Sub
         End If
         PostMessage HWND_BROADCAST, WM_SETTINGCHANGE, 0, 0

Dim DL As rdoResultset, rr As rdoResultset, RR1 As rdoResultset, RR2 As rdoResultset, RR3 As rdoResultset, RR4 As rdoResultset, SL
Dim strEmpFileName  As String, strBackSlash  As String, intEmpFileNbr As Integer, COMM As String
    
    Dim RECNO As String, ACTYP As String, ACNO As String, COL As String, PEN As String, DOC As String, PS As String, ENT As String, COLDAT As String, COLTIM As String, STS As String, PTYP As String, CHQNO As String, CHQDAT As String, BNAM As String, COLTYP As String, AGCOD As String

Set DL = RCC.OpenResultset("delete from HHCOL")
    strBackSlash = IIf(Right$(App.path, 1) = "\", "", "\DATA\")
    strEmpFileName = App.path & strBackSlash & Format(Now, "DDMMYYYY") & ".txt"
    intEmpFileNbr = FreeFile
    
    Open strEmpFileName For Input As #intEmpFileNbr
    
    Do Until EOF(intEmpFileNbr)
        'Input #intEmpFileNbr, strEmpName, intDeptNbr, strJobTitle, dtmHireDate, sngHrlyRate
        Input #intEmpFileNbr, RECNO, ACTYP, ACNO, COL, PEN, DOC, PS, ENT, COLDAT, COLTIM, STS, PTYP, CHQNO, CHQDAT, BNAM, COLTYP, AGCOD
SL = 1
    If Trim(STS) = "Y" Then
    COMM = ""
    STS = "YES"
    Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(AMT-REPAMT),0) AS OB FROM INTEREST WHERE TYPE='" & ACTYP & "' AND ACNO=" & Mid(ACNO, 2, 10))
    Set RR2 = RCC.OpenResultset("select NVL(MAX(bal),0) AS DBL from dueTOrec WHERE DUETYP='" & ACTYP & "' and csts='C' AND ACNO=" & Mid(ACNO, 2, 10))
    Set RR3 = RCC.OpenResultset("select NVL(MAX(ACNO),0) AS MSG from tblmsg where type='" & ACTYP & "' AND ACNO=" & Mid(ACNO, 2, 10))
    Set RR4 = RCC.OpenResultset("select * from NEWENTRY where type='" & ACTYP & "' AND ACNO=" & Mid(ACNO, 2, 10))
    
    If RR1!ob - COL < 0 Then COMM = COMM & " EXTRA": STS = "NO"
    If RR1!ob - COL = 0 Then COMM = COMM & " A/C-CLS": STS = "NO"
    If RR2!DBL > 0 Then COMM = COMM & " DUETO": STS = "NO"
    If RR3!msg > 0 Then COMM = COMM & " MSG"

    Set DL = RCC.OpenResultset("INSERT INTO HHCOL VALUES(" & SL & "," & Mid(ACNO, 2, 10) & ",'" & ACTYP & "','" & RR4!HNAME & "','" & Format(COLDAT, "DD-MMM-YY") & "','" & COLTIM & "'," & RR1!ob & "," & COL & "," & RR1!ob - COL & ",0,'1','" & Trim(COMM) & "','" & Trim(AGCOD) & "','" & STS & "','NO')")
    SL = SL + 1
    End If
    
Loop

Set CMD = New Command
CMD.ActiveConnection = de.cn

CMD.CommandText = "select * from HHCOL WHERE SAVSTS='NO' ORDER BY TYPE,ACNO "
CMD.CommandType = adCmdText
Set REPOUT.DataSource = CMD.Execute
REPOUT.Show

    Exit Sub
ERR:
End Sub

Private Sub Form_Activate()
Call MDL.rdoconn
'On Error Resume Next
    
    'cmdBrowse.SetFocus
End Sub

Private Sub Form_Load()
On Error Resume Next
Dim PSetup As PORTSETUP
Dim intCount As Integer
Dim lngCOM() As Long
    TransferPath = CreateTransferPath(App.path & "\Data")
'    Me.Icon = Form1.Icon
    Image1.Picture = Me.Icon
'    Unload Form1
    Exit Sub
End Sub


Public Function CopyMasterFile(FilePath As String, Filename) As Boolean
 On Error GoTo CatchError
    If FilePath <> App.path & "\" & Filename Then
        If Dir(FilePath) <> "" Then
            FileCopy FilePath, App.path & "\Data\" & Filename
        End If
    Else
        If Dir(FilePath) <> "" Then
            FileCopy FilePath, App.path & "\Data\" & Filename
        End If
    End If
    CopyMasterFile = True
    Exit Function
CatchError:
    CopyMasterFile = False
End Function


'Public Function UploadPending(ByVal File As String) As Boolean
' Dim intParamHandle As Integer
' Dim bytStatus As Byte
' On Error Resume Next
'    UploadPending = True
'    intParamHandle = FreeFile
'    If Dir(File, vbNormal) <> "" Then
'        Open File For Binary Access Read As #intParamHandle
'        Get #intParamHandle, , bytStatus
'        Close #intParamHandle
'        UploadPending = IIf((bytStatus And 2) = 2, False, True)
'    End If
'End Function
'
Private Sub Frame2_DragDrop(Source As Control, X As Single, Y As Single)

End Sub
Public Function setGPRS(username As String, password As String, accesspoint As String, url As String, destAddress As String, portnumber As String, upload As String, download As String)
'If DS_Chits_obj.setupload(username, password, accesspoint, url, destAddress, portnumber, upload, download) = True Then
'MsgBox "GPRS Settings loaded successfully"
'Else
'MsgBox "GPRS Settings loading Failed"
'End If
End Function


Private Sub cmbpalm_Click()
        cmdUpload.Enabled = False
        cmdDownload.Enabled = False
        CMDEXIT.Enabled = False
        cmdBrowse.Enabled = False
        cmbpalm.Enabled = False
        serial.Enabled = False
        JeweledButton1.Enabled = False
        JeweledButton2.Enabled = False
 If DS_Chits_obj.GetDevices = True Then
        Mode = "USB"
    If DS_Chits_obj.TranPalm(App.path) Then
        MsgBox "Palmtech id uploaded successfully", vbInformation, gblstrPrjTitle
       
    End If
 Else
        Mode = ""
        MsgBox "Device not Found ", vbInformation, gblstrPrjTitle
        
    End If
  cmdUpload.Enabled = True
        cmdDownload.Enabled = True
        CMDEXIT.Enabled = True
        cmdBrowse.Enabled = True
        cmbpalm.Enabled = True
        serial.Enabled = True
        JeweledButton1.Enabled = True
        JeweledButton2.Enabled = True
End Sub

Private Sub gprschk_Click()
Dim string1 As String
Dim uname() As String
Dim name As String
Dim pass As String
Dim Port As String
Dim upath As String
Dim dpath As String
Dim ap As String
Dim da As String
Dim url As String
Dim path As String



    'gprsform.Show
    string1 = InputBox("Enter the settings in the Order UserName,Password,AccessPoint,URL,Destination Address,Port,Updatepath,Download Path Seperated By Coma(,)", "Input text")
    uname() = Split(string1, ",")
    name = uname(0)
    pass = uname(1)
    ap = uname(2)
    url = uname(3)
    da = uname(4)
    Port = uname(5)
    upath = uname(6)
    dpath = uname(7)
    path = App.path & "\data"
If DS_Chits_obj.GetDevices = True Then
   Mode = "USB"
If DS_Chits_obj.setupload(name, pass, ap, url, da, Port, upath, dpath, path) = True Then
MsgBox "OK", vbInformation, gblstrPrjTitle

Else
MsgBox "NOT OK", vbInformation, gblstrPrjTitle
End If
Else
MsgBox "Machine not connected", vbInformation, gblstrPrjTitle
End If



End Sub

Private Sub JeweledButton1_Click()
Dim transpath As String
transpath = CreateTransferPath(App.path & "\Data")
If DS_Chits_obj.filecreation(transpath) = True Then
MsgBox "File creation completed", vbInformation, gblstrPrjTitle
Else
MsgBox "File creation Failed", vbInformation, gblstrPrjTitle
End If

End Sub

Private Sub JeweledButton2_Click()
Dim transpath As String
transpath = CreateTransferPath(App.path & "\Data")

If DS_Chits_obj.fileUpdation(transpath) = True Then
MsgBox "File Updation completed", vbInformation, gblstrPrjTitle
Else
MsgBox "File Updation Failed", vbInformation, gblstrPrjTitle
End If

End Sub

Private Sub Serial_Click()
         cmdUpload.Enabled = False
        cmdDownload.Enabled = False
        CMDEXIT.Enabled = False
        cmdBrowse.Enabled = False
        cmbpalm.Enabled = False
        serial.Enabled = False
        JeweledButton1.Enabled = False
        JeweledButton2.Enabled = False
 If DS_Chits_obj.GetDevices = True Then
        Mode = "USB"
    
    If DS_Chits_obj.TranSerial(App.path) Then
        MsgBox "Palmtech MAC ID uploaded successfully", vbInformation, gblstrPrjTitle
       
    End If
 Else
        Mode = ""
        MsgBox "Device not Found ", vbInformation, gblstrPrjTitle
        
    End If
  cmdUpload.Enabled = True
        cmdDownload.Enabled = True
        CMDEXIT.Enabled = True
        cmdBrowse.Enabled = True
        cmbpalm.Enabled = True
        serial.Enabled = True
        JeweledButton1.Enabled = True
        JeweledButton2.Enabled = True
End Sub

Private Sub settings_Click()
'FrmSetup.Show 1
End Sub
