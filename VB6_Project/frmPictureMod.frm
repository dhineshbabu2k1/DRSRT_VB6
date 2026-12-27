VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmPictureMod 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Take or Browse"
   ClientHeight    =   6360
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   15075
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6360
   ScaleWidth      =   15075
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox Picture2 
      Height          =   5895
      Left            =   7560
      ScaleHeight     =   5835
      ScaleWidth      =   7395
      TabIndex        =   3
      Top             =   0
      Width           =   7455
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H008080FF&
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8640
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5880
      Width           =   1815
   End
   Begin VB.CommandButton cmdTake 
      BackColor       =   &H008080FF&
      Caption         =   "&Customer"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1080
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   5880
      Width           =   1815
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H80000009&
      Height          =   5895
      Left            =   0
      ScaleHeight     =   5835
      ScaleMode       =   0  'User
      ScaleWidth      =   6220.82
      TabIndex        =   2
      Top             =   0
      Width           =   7455
   End
   Begin MSComDlg.CommonDialog CD1 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmPictureMod"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Powered By: www.planetcodes.blogspot.com
'Powered By: www.planetcodes.blogspot.com
'Powered By: www.planetcodes.blogspot.com
'Powered By: www.planetcodes.blogspot.com
'Powered By: www.planetcodes.blogspot.com
'Powered By: www.planetcodes.blogspot.com



Public mypicture As PictureBox
Dim StartCap As Boolean, hwdc

Private Sub cmdbro_Click()
'On Error Resume Next
'CD1.Filter = "Image Files (*.jpg,*.jpeg,*.bmp,*.png) | *.jpg;*.jpeg;*.bmp;*.png"
'
'CD1.ShowOpen
'
''TXTPHOtoto.Text = CD1.FileName
'frmpersonal.PHOTO.Text = CD1.Filename
'Dim Pic
'Pic = frmpersonal.PHOTO.Text
''frmpersonal.Picture1.Visible = False
''frmpersonal.Picture2.Visible = false
''frmpersonal.Picture3.Visible = False
'
'frmpersonal.Picture1.Picture = LoadPicture(Pic)
Unload Me

End Sub

Private Sub cmdbro_KeyPress(KeyAscii As Integer)
On Error Resume Next

If KeyAscii = 27 Then
Call YN
End If
End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub cmdTake_Click()
On Error Resume Next
    SendMessage hwdc, WM_CAP_GET_FRAME, 0, 0
    SendMessage hwdc, WM_CAP_COPY, 0, 0
    mypicture.Picture = Clipboard.GetData
    'Set frmpersonal.Picture1.Picture = frmpersonal.Picture2.Picture
   Set frmpersonal.Picture2.Picture = mypicture.Picture
    'frmpersonal.Picture1.Visible = False
    'frmpersonal.Picture1.Visible = False
    'frmpersonal.Picture3.Visible = False
    
    'frmpersonal.txtphoto = mypicture.Picture
        'frmpersonal.txtphoto = mypicture.Picture
    'frmpersonal.Picture2.Visible = false
    Call savphoto
    Picture2.Picture = mypicture.Picture
    StartCamera
    'frmpersonal.TXTITYP.SetFocus

    'Unload Me
    'frmPictureMod.Show 1
End Sub
Function StartCamera()
'On Error Resume Next

'START TAKING VIEWS******************************************

Dim temp As Long
  If (hwdc <> 0) Then
    temp = SendMessage(hwdc, wm_cap_driver_connect, 0, 0)
    temp = SendMessage(hwdc, wm_cap_set_preview, 1, 0)
    temp = SendMessage(hwdc, WM_CAP_SET_PREVIEWRATE, 30, 0)
    StartCap = True
  Else
    MsgBox ("No Webcam found")
  End If
  
End Function

Private Sub cmdTake_KeyPress(KeyAscii As Integer)
On Error Resume Next

If KeyAscii = 27 Then
Call YN
End If
End Sub



Private Sub Form_Load()
On Error Resume Next
Call MDL.rdoconn
hwdc = capCreateCaptureWindow("www.planetcodes.blogspot.com", ws_child Or ws_visible, 0, 0, 500, 400, Picture1.hwnd, 0)
StartCamera
If MODCG = "G" Then cmdTake.Caption = "Guarantor"

'    If MODCG = "C" Then
'    Picture2.Picture = LoadPicture(App.path & "\PHOTOS\" & Trim(frmpersonal.TXTTYPE.Text) & Val(frmpersonal.TXTACNO.Text) & ".jpg")
'    ElseIf MODCG = "G" Then
'    Picture2.Picture = LoadPicture(App.path & "\PHOTOS\" & Trim(frmpersonal.TXTTYPE.Text) & "-G-" & Val(frmpersonal.TXTACNO.Text) & ".jpg")
'    End If
End Sub

Private Sub savphoto()
On Error Resume Next
DoEvents
If Dir(App.path & "\Picture", vbDirectory) = "" Then MkDir (App.path & "\Picture")
frmpersonal.File1.path = App.path & "\Picture"
'File1.Pattern = "*.bmp"
frmpersonal.File1.Pattern = "*.jpg"
frmpersonal.File1.Refresh

Dim Maxnum As Integer, ii As Integer
For ii = 0 To frmpersonal.File1.ListCount - 1
    If Left(frmpersonal.File1.List(ii), 1) = "P" Then
        If CInt(Mid(frmpersonal.File1.List(ii), 2, Len(frmpersonal.File1.List(ii)) - 4)) > Maxnum Then
            Maxnum = CInt(Mid(frmpersonal.File1.List(ii), 2, Len(frmpersonal.File1.List(ii)) - 4))
        End If
    End If
Next




    'SavePicture Picture1.Picture, App.Path & "\Picture\" & "Snapshot1.jpg"
    Dim maxp
    If MODCG = "C" Then
    maxp = Trim(frmpersonal.TXTTYPE.Text) & "-" & Val(frmpersonal.TXTACNO.Text)
    ElseIf MODCG = "G" Then
    maxp = Trim(frmpersonal.TXTTYPE.Text) & "-G-" & Val(frmpersonal.TXTACNO.Text)
    End If
    Kill App.path & "\PHOTOS\" & maxp & ".jpg"
    SavePicture frmpersonal.Picture1.Picture, App.path & "\PHOTOS\" & maxp & ".jpg"
    Dim max As String
    'max = Maxnum + 1
    frmpersonal.photo.Text = App.path & "\PHOTOS\" & maxp & ".jpg"
     'SAVEJPEG App.Path & "\myPic\p" & Maxnum + 1 & ".jpg", 100, Me.Picture1
   ' MsgBox "Check you picture inside the folder Picture", vbInformation, "Powered By: www.planetcodes.blogspot.com"
End Sub

Private Sub Image1_Click()

End Sub

Private Sub CMDtake_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error Resume Next
cmdTake.BackColor = vbYellow
End Sub
Private Sub CMDbro_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error Resume Next
cmdbro.BackColor = vbYellow
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error Resume Next
cmdbro.BackColor = &HC0E0FF
cmdTake.BackColor = &HC0E0FF
End Sub

Private Sub Picture1_KeyPress(KeyAscii As Integer)
On Error Resume Next

If KeyAscii = 27 Then
Call YN
End If
End Sub
Private Sub YN()
On Error Resume Next
i = MsgBox("Are You Sure Quit", vbYesNoCancel)
If i = vbYes Then
Unload Me
End If
End Sub

Private Sub Picture1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error Resume Next
cmdbro.BackColor = &HC0E0FF
cmdTake.BackColor = &HC0E0FF
End Sub


