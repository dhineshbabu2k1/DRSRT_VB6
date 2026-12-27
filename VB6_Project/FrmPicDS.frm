VERSION 5.00
Begin VB.Form FrmPicDS 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Finance"
   ClientHeight    =   5040
   ClientLeft      =   45
   ClientTop       =   645
   ClientWidth     =   9990
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmPicDS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   5040
   ScaleWidth      =   9990
   StartUpPosition =   2  'CenterScreen
   Begin DRS.DSPreview dspPreview 
      Height          =   3615
      Left            =   120
      Top             =   480
      Width           =   4830
      _ExtentX        =   8520
      _ExtentY        =   6376
   End
   Begin VB.CommandButton cmdEx 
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
      Left            =   6480
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4320
      Width           =   2055
   End
   Begin VB.CommandButton cmdSnap 
      BackColor       =   &H008080FF&
      Caption         =   "&Take Photo"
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
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   4320
      Width           =   2055
   End
   Begin VB.PictureBox picSnapshot 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      ForeColor       =   &H80000008&
      Height          =   3615
      Left            =   5040
      ScaleHeight     =   3585
      ScaleWidth      =   4800
      TabIndex        =   4
      Top             =   480
      Width           =   4830
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Saved"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5040
      TabIndex        =   3
      Top             =   60
      Width           =   4830
   End
   Begin VB.Label LBLCG 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Preview"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   60
      TabIndex        =   2
      Top             =   60
      Width           =   4830
   End
   Begin VB.Menu mnuCameras 
      Caption         =   "Cameras"
      Begin VB.Menu mnuCamerasChoice 
         Caption         =   "none"
         Enabled         =   0   'False
         Index           =   0
      End
      Begin VB.Menu mnuCamerasDiv1 
         Caption         =   "-"
      End
   End
End
Attribute VB_Name = "FrmPicDS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit

Private SelectedCamera As Integer '-1 means none selected.

Private Sub DeselectFailedCamera(ByVal Error As Long)
    Dim CameraName As String
    
    With mnuCamerasChoice(SelectedCamera)
        .Checked = False
        CameraName = .Caption
    End With
    SelectedCamera = -1
    'SaveSettings
    'MsgBox "CAMERA EROOR", vbCritical
    'Unload Me
    'Exit Sub
    
'    MsgBox "Selected camera failed, may not be connected:" & vbNewLine _
'         & vbNewLine _
'         & CameraName & vbNewLine _
'         & vbNewLine _
'         & "BuildGraph error " & CStr(Error), _
'           vbOKOnly Or vbInformation
End Sub

Private Function IsCameraInMenu(ByVal CameraName As String) As Boolean
    Dim C As Integer
    
    If SelectedCamera >= 0 Then
        For C = 0 To mnuCamerasChoice.UBound
            If CameraName = mnuCamerasChoice(C).Caption Then
                IsCameraInMenu = True
                Exit For
            End If
        Next
    End If
End Function

Private Sub LoadSettings()
'    Dim f As Integer
    Dim C As Integer
    Dim CameraName As String
'
    SelectedCamera = 0 'None.
'CameraName = "PC Camera"
'CameraName = "USB Composite Device"
'CameraName = "Laptop Integrated Camera"

CameraName = "USB Video Device"
If COMPNAM = "ADMIN-PC" Then CameraName = "USB Video Device"

'CameraName = "USB Video Device"
'CameraName = "Integrated WebCam"
'    On Error Resume Next
'    GetAttr "Settings.txt"
'    If ERR.Number = 0 Then
'        On Error GoTo 0
'        f = FreeFile(0)
'        Open "Settings.txt" For Input As #f
'        Input #f, SelectedCamera
'        Do Until EOF(f)
'            Input #f, CameraName
'            If c > 0 Then Load mnuCamerasChoice(c)
            With mnuCamerasChoice(C)
                .Enabled = True
                .Caption = CameraName
                .Checked = C = SelectedCamera
            End With
'            c = c + 1
'        Loop
'        Close #f
'        mnuCamerasRemove.Enabled = True
'    End If
End Sub

Private Sub SaveSettings()
    Dim f As Integer
    Dim C As Integer
    
    f = FreeFile(0)
    Open "Settings.txt" For Output As #f
    Write #f, SelectedCamera
    For C = 0 To mnuCamerasChoice.UBound
        Write #f, mnuCamerasChoice(C).Caption
    Next
    Close #f
End Sub

Private Sub CMDEX_Click()
Unload Me
End Sub

Private Sub cmdSnap_Click()
    Dim Pic As StdPicture
    
    MousePointer = vbHourglass
    cmdSnap.Enabled = False
    Set Pic = dspPreview.Snap()
    If Pic Is Nothing Then
        MsgBox "Snap failed." & vbNewLine _
             & vbNewLine _
             & "Error " & CStr(dspPreview.Error)
    Else
        With picSnapshot
            .PaintPicture Pic, 0, 0, .ScaleWidth, .ScaleHeight
            If Dir(App.path & "\PHOTOS", vbDirectory) = "" Then MkDir (App.path & "\PHOTOS")

            SavePicture .Image, App.path & "\PHOTOS\" & Me.Caption & ".jpg"
        End With
    End If
    cmdSnap.Enabled = True
    MousePointer = vbDefault
End Sub

Private Sub cmdSnap1_Click()

End Sub

Private Sub Form_Load()
On Local Error Resume Next
    Dim StartResult As Integer
    
    LoadSettings
    If SelectedCamera >= 0 Then
        If dspPreview.StartCamera(mnuCamerasChoice(SelectedCamera).Caption) Then
            cmdSnap.Enabled = True
        Else
            DeselectFailedCamera dspPreview.Error
             cmdSnap.Enabled = False
             MsgBox "CAMERA ERROR", vbCritical
        End If
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'Make sure we break the link, don't want to have a memory
    'leak or hang the camera or something:
    dspPreview.StopCamera
    
    Unload Form2
End Sub


Private Sub mnuCamerasChoice_Click(Index As Integer)
    If Index <> SelectedCamera Then
        If SelectedCamera >= 0 Then
            dspPreview.StopCamera
            mnuCamerasChoice(SelectedCamera).Checked = False
        End If
        SelectedCamera = Index
        mnuCamerasChoice(SelectedCamera).Checked = True
        If dspPreview.StartCamera(mnuCamerasChoice(SelectedCamera).Caption) Then
            cmdSnap.Enabled = True
            'SaveSettings
        Else
            DeselectFailedCamera dspPreview.Error
        End If
    End If
End Sub

