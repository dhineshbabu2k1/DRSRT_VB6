Attribute VB_Name = "modFunctions"
Option Explicit
      Public Const LOCALE_SSHORTDATE = &H1F
      Public Const WM_SETTINGCHANGE = &H1A
      'same as the old WM_WININICHANGE
      Public Const HWND_BROADCAST = &HFFFF&

      Public Declare Function SetLocaleInfo Lib "kernel32" Alias _
          "SetLocaleInfoA" (ByVal Locale As Long, ByVal LCType As _
          Long, ByVal lpLCData As String) As Boolean
      Public Declare Function PostMessage Lib "user32" Alias _
          "PostMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, _
          ByVal wParam As Long, ByVal lParam As Long) As Long
      Public Declare Function GetSystemDefaultLCID Lib "kernel32" _
() As Long

Type DCB
    DCBlength As Long
    BaudRate As Long
    fBitFields As Long
    wReserved As Integer
    XonLim As Integer
    XoffLim As Integer
    ByteSize As Byte
    Parity As Byte
    StopBits As Byte
    XonChar As Byte
    XoffChar As Byte
    ErrorChar As Byte
    EofChar As Byte
    EvtChar As Byte
    wReserved1 As Integer
End Type

Type COMMCONFIG
    dwSize As Long
    wVersion As Integer
    wReserved As Integer
    dcbx As DCB
    dwProviderSubType As Long
    dwProviderOffset As Long
    dwProviderSize As Long
    wcProviderData As Byte
End Type

Public Type BrowseInfo
     hwndOwner As Long
     pIDLRoot As Long
     pszDisplayName As Long
     lpszTitle As Long
     ulFlags As Long
     lpfnCallback As Long
     lParam As Long
     iImage As Long
End Type

Public Type PORTSETUP
    Port As Byte
    Baud As String * 6
End Type

Public Const gblstrPrjTitle As String = "Chits Collection V.4.1 Data Transfer Utility"

Public Const BIF_RETURNONLYFSDIRS = 0
Public Const MAX_PATH = 260

Public Declare Function GetDefaultCommConfig Lib "kernel32" _
                 Alias "GetDefaultCommConfigA" (ByVal lpszName As String, _
                 lpCC As COMMCONFIG, lpdwSize As Long) As Long
Public Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal hMem As Long)
Public Declare Function lstrcat Lib "kernel32" Alias "lstrcatA" (ByVal lpString1 As String, ByVal lpString2 As String) As Long
Public Declare Function SHBrowseForFolder Lib "shell32" (lpbi As BrowseInfo) As Long
Public Declare Function SHGetPathFromIDList Lib "shell32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long
Public Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Public Mode As String
Public dwLCID As Long
Dim FSO As Object
Dim FSOFld As Object

Public Function BrowseForFolder(hwndOwner As Long, sPrompt As String) As String
Dim iNull As Integer
Dim lpIDList As Long
Dim lResult As Long
Dim sPath As String
Dim udtBI As BrowseInfo
On Error Resume Next
    With udtBI
        .hwndOwner = hwndOwner
        .lpszTitle = lstrcat(sPrompt, "")
        .ulFlags = BIF_RETURNONLYFSDIRS
     End With
     lpIDList = SHBrowseForFolder(udtBI)
     If lpIDList Then
        sPath = String$(MAX_PATH, 0)
        lResult = SHGetPathFromIDList(lpIDList, sPath)
        Call CoTaskMemFree(lpIDList)
        iNull = InStr(sPath, vbNullChar)
        If iNull Then sPath = Left$(sPath, iNull - 1)
     End If
     BrowseForFolder = sPath
End Function

Public Function CreateTransferPath(ByVal path As String) As String
On Error GoTo CatchError
    Set FSO = CreateObject("Scripting.FileSystemObject")
    If FSO.FolderExists(path) = False Then
        Call FSO.CreateFolder(path)
    End If
    Set FSOFld = FSO.GetFolder(path)
    CreateTransferPath = FSOFld.path
    Exit Function
CatchError:
    If FSO.FolderExists(path) = False Then
        CreateTransferPath = App.path
    Else
        CreateTransferPath = path
    End If
End Function

Public Function EnumComPorts() As Long()
Dim cp As COMMCONFIG, cpsize As Long
Dim intComPortExist As Long, lngCOM() As Long
Dim intCount As Integer, i As Integer
On Error GoTo CatchError
    intCount = 1
    For i = 1 To 255
        cpsize = LenB(cp) 'gets the size of COMMCONFIG structure
        intComPortExist = GetDefaultCommConfig("COM" + Trim(STR(i)) + _
                                            Chr(0), cp, cpsize)
        If intComPortExist > 0 Then
            ReDim Preserve lngCOM(intCount)
            lngCOM(intCount) = i
            intCount = intCount + 1
        End If
    Next i
    EnumComPorts = lngCOM
    Exit Function
CatchError:
    EnumComPorts = lngCOM
End Function


Public Function ReadPortSettings(ByVal File As String) As PORTSETUP
Dim PSetup As PORTSETUP
Dim Filehdl As Integer
On Error GoTo CatchError
    Filehdl = FreeFile()
    If Dir(File, vbNormal) = "" Then
        Open File For Binary Access Read Write As #Filehdl
        PSetup.Port = 1
        PSetup.Baud = "57600"
        Put #Filehdl, , PSetup
        Close #Filehdl
    Else
        Open File For Binary Access Read As #Filehdl
        Get #Filehdl, , PSetup
        Close #Filehdl
    End If
    ReadPortSettings = PSetup
    Exit Function
CatchError:
    PSetup.Port = 1
    PSetup.Baud = "57600"
    ReadPortSettings = PSetup
    Close #Filehdl
End Function


Public Sub WritePortSettings(ByVal File As String, Setup As PORTSETUP)
Dim Filehdl As Integer
On Error GoTo CatchError
    If Dir(App.path & "\TRANS.DAT", vbNormal) <> "" Then Call Kill(App.path & "\TRANS.DAT")
    Filehdl = FreeFile()
    Open File For Binary Access Read Write As #Filehdl
    Put #Filehdl, , Setup
    Close #Filehdl
    Exit Sub
CatchError:
    Close #Filehdl
End Sub

