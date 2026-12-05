Attribute VB_Name = "MThemes"
Option Explicit

Private Const HKEY_CURRENT_USER As Long = &H80000001
Private Const KEY_Themes                As String = "Software\Microsoft\Windows\CurrentVersion\Themes\"
Private Const KEY_Themes_HighContrast   As String = KEY_Themes & "HighContrast"
Private Const KEY_Themes_History_Colors As String = KEY_Themes & "History\Colors"
Private Const KEY_Themes_Personalize    As String = KEY_Themes & "Personalize"

Private Const RRF_RT_REG_NONE      As Long = &H1     ' Restrict type to REG_NONE.
Private Const RRF_RT_REG_SZ        As Long = &H2     ' Restrict type to REG_SZ.
Private Const RRF_RT_REG_EXPAND_SZ As Long = &H4     ' Restrict type to REG_EXPAND_SZ.
Private Const RRF_RT_REG_BINARY    As Long = &H8     ' Restrict type to REG_BINARY.
Private Const RRF_RT_REG_DWORD     As Long = &H10    ' Restrict type to REG_DWORD.
Private Const RRF_RT_DWORD         As Long = &H18    ' Restrict type to 32-bit RRF_RT_REG_BINARY | RRF_RT_REG_DWORD.
Private Const RRF_RT_REG_MULTI_SZ  As Long = &H20    ' Restrict type to REG_MULTI_SZ.
Private Const RRF_RT_REG_QWORD     As Long = &H40    ' Restrict type to REG_QWORD.
Private Const RRF_RT_QWORD         As Long = &H48    ' Restrict type to 64-bit RRF_RT_REG_BINARY | RRF_RT_REG_QWORD.
Private Const RRF_RT_ANY           As Long = &HFFFF& ' No type restriction.

Private Const ERROR_SUCCESS     As Long = 0

#If VBA7 Then
    Private Declare PtrSafe Function RegGetValueW Lib "advapi32" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal lpValue As String, ByVal dwFlags As Long, ByRef pdwType As Long, ByRef pvData As Any, ByRef pcbData As Long) As Long
#Else
    Private Declare Function RegGetValueW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal lpValue As LongPtr, ByVal dwFlags As Long, ByRef pdwType As Long, ByRef pvData As Any, ByRef pcbData As Long) As Long
#End If

Public Property Get IsLightTheme_Apps() As Boolean
    IsLightTheme_Apps = Personalize("AppsUseLightTheme")
End Property

Public Property Get IsLightTheme_System() As Boolean
    IsLightTheme_System = Personalize("SystemUsesLightTheme")
End Property

Public Property Get Transparency_Enabled() As Boolean
    Transparency_Enabled = Personalize("EnableTransparency")
End Property

Public Property Get ColorPrevalence() As Boolean
    ColorPrevalence = Personalize("ColorPrevalence")
End Property

Public Property Get History_Colors(ByVal Index As Long) As Long
    If Index < 0 Or 4 < Index Then Exit Property
    History_Colors = RegGetDWORD(KEY_Themes_History_Colors, "ColorHistory" & Index)
End Property

Public Property Get HighContrastTheme() As String
    HighContrastTheme = RegGetString(KEY_Themes_HighContrast, "Pre-High Contrast Scheme")
End Property

Private Function Personalize(ByVal valueName As String) As Boolean
    Personalize = RegGetDWORD(KEY_Themes_Personalize, valueName)
End Function

Private Function RegGetDWORD(ByVal subKey As String, ByVal valueName As String) As Long
Try: On Error GoTo Catch
    Dim dwValue As Long, dwType As Long
    Dim rc As Long: rc = RegGetValueW(HKEY_CURRENT_USER, StrPtr(subKey), StrPtr(valueName), RRF_RT_REG_DWORD, dwType, dwValue, LenB(dwValue))
    RegGetDWORD = dwValue
    If rc = ERROR_SUCCESS Then Exit Function
Catch:
    MsgBox "Error in Function " & valueName
End Function

Private Function RegGetString(ByVal subKey As String, ByVal valueName As String) As String
Try: On Error GoTo Catch
    Dim BufferLen As Long
    Dim dwValue As Long, dwType As Long, rc As Long
    rc = RegGetValueW(HKEY_CURRENT_USER, StrPtr(subKey), StrPtr(valueName), RRF_RT_REG_SZ, dwType, dwValue, BufferLen)
    Dim Buffer As String: Buffer = String(BufferLen, vbNullChar)
    rc = RegGetValueW(HKEY_CURRENT_USER, StrPtr(subKey), StrPtr(valueName), RRF_RT_REG_SZ, dwType, ByVal StrPtr(Buffer), BufferLen)
    RegGetString = MPtr.PtrToString(StrPtr(Buffer))
    If rc = ERROR_SUCCESS Then Exit Function
Catch:
    MsgBox "Error in Function " & valueName
End Function

'Sub TestTheme()
'
'    If AppsUseLightTheme Then
'        MsgBox "AppsUseLightTheme"
'    Else
'        MsgBox "Nope Apps does not use LightTheme"
'    End If
'
'
'    If SystemUsesLightTheme Then
'        MsgBox "SystemUsesLightTheme"
'    Else
'        MsgBox "Nope System does not use LightTheme"
'    End If
'End Sub
