VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEOptionalHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ISerializable
Public Magic                       As Integer  '2      '6
Public MajorLinkerVersion          As Byte     '1 '3   '
Public MinorLinkerVersion          As Byte     '1 '4   '
Public SizeOfCode                  As Long     '4 '8   '7
Public SizeOfInitializedData       As Long     '4 '12  '8
Public SizeOfUninitializedData     As Long     '4 '16  '9
Public AddressOfEntryPoint         As Long     '4 '20  '10
Public BaseOfCode                  As Long     '4 '24  '11
Public BaseOfData                  As Long     '4 '28  '12
Public ImageBase                   As Long     '4 '32  '13
Public SectionAlignment            As Long     '4 '36  '14
Public FileAlignment               As Long     '4 '40  '15
Public MajorOperatingSystemVersion As Integer  '2 '42  '16
Public MinorOperatingSystemVersion As Integer  '2 '44  '
Public MajorImageVersion           As Integer  '2 '46  '17
Public MinorImageVersion           As Integer  '2 '48  '
Public MajorSubsystemVersion       As Integer  '2 '50  '18
Public MinorSubsystemVersion       As Integer  '2 '52  '
Public Reserved1                   As Long     '4 '56  '19
Public SizeOfImage                 As Long     '4 '60  '20
Public SizeOfHeaders               As Long     '4 '64  '21
Public CheckSum                    As Long     '4 '68  '22
Public Subsystem                   As Integer  '2 '70  '23 'IMAGE_SUBSYSTEM
Public DllCharacteristics          As Integer  '2 '72  '   'IMAGE_DLLCHARACTERISTICS
Public SizeOfStackReserve          As Long     '4 '76  '24
Public SizeOfStackCommit           As Long     '4 '80  '25
Public SizeOfHeapReserve           As Long     '4 '84  '26
Public SizeOfHeapCommit            As Long     '4 '88  '27
Public LoaderFlags                 As Long     '4 '92  '28
Public NumberOfRvaAndSizes         As Long     '4 '96  '29

Private mStrErr As String

Private Function ISerializable_DeSerialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    mStrErr = vbNullString
    ISerializable_DeSerialize = aBR.ReadBytes(VarPtr(Magic), C_LenBOptionalHeader)
    Exit Function
Catch:
    Call ErrHandler("DeSerialize")
End Function

Private Function ISerializable_Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    mStrErr = vbNullString
    ISerializable_Serialize = aBW.WriteBytes(VarPtr(Magic), C_LenBOptionalHeader)
    Exit Function
Catch:
    Call ErrHandler("Serialize")
End Function

Public Function ToStr() As String
    Dim ss As String: ss = IndentStack.Push
    Dim s As String: s = s & IndentStack.Peek & "IMAGE_OPTIONAL_HEADER" & vbCrLf
    s = s & ss & "Magic                       : " & StrNHex(Magic) & vbCrLf 'Chr(MagicP) & Chr(MagicE) & vbCrLf
    s = s & ss & "MajorLinkerVersion          : " & CStr(MajorLinkerVersion) & vbCrLf
    s = s & ss & "MinorLinkerVersion          : " & CStr(MinorLinkerVersion) & vbCrLf
    s = s & ss & "SizeOfCode                  : " & CStr(SizeOfCode) & vbCrLf
    s = s & ss & "SizeOfInitializedData       : " & CStr(SizeOfInitializedData) & vbCrLf
    s = s & ss & "SizeOfUninitializedData     : " & CStr(SizeOfUninitializedData) & vbCrLf
    s = s & ss & "AddressOfEntryPoint         : " & CStr(AddressOfEntryPoint) & vbCrLf
    s = s & ss & "BaseOfCode                  : " & CStr(BaseOfCode) & vbCrLf
    s = s & ss & "BaseOfData                  : " & CStr(BaseOfData) & vbCrLf
    s = s & ss & "SectionAlignment            : " & CStr(SectionAlignment) & vbCrLf
    s = s & ss & "FileAlignment               : " & CStr(FileAlignment) & vbCrLf
    s = s & ss & "MajorOperatingSystemVersion : " & CStr(MajorOperatingSystemVersion) & vbCrLf
    s = s & ss & "MinorOperatingSystemVersion : " & CStr(MinorOperatingSystemVersion) & vbCrLf
    s = s & ss & "MajorImageVersion           : " & CStr(MajorImageVersion) & vbCrLf
    s = s & ss & "MinorImageVersion           : " & CStr(MinorImageVersion) & vbCrLf
    s = s & ss & "MajorSubsystemVersion       : " & CStr(MajorSubsystemVersion) & vbCrLf
    s = s & ss & "MinorSubsystemVersion       : " & CStr(MinorSubsystemVersion) & vbCrLf
    'Reserved1
    s = s & ss & "SizeOfImage                 : " & CStr(SizeOfImage) & vbCrLf
    s = s & ss & "SizeOfHeaders               : " & CStr(SizeOfHeaders) & vbCrLf
    s = s & ss & "CheckSum                    : " & CStr(CheckSum) & vbCrLf
    s = s & ss & "Subsystem                   : " & CStr(Subsystem) & " " & Subsystem_ToStr & vbCrLf
    s = s & ss & "DllCharacteristics          : " & CStr(DllCharacteristics) & " " & DllCharacteristics_ToStr & vbCrLf
    s = s & ss & "SizeOfStackReserve          : " & CStr(SizeOfStackReserve) & vbCrLf
    s = s & ss & "SizeOfStackCommit           : " & CStr(SizeOfStackCommit) & vbCrLf
    s = s & ss & "SizeOfHeapReserve           : " & CStr(SizeOfHeapReserve) & vbCrLf
    s = s & ss & "SizeOfHeapCommit            : " & CStr(SizeOfHeapCommit) & vbCrLf
    s = s & ss & "LoaderFlags                 : " & CStr(LoaderFlags) & vbCrLf
    s = s & ss & "NumberOfRvaAndSizes         : " & CStr(NumberOfRvaAndSizes) & vbCrLf
    ToStr = s
    ss = IndentStack.Pop
End Function

Public Function Subsystem_ToStr() As String
    Dim s As String, i As IMAGE_SUBSYSTEM: i = CLng(Subsystem)
    Select Case i
    Case IS_UNKNOWN:                 s = "UNKNOWN"
    Case IS_NATIVE:                  s = "NATIVE"
    Case IS_WINDOWS_GUI:             s = "WINDOWS_GUI"
    Case IS_WINDOWS_CUI:             s = "WINDOWS_CUI"
    Case IS_POSIX_CUI:               s = "POSIX_CUI"
    Case IS_WINDOWS_CE_GUI:          s = "WINDOWS_CE_GUI"
    Case IS_EFI_APPLICATION:         s = "EFI_APPLICATION"
    Case IS_EFI_BOOT_SERVICE_DRIVER: s = "EFI_BOOT_SERVICE_DRIVER"
    Case IS_EFI_RUNTIME_DRIVER:      s = "EFI_RUNTIME_DRIVER"
    End Select
    Subsystem_ToStr = s
End Function

Public Function DllCharacteristics_ToStr() As String
    Dim s As String, d As IMAGE_DLLCHARACTERISTICS: d = CLng(DllCharacteristics)
    Select Case d
    Case DLL_NO_BIND:               s = "NO_BIND"
    Case DLL_TERMINAL_SERVER_AWARE: s = "TERMINAL_SERVER_AWARE"
    Case DLL_WDM_DRIVER:            s = "WDM_DRIVER"
    End Select
    s = DllCharacteristics_ToStr
End Function

Private Sub ErrHandler(StrErr As String, Optional bMess As Boolean = True)
    If Err = 0 Then
        mStrErr = mStrErr & StrErr & vbCrLf
    Else
        mStrErr = mStrErr & "FehlerNr: " & Err.Number & " in: PEOptionalHeader::" & StrErr & vbCrLf _
                          & Err.Description & vbCrLf
    End If
    If bMess Then
        Call MsgBox(mStrErr, vbCritical)
        mStrErr = vbNullString
    End If
End Sub
  
