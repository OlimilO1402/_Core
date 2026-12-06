VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEFileHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ISerializable
Public Machine              As Integer    '2       '1
Public NumberOfSections     As Integer    '2 '4    '
Public DateTimeStamp        As Long       '4 '8    '2
Public PointerToSymbolTable As Long       '4 '12   '3
Public NumberOfSymbols      As Long       '4 '16   '4
Public SizeOfOptionalHeader As Integer    '2 '18   '5
Public Characteristics      As Integer    '2 '20   '

Private mStrErr As String

Private Function ISerializable_DeSerialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    ISerializable_DeSerialize = aBR.ReadBytes(VarPtr(Machine), C_LenBFileHeader)
    Exit Function
Catch:
    Call ErrHandler("DeSerialize")
End Function

Private Function ISerializable_Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    ISerializable_Serialize = aBW.WriteBytes(VarPtr(Machine), C_LenBFileHeader)
    Exit Function
Catch:
    Call ErrHandler("Serialize")
End Function

Public Property Let FileCharacteristics(LngVal As FileCharacteristics)
    Characteristics = CInt(LngVal)
End Property
Public Property Get FileCharacteristics() As FileCharacteristics
    FileCharacteristics = CLng(Characteristics)
End Property
Public Function ToStr() As String
    Dim s As String
    Dim ss As String
    ss = IndentStack.Peek
    s = s & ss & "IMAGE_FILE_HEADER" & vbCrLf
    ss = IndentStack.Push
    s = s & ss & "Machine              : " & MachineToStr & vbCrLf
    s = s & ss & "NumberOfSections     : " & CStr(NumberOfSections) & vbCrLf
    s = s & ss & "DateTimeStamp        : " & DateTimeStamp_ToStr(DateTimeStamp) & vbCrLf 'CStr(DateTimeStamp) & vbCrLf
    s = s & ss & "PointerToSymbolTable : " & CStr(PointerToSymbolTable) & vbCrLf
    s = s & ss & "NumberOfSymbols      : " & CStr(NumberOfSymbols) & vbCrLf
    s = s & ss & "SizeOfOptionalHeader : " & CStr(SizeOfOptionalHeader) & vbCrLf
    s = s & ss & "Characteristics      : " & CStr(Characteristics) & vbCrLf
    s = s & FileCharacteristics_ToStr(IndentStack.Push)
      Call IndentStack.Pop
    Call IndentStack.Pop
    ToStr = s
End Function
Private Function MachineToStr() As String
    Dim s As String
    Select Case Me.Machine
    Case ImageFileMachine_Unknown:       s = "Unknown"
    Case ImageFileMachine_I386:          s = "I386"
    Case ImageFileMachine_I486:          s = "I486"
    Case ImageFileMachine_I586:          s = "I586 Intel Pentium"
    Case ImageFileMachine_MIPSR3000BE:   s = "MIPS R3000, big endian"
    Case ImageFileMachine_MIPSR3000LE:   s = "MIPS R3000, little endian"
    Case ImageFileMachine_MIPSR4000LE:   s = "MIPS R4000, little endian"
    Case ImageFileMachine_MIPSR10000LE:  s = "MIPS R10000, little endian"
    Case ImageFileMachine_DECAlpha:      s = "DEC Alpha"
    Case ImageFileMachine_HitachiSH3:    s = "Hitachi SH3"
    Case ImageFileMachine_HitachiSH4:    s = "Hitachi SH4"
    Case ImageFileMachine_Thumb:         s = "Thumb"
    Case ImageFileMachine_ARM:           s = "ARM"
    Case ImageFileMachine_IBMPowerPC:    s = "IBM PowerPC, little endian"
    Case ImageFileMachine_IA64:          s = "IA64"
    Case ImageFileMachine_MIPS16:        s = "MIPS16"
    Case ImageFileMachine_MotorolaM68K:  s = "Motorola 68000 series"
    Case ImageFileMachine_DECAlpha64:    s = "Alpha AXP™ 64-bit"
    Case ImageFileMachine_MIPSFPU:       s = "MIPS with FPU"
    Case ImageFileMachine_MIPSFPU16:     s = "MIPS16 with FPU"
    Case ImageFileMachine_AMD64:         s = "AMD64"
    End Select
    MachineToStr = s
End Function
Private Function FileCharacteristics_ToStr(ss As String)
    Dim s As String
    If FileCharacteristics And FC_AGGRESIVE_WS_TRIM Then s = s & ss & "FC_AGGRESIVE_WS_TRIM" & vbCrLf
    If FileCharacteristics And FC_32BIT_MACHINE Then s = s & ss & "FC_32BIT_MACHINE" & vbCrLf
    If FileCharacteristics And FC_BYTES_REVERSED_LO Then s = s & ss & "FC_BYTES_REVERSED_LO" & vbCrLf
    If FileCharacteristics And FC_DEBUG_STRIPPED Then s = s & ss & "FC_DEBUG_STRIPPED" & vbCrLf
    If FileCharacteristics And FC_DLL Then s = s & ss & "FC_DLL" & vbCrLf
    If FileCharacteristics And FC_EXECUTABLE_IMAGE Then s = s & ss & "FC_EXECUTABLE_IMAGE" & vbCrLf
    If FileCharacteristics And FC_LINE_NUMS_STRIPPED Then s = s & ss & "FC_LINE_NUMS_STRIPPED" & vbCrLf
    If FileCharacteristics And FC_LOCAL_SYMS_STRIPPED Then s = s & ss & "FC_LOCAL_SYMS_STRIPPED" & vbCrLf
    If FileCharacteristics And FC_NET_RUN_FROM_SWAP Then s = s & ss & "FC_NET_RUN_FROM_SWAP" & vbCrLf
    If FileCharacteristics And FC_RELOCS_STRIPPED Then s = s & ss & "FC_RELOCS_STRIPPED" & vbCrLf
    If FileCharacteristics And FC_REMOVABLE_RUN_FROM_SWAP Then s = s & ss & "FC_REMOVABLE_RUN_FROM_SWAP" & vbCrLf
    If FileCharacteristics And FC_SYSTEM Then s = s & ss & "FC_SYSTEM" & vbCrLf
    If FileCharacteristics And FC_UP_SYSTEM_ONLY Then s = s & ss & "FC_UP_SYSTEM_ONLY" & vbCrLf
    FileCharacteristics_ToStr = s
End Function

Private Sub ErrHandler(StrErr As String, Optional bMess As Boolean = True)
    If Err = 0 Then
        mStrErr = mStrErr & StrErr & vbCrLf
    Else
        mStrErr = mStrErr & "FehlerNr: " & Err.Number & " in: BinaryReader::" & StrErr & vbCrLf _
                          & Err.Description & vbCrLf
    End If
    If bMess Then
        MsgBox mStrErr, vbCritical
        mStrErr = vbNullString
    End If
End Sub



