VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PESectionHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ISerializable
  'SectionName(0 To IMAGE_SIZEOF_SHORT_NAME - 1) As Byte
Public SectionNameChr0            As Byte    '1 '   '1
Public SectionNameChr1            As Byte    '1 '2  '
Public SectionNameChr2            As Byte    '1 '3  '
Public SectionNameChr3            As Byte    '1 '4  '
Public SectionNameChr4            As Byte    '1 '5  '2
Public SectionNameChr5            As Byte    '1 '6  '
Public SectionNameChr6            As Byte    '1 '7  '
Public SectionNameChr7            As Byte    '1 '8  '
  'union {DWORD PhysicalAddress; DWORD VirtualSize;} Misc;
Public PhysicalAddressVirtualSize As Long    '4 '12 '3
Public VirtualAddress             As Long    '4 '16 '4
Public SizeOfRawData              As Long    '4 '20 '5
Public PointerToRawData           As Long    '4 '24 '6
Public PointerToRelocations       As Long    '4 '28 '7
Public PointerToLinenumbers       As Long    '4 '32 '8
Public NumberOfRelocations        As Integer '2 '34 '9
Public NumberOfLinenumbers        As Integer '2 '36 '
Public Characteristics            As SectionCharacteristics    '4 '40 '10

Private mRawData() As Byte
Private mStrErr As String

Private Function ISerializable_Deserialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    Dim os As Long: os = aOffSet + 1 'wieso eigentlich +1 ???
    ISerializable_Deserialize = aBR.ReadBytes(VarPtr(SectionNameChr0), C_LenBSectionHeader, os)
    Exit Function
Catch:
    ErrHandler "DeSerialize"
End Function

Private Function ISerializable_Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    ISerializable_Serialize = aBW.WriteBytes(VarPtr(SectionNameChr0), C_LenBSectionHeader)
    Exit Function
Catch:
    ErrHandler "Serialize"
End Function

Public Property Let SectionName(StrVal As String)
    Dim i As Long
    If Len(StrVal) > i Then SectionNameChr0 = Asc(Mid$(StrVal, i + 1)): i = i + 1 Else SectionNameChr0 = 0 ': End If
    If Len(StrVal) > i Then SectionNameChr1 = Asc(Mid$(StrVal, i + 1)): i = i + 1 Else SectionNameChr1 = 0 ': End If
    If Len(StrVal) > i Then SectionNameChr2 = Asc(Mid$(StrVal, i + 1)): i = i + 1 Else SectionNameChr2 = 0 ': End If
    If Len(StrVal) > i Then SectionNameChr3 = Asc(Mid$(StrVal, i + 1)): i = i + 1 Else SectionNameChr3 = 0 ': End If
    If Len(StrVal) > i Then SectionNameChr4 = Asc(Mid$(StrVal, i + 1)): i = i + 1 Else SectionNameChr4 = 0 ': End If
    If Len(StrVal) > i Then SectionNameChr5 = Asc(Mid$(StrVal, i + 1)): i = i + 1 Else SectionNameChr5 = 0 ': End If
    If Len(StrVal) > i Then SectionNameChr6 = Asc(Mid$(StrVal, i + 1)): i = i + 1 Else SectionNameChr6 = 0 ': End If
    If Len(StrVal) > i Then SectionNameChr7 = Asc(Mid$(StrVal, i + 1)): i = i + 1 Else SectionNameChr7 = 0 ': End If
    If Len(StrVal) > i Then MsgBox "Der Name darf nicht länger als 8 Zeichen sein: " & StrVal
End Property

Public Property Get SectionName() As String
    Dim s As String
    If SectionNameChr0 > 0 Then s = s & Chr$(SectionNameChr0)
    If SectionNameChr1 > 0 Then s = s & Chr$(SectionNameChr1)
    If SectionNameChr2 > 0 Then s = s & Chr$(SectionNameChr2)
    If SectionNameChr3 > 0 Then s = s & Chr$(SectionNameChr3)
    If SectionNameChr4 > 0 Then s = s & Chr$(SectionNameChr4)
    If SectionNameChr5 > 0 Then s = s & Chr$(SectionNameChr5)
    If SectionNameChr6 > 0 Then s = s & Chr$(SectionNameChr6)
    If SectionNameChr7 > 0 Then s = s & Chr$(SectionNameChr7)
    SectionName = s
End Property

Public Function ReadRawData(aBR As BinaryReader) As Boolean
    Dim size As Long, m As Long
    'size = mSection.SizeOfRawData
    'size = mSection.PhysicalAddressVirtualSize
    size = Min(PhysicalAddressVirtualSize, SizeOfRawData)
    'm = size Mod 4:   size = size + (4 - m)
    ReDim mRawData(0 To size - 1)
    Call aBR.ReadBytes(VarPtr(mRawData(0)), size, PointerToRawData + 1)
End Function

Public Sub EraseRawData()
    Erase mRawData
End Sub

Public Function WriteRawData(aBW As BinaryWriter) As Boolean
    'Put #aFNr, mSection.PointerToRawData, mRawData
    'Put #aFNr, , mRawData
    On Error Resume Next 'brechstange
    Call aBW.WriteBytes(VarPtr(mRawData(0)), UBound(mRawData) + 1)
End Function

Private Function Min(V1, V2)
    If V1 < V2 Then Min = V1 Else Min = V2
End Function

Public Function ToStr() As String
    Dim ss As String: ss = IndentStack.Push
    Dim s  As String:  s = s & ss & "IMAGE_SECTION_HEADER " & vbCrLf
    s = s & ss & "SectionName                : " & SectionName & vbCrLf
    s = s & ss & "PhysicalAddressVirtualSize : " & CStr(PhysicalAddressVirtualSize) & vbCrLf
    s = s & ss & "VirtualAddress             : " & CStr(VirtualAddress) & vbCrLf
    s = s & ss & "SizeOfRawData              : " & CStr(SizeOfRawData) & vbCrLf
    s = s & ss & "PointerToRawData           : " & CStr(PointerToRawData) & vbCrLf
    s = s & ss & "PointerToRelocations       : " & CStr(PointerToRelocations) & vbCrLf
    s = s & ss & "PointerToLinenumbers       : " & CStr(PointerToLinenumbers) & vbCrLf
    s = s & ss & "NumberOfRelocations        : " & CStr(NumberOfRelocations) & vbCrLf
    s = s & ss & "NumberOfLinenumbers        : " & CStr(NumberOfLinenumbers) & vbCrLf
    s = s & ss & "Characteristics            : " & CStr(Characteristics) & vbCrLf
    s = s & Characteristics_ToStr(IndentStack.Push) & vbCrLf
    IndentStack.Pop
    IndentStack.Pop
    ToStr = s
End Function

Public Property Get IsExecutable() As Boolean
    IsExecutable = (Characteristics And IMAGE_SCN_MEM_EXECUTE)
End Property

Private Function Characteristics_ToStr(ss As String) As String
    Dim s As String
    Dim c As SectionCharacteristics: c = Characteristics
    
    If c And IMAGE_SCN_TYPE_NO_PAD Then s = s & ss & "IMAGE_SCN_TYPE_NO_PAD" & vbCrLf
    If c And IMAGE_SCN_CNT_CODE Then s = s & ss & "IMAGE_SCN_CNT_CODE" & vbCrLf
    If c And IMAGE_SCN_CNT_INITIALIZED_DATA Then s = s & ss & "IMAGE_SCN_CNT_INITIALIZED_DATA" & vbCrLf
    If c And IMAGE_SCN_CNT_UNINITIALIZED_DATA Then s = s & ss & "IMAGE_SCN_CNT_UNINITIALIZED_DATA" & vbCrLf
    If c And IMAGE_SCN_LNK_OTHER Then s = s & ss & "IMAGE_SCN_LNK_OTHER" & vbCrLf
    If c And IMAGE_SCN_LNK_INFO Then s = s & ss & "IMAGE_SCN_LNK_INFO" & vbCrLf
    If c And IMAGE_SCN_LNK_REMOVE Then s = s & ss & "IMAGE_SCN_LNK_REMOVE" & vbCrLf
    If c And IMAGE_SCN_LNK_COMDAT Then s = s & ss & "IMAGE_SCN_LNK_COMDAT" & vbCrLf
    If c And IMAGE_SCN_NO_DEFER_SPEC_EXC Then s = s & ss & "IMAGE_SCN_NO_DEFER_SPEC_EXC" & vbCrLf
    If c And IMAGE_SCN_GPREL Then s = s & ss & "IMAGE_SCN_GPREL" & vbCrLf
      
    If c And IMAGE_SCN_MEM_PURGEABLE Then s = s & ss & "IMAGE_SCN_MEM_PURGEABLE" & vbCrLf
    If c And IMAGE_SCN_MEM_LOCKED Then s = s & ss & "IMAGE_SCN_MEM_LOCKED" & vbCrLf
    If c And IMAGE_SCN_MEM_PRELOAD Then s = s & ss & "IMAGE_SCN_MEM_PRELOAD" & vbCrLf
    If c And IMAGE_SCN_ALIGN_1BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_1BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_2BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_2BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_4BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_4BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_8BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_8BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_16BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_16BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_32BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_32BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_64BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_64BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_128BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_128BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_256BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_256BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_512BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_512BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_1024BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_1024BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_2048BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_2048BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_4096BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_4096BYTES" & vbCrLf
    If c And IMAGE_SCN_ALIGN_8192BYTES Then s = s & ss & "IMAGE_SCN_ALIGN_8192BYTES" & vbCrLf
      
    If c And IMAGE_SCN_LNK_NRELOC_OVFL Then s = s & ss & "IMAGE_SCN_LNK_NRELOC_OVFL" & vbCrLf
    If c And IMAGE_SCN_MEM_DISCARDABLE Then s = s & ss & "IMAGE_SCN_MEM_DISCARDABLE" & vbCrLf
    If c And IMAGE_SCN_MEM_NOT_CACHED Then s = s & ss & "IMAGE_SCN_MEM_NOT_CACHED" & vbCrLf
    If c And IMAGE_SCN_MEM_NOT_PAGED Then s = s & ss & "IMAGE_SCN_MEM_NOT_PAGED" & vbCrLf
    If c And IMAGE_SCN_MEM_SHARED Then s = s & ss & "IMAGE_SCN_MEM_SHARED" & vbCrLf
    If c And IMAGE_SCN_MEM_EXECUTE Then s = s & ss & "IMAGE_SCN_MEM_EXECUTE" & vbCrLf
    If c And IMAGE_SCN_MEM_READ Then s = s & ss & "IMAGE_SCN_MEM_READ" & vbCrLf
    If c And IMAGE_SCN_MEM_WRITE Then s = s & ss & "IMAGE_SCN_MEM_WRITE" & vbCrLf
    
    Characteristics_ToStr = s
End Function

Private Sub ErrHandler(StrErr As String, Optional bMess As Boolean = True)
    If Err = 0 Then
        mStrErr = mStrErr & StrErr & vbCrLf
    Else
        mStrErr = mStrErr & "FehlerNr: " & Err.Number & " in: PESectionHeader::" & StrErr & vbCrLf _
                          & Err.Description & vbCrLf
    End If
    If bMess Then
        Call MsgBox(mStrErr, vbCritical)
        mStrErr = vbNullString
    End If
End Sub


