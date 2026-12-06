VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEDosStubHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ISerializable
'Public Type IMAGE_DOS_HEADER
Public MagicM             As Byte    '1 '    '1
Public MagicZ             As Byte    '1 '2   '
Public BytesInLastPage    As Integer '2 '4   '
Public Pages              As Integer '2 '6   '2
Public Relocations        As Integer '2 '8   '
Public ParagraphsInHeader As Integer '2 '10  '3
Public MinAlloc           As Integer '2 '12  '
Public MaxAlloc           As Integer '2 '14  '4
Public InitialSS          As Integer '2 '16  '
Public InitialSP          As Integer '2 '18  '5
Public CheckSum           As Integer '2 '20  '
Public InitialIP          As Integer '2 '22  '6
Public InitialCS          As Integer '2 '24  '
Public RelocationTableFileAddress As Integer '2 '26  '7
Public OverlayNumber      As Integer '2 '28  '
Public Reserved11         As Long    '4 '32  '8
Public Reserved12         As Long    '4 '36  '9
Public OEMIdentifier      As Integer '2 '38  '10
Public OEMInformation     As Integer '2 '40  '
Public Reserved21         As Long    '4 '44  '11
Public Reserved22         As Long    '4 '48  '12
Public Reserved23         As Long    '4 '52  '13
Public Reserved24         As Long    '4 '56  '14
Public Reserved25         As Long    '4 '60  '15
Public NewHeaderOffset    As Long    '4 '64  '16
'wahrscheinlich meistens 16*4 = 64bytes(&H40) lang,
'kann aber auch 32*4 = 128bytes(&H80) lang sein,
'deswegen hier noch ein zusätzliches Array
Private mRelocTable() As Byte
Private mStrErr As String

Private Sub Class_Initialize()
    MagicM = Asc("M") '23117 '77
    MagicZ = Asc("Z")        '90
    NewHeaderOffset = &H40
End Sub

Private Function ISerializable_Deserialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    ISerializable_Deserialize = aBR.ReadBytes(VarPtr(MagicM), C_LenBDOSStubHeader)
    Dim rtLen As Long: rtLen = NewHeaderOffset - RelocationTableFileAddress
    If rtLen > 0 Then
        ReDim mRelocTable(0 To rtLen - 1)
        ISerializable_Deserialize = aBR.ReadBytes(VarPtr(mRelocTable(0)), rtLen)
    End If
    Exit Function
Catch:
    ErrHandler "DeSerialize"
End Function

Private Function ISerializable_Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    ISerializable_Serialize = aBW.WriteBytes(VarPtr(MagicM), C_LenBDOSStubHeader)
    ISerializable_Serialize = aBW.WriteBytes(VarPtr(mRelocTable(0)), UBound(mRelocTable) + 1)
    Exit Function
Catch:
    ErrHandler "Serialize"
End Function

Public Function DeltaMZ() As Long
    DeltaMZ = VarPtr(NewHeaderOffset) + 4 - VarPtr(MagicM)
End Function
Public Function ToStr() As String
    Dim s As String
    Dim ss As String
    s = s & IndentStack.Peek & "IMAGE_DOS_HEADER" & vbCrLf
    ss = IndentStack.Push
    s = s & ss & "Magic                   : " & Chr(MagicM) & Chr(MagicZ) & vbCrLf
    s = s & ss & "BytesInLastPage         : " & CStr(BytesInLastPage) & vbCrLf
    s = s & ss & "Pages                   : " & CStr(Pages) & vbCrLf
    s = s & ss & "Relocations             : " & CStr(Relocations) & vbCrLf
    s = s & ss & "ParagraphsInHeader      : " & CStr(ParagraphsInHeader) & vbCrLf
    s = s & ss & "MinAlloc                : " & CStr(MinAlloc) & vbCrLf
    s = s & ss & "MaxAlloc                : " & CStr(MaxAlloc) & vbCrLf
    s = s & ss & "InitialSS               : " & CStr(InitialSS) & vbCrLf
    s = s & ss & "InitialSP               : " & CStr(InitialSP) & vbCrLf
    s = s & ss & "CheckSum                : " & CStr(CheckSum) & vbCrLf
    s = s & ss & "InitialIP               : " & CStr(InitialIP) & vbCrLf
    s = s & ss & "InitialCS               : " & CStr(InitialCS) & vbCrLf
    s = s & ss & "RelocationTableFileAddr : " & StrNHex(RelocationTableFileAddress) & vbCrLf
    s = s & ss & "OverlayNumber           : " & CStr(OverlayNumber) & vbCrLf
    'Reserved11 + Reserved12
    s = s & ss & "OEMIdentifier           : " & CStr(OEMIdentifier) & vbCrLf
    s = s & ss & "OEMInformation          : " & CStr(OEMInformation) & vbCrLf
    'Reserved21 + Reserved22 + Reserved23 + Reserved24 + Reserved25
    s = s & ss & "NewHeaderOffset         : " & StrNHex(NewHeaderOffset) & vbCrLf
    ToStr = s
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


