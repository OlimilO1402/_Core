VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PENTHeaders"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ISerializable
Public SignatureP     As Byte 'Long '4   '          '0
Public SignatureE     As Byte '
Public SignatureOdd   As Integer '0
Public FileHeader     As PEFileHeader
Public OptionalHeader As PEOptionalHeader
Public DataDirectory  As PEDataDirectory
Public SectionHeaders As Collection '() As IMAGE_SECTION_HEADER

Private mStrErr As String

Private Function ISerializable_DeSerialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    Dim i As Long, os As Long: os = aOffSet + 1 'wieso eigentlich + 1 ?
    SignatureP = aBR.ReadByte(os)
    SignatureE = aBR.ReadByte
    SignatureOdd = aBR.ReadInt16
    Set FileHeader = New PEFileHeader
    Call CDeserialize(aBR, FileHeader)
    Set OptionalHeader = New PEOptionalHeader
    Call CDeserialize(aBR, OptionalHeader)
    Call ClearDataDirectory
    Call CDeserialize(aBR, DataDirectory)
    'jetzt die SectionHeader lesen
    Call ClearSectionHeaders
    Dim aSH As PESectionHeader
    For i = 0 To FileHeader.NumberOfSections - 1
        Set aSH = New PESectionHeader
        Call CDeserialize(aBR, aSH)
        Call SectionHeaders.Add(aSH, aSH.SectionName)
    Next
    ISerializable_DeSerialize = True
    Exit Function
Catch:
    Call ErrHandler("DeSerialize")
End Function

Private Function ISerializable_Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    
    aBW.WriteByte SignatureP ', os)
    aBW.WriteByte SignatureE
    aBW.WriteInt16 SignatureOdd
    
    If FileHeader Is Nothing Then Exit Function
    CSerialize aBW, FileHeader
    
    If OptionalHeader Is Nothing Then Exit Function
    CSerialize aBW, OptionalHeader
    
    If DataDirectory Is Nothing Then Exit Function
    CSerialize aBW, DataDirectory
    
    If SectionHeaders Is Nothing Then Exit Function
    Dim aSH As PESectionHeader
    For Each aSH In SectionHeaders
        CSerialize aBW, aSH
    Next
    ISerializable_Serialize = True
    Exit Function
Catch:
    Call ErrHandler("Serialize")
End Function

Public Sub ClearDataDirectory()
    Set DataDirectory = New PEDataDirectory
End Sub

Public Sub ClearSectionHeaders()
    Set SectionHeaders = New Collection
End Sub

Public Function ToStr() As String
    Dim s As String
    Dim ss As String
    ss = IndentStack.Peek
    s = s & ss & "IMAGE_NT_HEADERS" & vbCrLf
    ss = IndentStack.Push
    s = s & ss & "Signature             : " & Chr$(SignatureP) & Chr$(SignatureE) & vbCrLf
    s = s & FileHeader.ToStr '& vbCrLf
    s = s & OptionalHeader.ToStr '& vbCrLf
    Call IndentStack.Push
    s = s & DataDirectory.ToStr(ss) '& vbCrLf
    Call IndentStack.Pop
    Dim aSH As PESectionHeader
    For Each aSH In SectionHeaders
        s = s & aSH.ToStr '& vbCrLf
        IndentStack.Pop
    Next
    IndentStack.Pop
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



