VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEExportDirectory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ISerializable
Public Characteristics       As Long    '4 '
Public DateTimeStamp         As Long    '4 '8
Public MajorVersion          As Integer '2 '10
Public MinorVersion          As Integer '2 '12
Public ExportedDllNameRVA    As Long    '4 '16
Public BaseEAT               As Long    '4 '20
Public NumberOfFunctions     As Long    '4 '24
Public NumberOfNames         As Long    '4 '28
Public AddressOfFunctions    As Long    '4 '32
Public AddressOfNames        As Long    '4 '36
Public AddressOfNameOrdinals As Long    '4 '40

Private mStrErr As String

Private Function ISerializable_DeSerialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    mStrErr = vbNullString
    ISerializable_DeSerialize = aBR.ReadBytes(VarPtr(Characteristics), C_LenBExportDirectory, aOffSet + 1)
    Exit Function
Catch:
    Call ErrHandler("DeSerialize")
End Function

Private Function ISerializable_Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    ISerializable_Serialize = aBW.WriteBytes(VarPtr(Characteristics), C_LenBExportDirectory)
    Exit Function
Catch:
    Call ErrHandler("Serialize")
End Function

Public Function ToStr() As String
    Dim s As String
    Dim ss As String
    s = s & IndentStack.Peek & "IMAGE_EXPORT_DIRECTORY" & vbCrLf
    ss = IndentStack.Push
    s = s & ss & "Characteristics       : " & StrNHex(Characteristics) & vbCrLf
    s = s & ss & "DateTimeStamp         : " & CStr(DateTimeStamp) & vbCrLf
    s = s & ss & "MajorVersion          : " & CStr(MajorVersion) & vbCrLf
    s = s & ss & "MinorVersion          : " & CStr(MinorVersion) & vbCrLf
    s = s & ss & "ExportedDllNameRVA    : " & StrNHex(ExportedDllNameRVA) & vbCrLf
    s = s & ss & "BaseEAT               : " & StrNHex(BaseEAT) & vbCrLf
    s = s & ss & "NumberOfFunctions     : " & CStr(NumberOfFunctions) & vbCrLf
    s = s & ss & "NumberOfNames         : " & CStr(NumberOfNames) & vbCrLf
    s = s & ss & "AddressOfFunctions    : " & StrNHex(AddressOfFunctions) & vbCrLf
    s = s & ss & "AddressOfNames        : " & StrNHex(AddressOfNames) & vbCrLf
    s = s & ss & "AddressOfNameOrdinals : " & StrNHex(AddressOfNameOrdinals) & vbCrLf
    Call IndentStack.Pop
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



