VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEImportDescriptor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ISerializable
Public OriginalFirstThunk As Long '4 'ImportLookupTableRVA  As Long
Public DateTimeStamp      As Long '4 '8
Public ForwarderChain     As Long '4 '12
Public ImportedDllNameRVA As Long '4 '16
Public FirstThunk         As Long '4 '20 'ImportAddressTableRVA As Long

Private mStrErr As String

Private Function ISerializable_DeSerialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    mStrErr = vbNullString
    ISerializable_DeSerialize = aBR.ReadBytes(VarPtr(OriginalFirstThunk), C_LenBImportDescriptor, aOffSet)
    Exit Function
Catch:
    Call ErrHandler("DeSerialize")
End Function

Private Function ISerializable_Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    ISerializable_Serialize = aBW.WriteBytes(VarPtr(OriginalFirstThunk), C_LenBImportDescriptor)
    Exit Function
Catch:
    Call ErrHandler("Serialize")
End Function

Public Function ToStr() As String
    Dim s As String
    Dim ss As String
    s = s & IndentStack.Peek & "IMAGE_IMPORT_DESCRIPTOR" & vbCrLf
    ss = IndentStack.Push
    s = s & ss & "OriginalFirstThunk : " & StrNHex(OriginalFirstThunk) & vbCrLf
    s = s & ss & "DateTimeStamp      : " & CStr(DateTimeStamp) & vbCrLf
    s = s & ss & "ForwarderChain     : " & CStr(ForwarderChain) & vbCrLf
    s = s & ss & "ImportedDllNameRVA : " & StrNHex(ImportedDllNameRVA) & vbCrLf
    s = s & ss & "FirstThunk         : " & StrNHex(FirstThunk) & vbCrLf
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



