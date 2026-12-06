VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BinaryWriter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mBaseStream As FileStream
Private Type TBufferPtr
    pudt As TUDTPtr
    p() As Byte
End Type
Private mByteBuffer As TBufferPtr
Private mStrErr     As String
Private mFNr        As Integer

Private Sub Class_Initialize()
    InitBufferPtr
End Sub

Private Sub Class_Terminate()
    DeleteBufferPtr
    mBaseStream.CClose
End Sub

Friend Sub New_(aFS As FileStream)
    Set mBaseStream = aFS
    mFNr = mBaseStream.OOpen
End Sub

Public Function WriteBytes(ByVal FromPtr As Long, ByVal ByteLen As Long, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    With mByteBuffer.pudt: .cElements = ByteLen: .pvData = FromPtr: End With
    If aOffSet > 1 Then
        Put mFNr, aOffSet, mByteBuffer.p
    Else
        Put mFNr, , mByteBuffer.p
    End If
    WriteBytes = True
    Exit Function
Catch:
    mBaseStream.CClose
    DeleteBufferPtr
    ErrHandler "WriteBytes"
End Function

Public Function WriteByte(ByVal aByte As Byte, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    If aOffSet > 0 Then
        Put mFNr, aOffSet, aByte
    Else
        Put mFNr, , aByte
    End If
    WriteByte = True
    Exit Function
Catch:
    mBaseStream.CClose
    ErrHandler "WriteByte"
End Function

Public Function WriteInt16(ByVal aInt16 As Integer, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    If aOffSet > 0 Then
        Put mFNr, aOffSet, aInt16
    Else
        Put mFNr, , aInt16
    End If
    WriteInt16 = True
    Exit Function
Catch:
    Call mBaseStream.CClose
    Call ErrHandler("WriteInt16")
End Function

Private Sub InitBufferPtr()
    With mByteBuffer.pudt: .pSA = VarPtr(.cDims): .cDims = 1 ': .fFeatures = FADF_RECORD
        .cbElements = 1: .lLbound = 0
    End With
    RtlMoveMemory ByVal ArrPtr(mByteBuffer.p), ByVal VarPtr(mByteBuffer), 4
End Sub

Private Sub DeleteBufferPtr()
  Call RtlZeroMemory(ByVal ArrPtr(mByteBuffer.p), 4)
End Sub

Private Sub ErrHandler(StrErr As String, Optional bMess As Boolean = True)
    If Err = 0 Then
        mStrErr = mStrErr & StrErr & vbCrLf
    Else
        mStrErr = mStrErr & "FehlerNr: " & Err.Number & " in: BinaryWriter::" & StrErr & vbCrLf _
                          & Err.Description & vbCrLf
    End If
    If bMess Then
        MsgBox mStrErr, vbCritical
        mStrErr = vbNullString
    End If
End Sub




