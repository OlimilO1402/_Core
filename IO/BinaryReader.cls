VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BinaryReader"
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

Public Function ReadBytes(ByVal ToPtr As Long, ByVal ByteLen As Long, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    With mByteBuffer.pudt: .cElements = ByteLen: .pvData = ToPtr: End With
    If aOffSet > 1 Then
        Get mFNr, aOffSet, mByteBuffer.p
    Else
        Get mFNr, , mByteBuffer.p
    End If
    ReadBytes = True
    Exit Function
Catch:
    Close mFNr
    DeleteBufferPtr
    ErrHandler "ReadBytes"
End Function

Public Function ReadByte(Optional ByVal aOffSet As Long) As Byte
Try: On Error GoTo Catch
    If aOffSet > 0 Then
        Get mFNr, aOffSet, ReadByte
    Else
        Get mFNr, , ReadByte
    End If
    Exit Function
Catch:
    Close mFNr
    ErrHandler "ReadBytes"
End Function

Public Function ReadInt16(Optional ByVal aOffSet As Long) As Integer
Try: On Error GoTo Catch
    If aOffSet > 0 Then
        Get mFNr, aOffSet, ReadInt16
    Else
        Get mFNr, , ReadInt16
    End If
    Exit Function
Catch:
    Close mFNr
    ErrHandler "ReadInt16"
End Function

Public Function ReadInt32(Optional ByVal aOffSet As Long) As Long
Try: On Error GoTo Catch
    If aOffSet > 0 Then
        Get mFNr, aOffSet, ReadInt32
    Else
        Get mFNr, , ReadInt32
    End If
    Exit Function
Catch:
    Close mFNr
    ErrHandler "ReadInt32"
End Function

Private Sub InitBufferPtr()
    With mByteBuffer.pudt: .pSA = VarPtr(.cDims): .cDims = 1 ': .fFeatures = FADF_RECORD
        .cbElements = 1: .lLBound = 0
    End With
    RtlMoveMemory ByVal ArrPtr(mByteBuffer.p), ByVal VarPtr(mByteBuffer), 4
End Sub

Private Sub DeleteBufferPtr()
    RtlZeroMemory ByVal ArrPtr(mByteBuffer.p), 4
End Sub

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

