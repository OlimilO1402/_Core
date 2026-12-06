VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEHeaders"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ISerializable
'diese Oberklasse verwaltet alle anderen
Public DosStubHeader       As PEDosStubHeader
Public NTHeaders           As PENTHeaders 'IMAGE_NT_HEADERS

Private mStrErr            As String

Private Function ISerializable_Deserialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    mStrErr = vbNullString
    Set DosStubHeader = New PEDosStubHeader
    CDeserialize aBR, DosStubHeader
    Set NTHeaders = New PENTHeaders
    CDeserialize aBR, NTHeaders, DosStubHeader.NewHeaderOffset
    ISerializable_Deserialize = True
    Exit Function
Catch:
    ErrHandler "DeSerialize"
End Function

Private Function ISerializable_Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    If Not DosStubHeader Is Nothing Then
        CSerialize aBW, DosStubHeader
        If Not NTHeaders Is Nothing Then
            CSerialize aBW, NTHeaders
        End If
        ISerializable_Serialize = True
    End If
    Exit Function
Catch:
    Call ErrHandler("Serialize")
End Function

''//##########################\\' Bool Headerprops '//##########################\\'
Public Property Get IsExecutable() As Boolean
    If (DosStubHeader.MagicM = Asc("M")) And (DosStubHeader.MagicZ = Asc("Z")) Then IsExecutable = True ' = &H5A4D&
End Property

Public Property Get IsWinExec() As Boolean '&H000000B0
    If (DosStubHeader.NewHeaderOffset <> 0) Then IsWinExec = True
End Property

Public Property Get IncludesRelocatables() As Boolean
    If (DosStubHeader.RelocationTableFileAddress <> 0) Then IncludesRelocatables = True
End Property

Public Function IsValidFileFormat() As Boolean
    IsValidFileFormat = (NTHeaders.FileHeader.SizeOfOptionalHeader >= 224)
End Function

Public Property Get IsPE() As Boolean
    'Asc("E") = &H45; Asc("P") = &H50 '&H4550&)
    If (NTHeaders.SignatureP = Asc("P")) And (NTHeaders.SignatureE = Asc("E")) Then If (NTHeaders.FileHeader.Machine >= &H14C&) Then IsPE = True
End Property

Public Property Get HasSections() As Boolean
    If (NTHeaders.FileHeader.NumberOfSections > 0) Then HasSections = True
End Property

Public Property Get HasMoreSections() As Boolean
    If (NTHeaders.FileHeader.NumberOfSections > 1) Then HasMoreSections = True
End Property

Public Property Get IsSymbolTable()
    If (NTHeaders.FileHeader.NumberOfSymbols > 0) Or (NTHeaders.FileHeader.PointerToSymbolTable > 0) Then IsSymbolTable = True
End Property

Public Property Get IncludesUnresolvedExternal() As Boolean
  If (NTHeaders.FileHeader.Characteristics <> 0) Then IncludesUnresolvedExternal = True
End Property

Public Property Get IsCorrupt()
  If (NTHeaders.OptionalHeader.Magic) <> &H10B& Then IsCorrupt = True
End Property

Public Property Get IsCodeSectionEmpty() As Boolean
  If (NTHeaders.OptionalHeader.SizeOfCode = 0) Then IsCodeSectionEmpty = True
End Property

Public Property Get IsOnlyCodeSection() As Boolean
  'if DosStubHeader.
  'If (DosStubHeader(9) And &H20000020) = &H20000020 Then IsOnlyCodeSection = True
End Property

Public Function Check() As Boolean
    Check = True
    If Not IsExecutable Then Call ErrHandler("Not an executable file", False):                 Check = False
    If Not IsWinExec Then Call ErrHandler("Not a windows executable", False):                  Check = False
    If Not IsPE Then Call ErrHandler("Only PE-files as supported", False):                     Check = False
    If Not HasSections Then Call ErrHandler("File has no sections included", False):           Check = False
    If HasMoreSections Then Call ErrHandler("There are more than one section", False):         Check = False
    If IsSymbolTable Then Call ErrHandler("Symbol tables are not supported", False):           Check = False
    If IncludesUnresolvedExternal Then Call ErrHandler("File includes unresolved externals", False): Check = False
    If IsCorrupt Then Call ErrHandler("File is corrupt", False):                               Check = False
    If IsCodeSectionEmpty Then Call ErrHandler("Code section is empty", False):                Check = False
    If Not IsOnlyCodeSection Then Call ErrHandler("There are other sections than code section", False):  Check = False
    If IncludesRelocatables Then Call ErrHandler("Code includes relocatables", False):         Check = False
End Function

Public Property Get Error_ToStr() As String
    Error_ToStr = mStrErr
End Property

Public Function ToStr() As String
    Dim s As String
    'Dim ind As Long
    s = s & IndentStack.Peek & "PE-Header" & vbCrLf
    IndentStack.Push
    s = s & DosStubHeader.ToStr
    IndentStack.Pop
    s = s & NTHeaders.ToStr
    IndentStack.Clear
    ToStr = s
End Function

''Privates
Private Sub ErrHandler(StrErr As String, Optional bMess As Boolean = True)
    If Err = 0 Then
        mStrErr = mStrErr & StrErr & vbCrLf
    Else
        mStrErr = mStrErr & "FehlerNr: " & Err.Number & " in: PEHeaders::" & StrErr & vbCrLf _
                          & Err.Description & vbCrLf
    End If
    If bMess Then
        Call MsgBox(mStrErr, vbCritical)
        mStrErr = vbNullString
    End If
End Sub

