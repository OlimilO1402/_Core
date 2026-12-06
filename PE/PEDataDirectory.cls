VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEDataDirectory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ISerializable
'Public ExportDirectory As PEExportDirectory
'Public ImportDescriptor As PEImportDescriptor
Private mDirectory(0 To IMAGE_NUMBEROF_DIRECTORY_ENTRIES - 1) As IMAGE_DATA_DIRECTORY
Private mDataEntries As Collection 'stores PEDirectoryEntry -objects
Private mDirStr(0 To IMAGE_NUMBEROF_DIRECTORY_ENTRIES - 1) As String 'for ToStr
Private mStrErr As String

Private Sub Class_Initialize()
    mDirStr(0) = "Export":    mDirStr(1) = "Import":      mDirStr(2) = "Resource"
    mDirStr(3) = "Exception": mDirStr(4) = "Security":    mDirStr(5) = "BaseReloc"
    mDirStr(6) = "DDebug":    mDirStr(7) = "CopyRight":   mDirStr(8) = "GlobalPtr"
    mDirStr(9) = "TLS":       mDirStr(10) = "LoadConfig": mDirStr(11) = "BoundImport"
    mDirStr(12) = "IAT"
End Sub

Private Function ISerializable_DeSerialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    Dim lb As Long: lb = LenB(mDirectory(0)) * (IMAGE_NUMBEROF_DIRECTORY_ENTRIES)
    ISerializable_DeSerialize = aBR.ReadBytes(VarPtr(mDirectory(0)), lb)
    Dim i As Long, aDE As PEDirectoryEntry
    Call ClearDataEntries
    For i = 0 To IMAGE_NUMBEROF_DIRECTORY_ENTRIES - 1
        Set aDE = MNew.PEDirectoryEntry(Me, i)
        Call mDataEntries.Add(aDE, CStr(i + 1))
    Next
    Exit Function
Catch:
    ErrHandler "DeSerialize"
End Function

Private Function ISerializable_Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
Try: On Error GoTo Catch
    Dim lb As Long: lb = LenB(mDirectory(0)) * (IMAGE_NUMBEROF_DIRECTORY_ENTRIES)
    ISerializable_Serialize = aBW.WriteBytes(VarPtr(mDirectory(0)), lb)
    Exit Function
Catch:
    ErrHandler "Serialize"
End Function

Public Sub ClearDataEntries()
    Set mDataEntries = New Collection
End Sub

Public Property Let VirtualAddress(Index As Long, aLngVal As Long)
    mDirectory(Index).VirtualAddress = aLngVal
End Property

Public Property Get VirtualAddress(Index As Long) As Long
    VirtualAddress = mDirectory(Index).VirtualAddress
End Property

Public Property Let size(Index As Long, aLngVal As Long)
    mDirectory(Index).size = aLngVal
End Property

Public Property Get size(Index As Long) As Long
    size = mDirectory(Index).size
End Property

Public Property Get Export() As PEDirectoryEntry
    Set Export = mDataEntries(IMAGE_DIRECTORY_ENTRY_EXPORT)
End Property

Public Property Get Import() As PEDirectoryEntry
    Set Import = mDataEntries(IMAGE_DIRECTORY_ENTRY_IMPORT)
End Property

Public Property Get Resource() As PEDirectoryEntry
    Set Resource = mDataEntries(IMAGE_DIRECTORY_ENTRY_RESOURCE)
End Property

Public Property Get Exception() As PEDirectoryEntry
    Set Exception = mDataEntries(IMAGE_DIRECTORY_ENTRY_EXCEPTION)
End Property

Public Property Get Security() As PEDirectoryEntry
    Set Security = mDataEntries(IMAGE_DIRECTORY_ENTRY_SECURITY)
End Property

Public Property Get BaseReloc() As PEDirectoryEntry
    Set BaseReloc = mDataEntries(IMAGE_DIRECTORY_ENTRY_BASERELOC)
End Property

Public Property Get DDebug() As PEDirectoryEntry
    Set DDebug = mDataEntries(IMAGE_DIRECTORY_ENTRY_DEBUG)
End Property

Public Property Get CopyRight() As PEDirectoryEntry
    Set CopyRight = mDataEntries(IMAGE_DIRECTORY_ENTRY_COPYRIGHT)
End Property

Public Property Get GlobalPtr() As PEDirectoryEntry
    Set GlobalPtr = mDataEntries(IMAGE_DIRECTORY_ENTRY_GLOBALPTR)
End Property

Public Property Get TLS() As PEDirectoryEntry
    Set TLS = mDataEntries(IMAGE_DIRECTORY_ENTRY_TLS)
End Property

Public Property Get LoadConfig() As PEDirectoryEntry
    Set LoadConfig = mDataEntries(IMAGE_DIRECTORY_ENTRY_LOAD_CONFIG)
End Property

Public Property Get BoundImport() As PEDirectoryEntry
    Set BoundImport = mDataEntries(IMAGE_DIRECTORY_ENTRY_BOUND_IMPORT)
End Property

Public Property Get IAT() As PEDirectoryEntry
    Set IAT = mDataEntries(IMAGE_DIRECTORY_ENTRY_IAT)
End Property

Public Function ToStr(ss As String) As String
    Dim i As Long, s As String
    ss = IndentStack.Peek
    s = s & ss & "IMAGE_DATA_DIRECTORY" & vbCrLf
    For i = 0 To IMAGE_NUMBEROF_DIRECTORY_ENTRIES - 1
        ss = IndentStack.Push
            s = s & ss & "IMAGE_DIRECTORY_ENTRY " & CStr(i) & ": " & mDirStr(i) & vbCrLf
            ss = IndentStack.Push
                s = s & ss & "VirtualAddress              : " & CStr(mDirectory(i).VirtualAddress) & vbCrLf
                s = s & ss & "Size                        : " & CStr(mDirectory(i).size) & vbCrLf
            IndentStack.Pop
        IndentStack.Pop
    Next
    's = s & ExportDirectory.ToStr
    's = s & ImportDescriptor.ToStr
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



