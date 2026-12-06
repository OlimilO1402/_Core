VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEDirectoryEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mDataDir As PEDataDirectory
Private mIndex  As Long
Private mData() As Byte

Friend Sub New_(aDataDir As PEDataDirectory, ByVal aIndex As Long)
    Set mDataDir = aDataDir: mIndex = aIndex
End Sub

'Public Function Read(aBW As BinaryWriter) As Boolean
'Dim size As Long
'  size = mDataDir.size(mIndex)
'  If size > 0 Then
'    ReDim mData(0 To size - 1)
'    Get #aFNr, mDataDir.VirtualAddress(mIndex), mData
'  End If
'End Function
'Public Function WWrite(aBW As BinaryWriter) As Boolean
'  Put #aFNr, , mData
'End Function

