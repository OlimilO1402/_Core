VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEImportDescriptorList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ISerializable

Private mCol As Collection

'Public Function Read(aBW As BinaryWriter) As Boolean
'    '
'End Function
'Public Function WWrite(aBW As BinaryWriter) As Boolean
'    '
'End Function

Private Function ISerializable_Deserialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
    '
End Function

Private Function ISerializable_Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
    '
End Function
