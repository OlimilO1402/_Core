VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ISerializable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function Deserialize(aBR As BinaryReader, Optional ByVal aOffSet As Long) As Boolean
    'read from file
End Function
Public Function Serialize(aBW As BinaryWriter, Optional ByVal aOffSet As Long) As Boolean
    'write to file
End Function
