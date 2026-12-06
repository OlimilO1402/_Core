VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BinaryFormatter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'hier die Klasse BinaryFormatter
Private mBinaryReader As BinaryReader

Public Function Deserialize(ByVal serializationStream As FileStream) As Object
    '
End Function
Public Sub Serialize(ByVal serializationStream As FileStream, ByVal graph As ISerializable)
    '
End Sub

Public Property Get Reader() As BinaryReader
    Set Reader = mBinaryReader
End Property

'laut ActiveVB VB.net !Tipp0025
Private Sub Save()
'    Dim FS As FileStream: Set FS = MNew.FileStream(mStrFileName, Filemode.OpenOrCreate)
'    Dim bf As New BinaryFormatter
'    Call bf.Serialize(FS, Header)
End Sub

Private Sub Restore()
'Try: On Error GoTo Catch
'    Dim FS As FileStream: Set FS = MNew.FileStream(mStrFileName, Filemode.Open)
'    Dim bf As New BinaryFormatter
'    Set Header = CType(bf.Deserialize(FS), PEHeaders)
'    Exit Sub
'Catch:
'    Set Header = New PEHeaders
End Sub

