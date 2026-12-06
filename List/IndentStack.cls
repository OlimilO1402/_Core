VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IndentStack"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mIndStack As Long
Private Const C_Indentation As Long = 2 'hier anpassen ;-)

Public Function Push() As String
    mIndStack = mIndStack + 1
    Push = Space$(mIndStack * C_Indentation)
End Function

Public Function Pop() As String
    mIndStack = mIndStack - 1
    If mIndStack < 0 Then mIndStack = 0
    Pop = Space$(mIndStack * C_Indentation)
End Function

Public Function Peek() As String
    Peek = Space$(mIndStack * C_Indentation)
End Function

Public Sub Clear()
    mIndStack = 0
End Sub

