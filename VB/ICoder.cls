VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ICoder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Function ToStr() As String:              End Function
Public Sub CodeVBClass(Obj As VBClass):         End Sub
Public Sub CodeVBProp(Obj As VBProp):           End Sub
Public Sub CodeVBFunc(Obj As VBFunc):           End Sub
Public Sub CodeVBSub(Obj As VBSub):             End Sub
Public Sub CodeVBParam(Obj As VBParam):         End Sub
Public Sub CodeVBType(Obj As VBType):           End Sub
Public Sub CodeVBTypeVar(Obj As VBTypeVar):     End Sub
Public Sub CodeVBEnum(Obj As VBEnum):           End Sub
Public Sub CodeVBEnumConst(Obj As VBEnumConst): End Sub

