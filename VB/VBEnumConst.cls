VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBEnumConst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Class VBEnumConst
Implements ICode
Private m_Name  As String
Private m_Value As Variant 'is optional
Private m_IsHex As Boolean

Friend Sub New_(Name As String, Value As Variant, IsHex As Boolean)
    m_Name = Name:    m_Value = Value:  m_IsHex = IsHex
End Sub

'Copy to MNew.bas
'Public Function VBEnumConst(ByVal Name As String, ByVal Value As Variant, ByVal IsHex As Boolean) As VBEnumConst
'    Set VBEnumConst = New VBEnumConst: VBEnumConst.New_ Name, Value, IsHex
'End Function
Public Sub NewC(Other As VBEnumConst)
    With Other
        m_Name = .Name
        m_Value = .Value
        m_IsHex = .IsHex
    End With
End Sub

Public Function Clone() As VBEnumConst: Set Clone = New VBEnumConst: Clone.NewC Me: End Function
Public Property Get Name() As String:        Name = m_Name:                         End Property
Public Property Get Value() As Variant:     Value = m_Value:                        End Property
Public Property Get IsHex() As Boolean:     IsHex = m_IsHex:                        End Property

' v ' ############################## ' v '    Implements ICode    ' v ' ############################## ' v '
Private Sub ICode_ToCode(Coder As ICoder)
    Coder.CodeVBEnumConst Me
End Sub

