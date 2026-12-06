VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBEnum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Class VBEnum
Implements ICode
Private m_AcsModifier As EAcsModifier
Private m_Name        As String
Private m_IsBitRow    As Boolean
Private m_Constants   As CCollection 'Of VBEnumConst

Friend Sub New_(Modifier As EAcsModifier, Name As String, IsBitRow As Boolean)
    m_AcsModifier = Modifier: m_Name = Name: m_IsBitRow = IsBitRow
End Sub

'Copy to MNew.bas
'Public Function VBEnum(ByVal Modifier As EAcsModifier, ByVal Name As String, ByVal IsBitRow As Boolean) As VBEnum
'    Set VBEnum = New VBEnum: VBEnum.New_ Modifier, Name, IsBitRow
'End Function

Public Sub NewC(Other As VBEnum)
    With Other
        m_AcsModifier = .AcsModifier
        m_Name = .Name
        m_IsBitRow = .IsBitRow
        Set m_Constants = .Constants.Clone
    End With
End Sub

Public Function Clone() As VBEnum:    Set Clone = New VBEnum: Clone.NewC Me:    End Function
Public Property Get AcsModifier() As EAcsModifier: AcsModifier = m_AcsModifier: End Property
Public Property Get Name() As String:                     Name = m_Name:        End Property
Public Property Get IsBitRow() As Boolean:            IsBitRow = m_IsBitRow:    End Property
Public Property Get Constants() As CCollection:  Set Constants = m_Constants:   End Property

' v ' ############################## ' v '    Implements ICode    ' v ' ############################## ' v '
Private Sub ICode_ToCode(Coder As ICoder)
    Coder.CodeVBEnum Me
End Sub

