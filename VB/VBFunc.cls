VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBFunc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Class VBFunc
Implements ICode
Private m_AcsModifier As EAcsModifier
Private m_Name        As String
Private m_Params      As CCollection
Private m_ReturnType  As VbVarType
Private m_TypeName    As String    ' falls DataType = VBEnum | VBType | VBClass

Friend Sub New_(Modifier As EAcsModifier, Name As String, ReturnType As VbVarType, TypeName As String)
    m_AcsModifier = Modifier:    m_Name = Name:    m_ReturnType = ReturnType:    m_TypeName = TypeName
End Sub
'Copy to MNew.bas
'Public Function VBFunc(ByVal Modifier As EAcsModifier, ByVal Name As String, ByVal ReturnType As VbVarType, ByVal TypeName As String) As VBFunc
'    Set VBFunc = New VBFunc: VBFunc.New_ Modifier, Name, ReturnType, TypeName
'End Function
Public Sub NewC(Other As VBFunc)
    With Other
        m_AcsModifier = .AcsModifier
        m_Name = .Name
        m_Params = .Params.Clone
        m_ReturnType = .ReturnType
        m_TypeName = .TypeName    ' falls DataType = VBEnum | VBType | VBClass
    End With
End Sub

Public Function Clone() As VBFunc:    Set Clone = New VBFunc: Clone.NewC Me: End Function
Public Property Get AcsModifier() As EAcsModifier: AcsModifier = m_AcsModifier: End Property
Public Property Get Name() As String:                     Name = m_Name:        End Property
Public Property Get Params() As CCollection:        Set Params = m_Params:      End Property
Public Property Get ReturnType() As VbVarType:      ReturnType = m_ReturnType:  End Property
Public Property Get TypeName() As VbVarType:          TypeName = m_TypeName:    End Property

' v ' ############################## ' v '    Implements ICode    ' v ' ############################## ' v '
Private Sub ICode_ToCode(Coder As ICoder)
    Coder.CodeVBFunc Me
End Sub

