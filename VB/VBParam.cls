VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBParam"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Class VBParam
Implements ICode
Private m_ArgModifier As EArgModifier
Private m_Name        As String
Private m_ReturnType  As VbVarType
Private m_TypeName    As String    ' falls DataType = VBEnum | VBType | VBClass

Friend Sub New_(Modifier As EArgModifier, Name As String, ReturnType As VbVarType, TypeName As String)
    m_ArgModifier = Modifier:    m_Name = Name:    m_ReturnType = ReturnType:    m_TypeName = TypeName
End Sub

'Copy to MNew.bas:
'Public Function VBParam(ByVal Modifier As EArgModifier, ByVal Name As String, ByVal ReturnType As VbVarType, ByVal TypeName As String) As VBParam
'    Set VBParam = New VBParam: VBParam.New_ Modifier, Name, ReturnType, TypeName
'End Function
Public Function NewC(Other As VBParam)
    With Other
        m_ArgModifier = .ArgModifier
        m_Name = .Name
        m_ReturnType = .ReturnType
        m_TypeName = .TypeName
    End With
End Function

Public Function Clone() As VBParam:    Set Clone = New VBParam: Clone.NewC Me:  End Function
Public Property Get ArgModifier() As EArgModifier: ArgModifier = m_ArgModifier: End Property
Public Property Get Name() As String:                     Name = m_Name:        End Property
Public Property Get ReturnType() As VbVarType:      ReturnType = m_ReturnType:  End Property
Public Property Get TypeName() As String:             TypeName = m_TypeName:    End Property
Public Property Get IsByVal() As Boolean:              IsByVal = m_ArgModifier And EArgModifier.am_ByVal:      End Property
Public Property Get IsOptional() As Boolean:        IsOptional = m_ArgModifier And EArgModifier.am_Optional:   End Property
Public Property Get IsParamArray() As Boolean:    IsParamArray = m_ArgModifier And EArgModifier.am_ParamArray: End Property

' v ' ############################## ' v '    Implements ICode    ' v ' ############################## ' v '
Private Sub ICode_ToCode(Coder As ICoder)
    Coder.CodeVBParam Me
End Sub

