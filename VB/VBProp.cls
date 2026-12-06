VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBProp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Class VBProp
Implements ICode
Private m_AcsModifier As EAcsModifier
Private m_Name        As String
Private m_DataType    As VbVarType '
Private m_TypeName    As String    ' falls UD-Type, Enum oder Class
Private m_IsReadOnly  As Boolean   'Only Property Get, not Let/Set
Private m_IsIndexed   As Boolean   'Public Property Get Item(Byval Index As Long) As Long                ' Value = Obj.Item(123)
                                  'Public Property Let Item(Byval Index As Long, Byval Value As Long)   ' Obj.Item(123) = Value
Private m_IsCondensed As Boolean

Friend Sub New_(Modifier As EAcsModifier, Name As String, DataType As VbVarType, TypeName As String, IsReadOnly As Boolean, IsIndexed As Boolean, IsCondensed As Boolean)
    m_AcsModifier = Modifier: m_Name = Name: m_DataType = DataType: m_TypeName = TypeName: m_IsReadOnly = IsReadOnly: m_IsIndexed = IsIndexed: m_IsCondensed = IsCondensed
End Sub

'Copy To MNew:
'Public Function VBProp(ByVal Modifier As EAcsModifier, ByVal Name As String, ByVal DataType As VbVarType, ByVal TypeName As String, Optional ByVal IsReadOnly As Boolean = True, Optional IsIndexed As Boolean = False, Optional IsCondensed As Boolean = False) As VBProp
'    Set VBProp = New VBProp: VBProp.New_ Modifier, Name, DataType, TypeName, IsReadOnly, IsIndexed
'End Function

Public Property Get AcsModifier() As EAcsModifier: AcsModifier = m_AcsModifier: End Property
Public Property Get Name() As String:                     Name = m_Name:        End Property
Public Property Get PrivVarName() As String:       PrivVarName = "m_" & m_Name: End Property
Public Property Get DataType() As VbVarType:          DataType = m_DataType:    End Property
Public Property Get IsObjType() As Boolean:          IsObjType = m_DataType = VbVarType.vbObject: End Property
Public Property Get TypeName() As String:             TypeName = m_TypeName:    End Property
Public Property Get IsReadOnly() As Boolean:        IsReadOnly = m_IsReadOnly:  End Property
Public Property Get IsIndexed() As Boolean:          IsIndexed = m_IsIndexed:   End Property
Public Property Get IsCondensed() As Boolean:      IsCondensed = m_IsCondensed: End Property
Public Function DataType_ToStr() As String:     DataType_ToStr = IIf(Me.IsObjType, m_TypeName, MVBCodes.VBVarType_ToStr(m_DataType)): End Function


' v ' ############################## ' v '    Implements ICode    ' v ' ############################## ' v '
Private Sub ICode_ToCode(Coder As ICoder)
    Coder.CodeVBProp Me
End Sub

