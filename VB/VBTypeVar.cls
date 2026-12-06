VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBTypeVar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Class VBTypeVar
Implements ICode
Private m_Name As String
Private m_DataType    As VbVarType ' if DataType = vbLong or VbInteger and typename <>"" then Enum-type
Private m_TypeName    As String    ' falls DataType = VBEnum | VBClass

Friend Sub New_(Name As String, DataType As VbVarType, TypeName As String)
    m_Name = Name: m_DataType = DataType: m_TypeName = TypeName
End Sub

'Copy To MNew.bas
Public Function VBTypeVar(ByVal Name As String, ByVal DataType As VbVarType, Optional ByVal TypeName As String = "") As VBTypeVar
    Set VBTypeVar = New VBTypeVar: VBTypeVar.New_ Name, DataType, TypeName
End Function

Public Sub NewC(Other As VBTypeVar)
    With Other
        m_Name = .Name
        m_DataType = .DataType
        m_TypeName = .TypeName
    End With
End Sub

Public Function Clone() As VBTypeVar
    Set Clone = New VBTypeVar: Clone.NewC Me
End Function

Public Property Get Name() As String:            Name = m_Name:     End Property
Public Property Get DataType() As VbVarType: DataType = m_DataType: End Property
Public Property Get TypeName() As String:    TypeName = m_TypeName: End Property

' v ' ############################## ' v '    Implements ICode    ' v ' ############################## ' v '
Private Sub ICode_ToCode(Coder As ICoder)
    Coder.CodeVBTypeVar Me
End Sub

