VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Class VBType
Implements ICode
Private m_AcsModifier As EAcsModifier
Private m_Name        As String
Private m_HasCtor     As Boolean
Private m_HasToStr    As Boolean
Private m_Variables   As CCollection 'Of VBTypeVar

Private Sub Class_Initialize()
    Set m_Variables = MNew.CCollection(True, , "Variables")
End Sub

Friend Sub New_(Modifier As EAcsModifier, Name As String, HasCtor As Boolean, HasToStr As Boolean)
    m_AcsModifier = Modifier: m_Name = Name: m_HasCtor = HasCtor: m_HasToStr = HasToStr
End Sub
'Copy to MNew.bas:
Public Function VBType(ByVal Modifier As EAcsModifier, ByVal Name As String, ByVal HasCtor As Boolean, ByVal HasToStr As Boolean) As VBType
    Set VBType = New VBType: VBType.New_ Modifier, Name, HasCtor, HasToStr
End Function

Public Sub NewC(other As VBType)
    With other
        m_AcsModifier = .AcsModifier
        m_Name = .Name
        m_HasCtor = .HasCtor
        m_HasToStr = .HasToStr
        Set m_Variables = .Variables.Clone
        'should we also clone every udType-Variable?
        'maybe . . .
        
    End With
End Sub

Public Property Get AcsModifier() As EAcsModifier: AcsModifier = m_AcsModifier: End Property
Public Property Get Name() As String:                     Name = m_Name:        End Property
Public Property Get HasCtor() As Boolean:              HasCtor = m_HasCtor:     End Property
Public Property Get HasToStr() As Boolean:            HasToStr = m_HasToStr:    End Property
Public Property Get Variables() As CCollection:  Set Variables = m_Variables:   End Property

' v ' ############################## ' v '    Implements ICode    ' v ' ############################## ' v '
Private Sub ICode_ToCode(Coder As ICoder)
    Coder.CodeVBType Me
End Sub

