VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBSub"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Class VBSub
Implements ICode
Private m_AcsModifier As EAcsModifier
Private m_Name        As String
Private m_Params      As CCollection

Friend Sub New_(Modifier As EAcsModifier, Name As String, Parameters As CCollection)
    m_AcsModifier = Modifier: m_Name = Name: Set m_Params = Parameters
End Sub

'Copy to MNew.bas
'Public Function VBSub(ByVal Modifier As EAcsModifier, ByVal Name As String, Parameters as CCollection) As VBSub
'    Set VBFunc = New VBFunc: VBFunc.New_ Modifier, Name, Parameters
'End Function

Public Sub NewC(Other As VBSub)
    With Other
        m_AcsModifier = .AcsModifier
        m_Name = .Name
        m_Params = .Params.Clone
    End With
End Sub

Public Function Clone() As VBSub:    Set Clone = New VBSub: Clone.NewC Me:      End Function
Public Property Get AcsModifier() As EAcsModifier: AcsModifier = m_AcsModifier: End Property
Public Property Get Name() As String:                     Name = m_Name:        End Property
Public Property Get Params() As CCollection:        Set Params = m_Params:      End Property

' v ' ############################## ' v '    Implements ICode    ' v ' ############################## ' v '
Private Sub ICode_ToCode(Coder As ICoder)
    Coder.CodeVBSub Me
End Sub

