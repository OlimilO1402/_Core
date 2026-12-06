VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBProj"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_Name    As String
Private m_AllClassNames As CCollection 'Of String 'Names Of Enum, Type, Class, Control
Private m_Forms   As CCollection 'Of VBForm
Private m_Modules As CCollection 'Of VBModule
Private m_Classes As CCollection 'Of VBClass

Private Sub Class_Initialize()
    Set m_AllClassNames = MNew.CCollection(True, , "AllClassNames")
    Set m_Forms = MNew.CCollection(True, , "Forms")
    Set m_Modules = MNew.CCollection(True, , "Modules")
    Set m_Classes = MNew.CCollection(True, , "Classes")
End Sub

Friend Sub New_(Name As String)
    m_Name = Name
End Sub

Public Property Get Name() As String:                   Name = m_Name:    End Property
Public Property Get Forms() As CCollection:        Set Forms = m_Forms:   End Property
Public Property Get Modules() As CCollection:    Set Modules = m_Modules: End Property
Public Property Get Classes() As CCollection:    Set Classes = m_Classes: End Property

Public Sub Classes_Add(ByVal Obj As VBClass)
    m_Classes.Add Obj
    m_AllClassNames.Add Obj.Name
End Sub

Public Property Get AllClassNames() As CCollection
    Set AllClassNames = m_AllClassNames
End Property
