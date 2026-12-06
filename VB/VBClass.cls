VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Class VBClass
Implements ICode
Private m_AcsModifier As EAcsModifier
Private m_Name        As String
Private m_HasCtorPair As Boolean
Private m_HasClone    As Boolean
Private m_HasSetParam As Boolean
Private m_HasToStr    As Boolean
Private m_HasKey      As Boolean
Private m_HasPtr      As Boolean
Private m_HasIsEqual  As Boolean
Private m_HasCompare  As Boolean '
Private m_HasIsSame   As Boolean ' Checks identity this.Ptr = other.Ptr

Private m_BaseClass   As VBClass
Private m_Interfaces  As CCollection 'Of VBClass = VBInterface | VBString
Private m_AllMethods  As CCollection 'Of VBMeth = VBProp | VBFunc | VBSub
Private m_Properties  As CCollection 'Of VBProp
Private m_Subroutines As CCollection 'Of VBSub
Private m_Functions   As CCollection 'Of VBFunc

Private Sub Class_Initialize()
    Set m_Interfaces = MNew.CCollection(True, , "Interfaces")
    Set m_AllMethods = MNew.CCollection(True, , "AllMethods")
    Set m_Properties = MNew.CCollection(True, , "Properties")
    Set m_Subroutines = MNew.CCollection(True, , "Subroutines")
    Set m_Functions = MNew.CCollection(True, , "Functions")
End Sub
                                                          '1                      '2                   '3                      '4                   '5                 '6                 '7                     '8                     '9
Friend Sub New_(Modifier As EAcsModifier, Name As String, HasCtorPair As Boolean, HasClone As Boolean, HasSetParam As Boolean, HasToStr As Boolean, HasKey As Boolean, HasPtr As Boolean, HasIsEqual As Boolean, HasCompare As Boolean, HasIsSame As Boolean, BaseClass As VBClass, Interfaces As CCollection)
    m_AcsModifier = Modifier: m_Name = Name: m_HasCtorPair = HasCtorPair: m_HasClone = HasClone: m_HasSetParam = HasSetParam: m_HasToStr = HasToStr: m_HasKey = HasKey: m_HasPtr = HasPtr: m_HasIsEqual = HasIsEqual: m_HasCompare = HasCompare: m_HasIsSame = HasIsSame
    If Not BaseClass Is Nothing Then Set m_BaseClass = BaseClass
    If Not Interfaces Is Nothing Then Set m_Interfaces = Interfaces.Clone
    'now create all methods, props, funcs, subs?
    'nope! cause we don't have any VBProp until now
    'so just before ToCode create CtorPair(New_, m_Name), Clones(NewC, Clone), ToStr
End Sub
'Copy To MNew
'Public Function VBClass(ByVal Modifier As EAcsModifier, ByVal Name As String, Optional ByVal HasCtorPair As Boolean = True, Optional ByVal HasClone As Boolean = True, Optional ByVal HasSetParam As Boolean = True, Optional ByVal HasToStr As Boolean = True) As VBClass
'    Set VBClass = New VBClass: VBClass.New_ Modifier, Name, HasCtorPair, HasClone, HasSetParam, HasToStr
'End Function

Public Sub NewC(Other As VBClass)
    With Other
        m_AcsModifier = .AcsModifier
        m_Name = .Name
        m_HasCtorPair = .HasCtorPair
        m_HasClone = .HasClone
        m_HasSetParam = .HasSetParam
        m_HasToStr = .HasToStr
        m_HasKey = .HasKey
        m_HasPtr = .HasPtr
        m_HasIsEqual = .HasCompare
        m_HasCompare = .HasIsEqual
        m_HasIsSame = .HasIsSame
        If Not .BaseClass Is Nothing Then Set m_BaseClass = .BaseClass.Clone
        If Not .Interfaces Is Nothing Then Set m_Interfaces = .Interfaces.Clone
        If Not .AllMethods Is Nothing Then Set m_AllMethods = .AllMethods.Clone
        If Not .Properties Is Nothing Then Set m_Properties = .Properties.Clone
        If Not .Subroutines Is Nothing Then Set m_Subroutines = .Subroutines.Clone
        If Not .Functions Is Nothing Then Set m_Functions = .Functions.Clone
    End With
End Sub

Public Function Clone() As VBClass
    Set Clone = New VBClass: Clone.NewC Me
End Function

Public Function ToStr() As String
    ToStr = m_Name
End Function

Public Property Get AcsModifier() As EAcsModifier: AcsModifier = m_AcsModifier: End Property
Public Property Get Name() As String:                    Name = m_Name:         End Property
Public Property Get HasCtorPair() As Boolean:     HasCtorPair = m_HasCtorPair:  End Property
Public Property Get HasClone() As Boolean:           HasClone = m_HasClone:     End Property
Public Property Get HasSetParam() As Boolean:     HasSetParam = m_HasSetParam:  End Property
Public Property Get HasToStr() As Boolean:           HasToStr = m_HasToStr:     End Property
Public Property Get HasKey() As Boolean:               HasKey = m_HasKey:       End Property
Public Property Get HasPtr() As Boolean:               HasPtr = m_HasPtr:       End Property
Public Property Get HasIsEqual() As Boolean:       HasIsEqual = m_HasIsEqual:   End Property
Public Property Get HasCompare() As Boolean:       HasCompare = m_HasCompare:   End Property
Public Property Get HasIsSame() As Boolean:         HasIsSame = m_HasIsSame:    End Property
Public Property Get BaseClass() As VBClass:     Set BaseClass = m_BaseClass:    End Property
Public Function key() As String:                          key = m_Name:         End Function
Public Function Ptr():                                    Ptr = ObjPtr(Me):     End Function
Public Function IsSame(Other As VBClass) As Boolean:   IsSame = Me.Ptr = Other.Ptr: End Function
Public Function IsEqual(Other As VBClass) As Boolean
    With Other
        If Not m_AcsModifier = .AcsModifier Then Exit Function
        If Not m_Name = .Name Then Exit Function
        If Not m_HasCtorPair = .HasCtorPair Then Exit Function
        If Not m_HasClone = .HasClone Then Exit Function
        If Not m_HasSetParam = .HasSetParam Then Exit Function
        If Not m_HasToStr = .HasToStr Then Exit Function
        If Not m_HasKey = .HasKey Then Exit Function
        If Not m_HasPtr = .HasPtr Then Exit Function
        If Not m_HasIsEqual = .HasIsEqual Then Exit Function
        If Not m_HasCompare = .HasCompare Then Exit Function
        If Not m_HasIsSame = .HasIsSame Then Exit Function
        If Not m_BaseClass.IsEqual(.BaseClass) Then Exit Function
        
    End With
    IsEqual = True
End Function

Public Property Get Interfaces() As CCollection  ' Of VBClass = VBInterface | VBString
    Set Interfaces = m_Interfaces
End Property
Public Property Get AllMethods() As CCollection  ' Of VBMeth = VBProp | VBFunc | VBSub
    Set AllMethods = m_AllMethods
End Property
Public Property Get Properties() As CCollection  ' Of VBProp
    Set Properties = m_Properties
End Property
Public Property Get Subroutines() As CCollection ' Of VBSub
    Set Subroutines = m_Subroutines
End Property
Public Property Get Functions() As CCollection   ' Of VBFunc
    Set Functions = m_Functions
End Property

Public Function Interface_Add(Obj As VBClass) As VBClass
    Set Interface_Add = m_Interfaces.Add(Obj)
End Function
Public Property Get Interface(ByVal Index0Based As Long) As VBClass
    If (Index0Based < 0) Or (m_Interfaces.Count <= Index0Based) Then Exit Property
    Set Interface = m_Interfaces.Item(Index0Based + 1)
End Property

Public Property Get Method(ByVal Index0Based As Long) As ICode 'VBMeth
    If (Index0Based < 0) Or (m_AllMethods.Count <= Index0Based) Then Exit Property
    Set Method = m_AllMethods.Item(Index0Based + 1)
End Property

Public Function Property_Add(Obj As VBProp) As VBProp
    Set Property_Add = m_Properties.Add(Obj)
    m_AllMethods.Add Obj
End Function
Public Property Get Property(ByVal Index0Based As Long) As VBProp
    If (Index0Based < 0) Or (m_Properties.Count <= Index0Based) Then Exit Property
    Set Property = m_Properties.Item(Index0Based + 1)
End Property

Public Function Subroutine_Add(Obj As VBProp) As VBSub
    Set Subroutine_Add = m_Subroutines.Add(Obj)
    m_AllMethods.Add Obj
End Function

Public Property Get Subroutine(ByVal Index0Based As Long) As VBSub
    If (Index0Based < 0) Or (m_Subroutines.Count <= Index0Based) Then Exit Property
    Set Subroutine = m_Subroutines.Item(Index0Based + 1)
End Property
Public Property Get FFunction(ByVal Index0Based As Long) As VBFunc
    If (Index0Based < 0) Or (m_Functions.Count <= Index0Based) Then Exit Property
    Set FFunction = m_Functions.Item(Index0Based + 1)
End Property

Private Sub CreateFuncs()
    If m_HasCtorPair Then
        If Not m_AllMethods.Contains("New_") Then
            
        End If
        If Not m_AllMethods.Contains(m_Name) Then
            
        End If
    End If
End Sub

' v ' ############################## ' v '    Implements ICode    ' v ' ############################## ' v '
Private Sub ICode_ToCode(Coder As ICoder)
    Coder.CodeVBClass Me
End Sub
