VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CoderVB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICoder
Private m_Str As String
Private m_HasClassHeader As Boolean

Friend Sub New_(WriteClsHeader As Boolean)
    m_HasClassHeader = WriteClsHeader
End Sub

Public Function ToStr() As String
    ToStr = m_Str
End Function

Public Sub CodeVBClass(Obj As VBClass)
    Dim s As String
    With Obj
        s = s & MVBCodes.EAcsModifier_ToStr(.AcsModifier) & " Class " & .Name & vbCrLf
        If Obj.HasCtorPair Then
            's = s &
        End If
        Dim i As Long
    End With
    s = s & "End Class" & vbCrLf
    m_Str = m_Str & s
End Sub

Public Sub CodeVBProp(Obj As VBProp)
    Dim s As String
    Dim lgs As String: lgs = "Get "
    With Obj
        s = s & MVBCodes.EAcsModifier_ToStr(.AcsModifier) & " Property " & lgs & .Name & "(" & IIf(.IsIndexed, "ByVal Index As Long", "") & ") As " & .DataType_ToStr & IIf(.IsCondensed, ": ", vbCrLf)
        s = s & "    " & .Name & " = " & .PrivVarName & IIf(.IsCondensed, ": ", vbCrLf)
        s = s & "End Property" & vbCrLf
        If Not .IsReadOnly Then
            lgs = IIf(.IsObjType, "Set", "Let")
            s = s & MVBCodes.EAcsModifier_ToStr(.AcsModifier) & " Property " & lgs & .Name & "(" & IIf(.IsIndexed, "ByVal Index As Long", "") & "ByVal Value As " & ") As " & .DataType_ToStr & IIf(.IsCondensed, ": ", vbCrLf)
            s = s & "    " & .Name & " = " & .PrivVarName & IIf(.IsCondensed, ": ", vbCrLf)
            s = s & "End Property" & vbCrLf
        End If
    End With
    m_Str = m_Str & s
End Sub

Public Sub CodeVBFunc(Obj As VBFunc)
    Dim s As String
    With Obj
        
    End With
    m_Str = m_Str & s
End Sub

Public Sub CodeVBSub(Obj As VBSub)
    Dim s As String
    With Obj
        
    End With
    m_Str = m_Str & s
End Sub

Public Sub CodeVBParam(Obj As VBParam)
    Dim s As String
    With Obj
        
    End With
    m_Str = m_Str & s
End Sub
Public Sub CodeVBType(Obj As VBType)
    Dim s As String
    With Obj
        s = s & MVBCodes.EAcsModifier_ToStr(.AcsModifier) & " Type " & .Name & vbCrLf
        Dim c As New CoderVB
        Dim V, tv As ICode 'VBTypeVar
        For Each V In .Variables
            Set tv = V: tv.ToCode c
        Next
        s = s & c.ToStr
        s = s & "End Type" & vbCrLf
    End With
    m_Str = m_Str & s
End Sub

Public Sub CodeVBTypeVar(Obj As VBTypeVar)
    Dim s As String
    With Obj
        
    End With
    m_Str = m_Str & s
End Sub

Public Sub CodeVBEnum(Obj As VBEnum)
    Dim s As String
    With Obj
        
    End With
    m_Str = m_Str & s
End Sub

Public Sub CodeVBEnumConst(Obj As VBEnum)
    Dim s As String
    With Obj
        
    End With
    m_Str = m_Str & s
End Sub

' v ' ############################## ' v '    Implements ICoder    ' v ' ############################## ' v '
Private Sub ICoder_CodeVBClass(Obj As VBClass):         Me.CodeVBClass Obj:     End Sub
Private Sub ICoder_CodeVBEnum(Obj As VBEnum):           Me.CodeVBEnum Obj:      End Sub
Private Sub ICoder_CodeVBEnumConst(Obj As VBEnumConst): Me.CodeVBEnumConst Obj: End Sub
Private Sub ICoder_CodeVBFunc(Obj As VBFunc):           Me.CodeVBFunc Obj:      End Sub
Private Sub ICoder_CodeVBParam(Obj As VBParam):         Me.CodeVBParam Obj:     End Sub
Private Sub ICoder_CodeVBProp(Obj As VBProp):           Me.CodeVBProp Obj:      End Sub
Private Sub ICoder_CodeVBSub(Obj As VBSub):             Me.CodeVBSub Obj:       End Sub
Private Sub ICoder_CodeVBType(Obj As VBType):           Me.CodeVBType Obj:      End Sub
Private Sub ICoder_CodeVBTypeVar(Obj As VBTypeVar):     Me.CodeVBTypeVar Obj:   End Sub
Private Function ICoder_ToStr() As String:             ICoder_ToStr = Me.ToStr: End Function
