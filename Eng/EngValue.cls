VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EngValue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_Value As Double
Private m_Unit  As EEinheit 'MEinheit.EEinheit

Friend Sub New_(Value, u As EEinheit)
    m_Unit = u
    Dim vt As VbVarType: vt = VarType(Value)
    Select Case vt
    Case VbVarType.vbString: Me.Parse CStr(Value)
    Case Else: m_Value = CDbl(Value)
    End Select
End Sub

Friend Sub NewC(other As EngValue)
    With other: m_Value = .Value: m_Unit = .Unit: End With
End Sub

Public Function Clone() As EngValue
    Set Clone = New EngValue: Clone.NewC Me
End Function

Public Sub SetParams(Optional Value, Optional Unit)
    If Not IsMissing(Value) Then m_Value = Value
    If Not IsMissing(Unit) Then m_Unit = Unit
End Sub

Public Sub Parse(ByVal s As String)
    s = Trim(s)
    Dim i As Long, pos  As Long: pos = InStr(s, " ")
    If pos <= 0 Then
        Dim c As String
        For i = 1 To Len(s)
            c = Mid(s, i, 1)
            Select Case AscW(c)
            Case 44, 46, 48 To 57: '",", ".", "0-9" Zahlen weiter
            Case Else: pos = i: Exit For
            End Select
        Next
    End If
    If pos > 0 Then
        Dim sVal As String: sVal = Left(s, pos - 1)
        Dim sUni As String: sUni = Mid(s, pos) 'If pos > 0 Then sa = Split(s, " ")
        m_Value = CDbl(sVal) 'CDbl(sa(0))
        m_Unit = MEinheit.EEinheit_Parse(sUni) '(sa(1))
    Else
        m_Value = CDbl(s)
    End If
End Sub

Public Property Get Value(): Value = m_Value: End Property
Public Property Get Unit() As EEinheit: Unit = m_Unit: End Property

Public Function Convert(ByVal ToUnit As EEinheit) As EngValue
    Dim vv As Double: vv = MEinheit.Convert(m_Value, m_Unit, ToUnit)
    Set Convert = MNew.EngValue(vv, ToUnit)
End Function

Public Function ToStr(Optional nDigits, Optional ByVal ToUnit As EEinheit) As String
    Dim Value As Double: Value = m_Value
    Dim fmt As String: fmt = "#"
    If Not IsMissing(nDigits) Then If nDigits > 0 Then fmt = fmt & "." & String("0", nDigits)
    If ToUnit <> EEinheit.ee_None And ToUnit <> m_Unit Then
        Value = MEinheit.Convert(Value, m_Unit, ToUnit)
    End If
    Dim s As String: s = Format(Value, fmt) '& " " & MEinheit.EEinheit_ToStr(m_Unit)
    ToStr = Value 's
End Function

Public Sub ToCtrl(CtrlValue, CtrlUnit)
    Dim s As String
    s = Me.ToStr
    If Ctrl_HasCaption(CtrlValue) Then CtrlValue.Caption = s Else CtrlValue.Text = s
    s = MEinheit.EEinheit_ToStr(m_Unit)
    If TypeOf CtrlUnit Is ComboBox Then
        MNew.CtrlItemData_ListIndex(CtrlUnit) = m_Unit
    Else
        If MNew.Ctrl_HasCaption(CtrlUnit) Then
            CtrlUnit.Caption = s
        Else
            CtrlUnit.Text = s
        End If
    End If
End Sub

Private Function ComboBox_GetListIndex(ByVal CBLB As ComboBox, ByVal Value As Long) As Long
    Dim i As Long
    For i = 0 To CBLB.ListCount - 1
        If CBLB.ItemData(i) = Value Then
            ComboBox_GetListIndex = i
            Exit Function
        End If
    Next
End Function
