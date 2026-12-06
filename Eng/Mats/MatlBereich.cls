VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MatBereich"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Enum EBereichAuswahl
    UntererWert = 1
    Mittelwert = 2
    ObererWert = 3
End Enum
Private m_ValBereich_von 'As Nullable(Of Double)
Private m_Value          'As Nullable(Of Double)
Private m_ValBereich_bis 'As Nullable(Of Double)
Private m_BereichAuswahl As EBereichAuswahl

Friend Sub New_(Optional Value, Optional Bereich_von, Optional Bereich_bis, Optional ByVal Auswahl As EBereichAuswahl = EBereichAuswahl.Mittelwert)
    If Not IsMissing(Bereich_von) Then m_ValBereich_von = CDbl(Bereich_von)
    If Not IsMissing(Bereich_bis) Then m_ValBereich_bis = CDbl(Bereich_bis)
    If Not IsMissing(Value) Then m_Value = CDbl(Value)
    m_BereichAuswahl = Auswahl
End Sub

Friend Sub NewB(Optional Bereich_von, Optional Bereich_bis, Optional ByVal Auswahl As EBereichAuswahl = EBereichAuswahl.Mittelwert)
    If Not IsMissing(Bereich_von) Then
        If IsMissing(Bereich_bis) Or ((Not IsMissing(Bereich_bis)) And (Bereich_von = Bereich_bis)) Then
            m_ValBereich_von = CDbl(Bereich_von): m_ValBereich_bis = m_ValBereich_von: m_Value = m_ValBereich_von
        'Else
        '    If Bereich_von = Bereich_bis Then
        '        m_ValBereich_von = CDbl(Bereich_von): m_ValBereich_bis = m_ValBereich_von: m_Value = m_ValBereich_von
        '    End If
        End If
    End If
'    If Not IsMissing(Bereich_von) And IsMissing(Bereich_bis) Then
'        m_ValBereich_von = CDbl(Bereich_von): m_ValBereich_bis = m_ValBereich_von: m_Value = m_ValBereich_von
'    Else
'        If Not IsMissing(Bereich_von) And Not IsMissing(Bereich_bis) And Bereich_von = Bereich_bis Then
'            m_ValBereich_von = CDbl(Bereich_von): m_ValBereich_bis = m_ValBereich_von: m_Value = m_ValBereich_von
'        End If
'    End If
'    If Not IsMissing(Bereich_von) Then m_ValBereich_von = CDbl(Bereich_von)
'    If Not IsMissing(Bereich_bis) Then m_ValBereich_bis = CDbl(Bereich_bis)
'    If Not IsMissing(Value) Then m_Value = CDbl(Value)
    m_BereichAuswahl = Auswahl
End Sub

Public Sub NewC(other As MatBereich)
    With other
        m_ValBereich_von = .BereichVon
        If Not .ValueIsEmpty Then m_Value = .Value
        m_ValBereich_bis = .BereichBis
        m_BereichAuswahl = .BereichAuswahl
    End With
End Sub

Public Function Clone() As MatBereich
    Set Clone = New MatBereich: Clone.NewC Me
End Function

Public Property Get Value() As Double
    If Not IsEmpty(m_Value) Then Value = m_Value: Exit Function
    Dim ba As EBereichAuswahl
    If IsEmpty(m_BereichAuswahl) Then ba = Mittelwert Else ba = m_BereichAuswahl
    Select Case ba
    Case EBereichAuswahl.UntererWert: Value = m_ValBereich_von
    Case EBereichAuswahl.Mittelwert:  Value = (m_ValBereich_von + m_ValBereich_bis) / 2
    Case EBereichAuswahl.ObererWert:  Value = m_ValBereich_bis
    End Select
End Property
Public Property Let Value(V As Double)
    m_Value = V
End Property
Public Property Get ValueIsEmpty() As Boolean
    ValueIsEmpty = IsEmpty(m_Value)
    'ValueIsEmpty = IsNull(m_Value)
End Property

Public Property Get BereichVon() As Double
    BereichVon = m_ValBereich_von
End Property
Public Property Get BereichVonIsEmpty() As Boolean
    BereichVonIsEmpty = IsEmpty(m_ValBereich_von)
End Property
Public Property Get BereichBis() As Double
    BereichBis = m_ValBereich_bis
End Property
Public Property Get BereichBisIsEmpty() As Boolean
    BereichBisIsEmpty = IsEmpty(m_ValBereich_bis)
End Property

Public Property Get BereichAuswahl() As EBereichAuswahl
    BereichAuswahl = m_BereichAuswahl
End Property
