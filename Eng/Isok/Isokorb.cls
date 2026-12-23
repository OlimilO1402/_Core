VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Isokorb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'Klasse stellt einen lieferbaren Isokorb dar so wie in Hersteller-Datenbank gelistet
'Werte hier sind nur Indices wie z.B: -M5-V2 oder -M7-VV1
'Widerstandswerte enthält das Objekt IsokorbResData
Private m_IsokorbData   As IsokorbResData
Private m_Manufacturer  As String
Private m_IsokorbTyp    As Integer
Private m_FireREI       As Integer ' =0 -> kein REI, ansonsten 120
Private m_CV_mm         As Integer ' 35 oder 50
Private m_Height_mm     As Integer ' in Millimeter wird auf nächste 10er abgerundet begrenzte Höhen pro Typ -> Nein, hier nur Datenbank, d.h. wählbare/lieferbare Isokorbe
Private m_Length_mm     As Integer
Private m_TragsMoment   As Integer ' M1 - M13
Private m_TragsQuPos    As Integer ' V1 - V11
Private m_TragsQuPosNeg As Integer ' VV1 - VV11

Friend Sub New_(aIsokorbData As IsokorbResData, ByVal aManufacturer As String, ByVal aIsokorbType As Integer, ByVal aCV_mm As Integer, ByVal aHeight_mm As Integer, ByVal aLength_mm As Integer, ByVal TragsMomentM As Integer, ByVal TragsQuPosV As Integer, Optional ByVal TragQuPosNegVV As Integer = 0, Optional ByVal FireREI As Integer = 0)
    Set m_IsokorbData = aIsokorbData
    m_Manufacturer = aManufacturer: m_IsokorbTyp = aIsokorbType: m_CV_mm = aCV_mm: m_Height_mm = aHeight_mm: m_Length_mm = aLength_mm
    m_TragsMoment = TragsMomentM:   m_TragsQuPos = TragsQuPosV:  m_TragsQuPosNeg = TragQuPosNegVV
    m_FireREI = FireREI
End Sub

Public Property Get Manufacturer() As String
    Manufacturer = m_Manufacturer
End Property

Public Property Get IsokorbTyp() As Integer
    IsokorbTyp = m_IsokorbTyp
End Property

Public Property Get CV() As Integer
    CV = m_CV_mm
End Property

Public Property Get Height() As Integer
    Height = m_Height_mm
End Property

Public Property Get Length() As Integer
    Length = m_Length_mm
End Property

Public Property Get Width() As Integer
    Width = IIf(Me.IsXT, 120, 80)
End Property

Public Property Get IsXT() As Boolean
    Select Case m_IsokorbTyp
    Case EIsokorbTypSchoeck.XT_Typ_K To EIsokorbTypSchoeck.XT_Typ_SQ: IsXT = True
    End Select
End Property

Public Property Get TragsMoment() As Integer
    TragsMoment = m_TragsMoment
End Property

Public Property Get TragsQuPos() As Integer
    TragsQuPos = m_TragsQuPos
End Property

Public Property Get TragsQuPosNeg() As Integer
    TragsQuPosNeg = m_TragsQuPosNeg
End Property

Public Property Get Fireresistant() As Boolean
    Fireresistant = m_FireREI <> 0
End Property
Public Property Let Fireresistant(ByVal Value As Boolean)
    m_FireREI = IIf(Value, 120, 0)
End Property

Private Function TragsQu_ToStr() As String
    TragsQu_ToStr = IIf(m_TragsQuPosNeg <> 0, "-VV" & m_TragsQuPosNeg, IIf(m_TragsQuPos <> 0, "-V" & m_TragsQuPos, ""))
End Function

Friend Function ToStr() As String
    ToStr = m_Manufacturer & " Isokorb " & MIsokorbTyp.IsokorbTyp_ToStr(Me) & _
            IIf(m_TragsMoment <> 0, "-M" & m_TragsMoment, "") & TragsQu_ToStr & _
            IIf(m_FireREI <> 0, "-REI120", "") & "-CV" & m_CV_mm & "-X120" & "-H" & m_Height_mm & "-6.0 l= " & m_Length_mm & "; " & Me.ResToStr
End Function

Friend Function ResToStr() As String
    ResToStr = " mRd = " & Me.MRes & "kNm/m;" & " vRd = " & Me.VResPos & "kN/m;" & IIf(Me.VResNeg <> 0, " vRd = " & Me.VResNeg & "kN/m", "")
End Function

'Widerstandskräfte
Public Property Get MRes() As Single
    MRes = m_IsokorbData.MRes(Me)
End Property

Public Property Get VResPos() As Single
    VResPos = m_IsokorbData.VResPos(Me)
End Property

Public Property Get VResNeg() As Single
    VResNeg = m_IsokorbData.VResNeg(Me)
End Property

' Bauseitige Bewehrung
Public Property Get BewZug() As BewehrungStab
    Set BewZug = m_IsokorbData.BewZugV(Me)
End Property

Public Property Get BewQuerkraftPos() As BewehrungStab
    Set BewQuerkraftPos = m_IsokorbData.BewQuerkraftPos(Me)
End Property

Public Property Get BewQuerkraftNeg() As BewehrungStab
    Set BewQuerkraftNeg = m_IsokorbData.BewQuerkraftNeg(Me)
End Property

Public Property Get BewDrucklager() As BewehrungStab
    Set BewDrucklager = m_IsokorbData.BewDrucklager(Me)
End Property

Public Property Get BewSonderbuegel() As BewehrungStab
    Set BewSonderbuegel = m_IsokorbData.BewSonderbuegel(Me)
End Property
