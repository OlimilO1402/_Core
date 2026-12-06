VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ProfilVollRe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements Profil
Private m_Norm   As String
Private m_Name   As String
Private m_H      As Double
Private m_B      As Double
Private m_IsKalt As Boolean

Friend Sub New_(Norm As String, Name As String, H_mm As Double, B_mm As Double, Optional IsKaltgefertigt As Boolean = False)
    m_Norm = Norm: m_Name = Name: m_H = H_mm: m_B = B_mm: m_IsKalt = IsKaltgefertigt
End Sub
'Copy To MNew
'Public Function ProfilHohlQuRe(ByVal Norm As String, ByVal Name As String, ByVal H_mm As Double, ByVal B_mm As Double, ByVal T_mm As Double, Optional ByVal IsKaltgefertigt As Boolean = False) As ProfilHohlQuRe
'    Set ProfilHohlQuRe = New ProfilHohlQuRe: ProfilHohlQuRe.New_ Norm, Name, H_mm, B_mm, T_mm, IsKaltgefertigt
'End Function
Public Function Data() As ProfilData
    Set Data = m_Data
End Function

Private Property Get H() As Double
    H = m_H
End Property
Private Property Get B() As Double
    B = m_B
End Property
Private Property Get A() As Double
    A = H * B
End Property
Private Property Get yS() As Double
    yS = B / 2
End Property
Private Property Get zS() As Double
    zS = H / 2
End Property
Private Property Get yM() As Double
    yM = yS
End Property
Private Property Get zM() As Double
    zM = zS
End Property

Private Property Get Sy() As Double
    Sy = B * H ^ 2 / 8
End Property
Private Property Get Sz() As Double
    SSz = H * B ^ 2 / 8
End Property

Private Property Get Iyy() As Double
    Iyy = B * H ^ 3 / 12
End Property
Private Property Get Izz() As Double
    Izz = H * B ^ 3 / 12
End Property
Private Property Get Iyz() As Double
    Iyz = 0
End Property
Private Property Get IyyPhi(ByVal Phi_rad As Double) As Double
    IyyPhi = 1 / 2 * (Iyy + Izz) + 1 / 2 * (Iyy - Izz) * VBA.Math.Cos(2 * Phi_rad) + Iyz * VBA.Math.Sin(2 * Phi_rad)
End Property
Private Property Get IzzPhi(ByVal Phi_rad As Double) As Double
    IzzPhi = 1 / 2 * (Iyy + Izz) - 1 / 2 * (Iyy - Izz) * VBA.Math.Cos(2 * Phi_rad) - Iyz * VBA.Math.Sin(2 * Phi_rad)
End Property
Private Property Get IyzPhi(ByVal Phi_rad As Double) As Double
    IyzPhi = -1 / 2 * (Iyy - Izz) * VBA.Math.Sin(2 * Phi_rad) + Iyz * VBA.Math.Cos(2 * Phi_rad)
End Property

Private Property Get Phi() As Double
    Phi = VBA.Math.Atn(2 * Iyz / (Iyy - Izz)) / 2
End Property

Private Property Get iiy() As Double
    iiy = VBA.Math.Sqr(Iyy / A)
End Property
Private Property Get iiz() As Double
    iiz = VBA.Math.Sqr(Izz / A)
End Property
Private Property Get Wely() As Double
    Wely = B * H ^ 2 / 6 'oder auch Wely = Iyy / (H / 2)
End Property
Private Property Get Welz() As Double
    Welz = H * B ^ 2 / 6 'oder auch Welz = Izz / (B / 2)
End Property
Private Property Get Wply() As Double
    Wply = B * H ^ 2 / 4
End Property
Private Property Get Wplz() As Double
    Wplz = H * B ^ 2 / 4
End Property
Private Property Get It() As Double
    Dim hh As Double: hh = Max(m_H, m_B)    'Bsp1: h = 0.4, b = 0.2 => It = 7,31973e-04 = 0,000731973 m4
    Dim bb As Double: bb = Min(m_H, m_B)    'Bsp2: h = 0.2, b = 0.4 => It = 7,31973e-04 = 0,000731973 m4
    It = alp(hh, bb) * hh * bb ^ 3          'Bsp3: h = 0.1, b = 1.1 => It = 3,49349e-04 = 0,000349349 m4
End Property
Private Property Get Wt() As Double
    Dim hh As Double: hh = Max(m_H, m_B)
    Dim bb As Double: bb = Min(m_H, m_B)
    Wt = bet(hh, bb) * hh * bb ^ 2
End Property
Private Function alp(ByVal hh As Double, ByVal bb As Double) As Double
    Dim h2 As Double: h2 = hh / bb
    If h2 = 1# Then alp = 0.14:  Exit Function
    'If 10 < h2 Then alp = 1 / 3: Exit Function
    If 10 < h2 Then alp = 0.333: Exit Function
    Dim h1 As Double, h3 As Double
    Dim a1 As Double, a3 As Double
    If h2 < 1.25 Then
        h1 = 1:    h3 = 1.25: a1 = 0.14: a3 = 0.17
    ElseIf h2 < 1.5 Then
        h1 = 1.25: h3 = 1.5:  a1 = 0.17: a3 = 0.196
    ElseIf h2 < 2 Then
        h1 = 1.5:  h3 = 2:    a1 = 0.196: a3 = 0.229
    ElseIf h2 < 3 Then
        h1 = 2:    h3 = 3:    a1 = 0.229: a3 = 0.263
    ElseIf h2 < 4 Then
        h1 = 3:    h3 = 4:    a1 = 0.263: a3 = 0.281
    ElseIf h2 < 6 Then
        h1 = 4:    h3 = 6:    a1 = 0.281: a3 = 0.299
    ElseIf h2 < 10 Then
        h1 = 6:    h3 = 10:   a1 = 0.313: a3 = 0.333
    End If
    alp = LinIPol(a1, a3, h1, h2, h3)
End Function
Private Function bet(ByVal hh As Double, ByVal bb As Double) As Double
    Dim h2 As Double: h2 = hh / bb
    If h2 = 1# Then bet = 0.208:  Exit Function
    'If 10 < h2 Then bet = 1 / 3: Exit Function
    If 10 < h2 Then bet = 0.333: Exit Function
    Dim h1 As Double, h3 As Double
    Dim b1 As Double, b3 As Double
    If h2 < 1.25 Then
        h1 = 1:    h3 = 1.25: b1 = 0.208: b3 = 0.221
    ElseIf h2 < 1.5 Then
        h1 = 1.25: h3 = 1.5:  b1 = 0.221: b3 = 0.231
    ElseIf h2 < 2 Then
        h1 = 1.5:  h3 = 2:    b1 = 0.231: b3 = 0.246
    ElseIf h2 < 3 Then
        h1 = 2:    h3 = 3:    b1 = 0.246: b3 = 0.267
    ElseIf h2 < 4 Then
        h1 = 3:    h3 = 4:    b1 = 0.267: b3 = 0.282
    ElseIf h2 < 6 Then
        h1 = 4:    h3 = 6:    b1 = 0.282: b3 = 0.299
    ElseIf h2 < 10 Then
        h1 = 6:    h3 = 10:   b1 = 0.313: b3 = 0.333
    End If
    bet = LinIPol(b1, b3, h1, h2, h3)
End Function
' v ############################## v '    Linear interpolation    ' v ############################## v '
'x1 ' y1
'x2 ' LinIPol
'x3 ' y3
Private Function LinIPol(ByVal y1 As Double, _
                        ByVal y3 As Double, _
                        ByVal x1 As Double, _
                        ByVal x2 As Double, _
                        ByVal x3 As Double) As Double
    
    ' errechnet einen Wert y2 zu dem Wert x2 durch lineare Interpolation
    If (x3 - x1) = 0 Then
        LinIPol = y1
    Else
        LinIPol = y1 + (y3 - y1) / (x3 - x1) * (x2 - x1)
    End If
    
End Function
'Es bräuchte die LinIpolA-funktion bei der man Arrays angeben kann.
'Private Function LinIpolA(y() As Double, x() As Double, ByVal x2 As Double) As Double
'
'End Function

Public Property Get Hoehe_mm() As Double
    Hoehe_mm = m_H
End Property

Public Property Get Breite_mm() As Double
    Breite_mm = m_B
End Property

Private Property Get Name() As String
    Name = m_Name
End Property

Private Property Get Norm() As String
    Norm = "Vollprofil Rechteck"
End Property

'Private Function fs(ByVal Value As Double, Optional ByVal nk As Long = -1) As String
'    Dim sf As String
'    If nk < 0 Then
'        nk = IIf(Value < 1, 4, IIf(Value < 10, 3, IIf(Value < 100, 2, IIf(Value < 1000, 1, 0))))
'        sf = "0" & IIf(nk > 0, "." & String(nk, "0"), "")
'    End If
'    fs = Format(Value, sf)
'End Function

Public Function ToStr(Optional ByVal DetailsForDlg As Boolean = False) As String
    ToStr = "Re: " & vbTab & vbTab & fs(H) & vbTab & fs(B) & vbTab & fs(A, 2) & vbTab & fs(Iyy, 1) & vbTab & fs(Izz, 1) & vbTab & fs(Iyz) & vbTab & fs(Wely) & vbTab & fs(Welz) & vbTab & fs(Wply) & vbTab & fs(Wplz) & vbTab & fs(It) & vbTab & fs(Wt)
End Function

Public Function GetDlg()
    Set GetDlg = Nothing
End Function

' v ' ############################## ' v '    Implements Profil    ' v ' ############################## ' v '
'Private Property Get Profil_H() As Double:       Profil_H = H:             End Property
'Private Property Get Profil_B() As Double:       Profil_B = b:             End Property
'Private Property Get Profil_A() As Double:       Profil_A = a:             End Property
'
'Private Property Get Profil_yS() As Double:     Profil_yS = yS:         End Property
'Private Property Get Profil_zS() As Double:     Profil_zS = zS:         End Property
'Private Property Get Profil_yM() As Double:     Profil_yM = yM:         End Property
'Private Property Get Profil_zM() As Double:     Profil_zM = zM:         End Property
'
'Private Property Get Profil_Sy() As Double:      Profil_Sy = Sy:           End Property
'Private Property Get Profil_Sz() As Double:      Profil_Sz = Sz:           End Property
'
'Private Property Get Profil_Wely() As Double:    Profil_Wely = Wely:        End Property
'Private Property Get Profil_Welz() As Double:    Profil_Welz = Welz:        End Property
'Private Property Get Profil_Wply() As Double:    Profil_Wply = Wply:        End Property
'Private Property Get Profil_Wplz() As Double:    Profil_Wplz = Wplz:        End Property
'Private Property Get Profil_Iyy() As Double:     Profil_Iyy = Iyy:           End Property
'Private Property Get Profil_Izz() As Double:     Profil_Izz = Izz:           End Property
'Private Property Get Profil_Iyz() As Double:     Profil_Iyz = Iyz:         End Property
'Private Property Get Profil_Ip() As Double:       Profil_Ip = Ip:         End Property
'Private Property Get Profil_iip() As Double:     Profil_iip = iip:        End Property
'Private Property Get Profil_It() As Double:      Profil_It = It:           End Property
'Private Property Get Profil_Wt() As Double:      Profil_Wt = Wt:           End Property
Private Property Get Profil_Norm() As String:     Profil_Norm = Me.Norm:         End Property
Private Property Get Profil_Name() As String:     Profil_Name = Me.Name:         End Property
Private Function Profil_Data() As ProfilData: Set Profil_Data = Me.Data:         End Property
Private Function Profil_ToStr() As String:       Profil_ToStr = Me.ToStr:        End Function
Private Function Profil_GetDlg() As Form:   Set Profil_GetDlg = Me.GetDlg:       End Function
' ^ ' ############################## ' ^ '    Implements Profil    ' ^ ' ############################## ' ^ '



