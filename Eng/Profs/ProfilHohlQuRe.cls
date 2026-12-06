VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ProfilHohlQuRe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Tja soll man das wirklich machen, 4 verschiedene Klassen, oder sollte man eine Klasse draus machen?
'Stahlbauprofile
'DIN EN 10210-2:2019-07 Warmgefertigte           Hohlprofile für den Stahlbau
'DIN EN 10219-2:2019-07 Kaltgeformte geschweißte Hohlprofile für den Stahlbau
Implements Profil
'Rechteckiges Rohrprofil
Private m_Norm   As String
Private m_Name   As String
Private m_H      As Double 'Höhe       [mm]
Private m_B      As Double 'Breite     [mm]
Private m_T      As Double 'Wandstärke [mm]
Private m_Ra     As Double
Private m_Ri     As Double
Private m_IsKalt As Boolean

Friend Sub New_(Norm As String, Name As String, H_mm As Double, B_mm As Double, T_mm As Double, Optional Ra, Optional Ri, Optional IsKaltgefertigt As Boolean = False)
    m_Norm = Norm: m_Name = Name: m_H = H_mm: m_B = B_mm: m_T = T_mm: m_IsKalt = IsKaltgefertigt
    Dim no As String: no = Left(Trim(m_Norm), 11)
    m_Ra = IIf(IsMissing(Ra), IIf(no = "DIN EN 1021", IIf(m_IsKalt, IIf(m_T <= 6, 2, IIf(m_T <= 10, 2.5, 3)), 1.5) * m_T, CDbl(Ra)), CDbl(Ra))
    m_Ri = IIf(IsMissing(Ri), IIf(no = "DIN EN 1021", IIf(m_IsKalt, IIf(m_T <= 6, 1, IIf(m_T <= 10, 1.5, 2)), 1) * m_T, CDbl(Ri)), CDbl(Ri))
End Sub

'Copy to MNew:
'Public Function ProfilHohlQuRe(ByVal Norm As String, ByVal Name As String, ByVal H_mm As Double, ByVal B_mm As Double, ByVal T_mm As Double, Optional ByVal IsKaltgefertigt As Boolean = False) As ProfilHohlQuRe
'    Set ProfilHohlQuRe = New ProfilHohlQuRe: ProfilHohlQuRe.New_ Norm, Name, H_mm, B_mm, T_mm, IsKaltgefertigt
'End Function
Public Sub NewC(other As ProfilHohlQuRe)
    With other: m_Norm = .Norm: m_Name = .Name: m_B = .Breite_B_mm: m_T = .Wandstaerke_T_mm: m_Ra = .Radius_a_mm: m_Ri = .Radius_i_mm: m_IsKalt = .IsKalt: End With
End Sub
Public Function Clone() As ProfilHohlQuRe
    Set Clone = New ProfilHohlQuRe: Clone.NewC Me
End Function

Public Sub SetParams(Optional Norm, Optional Name, Optional Hoehe_mm, Optional Breite_mm, Optional Wandstaerke_mm, Optional Radius_a_mm, Optional Radius_i_mm, Optional IsKalt)
    If Not IsMissing(Norm) Then m_Norm = CStr(Norm)
    If Not IsMissing(Name) Then m_Name = CStr(Name)
    If Not IsMissing(Hoehe_mm) Then m_H = CDbl(Hoehe_mm)
    If Not IsMissing(Breite_mm) Then m_B = CDbl(Breite_mm)
    If Not IsMissing(Wandstaerke_mm) Then m_T = CDbl(Wandstaerke_mm)
    If Not IsMissing(Radius_a_mm) Then m_Ra = CDbl(Radius_a_mm)
    If Not IsMissing(Radius_i_mm) Then m_Ri = CDbl(Radius_i_mm)
    If Not IsMissing(IsKalt) Then m_IsKalt = CBool(IsKalt)
End Sub

Public Property Get Name() As String
    Name = m_Name
End Property
Public Property Get Norm() As String
    Norm = m_Norm
End Property
Public Property Get IsKalt() As Boolean
    IsKalt = m_IsKalt
End Property
Public Property Get Hoehe_H_mm() As Double
    Hoehe_H_mm = m_H
End Property
Public Property Get Breite_B_mm() As Double
    Breite_B_mm = m_B
End Property
Public Property Get Wandstaerke_T_mm() As Double
    Wandstaerke_T_mm = m_T
End Property
Public Property Get Radius_a_mm() As Double
    Radius_a_mm = m_Ra
End Property
Public Property Get Radius_i_mm() As Double
    Radius_i_mm = m_Ri
End Property

Public Property Get IsQuadrat() As Boolean
    IsQuadrat = m_H = m_B
End Property


Private Property Get H() As Double 'cm
    H = m_H / 10
End Property
Private Property Get b() As Double 'cm
    b = m_B / 10
End Property
Private Property Get t() As Double 'cm
    t = m_T / 10
End Property
Private Property Get Ra() As Double 'cm
    Ra = m_Ra / 10 'IIf(m_T <= 6, 2, IIf(m_T <= 10, 2.5, 3)) * m_T
End Property
Private Property Get Ri() As Double 'cm
    Ri = m_Ri / 10 'IIf(m_T <= 6, 1, IIf(m_T <= 10, 1.5, 2)) * m_T
End Property
Private Property Get A_s() As Double
    A_s = 2 * (H + b - 4 * Ra + Pi * Ra) '/ 10 ^ 3
End Property
Private Property Get a() As Double
    a = (2 * t * (H + b - 2 * t) - (4 - Pi) * (Ra ^ 2 - Ri ^ 2)) '/ 10 ^ 2
End Property

Private Property Get yS() As Double 'mm
    yS = m_B / 2
End Property
Private Property Get zS() As Double 'mm
    zS = m_H / 2
End Property
Private Property Get yM() As Double
    yM = yS
End Property
Private Property Get zM() As Double
    zM = zS
End Property

'Private Property Get m() As Double
'    m = 0.785 * a
'End Property
'Private Property Get g() As Double
'    g = m * 9.81 / 1000
'End Property

Private Property Get Sy() As Double
    '
End Property
Private Property Get Sz() As Double
    '
End Property

Private Property Get Iyy() As Double
    Iyy = ((b * H ^ 3) / 12 - ((b - 2 * t) * (H - 2 * t) ^ 3) / 12 - 4 * (Ig + Ag * hgy ^ 2) + 4 * (Ixixi + Axi * hxiy ^ 2)) '/ (10 ^ 4)
End Property
Private Property Get Izz() As Double
    Izz = ((H * b ^ 3) / 12 - ((H - 2 * t) * (b - 2 * t) ^ 3) / 12 - 4 * (Ig + Ag * hgz ^ 2) + 4 * (Ixixi + Axi * hxiz ^ 2)) '/ (10 ^ 4)
End Property
Private Property Get Iyz() As Double
    Iyz = 0
End Property
Private Property Get iiy() As Double
    iiy = VBA.Math.Sqr(Iyy / a)
End Property
Private Property Get iiz() As Double
    iiz = VBA.Math.Sqr(Izz / a)
End Property
Private Property Get Wely() As Double
    Wely = 2 * Iyy / H
End Property
Private Property Get Welz() As Double
    Welz = 2 * Izz / b
End Property
Private Property Get Wply() As Double
    Wply = ((b * H ^ 2) / 4 - ((b - 2 * t) * (H - 2 * t) ^ 2) / 4 - 4 * (Ag * hgy) + 4 * (Axi * hxiy)) '/ 10 ^ 3
End Property
Private Property Get Wplz() As Double
    Wplz = ((H * b ^ 2) / 4 - ((H - 2 * t) * (b - 2 * t) ^ 2) / 4 - 4 * (Ag * hgz) + 4 * (Axi * hxiz)) '/ 10 ^ 3
End Property
Private Property Get It() As Double
    It = (t ^ 3 * hh / 3 + 2 * k * Ah) '/ (10 ^ 4)
End Property
Private Property Get Wt() As Double
    'Wt = 0 '??? '10 * (It / (T + K / T))
    Wt = (It / (t + k / t))
End Property
Private Property Get Ct() As Double
    Ct = (It / (t + k / t))
End Property
Private Property Get Ag() As Double
    Ag = (1 - Pi / 4) * Ra ^ 2
End Property
Private Property Get Axi() As Double
    Axi = (1 - Pi / 4) * Ri ^ 2
End Property
Private Property Get hgy() As Double
    hgy = H / 2 - (10 - 3 * Pi) / (12 - 3 * Pi) * Ra
End Property
Private Property Get hgz() As Double
    hgz = b / 2 - (10 - 3 * Pi) / (12 - 3 * Pi) * Ra
End Property
Private Property Get hxiy() As Double
    hxiy = (H - 2 * t) / 2 - ((10 - 3 * Pi) / (12 - 3 * Pi)) * Ri
End Property
Private Property Get hxiz() As Double
    hxiz = (b - 2 * t) / 2 - ((10 - 3 * Pi) / (12 - 3 * Pi)) * Ri
End Property
Private Property Get Ig() As Double
       Ig = (1 / 3 - Pi / 16 - 1 / (3 * (12 - 3 * Pi))) * Ra ^ 4
End Property
Private Property Get Ixixi() As Double
    Ixixi = (1 / 3 - Pi / 16 - 1 / (3 * (12 - 3 * Pi))) * Ri ^ 4
End Property
Private Property Get hh() As Double
    hh = 2 * ((b - t) + (H - t)) - 2 * Rc * (4 - Pi)
End Property
Private Property Get Ah() As Double
    Ah = (b - t) * (H - t) - Rc ^ 2 * (4 - Pi)
End Property
Private Property Get k() As Double
    k = 2 * Ah * t / hh
End Property
Private Property Get Rc() As Double
    Rc = (Ra + Ri) / 2
End Property
'Private Property Get LN() As Double
'    LN = 1000 / m
'End Property

Public Function ToStr(Optional ByVal DetailsForDlg As Boolean = False) As String
Try: On Error GoTo Catch
    Dim s As String
    If DetailsForDlg Then
        s = "A   [cm²]: " & fs(a) & vbCrLf & _
            "Iy  [cm4]: " & fs(Iyy) & vbCrLf & "Wely[cm³]: " & fs(Wely) & vbCrLf & "Wply[cm³]: " & fs(Wply) & vbCrLf & "iy  [cm] : " & fs(iiy) & vbCrLf & _
            "Iz  [cm4]: " & fs(Izz) & vbCrLf & "Welz[cm³]: " & fs(Welz) & vbCrLf & "Wplz[cm³]: " & fs(Wplz) & vbCrLf & "iz  [cm] : " & fs(iiz) & vbCrLf & _
            "It  [cm4]: " & fs(It) & vbCrLf & "Wt  [cm³]: " & fs(Wt)
    Else
                                 ' H       B       T        M       A     I_yy    I_zz    i_yy    i_zz    W_el,yy   W_el,zz   W_pl,yy   W_pl,zz    I_t     C_t     A_s    lN
                                 '[mm]    [mm]    [mm]    [kg/m]  [cm²]   [cm4]   [cm4]   [cm]    [cm]    [cm³]     [cm³]     [cm³]     [cm³]     [cm4]   [cm³]   [m²/m]  [m]
        s = Norm & vbTab & Name & vbTab & fs(m_H) & vbTab & _
                IIf(Not Me.IsQuadrat, fs(m_B) & vbTab, "") & fs(m_T) & vbTab & fs(a) & vbTab & fs(Iyy) & vbTab & _
                IIf(Not Me.IsQuadrat, fs(Izz) & vbTab, "") & fs(iiy) & vbTab & _
                IIf(Not Me.IsQuadrat, fs(iiz) & vbTab, "") & fs(Wely) & vbTab & _
                IIf(Not Me.IsQuadrat, fs(Welz) & vbTab, "") & fs(Wply) & vbTab & _
                IIf(Not Me.IsQuadrat, fs(Wplz) & vbTab, "") & fs(It) '& vbTab & fs(Ct) '& vbTab & fs(A_s)
    End If
    ToStr = s
    'ToStr = "RoRe: " & vbTab & Norm & vbTab & fs(H, 1) & vbTab & fs(B, 1) & vbTab & fs(T, 1) & vbTab & fs(A_s) & vbTab & fs(A) & vbTab & fs(M) & vbTab & fs(g) & vbTab & fs(Iyy, 1) & vbTab & fs(Izz, 1) & vbTab & fs(iiy) & vbTab & fs(iiz) & vbTab & fs(Wely, 1) & vbTab & fs(Welz, 1) & vbTab & fs(Wply, 1) & vbTab & fs(Wplz, 1) & vbTab & fs(It, 1) & vbTab & fs(Ct, 1)
    Exit Function
Catch:
    Debug.Assert True
End Function

Public Function GetDlg() As Form
    Set GetDlg = MApp.GetDlgProfilHohlQuRe
End Function

' v ' ############################## ' v '    Implements Profil    ' v ' ############################## ' v '
'Private Property Get Profil_H() As Double:       Profil_H = Me.Hoehe_H_mm:  End Property
'Private Property Get Profil_B() As Double:       Profil_B = Me.Breite_B_mm: End Property
'Private Property Get Profil_A() As Double:       Profil_A = a:              End Property
'Private Property Get Profil_yS() As Double:     Profil_yS = yS:             End Property
'Private Property Get Profil_zS() As Double:     Profil_zS = zS:             End Property
'Private Property Get Profil_yM() As Double:     Profil_yM = yM:             End Property
'Private Property Get Profil_zM() As Double:     Profil_zM = zM:             End Property
'Private Property Get Profil_Sy() As Double:      Profil_Sy = Sy:            End Property
'Private Property Get Profil_Sz() As Double:      Profil_Sz = Sz:            End Property
'Private Property Get Profil_Wely() As Double:    Profil_Wely = Wely:        End Property
'Private Property Get Profil_Welz() As Double:    Profil_Welz = Welz:        End Property
'Private Property Get Profil_Wply() As Double:    Profil_Wply = Wply:        End Property
'Private Property Get Profil_Wplz() As Double:    Profil_Wplz = Wplz:        End Property
'Private Property Get Profil_Iyy() As Double:     Profil_Iyy = Iyy:          End Property
'Private Property Get Profil_Izz() As Double:     Profil_Izz = Izz:          End Property
'Private Property Get Profil_Iyz() As Double:     Profil_Iyz = Iyz:          End Property
'Private Property Get Profil_Ip() As Double:       Profil_Ip = Ip:           End Property
'Private Property Get Profil_iip() As Double:     Profil_iip = iip:          End Property
'Private Property Get Profil_It() As Double:      Profil_It = It:            End Property
'Private Property Get Profil_Wt() As Double:      Profil_Wt = Wt:            End Property
Private Property Get Profil_Norm() As String:     Profil_Norm = Me.Norm:         End Property
Private Property Get Profil_Name() As String:     Profil_Name = Me.Name:         End Property
Private Function Profil_Data() As ProfilData: Set Profil_Data = Me.Data:         End Property
Private Function Profil_ToStr() As String:       Profil_ToStr = Me.ToStr:        End Function
Private Function Profil_GetDlg() As Form:   Set Profil_GetDlg = Me.GetDlg:       End Function
' ^ ' ############################## ' ^ '    Implements Profil    ' ^ ' ############################## ' ^ '
