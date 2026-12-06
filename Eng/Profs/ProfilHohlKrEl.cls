VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ProfilHohlKrEl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Stahlbauprofile
'DIN EN 10210-2:2019-07 Warmgefertigte           Hohlprofile für den Stahlbau
'DIN EN 10219-2:2019-07 Kaltgeformte geschweißte Hohlprofile für den Stahlbau
Implements Profil
'Elliptisches Rohrprofil
'with short function names all mathamatical formulas suddenly look very easy
Private m_Norm As String
Private m_Name As String
Private m_Data As ProfilData
Private m_H    As Double 'Höhe       [mm]
Private m_B    As Double 'Breite     [mm]
Private m_T    As Double 'Wandstärke [mm]


Private m_IsKalt As Boolean
' Dø       T      dø       M       g       A       I      i      W_el    W_pl     I_t    C_t      A_s    l_N
'[mm]    [mm]    [mm]    [kg/m]  [kN/m]  [cm²]   [cm4]   [cm]    [cm³]   [cm³]   [cm4]   [cm³]   [m²/m]  [m]

Friend Sub New_(Norm As String, Name As String, H_mm As Double, B_mm As Double, T_mm As Double, Optional IsKaltgefertigt As Boolean = False)
    m_Norm = Norm: m_Name = Name: m_H = H_mm: m_B = B_mm: m_T = T_mm: m_IsKalt = IsKaltgefertigt
    If Len(m_Name) = 0 Then m_Name = "RoEl-" & m_H & "x" & m_B & "x" & m_T
End Sub

'Copy to MNew:
'Public Function ProfilHohlEl(ByVal Norm As String, ByVal Name As String, ByVal H_mm As Double, ByVal B_mm As Double, ByVal T_mm As Double, Optional ByVal IsKaltgefertigt As Boolean = False) As ProfilHohlEl
'    Set ProfilHohlEl = New ProfilHohlEl: ProfilHohlEl.New_ m_Norm = Norm: m_Name = Name: m_H = H_mm: m_B = B_mm: m_T = T_mm: m_IsKalt = IsKaltgefertigt
'End Function

Public Sub NewC(other As ProfilHohlKrEl)
    With other: m_Norm = .Norm: m_Name = .Name: m_H = .Hoehe_H_mm: m_B = .Breite_B_mm: m_T = .Wandstaerke_T_mm: m_IsKalt = .IsKalt: End With
End Sub
Public Function Clone() As ProfilHohlKrEl
    Set Clone = New ProfilHohlKrEl: Clone.NewC Me
End Function

Public Sub SetParams(Optional Norm, Optional Name, Optional Hoehe_mm, Optional Breite_mm, Optional Wandstaerke_mm, Optional IsKalt)
    If Not IsMissing(Norm) Then m_Norm = Norm
    If Not IsMissing(Name) Then m_Name = Name
    If Not IsMissing(Hoehe_mm) Then m_H = Hoehe_mm
    If Not IsMissing(Breite_mm) Then m_B = Breite_mm
    If Not IsMissing(Wandstaerke_mm) Then m_T = Wandstaerke_mm
    If Not IsMissing(IsKalt) Then m_IsKalt = IsKalt
End Sub

Public Property Get Norm() As String
    Norm = m_Norm '"DIN EN 1021" & IIf(m_IsCold, "9", "0") & "-2:2019-07"
End Property
Public Property Get Name() As String
    Name = m_Name
End Property
Public Property Get IsKalt() As Boolean
    IsKalt = m_IsKalt
End Property
Public Property Get IsKreis() As Boolean
    IsKreis = m_B = m_H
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

Public Function Data() As ProfilData
    Set Data = m_Data
End Function

Private Property Get H() As Double   'cm
    H = m_H / 10
End Property
Private Property Get b() As Double   'cm
    b = m_B / 10
End Property
Private Property Get t() As Double   'cm
    t = m_T / 10
End Property
Private Property Get A_s() As Double 'cm²
    A_s = p '/ (10 ^ 3)
End Property
Private Property Get a() As Double   'cm²
    a = Pi * (H * b - (H - 2 * t) * (b - 2 * t)) / 4 '(4 * 10 ^ 2)
End Property

Private Property Get yS() As Double 'mm
    yS = m_B / 2
End Property
Private Property Get zS() As Double 'mm
   zS = m_H / 2
End Property
Private Property Get yM() As Double 'mm
    yM = yS
End Property
Private Property Get zM() As Double 'mm
    zM = zS
End Property

'Private Property Get m() As Double
'    m = 0.785 * A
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
Private Property Get Iyy() As Double 'cm4
    Iyy = ((b * H ^ 3 - (b - 2 * t) * (H - 2 * t) ^ 3) * Pi / 64) '/ 10 ^ 4
End Property
Private Property Get Izz() As Double
    Izz = ((H * b ^ 3 - (H - 2 * t) * (b - 2 * t) ^ 3) * Pi / 64) '/ 10 ^ 4
End Property
Private Property Get Iyz() As Double 'cm4
    Iyz = 0
End Property
Private Property Get iiy() As Double 'cm4
    iiy = VBA.Math.Sqr(Iyy / a)
End Property
Private Property Get iiz() As Double 'cm4
    iiz = VBA.Math.Sqr(Izz / a)
End Property
Private Property Get Wely() As Double 'cm³
    Wely = 2 * Iyy / H
End Property
Private Property Get Welz() As Double 'cm³
    Welz = 2 * Izz / b
End Property
Private Property Get Wply() As Double 'cm³
    Wply = (H ^ 2 * b - (H - 2 * t) ^ 2 * (b - 2 * t)) / 6 '* 10 ^ 3)
End Property
Private Property Get Wplz() As Double 'cm³
    Wplz = (b ^ 2 * H - (b - 2 * t) ^ 2 * (H - 2 * t)) / 6 '* 10 ^ 3)
End Property
Private Property Get Ip() As Double
    Ip = Iyy + Izz
End Property
Private Property Get iip() As Double
    iip = VBA.Math.Sqr(Ip / a)
End Property
Private Property Get It() As Double 'cm4
    It = ((4 * Am ^ 2 * t) / u + (u * t ^ 3) / 3)  ' / (10 ^ 4)
End Property
Private Property Get Ct() As Double
    Ct = (It / (t + (2 * Am / u)))
End Property
Private Property Get Wt() As Double
    Wt = Ct
End Property
Private Property Get p() As Double
    p = Pi / 2 * (H + b) * (1 + 0.25 * ((H - b) / (H + b)) ^ 2)
End Property
Private Property Get u() As Double
    u = Pi / 2 * (H + b - 2 * t) * (1 + 0.25 * ((H - b) / (H + b - 2 * t)) ^ 2)
End Property
Private Property Get Am() As Double
    Am = Pi * (H - t) * (b - t) / 4
End Property
'Private Property Get LN() As Double
'    LN = 1000 / m
'End Property


Public Function ToStr(Optional ByVal DetailsForDlg As Boolean = False) As String
    Dim s As String
    If DetailsForDlg Then
        s = "A   [cm²]: " & fs(a) & vbCrLf & "Am [cm²]: " & fs(Am) & vbCrLf & _
            "Iy  [cm4]: " & fs(Iyy) & vbCrLf & "Wely[cm³]: " & fs(Wely) & vbCrLf & "Wply[cm³]: " & fs(Wply) & vbCrLf & "iy  [cm] : " & fs(iiy) & vbCrLf & _
            IIf(Not Me.IsKreis, "Iz  [cm4]: " & fs(Izz) & vbCrLf & "Welz[cm³]: " & fs(Welz) & vbCrLf & "Wplz[cm³]: " & fs(Wplz) & vbCrLf & "iz  [cm] : " & fs(iiz) & vbCrLf, "") & _
            "Ip  [cm4]: " & fs(Ip) & vbCrLf & "ip   [cm]: " & fs(iip) & vbCrLf & "It  [cm4]: " & fs(It) & vbCrLf & "Wt  [cm³]: " & fs(Wt)
    Else
                                 ' H       B       T        M       A     I_yy    I_zz    i_yy    i_zz    W_el,yy   W_el,zz   W_pl,yy   W_pl,zz    I_t     C_t     A_s    lN
                                 '[mm]    [mm]    [mm]    [kg/m]  [cm²]   [cm4]   [cm4]   [cm]    [cm]    [cm³]     [cm³]     [cm³]     [cm³]     [cm4]   [cm³]   [m²/m]  [m]
        s = Norm & vbTab & Name & vbTab & fs(m_H) & vbTab & IIf(Not Me.IsKreis, fs(m_B) & vbTab, "") & fs(m_T) & vbTab & fs(a) & vbTab & fs(Iyy) & vbTab & IIf(Not Me.IsKreis, fs(Izz) & vbTab, "") & fs(iiy) & vbTab & IIf(Not Me.IsKreis, fs(iiz) & vbTab, "") & _
            fs(Wely) & vbTab & IIf(Not Me.IsKreis, fs(Welz) & vbTab, "") & fs(Wply) & vbTab & IIf(Not Me.IsKreis, fs(Wplz) & vbTab, "") & fs(It) & vbTab & fs(Ct) & vbTab & fs(A_s)
    End If
    ToStr = s
End Function

Public Function GetDlg() As Form
    Set GetDlg = MApp.GetDlgProfilHohlKrEl
End Function

'Public Function HohlProfilTyp() As EHohlProfilTyp
'    HohlProfilTyp = EHohlProfilTyp.HohlProfilEllipse
'End Function

' v ' ############################## ' v '    Implements Profil    ' v ' ############################## ' v '
'Private Property Get Profil_H() As Double:         Profil_H = H:            End Property
'Private Property Get Profil_B() As Double:         Profil_B = b:            End Property
'Private Property Get Profil_A() As Double:         Profil_A = a:            End Property
'Private Property Get Profil_yS() As Double:       Profil_yS = yS:           End Property
'Private Property Get Profil_zS() As Double:       Profil_zS = zS:           End Property
'Private Property Get Profil_yM() As Double:       Profil_yM = yM:           End Property
'Private Property Get Profil_zM() As Double:       Profil_zM = zM:           End Property
'Private Property Get Profil_Sy() As Double:       Profil_Sy = Sy:           End Property
'Private Property Get Profil_Sz() As Double:       Profil_Sz = Sz:           End Property
'Private Property Get Profil_Wely() As Double:   Profil_Wely = Wely:         End Property
'Private Property Get Profil_Welz() As Double:   Profil_Welz = Welz:         End Property
'Private Property Get Profil_Wply() As Double:   Profil_Wply = Wply:         End Property
'Private Property Get Profil_Wplz() As Double:   Profil_Wplz = Wplz:         End Property
'Private Property Get Profil_Iyy() As Double:     Profil_Iyy = Iyy:          End Property
'Private Property Get Profil_Izz() As Double:     Profil_Izz = Izz:          End Property
'Private Property Get Profil_Iyz() As Double:     Profil_Iyz = Iyz:          End Property
'Private Property Get Profil_Ip() As Double:       Profil_Ip = Ip:           End Property
'Private Property Get Profil_iip() As Double:     Profil_iip = iip:          End Property
'Private Property Get Profil_It() As Double:       Profil_It = It:           End Property
'Private Property Get Profil_Wt() As Double:       Profil_Wt = Wt:           End Property

Private Property Get Profil_Norm() As String:     Profil_Norm = Me.Norm:         End Property
Private Property Get Profil_Name() As String:     Profil_Name = Me.Name:         End Property
Private Function Profil_Data() As ProfilData: Set Profil_Data = Me.Data:         End Property
Private Function Profil_ToStr() As String:       Profil_ToStr = Me.ToStr:        End Function
Private Function Profil_GetDlg() As Form:   Set Profil_GetDlg = Me.GetDlg:       End Function
' ^ ' ############################## ' ^ '    Implements Profil    ' ^ ' ############################## ' ^ '
