VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ProfilData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

''Geometrie
'Private m_hi            'Innere Höhe zwischen Flanschen
'Private m_b1            'Abstand zur Flanschdicke
'Private m_D             'Höhe des geraden Stegteils
'Private m_Ss            'Länge der steifen Lasteinleitung
'Private m_sf            'Flanschneigung in Prozent
'Private m_y_S           'Lage der Schwerachse in y-Richtung
'Private m_z_S           'Lage der Schwerachse in z-Richtung
'Private m_y_M           'Schubmittelpunktkoordinate bezogen auf den Schwerpunkt in y-Richtung
'Private m_z_M           'Schubmittelpunktkoordinate bezogen auf den Schwerpunkt in z-Richtung
'Private m_y_pl          'Abstand des Schwerpunkts zur plastischen Nulllinie in y-Richtung
'Private m_z_pl          'Abstand des Schwerpunkts zur plastischen Nulllinie in z-Richtung
'Private m_u_pl          'Abstand vom Schwerpunkt zur plastischen Nulllinie in u-Richtung
'Private m_v_pl          'Abstand vom Schwerpunkt zur plastischen Nulllinie in v-Richtung
'Private m_U             'Umfang
'
''Querschnitt / Schub
'Private m_A             'Querschnittsfläche
'Private m_Av_y          'Schubfläche in y-Richtung
'Private m_Av_z          'Schubfläche in z-Richtung
'Private m_Av_u          'Schubfläche in u-Richtung
'Private m_Av_v          'Schubfläche in v-Richtung
'
''Biegung
'Private m_I_y           'Flächenträgheitsmoment um y-Achse
'Private m_I_z           'Flächenträgheitsmoment um z-Achse
'Private m_I_yz          'Zentrifugalmoment um y,z-Achsen
'Private m_I_u           'Flächenträgheitsmoment um u-Achse
'Private m_I_v           'Flächenträgheitsmoment um v-Achse
'Private m_I_p           'Polares Flächenträgheitsmoment
'Private m_I_M_p         'Polares Flächenträgheitsmoment bezogen auf den Schubmittelpunkt
'Private m_alp           'Hauptachsenneigung
'Private m_ii_y          'Trägheitsradius um y-Achse
'Private m_ii_z          'Trägheitsradius um z-Achse
'Private m_ii_yz         'Trägheitsradius um y,z-Achsen
'Private m_ii_u          'Trägheitsradius um u-Achse
'Private m_ii_v          'Trägheitsradius um v-Achse
'Private m_ii_p          'Polarer Trägheitsradius
'Private m_ii_M_p        'Polarer Trägheitsradius bezogen auf den Schubmittelpunkt
'Private m_S_max_y       'Maximales statisches Moment um y-Achse
'Private m_S_max_z       'Maximales statisches Moment um z-Achse
'Private m_S_max_u       'Maximales statisches Moment um u-Achse
'Private m_S_max_v       'Maximales statisches Moment um v-Achse
'Private m_W_min_y       'Elastisches Widerstandsmoment um y-Achse
'Private m_W_max_y       'Elastisches Widerstandsmoment um y-Achse
'Private m_W_min_z       'Elastisches Widerstandsmoment um z-Achse
'Private m_W_max_z       'Elastisches Widerstandsmoment um z-Achse
'Private m_W_min_u       'Elastisches Widerstandsmoment um u-Achse
'Private m_W_max_u       'Elastisches Widerstandsmoment um u-Achse
'Private m_W_min_v       'Elastisches Widerstandsmoment um v-Achse
'Private m_W_max_v       'Elastisches Widerstandsmoment um v-Achse
'Private m_W_y           'Elastisches Widerstandsmoment um y-Achse
'Private m_W_z           'Elastisches Widerstandsmoment um z-Achse
'Private m_W_u           'Elastisches Widerstandsmoment um u-Achse
'Private m_W_v           'Elastisches Widerstandsmoment um v-Achse
'Private m_W_cat_y       'Elastisches Widerstandsmoment um y-Achse (Katalogwert)
'Private m_W_cat_z       'Elastisches Widerstandsmoment um z-Achse (Katalogwert)
'
''Torsion
'Private m_I_t           'Torsionsträgheitsmoment
'Private m_I_t_StVen     'Torsionsträgheitsmoment (St.Venant)
'Private m_I_t_Bredt     'Torsionsträgheitsmoment (Bredt)
'Private m_I_t_s         'Sekundäres Torsionsträgheitsmoment
'Private m_W_t           'Widerstandsmoment für Torsion
'
''Wölbung
'Private m_w_max         'Wölbordinate bezogen auf den Schubmittelpunkt
'Private m_I_w           'Wölbwiderstand bezogen auf den Schubmittelpunkt
'Private m_ii_w          'Wölbträgheitsradius bezogen auf den Schubmittelpunkt
'Private m_W_w           'Wölbwiderstandsmoment bezogen auf den Schubmittelpunkt
'Private m_S_w_max       'Maximale Wölbfläche bezogen auf den Schubmittelpunkt
'
''Stabilität
'Private m_r_y           'Querschnitts-Asymmetrieparameter bezogen auf den Schwerpunkt
'Private m_r_z           'Querschnitts-Asymmetrieparameter bezogen auf den Schwerpunkt
'Private m_r_u           'Querschnitts-Asymmetrieparameter bezogen auf den Schwerpunkt
'Private m_r_v           'Querschnitts-Asymmetrieparameter bezogen auf den Schwerpunkt
'Private m_r_M_y         'Querschnitts-Asymmetrieparameter bezogen auf den Schubmittelpunkt
'Private m_r_M_z         'Querschnitts-Asymmetrieparameter bezogen auf den Schubmittelpunkt
'Private m_r_M_u         'Querschnitts-Asymmetrieparameter bezogen auf den Schubmittelpunkt
'Private m_r_M_v         'Querschnitts-Asymmetrieparameter bezogen auf den Schubmittelpunkt
'
''Plastizität
'Private m_W_pl_y        'Plastisches Widerstandsmoment um y-Achse
'Private m_W_pl_rein_y   'Plastisches Widerstandsmoment um y-Achse
'Private m_W_pl_z        'Plastisches Widerstandsmoment um z-Achse
'Private m_W_pl_rein_z   'Plastisches Widerstandsmoment um z-Achse
'Private m_W_pl_u        'Plastisches Widerstandsmoment um u-Achse
'Private m_W_pl_v        'Plastisches Widerstandsmoment um v-Achse
'Private m_W_pl_w        'Plastisches Wölbwiderstandsmoment bezogen auf den Schubmittelpunkt
'Private m_W_pl_St_y     'Plastisches Widerstandsmoment der Stege um y-Achse
'Private m_W_pl_Fl_z     'Plastisches Widerstandsmoment der Flansche um z-Achse
'Private m_alp_pl_y      'Plastischer Formbeiwert um y-Achse
'Private m_alp_pl_rein_y 'Plastischer Formbeiwert um y-Achse
'Private m_alp_pl_z      'Plastischer Formbeiwert um z-Achse
'Private m_alp_pl_rein_z 'Plastischer Formbeiwert um z-Achse
'Private m_alp_pl_u      'Plastischer Formbeiwert um u-Achse
'Private m_alp_pl_v      'Plastischer Formbeiwert um v-Achse
'Private m_alp_pl        'Plastischer Formbeiwert bezogen auf den Schubmittelpunkt
'Private m_Av_pl_y       'Plastische Schubfläche in y-Richtung
'Private m_Av_pl_z       'Plastische Schubfläche in z-Richtung
'Private m_Av_pl_u       'Plastische Schubfläche in u-Richtung
'Private m_Av_pl_v       'Plastische Schubfläche in v-Richtung

Private m_Data As CCollection

Private Sub Class_Initialize()
    Set m_Data = MNew.CCollection(True)
End Sub

'Friend Sub New_(Hi, b1, d, Ss, sf, y_S, z_S, y_M, z_M, y_pl, z_pl, u_pl, v_pl, u, a, Av_y, Av_z, Av_u, Av_v, I_y, I_z, I_yz, I_u, I_v, I_p, I_M_p, alp, ii_y, ii_z, ii_yz, ii_u, ii_v, ii_p, ii_M_p, S_max_y, S_max_z, S_max_u, S_max_v, _
'                W_min_y, W_max_y, W_min_z, W_max_z, W_min_u, W_max_u, W_min_v, W_max_v, W_y, W_z, W_u, W_v, W_cat_y, W_cat_z, I_t, I_t_StVen, I_t_Bredt, I_t_s, W_t, w_max, I_w)
'    ' r_M_u , r_M_v, W_pl_y, W_pl_rein_y, W_pl_z, W_pl_rein_z, W_pl_u, W_pl_v, W_pl_w, W_pl_St_y, W_pl_Fl_z, alp_pl_y, alp_pl_rein_y, alp_pl_z, alp_pl_rein_z, alp_pl_u, alp_pl_v, alp_pl, Av_pl_y, Av_pl_z, Av_pl_u, Av_pl_v
'End Sub

'Friend Sub New_(a, Sy, Iyy, Wely, Wply, iiy, Sz, Izz, Welz, Wplz, iiz, Iyz, Avy, Avz, It, Wt, Ip, iip, W, Iw, Ww, Sw)
'    m_A = a: m_Avy = Avy: m_Avz = Avz
'    m_Sy = Sy: m_Iyy = Iyy: m_Wely = Wely: m_Wply = Wply: m_iiy = iiy
'    m_Sz = Sz: m_Izz = Izz: m_Welz = Welz: m_Wplz = Wplz: m_iiz = iiz
'    m_Iyz = Iyz: m_It = It: m_Wt = Wt: m_Ip = Ip: m_iip = iip: m_w = W: m_Iw = Iw: m_Ww = Ww: m_Sw = Sw
'End Sub

Friend Sub NewC(other As ProfilData)
    Set m_Data = other.Data.Clone
'    With other
'        m_Sy = .Sy: m_Iyy = .Iyy: m_Wely = .Wely: m_Wply = .Wply: m_iiy = .iiy
'        m_Sz = .Sz: m_Izz = .Izz: m_Welz = .Welz: m_Wplz = .Wplz: m_iiz = .iiz
'        m_Iyz = .Iyz: m_Avy = .Avy: m_Avz = .Avz: m_It = .It: m_Wt = .Wt: m_Ip = .Ip: m_w = .W: m_Iw = .Iw: m_Ww = .Ww: m_Sw = .Sw
'    End With
End Sub

Public Function Clone() As ProfilData
    Set Clone = New ProfilData: Clone.NewC Me
End Function

Public Property Get Data() As CCollection
    Set dat = m_Data
End Property

Public Sub Add(ByVal Key As String, ByVal Value As Double)
    m_Data.Add Value, Key
End Sub
'
'Public Property Get a() As Double
'    a = m_A
'End Property
'Public Property Get Sy() 'As Double
'    Sy = m_Sy
'End Property
'Public Property Get Iyy() 'As Double
'    Iyy = m_Iyy
'End Property
'Public Property Get Wely() 'As Double
'    Wely = m_Wely
'End Property
'Public Property Get Wply() 'As Double
'    Wply = m_Wply
'End Property
'Public Property Get iiy() 'As Double
'    iiy = m_iiy
'End Property
''um z
'Public Property Get Sz() 'As Double
'    Sz = m_Sz
'End Property
'Public Property Get Izz() 'As Double
'    Izz = m_Izz
'End Property
'Public Property Get Welz() 'As Double
'    Welz = m_Welz
'End Property
'Public Property Get Wplz() 'As Double
'    Wplz = m_Wplz
'End Property
'Public Property Get iiz() 'As Double
'    iiz = m_iiz
'End Property
'
'Public Property Get Iyz() 'As Double
'    Iyz = m_Iyz
'End Property
''Schub
'Public Property Get Avy() 'As Double
'    Avy = m_Avy
'End Property
'Public Property Get Avz() 'As Double
'    Avz = m_Avz
'End Property
''Torsion (um x)
'Public Property Get It() 'As Double
'    It = m_It
'End Property
'Public Property Get Wt() 'As Double
'    Wt = m_Wt
'End Property
'Public Property Get Ip() 'As Double
'    Ip = m_Ip
'End Property
''Wölbung (aus Querschn heraus)
'Public Property Get W() 'As Double
'    W = m_w
'End Property
'Public Property Get Iw() 'As Double
'    Iw = m_Iw
'End Property
'Public Property Get Ww() 'As Double
'    Ww = m_Ww
'End Property
'Public Property Get Sw() 'As Double
'    Sw = m_Sw
'End Property
'
'Public Sub Parse(s As String)
'
'End Sub

Public Function ToStr(Optional ByVal DetailsForDlg As Boolean = False) 'As String
    Dim Key As String, s As String, Value As Double
    Dim i As Long, PD As MProfilData.PDataKey
    For i = 0 To MProfilData.PDataKeys_Count - 1
        PD = MProfilData.PDataKeys_ByIndex(i)
        Key = PD.DlbKey
        If m_Data.Contains(Key) Then
            Value = m_Data.Item(Key)
            s = s & PD.Name & " "
        End If
    Next
'    Dim nn() As String, s As String
'    If DetailsForDlg Then
'        ReDim nn(0 To 19): s = vbTab
'    Else
'        nn = m_Names: s = vbCrLf
'    End If
'    ToStr = NonEmptyParamsToStr(nn, s)
End Function
'
'Private Function NonEmptyParamsToStr(n() As String, sEnd As String) As String
'    Dim s As String, i As Long
'    i = i + 0: If Not IsEmpty(m_Sy) Then s = s & n(i) & fs(m_Sy) & sEnd
'    i = i + 1: If Not IsEmpty(m_Iyy) Then s = s & n(i) & fs(m_Iyy) & sEnd
'    i = i + 1: If Not IsEmpty(m_Wely) Then s = s & n(i) & fs(m_Wely) & sEnd
'    i = i + 1: If Not IsEmpty(m_Wply) Then s = s & n(i) & fs(m_Wply) & sEnd
'    i = i + 1: If Not IsEmpty(m_iiy) Then s = s & n(i) & fs(m_iiy) & sEnd
'    i = i + 1: If Not IsEmpty(m_Avz) Then s = s & n(i) & fs(m_Avz) & sEnd
'    i = i + 1: If Not IsEmpty(m_Sz) Then s = s & n(i) & fs(m_Sz) & sEnd
'    i = i + 1: If Not IsEmpty(m_Izz) Then s = s & n(i) & fs(m_Izz) & sEnd
'    i = i + 1: If Not IsEmpty(m_Welz) Then s = s & n(i) & fs(m_Welz) & sEnd
'    i = i + 1: If Not IsEmpty(m_Wplz) Then s = s & n(i) & fs(m_Wplz) & sEnd
'    i = i + 1: If Not IsEmpty(m_iiz) Then s = s & n(i) & fs(m_iiz) & sEnd
'    i = i + 1: If Not IsEmpty(m_Avy) Then s = s & n(i) & fs(m_Avy) & sEnd
'    i = i + 1: If Not IsEmpty(m_Iyz) Then s = s & n(i) & fs(m_Iyz) & sEnd
'    i = i + 1: If Not IsEmpty(m_It) Then s = s & n(i) & fs(m_It) & sEnd
'    i = i + 1: If Not IsEmpty(m_Wt) Then s = s & n(i) & fs(m_Wt) & sEnd
'    i = i + 1: If Not IsEmpty(m_Ip) Then s = s & n(i) & fs(m_Ip) & sEnd
'    i = i + 1: If Not IsEmpty(m_w) Then s = s & n(i) & fs(m_w) & sEnd
'    i = i + 1: If Not IsEmpty(m_Iw) Then s = s & n(i) & fs(m_Iw) & sEnd
'    i = i + 1: If Not IsEmpty(m_Ww) Then s = s & n(i) & fs(m_Ww) & sEnd
'    i = i + 1: If Not IsEmpty(m_Sw) Then s = s & n(i) & fs(m_Sw) & sEnd
'    NonEmptyParamsToStr = s
'End Function

'Private Property Get H(): End Property
'Private Property Get b(): End Property
'Private Property Get Norm(): End Property
'Private Property Get Name(): End Property

'Private Function GetDlg() As Form
'    Set GetDlg = Nothing
'End Function
'
'' v ' ############################## ' v '    Implements Profil    ' v ' ############################## ' v '
'Private Property Get Profil_H() As Double:         Profil_H = H:            End Property
'Private Property Get Profil_B() As Double:         Profil_B = b:            End Property
'Private Property Get Profil_A() As Double:         Profil_A = a:            End Property
'Private Property Get Profil_yS() As Double:       Profil_yS = yS:           End Property
'Private Property Get Profil_zS() As Double:       Profil_zS = zS:           End Property
'Private Property Get Profil_yM() As Double:       Profil_yM = yM:           End Property
'Private Property Get Profil_zM() As Double:       Profil_zM = zM:           End Property
'Private Property Get Profil_Sy() As Double:       Profil_Sy = Sy:           End Property
'Private Property Get Profil_Sz() As Double:       Profil_Sz = Sy:           End Property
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
'Private Property Get Profil_Name() As String:   Profil_Name = Name:         End Property
'Private Property Get Profil_Norm() As String:   Profil_Norm = Norm:         End Property
'Private Function Profil_ToStr() As String:     Profil_ToStr = ToStr:        End Function
'Private Function Profil_GetDlg() As Form: Set Profil_GetDlg = GetDlg:       End Function
'' ^ ' ############################## ' ^ '    Implements Profil    ' ^ ' ############################## ' ^ '
'
