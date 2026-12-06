VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ProfilVollViertelKrZwi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements Profil
Private m_Norm As String
Private m_Name As String
Private m_Data As ProfilData
Private m_R As Double
Private m_Drehung As EViertelKreisDrehung

Friend Sub New_(R_mm As Double, Drehung As EViertelKreisDrehung)
    m_R = R_mm: m_Drehung = Drehung
End Sub
'CopyTo MNew
'Public Function ProfilVollViertelKr(ByVal R_mm As Double, Byval Drehung As EViertelKreisDrehung) As ProfilVollViertelKr
'    Set ProfilVollViertelKr = New ProfilVollViertelKr: ProfilVollViertelKr.New_ R_mm, Drehung
'End Function

Public Function SetParams(Optional r)
    If Not IsMissing(r) Then m_R = CDbl(r)
End Function

Public Property Get Norm() As String
    Norm = "Vollprofil Viertelkreis"
End Property
Public Property Get Name() As String
    Name = m_Name
End Property
Public Function Data() As ProfilData
    Set Data = m_Data
End Function

Public Property Get Radius_mm() As Double
    Radius_mm = m_R
End Property

Private Property Get r() As Double
    r = m_R
End Property
Private Property Get a() As Double
    a = r ^ 2 * Pi / 4
End Property
Private Property Get yS() As Double
    '
End Property
Private Property Get zS() As Double
    zS = 0.42441 * r
End Property
Private Property Get yM() As Double
    '
End Property
Private Property Get zM() As Double
    '
End Property
Private Property Get Iyy() As Double
    Iyy = 5.4878 * 10 ^ -2 * r ^ 4   'Pi / 4 * R ^ 4
End Property
Private Property Get Izz() As Double
    Izz = Iyy
End Property
Private Property Get iiy() As Double
    iiy = VBA.Math.Sqr(Iyy / a)
End Property
Private Property Get iiz() As Double
    iiz = VBA.Math.Sqr(Izz / a)
End Property
Private Property Get Sy() As Double
    '
End Property
Private Property Get Sz() As Double
    '
End Property

Private Property Get Wely() As Double
    Wely = 0.095342 * r ^ 3 '0 'Pi / 4 * R ^ 3
End Property
Private Property Get Welz() As Double
    Welz = Wely
End Property
Private Property Get Wply() As Double
    Wply = 0 'Pi / 4 * R ^ 3
End Property
Private Property Get Wplz() As Double
    Wplz = Wply
End Property
Private Property Get Iyz() As Double
    Iyz = -1.6471 * 10 ^ -2 * r ^ 4
End Property
Private Property Get It() As Double
    It = 0 'Pi / 2 * R ^ 4
End Property
Private Property Get Wt() As Double
    Wt = 0 'Pi / 2 * R ^ 3
End Property
'Private Function fs(ByVal Value As Double, Optional ByVal nk As Long = -1) As String
'    Dim sf As String
'    If nk < 0 Then nk = IIf(Value < 1, 4, IIf(Value < 10, 3, IIf(Value < 100, 2, IIf(Value < 1000, 1, 0))))
'    sf = "0" & IIf(nk > 0, "." & String(nk, "0"), "")
'    fs = Format(Value, sf)
'End Function

Public Function ToStr(Optional ByVal DetailsForDlg As Boolean = False) As String
    ToStr = "ViKr" & vbTab & Norm & vbTab & fs(r) & vbTab & fs(a) & vbTab & fs(Iyy) & vbTab & fs(iiy) & vbTab & fs(Wely) & vbTab & fs(Wply) & vbTab & fs(Iyz) & vbTab & fs(It) & vbTab & fs(Wt)
End Function

Public Function GetDlg() As Form
    Set GetDlg = Nothing
End Function

' v ' ############################## ' v '    Implements Profil    ' v ' ############################## ' v '
'Private Property Get Profil_H() As Double:         Profil_H = r:          End Property
'Private Property Get Profil_B() As Double:         Profil_B = r:          End Property
'Private Property Get Profil_A() As Double:         Profil_A = a:          End Property
'Private Property Get Profil_yS() As Double:       Profil_yS = yS:         End Property
'Private Property Get Profil_zS() As Double:       Profil_zS = zS:         End Property
'Private Property Get Profil_yM() As Double:       Profil_yM = yM:         End Property
'Private Property Get Profil_zM() As Double:       Profil_zM = zM:         End Property
'Private Property Get Profil_Sy() As Double:       Profil_Sy = Sy:         End Property
'Private Property Get Profil_Sz() As Double:       Profil_Sz = Sz:         End Property
'Private Property Get Profil_Wely() As Double:   Profil_Wely = Wely:       End Property
'Private Property Get Profil_Welz() As Double:   Profil_Welz = Welz:       End Property
'Private Property Get Profil_Wply() As Double:   Profil_Wply = Wply:       End Property
'Private Property Get Profil_Wplz() As Double:   Profil_Wplz = Wplz:       End Property
'Private Property Get Profil_Iyy() As Double:     Profil_Iyy = Iyy:        End Property
'Private Property Get Profil_Izz() As Double:     Profil_Izz = Izz:        End Property
'Private Property Get Profil_Iyz() As Double:     Profil_Iyz = Iyz:        End Property
'Private Property Get Profil_Ip() As Double:       Profil_Ip = Ip:         End Property
'Private Property Get Profil_iip() As Double:     Profil_iip = iip:        End Property
'Private Property Get Profil_It() As Double:       Profil_It = It:         End Property
'Private Property Get Profil_Wt() As Double:       Profil_Wt = Wt:         End Property
Private Property Get Profil_Norm() As String:     Profil_Norm = Me.Norm:         End Property
Private Property Get Profil_Name() As String:     Profil_Name = Me.Name:         End Property
Private Function Profil_Data() As ProfilData: Set Profil_Data = Me.Data:         End Property
Private Function Profil_ToStr() As String:       Profil_ToStr = Me.ToStr:        End Function
Private Function Profil_GetDlg() As Form:   Set Profil_GetDlg = Me.GetDlg:       End Function
' ^ ' ############################## ' ^ '    Implements Profil    ' ^ ' ############################## ' ^ '
