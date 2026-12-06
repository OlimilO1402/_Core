VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ProfilVollKr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements Profil
Private m_Name As String
Private m_D As Double
'Private Const Pi = 3.14159265358979

Friend Sub New_(D_mm As Double)
    m_D = D_mm
End Sub
Public Function SetParams(Optional d)
    If Not IsMissing(d) Then m_D = CDbl(d)
End Function

Public Property Get Durchmesser_mm() As Double
    Durchmesser_mm = m_D
End Property
Public Function Data() As ProfilData
    Set Data = m_Data
End Function

Private Property Get d() As Double
    d = m_D
End Property
Private Property Get r() As Double
    r = d / 2
End Property
Private Property Get a() As Double
    a = r ^ 2 * Pi
End Property
Private Property Get yS() As Double
    yS = d / 2
End Property
Private Property Get zS() As Double
    zS = d / 2
End Property
Private Property Get yM() As Double
    yM = yS
End Property
Private Property Get zM() As Double
    zM = zS
End Property
Private Property Get Sy() As Double
    '
End Property
Private Property Get Sz() As Double
    '
End Property

Private Property Get Iyy() As Double
    Iyy = Pi / 4 * r ^ 4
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
Private Property Get Wel() As Double
    Wel = Pi / 4 * r ^ 3
End Property
Private Property Get Wpl() As Double
    Wpl = Pi / 4 * r ^ 3
End Property
Private Property Get Iyz() As Double
    Iyz = 0
End Property
Private Property Get It() As Double
    It = Pi / 2 * r ^ 4
End Property
Private Property Get Wt() As Double
    Wt = Pi / 2 * r ^ 3
End Property
Private Property Get Name() As String
    Name = m_Name
End Property
Private Property Get Norm() As String
    Norm = "Vollprofil Kreis"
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
    ToStr = "Kr" & vbTab & Norm & vbTab & fs(d) & vbTab & fs(a) & vbTab & fs(Iyy) & vbTab & fs(iiy) & vbTab & fs(Wel) & vbTab & fs(Wpl) & vbTab & fs(Iyz) & vbTab & fs(It) & vbTab & fs(Wt)
End Function

Public Function GetDlg()
    Set GetDlg = Nothing
End Function

' v ' ############################## ' v '    Implements Profil    ' v ' ############################## ' v '
'Private Property Get Profil_H() As Double:       Profil_H = d:             End Property
'Private Property Get Profil_B() As Double:       Profil_B = d:             End Property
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
'Private Property Get Profil_Wely() As Double:    Profil_Wely = Wel:        End Property
'Private Property Get Profil_Welz() As Double:    Profil_Welz = Wel:        End Property
'Private Property Get Profil_Wply() As Double:    Profil_Wply = Wpl:        End Property
'Private Property Get Profil_Wplz() As Double:    Profil_Wplz = Wpl:        End Property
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


