VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ProfilVollHIN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements Profil
'I- oder H- Profile nach DIN EN 10365
'* schmale I-Tr‰ger IPN mit geneigten Flanschen nach DIN EN 10365 Tab. 9
'* mittelbreite I-Tr‰ger: (IPE, IPEa, IPEo, IPEv)
'* breite I-Tr‰ger (HEA, HEB, HEM, HEAA)
'* Breitflansch-St¸tzenprofile (HD)
'* extrabreite I-Tr‰ger (HL, HLZ)
Private m_Norm As String
Private m_Name As String
Private m_Data As ProfilData
Private m_H    As Double
Private m_B    As Double
Private m_Tw   As Double  'web    = Steg
Private m_Tf   As Double  'flange = Flansch
Private m_R1   As Double  'Ausrundungsradius zw Steg und Flansch
Private m_R2   As Double  'Ausrundungsradius am Ende vom Flansch
Private m_Stg  As Double '14 die Steigung des geneignten Flansches in %
'Private Const Pi As Double = 3.14159265358979

Friend Sub New_(Norm As String, Name As String, H_mm As Double, B_mm As Double, Tw_mm As Double, Tf_mm As Double, Optional R1_mm As Double = 0, Optional R2_mm As Double = 0, Optional Stg_Proz As Double = 0)
    m_Norm = Norm: m_Name = Name: m_H = H_mm: m_B = B_mm: m_Tw = Tw_mm: m_Tf = Tf_mm: m_R1 = R1_mm: m_R2 = R2_mm: m_Stg = Stg_Proz
End Sub
'Copy to MNew
'Bsp: "IPN 220", "DIN EN 10365", 220, 98, 8.1, 12.2, 4.9, 14
'Public Function ProfilVollHIN(ByVal Norm As String, ByVal Name As String, ByVal H_mm As Double, ByVal B_mm As Double, ByVal Tw_mm As Double, ByVal Tf_mm As Double, Optional ByVal R1_mm As Double = 0, Optional ByVal R2_mm As Double = 0, Optional ByVal Stg_Proz As Double = 0) As ProfilVollHIN
'    Set ProfilVollHIN = New ProfilVollHIN: ProfilVollHIN.New_ Norm, Name, H_mm, B_mm, Tw_mm, Tf_mm, R1_mm, R2_mm, Stg_Proz
'End Function
Friend Sub NewC(other As ProfilVollHIN)
    With other
        m_Norm = .Norm: m_Name = .Name: m_H = .Hoehe_mm: m_B = .Breite_mm: m_Tw = .DickeSteg_mm: m_Tf = .DickeFlansch_mm: m_R1 = .RadiusInnen_mm: m_R2 = .RadiusAuﬂen_mm: m_Stg = .Steigung_Proz
    End With
End Sub

Public Function Clone() As ProfilVollHIN
    Set Clone = New ProfilVollHIN: Clone.NewC Me
End Function

Public Sub SetParams(Optional Norm, Optional Name, Optional H, Optional b, Optional Tw, Optional Tf, Optional r1, Optional R2, Optional Stg)
    If Not IsMissing(Norm) Then m_Norm = CStr(Norm)
    If Not IsMissing(Name) Then m_Name = CStr(Name)
    If Not IsMissing(H) Then m_H = CDbl(H)
    If Not IsMissing(b) Then m_B = CDbl(b)
    If Not IsMissing(Tw) Then m_Tw = CDbl(Tw)
    If Not IsMissing(Tf) Then m_Tf = CDbl(Tf)
    If Not IsMissing(r1) Then m_R1 = CDbl(r1)
    If Not IsMissing(R2) Then m_R2 = CDbl(R2)
    If Not IsMissing(Stg) Then m_Stg = CDbl(Stg)
End Sub

Public Property Get Norm() As String
    If r1 = 0 Or Len(m_Norm) = 0 Then Norm = "I/H-Profil(r1=0)": Exit Property
    Norm = m_Norm '"DIN EN 10365"
End Property
Public Property Get Name() As String
    Name = m_Name
End Property
Public Function Data() As ProfilData
    Set Data = m_Data
End Function
'Public Properties L‰ngen in mm
Public Property Get Hoehe_mm() As Double
    Hoehe_mm = m_H
End Property
Public Property Get Breite_mm() As Double
    Breite_mm = m_B
End Property
Public Property Get DickeFlansch_mm() As Double
    DickeFlansch_mm = m_Tf
End Property
Public Property Get DickeSteg_mm() As Double
    DickeSteg_mm = m_Tw
End Property
Public Property Get RadiusInnen_mm() As Double
    RadiusInnen_mm = m_R1
End Property
Public Property Get RadiusAuﬂen_mm() As Double
    RadiusAuﬂen_mm = m_R2
End Property
Public Property Get Steigung_Proz() As Double
    Steigung_Proz = m_Stg
End Property
Public Property Get HoeheGeraderSteg_mm() As Double
    HoeheGeraderSteg_mm = m_H - 2 * h_Re5 * 10 - m_R1
End Property

'Private Properties L‰ngen in cm
Private Property Get H() As Double '[cm]
    H = m_H / 10
End Property
Private Property Get b() As Double '[cm]
    b = m_B / 10
End Property
Private Property Get Tw() As Double '[cm]
    Tw = m_Tw / 10
End Property
Private Property Get Tf() As Double '[cm]
    Tf = m_Tf / 10
End Property
Private Property Get r1() As Double '[cm]
    r1 = m_R1 / 10
End Property
Private Property Get R2() As Double '[cm]
    R2 = m_R2 / 10
End Property
Private Property Get Stg() As Double
    Stg = m_Stg / 100
End Property
Private Property Get hh() As Double '[cm]
    hh = H - 2 * T1
End Property
Private Property Get bb() As Double '[cm]
    bb = b - T2
End Property
Private Property Get T1() As Double '[cm]
    T1 = m_Tf / 10
End Property
Private Property Get T2() As Double '[cm]
    T2 = m_Tw / 10
End Property
Private Property Get Hw() As Double '[cm]
    Hw = H - 2 * Tf
End Property
Private Property Get d() As Double  '[cm]
    d = Me.HoeheGeraderSteg_mm / 10
End Property
Private Property Get c() As Double
    c = (b - 2 * r1 - Tw) / 2
End Property
Private Property Get a() As Double '[cm≤]
    a = A_Re7 + (A_Re1 + A_Kr2 + A_Re3 + A_Dr4 + A_Re5 + A_Vz6) * 4
End Property

Private Property Get yS() As Double '[cm]
    yS = b / 2
End Property
Private Property Get zS() As Double '[cm]
    zS = H / 2
End Property
Private Property Get yM() As Double '[cm]
    yM = yS
End Property
Private Property Get zM() As Double '[cm]
    zM = zS
End Property

Private Property Get alpha() As Double
    alpha = (a - 2 * b * Tf) / a
End Property

Private Property Get Aw() As Double
    Aw = (H - 2 * Tf) * Tw 'Stegfl‰che von I-Profilen
End Property

Private Property Get Avy() As Double
    Avy = 2 * b * Tf
End Property
Private Property Get Avz() As Double
    Avz = Max(Hw * Tw, a - 2 * b * Tf + (Tw + 2 * r1) * Tf)
End Property

'Rechteck1:
Private Property Get h_Re1() As Double:            h_Re1 = Tf - R2 - (b / 4 - R2) * Stg:    End Property
Private Property Get b_Re1() As Double:            b_Re1 = R2:                              End Property
Private Property Get zs_Re1() As Double:          zs_Re1 = (H - h_Re1) / 2:                 End Property
Private Property Get ys_Re1() As Double:          ys_Re1 = (b - b_Re1) / 2:                 End Property
Private Property Get A_Re1() As Double:            A_Re1 = b_Re1 * h_Re1:                   End Property
Private Property Get Sy_Re1() As Double:          Sy_Re1 = A_Re1 * zs_Re1:                  End Property
Private Property Get Sz_Re1() As Double:          Sz_Re1 = A_Re1 * ys_Re1:                  End Property
Private Property Get Iy_Re1() As Double:          Iy_Re1 = b_Re1 * h_Re1 ^ 3 / 12:          End Property
Private Property Get Iz_Re1() As Double:          Iz_Re1 = h_Re1 * b_Re1 ^ 3 / 12:          End Property
Private Property Get Iyst_Re1() As Double:      Iyst_Re1 = A_Re1 * zs_Re1 ^ 2:              End Property
Private Property Get Izst_Re1() As Double:      Izst_Re1 = A_Re1 * ys_Re1 ^ 2:              End Property
Private Property Get Iyges_Re1() As Double:    Iyges_Re1 = Iyst_Re1 + Iy_Re1:               End Property
Private Property Get Izges_Re1() As Double:    Izges_Re1 = Izst_Re1 + Iz_Re1:               End Property

'Rechteck3:
Private Property Get h_Re3() As Double:            h_Re3 = h_Re1 + R2:                      End Property
Private Property Get b_Re3() As Double:            b_Re3 = b / 2 - (Tw / 2 + r1 + R2):      End Property
Private Property Get zs_Re3() As Double:          zs_Re3 = (H - h_Re3) / 2:                 End Property
Private Property Get ys_Re3() As Double:          ys_Re3 = Tw / 2 + b_Re5 + b_Re3 / 2:      End Property
Private Property Get A_Re3() As Double:            A_Re3 = b_Re3 * h_Re3:                   End Property
Private Property Get Sy_Re3() As Double:          Sy_Re3 = A_Re3 * zs_Re3:                  End Property
Private Property Get Sz_Re3() As Double:          Sz_Re3 = A_Re3 * ys_Re3:                  End Property
Private Property Get Iy_Re3() As Double:          Iy_Re3 = b_Re3 * h_Re3 ^ 3 / 12:          End Property
Private Property Get Iz_Re3() As Double:          Iz_Re3 = h_Re3 * b_Re3 ^ 3 / 12:          End Property
Private Property Get Iyst_Re3() As Double:      Iyst_Re3 = A_Re3 * zs_Re3 ^ 2:              End Property
Private Property Get Izst_Re3() As Double:      Izst_Re3 = A_Re3 * ys_Re3 ^ 2:              End Property
Private Property Get Iyges_Re3() As Double:    Iyges_Re3 = Iyst_Re3 + Iy_Re3:               End Property
Private Property Get Izges_Re3() As Double:    Izges_Re3 = Izst_Re3 + Iz_Re3:               End Property

'Rechteck5:
Private Property Get h_Re5() As Double:            h_Re5 = Tf + (b / 4 - 3 / 2 * r1) * Stg: End Property
Private Property Get b_Re5() As Double:            b_Re5 = r1:                              End Property
Private Property Get zs_Re5() As Double:          zs_Re5 = (H - h_Re5) / 2:                 End Property
Private Property Get ys_Re5() As Double:          ys_Re5 = (Tw + b_Re5) / 2:                End Property
Private Property Get A_Re5() As Double:            A_Re5 = b_Re5 * h_Re5:                   End Property
Private Property Get Sy_Re5() As Double:          Sy_Re5 = A_Re5 * zs_Re5:                  End Property
Private Property Get Sz_Re5() As Double:          Sz_Re5 = A_Re5 * ys_Re5:                  End Property
Private Property Get Iy_Re5() As Double:          Iy_Re5 = b_Re5 * h_Re5 ^ 3 / 12:          End Property
Private Property Get Iz_Re5() As Double:          Iz_Re5 = h_Re5 * b_Re5 ^ 3 / 12:          End Property
Private Property Get Iyst_Re5() As Double:      Iyst_Re5 = A_Re5 * zs_Re5 ^ 2:              End Property
Private Property Get Izst_Re5() As Double:      Izst_Re5 = A_Re5 * ys_Re5 ^ 2:              End Property
Private Property Get Iyges_Re5() As Double:    Iyges_Re5 = Iyst_Re5 + Iy_Re5:               End Property
Private Property Get Izges_Re5() As Double:    Izges_Re5 = Izst_Re5 + Iz_Re5:               End Property

'Viertelkreis_Flanschende_2
Private Property Get r_Kr2() As Double:            r_Kr2 = R2:                              End Property
Private Property Get zs_Kr2() As Double:          zs_Kr2 = H / 2 - h_Re1 - f42441 * r_Kr2:  End Property
Private Property Get ys_Kr2() As Double:          ys_Kr2 = b / 2 - (1 - f42441) * r_Kr2:    End Property
Private Property Get A_Kr2() As Double:            A_Kr2 = r_Kr2 ^ 2 * Pi / 4:              End Property
Private Property Get Sy_Kr2() As Double:          Sy_Kr2 = A_Kr2 * zs_Kr2:                  End Property
Private Property Get Sz_Kr2() As Double:          Sz_Kr2 = A_Kr2 * ys_Kr2:                  End Property
Private Property Get Iy_Kr2() As Double:          Iy_Kr2 = f054878 * r_Kr2 ^ 4:             End Property
Private Property Get Iz_Kr2() As Double:          Iz_Kr2 = f054878 * r_Kr2 ^ 4:             End Property
Private Property Get Iyst_Kr2() As Double:      Iyst_Kr2 = A_Kr2 * zs_Kr2 ^ 2:              End Property
Private Property Get Izst_Kr2() As Double:      Izst_Kr2 = A_Kr2 * ys_Kr2 ^ 2:              End Property
Private Property Get Iyges_Kr2() As Double:    Iyges_Kr2 = Iy_Kr2 + Iyst_Kr2:               End Property
Private Property Get Izges_Kr2() As Double:    Izges_Kr2 = Iz_Kr2 + Izst_Kr2:               End Property

'Dreieck4
Private Property Get b_Dr4() As Double:            b_Dr4 = b_Re3:                           End Property
Private Property Get h_Dr4() As Double:            h_Dr4 = h_Re5 - h_Re3:                   End Property
Private Property Get zs_Dr4() As Double:          zs_Dr4 = H / 2 - (h_Re3 + h_Dr4 / 3):     End Property
Private Property Get ys_Dr4() As Double:          ys_Dr4 = Tw / 2 + b_Re5 + b_Dr4 / 3:      End Property
Private Property Get A_Dr4() As Double:            A_Dr4 = b_Dr4 * h_Dr4 / 2:               End Property
Private Property Get Sy_Dr4() As Double:          Sy_Dr4 = A_Dr4 * zs_Dr4:                  End Property
Private Property Get Sz_Dr4() As Double:          Sz_Dr4 = A_Dr4 * ys_Dr4:                  End Property
Private Property Get Iy_Dr4() As Double:          Iy_Dr4 = b_Dr4 * h_Dr4 ^ 3 / 36:          End Property
Private Property Get Iz_Dr4() As Double:          Iz_Dr4 = h_Dr4 * b_Dr4 ^ 3 / 36:          End Property
Private Property Get Iyst_Dr4() As Double:      Iyst_Dr4 = A_Dr4 * zs_Dr4 ^ 2:              End Property
Private Property Get Izst_Dr4() As Double:      Izst_Dr4 = A_Dr4 * ys_Dr4 ^ 2:              End Property
Private Property Get Iyges_Dr4() As Double:    Iyges_Dr4 = Iy_Dr4 + Iyst_Dr4:               End Property
Private Property Get Izges_Dr4() As Double:    Izges_Dr4 = Iz_Dr4 + Izst_Dr4:               End Property

'Viertelkreis-Zwickel_6
Private Property Get r_Vz6() As Double:            r_Vz6 = r1:                              End Property
Private Property Get zs_Vz6() As Double:          zs_Vz6 = H / 2 - h_Re5 - f22337 * r_Vz6:  End Property
Private Property Get ys_Vz6() As Double:          ys_Vz6 = Tw / 2 + f22337 * r_Vz6:         End Property
Private Property Get A_Vz6() As Double:            A_Vz6 = r_Vz6 ^ 2 * (1 - Pi / 4):        End Property
Private Property Get Sy_Vz6() As Double:          Sy_Vz6 = A_Vz6 * zs_Vz6:                  End Property
Private Property Get Sz_Vz6() As Double:          Sz_Vz6 = A_Vz6 * ys_Vz6:                  End Property
Private Property Get Iy_Vz6() As Double:          Iy_Vz6 = f075451 * r_Vz6 ^ 4:             End Property
Private Property Get Iz_Vz6() As Double:          Iz_Vz6 = f075451 * r_Vz6 ^ 4:             End Property
Private Property Get Iyst_Vz6() As Double:      Iyst_Vz6 = A_Vz6 * zs_Vz6 ^ 2:              End Property
Private Property Get Izst_Vz6() As Double:      Izst_Vz6 = A_Vz6 * ys_Vz6 ^ 2:              End Property
Private Property Get Iyges_Vz6() As Double:    Iyges_Vz6 = Iy_Vz6 + Iyst_Vz6:               End Property
Private Property Get Izges_Vz6() As Double:    Izges_Vz6 = Iz_Vz6 + Izst_Vz6:               End Property

'Rechteck7 der Steg
Private Property Get b_Re7() As Double:            b_Re7 = Tw:                              End Property
Private Property Get h_Re7() As Double:            h_Re7 = H:                               End Property
Private Property Get A_Re7() As Double:            A_Re7 = h_Re7 * b_Re7:                   End Property
Private Property Get Sy_Re7() As Double:          Sy_Re7 = A_Re7 / 2 * h_Re7 / 4:            End Property
Private Property Get Sz_Re7() As Double:          Sz_Re7 = A_Re7 / 2 * b_Re7 / 4:            End Property

Private Property Get Iy_Re7() As Double:          Iy_Re7 = b_Re7 * h_Re7 ^ 3 / 12:          End Property
Private Property Get Iz_Re7() As Double:          Iz_Re7 = h_Re7 * b_Re7 ^ 3 / 12:          End Property

'0.223367938945755  '0.22337
Private Property Get f22337() As Double:          f22337 = 1 / 2 - (3 * Pi - 8) / (24 - 6 * Pi): End Property
'0.424413181578
Private Property Get f42441() As Double:          f42441 = 4 / (3 * Pi):                         End Property
'0.0548784803232329
Private Property Get f054878() As Double:        f054878 = (Pi / 8 - 8 / (9 * Pi)) / 2:          End Property
'0.0075451
Private Property Get f075451() As Double:        f075451 = 0.0075451:                            End Property

Private Property Get Sy() As Double: Sy = (Sy_Re1 + Sy_Kr2 + Sy_Re3 + Sy_Dr4 + Sy_Re5 + Sy_Vz6) * 2 + Sy_Re7: End Property
Private Property Get Sz() As Double: Sz = (Sz_Re1 + Sz_Kr2 + Sz_Re3 + Sz_Dr4 + Sz_Re5 + Sz_Vz6) * 2 + Sz_Re7: End Property

Private Property Get Iyy() As Double
    Iyy = Iy_Re7 + (Iyges_Re1 + Iyges_Kr2 + Iyges_Re3 + Iyges_Dr4 + Iyges_Re5 + Iyges_Vz6) * 4
End Property
Private Property Get Izz() As Double
    Izz = Iz_Re7 + (Izges_Re1 + Izges_Kr2 + Izges_Re3 + Izges_Dr4 + Izges_Re5 + Izges_Vz6) * 4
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
    'Wply = B * T1 * (H - T1) / 2 + T2 * hh ^ 2 / 4
    Wply = 2 * (b * T1 * (H - T1) / 2 + T2 * hh ^ 2 / 8)
End Property
Private Property Get Wplz() As Double
    'Wplz = B * T1 * (H - T1) / 2 + T2 * hh ^ 2 / 4
    Wplz = 2 * T1 * b ^ 2 / 4 + hh * T2 ^ 2 / 4
End Property
Private Property Get It() As Double
    It = (2 * b * T1 ^ 3 + hh * T2 ^ 3) / 3
End Property
Private Property Get Wt() As Double
    Wt = It / Max(T1, T2)
End Property

Public Function ToStr(Optional ByVal DetailsForDlg As Boolean = False) As String
    Dim s As String
    If DetailsForDlg Then
        s = "d   [cm] : " & fs(d) & vbCrLf & "A   [cm≤]: " & fs(a) & vbCrLf & "Avy [cm≤]: " & fs(Avy) & vbCrLf & "Avz [cm≤]: " & fs(Avz) & vbCrLf & "Aw  [cm≤]: " & fs(Aw) & vbCrLf & _
            "alp  [-] : " & fs(alpha) & vbCrLf & "d/tw [-] : " & fs(d / Tw) & vbCrLf & "c/tf [-] : " & fs(c / Tf) & vbCrLf & _
            "Sy  [cm≥]: " & fs(Sy) & vbCrLf & "Iy  [cm4]: " & fs(Iyy) & vbCrLf & "Wely[cm≥]: " & fs(Wely) & vbCrLf & "Wply[cm≥]: " & fs(Wply) & vbCrLf & "iy  [cm] : " & fs(iiy) & vbCrLf & _
            "Sz  [cm≥]: " & fs(Sz) & vbCrLf & "Iz  [cm4]: " & fs(Izz) & vbCrLf & "Welz[cm≥]: " & fs(Welz) & vbCrLf & "Wplz[cm≥]: " & fs(Wplz) & vbCrLf & "iz  [cm] : " & fs(iiz) & vbCrLf & _
            "It  [cm4]: " & fs(It) & vbCrLf & "Wt  [cm≥]: " & fs(Wt)
    Else
        s = Norm & vbTab & Name & vbTab & fs(m_H) & vbTab & fs(m_B) & vbTab & fs(m_Tw) & vbTab & fs(m_Tf) & vbTab & fs(m_R1) & vbTab & IIf(m_R2 <> 0, fs(m_R2) & vbTab, "") & fs(a) & vbTab & fs(Iyy) & vbTab & fs(Izz) & vbTab & fs(iiy) & vbTab & fs(iiz) & vbTab & fs(Wely) & vbTab & fs(Welz) & vbTab & fs(Wply) & vbTab & fs(Wplz) & vbTab & fs(It) & vbTab & fs(Wt)
    End If
    ToStr = s
End Function

Public Function GetDlg() As Form
    If m_Stg = 0 Then Set GetDlg = MApp.GetDlgProfilHI Else Set GetDlg = MApp.GetDlgProfilHIN
End Function

' v ' ############################## ' v '    Implements Profil    ' v ' ############################## ' v '
'Private Property Get Profil_H() As Double:            Profil_H = H:      End Property
'Private Property Get Profil_B() As Double:            Profil_B = b:      End Property
'Private Property Get Profil_A() As Double:            Profil_A = a:      End Property
'Private Property Get Profil_yS() As Double:          Profil_yS = yS:     End Property
'Private Property Get Profil_zS() As Double:          Profil_zS = zS:     End Property
'Private Property Get Profil_yM() As Double:          Profil_yM = yM:     End Property
'Private Property Get Profil_zM() As Double:          Profil_zM = zM:     End Property
'Private Property Get Profil_Sy() As Double:          Profil_Sy = Sy:     End Property
'Private Property Get Profil_Sz() As Double:          Profil_Sz = Sz:     End Property
'Private Property Get Profil_Wely() As Double:      Profil_Wely = Wely:   End Property
'Private Property Get Profil_Welz() As Double:      Profil_Welz = Welz:   End Property
'Private Property Get Profil_Wply() As Double:      Profil_Wply = Wply:   End Property
'Private Property Get Profil_Wplz() As Double:      Profil_Wplz = Wplz:   End Property
'Private Property Get Profil_Iyy() As Double:        Profil_Iyy = Iyy:    End Property
'Private Property Get Profil_Izz() As Double:        Profil_Izz = Izz:    End Property
'Private Property Get Profil_Iyz() As Double:        Profil_Iyz = Iyz:    End Property
'Private Property Get Profil_Ip() As Double:       Profil_Ip = Ip:         End Property
'Private Property Get Profil_iip() As Double:     Profil_iip = iip:        End Property
'Private Property Get Profil_It() As Double:          Profil_It = It:     End Property
'Private Property Get Profil_Wt() As Double:          Profil_Wt = Wt:     End Property
Private Property Get Profil_Norm() As String:     Profil_Norm = Me.Norm:         End Property
Private Property Get Profil_Name() As String:     Profil_Name = Me.Name:         End Property
Private Function Profil_Data() As ProfilData: Set Profil_Data = Me.Data:         End Property
Private Function Profil_ToStr() As String:       Profil_ToStr = Me.ToStr:        End Function
Private Function Profil_GetDlg() As Form:   Set Profil_GetDlg = Me.GetDlg:       End Function
' ^ ' ############################## ' ^ '    Implements Profil    ' ^ ' ############################## ' ^ '


