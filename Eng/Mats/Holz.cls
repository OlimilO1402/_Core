VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Holz"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Klasse kapselt alle Eigenschaften des Materials Holz nach DIN EN 1995-1-1
Implements MaterialMC
Public Enum EHolzKlasse
    NH_C     'Vollholz Nadelholz 'DIN EN   338:2016-07 & DIN EN 384:2022-08
    NH_T     'Vollholz Nadelholz 'DIN EN   338:2016-07 & DIN EN 384:2022-08
    LH_D     'Vollholz Laubholz  'DIN EN   338:2016-07 & DIN EN 384:2022-08
    BSH_GLc  'Brettschichtholz   'DIN EN 14080:2013-09
    BSH_GLh  'Brettschichtholz   'DIN EN 14080:2013-09
    BASH     'Balkenschichtholz  'DIN EN 14080:2013-09
    BSP      'Brettsperrholz     'DIN EN 16351
    LVL      'Furnierschichtholz 'DIN EN 14374
    BFu      'Sperrholz          'DIN EN 636 & DIN EN 13986 & DIN 20000-1
    OSB      'Grobspanplatte(=Oriented Strand Board )
    PX       'Spanplatten        'DIN EN 312
End Enum
Private Base     As MaterialMC
Private m_HKl    As EHolzKlasse
Private m_f_mk   As Double 'Biegungfmk       'NH-C24 -> f_mk=24; BSH-GL24c => f_mk = 24
Private m_f_t0k  As Double 'ZugInFaserRift0k 'LH-D24
'Holzfeuchte
Private m_u      As Double ' Holzfeuchte bei der Prüfung 8% < u < 18%
'Bezugsholzfeuchte muss einer Holzfeuchte bei Temperatur 20°C und 65% Luftfeuchte entsprechen
'ungefähr 12%
Private m_u_ref  As Double
Private m_rho_u  As Double 'DIN EN 408
Private m_rho_k  As Double 'Rohdichterhok 'DIN EN 408
Private m_E0mean As Double 'EModulE0mean  'E-Modul

Private m_IsSortM   As Boolean 'IsSortiertMaschinell
Private m_IsSortDG  As Boolean 'IsSortiertTrocken
'für BSH-GL-c:
Private m_f_mgk     As Double 'Biegungfmk
Private m_f_t0gk    As Double 'ZugInFaserRift0k
Private m_f_t90gk   As Double 'ZugRechtwFaserRift90k
Private m_f_c0gk    As Double 'DruckInFaserRifc0k
Private m_f_c90gk   As Double 'DruckRechtwFaserRifc90k
Private m_f_vgk     As Double 'Schubfvk
Private m_f_rgk     As Double
Private m_E_0gmean  As Double
Private m_E_0g5     As Double
Private m_E_90gmean As Double
Private m_E_90g5    As Double
Private m_G_gmean   As Double 'GModulGmean
Private m_G_g5      As Double
Private m_G_rgmean  As Double
Private m_G_rg5     As Double
Private m_rho_gk    As Double
Private m_rho_gmean As Double


Private Sub Class_Initialize()
    m_u = 12 '%
    m_u_ref = 12 '%
    'Set Base = MNew.MaterialMC(Me.EModul, Me.GModul, Me.KModul, Me.QuerdehnzahlNue, 0, Me.Wichte)
End Sub

Friend Sub New_(Klasse As EHolzKlasse, f_mk_Nmm2 As Double, f_t0k_Nmm2 As Double, EModul0mean_kNmm2 As Double, Rohdichterhok_kgm3 As Double)
    m_HKl = Klasse
    Select Case m_HKl
    Case EHolzKlasse.NH_C:     m_f_mk = f_mk_Nmm2
    Case EHolzKlasse.NH_T:    m_f_t0k = f_t0k_Nmm2
    Case EHolzKlasse.LH_D:     m_f_mk = f_mk_Nmm2
    Case EHolzKlasse.BSH_GLc:  m_f_mk = f_mk_Nmm2
    Case EHolzKlasse.BSH_GLh:  m_f_mk = f_mk_Nmm2
    End Select
    m_E0mean = EModul0mean_kNmm2 * 1000
    m_rho_k = Rohdichterhok_kgm3
    
    Set Base = MNew.MaterialMC(Me.EModulE0mean, Me.GModulGmean, 0, 0.2, 0, Me.Rohdichterhok * 10)
End Sub
'Copy To MNew:
'Public Function Holz(ByVal Klasse As EHolzKlasse, ByVal f_mk_Nmm2 As Double, ByVal f_t0k_Nmm2 As Double, ByVal EModul0mean_kNmm2 As Double, ByVal Rohdichterhok_kgm3 As Double) As Holz
'    Set Holz = New Holz: Holz.New_ Klasse, f_mk, f_t0k, EModul0mean, Rohdichterhok
'End Function

Friend Sub NewBSHGLc(f_mgk As Double, f_t0gk As Double, f_t90gk As Double, f_c0gk As Double, f_c90gk As Double, f_vgk As Double, f_rgk As Double, E_0gmean As Double, E_0g5 As Double, E_90gmean As Double, E_90g5 As Double, G_gmean As Double, G_g5 As Double, G_rgmean As Double, G_rg5 As Double, rho_gk As Double, rho_gmean As Double)
    m_HKl = EHolzKlasse.BSH_GLc
    m_f_mgk = f_mgk:    m_f_t0gk = f_t0gk:   m_f_t90gk = f_t90gk:    m_f_c0gk = f_c0gk:    m_f_c90gk = f_c90gk:    m_f_vgk = f_vgk:    m_f_rgk = f_rgk:    m_E_0gmean = E_0gmean:    m_E_0g5 = E_0g5:    m_E_90gmean = E_90gmean:    m_E_90g5 = E_90g5:    m_G_gmean = G_gmean:    m_G_g5 = G_g5:    m_G_rgmean = G_rgmean:    m_G_rg5 = G_rg5:    m_rho_gk = rho_gk:    m_rho_gmean = rho_gmean
End Sub

Friend Sub NewC(other As Holz)
    With other
        If .Holzklasse = BSH_GLc Then
            'NewBSHGLc .Biegungfmk, .ZugInFaserRift0k, .ZugRechtwFaserRift90k, .DruckInFaserRifc0k, .DruckRechtwFaserRifc90k, .
        Else
            Me.New_ .Holzklasse, .Biegungfmk, .ZugInFaserRift0k, .EModulE0mean, .Dichte
        End If
    End With
End Sub

Public Function Clone() As Holz
    Set Clone = New Holz: Clone.NewC Me
End Function

Public Property Get EModul() As Double
    EModul = Base.EModul 'Me.EModulE0mean
End Property

Public Property Get GModul() As Double
    GModul = Base.GModul 'Me.GModulGmean
End Property

Public Property Get KModul() As Double 'KompressionsModul K
    'https://de.wikipedia.org/wiki/Kompressionsmodul
    'KModul = Me.EModul / (3 * (1 - 2 * Me.QuerdehnzahlNue))
    KModul = Base.KModul
End Property

Public Property Get QuerdehnzahlNue() As Double
    'QuerdehnzahlNue = 0.2
    QuerdehnzahlNue = Base.nue
End Property

Public Property Get Dichte() As Double
    'Dichte = Me.RohdichteMittelrhomean
    Dichte = Base.Dichte
End Property

Public Property Get Wichte() As Double
    'Wichte = Me.Rohdichterhok * 10
    Wichte = Base.Wichte
End Property

Public Property Get Key() As String
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    Key = "NH-C" & m_f_mk
    Case EHolzKlasse.NH_T:    Key = "NH-T" & m_f_t0k
    Case EHolzKlasse.LH_D:    Key = "LH-D" & m_f_mk
    Case EHolzKlasse.BSH_GLc: Key = "BSH-GL" & m_f_mk & "c"
    Case EHolzKlasse.BSH_GLh: Key = "BSH-GL" & m_f_mk & "h"
    End Select
End Property

Public Property Get Ptr()
    Ptr = ObjPtr(Me)
End Property

Public Property Get Name() As String
    Name = Me.Key
End Property

Public Property Get Norm() As String
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    Norm = "DIN EN 338:2016-07 & DIN EN 384:2022-08"
    Case EHolzKlasse.NH_T:    Norm = "DIN EN 338:2016-07 & DIN EN 384:2022-08"
    Case EHolzKlasse.LH_D:    Norm = "DIN EN 338:2016-07 & DIN EN 384:2022-08"
    Case EHolzKlasse.BSH_GLc: Norm = "DIN EN 14080:2013-09"
    Case EHolzKlasse.BSH_GLh: Norm = "DIN EN 14080:2013-09"
    End Select
End Property

Public Property Get Holzklasse() As EHolzKlasse
    Holzklasse = m_HKl
End Property

Public Property Get IsSortiertMaschinell() As Boolean
    IsSortiertMaschinell = m_IsSortM
End Property
Public Property Let IsSortiertMaschinell(ByVal Value As Boolean)
    m_IsSortM = Value
End Property

Public Property Get IsSortiertTrocken() As Boolean
    IsSortiertTrocken = m_IsSortDG
End Property
Public Property Let IsSortiertTrocken(ByVal Value As Boolean)
    m_IsSortDG = Value
End Property

Public Property Get Biegungfmk() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    Biegungfmk = m_f_mk
    Case EHolzKlasse.NH_T:    Biegungfmk = 3.66 + 1.213 * m_f_t0k
    Case EHolzKlasse.LH_D:    Biegungfmk = m_f_mk
    Case EHolzKlasse.BSH_GLc: Biegungfmk = m_f_mk
    Case EHolzKlasse.BSH_GLh: Biegungfmk = m_f_mk
    End Select
End Property

Public Property Get ZugInFaserRift0k() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    ZugInFaserRift0k = -3.07 + 0.73 * m_f_mk
    Case EHolzKlasse.NH_T:    ZugInFaserRift0k = m_f_t0k
    Case EHolzKlasse.LH_D:    ZugInFaserRift0k = 0.6 * m_f_mk
    Case EHolzKlasse.BSH_GLc: ZugInFaserRift0k = 0.8 * m_f_mk
    Case EHolzKlasse.BSH_GLh: ZugInFaserRift0k = 0.8 * m_f_mk
    End Select
End Property

Public Property Get ZugRechtwFaserRift90k() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    ZugRechtwFaserRift90k = 0.4
    Case EHolzKlasse.NH_T:    ZugRechtwFaserRift90k = 0.4
    Case EHolzKlasse.LH_D:    ZugRechtwFaserRift90k = 0.6
    Case EHolzKlasse.BSH_GLc: ZugRechtwFaserRift90k = 0.5
    Case EHolzKlasse.BSH_GLh: ZugRechtwFaserRift90k = 0.5
    End Select
End Property

Public Property Get DruckInFaserRifc0k() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    DruckInFaserRifc0k = 4.3 * m_f_mk ^ 0.5
    Case EHolzKlasse.NH_T:    DruckInFaserRifc0k = 5.5 * m_f_t0k ^ 0.5
    Case EHolzKlasse.LH_D:    DruckInFaserRifc0k = 4.3 * m_f_mk ^ 0.5
    Case EHolzKlasse.BSH_GLc: DruckInFaserRifc0k = m_f_mk
    Case EHolzKlasse.BSH_GLh: DruckInFaserRifc0k = m_f_mk
    End Select
End Property

Public Property Get DruckRechtwFaserRifc90k() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    DruckRechtwFaserRifc90k = 0.007 * m_rho_k
    Case EHolzKlasse.NH_T:    DruckRechtwFaserRifc90k = 0.007 * m_rho_k
    Case EHolzKlasse.LH_D:    DruckRechtwFaserRifc90k = IIf(m_rho_k < 700, 0.01, 0.015) * m_rho_k
    Case EHolzKlasse.BSH_GLc: DruckRechtwFaserRifc90k = 2.5
    Case EHolzKlasse.BSH_GLh: DruckRechtwFaserRifc90k = 2.5
    End Select
End Property

Public Property Get Schubfvk() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    Schubfvk = IIf(m_f_mk <= 24, 1.6 + 0.1 * m_f_mk, 4#)
    Case EHolzKlasse.NH_T:    Schubfvk = IIf(m_f_mk <= 14, 1.2 + 0.2 * m_f_t0k, 4#)
    Case EHolzKlasse.LH_D:    Schubfvk = IIf(m_f_mk <= 60, 3# + 0.03 * m_f_mk, 5#)
    Case EHolzKlasse.BSH_GLc: Schubfvk = 3.5
    Case EHolzKlasse.BSH_GLh: Schubfvk = 3.5
    End Select
End Property
Public Property Get Schubfrk() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    Schubfrk = Me.Schubfvk
    Case EHolzKlasse.NH_T:    Schubfrk = Me.Schubfvk
    Case EHolzKlasse.LH_D:    Schubfrk = Me.Schubfvk
    Case EHolzKlasse.BSH_GLc: Schubfrk = 1.2
    Case EHolzKlasse.BSH_GLh: Schubfrk = 1.2
    End Select
End Property

Public Property Get EModulE0mean() As Double
    EModulE0mean = m_E0mean
End Property

Public Property Get EModulInFaserRiE0k() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    EModulInFaserRiE0k = 0.67 * m_E0mean
    Case EHolzKlasse.NH_T:    EModulInFaserRiE0k = 0.67 * m_E0mean
    Case EHolzKlasse.LH_D:    EModulInFaserRiE0k = 0.84 * m_E0mean
    Case EHolzKlasse.BSH_GLc: EModulInFaserRiE0k = 1.2
    Case EHolzKlasse.BSH_GLh: EModulInFaserRiE0k = 1.2
    End Select
End Property

Public Property Get EModulRechtwFaserRiE90mean() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    EModulRechtwFaserRiE90mean = m_E0mean / 30
    Case EHolzKlasse.NH_T:    EModulRechtwFaserRiE90mean = m_E0mean / 30
    Case EHolzKlasse.LH_D:    EModulRechtwFaserRiE90mean = m_E0mean / 15
    Case EHolzKlasse.BSH_GLc: EModulRechtwFaserRiE90mean = 300
    Case EHolzKlasse.BSH_GLh: EModulRechtwFaserRiE90mean = 300
    End Select
End Property

Public Property Get GModulGmean() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    GModulGmean = Me.EModulE0mean / 16
    Case EHolzKlasse.NH_T:    GModulGmean = Me.EModulE0mean / 16
    Case EHolzKlasse.LH_D:    GModulGmean = Me.EModulE0mean / 16
    Case EHolzKlasse.BSH_GLc: GModulGmean = 650
    Case EHolzKlasse.BSH_GLh: GModulGmean = 650
    End Select
End Property

Public Property Get GModulGrmean() As Double
    Select Case m_HKl
    Case EHolzKlasse.NH_C:    GModulGrmean = Me.GModulGmean / 10
    Case EHolzKlasse.NH_T:    GModulGrmean = Me.GModulGmean / 10
    Case EHolzKlasse.LH_D:    GModulGrmean = Me.GModulGmean / 10
    Case EHolzKlasse.BSH_GLc: GModulGrmean = 65
    Case EHolzKlasse.BSH_GLh: GModulGrmean = 65
    End Select
End Property

Public Property Get Rohdichterhok() As Double
    Rohdichterhok = m_rho_k ' m_rho_u * (1 - 0.005 * (m_u - m_u_ref))
End Property

Public Property Get RohdichteMittelrhomean() As Double
    RohdichteMittelrhomean = m_rho_k * 1.2
End Property

'Public Property Get EModul() As Double
'    EModul = Me.EModulE0mean
'End Property
'
'Public Property Get GModul() As Double
'    GModul = Me.GModulGmean
'End Property
'
'Public Property Get KModul() As Double 'KompressionsModul K
'    'https://de.wikipedia.org/wiki/Kompressionsmodul
'    KModul = Me.EModul / (3 * (1 - 2 * Me.QuerdehnzahlNue))
'End Property
'
'Public Property Get QuerdehnzahlNue() As Double
'    QuerdehnzahlNue = 0.2
'End Property
'
'Public Property Get Dichte() As Double
'    Dichte = Me.RohdichteMittelrhomean
'End Property
'
'Public Property Get Wichte() As Double
'    Wichte = Me.Rohdichterhok * 10
'End Property

Public Function ToStr(Optional ByVal isLong As Boolean = False) As String
    Dim s As String: s = Me.Key
    If Not isLong Then ToStr = s: Exit Function
    s = s & vbCrLf
    s = s & "Norm: " & Me.Norm & vbCrLf
    s = s & "f_mk     [N/mm2]: " & Format(Me.Biegungfmk, "0.0") & vbCrLf
    s = s & "f_t0k    [N/mm2]: " & Format(Me.ZugInFaserRift0k, "0.0") & vbCrLf
    s = s & "f_t90k   [N/mm2]: " & Format(Me.ZugRechtwFaserRift90k, "0.0") & vbCrLf
    s = s & "f_c0k    [N/mm2]: " & Format(Me.DruckInFaserRifc0k, "0") & vbCrLf
    s = s & "f_c90k   [N/mm2]: " & Format(Me.DruckRechtwFaserRifc90k, "0.0") & vbCrLf
    s = s & "f_vk     [N/mm2]: " & Format(Me.Schubfvk, "0.0") & vbCrLf
    
    s = s & "E_m0mean [N/mm2]: " & Format(Me.EModulE0mean, "0") & vbCrLf
    s = s & "E_m0k    [N/mm2]: " & Format(Me.EModulInFaserRiE0k, "0") & vbCrLf
    s = s & "E_m90mean[N/mm2]: " & Format(Me.EModulRechtwFaserRiE90mean, "0") & vbCrLf
    s = s & "G_mean   [N/mm2]: " & Format(Me.GModulGmean, "0") & vbCrLf
    
    s = s & "rho_k    [kg/m3]: " & Format(Me.Rohdichterhok, "0") & vbCrLf
    s = s & "rho_mean [kg/m3]: " & Format(Me.RohdichteMittelrhomean, "0") & vbCrLf
    ToStr = s
End Function

' v ' ############################## ' v '    Implements MaterialMC    ' v ' ############################## ' v '
Private Function MaterialMC_Clone() As MaterialMC
    Set Clone = Me.Clone ' New MaterialMC: Clone.NewC Me
End Function

Private Sub MaterialMC_NewC(other As MaterialMC)
    Base.NewC other
End Sub

Private Property Get MaterialMC_Key() As String
    MaterialMC_Key = Me.Key
End Property

Private Property Get MaterialMC_Name() As String
    MaterialMC_Name = Me.Name
End Property

Private Property Get MaterialMC_Norm() As String
    MaterialMC_Norm = Me.Norm
End Property

Private Property Get MaterialMC_EModul() As Double
    MaterialMC_EModul = Me.EModul
End Property

Private Property Get MaterialMC_GModul() As Double
    MaterialMC_GModul = Me.GModul
End Property

Private Property Get MaterialMC_KModul() As Double
    MaterialMC_KModul = Me.KModul
End Property

Private Property Get MaterialMC_Nue() As Double
    MaterialMC_Nue = Me.QuerdehnzahlNue
End Property

Private Property Get MaterialMC_Ptr() As Variant
    MaterialMC_Ptr = Me.Ptr
End Property

Private Sub MaterialMC_SetParams(Optional EModul As Variant, Optional GModul As Variant, Optional KModul As Variant, Optional nue As Variant, Optional DichteRho As Variant, Optional WichteGam As Variant, Optional Name As Variant, Optional Norm As Variant)
    Base.SetParams EModul, GModul, KModul, nue, DichteRho, WichteGam, Name, Norm
End Sub

Private Property Get MaterialMC_Dichte() As Double
    MaterialMC_Dichte = Me.Dichte
End Property

Private Property Get MaterialMC_Wichte() As Double
    MaterialMC_Wichte = Me.Wichte
End Property

Private Function MaterialMC_ToStr(Optional ByVal isLong As Boolean = False) As String
    MaterialMC_ToStr = Me.ToStr(isLong)
End Function



