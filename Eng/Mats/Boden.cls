VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Boden"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Klasse kapselt alle Eingenschaften des Materials Boden nach "DIN EN 1997": Unbewehrt, Stahlbeton, Leichtbeton, Normalbeton (Schwerbeton)
Implements MaterialMC 'für FE und elastische Berechnung
Public Enum EBodenHauptbestandteil
    bhbt_None = 0
    bhbt_Kies = &H1
    bhbt_GrobKies = &H2
    bhbt_FeinKies = &H4
    bhbt_Sand = &H10
    bhbt_GrobSand = &H20
    bhbt_FeinSand = &H40
    bhbt_Schluff = &H100
    bhbt_Ton = &H200
    bhbt_Humus = &H400
    bhbt_Fels = &H800
End Enum
Public Enum EBodenNebenbestandteil
    bnbt_none = 0
    bnbt_kiesig = &H1&
    bnbt_grobkiesig = &H4&
    bnbt_feinkiesig = &H10&
    bnbt_sandig = &H40&
    bnbt_grobsandig = &H100&
    bnbt_feinsandig = &H400&
    bnbt_schluffig = &H1000&
    bnbt_tonig = &H4000&
    bnbt_humoes = &H4000&
    bnbt_felsig = &H100000
End Enum
Public Enum EBodenNebenAnteil
    bnat_none = 0
    bnat_leicht_kiesig = &H1&       '&H1
    bnat_stark_kiesig = &H2&        '&H2
    bnat_leicht_grobkiesig = &H4&   '&H4
    bnat_stark_grobkiesig = &H8&    '&H8
    bnat_leicht_feinkiesig = &H10&  '&H10
    bnat_stark_feinkiesig = &H20&   '&H20
    bnat_leicht_sandig = &H40&      '&H40
    bnat_stark_sandig = &H80&       '&H80
    bnat_leicht_grobsandig = &H100& '&H100
    bnat_stark_grobsandig = &H200&  '&H200
    bnat_leicht_feinsandig = &H400& '&H400
    bnat_stark_feinsandig = &H800&  '&H800
    bnat_leicht_schluffig = &H1000& '&H1000
    bnat_stark_schluffig = &H2000&  '&H2000
    bnat_leicht_tonig = &H4000&     '&H4000
    bnat_stark_tonig = &H8000&      '&H8000
    bnat_leicht_humoes = &H10000    '&H10000
    bnat_stark_humoes = &H20000     '&H20000
    bnat_leicht_felsig = &H40000    '&H40000
    bnat_stark_felsig = &H80000     '&H80000
End Enum
Public Enum EBodenKonsistenz
    bktz_none = 0
    bktz_locker
    bktz_locker_mitteldicht 'locker bis mitteldicht
    bktz_mitteldicht
    bktz_mitteldicht_dicht
    bktz_dicht
    bktz_dicht_sehrdicht
    bktz_sehrdicht
    bktz_breiig
    bktz_breiig_weich
    bktz_weich
    bktz_weich_steif
    bktz_steif
    bktz_steif_halbfest
    bktz_halbfest
    bktz_halbfest_fest
    bktz_fest
End Enum
Public Enum EBodenStufung
    bstf_none = 0
    bstf_enggestuft
    bstf_weitgestuft
End Enum
Private m_BHBT      As EBodenHauptbestandteil
Private m_BNBT      As EBodenNebenbestandteil
Private m_BNAT      As EBodenNebenAnteil
Private m_BKTZ      As EBodenKonsistenz
Private m_BSTF      As EBodenStufung
Private m_Name      As String
Private m_Norm      As String
Private m_HomogenB  As String 'A, B, C ...

Private m_phi_k     As MatBereich 'Reibungswinkel
'Private m_phi_k     As Double 'Reibungswinkel
'Private m_phi_k_von As Double
'Private m_phi_k_bis As Double

Private m_alp       As Double 'Winkel der Wand zur Vertikalen 'dies ist zwar Eigenschaft der Wand aber kann hier trotzdem definiert werden, "der Vollständigkeit halber"
Private m_bet       As Double 'Böschungswinkel der Schicht
Private m_del       As Double 'Wandreibungswinkel

Private m_c_k       As MatBereich 'Kohäsion, cohesion
'Private m_c_k       As Double 'Kohäsion, cohesion
'Private m_c_k_von   As Double 'Kohäsion, cohesion
'Private m_c_k_bis   As Double 'Kohäsion, cohesion

Private m_cu_k      As MatBereich 'undränierte Kohäsion
'Private m_cu_k      As Double
'Private m_cu_k_von  As Double
'Private m_cu_k_bis  As Double

Private m_Es_k      As MatBereich 'Steifemodul, Oedometer-Modul, ödometrischer Modul
'Private m_Es_k      As Double
'Private m_Es_k_von  As Double
'Private m_Es_k_bis  As Double

Private m_gam       As MatBereich 'Wichte des Wassergesättigten Bodens 'ist auch in Base
'Private m_gam       As Double
'Private m_gam_von   As Double
'Private m_gam_bis   As Double

Private m_gam_ua    As MatBereich ' gam_ua = gam' = Wichte unter Auftrieb '=gam-10 falls nicht anders angegeben
'Private m_gam_ua    As Double
'Private m_gam_uavon As Double
'Private m_gam_uabis As Double

Private m_k         As MatBereich 'Wasserdurchlässigkeitsgeschwindigkeit
'Private m_k         As Double 'Wasserdurchlässigkeitsgeschwindigkeit
'Private m_k_von     As Double
'Private m_k_bis     As Double

Private m_ks        As MatBereich 'Bettungsmodul

Private m_qc        As MatBereich 'Spitzendruck der SP-Sonde ' = proportional zur Schlagzahl n-10 der DPH
'Private m_qc        As Double
'Private m_qc_von    As Double
'Private m_qc_bis    As Double

'elastic Parameters
'Private m_E    As Double
'Private m_nue  As Double
'Private m_G    As Double
'Private m_K    As Double
Private Base As MaterialMC

Friend Sub New_(Name As String, Homogenbereich As String, Hauptbestandteil As EBodenHauptbestandteil, Nebenbestandteil As EBodenNebenbestandteil, NebenAnteil As EBodenNebenAnteil, Konsistenz As EBodenKonsistenz, Stufung As EBodenStufung, _
                phi_k_deg As MatBereich, alp_deg As Double, bet_deg As Double, del_deg As Double, c_k As MatBereich, cu_k As MatBereich, Es_k As MatBereich, gam As MatBereich, gam_ua As MatBereich, k_wasser As MatBereich, ks_bettung As MatBereich, qc_spitzendruck As MatBereich, _
                EModul As Double, GModul As Double, KModul As Double, Nue As Double, Dichte As Double)
    m_Name = Name: m_Norm = "DIN EN 1997-1": m_HomogenB = Homogenbereich: m_BHBT = Hauptbestandteil: m_BNBT = Nebenbestandteil: m_BNAT = NebenAnteil: m_BKTZ = Konsistenz
    Set m_phi_k = phi_k_deg: m_alp = alp_deg: m_bet = bet_deg: m_del = del_deg: Set m_c_k = c_k: Set m_cu_k = cu_k: Set m_Es_k = Es_k: Set m_gam = gam: Set m_gam_ua = gam_ua: Set m_k = k_wasser: Set m_ks = ks_bettung: Set m_qc = qc_spitzendruck
    'Berechnung des E-Moduls aus dem Bettungsmodul: E = E_b *(1+nue)*(1-2nue)/(nue*(1-nue))
    If EModul = 0 Then EModul = m_Es_k.Value / (1 + Nue)
    Set Base = MNew.MaterialMC(EModul, GModul, KModul, Nue, Dichte, m_gam.Value, m_Name, m_Norm)
End Sub

Public Sub NewC(other As Boden)
    With other
        m_BHBT = .Hauptbestandteil
        m_BNBT = .Nebenbestandteil
        m_BNAT = .NebenAnteil
        m_BKTZ = .Konsistenz

        m_Name = .Name
        m_Norm = .Norm
        m_HomogenB = .Homogenbereich

        Set m_phi_k = .ReibungswinkelPhiK.Clone
        
        m_alp = .WandwinkelAlpDeg
        m_bet = .BoeschungswinkelBetDeg
        m_del = .WandreibungswinkelDelDeg
        Set m_c_k = .KohaesionC.Clone
        Set m_cu_k = .KohaesionUndrainiertCU.Clone
        Set m_Es_k = .SteifemodulEs.Clone
        Set m_gam = .WichteWassergesättigtGam.Clone      ' Wichte des Wassergesättigten Bodens 'ist auch in Base
        Set m_gam_ua = .WichteUnterAuftriebGamUA.Clone   ' gam_ua = gam' = Wichte unter Auftrieb '=gam-10 falls nicht anders angegeben
        Set m_k = .Wasserdurchlässigkeit.Clone           ' Wasserdurchlässigkeit
        Set m_ks = .Bettungsmodul.Clone                  ' Bettungsmodul
        Set m_qc = .Spitzendruck.Clone                   ' Spitzendruck-Wert der SPS-Sonde ' = proportional zur Schlagzahl n-10 der DPH
        
        Set Base = MNew.MaterialMC(.EModul, .GModul, .KModul, .QuerdehnzahlNue, .Dichte, .Wichte, .Name, .Norm)
    End With
End Sub

Public Function Clone() As Boden
    Set Clone = New Boden: Clone.NewC Me
End Function

Public Property Get Key() As String
    Key = m_Name
End Property

Public Property Get Ptr()
    Ptr = ObjPtr(Me)
End Property

Public Property Get Name() As String
    Name = m_Name
End Property

Public Property Get Norm() As String
    Norm = m_Norm
End Property

Public Property Get Homogenbereich() As String
    Homogenbereich = m_HomogenB 'A, B, C or whatever
End Property

Public Property Get Hauptbestandteil() As EBodenHauptbestandteil
    Hauptbestandteil = m_BHBT
End Property

Public Property Get Nebenbestandteil() As EBodenNebenbestandteil
    Nebenbestandteil = m_BNBT
End Property

Public Property Get NebenAnteil() As EBodenNebenAnteil
    NebenAnteil = m_BNAT
End Property

Public Property Get Konsistenz() As EBodenKonsistenz
    Konsistenz = m_BKTZ
End Property

Public Property Get ReibungswinkelPhiK() As MatBereich
    Set ReibungswinkelPhiK = m_phi_k
End Property

Public Property Get WandwinkelAlpDeg() As Double
    WandwinkelAlpDeg = m_alp
End Property
Public Property Let WandwinkelAlpDeg(ByVal Value As Double)
    m_alp = Value
End Property

Public Property Get BoeschungswinkelBetDeg() As Double
    BoeschungswinkelBetDeg = m_bet
End Property
Public Property Let BoeschungswinkelBetDeg(ByVal Value As Double)
    m_bet = Value
End Property

Public Property Get WandreibungswinkelDelDeg() As Double
    WandreibungswinkelDelDeg = m_del
End Property
Public Property Let WandreibungswinkelDelDeg(ByVal Value As Double)
    m_del = Value
End Property

Public Property Get KohaesionC() As MatBereich
    Set KohaesionC = m_c_k
End Property

Public Property Get KohaesionUndrainiertCU() As MatBereich
    Set KohaesionUndrainiertCU = m_cu_k
End Property

Public Property Get SteifemodulEs() As MatBereich
    Set SteifemodulEs = m_Es_k
End Property

Public Property Get WichteWassergesättigtGam() As MatBereich
    Set WichteWassergesättigtGam = m_gam
End Property

Public Property Get WichteUnterAuftriebGamUA() As MatBereich
    Set WichteUnterAuftriebGamUA = m_gam_ua
End Property

Public Property Get Wasserdurchlässigkeit() As MatBereich
    Wasserdurchlässigkeit = m_k
End Property

Public Property Get Bettungsmodul() As MatBereich
    Set Bettungsmodul = m_ks
End Property

Public Property Get Spitzendruck() As MatBereich
    Set Spitzendruck = m_qc
End Property

Public Property Get Bezeichnung() As String
    Dim s1 As String: s1 = EBodenHauptbestandteil_ToStr(m_BHBT, m_BNAT)
    Dim s2 As String: s2 = EBodenNebenbestandteile_ToStr(m_BNBT, m_BNAT)
    Dim s3 As String: s3 = EBodenKonsistenz_ToStr(m_BKTZ)
    If Len(s1) Then s1 = s1 & IIf(Len(s2), ", " & s2, "")
    If Len(s1) Then s1 = s1 & IIf(Len(s3), ", " & s3, "")
    Bezeichnung = s1
End Property

Private Function EBodenHauptbestandteil_ToStr(e1 As EBodenHauptbestandteil, e2 As EBodenNebenAnteil) As String
    Dim s As String
    Select Case e1
    Case EBodenHauptbestandteil.bhbt_None:     Exit Function
    Case EBodenHauptbestandteil.bhbt_Kies:     s = "G"  ' "Kies"
    Case EBodenHauptbestandteil.bhbt_GrobKies: s = "gG" ' "GrobKies"
    Case EBodenHauptbestandteil.bhbt_FeinKies: s = "fG" ' "FeinKies"
    Case EBodenHauptbestandteil.bhbt_Sand:     s = "S"  ' "Sand"
    Case EBodenHauptbestandteil.bhbt_GrobSand: s = "gS" ' "GrobSand"
    Case EBodenHauptbestandteil.bhbt_FeinSand: s = "fS" ' "FeinSand"
    Case EBodenHauptbestandteil.bhbt_Schluff:  s = "U"  ' "Schluff"
    Case EBodenHauptbestandteil.bhbt_Ton:      s = "T"  ' "Ton"
    Case EBodenHauptbestandteil.bhbt_Humus:    s = "H"  ' "Humus"
    Case EBodenHauptbestandteil.bhbt_Fels:     s = "F"  ' "Fels"
    End Select
    s = s & ", " & EBodenNebenAnteil_ToStr(e2)
    EBodenHauptbestandteil_ToStr = s
End Function

Private Function EBodenNebenbestandteile_ToStr(ByVal e1 As EBodenNebenbestandteil, e2 As EBodenNebenAnteil) As String
    Dim s As String, s1 As String
    If BNBTL(e1, EBodenNebenbestandteil.bnbt_kiesig, e2, EBodenNebenAnteil.bnat_leicht_kiesig, EBodenNebenAnteil.bnat_stark_kiesig, s1) Then s = s & IIf(Len(s), ", ", "") & s1
    If BNBTL(e1, EBodenNebenbestandteil.bnbt_grobkiesig, e2, EBodenNebenAnteil.bnat_leicht_grobkiesig, EBodenNebenAnteil.bnat_stark_grobkiesig, s1) Then s = s & IIf(Len(s), ", ", "") & s1
    If BNBTL(e1, EBodenNebenbestandteil.bnbt_feinkiesig, e2, EBodenNebenAnteil.bnat_leicht_feinkiesig, EBodenNebenAnteil.bnat_stark_feinkiesig, s1) Then s = s & IIf(Len(s), ", ", "") & s1
    If BNBTL(e1, EBodenNebenbestandteil.bnbt_sandig, e2, EBodenNebenAnteil.bnat_leicht_sandig, EBodenNebenAnteil.bnat_stark_sandig, s1) Then s = s & IIf(Len(s), ", ", "") & s1
    If BNBTL(e1, EBodenNebenbestandteil.bnbt_grobsandig, e2, EBodenNebenAnteil.bnat_leicht_grobsandig, EBodenNebenAnteil.bnat_stark_grobsandig, s1) Then s = s & IIf(Len(s), ", ", "") & s1
    If BNBTL(e1, EBodenNebenbestandteil.bnbt_feinsandig, e2, EBodenNebenAnteil.bnat_leicht_feinsandig, EBodenNebenAnteil.bnat_stark_feinsandig, s1) Then s = s & IIf(Len(s), ", ", "") & s1
    If BNBTL(e1, EBodenNebenbestandteil.bnbt_schluffig, e2, EBodenNebenAnteil.bnat_leicht_schluffig, EBodenNebenAnteil.bnat_stark_schluffig, s1) Then s = s & IIf(Len(s), ", ", "") & s1
    If BNBTL(e1, EBodenNebenbestandteil.bnbt_tonig, e2, EBodenNebenAnteil.bnat_leicht_tonig, EBodenNebenAnteil.bnat_stark_tonig, s1) Then s = s & IIf(Len(s), ", ", "") & s1
    If BNBTL(e1, EBodenNebenbestandteil.bnbt_felsig, e2, EBodenNebenAnteil.bnat_leicht_felsig, EBodenNebenAnteil.bnat_stark_felsig, s1) Then s = s & IIf(Len(s), ", ", "") & s1
    If BNBTL(e1, EBodenNebenbestandteil.bnbt_humoes, e2, EBodenNebenAnteil.bnat_leicht_humoes, EBodenNebenAnteil.bnat_stark_humoes, s1) Then s = s & IIf(Len(s), ", ", "") & s1
    EBodenNebenbestandteile_ToStr = s
End Function

Private Function BNBTL(this1_inout As EBodenNebenbestandteil, ByVal e1 As EBodenNebenbestandteil, _
                       this2_inout As EBodenNebenAnteil, ByVal e2 As EBodenNebenAnteil, ByVal e3 As EBodenNebenAnteil, s_out As String) As Boolean
    Dim s As String
    If (this1_inout And e1) = e1 Then
        's = s & IIf(Len(s), ", ", "") & EBodenNebenbestandteil_ToStr(e1)
        s = s & EBodenNebenbestandteil_ToStr(e1)
        this1_inout = this1_inout Xor e1
    End If
    If (this2_inout And e2) = e2 Then
        's = s & IIf(Len(s), ", ", "") & EBodenNebenAnteil_ToStr(e2)
        s = s & EBodenNebenAnteil_ToStr(e2)
        this2_inout = this2_inout Xor e2
    ElseIf (this2_inout And e3) = e3 Then
        's = s & IIf(Len(s), ", ", "") & EBodenNebenAnteil_ToStr(e3)
        s = s & EBodenNebenAnteil_ToStr(e3)
        this2_inout = this2_inout Xor e3
    End If
    s_out = s
    BNBTL = True
End Function

Private Function EBodenNebenbestandteil_ToStr(ByVal e As EBodenNebenbestandteil) As String
    Dim s As String
    Select Case e
    Case EBodenNebenbestandteil.bnbt_none:       Exit Function
    Case EBodenNebenbestandteil.bnbt_kiesig:     s = "g"  ' "kiesig"
    Case EBodenNebenbestandteil.bnbt_grobkiesig: s = "gg" ' "grobkiesig"
    Case EBodenNebenbestandteil.bnbt_feinkiesig: s = "fg" ' "feinkiesig"
    Case EBodenNebenbestandteil.bnbt_sandig:     s = "s"  ' "sandig"
    Case EBodenNebenbestandteil.bnbt_grobsandig: s = "gs" ' "grobsandig"
    Case EBodenNebenbestandteil.bnbt_feinsandig: s = "fs" ' "feinsandig"
    Case EBodenNebenbestandteil.bnbt_schluffig:  s = "u"  ' "schluffig"
    Case EBodenNebenbestandteil.bnbt_tonig:      s = "t"  ' "tonig"
    Case EBodenNebenbestandteil.bnbt_humoes:     s = "h"  ' "humoes"
    Case EBodenNebenbestandteil.bnbt_felsig:     s = "f"  ' "felsig"
    End Select
    EBodenNebenbestandteil_ToStr = s
End Function

Private Function EBodenNebenAnteil_ToStr(e As EBodenNebenAnteil) As String
    Dim s As String
    Select Case e
    Case EBodenNebenAnteil.bnat_none: Exit Function
    Case EBodenNebenAnteil.bnat_leicht_kiesig:     s = "g'"  ' "leicht kiesig"     ' , g'
    Case EBodenNebenAnteil.bnat_stark_kiesig:      s = "g*"  ' "stark kiesig"      ' , g*
    Case EBodenNebenAnteil.bnat_leicht_grobkiesig: s = "gg'" ' "leicht grobkiesig" ' , gg'
    Case EBodenNebenAnteil.bnat_stark_grobkiesig:  s = "gg*" ' "stark grobkiesig"  ' , gg*
    Case EBodenNebenAnteil.bnat_leicht_feinkiesig: s = "fg'" ' "leicht feinkiesig" ' , fg'
    Case EBodenNebenAnteil.bnat_stark_feinkiesig:  s = "fg*" ' "stark feinkiesig"  ' , fg*
    Case EBodenNebenAnteil.bnat_leicht_sandig:     s = "fs'" ' "leicht sandig"     ' , fs'
    Case EBodenNebenAnteil.bnat_stark_sandig:      s = "fs*" ' "stark sandig"      ' , fs*
    Case EBodenNebenAnteil.bnat_leicht_grobsandig: s = "gs'" ' "leicht grobsandig" ' , gs'
    Case EBodenNebenAnteil.bnat_stark_grobsandig:  s = "gs*" ' "stark grobsandig"  ' , gs*
    Case EBodenNebenAnteil.bnat_leicht_feinsandig: s = "fs'" ' "leicht feinsandig" ' , fs'
    Case EBodenNebenAnteil.bnat_stark_feinsandig:  s = "fs*" ' "stark feinsandig"  ' , fs*
    Case EBodenNebenAnteil.bnat_leicht_schluffig:  s = "u'"  ' "leicht schluffig"  ' , u'
    Case EBodenNebenAnteil.bnat_stark_schluffig:   s = "u*"  ' "stark schluffig"   ' , u*
    Case EBodenNebenAnteil.bnat_leicht_tonig:      s = "t'"  ' "leicht tonig"      ' , t'
    Case EBodenNebenAnteil.bnat_stark_tonig:       s = "t*"  ' "stark tonig"       ' , t*
    Case EBodenNebenAnteil.bnat_leicht_humoes:     s = "h'"  ' "leicht humoes"     ' , h'
    Case EBodenNebenAnteil.bnat_stark_humoes:      s = "h*"  ' "stark humoes"      ' , h*
    Case EBodenNebenAnteil.bnat_leicht_felsig:     s = "f'"  ' "leicht felsig"     ' , f'
    Case EBodenNebenAnteil.bnat_stark_felsig:      s = "f*"  ' "stark felsig"      ' , f*
    End Select
    EBodenNebenAnteil_ToStr = s
End Function

Private Function EBodenKonsistenz_ToStr(e As EBodenKonsistenz) As String
    Dim s As String
    Select Case e
    Case EBodenKonsistenz.bktz_none:               Exit Function
    Case EBodenKonsistenz.bktz_locker:             s = "locker"                 ' l
    Case EBodenKonsistenz.bktz_locker_mitteldicht: s = "locker bis mitteldicht" ' l-md
    Case EBodenKonsistenz.bktz_mitteldicht:        s = "mitteldicht"            ' md
    Case EBodenKonsistenz.bktz_mitteldicht_dicht:  s = "mitteldicht bis dicht"  ' md-d
    Case EBodenKonsistenz.bktz_dicht:              s = "dicht"                  ' d
    Case EBodenKonsistenz.bktz_dicht_sehrdicht:    s = "dicht bis sehrdicht"    ' d-sd
    Case EBodenKonsistenz.bktz_sehrdicht:          s = "sehrdicht"              ' sd
    Case EBodenKonsistenz.bktz_breiig:             s = "breiig"                 ' b
    Case EBodenKonsistenz.bktz_breiig_weich:       s = "breiig bis weich"       ' b-w
    Case EBodenKonsistenz.bktz_weich:              s = "weich"                  ' w
    Case EBodenKonsistenz.bktz_weich_steif:        s = "weich bis steif"        ' w-s
    Case EBodenKonsistenz.bktz_steif:              s = "steif"                  ' s
    Case EBodenKonsistenz.bktz_steif_halbfest:     s = "steif bis halbfest"     ' sd-hf
    Case EBodenKonsistenz.bktz_halbfest:           s = "halbfest"               ' hf
    Case EBodenKonsistenz.bktz_halbfest_fest:      s = "halbfest bis fest"      ' hf-f
    Case EBodenKonsistenz.bktz_fest:               s = "fest"                   ' f
    End Select
    EBodenKonsistenz_ToStr = s
End Function

Public Property Get EModul() As Double
    EModul = Base.EModul
End Property

Public Property Get GModul() As Double
    GModul = Base.GModul
End Property

Public Property Get KModul() As Double
    KModul = Base.KModul
End Property

Public Property Get QuerdehnzahlNue() As Double
    QuerdehnzahlNue = Base.Nue
End Property

Public Property Get Wichte() As Double
    Wichte = Base.Wichte
End Property

Public Property Get Dichte() As Double
    Dichte = Base.Dichte
End Property

Public Function ToStr(Optional ByVal isLong As Boolean = False) As String
    Dim s As String: s = Me.Key
    If Not isLong Then Exit Function
    s = s & vbCrLf
    s = s & Me.Bezeichnung & vbCrLf
    s = s & Me.Homogenbereich & vbCrLf
    s = s & Me.ReibungswinkelPhiK & vbCrLf
    s = s & Me.KohaesionC & vbCrLf
    s = s & Me.KohaesionUndrainiertCU & vbCrLf
    s = s & Me.Wichte & vbCrLf
    s = s & Me.Dichte & vbCrLf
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

Public Property Get MaterialMC_Norm() As String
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

Private Sub MaterialMC_SetParams(Optional EModul As Variant, Optional GModul As Variant, Optional KModul As Variant, Optional Nue As Variant, Optional DichteRho As Variant, Optional WichteGam As Variant, Optional Name As Variant, Optional Norm As Variant)
    Base.SetParams EModul, GModul, KModul, Nue, DichteRho, WichteGam, Name, Norm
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




