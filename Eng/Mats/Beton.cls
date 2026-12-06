VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Beton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Klasse kapselt alle Eingenschaften des Materials Beton nach "DIN EN 1992-1-1": Unbewehrt, Stahlbeton, Leichtbeton, Normalbeton (Schwerbeton)
Implements MaterialMC 'für FE und elastische Berechnung
Public Enum EZementTyp
    'DIN EN 197-1 Zement - Teil 1: Zusammensetzung, Anforderungen und Konformitätskriterien von Normalzement
    CEM_1 = &H1&      'CEM I    'reiner Portlandzement
    CEM_2 = &H2&      'CEM II   'Portlandkompositzement (mit Zusätzen siehe S-M)
    CEM_3 = &H3&      'CEM III  'Hochofenzement
    CEM_4 = &H4&      'CEM IV   'Puzzolanzement
    CEM_5 = &H5&      'CEM V    'Kompositzement
    
    CEM_A = &H10&
    CEM_B = &H20&
    CEM_C = &H30&
    
    CEM_S = &H100&    'Hüttensand
    CEM_D = &H200&    'Silikatstaub
    CEM_P = &H400&    'nat. Puzzolan
    CEM_Q = &H800&    'künstl. Puzzolan
    CEM_V = &H1000&   'kieselsäurereiche Flugasche
    CEM_W = &H2000&   'kalkreiche Flugasche
    CEM_T = &H4000&   'gebrannter Schiefer
    CEM_L = &H8000&   'Kalkstein
    CEM_LL = &H10000  'mehr Kalkstein
    CEM_M = &H20000   'alle Hauptbestandteile nöglich
    
    'Druckfestigkeit nach 28 Tage
    'DIN EN 14216: Zement - Zusammensetzung, Anforderungen und Konformitätskriterien von Sonderzement mit sehr niedriger Hydratationswärme
     CEM_225 = &H100000 'Sonderzement mit sehr niedriger Hydratationswärme
    CEM_325L = &H200000 'Gilt nur für Hochofenzement
    CEM_325N = &H300000
    CEM_325R = &H400000
    CEM_425L = &H500000
    CEM_425N = &H600000
    CEM_425R = &H700000
    
    CEM_525L = &H800000
    CEM_525N = &H900000
    CEM_525R = &HA00000
    
End Enum

'Public Enum EZementTyp
'    CEM_425R '(Klasse R)
'    CEM_525N '(Klasse R)
'    CEM_525R '(Klasse R)
'    CEM_325R '(Klasse N)
'    CEM_425N '(Klasse N)
'    CEM_325N '(Klasse S)
'End Enum
Private Base        As MaterialMC
Private m_IsLight   As Boolean 'm_IsLight = False: Normalbeton;              m_IsLight = True: Leichtbeton;
Private m_IsCrack   As Boolean 'm_IsCrack = False: ungerissener Beton;       m_IsCrack = True: gerissener Beton;
Private m_IsUnbew   As Boolean 'm_IsUnbew = False: bewehrter Beton;          m_IsUnbew = True: unbewehrter Beton, für die Wichte
Private m_IsSpann   As Boolean 'm_IsSpann = False: schlaff bew. Normalbeton; m_IsSpann = True: unter Vorspanng bew. Spannbeton;
Private m_IsInFTW   As Boolean 'm_IsInFTW = False: Vorort in Ortbeton;       m_IsInFTW = True: im Fertigteilwerk erstelltes Bauteil
Private m_IsGrund   As Boolean 'm_IsGrund = False: Außergewöhnliche Kombi;   m_IsGrund = True: Grundkombination
Private m_IsLuftP   As Boolean 'm_IsLuftP = False: Ohne Luftporen;           m_IsLuftP = True: Luftporenbeton;

'Alle Werte in [N/mm²] = [MN/m²], bzw Dehnungen in [°/oo] (pro mille)
Private m_f_ck      As Double  'Druckfestigkeit, Zylinder
Private m_f_ck_cube As Double  'Druckfestigkeit, Würfel
Private m_alp_cc    As Double  'Faktor zur Berücksichtigung von Langzeiteinwirkungen
                               'normalerweise 0.85 kann aber auch manchmal variieren
                               'Material-Teilsicherheitsbeiwerte: Grundkombination | Außergewöhnliche Kombination
Private m_gam_C     As Double  'Beton:                                  1.50       |      1.3
Private m_gam_S     As Double  'Betonstahl/Spannstahl:                  1.15       |      1.0
Private Const gam_C_red As Double = 1.35 'im Fertigteilwerk
Private m_gam_Beto  As Double  'Betonwichte: m_IsUnbew = False: 25 kN/m³; m_IsUnbew = True: 23 kN/m³
Private m_CEM       As EZementTyp

Private m_f_yk      As Double 'Betonstahlgüte m_IsSpann=True: m_fyk=1570; m_IsSPann = False: m_fyk=500;
Private m_w         As Double 'Wasseranteil in  l/m³ z.B. m_w=400
Private m_z         As Double 'Zementgehalt in kg/m³ z.B. m_z=200

Private m_TeilVorsp As Double


Private Sub Class_Initialize()
    m_alp_cc = 0.85:    m_gam_C = 1.5
    m_gam_Beto = 25# 'kN/m³
    m_f_yk = 500# 'Betonstahl / Spannstahl
    m_gam_S = 1.15
    m_IsGrund = True
    'm_CEM = CEM_2 Or CEM_B Or CEM_S Or CEM_T Or CEM_325R
    m_CEM = CEM_1
    m_w = 400  'Wasseranteil in  l/m³ z.B. m_w=400
    m_z = 200  'Zementgehalt in kg/m³ z.B. m_z=200
End Sub

Friend Sub New_(f_ck As Double, f_ck_cube As Double, IsLight As Boolean)
    m_f_ck = f_ck: m_f_ck_cube = f_ck_cube: m_IsLight = IsLight
    If m_IsLight Then m_gam_Beto = 16#
    Dim fck As Double: fck = 10
    Dim i As Long
    For i = 1 To 15
        If fck = 25 Then m_TeilVorsp = 13
        If m_f_ck < 25 Then Exit For
        If fck < m_f_ck Then
            m_TeilVorsp = m_TeilVorsp + 2
        End If
        fck = fck + 5
    Next
'    If 12 <= m_f_ck And m_f_ck < 25 Then Exit Sub
'    If 25 <= m_f_ck Then m_TeilVorsp = m_TeilVorsp = 13
'    If 30 <= m_f_ck Then m_TeilVorsp = m_TeilVorsp + 2
'    If 35 <= m_f_ck Then m_TeilVorsp = m_TeilVorsp + 2
'    If 40 <= m_f_ck Then m_TeilVorsp = m_TeilVorsp + 2
'    If 45 <= m_f_ck Then m_TeilVorsp = m_TeilVorsp + 2
'    If 50 <= m_f_ck Then m_TeilVorsp = m_TeilVorsp + 2
'    If 50 <= m_f_ck Then m_TeilVorsp = m_TeilVorsp + 2
'    If 55 <= m_f_ck Then m_TeilVorsp = m_TeilVorsp + 2
'    If 60 <= m_f_ck Then m_TeilVorsp = m_TeilVorsp + 2
'    If 65 <= m_f_ck Then m_TeilVorsp = m_TeilVorsp + 2
    Dim EModul As Double: EModul = GetEModul
    Dim Nue    As Double: If m_IsCrack Then Nue = 0# Else Nue = 0.2
    Dim GModul As Double: 'GModul = 1 / (2 * (1 + nue)) * EModul
    Dim KModul As Double: 'KModul = EModul / (3 * (1 - 2 * nue))
    Dim Wichte As Double: Wichte = m_gam_Beto - IIf(m_IsUnbew, 2, 0)
    Dim Dichte As Double ': Dichte = Wichte * 100
    Set Base = MNew.MaterialMC(EModul, GModul, KModul, Nue, Dichte, Wichte, Me.Name, Me.Norm)
End Sub
'Copy to MNew:
'Public Function Beton(ByVal f_ck As Double, ByVal f_ck_cube As Double, Optional ByVal IsLeichtBeton As Boolean = False) As Beton
'    Set Beton = New Beton: Beton.New_ f_ck, f_ck_cube, IsLeichtBeton
'End Function

Public Function Clone() As Beton
    'Set Clone = New Beton: Clone.NewC Me
End Function

Private Function GetEModul() As Double
    Dim E_cm As Double: E_cm = 22000 * (Me.Druckfestigkeitfcm / 10#) ^ 0.3
    If m_IsLight Then E_cm = E_cm * etaE
    GetEModul = E_cm
End Function

Public Property Get Ptr()
    Ptr = ObjPtr(Me)
End Property

Public Property Get EModulEcm() As Double          ' E-Modul E_cm
    EModulEcm = Base.EModul
End Property

Public Property Get GModul() As Double 'Schubmodul G
    'isotropes Material!
    GModul = Base.GModul ' 1 / (2 * (1 + Me.QuerdehnzahlNue)) * Me.EModulEcm
End Property

Public Property Get KModul() As Double 'KompressionsModul K
    KModul = Base.KModul ' Me.EModulEcm / (3 * (1 - 2 * Me.QuerdehnzahlNue))
End Property

Public Property Get QuerdehnzahlNue() As Double                           ' nue
    QuerdehnzahlNue = Base.Nue
End Property

Public Property Get Dichte() As Double
    Dichte = Base.Dichte
End Property

Public Property Get Wichte() As Double
    'Wichte = m_gam_Beto - IIf(m_IsUnbew, 2, 0)
    Wichte = Base.Wichte
End Property
Public Property Let Wichte(ByVal Value As Double)
    'm_gam_Beto = Value
    Base.Wichte = Value
End Property

Public Property Get IsLeichtBeton() As Boolean
    IsLeichtBeton = m_IsLight
End Property

Public Property Get IsGerissenerBeton() As Boolean
    IsGerissenerBeton = m_IsCrack
End Property
Public Property Let IsGerissenerBeton(ByVal Value As Boolean)
    m_IsCrack = Value
End Property

Public Property Get IsUnbewehrterBeton() As Boolean
    IsUnbewehrterBeton = m_IsUnbew
End Property
Public Property Let IsUnbewehrterBeton(ByVal Value As Boolean)
    m_IsUnbew = Value
End Property

Public Property Get IsSpannBeton() As Boolean
    IsSpannBeton = m_IsSpann
End Property
Public Property Let IsSpannBeton(ByVal Value As Boolean)
    m_IsSpann = Value
    m_f_yk = IIf(m_IsSpann, 1570#, 500#)
End Property

Public Property Get IsInFertigteilwerk() As Boolean
    IsInFertigteilwerk = m_IsInFTW
End Property
Public Property Let IsInFertigteilwerk(ByVal Value As Boolean)
    m_IsInFTW = Value
    SetTSBWMaterials
    'If m_IsInFTW Then m_gam_C = gam_C_red Else
End Property

Public Property Get IsKombiAussergewoehnlich() As Boolean
    IsKombiAussergewoehnlich = Not m_IsGrund
End Property
Public Property Let IsKombiAussergewoehnlich(ByVal Value As Boolean)
    m_IsGrund = Not Value
    SetTSBWMaterials
End Property

Public Property Get IsLuftporenbeton() As Boolean
    IsLuftporenbeton = m_IsLuftP
End Property
Public Property Let IsLuftporenbeton(ByVal Value As Boolean)
    m_IsLuftP = Value
End Property

Private Sub SetTSBWMaterials()
    m_gam_C = IIf(m_IsGrund, IIf(m_IsInFTW, gam_C_red, 1.5), 1.3)
    m_gam_S = IIf(m_IsGrund, 1.15, 1#)
End Sub
Public Property Get Zustand() As Byte
    If m_IsCrack Then Zustand = 2 Else Zustand = 1
End Property
Public Property Let Zustand(ByVal Value As Byte)
    m_IsCrack = IIf(Value = 1, False, True)
End Property

Public Property Get Name() As String
    Name = Me.Key & IIf(m_IsLuftP, "-LP", "")
End Property

Public Property Get Key() As String
    Key = IIf(m_IsLight, "L", "") & "C " & m_f_ck & "/" & m_f_ck_cube  'z.B.: C 25/30
End Property

Public Property Get Norm() As String
    Norm = "DIN EN 1992-1-1:2011-01"
End Property

Public Property Get DruckfestigkeitZylinderfck() As Double 'f_ck
    DruckfestigkeitZylinderfck = m_f_ck
End Property

Public Property Get DruckfestigkeitWuerfelfckcub() As Double 'f_ck,cube
    DruckfestigkeitWuerfelfckcub = m_f_ck_cube
End Property

Public Property Get FaktorLangzeitAlphaCC() As Double 'alp_cc
    FaktorLangzeitAlphaCC = m_alp_cc
End Property
Public Property Let FaktorLangzeitAlphaCC(ByVal Value As Double) 'alp_cc
    m_alp_cc = Value
End Property

Public Property Get Druckfestigkeitfcd() As Double 'f_cd
    Druckfestigkeitfcd = m_alp_cc * m_f_ck / m_gam_C
End Property

Public Property Get Druckfestigkeitfcm() As Double ' f_cm
    Druckfestigkeitfcm = m_f_ck + 8#
End Property

Public Property Get Zugfestigkeitfctm() As Double      ' f_ctm
    Dim f_ctm As Double
    If m_f_ck < 50 Then f_ctm = 0.3 * m_f_ck ^ (2 / 3) Else f_ctm = 2.12 * VBA.Math.Log(1 + (m_f_ck / 10))
    If m_IsLight Then f_ctm = f_ctm * eta1
    Zugfestigkeitfctm = f_ctm
End Property

Public Property Get Zugfestigkeit005() As Double   ' f_ctk0,05
    Zugfestigkeit005 = 0.7 * Me.Zugfestigkeitfctm 'bei Leichtbeton hier kein eta mehr reinrechnen, da bereits in fctm enthalten
End Property
Public Property Get Zugfestigkeit095() As Double   ' f_ctk0,95
    Zugfestigkeit095 = 1.3 * Me.Zugfestigkeitfctm
End Property

Public Property Get EModulEcmT(ByVal t_days As Double) As Double          'E_cm(t)
    EModulEcmT = (Me.DruckfestigkeitfcmT(t_days) / Me.Druckfestigkeitfcm) ^ 0.3 * Me.EModulEcm
End Property

Public Property Get DruckfestigkeitfcmT(ByVal t_days As Double) As Double 'f_cm(t)
    DruckfestigkeitfcmT = BetaCcT(t_days) * Me.Druckfestigkeitfcm
End Property

Private Function BetaCcT(ByVal t_days As Double) As Double                'bet_cc(t)
    BetaCcT = VBA.Math.Exp(BeiwertS * (1 - VBA.Math.Sqr(287 / t_days)))
End Function

Private Function DruckfestigkeitZylinderT(ByVal t_days As Double) As Double
    If t_days < 3 Then Exit Function
    If t_days < 28 Then DruckfestigkeitZylinderT = Me.DruckfestigkeitfcmT(t_days) - 8 Else DruckfestigkeitZylinderT = Me.DruckfestigkeitZylinderfck
End Function

Private Function BeiwertS() As Double
    If m_CEM And EZementTyp.CEM_425R Or _
       m_CEM And EZementTyp.CEM_525N Or _
       m_CEM And EZementTyp.CEM_525R Then BeiwertS = 0.2: Exit Function
    
    If m_CEM And EZementTyp.CEM_325R Or _
       m_CEM And EZementTyp.CEM_425N Then BeiwertS = 0.25: Exit Function
    
    If m_CEM And EZementTyp.CEM_325N Then BeiwertS = 0.38: Exit Function
                                            
                                          BeiwertS = 0.4
'    Select Case m_CEM
'    Case EZementTyp.CEM_425R, EZementTyp.CEM_525N, EZementTyp.CEM_525R: BeiwertS = 0.2  '(Klasse R)
'    Case EZementTyp.CEM_325R, EZementTyp.CEM_425N:                      BeiwertS = 0.25 '(Klasse N)
'    Case EZementTyp.CEM_325N:                                           BeiwertS = 0.38 '(Klasse S)
'    Case Else: BeiwertS = 0.2
'    End Select
End Function

Private Function ZugfestigkeitfctmT(ByVal t_days As Double) As Double
    Dim alp As Double: If t_days < 28 Then alp = 1 Else alp = 2 / 3
    ZugfestigkeitfctmT = (BetaCcT(t_days)) ^ alp * Me.Zugfestigkeitfctm
End Function

Private Function Max(V1, V2)
    If V1 < V2 Then Max = V2 Else Max = V1
End Function
Private Function Min(V1, V2)
    If V1 < V2 Then Min = V1 Else Min = V2
End Function

Public Property Get DehnungEPSc1() As Double       ' eps_c1
    DehnungEPSc1 = Min(0.7 * Me.Druckfestigkeitfcm ^ 0.31, 2.8)
End Property
Public Property Get DehnungEPScu1() As Double      ' eps_cu1
    If m_f_ck <= 50 Then DehnungEPScu1 = 3.5 Else DehnungEPScu1 = 2.8 + 27 * ((98 - Me.Druckfestigkeitfcm) / 100) ^ 4
End Property
Public Property Get DehnungEPSc2() As Double       ' eps_c2
    If m_f_ck <= 50 Then DehnungEPSc2 = 2# Else DehnungEPSc2 = 2# + 0.085 * (m_f_ck - 50) ^ 0.53
End Property
Public Property Get DehnungEPScu2() As Double      ' eps_cu2
    If m_f_ck <= 50 Then DehnungEPScu2 = 3.5 Else DehnungEPScu2 = 2.6 + 35 * ((90 - m_f_ck) / 100) ^ 4
End Property
Public Property Get DehnungEPSc3() As Double       ' eps_c3
    If m_f_ck <= 50 Then DehnungEPSc3 = 1.75 Else DehnungEPSc3 = 1.75 + 0.55 * ((m_f_ck - 50) / 40)
End Property
Public Property Get DehnungEPScu3() As Double      ' eps_cu3
    If m_f_ck <= 50 Then DehnungEPScu3 = 3.5 Else DehnungEPScu3 = 2.6 + 35 * ((90 - m_f_ck) / 100) ^ 4
End Property

Public Property Get ExponentN() As Double
    If m_f_ck <= 50 Then ExponentN = 2 Else ExponentN = 1.4 + 23.4 * ((90 - m_f_ck) / 100) ^ 4
End Property

Public Property Get Waermedehnzahl() As Double 'alp_T
    Dim a As Double: If m_IsLight Then a = 8 Else a = 10
    Waermedehnzahl = a * 10 ^ -6  '1/K
End Property

Private Function eta() As Double
    If m_IsLight Then eta = (m_gam_Beto * 100 / 2200) Else eta = 1
End Function
Private Function eta1() As Double
    If m_IsLight Then eta1 = 0.4 + 0.6 * eta Else eta1 = 1
End Function
Private Function etaE() As Double
    If m_IsLight Then etaE = eta ^ 2 Else etaE = 1
End Function

'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Public Enum EZementTyp
'    CEM_1 = &H1&      'CEM I    'reiner Portlandzement
'    CEM_2 = &H2&      'CEM II   'Portlandzement mit Zusätzen siehe S-M
'    CEM_3 = &H3&      'CEM III  'Hochofenzement
'    CEM_4 = &H4&      'CEM IV   'Puzzolanzement
'    CEM_5 = &H5&      'CEM V    'Kompositzement
'
'    CEM_A = &H10&
'    CEM_B = &H20&
'    CEM_C = &H30&
'
'    CEM_S =    &H100    'Hüttensand
'    CEM_D =    &H200    'Silikatstaub
'    CEM_P =    &H400    'nat. Puzzolan
'    CEM_Q =   &H800    'künstl. Puzzolan
'    CEM_V =   &H1000   'kieselsäurereiche Flugasche
'    CEM_W =   &H2000   'kalkreiche Flugasche
'    CEM_T =   &H4000   'gebrannter Schiefer
'    CEM_L =   &H8000   'Kalkstein
'    CEM_LL = &H10000  'mehr Kalkstein
'    CEM_M =  &H20000   'alle Hauptbestandteile nöglich
'
'    'Druckfestigkeit nach 28 Tage
'     CEM_225 = &H100000 'Sonderzement mit sehr niedriger Hydratationswärme
'    CEM_325L = &H200000 'Gilt nur für Hochofenzement
'    CEM_325N = &H300000
'    CEM_325R = &H400000
'    CEM_425L = &H500000
'    CEM_425N = &H600000
'    CEM_425R = &H700000
'
'    CEM_525L = &H800000
'    CEM_525N = &H900000
'    CEM_525R = &HA00000
'
'End Enum

'    m_CEM = CEM_2 Or CEM_B Or CEM_T Or CEM_325R
'CEM II/B-T 32.5R

Private Function Zement_ToStr(e As EZementTyp) As String
    Dim s As String: s = "CEM "
    Dim c As Long
    c = m_CEM And &HF&
    Select Case c
    Case EZementTyp.CEM_1: s = s & "I"
    Case EZementTyp.CEM_2: s = s & "II"
    Case EZementTyp.CEM_3: s = s & "III"
    Case EZementTyp.CEM_4: s = s & "IV"
    Case EZementTyp.CEM_5: s = s & "V"
    End Select
    
    c = m_CEM And &HF0&
    Select Case c
    Case EZementTyp.CEM_A: s = s & "/A"
    Case EZementTyp.CEM_B: s = s & "/B"
    Case EZementTyp.CEM_C: s = s & "/C"
    End Select
    
    c = m_CEM And &HFFF00
    If c Then s = s & "-"
    If c And EZementTyp.CEM_S Then c = c - EZementTyp.CEM_S: s = s & "S" & IIf(EZementTyp.CEM_S < c, ",", "")
    If c And EZementTyp.CEM_D Then c = c - EZementTyp.CEM_D: s = s & "D" & IIf(EZementTyp.CEM_D < c, ",", "")
    If c And EZementTyp.CEM_P Then c = c - EZementTyp.CEM_P: s = s & "P" & IIf(EZementTyp.CEM_P < c, ",", "")
    If c And EZementTyp.CEM_Q Then c = c - EZementTyp.CEM_Q: s = s & "Q" & IIf(EZementTyp.CEM_Q < c, ",", "")
    If c And EZementTyp.CEM_V Then c = c - EZementTyp.CEM_V: s = s & "V" & IIf(EZementTyp.CEM_V < c, ",", "")
    If c And EZementTyp.CEM_W Then c = c - EZementTyp.CEM_W: s = s & "W" & IIf(EZementTyp.CEM_W < c, ",", "")
    If c And EZementTyp.CEM_T Then c = c - EZementTyp.CEM_T: s = s & "T" & IIf(EZementTyp.CEM_T < c, ",", "")
    If c And EZementTyp.CEM_L Then c = c - EZementTyp.CEM_L: s = s & "L" & IIf(EZementTyp.CEM_L < c, ",", "")
    If c And EZementTyp.CEM_LL Then c = c - EZementTyp.CEM_LL: s = s & "LL" & IIf(EZementTyp.CEM_LL < c, ",", "")
    If c And EZementTyp.CEM_M Then c = c - EZementTyp.CEM_M: s = s & "M"
        
    c = m_CEM And &HF00000
    Select Case c
    Case EZementTyp.CEM_225: s = s & " 22.5"
    Case EZementTyp.CEM_325L: s = s & " 32.5L"
    Case EZementTyp.CEM_325N: s = s & " 32.5N"
    Case EZementTyp.CEM_325R: s = s & " 32.5R"
    Case EZementTyp.CEM_425L: s = s & " 42.5L"
    Case EZementTyp.CEM_425N: s = s & " 42.5N"
    Case EZementTyp.CEM_425R: s = s & " 42.5R"
    Case EZementTyp.CEM_525L: s = s & " 52.5L"
    Case EZementTyp.CEM_525N: s = s & " 52.5N"
    Case EZementTyp.CEM_525R: s = s & " 52.5R"
    End Select
    Zement_ToStr = s
End Function

Public Property Get ZementTyp_ToStr() As String
    ZementTyp_ToStr = Zement_ToStr(m_CEM)
End Property

Public Property Get ZementTyp() As EZementTyp
    ZementTyp = m_CEM
End Property
Public Property Let ZementTyp(ByVal Value As EZementTyp)
    m_CEM = Value
End Property

Public Property Get BewStahlguetefyk() As Double
    BewStahlguetefyk = m_f_yk
End Property
Public Property Get BewStahlguetefyd() As Double
    BewStahlguetefyd = m_f_yk / m_gam_S
End Property
Public Property Get BewStahlguetefydkNcm2() As Double
    BewStahlguetefydkNcm2 = Round(m_f_yk / m_gam_S / 10, 1)
End Property

Public Property Get BewGradMinDurchstanz() As Double
    BewGradMinDurchstanz = 53.3 * VBA.Math.Sqr(Me.DruckfestigkeitZylinderfck) / 500
End Property

Public Property Get VerbundspannungGutfbd() As Double
    VerbundspannungGutfbd = 2.25 * 1 * Me.Zugfestigkeit005 / 1.5
End Property

Public Property Get VerbundspannungMaessigfbd() As Double
    VerbundspannungMaessigfbd = 0.7 * Me.VerbundspannungGutfbd
End Property

Public Property Get GrundwVerankLaengeVGutlbrqd(ByVal durchm_mm As Double) As Double
    GrundwVerankLaengeVGutlbrqd = durchm_mm * 43.5 / (4 * Me.VerbundspannungGutfbd)
End Property

Public Property Get GrundwVerankLaengeVMaessiglbrqd(ByVal durchm_mm As Double) As Double
    GrundwVerankLaengeVMaessiglbrqd = durchm_mm * 43.5 / (4 * Me.VerbundspannungMaessigfbd)
End Property

Public Property Get WassergehaltWlprom3() As Double
    WassergehaltWlprom3 = m_w
End Property
Public Property Let WassergehaltWlprom3(ByVal Value As Double)
    m_w = Value
End Property

Public Property Get ZementgehaltZkgprom3() As Double
    ZementgehaltZkgprom3 = m_z
End Property
Public Property Let ZementgehaltZkgprom3(ByVal Value As Double)
    m_z = Value
End Property

Public Property Get WZWert() As Double
    WZWert = m_w / m_z
End Property

Public Property Get SpannVMinBetoFTeilV() As Double
    SpannVMinBetoFTeilV = m_TeilVorsp
End Property

Public Property Get SpannVMinBetoFEndV() As Double
    SpannVMinBetoFEndV = m_TeilVorsp * 2
End Property
'Spannverfahren Mindest- Teilvorspann.
'betonfestigkeit [N/mm²] endgült Vorsp.


Public Function GetDurchmesserStabstahl() As Double()
    '6, 8, 10, 12, 14, 16, 20, 25, 28, 32, 40
    'für Matten auch 7,9
    Dim i As Long
    ReDim D(0 To 10) As Double: D(0) = 6
    For i = 1 To 5: D(i) = D(i - 1) + 2: Next
    D(i) = D(i - 1) + 4: i = i + 1:    D(i) = D(i - 1) + 5: i = i + 1
    D(i) = D(i - 1) + 3: i = i + 1:    D(i) = D(i - 1) + 4: i = i + 1
    D(i) = D(i - 1) + 8: i = i + 1
    GetDurchmesserStabstahl = D
End Function

Public Function ToStr(Optional ByVal isLong As Boolean = False) As String
    Dim s As String: s = Me.Key
    If Not isLong Then ToStr = s: Exit Function
    s = s & IIf(m_IsLuftP, "-LP", "")
    s = s & vbCrLf
    's = s & Base.ToStr(True) & vbCrLf
    's = s & "Norm                : " & Base.Norm & vbCrLf
    s = s & "Norm: " & Me.Norm & vbCrLf
    s = s & "Elatizitätsmodul  E = " & Me.EModulEcm & " [N/mm²]" & vbCrLf
    s = s & "Schubmodul        G = " & Me.GModul & " [N/mm²]" & vbCrLf
    s = s & "Kompressionsmodul K = " & Me.KModul & " [N/mm²]" & vbCrLf
    s = s & "Querdehnzahl    nue = " & Me.QuerdehnzahlNue & " [-]" & vbCrLf
    s = s & "Dichte          rho = " & Me.Dichte & " [kg/m³]" & vbCrLf 'die Standardeinheit der Dichte ist heutzutage nicht mehr kg/dm³ sondern aus den SI-Einheiten kg/m³
    s = s & "Wichte          gam = " & Me.Wichte & " [kN/m³]" & vbCrLf
    Dim f As String: f = "f_" & IIf(m_IsLight, "l", "")
    s = s & f & "ck      [N/mm²]: " & Format(Me.DruckfestigkeitZylinderfck, "0") & vbCrLf
    s = s & f & "ck,cube [N/mm²]: " & Format(Me.DruckfestigkeitWuerfelfckcub, "0") & vbCrLf
    s = s & f & "cd      [N/mm²]: " & Format(Me.Druckfestigkeitfcd, "0.0") & vbCrLf
    s = s & f & "cm      [N/mm²]: " & Format(Me.Druckfestigkeitfcm, "0") & vbCrLf
    s = s & f & "ctm     [N/mm²]: " & Format(Me.Zugfestigkeitfctm, "0.0") & vbCrLf
    s = s & f & "ctk0,05 [N/mm²]: " & Format(Me.Zugfestigkeit005, "0.0") & vbCrLf
    s = s & f & "ctk0,95 [N/mm²]: " & Format(Me.Zugfestigkeit095, "0.0") & vbCrLf
    
    f = "E_" & IIf(m_IsLight, "l", "")
    Dim e As Double
    'gibt den Emodul berechnet und gerundet aus
    e = CLng(Me.EModulEcm)
    s = s & f & "cm(calc)[N/mm²]: " & Format(e, "0") & vbCrLf
    e = CLng(e / 1000#) * 1000#
    s = s & f & "cm(rund)[N/mm²]: " & Format(e, "0") & vbCrLf
    
    f = "eps_" & IIf(m_IsLight, "l", "")
    s = s & f & "c1    [%o]   : " & Format(Me.DehnungEPSc1, "0.00") & vbCrLf
    s = s & f & "cu1   [%o]   : " & Format(Me.DehnungEPScu1, "0.00") & vbCrLf
    s = s & f & "c2    [%o]   : " & Format(Me.DehnungEPSc2, "0.00") & vbCrLf
    s = s & f & "cu2   [%o]   : " & Format(Me.DehnungEPScu2, "0.00") & vbCrLf
    s = s & "n         [-]    : " & Format(Me.ExponentN, "0.00") & vbCrLf
    s = s & f & "c3    [%o]   : " & Format(Me.DehnungEPSc3, "0.00") & vbCrLf
    s = s & f & "cu3   [%o]   : " & Format(Me.DehnungEPScu3, "0.00") & vbCrLf
    
    'Spannverfahren-Mindestbetonfestigkeit mit Teilvorspannung
    s = s & "SpV.Teil [N/mm²] : " & Format(Me.SpannVMinBetoFTeilV, "0") & vbCrLf
    'Spannverfahren-Mindestbetonfestigkeit mit endgültiger Vorspannung
    s = s & "SpV.EndV [N/mm²] : " & Format(Me.SpannVMinBetoFEndV, "0") & vbCrLf
        
    's = s & "gam_B     [kN/m³]: " & Format(Me.Wichte, "0") & vbCrLf
    s = s & "alp_cc    [-]    : " & Format(Me.FaktorLangzeitAlphaCC, "0.00") & vbCrLf
    s = s & "alp_T     [-]    : " & Format(Me.Waermedehnzahl, "0.0E-") & vbCrLf
    's = s & "K-Modul   [N/mm²]: " & Format(Me.KModul, "0") & vbCrLf
    's = s & "G-Modul   [N/mm²]: " & Format(Me.GModul, "0") & vbCrLf
    's = s & "nue              : " & Format(Me.QuerdehnzahlNue, "0.0") & vbCrLf
    
    s = s & "Zementtyp        : " & Me.ZementTyp_ToStr & vbCrLf
    
    s = s & "fyk       [N/mm²]: " & Format(Me.BewStahlguetefyk, "0.0") & vbCrLf
    s = s & "fyd       [N/mm²]: " & Format(Me.BewStahlguetefyd, "0.0") & vbCrLf
    s = s & "fyd      [kN/cm²]: " & Format(Me.BewStahlguetefydkNcm2, "0.0") & vbCrLf
    s = s & "rho_w,min [%o]   : " & Format(Me.BewGradMinDurchstanz, "0.00") & vbCrLf
    
    s = s & "fbd(g.V.) [N/mm²]: " & Format(Me.VerbundspannungGutfbd, "0.0") & vbCrLf
    s = s & "fbd(m.V.) [N/mm²]: " & Format(Me.VerbundspannungMaessigfbd, "0.0") & vbCrLf
    
    Dim i As Long, da() As Double: da = GetDurchmesserStabstahl
    Dim D As Double, sd As String
    For i = LBound(da) To UBound(da)
        sd = "  "
        D = da(i): RSet sd = D
        's = s & "d = " & d & vbCrLf
        s = s & "lb,rqd(g.V," & sd & ")[cm]: " & Format(Me.GrundwVerankLaengeVGutlbrqd(D), "0.0") & vbCrLf
        s = s & "lb,rqd(m.V," & sd & ")[cm]: " & Format(Me.GrundwVerankLaengeVMaessiglbrqd(D), "0.0") & vbCrLf
    Next
    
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
    MaterialMC_EModul = Me.EModulEcm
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



