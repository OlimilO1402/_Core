VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Stahl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements MaterialMC
'Klasse kapselt alle Eigenschaften des Materials Stahl 1993-1-1
'S235JC, S355, B500S, B500A etc...
'DIN EN
Public Enum EBaustahlArt
    'DIN EN 10027-1:2017-01
    Stahl_Stahlbau          ' S  Tabelle 1
    Stahl_Druckbehaelter    ' P  Tabelle 2
    Stahl_Leitungsrohre     ' L  Tabelle 3
    Stahl_Maschinenbau      ' E  Tabelle 4
    Stahl_Betonstahl        ' B  Tabelle 5
    'Stahl_Spannstahl        ' Y  Tabelle 6
    Stahl_Spannstahl        ' St  Tabelle 6 'oder auch SpSt
    Stahl_Schienenstahl     ' R  Tabelle 7
    Stahl_FlachKaltumf      ' D  Tabelle 8
    Stahl_HochfestKaltumf   ' H  Tabelle 9
    Stahl_VerpackungsBlech  ' T  Tabelle 10
    Stahl_ElektroBlech      ' M  Tabelle 11
    Stahl_UnlegiertMn1      ' C  Tabelle 12
    Stahl_UnlegiertMn15     ' "" Tabelle 13
    Stahl_Nichtrostend      ' X  Tabelle 14
    Stahl_Schnellarbeit     ' HS Tabelle 15
    'Stahl_Spundbohlen       ' GP
End Enum

Public Enum EChemElement  'Grenzwert Massenanteil in %
    Al_Aluminium = &H1&      ' 0,30 %
    B__Bor = &H2&            ' 0,00008 %
    Be_Berylliumm = &H4&     ' 0,10 %
    Bi_Bismut = &H8&         ' 0,10 %
    C__Kohlenstoff = &H10&   '
    Ce_Cerium = &H20&        ' 0,10 %
    Co_Cobalt = &H40&        ' 0,30 %
    Cr_Chrom = &H80&         ' 0,30 %
    Cu_Kupfer = &H100&       ' 0,40 %
    La_Lanthanide = &H200&   ' 0,10 %
    Mn_Mangan = &H400&       ' 1,65 % (a)
    Mo_Molybdaen = &H800&    ' 0,08 %
    N__Stickstoff = &H1000&  ' 0,10 %
    Nb_Niob = &H2000&        ' 0,06 %
    Ni_Nickel = &H4000&      ' 0,30 %
    P__Phosphor = &H8000&    ' 0,10 %
    Pb_Blei = &H10000        ' 0,40 %
    S__Schwefel = &H20000    ' 0,10 %
    Se_Selen = &H40000       ' 0,10 %
    Si_Silicium = &H80000    ' 0,60 %
    Ta_Tantal = &H100000     ' 0,10 %
    Te_Tellur = &H200000     ' 0,10 %
    Ti_Titan = &H400000      ' 0,05 %
    V__Vanadium = &H800000   ' 0,10 %
    W__Wolfram = &H1000000   ' 0,30 %
    Zr_Zirconium = &H2000000 ' 0,05 %
    
    'A
    ' l -> Aluminium
    'B
    ' e -> Beryllium
    ' i -> Bismut
    ' else -> State=0
    'C
End Enum
Private Type TStahlLegierung
    Element As EChemElement
    Prozent As Single
End Type
Private Base          As MaterialMC
Private m_StahlArt    As EBaustahlArt
Private m_f_yk_max    As Double 'Mindeststreckgrenze bei Dicke bis max 16mm

Private m_GueteGruppe As String  ' JR, J0, J2, K2, GP
Private m_StahlGruppe As Integer ' 00, 01, 02 ...
Private m_Zaehler     As Integer ' 38, 14, 17, 44 etc.
Private m_IsGuss      As Boolean '
Private m_IsLegiert   As Boolean '
Private m_CGehalt     As Double  ' Kohlenstoffgehalt

Private m_t_min       As Double  ' zur Spannung die minimale Dicke des Bauteils in mm
Private m_t_max       As Double  ' zur Spannung die maximale Dicke des Bauteils in mm
'R_e = Streckgrenze
'R_m = Zugfestigkeit
Private m_f_yk        As Double  ' Mindeststreckgrenze bei dieser Bauteildicke
Private m_f_uk_min    As Double  ' zur Spannung die minimale Zugfestigkeit
Private m_f_uk_max    As Double  ' zur Spannung die maximale Zugfestigkeit
Private m_Legierung() As TStahlLegierung

Private Sub Class_Initialize()
    ReDim m_Legierung(0 To 10)
    m_StahlArt = EBaustahlArt.Stahl_Stahlbau '"S"
    m_f_yk_max = 235
    m_GueteGruppe = "JR"
    m_StahlGruppe = 0
    m_Zaehler = 38
    m_t_min = 3
    m_t_max = 16
    m_f_yk = 235
    m_f_uk_min = 360
    m_f_uk_max = 510
    'Set Base = MNew.MaterialMC(Me.EModul, Me.GModul, Me.KModul, Me.QuerdehnzahlNue, Me.Dichte, Me.Wichte, Me.Name, Me.Norm)
End Sub

Friend Sub New_(BaustahlArt As EBaustahlArt, fykMax As Double, GueteGruppeJRJ0 As String, Stahlgruppe As Integer, Zaehler As Integer, t_min As Double, t_max As Double, fyk As Double, fuk_min As Double, fuk_max As Double, Optional ByVal LegierungsElemente As String = "")
    m_StahlArt = BaustahlArt: m_f_yk_max = fykMax: m_GueteGruppe = GueteGruppeJRJ0: m_StahlGruppe = Stahlgruppe: m_Zaehler = Zaehler: m_t_min = t_min: m_t_max = t_max: m_f_yk = fyk: m_f_uk_min = fuk_min: m_f_uk_max = fuk_max
    'If Len(LegierungsElemente) Then m_Legierung = Legierung_Parse(LegierungsElemente)
    
    Dim EModul As Double: EModul = IIf(m_StahlArt = EBaustahlArt.Stahl_Spannstahl, 195000, 210000)
    Dim GModul As Double: GModul = 81000
    Dim Nue    As Double:    Nue = 0.3
    Dim Dichte As Double: Dichte = 7850
    Dim Wichte As Double ':
    Set Base = MNew.MaterialMC(EModul, GModul, 0, Nue, Dichte, Wichte, Me.Name, Me.Norm)
End Sub

Friend Sub NewC(other As Stahl)
    With other
        '
    End With
End Sub

Public Function Clone() As Stahl
    Set Clone = New Stahl: Clone.NewC Me
End Function
    
Public Property Get EModul() As Double
    EModul = Base.EModul 'N/mm²
End Property

Public Property Get GModul() As Double
    GModul = Base.GModul 'N/mm²
End Property

Public Property Get KModul() As Double
    KModul = Base.KModul 'Me.EModul / (3 * (1 - 2 * Me.QuerdehnzahlNue))
End Property

Public Property Get QuerdehnzahlNue() As Double
    QuerdehnzahlNue = Base.Nue
End Property

Public Property Get Dichte() As Double
    Dichte = Base.Dichte 'kg/m³
End Property

Public Property Get Wichte() As Double
    Wichte = Base.Wichte 'Me.Dichte / 100 = 78.5 'kN/m³
End Property

'Copy to MNew:
Public Function Stahl(ByVal BaustahlArt As EBaustahlArt, ByVal fykMax As Double, ByVal GueteGruppeJRJ0 As String, ByVal Stahlgruppe As Integer, ByVal Zaehler As Integer, ByVal t_min As Double, ByVal t_max As Double, ByVal fyk As Double, ByVal fuk_min As Double, ByVal fuk_max As Double, Optional ByVal LegierungsElemente As String = "")
    Set Stahl = New Stahl: Stahl.New_ BaustahlArt, fykMax, GueteGruppeJRJ0, Stahlgruppe, Zaehler, t_min, t_max, fyk, fuk_min, fuk_max, LegierungsElemente
End Function

Public Property Get Ptr()
    Ptr = ObjPtr(Me)
End Property

Public Property Get Hauptsymbol() As String
    Dim s As String
    s = s & EBaustahlArt_ToStr(m_StahlArt) 'S, E, B, Y, X
    s = s & IIf(Len(s), m_f_yk_max, m_CGehalt) '235, 355
    If m_IsGuss Then s = "G" & s
    Hauptsymbol = s 'S235, S355, GS235
End Property

Public Property Get Nebensymbol() As String
    Select Case m_StahlArt
    Case EBaustahlArt.Stahl_Betonstahl: Nebensymbol = IIf(Me.IsHochDuktil, "B", "A")
    Case EBaustahlArt.Stahl_Spannstahl: Nebensymbol = "/" & m_f_uk_min
    
    Case Else:                          Nebensymbol = m_GueteGruppe
    End Select
End Property

Public Property Get GueteGruppe() As String
    GueteGruppe = m_GueteGruppe
End Property

Public Property Get MaterialNr() As Integer
    MaterialNr = 1
End Property

Public Property Get StahlNrGruppe() As Integer
    StahlNrGruppe = m_StahlGruppe
End Property

Public Property Get StahlNrZaehler() As Integer
    StahlNrZaehler = m_Zaehler
End Property

Public Property Get Name() As String
    Name = Me.Hauptsymbol
End Property

Public Property Get Streckgrenzefyk() As Double
    Streckgrenzefyk = m_f_yk_max
End Property

Public Property Get StreckgrenzefykMin() As Double
    StreckgrenzefykMin = m_f_yk
End Property

Public Property Get ZugfestigkeitfukMin() As Double
    ZugfestigkeitfukMin = m_f_uk_min
End Property

Public Property Get ZugfestigkeitfukMax() As Double
    ZugfestigkeitfukMax = m_f_uk_max
End Property

Public Property Get Key() As String
    'Dim ns As String: ns = Me.Nebensymbol
    'If m_StahlArt <> EBaustahlArt.Stahl_Spannstahl Then
    '    If Len(ns) Then ns = " " & ns
    'End If
    'Key = Me.Hauptsymbol & ns & "; " & m_t_min & "<t<=" & m_t_max '& "[mm]"
    Key = Me.Key1 & "; " & Me.Key2
End Property

Public Property Get Key1() As String
    Dim ns As String: ns = Me.Nebensymbol
    If m_StahlArt <> EBaustahlArt.Stahl_Spannstahl Then
        If Len(ns) Then ns = " " & ns
    End If
    Key1 = Me.Hauptsymbol & ns
End Property

Public Property Get Key2() As String
    Key2 = m_t_min & "<t<=" & m_t_max '& "[mm]"
End Property

Public Property Get Norm() As String
    Select Case m_StahlArt
    Case EBaustahlArt.Stahl_Betonstahl:  Norm = "DIN 488"
    Case EBaustahlArt.Stahl_Stahlbau:    Norm = "DIN EN 10025-2"
            If m_GueteGruppe = "GP" Then Norm = "DIN EN 10248-1"
    Case EBaustahlArt.Stahl_Spannstahl:  Norm = "DIN EN 10138-1"
    Case Else
    End Select
End Property

Public Property Get StahlNummer() As String
    Dim G As String: G = Me.StahlNrGruppe:  If Len(G) < 2 Then G = "0" & G
    Dim z As String: z = Me.StahlNrZaehler: If Len(z) < 2 Then z = "0" & z
    StahlNummer = Me.MaterialNr & "." & G & z
End Property

Public Property Get DickeMMmax() As Double
    DickeMMmax = m_t_max
End Property

Public Property Get IsStahlguss() As Boolean
    IsStahlguss = m_IsGuss
End Property

Public Property Let IsStahlguss(ByVal Value As Boolean)
    m_IsGuss = Value
End Property

Public Property Get IsHochDuktil() As Boolean
    IsHochDuktil = m_f_uk_min / m_f_yk >= 1.08
End Property

Public Property Get IsLegiert() As Boolean
    IsLegiert = m_IsLegiert
End Property

Private Function New_TStahlLegierung(ByVal e As EChemElement, ByVal proz As Single) As TStahlLegierung
    With New_TStahlLegierung: .Element = e: .Prozent = proz: End With
End Function
Public Sub SetStdUnlegiert(ByVal C_proz As Single, ByVal Si_proz As Single, ByVal Mn_proz As Single, ByVal P_proz As Single, ByVal S_proz As Single, ByVal N_proz As Single, ByVal Cu_proz As Single)
    m_IsLegiert = False
    Dim i As Long
    m_Legierung(i) = New_TStahlLegierung(EChemElement.C__Kohlenstoff, C_proz): i = i + 1
    m_Legierung(i) = New_TStahlLegierung(EChemElement.Si_Silicium, Si_proz):   i = i + 1
    m_Legierung(i) = New_TStahlLegierung(EChemElement.Mn_Mangan, Mn_proz):     i = i + 1
    m_Legierung(i) = New_TStahlLegierung(EChemElement.P__Phosphor, P_proz):    i = i + 1
    m_Legierung(i) = New_TStahlLegierung(EChemElement.S__Schwefel, S_proz):    i = i + 1
    m_Legierung(i) = New_TStahlLegierung(EChemElement.N__Stickstoff, N_proz):  i = i + 1
    m_Legierung(i) = New_TStahlLegierung(EChemElement.Cu_Kupfer, Cu_proz):     i = i + 1
End Sub

Public Property Get LegierungElement(ByVal Index As Long) As EChemElement
    LegierungElement = m_Legierung(Index).Element
End Property
Public Property Let LegierungElement(ByVal Index As Long, ByVal Value As EChemElement)
    m_Legierung(Index).Element = Value
End Property

Public Property Get LegierungProzent(ByVal Index As Long) As Single
    LegierungProzent = m_Legierung(Index).Prozent
End Property
Public Property Let LegierungProzent(ByVal Index As Long, ByVal Value As Single)
    m_Legierung(Index).Prozent = Value
End Property

Public Function ToStr(Optional ByVal isLong As Boolean = False) As String
    Dim s As String: s = Me.Key
    If Not isLong Then ToStr = s: Exit Function
    s = s & vbCrLf
    s = s & "Norm    : " & Me.Norm & vbCrLf
    's = s & "Name: " & Me.Hauptsymbol & " " & Me.Nebensymbol & vbCrLf
    s = s & "StahlNr : " & Me.StahlNummer & vbCrLf
    s = s & "Stahlart: " & EBaustahlArt_ToString(m_StahlArt) & vbCrLf
    s = s & "Dicke t_min[mm]: " & m_t_min & vbCrLf
    s = s & "Dicke t_max[mm]: " & m_t_max & vbCrLf
    s = s & "f_yk    [N/mm²]: " & m_f_yk_max & vbCrLf
    s = s & "f_yk_min[N/mm²]: " & m_f_yk & vbCrLf
    s = s & "f_uk_min[N/mm²]: " & m_f_uk_min & vbCrLf
    s = s & "f_uk_max[N/mm²]: " & m_f_uk_max & vbCrLf
    s = s & "E-Modul [N/mm²]: " & Me.EModul & vbCrLf
    s = s & "G-Modul [N/mm²]: " & Me.GModul & vbCrLf
    s = s & "K-Modul [N/mm²]: " & Me.KModul & vbCrLf
    s = s & "QuerdehnzNue[-]: " & Me.QuerdehnzahlNue & vbCrLf
    s = s & "Dichte  [kg/m³]: " & Me.Dichte & vbCrLf
    s = s & "Wichte  [kN/m³]: " & Me.Wichte & vbCrLf
    s = s & "IsLegiert      : " & IIf(Me.IsLegiert, "Legiert", "Unlegiert") & vbCrLf
    Dim i As Long
    s = s & "C <=[%]: " & m_Legierung(i).Prozent & vbCrLf: i = i + 1
    s = s & "Si<=[%]: " & m_Legierung(i).Prozent & vbCrLf: i = i + 1
    s = s & "Mn<=[%]: " & m_Legierung(i).Prozent & vbCrLf: i = i + 1
    s = s & "P <=[%]: " & m_Legierung(i).Prozent & vbCrLf: i = i + 1
    s = s & "S <=[%]: " & m_Legierung(i).Prozent & vbCrLf: i = i + 1
    s = s & "N <=[%]: " & m_Legierung(i).Prozent & vbCrLf: i = i + 1
    s = s & "Cu<=[%]: " & m_Legierung(i).Prozent & vbCrLf: i = i + 1
    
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

Private Property Get MaterialMC_Dichte() As Double
    MaterialMC_Dichte = Me.Dichte
End Property

Private Property Get MaterialMC_Wichte() As Double
    MaterialMC_Wichte = Me.Wichte
End Property

Private Property Get MaterialMC_Ptr() As Variant
    MaterialMC_Ptr = Me.Ptr
End Property

Private Sub MaterialMC_SetParams(Optional EModul As Variant, Optional GModul As Variant, Optional KModul As Variant, Optional Nue As Variant, Optional DichteRho As Variant, Optional WichteGam As Variant, Optional Name As Variant, Optional Norm As Variant)
    'Me.SetParams EModul, GModul, KModul, nue, DichteRho, WichteGam, Name, Norm
    Base.SetParams EModul, GModul, KModul, Nue, DichteRho, WichteGam, Name, Norm
End Sub

Private Function MaterialMC_ToStr(Optional ByVal isLong As Boolean = False) As String
    MaterialMC_ToStr = Me.ToStr(isLong)
End Function

' v ' ############################## ' v '    Private Functions    ' v ' ############################## ' v '

Private Function EBaustahlArt_ToStr(e As EBaustahlArt) As String
    Dim s As String
    Select Case e
    Case EBaustahlArt.Stahl_Stahlbau:         s = "S"  ' S  Tabelle 1
    Case EBaustahlArt.Stahl_Druckbehaelter:   s = "P"  ' P  Tabelle 2
    Case EBaustahlArt.Stahl_Leitungsrohre:    s = "L"  ' L  Tabelle 3
    Case EBaustahlArt.Stahl_Maschinenbau:     s = "E"  ' E  Tabelle 4
    Case EBaustahlArt.Stahl_Betonstahl:       s = "B"  ' B  Tabelle 5
    
    'Case EBaustahlArt.Stahl_Spannstahl:       s = "Y"  ' Y  Tabelle 6
    Case EBaustahlArt.Stahl_Spannstahl:       s = "St " ' Y  Tabelle 6
    
    Case EBaustahlArt.Stahl_Schienenstahl:    s = "R"  ' R  Tabelle 7
    Case EBaustahlArt.Stahl_FlachKaltumf:     s = "D"  ' D  Tabelle 8
    Case EBaustahlArt.Stahl_HochfestKaltumf:  s = "H"  ' H  Tabelle 9
    Case EBaustahlArt.Stahl_VerpackungsBlech: s = "T"  ' T  Tabelle 10
    Case EBaustahlArt.Stahl_ElektroBlech:     s = "M"  ' M  Tabelle 11
    Case EBaustahlArt.Stahl_UnlegiertMn1:     s = "C"  ' C  Tabelle 12
    Case EBaustahlArt.Stahl_UnlegiertMn15:    s = ""   ' "" Tabelle 13
    Case EBaustahlArt.Stahl_Nichtrostend:     s = "X"  ' X  Tabelle 14
    Case EBaustahlArt.Stahl_Schnellarbeit:    s = "HS" ' HS Tabelle 15
    'Case EBaustahlArt.Stahl_Spundbohlen:      s = "GP" ' GP Spundbohlen
    End Select
    EBaustahlArt_ToStr = s
End Function

Private Function EBaustahlArt_ToString(e As EBaustahlArt) As String
    Dim s As String
    Select Case e
    Case EBaustahlArt.Stahl_Stahlbau:         s = "Stahlbau"           ' S  Tabelle 1
    Case EBaustahlArt.Stahl_Druckbehaelter:   s = "Druckbehaelter"     ' P  Tabelle 2
    Case EBaustahlArt.Stahl_Leitungsrohre:    s = "Leitungsrohre"      ' L  Tabelle 3
    Case EBaustahlArt.Stahl_Maschinenbau:     s = "Maschinenbaustahl"  ' E  Tabelle 4
    Case EBaustahlArt.Stahl_Betonstahl:       s = "Betonstahl"         ' B  Tabelle 5
    Case EBaustahlArt.Stahl_Spannstahl:       s = "Spannstahl"         ' Y  Tabelle 6
    Case EBaustahlArt.Stahl_Schienenstahl:    s = "Schienenstahl"      ' R  Tabelle 7
    Case EBaustahlArt.Stahl_FlachKaltumf:     s = "Flach-Kaltumf"      ' D  Tabelle 8
    Case EBaustahlArt.Stahl_HochfestKaltumf:  s = "Hochfest-Kaltumf"   ' H  Tabelle 9
    Case EBaustahlArt.Stahl_VerpackungsBlech: s = "Verpackungs-Blech"  ' T  Tabelle 10
    Case EBaustahlArt.Stahl_ElektroBlech:     s = "Elektro-Blech"      ' M  Tabelle 11
    Case EBaustahlArt.Stahl_UnlegiertMn1:     s = "Unlegiert(Mn1)"     ' C  Tabelle 12
    Case EBaustahlArt.Stahl_UnlegiertMn15:    s = "Unlegiert(Mn15)"    ' "" Tabelle 13
    Case EBaustahlArt.Stahl_Nichtrostend:     s = "Nichtrostend"       ' X  Tabelle 14
    Case EBaustahlArt.Stahl_Schnellarbeit:    s = "Schnellarbeitstahl" ' HS Tabelle 15
    'Case EBaustahlArt.Stahl_Spundbohlen:      s = "Spundbohlen"        ' GP Spundbohlen
    End Select
    EBaustahlArt_ToString = s
End Function

'Public Function Legierung_Parse(ByVal s As String) As EStahlLegierung
'    'die Legierungs-Angaben sind Case-Sensitive
'    Dim slg As EStahlLegierung
'    Dim i As Long, ls As Long: ls = Len(s)
'    Dim c As String
'    Dim State As Long
'    Do Until ls <= i
'        i = i + 1
'        c = Mid(s, i, 1)
'        Select Case State
'        Case -1: 'error
'        Case 0:
'            Select Case c
'            Case "A": State = 10
'            Case "B": State = 20
'            Case "C": State = 30
'            Case "L": State = 40
'            Case "M": State = 50
'            Case "N": State = 60
'            Case "P": State = 70
'            Case "S": State = 80
'            Case "T": State = 90
'            Case "V": State = 100
'            Case "W": State = 110
'            Case "Z": State = 120
'            Case Else: State = -1
'            End Select
'        Case 10 'A
'            Select Case c
'            Case "l": slg = slg Or Al_Aluminium: State = 0
'            Case Else: State = -1
'            End Select
'        Case 20: 'B
'            Select Case c
'            Case "e":  slg = slg Or Be_Berylliumm:  State = 0
'            Case "i":  slg = slg Or Bi_Bismut:      State = 0
'            Case "A":  slg = slg Or B__Bor:         State = 10
'            Case "B":  slg = slg Or B__Bor:         State = 20
'            Case "C":  slg = slg Or B__Bor:         State = 30
'            Case "L":  slg = slg Or B__Bor:         State = 40
'            Case "M":  slg = slg Or B__Bor:         State = 50
'            Case "N":  slg = slg Or B__Bor:         State = 60
'            Case "P":  slg = slg Or B__Bor:         State = 70
'            Case "S":  slg = slg Or B__Bor:         State = 80
'            Case "T":  slg = slg Or B__Bor:         State = 90
'            Case "V":  slg = slg Or B__Bor:         State = 100
'            Case "W":  slg = slg Or B__Bor:         State = 110
'            Case "Z":  slg = slg Or B__Bor:         State = 120
'            Case Else:                              State = -1  ' Fehler
'            End Select
'        Case 30 'C
'            Select Case c
'            Case "e":  slg = slg Or Ce_Cerium:      State = 0
'            Case "o":  slg = slg Or Co_Cobalt:      State = 0
'            Case "r":  slg = slg Or Cr_Chrom:       State = 0
'            Case "u":  slg = slg Or Cu_Kupfer:      State = 0
'            Case "A":  slg = slg Or C__Kohlenstoff: State = 10
'            Case "B":  slg = slg Or C__Kohlenstoff: State = 20
'            Case "C":  slg = slg Or C__Kohlenstoff: State = 30
'            Case "L":  slg = slg Or C__Kohlenstoff: State = 40
'            Case "M":  slg = slg Or C__Kohlenstoff: State = 50
'            Case "N":  slg = slg Or C__Kohlenstoff: State = 60
'            Case "P":  slg = slg Or C__Kohlenstoff: State = 70
'            Case "S":  slg = slg Or C__Kohlenstoff: State = 80
'            Case "T":  slg = slg Or C__Kohlenstoff: State = 90
'            Case "V":  slg = slg Or C__Kohlenstoff: State = 100
'            Case "W":  slg = slg Or C__Kohlenstoff: State = 110
'            Case "Z":  slg = slg Or C__Kohlenstoff: State = 120
'            Case Else:                              State = -1  ' Fehler
'            End Select
'        Case 40 'L
'            Select Case c
'            Case "a":  slg = slg Or La_Lanthanide:  State = 0
'            Case Else: State = -1
'            End Select
'        Case 50 'M
'            Select Case c
'            Case "n":  slg = slg Or Mn_Mangan:      State = 0
'            Case "o":  slg = slg Or Mo_Molybdaen:   State = 0
'            Case Else: State = -1
'            End Select
'        Case 60 'N
'            Select Case c
'            Case "b":  slg = slg Or Nb_Niob:        State = 0
'            Case "i":  slg = slg Or Ni_Nickel:      State = 0
'            Case "A":  slg = slg Or N__Stickstoff:  State = 10
'            Case "B":  slg = slg Or N__Stickstoff:  State = 20
'            Case "C":  slg = slg Or N__Stickstoff:  State = 30
'            Case "L":  slg = slg Or N__Stickstoff:  State = 40
'            Case "M":  slg = slg Or N__Stickstoff:  State = 50
'            Case "N":  slg = slg Or N__Stickstoff:  State = 60
'            Case "P":  slg = slg Or N__Stickstoff:  State = 70
'            Case "S":  slg = slg Or N__Stickstoff:  State = 80
'            Case "T":  slg = slg Or N__Stickstoff:  State = 90
'            Case "V":  slg = slg Or N__Stickstoff:  State = 100
'            Case "W":  slg = slg Or N__Stickstoff:  State = 110
'            Case "Z":  slg = slg Or N__Stickstoff:  State = 120
'            Case Else:                              State = -1  ' Fehler
'            End Select
'        Case 70 'P
'            Select Case c
'            Case "b":  slg = slg Or Pb_Blei:        State = 0
'            Case "A":  slg = slg Or P__Phosphor:    State = 10
'            Case "B":  slg = slg Or P__Phosphor:    State = 20
'            Case "C":  slg = slg Or P__Phosphor:    State = 30
'            Case "L":  slg = slg Or P__Phosphor:    State = 40
'            Case "M":  slg = slg Or P__Phosphor:    State = 50
'            Case "N":  slg = slg Or P__Phosphor:    State = 60
'            Case "P":  slg = slg Or P__Phosphor:    State = 70
'            Case "S":  slg = slg Or P__Phosphor:    State = 80
'            Case "T":  slg = slg Or P__Phosphor:    State = 90
'            Case "V":  slg = slg Or P__Phosphor:    State = 100
'            Case "W":  slg = slg Or P__Phosphor:    State = 110
'            Case "Z":  slg = slg Or P__Phosphor:    State = 120
'            Case Else:                              State = -1  ' Fehler
'            End Select
'        Case 80 'S
'            Select Case c
'            Case "e":  slg = slg Or Se_Selen:       State = 0
'            Case "i":  slg = slg Or Si_Silicium:    State = 0
'            Case "A":  slg = slg Or S__Schwefel:    State = 10
'            Case "B":  slg = slg Or S__Schwefel:    State = 20
'            Case "C":  slg = slg Or S__Schwefel:    State = 30
'            Case "L":  slg = slg Or S__Schwefel:    State = 40
'            Case "M":  slg = slg Or S__Schwefel:    State = 50
'            Case "N":  slg = slg Or S__Schwefel:    State = 60
'            Case "P":  slg = slg Or S__Schwefel:    State = 70
'            Case "S":  slg = slg Or S__Schwefel:    State = 80
'            Case "T":  slg = slg Or S__Schwefel:    State = 90
'            Case "V":  slg = slg Or S__Schwefel:    State = 100
'            Case "W":  slg = slg Or S__Schwefel:    State = 110
'            Case "Z":  slg = slg Or S__Schwefel:    State = 120
'            Case Else:                              State = -1  ' Fehler
'            End Select
'        Case 90 'T
'            Select Case c
'            Case "a":  slg = slg Or Ta_Tantal:      State = 0
'            Case "e":  slg = slg Or Te_Tellur:      State = 0
'            Case "i":  slg = slg Or Ti_Titan:       State = 0
'            Case Else:                              State = -1  ' Fehler
'            End Select
'        Case 100 'V
'            Select Case c
'            Case "A":  slg = slg Or V__Vanadium:    State = 10
'            Case "B":  slg = slg Or V__Vanadium:    State = 20
'            Case "C":  slg = slg Or V__Vanadium:    State = 30
'            Case "L":  slg = slg Or V__Vanadium:    State = 40
'            Case "M":  slg = slg Or V__Vanadium:    State = 50
'            Case "N":  slg = slg Or V__Vanadium:    State = 60
'            Case "P":  slg = slg Or V__Vanadium:    State = 70
'            Case "S":  slg = slg Or V__Vanadium:    State = 80
'            Case "T":  slg = slg Or V__Vanadium:    State = 90
'            Case "V":  slg = slg Or V__Vanadium:    State = 100
'            Case "W":  slg = slg Or V__Vanadium:    State = 110
'            Case "Z":  slg = slg Or V__Vanadium:    State = 120
'            Case Else:                              State = -1  ' Fehler
'            End Select
'        Case 110 'W
'            Select Case c
'            Case "A":  slg = slg Or W__Wolfram:     State = 10
'            Case "B":  slg = slg Or W__Wolfram:     State = 20
'            Case "C":  slg = slg Or W__Wolfram:     State = 30
'            Case "L":  slg = slg Or W__Wolfram:     State = 40
'            Case "M":  slg = slg Or W__Wolfram:     State = 50
'            Case "N":  slg = slg Or W__Wolfram:     State = 60
'            Case "P":  slg = slg Or W__Wolfram:     State = 70
'            Case "S":  slg = slg Or W__Wolfram:     State = 80
'            Case "T":  slg = slg Or W__Wolfram:     State = 90
'            Case "V":  slg = slg Or W__Wolfram:     State = 100
'            Case "W":  slg = slg Or W__Wolfram:     State = 110
'            Case "Z":  slg = slg Or W__Wolfram:     State = 120
'            Case Else:                              State = -1  ' Fehler
'            End Select
'        Case 120 'Z
'            Select Case c
'            Case "r":  slg = slg Or Zr_Zirconium:   State = 0
'            Case Else:                              State = -1  ' Fehler
'            End Select
'        End Select
'    Loop 'Until i >= Len(s)
'    Legierung_Parse = slg
'End Function

'Public Function EStahlLegierung_ToStr(ByVal e As EStahlLegierung) As String
'    Dim s As String
'    If e And Al_Aluminium Then s = s & "Al"
'    If e And B__Bor Then s = s & "B"
'    If e And Be_Berylliumm Then s = s & "Be"
'    If e And Bi_Bismut Then s = s & "Bi"
'    If e And C__Kohlenstoff Then s = s & "C"
'    If e And Ce_Cerium Then s = s & "Ce"
'    If e And Co_Cobalt Then s = s & "Co"
'    If e And Cr_Chrom Then s = s & "Cr"
'    If e And Cu_Kupfer Then s = s & "Cu"
'    If e And La_Lanthanide Then s = s & "La"
'    If e And Mn_Mangan Then s = s & "Mn"
'    If e And Mo_Molybdaen Then s = s & "Mo"
'    If e And N__Stickstoff Then s = s & "N"
'    If e And Nb_Niob Then s = s & "Nb"
'    If e And Ni_Nickel Then s = s & "Ni"
'    If e And P__Phosphor Then s = s & "P"
'    If e And Pb_Blei Then s = s & "Pb"
'    If e And S__Schwefel Then s = s & "S"
'    If e And Se_Selen Then s = s & "Se"
'    If e And Si_Silicium Then s = s & "Si"
'    If e And Ta_Tantal Then s = s & "Ta"
'    If e And Te_Tellur Then s = s & "Te"
'    If e And Ti_Titan Then s = s & "Ti"
'    If e And V__Vanadium Then s = s & "V"
'    If e And W__Wolfram Then s = s & "W"
'    If e And Zr_Zirconium Then s = s & "Zr"
'    EStahlLegierung_ToStr = s
'End Function


Private Function ParseAdditionTab161718(ByVal sa As String) As String
    Dim s As String
    Dim s16 As String: s16 = ParseAdditionTab16(sa)
    Dim s17 As String: s17 = ParseAdditionTab17(sa)
    Dim s18 As String: s18 = ParseAdditionTab18(sa)
    s = s16
    If Len(s) And Len(s17) Then s = s & " (Tab 16) oder " & s17 & " (Tab 17)"
    If Len(s) And Len(s18) Then s = s & " (Tab 16) oder " & s18 & " (Tab 18)"
    If Len(s17) And Len(s18) Then s = s & s17 & " (Tab 17) " & s18 & " (Tab 18)"
End Function

Private Function ParseAdditionTab16(ByVal sa As String) As String
    Dim s As String
    Select Case sa
    Case "+CH":  s = "Mit Kernhärtbarkeit"
    Case "+H":   s = "Mit Härtbarkeit"
    Case "+Z15": s = "Mindest-Brucheinschnürung senkrecht zur Oberfläche = 15 %"
    Case "+Z25": s = "Mindest-Brucheinschnürung senkrecht zur Oberfläche = 25 %"
    Case "+Z35": s = "Mindest-Brucheinschnürung senkrecht zur Oberfläche = 35 %"
    End Select
    ParseAdditionTab16 = s
End Function

Private Function ParseAdditionTab17(ByVal sa As String) As String
    Dim s As String
    Select Case sa
    Case "+A":   s = "Feueraluminiert"
    Case "+AS":  s = "Mit einer Al-Si-Legierung überzogen"
    Case "+AZ":  s = "Mit einer Al-Zn-Legierung überzogen (>50 % Al)"
    Case "+CE":  s = "Elektrolytisch spezialverchromt (ECCS)"
    Case "+CU":  s = "Kupferüberzug"
    Case "+IC":  s = "Anorganische Beschichtung"
    Case "+OC":  s = "Organisch beschichtet"
    Case "+S":   s = "Feuerverzinnt"
    Case "+SE":  s = "Elektrolytisch verzinnt"
    Case "+T":   s = "Schmelztauchveredelt mit einer Blei-Zinn- Legierung (Terne)"
    Case "+TE":  s = "Elektrolytisch mit einer Blei-Zinn-Legierung (Terne) überzogen"
    Case "+Z":   s = "Feuerverzinkt"
    Case "+ZA":  s = "Mit einer Zn-Al-Legierung überzogen (> 50 % Zn)"
    Case "+ZE":  s = "Elektrolytisch verzinkt"
    Case "+ZF":  s = "Diffusionsgeglühte Zinküberzüge (galvan-nealed, mit diffundiertem Fe)"
    Case "+ZM":  s = "Schmelztauchveredelt mit einem Zink-Magnesium Überzug"
    Case "+ZN":  s = "Zink-Nickel-Überzug (elektrolytisch)"
    End Select
    ParseAdditionTab17 = s
End Function

Private Function ParseAdditionTab18(ByVal sa As String) As String
    Dim s As String
    Select Case sa
    Case "+A":     s = "Weichgeglüht"
    Case "+AC":    s = "Geglüht zur Erzielung kugeliger Carbide"
    Case "+AR":    s = "Wie gewalzt (ohne jegliche besonderen Walz- und/oder Wärmebehandlungsbedingungen)"
    Case "+AT":    s = "Lösungsgeglüht"
    Case "+C":     s = "Kaltverfestigt"
    Case "+Cnnn":  s = "Kaltverfestigt auf eine Mindestzugfestigkeit von nnn MPa b"
    Case "+CPnnn": s = "Kaltverfestigt auf eine 0,2 %-Dehngrenze von mindestens nnn MPa b"
    Case "+CR":    s = "Kaltgewalzt"
    Case "+DC":    s = "Lieferzustand dem Hersteller überlassen"
    Case "+FP":    s = "Behandelt auf Ferrit-Perlit-Gefüge und Härtespanne"
    Case "+HC":    s = "Warm-Kalt-geformt"
    Case "+I":     s = "Isothermisch behandelt"
    Case "+LC":    s = "Leicht kalt nachgezogen bzw. leicht nachgewalzt (Skin passed)"
    Case "+M":     s = "Thermomechanisch umgeformt"
    Case "+N":     s = "Normalgeglüht oder normalisierend umgeformt"
    Case "+NT":    s = "Normalgeglüht und angelassen"
    Case "+P":     s = "Ausscheidungsgehärtet"
    Case "+Q":     s = "Abgeschreckt"
    Case "+QA":    s = "Luftgehärtet"
    Case "+QO":    s = "Ölgehärtet"
    Case "+QT":    s = "Vergütet"
    Case "+QW":    s = "Wassergehärtet"
    Case "+RA":    s = "Rekristallisationsgeglüht"
    Case "+S":     s = "Behandelt auf Kaltscherbarkeit"
    Case "+SR":    s = "Spannungsarmgeglüht"
    Case "+T":     s = "Angelassen"
    Case "+TH":    s = "Behandelt auf Härtespanne"
    Case "+U":     s = "Unbehandelt"
    Case "+WW":    s = "Warmverfestigt"
    End Select
    ParseAdditionTab18 = s
End Function


