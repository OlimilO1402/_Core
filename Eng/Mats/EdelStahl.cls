VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EdelStahl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Enum EEdelStahlTyp
    edst_korrosionsbest = &H1
    edst_hitzebest = &H2
    edst_warmfest = &H4
    edst_austenitisch = &H10
    edst_ferritisch = &H20
    edst_martensitisch = &H40
    edst_ausscheidgshaertend = &H80
    edst_Mo = &H100
    edst_Ni = &H200
End Enum
'Tab K              H              W        A            F           MA           A                     Mo  Ni
' 2  korrosionsbest                         austenitisch
' 2  korrosionsbest                         austenitisch                                                Mo
' 2  korrosionsbest                         austenitisch                                                    Ni
' 3  korrosionsbest                         austenitisch ferritisch
' 3  korrosionsbest                         austenitisch ferritisch                                     Mo
' 4  korrosionsbest                                      ferritisch
' 4  korrosionsbest                                      ferritisch                                     Mo
' 5  korrosionsbest                                                 martensitisch
' 5  korrosionsbest                                                 martensitisch                       Mo
' 5  korrosionsbest                                                 martensitisch ausscheidungshärtend
' 5  korrosionsbest                                                 martensitisch ausscheidungshärtend  Mo
' 6                 hitzebeständig          austenitisch
' 7                 hitzebeständig                       ferritisch
' 8                                warmfest austenitisch
' 8                                warmfest austenitisch                                                Mo
' 9                                warmfest                         martensitisch

' 2  edst_korrosionsbest Or edst_austenitisch
' 2  edst_korrosionsbest Or edst_austenitisch                                                                      Or edst_Mo
' 2  edst_korrosionsbest Or edst_austenitisch                                                                                 Or edst_Ni
' 3  edst_korrosionsbest Or edst_austenitisch Or edst_ferritisch
' 3  edst_korrosionsbest Or edst_austenitisch Or edst_ferritisch                                                   Or edst_Mo
' 4  edst_korrosionsbest                      Or edst_ferritisch
' 4  edst_korrosionsbest                      Or edst_ferritisch                                                   Or edst_Mo
' 5  edst_korrosionsbest                                         Or edst_martensitisch
' 5  edst_korrosionsbest                                         Or edst_martensitisch                             Or edst_Mo
' 5  edst_korrosionsbest                                         Or edst_martensitisch Or edst_ausscheidgshaertend
' 5  edst_korrosionsbest                                         Or edst_martensitisch Or edst_ausscheidgshaertend Or edst_Mo
' 6  edst_hitzebest      Or edst_austenitisch
' 7  edst_hitzebest                           Or edst_ferritisch
' 8  edst_warmfest       Or edst_austenitisch
' 8  edst_warmfest       Or edst_austenitisch                                                                      Or edst_Mo
' 8  edst_warmfest                                               Or edst_martensitisch
Private Base As MaterialMC
Private m_StahlArt     As EBaustahlArt
Private m_EdelStahlTyp As EEdelStahlTyp
Private m_Name         As String
Private m_StahlGruppe  As Integer ' 00, 01, 02 ...
Private m_Zaehler      As Integer ' 38, 14, 17, 44 etc.

'Private m_Dichte       As Double '[kg/dm³]
Private m_EModul()        As Double '[GPa=MN/m²]
Private m_AlphaT()        As Double '[10^-6/K]   Mittlerer Wärmeausdehnungskoeffizient zw 20°C und x°C
Private m_Waermelfkt20    As Double '[W/(m*K)] Wärmeleitfähigkeit bei 20°C
Private m_SpezWaermekap20 As Double '[J/(kg*K)]
Private m_ElektrWiderst   As Double '[Ohm*mm²/m]
Private m_IsMagnetisierb  As Boolean

Private Sub Class_Initialize()
    m_StahlArt = Stahl_Nichtrostend
End Sub

Friend Sub New_(EdelstahlTyp As EEdelStahlTyp, Kurzname As String, WerkstoffNr As String, Dichte As Double, EModul20 As Double, AlphaT20 As Double, lam20 As Double, SpecWKap As Double, Ohm20 As Double, IsMagnetisierbar As Boolean)
    m_EdelStahlTyp = EdelstahlTyp: m_Name = Kurzname
End Sub

Public Property Get Hauptsymbol() As String
    'Dim s As String
    's = s & EBaustahlArt_ToStr(m_StahlArt) 'S, E, B, Y, X
    's = s & IIf(Len(s), base.f_yk_max, m_CGehalt) '235, 355
    'If m_IsGuss Then s = "G" & s
    Hauptsymbol = "X"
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
    Name = m_Name 'Me.Hauptsymbol
End Property


Public Property Get IsKorrosionsbest() As Boolean
    IsKorrosionsbest = (m_EdelStahlTyp And EEdelStahlTyp.edst_korrosionsbest) = EEdelStahlTyp.edst_korrosionsbest
End Property
Public Property Get IsHitzebest() As Boolean
    IsHitzebest = (m_EdelStahlTyp And EEdelStahlTyp.edst_hitzebest) = EEdelStahlTyp.edst_hitzebest
End Property
Public Property Get IsWarmfest() As Boolean
    IsWarmfest = (m_EdelStahlTyp And EEdelStahlTyp.edst_warmfest) = EEdelStahlTyp.edst_warmfest
End Property
Public Property Get IsAusscheidHaert() As Boolean
    IsAusscheidHaert = (m_EdelStahlTyp And EEdelStahlTyp.edst_ausscheidgshaertend) = EEdelStahlTyp.edst_ausscheidgshaertend
End Property
Public Property Get IsAustenitisch() As Boolean
    IsAustenitisch = (m_EdelStahlTyp And EEdelStahlTyp.edst_austenitisch) = EEdelStahlTyp.edst_austenitisch
End Property
Public Property Get IsFerritisch() As Boolean
    IsFerritisch = (m_EdelStahlTyp And EEdelStahlTyp.edst_ferritisch) = EEdelStahlTyp.edst_ferritisch
End Property
Public Property Get IsMartensitisch() As Boolean
    IsMartensitisch = (m_EdelStahlTyp And EEdelStahlTyp.edst_martensitisch) = EEdelStahlTyp.edst_martensitisch
End Property
Public Property Get IsMoHauptlegierg() As Boolean
    IsMoHauptlegierg = (m_EdelStahlTyp And EEdelStahlTyp.edst_Mo) = EEdelStahlTyp.edst_Mo
End Property
Public Property Get IsNiHauptlegierg() As Boolean
    IsNiHauptlegierg = (m_EdelStahlTyp And EEdelStahlTyp.edst_Ni) = EEdelStahlTyp.edst_Ni
End Property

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

