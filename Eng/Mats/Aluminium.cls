VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Aluminium"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Klasse kapselt alle Eingenschaften des Materials Aluminium nach "DIN EN 1999-1-1" Aluminiumknetlegierungen, Aluminiumgusslegierungen
Implements MaterialMC 'für FE und elastische Berechnung
Public Enum EAluErzeugnisForm
    AluEF_EP    ' Stranggepresste Profile         nach EN 755 (alle Teile)    'EP = extrusion pressed
    AluEF_EPH   ' stranggepresste Hohlprofile                               'EP/H = extrusion pressed hollow
    AluEF_EPB   ' Stranggepresste Stangen         nach EN 755 (alle Teile)    'EP/B = extrusion pressed beam
    AluEF_EPO   ' stranggepresste offene Profile                            'EP/O = extrusion pressed open
    AluEF_ET    ' Stranggepresste Rohre           nach EN 755 (alle Teile)    'ET = extrusion pressed tubes
    AluEF_DT    ' gezogene Rohre                  nach EN 754 (alle Teile)    'DT = drawn tubes
    AluEF_SH    ' Bleche                          nach EN 485 (alle Teile)    'SH = sheet
    AluEF_ST    ' Bänder                          nach EN 485 (alle Teile)    'ST = straps
    AluEF_PL    ' Platten                         nach EN 485 (alle Teile)    'PL = plates
    AluEF_FO    ' Schmiedestücke                  nach EN 586 (alle Teile)    'FO = forged
    AluEF_SHT   ' Bleche mit eingewalzten Mustern nach EN 1386
End Enum
Private Base                As MaterialMC
Private m_Name              As String 'Numerische Bezeichnung ' 3004, 6005A, 6060, 44200
Private m_Chem              As String 'Chemische  Bezeichnung AlMn1Mg1, AlSiMg(A)
Private m_BestKl            As String 'Beständigkeitsklasse A,B,C
Private m_ErzeugnisForm     As EAluErzeugnisForm 'Erzeugnisform
Private m_WerkstoffZustand  As String 'Werkstoffzustand
Private m_Dicke_t_von       As Double 'Dicke von
Private m_Dicke_t_bis       As Double 'Dicke bis
Private m_f_o               As Double '[N/mm²] charakteristischer Wert der 0,2% Dehngrenze
Private m_f_u               As Double '[N/mm²] charakteristischer Wert der Zugfestigkeit
Private m_A_50              As Double '[%] Mindestwert der Bruchdehnung
Private m_f_o_haz           As Double '[N/mm²] charakteristischer Wert der 0,2% Dehngrenze in der Wärmeeinflusszone WEZ
Private m_f_u_haz           As Double '[N/mm²] charakteristischer Wert der Zugfestigkeit in der Wärmeeinflusszone WEZ
Private m_rho_ohaz          As Double 'f_o,haz/f_o' 'Abminderungsfaktor bzw Verhältnis der 0,2%-Dehngrenze in der WEZ zu der im Grundwerkstoff
Private m_rho_uhaz          As Double 'f_u,haz/f_u' 'Abminderungsfaktor bzw Verhältnis der Zugfestigkeit in der WEZ zu der im Grundwerkstoff
Private m_BC                As String 'Knickklasse (Buckling-Class)
Private m_np                As Double 'Exponent in der Ramberg-Osgood-Gleichung für die plastische Bemessung
'Private m_E                 As Double '[N/mm²] E-Modul
'Private m_nue               As Double '[-]     Querdehnzahl nue = 0.3
'Private m_G                 As Double '[N/mm²] Schubmodul
'Private m_K                 As Double '[N/mm²] Kompressionsmodul
'Private m_rho               As Double '[kg/dm³] Dichte
'Private m_gam               As Double '[kN/m³]  Wichte

Private Sub Class_Initialize()
    'DIN EN 1999-1-1 Tabelle 5.2.5
    'm_E = 70000
    'm_G = 27000
    'm_nue = 0.3
    'Set Base = MNew.MaterialMC(70000, 27000, 0, 0.3, 27)
End Sub
'    KModul = 0 '2700 'N/mm²
'    'K=E/(3-6*nue)                   ' = 58333,33
'    'K=G*E/(9*G-3*E)                 ' = 57272,727
'    'K=(2*G*(1+nue)) / (3*(1-2*nue)) ' = 58500
'    'alle drei berechnen addieren und durch 3 teilen?
'    Dim v As Double: v = Me.QuerdehnzahlNue
'    Dim E As Double: E = Me.EModul
'    Dim G As Double: G = Me.GModul
'    Dim K1 As Double, K2 As Double, K3 As Double
'    If E = 0 Then
'        If v <> 0 Then
'            K3 = 2 * G * (1 + nue) / (3 * (1 - 2 * nue))
'        Else
'            'Error
'        End If
'    Else
'        If v <> 0 Then
'            K1 = E / (3 - 6 * v)
'            K2 = K1: K3 = K2
'        Else
'            If G <> 0 Then
'                K2 = G * E / (9 * G - 3 * E)
'                K1 = K2: K3 = K1
'            Else
'                'error
'            End If
'        End If
'    End If
'
'    Dim : K2 = G * E / (9 * G - 3 * E)
'    Dim K3 As Double: K3 = 2 * G * (1 + nue) / (3 * (1 - 2 * nue))
'    KModul = (K1 + K2 + K3) / 3

''Kompressionsmodul berechnen
'Private Function GetKModulEnue(ByVal EModul As Double, ByVal nue As Double) As Double
'    If nue = 0.5 Then Exit Function
'    GetKModulEnue = EModul / (3 - 6 * nue)
'End Function
'Private Function GetKModulEG(ByVal EModul As Double, ByVal GModul As Double) As Double
'    If E = 3 * G Then Exit Function 'gilt auch für E=0 und G=0
'    GetKModulEG = GModul * EModul / (9 * GModul - 3 * EModul)
'End Function
'Private Function GetKModulGnue(ByVal GModul As Double, ByVal nue As Double) As Double
'    If nue = 0.5 Then Exit Function
'    GetKModulGnue = (2 * GModul * (1 + nue)) / (3 * (1 - 2 * nue))
'End Function
'
''Schubmodul berechnen
'Private Function GetGModulEnue(ByVal EModul As Double, ByVal nue As Double) As Double
'    If nue = -1 Then Exit Function
'    GetGModulEnue = EModul / (2 * (1 + nue))
'End Function
'Private Function GetGModulEK(ByVal EModul As Double, ByVal KModul As Double) As Double
'    If EModul = 9 * KModul Then Exit Function
'    GetGModulEK = 3 * KModul * EModul / (9 * KModul - EModul)
'End Function
'Private Function GetGModulKnue(ByVal KModul As Double, ByVal nue As Double) As Double
'    If nue = -1 Then Exit Function
'    GetGModulKnue = 3 * (1 - 2 * nue) * KModul / (2 * (1 + nue))
'End Function
'
''Elastizitätsmodul berechnen
'Private Function GetEmodulGnue(ByVal GModul As Double, ByVal nue As Double) As Double
'    'no problem at all
'    GetEmodulGnue = 2 * (1 + nue) * GModul
'End Function
'Private Function GetEmodulKnue(ByVal KModul As Double, ByVal nue As Double) As Double
'    'no problem at all
'    GetEmodulGnue = 3 * (1 - 2 * nue) * KModul
'End Function
'Private Function GetEmodulGK(ByVal GModul As Double, ByVal KModul As Double) As Double
'    If GModul = -3 * kdmoul Then Exit Function
'    GetEmodulGnue = 9 * KModul * GModul / (3 * KModul + GModul)
'End Function
'
''Querdehnzahl, Poissonzahl nue berechnen
'Private Function GetNueEG(ByVal EModul As Double, ByVal GModul As Double) As Double
'    If GModul = 0 Then Exit Function
'    GetNueEG = EModul / (2 * GModul) - 1
'End Function
'Private Function GetNueEK(ByVal EModul As Double, ByVal KModul As Double) As Double
'    If KModul = 0 Then Exit Function
'    GetNueEK = (3 * KModul - EModul) / (6 * KModul)
'End Function
'Private Function GetNueGK(ByVal GModul As Double, ByVal KModul As Double) As Double
'    If GModul = -3 * KModul Then Exit Function
'    GetNueGK = (3 * KModul - 2 * GModul) / (6 * KModul + 2 * GModul)
'End Function

'Private Function GetKModul(Optional ByVal E, Optional ByVal nue, Optional ByVal G) As Double
'    'm_E = CDbl(E): m_G = CDbl(G): m_nue = CDbl(nue)
'    Dim K As Double
'    If Not IsMissing(E) Then
'        E = CDbl(E)
'        If Not IsMissing(nue) Then
'            nue = CDbl(nue)
'            K = E / (3 - 6 * nue)
'        ElseIf Not IsMissing(G) Then
'            K = G * E / (9 * G - 3 * E)
'        Else
'            'error
'        End If
'    Else
'        If Not IsMissing(nue) Then
'            nue = CDbl(nue)
'            If Not IsMissing(G) Then
'                K = 2 * G * (1 + nue) / (3 * (1 - 2 * nue))
'            Else
'                'error
'            End If
'        End If
'    End If
'    GetKompressionsModul = K
'End Function

Friend Sub New_(BezNum As String, BezChem As String, BestKlasse As String, Erzeugnis As EAluErzeugnisForm, WerkstZust As String, Dicke_t_von As Double, Dicke_t_bis As Double, _
                fo As Double, fu As Double, A50 As Double, fohaz As Double, fuhaz As Double, rhoohaz As Double, rhouhaz As Double, BC As String, np As Double)
    m_Name = BezNum: m_Chem = BezChem: m_BestKl = "": m_ErzeugnisForm = Erzeugnis: m_WerkstoffZustand = WerkstZust: m_Dicke_t_von = Dicke_t_von: m_Dicke_t_bis = Dicke_t_bis
    m_f_o = fo: m_f_u = fu: m_A_50 = A50: m_f_o_haz = fohaz: m_f_u_haz = fuhaz: m_rho_ohaz = rhoohaz: m_rho_uhaz = rhouhaz: m_BC = BC: m_np = np
    Set Base = MNew.MaterialMC(70000, 27000, 0, 0.3, 2700, 0, m_Name, "DIN EN 1999-1-1 2024-08, DIN EN 12258")
End Sub

'Copy to MNew
Public Function Aluminium(BezNum As String, BezChem As String, BestKlasse As String, Erzeugnis As EAluErzeugnisForm, WerkstZust As String, Dicke_t_von As Double, Dicke_t_bis As Double, fo As Double, fu As Double, A50 As Double, fohaz As Double, fuhaz As Double, rhoohaz As Double, rhouhaz As Double, BC As String, np As Double) As Aluminium
    Set Aluminium = New Aluminium: Aluminium.New_ BezNum, BezChem, BestKlasse, Erzeugnis, WerkstZust, Dicke_t_von, Dicke_t_bis, fo, fu, A50, fohaz, fuhaz, rhoohaz, rhouhaz, BC, np
End Function

Friend Sub NewC(other As Aluminium)
    With other
        'am besten New_ aufrufen!!!
        '
        m_Name = .BezeichnungNumerisch          'As String 'Numerische Bezeichnung ' 3004, 6005A, 6060, 44200
        m_Chem = .BezeichnungChemisch           'As String 'Chemische  Bezeichnung AlMn1Mg1, AlSiMg(A)
        m_BestKl = .BestaendingkeitsKlasse      'As String 'Beständigkeitsklasse A,B,C
        m_ErzeugnisForm = .ErzeugnisForm        'As EAluErzeugnisForm 'Erzeugnisform
        m_WerkstoffZustand = .WerkstoffZustand  'As String 'Werkstoffzustand
        m_Dicke_t_von = .DickeTvonmm            'As Double 'Dicke von
        m_Dicke_t_bis = .DickeTbismm            'As Double 'Dicke bis
        m_f_o = .Dehngrenze02foNmm2             'As Double '[N/mm²] charakteristischer Wert der 0,2% Dehngrenze
        m_f_u = .ZugfestigkeitfuNmm2            'As Double '[N/mm²] charakteristischer Wert der Zugfestigkeit
        m_A_50 = .BruchdehnungA50proz           'As Double '[%] Mindestwert der Bruchdehnung
        m_f_o_haz = .Dehngrenze02fohazNmm2      'As Double '[N/mm²] charakteristischer Wert der 0,2% Dehngrenze in der Wärmeeinflusszone WEZ
        m_f_u_haz = .ZugfestigkeitfuhazNmm2     'As Double '[N/mm²] charakteristischer Wert der Zugfestigkeit in der Wärmeeinflusszone WEZ
        m_rho_ohaz = .AbminderungsfaktorRhoohaz 'As Double 'f_o,haz/f_o' 'Abminderungsfaktor bzw Verhältnis der 0,2%-Dehngrenze in der WEZ zu der im Grundwerkstoff
        m_rho_uhaz = .AbminderungsfaktorRhouhaz 'As Double 'f_u,haz/f_u' 'Abminderungsfaktor bzw Verhältnis der Zugfestigkeit in der WEZ zu der im Grundwerkstoff
        m_BC = .KnickklasseBC                   'As String 'Knickklasse (Buckling-Class)
        m_np = .ExponentRaOsGlgNp               'As Double 'Exponent in der Ramberg-Osgood-Gleichung für die plastische Bemessung
        Dim mc As MaterialMC: Set mc = other
        With mc
            Base.SetParams .EModul, .GModul, .KModul, .nue, .Dichte, .Wichte, m_Name, .Norm
        End With
    End With
End Sub

Public Function Clone() As Aluminium
    Set Clone = New Aluminium: Clone.NewC Me
End Function

Public Property Get Ptr()
    Ptr = ObjPtr(Me)
End Property

Public Property Get BezeichnungNumerisch() As String
    BezeichnungNumerisch = m_Name
End Property

Public Property Get BezeichnungChemisch() As String
    BezeichnungChemisch = m_Chem
End Property

Public Property Get BestaendingkeitsKlasse() As String
    BestaendingkeitsKlasse = m_BestKl
End Property

Public Property Get ErzeugnisForm() As EAluErzeugnisForm
    ErzeugnisForm = m_ErzeugnisForm
End Property

Public Property Get WerkstoffZustand() As String
    WerkstoffZustand = m_WerkstoffZustand
End Property

Public Property Get DickeTvonmm() As Double
    DickeTvonmm = m_Dicke_t_von
End Property

Public Property Get DickeTbismm() As Double
    DickeTbismm = m_Dicke_t_bis
End Property

Public Property Get Dehngrenze02foNmm2() As Double
    Dehngrenze02foNmm2 = m_f_o
End Property

Public Property Get ZugfestigkeitfuNmm2() As Double
    ZugfestigkeitfuNmm2 = m_f_u
End Property

Public Property Get BruchdehnungA50proz() As Double
    BruchdehnungA50proz = m_A_50
End Property

Public Property Get Dehngrenze02fohazNmm2()
    Dehngrenze02fohazNmm2 = m_f_o_haz
End Property

Public Property Get ZugfestigkeitfuhazNmm2()
    ZugfestigkeitfuhazNmm2 = m_f_u_haz
End Property

Public Property Get AbminderungsfaktorRhoohaz() As Double
    AbminderungsfaktorRhoohaz = m_rho_ohaz
    AbminderungsfaktorRhoohaz = m_f_o_haz / m_f_o
End Property

Public Property Get AbminderungsfaktorRhouhaz() As Double
    AbminderungsfaktorRhouhaz = m_rho_uhaz
    AbminderungsfaktorRhouhaz = m_f_u_haz / m_f_u
End Property

Public Property Get KnickklasseBC() As String
    KnickklasseBC = m_BC
End Property

Public Property Get ExponentRaOsGlgNp() As Double
    ExponentRaOsGlgNp = m_np
End Property

Public Property Get Key() As String
    Key = ObjPtr(Me)
End Property

Public Property Get Name() As String
    Name = m_Name ' "DIN EN 1999-1-1 2024-08, DIN EN 12258"
End Property

Public Property Get Norm() As String
    Norm = Base.Norm ' "DIN EN 1999-1-1 2024-08, DIN EN 12258"
End Property

Public Property Get EModul() As Double
    EModul = Base.EModul ' m_E '70000 'N/mm²
End Property

Public Property Get GModul() As Double
    GModul = Base.GModul ' m_g '27000 'N/mm²
End Property

Public Property Get KModul() As Double
    KModul = Base.KModul 'm_K
End Property

Public Property Get QuerdehnzahlNue() As Double
    QuerdehnzahlNue = Base.nue ' m_nue '0.3 '2700 'N/mm²
End Property

Public Property Get Dichte() As Double
    Dichte = Base.Dichte ' m_rho
End Property

Public Property Get Wichte() As Double
    Wichte = Base.Wichte ' m_gam '27 'kN/m³
End Property

Public Function ToStr(Optional ByVal isLong As Boolean = False) As String
    Dim s As String: s = m_Name
    If Not isLong Then ToStr = s: Exit Function
    s = s & vbCrLf
    s = s & Base.ToStr
    s = s & " "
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

Private Sub MaterialMC_SetParams(Optional EModul, Optional GModul, Optional KModul, Optional nue, Optional DichteRho, Optional WichteGam, Optional Name, Optional Norm)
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


