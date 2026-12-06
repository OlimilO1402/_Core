Attribute VB_Name = "MMaterials"
Option Explicit
Private m_IsRoundUpG   As Boolean
Public Const Gravity_g As Double = 9.81 'die Erdbeschleunigung g = 9.81 [m/s²]

Public AllMaterials  As CCollection '(Of MaterialMC)
Public AllgemMats    As CCollection '(Of MaterialMC)

Public Betone        As CCollection '(Of Beton) 'Alle
Public NormalBetone  As CCollection '(Of Beton)
Public LeichtBetone  As CCollection '(Of Beton)

Public Holzarten     As CCollection '(Of Holz) 'Alle
Public NadelHolzC    As CCollection '(Of Holz)
Public NadelHolzT    As CCollection '(Of Holz)
Public LaubHolzD     As CCollection '(Of Holz)
Public BSHolzGLc     As CCollection '(Of Holz) 'Brettschichtholz combiniert
Public BSHolzGLh     As CCollection '(Of Holz) 'brettschichtholz homogen

'OK bei Stahl müss ma nochmal überlegen, wie war das gleich wieder mit den BStahlNames?

Public Stahlsorten   As CCollection '(Of Stahl) 'Alle
Public BauStahl      As CCollection '(Of Stahl) Baustahl für Hoch-/Tiefbau
    Public BStahlNames   As CCollection '(Of CCollection(Of String)) Baustahlnamen
Public MBauStahl     As CCollection '(Of Stahl) Maschinenbaustahl
    Public MStahlNames   As CCollection '(Of CCollection(Of String)) Maschinenbaustahlnamen

Public Betonstahl    As CCollection '(Of Stahl)
Public Spannstahl    As CCollection '(Of Stahl) für Anker oder Spannbetonträger/Brücken
Public Beschichtet   As CCollection '(Of Stahl) mit spezieller Beschichtung z.B. Verzinkung
Public Spundbohlen   As CCollection '(Of Stahl) Stahl für Spundbohlen

Public Edelstahl     As CCollection '(Of Stahl) Nichtrostende Stähle


Public AluKnetLegs   As CCollection '(Of Aluminium) Aluminium-Knetlegierungen
Public AluGussLegs   As CCollection '(Of Aluminium) Aluminium-Gusslegierungen

Public BodenMats     As CCollection '(Of Boden) vordefinierte Bodenmaterialien phi, c, gamma, alpha, beta, delta,

Public Glaeser       As CCollection '(Of Glas) ESG=Einscheibensicherheitsglas, oder Floatglas


Public Sub ShowFMaterial()
    'use for VBA
    FMaterial.Show
End Sub

Public Sub Init()
    'm_g = 9.81
    Set AllMaterials = MNew.CCollection(True, , "AllMaterials")
    InitBetone
    InitHolzarten
    InitStahlsorten
    'eigentlich bräuchte man für Edelstahl eine eigene
    InitEdelstahl
    InitAluminiumLegs
    InitBodenMats
    InitGlaeser
    Set AllgemMats = MNew.CCollection(True, , "AllgemMats")
End Sub

Public Property Get IsRoundUpG() As Boolean
    IsRoundUpG = m_IsRoundUpG
End Property
Public Property Let IsRoundUpG(ByVal Value As Boolean)
    m_IsRoundUpG = Value
End Property

Public Property Get ErdbeschleunigungG() As Double
    ErdbeschleunigungG = IIf(m_IsRoundUpG, Math.Round(Gravity_g, 0), Gravity_g)
End Property

Public Function Dichte_ToWichte(ByVal Dichte_kgm3 As Double) As Double
    Dichte_ToWichte = Dichte_kgm3 / (10 * ErdbeschleunigungG)
End Function

Public Function Wichte_ToDichte(ByVal Wichte_kNm3 As Double) As Double
    Wichte_ToDichte = Wichte_kNm3 * (10 * ErdbeschleunigungG)
End Function

Function AddMaterial(m As MaterialMC) As MaterialMC 'Object
    Set AddMaterial = m
    AllMaterials.Add m, m.Key
End Function

Public Sub InitHolzarten()
    Set Holzarten = MNew.CCollection(True, , "Holzarten")
    Set NadelHolzC = MNew.CCollection(True, , "NadelHolzC")
    Dim i As Long
    Dim fmk, ftk, E0m, Rho
    fmk = Array(14, 16, 18, 20, 22, 24, 27, 30, 35, 40, 45, 50)
    E0m = Array(7, 8, 9, 9.5, 10, 11, 11.5, 12, 13, 14, 15, 16)
    Rho = Array(290, 310, 320, 330, 340, 350, 360, 380, 390, 400, 410, 430)
    For i = LBound(fmk) To UBound(fmk)
        AddHolzNHC MNew.Holz(EHolzKlasse.NH_C, fmk(i), 0, E0m(i), Rho(i))
    Next
    
    Set NadelHolzT = New CCollection
    ftk = Array(8, 9, 10, 11, 12, 13, 14, 14.5, 15, 16, 18, 21, 22, 24, 26, 27, 28, 30)
    E0m = Array(7, 7.5, 8, 9, 9.5, 10, 11, 11, 11.5, 11.5, 12, 13, 13, 13.5, 14, 15, 15, 15.5)
    Rho = Array(290, 300, 310, 320, 330, 340, 350, 350, 360, 370, 380, 390, 390, 400, 410, 410, 420, 430)
    For i = LBound(ftk) To UBound(ftk)
        AddHolzNHT MNew.Holz(EHolzKlasse.NH_T, 0, ftk(i), E0m(i), Rho(i))
    Next
    
    Set LaubHolzD = MNew.CCollection(True, , "LaubHolzD")
    fmk = Array(18, 24, 27, 30, 35, 40, 45, 50, 55, 60, 65, 70, 75, 80)
    E0m = Array(9.5, 10, 10.5, 11, 12, 13, 13.5, 14, 15.5, 17, 18.5, 20, 22, 24)
    Rho = Array(475, 485, 510, 530, 540, 550, 580, 620, 660, 700, 750, 800, 850, 900)
    For i = LBound(fmk) To UBound(fmk)
        AddHolzLHD MNew.Holz(EHolzKlasse.LH_D, fmk(i), 0, E0m(i), Rho(i))
    Next
    
    Set BSHolzGLc = MNew.CCollection(True, , "BSHolzGLc")
    fmk = Array(20, 22, 24, 26, 28, 30, 32)
    E0m = Array(10.4, 10.4, 11#, 12#, 12.5, 13#, 13.5)
    Rho = Array(355, 355, 365, 385, 390, 390, 400)
    For i = LBound(fmk) To UBound(fmk)
        AddHolzBSHGlc MNew.Holz(EHolzKlasse.BSH_GLc, fmk(i), 0, E0m(i), Rho(i))
    Next
    
    Set BSHolzGLh = MNew.CCollection(True, , "BSHolzGLh")
    fmk = Array(20, 22, 24, 26, 28, 30, 32)
    E0m = Array(8.4, 10.5, 11.5, 12.1, 12.6, 13.6, 14.2)
    Rho = Array(340, 370, 385, 405, 425, 430, 440)
    For i = LBound(fmk) To UBound(fmk)
        AddHolzBSHGlh MNew.Holz(EHolzKlasse.BSH_GLh, fmk(i), 0, E0m(i), Rho(i))
    Next
End Sub

Private Function AddHolz(aHolz As Holz) As Holz
    Set AddHolz = AddMaterial(Holzarten.Add(aHolz)) ', h.Key
End Function

Private Function AddHolzNHC(aHolz As Holz) As Holz
    'AddHolz h:     NadelHolzC.Add h, h.Key
    Set AddHolzNHC = AddHolz(NadelHolzC.Add(aHolz)) ', h.Key
End Function
Private Function AddHolzNHT(aHolz As Holz) As Holz
    'AddHolz h:     NadelHolzT.Add h, h.Key
    Set AddHolzNHT = AddHolz(NadelHolzT.Add(aHolz)) ', h.Key
End Function
Private Function AddHolzLHD(aHolz As Holz) As Holz
    'AddHolz h:     LaubHolzD.Add h, h.Key
    Set AddHolzLHD = AddHolz(LaubHolzD.Add(aHolz)) ', h.Key
End Function
Private Function AddHolzBSHGlc(aHolz As Holz) As Holz
    'AddHolz h:     BSHolzGLc.Add h, h.Key
    Set AddHolzBSHGlc = AddHolz(BSHolzGLc.Add(aHolz)) ', h.Key
End Function
Private Function AddHolzBSHGlh(aHolz As Holz) As Holz
    'AddHolz h:     BSHolzGLh.Add h, h.Key
    Set AddHolzBSHGlh = AddHolz(BSHolzGLh.Add(aHolz)) ', h.Key
End Function

'Public Sub HolzNHC_ToBox(aCmb As ComboBox)
'    Materials_ToBox NadelHolzC, aCmb
'End Sub
'Public Sub HolzNHT_ToBox(aCmb As ComboBox)
'    Materials_ToBox NadelHolzT, aCmb
'End Sub
'Public Sub HolzLHD_ToBox(aCmb As ComboBox)
'    Materials_ToBox LaubHolzD, aCmb
'End Sub
'Public Sub HolzBSHGLc_ToBox(aCmb As ComboBox)
'    Materials_ToBox BSHolzGLc, aCmb
'End Sub
'Public Sub HolzBSHGLh_ToBox(aCmb As ComboBox)
'    Materials_ToBox BSHolzGLh, aCmb
'End Sub
'
'Private Sub Materials_ToBox(Col As CCollection, aCmb As ComboBox)
'    aCmb.Clear: Dim m As MaterialMC
'    For Each m In Col: aCmb.AddItem m.Key: Next
'End Sub

'Public Property Get Holz_Item(ByVal Key As String) As Holz
'    Set Holz_Item = Holzarten.Item(Key)
'End Property

Public Sub InitBetone()
    Set Betone = New CCollection
    Set NormalBetone = New CCollection
    Set LeichtBetone = New CCollection
    Dim fck, fckc
    Dim i As Long
    
      fck = Array(8, 12, 16, 20, 25, 30, 35, 40, 45, 50, 55, 60, 70, 80, 90, 100)
    fckc = Array(10, 15, 20, 25, 30, 37, 45, 50, 55, 60, 67, 75, 85, 95, 105, 115)
    For i = LBound(fck) To UBound(fck)
        AddNormalBeton MNew.Beton(fck(i), fckc(i))
    Next
    
      fck = Array(8, 12, 16, 20, 25, 30, 35, 40, 45, 50, 55, 60, 70, 80)
     fckc = Array(9, 13, 18, 22, 28, 33, 38, 44, 50, 55, 60, 66, 77, 88)
    For i = LBound(fck) To UBound(fck)
        AddLeichtBeton MNew.Beton(fck(i), fckc(i), True)
    Next

End Sub

Private Sub AddNormalBeton(c As Beton)
    Betone.Add c, c.Key: NormalBetone.Add c, c.Key
End Sub
Private Sub AddLeichtBeton(LC As Beton)
    Betone.Add LC, LC.Key: LeichtBetone.Add LC, LC.Key
End Sub

'Public Property Get Beton_Item(ByVal Key As String) As Beton
'    Set Beton_Item = Betone.Item(Key)
'End Property
'
'Public Sub Betone_ToBox(aCmb As ComboBox)
'    Materials_ToBox Betone, aCmb
'End Sub
'
'Public Sub NormalBetone_ToBox(aCmb As ComboBox)
'    aCmb.Clear
'    Dim c As Beton
'    For Each c In NormalBetone: aCmb.AddItem c.Key: Next
'End Sub
'
'Public Sub LeichtBetone_ToBox(aCmb As ComboBox)
'    aCmb.Clear
'    Dim c As Beton
'    For Each c In LeichtBetone: aCmb.AddItem c.Key: Next
'End Sub

Public Property Get NormalBeton_fck(ByVal fck As Double) As Beton
    For Each NormalBeton_fck In NormalBetone
        If NormalBeton_fck.DruckfestigkeitZylinderfck = fck Then Exit Property
    Next
End Property

Public Property Get LeichtBeton_fck(ByVal fck As Double) As Beton
    For Each LeichtBeton_fck In LeichtBetone
        If LeichtBeton_fck.DruckfestigkeitZylinderfck = fck Then Exit Property
    Next
End Property

Public Sub InitStahlsorten()
    Set Stahlsorten = New CCollection
    
    Set BStahlNames = New CCollection
    Set MStahlNames = New CCollection
    
    Set BauStahl = New CCollection
    Set MBauStahl = New CCollection
    Set Betonstahl = New CCollection
    Set Spannstahl = New CCollection
    Set Beschichtet = New CCollection
    Set Spundbohlen = New CCollection
    
    Dim i As Long, j As Long, K As Long, L As Long, m As Long, n As Long
    Dim SE:         SE = Array(EBaustahlArt.Stahl_Stahlbau, EBaustahlArt.Stahl_Maschinenbau) ', EBaustahlArt.Stahl_Betonstahl, EBaustahlArt.Stahl_Spannstahl, EBaustahlArt.Stahl_Nichtrostend)
    Dim fykMax: fykMax = Array(185, 235, 275, 355, 460, 500, 295, 335, 360)
    Dim GuGrp:   GuGrp = Array("", "JR", "J0", "J2", "K2")
    Dim MatNr1: MatNr1 = Array(0, 0, 1, 1, 0, 1, 1, 0, 5, 5, 5, 5, 5, 5, 5, 5, 0, 0, 0)
    Dim MatNr2: MatNr2 = Array(35, 38, 14, 17, 44, 43, 45, 45, 53, 77, 96, 7, 38, 52, 81, 2, 50, 60, 70)
    Dim DikMax: DikMax = Array(0.5, 3, 16, 40, 63, 80, 100, 150, 200, 250, 400)
    Dim fykDik: fykDik = Array( _
            Array(185, 185, 175, 175, 175, 175, 165, 155, 145, 145, 310, 540, 290, 510, 290, 510, 290, 510, 290, 510, 290, 510, 280, 500, 270, 490, 270, 490, 270, 490), _
            Array(235, 235, 225, 215, 215, 215, 195, 185, 175, 165, 360, 510, 360, 510, 360, 510, 360, 510, 360, 510, 360, 510, 350, 500, 340, 490, 340, 490, 330, 480), _
            Array(275, 275, 265, 255, 245, 235, 225, 215, 205, 195, 430, 580, 410, 560, 410, 560, 410, 560, 410, 560, 410, 560, 400, 540, 380, 540, 380, 540, 380, 540), _
            Array(355, 355, 345, 335, 325, 315, 295, 285, 275, 265, 510, 680, 470, 630, 470, 630, 470, 630, 470, 630, 470, 630, 450, 600, 450, 600, 450, 600, 450, 600), _
            Array(460, 460, 440, 420, 400, 390, 390, 0, 0, 0, 0, 0, 550, 720, 550, 720, 550, 720, 550, 720, 550, 720, 530, 700, 0, 0, 0, 0, 0, 0), _
            Array(500, 500, 480, 460, 450, 450, 450, 0, 0, 0, 0, 0, 580, 760, 580, 760, 580, 760, 580, 760, 580, 760, 560, 750, 0, 0, 0, 0, 0, 0), _
            Array(295, 295, 285, 275, 265, 255, 245, 245, 235, 225, 490, 660, 470, 610, 470, 610, 470, 610, 470, 610, 470, 610, 450, 610, 440, 610, 440, 610, 440, 610), _
            Array(335, 335, 325, 315, 305, 295, 275, 275, 265, 255, 590, 770, 570, 710, 570, 710, 570, 710, 570, 710, 570, 710, 550, 710, 540, 710, 540, 710, 540, 710), _
            Array(360, 360, 355, 345, 335, 325, 305, 305, 295, 285, 690, 900, 670, 810, 670, 810, 670, 810, 670, 810, 670, 810, 650, 830, 640, 830, 640, 830, 640, 830))
    Dim Legi: Legi = Array(Array(0, 0, 0, 0, 0, 0, 0), _
                           Array(0.17, 0, 1.4, 0.035, 0.035, 0.012, 0.5), _
                           Array(0.17, 0, 1.4, 0.03, 0.03, 0.012, 0.55), _
                           Array(0.17, 0, 1.4, 0.025, 0.025, 0, 0.55), _
                           Array(0.21, 0, 1.5, 0.035, 0.035, 0.012, 0.55), _
                           Array(0.18, 0, 1.5, 0.03, 0.03, 0.012, 0.55), _
                           Array(0.18, 0, 1.5, 0.025, 0.025, 0, 0.55), _
                           Array(0.24, 0.55, 1.6, 0.035, 0.035, 0.012, 0.55), _
                           Array(0.2, 0.55, 1.6, 0.03, 0.03, 0.012, 0.55), _
                           Array(0.2, 0.55, 1.6, 0.025, 0.025, 0, 0.55), _
                           Array(0.2, 0.55, 1.6, 0.025, 0.025, 0, 0.55), _
                           Array(0.24, 0.55, 1.7, 0.03, 0.03, 0.025, 0.55), _
                           Array(0.2, 0.55, 1.7, 0.03, 0.03, 0.025, 0.55), _
                           Array(0.2, 0.55, 1.7, 0.03, 0.03, 0.025, 0.55), _
                           Array(0.2, 0.55, 1.7, 0.03, 0.03, 0.025, 0.55), _
                           Array(0.2, 0.55, 1.7, 0.03, 0.03, 0.025, 0.55), _
                           Array(0, 0, 0, 0, 0, 0, 0), _
                           Array(0, 0, 0, 0, 0, 0, 0), _
                           Array(0, 0, 0, 0, 0, 0, 0))

    
    Dim fyDik_k
    Dim leg
    i = 0
    j = 0
    fyDik_k = fykDik(j)
    leg = Legi(j)
    ' S185
    K = 0
    L = 0
    For m = 1 To 10
        Call AddMBaustahl(MNew.Stahl(SE(i), fykMax(j), GuGrp(K), MatNr1(L), MatNr2(L), DikMax(m - 1), DikMax(m), fyDik_k(m - 1), fyDik_k(m * 2 + 8), fyDik_k(m * 2 + 9))).SetStdUnlegiert(leg(0), leg(1), leg(2), leg(3), leg(4), leg(5), leg(6))
    Next
    j = 1
    fyDik_k = fykDik(j)
    leg = Legi(j)
    ' S235
    For K = 1 To 3
        L = L + 1
        For m = 1 To 10
            Call AddBaustahl(MNew.Stahl(SE(i), fykMax(j), GuGrp(K), MatNr1(L), MatNr2(L), DikMax(m - 1), DikMax(m), fyDik_k(m - 1), fyDik_k(m * 2 + 8), fyDik_k(m * 2 + 9))).SetStdUnlegiert(leg(0), leg(1), leg(2), leg(3), leg(4), leg(5), leg(6))
        Next
    Next
    j = 2
    fyDik_k = fykDik(j)
    leg = Legi(j)
    ' S275
    For K = 1 To 3
        L = L + 1
        For m = 1 To 10
            Call AddBaustahl(MNew.Stahl(SE(i), fykMax(j), GuGrp(K), MatNr1(L), MatNr2(L), DikMax(m - 1), DikMax(m), fyDik_k(m - 1), fyDik_k(m * 2 + 8), fyDik_k(m * 2 + 9))).SetStdUnlegiert(leg(0), leg(1), leg(2), leg(3), leg(4), leg(5), leg(6))
        Next
    Next
    j = 3
    fyDik_k = fykDik(j)
    leg = Legi(j)
    ' S355
    For K = 1 To 4
        L = L + 1
        For m = 1 To 10
            Call AddBaustahl(MNew.Stahl(SE(i), fykMax(j), GuGrp(K), MatNr1(L), MatNr2(L), DikMax(m - 1), DikMax(m), fyDik_k(m - 1), fyDik_k(m * 2 + 8), fyDik_k(m * 2 + 9))).SetStdUnlegiert(leg(0), leg(1), leg(2), leg(3), leg(4), leg(5), leg(6))
        Next
    Next
    j = 4
    fyDik_k = fykDik(j)
    leg = Legi(j)
    ' S460
    For K = 1 To 4
        L = L + 1
        For m = 2 To 7
            Call AddBaustahl(MNew.Stahl(SE(i), fykMax(j), GuGrp(K), MatNr1(L), MatNr2(L), DikMax(m - 1), DikMax(m), fyDik_k(m - 1), fyDik_k(m * 2 + 8), fyDik_k(m * 2 + 9))).SetStdUnlegiert(leg(0), leg(1), leg(2), leg(3), leg(4), leg(5), leg(6))
        Next
    Next
    j = 5
    fyDik_k = fykDik(j)
    K = 1
    L = L + 1
    leg = Legi(j)
    ' S500
    For m = 2 To 7
        Call AddMBaustahl(MNew.Stahl(SE(i), fykMax(j), GuGrp(K), MatNr1(L), MatNr2(L), DikMax(m - 1), DikMax(m), fyDik_k(m - 1), fyDik_k(m * 2 + 8), fyDik_k(m * 2 + 9))).SetStdUnlegiert(leg(0), leg(1), leg(2), leg(3), leg(4), leg(5), leg(6))
    Next
    
    i = 1
    K = 0
    ' E295, E335, E360
    For j = 6 To 8
        fyDik_k = fykDik(j)
        leg = Legi(j)
        L = L + 1
        For m = 1 To 10
            Call AddMBaustahl(MNew.Stahl(SE(i), fykMax(j), GuGrp(K), MatNr1(L), MatNr2(L), DikMax(m - 1), DikMax(m), fyDik_k(m - 1), fyDik_k(m * 2 + 8), fyDik_k(m * 2 + 9))).SetStdUnlegiert(leg(0), leg(1), leg(2), leg(3), leg(4), leg(5), leg(6))
        Next
    Next
    
    'Betonstahl DIN 488
    SE = EBaustahlArt.Stahl_Betonstahl
    AddBetonstahl MNew.Stahl(SE, 500, 0, 4, 38, 5, 40, 500, 500 * 1.05, 500 * 1.05)
    AddBetonstahl MNew.Stahl(SE, 500, 0, 4, 39, 5, 40, 500, 500 * 1.08, 500 * 1.08)
    
    'Spannnstahl
    SE = EBaustahlArt.Stahl_Spannstahl
    Dim fp01k: fp01k = Array(950, 1360, 1420, 1500, 1600)
    Dim fp02k: fp02k = Array(950, 1375, 1470, 1570, 1660)
    Dim fpk:    fpk = Array(1050, 1570, 1670, 1770, 1860)
    Dim tmin:  tmin = Array(18, 8, 6, 4, 6.9)
    Dim tmax:  tmax = Array(40, 9.4, 7.5, 5, 15.7)
    
    For i = 0 To UBound(fpk)
        AddSpannstahl MNew.Stahl(SE, fp02k(i), "", 0, 0, tmin(i), tmax(i), fp01k(i), fpk(i), fpk(i))
    Next
    
    Dim fukmax
    fykMax = Array(220, 250, 280, 320, 350, 390, 420, 450, 550)
    fukmax = Array(300, 330, 360, 390, 420, 460, 480, 510, 560)
    MatNr1 = Array(2, 2, 2, 2, 2, 2, 2, 2, 2)
    MatNr2 = Array(41, 42, 44, 50, 29, 38, 39, 33, 31)
    GuGrp = "GD"
    For i = 0 To UBound(fykMax)
        AddBeschichtet MNew.Stahl(Stahl_Stahlbau, fykMax(i), GuGrp, MatNr1(i), MatNr2(i), 0, 0, fykMax(i), fukmax(i), fukmax(i))
    Next
    'legiert, vergütet, mit Beschichtung z.B. verzinkt
'    S   220 GD  1   02  41  1,0241  +   +   +   +   +   -   0,2 0,6 1,7 0,1 0,045   220 300 20
'    S   250 GD  1   02  42  1,0242  +   +   +   +   +   +   0,2 0,6 1,7 0,1 0,045   250 330 19
'    S   280 GD  1   02  44  1,0244  +   +   +   +   +   +   0,2 0,6 1,7 0,1 0,045   280 360 18
'    S   320 GD  1   02  50  1,0250  +   +   +   +   +   +   0,2 0,6 1,7 0,1 0,045   320 390 17
'    S   350 GD  1   02  29  1,0229  +   +   +   +   +   +   0,2 0,6 1,7 0,1 0,045   350 420 16
'    S   390 GD  1   02  38  1,0238  +   +   +   +   +   -   0,2 0,6 1,7 0,1 0,045   390 460 16
'    S   420 GD  1   02  39  1,0239  +   +   +   +   +   -   0,2 0,6 1,7 0,1 0,045   420 480 15
'    S   450 GD  1   02  33  1,0233  +   +   +   +   +   -   0,2 0,6 1,7 0,1 0,045   450 510 14
'    S   550 GD  1   02  31  1,0231  +   +   +   +   +   -   0,2 0,6 1,7 0,1 0,045   550 560 0
'
'S240GP
'S270GP
'S320GP
'S355GP
'S390GP
'S430GP
'S460GP
'S500GP
'C       Mn      Si      P       S       N       Cu
'0,17    1,40    0,00    0,040   0,040   0,012   0,55
'0,18    1,50    0,00    0,040   0,040   0,012   0,55
'0,20    1,60    0,55    0,040   0,040   0,012   0,55
'0,20    1,60    0,55    0,040   0,040   0,012   0,55
'0,20    1,70    0,55    0,035   0,035   0,012   0,55
'0,20    1,70    0,55    0,035   0,035   0,012   0,55
'0,20    1,70    0,55    0,035   0,035   0,012   0,55
'0,20    1,70    0,55    0,035   0,035   0,012   0,55

Legi = Array(Array(0.17, 1.4, 0#, 0.04, 0.04, 0.012, 0.55), _
             Array(0.18, 1.5, 0#, 0.04, 0.04, 0.012, 0.55), _
             Array(0.2, 1.6, 0.55, 0.04, 0.04, 0.012, 0.55), _
             Array(0.2, 1.6, 0.55, 0.04, 0.04, 0.012, 0.55), _
             Array(0.2, 1.7, 0.55, 0.035, 0.035, 0.012, 0.55), _
             Array(0.2, 1.7, 0.55, 0.035, 0.035, 0.012, 0.55), _
             Array(0.2, 1.7, 0.55, 0.035, 0.035, 0.012, 0.55), _
             Array(0.2, 1.7, 0.55, 0.035, 0.035, 0.012, 0.55))
    fykMax = Array(240, 270, 320, 355, 390, 430, 460, 500)
    fukmax = Array(340, 410, 440, 480, 490, 510, 530, 580)
    MatNr1 = Array(0, 0, 0, 0, 5, 5, 95, 95)
    MatNr2 = Array(21, 23, 46, 83, 22, 23, 24, 25)
    For i = 0 To UBound(fykMax)
        leg = Legi(i)
        Call AddSpundbohle(MNew.Stahl(Stahl_Stahlbau, fykMax(i), "GP", MatNr1(i), MatNr2(i), 0, 0, fykMax(i), fukmax(i), fukmax(i))).SetStdUnlegiert(leg(0), leg(1), leg(2), leg(3), leg(4), leg(5), leg(6))
    Next
    
End Sub
'
'Public Property Get Stahl_Item(ByVal Key As String) As Stahl
'    Set Stahl_Item = Stahlsorten.Item(Key)
'End Property

Public Function AddStahl(s As Stahl) As Stahl
    Set AddStahl = AddMaterial(s)
    Stahlsorten.Add s, s.Key
End Function

Public Function AddBaustahl(s As Stahl) As Stahl
    Set AddBaustahl = AddStahl(s)
    Static K1 As String
    Static New_k1 As String: New_k1 = s.Key1
    Dim K2 As String: K2 = s.Key2
    Dim nl As CCollection 'NamedList
    If K1 <> New_k1 Then
        K1 = New_k1
        Set nl = MNew.CCollection(True, , K1)
        BStahlNames.Add nl, K1
    Else
        Set nl = BStahlNames.Item(K1)
    End If
    nl.Add K2, K2
End Function

Public Function AddMBaustahl(s As Stahl) As Stahl
    Set AddMBaustahl = AddStahl(s)
    Static K1 As String
    Static New_k1 As String: New_k1 = s.Key1
    Dim K2 As String: K2 = s.Key2
    Dim nl As CCollection 'NamedList
    If K1 <> New_k1 Then
        K1 = New_k1
        'Set nl = MNew.NamedList(K1)
        Set nl = MNew.CCollection(True, , K1)
        MStahlNames.Add nl, K1
    Else
        Set nl = MStahlNames.Item(K1)
    End If
    nl.Add K2, K2
End Function

Public Function AddBetonstahl(s As Stahl) As Stahl
    Set AddBetonstahl = AddStahl(s)
    Betonstahl.Add s, s.Key
End Function

Public Function AddSpannstahl(s As Stahl) As Stahl
    Set AddSpannstahl = AddStahl(s)
    Spannstahl.Add s, s.Key
End Function

Public Function AddBeschichtet(s As Stahl) As Stahl
    Set AddBeschichtet = AddStahl(s)
    Beschichtet.Add s, s.Key
End Function

Public Function AddSpundbohle(s As Stahl) As Stahl
    Set AddSpundbohle = AddStahl(s)
    Spundbohlen.Add s, s.Key
End Function

'Public Sub Stahlsorten_ToBox(aCmb As ComboBox)
'    Materials_ToBox Stahlsorten, aCmb
'End Sub

'Public Sub Baustahl_ToBox(aCMBNam As ComboBox)
'    aCMBNam.Clear
'    Dim i  As Long
'    Dim nl As CCollection
'    Dim c As Long: c = BStahlNames.Count
'    For i = 1 To c
'        Set nl = BStahlNames.Item(i)
'        aCMBNam.AddItem nl.Key
'    Next
'End Sub

Public Sub BaustahlDicken_ToBox(ByVal Key As String, aCMBDick As ComboBox)
    If Len(Key) = 0 Then Exit Sub
    aCMBDick.Clear
    Dim i As Long, n As String
    Dim nl As CCollection
    If Not BStahlNames.Contains(Key) Then Exit Sub
    Set nl = BStahlNames.Item(Key)
    nl.ToComboBox aCMBDick
    
    'For i = 1 To nl.Count
    '    n = nl.Item(i)
    '    aCMBDick.AddItem n
    'Next
End Sub
'
Public Function BaustahlDicken_Contains(ByVal Key1 As String, bstDicke As String) As Boolean
    Dim nl As CCollection: Set nl = BStahlNames.Item(Key1)
    BaustahlDicken_Contains = nl.Contains(bstDicke)
End Function

'Public Sub MBaustahl_ToBox(aCMBNam As ComboBox)
'    'aCMBNam.Clear
'    'Dim i  As Long
'    'Dim nl As CCollection
'    'Dim c As Long: c = MStahlNames.Count
'    MStahlNames.ToComboBox aCMBNam
'    'For i = 1 To c
'    '    Set nl = MStahlNames.Item(i)
'    '    aCMBNam.AddItem nl.Key
'    'Next
'End Sub
'
Public Sub MBaustahlDicken_ToBox(ByVal Key1 As String, aCMBDick As ComboBox)
    If Len(Key1) = 0 Then Exit Sub
    aCMBDick.Clear
    Dim i As Long, n As String
    Dim nl As CCollection
    'If Not Col_Contains(MStahlNames, Key1) Then Exit Sub
    If Not MStahlNames.Contains(Key1) Then Exit Sub
    Set nl = MStahlNames.Item(Key1)
    For i = 1 To nl.Count
        n = nl.Item(i)
        aCMBDick.AddItem n
    Next
End Sub
'
Public Function MBaustahlDicken_Contains(ByVal Key1 As String, bstDicke As String) As Boolean
    Dim nl As CCollection: Set nl = MStahlNames.Item(Key1)
    MBaustahlDicken_Contains = nl.Contains(bstDicke)
End Function

'Public Sub Betonstahl_ToBox(aCmb As ComboBox)
'    Materials_ToBox Betonstahl, aCmb
'End Sub

'Public Sub Spannstahl_ToBox(aCmb As ComboBox)
'    Materials_ToBox Spannstahl, aCmb
'End Sub

'Public Sub Beschichtet_ToBox(aCmb As ComboBox)
'    Materials_ToBox Beschichtet, aCmb
'End Sub

'Public Sub Spundbohlen_ToBox(aCmb As ComboBox)
'    Materials_ToBox Spundbohlen, aCmb
'End Sub

'Public Sub Edelstahl_ToBox(aCmb As ComboBox)
'    'Materials_ToBox Edelstahl, aCMB
'End Sub
'
'Public Function Col_Contains(Col As Collection, Key As String) As Boolean
'    'for this Function all credits go to the incredible www.vb-tec.de alias Jost Schwider
'    'you can find the original Version of this function here: https://vb-tec.de/collctns.htm
'    On Error Resume Next
''  '"Extras->Optionen->Allgemein->Unterbrechen bei Fehlern->Bei nicht verarbeiteten Fehlern"
'    If IsEmpty(Col(Key)) Then: 'DoNothing
'    Col_Contains = (Err.Number = 0)
'    On Error GoTo 0
'End Function
Sub InitAluminiumLegs()
    Set AluKnetLegs = MNew.CCollection(True, , "AluKnetLegs")
    Set AluGussLegs = MNew.CCollection(True, , "AluGussLegs")
End Sub

Sub InitBodenMats()
    Set BodenMats = MNew.CCollection(True, , "BodenMats")
    Dim bod As Boden
    Dim nam As String: nam = "Kies"
    Dim bhbt As EBodenHauptbestandteil
    Dim mb0 As MatBereich: Set mb0 = MNew.MatBereich(, 0, 0)
    Dim stfg As EBodenStufung
    Dim kv As Double
    Dim kb As Double
    bhbt = EBodenHauptbestandteil.bhbt_Kies
    stfg = EBodenStufung.bstf_enggestuft: kv = 0.01: kb = 0.2
    BodenMats.Add MNew.Boden(nam & " qc<7,5/GE/CU<6", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 30, 32.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 6), MNew.MatBereich(, 20, 45), MNew.MatBereich(, 16, 16), MNew.MatBereich(, 8.5, 8.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 3, 7.5), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc=7,5-15/GE/CU<6", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 32.5, 37.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 6), MNew.MatBereich(, 45, 90), MNew.MatBereich(, 17, 17), MNew.MatBereich(, 9.5, 9.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 7.5, 15), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc>15/GE/CU<6", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 35, 40), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 6), MNew.MatBereich(, 90, 150), MNew.MatBereich(, 18, 18), MNew.MatBereich(, 10.5, 10.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 15, 25), 0, 0, 0, 0.2, 0)
    
    stfg = EBodenStufung.bstf_weitgestuft: kv = 0.000001: kb = 0.01 '1.0E-06 1.0E-02
    BodenMats.Add MNew.Boden(nam & " qc<7,5/GW,GI/CU>15", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 30, 32.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 15, 100), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 20, 45), MNew.MatBereich(, 16.5, 16.5), MNew.MatBereich(, 9, 9), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 3, 7.5), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc=7,5-15/GW,GI/CU>15", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 32.5, 37.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 15, 100), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 45, 90), MNew.MatBereich(, 18, 18), MNew.MatBereich(, 10.5, 10.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 7.5, 15), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc>15/GW,GI/CU>15", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 35, 40), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 15, 100), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 90, 120), MNew.MatBereich(, 19.5, 19.5), MNew.MatBereich(, 12, 12), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 15, 25), 0, 0, 0, 0.2, 0)
    
    stfg = EBodenStufung.bstf_none
    BodenMats.Add MNew.Boden(nam & " qc<7,5/GU,GT", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 30, 32.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 0), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 20, 45), MNew.MatBereich(, 17, 17), MNew.MatBereich(, 9.5, 9.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 3, 7.5), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc=7,5-15/GU,GT", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 32.5, 37.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 0), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 45, 90), MNew.MatBereich(, 19, 19), MNew.MatBereich(, 11.5, 11.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 7.5, 15), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc>15/GU,GT", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 35, 40), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 0), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 90, 150), MNew.MatBereich(, 21, 21), MNew.MatBereich(, 13.5, 13.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 15, 25), 0, 0, 0, 0.2, 0)
    
    bhbt = EBodenHauptbestandteil.bhbt_Kies Or EBodenHauptbestandteil.bhbt_Sand Or EBodenHauptbestandteil.bhbt_Schluff
    nam = "Kies-Sand-Feinkorngemisch"
    BodenMats.Add MNew.Boden(nam & " qc<7,5/GU*,GT*", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 30, 32.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 0), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 16.5, 37.5), MNew.MatBereich(, 16.5, 16.5), MNew.MatBereich(, 9, 9), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 3, 7.5), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc=7,5-15/GU*,GT*", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 32.5, 37), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 0), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 37.5, 75), MNew.MatBereich(, 18, 18), MNew.MatBereich(, 10.5, 10.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 7.5, 15), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc>15/GU*,GT*", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 35, 37.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 0), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 75, 125), MNew.MatBereich(, 19.5, 19.5), MNew.MatBereich(, 12, 12), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 15, 25), 0, 0, 0, 0.2, 0)
    
    bhbt = EBodenHauptbestandteil.bhbt_GrobSand
    nam = "Grobsand"
    BodenMats.Add MNew.Boden(nam & " qc<7,5/SE/CU<6", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 30, 32.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 6), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 13, 2, 30), MNew.MatBereich(, 16, 16), MNew.MatBereich(, 8.5, 8.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 3, 7.5), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc=7,5-15/SE/CU<6", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 32.5, 37.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 6), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 30, 60), MNew.MatBereich(, 17, 17), MNew.MatBereich(, 6.5, 6.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 7.5, 15), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc>15/SE/CU<6", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 35, 40), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 6), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 60, 100), MNew.MatBereich(, 18, 18), MNew.MatBereich(, 10.5, 10.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 15, 25), 0, 0, 0, 0.2, 0)
    
    bhbt = EBodenHauptbestandteil.bhbt_FeinSand
    nam = "Feinsand"
    BodenMats.Add MNew.Boden(nam & " qc<7,5/SE/CU<6", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 30, 32.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 6), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 11.6, 26.3), MNew.MatBereich(, 16, 16), MNew.MatBereich(, 8.5, 8.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 3, 7.5), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc=7,5-15/SE/CU<6", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 32.5, 37.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 6), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 26.3, 52.5), MNew.MatBereich(, 17, 17), MNew.MatBereich(, 9.5, 9.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 7.5, 15), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc>15/SE/CU<6", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 35, 40), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 0, 6), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 52.5, 87.5), MNew.MatBereich(, 18, 18), MNew.MatBereich(, 10.5, 10.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 15, 25), 0, 0, 0, 0.2, 0)
    
    bhbt = EBodenHauptbestandteil.bhbt_Sand
    nam = "Sand, weit gestuft": stfg = EBodenStufung.bstf_weitgestuft
    BodenMats.Add MNew.Boden(nam & " qc<7,5/SW,SI/6<cu<15", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 30, 32.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 6, 15), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 15, 20), MNew.MatBereich(, 16.5, 16.5), MNew.MatBereich(, 9, 9), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 3, 7.5), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc=7,5-15/SW,SI/6<cu<15", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 32.5, 37.5), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 6, 15), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 20, 40), MNew.MatBereich(, 18, 18), MNew.MatBereich(, 10.5, 10.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 7.5, 15), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc>15/SW,SI/6<cu<15", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 35, 40), 0, 0, -100, mb0.Clone, MNew.MatBereich(, 6, 15), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 60, 80), MNew.MatBereich(, 19.5, 19.5), MNew.MatBereich(, 12, 12), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 15, 25), 0, 0, 0, 0.2, 0)
    
    nam = "Sand"
    BodenMats.Add MNew.Boden(nam & " qc<7,5/SU,ST/d<0,06mm<15%", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 30, 32.5), 0, 0, -100, mb0.Clone, mb0.Clone, mb0.Clone, MNew.MatBereich(, 15, 20), MNew.MatBereich(, 16, 16), MNew.MatBereich(, 8.5, 8.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 3, 7.5), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc=7,5-15/SU,ST/d<0,06mm<15%", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 32.5, 37.5), 0, 0, -100, mb0.Clone, mb0.Clone, mb0.Clone, MNew.MatBereich(, 20, 40), MNew.MatBereich(, 17, 17), MNew.MatBereich(, 9.5, 9.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 7.5, 15), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc>15/SU,ST/d<0,06mm<15%", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 35, 40), 0, 0, -100, mb0.Clone, mb0.Clone, mb0.Clone, MNew.MatBereich(, 60, 80), MNew.MatBereich(, 18, 18), MNew.MatBereich(, 10.5, 10.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 15, 25), 0, 0, 0, 0.2, 0)
    
    
    BodenMats.Add MNew.Boden(nam & " qc<7,5/SU*,ST/d<0,06mm<15%", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 30, 32.5), 0, 0, -100, mb0.Clone, mb0.Clone, mb0.Clone, MNew.MatBereich(, 5, 15), MNew.MatBereich(, 16.5, 16.5), MNew.MatBereich(, 9, 9), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 3, 7.5), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc=7,5-15/SU*,ST/d<0,06mm<15%", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 32.5, 37.5), 0, 0, -100, mb0.Clone, mb0.Clone, mb0.Clone, MNew.MatBereich(, 15, 35), MNew.MatBereich(, 18, 18), MNew.MatBereich(, 10.5, 10.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 7.5, 15), 0, 0, 0, 0.2, 0)
    BodenMats.Add MNew.Boden(nam & " qc>15/SU*,ST/d<0,06mm<15%", "", bhbt, 0, 0, 0, stfg, MNew.MatBereich(, 35, 40), 0, 0, -100, mb0.Clone, mb0.Clone, mb0.Clone, MNew.MatBereich(, 35, 50), MNew.MatBereich(, 19.5, 19.5), MNew.MatBereich(, 12, 12), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 15, 25), 0, 0, 0, 0.2, 0)
    
    Dim kstz As EBodenKonsistenz
    bhbt = EBodenHauptbestandteil.bhbt_Schluff
    nam = "Schluff, UL"
    kstz = EBodenKonsistenz.bktz_weich:    BodenMats.Add MNew.Boden(nam & " weich", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 27.5, 32.5), 0, 0, -100, MNew.MatBereich(, 0, 0), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 5, 60), MNew.MatBereich(, 3, 4), MNew.MatBereich(, 17.5, 17.5), MNew.MatBereich(, 9, 9), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_steif:    BodenMats.Add MNew.Boden(nam & " steif", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 27.5, 32.5), 0, 0, -100, MNew.MatBereich(, 2, 5), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 20, 150), MNew.MatBereich(, 4, 7), MNew.MatBereich(, 18.5, 18.5), MNew.MatBereich(, 10, 10), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_halbfest: BodenMats.Add MNew.Boden(nam & " halbfest", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 27.5, 32.5), 0, 0, -100, MNew.MatBereich(, 5, 10), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 50, 300), MNew.MatBereich(, 7, 10), MNew.MatBereich(, 19.5, 19.5), MNew.MatBereich(, 11, 11), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    
    nam = "Schluff, UM"
    kstz = EBodenKonsistenz.bktz_weich:    BodenMats.Add MNew.Boden(nam & " weich", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 25, 30), 0, 0, -100, MNew.MatBereich(, 0, 0), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 5, 60), MNew.MatBereich(, 2, 3), MNew.MatBereich(, 16.5, 16.5), MNew.MatBereich(, 8.5, 8.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_steif:    BodenMats.Add MNew.Boden(nam & " steif", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 25, 30), 0, 0, -100, MNew.MatBereich(, 5, 10), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 20, 150), MNew.MatBereich(, 3, 5), MNew.MatBereich(, 18, 18), MNew.MatBereich(, 9.5, 9.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_halbfest: BodenMats.Add MNew.Boden(nam & " halbfest", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 25, 30), 0, 0, -100, MNew.MatBereich(, 10, 15), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 50, 300), MNew.MatBereich(, 5, 7), MNew.MatBereich(, 19.5, 19.5), MNew.MatBereich(, 10.5, 10.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    
    bhbt = EBodenHauptbestandteil.bhbt_Ton
    nam = "Ton, TL"
    kstz = EBodenKonsistenz.bktz_weich:    BodenMats.Add MNew.Boden(nam & " weich", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 25, 30), 0, 0, -100, MNew.MatBereich(, 0, 0), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 5, 60), MNew.MatBereich(, 1, 2), MNew.MatBereich(, 19, 19), MNew.MatBereich(, 9, 9), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_steif:    BodenMats.Add MNew.Boden(nam & " steif", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 25, 30), 0, 0, -100, MNew.MatBereich(, 5, 10), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 20, 150), MNew.MatBereich(, 2, 3.5), MNew.MatBereich(, 20, 20), MNew.MatBereich(, 10, 10), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_halbfest: BodenMats.Add MNew.Boden(nam & " halbfest", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 25, 30), 0, 0, -100, MNew.MatBereich(, 10, 15), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 50, 300), MNew.MatBereich(, 3.5, 5), MNew.MatBereich(, 21, 21), MNew.MatBereich(, 11, 11), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    
    nam = "Ton, TM"
    kstz = EBodenKonsistenz.bktz_weich:    BodenMats.Add MNew.Boden(nam & " weich", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 22.5, 27.5), 0, 0, -100, MNew.MatBereich(, 5, 10), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 5, 60), MNew.MatBereich(, 1, 2), MNew.MatBereich(, 18.5, 18.5), MNew.MatBereich(, 8.5, 8.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_steif:    BodenMats.Add MNew.Boden(nam & " steif", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 22.5, 27.5), 0, 0, -100, MNew.MatBereich(, 10, 15), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 20, 150), MNew.MatBereich(, 2, 2.5), MNew.MatBereich(, 19.5, 19.5), MNew.MatBereich(, 9.5, 9.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_halbfest: BodenMats.Add MNew.Boden(nam & " halbfest", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 22.5, 27.5), 0, 0, -100, MNew.MatBereich(, 15, 20), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 50, 300), MNew.MatBereich(, 2.5, 3), MNew.MatBereich(, 20.5, 20.5), MNew.MatBereich(, 10.5, 10.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    
    nam = "Ton, TA"
    kstz = EBodenKonsistenz.bktz_weich:    BodenMats.Add MNew.Boden(nam & " weich", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 20, 25), 0, 0, -100, MNew.MatBereich(, 5, 15), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 5, 60), MNew.MatBereich(, 0.4, 0.6), MNew.MatBereich(, 17.5, 17.5), MNew.MatBereich(, 7.5, 7.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_steif:    BodenMats.Add MNew.Boden(nam & " steif", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 20, 25), 0, 0, -100, MNew.MatBereich(, 10, 20), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 20, 150), MNew.MatBereich(, 0.6, 1), MNew.MatBereich(, 18.5, 18.5), MNew.MatBereich(, 8.5, 8.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_halbfest: BodenMats.Add MNew.Boden(nam & " halbfest", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 20, 25), 0, 0, -100, MNew.MatBereich(, 15, 25), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 50, 300), MNew.MatBereich(, 1, 2), MNew.MatBereich(, 19.5, 19.5), MNew.MatBereich(, 9.5, 9.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    
    bhbt = EBodenHauptbestandteil.bhbt_Humus
    nam = "Org. Schluff/Ton"
    kstz = EBodenKonsistenz.bktz_breiig:   BodenMats.Add MNew.Boden(nam & " breiig", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 17.5, 22.5), 0, 0, -100, MNew.MatBereich(, 0, 0), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 2, 15), MNew.MatBereich(, 0.4, 0.6), MNew.MatBereich(, 14, 14), MNew.MatBereich(, 4, 4), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_weich:    BodenMats.Add MNew.Boden(nam & " weich", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 17.5, 22.5), 0, 0, -100, MNew.MatBereich(, 2, 5), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 5, 60), MNew.MatBereich(, 0.6, 1), MNew.MatBereich(, 15.5, 15.5), MNew.MatBereich(, 5.5, 5.5), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)
    kstz = EBodenKonsistenz.bktz_steif:    BodenMats.Add MNew.Boden(nam & " steif", "", bhbt, 0, 0, kstz, stfg, MNew.MatBereich(, 17.5, 22.5), 0, 0, -100, MNew.MatBereich(, 5, 10), MNew.MatBereich(, 0, 0), MNew.MatBereich(, 20, 150), MNew.MatBereich(, 1, 2), MNew.MatBereich(, 17, 17), MNew.MatBereich(, 7, 7), MNew.MatBereich(, kv, kb), MNew.MatBereich(, 0, 0), 0, 0, 0, 0.2, 0)

End Sub

Sub InitGlaeser()
    Set Glaeser = MNew.CCollection(True, , "Glaeser ")
End Sub
Sub InitEdelstahl()
    Set Edelstahl = MNew.CCollection(True, , "Edelstahl")
End Sub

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

