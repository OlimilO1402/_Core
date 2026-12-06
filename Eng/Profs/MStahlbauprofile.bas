Attribute VB_Name = "MStahlbauprofile"
Option Explicit

Private m_Profile As CCollection '(Of CCollection(Of CCollection(Of Profil)))("Profile")
Public Enum EHohlProfilTyp
    HohlProfilKreis = 1
    HohlProfilQuadrat
    HohlProfilRechteck
    HohlProfilEllipse
End Enum
'Treedefinition:
'"ProfileIH"   | "Schmal"  -> "IPN"
'              | "MBreit"  -> "IPE", "IPEa", "IPEo", "IPEv"
'              | "Breit"   -> "HEA", "HEB", "HEM", "HEAA"
'              | "ExBreit" -> "HL",  "HLZ"
'              | "Breitfl" -> "HD"
'
'"ProfileU"    | "UPN", "UPE"
'"ProfileT"    | "T", "1/2IH"
'"ProfileZ"
'"ProfileL"    | "Gleichschenklig", "Ungleichschenklig"
'"ProfileUser"
'"ProfileHohl" | "Warm" -> "Kreis", "Ellipse", "Quadrat", "Rechteck"
'              | "Kalt" -> "Kreis", "Ellipse", "Quadrat", "Rechteck"
'"ProfileSpundwand" | "Profile-U", "Profile-Z"
'"ProfileKranschienen"

Public Sub Init()
    Set m_Profile = MNew.CCollection(IsHashed:=True, Name:="Profile")
    m_Profile.Add MNew.CCollection(False, , "ProfileUser")
    InitProfileIHN
    InitProfileUN
    InitProfileHohl
End Sub

Public Function GetProfile(Path As String) As CCollection
    Dim Key As String, sa() As String: sa = Split(Path, vbTab)
    Dim i As Long, Col As CCollection: Set Col = m_Profile
    For i = 0 To UBound(sa)
        Key = sa(i)
        If Col.Contains(Key) Then
            Set Col = Col.Item(Key)
        Else
            Set Col = Nothing
            Exit For
        End If
    Next
    Set GetProfile = Col
End Function

Public Function EHohlProfilTyp_ToStr(e As EHohlProfilTyp) As String
    Dim s As String
    Select Case e
    Case EHohlProfilTyp.HohlProfilKreis
    Case EHohlProfilTyp.HohlProfilQuadrat
    Case EHohlProfilTyp.HohlProfilRechteck
    Case EHohlProfilTyp.HohlProfilEllipse
    End Select
    EHohlProfilTyp_ToStr = s
End Function

Public Sub EHohlProfilTyp_ToLBCB(LBCB)
    With LBCB
        Dim i As Long: For i = 1 To 4: .AddItem EHohlProfilTyp_ToStr(i): Next
    End With
End Sub

Private Sub InitProfileIHN()
    Dim ProfileIH  As CCollection:  Set ProfileIH = m_Profile.Add(MNew.CCollection(IsHashed:=True, Name:="ProfileIH"))
    Dim PIHSchmal  As CCollection:  Set PIHSchmal = ProfileIH.Add(MNew.CCollection(IsHashed:=True, Name:="Schmal"))
    Dim PIHMBreit  As CCollection:  Set PIHMBreit = ProfileIH.Add(MNew.CCollection(IsHashed:=True, Name:="MBreit"))
    Dim PIHBreit   As CCollection:   Set PIHBreit = ProfileIH.Add(MNew.CCollection(IsHashed:=True, Name:="Breit"))
    Dim PIHExBreit As CCollection: Set PIHExBreit = ProfileIH.Add(MNew.CCollection(IsHashed:=True, Name:="ExBreit"))
    Dim PIHBreitFl As CCollection: Set PIHBreitFl = ProfileIH.Add(MNew.CCollection(IsHashed:=True, Name:="BreitFl"))
'"ProfileIH"   | "Schmal"  -> "IPN"
'              | "MBreit"  -> "IPE", "IPEa", "IPEo", "IPEv"
'              | "Breit"   -> "HEA", "HEB", "HEM", "HEAA"
'              | "ExBreit" -> "HL",  "HLZ"
'              | "Breitfl" -> "HD"

    Dim Col As CCollection
    Dim i As Long
    Dim no As String: no = "DIN EN 10365"
    Dim a, pa
'###################################### Schmal
'    "IPN"
    Set Col = MNew.CCollection(False, Name:="IPN")
    a = Array(Array("IPN 80", 80, 42, 3.9, 5.9, 2.3), Array("IPN 100", 100, 50, 4.5, 6.8, 2.7), Array("IPN 120", 120, 58, 5.1, 7.7, 3.1), Array("IPN 140", 140, 66, 5.7, 8.6, 3.4), Array("IPN 160", 160, 74, 6.3, 9.5, 3.8), Array("IPN 180", 180, 82, 6.9, 10.4, 4.1), Array("IPN 200", 200, 90, 7.5, 11.3, 4.5), Array("IPN 220", 220, 98, 8.1, 12.2, 4.9), _
              Array("IPN 240", 240, 106, 8.7, 13.1, 5.2), Array("IPN 260", 260, 113, 9.4, 14.1, 5.6), Array("IPN 280", 280, 119, 10.1, 15.2, 6.1), Array("IPN 300", 300, 125, 10.8, 16.2, 6.5), Array("IPN 320", 320, 131, 11.5, 17.3, 6.9), Array("IPN 340", 340, 137, 12.2, 18.3, 7.3), Array("IPN 360", 360, 143, 13, 19.5, 7.8), Array("IPN 380", 380, 149, 13.7, 20.5, 8.2), _
              Array("IPN 400", 400, 155, 14.4, 21.6, 8.6), Array("IPN 450", 450, 170, 16.2, 24.3, 9.7), Array("IPN 500", 500, 185, 18, 27, 10.8), Array("IPN 550", 550, 200, 19, 30, 11.9), Array("IPN 600", 600, 215, 21.6, 32.4, 13))
    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(3)), CDbl(pa(5)), 14)
    Next
    PIHSchmal.Add Col
    
'###################################### Mittelbreit
'OK:
    Set Col = MNew.CCollection(False, Name:="IPE")
    a = Array(Array("IPE 80", 80, 46, 3.8, 5.2, 5), Array("IPE 100", 100, 55, 4.1, 5.7, 7), Array("IPE 120", 120, 64, 4.4, 6.3, 7), Array("IPE 140", 140, 73, 4.7, 6.9, 7), Array("IPE 160", 160, 82, 5, 7.4, 9), Array("IPE 180", 180, 91, 5.3, 8, 9), Array("IPE 200", 200, 100, 5.6, 8.5, 12), Array("IPE 220", 220, 110, 5.9, 9.2, 12), Array("IPE 240", 240, 120, 6.2, 9.8, 15), _
              Array("IPE 270", 270, 135, 6.6, 10.2, 15), Array("IPE 300", 300, 150, 7.1, 10.7, 15), Array("IPE 330", 330, 160, 7.5, 11.5, 18), Array("IPE 360", 360, 170, 8, 12.7, 18), Array("IPE 400", 400, 180, 8.6, 13.5, 21), Array("IPE 450", 450, 190, 9.4, 14.6, 21), Array("IPE 500", 500, 200, 10.2, 16, 21), Array("IPE 550", 550, 210, 11.1, 17.2, 24), _
              Array("IPE 600", 600, 220, 12, 19, 24), Array("IPE 750 x 147", 753, 265, 13.2, 17, 17), Array("IPE 750 x 173", 762, 267, 14.4, 21.6, 17), Array("IPE 750 x 196", 770, 268, 15.6, 25.4, 17))

    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHMBreit.Add Col
    
'OK:
    Set Col = MNew.CCollection(False, Name:="IPEo")
    a = Array(Array("IPEo 180", 177, 91, 4.3, 6.5, 9), Array("IPEo 200", 197, 100, 4.5, 7, 12), Array("IPEo 220", 217, 110, 5, 7.7, 12), Array("IPEo 240", 237, 120, 5.2, 8.3, 15), Array("IPEo 270", 267, 135, 5.5, 8.7, 15), Array("IPEo 300", 297, 150, 6.1, 9.2, 15), Array("IPEo 330", 327, 160, 6.5, 10, 18), _
              Array("IPEo 360", 357.6, 170, 6.6, 11.5, 18), Array("IPEo 400", 397, 180, 7, 12, 21), Array("IPEo 450", 447, 190, 7.6, 13.1, 21), Array("IPEo 500", 497, 200, 8.4, 14.5, 21), Array("IPEo 550", 547, 210, 9, 15.7, 24), Array("IPEo 600", 597, 220, 9.8, 17.5, 24))
    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHMBreit.Add Col
    
'OK:
    Set Col = MNew.CCollection(False, Name:="IPEa")
    a = Array(Array("IPEa 100", 98, 55, 3.6, 4.7, 7), Array("IPEa 120", 117.6, 64, 3.8, 5.1, 7), Array("IPEa 140", 137.4, 73, 3.8, 5.6, 7), Array("IPEa 160", 157, 82, 4, 5.9, 9), Array("IPEa 180", 177, 91, 4.3, 6.5, 9), Array("IPEa 200", 197, 100, 4.5, 7, 12), Array("IPEa 220", 217, 110, 5, 7.7, 12), Array("IPEa 240", 237, 120, 5.2, 8.3, 15), Array("IPEa 270", 267, 135, 5.5, 8.7, 15), _
              Array("IPEa 300", 297, 150, 6.1, 9.2, 15), Array("IPEa 330", 327, 160, 6.5, 10, 18), Array("IPEa 360", 357.6, 170, 6.6, 11.5, 18), Array("IPEa 400", 397, 180, 7, 12, 21), Array("IPEa 450", 447, 190, 7.6, 13.1, 21), Array("IPEa 500", 497, 200, 8.4, 14.5, 21), Array("IPEa 550", 547, 210, 9, 15.7, 24), Array("IPEa 600", 597, 220, 9.8, 17.5, 24))
    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHMBreit.Add Col
'OK:
    Set Col = MNew.CCollection(False, Name:="IPEv")
    a = Array(Array("IPEv 400", 408, 182, 10.6, 17.5, 21), Array("IPEv 450", 460, 194, 12.4, 19.6, 21), Array("IPEv 500", 514, 204, 14.2, 23, 21), Array("IPEv 550", 566, 216, 17.1, 25.2, 24), Array("IPEv 600", 618, 228, 18, 28, 24))
    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHMBreit.Add Col
    
'###################################### Breit
'OK!!!!!!!::::
    Set Col = MNew.CCollection(False, Name:="HEA")
    a = Array(Array("HEA 100", 96, 100, 5, 8, 12), Array("HEA 120", 114, 120, 5, 8, 12), Array("HEA 140", 133, 140, 5.5, 8.5, 12), Array("HEA 160", 152, 160, 6, 9, 15), Array("HEA 180", 171, 180, 6, 9.5, 15), Array("HEA 200", 190, 200, 6.5, 10, 18), Array("HEA 220", 210, 220, 7, 11, 18), Array("HEA 240", 230, 240, 7.5, 12, 21), _
              Array("HEA 260", 250, 260, 7.5, 12.5, 24), Array("HEA 280", 270, 280, 8, 13, 24), Array("HEA 300", 290, 300, 8.5, 14, 27), Array("HEA 320", 310, 300, 9, 15.5, 27), Array("HEA 340", 330, 300, 9.5, 16.5, 27), Array("HEA 360", 350, 300, 10, 17.5, 27), Array("HEA 400", 390, 300, 11, 19, 27), Array("HEA 450", 440, 300, 11.5, 21, 27), _
              Array("HEA 500", 490, 300, 12, 23, 27), Array("HEA 550", 540, 300, 12.5, 24, 27), Array("HEA 600", 590, 300, 13, 25, 27), Array("HEA 650", 640, 300, 13.5, 26, 27), Array("HEA 700", 690, 300, 14.5, 27, 27), Array("HEA 800", 790, 300, 15, 28, 30), Array("HEA 900", 890, 300, 16, 30, 30), Array("HEA 1000", 990, 300, 16.5, 31, 30))

    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHBreit.Add Col
    
'OK!!!!!!!::::
    Set Col = MNew.CCollection(False, Name:="HEB")
    a = Array(Array("HEB 100", 100, 100, 6, 10, 12), Array("HEB 120", 120, 120, 6.5, 11, 12), Array("HEB 140", 140, 140, 7, 12, 12), Array("HEB 160", 160, 160, 8, 13, 15), Array("HEB 180", 180, 180, 8.5, 14, 15), Array("HEB 200", 200, 200, 9, 15, 18), Array("HEB 220", 220, 220, 9.5, 16, 18), Array("HEB 240", 240, 240, 10, 17, 21), Array("HEB 260", 260, 260, 10, 17.5, 24), _
              Array("HEB 280", 280, 280, 10.5, 18, 24), Array("HEB 300", 300, 300, 11, 19, 27), Array("HEB 320", 320, 300, 11.5, 20.5, 27), Array("HEB 340", 340, 300, 12, 21.5, 27), Array("HEB 360", 360, 300, 12.5, 22.5, 27), Array("HEB 400", 400, 300, 13.5, 24, 27), Array("HEB 450", 450, 300, 14, 26, 27), Array("HEB 500", 500, 300, 14.5, 28, 27), Array("HEB 550", 550, 300, 15, 29, 27), _
              Array("HEB 600", 600, 300, 15.5, 30, 27), Array("HEB 650", 650, 300, 16, 31, 27), Array("HEB 700", 700, 300, 17, 32, 27), Array("HEB 800", 800, 300, 17.5, 33, 30), Array("HEB 900", 900, 300, 18.5, 35, 30), Array("HEB 1000", 1000, 300, 19, 36, 30))
    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHBreit.Add Col
    
'OK!!!!!!!::::
    Set Col = MNew.CCollection(False, Name:="HEM")
    a = Array(Array("HEM 100", 120, 106, 12, 20, 12), Array("HEM 120", 140, 126, 12.5, 21, 12), Array("HEM 140", 160, 146, 13, 22, 12), Array("HEM 160", 180, 166, 14, 23, 15), Array("HEM 180", 200, 186, 14.5, 24, 15), Array("HEM 200", 220, 206, 15, 25, 18), Array("HEM 220", 240, 226, 15.5, 26, 18), Array("HEM 240", 270, 248, 18, 32, 21), _
              Array("HEM 260", 290, 268, 18, 32.5, 24), Array("HEM 280", 310, 288, 18.5, 33, 24), Array("HEM 300", 340, 310, 21, 39, 27), Array("HEM 320", 359, 309, 21, 40, 27), Array("HEM 340", 377, 309, 21, 40, 27), Array("HEM 360", 395, 308, 21, 40, 27), Array("HEM 400", 432, 307, 21, 40, 27), Array("HEM 450", 478, 307, 21, 40, 27), _
              Array("HEM 500", 524, 306, 21, 40, 27), Array("HEM 550", 572, 306, 21, 40, 27), Array("HEM 600", 620, 305, 21, 40, 27), Array("HEM 650", 668, 305, 21, 40, 27), Array("HEM 700", 716, 304, 21, 40, 27), Array("HEM 800", 814, 303, 21, 40, 30), Array("HEM 900", 910, 302, 21, 40, 30), Array("HEM 1000", 1008, 302, 21, 40, 30))
    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHBreit.Add Col
    
'OK!!!!!!!::::
    Set Col = MNew.CCollection(False, Name:="HEAA")
    a = Array(Array("HEAA 100", 91, 100, 4.2, 5.5, 12), Array("HEAA 120", 109, 120, 4.2, 5.5, 12), Array("HEAA 140", 128, 140, 4.3, 6, 12), Array("HEAA 160", 148, 160, 4.5, 7, 15), Array("HEAA 180", 167, 180, 5, 7.5, 15), Array("HEAA 200", 186, 200, 5.5, 8, 18), Array("HEAA 220", 205, 220, 6, 8.5, 18), Array("HEAA 240", 224, 240, 6.5, 9, 21), _
              Array("HEAA 260", 244, 260, 6.5, 9.5, 24), Array("HEAA 280", 264, 280, 7, 10, 24), Array("HEAA 300", 283, 300, 7.5, 10.5, 27), Array("HEAA 320", 301, 300, 8, 11, 27), Array("HEAA 340", 320, 300, 8.5, 11.5, 27), Array("HEAA 360", 339, 300, 9, 12, 27), Array("HEAA 400", 378, 300, 9.5, 13, 27), Array("HEAA 450", 425, 300, 10, 13.5, 27), _
              Array("HEAA 500", 472, 300, 10.5, 14, 27), Array("HEAA 550", 522, 300, 11.5, 15, 27), Array("HEAA 600", 571, 300, 12, 15.5, 27), Array("HEAA 650", 620, 300, 12.5, 16, 27), Array("HEAA 700", 670, 300, 13, 17, 27), Array("HEAA 800", 770, 300, 14, 18, 30), Array("HEAA 900", 870, 300, 15, 20, 30), Array("HEAA 1000", 970, 300, 16, 21, 30))

    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHBreit.Add Col
    
'###################################### Extrabreit

'NOCHMAL!!!!!!!::::::::::::::
    Set Col = MNew.CCollection(False, Name:="HL")
    a = Array(Array("HL 920 x 342", 912, 418, 19, 3, 32, 24), Array("HL 920 x 365", 916, 419, 20, 3, 34, 3, 24), Array("HL 920 x 387", 921, 420, 21, 3, 36, 6, 24), Array("HL 920 x 417", 928, 422, 22, 5, 39, 9, 24), Array("HL 920 x 446", 933, 423, 24, 42, 7, 24), Array("HL 920 x 488", 942, 422, 25, 9, 47, 24), Array("HL 920 x 534", 950, 425, 28, 4, 51, 1, 24), _
              Array("HL 920 x 585", 960, 427, 31, 55, 9, 24), Array("HL 920 x 653", 972, 431, 34, 5, 62, 24), Array("HL 920 x 784", 996, 437, 40, 9, 73, 9, 24), Array("HL 920 x 967", 1028, 446, 50, 89, 9, 24), Array("HL 1000 A", 990, 400, 16, 5, 31, 30), Array("HL 1000 B", 1000, 400, 19, 36, 30), Array("HL 1000 M", 1008, 402, 21, 40, 30), Array("HL 1000 x 296", 982, 400, 16, 5, 27, 30), _
              Array("HL 1000 x 477", 1018, 404, 25, 5, 45, 30), Array("HL 1000 x 554", 1032, 408, 29, 5, 52, 30), Array("HL 1000 x 642", 1048, 412, 34, 60, 30), Array("HL 1000 x 748", 1068, 417, 39, 70, 30), Array("HL 1000 x 883", 1092, 424, 45, 5, 82, 30), Array("HL 1100 A", 1090, 400, 18, 31, 20), Array("HL 1100 B", 1100, 400, 20, 36, 20), Array("HL 1100 M", 1108, 402, 22, 40, 20), Array("HL 1100 R", 1118, 405, 26, 45, 20))
    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHExBreit.Add Col
    
    Set Col = MNew.CCollection(False, Name:="HLZ")
    a = Array(Array("HL 1100A", 1075, 458, 20, 31, 40), Array("HL 1100B", 1079, 458, 20, 33, 40), Array("HL 1100C", 1083, 459, 21, 35, 40), Array("HL 1100D", 1087, 460, 22, 37, 40))
    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHExBreit.Add Col
    
'###################################### Breitflansch Stützenprofile
'OK!!!!!!!::::
    Set Col = MNew.CCollection(False, Name:="HD")
    a = Array(Array("HD 260 x 54.1", 244, 260, 6.5, 9.5, 24), Array("HD 260 x 68.2", 250, 260, 7.5, 12.5, 24), Array("HD 260 x 93.0", 260, 260, 10, 17.5, 24), Array("HD 260 x 114", 268, 262, 12.5, 21.5, 24), Array("HD 260 x 142", 278, 265, 15.5, 26.5, 24), Array("HD 260 x 172", 290, 268, 18, 32.5, 24), Array("HD 320 x 74.2", 301, 300, 8, 11, 27), Array("HD 320 x 97.6", 310, 300, 9, 15.5, 27), Array("HD 320 x 127", 320, 300, 11.5, 20.5, 27), _
              Array("HD 320 x 158", 330, 303, 14.5, 25.5, 27), Array("HD 320 x 198", 343, 306, 18, 32, 27), Array("HD 320 x 245", 359, 309, 21, 40, 27), Array("HD 320 x 300", 375, 313, 27, 48, 27), Array("HD 360 x 134", 356, 369, 11.2, 18, 15), Array("HD 360 x 147", 360, 370, 12.3, 19.8, 15), Array("HD 360 x 162", 364, 371, 13.3, 21.8, 15), Array("HD 360 x 179", 368, 373, 15, 23.9, 15), Array("HD 360 x 196", 372, 374, 16.4, 26.2, 15), _
              Array("HD 400 x 187", 368, 391, 15, 24, 15), Array("HD 400 x 216", 375, 394, 17.3, 27.7, 15), Array("HD 400 x 237", 380, 395, 18.9, 30.2, 15), Array("HD 400 x 262", 387, 398, 21.1, 33.3, 15), Array("HD 400 x 287", 393, 399, 22.6, 36.6, 15), Array("HD 400 x 314", 399, 401, 24.9, 39.6, 15), Array("HD 400 x 347", 407, 404, 27.2, 43.7, 15), Array("HD 400 x 382", 416, 406, 29.8, 48, 15), Array("HD 400 x 421", 425, 409, 32.8, 52.6, 15), _
              Array("HD 400 x 463", 435, 412, 35.8, 57.4, 15), Array("HD 400 x 509", 446, 416, 39.1, 62.7, 15), Array("HD 400 x 551", 455, 418, 42, 67.6, 15), Array("HD 400 x 592", 465, 421, 45, 72.3, 15), Array("HD 400 x 634", 474, 424, 47.6, 77.1, 15), Array("HD 400 x 677", 483, 428, 51.2, 81.5, 15), Array("HD 400 x 744", 498, 432, 55.6, 88.9, 15), Array("HD 400 x 818", 514, 437, 60.5, 97, 15), Array("HD 400 x 900", 531, 442, 65.9, 106, 15), _
              Array("HD 400 x 990", 550, 448, 71.9, 115, 15), Array("HD 400 x 1086", 569, 454, 78, 125, 15))
    For i = LBound(a) To UBound(a)
        pa = a(i)
        Col.Add MNew.ProfilVollHIN(no, CStr(pa(0)), CDbl(pa(1)), CDbl(pa(2)), CDbl(pa(3)), CDbl(pa(4)), CDbl(pa(5)))
    Next
    PIHBreitFl.Add Col
    
End Sub

Public Sub InitProfileHohl()
    Dim i As Long, j As Long
    Dim d As Double, TA, t As Double
    Dim ProfileHohl As CCollection: Set ProfileHohl = m_Profile.Add(MNew.CCollection(IsHashed:=True, Name:="ProfileHohl"))
    Dim ProHohlWarm As CCollection: Set ProHohlWarm = ProfileHohl.Add(MNew.CCollection(IsHashed:=True, Name:="Warm"))
    Dim ProHohlKalt As CCollection: Set ProHohlKalt = ProfileHohl.Add(MNew.CCollection(IsHashed:=True, Name:="Kalt"))
    Dim Col As CCollection
    Dim Durchm, Wanddi
    'bei Kreis:
    'T kann je nach Durchmesser u.a. folgende Werte in mm annehmen:
    '2.5(1); 2.6(2); 3.0(1); 3.2(2); 4.0; 5.0; 6.0(1); 6.3; 8.0; 10.0; 12.0(1); 12.5; 14.2(2); 16.0; 20.0; 25.0; 30.0; 40.0(2); 50.0(2);
    'Weitere Profile mit folgenden Außendurchmessern D sind verfügbar:
    '21.3; 26.9; 762; 914; 1067; 1168
    Dim no0 As String: no0 = "DIN EN 10210" '0=warm
    Dim no9 As String: no9 = "DIN EN 10219" '9=kalt
    Dim nm As String, sn As String
'###################################### Kreis
    nm = "RoKr"
    Set Col = MNew.CCollection(False, Name:="Kreis")
    Durchm = Array(21.3, 26.9, 33.7, 42.4, 48.3, 60.3, 76.1, 88.9, 101.6, 114.3, 139.7, 168.3, 177.8, 193.7, 219.1, 244.5, 273, 323.9, 355.6, 406.4, 457, 508, 610, 711, 762, 813, 914, 1016, 1067, 1168, 1219)
    Wanddi = Array(Array(2.3, 2.6, 3.2), Array(2.3, 2.6, 3.2), Array(2.5, 2.6, 3.2, 4), Array(2.5, 2.6, 3.2, 4, 5), Array(2.5, 2.6, 3.2, 4, 5, 6.3), Array(2.5, 2.6, 3.2, 4, 5, 6.3), Array(2.5, 2.6, 3.2, 4, 5, 6.3, 8), Array(3, 3.2, 4, 5, 6.3, 8, 10), Array(3.2, 4, 5, 6.3, 8, 10, 12.5), _
                   Array(3.2, 4, 5, 6.3, 8, 10, 12.5), Array(4, 5, 6.3, 8, 10, 12.5), Array(4, 5, 6.3, 8, 10, 12.5, 16), Array(5, 6.3, 8, 10, 12.5, 16), Array(5, 6.3, 8, 10, 12.5, 14.2, 16, 20), Array(5, 6.3, 8, 10, 12.5, 14.2, 16, 20), Array(5, 6.3, 8, 10, 12.5, 14.2, 16, 20, 25), _
                   Array(5, 6.3, 8, 10, 12.5, 14.2, 16, 20, 25, 30), Array(5, 6.3, 8, 10, 12.5, 14.2, 16, 20, 25, 30), Array(6.3, 8, 10, 12.5, 14.2, 16, 20, 25, 30), Array(6.3, 8, 10, 12.5, 14.2, 16, 20, 25, 30, 40), Array(6.3, 8, 10, 12.5, 14.2, 16, 20, 25, 30, 40), _
                   Array(6.3, 8, 10, 12.5, 14.2, 16, 20, 25, 30, 40, 50), Array(6.3, 8, 10, 12.5, 14.2, 16, 20, 25, 30, 40, 50), Array(6.3, 8, 10, 12.5, 14.2, 16, 20, 25, 30, 40, 50, 60), Array(6.3, 8, 10, 12.5, 14.2, 16, 20, 25, 30, 40, 50), Array(8, 10, 12.5, 14.2, 16, 20, 25, 30), _
                   Array(8, 10, 12.5, 14.2, 16, 20, 25, 30), Array(8, 10, 12.5, 14.2, 16, 20, 25, 30), Array(10, 12.5, 14.2, 16, 20, 25, 30), Array(10, 12.5, 14.2, 16, 20, 25), Array(10, 12.5, 14.2, 16, 20, 25))
    For i = 0 To UBound(Durchm)
        d = Durchm(i):      TA = Wanddi(i)
        For j = 0 To UBound(TA)
            t = CDbl(TA(j))
            sn = nm & "-" & d & "x" & t
            Col.Add MNew.ProfilHohlKrEl(no0, sn, d, d, t)
        Next
    Next
    ProHohlWarm.Add Col
    Set Col = MNew.CCollection(False, Name:="Kreis")
    Durchm = Array(21.3, 26.9, 33.7, 42.4, 48.3, 60.3, 76.1, 88.9, 101.6, 114.3, 139.7, 168.3, 177.8, 193.7, 219.1, 244.5, 273, 323.9, 355.6, 406.4, 457, 508, 610, 711, 762, 813, 914, 1016, 1067, 1168, 1219)
    Wanddi = Array(Array(2, 2.5, 3), Array(2, 2.5, 3), Array(2, 2.5, 3), Array(2, 2.5, 3, 4), Array(2, 2.5, 3, 4, 5), Array(2, 2.5, 3, 4, 5), Array(2, 2.5, 3, 4, 5, 6, 6.3), Array(2, 2.5, 3, 4, 5, 6, 6.3), Array(2, 2.5, 3, 4, 5, 6, 6.3), Array(2.5, 3, 4, 5, 6, 6.3, 8), Array(3, 4, 5, 6, 6.3, 8, 10), _
                   Array(3, 4, 5, 6, 6.3, 8, 10), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5), Array(5, 6, 6.3, 8, 10, 12, 12.5), Array(5, 6, 6.3, 8, 10, 12, 12.5), Array(5, 6, 6.3, 8, 10, 12, 12.5), _
                   Array(5, 6, 6.3, 8, 10, 12, 12.5, 16, 20), Array(6, 6.3, 8, 10, 12, 12.5, 16, 20, 25), Array(6, 6.3, 8, 10, 12, 12.5, 16, 20, 25, 30), Array(6, 6.3, 8, 10, 12, 12.5, 16, 20, 25, 30), Array(6, 6.3, 8, 10, 12, 12.5, 16, 20, 25, 30), Array(6, 6.3, 8, 10, 12, 12.5, 16, 20, 25, 30), _
                   Array(6, 6.3, 8, 10, 12, 12.5, 16, 20, 25, 30), Array(8, 10, 12, 12.5, 16, 20, 25, 30), Array(8, 10, 12, 12.5, 16, 20, 25, 30), Array(8, 10, 12, 12.5, 16, 20, 25, 30), Array(10, 12, 12.5, 16, 20, 25, 30), Array(10, 12, 12.5, 16, 20, 25), Array(10, 12, 12.5, 16, 20, 25))
    For i = 0 To UBound(Durchm)
        d = Durchm(i):      TA = Wanddi(i)
        For j = 0 To UBound(TA)
            t = CDbl(TA(j))
            sn = nm & "-" & d & "x" & t
            Col.Add MNew.ProfilHohlKrEl(no9, sn, d, d, t, True)
        Next
    Next
    ProHohlKalt.Add Col
'###################################### Ellipse
    nm = "RoEl"
    Set Col = MNew.CCollection(False, Name:="Ellipse")
    Dim HB, HBs
    Dim TT, TTs
    HBs = Array(Array(120, 60), Array(150, 75), Array(180, 90), Array(200, 100), Array(220, 110), Array(250, 125), Array(300, 150), Array(320, 160), Array(400, 200), Array(480, 240), Array(500, 250))
    TTs = Array(Array(3.2, 4, 5, 6, 8), Array(4, 5, 6, 6.3, 8, 10), Array(6, 8, 10), Array(6.3, 8, 10, 12.5), Array(6, 8, 10), Array(6, 6.3, 8, 10, 12, 12.5), Array(8, 10, 12.5, 16), Array(8, 10, 12, 14), Array(8, 10, 12, 12.5, 14), Array(10, 12, 14), Array(10, 12.5, 16))
    For i = 0 To UBound(HBs)
        HB = HBs(i):        TT = TTs(i)
        For j = 0 To UBound(TT)
            t = CDbl(TT(j))
            sn = nm & "-" & CDbl(HB(0)) & "x" & CDbl(HB(1)) & "x" & t
            Col.Add MNew.ProfilHohlKrEl(no0, sn, CDbl(HB(0)), CDbl(HB(1)), t)
        Next
    Next
    ProHohlWarm.Add Col
    Set Col = MNew.CCollection(False, Name:="Ellipse")
    HBs = Array(Array(120, 60), Array(150, 75), Array(180, 90), Array(200, 100), Array(220, 110), Array(250, 125), Array(320, 160), Array(400, 200), Array(480, 240))
    TTs = Array(Array(3.2, 4, 5, 6), Array(4, 5, 6, 6.3, 8, 10), Array(6, 8, 10), Array(6.3, 8, 10, 12.5), Array(6, 8, 10), Array(6, 6.3, 8, 10, 12, 12.5), Array(8, 10, 12), Array(8, 10, 12, 12.5), Array(10, 12))
    For i = 0 To UBound(HBs)
        HB = HBs(i):        TT = TTs(i)
        For j = 0 To UBound(TT)
            t = CDbl(TT(j))
            sn = nm & "-" & CDbl(HB(0)) & "x" & CDbl(HB(1)) & "x" & t
            Col.Add MNew.ProfilHohlKrEl(no9, sn, CDbl(HB(0)), CDbl(HB(1)), t, True)
        Next
    Next
    ProHohlKalt.Add Col
'###################################### Quadrat
    nm = "RoQu"
    Set Col = MNew.CCollection(False, Name:="Quadrat")
    HBs = Array(40, 50, 60, 70, 80, 90, 100, 120, 140, 150, 160, 180, 200, 220, 250, 260, 300, 350, 400)
    TTs = Array(Array(2.6, 3.2, 4, 5), Array(2.6, 3.2, 4, 5, 6.3), Array(2.6, 3.2, 4, 5, 6.3, 8), Array(3.2, 4, 5, 6.3, 8), Array(3.2, 4, 5, 6.3, 8, 10), Array(4, 5, 6.3, 8, 10), Array(4, 5, 6.3, 8, 10, 12.5), Array(5, 6.3, 8, 10, 12.5, 16), Array(5, 6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), _
                Array(6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(5, 6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20), Array(5, 6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(5, 6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), _
                Array(6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(10, 12.5, 14.2, 16, 17.5, 20, 25))
    For i = 0 To UBound(HBs)
        HB = HBs(i):        TT = TTs(i)
        For j = 0 To UBound(TT)
            t = CDbl(TT(j))
            sn = nm & "-" & CDbl(HB) & "x" & t
            Col.Add MNew.ProfilHohlQuRe(no0, sn, CDbl(HB), CDbl(HB), t)
        Next
    Next
    ProHohlWarm.Add Col
    Set Col = MNew.CCollection(False, Name:="Quadrat")
    HBs = Array(20, 25, 30, 40, 50, 60, 70, 80, 90, 100, 120, 140, 150, 160, 180, 200, 220, 250, 260, 300, 350, 400)
    TTs = Array(Array(2), Array(2, 2.5, 3), Array(2, 2.5, 3), Array(2, 2.5, 3, 4), Array(2, 2.5, 3, 4, 5), Array(2, 2.5, 3, 4, 5, 6, 6.3), Array(2.5, 3, 4, 5, 6, 6.3), Array(3, 4, 5, 6, 6.3, 8), Array(3, 4, 5, 6, 6.3, 8), Array(3, 4, 5, 6, 6.3, 8, 10, 12, 12.5), Array(3, 4, 5, 6, 6.3, 8, 10, 12, 12.5), _
                Array(4, 5, 6, 6.3, 8, 10, 12, 12.5), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5, 16), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5, 16), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5, 16), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5, 16), Array(5, 6, 6.3, 8, 10, 12, 12.5, 16), Array(5, 6, 6.3, 8, 10, 12, 12.5, 16), _
                Array(6, 6.3, 8, 10, 12, 12.5, 16), Array(6, 6.3, 8, 10, 12, 12.5, 16), Array(8, 10, 12, 12.5, 16, 10, 12, 12.5, 16), Array(10, 12, 12.5, 16))
    For i = 0 To UBound(HBs)
        HB = HBs(i):        TT = TTs(i)
        For j = 0 To UBound(TT)
            t = CDbl(TT(j))
            sn = nm & "-" & CDbl(HB) & "x" & t
            Col.Add MNew.ProfilHohlQuRe(no9, sn, CDbl(HB), CDbl(HB), t, , , True)
        Next
    Next
    ProHohlKalt.Add Col
'###################################### Rechteck
    nm = "RoRe"
    Set Col = MNew.CCollection(False, Name:="Rechteck")
    HBs = Array(Array(50, 30), Array(60, 40), Array(80, 40), Array(90, 50), Array(100, 50), Array(100, 60), Array(120, 60), Array(120, 80), Array(140, 80), Array(150, 100), Array(160, 80), _
                Array(180, 100), Array(200, 120), Array(250, 150), Array(260, 140), Array(260, 180), Array(300, 200), Array(350, 250), Array(400, 260), Array(450, 250), Array(500, 300))

    TTs = Array(Array(2.6, 3.2, 4, 5), Array(2.6, 3.2, 4, 5, 6.3), Array(3.2, 4, 5, 6.3, 8, 10, 12.5), Array(3.2, 4, 5, 6.3, 8, 10, 12.5), Array(3.2, 4, 5, 6.3, 8, 10, 12.5), Array(3.2, 4, 5, 6.3, 8, 10, 12.5), Array(4, 5, 6.3, 8, 10, 12.5), Array(4, 5, 6.3, 8, 10, 12.5, 14.2), Array(4, 5, 6.3, 8, 10, 12.5, 14.2), _
                Array(4, 5, 6.3, 8, 10, 12.5, 14.2, 16), Array(4, 5, 6.3, 8, 10, 12.5, 14.2, 16), Array(4, 5, 6.3, 8, 10, 12.5, 14.2, 16, 17.5), Array(4, 5, 6.3, 8, 10, 12.5, 16, 17.5, 20, 25, 25), Array(6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(6.3, 7.1, 8, 8.8, 10, 11, 12.5, 14.2, 16, 17.5, 20), _
                Array(6.3, 8.2, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(6.3, 8, 10, 12.5, 14.2, 16, 17.5, 20), Array(8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(8, 10, 12.5, 14.2, 16, 17.5, 20, 25), Array(10, 12.5, 14.2, 16, 17.5, 20, 25))
    For i = 0 To UBound(HBs)
        HB = HBs(i):        TT = TTs(i)
        For j = 0 To UBound(TT)
            t = CDbl(TT(j))
            sn = nm & "-" & CDbl(HB(0)) & "x" & CDbl(HB(1)) & "x" & t
            Col.Add MNew.ProfilHohlQuRe(no0, sn, CDbl(HB(0)), CDbl(HB(1)), t)
        Next
    Next
    ProHohlWarm.Add Col
    Set Col = MNew.CCollection(False, Name:="Rechteck")
    HBs = Array(Array(40, 20), Array(50, 30), Array(60, 40), Array(70, 50), Array(80, 40), Array(80, 60), Array(90, 50), Array(100, 40), Array(100, 50), Array(100, 60), Array(100, 80), Array(120, 60), Array(120, 80), Array(140, 80), _
                Array(150, 100), Array(160, 80), Array(180, 100), Array(200, 100), Array(200, 120), Array(250, 150), Array(260, 180), Array(300, 100), Array(300, 150), Array(300, 200), Array(350, 250), Array(400, 200), Array(400, 300))
    TTs = Array(Array(2, 2.5, 3), Array(2, 2.5, 3, 4), Array(2, 2.5, 3, 4, 5), Array(2, 2.5, 3, 4, 5), Array(2, 2.5, 3, 4, 5), Array(2, 2.5, 3, 4, 5), Array(2, 2.5, 3, 4, 5), Array(2.5, 3, 4, 5), Array(2.5, 3, 4, 5, 6, 6.3), Array(2.5, 3, 4, 5, 6, 6.3), Array(2.5, 3, 4, 5, 6, 6.3), Array(2.5, 3, 4, 5, 6, 6.3, 8), _
                Array(3, 4, 5, 6, 6.3, 8), Array(4, 5, 6, 6.3, 8), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5), Array(4, 5, 6, 6.3, 8, 10, 12, 12.5), Array(5, 6, 6.3, 8, 10, 12, 12.5, 16), Array(5, 6.3, 8, 10, 12, 12.5, 16), _
                Array(6, 6.3, 8, 10, 12, 12.5, 16), Array(6, 6.3, 8, 10, 12, 12.5, 16), Array(6, 6.3, 8, 10, 12, 12.5, 16), Array(6, 6.3, 8, 10, 12, 12.5, 16), Array(8, 12.5, 16), Array(8, 10, 12, 12.5, 16))
    For i = 0 To UBound(HBs)
        HB = HBs(i):        TT = TTs(i)
        For j = 0 To UBound(TT)
            t = CDbl(TT(j))
            sn = nm & "-" & CDbl(HB(0)) & "x" & CDbl(HB(1)) & "x" & t
            Col.Add MNew.ProfilHohlQuRe(no9, sn, CDbl(HB(0)), CDbl(HB(1)), t, , , True)
        Next
    Next
    ProHohlKalt.Add Col
End Sub

Private Sub InitProfileUN()
    Dim ProfileU   As CCollection: Set ProfileU = m_Profile.Add(MNew.CCollection(IsHashed:=True, Name:="ProfileU"))
    Dim ProfileUPE As CCollection: Set ProfileUPE = ProfileU.Add(MNew.CCollection(False, Name:="UPE"))
    Dim ProfileUPN As CCollection: Set ProfileUPN = ProfileU.Add(MNew.CCollection(False, Name:="UPN"))
    Dim i As Long
    Dim no As String: no = "DIN EN 10365"
    Dim a, pa
    Dim Col As CCollection
    Dim nm As String
    Dim s As String
    
    nm = "UPE"
    a = Array(Array(80, 50, 4, 7, 10), Array(100, 55, 4.5, 7.5, 10), Array(120, 60, 5, 8, 12), Array(140, 65, 5, 9, 12), Array(160, 70, 5.5, 9.5, 12), Array(180, 75, 5.5, 10.5, 12), Array(200, 80, 6, 11, 13), _
              Array(220, 85, 6.5, 12, 13), Array(240, 90, 7, 12.5, 15), Array(270, 95, 7.5, 13.5, 15), Array(300, 100, 9.5, 15, 15), Array(330, 105, 11, 16, 18), Array(360, 110, 12, 17, 18), Array(400, 115, 13.5, 18, 18))
    For i = 0 To UBound(a)
        pa = a(i)
        s = nm & " " & pa(0)
        ProfileUPE.Add MNew.ProfilVollUN(no, s, pa(0), pa(1), pa(2), pa(3), , pa(4), , 0)
    Next
    
    nm = "UPN"
    a = Array(Array(50, 38, 5, 7, 7, 3.5), Array(65, 42, 5.5, 7.5, 7.5, 4), Array(80, 45, 6, 8, 8, 4), Array(100, 50, 6, 8.5, 8.5, 4.5), Array(120, 55, 7, 9, 9, 4.5), Array(140, 60, 7, 10, 10, 5), _
              Array(160, 65, 7.5, 10.5, 10.5, 5.5), Array(180, 70, 8, 11, 11, 5.5), Array(200, 75, 8.5, 11.5, 11.5, 6), Array(220, 80, 9, 12.5, 12.5, 6.5), Array(240, 85, 9.5, 13, 13, 6.5), Array(260, 90, 10, 14, 14, 7), _
              Array(280, 95, 10, 15, 15, 7.5), Array(300, 100, 10, 16, 16, 8), Array(320, 100, 14, 17.5, 17.5, 8.8), Array(350, 100, 14, 16, 16, 8), Array(380, 102, 13.5, 16, 16, 8), Array(400, 110, 14, 18, 18, 9))
    For i = 0 To UBound(a)
        pa = a(i)
        s = nm & " " & pa(0)
        ProfileUPN.Add MNew.ProfilVollUN(no, s, pa(0), pa(1), pa(2), pa(3), , pa(4), pa(5))
    Next
End Sub

'Public Function ProfileHohl10210Kreis_ToStr() As String
'    ProfileHohl10210Kreis_ToStr = Profile_ToStr(ProfileHohl10210Kreis)
'End Function
'Public Function ProfileHohl10210Ellipse_ToStr() As String
'    ProfileHohl10210Ellipse_ToStr = Profile_ToStr(ProfileHohl10210Ellipse)
'End Function
'Public Function ProfileHohl10210Quadrat_ToStr() As String
'    ProfileHohl10210Quadrat_ToStr = Profile_ToStr(ProfileHohl10210Quadrat)
'End Function
'Public Function ProfileHohl10210Rechteck_ToStr() As String
'    ProfileHohl10210Rechteck_ToStr = Profile_ToStr(ProfileHohl10210Rechteck)
'End Function
'
'Public Function ProfileHohl10219Kreis_ToStr() As String
'    ProfileHohl10219Kreis_ToStr = Profile_ToStr(ProfileHohl10219Kreis)
'End Function
'Public Function ProfileHohl10219Ellipse_ToStr() As String
'    ProfileHohl10219Ellipse_ToStr = Profile_ToStr(ProfileHohl10219Ellipse)
'End Function
'Public Function ProfileHohl10219Quadrat_ToStr() As String
'    ProfileHohl10219Quadrat_ToStr = Profile_ToStr(ProfileHohl10219Quadrat)
'End Function
'Public Function ProfileHohl10219Rechteck_ToStr() As String
'    ProfileHohl10219Rechteck_ToStr = Profile_ToStr(ProfileHohl10219Rechteck)
'End Function
'
'Public Function Profile_ToStr(col As Collection) As String
'    Dim s As String, p As Profil
'    For Each p In col: s = s & p.ToStr & vbCrLf: Next
'    Profile_ToStr = s
'End Function

'Public Sub Profile_ToLBCB(aLBCB As ListBox, col As Collection)
'    With aLBCB
'        .Clear
'        If col Is Nothing Then Exit Sub
'        Dim I As Long, n As Long: n = col.Count
'        If n = 0 Then Exit Sub
'        Dim p As Profil
'        For I = 1 To n
'            Set p = col.Item(I)
'            .AddItem p.ToStr
'        Next
'    End With
'End Sub
