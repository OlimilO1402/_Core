Attribute VB_Name = "MEinheit"
Option Explicit

Public Enum EEinheit
    ee_None
    'Temperatureinheiten
    ee_Temperaturen = 10
    ee_mmK = 12  'Millikelvin
    ee_K = 15    'Kelvin
    ee_kK = 17   'Kilokelvin
    ee_MK = 18   'MegaKelvin
    'hmm also Fahrenheit and Celsius?
    
    'Zeiteinheiten
    ee_Zeiten = 20
    ee_ns = 21   'Nanosekunde
    ee_ms = 22   'Millisekunde
    ee_s = 25    'Sekunde      'SI 1
    ee_min    'Minute
    ee_h      'Stunde
    ee_day    'Tag
    ee_mon    'Monat
    ee_yea    'Jahr
    'Längeneinheiten
    ee_Laengen = 40
    ee_nnm = 41  'Nanometer
    ee_mm = 42   'Millimeter
    ee_cm = 43   'Zentimeter
    ee_dm = 44   'Dezimeter
    ee_m = 45    'Meter        'SI 1
    ee_km = 47   'Kilometer
    'Flächeneinheiten
    ee_Flaechen = 50
    ee_mm2 = 52  'Quadratmillimeter
    ee_cm2 = 53  'Quadratcentimeter
    ee_dm2 = 54  'Quadratdezimeter
    ee_m2 = 55   'Quadratmeter      'SI 1
    ee_km2 = 57  'Quadratkilometer
    'Raumeinheiten
    ee_Raeume = 60
    ee_mm3 = 62  'Kubikmillimeter
    ee_cm3 = 63  'Kubikcentimeter
    ee_dm3 = 64  'Kubikdezimeter
    ee_m3 = 65   'Kubikmeter      'SI 1
    ee_km3 = 67  'Kubikkilometer 'wtf wann braucht man das?
    ee_Liter = 70
    ee_ml = 71   'Milliliter
    ee_l = 72    'Liter
    ee_hl = 74   'Hektoliter
    'Trägheitseinheiten
    ee_Traegheiten = 80
    ee_mm4 = 82   'Millimeter hoch vier
    ee_cm4 = 83   'Zentimeter hoch vier
    ee_dm4 = 84   'Dezimeter hoch vier
    ee_m4 = 85    'Meter hoch vier      'SI 1
    ee_km4 = 87   'Kilometer hoch vier 'wtf wann braucht man das?
    'Gewichtseinheiten
    ee_Gewichte = 90
    ee_mg = 92   'Milligramm
    ee_g = 95    'Gramm      '    ' 1 g  = 1 000 mg
    ee_kg = 97   'Kilogramm  ' SI ' 1 kg = 1 000 g = 1 000 000 mg
    ee_t = 98    'Tonne      '    ' 1 t = 1 000 kg = 1 000 000 g = 1 000 000 000 mg
    'Krafteinheiten
    ee_Kraefte = 100
    ee_N = 105    'Newton          ' 1 N  = 1 kg*m/s²
    ee_kN = 107   'Kilonewton      ' 1 kN = 1000 N
    ee_MN = 108   'Meganewton      ' 1 MN = 1000 kN = 1 000 000 N
    'Momenteneinheiten
    ee_Momente = 110
    ee_Nm = 115   'Newtonmeter
    ee_kNm = 117  'Kilonewtonmeter
    ee_MNm = 118  'Meganewtonmeter
    'Druckeinheiten Pascal
    ee_DrueckePa = 120
    ee_mmPa = 122 'Millipascal     ' 1 mPa = 0.001 Pa
    ee_Pa = 125   'Pascal          ' 1 Pa = 1 N/mm²
    ee_hPa = 126  'Hektopascal     ' 1 hPa = 100 Pa
    ee_KPa = 127  'Kilopascal      ' 1 kPa = 1 000 Pa
    ee_MPa = 128  'Megapascal      ' 1 MPa = 1 000 kPa = 1 000 000 Pa
    'Druckeinheiten Newton
    ee_DrueckeNm = 130
    ee_N_mm2 = 134 'Newton pro Quadratmillimeter      = 0.000001
    ee_N_m2 = 135  'Newton pro Quadratmeter           = 1   Pa
'TODO: Achtung hier neue Konstanten
    ee_kN_cm2 = 136 'Kilonewton pro Quadratcentimeter = 0.1 Pa
    
    ee_kN_m2 = 137 'Kilonewton pro Quadratmeter       = 1   kPa
    ee_MN_m2 = 138 'Meganewton pro Quadratmeter       = N/mm² = 0.000001
    'Dichteeinheiten
    ee_Dichte = 140
    ee_g_mm3  'Gramm pro Kubikmillimeter
    ee_g_cm3  'Gramm pro Kubikcentimeter
    ee_kg_cm3 'Kilogramm pro Kubikcentimeter
    ee_kg_dm3 'Kilogramm pro Kubikdezimeter
    ee_kg_m3  'Kilogramm pro Kubikmeter
    ee_t_m3   'Tonne pro Kubikmeter
    'Wichteeinheiten
    ee_Wichte = 150
    ee_N_mm3  'Newton pro Kubikmillimeter
    ee_N_cm3  'Newton pro Kubikcentimeter
    ee_kN_cm3 'Kilonewton pro Kubikcentimeter
    ee_kN_dm3 'Kilonewton pro Kubikdezimeter
    ee_kN_m3  'Kilonewton pro Kubikmeter
    ee_MN_m3  'Meganewton pro Kubikmeter
    ee_Else
End Enum

'    ee_Temperaturen = 10
'    ee_Zeiten = 20
'    ee_Laengen = 40
'    ee_Flaechen = 50
'    ee_Raeume = 60
'    ee_Traegheiten = 80
'    ee_Gewichte = 90
'    ee_Kraefte = 100
'    ee_Momente = 110
'    ee_DrueckePa = 120
'    ee_DrueckeNm = 130
'    ee_Dichte = 140
'    ee_Wichte = 150
'    ee_Else

'    ee_Temperaturen = 10 'Temperatureinheiten
'    ee_Zeiten = 20       'Zeiteinheiten
'    ee_Laengen = 40      'Längeneinheiten
'    ee_Flaechen = 50     'Flächeneinheiten
'    ee_Raeume = 60       'Raumeinheiten
'    ee_Traegheiten = 80  'Trägheitseinheiten
'    ee_Gewichte = 90     'Gewichtseinheiten
'    ee_Kraefte = 100     'Krafteinheiten
'    ee_Momente = 110     'Momenteneinheiten
'    ee_DrueckePa = 120   'Druckeinheiten in Pa
'    ee_DrueckeNm = 130   'Druckeinheiten in Nm
'    ee_Dichte = 140      'Dichteeinheiten
'    ee_Wichte = 150      'Wichteeinheiten
'    ee_Else

Public Enum EEinheitUT
    eu_Nano = 1 '0.000001        'Nanosekunde , Nanometer
    eu_Milli = 2 '0.001           'Millisekunde, Millimeter
    eu_Centi = 3 '0.01
    eu_Dezi = 4 '0.1
    'Liter, Meter, Gramm, Pascal, Newton ' 1
    eu_One = 5
    eu_Hekto = 6 '100             'Hektopascal , Hektometer, Hektoliter
    eu_Kilo = 7 '1000            'Kilogramm   , Kilometer , KiloNewton
    eu_Mega = 8 '1000 * 1000     'Meganewton  , Megagramm (=Tonne t)
    '
End Enum

Public Function EEinheit_ToStr(e As EEinheit, Optional ByVal AddBrackets As Boolean = False) As String
    Dim s As String
    Select Case e
    'Temperatureinheiten
    Case EEinheit.ee_mmK:    s = "mK"     'Millikelvin
    Case EEinheit.ee_K:      s = "K"      'Kelvin
    Case EEinheit.ee_kK:     s = "kK"     'Kilokelvin
    Case EEinheit.ee_MK:     s = "MK"     'MegaKelvin
    'Zeiteinheiten
    Case EEinheit.ee_ns:     s = "ns"     'Nanosekunde
    Case EEinheit.ee_ms:     s = "ms"     'Millisekunde
    Case EEinheit.ee_s:      s = "s"      'Sekunde
    Case EEinheit.ee_min:    s = "min"    'Minute
    Case EEinheit.ee_h:      s = "h"      'Stunde
    Case EEinheit.ee_day:    s = "day"    'Tag
    Case EEinheit.ee_mon:    s = "mon"    'Monat
    Case EEinheit.ee_yea:    s = "y"      'Jahr
    'Längeneinheiten
    Case EEinheit.ee_nnm:    s = "nnm"     'Nanometer
    Case EEinheit.ee_mm:     s = "mm"     'Millimeter
    Case EEinheit.ee_cm:     s = "cm"     'Zentimeter
    Case EEinheit.ee_dm:     s = "dm"     'Dezimeter
    Case EEinheit.ee_m:      s = "m"      'Meter
    Case EEinheit.ee_km:     s = "km"     'Kilometer
    'Flächeneinheiten
    Case EEinheit.ee_mm2:    s = "mm²"    'Quadratmillimeter
    Case EEinheit.ee_cm2:    s = "cm²"    'Quadratcentimeter
    Case EEinheit.ee_m2:     s = "m²"     'Quadratmeter
    Case EEinheit.ee_km2:    s = "km²"    'Quadratkilometer
    'Raumeinheiten
    Case EEinheit.ee_mm3:    s = "mm³"    'Kubikmillimeter
    Case EEinheit.ee_cm3:    s = "cm³"    'Kubikcentimeter
    Case EEinheit.ee_dm3:    s = "dm³"    'Kubikdezimeter
    Case EEinheit.ee_m3:     s = "m³"     'Kubikmeter       'SI 1
    Case EEinheit.ee_km3:    s = "km³"    'Kubikkilometer
    Case EEinheit.ee_ml:     s = "ml"     'Milliliter
    Case EEinheit.ee_l:      s = "l"      'Liter
    Case EEinheit.ee_hl:     s = "hl"     'Hektoliter
    'Trägheitseinheiten
    Case EEinheit.ee_mm4:    s = "mm4"    'Millimeter hoch vier
    Case EEinheit.ee_cm4:    s = "cm4"    'Zentimeter hoch vier
    Case EEinheit.ee_m4:     s = "m4"     'Meter hoch vier
    Case EEinheit.ee_km4:    s = "km4"    'Kilometer hoch vier 'wtf wann braucht man das?
    'Gewichtseinheiten
    Case EEinheit.ee_mg:     s = "mg"     'Milligramm
    Case EEinheit.ee_g:      s = "g"      'Gramm      ' 1 g  = 1 000 mg
    Case EEinheit.ee_kg:     s = "kg"     'Kilogramm  ' 1 kg = 1 000 g = 1 000 000 mg
    Case EEinheit.ee_t:      s = "t"      'Tonne      ' 1 t = 1 000 kg = 1 000 000 g = 1 000 000 000 mg
    'Krafteinheiten
    Case EEinheit.ee_N:      s = "N"      'Newton
    Case EEinheit.ee_kN:     s = "kN"     'Kilonewton
    Case EEinheit.ee_MN:     s = "MN"     'Meganewton
    'Momenteneinheiten
    Case EEinheit.ee_Nm:     s = "Nm"     'Newtonmeter
    Case EEinheit.ee_kNm:    s = "kNm"    'Kilonewtonmeter
    Case EEinheit.ee_MNm:    s = "MNm"    'Meganewtonmeter
    'Druckeinheiten
    Case EEinheit.ee_mmPa:   s = "mPa"    'Millipascal     ' 1 mPa = 0.001 Pa
    Case EEinheit.ee_Pa:     s = "Pa"     'Pascal
    Case EEinheit.ee_hPa:    s = "hPa"    'Hektopascal
    Case EEinheit.ee_KPa:    s = "kPa"    'Kilopascal
    Case EEinheit.ee_MPa:    s = "MPa"    'Megapascal
    Case EEinheit.ee_N_mm2:  s = "N/mm²"  'Newton pro Quadratmillimeter
    Case EEinheit.ee_kN_cm2: s = "kN/cm²" 'Kilonewton pro Quadratcentimeter
    Case EEinheit.ee_MN_m2:  s = "MN/m²"  'Meganewton pro Quadratmeter
    'Dichteeinheiten
    'Case EEinheit.ee_g_mm3:  s = "g/mm³"  'Gramm pro Kubikmillimeter
    Case EEinheit.ee_g_cm3:  s = "g/cm³"  'Gramm pro Kubikcentimeter
    'Case EEinheit.ee_kg_cm3: s = "kg/cm³" 'Kilogramm pro Kubikcentimeter
    Case EEinheit.ee_kg_dm3: s = "kg/dm³" 'Kilogramm pro Kubikdezimeter
    Case EEinheit.ee_kg_m3:  s = "kg/m³"  'Kilogramm pro Kubikmeter
    'Case EEinheit.ee_t_m3:   s = "t/m³"   'Tonne pro Kubikmeter
    'Wichteeinheiten
    Case EEinheit.ee_N_mm3:  s = "N/mm³"  'Newton pro Kubikmillimeter
    Case EEinheit.ee_N_cm3:  s = "N/cm³"  'Newton pro Kubikcentimeter
    Case EEinheit.ee_kN_cm3: s = "kN/cm³" 'Kilonewton pro Kubikcentimeter
    Case EEinheit.ee_kN_dm3: s = "kN/dm³" 'Kilonewton pro Kubikdezimeter
    Case EEinheit.ee_kN_m3:  s = "kN/m³"  'Kilonewton pro Kubikmeter
    Case EEinheit.ee_MN_m3:  s = "MN/m³"  'Meganewton pro Kubikmeter
    Case Else
    End Select
    If AddBrackets Then s = "[" & s & "]"
    EEinheit_ToStr = s
End Function

Public Function EEinheit_Fullname(ByVal e As EEinheit) As String
    Dim s As String
    Select Case e
    'Temperatureinheiten
    Case EEinheit.ee_mmK:    s = "Millikelvin"
    Case EEinheit.ee_K:      s = "Kelvin"
    Case EEinheit.ee_kK:     s = "Kilokelvin"
    Case EEinheit.ee_MK:     s = "MegaKelvin"
    'Zeiteinheiten
    Case EEinheit.ee_ns:     s = "Nanosekunde"
    Case EEinheit.ee_ms:     s = "Millisekunde"
    Case EEinheit.ee_s:      s = "Sekunde"
    Case EEinheit.ee_min:    s = "Minute"
    Case EEinheit.ee_h:      s = "Stunde"
    Case EEinheit.ee_day:    s = "Tag"
    Case EEinheit.ee_mon:    s = "Monat"
    Case EEinheit.ee_yea:    s = "Jahr"
    'Längeneinheiten
    Case EEinheit.ee_nnm:    s = "Nanometer"
    Case EEinheit.ee_mm:     s = "Millimeter"
    Case EEinheit.ee_cm:     s = "Zentimeter"
    Case EEinheit.ee_dm:     s = "Dezimeter"
    Case EEinheit.ee_m:      s = "Meter"
    Case EEinheit.ee_km:     s = "Kilometer"
    'Flächeneinheiten
    Case EEinheit.ee_mm2:    s = "Quadratmillimeter"
    Case EEinheit.ee_cm2:    s = "Quadratcentimeter"
    Case EEinheit.ee_m2:     s = "Quadratmeter"
    Case EEinheit.ee_km2:    s = "Quadratkilometer"
    'Raumeinheiten
    Case EEinheit.ee_mm3:    s = "Kubikmillimeter"
    Case EEinheit.ee_cm3:    s = "Kubikcentimeter"
    Case EEinheit.ee_dm3:    s = "Kubikdezimeter"
    Case EEinheit.ee_m3:     s = "Kubikmeter"
    Case EEinheit.ee_km3:    s = "Kubikkilometer"
    Case EEinheit.ee_ml:     s = "Milliliter"
    Case EEinheit.ee_l:      s = "Liter"
    Case EEinheit.ee_hl:     s = "Hektoliter"
    'Trägheitseinheiten
    Case EEinheit.ee_mm4:    s = "Millimeter hoch vier"
    Case EEinheit.ee_cm4:    s = "Zentimeter hoch vier"
    Case EEinheit.ee_m4:     s = "Meter hoch vier"
    Case EEinheit.ee_km4:    s = "Kilometer hoch vier" 'wtf wann braucht man das?
    'Gewichtseinheiten
    Case EEinheit.ee_mg:     s = "Milligramm"
    Case EEinheit.ee_g:      s = "Gramm"      ' 1 g  = 1 000 mg
    Case EEinheit.ee_kg:     s = "Kilogramm"  ' 1 kg = 1 000 g = 1 000 000 mg
    Case EEinheit.ee_t:      s = "Tonne"      ' 1 t = 1 000 kg = 1 000 000 g = 1 000 000 000 mg
    'Krafteinheiten
    Case EEinheit.ee_N:      s = "Newton"
    Case EEinheit.ee_kN:     s = "Kilonewton"
    Case EEinheit.ee_MN:     s = "Meganewton"
    'Momenteneinheiten
    Case EEinheit.ee_Nm:     s = "Newtonmeter"
    Case EEinheit.ee_kNm:    s = "Kilonewtonmeter"
    Case EEinheit.ee_MNm:    s = "Meganewtonmeter"
    'Druckeinheiten
    Case EEinheit.ee_mmPa:   s = "Millipascal     ' 1 mPa = 0.001 Pa"
    Case EEinheit.ee_Pa:     s = "Pascal"
    Case EEinheit.ee_hPa:    s = "Hektopascal"
    Case EEinheit.ee_KPa:    s = "Kilopascal"
    Case EEinheit.ee_MPa:    s = "Megapascal"
    Case EEinheit.ee_N_mm2:  s = "Newton pro Quadratmillimeter"
    Case EEinheit.ee_kN_cm2: s = "Kilonewton pro Quadratcentimeter"
    Case EEinheit.ee_MN_m2:  s = "Meganewton pro Quadratmeter"
    'Dichteeinheiten
    'Case EEinheit.ee_g_mm3:  s = "g/mm³"  'Gramm pro Kubikmillimeter
    Case EEinheit.ee_g_cm3:  s = "Gramm pro Kubikcentimeter"
    'Case EEinheit.ee_kg_cm3: s = "kg/cm³" 'Kilogramm pro Kubikcentimeter
    Case EEinheit.ee_kg_dm3: s = "Kilogramm pro Kubikdezimeter"
    Case EEinheit.ee_kg_m3:  s = "Kilogramm pro Kubikmeter"
    'Case EEinheit.ee_t_m3:   s = "t/m³"   'Tonne pro Kubikmeter
    'Wichteeinheiten
    Case EEinheit.ee_N_mm3:  s = "Newton pro Kubikmillimeter"
    Case EEinheit.ee_N_cm3:  s = "Newton pro Kubikcentimeter"
    Case EEinheit.ee_kN_cm3: s = "Kilonewton pro Kubikcentimeter"
    Case EEinheit.ee_kN_dm3: s = "Kilonewton pro Kubikdezimeter"
    Case EEinheit.ee_kN_m3:  s = "Kilonewton pro Kubikmeter"
    Case EEinheit.ee_MN_m3:  s = "Meganewton pro Kubikmeter"
    Case Else
    End Select
    EEinheit_Fullname = s
End Function

Public Sub EEinheit_ToCBLB(CBLB As ComboBox, Optional ByVal iStart As Long = EEinheit.ee_None, Optional ByVal iEnd As Long = EEinheit.ee_Else)
    Dim i As Long, j As Long, s As String
    CBLB.Clear
    For i = iStart To iEnd - 1
        If i <> EEinheit_Typ(i) Then
            s = EEinheit_ToStr(i)
            If Len(s) Then
                CBLB.AddItem s
                CBLB.ItemData(j) = i
                j = j + 1
            End If
        End If
    Next
End Sub

Public Sub EEinheitTyp_ToCBLB(e As EEinheit, CBLB As ComboBox)
    Dim et As EEinheit: et = EEinheit_Typ(e)
    Select Case et
    Case EEinheit.ee_Temperaturen: EEinheit_ToCBLB CBLB, EEinheit.ee_Temperaturen, EEinheit.ee_Zeiten
    Case EEinheit.ee_Zeiten:       EEinheit_ToCBLB CBLB, EEinheit.ee_Zeiten, EEinheit.ee_Laengen
    Case EEinheit.ee_Laengen:      EEinheit_ToCBLB CBLB, EEinheit.ee_Laengen, EEinheit.ee_Flaechen
    Case EEinheit.ee_Flaechen:     EEinheit_ToCBLB CBLB, EEinheit.ee_Flaechen, EEinheit.ee_Raeume
    Case EEinheit.ee_Raeume:       EEinheit_ToCBLB CBLB, EEinheit.ee_Raeume, EEinheit.ee_Traegheiten
    Case EEinheit.ee_Traegheiten:  EEinheit_ToCBLB CBLB, EEinheit.ee_Traegheiten, EEinheit.ee_Gewichte
    Case EEinheit.ee_Gewichte:     EEinheit_ToCBLB CBLB, EEinheit.ee_Gewichte, EEinheit.ee_Kraefte
    Case EEinheit.ee_Kraefte:      EEinheit_ToCBLB CBLB, EEinheit.ee_Kraefte, EEinheit.ee_Momente
    Case EEinheit.ee_Momente:      EEinheit_ToCBLB CBLB, EEinheit.ee_Momente, EEinheit.ee_DrueckePa
    Case EEinheit.ee_DrueckePa:    EEinheit_ToCBLB CBLB, EEinheit.ee_DrueckePa, EEinheit.ee_DrueckeNm
    Case EEinheit.ee_DrueckeNm:    EEinheit_ToCBLB CBLB, EEinheit.ee_DrueckeNm, EEinheit.ee_Dichte
    Case EEinheit.ee_Dichte:       EEinheit_ToCBLB CBLB, EEinheit.ee_Dichte, EEinheit.ee_Wichte
    Case EEinheit.ee_Wichte:       EEinheit_ToCBLB CBLB, EEinheit.ee_Wichte, EEinheit.ee_Else
    End Select
End Sub
Public Function EEinheit_Parse(ByVal s As String) As EEinheit
    Dim e As EEinheit
    s = Trim(s)
    If Len(s) = 0 Then Exit Function
    If Left(s, 1) = "[" Then s = Mid(s, 2)
    If Len(s) = 0 Then Exit Function
    If Right(s, 1) = "]" Then s = Left(s, Len(s) - 1)
    If Right(s, 1) = "2" Then s = Replace(s, "2", "²")
    If Right(s, 1) = "3" Then s = Replace(s, "3", "³")
    Select Case s
    'Temperatureinheiten
    Case "mK":      e = EEinheit.ee_mmK     'Millikelvin
    Case "K":       e = EEinheit.ee_K       'Kelvin
    Case "kK":      e = EEinheit.ee_kK      'Kilokelvin
    Case "MK":      e = EEinheit.ee_MK      'MegaKelvin
    'Zeiteinheiten
    Case "ns":      e = EEinheit.ee_ns      'Nanosekunde
    Case "ms":      e = EEinheit.ee_ms      'Millisekunde
    Case "s":       e = EEinheit.ee_s       'Sekunde
    Case "min":     e = EEinheit.ee_min     'Minute
    Case "h":       e = EEinheit.ee_h       'Stunde
    Case "day":     e = EEinheit.ee_day     'Tag
    Case "mon":     e = EEinheit.ee_mon     'Monat
    Case "y":       e = EEinheit.ee_yea     'Jahr
    'Längeneinheiten
    Case "nnm":     e = EEinheit.ee_nnm     'Nanometer
    Case "mm":      e = EEinheit.ee_mm      'Millimeter
    Case "cm":      e = EEinheit.ee_cm      'Zentimeter
    Case "dm":      e = EEinheit.ee_dm:     'Dezimeter
    Case "m":       e = EEinheit.ee_m       'Meter
    Case "km":      e = EEinheit.ee_km      'Kilometer
    'Flächeneinheiten
    Case "mm²":     e = EEinheit.ee_mm2     'Quadratmillimeter
    Case "cm²":     e = EEinheit.ee_cm2     'Quadratcentimeter
    Case "dm²":     e = EEinheit.ee_cm2     'Quadratcentimeter
    Case "m²":      e = EEinheit.ee_m2      'Quadratmeter
    Case "km²":     e = EEinheit.ee_km2     'Quadratkilometer
    'Raunmeinheiten
    Case "mm³":     e = EEinheit.ee_mm3     'Kubikmillimeter
    Case "cm³":     e = EEinheit.ee_cm3     'Kubikcentimeter
    Case "dm³":     e = EEinheit.ee_dm3     'Kubikdezimeter
    Case "m³":      e = EEinheit.ee_m3      'Kubikmeter
    Case "km³":     e = EEinheit.ee_km3     'Kubikkilometer
    Case "ml":      e = EEinheit.ee_ml      'Milliliter
    Case "l":       e = EEinheit.ee_l       'Liter
    Case "hl":      e = EEinheit.ee_hl      'Hektoliter
    'Trägheitseinheiten
    Case "mm4":     e = EEinheit.ee_mm4     'Millimeter hoch vier
    Case "cm4":     e = EEinheit.ee_cm4     'Zentimeter hoch vier
    Case "m4":      e = EEinheit.ee_m4      'Meter hoch vier
    Case "km4":     e = EEinheit.ee_km4     'Kilometer hoch vier 'wtf wann braucht man das?
    'Gewichtseinheiten
    Case "mg":      e = EEinheit.ee_mg      'Milligramm
    Case "g":       e = EEinheit.ee_g       'Gramm      ' 1 g  = 1 000 mg
    Case "kg":      e = EEinheit.ee_kg      'Kilogramm  ' 1 kg = 1 000 g = 1 000 000 mg
    Case "t":       e = EEinheit.ee_t       'Tonne      ' 1 t = 1 000 kg = 1 000 000 g = 1 000 000 000 mg
    'Krafteinheiten
    Case "N":       e = EEinheit.ee_N       'Newton
    Case "kN":      e = EEinheit.ee_kN      'Kilonewton
    Case "MN":      e = EEinheit.ee_MN      'Meganewton
    'Momenteneinheiten
    Case "Nm":      e = EEinheit.ee_Nm      'Newtonmeter
    Case "kNm":     e = EEinheit.ee_kNm     'Kilonewtonmeter
    Case "MNm":     e = EEinheit.ee_MNm     'Meganewtonmeter
    'Druckeinheiten
    Case "mPa":     e = EEinheit.ee_mmPa    'Millipascal     ' 1 mPa = 0.001 Pa
    Case "Pa":      e = EEinheit.ee_Pa      'Pascal
    Case "hPa":     e = EEinheit.ee_hPa     'Hektopascal
    Case "kPa":     e = EEinheit.ee_KPa     'Kilopascal
    Case "MPa":     e = EEinheit.ee_MPa     'Megapascal
    Case "N/mm²":   e = EEinheit.ee_N_mm2   'Newton pro Quadratmillimeter
    Case "kN/cm²":  e = EEinheit.ee_kN_cm2  'Kilonewton pro Quadratcentimeter
    Case "MN/m²":   e = EEinheit.ee_MN_m2   'Meganewton pro Quadratmeter
    'Dichteeinheiten
    Case "g/mm³":   e = EEinheit.ee_g_mm3   'Gramm pro Kubikmillimeter
    Case "g/cm³":   e = EEinheit.ee_g_cm3   'Gramm pro Kubikcentimeter
    Case "kg/cm³":  e = EEinheit.ee_kg_cm3  'Kilogramm pro Kubikcentimeter
    Case "kg/dm³":  e = EEinheit.ee_kg_dm3  'Kilogramm pro Kubikdezimeter
    Case "kg/m³":   e = EEinheit.ee_kg_m3   'Kilogramm pro Kubikmeter
    Case "t/m³":    e = EEinheit.ee_t_m3    'Tonne pro Kubikmeter
    'Wichteeinheiten
    Case "N/mm³":   e = EEinheit.ee_N_mm3   'Newton pro Kubikmillimeter
    Case "N/cm³":   e = EEinheit.ee_N_cm3   'Newton pro Kubikcentimeter
    Case "kN/cm³":  e = EEinheit.ee_kN_cm3  'Kilonewton pro Kubikcentimeter
    Case "kN/dm³":  e = EEinheit.ee_kN_dm3  'Kilonewton pro Kubikdezimeter
    Case "kN/m³":   e = EEinheit.ee_kN_m3   'Kilonewton pro Kubikmeter
    Case "MN/m³":   e = EEinheit.ee_MN_m3   'Meganewton pro Kubikmeter
    
    Case Else ': e = EEinheit.
    End Select
    EEinheit_Parse = e
End Function

Public Function EEinheit_Typ(e As EEinheit) As EEinheit
    If (EEinheit.ee_Temperaturen < e) And (e < EEinheit.ee_Zeiten) Then EEinheit_Typ = EEinheit.ee_Temperaturen: Exit Function
    If (EEinheit.ee_Zeiten < e) And (e < EEinheit.ee_Laengen) Then EEinheit_Typ = EEinheit.ee_Zeiten:            Exit Function
    If (EEinheit.ee_Laengen < e) And (e < EEinheit.ee_Flaechen) Then EEinheit_Typ = EEinheit.ee_Laengen:         Exit Function
    If (EEinheit.ee_Flaechen < e) And (e < EEinheit.ee_Raeume) Then EEinheit_Typ = EEinheit.ee_Flaechen:         Exit Function
    If (EEinheit.ee_Raeume < e) And (e < EEinheit.ee_Traegheiten) Then EEinheit_Typ = EEinheit.ee_Raeume:        Exit Function
    If (EEinheit.ee_Traegheiten < e) And (e < EEinheit.ee_Gewichte) Then EEinheit_Typ = EEinheit.ee_Traegheiten: Exit Function
    If (EEinheit.ee_Gewichte < e) And (e < EEinheit.ee_Kraefte) Then EEinheit_Typ = EEinheit.ee_Gewichte:        Exit Function
    If (EEinheit.ee_Kraefte < e) And (e < EEinheit.ee_Momente) Then EEinheit_Typ = EEinheit.ee_Kraefte:          Exit Function
    If (EEinheit.ee_Momente < e) And (e < EEinheit.ee_DrueckePa) Then EEinheit_Typ = EEinheit.ee_Momente:        Exit Function
    
    'If (EEinheit.ee_DrueckePa < e) And (e < EEinheit.ee_DrueckeNm) Then EEinheit_Typ = EEinheit.ee_DrueckePa:    Exit Function
    'If (EEinheit.ee_DrueckeNm < e) And (e < EEinheit.ee_Dichte) Then EEinheit_Typ = EEinheit.ee_DrueckeNm:       Exit Function
    
    If (EEinheit.ee_DrueckePa < e) And (e < EEinheit.ee_Dichte) Then EEinheit_Typ = EEinheit.ee_DrueckePa:       Exit Function
    If (EEinheit.ee_Dichte < e) And (e < EEinheit.ee_Wichte) Then EEinheit_Typ = EEinheit.ee_Dichte:             Exit Function
    If (EEinheit.ee_Wichte < e) And (e < EEinheit.ee_Else) Then EEinheit_Typ = EEinheit.ee_Wichte:               Exit Function
End Function

Public Function Convert(ByVal Value As Double, FromUnit As EEinheit, ToUnit As EEinheit)
    Dim etyp As EEinheit: etyp = EEinheit_Typ(FromUnit)
    Select Case etyp
    Case EEinheit.ee_Temperaturen: Convert = FromKelvin(ToKelvin(Value, FromUnit), ToUnit)
    'Case EEinheit.ee_Zeiten: Convert = ConvertZeiten(Value, FromUnit, ToUnit)
    Case EEinheit.ee_Laengen:      Convert = FromMeter(ToMeter(Value, FromUnit), ToUnit)
    Case EEinheit.ee_Flaechen:     Convert = FromMeter2(ToMeter2(Value, FromUnit), ToUnit)
    Case EEinheit.ee_Raeume:       Convert = FromMeter3(ToMeter3(Value, FromUnit), ToUnit)
    Case EEinheit.ee_Traegheiten:  Convert = FromMeter4(ToMeter4(Value, FromUnit), ToUnit)
    
    Case EEinheit.ee_Gewichte:     Convert = FromGramm(ToGramm(Value, FromUnit), ToUnit)
    Case EEinheit.ee_Kraefte:      Convert = FromNewton(ToNewton(Value, FromUnit), ToUnit)
    Case EEinheit.ee_Momente:      Convert = FromNewtonM(ToNewtonM(Value, FromUnit), ToUnit)
    Case EEinheit.ee_DrueckePa:    Convert = FromMeter4(ToMeter4(Value, FromUnit), ToUnit)
    Case EEinheit.ee_DrueckeNm:    Convert = FromMeter4(ToMeter4(Value, FromUnit), ToUnit)
    Case EEinheit.ee_Dichte:       Convert = FromMeter4(ToMeter4(Value, FromUnit), ToUnit)
    Case EEinheit.ee_Wichte:       Convert = FromMeter4(ToMeter4(Value, FromUnit), ToUnit)
    
    End Select
End Function
'    ee_Gewichte = 90     'Gewichtseinheiten
'    ee_Kraefte = 100     'Krafteinheiten
'    ee_Momente = 110     'Momenteneinheiten
'    ee_DrueckePa = 120   'Druckeinheiten in Pa
'    ee_DrueckeNm = 130   'Druckeinheiten in Nm
'    ee_Dichte = 140      'Dichteeinheiten
'    ee_Wichte = 150      'Wichteeinheiten
'    ee_Else

'Public Function ConvertZeiten(ByVal Value, ByVal e As EEinheit, ByVal ToUnit As EEinheit)
'    If EEinheit_Typ(ToUnit) <> EEinheit.ee_Zeiten Then ConvertZeiten = Value: Exit Function
'    Dim v
'    Select Case e
'    Case EEinheit.ee_ns:     v = 0 '"ns"     'Nanosekunde
'    Case EEinheit.ee_ms:     v = 0 '"ms"     'Millisekunde
'    Case EEinheit.ee_s:      v = 0 '"s"      'Sekunde
'    Case EEinheit.ee_min:    v = 0 '"min"    'Minute
'    Case EEinheit.ee_h:      v = 0 '"h"      'Stunde
'    Case EEinheit.ee_day:    v = 0 '"day"    'Tag
'    Case EEinheit.ee_mon:    v = 0 '"mon"    'Monat
'    Case EEinheit.ee_yea:    v = 0 '"y"      'Jahr
'    End Select
'End Function
'
'Public Function ConvertNanosekunde(ByVal Value, ByVal ToUnit As EEinheit) As Double
'    Dim f As Double: f = 1
'    If EEinheit.ee_ms <= ToUnit Then f = f * 1000:
'    Select Case ToUnit
'    Case EEinheit.ee_ms:  f = 1000
'    Case EEinheit.ee_s:   f = 1000
'    Case EEinheit.ee_min: f = 1000
'End Function


Public Function EEinheitUT_Factor(e As EEinheitUT) As Double
    Dim f As Double
    Select Case e
    Case EEinheitUT.eu_Nano:  f = 1 / (1000# * 1000#) '0.000001        'Nanosekunde , Nanometer
    Case EEinheitUT.eu_Milli: f = 1 / 1000 '0.001 '0.001           'Millisekunde, Millimeter
    Case EEinheitUT.eu_Centi: f = 1 / 100 '0.01 '0.01
    Case EEinheitUT.eu_Dezi:  f = 1 / 10 '0.1  '0.1
    'Liter, Meter, Gramm, Pascal, Newton ' 1
    Case EEinheitUT.eu_One:   f = 1
    Case EEinheitUT.eu_Hekto: f = 100          'Hektopascal , Hektometer, Hektoliter
    Case EEinheitUT.eu_Kilo:  f = 1000         'Kilogramm   , Kilometer , KiloNewton
    Case EEinheitUT.eu_Mega:  f = 1000# * 1000#  'Meganewton  , Megagramm (=Tonne t)
    End Select
    EEinheitUT_Factor = f
End Function


Public Function ToKelvin(ByVal Value As Double, ByVal FromUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(FromUnit - EEinheit.ee_Temperaturen)
    ToKelvin = Value * f
End Function
Public Function FromKelvin(ByVal Value_m As Double, ByVal ToUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(ToUnit - EEinheit.ee_Temperaturen)
    FromKelvin = Value_m / f
End Function

Public Function ToMeter(ByVal Value As Double, ByVal FromUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(FromUnit - EEinheit.ee_Laengen)
    ToMeter = Value * f
End Function
Public Function FromMeter(ByVal Value_m As Double, ByVal ToUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(ToUnit - EEinheit.ee_Laengen)
    FromMeter = Value_m / f
End Function

Public Function ToMeter2(ByVal Value As Double, ByVal FromUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(FromUnit - EEinheit.ee_Flaechen)
    ToMeter2 = Value * f * f
End Function
Public Function FromMeter2(ByVal Value_m2 As Double, ByVal ToUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(ToUnit - EEinheit.ee_Flaechen)
    FromMeter2 = Value_m2 / (f * f)
End Function

Public Function ToMeter3(ByVal Value As Double, ByVal FromUnit As EEinheit) As Double
    Dim f As Double
    If FromUnit < EEinheit.ee_Liter Then
        f = EEinheitUT_Factor(FromUnit - EEinheit.ee_Raeume)
        f = f * f * f
    Else
        f = EEinheitUT_Factor(FromUnit - EEinheit.ee_Liter)
    End If
    ToMeter3 = Value * f
End Function
Public Function FromMeter3(ByVal Value_m3 As Double, ByVal ToUnit As EEinheit) As Double
    Dim f As Double
    If ToUnit < EEinheit.ee_Liter Then
        f = EEinheitUT_Factor(ToUnit - EEinheit.ee_Raeume)
        f = f * f * f
    Else
        f = EEinheitUT_Factor(ToUnit - EEinheit.ee_Liter)
    End If
    FromMeter3 = Value_m3 / f
End Function

Public Function ToMeter4(ByVal Value As Double, ByVal FromUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(FromUnit - EEinheit.ee_Traegheiten)
    ToMeter4 = Value * f * f * f * f
End Function
Public Function FromMeter4(ByVal Value_m4 As Double, ByVal ToUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(ToUnit - EEinheit.ee_Traegheiten)
    FromMeter4 = Value_m4 / (f * f * f * f)
End Function

Public Function ToGramm(ByVal Value As Double, ByVal FromUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(FromUnit - EEinheit.ee_Gewichte)
    ToGramm = Value * f
End Function
Public Function FromGramm(ByVal Value_g As Double, ByVal ToUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(ToUnit - EEinheit.ee_Gewichte)
    FromGramm = Value_g / f
End Function

Public Function ToNewton(ByVal Value As Double, ByVal FromUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(FromUnit - EEinheit.ee_Kraefte)
    ToNewton = Value * f
End Function
Public Function FromNewton(ByVal Value_g As Double, ByVal ToUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(ToUnit - EEinheit.ee_Kraefte)
    FromNewton = Value_g / f
End Function

Public Function ToNewtonM(ByVal Value As Double, ByVal FromUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(FromUnit - EEinheit.ee_Momente)
    ToNewtonM = Value * f
End Function
Public Function FromNewtonM(ByVal Value_g As Double, ByVal ToUnit As EEinheit) As Double
    Dim f As Double: f = EEinheitUT_Factor(ToUnit - EEinheit.ee_Momente)
    FromNewtonM = Value_g / f
End Function

Public Function ToPascal(ByVal Value As Double, ByVal FromUnit As EEinheit) As Double
    Dim f As Double
    If FromUnit < EEinheit.ee_DrueckePa Then
        f = EEinheitUT_Factor(FromUnit - EEinheit.ee_DrueckePa)
    Else
        '1 Pascal = 1 N/m²
        Select Case FromUnit
        Case EEinheit.ee_N_mm2:  f = 1
        Case EEinheit.ee_kN_cm2: f = 0.1
        Case EEinheit.ee_MN_m2:  f = 1
        End Select
        'für Drücke werden auch Bar verwendet!!!
    End If
    ToPascal = Value * f
End Function
Public Function FromPascal(ByVal Value_Pa As Double, ByVal ToUnit As EEinheit) As Double
    Dim f As Double
    If ToUnit < EEinheit.ee_DrueckePa Then
        f = EEinheitUT_Factor(ToUnit - EEinheit.ee_Kraefte)
    Else
        Select Case FromUnit
        Case EEinheit.ee_N_mm2:  f = 1
        Case EEinheit.ee_kN_cm2: f = 0.1
        Case EEinheit.ee_MN_m2:  f = 1
        End Select
    End If
    FromPascal = Value_Pa / f
End Function

