Attribute VB_Name = "MProfilData"
Option Explicit

Public Type PDataKey
    Name        As String 'e.g: "I_y"
    DlbKey      As String 'e.g: "Iy"
    Einheit     As EEinheit
    Description As String 'e.g: "Flächenträgheitsmoment umd y-Achse"
End Type

Private m_PDataKeysCount  As Long
Private m_PDataKeys()     As PDataKey
Private m_PDataKeyIndices As CCollection

Private Function PDataKey(Name As String, DlbKey As String, Description As String) As PDataKey
    With PDataKey: .Name = Name: .DlbKey = DlbKey: .Description = Description: End With
End Function

Private Sub PDataKeys_Add(ByRef i_inout As Long, Value As PDataKey)
    m_PDataKeys(i_inout) = Value
    m_PDataKeyIndices.Add i_inout, Value.DlbKey
    i_inout = i_inout + 1
End Sub

Public Property Get PDataKeys_ByIndex(ByVal Index As Long) As PDataKey
    If Index < m_PDataKeys.Count Then PDataKeys_ByIndex = m_PDataKeyArr(Index)
End Property
Public Property Get PDataKeys_ByDlbKey(ByVal DlbKey As String) As PDataKey
    If m_PDataKeyIndices.Contains(DlbKey) Then PDataKeys_ByDlbKey = m_PDataKeyIndices.Item(DlbKey)
End Property
Public Property Get PDataKeys_Count() As Long
    PDataKeys_Count = m_PDataKeysCount
End Property
Public Sub Init()
    m_PDataKeysCount = 104
    Set m_PDataKeyIndices = MNew.CCollection(True)
    ReDim m_PDataKeys(0 To m_PDataKeysCount)
    Dim i As Long
    PDataKeys_Add i, PDataKey("hi", "hi", "Innere Höhe zwischen Flanschen")
    PDataKeys_Add i, PDataKey("b1", "b1", "Abstand zur Flanschdicke")
    PDataKeys_Add i, PDataKey("d", "d", "Höhe des geraden Stegteils")
    PDataKeys_Add i, PDataKey("Ss", "Ss", "Länge der steifen Lasteinleitung")
    PDataKeys_Add i, PDataKey("sf", "sf", "Flanschneigung")
    PDataKeys_Add i, PDataKey("y_S", "ey", "Lage der Schwerachse in y-Richtung")
    PDataKeys_Add i, PDataKey("z_S", "ez", "Lage der Schwerachse in z-Richtung")
    PDataKeys_Add i, PDataKey("y_M", "ySC", "Schubmittelpunktkoordinate bezogen auf den Schwerpunkt in y-Richtung")
    PDataKeys_Add i, PDataKey("z_M", "zSC", "Schubmittelpunktkoordinate bezogen auf den Schwerpunkt in z-Richtung")
    PDataKeys_Add i, PDataKey("y_pl", "ypl", "Abstand des Schwerpunkts zur plastischen Nulllinie in y-Richtung")
    PDataKeys_Add i, PDataKey("z_pl", "zpl", "Abstand des Schwerpunkts zur plastischen Nulllinie in z-Richtung")
    PDataKeys_Add i, PDataKey("u_pl", "upl", "Abstand vom Schwerpunkt zur plastischen Nulllinie in u-Richtung")
    PDataKeys_Add i, PDataKey("v_pl", "vpl", "Abstand vom Schwerpunkt zur plastischen Nulllinie in v-Richtung")
    PDataKeys_Add i, PDataKey("U", "U", "Umfang")
    PDataKeys_Add i, PDataKey("A", "A", "Querschnittsfläche")
    PDataKeys_Add i, PDataKey("Av_y", "Ay", "Schubfläche in y-Richtung")
    PDataKeys_Add i, PDataKey("Av_z", "Az", "Schubfläche in z-Richtung")
    PDataKeys_Add i, PDataKey("Av_u", "Au", "Schubfläche in u-Richtung")
    PDataKeys_Add i, PDataKey("Av_v", "Av", "Schubfläche in v-Richtung")
    PDataKeys_Add i, PDataKey("I_y", "Iy", "Flächenträgheitsmoment um y-Achse")
    PDataKeys_Add i, PDataKey("I_z", "Iz", "Flächenträgheitsmoment um z-Achse")
    PDataKeys_Add i, PDataKey("I_yz", "Iyz", "Zentrifugalmoment um y,z-Achsen")
    PDataKeys_Add i, PDataKey("I_u", "Iu", "Flächenträgheitsmoment um u-Achse")
    PDataKeys_Add i, PDataKey("I_v", "Iv", "Flächenträgheitsmoment um v-Achse")
    PDataKeys_Add i, PDataKey("I_p", "Ip", "Polares Flächenträgheitsmoment")
    PDataKeys_Add i, PDataKey("I_M,p", "Ip,SC", "Polares Flächenträgheitsmoment bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("alp", "alp", "Hauptachsenneigung")
    PDataKeys_Add i, PDataKey("i_y", "iiy", "Trägheitsradius um y-Achse")
    PDataKeys_Add i, PDataKey("i_z", "iiz", "Trägheitsradius um z-Achse")
    PDataKeys_Add i, PDataKey("i_yz", "iiyz", "Trägheitsradius um y,z-Achsen")
    PDataKeys_Add i, PDataKey("i_u", "iiu", "Trägheitsradius um u-Achse")
    PDataKeys_Add i, PDataKey("i_v", "iiv", "Trägheitsradius um v-Achse")
    PDataKeys_Add i, PDataKey("i_p", "iip", "Polarer Trägheitsradius")
    PDataKeys_Add i, PDataKey("i_M,p", "iip,SC", "Polarer Trägheitsradius bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("S_max,y", "max Sy", "Maximales statisches Moment um y-Achse")
    PDataKeys_Add i, PDataKey("S_max,z", "max Sz", "Maximales statisches Moment um z-Achse")
    PDataKeys_Add i, PDataKey("S_max,u", "max Su", "Maximales statisches Moment um u-Achse")
    PDataKeys_Add i, PDataKey("S_max,v", "max Sv", "Maximales statisches Moment um v-Achse")
    PDataKeys_Add i, PDataKey("W_min,y", "Wy,min", "Elastisches Widerstandsmoment um y-Achse")
    PDataKeys_Add i, PDataKey("W_max,y", "Wy,max", "Elastisches Widerstandsmoment um y-Achse")
    PDataKeys_Add i, PDataKey("W_min,z", "Wz,min", "Elastisches Widerstandsmoment um z-Achse")
    PDataKeys_Add i, PDataKey("W_max,z", "Wz,max", "Elastisches Widerstandsmoment um z-Achse")
    PDataKeys_Add i, PDataKey("W_min,u", "Wu,min", "Elastisches Widerstandsmoment um u-Achse")
    PDataKeys_Add i, PDataKey("W_max,u", "Wu,max", "Elastisches Widerstandsmoment um u-Achse")
    PDataKeys_Add i, PDataKey("W_min,v", "Wv,min", "Elastisches Widerstandsmoment um v-Achse")
    PDataKeys_Add i, PDataKey("W_max,v", "Wv,max", "Elastisches Widerstandsmoment um v-Achse")
    PDataKeys_Add i, PDataKey("W_y", "Wy", "Elastisches Widerstandsmoment um y-Achse")
    PDataKeys_Add i, PDataKey("W_z", "Wz", "Elastisches Widerstandsmoment um z-Achse")
    PDataKeys_Add i, PDataKey("W_u", "Wu", "Elastisches Widerstandsmoment um u-Achse")
    PDataKeys_Add i, PDataKey("W_v", "Wv", "Elastisches Widerstandsmoment um v-Achse")
    PDataKeys_Add i, PDataKey("W_cat,y", "Wy,cat", "Elastisches Widerstandsmoment um y-Achse (Katalogwert)")
    PDataKeys_Add i, PDataKey("W_cat,z", "Wz,cat", "Elastisches Widerstandsmoment um z-Achse (Katalogwert)")
    PDataKeys_Add i, PDataKey("I_t", "It", "Torsionsträgheitsmoment")
    PDataKeys_Add i, PDataKey("I_t,StVen", "It,StVen", "Torsionsträgheitsmoment (St.Venant)")
    PDataKeys_Add i, PDataKey("I_t,Bredt", "It.Bredt", "Torsionsträgheitsmoment (Bredt)")
    PDataKeys_Add i, PDataKey("I_t,s", "It,s", "Sekundäres Torsionsträgheitsmoment")
    PDataKeys_Add i, PDataKey("W_t", "Wt", "Widerstandsmoment für Torsion")
    PDataKeys_Add i, PDataKey("w_max", "max w", "Wölbordinate bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("I_w", "Iw", "Wölbwiderstand bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("i_w", "iiw", "Wölbträgheitsradius bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("W_w", "Ww", "Wölbwiderstandsmoment bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("S_w,max", "max Sw", "Maximale Wölbfläche bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("r_y", "ry", "Querschnitts-Asymmetrieparameter bezogen auf den Schwerpunkt")
    PDataKeys_Add i, PDataKey("r_z", "rz", "Querschnitts-Asymmetrieparameter bezogen auf den Schwerpunkt")
    PDataKeys_Add i, PDataKey("r_u", "ru", "Querschnitts-Asymmetrieparameter bezogen auf den Schwerpunkt")
    PDataKeys_Add i, PDataKey("r_v", "rv", "Querschnitts-Asymmetrieparameter bezogen auf den Schwerpunkt")
    PDataKeys_Add i, PDataKey("r_M,y", "ry,SC", "Querschnitts-Asymmetrieparameter bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("r_M,z", "rz,SC", "Querschnitts-Asymmetrieparameter bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("r_M,u", "ru,SC", "Querschnitts-Asymmetrieparameter bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("r_M,v", "rv,SC", "Querschnitts-Asymmetrieparameter bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("W_pl,y", "Wpl,y", "Plastisches Widerstandsmoment um y-Achse")
    PDataKeys_Add i, PDataKey("W_pl,rein,y", "Wpl,y,rein", "Plastisches Widerstandsmoment um y-Achse")
    PDataKeys_Add i, PDataKey("W_pl,z", "Wpl,z", "Plastisches Widerstandsmoment um z-Achse")
    PDataKeys_Add i, PDataKey("W_pl,rein,z", "Wpl,z,rein", "Plastisches Widerstandsmoment um z-Achse")
    PDataKeys_Add i, PDataKey("W_pl,u", "Wpl,u", "Plastisches Widerstandsmoment um u-Achse")
    PDataKeys_Add i, PDataKey("W_pl,v", "Wpl,v", "Plastisches Widerstandsmoment um v-Achse")
    PDataKeys_Add i, PDataKey("W_pl,w", "Wpl,w", "Plastisches Wölbwiderstandsmoment bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("W_pl,St,y", "Wpl,y,Stege", "Plastisches Widerstandsmoment der Stege um y-Achse")
    PDataKeys_Add i, PDataKey("W_pl,Fl,z", "Wpl,z,Flansche", "Plastisches Widerstandsmoment der Flansche um z-Achse")
    PDataKeys_Add i, PDataKey("a_pl,y", "apl,y", "Plastischer Formbeiwert um y-Achse")
    PDataKeys_Add i, PDataKey("a_pl,rein,y", "apl,y,rein", "Plastischer Formbeiwert um y-Achse")
    PDataKeys_Add i, PDataKey("a_pl,z", "apl,z", "Plastischer Formbeiwert um z-Achse")
    PDataKeys_Add i, PDataKey("a_pl,rein,z", "apl,z,rein", "Plastischer Formbeiwert um z-Achse")
    PDataKeys_Add i, PDataKey("a_pl,u", "apl,u", "Plastischer Formbeiwert um u-Achse")
    PDataKeys_Add i, PDataKey("a_pl,v", "apl,v", "Plastischer Formbeiwert um v-Achse")
    PDataKeys_Add i, PDataKey("a_pl", "apl,w", "Plastischer Formbeiwert bezogen auf den Schubmittelpunkt")
    PDataKeys_Add i, PDataKey("Av_pl,y", "AApl,y", "Plastische Schubfläche in y-Richtung")
    PDataKeys_Add i, PDataKey("Av_pl,z", "AApl,z", "Plastische Schubfläche in z-Richtung")
    PDataKeys_Add i, PDataKey("Av_pl,u", "AApl,u", "Plastische Schubfläche in u-Richtung")
    PDataKeys_Add i, PDataKey("Av_pl,v", "AApl,v", "Plastische Schubfläche in v-Richtung")

    PDataKeys_Add i, PDataKey("N_pl", "Npl", "Plastische Grenznormalkraft")
    PDataKeys_Add i, PDataKey("V_pl,y", "Vpl,y", "Plastische Grenzquerkraft in y-Richtung")
    PDataKeys_Add i, PDataKey("V_pl,z", "Vpl,z", "Plastische Grenzquerkraft in z-Richtung")
    PDataKeys_Add i, PDataKey("V_pl,u", "Vpl,u", "Plastische Grenzquerkraft in u-Richtung")
    PDataKeys_Add i, PDataKey("V_pl,v", "Vpl,v", "Plastische Grenzquerkraft in v-Richtung")
    PDataKeys_Add i, PDataKey("M_pl,y", "Mpl,y", "Plastisches Grenzbiegemoment um y-Achse")
    PDataKeys_Add i, PDataKey("M_pl,z", "Mpl,z", "Plastisches Grenzbiegemoment um z-Achse")
    PDataKeys_Add i, PDataKey("M_pl,u", "Mpl,u", "Plastisches Grenzbiegemoment um u-Achse")
    PDataKeys_Add i, PDataKey("M_pl,v", "Mpl,v", "Plastisches Grenzbiegemoment um v-Achse")

    PDataKeys_Add i, PDataKey("N_u", "Nu", "Tragwiderstand gegen Normalkraft")
    PDataKeys_Add i, PDataKey("G", "G", "Gewicht")
    PDataKeys_Add i, PDataKey("Am", "Am", "Oberfläche pro Längeneinheit")
    PDataKeys_Add i, PDataKey("V", "V", "Volumen")
    PDataKeys_Add i, PDataKey("A_m/V", "Am/V", "Profilfaktor")
End Sub
