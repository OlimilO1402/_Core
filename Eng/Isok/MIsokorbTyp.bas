Attribute VB_Name = "MIsokorbTyp"
Option Explicit

'Bezeichnung z.B.:
'Schöck Isokorb XT-Typ K-M12-V2-CV50-X120-H220-6.0

Public Enum EIsokorbTypSchoeck
    
    T_Typ_K      ' X= 80
    T_Typ_KF     ' X= 80
    T_Typ_KID    ' X= 80
    T_Typ_KU     ' X= 80
    T_Typ_KUF    ' X= 80
    T_Typ_KO     ' X= 80
    T_Typ_KOF    ' X= 80
    T_Typ_KHV    ' X= 80
    T_Typ_KBH    ' X= 80
    T_Typ_KWO    ' X= 80
    T_Typ_KWU    ' X= 80
    T_Typ_Q      ' X= 80
    T_Typ_QID    ' X= 80
    T_Typ_QZ     ' X= 80
    T_Typ_QP     ' X= 80
    T_Typ_QPZ    ' X= 80
    T_Typ_H      ' X= 80
    T_Typ_Z      ' X= 80
    T_Typ_D      ' X= 80
    T_Typ_A      ' X= 80
    T_Typ_F      ' X= 80
    T_Typ_O      ' X= 80
    T_Typ_B      ' X= 80
    T_Typ_SK     ' X= 80
    T_Typ_SQ     ' X= 80
    T_Typ_SKSQ_H ' X= 80
    T_Typ_S      ' X= 80
    
    XT_Typ_K     ' X=120
    XT_Typ_KF    ' X=120
    XT_Typ_KID   ' X=120
    XT_Typ_KU    ' X=120
    XT_Typ_KUF   ' X=120
    XT_Typ_KO    ' X=120
    XT_Typ_KOF   ' X=120
    XT_Typ_KHV   ' X=120
    XT_Typ_KBH   ' X=120
    XT_Typ_KWO   ' X=120
    XT_Typ_KWU   ' X=120
    XT_Typ_Q     ' X=120
    XT_Typ_QID   ' X=120
    XT_Typ_QZ    ' X=120
    XT_Typ_QP    ' X=120
    XT_Typ_QPZ   ' X=120
    XT_Typ_C     ' X=120
    XT_Typ_H     ' X=120
    XT_Typ_Z     ' X=120
    XT_Typ_D     ' X=120
    XT_Typ_A     ' X=120
    XT_Typ_F     ' X=120
    XT_Typ_O     ' X=120
    XT_Typ_B     ' X=120
    XT_Typ_SK    ' X=120
    XT_Typ_SQ    ' X=120
    
    CXT_Typ_K    ' X=120
    CXT_Typ_KF   ' X=120
    CXT_Typ_A    ' X=120
    CXT_Typ_A_Z  ' X=120
    
    RT_Typ_K
    RT_Typ_QP
    RT_Typ_SK
    RT_Typ_SQ
    
End Enum

Public Function IsokorbTyp_ToStr(ByVal isok As Isokorb) As String
    Dim h As String: h = isok.Manufacturer
    Dim e As Integer: e = isok.IsokorbTyp
    Dim s As String
    Select Case h
    Case "Schöck"
        Select Case e
        Case EIsokorbTypSchoeck.T_Typ_K:      s = "T Typ K" ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_KF:     s = "T Typ K-F"      ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_KID:    s = "T Typ K-ID"     ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_KU:     s = "T Typ K-U"      ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_KUF:    s = "T Typ K-U-F"    ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_KO:     s = "T Typ K-O"      ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_KOF:    s = "T Typ K-O-F"    ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_KHV:    s = "T Typ K-H-V"    ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_KBH:    s = "T Typ K-BH"     ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_KWO:    s = "T Typ K-WO"     ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_KWU:    s = "T Typ K-WU"     ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_Q:      s = "T Typ Q"        ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_QID:    s = "T Typ Q-ID"     ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_QZ:     s = "T Typ Q-Z"      ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_QP:     s = "T Typ Q-P"      ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_QPZ:    s = "T Typ Q-PZ"     ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_H:      s = "T Typ H"        ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_Z:      s = "T Typ Z"        ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_D:      s = "T Typ D"        ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_A:      s = "T Typ A"        ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_F:      s = "T Typ F"        ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_O:      s = "T Typ O"        ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_B:      s = "T Typ B"        ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_SK:     s = "T Typ SK"       ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_SQ:     s = "T Typ SQ"       ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_SKSQ_H: s = "T Typ SK/SQ H180 Part H" ' X= 80
        Case EIsokorbTypSchoeck.T_Typ_S:      s = "T Typ S"        ' X= 80
    
        Case EIsokorbTypSchoeck.XT_Typ_K:     s = "XT Typ K"        ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_KF:    s = "XT Typ K-F"      ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_KID:   s = "XT Typ K-ID"     ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_KU:    s = "XT Typ K-U"      ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_KUF:   s = "XT Typ K-U-F"    ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_KO:    s = "XT Typ K-O"      ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_KOF:   s = "XT Typ K-O-F"    ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_KHV:   s = "XT Typ K-HV"     ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_KBH:   s = "XT Typ K-BH"     ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_KWO:   s = "XT Typ K-WO"     ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_KWU:   s = "XT Typ K-WU"     ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_Q:     s = "XT Typ Q"        ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_QID:   s = "XT Typ Q-ID"     ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_QZ:    s = "XT Typ Q-Z"      ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_QP:    s = "XT Typ Q-P"      ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_QPZ:   s = "XT Typ Q-PZ"     ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_C:     s = "XT Typ C"        ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_H:     s = "XT Typ H"        ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_Z:     s = "XT Typ Z"        ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_D:     s = "XT Typ D"        ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_A:     s = "XT Typ A"        ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_F:     s = "XT Typ F"        ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_O:     s = "XT Typ O"        ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_B:     s = "XT Typ B"        ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_SK:    s = "XT Typ SK"       ' X=120
        Case EIsokorbTypSchoeck.XT_Typ_SQ:    s = "XT Typ SQ"       ' X=120
    
        Case EIsokorbTypSchoeck.CXT_Typ_K:    s = "XT Typ SQ"       ' X=120
        Case EIsokorbTypSchoeck.CXT_Typ_KF:   s = "XT Typ SQ"       ' X=120
        Case EIsokorbTypSchoeck.CXT_Typ_A:    s = "XT Typ SQ"       ' X=120
        Case EIsokorbTypSchoeck.CXT_Typ_A_Z:  s = "XT Typ SQ"       ' X=120
    
        Case EIsokorbTypSchoeck.RT_Typ_K:     s = "XT Typ SQ"
        Case EIsokorbTypSchoeck.RT_Typ_QP:    s = "XT Typ SQ"
        Case EIsokorbTypSchoeck.RT_Typ_SK:    s = "XT Typ SQ"
        Case EIsokorbTypSchoeck.RT_Typ_SQ:    s = "XT Typ SQ"
        
        
        Case Else:         s = ""
        End Select
    Case Else
    
    End Select
    IsokorbTyp_ToStr = s
End Function

