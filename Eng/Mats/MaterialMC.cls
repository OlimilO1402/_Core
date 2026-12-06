VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MaterialMC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'class MaterialMC describes a linear-elastic, non-auxetic, isotrop material due to Hooke / Mohr-Coulomb
Private m_Name   As String
Private m_Norm   As String
Private m_EModul As Double '[N/mm²] E Elatizitätsmodul  ' [1 N/mm²] = [1 MN/m²] = [1 MPa] // [1 Pa] = [1 N/m²] 'https://de.wikipedia.org/wiki/Elastizit%C3%A4tsmodul
Private m_GModul As Double '[N/mm²] G Schubmodul                  '          https://de.wikipedia.org/wiki/Schubmodul
Private m_KModul As Double '[N/mm²] K Kompressionsmodul                     'https://de.wikipedia.org/wiki/Kompressionsmodul
Private m_nue    As Double '[-]     nue Poisson-/Querdehnzahl               'https://de.wikipedia.org/wiki/Poissonzahl
Private m_rho    As Double '[kg/m³] rho Dichte                    'DIN 1306: https://de.wikipedia.org/wiki/Dichte ' https://de.wikipedia.org/wiki/DIN_1306
Private m_gam    As Double '[kN/m³] gam Wichte = rho/ (10 * m_g)  '          https://de.wikipedia.org/wiki/Wichte '

Friend Sub New_(EModul As Double, GModul As Double, KModul As Double, nue As Double, Dichte_rho As Double, Optional ByVal Wichte_gam As Double = 0, Optional ByVal Name As String = "", Optional ByVal Norm As String = "")
    m_EModul = EModul: m_GModul = GModul: m_KModul = KModul: m_nue = nue
    m_gam = IIf(Wichte_gam = 0, MMaterials.Dichte_ToWichte(m_rho), Wichte_gam)
    m_rho = IIf(Dichte_rho = 0, MMaterials.Wichte_ToDichte(m_gam), Dichte_rho)
    m_Name = Name: m_Norm = Norm
    CalcMissingParams
End Sub

'copy to MNew
'Public Function MaterialMC(ByVal EModul As Double, ByVal GModul As Double, ByVal KModul As Double, ByVal nue As Double, ByVal Dichte_rho As Double, Optional ByVal Wichte_gam As Double = 0, Optional ByVal Name As String = "", Optional ByVal Norm As String = "") As MaterialMC
'    Set MaterialMC = New MaterialMC: MaterialMC.New_ EModul, GModul, KModul, nue, Dichte_rho, Wichte_gam, Name, Norm
'End Function
Public Sub NewC(other As MaterialMC)
    With other
        m_Name = .Name
        m_Norm = .Norm
        m_EModul = .EModul
        m_GModul = .GModul
        m_KModul = .KModul
        m_nue = .nue
        m_rho = .Dichte
        m_gam = .Wichte
    End With
    CalcMissingParams
End Sub

Public Function Clone() As MaterialMC
    Set Clone = New MaterialMC: Clone.NewC Me
End Function

Public Property Get Key() As String: Key = IIf(Len(m_Name) = 0, Me.Ptr, m_Name): End Property
'Public Property Get Key() As String:       Key = m_Name:     End Property
'Public Property Get Key() As String:       Key = Me.Ptr:     End Property
Public Property Get Name() As String:     Name = m_Name:     End Property
Public Property Get Norm() As String:     Norm = m_Norm:     End Property
Public Property Get EModul() As Double: EModul = m_EModul:   End Property
Public Property Get GModul() As Double: GModul = m_GModul:   End Property
Public Property Get KModul() As Double: KModul = m_KModul:   End Property
Public Property Get nue() As Double:       nue = m_nue:      End Property
Public Property Get Dichte() As Double: Dichte = m_rho:      End Property
Friend Property Let Dichte(ByVal Value As Double): m_rho = Value:      End Property
Public Property Get Wichte() As Double: Wichte = m_gam:      End Property
Friend Property Let Wichte(ByVal Value As Double): m_gam = Value:   End Property
Public Property Get Ptr():                 Ptr = ObjPtr(Me): End Property

Public Function ToStr(Optional ByVal isLong As Boolean = False) As String
    Dim s As String: s = m_Name
    If isLong Then
        s = s & vbCrLf
        s = s & "Norm                : " & m_Norm & vbCrLf
        s = s & "Elatizitätsmodul  E = " & m_EModul & " [N/mm²]" & vbCrLf
        s = s & "Schubmodul        G = " & m_GModul & " [N/mm²]" & vbCrLf
        s = s & "Kompressionsmodul K = " & m_KModul & " [N/mm²]" & vbCrLf
        s = s & "Querdehnzahl    nue = " & m_nue & " [-]" & vbCrLf
        s = s & "Dichte          rho = " & m_rho & " [kg/m³]" & vbCrLf 'die Standardeinheit der Dichte ist heutzutage nicht mehr kg/dm³ sondern aus den SI-Einheiten kg/m³
        s = s & "Wichte          gam = " & m_gam & " [kN/m³]" & vbCrLf
    End If
    ToStr = s
End Function

Public Sub SetParams(Optional EModul, Optional GModul, Optional KModul, Optional nue, Optional DichteRho, Optional WichteGam, Optional Name, Optional Norm)
    If Not IsMissing(EModul) Then m_EModul = CDbl(EModul)
    If Not IsMissing(GModul) Then m_GModul = CDbl(GModul)
    If Not IsMissing(KModul) Then m_KModul = CDbl(KModul)
    If Not IsMissing(nue) Then m_nue = CDbl(nue)
    If Not IsMissing(DichteRho) Then m_rho = CDbl(DichteRho)
    If Not IsMissing(WichteGam) Then m_gam = CDbl(WichteGam)
    If Not IsMissing(Name) Then m_Name = Name
    If Not IsMissing(Norm) Then m_Norm = Norm
    CalcMissingParams
End Sub

Private Sub CalcMissingParams()
    Dim mess As String: mess = "Error: too few arguments for elastic isotrop material" & vbCrLf & Me.ToStr
    If m_EModul = 0 Then
        'm_EModul = GetEModul..
        If m_nue = 0 Then
            If m_GModul = 0 Or m_KModul = 0 Then MsgBox mess 'Error too few arguments for elastic isotrope material
            m_EModul = GetEmodulGK(m_GModul, m_KModul)
        Else
            If m_GModul = 0 Then
                If m_KModul = 0 Then MsgBox mess 'Error too few arguments for elastic isotrope material
                m_EModul = GetEmodulGnue(m_GModul, m_nue)
            Else
                If m_KModul = 0 Then MsgBox mess 'Error too few arguments for elastic isotrop material
                m_EModul = GetEmodulKnue(m_KModul, m_nue)
            End If
        End If
    End If
    If m_GModul = 0 Then
        'm_GModul = GetGModul..
        If m_nue = 0 Then
            If m_EModul = 0 Or m_KModul = 0 Then MsgBox mess  'Error too few arguments for elastic isotrope material
            m_GModul = GetGModulEK(m_EModul, m_KModul)
        Else
            If m_KModul = 0 Then
                If m_nue = 0 Then MsgBox mess 'Error too few arguments for elastic isotrope material
                m_GModul = GetGModulEnue(m_EModul, m_nue)
            Else
                If m_nue = 0 Then MsgBox mess 'Error too few arguments for elastic isotrope material
                m_GModul = GetGModulKnue(m_KModul, m_nue)
            End If
        End If
    End If
    If m_KModul = 0 Then
        'm_K = GetKModul..
        If m_nue = 0 Then
            If m_EModul = 0 Or m_GModul = 0 Then MsgBox mess  'Error too few arguments for elastic isotrope material
            m_KModul = GetKModulEG(m_EModul, m_GModul)
        Else
            If m_EModul = 0 Then
                If m_GModul = 0 Then MsgBox mess 'Error too few arguments for elastic isotrope material
                m_KModul = GetKModulGnue(m_GModul, m_nue)
            Else
                If m_GModul = 0 Then MsgBox mess 'Error too few arguments for elastic isotrope material
                m_KModul = GetKModulEnue(m_EModul, m_nue)
            End If
        End If
    End If
    If m_nue = 0 Then
        'm_nue = GetNue..
        If m_EModul = 0 Then
            If m_GModul = 0 Or m_KModul = 0 Then MsgBox mess  'Error too few arguments for elastic isotrope material
            m_nue = GetNueGK(m_GModul, m_KModul)
        Else
            If m_GModul = 0 Then
                If m_KModul = 0 Then MsgBox mess 'Error too few arguments for elastic isotrope material
                m_nue = GetNueEG(m_EModul, m_GModul)
            Else
                If m_KModul = 0 Then MsgBox mess 'Error too few arguments for elastic isotrope material
                m_nue = GetNueEK(m_EModul, m_KModul)
            End If
        End If
    End If
    'Should we do this in here?
    'maybe it's better to decide in the property
    'so why?
    'If m_rho = 0 Then m_rho = MMaterials.Wichte_ToDichte(m_gam)
    'If m_gam = 0 Then m_gam = MMaterials.Dichte_ToWichte(m_rho)
End Sub

'Kompressionsmodul berechnen
Private Function GetKModulEnue(ByVal EModul As Double, ByVal nue As Double) As Double
    If nue = 0.5 Then Exit Function
    GetKModulEnue = EModul / (3 - 6 * nue)
End Function
Private Function GetKModulEG(ByVal EModul As Double, ByVal GModul As Double) As Double
    If EModul = 3 * GModul Then Exit Function 'gilt auch für E=0 und G=0
    GetKModulEG = GModul * EModul / (9 * GModul - 3 * EModul)
End Function
Private Function GetKModulGnue(ByVal GModul As Double, ByVal nue As Double) As Double
    If nue = 0.5 Then Exit Function
    GetKModulGnue = (2 * GModul * (1 + nue)) / (3 * (1 - 2 * nue))
End Function

'Schubmodul berechnen
Private Function GetGModulEnue(ByVal EModul As Double, ByVal nue As Double) As Double
    If nue = -1 Then Exit Function
    GetGModulEnue = EModul / (2 * (1 + nue))
End Function
Private Function GetGModulEK(ByVal EModul As Double, ByVal KModul As Double) As Double
    If EModul = 9 * KModul Then Exit Function
    GetGModulEK = 3 * KModul * EModul / (9 * KModul - EModul)
End Function
Private Function GetGModulKnue(ByVal KModul As Double, ByVal nue As Double) As Double
    If nue = -1 Then Exit Function
    GetGModulKnue = 3 * (1 - 2 * nue) * KModul / (2 * (1 + nue))
End Function

'Elastizitätsmodul berechnen
Private Function GetEmodulGnue(ByVal GModul As Double, ByVal nue As Double) As Double
    'no problem at all
    GetEmodulGnue = 2 * (1 + nue) * GModul
End Function
Private Function GetEmodulKnue(ByVal KModul As Double, ByVal nue As Double) As Double
    'no problem at all
    GetEmodulKnue = 3 * (1 - 2 * nue) * KModul
End Function
Private Function GetEmodulGK(ByVal GModul As Double, ByVal KModul As Double) As Double
    If GModul = -3 * KModul Then Exit Function
    GetEmodulGK = 9 * KModul * GModul / (3 * KModul + GModul)
End Function

'Querdehnzahl, Poissonzahl nue berechnen
Private Function GetNueEG(ByVal EModul As Double, ByVal GModul As Double) As Double
    If GModul = 0 Then Exit Function
    GetNueEG = EModul / (2 * GModul) - 1
End Function
Private Function GetNueEK(ByVal EModul As Double, ByVal KModul As Double) As Double
    If KModul = 0 Then Exit Function
    GetNueEK = (3 * KModul - EModul) / (6 * KModul)
End Function
Private Function GetNueGK(ByVal GModul As Double, ByVal KModul As Double) As Double
    If GModul = -3 * KModul Then Exit Function
    GetNueGK = (3 * KModul - 2 * GModul) / (6 * KModul + 2 * GModul)
End Function

