VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IsokorbResData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'              cv    , H      , M
Private m_MRes(1 To 2, 1 To 10, 1 To 13) As Single

'für beide cv und alle Höhen
'              V1 -V3, M1 -M13
Private m_VRes(1 To 3, 1 To 13) As Single

'für beide cv und alle Höhen, nur VV
'            VV1+ VV1-,M1 - M13
Private m_VVRes(1 To 2, 1 To 13) As Single

'                V1 - V3,M1 - M13
Private m_BewZugV(1 To 3, 1 To 13) As BewehrungStab
Private m_BewQukV(1 To 3, 1 To 13) As BewehrungStab

'               VV1+ VV1-,M1 - M13
Private m_BewZugVV(1 To 2, 1 To 13) As BewehrungStab
Private m_BewQukVV(1 To 2, 1 To 13) As BewehrungStab

Private m_BewDrkV(1 To 3, 1 To 13) As BewehrungStab
Private m_BewDrkVV(1 To 2, 1 To 13) As BewehrungStab

Private m_BewSondBueVV(1 To 13) As BewehrungStab

'OK this class is for XT Typ K only
'But OK we defined an interface, so now we need an interface class
'OK we need another Class
Private Sub Class_Initialize()
    
    'cv=35
    Add_MRes 1, 160, -8.9, -15, -20.8, -23.8, -25.5, -29.3, -33.1, -37.1, -46.4, -46.4
    Add_MRes 1, 170, -10, -16.9, -23.2, -26.5, -28.8, -33, -37.5, -42, -52.1, -52.1
    Add_MRes 1, 180, -11.2, -18.8, -25.6, -29.2, -32.1, -36.8, -41.8, -46.8, -57.8, -57.8, -56, -80.8, -94.4
    Add_MRes 1, 190, -12.3, -20.7, -27.9, -31.9, -35.5, -40.6, -46.2, -51.5, -63.5, -63.5, -62.6, -89, -103.8
    Add_MRes 1, 200, -13.6, -22.7, -30.3, -34.6, -38.7, -44.2, -50.7, -56.2, -69.3, -69.3, -69.4, -97, -113.2
    Add_MRes 1, 210, -14.8, -24.7, -32.7, -37.3, -41.9, -47.8, -55.2, -60.8, -75, -75, -76.2, -105.2, -122.6
    Add_MRes 1, 220, -16, -26.7, -35, -40, -45, -51.4, -59.8, -65.4, -80.7, -80.7, -83, -113.2, -132.2
    Add_MRes 1, 230, -17.3, -28.7, -37.4, -42.7, -48.2, -55, -64.2, -70.1, -86.4, -86.4, -89.6, -121.4, -141.6
    Add_MRes 1, 240, -18.6, -30.8, -39.8, -45.4, -51.3, -58.6, -68.5, -74.7, -92.2, -92.2, -96.4, -129.4, -151
    Add_MRes 1, 250, -20, -33, -42.1, -48.1, -54.4, -62.2, -72.8, -79.4, -97.9, -97.9, -103.2, -137.4, -160.4
    
    'cv=50
    'Add_MRes 2, 160
    'Add_MRes 2, 170
    Add_MRes 2, 180, -9.5, -16, -22, -25.2, -27.2, -31.3, -35.4, -39.7, -49.2, -49.2
    Add_MRes 2, 190, -10.7, -17.9, -24.4, -27.9, -30.6, -35, -39.8, -44.6, -54.9, -54.9
    Add_MRes 2, 200, -11.8, -19.8, -26.7, -30.6, -33.9, -38.8, -44.2, -49.2, -60.7, -60.7, -59.4, -85, -99
    Add_MRes 2, 210, -13, -21.8, -29.1, -33.3, -37.1, -42.4, -48.6, -53.8, -66.4, -66.4, -66, -93, -108.6
    Add_MRes 2, 220, -14.3, -23.8, -31.5, -36, -40.3, -46, -53.1, -58.5, -72.1, -72.1, -72.8, -101.2, -118
    Add_MRes 2, 230, -15.5, -25.8, -33.8, -38.7, -43.4, -49.6, -57.7, -63.1, -77.8, -77.8, -79.6, -109.2, -127.4
    Add_MRes 2, 240, -16.8, -27.9, -36.2, -41.4, -46.6, -53.2, -62.1, -67.8, -83.6, -83.6, -86.2, -117.2, -136.8
    Add_MRes 2, 250, -18.1, -29.9, -38.6, -44.1, -49.7, -56.8, -66.4, -72.4, -89.3, -89.3, -93, -125.4, -146.2
    
    Add_VRes 1, 28.2, 28.2, 28.2, 35.3, 35.3, 35.3, 75.2, 87.8, 112.8, 112.8, 117.6, 117.6, 117.6
    Add_VRes 2, 50.1, 50.1, 62.7, 62.7, 62.7, 62.7, 100.3, 112.8, 125.4, 125.4, 169.2, 169.2, 169.2
    Add_VRes 3, 0, 0, 0, 100.3, 87.8, 100.3, 0, 0, 0, 0, 230.4, 230.4, 230.4
    
    Add_VVRes 1, 0, 0, 50.1, 50.1, 50.1, 50.1, 75.2, 87.8
    Add_VVRes 2, 0, 0, -50.1, -50.1, -50.1, -50.1, -50.1, -50.1
    
    Add_BewZugV 1, "4ø8", "7ø8", "10ø8", "12ø8", "13ø8", "15ø8", "8ø12", "9ø12", "12ø12", "13ø12", "6ø14", "7ø14", "8ø14"
    Add_BewZugV 2, "4ø8", "7ø8", "10ø8", "12ø8", "13ø8", "15ø8", "8ø12", "9ø12", "12ø12", "13ø12", "6ø14", "7ø14", "8ø14"
    Add_BewZugV 3, "---", "---", "----", "12ø8", "13ø8", "15ø8", "----", "----", "-----", "-----", "----", "----", "----"
    Add_BewZugVV 1, "--", "---", "12ø8", "14ø8", "15ø8", "8ø12", "9ø12", "11ø12", "----", "-----", "----", "----", "----"
    
    Add_BewQukV 1, "4ø6", "4ø6", "4ø6", "5ø6", "5ø6", "5ø6", "6ø8", "7ø8", "9ø8", "9ø8", "3ø10", "3ø10", "3ø10"
    Add_BewQukV 2, "4ø8", "4ø8", "5ø8", "5ø8", "5ø8", "5ø8", "8ø8", "9ø8", "10ø8", "10ø8", "3ø12", "3ø12", "3ø12"
    Add_BewQukV 3, "---", "---", "---", "8ø8", "7ø8", "8ø8", "---", "---", "----", "----", "3ø14", "3ø14", "3ø14"
    Add_BewQukVV 1, "--", "---", "4ø8", "4ø8", "4ø8", "4ø8", "6ø8", "7ø8", "----", "----", "----", "----", "----"
    Add_BewQukVV 2, "--", "---", "4ø8", "4ø8", "4ø8", "4ø8", "4ø8", "4ø8", "----", "----", "----", "----", "----"
    
    Add_BewDrkV 1, "4", "6", "7", "8", "7", "8", "11", "12", "18", "18", "5ø16", "-", "-"
    Add_BewDrkV 2, "4", "6", "7", "8", "7", "8", "11", "12", "18", "18", "5ø16", "-", "-"
    Add_BewDrkV 3, "-", "-", "-", "8", "7", "8", "--", "--", "--", "--", "----", "6ø16", "7ø16"
    Add_BewDrkVV 1, "-", "-", "8", "8", "12", "13", "15", "17", "-", "-", "-", "-", "-"
    Add_SondBueVV 1, "-", "-", "-", "-", "-", "4", "4", "4", "4", "4", "-", "-", "-"
    
End Sub

Private Sub Add_MRes(ByVal icv As Integer, ByVal h As Integer, ParamArray paramsM())
    Dim i As Long: i = icv
    Dim j As Long: j = (h - 150) / 10
    Dim k As Long
    For k = LBound(paramsM) To UBound(paramsM)
        m_MRes(i, j, k + 1) = CSng(paramsM(k))
    Next
End Sub

Private Sub Add_VRes(ByVal iv As Integer, ParamArray paramsV())
    Dim i As Long: i = iv
    Dim j As Long
    For j = LBound(paramsV) To UBound(paramsV)
        m_VRes(i, j + 1) = CSng(paramsV(j))
    Next
End Sub

Private Sub Add_VVRes(ByVal ivvposneg As Integer, ParamArray paramsVV())
    Dim i As Long: i = ivvposneg
    Dim j As Long
    For j = LBound(paramsVV) To UBound(paramsVV)
        m_VVRes(i, j + 1) = CSng(paramsVV(j))
    Next
End Sub
' ^ ############################## ^ ' Widerstände ' ^ ############################## ^ '

' v ############################## v '  Bewehrung  ' v ############################## v '
Private Sub Add_BewZugV(ByVal iv As Integer, ParamArray paramsV())
    Dim i As Long: i = iv
    Dim j As Long, sBew As String, bew As BewehrungStab
    For j = LBound(paramsV) To UBound(paramsV)
        sBew = CStr(paramsV(j))
        Set bew = MNew.BewehrungStabS(sBew): bew.Name = "Zugstäbe"
        Set m_BewZugV(i, j + 1) = bew
    Next
End Sub

Private Sub Add_BewZugVV(ByVal ivv As Integer, ParamArray paramsVV())
    Dim i As Long: i = ivv
    Dim j As Long, sBew As String, bew As BewehrungStab
    For j = LBound(paramsVV) To UBound(paramsVV)
        sBew = CStr(paramsVV(j))
        Set bew = MNew.BewehrungStabS(sBew): bew.Name = "Zugstäbe"
        Set m_BewZugVV(i, j + 1) = bew
    Next
End Sub

Private Sub Add_BewQukV(ByVal iv As Integer, ParamArray paramsV())
    Dim i As Long: i = iv
    Dim j As Long, sBew As String, bew As BewehrungStab
    For j = LBound(paramsV) To UBound(paramsV)
        sBew = CStr(paramsV(j))
        Set bew = MNew.BewehrungStabS(sBew): bew.Name = "Querkraftstäbe"
        Set m_BewQukV(i, j + 1) = bew
    Next
End Sub

Private Sub Add_BewQukVV(ByVal ivv As Integer, ParamArray paramsV())
    Dim i As Long: i = ivv
    Dim j As Long, sBew As String, bew As BewehrungStab
    For j = LBound(paramsV) To UBound(paramsV)
        sBew = CStr(paramsV(j))
        Set bew = MNew.BewehrungStabS(sBew): bew.Name = "Querkraftstäbe"
        Set m_BewQukVV(i, j + 1) = bew
    Next
End Sub

Private Sub Add_BewDrkV(ByVal iv As Integer, ParamArray paramsV())
    Dim i As Long: i = iv
    Dim j As Long, sBew As String, bew As BewehrungStab
    For j = LBound(paramsV) To UBound(paramsV)
        sBew = CStr(paramsV(j))
        Set bew = MNew.BewehrungStabS(sBew): bew.Name = "Drucklager"
        Set m_BewDrkV(i, j + 1) = bew
    Next
End Sub

Private Sub Add_BewDrkVV(ByVal ivv As Integer, ParamArray paramsV())
    Dim i As Long: i = ivv
    Dim j As Long, sBew As String, bew As BewehrungStab
    For j = LBound(paramsV) To UBound(paramsV)
        sBew = CStr(paramsV(j))
        Set bew = MNew.BewehrungStabS(sBew): bew.Name = "Drucklager"
        Set m_BewDrkVV(i, j + 1) = bew
    Next
End Sub

Private Sub Add_SondBueVV(ByVal ivv As Integer, ParamArray paramsV())
    Dim i As Long: i = ivv
    Dim j As Long, sBew As String, bew As BewehrungStab
    For j = LBound(paramsV) To UBound(paramsV)
        sBew = CStr(paramsV(j))
        Set bew = MNew.BewehrungStabS(sBew): bew.Name = "Sonderbügel"
        Set m_BewSondBueVV(j + 1) = bew
    Next
End Sub
' ^ ############################## ^ '  Bewehrung  ' ^ ############################## ^ '

' Res=resistance=Widerstände
' Momentenwiderstand
Public Property Get MRes(aIsokorb As Isokorb) As Single
    With aIsokorb
        Dim i As Integer: i = IIf(.CV = 35, 1, 2)
        Dim j As Integer: j = (.Height - 150) / 10
        Dim k As Integer: k = .TragsMoment
        MRes = m_MRes(i, j, k)
    End With
End Property

' Querkraftwiderstand positiv
Public Property Get VResPos(aIsokorb As Isokorb) As Single
    With aIsokorb
        Dim i As Integer
        Dim j As Integer: j = .TragsMoment
        If .TragsQuPos <> 0 Then
            i = .TragsQuPos
            VResPos = m_VRes(i, j)
        ElseIf .TragsQuPosNeg <> 0 Then
            i = .TragsQuPosNeg
            VResPos = m_VVRes(i, j)
        End If
    End With
End Property

' Querkraftwiderstand negativ
Public Property Get VResNeg(aIsokorb As Isokorb) As Single
    With aIsokorb
        Dim i As Integer
        Dim j As Integer: j = .TragsMoment
        If .TragsQuPosNeg <> 0 Then
            i = 2 '.TragsQuPosNeg
            VResNeg = m_VVRes(i, j)
        End If
    End With
End Property

'                V1 - V3,M1 - M13
Public Property Get BewZug(aIsokorb As Isokorb) As BewehrungStab
    With aIsokorb
        Dim i As Integer
        Dim j As Integer: j = .TragsMoment
        If .TragsQuPos <> 0 Then
            i = .TragsQuPos
            Set BewZug = m_BewZugV(i, j)
        ElseIf .TragsQuPosNeg <> 0 Then
            i = .TragsQuPosNeg
            Set BewZug = m_BewZugVV(i, j)
        End If
    End With
End Property

Public Property Get BewQuerkraftPos(aIsokorb As Isokorb) As BewehrungStab
    With aIsokorb
        Dim i As Integer
        Dim j As Integer: j = .TragsMoment
        If .TragsQuPos <> 0 Then
            i = .TragsQuPos
            Set BewQuerkraftPos = m_BewQukV(i, j)
        ElseIf .TragsQuPosNeg <> 0 Then
            i = .TragsQuPosNeg
            Set BewQuerkraftPos = m_BewQukVV(i, j)
        End If
    End With
End Property

Public Property Get BewQuerkraftNeg(aIsokorb As Isokorb) As BewehrungStab
    With aIsokorb
        Dim i As Integer
        Dim j As Integer: j = .TragsMoment
        If .TragsQuPosNeg <> 0 Then
            i = 2 '.TragsQuPosNeg
            Set BewQuerkraftNeg = m_BewQukVV(i, j)
        End If
    End With
End Property

'Private m_BewDrkV(1 To 3, 1 To 13) As BewehrungStab
'Private m_BewDrkVV(1 To 2, 1 To 13) As BewehrungStab
'Private m_BewSondBueVV(1 To 13) As BewehrungStab

Public Property Get BewDrucklager(aIsokorb As Isokorb) As BewehrungStab
    With aIsokorb
        Dim i As Integer
        Dim j As Integer: j = .TragsMoment
        If .TragsQuPos <> 0 Then
            i = .TragsQuPos
            Set BewDrucklager = m_BewDrkV(i, j)
        ElseIf .TragsQuPosNeg <> 0 Then
            i = .TragsQuPosNeg
            Set BewDrucklager = m_BewDrkVV(i, j)
        End If
    End With
End Property

Public Property Get BewSonderbuegel(aIsokorb As Isokorb) As BewehrungStab
    With aIsokorb
        Dim i As Integer: i = .TragsMoment
        Set BewSonderbuegel = m_BewSondBueVV(i)
    End With
End Property

