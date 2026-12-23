VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Isokorbs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_Data As IsokorbResData
Private m_List As Collection 'Of Isokorb

Private Sub Class_Initialize()
    Set m_Data = New IsokorbResData
    Set m_List = New Collection
    Add_XT_K 35
    Add_XT_K 50
    Add_XT_K 35, True
    Add_XT_K 50, True
    
End Sub

Private Sub Add_XT_K(ByVal CV As Integer, Optional ByVal isF As Boolean = False)
    
    'isF = XT Typ K-F fürs Fertigteilwerk mit abnehmbarem Oberteil
    
    Dim man As String: man = "Schöck"
    Dim ityp As Integer: ityp = EIsokorbTypSchoeck.XT_Typ_K + IIf(isF, 1, 0)
    Dim h As Integer: h = IIf(CV = 35, 160, IIf(CV = 50, 180, 0))
    Dim l As Integer
    Dim m_max As Integer
    Dim m As Integer, v As Integer
    
    Do
        m_max = IIf(CV = 35 And h < 180, 10, IIf(CV = 50 And h < 200, 10, 13))
        
        For v = 1 To 2
            For m = 1 To m_max
                l = IIf(m < 11, 1000, 500)
                m_List.Add MNew.Isokorb(m_Data, man, ityp, CV, h, l, m, v)
            Next
        Next
        
        v = 3
        For m = 4 To 8
            l = IIf(m < 11, 1000, 500)
            m_List.Add MNew.Isokorb(m_Data, man, ityp, CV, h, l, m, v)
        Next
        If m_max > 10 Then
            For m = 11 To 13
                l = IIf(m < 11, 1000, 500)
                m_List.Add MNew.Isokorb(m_Data, man, ityp, CV, h, l, m, v)
            Next
        End If
        
        v = 0
        Dim vv As Integer: vv = 1
        For m = 3 To 8
            l = IIf(m < 11, 1000, 500)
            m_List.Add MNew.Isokorb(m_Data, man, ityp, CV, h, l, m, v, vv)
        Next
        
        h = h + 10
    Loop While h <= 250
End Sub

Public Property Get Count() As Long
    Count = m_List.Count
End Property
    
Public Function ToStr() As String
    'alle IsokorbVarianten auflisten
    Dim s As String
    Dim isok As Isokorb
    Dim i As Long
    For i = 1 To m_List.Count
        Set isok = m_List.Item(i)
        s = s & isok.ToStr & vbCrLf
    Next
    ToStr = s
End Function

Public Function ResToStr() As String
    'alle IsokorbVarianten auflisten
    Dim s As String
    Dim isok As Isokorb
    Dim i As Long
    For i = 1 To m_List.Count
        Set isok = m_List.Item(i)
        s = s & isok.ResToStr & vbCrLf
    Next
    ResToStr = s
End Function

