VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BewehrungStab"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Klasse stellt eine Bewehrungsangabe dar wie z.B. 3ø8/15 d.h. 3 Stäbe/Bügel mit Durchmesser 8mm im Abstand 15cm
Private m_Name    As String
Private m_Anzahl  As Single
Private m_Durchm  As Single  'in mm
Private m_Abstand As Single  'in cm

Friend Sub New_(aName As String, aAnzahl As Single, aDurchm_mm As Single, aAbstand_cm As Single)
    m_Name = aName: m_Anzahl = aAnzahl: m_Durchm = aDurchm_mm: m_Abstand = aAbstand_cm
End Sub
'Copy to MNew:
'Public Function BewehrungStab(aName As String, ByVal aAnzahl As Integer, ByVal aDurchm_mm As Integer, ByVal aAbstand_cm As Single) As BewehrungStab
'    Set BewehrungStab = New BewehrungStab: BewehrungStab.New_ aName, aAnzahl, aDurchm_mm, aAbstand_cm
'End Function
Friend Sub NewS(ByVal Bewehrung As String)
    Parse Bewehrung
End Sub

Public Function Parse(ByVal Bewehrung As String) As Boolean
    'Funktion parst eine Bewehrungangabe. z.B: "4", "4ø8", "4ø8/15", "ø8/15", "8/15"
    Bewehrung = Trim(Bewehrung)
    Dim l As Long: l = Len(Bewehrung)
    If l = 0 Then Exit Function
    Dim PosCharDurchm As Long: PosCharDurchm = InStr(Bewehrung, "ø")
    Dim PosCharSlash  As Long: PosCharSlash = InStr(Bewehrung, "/")
    If PosCharSlash = 0 Then PosCharSlash = InStr(Bewehrung, "-")
    Dim sn As String: sn = "0" 'String Anzahl
    Dim sd As String: sd = "0" 'string Durchm
    Dim sa As String: sa = "0" 'string Abstand
    If PosCharDurchm = 0 Then
        If PosCharSlash = 0 Then
            '"4" Angabe nur eine zahl, dann ist die Angabe eine Menge bzw Anzahl an stäbe
            sn = Bewehrung
        ElseIf 1 < PosCharSlash Then
            '"8/15" Angabe Durchm aber ohne Durchm-zeichen und angabe Abstand
            sd = Left(Bewehrung, PosCharSlash - 1)
            sa = Mid$(Bewehrung, PosCharSlash)
        End If
    ElseIf PosCharDurchm = 1 Then
        sd = Mid$(Bewehrung, PosCharDurchm)
        If PosCharSlash = 0 Then
            '"ø8" Angabe nur ein Durchm
            '
        Else
            '"ø8/15" Angabe Durchmesser und Abstand
            'sd = Mid$(Bewehrung, PosCharDurchm)
            sa = Mid$(Bewehrung, PosCharSlash)
        End If
    ElseIf 1 < PosCharDurchm Then
        sn = Left(Bewehrung, PosCharDurchm - 1)
        If PosCharSlash = 0 Then
            '"4ø8" Angabe ist nur Anzahl und Durchmesser
            If PosCharDurchm = l Then
                '"4ø8" Angabe ist nur Anzahl mit Durchmesserzeichen aber ohne Durchmesserangabe
                '
            Else
                sd = Mid$(Bewehrung, PosCharDurchm + 1)
            End If
        ElseIf PosCharDurchm < PosCharSlash Then
            'OK evtl vollständige Angabe mit Anzahl, Durchmesser und Abstand z.B. 5ø8/15
            sn = Trim$(Left(Bewehrung, PosCharDurchm - 1))
            sa = Trim$(Mid$(Bewehrung, PosCharDurchm, PosCharSlash - PosCharDurchm))
        End If
    'ElseIf 1 = PosCharDurchm And PosCharDurchm < PosCharSlash Then
        'ohne Anzahl nur Durchmesser und Abstand 'ø8/15
    End If
    If Not IsNumeric(sn) Then
        MsgBox "Illegal character: " & sn & vbCrLf & "in string: " & Bewehrung & vbCrLf & "A number was expected!"
        sn = "0"
    End If
    If Not IsNumeric(sd) Then
        MsgBox "Illegal character: " & sd & vbCrLf & "in string: " & Bewehrung & vbCrLf & "A number was expected!"
        sd = "0"
    End If
    If Not IsNumeric(sa) Then
        MsgBox "Illegal character: " & sa & vbCrLf & "in string: " & Bewehrung & vbCrLf & "A number was expected!"
        sa = "0"
    End If
    Me.New_ "", CInt(sn), CInt(sd), CSng(sa)
End Function

Public Property Get Name() As String
    Name = m_Name
End Property
Public Property Let Name(ByVal Value As String)
    m_Name = Value
End Property

Public Property Get Anzahl() As Single
    Anzahl = m_Anzahl
End Property

Public Property Get Durchmesser() As Single
    Durchmesser = m_Durchm
End Property

Public Property Get Abstand() As Single
    Abstand = m_Abstand
End Property

Friend Function ToStr() As String
    'ToStr = m_Anzahl & "-0-" & m_Durchm & IIf(m_Abstand <> 0, "/" & m_Abstand, "")
    Dim sn As String: sn = IIf(m_Anzahl > 0, m_Anzahl, "")
    Dim sd As String: sd = IIf(m_Durchm > 0, "ø" & m_Durchm, "")
    Dim sa As String: sa = IIf(m_Abstand > 0, "/" & m_Abstand, "")
    ToStr = sn & sd & sa 'm_Anzahl & "ø" & m_Durchm & IIf(m_Abstand <> 0, "/" & m_Abstand, "")
End Function
