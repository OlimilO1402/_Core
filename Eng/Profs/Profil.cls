VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Profil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'
'Mit möglichst kurzen Funktionsnamen, können alle mathematischen Formeln so bleiben wie sie ursprünglich in der Mathamtik notiert sind

'Public Property Get H() As Double:    End Property 'Querschnittshöhe in z-Richtung
'Public Property Get b() As Double:    End Property 'Querschnittsbreite in y-Richtung
'Public Property Get a() As Double:    End Property 'Querschnittsfläche
'Public Property Get yS() As Double:   End Property 'S = Schwerpunkt
'Public Property Get zS() As Double:   End Property 'S = Schwerpunkt
'Public Property Get yM() As Double:   End Property 'M = Schubmittelpunkt
'Public Property Get zM() As Double:   End Property 'M = Schubmittelpunkt
'Public Property Get Sy() As Double:   End Property 'Statisches Moment um die y-Achse Integral(z*dA) (z.B. b*h^2/8)
'Public Property Get Sz() As Double:   End Property 'Statisches Moment um die z-Achse Integral(y*dA) (z.B. h*b^2/8)
'Public Property Get Wely() As Double: End Property 'elastisches Widerstandsmoment um die y-Achse    (z.B. b*h^2/6) ider 2*Iy /h
'Public Property Get Welz() As Double: End Property 'elastisches Widerstandsmoment um die z-Achse    (z.B. h*b^2/6)
'Public Property Get Wply() As Double: End Property 'plastisches Widerstandsmoment um die y-Achse
'Public Property Get Wplz() As Double: End Property
'Public Property Get Iyy() As Double:  End Property
'Public Property Get Izz() As Double:  End Property
'Public Property Get Iyz() As Double:  End Property
'Public Property Get Ip() As Double:   End Property
'Public Property Get iip() As Double:  End Property
'Public Property Get It() As Double:   End Property
'Public Property Get Wt() As Double:   End Property
Public Property Get Norm() As String: End Property
Public Property Get Name() As String: End Property
Public Function Data() As ProfilData: End Function
Public Function ToStr() As String:    End Function
Public Function GetDlg() As Form:     End Function
