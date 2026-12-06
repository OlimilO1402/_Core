VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEDocument"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Implements ISerializable
'enthät alles andere
'PEExeReader, 'PEHeader, 'Sections 'ImportList, 'ExportList
 
Public Header As PEHeaders

Private mFS As FileStream
Private mStrErr As String

Friend Sub New_(aPFN As String)
    Set mFS = MNew.FileStream(aPFN)
End Sub
Public Property Get FileName()
    FileName = mFS.FileName
End Property
Public Function ReadHeader() As Boolean
Try: On Error GoTo Catch
    Dim br As BinaryReader: Set br = MNew.BinaryReader(mFS)
    If Header Is Nothing Then Set Header = New PEHeaders
    'ReadHeader = Header.Read(br)
    'CSerializable(Header).DeSerialize(br)
    CDeserialize br, Header
    ReadHeader = True
    Exit Function
Catch:
    ErrHandler "ReadHeader"
End Function
Public Function WriteHeader(Optional aBW As BinaryWriter) As Boolean
Try: On Error GoTo Catch
    Dim BW As BinaryWriter
    If aBW Is Nothing Then
        Dim FS As FileStream: Set FS = MNew.FileStream(mFS.FileName & ".PEHeader")
        Set BW = MNew.BinaryWriter(FS)
    Else
        Set BW = aBW
    End If
    Call CSerialize(BW, Header)
    WriteHeader = True
    Exit Function
Catch:
    Call ErrHandler("WriteHeader")
End Function
Public Function ReadSectionRawData(Index As Long)
    Dim aSH As PESectionHeader
    If Index = -1 Then
        'Alle lesen
        If Not Header.NTHeaders.SectionHeaders Is Nothing Then
            Dim br As BinaryReader: Set br = MNew.BinaryReader(mFS)
            For Each aSH In Header.NTHeaders.SectionHeaders
                Call aSH.ReadRawData(br)
            Next
        End If
    Else
        'nur einen lesen
        Set aSH = Header.NTHeaders.SectionHeaders.Item(Index)
        Call aSH.ReadRawData(br)
    End If
End Function
Public Sub WWrite(BolHeader As Boolean, PASections() As String)
    'hier kann man angeben, was alles in eine Datei geschrieben werden soll
    'BolHeader = True: der PEHEader wird geschrieben
    'PASections soll ein Array aus Integer Werten sein,
    'ein einzelner Eintrag in PASections soll einfach die
    'Nummer einer Section angeben.
    'so:
    ' 1: die Section 1 wird geschrieben
    ' 2: die Section 2 wird geschrieben
    ' 3: die Section 3 wird geschrieben
    Dim FS As FileStream:   Set FS = MNew.FileStream(mFS.FileName & ".ERDEx")
    Dim BW As BinaryWriter: Set BW = MNew.BinaryWriter(FS)
    If BolHeader Then _
        Call WriteHeader(BW)
    Dim i As Long
    Dim aSH As PESectionHeader
    Dim Index As Long
    If IsArray(PASections) Then
        For i = LBound(PASections) To UBound(PASections)
            'Index = CLng(PASections(i))
            'If List1.Selected(i) Then
              Set aSH = Header.NTHeaders.SectionHeaders.Item(PASections(i))
              Call aSH.WriteRawData(BW)
            'End If
        Next
    End If
End Sub

Public Function ExtractSectionRawData(Index As Long)
    Dim aSH As PESectionHeader
    If Index <= Header.NTHeaders.SectionHeaders.Count Then
        Set aSH = Header.NTHeaders.SectionHeaders.Item(Index)
        Dim br As BinaryReader: Set br = MNew.BinaryReader(mFS)
        Call aSH.ReadRawData(br)
        Call mFS.CClose
        Dim FS As FileStream: Set FS = MNew.FileStream(mFS.FileName & "_Section" & CStr(Index) & ".raw")
        Dim BW As BinaryWriter: Set BW = MNew.BinaryWriter(mFS)
        Call aSH.WriteRawData(BW)
        Call FS.CClose
        aSH.EraseRawData
    End If
End Function
Public Sub Clear()
    Set Header = Nothing
End Sub
Public Sub SectionNameToListBox(aLB As ListBox)
    Dim aSH As PESectionHeader
    For Each aSH In Header.NTHeaders.SectionHeaders
        Call aLB.AddItem(aSH.SectionName)
    Next
End Sub

Private Sub ErrHandler(StrErr As String, Optional bMess As Boolean = True)
    If Err = 0 Then
        mStrErr = mStrErr & StrErr & vbCrLf
    Else
        mStrErr = mStrErr & "FehlerNr: " & Err.Number & " in: BinaryReader::" & StrErr & vbCrLf _
                          & Err.Description & vbCrLf
    End If
    If bMess Then
        MsgBox mStrErr, vbCritical
        mStrErr = vbNullString
    End If
End Sub



