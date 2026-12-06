VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PEExeReader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mPFN    As String
Private mStrErr As String
Private mIsValidFileFormat As Boolean
Private mDateGMT As Date
Private mPEExeHeader1() As Long
Private mPEExeHeader2() As Long
Private mPEExe() As Long

Public Sub NewC(aPFN As String)
  mPFN = aPFN
  mStrErr = vbNullString
End Sub

Public Function Read(Optional DeleteInt3 As Boolean) As Boolean
TryE: On Error GoTo CatchE
Dim FNr As Integer: FNr = FreeFile
Dim s As Long, l1 As Long, l2 As Long
  Open mPFN For Binary As #FNr
  If Err.Number = 0 Then
    mStrErr = vbNullString
    If ReadPEExeHeader(FNr) Then
      'If CheckPEExeHeader Then
        l1 = ((mPEExeHeader2(64) + 3) And -4&) / 4 - 1
        l2 = mPEExeHeader2(67) + 1
        'ReDim Preserve mPEExeHeader2(0 To l1 \ 4 - 1)
        ReDim mPEExe(0 To l1)
        'If Err Then
        '  MsgBox "could not re-dimension target array"
        '  warum sollte das passieren?
        'Else
          Get #FNr, l2, mPEExe
        If DeleteInt3 And (mPEExe(0) And 255) = &HCC Then
          mPEExe(0) = (mPEExe(0) And &HFFFFFF00) Or &H90
        End If
        's = 24# * 60 * 60
        'mPEExeHeader2(10) = mPEExeHeader2(2) / s
        'mPEExeHeader2(11) = mPEExeHeader2(2) - mPEExeHeader2(10) * s
        'mPEExeHeader2(12) = DateSerial(1970, 1, 2)
        'mDateGMT = mPEExeHeader2(10) + Sgn(mPEExeHeader2(11)) + mPEExeHeader2(11) / s + mPEExeHeader2(12)
        'End If
        Read = True
      'End If
    End If
  End If
  Close #FNr
  Exit Function
CatchE:
  Close #FNr
  Call ErrHandler("Read")
End Function
Private Function ReadPEExeHeader(aFNr As Integer) As Boolean
TryE: On Error GoTo CatchE
  ReDim mPEExeHeader1(0 To 71) As Long
  Dim tmp As Long
  Get #aFNr, , mPEExeHeader1
  tmp = mPEExeHeader1(15) '+ 1
  ReDim Preserve mPEExeHeader1(0 To tmp \ 4 - 1)
  ReDim mPEExeHeader2(0 To 71) As Long
  Get #aFNr, tmp + 1, mPEExeHeader2
  mIsValidFileFormat = (Seek(aFNr) >= (tmp + 288))
  ReadPEExeHeader = True
  Exit Function
CatchE:
  Call ErrHandler("ReadPEExeHeader")
End Function
Private Function CheckPEExeHeader() As Boolean
  CheckPEExeHeader = True
  If Not IsExecutable Then Call ErrHandler("Not an executable file"):                 CheckPEExeHeader = False
  If Not IsWinExec Then Call ErrHandler("Not a windows executable"):                  CheckPEExeHeader = False
  If Not IsPE Then Call ErrHandler("Only PE-files as supported"):                     CheckPEExeHeader = False
  If Not HasSections Then Call ErrHandler("File has no sections included"):           CheckPEExeHeader = False
  If HasMoreSections Then Call ErrHandler("More than one section is not supported"):  CheckPEExeHeader = False
  If IsSymbolTable Then Call ErrHandler("Symbol tables are not supported"):           CheckPEExeHeader = False
  If IncludesUnresolvedExternal Then Call ErrHandler("File must not include unresolved externals"): CheckPEExeHeader = False
  If IsCorrupt Then Call ErrHandler("File is corrupt"):                               CheckPEExeHeader = False
  If IsCodeSectionEmpty Then Call ErrHandler("Code section is empty"):                CheckPEExeHeader = False
  If Not IsOnlyCodeSection Then Call ErrHandler("Only code sections are supported"):  CheckPEExeHeader = False
  If IncludesRelocatables Then Call ErrHandler("Code must not include relocatables"): CheckPEExeHeader = False
End Function
Public Property Get ErrorToString() As String
  ErrorToString = mStrErr
End Property
Public Sub WWrite(Optional aPFN As String)
Dim FNm As String
  If Len(aPFN) > 0 Then
    FNm = aPFN
  Else
    FNm = mPFN
  End If
  Dim FNr As Integer: FNr = FreeFile
  Open FNm For Binary As #FNr
  Put FNr, , mPEExeHeader1
  Put FNr, , mPEExeHeader2
  Put FNr, , mPEExe
  Close #FNr
End Sub

'//##########################\\' Bool Headerprops '//##########################\\'
Public Property Get IsExecutable() As Boolean
  If (mPEExeHeader1(0) And &HFFFF&) = &H5A4D& Then IsExecutable = True
End Property
Public Property Get IsWinExec() As Boolean
  If mPEExeHeader1(15) <> 0 Then IsWinExec = True
End Property
Public Function IsValidFileFormat() As Boolean
  IsValidFileFormat = mIsValidFileFormat
End Function
Public Property Get IsPE() As Boolean
  If mPEExeHeader2(0) = &H4550 Then If (mPEExeHeader2(1) And &HFFFF&) = &H14C Then IsPE = True
End Property
Public Property Get HasSections() As Boolean
  If mPEExeHeader2(1) <> &H14C& Then HasSections = True
End Property
Public Property Get HasMoreSections() As Boolean
  If mPEExeHeader2(1) > &H1014C Then HasMoreSections = True
End Property
Public Property Get IsSymbolTable()
  If mPEExeHeader2(3) Or mPEExeHeader2(4) Then IsSymbolTable = True
End Property
Public Property Get IncludesUnresolvedExternal() As Boolean
  If (mPEExeHeader2(5) And &H20000) = 0 Then IncludesUnresolvedExternal = True
End Property
Public Property Get IsCorrupt()
  If (mPEExeHeader2(6) And &HFFFF&) <> &H10B& Then IsCorrupt = True
End Property
Public Property Get IsCodeSectionEmpty() As Boolean
  If mPEExeHeader2(7) = 0 Then IsCodeSectionEmpty = True
End Property
Public Property Get IsOnlyCodeSection() As Boolean
  If (mPEExeHeader2(71) And &H20000020) = &H20000020 Then IsOnlyCodeSection = True
End Property
Public Property Get IncludesRelocatables() As Boolean
  If mPEExeHeader2(70) Then IncludesRelocatables = True
End Property
Public Function ToVBAsmString() As String
    Dim tmp     As String * 22
    Dim txt     As String
    Dim ret     As String
    Dim gmt     As Date
    Dim I1      As Long
    
    'If EXE2ARR(fsc, asm, gmt, delInt3) Then
        I1 = Len(Format(UBound(asm)))
        ret = "    Static asm(" & UBound(asm) & ") as Long" & _
              "    ' " & fsc & " " & gmt & " (GMT)@@" & _
              "    If asm(0) = 0 Then@"

        For I1 = 0 To UBound(asm)
            If (I1 Mod cnt) = 0 Then
                ret = ret & Mid$("@        ", IIf(I1, 1, 2))
            End If
            
            txt = Hex(asm(I1))
            If (Len(txt) = 4) And (Asc(txt) > 55) Then txt = txt & "&"
            
            tmp = "asm(" & I1 & ")=&H" & txt & _
                  IIf(I1 < UBound(asm) And _
                     (I1 Mod cnt) <> cnt - 1, ":", "")
            ret = ret & tmp
        Next
        
        ret = ret & "@    End If@"
        
        'Clipboard.Clear
        'Clipboard.SetText Replace(ret, "@", vbCrLf)
        'Debug.Print "copied to clipboard"
        EXE2ASM = True
    'End If

End Function
'Privates
Private Sub ErrHandler(StrErr As String)
  If Err = 0 Then
    mStrErr = mStrErr & StrErr & vbCrLf
  Else
    mStrErr = mStrErr & "FehlerNr: " & Err.Number & " in: PEExeReader::" & StrErr & vbCrLf _
                      & Err.Description & vbCrLf
  End If
End Sub
