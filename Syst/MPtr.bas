Attribute VB_Name = "MPtr"
Option Explicit

'In this module you can find everything you need concerning pointers in general and for proper working with it, LongPtr, safearray, udt-pointer, byte-swapper, array-ptr, function and collection

Private Type SafeArray
    cDims      As Integer     ' 2 Anzahl der Dimensionen
    fFeatures  As Integer     ' 2 different Flags
    cbElements As Long        ' 4 Anzahl an Bytes per Element
    cLocks     As Long        ' 4 Anzahl der Locks, wenn auf Array zugegriffen wird
    pvData     As Long        ' 4 Pointer zum Speicheranfang der Daten
    cElements  As Long        ' 4 Anzahl der Elemente die in der ersten Dimension erlaubt sind
    lLBound    As Long        ' 4 unterster Index der ersten Dimension
End Type

Private Type SafeArrayBound
    cElements  As Long        ' 4 Anzahl der Elemente die je Dimension erlaubt sind
    lLBound    As Long        ' 4 Unterster Index der Dimension
End Type

Private Type SafeArray2D
    cDims        As Integer
    fFeatures    As Integer
    cbElements   As Long
    cLocks       As Long
    pvData       As Long
    Bounds(0 To 1) As SafeArrayBound
End Type


'this Enum will be used in the SafeArray-descriptor
'
'Private Const FADF_AUTO        As Long = &H1&
'Private Const FADF_STATIC      As Long = &H2&
'Private Const FADF_EMBEDDED    As Long = &H4&
'Private Const FADF_FIXEDSIZE   As Long = &H10&
'Private Const FADF_RECORD      As Long = &H20&
'Private Const FADF_HAVEIID     As Long = &H40&
'Private Const FADF_HAVEVARTYPE As Long = &H80&
'Private Const FADF_BSTR        As Long = &H100&
'Private Const FADF_UNKNOWN     As Long = &H200&
'Private Const FADF_DISPATCH    As Long = &H400&
'Private Const FADF_VARIANT     As Long = &H800&
Public Enum SAFeature
    FADF_AUTO = &H1         ' An array that is allocated on the stack.
    FADF_STATIC = &H2       ' An array that is statically allocated.
    FADF_EMBEDDED = &H4     ' An array that is embedded in a structure.
    
    FADF_FIXEDSIZE = &H10   ' An array that may not be resized or reallocated.
    FADF_RECORD = &H20      ' An array that contains records. When set, there will be a pointer to the IRecordInfo interface at negative offset 4 in the array descriptor.
    FADF_HAVEIID = &H40     ' An array that has an IID identifying interface. When set, there will be a GUID at negative offset 16 in the safe array descriptor. Flag is set only when FADF_DISPATCH or FADF_UNKNOWN is also set.
    FADF_HAVEVARTYPE = &H80 ' An array that has a variant type. The variant type can be retrieved with SafeArrayGetVartype.
    
    FADF_BSTR = &H100       ' An array of BSTRs.
    FADF_UNKNOWN = &H200    ' An array of IUnknown*.
    FADF_DISPATCH = &H400   ' An array of IDispatch*.
    FADF_VARIANT = &H800&   ' An array of VARIANTs.
    FADF_RESERVED = &HF008  ' Bits reserved for future use.
End Enum

#If VBA7 = 0 Then
    Public Enum LongPtr
        [_]
    End Enum
#End If
'#If Win64 = 0 Then
'    Public Enum LongLong
'        [_]
'    End Enum
'#End If

Public LongPtr_Empty As LongPtr 'Const

#If Win64 Then
    Public Const SizeOf_LongPtr As Long = 8
    Public Const SizeOf_Variant As Long = 20
    Public Const IDE_ADDROF_REL As Long = 55
#Else
    Public Const SizeOf_LongPtr As Long = 4
    Public Const SizeOf_Variant As Long = 16
    Public Const IDE_ADDROF_REL As Long = 22
#End If

' https://learn.microsoft.com/en-us/windows/win32/api/oaidl/ns-oaidl-safearray
' https://learn.microsoft.com/en-us/windows/win32/api/oaidl/ns-oaidl-safearraybound
' a SafeArray-descriptor serves perfectly as a universal pointer
Public Type TUDTPtr
    psa        As LongPtr ' pointer to cDims
    Reserved   As LongPtr ' vbVarType / IRecordInfo
    cDims      As Integer ' The number of Dimensions
    fFeatures  As Integer ' Flags SAFeature but int16
    cbElements As Long    ' The size of an array element.
    cLocks     As Long    ' The number of times the array has been locked without a corresponding unlock.
    pvData     As LongPtr ' The data
    cElements  As Long    ' The number of elements in the dimension.
    lLBound    As Long    ' The lower bound of the dimension.
End Type

' the TSafeArrayPtr lightweight-object structure
Public Type TSafeArrayPtr
    pSAPtr As TUDTPtr
    psa()  As TUDTPtr
End Type

'Public Type VBGuid
'    Data1 As Long
'    Data2 As Integer
'    Data3 As Integer
'    Data5(0 To 7) As Byte
'End Type
'
'Public GUID_NULL As VBGuid

Public Type TCharPointer
    pudt    As TUDTPtr
    Chars() As Integer
End Type

Public Type TLongPointer
    pudt     As TUDTPtr
    Values() As Long 'Ptr
End Type

' v ' ############################## ' v '   HIWORD,LOWORD,HIBYTE,LOBYTE   ' v ' ############################## ' v '

Public Type TByte4
    ValLOWORD_LOBYTE As Byte
    ValLOWORD_HIBYTE As Byte
    ValHIWORD_LOBYTE As Byte
    ValHIWORD_HIBYTE As Byte
End Type

Public Type TByte2
    ValLOBYTE As Byte
    ValHIBYTE As Byte
End Type

Public Type TIntByte2
    ValLOWORD As TByte2
    ValHIWORD As TByte2
End Type

Public Type TInteger2
    ValLOWORD As Integer
    ValHIWORD As Integer
End Type

Public Type TByte
    Value As Byte
End Type

Public Type TInteger
    Value As Integer
End Type

Public Type TLong
    Value As Long
End Type

' ^ ' ############################## ' ^ '   HIWORD,LOWORD,HIBYTE,LOBYTE   ' ^ ' ############################## ' ^ '


' v ' ############################## ' v '    All Copy Memory Functions    ' v ' ############################## ' v '

#If Win64 Then
    Public Declare PtrSafe Sub GetMemArr Lib "msvbvm60" Alias "GetMem8" (ByRef Arr() As Any, ByRef Value As LongPtr) 'same as ArrPtr
    Public Declare PtrSafe Sub PutMemArr Lib "msvbvm60" Alias "PutMem8" (ByRef Dst As Any, ByVal Src As LongPtr)
#Else
    Public Declare Sub GetMemArr Lib "msvbvm60" Alias "GetMem4" (ByRef arr() As Any, ByRef Value As LongPtr) 'same as ArrPtr
    Public Declare Sub PutMemArr Lib "msvbvm60" Alias "PutMem4" (ByRef Dst As Any, ByVal src As LongPtr)
#End If

#If VBA7 Then
    Public Declare PtrSafe Sub GetMem1 Lib "msvbvm60" (ByRef Src As Any, ByRef Dst As Any)
    Public Declare PtrSafe Sub GetMem2 Lib "msvbvm60" (ByRef Src As Any, ByRef Dst As Any)
    Public Declare PtrSafe Sub GetMem4 Lib "msvbvm60" (ByRef Src As Any, ByRef Dst As Any)
    Public Declare PtrSafe Sub GetMem8 Lib "msvbvm60" (ByRef Src As Any, ByRef Dst As Any)
    
    Public Declare PtrSafe Sub PutMem1 Lib "msvbvm60" (ByRef Dst As Any, ByVal Src As Byte)
    Public Declare PtrSafe Sub PutMem2 Lib "msvbvm60" (ByRef Dst As Any, ByVal Src As Integer)
    Public Declare PtrSafe Sub PutMemBol Lib "msvbvm60" (ByRef Dst As Any, ByVal Src As Boolean)
    Public Declare PtrSafe Sub PutMem4 Lib "msvbvm60" (ByRef Dst As Any, ByVal Src As Long)
    Public Declare PtrSafe Sub PutMemSng Lib "msvbvm60" Alias "PutMem4" (ByRef Dst As Any, ByVal Src As Single)
    Public Declare PtrSafe Sub PutMem8 Lib "msvbvm60" (ByRef Dst As Any, ByVal Src As Currency)
    Public Declare PtrSafe Sub PutMemDbl Lib "msvbvm60" Alias "PutMem8" (ByRef Dst As Any, ByVal Src As Double)
    Public Declare PtrSafe Sub PutMemDat Lib "msvbvm60" Alias "PutMem8" (ByRef Dst As Any, ByVal Src As Date)
    #If Win64 Then
        Public Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" (ByRef pDst As Any, ByRef pSrc As Any, ByVal BytLen As LongLong)
        Public Declare PtrSafe Sub RtlZeroMemory Lib "kernel32" (ByRef pDst As Any, ByVal BytLen As LongLong)
        Public Declare PtrSafe Sub RtlFillMemory Lib "kernel32" (ByRef pDst As Any, ByVal BytLen As LongLong)
        'https://learn.microsoft.com/en-us/windows-hardware/drivers/ddi/wdm/nf-wdm-rtlcomparememory
        Public Declare PtrSafe Function RtlCompareMemory Lib "kernel32" (ByRef pSrc0 As Any, ByRef pSrc1 As Any, ByVal BytLen As LongLong) as Long
    #Else
        Public Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" (ByRef pDst As Any, ByRef pSrc As Any, ByVal BytLen As Long)
        Public Declare PtrSafe Sub RtlZeroMemory Lib "kernel32" (ByRef pDst As Any, ByVal BytLen As Long)
        Public Declare PtrSafe Sub RtlFillMemory Lib "kernel32" (ByRef pDst As Any, ByVal BytLen As Long)
        'https://learn.microsoft.com/en-us/windows-hardware/drivers/ddi/wdm/nf-wdm-rtlcomparememory
        Public Declare PtrSafe Function RtlCompareMemory Lib "kernel32" (ByRef pSrc0 As Any, ByRef pSrc1 As Any, ByVal BytLen As Long) as Long
    #End If
    Public Declare PtrSafe Function IsBadCodePtr Lib "kernel32" (ByVal lpfn As LongPtr) As Long
    Public Declare PtrSafe Function ArrPtr Lib "msvbvm60" Alias "VarPtr" (ByRef pArr() As Any) As LongPtr
    Public Declare PtrSafe Sub SafeArrayAccessData Lib "oleaut32" (ByVal psa As Any, ByRef ppvData_out As Any)
    
    Private Declare PtrSafe Function lstrlen Lib "kernel32.dll" Alias "lstrlenA" (ByVal lpString As String) As Long
    Private Declare PtrSafe Function lstrcpy Lib "kernel32.dll" Alias "lstrcpyA" (ByVal lpStrDst As String, ByVal lpStrSrc As String) As Long
#Else
    'GetMem and PutMem are copying memory just like RtlMoveMemory but only for a certain amount of bytes
    Public Declare Sub GetMem1 Lib "msvbvm60" (ByRef src As Any, ByRef Dst As Any)
    Public Declare Sub GetMem2 Lib "msvbvm60" (ByRef src As Any, ByRef Dst As Any)
    Public Declare Sub GetMem4 Lib "msvbvm60" (ByRef src As Any, ByRef Dst As Any)
    Public Declare Sub GetMem8 Lib "msvbvm60" (ByRef src As Any, ByRef Dst As Any)
    
    Public Declare Sub PutMem1 Lib "msvbvm60" (ByRef Dst As Any, ByVal src As Byte)
    Public Declare Sub PutMem2 Lib "msvbvm60" (ByRef Dst As Any, ByVal src As Integer)
    Public Declare Sub PutMemBol Lib "msvbvm60" (ByRef Dst As Any, ByVal src As Boolean)
    Public Declare Sub PutMem4 Lib "msvbvm60" (ByRef Dst As Any, ByVal src As Long)
    Public Declare Sub PutMemSng Lib "msvbvm60" Alias "PutMem4" (ByRef Dst As Any, ByVal src As Single)
    Public Declare Sub PutMem8 Lib "msvbvm60" (ByRef Dst As Any, ByVal src As Currency)
    Public Declare Sub PutMemDbl Lib "msvbvm60" Alias "PutMem8" (ByRef Dst As Any, ByVal src As Double)
    Public Declare Sub PutMemDat Lib "msvbvm60" Alias "PutMem8" (ByRef Dst As Any, ByVal src As Date)
    
    Public Declare Sub RtlMoveMemory Lib "kernel32" (ByRef pDst As Any, ByRef pSrc As Any, ByVal BytLen As Long)
    Public Declare Sub RtlZeroMemory Lib "kernel32" (ByRef pDst As Any, ByVal BytLen As Long)
    Public Declare Sub RtlFillMemory Lib "kernel32" (ByRef pDst As Any, ByVal BytLen As Long)
    'https://learn.microsoft.com/en-us/windows/win32/api/winbase/nf-winbase-isbadcodeptr
    'BOOL IsBadCodePtr( [in] FARPROC lpfn );
    Private Declare Function IsBadCodePtr Lib "kernel32" (ByVal lpfn As LongPtr) As Long

    'https://learn.microsoft.com/en-us/windows-hardware/drivers/ddi/wdm/nf-wdm-rtlcomparememory
    Public Declare Function RtlCompareMemory Lib "ntdll" (ByRef pSrc1 As Any, ByRef pSrc2 As Any, ByVal BytLen As Long) As Long ' NTSYSAPI
    'RtlCompareMemory returns the number of bytes in the two blocks that match. If all bytes match up to the specified Length value, the Length value is returned.
    
    Public Declare Function ArrPtr Lib "msvbvm60" Alias "VarPtr" (ByRef pArr() As Any) As LongPtr
    
    Public Declare Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
    Public Declare Function lstrcpyW Lib "kernel32" (ByVal lpStrDst As LongPtr, ByVal lpStrSrc As LongPtr) As Long
    
    Public Declare Function SafeArrayCreate Lib "oleaut32" (ByVal vt As Integer, ByVal cDims As Long, ByRef rgsabound As SafeArrayBound) As Long
    Public Declare Function SafeArrayCreateEx Lib "oleaut32" (ByVal vt As Integer, ByVal cDims As Long, ByRef rgsabound As SafeArrayBound, ByRef pvExtra As Any) As Long
    Public Declare Function SafeArrayCreateVector Lib "oleaut32" (ByVal vt As Integer, ByVal lLBound As Long, ByVal cElements As Long) As Long
    Public Declare Function SafeArrayCreateVectorEx Lib "oleaut32" (ByVal vt As Integer, ByVal lLBound As Long, ByVal cElements As Long, ByRef pvExtra As Any) As Long
    Public Declare Function SafeArrayGetDim Lib "oleaut32" (ByRef psa As SafeArray) As Long
    Public Declare Function SafeArrayGetElemsize Lib "oleaut32" (ByRef psa As SafeArray) As Long
    Public Declare Sub SafeArrayAccessData Lib "oleaut32" (ByVal psa As Any, ByRef ppvData_out As Any)
       
#End If
' ^ ' ############################## ' ^ '    All Copy Memory Functions    ' ^ ' ############################## ' ^ '


' v ############################## v '    MByteSwapper Declarations    ' v ############################## v '
'
'now the question
'should we maybe integrate MByteSwapper completely into MPtr?
' * on the one hand I am the type of programmer who puts/organizes different things in different modules, then everything is in a pretty order, separated from each other.
'   now the question, is SwapByteOrder something different than pointers, on the one hand, yes it is, it just uses heavily intensively pointers and the UDTPtr-method.
' * on the other hand, again one more module . . . Unicode will be used by MString, PathFileName uses it and this are classes used and contained in nearly every project,
'   so there would be no need for even upgrading a single project containing classes PathFilename or MString.
'OK we give it a try we are copying it into MPtr and separating it with special lines.

' the TByteSwapper lightweight-object structure
Public Type TByteSwapper
    pB      As TUDTPtr
    tmpByte As Byte
    b()     As Byte
End Type

#If VBA7 Then
    
    'The following functions can be found in the dll SwapByteOrder, written in assembler, and are much faster.
    Public Declare PtrSafe Sub SBO_Rotate2 Lib "SwapByteOrder" Alias "SwapByteOrder16" (ByRef Ptr As Any)
    Public Declare PtrSafe Sub SBO_Rotate4 Lib "SwapByteOrder" Alias "SwapByteOrder32" (ByRef Ptr As Any)
    Public Declare PtrSafe Sub SBO_Rotate8 Lib "SwapByteOrder" Alias "SwapByteOrder64" (ByRef Ptr As Any)
    Public Declare PtrSafe Function SBO_RotateArray Lib "SwapByteOrder" Alias "SwapByteOrderArray" (ByRef Value() As Any) As Long
    Public Declare PtrSafe Sub SBO_RotateUDTArray Lib "SwapByteOrder" Alias "SwapByteOrderUDTArray" (ByRef Arr() As Any, ByRef udtDescription() As Integer)
    
#Else
    
    'The following functions can be found in the dll SwapByteOrder, written in assembler, and are much faster.
    Public Declare Sub SBO_Rotate2 Lib "SwapByteOrder" Alias "SwapByteOrder16" (ByRef Ptr As Any)
    Public Declare Sub SBO_Rotate4 Lib "SwapByteOrder" Alias "SwapByteOrder32" (ByRef Ptr As Any)
    Public Declare Sub SBO_Rotate8 Lib "SwapByteOrder" Alias "SwapByteOrder64" (ByRef Ptr As Any)
    Public Declare Function SBO_RotateArray Lib "SwapByteOrder" Alias "SwapByteOrderArray" (ByRef Value() As Any) As Long
    Public Declare Sub SBO_RotateUDTArray Lib "SwapByteOrder" Alias "SwapByteOrderUDTArray" (ByRef arr() As Any, ByRef udtDescription() As Integer)
    
#End If
' ^ ############################## ^ '    MByteSwapper Declarations    ' ^ ############################## ^ '

#If VBA7 Then
    '  http://visualbasic.happycodings.com/code-snippets/code5.html
    Private Declare PtrSafe Function IsNTAdmin Lib "advpack" (ByVal dwReserved As Long, ByRef lpdwReserved As Any) As Long
    'Private Declare PtrSafe Function AppRunsAsAdmin Lib "shell32" Alias "#680" () As Integer
#Else
    Private Declare Function IsNTAdmin Lib "advpack" (ByVal dwReserved As Long, ByRef lpdwReserved As Any) As Long
    '  http://www.vbforums.com/showthread.php?794967-RESOLVED-Application-Run-With-Admin-Rights
    'Private Declare Function AppRunsAsAdmin Lib "shell32" Alias "#680" () As Integer
    
#End If
Private m_Col As Collection


' v ############################## v '    Array-Ptr Functions   ' v ############################## v '

'1. first use ArrPtr, or StrArrPtr or VArrPtr to get the pointer to the safe-array-descriptor
'   from the array-variable, when it has a dimension, otherwise the pointer is 0
'   helper function for StringArrays
Public Function StrArrPtr(ByRef strArr As Variant) As LongPtr
'Attention, here 32bit-64bit-trap, so use only RtlMoveMemory to be variable in size of ptr
    RtlMoveMemory StrArrPtr, ByVal VarPtr(strArr) + 8, MPtr.SizeOf_LongPtr
End Function
Public Function VArrPtr(ByRef vArr As Variant) As LongPtr
    RtlMoveMemory VArrPtr, ByVal VarPtr(vArr) + 8, MPtr.SizeOf_LongPtr
End Function

Public Property Get VarSAPtr(ByRef vArr As Variant) As LongPtr
    '        VarSAPtr =
    PutMem4 VarSAPtr, VarPtr(vArr) + 8
    'should be the same as VArrPtr, shouldn't it?
End Property

'2. now you are able to use the Property SAPtr for all arrays, for assigning
'   the pointer to a safe-array-descriptor to another array.
Public Property Get SAPtr(ByVal pArr As LongPtr) As LongPtr
    RtlMoveMemory SAPtr, ByVal pArr, MPtr.SizeOf_LongPtr
End Property
Public Property Let SAPtr(ByVal pArr As LongPtr, ByVal RHS As LongPtr)
    RtlMoveMemory ByVal pArr, RHS, MPtr.SizeOf_LongPtr
End Property

'3. don't forget to delete the pointer before VB tries to do it.
Public Sub ZeroSAPtr(ByVal pArr As LongPtr)
    RtlZeroMemory ByVal pArr, MPtr.SizeOf_LongPtr
End Sub

Public Function DataPtr(ByVal SAPtr As LongPtr) As LongPtr
    SafeArrayAccessData SAPtr, DataPtr
End Function

Public Function UboundDim(arr) As Long
    'not for array of ud-type
Try: On Error GoTo Catch
    UboundDim = UBound(arr)
    Exit Function
Catch:
    UboundDim = -1
End Function

Public Function SafeUbound(ByVal pArr As LongPtr) As Long
    'for every array
    'usage: UboundArr(ArrPtr(myarr))
    If pArr = 0 Then
        SafeUbound = -1
    Else
        'UboundArr = UBound(arr)
        Dim sa As Long: sa = SAPtr(pArr)
        If sa = 0 Then
            SafeUbound = -1
        Else
            Call GetMem4(ByVal sa + 16, SafeUbound)
            If SafeUbound > 0 Then SafeUbound = SafeUbound - 1
        End If
    End If
End Function

Public Function Length(ByVal pArr As LongPtr) As Long
    'for every array
    'usage: UboundArr(ArrPtr(myarr))
    If pArr = 0 Then
        Length = -1
    Else
        'UboundArr = UBound(arr)
        Dim sa As Long: sa = SAPtr(pArr)
        If sa <> 0 Then
            Call GetMem4(ByVal sa + 16, Length)
        End If
    End If
End Function



' ^ ############################## ^ '    Array-Ptr Functions    ' ^ ############################## ^ '

' v ############################## v '    Array Functions   ' v ############################## v '

'Public Shared Function BinarySearch(ByVal array As System.Array, ByVal value As Object) As Integer
Public Function BinarySearch(ByVal pVarPtrArr As LongPtr, ByVal aPtrValue As LongPtr) As Long
'Zusammenfassung:
' Durchsucht ein ganzes sortiertes eindimensionales System.Array nach einem
' bestimmten Element. Dazu wird die von jedem Element des System.Array und
' vom angegebenen Objekt implementierte System.IComparable-Schnittstelle verwendet.
'Parameter:
' array: Das zu durchsuchende eindimensionale System.Array.
' value: Das Objekt, nach dem gesucht werden soll.
'Rückgabewerte:
' Der Index des angegebenen value im angegebenen array, sofern value gefunden wurde.
' – oder – Eine negative Zahl, die das bitweise Komplement des Index des ersten
' Elements darstellt, das größer als value ist, wenn value nicht gefunden wurde
' und value kleiner als mindestens ein Element von array ist.
' – oder – Eine negative Zahl, die das bitweise Komplement von 1 + Index des
' letzten Elements darstellt, wenn value nicht gefunden wurde und value größer
' als alle Elemente von array ist.
'Ok wir durchsuchen den Speicherbereich
Try: On Error GoTo Catch
    Dim sa      As SafeArray: sa = GetArrayDescriptor(pVarPtrArr)
    Dim nBCount As Long: nBCount = sa.cbElements
    Dim pE1     As LongPtr:  pE1 = sa.pvData
    Dim aPtr    As LongPtr
    For BinarySearch = 0 To sa.cElements
        aPtr = UnsignedAdd(pE1, BinarySearch * nBCount)
        If IsEqualMemory(aPtr, aPtrValue, nBCount) Then Exit Function
    Next
    'ne kein bitweises Komplement
    'einfach nur'n simples -1 für nicht gefunden
    BinarySearch = -1
    Exit Function
Catch:
  'BinarySearch = 0
End Function

Public Function IsEqualMemory(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal BytLen As Long) As Boolean
    IsEqualMemory = RtlCompareMemory(ByVal p1, ByVal p2, BytLen) = BytLen
End Function

'Public Shared Sub Copy(ByVal sourceArray As System.Array, ByVal destinationArray As System.Array, ByVal length As Integer)
'Public Shared Sub Copy(ByVal sourceArray As System.Array, ByVal destinationArray As System.Array, ByVal length As Long)
Public Function Copy(VarPtrArrSrc As LongPtr, VarPtrArrDst As LongPtr, Length As Long) As Boolean
'Zusammenfassung:
' Kopiert einen mit dem ersten Element beginnenden Elementbereich eines
' System.Array und fügt ihn ab dem ersten Element in ein anderes System.Array ein.
' Die Länge wird als 32-Bit-Ganzzahl angegeben.
'
'Parameter:
' sourceArray:      Das System.Array, das die zu kopierenden Daten enthält.
' destinationArray: Das System.Array, das die Daten empfängt.
' length:           Eine 32-Bit-Ganzzahl, die die Anzahl der zu kopierenden Elemente
'                   darstellt.
Try: On Error GoTo Catch
    Dim srcSA As SafeArray: srcSA = GetArrayDescriptor(VarPtrArrSrc)
    Dim dstSA As SafeArray: dstSA = GetArrayDescriptor(VarPtrArrDst)
    'die Anzahl der zu kopierenden Bytes ermitteln
    Dim nBCount As Long
    nBCount = Length * srcSA.cbElements 'bpe
    Dim pSrcToF As LongPtr: pSrcToF = srcSA.pvData
    Dim pDstToF As LongPtr: pDstToF = dstSA.pvData
    'der eigentliche Kopiervorgang des Speicherbereichs
    RtlMoveMemory ByVal pDstToF, ByVal pSrcToF, nBCount
    Copy = True
    Exit Function
Catch:
    Copy = False
End Function

Public Function GetArrayDescriptor(ByVal pArr As LongPtr) As SafeArray
    Dim psa As LongPtr
    'pSA = DeRef(pArr)
    RtlMoveMemory psa, ByVal pArr, SizeOf_LongPtr
    'Make sure we have a descriptor
    If psa Then
        'Copy the SafeArray descriptor
        RtlMoveMemory GetArrayDescriptor, ByVal psa, LenB(GetArrayDescriptor)
    End If
End Function

Private Function UnsignedAdd(Start As LongPtr, incr As LongPtr) As LongPtr
' This function is useful when doing pointer arithmetic,
' but note it only works for positive values of Incr
    If Start And &H80000000 Then 'Start < 0
        UnsignedAdd = Start + incr
    ElseIf (Start Or &H80000000) < -incr Then
        UnsignedAdd = Start + incr
    Else
        UnsignedAdd = (Start + &H80000000) + (incr + &H80000000)
    End If
End Function

Public Function CopyB(ByVal pFirstElemSrc As LongPtr, ByVal pFirstElemDst As LongPtr, ByVal nBLength As Long) As Boolean
'Wenn Elementgröße, und VarPtrFirstElm bekannt sind,
'dann ist diese Funktion auch möglich
'Achtung in den Funktionen des System.Array von .NET
'wird immer zuerst Source und dann Destination angegeben
'bei der Function RtlMoveMemory ist es genau andersherum
'also zuerst Destination und dann Source angeben.
'das ist meines erachtens auch näher an der Zuweisung
'( A = B : wo A:Destination, B:Source)
Try: On Error GoTo Catch
    RtlMoveMemory ByVal pFirstElemDst, ByVal pFirstElemSrc, nBLength
    CopyB = True
    Exit Function
Catch:
    CopyB = False
    MsgBox "Error in CopyB"
End Function
'Public Overridable Sub CopyTo(ByVal array As System.Array, ByVal index As Integer)
'Public Overridable Sub CopyTo(ByVal array As System.Array, ByVal index As Long)

'Public Shared Sub Copy(ByVal sourceArray As System.Array, ByVal sourceIndex As Integer, ByVal destinationArray As System.Array, ByVal destinationIndex As Integer, ByVal length As Integer)
'Public Shared Sub Copy(ByVal sourceArray As System.Array, ByVal sourceIndex As Long, ByVal destinationArray As System.Array, ByVal destinationIndex As Long, ByVal length As Long)
Public Function CopyI(ByVal pArrSrc As LongPtr, ByVal srcIndex As Long, ByVal pArrDst As LongPtr, ByVal dstIndex As Long, ByVal Length As Long) As Boolean
'Zusammenfassung:
' Kopiert einen beim angegebenen Quellindex beginnenden Elementbereich eines
' System.Array und fügt ihn ab dem angegebenen Zielindex in ein anderes System.Array
' ein. Die Länge und die Indizes werden als 32-Bit-Ganzzahlen angegeben.
'
'Parameter:
' sourceArray:      Das System.Array, das die zu kopierenden Daten enthält.
' sourceIndex:      Eine 32-Bit-Ganzzahl, die den Index im sourceArray angibt,
'                   ab dem kopiert werden soll.
' destinationArray: Das System.Array, das die Daten empfängt.
' destinationIndex: Eine 32-Bit-Ganzzahl, die den Index im destinationArray angibt,
'                   ab dem gespeichert werden soll.
' length:           Eine 32-Bit-Ganzzahl, die die Anzahl der zu kopierenden Elemente
'                   darstellt.
Try: On Error GoTo Catch
    Dim srcSA     As SafeArray: srcSA = GetArrayDescriptor(pArrSrc)
    Dim dstSA     As SafeArray: dstSA = GetArrayDescriptor(pArrDst)
    'die Anzahl der zu kopierenden Bytes ermitteln
    Dim nBCount   As Long:    nBCount = Length * srcSA.cbElements 'bpe
    Dim bytPerElm As Long:  bytPerElm = srcSA.cbElements
    'die Zeiger berechnen
    Dim pSrcToF   As LongPtr: pSrcToF = UnsignedAdd(srcSA.pvData, bytPerElm * srcIndex)
    Dim pDstToF   As LongPtr: pDstToF = UnsignedAdd(dstSA.pvData, bytPerElm * dstIndex)
    
    'der eigentliche Kopiervorgang auf dem Speicherbereich
    RtlMoveMemory ByVal pDstToF, ByVal pSrcToF, nBCount
    
    Exit Function
Catch:
    CopyI = False
    MsgBox "Error in CopyI"
End Function

'Public Shared Sub Reverse(ByVal array As System.Array)
'Public Shared Sub Reverse(ByVal array As System.Array, ByVal index As Integer, ByVal length As Integer)
Public Sub Reverse(ByVal pArr As LongPtr, Optional index As Long = 0, Optional ByVal Length As Integer = -1)
'Zusammenfassung:
' Kehrt die Reihenfolge der Elemente im gesamten eindimensionalen System.Array um.
' Kehrt die Reihenfolge der Elemente in einem Abschnitt des eindimensionalen System.Array um.
'Parameter:
' array:  Das umzukehrende eindimensionale System.Array.
' index:  Der Startindex des umzukehrenden Abschnitts.
' length: Die Anzahl der Elemente im umzukehrenden Abschnitt.
Try: On Error GoTo Catch
    Dim sa        As SafeArray:      sa = GetArrayDescriptor(pArr)
    Dim pI0       As LongPtr:       pI0 = sa.pvData
    Dim bytPerElm As Long:    bytPerElm = sa.cbElements
    ReDim TempBA(0 To sa.cbElements - 1) As Byte
    Dim pTempBAE1 As LongPtr: pTempBAE1 = VarPtr(TempBA(0))
    Dim i As Long 'i: Schleifenzähler
    If Length < 0 Then Length = sa.cElements
    Dim pI  As LongPtr 'der Pointer von Element i
    Dim pLI As LongPtr 'der Pointer von Element length-i
    For i = index To (Length - 1) \ 2
        pI = UnsignedAdd(pI0, i * bytPerElm)                 'Den Pointer von Element i ermitteln
        pLI = UnsignedAdd(pI0, (Length - 1 - i) * bytPerElm) 'Den Pointer von Element length-i ermitteln
        RtlMoveMemory ByVal pTempBAE1, ByVal pI, bytPerElm   'das Element i in den TempBA-Speicher kopieren
        RtlMoveMemory ByVal pI, ByVal pLI, bytPerElm         'das Element Length-i in den Speicher von Element i kopieren
        RtlMoveMemory ByVal pLI, ByVal pTempBAE1, bytPerElm  'das Element im TempBA-Speicher in den Speicher von Length-i kopieren
    Next
    Exit Sub
Catch:
    MsgBox "Error in Reverse"
End Sub


'Public Shared Sub Clear(ByVal array As System.Array, ByVal index As Integer, ByVal length As Integer)
Public Sub Clear(pVarPtrArr As Long, index As Long, Length As Long)
'Zusammenfassung:
' Legt einen Bereich von Elementen des Array je nach Elementtyp auf
' 0, false oder null fest.
'
'Parameter:
' array:  Das System.Array, dessen Elemente gelöscht werden sollen.
' index:  Der Startindex für den Bereich der zu löschenden Elemente.
' length: Die Anzahl der zu löschenden Elemente.
Try: On Error GoTo Catch
    Dim sa As SafeArray:      sa = GetArrayDescriptor(pVarPtrArr)
    'die Anzahl der zu löschenden Bytes ermitteln
    Dim nBCount As Long: nBCount = Length * sa.cbElements
    Dim pToM As LongPtr:    pToM = UnsignedAdd(sa.pvData, index * sa.cbElements)
    Call RtlZeroMemory(ByVal pToM, nBCount)
    Exit Sub
Catch:
    'Clear = False
End Sub

Public Sub CopyColPtr(ByVal pArrPtrDst As LongPtr, ByVal pVarPtrRow As LongPtr, ByVal cElements As Long)
Try: On Error GoTo Catch
    Dim psa As LongPtr: psa = DeRefF(pArrPtrDst)
    Dim p   As LongPtr:   p = UnsignedAdd(psa, 12) 'wieso 12?
    'den Datenpointer kopieren
    RtlMoveMemory ByVal p, pVarPtrRow, SizeOf_LongPtr
    'die Anzahl kopieren
    p = UnsignedAdd(p, SizeOf_LongPtr)
    RtlMoveMemory ByVal p, cElements, SizeOf_LongPtr
    Exit Sub
Catch:
    MsgBox "Error in CopyRowPtr"
End Sub

Public Sub AssignArray(ByVal pArrPtrDst As Long, ByVal pArrPtrSrc As Long)
    RtlMoveMemory ByVal pArrPtrDst, ByVal pArrPtrSrc, SizeOf_LongPtr
End Sub

Public Sub ZeroPvData(ByVal pArr As LongPtr)
    Dim psa     As LongPtr:     psa = DeRefF(pArr)
    Dim ppvData As LongPtr: ppvData = UnsignedAdd(psa, 12) 'wieso 12?
    RtlZeroMemory ppvData, SizeOf_LongPtr
End Sub

Public Function Array_Count(arr, Optional nDim As Long = 1) As Long
Try: On Error GoTo Catch
    Array_Count = UBound(arr, nDim) - LBound(arr, nDim)
    Exit Function
Catch:
    Array_Count = 0
End Function

'does not work:
'Public ArrSng() As Single '... ArrSng = Array(1, 2, 3)
'this function does:
'ArrSng = ArrayT(vbSingle, 1!, 2!, 3!)
Public Function ArrayT(ByVal Of_T As VbVarType, ParamArray arr())
    Dim i As Long, u As Long: u = UBound(arr)
    Select Case Of_T
    Case VbVarType.vbByte:      ReDim ArrayOfByt(0 To UBound(arr)) As Byte
                                For i = 0 To u: ArrayOfByt(i) = CByte(arr(i)): Next
                                ArrayT = ArrayOfByt: Exit Function
    Case VbVarType.vbInteger:   ReDim ArrayOfInt(0 To u) As Integer
                                For i = 0 To u: ArrayOfInt(i) = CInt(arr(i)): Next
                                ArrayT = ArrayOfInt: Exit Function
    Case VbVarType.vbLong:      ReDim ArrayOfLng(0 To u) As Long
                                For i = 0 To u: ArrayOfLng(i) = CLng(arr(i)): Next
                                ArrayT = ArrayOfLng: Exit Function
    Case VbVarType.vbSingle:    ReDim ArrayOfSng(0 To u) As Single
                                For i = 0 To u: ArrayOfSng(i) = CSng(arr(i)): Next
                                ArrayT = ArrayOfSng: Exit Function
    Case VbVarType.vbDouble:    ReDim ArrayOfDbl(0 To u) As Double
                                For i = 0 To u: ArrayOfDbl(i) = CDbl(arr(i)): Next
                                ArrayT = ArrayOfDbl: Exit Function
    Case VbVarType.vbCurrency:  ReDim ArrayOfCur(0 To u) As Currency
                                For i = 0 To u: ArrayOfCur(i) = CCur(arr(i)): Next
                                ArrayT = ArrayOfCur: Exit Function
    Case VbVarType.vbDecimal:   ReDim ArrayOfDec(0 To u) As Variant
                                For i = 0 To u: ArrayOfDec(i) = CDec(arr(i)): Next
                                ArrayT = ArrayOfDec: Exit Function
    End Select
End Function

' ^ ############################## ^ '    Array Functions    ' ^ ############################## ^ '
Public Function FncPtrStub(ByVal pFunction As LongPtr) As LongPtr
    FncPtrStub = pFunction
End Function

'retrieve the pointer to a function by using FncPtr(Addressof myfunction)
'thanks to Arne => AVB !Tipp0715!
Public Function FncPtr(ByVal pFunction As LongPtr) As LongPtr
    FncPtr = pFunction
    If Not IsInIDE() Then Exit Function
    ' Wird das Programm in der VB-IDE gestartet, befindet sich der eigentliche Zeiger auf eine Funktion
    ' bei (AddressOf X) + 22, AddressOf X selber zeigt nur auf einen Stub. (getestet mit VB 6)
    RtlMoveMemory FncPtr, ByVal pFunction + IDE_ADDROF_REL, SizeOf_LongPtr
    If IsBadCodePtr(FncPtr) Then FncPtr = pFunction
End Function

Public Function CLngPtr(v) As LongPtr
    CLngPtr = v
End Function

' http://www.activevb.de/tipps/vb6tipps/tipp0347.html
Public Function IsInIDE() As Boolean
Try: On Error GoTo Catch
    Debug.Print 1 / 0
    Exit Function
Catch: IsInIDE = True
End Function

'Get the pointer of something with VarPtr
'Public Property Get DeRef ?
'the "Property Get" of "Property Let DeRef" would just be VarPtr()
Public Property Let DeRef(ByVal Ptr As LongPtr, ByVal Value As LongPtr)
    RtlMoveMemory ByVal Ptr, Value, SizeOf_LongPtr
End Property
'use it like:
'Dim V  As Long:     V = 123: MsgBox V
'Dim pV As LongPtr: pV = VarPtr(V)
'DeRef(pV) = 456: MsgBox V


'it's just like VarPtr/ArrPtr
Public Function DeRefF(ByVal pArr As LongPtr) As LongPtr
    RtlMoveMemory DeRefF, ByVal pArr, SizeOf_LongPtr
End Function



' v ############################## v '    Collection Functions    ' v ############################## v '
Public Function Col_Contains(Col As Collection, Key As String) As Boolean
    'for this function all credits go to the incredible www.vb-tec.de alias Jost Schwider
    'you can find the original version of the function "IsInCollection" here: https://vb-tec.de/collctns.htm
    On Error Resume Next
    '"Extras->Optionen->Allgemein->Unterbrechen bei Fehlern->Bei nicht verarbeiteten Fehlern"
    If IsEmpty(Col(Key)) Then: 'DoNothing
    Col_Contains = (Err.Number = 0)
    On Error GoTo 0
End Function

Public Function Col_Add(Col As Collection, obj As Object) As Object
    Set Col_Add = obj:  Col.Add obj
End Function

'Public Function Col_Add(Col As Collection, Value)
'   'Nope just use eiter "Col.Add Value" or Col.Add Value, CStr(Value)
'    Col_AddV = Value:   Col.Add Value
'End Function

Public Function Col_AddKey(Col As Collection, obj As Object) As Object
    Set Col_AddKey = obj:  Col.Add obj, obj.Key ' the object needs to have a Public Function/PropertyGet Key As String
End Function

Public Function Col_AddOrGet(Col As Collection, obj As Object) As Object
    Dim Key As String: Key = obj.Key ' the object needs to have a Public Function/PropertyGet Key As String
    If Col_Contains(Col, Key) Then
        Set Col_AddOrGet = Col.Item(Key)
    Else
        Set Col_AddOrGet = obj
        Col.Add obj, Key
    End If
End Function

Public Function Col_TryAddObject(Col As Collection, obj As Object, ByVal Key As String) As Boolean
Try: On Error GoTo Catch
    Col.Add obj, Key
    Col_TryAddObject = True
Catch: On Error GoTo 0
End Function

Public Sub Col_Remove(Col As Collection, obj As Object)
    Dim o As Object
    For Each o In Col
        If o.IsSame(obj) Then 'Obj needs Public Function IsSame(other) As Boolean
            If Col_Contains(Col, obj.Key) Then Col.Remove obj.Key 'Obj needs Public Property Key As String
        End If
    Next
End Sub

Public Function Col_IndexFromObject(Col As Collection, obj As Object) As Long
    Dim i As Long, v, o As Object
    For Each v In Col
        Set o = v
        If o.Key = obj.Key Then
            Col_IndexFromObject = i
            Exit Function
        End If
        i = i + 1
    Next
End Function

Public Sub Col_ChangeKey(Col As Collection, OldIndexKey, NewKey As String)
    'for this function all credits go to the incredible www.vb-tec.de alias Jost Schwider
    'you can find the original version of the function "CollectionChangeKey" here: https://vb-tec.de/collctns.htm
    Dim Value As Variant
    If IsObject(Col(OldIndexKey)) Then
        Set Value = Col.Item(OldIndexKey)
    Else
        Value = Col.Item(OldIndexKey)
    End If
    Col.Add Value, NewKey  'first add
    Col.Remove OldIndexKey 'then remove
End Sub

Public Sub Col_SwapItems(Col As Collection, ByVal i1 As Long, ByVal i2 As Long)
    Dim c As Long: c = Col.Count
    If c = 0 Then Exit Sub
    If i2 < i1 Then: Dim i_tmp As Long: i_tmp = i1: i1 = i2: i2 = i_tmp
    If i1 <= 0 Or c <= i1 Then Exit Sub
    If i2 <= 0 Or c < i2 Then Exit Sub
    If i1 = i2 Then Exit Sub
    Dim Obj1: If IsObject(Col.Item(i1)) Then Set Obj1 = Col.Item(i1) Else Obj1 = Col.Item(i1)
    Dim Obj2: If IsObject(Col.Item(i2)) Then Set Obj2 = Col.Item(i2) Else Obj2 = Col.Item(i2)
    Col.Remove i1: Col.Add Obj2, , i1:     Col.Remove i2
    If i2 < c Then Col.Add Obj1, , i2 Else Col.Add Obj1
End Sub

Public Sub Col_SwapItemsKey(Col As Collection, ByVal i1 As Long, ByVal Key1 As String, _
                                               ByVal i2 As Long, ByVal Key2 As String)
    Dim c As Long: c = Col.Count
    If c = 0 Then Exit Sub
    If i2 < i1 Then: Dim i_tmp As Long: i_tmp = i1: i1 = i2: i2 = i_tmp
    If i1 <= 0 Or c <= i1 Then Exit Sub
    If i2 <= 0 Or c < i2 Then Exit Sub
    If i1 = i2 Then Exit Sub
    Dim Obj1: If IsObject(Col.Item(Key1)) Then Set Obj1 = Col.Item(Key1) Else Obj1 = Col.Item(Key1)
    Dim Obj2: If IsObject(Col.Item(Key2)) Then Set Obj2 = Col.Item(Key2) Else Obj2 = Col.Item(Key2)
    Col.Remove Key2: Col.Add Obj2, Key2, i1
    Col.Remove Key1: Col.Add Obj1, Key1, i1
End Sub

Public Sub Col_MoveUp(Col As Collection, ByVal i As Long)
    Dim c As Long: c = Col.Count
    If i <= 1 Or c < i Then Exit Sub
    Col_SwapItems Col, i, i - 1
End Sub

Public Sub Col_MoveUpKey(Col As Collection, ByVal i As Long)
    Dim c As Long: c = Col.Count
    If i <= 1 Or c < i Then Exit Sub
    Dim i1 As Long: i1 = i
    Dim i2 As Long: i2 = i - 1
    Dim Obj1 As Object: Set Obj1 = Col.Item(i1)
    Dim Obj2 As Object: Set Obj2 = Col.Item(i2)
    Dim Key1 As String: Key1 = Obj1.Key
    Dim Key2 As String: Key2 = Obj2.Key
    Col_SwapItemsKey Col, i1, Key1, i2, Key2
End Sub

Public Sub Col_MoveDown(Col As Collection, ByVal i As Long)
    Dim c As Long: c = Col.Count
    If i < 1 Or c <= i Then Exit Sub
    Col_SwapItems Col, i, i + 1
End Sub

Public Sub Col_MoveDownKey(Col As Collection, ByVal i As Long)
    Dim c As Long: c = Col.Count
    If i < 1 Or c <= i Then Exit Sub
    Dim i1 As Long: i1 = i
    Dim i2 As Long: i2 = i + 1
    Dim Obj1 As Object: Set Obj1 = Col.Item(i1)
    Dim Obj2 As Object: Set Obj2 = Col.Item(i2)
    Dim Key1 As String: Key1 = Obj1.Key
    Dim Key2 As String: Key2 = Obj2.Key
    Col_SwapItemsKey Col, i1, Key1, i2, Key2
End Sub

Public Sub Col_ToListBox(Col As Collection, aLB As ListBox, Optional ByVal addEmptyLineFirst As Boolean = False, Optional ByVal doPtrToItemData As Boolean = False)
    Col_ToListCtrl Col, aLB, addEmptyLineFirst
End Sub

Public Sub Col_ToComboBox(Col As Collection, aCB As ComboBox, Optional ByVal addEmptyLineFirst As Boolean = False, Optional ByVal doPtrToItemData As Boolean = False)
    Col_ToListCtrl Col, aCB, addEmptyLineFirst
End Sub

Public Sub Col_ToListCtrl(Col As Collection, ComboBoxOrListBox, Optional ByVal addEmptyLineFirst As Boolean = False, Optional ByVal doPtrToItemData As Boolean = False)
    If Col Is Nothing Then Exit Sub
    Dim i As Long, c As Long: c = Col.Count: If c = 0 Then Exit Sub
    Dim vt As VbVarType: vt = VarType(Col.Item(1))
    Dim v, obj As Object
    With ComboBoxOrListBox
        If .ListCount Then .Clear
        If addEmptyLineFirst Then .AddItem vbNullString
        Select Case vt
        Case VbVarType.vbByte, VbVarType.vbInteger, VbVarType.vbLong, VbVarType.vbCurrency, VbVarType.vbDate, VbVarType.vbSingle, VbVarType.vbDouble, VbVarType.vbDecimal, VbVarType.vbString
            For i = 1 To c
                .AddItem Col.Item(i)
            Next
        Case VbVarType.vbObject
            For i = 1 To c
                Set obj = Col.Item(i)
                .AddItem obj.ToStr ' the object needs to have a Public Function ToStr As String
                If doPtrToItemData Then .ItemData(i - 1) = obj.Ptr ': Debug.Print Obj.Ptr ' and a Public Function Ptr As LongPtr
                ' ItemData can only be of type Long no String
            Next
        End Select
    End With
End Sub

Public Property Get Col_ObjectFromListCtrl(Col As Collection, ComboBoxOrListBox, i_out As Long) As Object
    Dim li As Long: li = ComboBoxOrListBox.ListIndex
    If i_out < 0 Then i_out = li
    'i_out = IIf(li < 0, i_out, li)
    If i_out < 0 Then Exit Property
    Dim Key As String: Key = ComboBoxOrListBox.ItemData(i_out)
    If Col_Contains(Col, Key) Then Set Col_ObjectFromListCtrl = Col.Item(Key)
End Property

Public Sub Col_Sort(Col As Collection)
    Set m_Col = Col
    Dim c As Long: c = m_Col.Count
    If c = 0 Then: Set m_Col = Nothing: Exit Sub
    Dim vt As VbVarType: vt = VarType(m_Col.Item(1))
    Select Case vt
    Case VbVarType.vbByte, VbVarType.vbInteger, VbVarType.vbLong, VbVarType.vbCurrency, VbVarType.vbDate, VbVarType.vbSingle, VbVarType.vbDouble, VbVarType.vbDecimal
        Col_QuickSortVar 1, c
    Case VbVarType.vbString
        Col_QuickSortStr 1, c
    Case VbVarType.vbObject
        Col_QuickSortObj 1, c
    End Select
    Set m_Col = Nothing
End Sub

Public Function Col_ToStr(Col As Collection) As String
    Dim s As String, v, o As Object
    For Each v In Col
        If IsObject(v) Then
            Set o = v
            s = s & o.ToStr & vbCrLf
        Else
            s = s & CStr(v) & vbCrLf
        End If
    Next
    Col_ToStr = s
End Function
    
' The recursive data-independent QuickSort for primitive data-variables
Private Sub Col_QuickSortVar(ByVal i1 As Long, ByVal i2 As Long)
    Dim T As Long
    If i2 > i1 Then
        T = Col_DivideVar(i1, i2)
        Col_QuickSortVar i1, T - 1
        Col_QuickSortVar T + 1, i2
    End If
End Sub

Private Function Col_DivideVar(ByVal i1 As Long, ByVal i2 As Long) As Long
    Dim i As Long: i = i1 - 1
    Dim j As Long: j = i2
    Dim p As Long: p = j
    Do
        Do
            i = i + 1
        Loop While (Col_CompareVar(i, p) < 0)
        Do
            j = j - 1
        Loop While ((i1 < j) And (Col_CompareVar(p, j) < 0))
        If i < j Then Col_SwapVar i, j
    Loop While (i < j)
    Col_SwapVar i, p
    Col_DivideVar = i
End Function

Private Function Col_CompareVar(ByVal i1 As Long, ByVal i2 As Long) As Variant
    Col_CompareVar = m_Col.Item(i1) - m_Col.Item(i2)
End Function

Private Sub Col_SwapVar(ByVal i1 As Long, ByVal i2 As Long)
    If i1 = i2 Then Exit Sub
    Dim c As Long: c = m_Col.Count
    If i2 < i1 Then: Dim i_tmp As Long: i_tmp = i1: i1 = i2: i2 = i_tmp
    Dim Var1: Var1 = m_Col.Item(i1)
    Dim Var2: Var2 = m_Col.Item(i2)
    m_Col.Remove i1: m_Col.Add Var2, , i1:   m_Col.Remove i2
    If i2 < c Then m_Col.Add Var1, , i2 Else m_Col.Add Var1
End Sub

' The recursive data-independent QuickSort for strings
Private Sub Col_QuickSortStr(ByVal i1 As Long, ByVal i2 As Long)
    Dim T As Long
    If i1 < i2 Then
        T = Col_DivideStr(i1, i2)
        Col_QuickSortStr i1, T - 1
        Col_QuickSortStr T + 1, i2
    End If
End Sub

Private Function Col_DivideStr(ByVal i1 As Long, ByVal i2 As Long) As Long
    Dim i As Long: i = i1 - 1
    Dim j As Long: j = i2
    Dim p As Long: p = j
    Do
        Do
            i = i + 1
        Loop While (Col_CompareStr(i, p) < 0)
        Do
            j = j - 1
        Loop While ((i1 < j) And (Col_CompareStr(p, j) < 0))
        If i < j Then Col_SwapStr i, j
    Loop While (i < j)
    Col_SwapStr i, p
    Col_DivideStr = i
End Function

Private Function Col_CompareStr(ByVal i1 As Long, ByVal i2 As Long)
    Col_CompareStr = StrComp(m_Col.Item(i1), m_Col.Item(i2))
    'Dim Str1 As String: Str1 = m_col.Item(i1)
    'Dim Str2 As String: Str2 = m_col.Item(i2)
    'CompareStr = StrComp(Str1, Str2)
End Function

Private Sub Col_SwapStr(ByVal i1 As Long, ByVal i2 As Long)
    If i1 = i2 Then Exit Sub
    Dim c As Long: c = m_Col.Count
    If i2 < i1 Then: Dim i_tmp As Long: i_tmp = i1: i1 = i2: i2 = i_tmp
    Dim Str1 As String: Str1 = m_Col.Item(i1)
    Dim Str2 As String: Str2 = m_Col.Item(i2)
    m_Col.Remove i1: m_Col.Add Str2, , i1:   m_Col.Remove i2
    If i2 < c Then m_Col.Add Str1, , i2 Else m_Col.Add Str1
End Sub

' The recursive data-independent QuickSort for objects
Private Sub Col_QuickSortObj(ByVal i1 As Long, ByVal i2 As Long)
    Dim T As Long
    If i2 > i1 Then
        T = Col_DivideObj(i1, i2)
        Col_QuickSortObj i1, T - 1
        Col_QuickSortObj T + 1, i2
    End If
End Sub

Private Function Col_DivideObj(ByVal i1 As Long, ByVal i2 As Long) As Long
    Dim i As Long: i = i1 - 1
    Dim j As Long: j = i2
    Dim p As Long: p = j
    Do
        Do
            i = i + 1
        Loop While (Col_CompareObj(i, p) < 0)
        Do
            j = j - 1
        Loop While ((i1 < j) And (Col_CompareObj(p, j) < 0))
        If i < j Then Col_SwapObj i, j
    Loop While (i < j)
    Col_SwapObj i, p
    Col_DivideObj = i
End Function

Private Function Col_CompareObj(ByVal i1 As Long, ByVal i2 As Long) As Long
    Dim Obj1 As Object: Set Obj1 = m_Col.Item(i1)
    Dim Obj2 As Object: Set Obj2 = m_Col.Item(i2)
    Col_CompareObj = Obj1.Compare(Obj2)
End Function

Private Sub Col_SwapObj(ByVal i1 As Long, ByVal i2 As Long)
    If i1 = i2 Then Exit Sub
    Dim c As Long: c = m_Col.Count
    If i2 < i1 Then: Dim i_tmp As Long: i_tmp = i1: i1 = i2: i2 = i_tmp
    Dim Obj1 As Object: Set Obj1 = m_Col.Item(i1)
    Dim Obj2 As Object: Set Obj2 = m_Col.Item(i2)
    m_Col.Remove i1: m_Col.Add Obj2, , i1:   m_Col.Remove i2
    If i2 < c Then m_Col.Add Obj1, , i2 Else m_Col.Add Obj1
End Sub

' ^ ############################## ^ '    Collection Functions    ' ^ ############################## ^ '

' v ' ############################## ' ^ '    Collection&ListBox/ComboBox-Functions    ' v ############################## v '
Public Function ColLB_Add(obj As Object) As Object

End Function


' ^ ' ############################## ' ^ '    Collection&ListBox/ComboBox-Functions    ' ^ ############################## ^ '


' v ############################## v '    UDTPtr Functions   ' v ############################## v '

Public Sub New_UDTPtr(ByRef this As TUDTPtr, _
                      ByVal Feature As SAFeature, _
                      ByVal bytesPerElement As Long, _
                      Optional ByVal CountElements As Long = 1, _
                      Optional ByVal lLBound As Long = 0)
    
    With this
        .psa = VarPtr(.cDims) 'nur als Sub wegen VarPtr(cDims)
        .cDims = 1
        .cbElements = bytesPerElement
        .fFeatures = CInt(Feature)
        .cElements = CountElements
        .lLBound = lLBound
    End With
    
End Sub

Public Sub UDTPtr_Assign(pDst As TUDTPtr, pSrc As TUDTPtr)
'hier wird nicht einfach nur zugewiesen in der Art pDst = pSrc
'sondern hier wird nur pvdata und cElements zugewiesen, wobei
'cElements in Abhängigkeit von cbElement entsprechend angepasst wird
    pDst.pvData = pSrc.pvData
    If pDst.cbElements > 0 Then
        pDst.cElements = pSrc.cElements * pSrc.cbElements \ pDst.cbElements + 1
    End If
End Sub

' Checks content of UDTPtr
Public Function UDTPtr_ToStr(this As TUDTPtr) As String
    
    Dim s As String
    Dim saf As SAFeature
    With this
        s = s & "pSA        : " & CStr(.psa) & vbCrLf
        s = s & "cDims      : " & CStr(.cDims) & vbCrLf
        
        saf = .fFeatures
        If saf And FADF_HAVEVARTYPE Then
            s = s & "VarType    : " & VBVarType_ToStr(.Reserved) & vbCrLf
        ElseIf saf And FADF_DISPATCH Then
            s = s & "VarType    : " & VBVarType_ToStr(VbVarType.vbObject) & vbCrLf
            s = s & "pVTable    : " & .Reserved & vbCrLf
        Else
            s = s & "Reserved   : " & .Reserved & vbCrLf
        End If
        s = s & "fFeatures  : " & FeaturesToString(CLng(.fFeatures)) & vbCrLf
        s = s & "cbElements : " & CStr(.cbElements) & vbCrLf
        s = s & "cLocks     : " & CStr(.cLocks) & vbCrLf
        s = s & "pvData     : " & CStr(.pvData) & vbCrLf
        s = s & "cElements  : " & CStr(.cElements) & vbCrLf
        s = s & "lLBound    : " & CStr(.lLBound) & vbCrLf
    End With
    
    UDTPtr_ToStr = s
    
End Function

Private Function FeaturesToString(ByVal Feature As SAFeature) As String
    
    Dim s As String
    Dim sOr As String: sOr = " Or "
    
    If Feature And FADF_AUTO Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_AUTO"
    If Feature And FADF_STATIC Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_STATIC"
    If Feature And FADF_EMBEDDED Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_EMBEDDED"
    If Feature And FADF_FIXEDSIZE Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_FIXEDSIZE"
    If Feature And FADF_RECORD Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_RECORD"
    If Feature And FADF_HAVEIID Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_HAVEIID"
    If Feature And FADF_HAVEVARTYPE Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_HAVEVARTYPE"
    If Feature And FADF_BSTR Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_BSTR"
    If Feature And FADF_UNKNOWN Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_UNKNOWN"
    If Feature And FADF_DISPATCH Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_DISPATCH"
    If Feature And FADF_VARIANT Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_VARIANT"
    If Feature And FADF_RESERVED Then _
                                        s = s & IIf(Len(s), sOr, vbNullString) & "FADF_RESERVED"
    FeaturesToString = s
    
End Function

' ^ ############################## ^ '    UDTPtr Functions    ' ^ ############################## ^ '


' v ############################## v '  Object-WeakPtr Funcs  ' v ############################## v '

Public Function PtrToObject(ByVal p As LongPtr) As Object
    Dim obj As IUnknown:  RtlMoveMemory obj, p, MPtr.SizeOf_LongPtr
    Set PtrToObject = obj: ZeroObject obj
End Function

'Public Shared Function PtrToStructure(ByVal ptr As System.IntPtr, ByVal structureType As System.Type) As Object
Public Sub PtrToStructure(ByVal pSrc As LongPtr, ByVal pDstStruct As LongPtr, ByVal LenBStruct As Long)
    'hier wird nicht der Pointer übertragen, sondern vielmehr der gesamte Speicherbereich
    'in das Objekt structure hineinkopiert
    RtlMoveMemory ByVal pDstStruct, ByVal pSrc, LenBStruct
End Sub

Public Function PtrToString(ByVal pStr As LongPtr, Optional ByVal sLen As Long) As String
    If (pStr = 0) Then
        MsgBox "Marshal.PtrToString: pStr=Nullpointer"
        Exit Function
    End If
    Dim l As Long: l = lstrlenW(pStr)
    PtrToString = Space$(l)
    lstrcpyW StrPtr(PtrToString), pStr
'#If defUnicode Then
    'ist es dann schon der richtige String?
    'MsgBox PtrToString
'#Else
    'PtrToString = Left$(StrConv(PtrToString, vbUnicode), l)
'#End If
End Function


Public Sub ZeroObject(ByVal obj As Object)
    'RtlZeroMemory ByVal VarPtr(obj), MPtr.SizeOf_LongPtr
    RtlZeroMemory obj, MPtr.SizeOf_LongPtr
End Sub

Public Sub AssignSwap(Obj1 As IUnknown, Obj2 As IUnknown)
    Dim pObj1 As LongPtr: pObj1 = ObjPtr(Obj1)
    Dim pObj2 As LongPtr: pObj2 = ObjPtr(Obj2)
    RtlMoveMemory Obj1, pObj2, MPtr.SizeOf_LongPtr
    RtlMoveMemory Obj2, pObj1, MPtr.SizeOf_LongPtr
End Sub

Public Function VTablePtr(ByVal obj As Object) As LongPtr
    RtlMoveMemory VTablePtr, ByVal ObjPtr(obj), SizeOf_LongPtr
End Function

Public Property Get ObjectAddressOf(ByVal obj As Object, ByVal index As Long) As LongPtr
    Dim pVTable As LongPtr: pVTable = VTablePtr(obj) 'first DeRef
    RtlMoveMemory ObjectAddressOf, ByVal pVTable + (7 + index) * SizeOf_LongPtr, SizeOf_LongPtr
End Property

Public Property Let ObjectAddressOf(ByVal obj As Object, ByVal index As Long, ByVal Value As LongPtr)
    Dim pVTable As LongPtr: pVTable = VTablePtr(obj) 'first DeRef
    RtlMoveMemory ByVal pVTable + (7 + index) * SizeOf_LongPtr, Value, SizeOf_LongPtr
End Property

Public Function IsIUnknown(vObj) As Boolean
Try: On Error GoTo Catch
    IsIUnknown = TypeOf vObj Is IUnknown
    Exit Function
Catch:
End Function

Public Function IsIDispatch(vObj) As Boolean
Try: On Error GoTo Catch
    IsIDispatch = TypeOf vObj Is Object
    Exit Function
Catch:
End Function

' ^ ############################## ^ '  Object-WeakPtr Funcs  ' ^ ############################## ^ '


' v ############################## v '    SafeArrayPtr Functions   ' v ############################## v '

Public Sub New_SafeArrayPtr(this As TSafeArrayPtr)
    ' creates a new SafeArrayPtr-lightweight-object
    ' works only as a Sub (with ByRef this) because of VarPtr(cDims)
    With this
        New_UDTPtr .pSAPtr, SAFeature.FADF_EMBEDDED Or SAFeature.FADF_STATIC Or SAFeature.FADF_RECORD, LenB(.pSAPtr)
        SAPtr(ArrPtr(.psa)) = .pSAPtr.psa
    End With
End Sub

Public Sub SafeArrayPtr_Delete(this As TSafeArrayPtr)
    ' deletes a TSafeArrayPtr-lightweight-object
    ZeroSAPtr ByVal ArrPtr(this.psa)
End Sub

Public Property Let SafeArrayPtr_SAPtr(this As TSafeArrayPtr, ByVal Value As LongPtr)
    ' writes the pointer to a SafeArrayDescriptor-structure into a
    ' TSafeArrayPtr-lightweight-object
    Dim p As LongPtr
    'GetMem4 ByVal Value, p
    RtlMoveMemory p, ByVal Value, SizeOf_LongPtr
    
    this.pSAPtr.pvData = p - 2 * SizeOf_LongPtr
    ' -8 ist Mist
    ' -8 weil zuerst pSA und Reserved und dann kommt erst
    ' der Anfang der SafeArrayDesc-Struktur mit cDims
End Property

Public Function SafeArrayPtr_ToStr(this As TSafeArrayPtr) As String
    SafeArrayPtr_ToStr = MPtr.UDTPtr_ToStr(this.psa(0))
End Function

Private Function VBVarType_ToStr(vt As VbVarType) As String
    Dim s As String
    Select Case vt
    Case VbVarType.vbByte:       s = "Byte"
    Case VbVarType.vbInteger:    s = "Integer"
    Case VbVarType.vbLong:       s = "Long"
    Case VbVarType.vbSingle:     s = "Single"
    Case VbVarType.vbDouble:     s = "Double"
    Case VbVarType.vbDate:       s = "Date"
    Case VbVarType.vbString:     s = "String"
    Case VbVarType.vbCurrency:   s = "Currency"
    Case VbVarType.vbDataObject: s = "DataObject"
    Case VbVarType.vbDecimal:    s = "Decimal"
    Case VbVarType.vbObject:     s = "Object"
    End Select
    VBVarType_ToStr = s
End Function

' ^ ############################## ^ '    SafeArrayPtr Functions    ' ^ ############################## ^ '


' v ############################## v '         Math Functions       ' v ############################## v '
'Public Function Min(V1, V2)
'    If V1 < V2 Then Min = V1 Else Min = V2
'End Function
'
'Public Function Max(V1, V2)
'    If V1 > V2 Then Max = V1 Else Max = V2
'End Function
' ^ ############################## ^ '         Math Functions       ' ^ ############################## ^ '

' v ############################## v '    MByteSwapper Functions   ' v ############################## v '

Public Sub New_ByteSwapper(this As TByteSwapper, Optional ByVal CountBytes As Long = 2)
    ' creates a new TByteSwapper lightweight-object
    With this
        New_UDTPtr .pB, FADF_EMBEDDED Or FADF_STATIC, 1, CountBytes
        'Call PutMem4(ByVal ArrPtr(.b), .pB.pSA)
        SAPtr(ArrPtr(.b)) = .pB.psa
    End With
End Sub

'Public Sub New_ByteSwapperS(this As TByteSwapper, Value As String)
'
'End Sub

Public Sub ByteSwapper_Delete(this As TByteSwapper)
    ' deletes the pointer in the array of the TByteSwapper-structurr
    ZeroSAPtr ByVal ArrPtr(this.b)
End Sub

Public Sub Rotate2L(ByRef intVal As Integer)
    Dim b(0 To 1) As Byte
    Dim tmp As Byte
    Call GetMem2(intVal, b(0))
    tmp = b(0):    b(0) = b(1):    b(1) = tmp:
    Call GetMem2(b(0), intVal)
End Sub

Public Sub Rotate2(this As TByteSwapper)
    ' swaps 2 bytes
    With this
        .tmpByte = .b(0)
        .b(0) = .b(1)
        .b(1) = .tmpByte
    End With
End Sub

Public Function Rotate3Byte(b() As Byte) As Long
    Dim bTmp(0 To 3) As Byte
    bTmp(0) = b(2)
    'b(1) = b(1)
    b(2) = b(0)
    Call GetMem4(bTmp(0), Rotate3Byte)
End Function

Public Sub Rotate4L(ByRef LngVal As Long)
    Dim b(0 To 3) As Byte
    Dim tmp As Byte
    Call GetMem4(LngVal, b(0))
    tmp = b(0):    b(0) = b(3):    b(3) = tmp:
    tmp = b(1):    b(1) = b(2):    b(2) = tmp
    Call GetMem4(b(0), LngVal)
End Sub

Public Sub Rotate4(this As TByteSwapper)
    ' swaps 4 bytes
    With this
        .tmpByte = .b(0)
        .b(0) = .b(3)
        .b(3) = .tmpByte
        
        .tmpByte = .b(1)
        .b(1) = .b(2)
        .b(2) = .tmpByte
    End With
End Sub
Public Sub Rotate8(this As TByteSwapper)
    ' swaps 8 bytes
    With this
        .tmpByte = .b(0)
        .b(0) = .b(7)
        .b(7) = .tmpByte
        
        .tmpByte = .b(1)
        .b(1) = .b(6)
        .b(6) = .tmpByte
        
        .tmpByte = .b(2)
        .b(2) = .b(5)
        .b(5) = .tmpByte
        
        .tmpByte = .b(3)
        .b(3) = .b(4)
        .b(4) = .tmpByte
    End With
End Sub
Public Sub Rotate(this As TByteSwapper)
    ' rotates the bytes about the size of the datatype found in cElements
    With this
        Select Case .pB.cElements
        Case 2
            .tmpByte = .b(0)
            .b(0) = .b(1)
            .b(1) = .tmpByte
        Case 4
            .tmpByte = .b(0)
            .b(0) = .b(3)
            .b(3) = .tmpByte
            
            .tmpByte = .b(1)
            .b(1) = .b(2)
            .b(2) = .tmpByte
        Case 8
            .tmpByte = .b(0)
            .b(0) = .b(7)
            .b(7) = .tmpByte
            
            .tmpByte = .b(1)
            .b(1) = .b(6)
            .b(6) = .tmpByte
            
            .tmpByte = .b(2)
            .b(2) = .b(5)
            .b(5) = .tmpByte
            
            .tmpByte = .b(3)
            .b(3) = .b(4)
            .b(4) = .tmpByte
        End Select
    End With
End Sub

Public Sub RotateArray(this As TByteSwapper, vArr)
    ' rotates the bytes of the elements of an arbitrary array in the Variant vArr.
    ' the Array may be of type Integer, Long, Currency, Single or Double.
    ' if you want to use an Array of UD-Type-elementes instead, use the function RotateUDTArray (see below).
    If Not IsArray(vArr) Then Exit Sub
    Dim psa As TSafeArrayPtr: Call New_SafeArrayPtr(psa)
    'SAPtr(pSA) = VarSAPtr(VArr)
    SafeArrayPtr_SAPtr(psa) = VarSAPtr(vArr) ' = VArrPtr(vArr)
    Dim i  As Long
    Dim p  As Long
    Dim pc As Long
    Dim ub As Long: ub = UBound(vArr)
    Dim lb As Long: lb = LBound(vArr)
    Dim cnt As Long: cnt = ub - lb + 1
    
    'Debug.Print "TByteSwapper.pB(=TUDTPtr)" & vbCrLf & UDTPtr_ToStr(this.pB)
    
    'Debug.Print "SafeArrayPtr.pSAPtr:     " & vbCrLf & UDTPtr_ToStr(pSA.pSAPtr)
    
    If cnt > 0 Then
        With this
            If .pB.pvData = 0 Then
                .pB.pvData = psa.psa(0).pvData 'VarPtr(vArr(0))
            End If
            .pB.cElements = psa.psa(0).cbElements 'LenB(vArr(0))
            Select Case .pB.cbElements
            Case 2
                For i = lb To ub
                    .pB.pvData = .pB.pvData + 2
                    .tmpByte = .b(0)
                    .b(0) = .b(1)
                    .b(1) = .tmpByte
                Next
            Case 4
                For i = lb To ub
                    .pB.pvData = .pB.pvData + 4
                    .tmpByte = .b(0)
                    .b(0) = .b(3)
                    .b(3) = .tmpByte
                    
                    .tmpByte = .b(1)
                    .b(1) = .b(2)
                    .b(2) = .tmpByte
                Next
            Case 8
                For i = lb To ub
                    .pB.pvData = .pB.pvData + 8
                    .tmpByte = .b(0)
                    .b(0) = .b(7)
                    .b(7) = .tmpByte
                    
                    .tmpByte = .b(1)
                    .b(1) = .b(6)
                    .b(6) = .tmpByte
                    
                    .tmpByte = .b(2)
                    .b(2) = .b(5)
                    .b(5) = .tmpByte
                    
                    .tmpByte = .b(3)
                    .b(3) = .b(4)
                    .b(4) = .tmpByte
                Next
            End Select
        End With
    End If
    SafeArrayPtr_Delete psa
End Sub

'Eine entsprechende Funktion in der SwapByteOrderDll könnte in etwa so aussehen
'wie diese Funktion
'allerdings statt pData und Count könnte das Array direkt angegeben werden,
'As Any machts möglich.
'eine entsprechende Deklaration könnte so aussehen:
'Public Declare Sub RotateUDTArr Lib "SwapByteOrder.dll" _
'             Alias "SwapByteOrderUDTArray" ( _
'             ByRef ArrayOfUDType() As Any, ByRef udtDescription() As Integer)

Public Sub RotateUDTArray(this As TByteSwapper, _
                          ByVal pData As Long, _
                          ByVal Count As Long, _
                          ByRef udtDescription() As Integer)
    ' Rotiert die Elemente eines Array vom Typ eines beliebigen UD-Types
    ' this:  der ByteSwapper
    ' pData: der Zeiger auf das erste Element im Array (verwende VarPtr())
    ' Count: die Anzahl der Elemente im Array
    ' udtDescription(): liefert eine Beschreibung des UD-Types.
    '                   Der Wert der Integer-Elemente im Array repräsentiert
    '                   die Größe der einzelnen Variablen-Elemente des UD-Types
    '                   verwende dazu die Funktion LenB.
    '                   Variablen des UD-Types die nicht gedreht werden sollen,
    '                   müssen negativ angegeben werden.
    '                   Achtung: es müssen auch Padbytes berücksichtigt werden
    '
    Dim i As Long, j As Long
    Dim CountUDTElements As Long: CountUDTElements = UBound(udtDescription) + 1
    Dim udtLength As Long, ValLength As Long
    For i = 0 To CountUDTElements - 1
        udtLength = udtLength + Abs(udtDescription(i))
    Next
    With this
        .pB.pvData = pData
        For i = 0 To Count - 1
            For j = 0 To CountUDTElements - 1
                ValLength = udtDescription(j)
                .pB.cElements = Abs(ValLength)
                Select Case ValLength
                Case 2
                    .tmpByte = .b(0)
                    .b(0) = .b(1)
                    .b(1) = .tmpByte
                Case 4
                    .tmpByte = .b(0)
                    .b(0) = .b(3)
                    .b(3) = .tmpByte
                    
                    .tmpByte = .b(1)
                    .b(1) = .b(2)
                    .b(2) = .tmpByte
                Case 8
                    .tmpByte = .b(0)
                    .b(0) = .b(7)
                    .b(7) = .tmpByte
                    
                    .tmpByte = .b(1)
                    .b(1) = .b(6)
                    .b(6) = .tmpByte
                    
                    .tmpByte = .b(2)
                    .b(2) = .b(5)
                    .b(5) = .tmpByte
                    
                    .tmpByte = .b(3)
                    .b(3) = .b(4)
                    .b(4) = .tmpByte
                End Select
                .pB.pvData = .pB.pvData + .pB.cElements 'Abs(ValLength)
            Next
        Next
    End With
End Sub

Public Function SwapBytesInt16(i As Integer) As Integer
    SBO_Rotate2 i: SwapBytesInt16 = i
End Function
Public Function SwapBytesInt32(i As Long) As Long
    SBO_Rotate4 i: SwapBytesInt32 = i
End Function

Public Sub String_Rotate2(s As String)
    Dim bs As TByteSwapper: New_ByteSwapper bs
    bs.pB.pvData = StrPtr(s)
    Dim i As Long
    'With bs
        For i = 0 To Len(s)
            bs.tmpByte = bs.b(0)
            bs.b(0) = bs.b(1)
            bs.b(1) = bs.tmpByte
            bs.pB.pvData = bs.pB.pvData + 2
        Next
    'End With
    ByteSwapper_Delete bs
End Sub

' ^ ############################## ^ '    MByteSwapper Functions    ' ^ ############################## ^ '

' v ############################## v '    CharPointer Functions   ' v ############################## v '

Public Sub New_CharPointer(ByRef this As TCharPointer, ByRef StrVal As String, Optional Base1 As Boolean = False)
    With this
        New_UDTPtr .pudt, FADF_AUTO Or FADF_FIXEDSIZE, 2, Len(StrVal), IIf(Base1, 1, 0)
        With .pudt
            .pvData = StrPtr(StrVal)
        End With
        RtlMoveMemory ByVal ArrPtr(.Chars), ByVal VarPtr(.pudt), SizeOf_LongPtr
    End With
End Sub
'
'Public Sub New_CharPointer(ByRef this As TCharPointer, ByRef StrVal As String, Optional Base1 As Boolean = False)
'    With this
'        New_UDTPtr .pudt, FADF_AUTO Or FADF_FIXEDSIZE, 2, Len(StrVal), IIf(Base1, 1, 0)
'        With .pudt
'            .pvData = StrPtr(StrVal)
'        End With
'        RtlMoveMemory ByVal ArrPtr(.Chars), ByVal VarPtr(.pudt), MPtr.SizeOf_LongPtr
'    End With
'End Sub
Public Sub CharPointer_Delete(ByRef this As TCharPointer)
    RtlZeroMemory ByVal ArrPtr(this.Chars), MPtr.SizeOf_LongPtr
End Sub

'Public Sub DeleteCharPointer(ByRef this As TCharPointer)
'    RtlZeroMemory ByVal ArrPtr(this.Chars), MPtr.SizeOf_LongPtr
'End Sub

Public Sub New_LongPointer(ByRef this As TLongPointer, ByVal pLong As LongPtr)
    With this
        New_UDTPtr .pudt, FADF_AUTO Or FADF_FIXEDSIZE, MPtr.SizeOf_LongPtr
        With .pudt
            .pvData = pLong
        End With
        RtlMoveMemory ByVal ArrPtr(.Values), ByVal VarPtr(.pudt), MPtr.SizeOf_LongPtr
    End With
End Sub

Public Sub LongPointer_Delete(ByRef this As TLongPointer)
    RtlZeroMemory ByVal ArrPtr(this.Values), MPtr.SizeOf_LongPtr
End Sub

' ^ ############################## ^ '    CharPointer Functions   ' ^ ############################## ^ '

' v ############################## v '    Special Functions    ' v ############################## v '
Public Function IsAdmin() As Boolean
    IsAdmin = CBool(IsNTAdmin(ByVal 0&, ByVal 0&))
End Function
'Public Function IsAdmin() As Boolean
'    IsAdmin = CBool(AppRunsAsAdmin)
'End Function

' ^ ############################## ^ '    Special Functions    ' ^ ############################## ^ '


' v ' ############################## ' v '   HILOWORD_HILOBYTE   ' v ' ############################## ' v '
' v ' ############################## ' v '        LOWORD         ' v ' ############################## ' v '

'Public Type TByte4
'    ValHIWORD_HIBYTE As Byte
'    ValHIWORD_LOBYTE As Byte
'    ValLOWORD_HIBYTE As Byte
'    ValLOWORD_LOBYTE As Byte
'End Type
'
'Public Type TByte2
'    ValHIBYTE As Byte
'    ValLOBYTE As Byte
'End Type
'
'Public Type TIntByte2
'    ValHIWORD As TByte2
'    ValLOWORD As TByte2
'End Type
'
'Public Type TInteger2
'    ValHIWORD As Integer
'    ValLOWORD As Integer
'End Type
'
'Public Type TByte
'    Value As Byte
'End Type
'
'Public Type TInteger
'    Value As Integer
'End Type
'
'Public Type TLong
'    Value As Long
'End Type

'HALT STOP SO IST DAS KÄSE
'Wenn ein Word abgefragt wird dann soll auch nur ein Word zurückgegeben werden, => immer ein 32-bit-LOWORD in einem Long
'Wenn ein Byte abgefragt wird dann soll auch nur ein Byte zurückgegeben werden, Byte is unsigned => in einem Byte
Public Property Get LOWORD(this As Long) As Long 'does not return Integer!
    'returns only the low-order word of this
    LOWORD = &HFFFF& And this
End Property
Public Property Let LOWORD(this As Long, ByVal Value As Long) 'should Value be Integer? nope, does not work!
    'replaces the low-order word of this_inout with the low-order word of Value
    this = (&HFFFF0000 And this) Or (&HFFFF& And Value)
End Property

'Public Function HIWORD(ByVal lngValue As Long) As Integer 'Long
'    If (lngValue And &H80000000) = &H80000000 Then
'        HIWORD = ((lngValue And &H7FFF0000) \ &H10000) Or &H8000
'    Else
'        HIWORD = (lngValue And &HFFFF0000) \ &H10000
'    End If
'End Function

Public Property Get HIWORD(this As Long) As Long 'does not return Integer!
    'returns only the  hi-order word of this sitting inside the loword of the return value
'    Dim tt As TLong:    tt.Value = this
'    Dim ti As TInteger2: LSet ti = tt
'    ti.ValLOWORD = ti.ValHIWORD: ti.ValHIWORD = 0
'    LSet tt = ti: HIWORD = tt.Value
    If (this And &H80000000) = &H80000000 Then
        HIWORD = ((this And &H7FFF0000) \ &H10000) Or &H8000&
    Else
        HIWORD = (this And &HFFFF0000) \ &H10000
    End If
End Property
Public Property Let HIWORD(this As Long, ByVal Value As Long)
    'replaces the  hi-order word of this with the low-order word of Value
'    Dim tt As TLong: tt.Value = this
'    Dim tv As TLong: tv.Value = Value
'    Dim tt2 As TInteger2: LSet tt2 = tt
'    Dim tv2 As TInteger2: LSet tv2 = tv
'    tt2.ValHIWORD = tv2.ValLOWORD
'    LSet tt = tt2
'    this = tt.Value
    Value = Value And &HFFFF&
    If (Value And &H8000&) = &H8000& Then
        Value = ((Value And &H7FFF&) * &H10000) Or &H80000000
    Else
        Value = ((Value And &HFFFF&) * &H10000)
    End If
    this = (this And &HFFFF&) Or Value
End Property


Public Property Get LOWORD_LOBYTE(this As Long) As Byte
    'returns only the low-order byte of the low-order word of this
    LOWORD_LOBYTE = &HFF& And this
End Property

Public Property Get LOWORD_HIBYTE(this As Long) As Byte
    'returns only the  hi-order byte of the low-order word of this
    'LOWORD_HIBYTE = (&HFF00& And this) / &HFF&
'    Dim tt As TLong:  tt.Value = this
'    Dim tb As TByte4:  LSet tb = tt
'    LOWORD_HIBYTE = tb.ValLOWORD_HIBYTE
    LOWORD_HIBYTE = (&HFF00& And this) \ &H100&
End Property

Public Property Get HIWORD_LOBYTE(this As Long) As Byte
    'returns only the low-order byte of the  hi-order word of this
    'HIWORD_LOBYTE = &HFF0000 And this
'    Dim tt As TLong:  tt.Value = this
'    Dim tb As TByte4:  LSet tb = tt
'    HIWORD_LOBYTE = tb.ValHIWORD_LOBYTE
    HIWORD_LOBYTE = (&HFF0000 And this) \ &H10000

End Property
Public Property Get HIWORD_HIBYTE(this As Long) As Byte
    'returns only the  hi-order byte of the  hi-order word of this
    'HIWORD_HIBYTE = CByte((&HFF000000 And this) \ &H1000000)
'    Dim tt As TLong:  tt.Value = this
'    Dim tb As TByte4:  LSet tb = tt
'    HIWORD_HIBYTE = tb.ValHIWORD_HIBYTE
    HIWORD_HIBYTE = ((this And &H7F000000) \ &H1000000) Or (IIf(this < 0, &H80, 0))
End Property

Public Property Let LOWORD_LOBYTE(this As Long, ByVal Value As Byte)
    'replaces the low-order word of this with the low-order byte of Value
    'this = HIWORD(this) Or (LOWORD_HIBYTE(this) Or LOWORD_LOBYTE(Value))
'    Dim tt As TLong: tt.Value = this
'    Dim tb As TByte4: LSet tb = tt
'    tb.ValLOWORD_LOBYTE = Value
'    LSet tt = tb: this = tt.Value
    this = (this And &HFFFFFF00) Or Value
End Property


Public Property Let LOWORD_HIBYTE(this As Long, ByVal Value As Byte)
    'replaces the low-order word of this with the low-order word of Value
'    Dim tt As TLong: tt.Value = this
'    Dim tb As TByte4: LSet tb = tt
'    tb.ValLOWORD_HIBYTE = Value
'    LSet tt = tb: this = tt.Value
    this = (this And Not &HFF00&) Or (CLng(Value) * &H100&)
End Property
'
'
'' v ' ############################## ' v '    HIWORD    ' v ' ############################## ' v '
'

Public Property Let HIWORD_LOBYTE(this As Long, ByVal Value As Byte)
    'replaces the low-order word of this with the low-order word of Value
'    Dim tt As TLong: tt.Value = this
'    Dim tb As TByte4: LSet tb = tt
'    tb.ValHIWORD_LOBYTE = Value
'    LSet tt = tb: this = tt.Value
    this = (this And &HFF00FFFF) Or (CLng(Value) * &H10000)
End Property


Public Property Let HIWORD_HIBYTE(this As Long, ByVal Value As Byte)
    'replaces the hi -order byte of the hi -order word of this with Value
    Dim hib As Long
    If (Value And &H80) = &H80 Then
        hib = ((Value And &H7F) * &H1000000) Or &H80000000
    Else
        hib = Value * &H1000000
    End If
    this = (this And &HFFFFFF) Or hib
End Property


