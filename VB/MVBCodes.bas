Attribute VB_Name = "MVBCodes"
Option Explicit
Public Enum EAcsModifier
    am_None    ' ""
    am_Private ' Private
    am_Friend  ' Friend
    am_Public  ' Public
    am_Gobal   ' Global
End Enum
Public Enum EArgModifier
    am_None = &H0        ' ""
    am_ByVal = &H1       ' ByVal
    am_ByRef = &H2       ' ByRef
    am_ParamArray = &H4  ' ParamArray
    am_Optional = &H8    ' Optional
End Enum 'could also be Optional ByVal or even Optional ByRef ' but ByVal ByRef is of course illegal
'

Public Function EArgModifier_ToStr(e As EArgModifier) As String
    Dim s As String
    Select Case e
    Case EArgModifier.am_None:       s = "" 'without means usually default which is usually the same as "ByRef"
    Case EArgModifier.am_ByRef:      s = "ByRef"
    Case EArgModifier.am_ByVal:      s = "ByVal"
    Case EArgModifier.am_ParamArray: s = "ParamArray"
    Case EArgModifier.am_Optional:   s = "Optional"    ' "Optional" alone is the same as "Optional ByRef"
    Case EArgModifier.am_Optional And EArgModifier.am_ByVal:   s = "Optional ByVal"
    Case EArgModifier.am_Optional And EArgModifier.am_ByRef:   s = "Optional ByRef"
    End Select
    EArgModifier_ToStr = s
End Function

Public Function EAcsModifier_ToStr(ByVal e As EAcsModifier) As String
    Dim s As String
    Select Case e
    Case EAcsModifier.am_None:    s = ""
    Case EAcsModifier.am_Private: s = "Private"
    Case EAcsModifier.am_Friend:  s = "Friend"
    Case EAcsModifier.am_Public:  s = "Public"
    Case EAcsModifier.am_Gobal:   s = "Gobal"
    End Select
    EAcsModifier_ToStr = s
End Function

Public Sub EAcsModifier_ToCBLB(aCBLB) 'As ComboBox | ListBox
    With aCBLB
        .Clear
        .AddItem EAcsModifier_ToStr(EAcsModifier.am_None)
        .AddItem EAcsModifier_ToStr(EAcsModifier.am_Private)
        .AddItem EAcsModifier_ToStr(EAcsModifier.am_Friend)
        .AddItem EAcsModifier_ToStr(EAcsModifier.am_Public)
        .AddItem EAcsModifier_ToStr(EAcsModifier.am_Gobal)
    End With
End Sub

Public Function VBVarType_ToStr(ByVal vt As VbVarType) As String
    Dim s As String
    Select Case vt
    Case VbVarType.vbEmpty:           s = "Empty"           '   0
    Case VbVarType.vbNull:            s = "Null"            '   1
    Case VbVarType.vbInteger:         s = "Integer"         '   2 'Int16
    Case VbVarType.vbLong:            s = "Long"            '   3 'Int32
    Case VbVarType.vbSingle:          s = "Single"          '   4 'Flt32
    Case VbVarType.vbDouble:          s = "Double"          '   5 'Flt64
    Case VbVarType.vbCurrency:        s = "Currency"        '   6 'Int64
    Case VbVarType.vbDate:            s = "Date"            '   7 '
    Case VbVarType.vbString:          s = "String"          '   8 'ref
    Case VbVarType.vbObject:          s = "Object"          '   9 'ref
    Case VbVarType.vbError:           s = "Error"           '  10 '
    Case VbVarType.vbBoolean:         s = "Boolean"         '  11 '&H0000 | &HFFFF
    Case VbVarType.vbVariant:         s = "Variant"         '  12
    Case VbVarType.vbDataObject:      s = "DataObject"      '  13
    Case VbVarType.vbDecimal:         s = "Decimal"         '  14 'Int96
    Case VbVarType.vbByte:            s = "Byte"            '  17 'UInt8  (&H11)
    'Case VbVarType.vbLongLong:        s = "LongLong"        '  20 'Int64  (&H14)
    Case VbVarType.vbUserDefinedType: s = "UserDefinedType" '  36  (&H24)
    Case VbVarType.vbArray:           s = "Array"           '8192  (&H2000)
    End Select
    'VB's intrinsic primite datatypes are
    'bool   : Boolean
    'num int: Byte     | Integer  | Long     | LongLong
    'num flt: Single   | Double   | Date     | Currency | Decimal
    'refer  : String   | Object
    VBVarType_ToStr = s
End Function

Public Function VBIntrinsicPrimitiveDatatypes_ToLBCB(CBLB) 'As ComboBox | ListBox
    With CBLB
        '.Clear 'nope
        .AddItem VBVarType_ToStr(VbVarType.vbBoolean)
        .AddItem VBVarType_ToStr(VbVarType.vbByte)
        .AddItem VBVarType_ToStr(VbVarType.vbInteger)
        .AddItem VBVarType_ToStr(VbVarType.vbLong)
        '.AddItem VBVarType_ToStr(VbVarType.vbLongLong)
        .AddItem VBVarType_ToStr(VbVarType.vbSingle)
        .AddItem VBVarType_ToStr(VbVarType.vbDouble)
        .AddItem VBVarType_ToStr(VbVarType.vbDate)
        .AddItem VBVarType_ToStr(VbVarType.vbCurrency)
        .AddItem VBVarType_ToStr(VbVarType.vbDecimal)
        .AddItem VBVarType_ToStr(VbVarType.vbString)
        .AddItem VBVarType_ToStr(VbVarType.vbObject)
        .AddItem VBVarType_ToStr(VbVarType.vbVariant)
    End With
End Function
Public Function VbCallType_ToStr(e As VbCallType, Optional HasRetType As Boolean = False) As String
    Dim s As String
    Select Case e
    Case VbCallType.VbGet:     s = "Property Get"
    Case VbCallType.VbLet:     s = "Property Let"
    Case VbCallType.VbSet:     s = "Property Set"
    Case VbCallType.VbMethod:  s = IIf(HasRetType, "Function", "Sub")
    End Select
    VbCallType_ToStr = s
End Function

