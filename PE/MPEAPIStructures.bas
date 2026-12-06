Attribute VB_Name = "MPEAPIStructures"
Option Explicit
'om 2007_03_24: da jetzt direkt in die Klassen über ein Bytearray geschrieben wird,
'werden die UD-Types eigentlich nicht mehr benötigt, deshalb hier nur noch die Enums
'##############################' PEHeader  '##############################'
'Public Type IMAGE_DOS_HEADER
'  MagicM             As Byte     '1 '
'  MagicZ             As Byte     '1 '2
'  BytesInLastPage    As Integer  '2 '4
'  Pages              As Integer  '2 '6
'  Relocations        As Integer  '2 '8
'  ParagraphsInHeader As Integer  '2 '10
'  MinAlloc           As Integer  '2 '12
'  MaxAlloc           As Integer  '2 '14
'  InitialSS          As Integer  '2 '16
'  InitialSP          As Integer  '2 '18
'  CheckSum           As Integer  '2 '20
'  InitialIP          As Integer  '2 '22
'  InitialCS          As Integer  '2 '24
'  RelocationTableFileAddress As Integer '2 '26
'  OverlayNumber      As Integer  '2 '28
'  Reserved11         As Long     '4 '32
'  Reserved12         As Long     '4 '36
'  OEMIdentifier      As Integer  '2 '38
'  OEMInformation     As Integer  '2 '40
'  Reserved21         As Long     '4 '44
'  Reserved22         As Long     '4 '48
'  Reserved23         As Long     '4 '52
'  Reserved24         As Long     '4 '56
'  Reserved25         As Long     '4 '60
'  NewHeaderOffset    As Long     '4 '64 '= &H40
'End Type
'Public Type PDOSStubHeader
'  pudt As TUDTPtr
'  p()  As IMAGE_DOS_HEADER 'wird in Init ein Array mit nur einem Element
'End Type

'Public Type IMAGE_FILE_HEADER 'COFFHeader
'  Machine              As Integer    '2       '1 'ImageFileMachine
'  NumberOfSections     As Integer    '2 '4    '
'  DateTimeStamp        As Long       '4 '8    '2
'  PointerToSymbolTable As Long       '4 '12   '3
'  NumberOfSymbols      As Long       '4 '16   '4
'  SizeOfOptionalHeader As Integer    '2 '18   '5
'  Characteristics      As Integer    '2 '20   '  'FileCharacteristics
'End Type
'Public Type PFileHeader
'  pudt As TUDTPtr
'  p()  As IMAGE_FILE_HEADER 'wird in Init ein Array mit nur einem Element
'End Type
Public Enum ImageFileMachine
    ImageFileMachine_Unknown = &H0
    ImageFileMachine_I386 = &H14C         '332 'for Intel 80386 processor or better
    ImageFileMachine_I486 = &H14D         'for Intel 80486 processor or better
    ImageFileMachine_I586 = &H14E         'for Intel Pentium processor or better
    ImageFileMachine_MIPSR3000BE = &H160  'for R3000  (MIPS) processor, big endian
    ImageFileMachine_MIPSR3000LE = &H162  'for R3000  (MIPS) processor, little endian
    ImageFileMachine_MIPSR4000LE = &H166  'for R4000  (MIPS) processor, little endian
    ImageFileMachine_MIPSR10000LE = &H168 'for R10000 (MIPS) processor, little endian
    ImageFileMachine_DECAlpha = &H184     'for DEC Alpha AXP processor
    ImageFileMachine_HitachiSH3 = &H1A2&         'Hitachi SH3
    ImageFileMachine_HitachiSH4 = &H1A6&         'Hitachi SH4
    ImageFileMachine_Thumb = &H1C2&
    ImageFileMachine_ARM = &H1C0&
    ImageFileMachine_IBMPowerPC = &H1F0   'for IBM Power PC, little endian
    ImageFileMachine_IA64 = &H200         '512   'Intel IA64 Architecture
    ImageFileMachine_MIPS16 = &H266&
    ImageFileMachine_MotorolaM68K = &H268&   'Motorola 68000 series.
    ImageFileMachine_DECAlpha64 = &H284&     'Alpha AXP™ 64-bit.
    ImageFileMachine_MIPSFPU = &H366&                         'MIPS with FPU
    ImageFileMachine_MIPSFPU16 = &H466&                       'MIPS16 with FPU
    ImageFileMachine_AMD64 = &H8664       '34404 'AMD Athlon64
End Enum

Public Enum FileCharacteristics
    FC_RELOCS_STRIPPED = &H1       'Bit0 'Image only, Windows CE, Windows NT and above. Indicates that
                                         'the file does not contain base relocations and must therefore
                                         'be loaded at its preferred base address. If the base address
                                         'is not available, the loader reports an error.
                                         'Operating systems running on top of MS-DOS (Win32s™) are generally
                                         'not able to use the preferred base address and so cannot run these
                                         'images. However, beginning with version 4.0, Windows will use an
                                         'application's preferred base address. The default behavior of the
                                         'linker is to strip base relocations from EXEs.
    FC_EXECUTABLE_IMAGE = &H2      'Bit1
    FC_LINE_NUMS_STRIPPED = &H4    'Bit2 'COFF line numbers have been removed.
    FC_LOCAL_SYMS_STRIPPED = &H8   'Bit3 'COFF symbol table entries for local symbols have been removed.
    FC_AGGRESIVE_WS_TRIM = &H10    'Bit4 'Aggressively trim working set.
    FC_LARGE_ADDRESS_AWARE = &H20& 'Bit5 'App can handle > 2gb addresses.
    FC_16BIT_MACHINE = &H40&       'Bit6 'Use of this flag is reserved for future use.
    FC_BYTES_REVERSED_LO = &H80    'Bit7 'Little endian: LSB precedes MSB in memory.
    FC_32BIT_MACHINE = &H100       'Bit8 'Machine based on 32-bit-word architecture.
    FC_DEBUG_STRIPPED = &H200      'Bit9 'Debugging information removed from image file.
    FC_REMOVABLE_RUN_FROM_SWAP = &H400 'Bit10 'If image is on removable media, copy and run from swap file.
    FC_NET_RUN_FROM_SWAP = &H800   'Bit11
    FC_SYSTEM = &H1000             'Bit12 'The image file is a system file, not a user program.
    FC_DLL = &H2000                'Bit13 'The image file is a dynamic-link library (DLL). Such files are
                                          'considered executable files for almost all purposes, although they
                                          'cannot be directly run.
    FC_UP_SYSTEM_ONLY = &H4000     'Bit14 'File should be run only on a UP machine.
    FC_BYTES_REVERSED_HI = &H8000& 'bit15 'Big endian: MSB precedes LSB in memory.
End Enum
'    Bit 0 (IMAGE_FILE_RELOCS_STRIPPED) is set if there is no relocation
'    information in the file. This refers to relocation information per
'    section in the sections themselves; it is not used for executables,
'    which have relocation information in the 'base relocation' directory
'    described below.
'
'    Bit 1 (IMAGE_FILE_EXECUTABLE_IMAGE) is set if the file is
'    executable, i.e. it is not an object file or a library. This flag
'    may also be set if the linker attempted to create an executable but
'    failed for some reason, and keeps the image in order to do e.g.
'    incremental linking the next time.
'
'    Bit 2 (IMAGE_FILE_LINE_NUMS_STRIPPED) is set if the line number
'    information is stripped; this is not used for executable files.
'
'    Bit 3 (IMAGE_FILE_LOCAL_SYMS_STRIPPED) is set if there is no
'    information about local symbols in the file (this is not used
'    for executable files).
'
'    Bit 4 (IMAGE_FILE_AGGRESIVE_WS_TRIM) is set if the operating system
'    is supposed to trim the working set of the running process (the
'    amount of RAM the process uses) aggressivly by paging it out. This
'    should be set if it is a demon-like application that waits most of
'    the time and only wakes up once a day, or the like.
'
'    Bits 7 (IMAGE_FILE_BYTES_REVERSED_LO) and 15
'    (IMAGE_FILE_BYTES_REVERSED_HI) are set if the endianess of the file is
'    not what the machine would expect, so it must swap bytes before
'    reading. This is unreliable for executable files (the OS expects
'    executables to be correctly byte-ordered).
'
'    Bit 8 (IMAGE_FILE_32BIT_MACHINE) is set if the machine is expected
'    to be a 32 bit machine. This is always set for current
'    implementations; NT5 may work differently.
'
'    Bit 9 (IMAGE_FILE_DEBUG_STRIPPED) is set if there is no debugging
'    information in the file. This is unused for executable files.
'    According to other information ([6]), this bit is called "fixed" and
'    is set if the image can only run if it is loaded at the preferred
'    load address (i.e. it is not relocatable).
'
'    Bit 10 (IMAGE_FILE_REMOVABLE_RUN_FROM_SWAP) is set if the application
'    may not run from a removable medium such as a floppy or a CD-ROM. In
'    this case, the operating system is advised to copy the file to the
'    swapfile and execute it from there.
'
'    Bit 11 (IMAGE_FILE_NET_RUN_FROM_SWAP) is set if the application may
'    not run from the network. In this case, the operating system is
'    advised to copy the file to the swapfile and execute it from there.
'
'    Bit 12 (IMAGE_FILE_SYSTEM) is set if the file is a system file such
'    as a driver. This is unused for executable files; it is also not
'    used in all the NT drivers I inspected.
'
'    Bit 13 (IMAGE_FILE_DLL) is set if the file is a DLL.
'
'    Bit 14 (IMAGE_FILE_UP_SYSTEM_ONLY) is set if the file is not
'    designed to run on multiprocessor systems (that is, it will crash
'    there because it relies in some way on exactly one processor).
'

'Public Type IMAGE_OPTIONAL_HEADER
'  Magic                       As Integer  '2      '6
'  MajorLinkerVersion          As Byte     '1 '3   '
'  MinorLinkerVersion          As Byte     '1 '4   '
'  SizeOfCode                  As Long     '4 '8   '7
'  SizeOfInitializedData       As Long     '4 '12  '8
'  SizeOfUninitializedData     As Long     '4 '16  '9
'  AddressOfEntryPoint         As Long     '4 '20  '10
'  BaseOfCode                  As Long     '4 '24  '11
'  BaseOfData                  As Long     '4 '28  '12
'  ImageBase                   As Long     '4 '32  '13
'  SectionAlignment            As Long     '4 '36  '14
'  FileAlignment               As Long     '4 '40  '15
'  MajorOperatingSystemVersion As Integer  '2 '42  '16
'  MinorOperatingSystemVersion As Integer  '2 '44  '
'  MajorImageVersion           As Integer  '2 '46  '17
'  MinorImageVersion           As Integer  '2 '48  '
'  MajorSubsystemVersion       As Integer  '2 '50  '18
'  MinorSubsystemVersion       As Integer  '2 '52  '
'  Reserved1                   As Long     '4 '56  '19
'  SizeOfImage                 As Long     '4 '60  '20
'  SizeOfHeaders               As Long     '4 '64  '21
'  CheckSum                    As Long     '4 '68  '22
'  Subsystem                   As Integer  '2 '70  '23 'IMAGE_SUBSYSTEM
'  DllCharacteristics          As Integer  '2 '72  '   'IMAGE_DLLCHARACTERISTICS
'  SizeOfStackReserve          As Long     '4 '76  '24
'  SizeOfStackCommit           As Long     '4 '80  '25
'  SizeOfHeapReserve           As Long     '4 '84  '26
'  SizeOfHeapCommit            As Long     '4 '88  '27
'  LoaderFlags                 As Long     '4 '92  '28
'  NumberOfRvaAndSizes         As Long     '4 '96  '29
'  'ausgelagert in Klasse PEDataDirectory, bzw siehe weiter unten
'  'DataDirectory(0 To IMAGE_NUMBEROF_DIRECTORY_ENTRIES - 1) As IMAGE_DATA_DIRECTORY '16 * 8 = 128
'End Type
'Public Type POptionalHeader
'  pudt As TUDTPtr
'  p()  As IMAGE_OPTIONAL_HEADER 'wird in Init ein Array mit nur einem Element
'End Type
Public Enum IMAGE_SUBSYSTEM
    IS_UNKNOWN = 0                  'Unknown subsystem.
    IS_NATIVE = 1                   'Used for device drivers and native Windows NT processes.
    IS_WINDOWS_GUI = 2              'Image runs in the Windows™ graphical user interface (GUI) subsystem.
    IS_WINDOWS_CUI = 3              'Image runs in the Windows character subsystem.
    IS_POSIX_CUI = 7                'Image runs in the Posix character subsystem.
    IS_WINDOWS_CE_GUI = 9           'Image runs in on Windows CE.
    IS_EFI_APPLICATION = 10         'Image is an EFI application.
    IS_EFI_BOOT_SERVICE_DRIVER = 11 'Image is an EFI driver that provides boot services.
    IS_EFI_RUNTIME_DRIVER = 12      'Image is an EFI driver that provides runtime services.
End Enum
Public Enum IMAGE_DLLCHARACTERISTICS
    'IMAGE_DLLCHARACTERISTICS_RESERVED1 = &H1&                  'Reserved
    'IMAGE_DLLCHARACTERISTICS_RESERVED2 = &H2&                  'Reserved
    'IMAGE_DLLCHARACTERISTICS_RESERVED3 = &H4&                  'Reserved
    'IMAGE_DLLCHARACTERISTICS_RESERVED4 = &H8&                  'Reserved
    DLL_NO_BIND = &H800&                   'Do not bind image
    DLL_WDM_DRIVER = &H2000&               'Driver is a WDM Driver
    DLL_TERMINAL_SERVER_AWARE = &H8000&    'Image is Terminal Server aware
End Enum

'      96 + 128 = 144 Bytes
'om: wird nicht mehr gebraucht ist jetzt klasse PENTHeader
'Public Type IMAGE_NT_HEADERS                  'enthält alles andere
'  Signature      As Long                    '4   '          '0
'  FileHeader     As IMAGE_FILE_HEADER       '20  '24        '4
'  OptionalHeader As IMAGE_OPTIONAL_HEADER   '144 '168 byte  '28
'End Type
Public Type IMAGE_THUNK_DATA
    Uni_FncOrdAdOFwS As Long   'ein Union
End Type
'##############################'  Exports  '##############################'
'Public Type IMAGE_EXPORT_DIRECTORY
'  Characteristics       As Long
'  DateTimeStamp         As Long
'  MajorVersion          As Integer
'  MinorVersion          As Integer
'  ExportedDllNameRVA    As Long
'  BaseEAT               As Long
'  NumberOfFunctions     As Long
'  NumberOfNames         As Long
'  AddressOfFunctions    As Long
'  AddressOfNames        As Long
'  AddressOfNameOrdinals As Long
'End Type
'Public Type PExportDirectory
'  pudt As TUDTPtr
'  p()  As IMAGE_EXPORT_DIRECTORY 'wird in Init ein Array mit nur einem Element
'End Type
'##############################'  Imports  '##############################'
'Public Type IMAGE_IMPORT_DESCRIPTOR
'  OriginalFirstThunk As Long '    ImportLookupTableRVA  As Long
'  DateTimeStamp      As Long
'  ForwarderChain     As Long
'  ImportedDllNameRVA As Long
'  FirstThunk         As Long '    ImportAddressTableRVA As Long
'End Type
'Public Type PImportDescriptor
'  pudt As TUDTPtr
'  p()  As IMAGE_IMPORT_DESCRIPTOR 'wird in Init ein Array mit nur einem Element
'End Type

Public Enum PortableExecutableKinds
    NotAPortableExecutableImage = 0
    ILOnly = 1
    Required32Bit = 2
    PE32Plus = 4
    Unmanaged32Bit = 8
End Enum
'##############################' PEDataDirectory  '##############################'
Public Const IMAGE_NUMBEROF_DIRECTORY_ENTRIES   As Long = 16&
'The directory of exported symbols; mostly used for DLLs.
Public Const IMAGE_DIRECTORY_ENTRY_EXPORT       As Long = 0
'The directory of imported symbols; see below.
Public Const IMAGE_DIRECTORY_ENTRY_IMPORT       As Long = 1&
'Directory of resources. Described below.
Public Const IMAGE_DIRECTORY_ENTRY_RESOURCE     As Long = 2&
'Exception directory - structure and purpose unknown.
Public Const IMAGE_DIRECTORY_ENTRY_EXCEPTION    As Long = 3&
'Security directory - structure and purpose unknown.
Public Const IMAGE_DIRECTORY_ENTRY_SECURITY     As Long = 4&
'Base relocation table - see below.
Public Const IMAGE_DIRECTORY_ENTRY_BASERELOC    As Long = 5&
'Debug directory - contents is compiler dependent. Moreover, many
'compilers stuff the debug information into the code section and
'don 't create a separate section for it.
Public Const IMAGE_DIRECTORY_ENTRY_DEBUG        As Long = 6&
'Description string - some arbitrary copyright note or the like.
Public Const IMAGE_DIRECTORY_ENTRY_COPYRIGHT    As Long = 7&
'Machine Value (MIPS GP) - structure and purpose unknown.
Public Const IMAGE_DIRECTORY_ENTRY_GLOBALPTR    As Long = 8&
'Thread local storage directory - structure unknown; contains
'variables that are declared "__declspec(thread)", i.e.
'per-thread global variables.
Public Const IMAGE_DIRECTORY_ENTRY_TLS          As Long = 9&
'Load configuration directory - structure and purpose unknown.
Public Const IMAGE_DIRECTORY_ENTRY_LOAD_CONFIG  As Long = 10&
'Bound import directory - see description of import directory.
Public Const IMAGE_DIRECTORY_ENTRY_BOUND_IMPORT As Long = 11&
'Import Address Table - see description of import directory.
Public Const IMAGE_DIRECTORY_ENTRY_IAT          As Long = 12&
Public Const IMAGE_DIRECTORY_ENTRY_DelayImportDescriptor As Long = 13&
Public Const IMAGE_DIRECTORY_ENTRY_COMPlusRuntime        As Long = 14&
Public Const IMAGE_DIRECTORY_ENTRY_Reserved              As Long = 15&

Public Type IMAGE_DATA_DIRECTORY
    VirtualAddress              As Long     '4
    size                        As Long     '4 '8
End Type

'Sections:
Public Enum SectionCharacteristics
    'The characteristics of the image. The following values are defined. Flag Meaning
    ''&H00000000 Reserved.
    ''&H00000001 Reserved.
    ''&H00000002 Reserved.
    ''&H00000004 Reserved.
    IMAGE_SCN_TYPE_REG = &H0&             'Reserved for future use.
    IMAGE_SCN_TYPE_DSECT = &H1&           'Reserved for future use.
    IMAGE_SCN_TYPE_NOLOAD = &H2&          'Reserved for future use.
    IMAGE_SCN_TYPE_GROUP = &H4&           'Reserved for future use.
    IMAGE_SCN_TYPE_NO_PAD = &H8           'The section should not be padded to the next boundary. This flag is
                                          'obsolete and is replaced by IMAGE_SCN_ALIGN_1BYTES.
    ''&H00000010 Reserved.
    IMAGE_SCN_TYPE_COPY = &H10&           'Reserved for future use.
    IMAGE_SCN_CNT_CODE = &H20             'The section contains executable code.
    IMAGE_SCN_CNT_INITIALIZED_DATA = &H40 'The section contains initialized data.
    IMAGE_SCN_CNT_UNINITIALIZED_DATA = &H80 'The section contains uninitialized data.
    IMAGE_SCN_LNK_OTHER = &H100           'Reserved.
    IMAGE_SCN_LNK_INFO = &H200            'The section contains comments or other information. This is valid
                                          'only for object files.
    '&H00000400 'Reserved.
    IMAGE_SCN_LNK_REMOVE = &H800          'The section will not become part of the image. This is valid only
                                          'for object files.
    IMAGE_SCN_LNK_COMDAT = &H1000         'The section contains COMDAT data. This is valid only for object files.
    '&H00002000 Reserved.
    IMAGE_SCN_NO_DEFER_SPEC_EXC = &H4000  'Reset speculative exceptions handling bits in the TLB entries for
                                          'this section.
    IMAGE_SCN_GPREL = &H8000              'The section contains data referenced through the global pointer.
    '&H00010000 'Reserved.
    IMAGE_SCN_MEM_PURGEABLE = &H20000     'Reserved.
    IMAGE_SCN_MEM_LOCKED = &H40000        'Reserved.
    IMAGE_SCN_MEM_PRELOAD = &H80000       'Reserved.
    IMAGE_SCN_ALIGN_1BYTES = &H100000     'Align data on a 1-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_2BYTES = &H200000     'Align data on a 2-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_4BYTES = &H300000     'Align data on a 4-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_8BYTES = &H400000     'Align data on a 8-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_16BYTES = &H500000    'Align data on a 16-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_32BYTES = &H600000    'Align data on a 32-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_64BYTES = &H700000    'Align data on a 64-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_128BYTES = &H800000   'Align data on a 128-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_256BYTES = &H900000   'Align data on a 256-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_512BYTES = &HA00000   'Align data on a 512-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_1024BYTES = &HB00000  'Align data on a 1024-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_2048BYTES = &HC00000  'Align data on a 2048-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_4096BYTES = &HD00000  'Align data on a 4096-byte boundary. This is valid only for object files.
    IMAGE_SCN_ALIGN_8192BYTES = &HE00000  'Align data on a 8192-byte boundary. This is valid only for object files.
    IMAGE_SCN_LNK_NRELOC_OVFL = &H1000000 'The section contains extended relocations. The count of relocations for
                                          'the section exceeds the 16 bits that is reserved for it in the section
                                          'header. If the NumberOfRelocations field in the section header is 0xffff,
                                          'the actual relocation count is stored in the VirtualAddress field of the
                                          'first relocation. It is an error if IMAGE_SCN_LNK_NRELOC_OVFL is set and
                                          'there are fewer than 0xffff relocations in the section.
    IMAGE_SCN_MEM_DISCARDABLE = &H2000000 'The section can be discarded as needed.
    IMAGE_SCN_MEM_NOT_CACHED = &H4000000  'The section cannot be cached.
    IMAGE_SCN_MEM_NOT_PAGED = &H8000000   'The section cannot be paged.
    IMAGE_SCN_MEM_SHARED = &H10000000     'The section can be shared in memory.
    IMAGE_SCN_MEM_EXECUTE = &H20000000    'The section can be executed as code.
    IMAGE_SCN_MEM_READ = &H40000000       'The section can be read.
    IMAGE_SCN_MEM_WRITE = &H80000000      'The section can be written to.
End Enum
'Private Const IMAGE_SIZEOF_SHORT_NAME    As Long = 8& '(8 byte)
'Private Type IMAGE_SECTION_HEADER
'  SectionNameChr0            As Byte    '1 '   '1
'  SectionNameChr1            As Byte    '1 '2  '
'  SectionNameChr2            As Byte    '1 '3  '
'  SectionNameChr3            As Byte    '1 '4  '
'  SectionNameChr4            As Byte    '1 '5  '2
'  SectionNameChr5            As Byte    '1 '6  '
'  SectionNameChr6            As Byte    '1 '7  '
'  SectionNameChr7            As Byte    '1 '8  '
'  'union {DWORD PhysicalAddress; DWORD VirtualSize;} Misc;
'  PhysicalAddressVirtualSize As Long    '4 '12 '3
'  VirtualAddress             As Long    '4 '16 '4
'  SizeOfRawData              As Long    '4 '20 '5
'  PointerToRawData           As Long    '4 '24 '6
'  PointerToRelocations       As Long    '4 '28 '7
'  PointerToLinenumbers       As Long    '4 '32 '8
'  NumberOfRelocations        As Integer '2 '34 '9
'  NumberOfLinenumbers        As Integer '2 '36 '
'  Characteristics            As Long    '4 '40 '10
'End Type
'Public Type PSectionHeader
'  pudt As TUDTPtr
'  p() As IMAGE_SECTION_HEADER
'End Type
'die Länge in Bytes der Header UDTypes:
Public Const C_LenBDOSStubHeader    As Long = 64
Public Const C_LenBFileHeader       As Long = 20
Public Const C_LenBOptionalHeader   As Long = 96
Public Const C_LenBSectionHeader    As Long = 40
Public Const C_LenBExportDirectory  As Long = 40
Public Const C_LenBImportDescriptor As Long = 20

Public Enum CTypeClasses
    PEDocument
    PEDosStubHeader
    PENTHeaders
    PEFileHeader
    PEOptionalHeader
    PEDataDirectory
    PEDirectoryEntry
    PESectionHeader
    PEExportDirectory
    PEExportDirectoryList
End Enum

Public Function CType(aBF As BinaryFormatter, aClass As CTypeClasses) As Object

    Select Case aClass
    Case PEDocument:            Set CType = New PEDocument
    Case PEDosStubHeader:       Set CType = New PEDosStubHeader
    Case PEExportDirectory:     Set CType = New PEExportDirectory
    Case PEExportDirectoryList: Set CType = New PEExportDirectoryList
    Case PEFileHeader:          Set CType = New PEFileHeader
    Case PENTHeaders:           Set CType = New PENTHeaders
    Case PEOptionalHeader:      Set CType = New PEOptionalHeader
    Case PESectionHeader:       Set CType = New PESectionHeader
    Case PEDataDirectory:       Set CType = New PEDataDirectory
    Case PEDirectoryEntry:      Set CType = New PEDirectoryEntry
    End Select
    Dim o As ISerializable
    Set o = CType
    o.Deserialize aBF.Reader
    
    'CDeserialize aBF, CType
    'abf.Deserialize
End Function
'Public Sub InitPDOSStubHeader(aUDT As PDOSStubHeader)
'  With aUDT.pudt: .pSA = VarPtr(.cDims): .cDims = 1: .fFeatures = FADF_RECORD
'    .cbElements = C_LenBDOSStubHeader: .cElements = 1: .lLbound = 0
'  End With
'  Call RtlMoveMemory(ByVal ArrPtr(aUDT.p), ByVal VarPtr(aUDT), 4)
'End Sub
'Public Sub DeletePDOSStubHeader(aUDT As PDOSStubHeader)
'  Call RtlZeroMemory(ByVal ArrPtr(aUDT.p), 4)
'End Sub

'Public Sub InitPFileHeader(aUDT As PFileHeader)
'  With aUDT.pudt: .pSA = VarPtr(.cDims): .cDims = 1: .fFeatures = FADF_RECORD
'    .cbElements = C_LenBFileHeader: .cElements = 1: .lLbound = 0
'  End With
'  Call RtlMoveMemory(ByVal ArrPtr(aUDT.p), ByVal VarPtr(aUDT), 4)
'End Sub
'Public Sub DeletePFileHeader(aUDT As PFileHeader)
'  Call RtlZeroMemory(ByVal ArrPtr(aUDT.p), 4)
'End Sub

'Public Sub InitPOptionalHeader(aUDT As POptionalHeader)
'  With aUDT.pudt: .pSA = VarPtr(.cDims): .cDims = 1: .fFeatures = FADF_RECORD
'    .cbElements = C_LenBOptionalHeader: .cElements = 1: .lLbound = 0
'  End With
'  Call RtlMoveMemory(ByVal ArrPtr(aUDT.p), ByVal VarPtr(aUDT), 4)
'End Sub
'Public Sub DeletePOptionalHeader(aUDT As POptionalHeader)
'  Call RtlZeroMemory(ByVal ArrPtr(aUDT.p), 4)
'End Sub
'
'Public Sub InitPSectionHeader(aUDT As PSectionHeader)
'  With aUDT.pudt: .pSA = VarPtr(.cDims): .cDims = 1: .fFeatures = FADF_RECORD
'    .cbElements = C_LenBSectionHeader: .cElements = 1: .lLbound = 0
'  End With
'  Call RtlMoveMemory(ByVal ArrPtr(aUDT.p), ByVal VarPtr(aUDT), 4)
'End Sub
'Public Sub DeletePSectionHeader(aUDT As PSectionHeader)
'  Call RtlZeroMemory(ByVal ArrPtr(aUDT.p), 4)
'End Sub
'
'Public Sub InitPExportDirectory(aUDT As PExportDirectory)
'  With aUDT.pudt: .pSA = VarPtr(.cDims): .cDims = 1: .fFeatures = FADF_RECORD
'    .cbElements = C_LenBExportDirectory: .cElements = 1: .lLbound = 0
'  End With
'  Call RtlMoveMemory(ByVal ArrPtr(aUDT.p), ByVal VarPtr(aUDT), 4)
'End Sub
'Public Sub DeletePExportDirectory(aUDT As PExportDirectory)
'  Call RtlZeroMemory(ByVal ArrPtr(aUDT.p), 4)
'End Sub
'
'Public Sub InitPImportDescriptor(aUDT As PImportDescriptor)
'  With aUDT.pudt: .pSA = VarPtr(.cDims): .cDims = 1: .fFeatures = FADF_RECORD
'    .cbElements = C_LenBImportDescriptor: .cElements = 1: .lLbound = 0
'  End With
'  Call RtlMoveMemory(ByVal ArrPtr(aUDT.p), ByVal VarPtr(aUDT), 4)
'End Sub
'Public Sub DeletePImportDescriptor(aUDT As PImportDescriptor)
'  Call RtlZeroMemory(ByVal ArrPtr(aUDT.p), 4)
'End Sub


