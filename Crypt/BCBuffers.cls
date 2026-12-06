VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BCBuffers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Enum KDFBufferType
    KDF_HASH_ALGORITHM = 0     ' The buffer is a key derivation function (KDF) parameter that contains a null-terminated Unicode string that identifies the hash algorithm.
                               ' This can be one of the standard hash algorithm identifiers from CNG Algorithm Identifiers or the identifier for another registered hash algorithm.
                               ' The size specified by the cbBuffer member of this structure must include the terminating NULL character.
    KDF_SECRET_PREPEND = 1     ' The buffer is a KDF parameter that contains the value to add to the beginning of the message that is input to the hash function.
    KDF_SECRET_APPEND = 2      ' The buffer is a KDF parameter that contains the value to add to the end of the message that is input to the hash function.
    KDF_HMAC_KEY = 3           ' The buffer is a KDF parameter that contains the plain text value of the HMAC key.
    KDF_TLS_PRF_LABEL = 4      ' The buffer is a KDF parameter that contains an ANSI string that contains the transport layer security (TLS) pseudo-random function (PRF) label.
    KDF_TLS_PRF_SEED = 5       ' The buffer is a KDF parameter that contains the PRF seed value. The seed must be 64 bytes long.
    KDF_SECRET_HANDLE = 6      ' The buffer is a KDF parameter that contains the secret agreement handle. The pvBuffer member contains a BCRYPT_SECRET_HANDLE value and is not a pointer.
    KDF_TLS_PRF_PROTOCOL = 7   ' The buffer is a KDF parameter that contains a DWORD value identifying the SSL/TLS protocol version whose PRF algorithm is to be used.
    KDF_ALGORITHMID = 8        ' The buffer is a KDF parameter that contains the byte array to use as the AlgorithmID subfield of the OtherInfo parameter to the SP 800-56A KDF.
    KDF_PARTYUINFO = 9         ' The buffer is a KDF parameter that contains the byte array to use as the PartyUInfo subfield of the OtherInfo parameter to the SP 800-56A KDF.
    KDF_PARTYVINFO = 10        ' The buffer is a KDF parameter that contains the byte array to use as the PartyVInfo subfield of the OtherInfo parameter to the SP 800-56A KDF.
    KDF_SUPPPUBINFO = 11       ' The buffer is a KDF parameter that contains the byte array to use as the SuppPubInfo subfield of the OtherInfo parameter to the SP 800-56A KDF.
    KDF_SUPPPRIVINFO = 12      ' The buffer is a KDF parameter that contains the byte array to use as the SuppPrivInfo subfield of the OtherInfo parameter to the SP 800-56A KDF.
    KDF_LABEL = 13             ' The buffer is a KDF parameter that contains the byte array to use as the Label parameter to the SP800-108 HMAC in counter mode KDF.
    KDF_CONTEXT = 14           ' The buffer is a KDF parameter that contains the byte array to use as the Context parameter to the SP800-108 HMAC in counter mode KDF.
    KDF_SALT = 15              ' The buffer is a KDF parameter that contains the byte array to use as the Salt parameter to PBKDF2.
    KDF_ITERATION_COUNT = 16   ' The buffer is a KDF parameter that contains the ULONGLONG to use as the Iteration Count parameter to PBKDF2.
    KDF_GENERIC_PARAMETER = 17 ' The buffer is represents multiple KDF parameters at once. See BCryptKeyDerivation function for more info.
    KDF_HKDF_INFO = 20         ' The buffer is a KDF parameter that contains the byte array to use as the info parameter to HKDF.
End Enum

'typedef struct _BCryptBuffer { ULONG cbBuffer;  ULONG BufferType;  PVOID pvBuffer; } BCryptBuffer, *PBCryptBuffer;
Private Type BCryptBuffer
    cbBuffer   As Long          ' The size, in bytes, of the buffer.
    BufferType As KDFBufferType ' The type of buffer represented by this structure. This can be one of the following values.
    pvBuffer   As LongPtr       ' A 32-bit value defined by the BufferType member.
End Type

Private Const BCRYPTBUFFER_VERSION As Long = 0 'really nothing else than 0 oh what a messy pity waste

'typedef struct _BCryptBufferDesc { ULONG ulVersion; ULONG cBuffers; PBCryptBuffer pBuffers;} BCryptBufferDesc, *PBCryptBufferDesc;
Private Type BCryptBufferDesc
    ulVersion     As Long     'The version of the structure. This must be the following value. BCRYPTBUFFER_VERSION
    cBuffers      As Long     'The number of elements in the pBuffers array.
    PBCryptBuffer As LongPtr  'pBuffers The address of an array of BCryptBuffer structures that contain the buffers. cBuffers contains the number of elements in this array.
End Type

Private m_PBKDF2ParameterBuffers() As BCryptBuffer
Private m_PBKDF2Parameters         As BCryptBufferDesc

Private Sub Class_Initialize()
    'ReDim m_PBKDF2ParameterBuffers(0 To 2)
     'BCryptBuffer PBKDF2ParameterBuffers[] = { sizeof (BCRYPT_SHA256_ALGORITHM), KDF_HASH_ALGORITHM, BCRYPT_SHA256_ALGORITHM)
    'm_PBKDF2ParameterBuffers(0) = New_BCryptBuffer(LenB(BCRYPT_SHA256_ALGORITHM), KDFBufferType.KDF_HASH_ALGORITHM, BCRYPT_SHA256_ALGORITHM)
    'm_PBKDF2ParameterBuffers(1) = New_BCryptBuffer(LenB(Salt), KDFBufferType.KDF_SALT, VarPtr(Salt))
    'm_PBKDF2ParameterBuffers(2) = New_BCryptBuffer(LenB(IterationCount), KDFBufferType.KDF_ITERATION_COUNT, VarPtr(IterationCount))
    m_PBKDF2Parameters.ulVersion = BCRYPTBUFFER_VERSION 'it is zero anyway
End Sub

Public Sub Add(ByVal cbBuffer As Long, ByVal BufferType As KDFBufferType, ByVal pvBuffer As LongPtr)
    ReDim Preserve m_PBKDF2ParameterBuffers(0 To m_PBKDF2Parameters.cBuffers)
    m_PBKDF2ParameterBuffers(m_PBKDF2Parameters.cBuffers) = New_BCryptBuffer(cbBuffer, BufferType, pvBuffer)
    With m_PBKDF2Parameters: .cBuffers = .cBuffers + 1: .PBCryptBuffer = VarPtr(m_PBKDF2ParameterBuffers(0)): End With
End Sub

Private Function New_BCryptBuffer(ByVal cbBuffer As Long, ByVal BufferType As KDFBufferType, ByVal pvBuffer As LongPtr) As BCryptBuffer
    With New_BCryptBuffer: .cbBuffer = cbBuffer: .BufferType = BufferType: .pvBuffer = pvBuffer: End With
End Function

Public Function Ptr()
    Ptr = VarPtr(m_PBKDF2Parameters)
End Function
