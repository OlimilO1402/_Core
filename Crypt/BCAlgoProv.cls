VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BCAlgoProv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const BCRYPT_RSA_ALGORITHM               As String = "RSA"
'Private Const BCRYPT_RSA_SIGN_ALGORITHM          As String = "RSA_SIGN" 'This algorithm is not currently supported.
Private Const BCRYPT_DH_ALGORITHM                As String = "DH"
Private Const BCRYPT_DSA_ALGORITHM               As String = "DSA"
Private Const BCRYPT_RC2_ALGORITHM               As String = "RC2"
Private Const BCRYPT_RC4_ALGORITHM               As String = "RC4"
Private Const BCRYPT_AES_ALGORITHM               As String = "AES"
Private Const BCRYPT_DES_ALGORITHM               As String = "DES"
Private Const BCRYPT_DESX_ALGORITHM              As String = "DESX"
Private Const BCRYPT_3DES_ALGORITHM              As String = "3DES"
Private Const BCRYPT_3DES_112_ALGORITHM          As String = "3DES_112"
Private Const BCRYPT_MD2_ALGORITHM               As String = "MD2"
Private Const BCRYPT_MD4_ALGORITHM               As String = "MD4"
Private Const BCRYPT_MD5_ALGORITHM               As String = "MD5"
Private Const BCRYPT_SHA1_ALGORITHM              As String = "SHA1"
Private Const BCRYPT_SHA256_ALGORITHM            As String = "SHA256"
Private Const BCRYPT_SHA384_ALGORITHM            As String = "SHA384"
Private Const BCRYPT_SHA512_ALGORITHM            As String = "SHA512"
Private Const BCRYPT_AES_GMAC_ALGORITHM          As String = "AES-GMAC"
Private Const BCRYPT_AES_CMAC_ALGORITHM          As String = "AES-CMAC"
Private Const BCRYPT_ECDSA_P256_ALGORITHM        As String = "ECDSA_P256"
Private Const BCRYPT_ECDSA_P384_ALGORITHM        As String = "ECDSA_P384"
Private Const BCRYPT_ECDSA_P521_ALGORITHM        As String = "ECDSA_P521" '<<<<<-----------????????
Private Const BCRYPT_ECDH_P256_ALGORITHM         As String = "ECDH_P256"
Private Const BCRYPT_ECDH_P384_ALGORITHM         As String = "ECDH_P384"
Private Const BCRYPT_ECDH_P521_ALGORITHM         As String = "ECDH_P521" '<<<<<-----------????????
Private Const BCRYPT_RNG_ALGORITHM               As String = "RNG"
Private Const BCRYPT_RNG_FIPS186_DSA_ALGORITHM   As String = "FIPS186DSARNG"
Private Const BCRYPT_RNG_DUAL_EC_ALGORITHM       As String = "DUALECRNG"

'#if (NTDDI_VERSION >= NTDDI_WIN8)
Private Const BCRYPT_SP800108_CTR_HMAC_ALGORITHM As String = "SP800_108_CTR_HMAC"
Private Const BCRYPT_SP80056A_CONCAT_ALGORITHM   As String = "SP800_56A_CONCAT"
Private Const BCRYPT_PBKDF2_ALGORITHM            As String = "PBKDF2"
Private Const BCRYPT_CAPI_KDF_ALGORITHM          As String = "CAPI_KDF"
Private Const BCRYPT_TLS1_1_KDF_ALGORITHM        As String = "TLS1_1_KDF"
Private Const BCRYPT_TLS1_2_KDF_ALGORITHM        As String = "TLS1_2_KDF"
'#End If

'#if (NTDDI_VERSION >= NTDDI_WINTHRESHOLD)
Private Const BCRYPT_ECDSA_ALGORITHM             As String = "ECDSA"
Private Const BCRYPT_ECDH_ALGORITHM              As String = "ECDH"
Private Const BCRYPT_XTS_AES_ALGORITHM           As String = "XTS-AES"
'#End If

'#if (NTDDI_VERSION >= NTDDI_WIN10_RS4)
Private Const BCRYPT_HKDF_ALGORITHM              As String = "HKDF"
'#End If

'#if (NTDDI_VERSION >= NTDDI_WIN10_FE)
Private Const BCRYPT_CHACHA20_POLY1305_ALGORITHM  As String = "CHACHA20_POLY1305"
'#End If

'#if (NTDDI_VERSION >= NTDDI_WIN11_ZN)
Private Const BCRYPT_SHA3_256_ALGORITHM           As String = "SHA3-256"
Private Const BCRYPT_SHA3_384_ALGORITHM           As String = "SHA3-384"
Private Const BCRYPT_SHA3_512_ALGORITHM           As String = "SHA3-512"
Private Const BCRYPT_CSHAKE128_ALGORITHM          As String = "CSHAKE128"
Private Const BCRYPT_CSHAKE256_ALGORITHM          As String = "CSHAKE256"
Private Const BCRYPT_KMAC128_ALGORITHM            As String = "KMAC128"
Private Const BCRYPT_KMAC256_ALGORITHM            As String = "KMAC256"
'#End If

Public Enum EBCryptHashAlgo
    ha_None
    ha_RSA             'BCRYPT_RSA_ALGORITHM              'nope
    'ha_RSA_SIGN        'BCRYPT_RSA_SIGN_ALGORITHM 'This algorithm is not currently supported.
    ha_DH              'BCRYPT_DH_ALGORITHM               'nope
    ha_DSA             'BCRYPT_DSA_ALGORITHM              'nope
    ha_RC2             'BCRYPT_RC2_ALGORITHM              'nope
    ha_RC4             'BCRYPT_RC4_ALGORITHM              'nope
    ha_AES             'BCRYPT_AES_ALGORITHM              'nope
    ha_DES             'BCRYPT_DES_ALGORITHM              'nope
    ha_DESX            'BCRYPT_DESX_ALGORITHM             'nope
    ha_3DES            'BCRYPT_3DES_ALGORITHM             'nope
    ha_3DES_112        'BCRYPT_3DES_112_ALGORITHM         'nope
    ha_MD2             'BCRYPT_MD2_ALGORITHM                  'OK
    ha_MD4             'BCRYPT_MD4_ALGORITHM                  'OK
    ha_MD5             'BCRYPT_MD5_ALGORITHM                  'OK
    ha_SHA1            'BCRYPT_SHA1_ALGORITHM                 'OK
    ha_SHA256          'BCRYPT_SHA256_ALGORITHM               'OK
    ha_SHA384          'BCRYPT_SHA384_ALGORITHM               'OK
    ha_SHA512          'BCRYPT_SHA512_ALGORITHM               'OK
    ha_AES_GMAC        'BCRYPT_AES_GMAC_ALGORITHM         'nope
    ha_AES_CMAC        'BCRYPT_AES_CMAC_ALGORITHM         'nope
    ha_ECDSA_P256      'BCRYPT_ECDSA_P256_ALGORITHM       'nope
    ha_ECDSA_P384      'BCRYPT_ECDSA_P384_ALGORITHM       'nope
    ha_ECDSA_P521      'BCRYPT_ECDSA_P521_ALGORITHM       'nope
    ha_ECDH_P256       'BCRYPT_ECDH_P256_ALGORITHM        'nope
    ha_ECDH_P384       'BCRYPT_ECDH_P384_ALGORITHM        'nope
    ha_ECDH_P521       'BCRYPT_ECDH_P521_ALGORITHM        'nope
    ha_RNG             'BCRYPT_RNG_ALGORITHM              'nope
    ha_RNG_FIPS186_DSA 'BCRYPT_RNG_FIPS186_DSA_ALGORITHM  'nope
    ha_RNG_DUAL_EC     'BCRYPT_RNG_DUAL_EC_ALGORITHM      'nope
    ha_SHA3_256        'BCRYPT_SHA3_256_ALGORITHM             'OK
    ha_SHA3_384        'BCRYPT_SHA3_384_ALGORITHM             'OK
    ha_SHA3_512        'BCRYPT_SHA3_512_ALGORITHM             'OK
    ha_CSHAKE128       'BCRYPT_CSHAKE128_ALGORITHM            'OK
    ha_CSHAKE256       'BCRYPT_CSHAKE256_ALGORITHM            'OK
    ha_KMAC128         'BCRYPT_KMAC128_ALGORITHM              'OK
    ha_KMAC256         'BCRYPT_KMAC256_ALGORITHM              'OK
    ha_PBKDF2
    ha_MAX
End Enum
Private m_HashAlgo     As EBCryptHashAlgo
Private m_status       As ENTSTATUS 'MBCrypt 'NTSTATUS           status       = STATUS_UNSUCCESSFUL;
Private m_hAlgo        As LongPtr   'BCRYPT_ALG_HANDLE  hAlg         = NULL;
Private m_AlgoName     As String

#If VBA7 Then
    Private Declare PtrSafe Function BCryptOpenAlgorithmProvider Lib "BCrypt" (ByRef phAlgorithm_out As LongPtr, ByVal pszAlgId As LongPtr, ByVal pszImplementation As LongPtr, ByVal dwFlags As Long) As ENTSTATUS
    Private Declare PtrSafe Function BCryptCloseAlgorithmProvider Lib "BCrypt" (ByVal hAlgorithm As LongPtr, ByVal dwFlags As Long) As ENTSTATUS
#Else
    'https://learn.microsoft.com/en-us/windows/win32/api/bcrypt/nf-bcrypt-bcryptopenalgorithmprovider
    'NTSTATUS BCryptOpenAlgorithmProvider( [out] BCRYPT_ALG_HANDLE *phAlgorithm, [in]  LPCWSTR           pszAlgId, [in]  LPCWSTR           pszImplementation, [in]  ULONG dwFlags);
    Private Declare Function BCryptOpenAlgorithmProvider Lib "BCrypt" (ByRef phAlgorithm_out As LongPtr, ByVal pszAlgId As LongPtr, ByVal pszImplementation As LongPtr, ByVal dwFlags As Long) As ENTSTATUS
    'https://learn.microsoft.com/en-us/windows/win32/api/bcrypt/nf-bcrypt-bcryptclosealgorithmprovider
    'NTSTATUS BCryptCloseAlgorithmProvider( [in, out] BCRYPT_ALG_HANDLE hAlgorithm, [in] ULONG dwFlags);
    Private Declare Function BCryptCloseAlgorithmProvider Lib "BCrypt" (ByVal hAlgorithm As LongPtr, ByVal dwFlags As Long) As ENTSTATUS
#End If


Private Sub Class_Initialize()
    '
End Sub

Private Sub Class_Terminate()
    CleanUp
End Sub

Friend Sub New_(HashAlgo As EBCryptHashAlgo)
    m_HashAlgo = aHashAlgo
    If Not TryGetAlgorithmProvider(m_hAlgo, m_HashAlgo) Then
        'MsgBox "**** Error " & m_status & " returned by BCryptOpenAlgorithmProvider"
        ShowMsgIfErr m_status, "BCryptOpenAlgorithmProvider"
        Call CleanUp: Exit Sub
    End If
    m_AlgoName = EBCryptHashAlgo_ToStr(m_HashAlgo)
End Sub

Private Function TryGetAlgorithmProvider(ByRef HandleAlgo_out As LongPtr, ByVal ha As EBCryptHashAlgo) As Boolean
Try: On Error GoTo Catch
    ' open an algorithm handle
    Dim sha As String: sha = EBCryptHashAlgo_ToStr(ha)
    m_status = BCryptOpenAlgorithmProvider(HandleAlgo_out, StrPtr(sha), 0, 0)
    TryGetAlgorithmProvider = Success(m_status)
Catch:
End Function

Public Property Get Handle() 'As LongPtr
    Handle = m_hAlgo
End Property

Public Property Get Ptr() 'As LongPtr
    Ptr = StrPtr(m_AlgoName)
End Property

Public Property Get CountBytes() As Long
    CountBytes = LenB(m_AlgoName) + 1
End Property

Public Property Get Name() As String
    Name = m_AlgoName
End Property

Public Function ToBuffers(Buffers As BCBuffers)
    Buffers.Add Me.CountBytes, KDFBufferType.KDF_HASH_ALGORITHM, StrPtr(m_AlgoName)
End Function

Public Sub HashAlgos_ToCBLB(CBLB)
    Dim i As Long, s As String
    With CBLB
        .Clear
        For i = EBCryptHashAlgo.ha_None To EBCryptHashAlgo.ha_MAX
            s = EBCryptHashAlgo_ToStr(i)
            If Len(s) Then .AddItem s
        Next
    End With
End Sub

Private Sub CleanUp()
    If m_status Then
        ReportError m_status
        m_status = 0
    End If
    If m_hAlgo Then
        BCryptCloseAlgorithmProvider m_hAlgo, 0
        m_hAlgo = 0
    End If
End Sub

Private Function EBCryptHashAlgo_ToStr(ByVal e As EBCryptHashAlgo) As String
    Dim s As String
    Select Case e
    Case EBCryptHashAlgo.ha_RSA:             s = BCRYPT_RSA_ALGORITHM
    'Case EBCryptHashAlgo.ha_RSA_SIGN:        s = BCRYPT_RSA_SIGN_ALGORITHM 'This algorithm is not currently supported.
    Case EBCryptHashAlgo.ha_DH:              s = BCRYPT_DH_ALGORITHM
    Case EBCryptHashAlgo.ha_DSA:             s = BCRYPT_DSA_ALGORITHM
    Case EBCryptHashAlgo.ha_RC2:             s = BCRYPT_RC2_ALGORITHM
    Case EBCryptHashAlgo.ha_RC4:             s = BCRYPT_RC4_ALGORITHM
    Case EBCryptHashAlgo.ha_AES:             s = BCRYPT_AES_ALGORITHM
    Case EBCryptHashAlgo.ha_DES:             s = BCRYPT_DES_ALGORITHM
    Case EBCryptHashAlgo.ha_DESX:            s = BCRYPT_DESX_ALGORITHM
    Case EBCryptHashAlgo.ha_3DES:            s = BCRYPT_3DES_ALGORITHM
    Case EBCryptHashAlgo.ha_3DES_112:        s = BCRYPT_3DES_112_ALGORITHM
    Case EBCryptHashAlgo.ha_MD2:             s = BCRYPT_MD2_ALGORITHM
    Case EBCryptHashAlgo.ha_MD4:             s = BCRYPT_MD4_ALGORITHM
    Case EBCryptHashAlgo.ha_MD5:             s = BCRYPT_MD5_ALGORITHM
    Case EBCryptHashAlgo.ha_SHA1:            s = BCRYPT_SHA1_ALGORITHM
    Case EBCryptHashAlgo.ha_SHA256:          s = BCRYPT_SHA256_ALGORITHM
    Case EBCryptHashAlgo.ha_SHA384:          s = BCRYPT_SHA384_ALGORITHM
    Case EBCryptHashAlgo.ha_SHA512:          s = BCRYPT_SHA512_ALGORITHM
    Case EBCryptHashAlgo.ha_AES_GMAC:        s = BCRYPT_AES_GMAC_ALGORITHM
    Case EBCryptHashAlgo.ha_AES_CMAC:        s = BCRYPT_AES_CMAC_ALGORITHM
    Case EBCryptHashAlgo.ha_ECDSA_P256:      s = BCRYPT_ECDSA_P256_ALGORITHM
    Case EBCryptHashAlgo.ha_ECDSA_P384:      s = BCRYPT_ECDSA_P384_ALGORITHM
    Case EBCryptHashAlgo.ha_ECDSA_P521:      s = BCRYPT_ECDSA_P521_ALGORITHM        'As String = "ECDSA_P521" '521???????????<<<<<<<<-------------
    Case EBCryptHashAlgo.ha_ECDH_P256:       s = BCRYPT_ECDH_P256_ALGORITHM
    Case EBCryptHashAlgo.ha_ECDH_P384:       s = BCRYPT_ECDH_P384_ALGORITHM
    Case EBCryptHashAlgo.ha_ECDH_P521:       s = BCRYPT_ECDH_P521_ALGORITHM         'As String = "ECDH_P521" '521???????????<<<<<<<<-------------
    Case EBCryptHashAlgo.ha_RNG:             s = BCRYPT_RNG_ALGORITHM
    Case EBCryptHashAlgo.ha_RNG_FIPS186_DSA: s = BCRYPT_RNG_FIPS186_DSA_ALGORITHM
    Case EBCryptHashAlgo.ha_RNG_DUAL_EC:     s = BCRYPT_RNG_DUAL_EC_ALGORITHM
    Case EBCryptHashAlgo.ha_SHA3_256:        s = BCRYPT_SHA3_256_ALGORITHM
    Case EBCryptHashAlgo.ha_SHA3_384:        s = BCRYPT_SHA3_384_ALGORITHM
    Case EBCryptHashAlgo.ha_SHA3_512:        s = BCRYPT_SHA3_512_ALGORITHM
    Case EBCryptHashAlgo.ha_CSHAKE128:       s = BCRYPT_CSHAKE128_ALGORITHM
    Case EBCryptHashAlgo.ha_CSHAKE256:       s = BCRYPT_CSHAKE256_ALGORITHM
    Case EBCryptHashAlgo.ha_KMAC128:         s = BCRYPT_KMAC128_ALGORITHM
    Case EBCryptHashAlgo.ha_KMAC256:         s = BCRYPT_KMAC256_ALGORITHM
    Case EBCryptHashAlgo.ha_PBKDF2:          s = BCRYPT_PBKDF2_ALGORITHM
    End Select
    EBCryptHashAlgo_ToStr = s
End Function
