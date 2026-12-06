VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BCcipher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Ms BCrypt Encryption and Decryption
'// THIS CODE AND INFORMATION IS PROVIDED "AS IS" WITHOUT WARRANTY OF
'// ANY KIND, EITHER EXPRESSED OR IMPLIED, INCLUDING BUT NOT LIMITED TO
'// THE IMPLIED WARRANTIES OF MERCHANTABILITY AND/OR FITNESS FOR A
'// PARTICULAR PURPOSE.
'//
'// Copyright (c) Microsoft Corporation. All rights reserved.
''
'
'//
'//
'//  File:              CipherEncryptionDecryption.cpp
'//
'/  Contents:          This sample shows how to encrypt and decrypt a message given a password using
'//                     128 bit AES in CBC mode.
'//                     An AES 128 bit key is derived from the password using PBKDF2
'//                     IV for the encrypt and decrypt operations is generated randomly.
'//
'//

'#define WIN32_NO_STATUS
'include <windows.h>
'#undef WIN32_NO_STATUS

'#include <winternl.h>
'#include <ntstatus.h>
'#include <winerror.h>
'#include <stdio.h>
'#include <bcrypt.h>
'#include <sal.h>

'static const BYTE PlainTextArray[] = { 0x00, 0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08, 0x09, 0x0A, 0x0B, 0x0C, 0x0D, 0x0E, 0x0F };
Private PlainTextArray() As Byte

'static const BYTE Aes128Password[] = {'P', 'A', 'S', 'S', 'W', 'O', 'R', 'D'};
Private Aes128Password() As Byte

'static const BYTE Salt [] = { 0x00, 0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08, 0x09, 0x0A, 0x0B, 0x0C, 0x0D, 0x0E, 0x0F };
Private Salt() As Byte

'static const ULONGLONG IterationCount = 1024;
Private Const IterationCount As Long = 1024

Private m_Status As ENTSTATUS


Private Sub Class_Initialize()
    Dim i As Long
    ReDim Salt(0 To 15): For i = 0 To UBound(Salt): Salt(i) = i: Next
    PlainTextArray = Salt
    Aes128Password() = "PASSWORD"
End Sub


'//-----------------------------------------------------------------------------
'//
'//    Encrypt Data
'//
'//-----------------------------------------------------------------------------
Public Function EncryptData() As ENTSTATUS
    _In_        BCRYPT_ALG_HANDLE   AlgHandle,
    _In_reads_bytes_(KeyLength)
                PBYTE               Key,
    _In_        DWORD               KeyLength,
    _In_reads_bytes_(InitVectorLength)
                PBYTE               InitVector,
    _In_        DWORD               InitVectorLength,
    _In_reads_bytes_(ChainingModeLength)
                PBYTE               ChainingMode,
    _In_        DWORD               ChainingModeLength,
    _In_reads_bytes_(PlainTextLength)
                PBYTE               PlainText,
    _In_        DWORD               PlainTextLength,
    _Outptr_result_bytebuffer_(*CipherTextLengthPointer)
                PBYTE               *CipherTextPointer,
    _Out_       DWORD               *CipherTextLengthPointer
    )
{
    'Dim Status As ENTSTATUS

    BCRYPT_KEY_HANDLE   KeyHandle = NULL;

    DWORD   ResultLength = 0;
    PBYTE   TempInitVector = NULL;
    DWORD   TempInitVectorLength = 0;
    PBYTE   CipherText = NULL;
    DWORD   CipherTextLength = 0;

    '//
    '// Generate an AES key from the key bytes
    '//

    m_Status = BCryptGenerateSymmetricKey(
                                        AlgHandle,                  // Algorithm provider handle
                                        &KeyHandle,                 // A pointer to key handle
                                        NULL,                       // A pointer to the buffer that recieves the key object;NULL implies memory is allocated and freed by the function
                                        0,                          // Size of the buffer in bytes
                                        (PBYTE)Key,                 // A pointer to a buffer that contains the key material
                                        KeyLength,                  // Size of the buffer in bytes
                                        0);                         // Flags
    If Not Success(m_Status) Then
        ReportError m_Status
        CleanupEncrypt
    End If


    '//
    '// Set the chaining mode on the key handle
    '//
    
    m_Status = BCryptSetProperty(
                                        KeyHandle,                  // Handle to a CNG object
                                        BCRYPT_CHAINING_MODE,       // Property name(null terminated unicode string)
                                        ChainingMode,               // Address of the buffer that contains the new property value
                                        ChainingModeLength,         // Size of the buffer in bytes
                                        0);                         // Flags
    If Not Success(m_Status) Then
        ReportError m_Status
        CleanupEncrypt
    End If

    
    '//
    '// Copy initialization vector into a temporary initialization vector buffer
    '// Because after an encrypt/decrypt operation, the IV buffer is overwritten.
    '//

    TempInitVector = HeapAlloc(GetProcessHeap(), 0, InitVectorLength)
    If 0 = TempInitVector Then
        m_Status = ENTSTATUS.STATUS_NO_MEMORY
        ReportError m_Status
        CleanupEncrypt
    End If
    
    TempInitVectorLength = InitVectorLength;
    memcpy(TempInitVector, InitVector, TempInitVectorLength);

    '//
    '// Get CipherText's length
    '// If the program can compute the length of cipher text(based on algorihtm and chaining mode info.), this call can be avoided.
    '//
    
    Status = BCryptEncrypt(
                                        KeyHandle,                  // Handle to a key which is used to encrypt
                                        PlainText,                  // Address of the buffer that contains the plaintext
                                        PlainTextLength,            // Size of the buffer in bytes
                                        NULL,                       // A pointer to padding info, used with asymmetric and authenticated encryption; else set to NULL
                                        TempInitVector,             // Address of the buffer that contains the IV.
                                        TempInitVectorLength,       // Size of the IV buffer in bytes
                                        NULL,                       // Address of the buffer the recieves the ciphertext
                                        0,                          // Size of the buffer in bytes
                                        &CipherTextLength,          // Variable that recieves number of bytes copied to ciphertext buffer
                                        BCRYPT_BLOCK_PADDING);      // Flags; Block padding allows to pad data to the next block size
    if( !NT_SUCCESS(Status) )
    {
        ReportError(Status);
        CleanupEncrypt
    End If


    '//
    '// Allocate Cipher Text on the heap
    '//

    CipherText = (PBYTE)HeapAlloc (GetProcessHeap (), 0, CipherTextLength);
    if( NULL == CipherText )
    {
        Status = STATUS_NO_MEMORY;
        ReportError(Status);
        CleanupEncrypt
    End If

    '//
    '// Peform encyption
    '// For block length messages, block padding will add an extra block
    '//
    
    Status = BCryptEncrypt(
                                        KeyHandle,                  // Handle to a key which is used to encrypt
                                        PlainText,                  // Address of the buffer that contains the plaintext
                                        PlainTextLength,            // Size of the buffer in bytes
                                        NULL,                       // A pointer to padding info, used with asymmetric and authenticated encryption; else set to NULL
                                        TempInitVector,             // Address of the buffer that contains the IV.
                                        TempInitVectorLength,       // Size of the IV buffer in bytes
                                        CipherText,                 // Address of the buffer the recieves the ciphertext
                                        CipherTextLength,           // Size of the buffer in bytes
                                        &ResultLength,              // Variable that recieves number of bytes copied to ciphertext buffer
                                        BCRYPT_BLOCK_PADDING);      // Flags; Block padding allows to pad data to the next block size

    if( !NT_SUCCESS(Status) )
    {
        ReportError(Status);
        CleanupEncrypt
    End If


    *CipherTextPointer = CipherText;
    CipherText = NULL;
    *CipherTextLengthPointer = CipherTextLength;

End Sub

Private Sub CleanupEncrypt()
    
    If 0 <> CipherText Then
        SecureZeroMemory CipherText, CipherTextLength
        HeapFree GetProcessHeap(), 0, CipherText
    End If

    If 0 <> TempInitVector Then
        HeapFree GetProcessHeap(), 0, TempInitVector
    End If

    If 0 <> KeyHandle Then
        BCryptDestroyKey KeyHandle
    End If
    
    'return Status;
    
End Sub


'//-----------------------------------------------------------------------------
'//
'//    Decrypt Data
'//
'//-----------------------------------------------------------------------------


Public Function DecryptData() As NTSTATUS

    _In_        BCRYPT_ALG_HANDLE   AlgHandle,
    _In_reads_bytes_(KeyLength)
                PBYTE               Key,
    _In_        DWORD               KeyLength,
    _In_reads_bytes_(InitVectorLength)
                PBYTE               InitVector,
    _In_        DWORD               InitVectorLength,
    _In_reads_bytes_(ChainingModeLength)
                PBYTE               ChainingMode,
    _In_        DWORD               ChainingModeLength,
    _In_reads_bytes_(CipherTextLength)
                PBYTE               CipherText,
    _In_        DWORD               CipherTextLength,
    _Outptr_result_bytebuffer_(*PlainTextLengthPointer)
                PBYTE               *PlainTextPointer,
    _Out_       DWORD               *PlainTextLengthPointer
    )
{
    NTSTATUS    Status;

    BCRYPT_KEY_HANDLE   KeyHandle = NULL;

    PBYTE   TempInitVector = NULL;
    DWORD   TempInitVectorLength = 0;
    PBYTE   PlainText = NULL;
    DWORD   PlainTextLength = 0;
    DWORD   ResultLength = 0;

    //
    // Generate an AES key from the key bytes
    //

    Status = BCryptGenerateSymmetricKey(
                                        AlgHandle,                  // Algorithm provider handle
                                        &KeyHandle,                 // A pointer to key handle
                                        NULL,                       // A pointer to the buffer that recieves the key object;NULL implies memory is allocated and freed by the function
                                        0,                          // Size of the buffer in bytes
                                        (PBYTE)Key,                 // A pointer to a buffer that contains the key material
                                        KeyLength,                  // Size of the buffer in bytes
                                        0);                         // Flags
    if( !NT_SUCCESS(Status) )
    {
        ReportError(Status);
        goto cleanup;
    }

    //
    // Set the chaining mode on the key handle
    //
    
    Status = BCryptSetProperty(
                                        KeyHandle,                  // Handle to a CNG object
                                        BCRYPT_CHAINING_MODE,       // Property name(null terminated unicode string)
                                        ChainingMode,               // Address of the buffer that contains the new property value
                                        ChainingModeLength,         // Size of the buffer in bytes
                                        0);                         // Flags
    if( !NT_SUCCESS(Status) )
    {
        ReportError(Status);
        goto cleanup;
    }


    //
    // Copy initialization vector into a temporary initialization vector buffer
    // Because after an encrypt/decrypt operation, the IV buffer is overwritten.
    //


    TempInitVector = (PBYTE)HeapAlloc (GetProcessHeap(), 0, InitVectorLength);
    if( NULL == TempInitVector )
    {
        Status = STATUS_NO_MEMORY;
        ReportError(Status);
        goto cleanup;
    }
    
    TempInitVectorLength = InitVectorLength;
    memcpy(TempInitVector, InitVector, TempInitVectorLength);
    
    //
    // Get CipherText's length
    // If the program can compute the length of cipher text(based on algorihtm and chaining mode info.), this call can be avoided.
    //
    
    Status = BCryptDecrypt(
                                        KeyHandle,                  // Handle to a key which is used to encrypt
                                        CipherText,                 // Address of the buffer that contains the ciphertext
                                        CipherTextLength,           // Size of the buffer in bytes
                                        NULL,                       // A pointer to padding info, used with asymmetric and authenticated encryption; else set to NULL
                                        TempInitVector,             // Address of the buffer that contains the IV.
                                        TempInitVectorLength,       // Size of the IV buffer in bytes
                                        NULL,                       // Address of the buffer the recieves the plaintext
                                        0,                          // Size of the buffer in bytes
                                        &PlainTextLength,           // Variable that recieves number of bytes copied to plaintext buffer
                                        BCRYPT_BLOCK_PADDING);      // Flags; Block padding allows to pad data to the next block size
                                        
    if( !NT_SUCCESS(Status) )
    {
        ReportError(Status);
        goto cleanup;
    }


    PlainText = (PBYTE)HeapAlloc (GetProcessHeap (), 0, PlainTextLength);
    if(NULL == PlainText)
    {
        Status = STATUS_NO_MEMORY;
        ReportError(Status);
        goto cleanup;
    }

    '//
    '// Decrypt CipherText
    '//

    Status = BCryptDecrypt(
                                        'KeyHandle,                  // Handle to a key which is used to encrypt
                                        'CipherText,                 // Address of the buffer that contains the ciphertext
                                        'CipherTextLength,           // Size of the buffer in bytes
                                        'NULL,                       // A pointer to padding info, used with asymmetric and authenticated encryption; else set to NULL
                                        'TempInitVector,             // Address of the buffer that contains the IV.
                                        'TempInitVectorLength,       // Size of the IV buffer in bytes
                                        'PlainText,                  // Address of the buffer the recieves the plaintext
                                        'PlainTextLength,            // Size of the buffer in bytes
                                        '&ResultLength,              // Variable that recieves number of bytes copied to plaintext buffer
                                        'BCRYPT_BLOCK_PADDING);      // Flags; Block padding allows to pad data to the next block size
                                       
    If Not IsSUCCESS(Status) Then
        ReportError Status
        Call CleanupDecrypt
    End If


    *PlainTextPointer = PlainText;
    PlainText = NULL;
    *PlainTextLengthPointer = PlainTextLength;

End Function

Private Sub CleanupDecrypt()
    If 0 <> PlainText Then
        HeapFree GetProcessHeap(), 0, PlainText
    End If
    If 0 <> TempInitVector Then
        HeapFree GetProcessHeap(), 0, TempInitVector
    End If
    If 0 <> KeyHandle Then
        BCryptDestroyKey KeyHandle
    End If
    'return Status;
End Sub
