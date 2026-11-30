Attribute VB_Name = "mdTlsThunks"
'=========================================================================
'
' VbAsyncSocket Project (c) 2018-2023 by wqweto@gmail.com
'
' Simple and thin WinSock API wrappers for VB6
'
' This project is licensed under the terms of the MIT license
' See the LICENSE file in the project root for more information
'
'=========================================================================
'
' Based on RFC 8446 at https://tools.ietf.org/html/rfc8446
'   and illustrated traffic-dump at https://tls13.ulfheim.net/
'
' More TLS 1.3 implementations at https://github.com/h2o/picotls
'   and https://github.com/openssl/openssl
'
' Additional links with TLS 1.3 resources
'   https://github.com/tlswg/tls13-spec/wiki/Implementations
'   https://sans-io.readthedocs.io/how-to-sans-io.html
'   https://www.davidwong.fr/tls13
'
' Some of the cryptographic thunks are based on the following sources
'
'  1. https://github.com/esxgx/easy-ecc by Kenneth MacKay
'     which is distributed under the BSD 2-clause license
'
'  2. https://github.com/ctz/cifra by Joseph Birr-Pixton
'     CC0 1.0 Universal license (Public Domain Dedication)
'
'  3. https://github.com/github/putty by Simon Tatham
'     which is distributed under the MIT licence
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const MODULE_NAME As String = "mdTlsThunks"

#Const ImplTlsServer = (ASYNCSOCKET_NO_TLSSERVER = 0)
#Const ImplUseShared = (ASYNCSOCKET_USE_SHARED <> 0)
#Const ImplUseDebugLog = (USE_DEBUG_LOG <> 0)
#Const ImplCaptureTraffic = CLng(ASYNCSOCKET_CAPTURE_TRAFFIC) '--- bitmask: 1 - traffic, 2 - derived secrets
#Const ImplExoticCiphers = False
#Const ImplTlsServerAllowInsecureRenegotiation = False
#Const ImplTestCrypto = (ASYNCSOCKET_TEST_CRYPTO <> 0)

'=========================================================================
' API
'=========================================================================

'--- for thunks
Private Const MEM_COMMIT                                As Long = &H1000
Private Const PAGE_EXECUTE_READWRITE                    As Long = &H40
Private Const PTR_SIZE                                  As Long = 4
'--- for CryptAcquireContext
Private Const PROV_RSA_FULL                             As Long = 1
Private Const PROV_RSA_AES                              As Long = 24
Private Const CRYPT_VERIFYCONTEXT                       As Long = &HF0000000
'--- for CryptDecodeObjectEx
Private Const X509_ASN_ENCODING                         As Long = 1
Private Const PKCS_7_ASN_ENCODING                       As Long = &H10000
Private Const PKCS_RSA_PRIVATE_KEY                      As Long = 43
Private Const PKCS_PRIVATE_KEY_INFO                     As Long = 44
Private Const X509_PUBLIC_KEY_INFO                      As Long = 8
Private Const X509_ECC_PRIVATE_KEY                      As Long = 82
Private Const CRYPT_DECODE_NOCOPY_FLAG                  As Long = &H1
Private Const CRYPT_DECODE_ALLOC_FLAG                   As Long = &H8000
Private Const ERROR_FILE_NOT_FOUND                      As Long = 2
'--- for CryptExportKey
Private Const PUBLICKEYBLOB                             As Long = 6
'--- for CryptCreateHash
Private Const CALG_SSL3_SHAMD5                          As Long = &H8008&
Private Const CALG_SHA1                                 As Long = &H8004&
Private Const CALG_SHA_256                              As Long = &H800C&
Private Const CALG_SHA_384                              As Long = &H800D&
Private Const CALG_SHA_512                              As Long = &H800E&
Private Const HP_HASHVAL                                As Long = 2
Private Const HP_HASHSIZE                               As Long = 4
'--- for NCryptSignHash
Private Const BCRYPT_PAD_PKCS1                          As Long = &H2
Private Const BCRYPT_PAD_PSS                            As Long = &H8
'--- for NCryptDecrypt
Private Const NCRYPT_PAD_PKCS1_FLAG                     As Long = &H2
'--- OIDs
Private Const szOID_RSA_RSA                             As String = "1.2.840.113549.1.1.1"
Private Const szOID_RSA_SSA_PSS                         As String = "1.2.840.113549.1.1.10"
Private Const szOID_ECC_PUBLIC_KEY                      As String = "1.2.840.10045.2.1"
Private Const szOID_ECC_CURVE_P256                      As String = "1.2.840.10045.3.1.7"
Private Const szOID_ECC_CURVE_P384                      As String = "1.3.132.0.34"
Private Const szOID_ECC_CURVE_P521                      As String = "1.3.132.0.35"

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Sub FillMemory Lib "kernel32" Alias "RtlFillMemory" (Destination As Any, ByVal Length As Long, ByVal Fill As Byte)
Private Declare Function IsBadReadPtr Lib "kernel32" (ByVal lp As Long, ByVal ucb As Long) As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flAllocationType As Long, ByVal flProtect As Long) As Long
Private Declare Function VirtualProtect Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flNewProtect As Long, lpflOldProtect As Long) As Long
Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function lstrlenA Lib "kernel32" (ByVal lpStr As Long) As Long
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GetEnvironmentVariable Lib "kernel32" Alias "GetEnvironmentVariableA" (ByVal lpName As String, ByVal lpBuffer As String, ByVal nSize As Long) As Long
Private Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" (lpVersionInformation As Any) As Long
'--- msvbvm60
Private Declare Function ArrPtr Lib "msvbvm60" Alias "VarPtr" (Ptr() As Any) As Long
Private Declare Function vbaObjSetAddref Lib "msvbvm60" Alias "__vbaObjSetAddref" (oDest As Any, ByVal lSrcPtr As Long) As Long
'--- advapi32
Private Declare Function CryptAcquireContext Lib "advapi32" Alias "CryptAcquireContextA" (phProv As Long, ByVal pszContainer As String, ByVal pszProvider As String, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptReleaseContext Lib "advapi32" (ByVal hProv As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptGenRandom Lib "advapi32" (ByVal hProv As Long, ByVal dwLen As Long, ByVal pbBuffer As Long) As Long
Private Declare Function CryptDestroyKey Lib "advapi32" (ByVal hKey As Long) As Long
Private Declare Function CryptExportKey Lib "advapi32" (ByVal hKey As Long, ByVal hExpKey As Long, ByVal dwBlobType As Long, ByVal dwFlags As Long, pbData As Any, pdwDataLen As Long) As Long
Private Declare Function CryptCreateHash Lib "advapi32" (ByVal hProv As Long, ByVal AlgId As Long, ByVal hKey As Long, ByVal dwFlags As Long, phHash As Long) As Long
Private Declare Function CryptDestroyHash Lib "advapi32" (ByVal hHash As Long) As Long
Private Declare Function CryptHashData Lib "advapi32" (ByVal hHash As Long, pbData As Any, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptGetHashParam Lib "advapi32" (ByVal hHash As Long, ByVal dwParam As Long, pbData As Any, pdwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptSetHashParam Lib "advapi32" (ByVal hHash As Long, ByVal dwParam As Long, pbData As Any, ByVal dwFlags As Long) As Long
Private Declare Function CryptGetUserKey Lib "advapi32" (ByVal hProv As Long, ByVal dwKeySpec As Long, phUserKey As Long) As Long
Private Declare Function CryptSignHash Lib "advapi32" Alias "CryptSignHashA" (ByVal hHash As Long, ByVal dwKeySpec As Long, ByVal szDescription As String, ByVal dwFlags As Long, pbSignature As Any, pdwSigLen As Long) As Long
Private Declare Function CryptDecrypt Lib "advapi32" (ByVal hKey As Long, ByVal hHash As Long, ByVal Final As Long, ByVal dwFlags As Long, pbData As Any, pdwDataLen As Long) As Long
'--- Crypt32
Private Declare Function CryptImportPublicKeyInfo Lib "crypt32" (ByVal hCryptProv As Long, ByVal dwCertEncodingType As Long, pInfo As Any, phKey As Long) As Long
Private Declare Function CryptDecodeObjectEx Lib "crypt32" (ByVal dwCertEncodingType As Long, ByVal lpszStructType As Any, pbEncoded As Any, ByVal cbEncoded As Long, ByVal dwFlags As Long, ByVal pDecodePara As Long, pvStructInfo As Any, pcbStructInfo As Long) As Long
Private Declare Function CertCreateCertificateContext Lib "crypt32" (ByVal dwCertEncodingType As Long, pbCertEncoded As Any, ByVal cbCertEncoded As Long) As Long
Private Declare Function CertFreeCertificateContext Lib "crypt32" (ByVal pCertContext As Long) As Long
'--- NCrypt
Private Declare Function NCryptOpenStorageProvider Lib "ncrypt" (phProvider As Long, ByVal pszProviderName As Long, ByVal dwFlags As Long) As Long
Private Declare Function NCryptOpenKey Lib "ncrypt" (ByVal hProvider As Long, phKey As Long, ByVal pszKeyName As Long, ByVal dwLegacyKeySpec As Long, ByVal dwFlags As Long) As Long
Private Declare Function NCryptSignHash Lib "ncrypt" (ByVal hKey As Long, ByVal pPaddingInfo As Long, pbHashValue As Any, ByVal cbHashValue As Long, pbSignature As Any, ByVal cbSignature As Long, pcbResult As Long, ByVal dwFlags As Long) As Long
Private Declare Function NCryptDecrypt Lib "ncrypt" (ByVal hKey As Long, pbInput As Any, ByVal cbInput As Long, ByVal pPaddingInfo As Long, pbOutput As Any, ByVal cbOutput As Long, pcbResult As Long, ByVal dwFlags As Long) As Long
Private Declare Function NCryptFreeObject Lib "ncrypt" (ByVal hObject As Long) As Long

Private Type CRYPT_DATA_BLOB
    cbData              As Long
    pbData              As Long
End Type

Private Type CRYPT_BIT_BLOB
    cbData              As Long
    pbData              As Long
    cUnusedBits         As Long
End Type

Private Type CRYPT_ALGORITHM_IDENTIFIER
    pszObjId            As Long
    Parameters          As CRYPT_DATA_BLOB
End Type

Private Type CERT_PUBLIC_KEY_INFO
    Algorithm           As CRYPT_ALGORITHM_IDENTIFIER
    PublicKey           As CRYPT_BIT_BLOB
End Type

Private Type CRYPT_ECC_PRIVATE_KEY_INFO
    dwVersion           As Long
    PrivateKey          As CRYPT_DATA_BLOB
    szCurveOid          As Long
    PublicKey           As CRYPT_DATA_BLOB
End Type

Private Type CRYPT_PRIVATE_KEY_INFO
    Version             As Long
    Algorithm           As CRYPT_ALGORITHM_IDENTIFIER
    PrivateKey          As CRYPT_DATA_BLOB
    pAttributes         As Long
End Type

Private Type BCRYPT_PSS_PADDING_INFO
    pszAlgId            As Long
    cbSalt              As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_VL_ALERTS                             As String = "0|Close notify|10|Unexpected message|20|Bad record mac|21|Decryption failed|22|Record overflow|30|Decompression failure|40|Handshake failure|41|No certificate|42|Bad certificate|43|Unsupported certificate|44|Certificate revoked|45|Certificate expired|46|Certificate unknown|47|Illegal parameter|48|Unknown certificate authority|50|Decode error|51|Decrypt error|70|Protocol version|71|Insufficient security|80|Internal error|90|User canceled|100|No renegotiation|109|Missing extension|110|Unsupported extension|111|Certificate unobtainable|112|Unrecognized name|113|Bad certificate status response|114|Bad certificate hash value|116|Certificate required|120|No application protocol"
Private Const STR_VL_STATES                             As String = "0|New|1|Closed|2|HandshakeStart|3|ExpectServerHello|4|ExpectExtensions|5|ExpectServerFinished|6|ExpectClientHello|7|ExpectClientKeyExchange|8|ExpectClientFinished|9|PostHandshake|10|Shutdown"
Private Const STR_VL_MESSAGE_NAMES                      As String = "1|client_hello|2|server_hello|4|new_session_ticket|5|end_of_early_data|8|encrypted_extensions|11|certificate|12|server_key_exchange|13|certificate_request|14|server_hello_done|15|certificate_verify|16|client_key_exchange|20|finished|21|certificate_url|22|certificate_status|24|key_update|25|compressed_certificate|254|message_hash"
Private Const STR_VL_EXTENSION_NAMES                    As String = "0|server_name|1|max_fragment_length|2|client_certificate_url|3|trusted_ca_keys|4|truncated_hmac|5|status_request|6|user_mapping|7|client_authz|8|server_authz|9|cert_type|10|supported_groups|11|ec_point_formats|12|srp|13|signature_algorithms|14|use_srtp|15|heartbeat|16|application_layer_protocol_negotiation|17|status_request_v2|18|signed_certificate_timestamp|19|client_certificate_type|20|server_certificate_type|21|padding|22|encrypt_then_mac|23|extended_master_secret|24|token_binding|25|cached_info|26|tls_lts|27|compress_certificate|28|record_size_limit|29|pwd_protect|30|pwd_clear|31|password_salt|32|ticket_pinning|33|tls_cert_with_extern_psk|34|delegated_credentials|35|session_ticket|41|pre_shared_key|42|early_data|43|supported_versions|44|cookie|45|psk_key_exchange_modes|47|certificate_authorities|48|oid_filters|49|post_handshake_auth|" & _
                                                                    "50|signature_algorithms_cert|51|key_share|52|transparency_info|53|connection_id|55|external_id_hash|56|external_session_id"
Private Const STR_UNKNOWN                               As String = "Unknown (%1)"
Private Const STR_FORMAT_ALERT                          As String = "%1."
'--- TLS
Private Const TLS_PROTOCOL_VERSION_TLS12                As Long = &H303
Private Const TLS_PROTOCOL_VERSION_TLS13                As Long = &H304
Private Const TLS_RECORD_VERSION                        As Long = TLS_PROTOCOL_VERSION_TLS12 '--- always legacy version
Private Const TLS_LOCAL_LEGACY_VERSION                  As Long = TLS_PROTOCOL_VERSION_TLS12
'--- TLS ContentType from https://www.iana.org/assignments/tls-parameters/tls-parameters.xhtml#tls-parameters-5
Private Const TLS_CONTENT_TYPE_CHANGE_CIPHER_SPEC       As Long = 20
Private Const TLS_CONTENT_TYPE_ALERT                    As Long = 21
Private Const TLS_CONTENT_TYPE_HANDSHAKE                As Long = 22
Private Const TLS_CONTENT_TYPE_APPDATA                  As Long = 23
'--- TLS HandshakeType from https://www.iana.org/assignments/tls-parameters/tls-parameters.xhtml#tls-parameters-7
Private Const TLS_HANDSHAKE_HELLO_REQUEST               As Long = 0
Private Const TLS_HANDSHAKE_CLIENT_HELLO                As Long = 1
Private Const TLS_HANDSHAKE_SERVER_HELLO                As Long = 2
Private Const TLS_HANDSHAKE_NEW_SESSION_TICKET          As Long = 4
'Private Const TLS_HANDSHAKE_END_OF_EARLY_DATA           As Long = 5
Private Const TLS_HANDSHAKE_ENCRYPTED_EXTENSIONS        As Long = 8
Private Const TLS_HANDSHAKE_CERTIFICATE                 As Long = 11
Private Const TLS_HANDSHAKE_SERVER_KEY_EXCHANGE         As Long = 12
Private Const TLS_HANDSHAKE_CERTIFICATE_REQUEST         As Long = 13
Private Const TLS_HANDSHAKE_SERVER_HELLO_DONE           As Long = 14
Private Const TLS_HANDSHAKE_CERTIFICATE_VERIFY          As Long = 15
Private Const TLS_HANDSHAKE_CLIENT_KEY_EXCHANGE         As Long = 16
Private Const TLS_HANDSHAKE_FINISHED                    As Long = 20
Private Const TLS_HANDSHAKE_CERTIFICATE_STATUS          As Long = 22
Private Const TLS_HANDSHAKE_KEY_UPDATE                  As Long = 24
'Private Const TLS_HANDSHAKE_COMPRESSED_CERTIFICATE      As Long = 25
Private Const TLS_HANDSHAKE_MESSAGE_HASH                As Long = 254
'--- TLS Extensions from https://www.iana.org/assignments/tls-extensiontype-values/tls-extensiontype-values.xhtml
Private Const TLS_EXTENSION_SERVER_NAME                 As Long = 0
Private Const TLS_EXTENSION_STATUS_REQUEST              As Long = 5
Private Const TLS_EXTENSION_SUPPORTED_GROUPS            As Long = 10
Private Const TLS_EXTENSION_EC_POINT_FORMAT             As Long = 11
Private Const TLS_EXTENSION_SIGNATURE_ALGORITHMS        As Long = 13
Private Const TLS_EXTENSION_ALPN                        As Long = 16
Private Const TLS_EXTENSION_ENCRYPT_THEN_MAC            As Long = 22
Private Const TLS_EXTENSION_EXTENDED_MASTER_SECRET      As Long = 23
'Private Const TLS_EXTENSION_COMPRESS_CERTIFICATE        As Long = 27
Private Const TLS_EXTENSION_SESSION_TICKET              As Long = 35
'Private Const TLS_EXTENSION_PRE_SHARED_KEY              As Long = 41
'Private Const TLS_EXTENSION_EARLY_DATA                  As Long = 42
Private Const TLS_EXTENSION_SUPPORTED_VERSIONS          As Long = 43
Private Const TLS_EXTENSION_COOKIE                      As Long = 44
'Private Const TLS_EXTENSION_PSK_KEY_EXCHANGE_MODES      As Long = 45
Private Const TLS_EXTENSION_CERTIFICATE_AUTHORITIES     As Long = 47
Private Const TLS_EXTENSION_POST_HANDSHAKE_AUTH         As Long = 49
Private Const TLS_EXTENSION_SIGNATURE_ALGORITHMS_CERT   As Long = 50
Private Const TLS_EXTENSION_KEY_SHARE                   As Long = 51
Private Const TLS_EXTENSION_RENEGOTIATION_INFO          As Long = &HFF01&
'--- TLS Cipher Suites from http://www.iana.org/assignments/tls-parameters/tls-parameters.xhtml#tls-parameters-4
Private Const TLS_CS_AES_128_GCM_SHA256                 As Long = &H1301
Private Const TLS_CS_AES_256_GCM_SHA384                 As Long = &H1302
Private Const TLS_CS_CHACHA20_POLY1305_SHA256           As Long = &H1303
Private Const TLS_CS_ECDHE_ECDSA_WITH_AES_128_GCM_SHA256 As Long = &HC02B&
Private Const TLS_CS_ECDHE_ECDSA_WITH_AES_256_GCM_SHA384 As Long = &HC02C&
Private Const TLS_CS_ECDHE_RSA_WITH_AES_128_GCM_SHA256  As Long = &HC02F&
Private Const TLS_CS_ECDHE_RSA_WITH_AES_256_GCM_SHA384  As Long = &HC030&
Private Const TLS_CS_ECDHE_RSA_WITH_CHACHA20_POLY1305_SHA256 As Long = &HCCA8&
Private Const TLS_CS_ECDHE_ECDSA_WITH_CHACHA20_POLY1305_SHA256 As Long = &HCCA9&
Private Const TLS_CS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA   As Long = &HC009&
Private Const TLS_CS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA   As Long = &HC00A&
Private Const TLS_CS_ECDHE_RSA_WITH_AES_128_CBC_SHA     As Long = &HC013&
Private Const TLS_CS_ECDHE_RSA_WITH_AES_256_CBC_SHA     As Long = &HC014&
Private Const TLS_CS_RSA_WITH_AES_128_CBC_SHA           As Long = &H2F
Private Const TLS_CS_RSA_WITH_AES_256_CBC_SHA           As Long = &H35
Private Const TLS_CS_RSA_WITH_AES_128_GCM_SHA256        As Long = &H9C
Private Const TLS_CS_RSA_WITH_AES_256_GCM_SHA384        As Long = &H9D
Private Const TLS_CS_EMPTY_RENEGOTIATION_INFO_SCSV      As Long = &HFF
Private Const TLS_CS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA256 As Long = &HC023&
Private Const TLS_CS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA384 As Long = &HC024&
Private Const TLS_CS_ECDHE_RSA_WITH_AES_128_CBC_SHA256  As Long = &HC027&
Private Const TLS_CS_ECDHE_RSA_WITH_AES_256_CBC_SHA384  As Long = &HC028&
Private Const TLS_CS_RSA_WITH_AES_128_CBC_SHA256        As Long = &H3C
Private Const TLS_CS_RSA_WITH_AES_256_CBC_SHA256        As Long = &H3D
'--- TLS Supported Groups from https://www.iana.org/assignments/tls-parameters/tls-parameters.xhtml#tls-parameters-8
Private Const TLS_GROUP_SECP256R1                       As Long = 23
Private Const TLS_GROUP_SECP384R1                       As Long = 24
Private Const TLS_GROUP_SECP521R1                       As Long = 25
Private Const TLS_GROUP_X25519                          As Long = 29
Private Const TLS_GROUP_X448                            As Long = 30
Private Const TLS_GROUP_FFDHE_FIRST                     As Long = &H100
Private Const TLS_GROUP_FFDHE_LAST                      As Long = &H104
Private Const TLS_GROUP_FFDHE_PRIVATE_USE_FIRST         As Long = &H1FC
Private Const TLS_GROUP_FFDHE_PRIVATE_USE_LAST          As Long = &H1FF
Private Const TLS_GROUP_ECDHE_PRIVATE_USE_FIRST         As Long = &HFE00&
Private Const TLS_GROUP_ECDHE_PRIVATE_USE_LAST          As Long = &HFEFF&
'--- TLS Signature Scheme from https://www.iana.org/assignments/tls-parameters/tls-parameters.xhtml#tls-signaturescheme
Private Const TLS_SIGNATURE_RSA_PKCS1_SHA1              As Long = &H201 '--- TLS 1.2
Private Const TLS_SIGNATURE_ECDSA_SHA1                  As Long = &H203
Private Const TLS_SIGNATURE_RSA_PKCS1_SHA224            As Long = &H301
Private Const TLS_SIGNATURE_RSA_PKCS1_SHA256            As Long = &H401
Private Const TLS_SIGNATURE_RSA_PKCS1_SHA384            As Long = &H501
Private Const TLS_SIGNATURE_RSA_PKCS1_SHA512            As Long = &H601
Private Const TLS_SIGNATURE_ECDSA_SECP256R1_SHA256      As Long = &H403 '--- TLS 1.3
Private Const TLS_SIGNATURE_ECDSA_SECP384R1_SHA384      As Long = &H503
Private Const TLS_SIGNATURE_ECDSA_SECP521R1_SHA512      As Long = &H603
Private Const TLS_SIGNATURE_RSA_PSS_RSAE_SHA256         As Long = &H804
Private Const TLS_SIGNATURE_RSA_PSS_RSAE_SHA384         As Long = &H805
Private Const TLS_SIGNATURE_RSA_PSS_RSAE_SHA512         As Long = &H806
'Private Const TLS_SIGNATURE_ED25519                     As Long = &H807
'Private Const TLS_SIGNATURE_ED448                       As Long = &H808
Private Const TLS_SIGNATURE_RSA_PSS_PSS_SHA256          As Long = &H809
Private Const TLS_SIGNATURE_RSA_PSS_PSS_SHA384          As Long = &H80A
Private Const TLS_SIGNATURE_RSA_PSS_PSS_SHA512          As Long = &H80B
Private Const TLS_ALERT_LEVEL_WARNING                   As Long = 1
Private Const TLS_ALERT_LEVEL_FATAL                     As Long = 2
Private Const TLS_COMPRESS_NULL                         As Long = 0
Private Const TLS_SERVER_NAME_TYPE_HOSTNAME             As Long = 0
Private Const TLS_MAX_PLAINTEXT_RECORD_SIZE             As Long = 16384
Private Const TLS_MAX_ENCRYPTED_RECORD_SIZE             As Long = TLS_MAX_PLAINTEXT_RECORD_SIZE + 1 + 255 '-- 1 byte content type + 255 bytes AEAD padding
Private Const TLS_MAX_HANDSHAKE_SIZE                    As Long = 262144
Private Const TLS_HELLO_RANDOM_SIZE                     As Long = 32
Private Const TLS_LEGACY_SECRET_SIZE                    As Long = 48
Private Const TLS_LEGACY_SESSIONID_SIZE                 As Long = 32
Private Const TLS_AAD_SIZE                              As Long = 5     '--- size of additional authenticated data for TLS 1.3
Private Const TLS_LEGACY_AAD_SIZE                       As Long = 13    '--- for TLS 1.2
Private Const TLS_VERIFY_DATA_SIZE                      As Long = 12
'Private Const TLS_PSK_KE_MODE_PSK_DHE                   As Long = 1
'--- crypto constants
Private Const LNG_X25519_KEYSZ                          As Long = 32
Private Const LNG_SECP256R1_KEYSZ                       As Long = 32
Private Const LNG_SECP384R1_KEYSZ                       As Long = 48
Private Const LNG_MD5_HASHSZ                            As Long = 16
'Private Const LNG_MD5_BLOCKSZ                           As Long = 64
Private Const LNG_SHA1_HASHSZ                           As Long = 20
Private Const LNG_SHA1_BLOCKSZ                          As Long = 64
Private Const LNG_SHA224_HASHSZ                         As Long = 28
'Private Const LNG_SHA224_BLOCKSZ                        As Long = 64
Private Const LNG_SHA256_HASHSZ                         As Long = 32
Private Const LNG_SHA256_BLOCKSZ                        As Long = 64
Private Const LNG_SHA384_HASHSZ                         As Long = 48
Private Const LNG_SHA384_BLOCKSZ                        As Long = 128
Private Const LNG_SHA384_CONTEXTSZ                      As Long = 200
Private Const LNG_SHA512_HASHSZ                         As Long = 64
Private Const LNG_SHA512_BLOCKSZ                        As Long = 128
Private Const LNG_CHACHA20_KEYSZ                        As Long = 32
Private Const LNG_CHACHA20POLY1305_IVSZ                 As Long = 12
Private Const LNG_CHACHA20POLY1305_TAGSZ                As Long = 16
Private Const LNG_AES128_KEYSZ                          As Long = 16
Private Const LNG_AES256_KEYSZ                          As Long = 32
Private Const LNG_AESGCM_IVSZ                           As Long = 12
Private Const LNG_AESGCM_TAGSZ                          As Long = 16
Private Const LNG_AESCBC_IVSZ                           As Long = 16
Private Const LNG_ANS1_TYPE_SEQUENCE                    As Long = &H30
Private Const LNG_ANS1_TYPE_INTEGER                     As Long = &H2
Private Const LNG_HMAC_INNER_PAD                        As Long = &H36
Private Const LNG_HMAC_OUTER_PAD                        As Long = &H5C
'--- errors
Private Const ERR_CONNECTION_CLOSED                     As String = "Connection closed"
Private Const ERR_GENER_KEYPAIR_FAILED                  As String = "Failed generating key pair (%1)"
Private Const ERR_UNSUPPORTED_EXCH_GROUP                As String = "Unsupported exchange group (%1)"
Private Const ERR_UNSUPPORTED_CIPHER_SUITE              As String = "Unsupported cipher suite (%1)"
Private Const ERR_UNSUPPORTED_SIGNATURE_SCHEME          As String = "Unsupported signature scheme (%1)"
Private Const ERR_UNSUPPORTED_CERTIFICATE               As String = "Unsupported certificate"
Private Const ERR_UNSUPPORTED_PUBLIC_KEY                As String = "Unsupported public key OID (%1)"
Private Const ERR_UNSUPPORTED_PRIVATE_KEY               As String = "Unsupported private key"
Private Const ERR_UNSUPPORTED_CURVE_SIZE                As String = "Unsupported curve size (%1)"
Private Const ERR_UNSUPPORTED_CURVE_TYPE                As String = "Unsupported curve type (%1)"
Private Const ERR_UNSUPPORTED_PROTOCOL                  As String = "Invalid protocol version (%1)"
Private Const ERR_ILLEGAL_DOWNGRADE                     As String = "Illegal TLS version downgrade detected"
Private Const ERR_ENCRYPTION_FAILED                     As String = "Encryption failed"
Private Const ERR_SIGNATURE_FAILED                      As String = "Certificate signature failed (%1)"
Private Const ERR_DECRYPTION_FAILED                     As String = "Decryption failed"
Private Const ERR_SERVER_HANDSHAKE_FAILED               As String = "Handshake verification failed"
Private Const ERR_RECORD_MAC_FAILED                     As String = "MAC verification failed"
Private Const ERR_HELLO_RETRY_FAILED                    As String = "HelloRetryRequest failed"
Private Const ERR_NEGOTIATE_SIGNATURE_FAILED            As String = "Negotiate signature type failed"
Private Const ERR_SECURE_RENEGOTIATION_FAILED           As String = "Secure renegotiation failed"
Private Const ERR_CALL_FAILED                           As String = "Call failed (%1)"
Private Const ERR_RECORD_OVERFLOW                       As String = "Record size too big"
Private Const ERR_FATAL_ALERT                           As String = "Received fatal alert"
Private Const ERR_UNEXPECTED_RECORD_TYPE                As String = "Unexpected record type (%1)"
Private Const ERR_UNEXPECTED_MSG_TYPE                   As String = "Unexpected message type for %1 state (%2)"
Private Const ERR_UNEXPECTED_EXTENSION                  As String = "Unexpected extension (%1)"
Private Const ERR_INVALID_STATE_HANDSHAKE               As String = "Invalid state for handshake content (%1)"
Private Const ERR_INVALID_REMOTE_KEY                    As String = "Invalid remote key"
Private Const ERR_INVALID_SIZE                          As String = "Invalid data size"
Private Const ERR_INVALID_SIZE_EXTENSION                As String = "Invalid data size for %1"
Private Const ERR_INVALID_SIGNATURE                     As String = "Invalid certificate signature"
Private Const ERR_INVALID_HASH_SIZE                     As String = "Invalid hash size (%1)"
Private Const ERR_NO_HANDSHAKE_MESSAGES                 As String = "Missing handshake messages"
Private Const ERR_NO_PREVIOUS_SECRET                    As String = "Missing previous %1"
Private Const ERR_NO_REMOTE_RANDOM                      As String = "Missing remote random"
Private Const ERR_NO_SERVER_CERTIFICATE                 As String = "Missing server certificate"
Private Const ERR_NO_SUPPORTED_CIPHER_SUITE             As String = "Missing supported ciphersuite (%1)"
Private Const ERR_NO_CERTIFICATE                        As String = "Missing certificate"
Private Const ERR_NO_SERVER_COMPILED                    As String = "Server-side TLS not compiled (ASYNCSOCKET_NO_TLSSERVER = 1)"
Private Const ERR_NO_SUPPORTED_GROUPS                   As String = "Missing supported remote group"
Private Const ERR_NO_ALPN_NEGOTIATED                    As String = "No application protocol negotiated"
Private Const ERR_NO_EXTENSION                          As String = "Missing extension (%1)"
Private Const ERR_UNSUPPORTED_REQUEST_UPDATE            As String = "Unsupported request update (%1)"
Private Const ERR_INVALID_COMPRESSION                   As String = "Invalid compression (%1)"
Private Const ERR_INVALID_SERVER_NAME                   As String = "Invalid server name (%1)"
Private Const ERR_MISSING_TRAFFIC_KEYS                  As String = "Missing remote traffic keys"
'--- numeric
Private Const LNG_FACILITY_WIN32                        As Long = &H80070000

Private m_baBuffer()                As Byte
Private m_lBuffIdx                  As Long
Private m_uData                     As UcsCryptoData
Private m_baHelloRetryRandom()      As Byte
Public g_oRequestSocket             As Object

Private Enum UcsTlsLocalFeaturesEnum '--- bitmask
    ucsTlsSupportTls10 = 2 ^ 0
    ucsTlsSupportTls11 = 2 ^ 1
    ucsTlsSupportTls12 = 2 ^ 2
    ucsTlsSupportTls13 = 2 ^ 3
    ucsTlsIgnoreServerCertificateErrors = 2 ^ 4
    ucsTlsSupportAll = ucsTlsSupportTls10 Or ucsTlsSupportTls11 Or ucsTlsSupportTls12 Or ucsTlsSupportTls13
End Enum

Private Enum UcsTlsStatesEnum '--- sync w/ STR_VL_STATES
    ucsTlsStateNew = 0
    ucsTlsStateClosed = 1
    ucsTlsStateHandshakeStart = 2
    ucsTlsStateExpectServerHello = 3
    ucsTlsStateExpectEncryptedExtensions = 4
    ucsTlsStateExpectServerFinished = 5     '--- not used in TLS 1.3
#If ImplTlsServer Then
    ucsTlsStateExpectClientHello = 6
    ucsTlsStateExpectClientKeyExchange = 7  '--- not used in TLS 1.3
    ucsTlsStateExpectClientFinished = 8
#End If
    ucsTlsStatePostHandshake = 9
    ucsTlsStateShutdown = 10
End Enum

Private Enum UcsTlsHandshakeMaskEnum '--- bitmask for UcsTlsContext.HandshakeMask
    ucsTlsMsgEncryptedExtensions = 2 ^ 0
    ucsTlsMsgCertificate = 2 ^ 1
    ucsTlsMsgCertificateStatus = 2 ^ 2
    ucsTlsMsgServerKeyExchange = 2 ^ 3
    ucsTlsMsgCertificateRequest = 2 ^ 4
    ucsTlsMsgCertificateVerify = 2 ^ 5
    ucsTlsMsgNewSessionTicket = 2 ^ 6
End Enum

Private Enum UcsTlsCryptoAlgorithmsEnum
    '--- key exchange
    ucsTlsAlgoExchX25519 = 1
    ucsTlsAlgoExchSecp256r1
    ucsTlsAlgoExchSecp384r1
    ucsTlsAlgoExchSecp521r1
    ucsTlsAlgoExchCertificate
    '--- ciphers
    ucsTlsAlgoBulkChacha20Poly1305 = 11 '--- next 3 are authenticated encryption w/ additional data
    ucsTlsAlgoBulkAesGcm128
    ucsTlsAlgoBulkAesGcm256
    ucsTlsAlgoBulkAesCbc128             '--- next 2 are legacy non-AEAD
    ucsTlsAlgoBulkAesCbc256
    '--- hash
    ucsTlsAlgoDigestMd5 = 21
    ucsTlsAlgoDigestSha1
    ucsTlsAlgoDigestSha224
    ucsTlsAlgoDigestSha256
    ucsTlsAlgoDigestSha384
    ucsTlsAlgoDigestSha512
    '--- padding
    ucsTlsAlgoPaddingPkcs = 31
    ucsTlsAlgoPaddingPss
End Enum

'--- TLS Alerts https://www.iana.org/assignments/tls-parameters/tls-parameters.xhtml#tls-parameters-6
Private Enum UcsTlsAlertDescriptionsEnum
    uscTlsAlertCloseNotify = 0
    uscTlsAlertUnexpectedMessage = 10
    uscTlsAlertBadRecordMac = 20
    uscTlsAlertRecordOverflow = 22
    uscTlsAlertHandshakeFailure = 40
    uscTlsAlertBadCertificate = 42
    uscTlsAlertCertificateRevoked = 44
    uscTlsAlertCertificateExpired = 45
    uscTlsAlertCertificateUnknown = 46
    uscTlsAlertIllegalParameter = 47
    uscTlsAlertUnknownCa = 48
    uscTlsAlertDecodeError = 50
    uscTlsAlertDecryptError = 51
    uscTlsAlertProtocolVersion = 70
    uscTlsAlertInternalError = 80
    uscTlsAlertUserCanceled = 90
    uscTlsAlertNoRenegotiation = 100
    uscTlsAlertMissingExtension = 109
    uscTlsAlertUnrecognizedName = 112
    uscTlsAlertCertificateRequired = 116
    uscTlsAlertNoApplicationProtocol = 120
End Enum

Private Type UcsBuffer
    Data()              As Byte
    Pos                 As Long
    Size                As Long
    Stack               As Collection
End Type

Public Type UcsTlsContext
    '--- config
    IsServer            As Boolean
    RemoteHostName      As String
    LocalFeatures       As UcsTlsLocalFeaturesEnum
    CertCallback        As Long
    AlpnProtocols       As String
    '--- state
    State               As UcsTlsStatesEnum
    HandshakeMask       As Long
    LastErrNumber       As Long
    LastError           As String
    LastErrSource       As String
    LastAlertCode       As UcsTlsAlertDescriptionsEnum
    BlocksStack         As Collection
    AlpnNegotiated      As String
    SniRequested        As String
    PrevRecordType      As Long
    '--- handshake
    ProtocolVersion     As Long
    LocalSessionID()    As Byte
    LocalSessionTicket() As Byte
    LocalExchRandom()   As Byte
    LocalExchPrivate()  As Byte
    LocalExchPublic()   As Byte
    LocalExchRsaEncrPriv() As Byte
    LocalCertificates   As Collection
    LocalPrivateKey     As Collection
    LocalLegacyVerifyData() As Byte
    RemoteProtocolVersion As Long
    RemoteSessionID()   As Byte
    RemoteExchRandom()  As Byte
    RemoteExchPublic()  As Byte
    RemoteCertificates  As Collection
    RemoteExtensions    As Collection
    RemoteTickets       As Collection
    RemoteSupportedGroups As Collection
    RemoteCertStatuses  As Collection
    RemoteLegacyVerifyData() As Byte
    RemoteLegacyRenegInfo() As Byte
    RemoteCcsCount      As Long
    RemoteAlertCount    As Long
    '--- crypto settings
    ExchGroup           As Long
    ExchAlgo            As UcsTlsCryptoAlgorithmsEnum
    CipherSuite         As Long
    SignatureScheme     As Long
    MacAlgo             As UcsTlsCryptoAlgorithmsEnum   '--- not used w/ AEAD ciphers
    MacSize             As Long                         '--- not used w/ AEAD ciphers
    BulkAlgo            As UcsTlsCryptoAlgorithmsEnum
    KeySize             As Long
    IvSize              As Long
    IvExplicitSize      As Long                         '--- only for AES in TLS 1.2
    TagSize             As Long
    DigestAlgo          As UcsTlsCryptoAlgorithmsEnum
    DigestSize          As Long
    UseRsaKeyTransport  As Boolean
    '--- bulk secrets
    HandshakeMessages   As UcsBuffer                    '--- ToDo: reduce to HandshakeHash only
    HandshakeSecret()   As Byte
    MasterSecret()      As Byte
    LocalMacKey()       As Byte                         '--- not used w/ AEAD ciphers
    RemoteMacKey()      As Byte                         '--- not used w/ AEAD ciphers
    RemoteTrafficSecret() As Byte
    RemoteTrafficKey()  As Byte
    RemoteTrafficIV()   As Byte
    RemoteTrafficSeqNo  As Long
    RemoteEncryptThenMac As Boolean
    RemoteLegacyNextMacKey() As Byte
    RemoteLegacyNextTrafficKey() As Byte
    RemoteLegacyNextTrafficIV() As Byte
    LocalTrafficSecret() As Byte
    LocalTrafficKey()   As Byte
    LocalTrafficIV()    As Byte
    LocalTrafficSeqNo   As Long
    LocalEncryptThenMac As Boolean
    LocalLegacyNextMacKey() As Byte
    LocalLegacyNextTrafficKey() As Byte
    LocalLegacyNextTrafficIV() As Byte
    '--- hello retry request
    HelloRetryRequest   As Boolean
    HelloRetryCipherSuite As Long
    HelloRetryExchGroup As Long
    HelloRetryCookie()  As Byte
    '--- client certificate request
    CertRequestContext() As Byte
    CertRequestSignatureScheme As Long
    CertRequestCaDn     As Collection
    '--- I/O buffers
    RecvBuffer          As UcsBuffer
    DecrBuffer          As UcsBuffer
    SendBuffer          As UcsBuffer
    MessBuffer          As UcsBuffer
#If ImplCaptureTraffic <> 0 Then
    TrafficDump         As Collection
#End If
End Type

Private Type UcsKeyInfo
    AlgoObjId           As String
    KeyBlob()           As Byte
    BitLen              As Long
    Modulus()           As Byte
    PubExp()            As Byte
    Prime1()            As Byte
    Prime2()            As Byte
    Coefficient()       As Byte
    PrivExp()           As Byte
    hNKey               As Long
    hProv               As Long
    hKey                As Long
    dwKeySpec           As Long
End Type

Private Enum UcsThunkPfnIndexEnum
    [_ucsPfnNotUsed]
    ucsPfnCurve25519ScalarMultiply
    ucsPfnCurve25519ScalarMultBase
    ucsPfnSecp256r1MakeKey
    ucsPfnSecp256r1SharedSecret
    ucsPfnSecp256r1UncompressKey
    ucsPfnSecp256r1Sign
    ucsPfnSecp256r1Verify
    ucsPfnSecp384r1MakeKey
    ucsPfnSecp384r1SharedSecret
    ucsPfnSecp384r1UncompressKey
    ucsPfnSecp384r1Sign
    ucsPfnSecp384r1Verify
    ucsPfnSha256Init
    ucsPfnSha256Update
    ucsPfnSha256Final
    ucsPfnSha384Init
    ucsPfnSha384Update
    ucsPfnSha384Final
    ucsPfnSha512Init
    ucsPfnSha512Update
    ucsPfnSha512Final
    ucsPfnChacha20Poly1305Encrypt
    ucsPfnChacha20Poly1305Decrypt
    ucsPfnAesGcmEncrypt
    ucsPfnAesGcmDecrypt
    ucsPfnAesCbcEncrypt
    ucsPfnAesCbcDecrypt
    ucsPfnRsaModExp
    ucsPfnRsaCrtModExp
    [_ucsPfnMax]
End Enum

Private Type UcsCryptoData
    Thunk               As Long
    Glob()              As Byte
    Pfn(1 To [_ucsPfnMax] - 1) As Long
    HashCtx(0 To LNG_SHA384_CONTEXTSZ - 1) As Byte
    HashPad(0 To LNG_SHA512_BLOCKSZ - 1) As Byte
    HashFinal(0 To LNG_SHA512_HASHSZ - 1) As Byte
    hRandomProv         As Long
End Type

#If Not ImplUseShared Then
Private Enum UcsOsVersionEnum
    ucsOsvNt4 = 400
    ucsOsvWin98 = 410
    ucsOsvWin2000 = 500
    ucsOsvXp = 501
    ucsOsvVista = 600
    ucsOsvWin7 = 601
    ucsOsvWin8 = 602
    [ucsOsvWin8.1] = 603
    ucsOsvWin10 = 1000
End Enum
#End If

'=========================================================================
' Error handling
'=========================================================================

Private Sub ErrRaise(ByVal Number As Long, Optional Source As Variant, Optional Description As Variant)
    Err.Raise Number, Source, Description
End Sub

'=========================================================================
' Properties
'=========================================================================

Public Property Get TlsIsClosed(uCtx As UcsTlsContext) As Boolean
    TlsIsClosed = (uCtx.State = ucsTlsStateClosed)
End Property

Public Property Get TlsIsStarted(uCtx As UcsTlsContext) As Boolean
    TlsIsStarted = (uCtx.State > ucsTlsStateClosed)
End Property

Public Property Get TlsIsReady(uCtx As UcsTlsContext) As Boolean
    TlsIsReady = (uCtx.State >= ucsTlsStatePostHandshake)
End Property

Public Property Get TlsIsShutdown(uCtx As UcsTlsContext) As Boolean
    TlsIsShutdown = (uCtx.State = ucsTlsStateShutdown)
End Property

'=========================================================================
' TLS support
'=========================================================================

Public Function TlsInitClient( _
            uCtx As UcsTlsContext, _
            Optional RemoteHostName As String, _
            Optional ByVal LocalFeatures As Long = ucsTlsSupportAll, _
            Optional CertCallback As Object, _
            Optional AlpnProtocols As String) As Boolean
    Dim uEmpty          As UcsTlsContext
    
    On Error GoTo EH
    If Not pvCryptoInit() Then
        GoTo QH
    End If
    With uEmpty
        pvTlsClearLastError uEmpty
        .State = ucsTlsStateHandshakeStart
        .RemoteHostName = RemoteHostName
        .LocalFeatures = LocalFeatures
        .CertCallback = ObjPtr(CertCallback)
        .AlpnProtocols = AlpnProtocols
        #If ImplCaptureTraffic <> 0 Then
            Set .TrafficDump = New Collection
        #End If
    End With
    uCtx = uEmpty
    '--- success
    TlsInitClient = True
QH:
    Exit Function
EH:
    pvTlsSetLastError uCtx, Err.Number, Err.Source, Err.Description
    Resume QH
End Function

Public Function TlsInitServer( _
            uCtx As UcsTlsContext, _
            Optional RemoteHostName As String, _
            Optional Certificates As Collection, _
            Optional PrivateKey As Collection, _
            Optional AlpnProtocols As String, _
            Optional ByVal LocalFeatures As Long = ucsTlsSupportAll, _
            Optional CertCallback As Object) As Boolean
#If Not ImplTlsServer Then
    ErrRaise vbObjectError, , ERR_NO_SERVER_COMPILED
#Else
    Dim uEmpty          As UcsTlsContext
    
    On Error GoTo EH
    If Not pvCryptoInit() Then
        GoTo QH
    End If
    With uEmpty
        pvTlsClearLastError uEmpty
        .IsServer = True
        .State = ucsTlsStateExpectClientHello
        .RemoteHostName = RemoteHostName
        .LocalFeatures = LocalFeatures
        Set .LocalCertificates = Certificates
        Set .LocalPrivateKey = PrivateKey
        .AlpnProtocols = AlpnProtocols
        .CertCallback = ObjPtr(CertCallback)
        #If ImplCaptureTraffic <> 0 Then
            Set .TrafficDump = New Collection
        #End If
    End With
    uCtx = uEmpty
    '--- success
    TlsInitServer = True
QH:
    Exit Function
EH:
    pvTlsSetLastError uCtx, Err.Number, Err.Source, Err.Description
    Resume QH
#End If
End Function

Public Function TlsTerminate(uCtx As UcsTlsContext)
    uCtx.State = ucsTlsStateClosed
End Function

Public Function TlsHandshake(uCtx As UcsTlsContext, baInput() As Byte, ByVal lSize As Long, baOutput() As Byte, lOutputPos As Long) As Boolean
    Const FUNC_NAME     As String = "TlsHandshake"
    
    On Error GoTo EH
    With uCtx
        If .State = ucsTlsStateClosed Then
            pvTlsSetLastError uCtx, vbObjectError, MODULE_NAME & "." & FUNC_NAME, ERR_CONNECTION_CLOSED
            Exit Function
        End If
        pvTlsClearLastError uCtx
        '--- swap-in
        pvArraySwap .SendBuffer.Data, .SendBuffer.Size, baOutput, lOutputPos
        If .State = ucsTlsStateHandshakeStart Then
            pvTlsBuildClientHello uCtx, .SendBuffer
            .State = ucsTlsStateExpectServerHello
        Else
            If lSize < 0 Then
                lSize = pvArraySize(baInput)
            End If
            #If (ImplCaptureTraffic And 1) <> 0 Then
                If lSize <> 0 Then
                    .TrafficDump.Add FUNC_NAME & ".Input" & vbCrLf & TlsDesignDumpArray(baInput, Size:=lSize)
                End If
            #End If
            If Not pvTlsParsePayload(uCtx, baInput, lSize, .LastError, .LastAlertCode) Then
                pvTlsSetLastError uCtx, vbObjectError, MODULE_NAME & "." & FUNC_NAME, .LastError, .LastAlertCode
                '--- treat as warnings
                If .LastAlertCode = uscTlsAlertCertificateUnknown Or .LastAlertCode = uscTlsAlertBadCertificate Then
                    TlsHandshake = True
                End If
                GoTo QH
            End If
        End If
        '--- success
        TlsHandshake = True
QH:
        '--- swap-out
        pvArraySwap baOutput, lOutputPos, .SendBuffer.Data, .SendBuffer.Size
        pvArrayWriteEOF baOutput, lOutputPos
        #If (ImplCaptureTraffic And 1) <> 0 Then
            If lOutputPos <> 0 Then
                .TrafficDump.Add FUNC_NAME & ".Output" & vbCrLf & TlsDesignDumpArray(baOutput, Size:=lOutputPos)
            End If
        #End If
    End With
    Exit Function
EH:
    pvTlsSetLastError uCtx, Err.Number, Err.Source, Err.Description
    Resume QH
End Function

Public Function TlsReceive(uCtx As UcsTlsContext, baInput() As Byte, ByVal lSize As Long, baPlainText() As Byte, lPos As Long, baOutput() As Byte, lOutputPos As Long) As Boolean
    Const FUNC_NAME     As String = "TlsReceive"
    
    On Error GoTo EH
    With uCtx
        If lSize < 0 Then
            lSize = pvArraySize(baInput)
        End If
        #If (ImplCaptureTraffic And 1) <> 0 Then
            If lSize <> 0 Then
                .TrafficDump.Add FUNC_NAME & ".Input (undecrypted)" & vbCrLf & TlsDesignDumpArray(baInput, Size:=lSize)
            End If
        #End If
        If lSize = 0 Then
            '--- flush
            If .DecrBuffer.Size > 0 Then
                If lPos = 0 Then
                    pvArraySwap .DecrBuffer.Data, .DecrBuffer.Size, baPlainText, lPos
                Else
                    lPos = pvArrayWriteBlob(baPlainText, lPos, VarPtr(.DecrBuffer.Data(0)), .DecrBuffer.Size)
                    .DecrBuffer.Size = 0
                End If
                Call pvArrayWriteEOF(baPlainText, lPos)
            End If
            '--- success
            TlsReceive = True
            Exit Function
        End If
        If .State = ucsTlsStateClosed Then
            pvTlsSetLastError uCtx, vbObjectError, MODULE_NAME & "." & FUNC_NAME, ERR_CONNECTION_CLOSED
            Exit Function
        End If
        pvTlsClearLastError uCtx
        '--- swap-in
        pvArraySwap .DecrBuffer.Data, .DecrBuffer.Size, baPlainText, lPos
        pvArraySwap .SendBuffer.Data, .SendBuffer.Size, baOutput, lOutputPos
        If Not pvTlsParsePayload(uCtx, baInput, lSize, .LastError, .LastAlertCode) Then
            pvTlsSetLastError uCtx, vbObjectError, MODULE_NAME & "." & FUNC_NAME, .LastError, .LastAlertCode
            GoTo QH
        End If
        '--- success
        TlsReceive = True
QH:
        '--- swap-out
        pvArraySwap baPlainText, lPos, .DecrBuffer.Data, .DecrBuffer.Size
        pvArrayWriteEOF baPlainText, lPos
        pvArraySwap baOutput, lOutputPos, .SendBuffer.Data, .SendBuffer.Size
        pvArrayWriteEOF baOutput, lOutputPos
        #If (ImplCaptureTraffic And 1) <> 0 Then
            If lOutputPos <> 0 Then
                .TrafficDump.Add FUNC_NAME & ".Output (encrypted)" & vbCrLf & TlsDesignDumpArray(baOutput, Size:=lOutputPos)
            End If
        #End If
    End With
    Exit Function
EH:
    pvTlsSetLastError uCtx, Err.Number, Err.Source, Err.Description
    Resume QH
End Function

Public Function TlsSend(uCtx As UcsTlsContext, baPlainText() As Byte, ByVal lSize As Long, baOutput() As Byte, lOutputPos As Long) As Boolean
    Const FUNC_NAME     As String = "TlsSend"
    Dim lPos            As Long
    
    On Error GoTo EH
    With uCtx
        If lSize < 0 Then
            lSize = pvArraySize(baPlainText)
        End If
        If .State = ucsTlsStateClosed Then
            pvTlsSetLastError uCtx, vbObjectError, MODULE_NAME & "." & FUNC_NAME, ERR_CONNECTION_CLOSED
            Exit Function
        End If
        pvTlsClearLastError uCtx
        '--- swap-in
        pvArraySwap .SendBuffer.Data, .SendBuffer.Size, baOutput, lOutputPos
        Do While lPos < lSize
            pvTlsBuildApplicationData uCtx, .SendBuffer, baPlainText, lPos, Clamp(lSize - lPos, 0, TLS_MAX_PLAINTEXT_RECORD_SIZE), TLS_CONTENT_TYPE_APPDATA
            lPos = lPos + TLS_MAX_PLAINTEXT_RECORD_SIZE
        Loop
        '--- success
        TlsSend = True
QH:
        '--- swap-out
        pvArraySwap baOutput, lOutputPos, .SendBuffer.Data, .SendBuffer.Size
        pvArrayWriteEOF baOutput, lOutputPos
        #If (ImplCaptureTraffic And 1) <> 0 Then
            If lOutputPos <> 0 Then
                .TrafficDump.Add FUNC_NAME & ".Output (encrypted)" & vbCrLf & TlsDesignDumpArray(baOutput, Size:=lOutputPos)
            End If
        #End If
    End With
    Exit Function
EH:
    pvTlsSetLastError uCtx, Err.Number, Err.Source, Err.Description
    Resume QH
End Function

Public Function TlsShutdown(uCtx As UcsTlsContext, baOutput() As Byte, lOutputPos As Long) As Boolean
    On Error GoTo EH
    With uCtx
        If .State = ucsTlsStateClosed Then
            Exit Function
        End If
        pvTlsClearLastError uCtx
        '--- swap-in
        pvArraySwap .SendBuffer.Data, .SendBuffer.Size, baOutput, lOutputPos
        pvTlsBuildAlert uCtx, .SendBuffer, uscTlsAlertCloseNotify, TLS_ALERT_LEVEL_WARNING
        .State = ucsTlsStateShutdown
        '--- success
        TlsShutdown = True
QH:
        '--- swap-out
        pvArraySwap baOutput, lOutputPos, .SendBuffer.Data, .SendBuffer.Size
        pvArrayWriteEOF baOutput, lOutputPos
    End With
    Exit Function
EH:
    pvTlsSetLastError uCtx, Err.Number, Err.Source, Err.Description
    Resume QH
End Function

Public Function TlsGetLastError(uCtx As UcsTlsContext, Optional LastErrNumber As Long, Optional LastErrSource As String) As String
    LastErrNumber = uCtx.LastErrNumber
    LastErrSource = uCtx.LastErrSource
    TlsGetLastError = uCtx.LastError
    If uCtx.LastAlertCode <> -1 And uCtx.LastAlertCode <> 0 Then
        TlsGetLastError = IIf(LenB(TlsGetLastError) <> 0, TlsGetLastError & ". ", vbNullString) & Replace(STR_FORMAT_ALERT, "%1", pvTlsGetLastAlert(uCtx))
        '--- warnings
        Select Case uCtx.LastAlertCode
        Case uscTlsAlertCloseNotify, uscTlsAlertUserCanceled, uscTlsAlertNoRenegotiation
            LastErrNumber = 0
        End Select
    End If
End Function

Private Function pvTlsGetLastAlert(uCtx As UcsTlsContext, Optional AlertCode As UcsTlsAlertDescriptionsEnum) As String
    Static vTexts       As Variant
    
    AlertCode = uCtx.LastAlertCode
    If AlertCode >= 0 Then
        If IsEmpty(vTexts) Then
            vTexts = SplitOrReindex(STR_VL_ALERTS, "|")
        End If
        If AlertCode <= UBound(vTexts) Then
            pvTlsGetLastAlert = vTexts(AlertCode)
        End If
        If LenB(pvTlsGetLastAlert) = 0 Then
            pvTlsGetLastAlert = Replace(STR_UNKNOWN, "%1", AlertCode)
        End If
    End If
End Function

Private Function pvTlsGetStateAsText(ByVal lState As Long) As String
    Static vTexts       As Variant
    
    If IsEmpty(vTexts) Then
        vTexts = SplitOrReindex(STR_VL_STATES, "|")
    End If
    If 0 <= lState And lState <= UBound(vTexts) Then
        pvTlsGetStateAsText = vTexts(lState)
    End If
    If LenB(pvTlsGetStateAsText) = 0 Then
        pvTlsGetStateAsText = Replace(STR_UNKNOWN, "%1", lState)
    End If
End Function

Private Function pvTlsGetMessageName(ByVal lMessageType As Long) As String
    Static vTexts       As Variant
    
    If IsEmpty(vTexts) Then
        vTexts = SplitOrReindex(STR_VL_MESSAGE_NAMES, "|")
    End If
    If 0 <= lMessageType And lMessageType <= UBound(vTexts) Then
        pvTlsGetMessageName = vTexts(lMessageType)
    End If
    If LenB(pvTlsGetMessageName) = 0 Then
        pvTlsGetMessageName = Replace(STR_UNKNOWN, "%1", lMessageType)
    Else
        pvTlsGetMessageName = pvTlsGetMessageName & " (" & lMessageType & ")"
    End If
End Function

Private Function pvTlsGetExtensionName(ByVal lExtType As Long) As String
    Static vTexts       As Variant
    
    If IsEmpty(vTexts) Then
        vTexts = SplitOrReindex(STR_VL_EXTENSION_NAMES, "|")
    End If
    If 0 <= lExtType And lExtType <= UBound(vTexts) Then
        pvTlsGetExtensionName = vTexts(lExtType)
    ElseIf lExtType = &HFF01& Then
        pvTlsGetExtensionName = "renegotiation_info"
    End If
    If LenB(pvTlsGetExtensionName) = 0 Then
        pvTlsGetExtensionName = Replace(STR_UNKNOWN, "%1", lExtType)
    Else
        pvTlsGetExtensionName = pvTlsGetExtensionName & " (" & lExtType & ")"
    End If
End Function

Private Sub pvTlsBuildClientHello(uCtx As UcsTlsContext, uOutput As UcsBuffer)
    Dim lMessagePos     As Long
    Dim vElem           As Variant
    Dim baTemp()        As Byte
    
    With uCtx
        If (.LocalFeatures And ucsTlsSupportTls13) <> 0 And .ExchGroup = 0 Then
            '--- populate preferred .ExchGroup and .LocalExchPublic
            If pvCryptoIsSupported(ucsTlsAlgoExchX25519) Then
                pvTlsSetupExchGroup uCtx, TLS_GROUP_X25519
            ElseIf pvCryptoIsSupported(ucsTlsAlgoExchSecp256r1) Then
                pvTlsSetupExchGroup uCtx, TLS_GROUP_SECP256R1
            ElseIf pvCryptoIsSupported(ucsTlsAlgoExchSecp384r1) Then
                pvTlsSetupExchGroup uCtx, TLS_GROUP_SECP384R1
            End If
        End If
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_HANDSHAKE, uCtx
            '--- Handshake Header
            lMessagePos = uOutput.Size
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_CLIENT_HELLO
            pvBufferWriteBlockStart uOutput, Size:=3
                pvBufferWriteLong uOutput, TLS_LOCAL_LEGACY_VERSION, Size:=2
                If pvArraySize(.LocalExchRandom) = 0 Then
                    pvTlsGetRandom .LocalExchRandom, TLS_HELLO_RANDOM_SIZE
                End If
                pvBufferWriteArray uOutput, .LocalExchRandom
                '--- Legacy Session ID
                pvBufferWriteBlockStart uOutput
                    If .HelloRetryRequest Then
                        pvBufferWriteArray uOutput, .RemoteSessionID
                    ElseIf pvArraySize(.LocalSessionID) = 0 And (.LocalFeatures And ucsTlsSupportTls12) <> 0 Then
                        '--- non-empty for TLS 1.2 compatibility
                        pvTlsGetRandom baTemp, TLS_HELLO_RANDOM_SIZE
                        pvBufferWriteArray uOutput, baTemp
                    Else
                        pvBufferWriteArray uOutput, .LocalSessionID
                    End If
                pvBufferWriteBlockEnd uOutput
                '--- Cipher Suites
                pvBufferWriteBlockStart uOutput, Size:=2
                    For Each vElem In pvTlsGetSortedCipherSuites(.LocalFeatures)
                        pvBufferWriteLong uOutput, vElem, Size:=2
                    Next
                pvBufferWriteBlockEnd uOutput
                '--- Legacy Compression Methods
                pvBufferWriteBlockStart uOutput
                    pvBufferWriteLong uOutput, TLS_COMPRESS_NULL
                pvBufferWriteBlockEnd uOutput
                '--- Extensions
                pvBufferWriteBlockStart uOutput, Size:=2
                    If LenB(.RemoteHostName) <> 0 And Not pvIsIpAddress(.RemoteHostName) Then
                        '--- Extension - Server Name
                        pvBufferWriteLong uOutput, TLS_EXTENSION_SERVER_NAME, Size:=2
                        pvBufferWriteBlockStart uOutput, Size:=2
                            pvBufferWriteBlockStart uOutput, Size:=2
                                pvBufferWriteLong uOutput, TLS_SERVER_NAME_TYPE_HOSTNAME '--- FQDN
                                pvBufferWriteBlockStart uOutput, Size:=2
                                    pvBufferWriteString uOutput, .RemoteHostName
                                pvBufferWriteBlockEnd uOutput
                            pvBufferWriteBlockEnd uOutput
                        pvBufferWriteBlockEnd uOutput
                    End If
                    If LenB(.AlpnProtocols) <> 0 Then
                        '--- Extension - ALPN
                        pvBufferWriteLong uOutput, TLS_EXTENSION_ALPN, Size:=2
                        pvBufferWriteBlockStart uOutput, Size:=2
                            pvBufferWriteBlockStart uOutput, Size:=2
                                For Each vElem In Split(.AlpnProtocols, "|")
                                    pvBufferWriteBlockStart uOutput
                                        pvBufferWriteString uOutput, Left$(vElem, 255)
                                    pvBufferWriteBlockEnd uOutput
                                Next
                            pvBufferWriteBlockEnd uOutput
                        pvBufferWriteBlockEnd uOutput
                    End If
                    '--- Extension - Supported Groups
                    pvBufferWriteLong uOutput, TLS_EXTENSION_SUPPORTED_GROUPS, Size:=2
                    pvBufferWriteBlockStart uOutput, Size:=2
                        pvBufferWriteBlockStart uOutput, Size:=2
                            If pvCryptoIsSupported(ucsTlsAlgoExchX25519) Then
                                pvBufferWriteLong uOutput, TLS_GROUP_X25519, Size:=2
                            End If
                            If pvCryptoIsSupported(ucsTlsAlgoExchSecp256r1) Then
                                pvBufferWriteLong uOutput, TLS_GROUP_SECP256R1, Size:=2
                            End If
                            If pvCryptoIsSupported(ucsTlsAlgoExchSecp384r1) Then
                                pvBufferWriteLong uOutput, TLS_GROUP_SECP384R1, Size:=2
                            End If
                        pvBufferWriteBlockEnd uOutput
                    pvBufferWriteBlockEnd uOutput
                    '--- Extension - OCSP Status Request
                    pvArrayByte baTemp, 0, TLS_EXTENSION_STATUS_REQUEST, 0, 5, 1, 0, 0, 0, 0
                    pvBufferWriteArray uOutput, baTemp
                    If (.LocalFeatures And ucsTlsSupportTls12) <> 0 Then
                        '--- Extension - EC Point Formats
                        pvArrayByte baTemp, 0, TLS_EXTENSION_EC_POINT_FORMAT, 0, 2, 1, 0
                        pvBufferWriteArray uOutput, baTemp      '--- uncompressed only
                        '--- Extension - Extended Master Secret
                        pvArrayByte baTemp, 0, TLS_EXTENSION_EXTENDED_MASTER_SECRET, 0, 0
                        pvBufferWriteArray uOutput, baTemp      '--- supported
                        '--- Extension - Encrypt-then-MAC
                        pvArrayByte baTemp, 0, TLS_EXTENSION_ENCRYPT_THEN_MAC, 0, 0
                        pvBufferWriteArray uOutput, baTemp      '--- supported
                        '--- Extension - Renegotiation Info
                        pvBufferWriteLong uOutput, TLS_EXTENSION_RENEGOTIATION_INFO, Size:=2
                        pvBufferWriteBlockStart uOutput, Size:=2
                            pvBufferWriteBlockStart uOutput
                                pvBufferWriteArray uOutput, .LocalLegacyVerifyData
                            pvBufferWriteBlockEnd uOutput
                        pvBufferWriteBlockEnd uOutput
                        '--- Extension - Session Ticket
                        pvBufferWriteLong uOutput, TLS_EXTENSION_SESSION_TICKET, Size:=2
                        pvBufferWriteBlockStart uOutput, Size:=2
                            pvBufferWriteLong uOutput, 0, Size:=4
                            pvBufferWriteBlockStart uOutput, Size:=2
                                pvBufferWriteArray uOutput, .LocalSessionTicket
                            pvBufferWriteBlockEnd uOutput
                        pvBufferWriteBlockEnd uOutput
                    End If
                    '--- Extension - Signature Algorithms
                    pvBufferWriteLong uOutput, TLS_EXTENSION_SIGNATURE_ALGORITHMS, Size:=2
                    pvBufferWriteBlockStart uOutput, Size:=2
                        pvBufferWriteBlockStart uOutput, Size:=2
                            If pvCryptoIsSupported(ucsTlsAlgoExchSecp256r1) Then
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_ECDSA_SECP256R1_SHA256, Size:=2
                            End If
                            If pvCryptoIsSupported(ucsTlsAlgoExchSecp384r1) Then
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_ECDSA_SECP384R1_SHA384, Size:=2
                            End If
                            If pvCryptoIsSupported(ucsTlsAlgoExchSecp521r1) Then
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_ECDSA_SECP521R1_SHA512, Size:=2
                            End If
                            If pvCryptoIsSupported(ucsTlsAlgoPaddingPss) Then
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PSS_RSAE_SHA256, Size:=2
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PSS_RSAE_SHA384, Size:=2
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PSS_RSAE_SHA512, Size:=2
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PSS_PSS_SHA256, Size:=2
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PSS_PSS_SHA384, Size:=2
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PSS_PSS_SHA512, Size:=2
                            End If
                            If pvCryptoIsSupported(ucsTlsAlgoPaddingPkcs) Then
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PKCS1_SHA224, Size:=2
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PKCS1_SHA256, Size:=2
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PKCS1_SHA384, Size:=2
                                pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PKCS1_SHA512, Size:=2
                            End If
                            '--- legacy SHA-1 based signatures
                            If pvCryptoIsSupported(ucsTlsAlgoDigestSha1) Then
                                If pvCryptoIsSupported(ucsTlsAlgoPaddingPkcs) Then
                                    pvBufferWriteLong uOutput, TLS_SIGNATURE_RSA_PKCS1_SHA1, Size:=2
                                End If
                                If pvCryptoIsSupported(ucsTlsAlgoExchSecp256r1) Or pvCryptoIsSupported(ucsTlsAlgoExchSecp384r1) Then
                                    pvBufferWriteLong uOutput, TLS_SIGNATURE_ECDSA_SHA1, Size:=2
                                End If
                            End If
                        pvBufferWriteBlockEnd uOutput
                    pvBufferWriteBlockEnd uOutput
                    If (.LocalFeatures And ucsTlsSupportTls13) <> 0 Then
                        '--- Extension - Post Handshake Auth
                        pvArrayByte baTemp, 0, TLS_EXTENSION_POST_HANDSHAKE_AUTH, 0, 0
                        pvBufferWriteArray uOutput, baTemp     '--- supported
                        '--- Extension - Key Share
                        pvBufferWriteLong uOutput, TLS_EXTENSION_KEY_SHARE, Size:=2
                        pvBufferWriteBlockStart uOutput, Size:=2
                            pvBufferWriteBlockStart uOutput, Size:=2
                                pvBufferWriteLong uOutput, .ExchGroup, Size:=2
                                pvBufferWriteBlockStart uOutput, Size:=2
                                    pvBufferWriteArray uOutput, .LocalExchPublic
                                pvBufferWriteBlockEnd uOutput
                            pvBufferWriteBlockEnd uOutput
                        pvBufferWriteBlockEnd uOutput
                        '--- Extension - Supported Versions
                        pvBufferWriteLong uOutput, TLS_EXTENSION_SUPPORTED_VERSIONS, Size:=2
                        pvBufferWriteBlockStart uOutput, Size:=2
                            pvBufferWriteBlockStart uOutput
                                pvBufferWriteLong uOutput, TLS_PROTOCOL_VERSION_TLS13, Size:=2
                                If (.LocalFeatures And ucsTlsSupportTls12) <> 0 Then
                                    pvBufferWriteLong uOutput, TLS_PROTOCOL_VERSION_TLS12, Size:=2
                                End If
                            pvBufferWriteBlockEnd uOutput
                        pvBufferWriteBlockEnd uOutput
                        If .HelloRetryRequest And SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_COOKIE) Then
                            '--- Extension - Cookie
                            pvBufferWriteLong uOutput, TLS_EXTENSION_COOKIE, Size:=2
                            pvBufferWriteBlockStart uOutput, Size:=2
                                pvBufferWriteBlockStart uOutput, Size:=2
                                    pvBufferWriteArray uOutput, .HelloRetryCookie
                                pvBufferWriteBlockEnd uOutput
                            pvBufferWriteBlockEnd uOutput
                        End If
                    End If
                pvBufferWriteBlockEnd uOutput
            pvBufferWriteBlockEnd uOutput
            pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
        pvBufferWriteRecordEnd uOutput, uCtx
    End With
QH:
End Sub

Private Sub pvTlsBuildClientLegacyKeyExchange(uCtx As UcsTlsContext, uOutput As UcsBuffer)
    Dim lMessagePos     As Long
    Dim baHandshakeHash() As Byte
    Dim baVerifyData()  As Byte
    Dim baSignature()   As Byte
    Dim lIdx            As Long
    Dim baCert()        As Byte
    
    With uCtx
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_HANDSHAKE, uCtx
            If .CertRequestSignatureScheme <> 0 Then
                '--- Client Certificate
                lMessagePos = uOutput.Size
                pvBufferWriteLong uOutput, TLS_HANDSHAKE_CERTIFICATE
                pvBufferWriteBlockStart uOutput, Size:=3
                    pvBufferWriteBlockStart uOutput, Size:=3
                        For lIdx = 1 To pvCollectionCount(.LocalCertificates)
                            pvBufferWriteBlockStart uOutput, Size:=3
                                baCert = .LocalCertificates.Item(lIdx)
                                pvBufferWriteArray uOutput, baCert
                            pvBufferWriteBlockEnd uOutput
                        Next
                    pvBufferWriteBlockEnd uOutput
                pvBufferWriteBlockEnd uOutput
                pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
            End If
            '--- Handshake Client Key Exchange
            lMessagePos = uOutput.Size
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_CLIENT_KEY_EXCHANGE
            pvBufferWriteBlockStart uOutput, Size:=3
                If pvArraySize(.LocalExchRsaEncrPriv) > 0 Then
                    pvBufferWriteBlockStart uOutput, Size:=2
                        pvBufferWriteArray uOutput, .LocalExchRsaEncrPriv
                    pvBufferWriteBlockEnd uOutput
                Else
                    pvBufferWriteBlockStart uOutput
                        pvBufferWriteArray uOutput, .LocalExchPublic
                    pvBufferWriteBlockEnd uOutput
                End If
            pvBufferWriteBlockEnd uOutput
            pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
            '--- note: get handshake hash early (before certificate verify)
            pvTlsDeriveLegacySecrets uCtx
            If .CertRequestSignatureScheme > 0 Then
                '--- Client Certificate Verify
                lMessagePos = uOutput.Size
                pvBufferWriteLong uOutput, TLS_HANDSHAKE_CERTIFICATE_VERIFY
                pvBufferWriteBlockStart uOutput, Size:=3
                    pvBufferWriteLong uOutput, .CertRequestSignatureScheme, Size:=2
                    pvBufferWriteBlockStart uOutput, Size:=2
                        pvArrayWriteEOF .HandshakeMessages.Data, .HandshakeMessages.Size
                        pvTlsSignatureSign baSignature, .LocalCertificates, .LocalPrivateKey, .CertRequestSignatureScheme, .HandshakeMessages.Data
                        pvBufferWriteArray uOutput, baSignature
                    pvBufferWriteBlockEnd uOutput
                pvBufferWriteBlockEnd uOutput
                pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
            End If
        pvBufferWriteRecordEnd uOutput, uCtx
        '--- Legacy Change Cipher Spec
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_CHANGE_CIPHER_SPEC, uCtx
            pvBufferWriteLong uOutput, 1
        pvBufferWriteRecordEnd uOutput, uCtx
        '--- commit next epoch local secrets
        .LocalMacKey = .LocalLegacyNextMacKey
        .LocalTrafficKey = .LocalLegacyNextTrafficKey
        .LocalTrafficIV = .LocalLegacyNextTrafficIV
        .LocalTrafficSeqNo = 0
        .LocalEncryptThenMac = (.MacSize > 0) And SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_ENCRYPT_THEN_MAC)
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_HANDSHAKE, uCtx
            '--- Client Handshake Finished
            lMessagePos = uOutput.Size
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_FINISHED
            pvBufferWriteBlockStart uOutput, Size:=3
                pvTlsGetHandshakeHash uCtx, baHandshakeHash
                pvTlsKdfLegacyPrf baVerifyData, .DigestAlgo, .MasterSecret, "client finished", baHandshakeHash, TLS_VERIFY_DATA_SIZE
                pvBufferWriteArray uOutput, baVerifyData
                '--- save for secure renegotiation check
                If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_RENEGOTIATION_INFO) Then
                    .LocalLegacyVerifyData = baVerifyData
                End If
            pvBufferWriteBlockEnd uOutput
            pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
        pvBufferWriteRecordEnd uOutput, uCtx
    End With
QH:
End Sub

Private Sub pvTlsBuildClientHandshakeFinished(uCtx As UcsTlsContext, uOutput As UcsBuffer)
    Dim lMessagePos     As Long
    Dim lIdx            As Long
    Dim baCert()        As Byte
    Dim baSignature()   As Byte
    Dim baHandshakeHash() As Byte
    Dim uVerify         As UcsBuffer
    Dim baTemp()        As Byte
    Dim baEmpty()       As Byte
    
    With uCtx
        If .CertRequestSignatureScheme <> 0 Then
            '--- Record Header
            pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_APPDATA, uCtx
                '--- Client Certificate
                lMessagePos = uOutput.Size
                pvBufferWriteLong uOutput, TLS_HANDSHAKE_CERTIFICATE
                pvBufferWriteBlockStart uOutput, Size:=3
                    '--- certificate request context
                    pvBufferWriteBlockStart uOutput
                        pvBufferWriteArray uOutput, .CertRequestContext
                    pvBufferWriteBlockEnd uOutput
                    pvBufferWriteBlockStart uOutput, Size:=3
                        For lIdx = 1 To pvCollectionCount(.LocalCertificates)
                            pvBufferWriteBlockStart uOutput, Size:=3
                                baCert = .LocalCertificates.Item(lIdx)
                                pvBufferWriteArray uOutput, baCert
                            pvBufferWriteBlockEnd uOutput
                            '--- certificate extensions
                            pvBufferWriteBlockStart uOutput, Size:=2
                                '--- empty
                            pvBufferWriteBlockEnd uOutput
                        Next
                    pvBufferWriteBlockEnd uOutput
                pvBufferWriteBlockEnd uOutput
                pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
                If .CertRequestSignatureScheme > 0 Then
                    '--- Client Certificate Verify
                    lMessagePos = uOutput.Size
                    pvBufferWriteLong uOutput, TLS_HANDSHAKE_CERTIFICATE_VERIFY
                    pvBufferWriteBlockStart uOutput, Size:=3
                        pvBufferWriteLong uOutput, .CertRequestSignatureScheme, Size:=2
                        pvBufferWriteBlockStart uOutput, Size:=2
                            pvTlsGetHandshakeHash uCtx, baHandshakeHash
                            pvBufferWriteString uVerify, Space$(64) & "TLS 1.3, client CertificateVerify" & Chr$(0)
                            pvBufferWriteArray uVerify, baHandshakeHash
                            pvBufferWriteEOF uVerify
                            pvTlsSignatureSign baSignature, .LocalCertificates, .LocalPrivateKey, .CertRequestSignatureScheme, uVerify.Data
                            pvBufferWriteArray uOutput, baSignature
                        pvBufferWriteBlockEnd uOutput
                    pvBufferWriteBlockEnd uOutput
                    pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
                End If
                '--- Record Type
                pvBufferWriteLong uOutput, TLS_CONTENT_TYPE_HANDSHAKE
            pvBufferWriteRecordEnd uOutput, uCtx
        End If
        '--- Legacy Change Cipher Spec
        pvArrayByte baTemp, TLS_CONTENT_TYPE_CHANGE_CIPHER_SPEC, TLS_RECORD_VERSION \ &H100, TLS_RECORD_VERSION, 0, 1, 1
        pvBufferWriteArray uOutput, baTemp
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_APPDATA, uCtx
            '--- Client Handshake Finished
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_FINISHED
            pvBufferWriteBlockStart uOutput, Size:=3
                pvTlsGetHandshakeHash uCtx, baHandshakeHash
                pvTlsHkdfExpandLabel baTemp, .DigestAlgo, .LocalTrafficSecret, "finished", baEmpty, .DigestSize
                pvTlsHkdfExtract uVerify.Data, .DigestAlgo, baTemp, baHandshakeHash
                pvBufferWriteArray uOutput, uVerify.Data
            pvBufferWriteBlockEnd uOutput
            '--- Record Type
            pvBufferWriteLong uOutput, TLS_CONTENT_TYPE_HANDSHAKE
        pvBufferWriteRecordEnd uOutput, uCtx
    End With
QH:
End Sub

Private Sub pvTlsBuildServerHello(uCtx As UcsTlsContext, uOutput As UcsBuffer)
    Dim lMessagePos     As Long
    Dim baTemp()        As Byte
    
    With uCtx
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_HANDSHAKE, uCtx
            '--- Handshake Header
            lMessagePos = uOutput.Size
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_SERVER_HELLO
            pvBufferWriteBlockStart uOutput, Size:=3
                pvBufferWriteLong uOutput, TLS_LOCAL_LEGACY_VERSION, Size:=2
                pvTlsGetRandom .LocalExchRandom, TLS_HELLO_RANDOM_SIZE
                If .HelloRetryRequest Then
                    If pvArraySize(m_baHelloRetryRandom) = 0 Then
                        pvTlsGetHelloRetryRandom m_baHelloRetryRandom
                    End If
                    pvBufferWriteArray uOutput, m_baHelloRetryRandom
                Else
                    If (.LocalFeatures And ucsTlsSupportTls13) <> 0 And .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                        '--- RFC 8446 section 4.1.3: downgrade protection sentinel for TLS 1.3-capable server negotiating TLS 1.2
                        pvArrayByte baTemp, &H44, &H4F, &H57, &H4E, &H47, &H52, &H44, &H1
                        Call CopyMemory(.LocalExchRandom(TLS_HELLO_RANDOM_SIZE - (UBound(baTemp) + 1)), baTemp(0), UBound(baTemp) + 1)
                    End If
                    pvBufferWriteArray uOutput, .LocalExchRandom
                End If
                '--- Legacy Session ID
                pvBufferWriteBlockStart uOutput
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                        pvBufferWriteArray uOutput, .RemoteSessionID
                    Else
                        pvBufferWriteArray uOutput, .LocalSessionID
                    End If
                pvBufferWriteBlockEnd uOutput
                '--- Cipher Suite
                pvBufferWriteLong uOutput, IIf(.HelloRetryRequest, .HelloRetryCipherSuite, .CipherSuite), Size:=2
                '--- Legacy Compression Method
                pvBufferWriteLong uOutput, TLS_COMPRESS_NULL
                '--- Extensions
                pvBufferWriteBlockStart uOutput, Size:=2
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                        '--- Extension - Key Share
                        If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_KEY_SHARE) Or .HelloRetryRequest Then
                            pvBufferWriteLong uOutput, TLS_EXTENSION_KEY_SHARE, Size:=2
                            pvBufferWriteBlockStart uOutput, Size:=2
                                If .HelloRetryRequest Then
                                    pvBufferWriteLong uOutput, .HelloRetryExchGroup, Size:=2
                                Else
                                    pvBufferWriteLong uOutput, .ExchGroup, Size:=2
                                    pvBufferWriteBlockStart uOutput, Size:=2
                                        pvBufferWriteArray uOutput, .LocalExchPublic
                                    pvBufferWriteBlockEnd uOutput
                                End If
                            pvBufferWriteBlockEnd uOutput
                        End If
                        '--- Extension - Supported Versions
                        If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_SUPPORTED_VERSIONS) Or .HelloRetryRequest Then
                            pvBufferWriteLong uOutput, TLS_EXTENSION_SUPPORTED_VERSIONS, Size:=2
                            pvBufferWriteBlockStart uOutput, Size:=2
                                pvBufferWriteLong uOutput, TLS_PROTOCOL_VERSION_TLS13, Size:=2
                            pvBufferWriteBlockEnd uOutput
                        End If
                        If .HelloRetryRequest And pvArraySize(.HelloRetryCookie) > 0 Then
                            '--- Extension - HRR Cookie
                            pvBufferWriteLong uOutput, TLS_EXTENSION_COOKIE, Size:=2
                            pvBufferWriteBlockStart uOutput, Size:=2
                                pvBufferWriteBlockStart uOutput, Size:=2
                                    pvBufferWriteArray uOutput, .HelloRetryCookie
                                pvBufferWriteBlockEnd uOutput
                            pvBufferWriteBlockEnd uOutput
                        End If
                    End If
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                        If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_EXTENDED_MASTER_SECRET) Then
                            pvArrayByte baTemp, 0, TLS_EXTENSION_EXTENDED_MASTER_SECRET, 0, 0
                            pvBufferWriteArray uOutput, baTemp      '--- supported
                        End If
                        If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_ENCRYPT_THEN_MAC) Then
                            pvArrayByte baTemp, 0, TLS_EXTENSION_ENCRYPT_THEN_MAC, 0, 0
                            pvBufferWriteArray uOutput, baTemp      '--- supported
                        End If
                        If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_EC_POINT_FORMAT) Then
                            pvArrayByte baTemp, 0, TLS_EXTENSION_EC_POINT_FORMAT, 0, 2, 1, 0
                            pvBufferWriteArray uOutput, baTemp      '--- uncompressed only
                        End If
                        If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_RENEGOTIATION_INFO) Then
                            pvBufferWriteLong uOutput, TLS_EXTENSION_RENEGOTIATION_INFO, Size:=2
                            pvBufferWriteBlockStart uOutput, Size:=2
                                pvBufferWriteBlockStart uOutput
                                    pvBufferWriteArray uOutput, .RemoteLegacyVerifyData
                                    pvBufferWriteArray uOutput, .LocalLegacyVerifyData
                                pvBufferWriteBlockEnd uOutput
                            pvBufferWriteBlockEnd uOutput
                        End If
                        If LenB(.AlpnNegotiated) <> 0 Then
                            pvBufferWriteLong uOutput, TLS_EXTENSION_ALPN, Size:=2
                            pvBufferWriteBlockStart uOutput, Size:=2
                                pvBufferWriteBlockStart uOutput, Size:=2
                                    pvBufferWriteBlockStart uOutput
                                        pvBufferWriteString uOutput, .AlpnNegotiated
                                    pvBufferWriteBlockEnd uOutput
                                pvBufferWriteBlockEnd uOutput
                            pvBufferWriteBlockEnd uOutput
                        End If
                    End If
                pvBufferWriteBlockEnd uOutput
            pvBufferWriteBlockEnd uOutput
            pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
        pvBufferWriteRecordEnd uOutput, uCtx
        If (.HelloRetryRequest Or .HelloRetryCipherSuite = 0) And .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
            '--- Legacy Change Cipher Spec
            pvArrayByte baTemp, TLS_CONTENT_TYPE_CHANGE_CIPHER_SPEC, TLS_RECORD_VERSION \ &H100, TLS_RECORD_VERSION, 0, 1, 1
            pvBufferWriteArray uOutput, baTemp
        End If
    End With
End Sub

Private Sub pvTlsBuildServerLegacyKeyExchange(uCtx As UcsTlsContext, uOutput As UcsBuffer)
    Dim lMessagePos     As Long
    Dim baSignature()   As Byte
    Dim lIdx            As Long
    Dim baCert()        As Byte
    Dim uVerify         As UcsBuffer
    Dim lSignPos        As Long
    Dim lSignSize       As Long
    
    With uCtx
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_HANDSHAKE, uCtx
            '--- Server Certificate
            lMessagePos = uOutput.Size
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_CERTIFICATE
            pvBufferWriteBlockStart uOutput, Size:=3
                pvBufferWriteBlockStart uOutput, Size:=3
                    For lIdx = 1 To pvCollectionCount(.LocalCertificates)
                        pvBufferWriteBlockStart uOutput, Size:=3
                            baCert = .LocalCertificates.Item(lIdx)
                            pvBufferWriteArray uOutput, baCert
                        pvBufferWriteBlockEnd uOutput
                    Next
                pvBufferWriteBlockEnd uOutput
            pvBufferWriteBlockEnd uOutput
            pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
        pvBufferWriteRecordEnd uOutput, uCtx
        If Not .UseRsaKeyTransport Then
            '--- Record Header
            pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_HANDSHAKE, uCtx
                '--- Server Key Exchange
                lMessagePos = uOutput.Size
                pvBufferWriteLong uOutput, TLS_HANDSHAKE_SERVER_KEY_EXCHANGE
                pvBufferWriteBlockStart uOutput, Size:=3
                    '--- Curve Info
                    lSignPos = uOutput.Size
                    pvBufferWriteLong uOutput, 3, Size:=1 '--- 3 = named_curve
                    pvBufferWriteLong uOutput, .ExchGroup, Size:=2
                    '--- Public Key
                    pvBufferWriteBlockStart uOutput
                        pvBufferWriteArray uOutput, .LocalExchPublic
                    pvBufferWriteBlockEnd uOutput
                    lSignSize = uOutput.Size - lSignPos
                    '--- Signature
                    pvBufferWriteArray uVerify, .RemoteExchRandom
                    pvBufferWriteArray uVerify, .LocalExchRandom
                    pvBufferWriteBlob uVerify, VarPtr(uOutput.Data(lSignPos)), lSignSize
                    pvBufferWriteEOF uVerify
                    pvTlsSignatureSign baSignature, .LocalCertificates, .LocalPrivateKey, .SignatureScheme, uVerify.Data
                    pvBufferWriteLong uOutput, .SignatureScheme, Size:=2
                    pvBufferWriteBlockStart uOutput, Size:=2
                        pvBufferWriteArray uOutput, baSignature
                    pvBufferWriteBlockEnd uOutput
                pvBufferWriteBlockEnd uOutput
                pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
            pvBufferWriteRecordEnd uOutput, uCtx
        End If
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_HANDSHAKE, uCtx
            '--- Server Hello Done
            lMessagePos = uOutput.Size
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_SERVER_HELLO_DONE
            pvBufferWriteBlockStart uOutput, Size:=3
            pvBufferWriteBlockEnd uOutput
            pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
        pvBufferWriteRecordEnd uOutput, uCtx
    End With
End Sub

Private Sub pvTlsBuildServerHandshakeFinished(uCtx As UcsTlsContext, uOutput As UcsBuffer)
    Dim baHandshakeHash() As Byte
    Dim lMessagePos     As Long
    Dim uVerify         As UcsBuffer
    Dim lIdx            As Long
    Dim baCert()        As Byte
    Dim baSignature()   As Byte
    Dim baTemp()        As Byte
    Dim baEmpty()       As Byte
    
    With uCtx
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_APPDATA, uCtx
            '--- Server Encrypted Extensions
            lMessagePos = uOutput.Size
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_ENCRYPTED_EXTENSIONS
            pvBufferWriteBlockStart uOutput, Size:=3
                pvBufferWriteBlockStart uOutput, Size:=2
                    If LenB(.AlpnNegotiated) <> 0 Then
                        pvBufferWriteLong uOutput, TLS_EXTENSION_ALPN, Size:=2
                        pvBufferWriteBlockStart uOutput, Size:=2
                            pvBufferWriteBlockStart uOutput, Size:=2
                                pvBufferWriteBlockStart uOutput
                                    pvBufferWriteString uOutput, .AlpnNegotiated
                                pvBufferWriteBlockEnd uOutput
                            pvBufferWriteBlockEnd uOutput
                        pvBufferWriteBlockEnd uOutput
                    End If
                pvBufferWriteBlockEnd uOutput
            pvBufferWriteBlockEnd uOutput
            '--- Server Certificate
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_CERTIFICATE
            pvBufferWriteBlockStart uOutput, Size:=3
                '--- certificate request context
                pvBufferWriteBlockStart uOutput
                    '--- empty
                pvBufferWriteBlockEnd uOutput
                pvBufferWriteBlockStart uOutput, Size:=3
                    For lIdx = 1 To pvCollectionCount(.LocalCertificates)
                        pvBufferWriteBlockStart uOutput, Size:=3
                            baCert = .LocalCertificates.Item(lIdx)
                            pvBufferWriteArray uOutput, baCert
                        pvBufferWriteBlockEnd uOutput
                        '--- certificate extensions
                        pvBufferWriteBlockStart uOutput, Size:=2
                            '--- empty
                        pvBufferWriteBlockEnd uOutput
                    Next
                pvBufferWriteBlockEnd uOutput
            pvBufferWriteBlockEnd uOutput
            pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
            '--- Server Certificate Verify
            lMessagePos = uOutput.Size
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_CERTIFICATE_VERIFY
            pvBufferWriteBlockStart uOutput, Size:=3
                pvBufferWriteLong uOutput, .SignatureScheme, Size:=2
                pvBufferWriteBlockStart uOutput, Size:=2
                    pvTlsGetHandshakeHash uCtx, baHandshakeHash
                    pvBufferWriteString uVerify, Space$(64) & "TLS 1.3, server CertificateVerify" & Chr$(0)
                    pvBufferWriteArray uVerify, baHandshakeHash
                    pvBufferWriteEOF uVerify
                    pvTlsSignatureSign baSignature, .LocalCertificates, .LocalPrivateKey, .SignatureScheme, uVerify.Data
                    pvBufferWriteArray uOutput, baSignature
                pvBufferWriteBlockEnd uOutput
            pvBufferWriteBlockEnd uOutput
            pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
            '--- Server Handshake Finished
            lMessagePos = uOutput.Size
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_FINISHED
            pvBufferWriteBlockStart uOutput, Size:=3
                pvTlsGetHandshakeHash uCtx, baHandshakeHash
                pvTlsHkdfExpandLabel baTemp, .DigestAlgo, .LocalTrafficSecret, "finished", baEmpty, .DigestSize
                pvTlsHkdfExtract uVerify.Data, .DigestAlgo, baTemp, baHandshakeHash
                pvBufferWriteArray uOutput, uVerify.Data
            pvBufferWriteBlockEnd uOutput
            pvTlsAppendHandshakeHash uCtx, uOutput.Data, lMessagePos, uOutput.Size - lMessagePos
            '--- Record Type
            pvBufferWriteLong uOutput, TLS_CONTENT_TYPE_HANDSHAKE
        pvBufferWriteRecordEnd uOutput, uCtx
    End With
End Sub

Private Sub pvTlsBuildServerLegacyFinished(uCtx As UcsTlsContext, uOutput As UcsBuffer)
    Dim baHandshakeHash() As Byte
    Dim uVerify         As UcsBuffer
    
    With uCtx
        '--- Change Cipher Spec
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_CHANGE_CIPHER_SPEC, uCtx
            pvBufferWriteLong uOutput, 1
        pvBufferWriteRecordEnd uOutput, uCtx
        '--- commit next epoch local secrets
        .LocalMacKey = .LocalLegacyNextMacKey
        .LocalTrafficKey = .LocalLegacyNextTrafficKey
        .LocalTrafficIV = .LocalLegacyNextTrafficIV
        .LocalTrafficSeqNo = 0
        .LocalEncryptThenMac = (.MacSize > 0) And SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_ENCRYPT_THEN_MAC)
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_HANDSHAKE, uCtx
            '--- Server Handshake Finished
            pvBufferWriteLong uOutput, TLS_HANDSHAKE_FINISHED
            pvBufferWriteBlockStart uOutput, Size:=3
                pvTlsGetHandshakeHash uCtx, baHandshakeHash
                pvTlsKdfLegacyPrf uVerify.Data, .DigestAlgo, .MasterSecret, "server finished", baHandshakeHash, TLS_VERIFY_DATA_SIZE
                If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_RENEGOTIATION_INFO) Then
                    .LocalLegacyVerifyData = uVerify.Data
                End If
                pvBufferWriteArray uOutput, uVerify.Data
            pvBufferWriteBlockEnd uOutput
        pvBufferWriteRecordEnd uOutput, uCtx
    End With
End Sub

Private Sub pvTlsBuildApplicationData(uCtx As UcsTlsContext, uOutput As UcsBuffer, baData() As Byte, ByVal lPos As Long, ByVal lSize As Long, ByVal lContentType As Long)
    With uCtx
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_APPDATA, uCtx
            If lSize > 0 Then
                pvBufferWriteBlob uOutput, VarPtr(baData(lPos)), lSize
            End If
            If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                '--- Record Type
                pvBufferWriteLong uOutput, lContentType
            End If
        pvBufferWriteRecordEnd uOutput, uCtx
    End With
End Sub

Private Sub pvTlsBuildAlert(uCtx As UcsTlsContext, uOutput As UcsBuffer, ByVal eAlertDesc As UcsTlsAlertDescriptionsEnum, ByVal lAlertLevel As Long)
    Dim baHandshakeHash() As Byte
    Dim baTemp()        As Byte
    
    With uCtx
#If ImplTlsServer Then
        If .State = ucsTlsStateExpectClientFinished And .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
            '--- alerts must be protected with application data traffic secrets (not handshake)
            .State = ucsTlsStatePostHandshake
            pvTlsGetHandshakeHash uCtx, baHandshakeHash
            pvTlsDeriveApplicationSecrets uCtx, baHandshakeHash
        End If
#End If
        If .State = ucsTlsStatePostHandshake And .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
            If pvArraySize(.LocalTrafficKey) > 0 And .LocalTrafficSeqNo = -1 Then
                GoTo QH
            End If
            '--- for TLS 1.3 -> tunnel alert through application data traffic protection
            pvArrayByte baTemp, lAlertLevel, eAlertDesc
            pvTlsBuildApplicationData uCtx, uOutput, baTemp, 0, UBound(baTemp) + 1, TLS_CONTENT_TYPE_ALERT
            GoTo QH
        End If
        If pvArraySize(.LocalTrafficKey) > 0 And .LocalTrafficSeqNo = -1 Then
            GoTo QH
        End If
        '--- Record Header
        pvBufferWriteRecordStart uOutput, TLS_CONTENT_TYPE_ALERT, uCtx
            pvBufferWriteLong uOutput, lAlertLevel
            pvBufferWriteLong uOutput, eAlertDesc
        pvBufferWriteRecordEnd uOutput, uCtx
    End With
QH:
End Sub

Private Function pvTlsParsePayload(uCtx As UcsTlsContext, baInput() As Byte, lSize As Long, sError As String, eAlertCode As UcsTlsAlertDescriptionsEnum) As Boolean
    Dim lNewSize        As Long
    
    On Error GoTo EH
    If lSize > 0 Then
    With uCtx
        pvBufferWriteBlob .RecvBuffer, VarPtr(baInput(0)), lSize
        If Not pvTlsParseRecord(uCtx, .RecvBuffer, sError, eAlertCode) Then
            GoTo QH
        End If
        lNewSize = .RecvBuffer.Size - .RecvBuffer.Pos
        If lNewSize > 0 Then
            Debug.Assert pvArraySize(.RecvBuffer.Data) >= .RecvBuffer.Pos + lNewSize
            Call CopyMemory(.RecvBuffer.Data(0), .RecvBuffer.Data(.RecvBuffer.Pos), lNewSize)
        End If
        .RecvBuffer.Pos = 0
        .RecvBuffer.Size = IIf(lNewSize > 0, lNewSize, 0)
    End With
    End If
    '--- success
    pvTlsParsePayload = True
QH:
    Exit Function
EH:
    sError = Err.Description & " [" & Err.Source & "]"
    eAlertCode = uscTlsAlertInternalError
    Resume QH
End Function

Private Function pvTlsParseRecord(uCtx As UcsTlsContext, uInput As UcsBuffer, sError As String, eAlertCode As UcsTlsAlertDescriptionsEnum) As Boolean
    Const FUNC_NAME     As String = "pvTlsParseRecord"
    Dim lRecordPos      As Long
    Dim lRecordSize     As Long
    Dim lRecordType     As Long
    Dim lRecordProtocol As Long
    Dim baRemoteIV()    As Byte
    Dim lEnd            As Long
    Dim uAad            As UcsBuffer
    Dim bResult         As Boolean
    Dim baHmac()        As Byte
    Dim lPadding        As Long
    Dim lIdx            As Long
    Dim lBad            As Long
    Dim lPos            As Long
    Static baDummy(0 To 255) As Byte

    On Error GoTo EH
    With uCtx
    Do While uInput.Pos + 4 < uInput.Size
        lRecordPos = uInput.Pos
        pvBufferReadLong uInput, lRecordType
        If lRecordType < TLS_CONTENT_TYPE_CHANGE_CIPHER_SPEC Or lRecordType > TLS_CONTENT_TYPE_APPDATA Then
            GoTo UnexpectedRecordType
        End If
        pvBufferReadLong uInput, lRecordProtocol, Size:=2
        pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lRecordSize
            If uInput.Pos + lRecordSize > uInput.Size Then
                '--- back off and bail out early
                uInput.Stack.Remove 1
                uInput.Pos = lRecordPos
                Exit Do
            End If
            '--- try to decrypt record
            If pvArraySize(.RemoteTrafficKey) > 0 Then
                If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 And .State < ucsTlsStatePostHandshake Then
                    If lRecordType = TLS_CONTENT_TYPE_CHANGE_CIPHER_SPEC And lRecordSize = 1 And .RemoteCcsCount = 0 Then
                        GoTo Unencrypted
                    ElseIf lRecordType = TLS_CONTENT_TYPE_ALERT And lRecordSize = 2 Then
                        If uInput.Data(uInput.Pos) = TLS_ALERT_LEVEL_FATAL Then
                            GoTo Unencrypted
                        End If
                    End If
                End If
                If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 And lRecordType <> TLS_CONTENT_TYPE_APPDATA Then
                    GoTo UnexpectedRecordType
                End If
                '--- check ciphertext size
                If lRecordSize > TLS_MAX_ENCRYPTED_RECORD_SIZE + .MacSize + .IvExplicitSize Then
                    GoTo RecordOverflow
                End If
                If lRecordSize < .TagSize + .MacSize + .IvExplicitSize + IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13, 1, IIf(.MacSize > 0, IIf(.RemoteEncryptThenMac, .IvSize, 1), 0)) Then
                    GoTo RecordMacFailed
                End If
                If .RemoteTrafficSeqNo = -1 Then
                    GoTo RecordOverflow
                End If
                lEnd = uInput.Pos + lRecordSize - .TagSize
                bResult = False
                pvArrayXor baRemoteIV, .RemoteTrafficIV, .RemoteTrafficSeqNo
                If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                    bResult = pvTlsBulkDecrypt(.BulkAlgo, baRemoteIV, .RemoteTrafficKey, uInput.Data, lRecordPos, TLS_AAD_SIZE, uInput.Data, uInput.Pos, lRecordSize)
                ElseIf .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                    If .IvExplicitSize > 0 Then '--- AES in TLS 1.2
                        pvArrayWriteBlob baRemoteIV, .IvSize - .IvExplicitSize, VarPtr(uInput.Data(uInput.Pos)), .IvExplicitSize
                        uInput.Pos = uInput.Pos + .IvExplicitSize
                    End If
                    uAad.Size = 0
                    pvBufferWriteLong uAad, 0, Size:=4
                    pvBufferWriteLong uAad, .RemoteTrafficSeqNo, Size:=4
                    pvBufferWriteBlob uAad, VarPtr(uInput.Data(lRecordPos)), 3
                    If Not .RemoteEncryptThenMac Then
                        pvBufferWriteLong uAad, lEnd - uInput.Pos, Size:=2
                        Debug.Assert uAad.Size = TLS_LEGACY_AAD_SIZE
                    Else
                        lEnd = lEnd - .MacSize
                        '--- prepare encrypted data for MAC
                        pvBufferWriteLong uAad, lEnd - uInput.Pos + .IvExplicitSize, Size:=2
                        pvBufferWriteBlob uAad, VarPtr(uInput.Data(uInput.Pos - .IvExplicitSize)), lEnd - uInput.Pos + .IvExplicitSize
                    End If
                    bResult = pvTlsBulkDecrypt(.BulkAlgo, baRemoteIV, .RemoteTrafficKey, uAad.Data, 0, uAad.Size, uInput.Data, uInput.Pos, lEnd - uInput.Pos + .TagSize)
                End If
                If Not bResult Then
                    GoTo DecryptionFailed
                End If
                #If (ImplCaptureTraffic And 1) <> 0 Then
                    If lEnd - uInput.Pos <> 0 Then
                        .TrafficDump.Add FUNC_NAME & ".Input (decrypted)" & vbCrLf & TlsDesignDumpArray(uInput.Data, lRecordPos, lEnd - lRecordPos)
                    End If
                #End If
                .RemoteTrafficSeqNo = UnsignedAdd(.RemoteTrafficSeqNo, 1)
                If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                    If lEnd - uInput.Pos > TLS_MAX_PLAINTEXT_RECORD_SIZE + 1 Then
                        GoTo RecordOverflow
                    End If
                    If lEnd <= uInput.Pos Then
                        GoTo UnexpectedRecordType
                    End If
                    '--- trim zero padding at the end of decrypted record
                    Do While lEnd > uInput.Pos
                        lEnd = lEnd - 1
                        If uInput.Data(lEnd) <> 0 Then
                            Exit Do
                        End If
                    Loop
                    lRecordType = uInput.Data(lEnd)
                    If lRecordType = 0 Or lRecordType = TLS_CONTENT_TYPE_CHANGE_CIPHER_SPEC Then
                        GoTo UnexpectedRecordType
                    End If
                ElseIf .MacSize > 0 Then
                    lBad = 0
                    If Not .RemoteEncryptThenMac Then
                        lPadding = uInput.Data(lEnd - 1)
                        If lEnd - (lPadding + 1) - .MacSize < uInput.Pos Then
                            lPadding = 0
                            lBad = 1
                            If lEnd - 1 - .MacSize < uInput.Pos Then
                                GoTo RecordMacFailed
                            End If
                        End If
                        For lIdx = 1 To 256
                            lPos = lEnd - 1 - lIdx
                            If lPos < uInput.Pos Then
                                lPos = uInput.Pos
                            End If
                            lBad = lBad Or ((uInput.Data(lPos) Xor lPadding) And CLng(lIdx <= lPadding))
                        Next
                        lEnd = lEnd - (lPadding + 1) - .MacSize
                        uAad.Size = uAad.Size - 2
                        pvBufferWriteLong uAad, lEnd - uInput.Pos, Size:=2
                        pvBufferWriteBlob uAad, VarPtr(uInput.Data(uInput.Pos)), lEnd - uInput.Pos
                    End If
                    pvTlsGetHmac baHmac, .MacAlgo, .RemoteMacKey, uAad.Data, 0, uAad.Size
                    If Not .RemoteEncryptThenMac Then
                        '--- Lucky 13 mitigation: equalize hash compression block count across all padding lengths
                        lPos = IIf(.MacAlgo = ucsTlsAlgoDigestSha384, LNG_SHA384_BLOCKSZ, LNG_SHA1_BLOCKSZ)
                        lIdx = IIf(.MacAlgo = ucsTlsAlgoDigestSha384, 17, 9)
                        lPos = ((uAad.Size + lPadding + lIdx + lPos - 1) \ lPos - (uAad.Size + lIdx + lPos - 1) \ lPos) * lPos
                        pvTlsGetHash baRemoteIV, .MacAlgo, baDummy, 0, lPos
                    End If
                    pvArrayAllocate baRemoteIV, .MacSize, FUNC_NAME & ".baRemoteIV"
                    Call CopyMemory(baRemoteIV(0), ByVal VarPtr(uInput.Data(lEnd)), .MacSize)
                    If Not pvArrayEqual(baHmac, baRemoteIV) Then
                        lBad = 1
                    End If
                    If lBad <> 0 Then
                        GoTo RecordMacFailed
                    End If
                    If .RemoteEncryptThenMac Then
                        '--- remove padding from decrypted data
                        lPadding = uInput.Data(lEnd - 1)
                        If lEnd - (lPadding + 1) < uInput.Pos Then
                            GoTo RecordMacFailed
                        End If
                        For lIdx = 2 To lPadding + 1
                            If uInput.Data(lEnd - lIdx) <> lPadding Then
                                GoTo RecordMacFailed
                            End If
                        Next
                        lEnd = lEnd - (lPadding + 1)
                    End If
                End If
            Else
Unencrypted:
                lEnd = uInput.Pos + lRecordSize
            End If
            '--- check plaintext size
            If lEnd - uInput.Pos > TLS_MAX_PLAINTEXT_RECORD_SIZE Then
                GoTo RecordOverflow
            End If
            Select Case lRecordType
            Case TLS_CONTENT_TYPE_CHANGE_CIPHER_SPEC
                .RemoteAlertCount = 0
                If uInput.Pos + 1 <> lEnd Then
                    GoTo UnexpectedRecordSize
                End If
                If uInput.Data(uInput.Pos) <> 1 Then
                    GoTo UnexpectedRecordType
                End If
                If .State = ucsTlsStatePostHandshake Or .MessBuffer.Size > 0 Then
                    GoTo UnexpectedRecordType
                End If
                If .State = ucsTlsStateExpectServerHello And Not .HelloRetryRequest Then
                    GoTo UnexpectedRecordType
                End If
                #If ImplTlsServer Then
                    If .State = ucsTlsStateExpectClientHello And Not .HelloRetryRequest Then
                        GoTo UnexpectedRecordType
                    End If
                #End If
                If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 And .RemoteCcsCount > 0 Then
                    GoTo UnexpectedRecordType
                End If
                .RemoteCcsCount = .RemoteCcsCount + 1
                If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                    If pvArraySize(.RemoteLegacyNextTrafficKey) = 0 Then
                        GoTo UnexpectedRecordType
                    End If
                    '--- commit next epoch remote secrets
                    .RemoteMacKey = .RemoteLegacyNextMacKey
                    .RemoteTrafficKey = .RemoteLegacyNextTrafficKey
                    .RemoteTrafficIV = .RemoteLegacyNextTrafficIV
                    .RemoteTrafficSeqNo = 0
                    .RemoteEncryptThenMac = (.MacSize > 0) And SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_ENCRYPT_THEN_MAC)
                    Erase .RemoteLegacyNextTrafficKey
                End If
            Case TLS_CONTENT_TYPE_ALERT
                If uInput.Pos + 2 <> lEnd Then
                    GoTo UnexpectedRecordSize
                End If
                Select Case uInput.Data(uInput.Pos)
                Case TLS_ALERT_LEVEL_FATAL
                    sError = ERR_FATAL_ALERT
                    eAlertCode = uInput.Data(uInput.Pos + 1)
                    GoTo QH
                Case TLS_ALERT_LEVEL_WARNING
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 And .MessBuffer.Size > 0 Then
                        GoTo UnexpectedRecordType
                    End If
                    .LastAlertCode = uInput.Data(uInput.Pos + 1)
                    #If ImplUseDebugLog Then
                        DebugLog MODULE_NAME, FUNC_NAME, pvTlsGetLastAlert(uCtx) & " (TLS_ALERT_LEVEL_WARNING)"
                    #End If
                    If .LastAlertCode = uscTlsAlertCloseNotify Then
                        If .State <> ucsTlsStateShutdown And .State <> ucsTlsStateClosed Then
                            pvTlsBuildAlert uCtx, .SendBuffer, uscTlsAlertCloseNotify, TLS_ALERT_LEVEL_WARNING
                        End If
                        .State = ucsTlsStateClosed
                    Else
                        If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 And .LastAlertCode <> uscTlsAlertUserCanceled Then
                            GoTo UnexpectedRecordType
                        End If
                        .RemoteAlertCount = .RemoteAlertCount + 1
                        If .RemoteAlertCount > 4 Then
                            GoTo UnexpectedRecordType
                        End If
                    End If
                End Select
            Case TLS_CONTENT_TYPE_HANDSHAKE
                .RemoteAlertCount = 0
                If uInput.Pos = lEnd Then
                    GoTo UnexpectedRecordSize
                End If
                If .MessBuffer.Size > 0 Then
                    If .MessBuffer.Size + (lEnd - uInput.Pos) > TLS_MAX_HANDSHAKE_SIZE Then
                        GoTo RecordOverflow
                    End If
                    pvBufferWriteBlob .MessBuffer, VarPtr(uInput.Data(uInput.Pos)), lEnd - uInput.Pos
                    If Not pvTlsParseHandshake(uCtx, .MessBuffer, .MessBuffer.Size, sError, eAlertCode) Then
                        GoTo QH
                    End If
                    If .MessBuffer.Pos >= .MessBuffer.Size Then
                        Erase .MessBuffer.Data
                        .MessBuffer.Size = 0
                        .MessBuffer.Pos = 0
                    ElseIf .MessBuffer.Pos > 0 Then
                        lPos = .MessBuffer.Size - .MessBuffer.Pos
                        Call CopyMemory(.MessBuffer.Data(0), .MessBuffer.Data(.MessBuffer.Pos), lPos)
                        .MessBuffer.Size = lPos
                        .MessBuffer.Pos = 0
                    End If
                Else
                    If Not pvTlsParseHandshake(uCtx, uInput, lEnd, sError, eAlertCode) Then
                        GoTo QH
                    End If
                    If uInput.Pos < lEnd Then
                        If lEnd - uInput.Pos > TLS_MAX_HANDSHAKE_SIZE Then
                            GoTo RecordOverflow
                        End If
                        pvBufferWriteBlob .MessBuffer, VarPtr(uInput.Data(uInput.Pos)), lEnd - uInput.Pos
                        .MessBuffer.Pos = 0
                    End If
                End If
            Case TLS_CONTENT_TYPE_APPDATA
                .RemoteAlertCount = 0
                If .State < ucsTlsStatePostHandshake Or pvArraySize(.RemoteTrafficKey) = 0 Or .MessBuffer.Size > 0 Then
                    GoTo UnexpectedRecordType
                End If
                pvBufferWriteBlob .DecrBuffer, VarPtr(uInput.Data(uInput.Pos)), lEnd - uInput.Pos
            Case Else
                GoTo UnexpectedRecordType
            End Select
            '--- note: skip AEAD's authentication tag or zero padding
            uInput.Pos = lRecordPos + lRecordSize + 5
        pvBufferReadBlockEnd uInput
    Loop
    End With
    '--- success
    pvTlsParseRecord = True
QH:
    Exit Function
RecordOverflow:
    sError = ERR_RECORD_OVERFLOW
    eAlertCode = uscTlsAlertRecordOverflow
    GoTo QH
DecryptionFailed:
    sError = ERR_DECRYPTION_FAILED
    eAlertCode = uscTlsAlertBadRecordMac
    GoTo QH
UnexpectedRecordType:
    sError = Replace(ERR_UNEXPECTED_RECORD_TYPE, "%1", lRecordType)
    eAlertCode = uscTlsAlertUnexpectedMessage
    GoTo QH
UnexpectedRecordSize:
    sError = ERR_RECORD_OVERFLOW
    eAlertCode = uscTlsAlertUnexpectedMessage
    GoTo QH
RecordMacFailed:
    sError = ERR_RECORD_MAC_FAILED
    eAlertCode = uscTlsAlertBadRecordMac
    GoTo QH
EH:
    sError = Err.Description & " [" & Err.Source & "]"
    eAlertCode = uscTlsAlertInternalError
    Resume QH
End Function

Private Function pvTlsParseHandshake(uCtx As UcsTlsContext, uInput As UcsBuffer, ByVal lInputEnd As Long, sError As String, eAlertCode As UcsTlsAlertDescriptionsEnum) As Boolean
    Const FUNC_NAME     As String = "pvTlsParseHandshake"
    Dim lMessagePos     As Long
    Dim lMessageSize    As Long
    Dim lMessageEnd     As Long
    Dim lMessageType    As Long
    Dim baMessage()     As Byte
    Dim baHandshakeHash() As Byte
    Dim uVerify         As UcsBuffer
    Dim lRequestUpdate  As Long
    Dim lCurveType      As Long
    Dim lNamedCurve     As Long
    Dim lSignatureScheme As Long
    Dim lSignatureSize  As Long
    Dim baSignature()   As Byte
    Dim baCert()        As Byte
    Dim lCertSize       As Long
    Dim lCertEnd        As Long
    Dim lSignPos        As Long
    Dim lSignSize       As Long
    Dim baTemp()        As Byte
    Dim baEmpty()       As Byte
    Dim lBlockSize      As Long
    Dim lBlockEnd       As Long
    Dim lExtType        As Long
    Dim lExtSize        As Long
    Dim lExtEnd         As Long
    Dim lStringSize     As Long
    Dim lExchGroup      As Long
    Dim lStatusType     As Long
    
    On Error GoTo EH
    lExtType = -1
    With uCtx
    Do While uInput.Pos + 3 < lInputEnd
        lMessagePos = uInput.Pos
        pvBufferReadLong uInput, lMessageType
        pvBufferReadBlockStart uInput, Size:=3, BlockSize:=lMessageSize
            lMessageEnd = uInput.Pos + lMessageSize
            If lMessageEnd > lInputEnd Then
                '--- back off and bail out early
                uInput.Stack.Remove 1
                uInput.Pos = lMessagePos
                Exit Do
            End If
            #If ImplUseDebugLog Then
'                DebugLog MODULE_NAME, FUNC_NAME, ".State=" & pvTlsGetStateAsText(.State) & ", lMessageType=" & pvTlsGetMessageName(lMessageType)
            #End If
            Select Case .State
            Case ucsTlsStateExpectServerHello
                Select Case lMessageType
                Case TLS_HANDSHAKE_SERVER_HELLO
                    If Not pvTlsParseHandshakeServerHello(uCtx, uInput, uInput.Pos + lMessageSize, sError, eAlertCode) Then
                        GoTo QH
                    End If
                    If .HelloRetryRequest Then
                        '--- on HelloRetryRequest replace HandshakeMessages w/ 'synthetic handshake message'
                        pvTlsGetHandshakeHash uCtx, baHandshakeHash
                        .HandshakeMessages.Size = 0
                        pvBufferWriteLong .HandshakeMessages, TLS_HANDSHAKE_MESSAGE_HASH
                        pvBufferWriteLong .HandshakeMessages, .DigestSize, Size:=3
                        pvBufferWriteArray .HandshakeMessages, baHandshakeHash
                    Else
                        .State = ucsTlsStateExpectEncryptedExtensions
                        .HandshakeMask = 0
                        .CertRequestSignatureScheme = 0
                        Set .RemoteCertificates = Nothing
                        Set .RemoteCertStatuses = Nothing
                        Erase .LocalExchRsaEncrPriv
                    End If
                Case Else
                    GoTo UnexpectedMessageType
                End Select
                pvTlsAppendHandshakeHash uCtx, uInput.Data, lMessagePos, lMessageSize + 4
                '--- post-process ucsTlsStateExpectServerHello
                If .State = ucsTlsStateExpectServerHello And .HelloRetryRequest Then
                    pvTlsBuildClientHello uCtx, .SendBuffer
                End If
                If .State = ucsTlsStateExpectEncryptedExtensions And .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                    If uInput.Pos <> lInputEnd Then
                        GoTo UnexpectedMessageType
                    End If
                    pvTlsDeriveHandshakeSecrets uCtx
                End If
            Case ucsTlsStateExpectEncryptedExtensions
                Select Case lMessageType
                Case TLS_HANDSHAKE_ENCRYPTED_EXTENSIONS
                    If .ProtocolVersion <> TLS_PROTOCOL_VERSION_TLS13 Or .HandshakeMask <> 0 Then
                        GoTo UnexpectedMessageType
                    End If
                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                    lBlockEnd = uInput.Pos + lBlockSize
                    If lBlockEnd <> lMessageEnd Then
                        GoTo InvalidSize
                    End If
                    Do While uInput.Pos + 3 < lBlockEnd
                        pvBufferReadLong uInput, lExtType, Size:=2
                        #If ImplUseDebugLog Then
'                            DebugLog MODULE_NAME, FUNC_NAME, "EncryptedExtensions " & pvTlsGetExtensionName(lExtType)
                        #End If
                        pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lExtSize
                            lExtEnd = uInput.Pos + lExtSize
                            If lExtEnd > lBlockEnd Then
                                GoTo InvalidSize
                            End If
                            Select Case lExtType
                            Case TLS_EXTENSION_ALPN
                                If lExtSize < 2 Then
                                    GoTo InvalidSize
                                End If
                                pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lStringSize
                                    If uInput.Pos + lStringSize <> lExtEnd Or lStringSize = 0 Then
                                        GoTo InvalidSize
                                    End If
                                    pvBufferReadBlockStart uInput, BlockSize:=lStringSize
                                        If uInput.Pos + lStringSize <> lExtEnd Or lStringSize = 0 Then
                                            GoTo InvalidSize
                                        End If
                                        pvBufferReadString uInput, .AlpnNegotiated, lStringSize
                                    pvBufferReadBlockEnd uInput
                                pvBufferReadBlockEnd uInput
                            Case TLS_EXTENSION_SUPPORTED_GROUPS
                                If lExtSize < 2 Then
                                    GoTo InvalidSize
                                End If
                                pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lStringSize
                                    If uInput.Pos + lStringSize <> lExtEnd Or lStringSize = 0 Or lStringSize Mod 2 <> 0 Then
                                        GoTo InvalidSize
                                    End If
                                    Set .RemoteSupportedGroups = New Collection
                                    Do While uInput.Pos + 1 < lExtEnd
                                        pvBufferReadLong uInput, lExchGroup, Size:=2
                                        If Not SearchCollection(.RemoteSupportedGroups, "#" & lExchGroup) Then
                                            .RemoteSupportedGroups.Add lExchGroup, "#" & lExchGroup
                                        End If
                                    Loop
                                pvBufferReadBlockEnd uInput
                            Case Else
                                uInput.Pos = uInput.Pos + lExtSize
                            End Select
                        pvBufferReadBlockEnd uInput
                    Loop
                    If uInput.Pos <> lBlockEnd Then
                        lExtType = -1
                        GoTo InvalidSize
                    End If
                    lExtType = -1
                    pvBufferReadBlockEnd uInput
                    .HandshakeMask = .HandshakeMask Or ucsTlsMsgEncryptedExtensions
                Case TLS_HANDSHAKE_CERTIFICATE
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                        If (.HandshakeMask And Not ucsTlsMsgCertificateRequest) <> ucsTlsMsgEncryptedExtensions Then
                            GoTo UnexpectedMessageType
                        End If
                    ElseIf .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                        If .HandshakeMask <> 0 Then
                            GoTo UnexpectedMessageType
                        End If
                    Else
                        GoTo UnexpectedMessageType
                    End If
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                        If uInput.Pos + 1 > lMessageEnd Then
                            GoTo InvalidSize
                        End If
                        pvBufferReadBlockStart uInput, BlockSize:=lCertSize
                            If lCertSize <> 0 Or uInput.Pos + lCertSize > lMessageEnd Then
                                GoTo InvalidSize
                            End If
                            uInput.Pos = uInput.Pos + lCertSize '--- RemoteCertReqContext must be empty for server auth
                        pvBufferReadBlockEnd uInput
                    End If
                    Set .RemoteCertificates = New Collection
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                        Set .RemoteCertStatuses = New Collection
                    End If
                    If uInput.Pos + 3 > lMessageEnd Then
                        GoTo InvalidSize
                    End If
                    pvBufferReadBlockStart uInput, Size:=3, BlockSize:=lCertSize
                        lCertEnd = uInput.Pos + lCertSize
                        If lCertEnd <> lMessageEnd Then
                            GoTo InvalidSize
                        End If
                        Do While uInput.Pos + 2 < lCertEnd
                            pvBufferReadBlockStart uInput, Size:=3, BlockSize:=lCertSize
                                If lCertSize = 0 Or uInput.Pos + lCertSize > lCertEnd Then
                                    GoTo InvalidSize
                                End If
                                pvBufferReadArray uInput, baCert, lCertSize
                                .RemoteCertificates.Add baCert
                            pvBufferReadBlockEnd uInput
                            If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                                baCert = vbNullString
                                If uInput.Pos + 2 > lCertEnd Then
                                    GoTo InvalidSize
                                End If
                                pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                                lBlockEnd = uInput.Pos + lBlockSize
                                If lBlockEnd > lCertEnd Then
                                    GoTo InvalidSize
                                End If
                                Do While uInput.Pos + 3 < lBlockEnd
                                    pvBufferReadLong uInput, lExtType, Size:=2
                                    #If ImplUseDebugLog Then
'                                        DebugLog MODULE_NAME, FUNC_NAME, "CertificateExtensions " & pvTlsGetExtensionName(lExtType)
                                    #End If
                                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lExtSize
                                        lExtEnd = uInput.Pos + lExtSize
                                        If lExtEnd > lBlockEnd Then
                                            GoTo InvalidSize
                                        End If
                                        Select Case lExtType
                                        Case TLS_EXTENSION_STATUS_REQUEST
                                            pvBufferReadArray uInput, baCert, lExtSize
                                        Case Else
                                            uInput.Pos = uInput.Pos + lExtSize
                                        End Select
                                    pvBufferReadBlockEnd uInput
                                Loop
                                If uInput.Pos <> lBlockEnd Then
                                    lExtType = -1
                                    GoTo InvalidSize
                                End If
                                lExtType = -1
                                pvBufferReadBlockEnd uInput
                                .RemoteCertStatuses.Add baCert
                            End If
                        Loop
                        If uInput.Pos <> lCertEnd Then
                            GoTo InvalidSize
                        End If
                    pvBufferReadBlockEnd uInput
                    If .RemoteCertificates.Count = 0 Then
                        GoTo NoServerCertificate
                    End If
                    .HandshakeMask = .HandshakeMask Or ucsTlsMsgCertificate
                Case TLS_HANDSHAKE_CERTIFICATE_VERIFY
                    If .ProtocolVersion <> TLS_PROTOCOL_VERSION_TLS13 Then
                        GoTo UnexpectedMessageType
                    End If
                    If (.HandshakeMask And Not ucsTlsMsgCertificateRequest) <> (ucsTlsMsgEncryptedExtensions Or ucsTlsMsgCertificate) Then
                        GoTo UnexpectedMessageType
                    End If
                    If uInput.Pos + 4 > lMessageEnd Then
                        GoTo InvalidSize
                    End If
                    pvBufferReadLong uInput, lSignatureScheme, Size:=2
                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lSignatureSize
                        If uInput.Pos + lSignatureSize <> lMessageEnd Then
                            GoTo InvalidSize
                        End If
                        pvBufferReadArray uInput, baSignature, lSignatureSize
                    pvBufferReadBlockEnd uInput
                    If Not SearchCollection(.RemoteCertificates, 1, RetVal:=baCert) Then
                        GoTo NoServerCertificate
                    End If
                    pvTlsGetHandshakeHash uCtx, baHandshakeHash
                    pvBufferWriteString uVerify, Space$(64) & "TLS 1.3, server CertificateVerify" & Chr$(0)
                    pvBufferWriteArray uVerify, baHandshakeHash
                    pvBufferWriteEOF uVerify
                    If Not pvTlsSignatureVerify(baCert, lSignatureScheme, uVerify.Data, baSignature, sError, eAlertCode, ProtocolVersion:=.ProtocolVersion) Then
                        GoTo QH
                    End If
                    .HandshakeMask = .HandshakeMask Or ucsTlsMsgCertificateVerify
                Case TLS_HANDSHAKE_FINISHED
                    If .ProtocolVersion <> TLS_PROTOCOL_VERSION_TLS13 Then
                        GoTo UnexpectedMessageType
                    End If
                    If (.HandshakeMask And Not ucsTlsMsgCertificateRequest) <> (ucsTlsMsgEncryptedExtensions Or ucsTlsMsgCertificate Or ucsTlsMsgCertificateVerify) Then
                        GoTo UnexpectedMessageType
                    End If
                    pvBufferReadArray uInput, baMessage, lMessageSize
                    pvTlsGetHandshakeHash uCtx, baHandshakeHash
                    pvTlsHkdfExpandLabel baTemp, .DigestAlgo, .RemoteTrafficSecret, "finished", baEmpty, .DigestSize
                    pvTlsHkdfExtract uVerify.Data, .DigestAlgo, baTemp, baHandshakeHash
                    If Not pvArrayEqual(uVerify.Data, baMessage) Then
                        GoTo ServerHandshakeFailed
                    End If
                    .State = ucsTlsStatePostHandshake
                    .HandshakeMask = 0
                Case TLS_HANDSHAKE_SERVER_KEY_EXCHANGE
                    If .ProtocolVersion <> TLS_PROTOCOL_VERSION_TLS12 Or .UseRsaKeyTransport Then
                        GoTo UnexpectedMessageType
                    End If
                    If (.HandshakeMask And Not ucsTlsMsgCertificateStatus) <> ucsTlsMsgCertificate Then
                        GoTo UnexpectedMessageType
                    End If
                    If uInput.Pos + 4 > lMessageEnd Then
                        GoTo InvalidSize
                    End If
                    lSignPos = uInput.Pos
                    pvBufferReadLong uInput, lCurveType
                    If lCurveType <> 3 Then '--- 3 = named_curve
                        GoTo UnsupportedCurveType
                    End If
                    pvBufferReadLong uInput, lNamedCurve, Size:=2
                    If Not pvTlsIsSupportedExchGroup(lNamedCurve) Then
                        GoTo InvalidRemoteKey
                    End If
                    pvTlsSetupExchGroup uCtx, lNamedCurve
                    #If ImplUseDebugLog Then
                        DebugLog MODULE_NAME, FUNC_NAME, "With exchange group " & pvTlsGetExchGroupName(.ExchGroup)
                    #End If
                    pvBufferReadBlockStart uInput, BlockSize:=lSignatureSize
                        If uInput.Pos + lSignatureSize > lMessageEnd Then
                            GoTo InvalidSize
                        End If
                        pvBufferReadArray uInput, .RemoteExchPublic, lSignatureSize
                        If Not pvTlsCheckRemoteKey(.ExchGroup, .RemoteExchPublic) Then
                            GoTo InvalidRemoteKey
                        End If
                    pvBufferReadBlockEnd uInput
                    lSignSize = uInput.Pos - lSignPos
                    '--- signature
                    If uInput.Pos + 4 > lMessageEnd Then
                        GoTo InvalidSize
                    End If
                    pvBufferReadLong uInput, lSignatureScheme, Size:=2
                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lSignatureSize
                        If uInput.Pos + lSignatureSize <> lMessageEnd Then
                            GoTo InvalidSize
                        End If
                        pvBufferReadArray uInput, baSignature, lSignatureSize
                    pvBufferReadBlockEnd uInput
                    If Not SearchCollection(.RemoteCertificates, 1, RetVal:=baCert) Then
                        GoTo NoServerCertificate
                    End If
                    pvBufferWriteArray uVerify, .LocalExchRandom
                    pvBufferWriteArray uVerify, .RemoteExchRandom
                    pvBufferWriteBlob uVerify, VarPtr(uInput.Data(lSignPos)), lSignSize
                    pvBufferWriteEOF uVerify
                    If Not pvTlsSignatureVerify(baCert, lSignatureScheme, uVerify.Data, baSignature, sError, eAlertCode, ProtocolVersion:=.ProtocolVersion) Then
                        GoTo QH
                    End If
                    .HandshakeMask = .HandshakeMask Or ucsTlsMsgServerKeyExchange
                Case TLS_HANDSHAKE_SERVER_HELLO_DONE
                    If .ProtocolVersion <> TLS_PROTOCOL_VERSION_TLS12 Then
                        GoTo UnexpectedMessageType
                    End If
                    If (.HandshakeMask And ucsTlsMsgCertificate) = 0 Then
                        GoTo UnexpectedMessageType
                    End If
                    If Not .UseRsaKeyTransport And (.HandshakeMask And ucsTlsMsgServerKeyExchange) = 0 Then
                        GoTo UnexpectedMessageType
                    End If
                    If lMessageSize <> 0 Then
                        GoTo InvalidSize
                    End If
                    .State = ucsTlsStateExpectServerFinished
                    .HandshakeMask = 0
                    Set .RemoteTickets = New Collection
                Case TLS_HANDSHAKE_CERTIFICATE_REQUEST
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                        If .HandshakeMask <> ucsTlsMsgEncryptedExtensions Then
                            GoTo UnexpectedMessageType
                        End If
                    ElseIf .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                        If (.HandshakeMask And ucsTlsMsgCertificate) = 0 Or (.HandshakeMask And ucsTlsMsgCertificateRequest) <> 0 Then
                            GoTo UnexpectedMessageType
                        End If
                        If Not .UseRsaKeyTransport And (.HandshakeMask And ucsTlsMsgServerKeyExchange) = 0 Then
                            GoTo UnexpectedMessageType
                        End If
                    Else
                        GoTo UnexpectedMessageType
                    End If
                    If Not pvTlsParseHandshakeCertificateRequest(uCtx, uInput, lMessageEnd, sError, eAlertCode) Then
                        GoTo QH
                    End If
                    .HandshakeMask = .HandshakeMask Or ucsTlsMsgCertificateRequest
                Case TLS_HANDSHAKE_CERTIFICATE_STATUS
                    If .ProtocolVersion <> TLS_PROTOCOL_VERSION_TLS12 Then
                        GoTo UnexpectedMessageType
                    End If
                    If .HandshakeMask <> ucsTlsMsgCertificate Or Not SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_STATUS_REQUEST) Then
                        GoTo UnexpectedMessageType
                    End If
                    If uInput.Pos + 1 > lMessageEnd Then
                        GoTo InvalidSize
                    End If
                    Set .RemoteCertStatuses = New Collection
                    pvBufferReadLong uInput, lStatusType, Size:=1
                    If lStatusType = 1 Then '--- ocsp
                        If uInput.Pos + 3 > lMessageEnd Then
                            GoTo InvalidSize
                        End If
                        pvBufferReadBlockStart uInput, Size:=3, BlockSize:=lCertSize
                            If uInput.Pos + lCertSize <> lMessageEnd Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadArray uInput, baCert, lCertSize
                            .RemoteCertStatuses.Add baCert
                        pvBufferReadBlockEnd uInput
                    Else
                        #If ImplUseDebugLog Then
                            DebugLog MODULE_NAME, FUNC_NAME, Replace("Unknown status_type (%1) in certificate_status", "%1", lStatusType)
                        #End If
                        uInput.Pos = lMessageEnd
                    End If
                    .HandshakeMask = .HandshakeMask Or ucsTlsMsgCertificateStatus
                Case Else
                    GoTo UnexpectedMessageType
                End Select
                pvTlsAppendHandshakeHash uCtx, uInput.Data, lMessagePos, lMessageSize + 4
                '--- post-process ucsTlsStateExpectEncryptedExtensions
                If .State = ucsTlsStateExpectServerFinished And .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                    If .UseRsaKeyTransport Then
                        If Not SearchCollection(.RemoteCertificates, 1, RetVal:=baCert) Then
                            GoTo NoServerCertificate
                        End If
                        pvTlsSetupExchRsaCertificate uCtx, baCert
                    End If
                    '--- secure renegotiation check
                    If pvArraySize(.LocalLegacyVerifyData) > 0 Then
                        If Not SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_RENEGOTIATION_INFO) _
                                Or pvArraySize(.LocalLegacyVerifyData) <> TLS_VERIFY_DATA_SIZE _
                                Or pvArraySize(.RemoteLegacyVerifyData) <> TLS_VERIFY_DATA_SIZE Then
                            GoTo SecureRenegotiationFailed
                        End If
                        uVerify.Size = 0
                        pvBufferWriteArray uVerify, .LocalLegacyVerifyData
                        pvBufferWriteArray uVerify, .RemoteLegacyVerifyData
                        pvBufferWriteEOF uVerify
                        If Not pvArrayEqual(.RemoteLegacyRenegInfo, uVerify.Data) Then
                            GoTo SecureRenegotiationFailed
                        End If
                    End If
                    pvTlsBuildClientLegacyKeyExchange uCtx, .SendBuffer
                End If
                If .State = ucsTlsStatePostHandshake And .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                    If uInput.Pos <> lInputEnd Then
                        GoTo UnexpectedMessageType
                    End If
                    pvTlsGetHandshakeHash uCtx, baHandshakeHash
                    pvTlsBuildClientHandshakeFinished uCtx, .SendBuffer
                    pvTlsDeriveApplicationSecrets uCtx, baHandshakeHash
                    pvTlsResetHandshakeHash uCtx
                End If
            Case ucsTlsStateExpectServerFinished
                Select Case lMessageType
                Case IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12, TLS_HANDSHAKE_NEW_SESSION_TICKET, -1)
                    If (.HandshakeMask And ucsTlsMsgNewSessionTicket) <> 0 Or pvArraySize(.RemoteLegacyNextTrafficKey) = 0 Then
                        GoTo UnexpectedMessageType
                    End If
                    pvBufferReadArray uInput, baMessage, lMessageSize
                    If Not .RemoteTickets Is Nothing Then
                        .RemoteTickets.Add baMessage
                    End If
                    .HandshakeMask = .HandshakeMask Or ucsTlsMsgNewSessionTicket
                Case IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12, TLS_HANDSHAKE_FINISHED, -1)
                    If pvArraySize(.RemoteTrafficKey) = 0 Or pvArraySize(.RemoteLegacyNextTrafficKey) > 0 Then
                        GoTo MissingTrafficKeys
                    End If
                    pvBufferReadArray uInput, baMessage, lMessageSize
                    pvTlsGetHandshakeHash uCtx, baHandshakeHash
                    pvTlsKdfLegacyPrf uVerify.Data, .DigestAlgo, .MasterSecret, "server finished", baHandshakeHash, TLS_VERIFY_DATA_SIZE
                    If Not pvArrayEqual(uVerify.Data, baMessage) Then
                        GoTo ServerHandshakeFailed
                    End If
                    '--- save for secure renegotiation check
                    If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_RENEGOTIATION_INFO) Then
                        .RemoteLegacyVerifyData = baMessage
                    End If
                    .State = ucsTlsStatePostHandshake
                    .HandshakeMask = 0
                Case Else
                    GoTo UnexpectedMessageType
                End Select
                If .State = ucsTlsStatePostHandshake Then
                    pvTlsResetHandshakeHash uCtx
                Else
                    pvTlsAppendHandshakeHash uCtx, uInput.Data, lMessagePos, lMessageSize + 4
                End If
#If ImplTlsServer Then
            Case ucsTlsStateExpectClientHello
RenegotiateClientHello:
                Select Case lMessageType
                Case TLS_HANDSHAKE_CLIENT_HELLO
                    If Not pvTlsParseHandshakeClientHello(uCtx, uInput, lMessageEnd, sError, eAlertCode) Then
                        GoTo QH
                    End If
                    If uInput.Pos <> lMessageEnd Then
                        GoTo InvalidSize
                    End If
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                        If (.ExchGroup = 0 Or .CipherSuite = 0) Then
                            If .HelloRetryRequest Then
                                GoTo HelloRetryFailed
                            End If
                            .HelloRetryRequest = True
                            If .ExchGroup <> 0 Then
                                .HelloRetryExchGroup = .ExchGroup
                            Else
                                .HelloRetryExchGroup = pvCollectionFirst(.RemoteSupportedGroups, Array( _
                                        IIf(pvCryptoIsSupported(ucsTlsAlgoExchX25519), "#" & TLS_GROUP_X25519, vbNullString), _
                                        IIf(pvCryptoIsSupported(ucsTlsAlgoExchSecp256r1), "#" & TLS_GROUP_SECP256R1, vbNullString), _
                                        IIf(pvCryptoIsSupported(ucsTlsAlgoExchSecp384r1), "#" & TLS_GROUP_SECP384R1, vbNullString)))
                                If .HelloRetryExchGroup = 0 Then
                                    GoTo HelloRetryFailed
                                End If
                            End If
                            If .CipherSuite <> 0 Then
                                .HelloRetryCipherSuite = .CipherSuite
                            Else
                                Select Case True
                                Case pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm128)
                                    .HelloRetryCipherSuite = TLS_CS_AES_128_GCM_SHA256
                                Case pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm256)
                                    .HelloRetryCipherSuite = TLS_CS_AES_256_GCM_SHA384
                                Case pvCryptoIsSupported(ucsTlsAlgoBulkChacha20Poly1305)
                                    .HelloRetryCipherSuite = TLS_CS_CHACHA20_POLY1305_SHA256
                                Case Else
                                    GoTo HelloRetryFailed
                                End Select
                            End If
                        Else
                            .HelloRetryRequest = False
                            .State = ucsTlsStateExpectClientFinished
                            .HandshakeMask = 0
                        End If
                    ElseIf .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                        If .ExchGroup = 0 Then
                            If pvCollectionCount(.RemoteSupportedGroups) = 0 Then
                                If pvCryptoIsSupported(ucsTlsAlgoExchSecp256r1) Then
                                    lExchGroup = TLS_GROUP_SECP256R1
                                End If
                            Else
                                lExchGroup = pvCollectionFirst(.RemoteSupportedGroups, Array( _
                                        IIf(pvCryptoIsSupported(ucsTlsAlgoExchX25519), "#" & TLS_GROUP_X25519, vbNullString), _
                                        IIf(pvCryptoIsSupported(ucsTlsAlgoExchSecp256r1), "#" & TLS_GROUP_SECP256R1, vbNullString), _
                                        IIf(pvCryptoIsSupported(ucsTlsAlgoExchSecp384r1), "#" & TLS_GROUP_SECP384R1, vbNullString)))
                            End If
                            If lExchGroup = 0 Then
                                GoTo NoSupportedGroups
                            End If
                            pvTlsSetupExchGroup uCtx, lExchGroup
                        End If
                        .State = ucsTlsStateExpectClientKeyExchange
                        .HandshakeMask = 0
                    End If
                Case Else
                    GoTo UnexpectedMessageType
                End Select
                pvTlsAppendHandshakeHash uCtx, uInput.Data, lMessagePos, lMessageSize + 4
                '--- post-process ucsTlsStateExpectClientHello
                If .HelloRetryRequest Then
                    '--- on HelloRetryRequest replace HandshakeMessages w/ 'synthetic handshake message'
                    pvTlsGetHandshakeHash uCtx, baHandshakeHash
                    .HandshakeMessages.Size = 0
                    pvBufferWriteLong .HandshakeMessages, TLS_HANDSHAKE_MESSAGE_HASH
                    pvBufferWriteLong .HandshakeMessages, .DigestSize, Size:=3
                    pvBufferWriteArray .HandshakeMessages, baHandshakeHash
                End If
                pvTlsBuildServerHello uCtx, .SendBuffer
                If .State = ucsTlsStateExpectClientFinished Then
                    If uInput.Pos <> lInputEnd Then
                        GoTo UnexpectedMessageType
                    End If
                    pvTlsDeriveHandshakeSecrets uCtx
                    pvTlsBuildServerHandshakeFinished uCtx, .SendBuffer
                End If
                If .State = ucsTlsStateExpectClientKeyExchange Then
                    pvTlsBuildServerLegacyKeyExchange uCtx, .SendBuffer
                End If
            Case ucsTlsStateExpectClientKeyExchange
                Select Case lMessageType
                Case TLS_HANDSHAKE_CLIENT_KEY_EXCHANGE
                    If .UseRsaKeyTransport Then
                        If uInput.Pos + 2 > lMessageEnd Then
                            GoTo InvalidSize
                        End If
                        pvBufferReadBlockStart uInput, BlockSize:=lBlockSize, Size:=2
                            If uInput.Pos + lBlockSize <> lMessageEnd Or lBlockSize = 0 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadArray uInput, baTemp, lBlockSize
                        pvBufferReadBlockEnd uInput
                        pvTlsSetupExchRsaPreMasterSecret uCtx, baTemp
                    Else
                        If uInput.Pos + 1 > lMessageEnd Then
                            GoTo InvalidSize
                        End If
                        pvBufferReadBlockStart uInput, BlockSize:=lBlockSize
                            If uInput.Pos + lBlockSize <> lMessageEnd Or lBlockSize = 0 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadArray uInput, .RemoteExchPublic, lBlockSize
                            If Not pvTlsCheckRemoteKey(.ExchGroup, .RemoteExchPublic) Then
                                GoTo InvalidRemoteKey
                            End If
                        pvBufferReadBlockEnd uInput
                    End If
                    .State = ucsTlsStateExpectClientFinished
                Case TLS_HANDSHAKE_CERTIFICATE
                    If .HandshakeMask <> 0 Then
                        GoTo UnexpectedMessageType
                    End If
                    '--- ToDo: impl
                    uInput.Pos = lMessageEnd
                    .HandshakeMask = .HandshakeMask Or ucsTlsMsgCertificate
                Case Else
                    GoTo UnexpectedMessageType
                End Select
                pvTlsAppendHandshakeHash uCtx, uInput.Data, lMessagePos, lMessageSize + 4
                If .State = ucsTlsStateExpectClientFinished Then
                    pvTlsDeriveLegacySecrets uCtx
                End If
            Case ucsTlsStateExpectClientFinished
                Select Case lMessageType
                Case TLS_HANDSHAKE_FINISHED
                    If pvArraySize(.RemoteTrafficKey) = 0 Or (.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 And pvArraySize(.RemoteLegacyNextTrafficKey) > 0) Then
                        GoTo MissingTrafficKeys
                    End If
                    pvBufferReadArray uInput, baMessage, lMessageSize
                    pvTlsGetHandshakeHash uCtx, baHandshakeHash
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                        pvTlsHkdfExpandLabel baTemp, .DigestAlgo, .RemoteTrafficSecret, "finished", baEmpty, .DigestSize
                        pvTlsHkdfExtract uVerify.Data, .DigestAlgo, baTemp, baHandshakeHash
                    Else
                        Debug.Assert .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12
                        pvTlsKdfLegacyPrf uVerify.Data, .DigestAlgo, .MasterSecret, "client finished", baHandshakeHash, TLS_VERIFY_DATA_SIZE
                        If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_RENEGOTIATION_INFO) Then
                            .RemoteLegacyVerifyData = uVerify.Data
                        End If
                    End If
                    If Not pvArrayEqual(uVerify.Data, baMessage) Then
                        GoTo ServerHandshakeFailed
                    End If
                    .State = ucsTlsStatePostHandshake
                    .HandshakeMask = 0
                Case IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12, TLS_HANDSHAKE_CERTIFICATE_VERIFY, -1)
                    If (.HandshakeMask And ucsTlsMsgCertificate) = 0 Or (.HandshakeMask And ucsTlsMsgCertificateVerify) <> 0 Or pvArraySize(.RemoteLegacyNextTrafficKey) = 0 Then
                        GoTo UnexpectedMessageType
                    End If
                    '--- ToDo: impl
                    uInput.Pos = lMessageEnd
                    .HandshakeMask = .HandshakeMask Or ucsTlsMsgCertificateVerify
                Case Else
                    GoTo UnexpectedMessageType
                End Select
                If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                    pvTlsAppendHandshakeHash uCtx, uInput.Data, lMessagePos, lMessageSize + 4
                End If
                '--- post-process ucsTlsStateExpectClientFinished
                If .State = ucsTlsStatePostHandshake Then
                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                        If uInput.Pos <> lInputEnd Then
                            GoTo UnexpectedMessageType
                        End If
                        pvTlsGetHandshakeHash uCtx, baHandshakeHash
                        pvTlsDeriveApplicationSecrets uCtx, baHandshakeHash
                        pvTlsResetHandshakeHash uCtx
                        Set .RemoteTickets = New Collection
                    Else
                        Debug.Assert .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12
                        pvTlsBuildServerLegacyFinished uCtx, .SendBuffer
                        pvTlsResetHandshakeHash uCtx
                    End If
                End If
#End If
            Case ucsTlsStatePostHandshake
                Select Case lMessageType
                Case IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 And Not .IsServer, TLS_HANDSHAKE_HELLO_REQUEST, -1)
                    #If ImplUseDebugLog Then
                        DebugLog MODULE_NAME, FUNC_NAME, "Received Hello Request. Will renegotiate"
                    #End If
                    If lMessageSize <> 0 Then
                        GoTo InvalidSize
                    End If
                    If pvArraySize(.LocalLegacyVerifyData) = 0 Or pvArraySize(.RemoteLegacyVerifyData) = 0 Then
                        GoTo SecureRenegotiationFailed
                    End If
                    .State = ucsTlsStateExpectServerHello
                    .HandshakeMask = 0
                    .AlpnNegotiated = vbNullString
                    .SniRequested = vbNullString
                    '--- renegotiate ephemeral keys too
                    .ExchGroup = 0
                    .CipherSuite = 0
                    .SignatureScheme = 0
                    .PrevRecordType = 0
                    .RemoteCcsCount = 0
                    .RemoteAlertCount = 0
                    .HelloRetryRequest = False
                    .HelloRetryCipherSuite = 0
                    .HelloRetryExchGroup = 0
                    .CertRequestSignatureScheme = 0
                    Set .RemoteCertificates = Nothing
                    Set .RemoteCertStatuses = Nothing
                    Erase .HelloRetryCookie
                    Erase .RemoteExchPublic
                    Erase .LocalExchRsaEncrPriv
                    Erase .RemoteLegacyRenegInfo
                    pvTlsBuildClientHello uCtx, .SendBuffer
#If ImplTlsServer Then
                Case IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 And .IsServer, TLS_HANDSHAKE_CLIENT_HELLO, -1)
                    #If ImplUseDebugLog Then
                        DebugLog MODULE_NAME, FUNC_NAME, "Received Client Hello. Will renegotiate"
                    #End If
                    #If Not ImplTlsServerAllowInsecureRenegotiation Then
                        If pvArraySize(.RemoteLegacyVerifyData) = 0 Then
                            GoTo SecureRenegotiationFailed
                        End If
                    #End If
                    .State = ucsTlsStateExpectClientHello
                    .HandshakeMask = 0
                    .AlpnNegotiated = vbNullString
                    .SniRequested = vbNullString
                    '--- renegotiate ephemeral keys too
                    .ExchGroup = 0
                    .CipherSuite = 0
                    .SignatureScheme = 0
                    .PrevRecordType = 0
                    .RemoteCcsCount = 0
                    .RemoteAlertCount = 0
                    Erase .RemoteExchPublic
                    GoTo RenegotiateClientHello
#End If
                Case IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 And Not .IsServer, TLS_HANDSHAKE_NEW_SESSION_TICKET, -1)
                    pvBufferReadArray uInput, baMessage, lMessageSize
                    If Not .RemoteTickets Is Nothing Then
                        .RemoteTickets.Add baMessage
                    End If
                Case IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13, TLS_HANDSHAKE_KEY_UPDATE, -1)
                    #If ImplUseDebugLog Then
                        DebugLog MODULE_NAME, FUNC_NAME, "Received TLS_HANDSHAKE_KEY_UPDATE"
                    #End If
                    If lMessageSize <> 1 Then
                        GoTo InvalidSize
                    End If
                    pvBufferReadLong uInput, lRequestUpdate
                    If lRequestUpdate <> 0 And lRequestUpdate <> 1 Then
                        GoTo UnsupportedRequestUpdate
                    End If
                    If uInput.Pos <> lInputEnd Then
                        GoTo UnexpectedMessageType
                    End If
                    If lRequestUpdate <> 0 Then
                        '--- ack by TLS_HANDSHAKE_KEY_UPDATE w/ update_not_requested(0)
                        pvArrayByte baTemp, TLS_HANDSHAKE_KEY_UPDATE, 0, 0, 1, 0
                        pvTlsBuildApplicationData uCtx, .SendBuffer, baTemp, 0, UBound(baTemp) + 1, TLS_CONTENT_TYPE_HANDSHAKE
                    End If
                    pvTlsDeriveKeyUpdate uCtx, lRequestUpdate <> 0
                Case IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 And Not .IsServer, TLS_HANDSHAKE_CERTIFICATE_REQUEST, -1)
                    If Not pvTlsParseHandshakeCertificateRequest(uCtx, uInput, lMessageEnd, sError, eAlertCode) Then
                        GoTo QH
                    End If
                    pvTlsBuildClientHandshakeFinished uCtx, .SendBuffer
                    pvTlsResetHandshakeHash uCtx
                Case Else
                    GoTo UnexpectedMessageType
                End Select
            Case Else
                GoTo InvalidStateHandshake
            End Select
        pvBufferReadBlockEnd uInput
    Loop
    End With
    '--- success
    pvTlsParseHandshake = True
QH:
    Exit Function
UnexpectedMessageType:
    sError = Replace(Replace(ERR_UNEXPECTED_MSG_TYPE, "%1", pvTlsGetStateAsText(uCtx.State)), "%2", pvTlsGetMessageName(lMessageType))
    eAlertCode = uscTlsAlertUnexpectedMessage
    GoTo QH
ServerHandshakeFailed:
    sError = ERR_SERVER_HANDSHAKE_FAILED
    eAlertCode = IIf(pvArraySize(uVerify.Data) <> pvArraySize(baMessage), uscTlsAlertDecodeError, uscTlsAlertDecryptError)
    GoTo QH
HelloRetryFailed:
    sError = ERR_HELLO_RETRY_FAILED
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
NoServerCertificate:
    sError = ERR_NO_SERVER_CERTIFICATE
    eAlertCode = uscTlsAlertCertificateUnknown
    GoTo QH
InvalidSize:
    sError = IIf(lExtType < 0, ERR_INVALID_SIZE, Replace(ERR_INVALID_SIZE_EXTENSION, "%1", pvTlsGetExtensionName(lExtType)))
    eAlertCode = uscTlsAlertDecodeError
    GoTo QH
UnsupportedCurveType:
    sError = Replace(ERR_UNSUPPORTED_CURVE_TYPE, "%1", lCurveType)
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
InvalidStateHandshake:
    sError = Replace(ERR_INVALID_STATE_HANDSHAKE, "%1", pvTlsGetStateAsText(uCtx.State))
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
SecureRenegotiationFailed:
    sError = ERR_SECURE_RENEGOTIATION_FAILED
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
InvalidRemoteKey:
    sError = ERR_INVALID_REMOTE_KEY
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
NoSupportedGroups:
    sError = ERR_NO_SUPPORTED_GROUPS
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
UnsupportedRequestUpdate:
    sError = Replace(ERR_UNSUPPORTED_REQUEST_UPDATE, "%1", lRequestUpdate)
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
MissingTrafficKeys:
    sError = ERR_MISSING_TRAFFIC_KEYS
    eAlertCode = uscTlsAlertUnexpectedMessage
    GoTo QH
EH:
    sError = Err.Description & " [" & Err.Source & "]"
    eAlertCode = uscTlsAlertInternalError
    Resume QH
End Function

Private Function pvTlsParseHandshakeServerHello(uCtx As UcsTlsContext, uInput As UcsBuffer, ByVal lInputEnd As Long, sError As String, eAlertCode As UcsTlsAlertDescriptionsEnum) As Boolean
    Const FUNC_NAME     As String = "pvTlsParseHandshakeServerHello"
    Dim lBlockSize      As Long
    Dim lBlockEnd       As Long
    Dim lCipherSuite    As Long
    Dim lLegacyCompress As Long
    Dim lExtType        As Long
    Dim lExtSize        As Long
    Dim lExtEnd         As Long
    Dim lExchGroup      As Long
    Dim lPublicSize     As Long
    Dim lNameSize       As Long
    Dim lCookieSize     As Long
    Dim baSentinel()    As Byte
    Dim baExpected()    As Byte
    Dim vElem           As Variant
    Dim bCipherValid    As Boolean
    Dim lIdx            As Long
    Dim bIsHelloRetry   As Boolean
    Dim lPrevHrrCipher  As Long
    Dim lKeyShareGroup  As Long
    Dim baKeySharePub() As Byte

    On Error GoTo EH
    lExtType = -1
    If pvArraySize(m_baHelloRetryRandom) = 0 Then
        pvTlsGetHelloRetryRandom m_baHelloRetryRandom
    End If
    With uCtx
        If uInput.Pos + 2 + TLS_HELLO_RANDOM_SIZE + 1 > lInputEnd Then
            GoTo InvalidSize
        End If
        pvBufferReadLong uInput, .RemoteProtocolVersion, Size:=2
        If .RemoteProtocolVersion <> TLS_PROTOCOL_VERSION_TLS12 Then
            GoTo UnsupportedProtocol
        End If
        .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12
        pvBufferReadArray uInput, .RemoteExchRandom, TLS_HELLO_RANDOM_SIZE
        bIsHelloRetry = pvArrayEqual(.RemoteExchRandom, m_baHelloRetryRandom)
        If .HelloRetryRequest Then
            If bIsHelloRetry Then
                GoTo UnexpectedMessage
            End If
            lPrevHrrCipher = .HelloRetryCipherSuite
            '--- clear HelloRetryRequest
            .HelloRetryRequest = False
            .HelloRetryCipherSuite = 0
            .HelloRetryExchGroup = 0
            Erase .HelloRetryCookie
        Else
            .HelloRetryRequest = bIsHelloRetry
        End If
        pvBufferReadBlockStart uInput, BlockSize:=lBlockSize
            If uInput.Pos + lBlockSize > lInputEnd Or lBlockSize > TLS_LEGACY_SESSIONID_SIZE Then
                GoTo InvalidSize
            End If
            pvBufferReadArray uInput, .RemoteSessionID, lBlockSize
        pvBufferReadBlockEnd uInput
        If uInput.Pos + 3 > lInputEnd Then
            GoTo InvalidSize
        End If
        pvBufferReadLong uInput, lCipherSuite, Size:=2
        If .HelloRetryRequest Then
            .HelloRetryCipherSuite = lCipherSuite
        End If
        pvBufferReadLong uInput, lLegacyCompress
        If lLegacyCompress <> 0 Then
            GoTo InvalidCompression
        End If
        Set .RemoteExtensions = New Collection
        Erase .RemoteLegacyRenegInfo
        If uInput.Pos < lInputEnd Then
            If uInput.Pos + 2 > lInputEnd Then
                GoTo InvalidSize
            End If
            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                lBlockEnd = uInput.Pos + lBlockSize
                If lBlockEnd <> lInputEnd Then
                    GoTo InvalidSize
                End If
                Do While uInput.Pos + 3 < lBlockEnd
                    pvBufferReadLong uInput, lExtType, Size:=2
                    #If ImplUseDebugLog Then
'                        DebugLog MODULE_NAME, FUNC_NAME, "ServerHello " & pvTlsGetExtensionName(lExtType)
                    #End If
                    If SearchCollection(.RemoteExtensions, "#" & lExtType) Then
                        GoTo UnexpectedExtension
                    End If
                    .RemoteExtensions.Add lExtType, "#" & lExtType
                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lExtSize
                        lExtEnd = uInput.Pos + lExtSize
                        If lExtEnd > lBlockEnd Then
                            GoTo InvalidSize
                        End If
                        Select Case lExtType
                        Case IIf((.LocalFeatures And ucsTlsSupportTls13) <> 0, TLS_EXTENSION_KEY_SHARE, -1)
                            If lExtSize < 2 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadLong uInput, lExchGroup, Size:=2
                            lKeyShareGroup = lExchGroup
                            If .HelloRetryRequest Then
                                If lExtSize <> 2 Then
                                    GoTo InvalidSize
                                End If
                            Else
                                If lExtSize < 4 Then
                                    GoTo InvalidSize
                                End If
                                pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lPublicSize
                                    If uInput.Pos + lPublicSize <> lExtEnd Or lPublicSize = 0 Then
                                        GoTo InvalidSize
                                    End If
                                    pvBufferReadArray uInput, baKeySharePub, lPublicSize
                                pvBufferReadBlockEnd uInput
                            End If
                        Case IIf((.LocalFeatures And ucsTlsSupportTls13) <> 0, TLS_EXTENSION_SUPPORTED_VERSIONS, -1)
                            If lExtSize <> 2 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadLong uInput, .RemoteProtocolVersion, Size:=2
                            If .RemoteProtocolVersion <> TLS_PROTOCOL_VERSION_TLS12 And .RemoteProtocolVersion <> TLS_PROTOCOL_VERSION_TLS13 Then
                                GoTo UnsupportedProtocol
                            End If
                            .ProtocolVersion = .RemoteProtocolVersion
                        Case IIf((.LocalFeatures And ucsTlsSupportTls13) <> 0, TLS_EXTENSION_COOKIE, -1)
                            If Not .HelloRetryRequest Then
                                GoTo UnexpectedExtension
                            End If
                            If lExtSize < 2 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lCookieSize
                                If uInput.Pos + lCookieSize <> lExtEnd Or lCookieSize = 0 Then
                                    GoTo InvalidSize
                                End If
                                pvBufferReadArray uInput, .HelloRetryCookie, lCookieSize
                            pvBufferReadBlockEnd uInput
                        Case TLS_EXTENSION_ALPN
                            If lExtSize < 2 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lNameSize
                                If uInput.Pos + lNameSize <> lExtEnd Or lNameSize = 0 Then
                                    GoTo InvalidSize
                                End If
                                pvBufferReadBlockStart uInput, BlockSize:=lNameSize
                                    If uInput.Pos + lNameSize <> lExtEnd Or lNameSize = 0 Then
                                        GoTo InvalidSize
                                    End If
                                    pvBufferReadString uInput, .AlpnNegotiated, lNameSize
                                pvBufferReadBlockEnd uInput
                            pvBufferReadBlockEnd uInput
                        Case TLS_EXTENSION_RENEGOTIATION_INFO
                            If lExtSize < 1 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadBlockStart uInput, Size:=1, BlockSize:=lNameSize
                                If uInput.Pos + lNameSize <> lExtEnd Then
                                    GoTo InvalidSize
                                End If
                                pvBufferReadArray uInput, .RemoteLegacyRenegInfo, lNameSize
                            pvBufferReadBlockEnd uInput
                            If pvArraySize(.LocalLegacyVerifyData) = 0 And lNameSize <> 0 Then
                                GoTo SecureRenegotiationFailed
                            End If
                        Case Else
                            uInput.Pos = uInput.Pos + lExtSize
                        End Select
                    pvBufferReadBlockEnd uInput
                Loop
                If uInput.Pos <> lBlockEnd Then
                    lExtType = -1
                    GoTo InvalidSize
                End If
                lExtType = -1
            pvBufferReadBlockEnd uInput
        End If
        '--- enforce negotiated protocol version and offered cipher suite policy
        If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
            If (.LocalFeatures And ucsTlsSupportTls13) = 0 Then
                GoTo UnsupportedProtocol
            End If
        ElseIf .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
            If (.LocalFeatures And ucsTlsSupportTls12) = 0 Then
                GoTo UnsupportedProtocol
            End If
        Else
            GoTo UnsupportedProtocol
        End If
        If lPrevHrrCipher <> 0 And lCipherSuite <> lPrevHrrCipher Then
            GoTo UnsupportedCipherSuite
        End If
        For Each vElem In pvTlsGetSortedCipherSuites(.LocalFeatures And IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13, ucsTlsSupportTls13, ucsTlsSupportTls12))
            If vElem = lCipherSuite Then
                bCipherValid = True
                Exit For
            End If
        Next
        If Not bCipherValid Then
            GoTo UnsupportedCipherSuite
        End If
        '--- validate version-specific ServerHello extensions and key_share
        If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
            If .HelloRetryRequest Then
                GoTo IllegalHelloRetry
            End If
            If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_KEY_SHARE) Then
                lExtType = TLS_EXTENSION_KEY_SHARE
                GoTo UnexpectedExtension
            End If
            If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_COOKIE) Then
                lExtType = TLS_EXTENSION_COOKIE
                GoTo UnexpectedExtension
            End If
            .ExchGroup = 0
            Erase .RemoteExchPublic
        Else
            If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_ALPN) Then
                lExtType = TLS_EXTENSION_ALPN
                GoTo UnexpectedExtension
            End If
            If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_RENEGOTIATION_INFO) Then
                lExtType = TLS_EXTENSION_RENEGOTIATION_INFO
                GoTo UnexpectedExtension
            End If
            If .HelloRetryRequest Then
                If lKeyShareGroup = 0 And Not SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_COOKIE) Then
                    GoTo IllegalHelloRetry
                End If
                If lKeyShareGroup <> 0 Then
                    If lKeyShareGroup = .ExchGroup And Not SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_COOKIE) Then
                        GoTo IllegalHelloRetry
                    End If
                    If Not pvTlsIsSupportedExchGroup(lKeyShareGroup) Then
                        GoTo InvalidRemoteKey
                    End If
                    pvTlsSetupExchGroup uCtx, lKeyShareGroup
                    .HelloRetryExchGroup = lKeyShareGroup
                End If
            Else
                If Not SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_KEY_SHARE) Then
                    lExtType = TLS_EXTENSION_KEY_SHARE
                    GoTo MissingExtension
                End If
                If lKeyShareGroup <> .ExchGroup Then
                    GoTo InvalidRemoteKey
                End If
                If Not pvTlsCheckRemoteKey(.ExchGroup, baKeySharePub) Then
                    GoTo InvalidRemoteKey
                End If
                .RemoteExchPublic = baKeySharePub
                #If ImplUseDebugLog Then
                    DebugLog MODULE_NAME, FUNC_NAME, "With exchange group " & pvTlsGetExchGroupName(.ExchGroup)
                #End If
            End If
        End If
        pvTlsSetupCipherSuite uCtx, lCipherSuite
        #If ImplUseDebugLog Then
            DebugLog MODULE_NAME, FUNC_NAME, "Using " & pvTlsGetCipherSuiteName(.CipherSuite) & " from " & .RemoteHostName
        #End If
        '--- RFC 8446 section 4.1.3: a TLS 1.3-capable client MUST abort with an
        '---   "illegal_parameter" alert when it is negotiated down to TLS 1.2 while
        '---   the last 8 bytes of ServerHello.random carry the downgrade sentinel
        If (.LocalFeatures And ucsTlsSupportTls13) <> 0 And .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 And Not .HelloRetryRequest Then
            If pvArraySize(.RemoteExchRandom) = TLS_HELLO_RANDOM_SIZE Then
                pvArrayByte baSentinel, &H44, &H4F, &H57, &H4E, &H47, &H52, &H44, &H1
                For lIdx = 0 To UBound(baSentinel)
                    If .RemoteExchRandom(TLS_HELLO_RANDOM_SIZE - (UBound(baSentinel) + 1) + lIdx) <> baSentinel(lIdx) Then
                        Exit For
                    End If
                Next
                If lIdx > UBound(baSentinel) Then
                    GoTo IllegalDowngrade
                End If
            End If
        End If
        '--- RFC 5746 section 3.5: verify renegotiation_info during renegotiation
        If pvArraySize(.LocalLegacyVerifyData) > 0 Then
            If Not SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_RENEGOTIATION_INFO) _
                    Or pvArraySize(.LocalLegacyVerifyData) <> TLS_VERIFY_DATA_SIZE _
                    Or pvArraySize(.RemoteLegacyVerifyData) <> TLS_VERIFY_DATA_SIZE Then
                GoTo SecureRenegotiationFailed
            End If
            pvArrayAllocate baExpected, 2 * TLS_VERIFY_DATA_SIZE, FUNC_NAME & ".baExpected"
            Call CopyMemory(baExpected(0), .LocalLegacyVerifyData(0), TLS_VERIFY_DATA_SIZE)
            Call CopyMemory(baExpected(TLS_VERIFY_DATA_SIZE), .RemoteLegacyVerifyData(0), TLS_VERIFY_DATA_SIZE)
            If Not pvArrayEqual(.RemoteLegacyRenegInfo, baExpected) Then
                GoTo SecureRenegotiationFailed
            End If
        End If
    End With
    '--- success
    pvTlsParseHandshakeServerHello = True
QH:
    Exit Function
IllegalDowngrade:
    sError = ERR_ILLEGAL_DOWNGRADE
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
IllegalHelloRetry:
    sError = ERR_HELLO_RETRY_FAILED
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
UnexpectedMessage:
    sError = Replace(Replace(ERR_UNEXPECTED_MSG_TYPE, "%1", pvTlsGetStateAsText(uCtx.State)), "%2", pvTlsGetMessageName(TLS_HANDSHAKE_SERVER_HELLO))
    eAlertCode = uscTlsAlertUnexpectedMessage
    GoTo QH
MissingExtension:
    sError = Replace(ERR_NO_EXTENSION, "%1", pvTlsGetExtensionName(lExtType))
    eAlertCode = uscTlsAlertMissingExtension
    GoTo QH
SecureRenegotiationFailed:
    sError = ERR_SECURE_RENEGOTIATION_FAILED
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
InvalidSize:
    sError = IIf(lExtType < 0, ERR_INVALID_SIZE, Replace(ERR_INVALID_SIZE_EXTENSION, "%1", pvTlsGetExtensionName(lExtType)))
    eAlertCode = uscTlsAlertDecodeError
    GoTo QH
UnexpectedExtension:
    sError = Replace(ERR_UNEXPECTED_EXTENSION, "%1", pvTlsGetExtensionName(lExtType))
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
InvalidRemoteKey:
    sError = ERR_INVALID_REMOTE_KEY
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
UnsupportedProtocol:
    sError = Replace(ERR_UNSUPPORTED_PROTOCOL, "%1", "&H" & Hex$(uCtx.RemoteProtocolVersion))
    eAlertCode = uscTlsAlertProtocolVersion
    GoTo QH
UnsupportedCipherSuite:
    sError = Replace(ERR_UNSUPPORTED_CIPHER_SUITE, "%1", pvTlsGetCipherSuiteName(lCipherSuite))
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
InvalidCompression:
    sError = Replace(ERR_INVALID_COMPRESSION, "%1", lLegacyCompress)
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
EH:
    sError = Err.Description & " [" & Err.Source & "]"
    eAlertCode = uscTlsAlertInternalError
    Resume QH
End Function

Private Function pvTlsParseHandshakeClientHello(uCtx As UcsTlsContext, uInput As UcsBuffer, ByVal lInputEnd As Long, sError As String, eAlertCode As UcsTlsAlertDescriptionsEnum) As Boolean
    Const FUNC_NAME     As String = "pvTlsParseHandshakeClientHello"
    Dim lSize           As Long
    Dim lEnd            As Long
    Dim lCipherSuite    As Long
    Dim lExtType        As Long
    Dim lExtSize        As Long
    Dim lExtEnd         As Long
    Dim lExchGroup      As Long
    Dim eExchAlgo       As UcsTlsCryptoAlgorithmsEnum
    Dim lBlockSize      As Long
    Dim lProtocolVersion As Long
    Dim lSignatureScheme As Long
    Dim cCipherSuites   As Collection
    Dim lIdx            As Long
    Dim vItem           As Variant
    Dim vElem           As Variant
    Dim uKeyInfo        As UcsKeyInfo
    Dim lNameType       As Long
    Dim lNameSize       As Long
    Dim sName           As String
    Dim cAlpnPrefs      As Collection
    Dim lAlpnPref       As Long
    Dim lCompression    As Long
    Dim cPrevRemoteExt  As Collection
    Dim cKeyShareGroups As Collection
    Dim lRawGroup       As Long
    Dim bBadEmsExt      As Boolean
    Dim bClientOffersLegacy As Boolean
    
    On Error GoTo EH
    lExtType = -1
    With uCtx
        Set cPrevRemoteExt = .RemoteExtensions
        Set .RemoteExtensions = New Collection
        Erase .RemoteLegacyRenegInfo
        .ProtocolVersion = IIf((.LocalFeatures And ucsTlsSupportTls12) <> 0 And Not .HelloRetryRequest, TLS_PROTOCOL_VERSION_TLS12, TLS_PROTOCOL_VERSION_TLS13)
        If uInput.Pos + 2 > lInputEnd Then
            GoTo InvalidSize
        End If
        pvBufferReadLong uInput, .RemoteProtocolVersion, Size:=2
        If .RemoteProtocolVersion < TLS_PROTOCOL_VERSION_TLS12 Then
            GoTo UnsupportedProtocol
        End If
        '--- remote random
        If uInput.Pos + TLS_HELLO_RANDOM_SIZE > lInputEnd Then
            GoTo InvalidSize
        End If
        pvBufferReadArray uInput, .RemoteExchRandom, TLS_HELLO_RANDOM_SIZE
        '--- session id
        If uInput.Pos + 1 > lInputEnd Then
            GoTo InvalidSize
        End If
        pvBufferReadBlockStart uInput, BlockSize:=lSize
            If uInput.Pos + lSize > lInputEnd Then
                GoTo InvalidSize
            End If
            If lSize <> 0 And lSize <> TLS_LEGACY_SESSIONID_SIZE Then
                GoTo InvalidSize
            End If
            pvBufferReadArray uInput, .RemoteSessionID, lSize
        pvBufferReadBlockEnd uInput
        '--- ciphersuites
        If uInput.Pos + 2 > lInputEnd Then
            GoTo InvalidSize
        End If
        pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lSize
            lEnd = uInput.Pos + lSize
            If lEnd > lInputEnd Then
                GoTo InvalidSize
            End If
            Set cCipherSuites = New Collection
            Do While uInput.Pos + 1 < lEnd
                pvBufferReadLong uInput, lIdx, Size:=2
                If Not SearchCollection(cCipherSuites, "#" & lIdx) Then
                    cCipherSuites.Add lIdx, "#" & lIdx
                End If
                If lIdx = TLS_CS_EMPTY_RENEGOTIATION_INFO_SCSV And .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                    lIdx = TLS_EXTENSION_RENEGOTIATION_INFO
                    '--- 3.7, Server Behavior: Secure Renegotiation. When a ClientHello is received, the server MUST verify that it does not
                    '---   contain the TLS_EMPTY_RENEGOTIATION_INFO_SCSV SCSV. If the SCSV is present, the server MUST abort the handshake.
                    If SearchCollection(cPrevRemoteExt, "#" & lIdx) Then
                        GoTo SecureRenegotiationFailed
                    End If
                    If Not SearchCollection(.RemoteExtensions, "#" & lIdx) Then
                        .RemoteExtensions.Add lIdx, "#" & lIdx
                    End If
                End If
            Loop
            If uInput.Pos <> lEnd Then
                GoTo InvalidSize
            End If
        pvBufferReadBlockEnd uInput
        '--- compression
        If uInput.Pos + 1 > lInputEnd Then
            GoTo InvalidSize
        End If
        pvBufferReadBlockStart uInput, BlockSize:=lSize
            lEnd = uInput.Pos + lSize
            If lEnd > lInputEnd Then
                GoTo InvalidSize
            End If
            If uInput.Pos < lEnd Then
                lIdx = 1
                Do While uInput.Pos < lEnd
                    pvBufferReadLong uInput, lCompression
                    If lCompression <> 0 And .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                        GoTo InvalidCompression
                    End If
                    If lCompression = 0 Then
                        lIdx = 0
                    End If
                Loop
                If lIdx > 0 Then
                    GoTo InvalidCompression
                End If
            End If
        pvBufferReadBlockEnd uInput
        '--- extensions
        If uInput.Pos + 1 < lInputEnd Then
            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lSize
                lEnd = uInput.Pos + lSize
                If lEnd <> lInputEnd Then
                    GoTo InvalidSize
                End If
                Do While uInput.Pos + 3 < lEnd
                    pvBufferReadLong uInput, lExtType, Size:=2
                    #If ImplUseDebugLog Then
'                        DebugLog MODULE_NAME, FUNC_NAME, "ClientHello " & pvTlsGetExtensionName(lExtType)
                    #End If
                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lExtSize
                        lExtEnd = uInput.Pos + lExtSize
                        If lExtEnd > lEnd Then
                            GoTo InvalidSize
                        End If
                        Select Case lExtType
                        Case TLS_EXTENSION_SERVER_NAME
                            If lExtSize < 2 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                                If uInput.Pos + lBlockSize <> lExtEnd Or lBlockSize = 0 Then
                                    GoTo InvalidSize
                                End If
                                Do While uInput.Pos + 2 < lExtEnd
                                    pvBufferReadLong uInput, lNameType
                                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lNameSize
                                        If uInput.Pos + lNameSize > lExtEnd Or lNameSize = 0 Then
                                            GoTo InvalidSize
                                        End If
                                        If lNameType = TLS_SERVER_NAME_TYPE_HOSTNAME Then
                                            If LenB(.SniRequested) <> 0 Then
                                                GoTo InvalidServerName
                                            End If
                                            pvBufferReadString uInput, .SniRequested, lNameSize
                                            If Not pvIsValidServerName(.SniRequested) Then
                                                GoTo InvalidServerName
                                            End If
                                        Else
                                            uInput.Pos = uInput.Pos + lNameSize '--- skip
                                        End If
                                    pvBufferReadBlockEnd uInput
                                Loop
                                If uInput.Pos <> lExtEnd Then
                                    GoTo InvalidSize
                                End If
                            pvBufferReadBlockEnd uInput
                        Case TLS_EXTENSION_ALPN
                            If lExtSize < 2 Then
                                GoTo InvalidSize
                            End If
                            Set cAlpnPrefs = New Collection
                            For Each vElem In Split(.AlpnProtocols, "|")
                                cAlpnPrefs.Add cAlpnPrefs.Count, "#" & vElem
                            Next
                            lAlpnPref = 1000
                            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                                If uInput.Pos + lBlockSize <> lExtEnd Or lBlockSize = 0 Then
                                    GoTo InvalidSize
                                End If
                                Do While uInput.Pos < lExtEnd
                                    pvBufferReadBlockStart uInput, BlockSize:=lNameSize
                                        If uInput.Pos + lNameSize > lExtEnd Or lNameSize = 0 Then
                                            GoTo InvalidSize
                                        End If
                                        pvBufferReadString uInput, sName, lNameSize
                                        If SearchCollection(cAlpnPrefs, "#" & sName, RetVal:=vElem) Then
                                            If vElem < lAlpnPref Then
                                                .AlpnNegotiated = sName
                                                lAlpnPref = vElem
                                            End If
                                        End If
                                    pvBufferReadBlockEnd uInput
                                Loop
                                If uInput.Pos <> lExtEnd Then
                                    GoTo InvalidSize
                                End If
                            pvBufferReadBlockEnd uInput
                            If LenB(.AlpnNegotiated) = 0 And cAlpnPrefs.Count > 0 Then
                                GoTo NoAlpnNegotiated
                            End If
                        Case IIf((.LocalFeatures And ucsTlsSupportTls13) <> 0, TLS_EXTENSION_KEY_SHARE, -1)
                            If lExtSize < 2 Then
                                GoTo InvalidSize
                            End If
                            Set cKeyShareGroups = New Collection
                            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                                If uInput.Pos + lBlockSize <> lExtEnd Then
                                    GoTo InvalidSize
                                End If
                                Do While uInput.Pos + 3 < lExtEnd
                                    pvBufferReadLong uInput, lExchGroup, Size:=2
                                    lRawGroup = lExchGroup
                                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                                        If lBlockSize = 0 Then
                                            GoTo InvalidRemoteKey
                                        End If
                                        If uInput.Pos + lBlockSize > lExtEnd Then
                                            GoTo InvalidSize
                                        End If
                                        If SearchCollection(cKeyShareGroups, "#" & lRawGroup) Then
                                            GoTo InvalidRemoteKey
                                        End If
                                        cKeyShareGroups.Add lRawGroup, "#" & lRawGroup
                                        If .ExchGroup <> 0 Then
                                            uInput.Pos = uInput.Pos + lBlockSize
                                        Else
                                            If .HelloRetryRequest And lExchGroup <> .HelloRetryExchGroup Then
                                                lExchGroup = 0
                                            End If
                                            eExchAlgo = 0
                                            Select Case lExchGroup
                                            Case TLS_GROUP_X25519
                                                eExchAlgo = ucsTlsAlgoExchX25519
                                            Case TLS_GROUP_SECP256R1
                                                eExchAlgo = ucsTlsAlgoExchSecp256r1
                                            Case TLS_GROUP_SECP384R1
                                                eExchAlgo = ucsTlsAlgoExchSecp384r1
                                            Case TLS_GROUP_SECP521R1, TLS_GROUP_X448
                                                '--- unsupported ecc curves
                                            Case TLS_GROUP_FFDHE_FIRST To TLS_GROUP_FFDHE_LAST
                                                '--- ffdhe
                                            Case TLS_GROUP_FFDHE_PRIVATE_USE_FIRST To TLS_GROUP_FFDHE_PRIVATE_USE_LAST, TLS_GROUP_ECDHE_PRIVATE_USE_FIRST To TLS_GROUP_ECDHE_PRIVATE_USE_LAST
                                                '--- private use
                                            Case Else
                                                If (lExchGroup And &HFF) = lExchGroup \ &H100 And (lExchGroup And &HF) = &HA Then
                                                    '--- grease from RFC8701
                                                Else
                                                    'GoTo UnsupportedExchGroup
                                                End If
                                            End Select
                                            Select Case True
                                            Case eExchAlgo = 0, Not pvCryptoIsSupported(eExchAlgo)
                                                lExchGroup = 0
                                                uInput.Pos = uInput.Pos + lBlockSize
                                            End Select
                                            If lExchGroup <> 0 Then
                                                pvTlsSetupExchGroup uCtx, lExchGroup
                                                pvBufferReadArray uInput, .RemoteExchPublic, lBlockSize
                                                If Not pvTlsCheckRemoteKey(.ExchGroup, .RemoteExchPublic) Then
                                                    GoTo InvalidRemoteKey
                                                End If
                                                #If ImplUseDebugLog Then
                                                    DebugLog MODULE_NAME, FUNC_NAME, "With exchange group " & pvTlsGetExchGroupName(.ExchGroup)
                                                #End If
                                            End If
                                        End If
                                    pvBufferReadBlockEnd uInput
                                Loop
                                If uInput.Pos <> lExtEnd Then
                                    GoTo InvalidSize
                                End If
                            pvBufferReadBlockEnd uInput
                        Case TLS_EXTENSION_SIGNATURE_ALGORITHMS
                            If lExtSize < 2 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                                If uInput.Pos + lBlockSize <> lExtEnd Or lBlockSize = 0 Or lBlockSize Mod 2 <> 0 Then
                                    GoTo InvalidSize
                                End If
                                Do While uInput.Pos + 1 < lExtEnd
                                    pvBufferReadLong uInput, lSignatureScheme, Size:=2
                                    If Not pvTlsSetupServerCertificate(uCtx, uKeyInfo) Then
                                        GoTo UnsupportedCertificate
                                    End If
                                    If pvTlsMatchSignatureScheme(uCtx, lSignatureScheme, uKeyInfo) Then
                                        .SignatureScheme = lSignatureScheme
                                        uInput.Pos = lExtEnd
                                    End If
                                Loop
                                If uInput.Pos <> lExtEnd Then
                                    GoTo InvalidSize
                                End If
                            pvBufferReadBlockEnd uInput
                        Case TLS_EXTENSION_SUPPORTED_GROUPS
                            If lExtSize < 2 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                                If uInput.Pos + lBlockSize <> lExtEnd Or lBlockSize = 0 Or lBlockSize Mod 2 <> 0 Then
                                    GoTo InvalidSize
                                End If
                                Set .RemoteSupportedGroups = New Collection
                                Do While uInput.Pos + 1 < lExtEnd
                                    pvBufferReadLong uInput, lExchGroup, Size:=2
                                    If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                                        Select Case lExchGroup
                                        Case TLS_GROUP_SECP256R1 To TLS_GROUP_SECP521R1, TLS_GROUP_X25519 To TLS_GROUP_X448
                                            '--- ecc curves
                                        Case TLS_GROUP_FFDHE_FIRST To TLS_GROUP_FFDHE_LAST
                                            '--- ffdhe
                                        Case TLS_GROUP_FFDHE_PRIVATE_USE_FIRST To TLS_GROUP_FFDHE_PRIVATE_USE_LAST, TLS_GROUP_ECDHE_PRIVATE_USE_FIRST To TLS_GROUP_ECDHE_PRIVATE_USE_LAST
                                            '--- private use
                                        Case Else
                                            If (lExchGroup And &HFF) = lExchGroup \ &H100 And (lExchGroup And &HF) = &HA Then
                                                '--- grease from RFC8701
                                            Else
                                                'GoTo UnsupportedExchGroup
                                            End If
                                        End Select
                                    End If
                                    If Not SearchCollection(.RemoteSupportedGroups, "#" & lExchGroup) Then
                                        .RemoteSupportedGroups.Add lExchGroup, "#" & lExchGroup
                                    End If
                                Loop
                                If uInput.Pos <> lExtEnd Then
                                    GoTo InvalidSize
                                End If
                            pvBufferReadBlockEnd uInput
                        Case IIf((.LocalFeatures And ucsTlsSupportTls13) <> 0, TLS_EXTENSION_SUPPORTED_VERSIONS, -1)
                            If lExtSize < 1 Then
                                GoTo InvalidSize
                            End If
                            lProtocolVersion = 0
                            pvBufferReadBlockStart uInput, BlockSize:=lBlockSize
                                If uInput.Pos + lBlockSize <> lExtEnd Or lBlockSize = 0 Or lBlockSize Mod 2 <> 0 Then
                                    GoTo InvalidSize
                                End If
                                Do While uInput.Pos + 1 < lExtEnd
                                    pvBufferReadLong uInput, lIdx, Size:=2
                                    If lIdx = TLS_PROTOCOL_VERSION_TLS13 Then
                                        lProtocolVersion = TLS_PROTOCOL_VERSION_TLS13
                                    ElseIf lIdx = TLS_PROTOCOL_VERSION_TLS12 Then
                                        bClientOffersLegacy = True
                                        If lProtocolVersion = 0 And (.LocalFeatures And ucsTlsSupportTls12) <> 0 And Not .HelloRetryRequest Then
                                            lProtocolVersion = TLS_PROTOCOL_VERSION_TLS12
                                        End If
                                    ElseIf lIdx >= &H300 And lIdx < TLS_PROTOCOL_VERSION_TLS12 Then
                                        bClientOffersLegacy = True
                                    End If
                                Loop
                                If uInput.Pos <> lExtEnd Then
                                    GoTo InvalidSize
                                End If
                            pvBufferReadBlockEnd uInput
                            If lProtocolVersion <> TLS_PROTOCOL_VERSION_TLS13 And lProtocolVersion <> TLS_PROTOCOL_VERSION_TLS12 Then
                                GoTo UnsupportedProtocol
                            End If
                            .ProtocolVersion = lProtocolVersion
                        Case IIf((.LocalFeatures And ucsTlsSupportTls12) <> 0, TLS_EXTENSION_RENEGOTIATION_INFO, -1)
                            If lExtSize < 1 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadBlockStart uInput, BlockSize:=lBlockSize
                                If uInput.Pos + lBlockSize <> lExtEnd Then
                                    GoTo InvalidSize
                                End If
                                pvBufferReadArray uInput, .RemoteLegacyRenegInfo, lBlockSize
                            pvBufferReadBlockEnd uInput
                            If Not pvArrayEqual(.RemoteLegacyRenegInfo, .RemoteLegacyVerifyData) Then
                                GoTo SecureRenegotiationFailed
                            End If
                        Case IIf((.LocalFeatures And ucsTlsSupportTls12) <> 0, TLS_EXTENSION_EXTENDED_MASTER_SECRET, -1)
                            If lExtSize <> 0 Then
                                bBadEmsExt = True
                                uInput.Pos = lExtEnd
                            End If
                        Case Else
                            If .HelloRetryRequest Then
                                If Not SearchCollection(cPrevRemoteExt, "#" & lExtType) Then
                                    GoTo UnexpectedExtension
                                End If
                            End If
                            uInput.Pos = uInput.Pos + lExtSize
                        End Select
                        If Not SearchCollection(.RemoteExtensions, "#" & lExtType) Then
                            .RemoteExtensions.Add lExtType, "#" & lExtType
                        End If
                    pvBufferReadBlockEnd uInput
                Loop
                If uInput.Pos <> lEnd Then
                    lExtType = -1
                    GoTo InvalidSize
                End If
            pvBufferReadBlockEnd uInput
        End If
        If Not pvTlsSetupServerCertificate(uCtx, uKeyInfo) Then
            GoTo UnsupportedCertificate
        End If
        '--- match preferred ciphersuites
        For Each vElem In pvTlsGetSortedCipherSuites(.LocalFeatures And IIf(.ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13, ucsTlsSupportTls13, ucsTlsSupportTls12), uKeyInfo.AlgoObjId)
            If SearchCollection(cCipherSuites, "#" & vElem, RetVal:=vItem) Then
                If Not .HelloRetryRequest Or .HelloRetryCipherSuite = vItem Then
                    lCipherSuite = vItem
                    Exit For
                End If
            End If
        Next
        If lCipherSuite = 0 Then
            GoTo NoCipherSuite
        End If
        pvTlsSetupCipherSuite uCtx, lCipherSuite
        If .SignatureScheme = 0 Then
            If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                GoTo NegotiateSignatureFailed
            ElseIf SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_SIGNATURE_ALGORITHMS_CERT) Then
                GoTo NegotiateSignatureFailed
            End If
            If pvTlsMatchSignatureScheme(uCtx, TLS_SIGNATURE_RSA_PKCS1_SHA1, uKeyInfo) Then
                .SignatureScheme = TLS_SIGNATURE_RSA_PKCS1_SHA1
            ElseIf pvTlsMatchSignatureScheme(uCtx, TLS_SIGNATURE_ECDSA_SHA1, uKeyInfo) Then
                .SignatureScheme = TLS_SIGNATURE_ECDSA_SHA1
            Else
                GoTo NegotiateSignatureFailed
            End If
        End If
        If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
            lExtType = TLS_EXTENSION_KEY_SHARE
            If Not SearchCollection(.RemoteExtensions, "#" & lExtType) Then
                GoTo NoExtension
            End If
            If Not cKeyShareGroups Is Nothing Then
                For Each vElem In cKeyShareGroups
                    If pvTlsIsObsoleteGroup(vElem) Or Not SearchCollection(.RemoteSupportedGroups, "#" & vElem) Then
                        GoTo InvalidRemoteKey
                    End If
                Next
            End If
            If Not bClientOffersLegacy And Not .RemoteSupportedGroups Is Nothing Then
                For Each vElem In .RemoteSupportedGroups
                    If pvTlsIsObsoleteGroup(vElem) Then
                        GoTo InvalidRemoteKey
                    End If
                Next
            End If
        Else
            If bBadEmsExt Then
                lExtType = TLS_EXTENSION_EXTENDED_MASTER_SECRET
                GoTo InvalidSize
            End If
            If pvArraySize(.RemoteLegacyVerifyData) > 0 Then
                If Not SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_RENEGOTIATION_INFO) Then
                    GoTo SecureRenegotiationFailed
                End If
            End If
            For Each vElem In Array(TLS_EXTENSION_EXTENDED_MASTER_SECRET, TLS_EXTENSION_ENCRYPT_THEN_MAC, TLS_EXTENSION_RENEGOTIATION_INFO)
                If SearchCollection(cPrevRemoteExt, "#" & vElem) Then
                    If Not SearchCollection(.RemoteExtensions, "#" & vElem) Then
                        GoTo SecureRenegotiationFailed
                    End If
                End If
            Next
        End If
        #If ImplUseDebugLog Then
            DebugLog MODULE_NAME, FUNC_NAME, "Using " & pvTlsGetCipherSuiteName(.CipherSuite) & " from " & .RemoteHostName
        #End If
    End With
    '--- success
    pvTlsParseHandshakeClientHello = True
QH:
    If uKeyInfo.hKey <> 0 Then
        Call CryptDestroyKey(uKeyInfo.hKey)
    End If
    If uKeyInfo.hProv <> 0 Then
        Call CryptReleaseContext(uKeyInfo.hProv, 0)
    End If
    If uKeyInfo.hNKey <> 0 Then
        Call NCryptFreeObject(uKeyInfo.hNKey)
    End If
    Exit Function
UnsupportedCertificate:
    sError = ERR_UNSUPPORTED_CERTIFICATE
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
UnsupportedProtocol:
    sError = Replace(ERR_UNSUPPORTED_PROTOCOL, "%1", "&H" & Hex$(uCtx.RemoteProtocolVersion))
    eAlertCode = uscTlsAlertProtocolVersion
    GoTo QH
NoCipherSuite:
    For Each vElem In cCipherSuites
        sError = sError & ", &H" & Hex$(vElem)
    Next
    sError = Replace(ERR_NO_SUPPORTED_CIPHER_SUITE, "%1", Mid$(sError, 3))
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
InvalidSize:
    sError = IIf(lExtType < 0, ERR_INVALID_SIZE, Replace(ERR_INVALID_SIZE_EXTENSION, "%1", pvTlsGetExtensionName(lExtType)))
    eAlertCode = uscTlsAlertDecodeError
    GoTo QH
InvalidRemoteKey:
    sError = ERR_INVALID_REMOTE_KEY
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
NegotiateSignatureFailed:
    sError = ERR_NEGOTIATE_SIGNATURE_FAILED
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
UnexpectedExtension:
    sError = Replace(ERR_UNEXPECTED_EXTENSION, "%1", pvTlsGetExtensionName(lExtType))
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
NoAlpnNegotiated:
    sError = ERR_NO_ALPN_NEGOTIATED
    eAlertCode = uscTlsAlertNoApplicationProtocol
    GoTo QH
UnsupportedExchGroup:
    sError = Replace(ERR_UNSUPPORTED_EXCH_GROUP, "%1", pvTlsGetExchGroupName(lExchGroup))
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
NoExtension:
    sError = Replace(ERR_NO_EXTENSION, "%1", pvTlsGetExtensionName(lExtType))
    eAlertCode = uscTlsAlertMissingExtension
    GoTo QH
InvalidCompression:
    sError = Replace(ERR_INVALID_COMPRESSION, "%1", lCompression)
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
InvalidServerName:
    sError = Replace(ERR_INVALID_SERVER_NAME, "%1", uCtx.SniRequested)
    eAlertCode = uscTlsAlertIllegalParameter
    GoTo QH
SecureRenegotiationFailed:
    sError = ERR_SECURE_RENEGOTIATION_FAILED
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
EH:
    sError = Err.Description & " [" & Err.Source & "]"
    eAlertCode = uscTlsAlertInternalError
    Resume QH
End Function

Private Function pvTlsParseHandshakeCertificateRequest(uCtx As UcsTlsContext, uInput As UcsBuffer, ByVal lInputEnd As Long, sError As String, eAlertCode As UcsTlsAlertDescriptionsEnum) As Boolean
    Dim lSignatureScheme As Long
    Dim lSize           As Long
    Dim lEnd            As Long
    Dim lBlockSize      As Long
    Dim lBlockEnd       As Long
    Dim lExtType        As Long
    Dim lExtSize        As Long
    Dim lExtEnd         As Long
    Dim baDName()       As Byte
    Dim lDnSize         As Long
    Dim uKeyInfo        As UcsKeyInfo
    Dim baSignatureSchemes() As Byte
    Dim lSigPos         As Long
    Dim oCallback       As Object
    Dim bConfirmed      As Boolean
    
    On Error GoTo EH
    lExtType = -1
    With uCtx
        If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
            If uInput.Pos + 1 > lInputEnd Then
                GoTo InvalidSize
            End If
            pvBufferReadBlockStart uInput, Size:=1, BlockSize:=lSize
                If uInput.Pos + lSize > lInputEnd Then
                    GoTo InvalidSize
                End If
                pvBufferReadArray uInput, .CertRequestContext, lSize
            pvBufferReadBlockEnd uInput
            If uInput.Pos + 2 > lInputEnd Then
                GoTo InvalidSize
            End If
            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lSize
                lEnd = uInput.Pos + lSize
                If lEnd <> lInputEnd Then
                    GoTo InvalidSize
                End If
                Do While uInput.Pos + 3 < lEnd
                    pvBufferReadLong uInput, lExtType, Size:=2
                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lExtSize
                        lExtEnd = uInput.Pos + lExtSize
                        If lExtEnd > lEnd Then
                            GoTo InvalidSize
                        End If
                        Select Case lExtType
                        Case TLS_EXTENSION_SIGNATURE_ALGORITHMS
                            If lExtSize < 2 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                                If uInput.Pos + lBlockSize <> lExtEnd Or lBlockSize = 0 Or lBlockSize Mod 2 <> 0 Then
                                    GoTo InvalidSize
                                End If
                                pvBufferReadArray uInput, baSignatureSchemes, lBlockSize
                            pvBufferReadBlockEnd uInput
                        Case TLS_EXTENSION_CERTIFICATE_AUTHORITIES
                            If lExtSize < 2 Then
                                GoTo InvalidSize
                            End If
                            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lBlockSize
                                lBlockEnd = uInput.Pos + lBlockSize
                                If lBlockEnd <> lExtEnd Or lBlockSize = 0 Then
                                    GoTo InvalidSize
                                End If
                                Set .CertRequestCaDn = New Collection
                                Do While uInput.Pos + 1 < lBlockEnd
                                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lDnSize
                                        If uInput.Pos + lDnSize > lBlockEnd Or lDnSize = 0 Then
                                            GoTo InvalidSize
                                        End If
                                        pvBufferReadArray uInput, baDName, lDnSize
                                        .CertRequestCaDn.Add baDName
                                    pvBufferReadBlockEnd uInput
                                Loop
                                If uInput.Pos <> lBlockEnd Then
                                    GoTo InvalidSize
                                End If
                            pvBufferReadBlockEnd uInput
                        Case Else
                            uInput.Pos = uInput.Pos + lExtSize
                        End Select
                    pvBufferReadBlockEnd uInput
                Loop
                If uInput.Pos <> lEnd Then
                    lExtType = -1
                    GoTo InvalidSize
                End If
            pvBufferReadBlockEnd uInput
        End If
        If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
            If uInput.Pos + 1 > lInputEnd Then
                GoTo InvalidSize
            End If
            pvBufferReadBlockStart uInput, Size:=1, BlockSize:=lSize
                If uInput.Pos + lSize > lInputEnd Then
                    GoTo InvalidSize
                End If
                uInput.Pos = uInput.Pos + lSize '--- skip certificate_types
            pvBufferReadBlockEnd uInput
            If uInput.Pos + 2 > lInputEnd Then
                GoTo InvalidSize
            End If
            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lSize
                If uInput.Pos + lSize > lInputEnd Or lSize = 0 Or lSize Mod 2 <> 0 Then
                    GoTo InvalidSize
                End If
                pvBufferReadArray uInput, baSignatureSchemes, lSize
            pvBufferReadBlockEnd uInput
            If uInput.Pos + 2 > lInputEnd Then
                GoTo InvalidSize
            End If
            pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lSize
                lEnd = uInput.Pos + lSize
                If lEnd <> lInputEnd Then
                    GoTo InvalidSize
                End If
                Set .CertRequestCaDn = New Collection
                Do While uInput.Pos + 1 < lEnd
                    pvBufferReadBlockStart uInput, Size:=2, BlockSize:=lDnSize
                        If uInput.Pos + lDnSize > lEnd Or lDnSize = 0 Then
                            GoTo InvalidSize
                        End If
                        pvBufferReadArray uInput, baDName, lDnSize
                        .CertRequestCaDn.Add baDName
                    pvBufferReadBlockEnd uInput
                Loop
                If uInput.Pos <> lEnd Then
                    GoTo InvalidSize
                End If
            pvBufferReadBlockEnd uInput
        End If
        Do
            If Not pvAsn1DecodePrivateKey(.LocalCertificates, .LocalPrivateKey, uKeyInfo) Then
                GoTo UnsupportedPrivateKey
            End If
            .CertRequestSignatureScheme = -1
            lSigPos = 0
            Do While lSigPos + 1 < pvArraySize(baSignatureSchemes)
                lSignatureScheme = baSignatureSchemes(lSigPos) * &H100& + baSignatureSchemes(lSigPos + 1)
                lSigPos = lSigPos + 2
                If pvTlsMatchSignatureScheme(uCtx, lSignatureScheme, uKeyInfo) Then
                    .CertRequestSignatureScheme = lSignatureScheme
                    Exit Do
                End If
            Loop
            If bConfirmed Then
                bConfirmed = False
            ElseIf .CertRequestSignatureScheme = -1 And .CertCallback <> 0 Then
                Call vbaObjSetAddref(oCallback, .CertCallback)
                bConfirmed = oCallback.FireOnCertificate(.CertRequestCaDn)
            End If
        Loop While bConfirmed
    End With
    '--- success
    pvTlsParseHandshakeCertificateRequest = True
QH:
    If uKeyInfo.hKey <> 0 Then
        Call CryptDestroyKey(uKeyInfo.hKey)
    End If
    If uKeyInfo.hProv <> 0 Then
        Call CryptReleaseContext(uKeyInfo.hProv, 0)
    End If
    If uKeyInfo.hNKey <> 0 Then
        Call NCryptFreeObject(uKeyInfo.hNKey)
    End If
    Exit Function
UnsupportedPrivateKey:
    sError = ERR_UNSUPPORTED_PRIVATE_KEY
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
InvalidSize:
    sError = IIf(lExtType < 0, ERR_INVALID_SIZE, Replace(ERR_INVALID_SIZE_EXTENSION, "%1", pvTlsGetExtensionName(lExtType)))
    eAlertCode = uscTlsAlertDecodeError
    GoTo QH
EH:
    sError = Err.Description & " [" & Err.Source & "]"
    eAlertCode = uscTlsAlertInternalError
    Resume QH
End Function

Private Function pvTlsMatchSignatureScheme(uCtx As UcsTlsContext, ByVal lSignatureScheme As Long, uKeyInfo As UcsKeyInfo) As Boolean
    Dim bHasEnoughBits  As Boolean
     
    Select Case lSignatureScheme
    Case TLS_SIGNATURE_RSA_PSS_RSAE_SHA256, TLS_SIGNATURE_RSA_PSS_RSAE_SHA384, TLS_SIGNATURE_RSA_PSS_RSAE_SHA512, _
            TLS_SIGNATURE_RSA_PSS_PSS_SHA256, TLS_SIGNATURE_RSA_PSS_PSS_SHA384, TLS_SIGNATURE_RSA_PSS_PSS_SHA512
        '--- PSS w/ SHA512 fails on short key lengths (min PSS size is 2 + lHashSize + lSaltSize where lSaltSize=lHashSize)
        bHasEnoughBits = (uKeyInfo.BitLen + 7) \ 8 > 2 + 2 * pvTlsSignatureHashSize(lSignatureScheme)
    End Select
    Select Case lSignatureScheme
    Case TLS_SIGNATURE_RSA_PKCS1_SHA1
        If (uCtx.LocalFeatures And ucsTlsSupportTls12) <> 0 And uCtx.ProtocolVersion <> TLS_PROTOCOL_VERSION_TLS13 Then
            If uKeyInfo.AlgoObjId = szOID_RSA_RSA Then
                pvTlsMatchSignatureScheme = pvCryptoIsSupported(ucsTlsAlgoPaddingPkcs) And pvCryptoIsSupported(ucsTlsAlgoDigestSha1)
            End If
        End If
    Case TLS_SIGNATURE_RSA_PKCS1_SHA224, TLS_SIGNATURE_RSA_PKCS1_SHA256, TLS_SIGNATURE_RSA_PKCS1_SHA384, TLS_SIGNATURE_RSA_PKCS1_SHA512
        If (uCtx.LocalFeatures And ucsTlsSupportTls12) <> 0 And uCtx.ProtocolVersion <> TLS_PROTOCOL_VERSION_TLS13 And (uKeyInfo.hProv = 0 Or OsVersion >= ucsOsvXp) Then
            If uKeyInfo.AlgoObjId = szOID_RSA_RSA Then
                pvTlsMatchSignatureScheme = pvCryptoIsSupported(ucsTlsAlgoPaddingPkcs)
            End If
        End If
    Case TLS_SIGNATURE_RSA_PSS_RSAE_SHA256, TLS_SIGNATURE_RSA_PSS_RSAE_SHA384, TLS_SIGNATURE_RSA_PSS_RSAE_SHA512
        If bHasEnoughBits And uKeyInfo.hProv = 0 Then
            If uKeyInfo.AlgoObjId = szOID_RSA_RSA Then
                pvTlsMatchSignatureScheme = pvCryptoIsSupported(ucsTlsAlgoPaddingPss)
            End If
        End If
    Case TLS_SIGNATURE_RSA_PSS_PSS_SHA256, TLS_SIGNATURE_RSA_PSS_PSS_SHA384, TLS_SIGNATURE_RSA_PSS_PSS_SHA512
        If bHasEnoughBits And uKeyInfo.hProv = 0 Then
            If uKeyInfo.AlgoObjId = szOID_RSA_SSA_PSS Then
                pvTlsMatchSignatureScheme = pvCryptoIsSupported(ucsTlsAlgoPaddingPss)
            End If
        End If
    Case TLS_SIGNATURE_ECDSA_SHA1
        If (uCtx.LocalFeatures And ucsTlsSupportTls12) <> 0 And uCtx.ProtocolVersion <> TLS_PROTOCOL_VERSION_TLS13 And uKeyInfo.hProv = 0 Then
            If uKeyInfo.AlgoObjId = szOID_ECC_PUBLIC_KEY Then
                pvTlsMatchSignatureScheme = True
            ElseIf uKeyInfo.AlgoObjId = szOID_ECC_CURVE_P256 Then
                pvTlsMatchSignatureScheme = pvCryptoIsSupported(ucsTlsAlgoExchSecp256r1)
            ElseIf uKeyInfo.AlgoObjId = szOID_ECC_CURVE_P384 Then
                pvTlsMatchSignatureScheme = pvCryptoIsSupported(ucsTlsAlgoExchSecp384r1)
            ElseIf uKeyInfo.AlgoObjId = szOID_ECC_CURVE_P521 Then
                pvTlsMatchSignatureScheme = pvCryptoIsSupported(ucsTlsAlgoExchSecp521r1)
            End If
        End If
    Case TLS_SIGNATURE_ECDSA_SECP256R1_SHA256, TLS_SIGNATURE_ECDSA_SECP384R1_SHA384, TLS_SIGNATURE_ECDSA_SECP521R1_SHA512
        If uKeyInfo.hProv = 0 Then
            If uKeyInfo.AlgoObjId = szOID_ECC_PUBLIC_KEY Then
                Select Case uKeyInfo.BitLen
                Case 256
                    pvTlsMatchSignatureScheme = (lSignatureScheme = TLS_SIGNATURE_ECDSA_SECP256R1_SHA256)
                Case 384
                    pvTlsMatchSignatureScheme = (lSignatureScheme = TLS_SIGNATURE_ECDSA_SECP384R1_SHA384)
                Case 521
                    pvTlsMatchSignatureScheme = (lSignatureScheme = TLS_SIGNATURE_ECDSA_SECP521R1_SHA512)
                Case 0
                    pvTlsMatchSignatureScheme = True
                End Select
            ElseIf uKeyInfo.AlgoObjId = szOID_ECC_CURVE_P256 And lSignatureScheme = TLS_SIGNATURE_ECDSA_SECP256R1_SHA256 Then
                pvTlsMatchSignatureScheme = pvCryptoIsSupported(ucsTlsAlgoExchSecp256r1)
            ElseIf uKeyInfo.AlgoObjId = szOID_ECC_CURVE_P384 And lSignatureScheme = TLS_SIGNATURE_ECDSA_SECP384R1_SHA384 Then
                pvTlsMatchSignatureScheme = pvCryptoIsSupported(ucsTlsAlgoExchSecp384r1)
            ElseIf uKeyInfo.AlgoObjId = szOID_ECC_CURVE_P521 And lSignatureScheme = TLS_SIGNATURE_ECDSA_SECP521R1_SHA512 Then
                pvTlsMatchSignatureScheme = pvCryptoIsSupported(ucsTlsAlgoExchSecp521r1)
            End If
        End If
    End Select
End Function

Private Function pvTlsCheckRemoteKey(ByVal lExchGroup As Long, baPublic() As Byte) As Boolean
    Const FUNC_NAME     As String = "pvTlsCheckRemoteKey"
    Dim baCompr()       As Byte
    Dim baUncompr()     As Byte
    
    Select Case lExchGroup
    Case TLS_GROUP_X25519
        If pvArraySize(baPublic) <> LNG_X25519_KEYSZ Then
            GoTo QH
        End If
        '--- RFC 7748: bit 255 is masked off by X25519 decoding; reject 0 and 1 after masking
        If (pvArrayAccumulateOr(baPublic, Size:=LNG_X25519_KEYSZ - 1) Or (baPublic(LNG_X25519_KEYSZ - 1) And &H7F)) = 0 Then
            GoTo QH
        End If
        If (pvArrayAccumulateOr(baPublic, Pos:=1, Size:=LNG_X25519_KEYSZ - 1) Or (baPublic(LNG_X25519_KEYSZ - 1) And &H7F)) = 0 And baPublic(0) = 1 Then
            GoTo QH
        End If
    Case TLS_GROUP_SECP256R1
        If pvArraySize(baPublic) <> 2 * LNG_SECP256R1_KEYSZ + 1 Then
            GoTo QH
        End If
        If baPublic(0) <> 4 Then
            GoTo QH
        End If
        pvArrayAllocate baCompr, 1 + LNG_SECP256R1_KEYSZ, FUNC_NAME & ".baCompr"
        baCompr(0) = 2 '--- compressed positive
        Call CopyMemory(baCompr(1), baPublic(1), LNG_SECP256R1_KEYSZ)
        If Not pvCryptoEcdhSecp256r1UncompressKey(baUncompr, baCompr) Then
            GoTo QH
        End If
        If Not pvArrayFastEqual(baUncompr, baPublic) Then
            baCompr(0) = 3 '--- compressed negative
            If Not pvCryptoEcdhSecp256r1UncompressKey(baUncompr, baCompr) Then
                GoTo QH
            End If
            If Not pvArrayFastEqual(baUncompr, baPublic) Then
                GoTo QH
            End If
        End If
    Case TLS_GROUP_SECP384R1
        If pvArraySize(baPublic) <> 2 * LNG_SECP384R1_KEYSZ + 1 Then
            GoTo QH
        End If
        If baPublic(0) <> 4 Then
            GoTo QH
        End If
        pvArrayAllocate baCompr, 1 + LNG_SECP384R1_KEYSZ, FUNC_NAME & ".baCompr"
        baCompr(0) = 2 '--- compressed positive
        Call CopyMemory(baCompr(1), baPublic(1), LNG_SECP384R1_KEYSZ)
        If Not pvCryptoEcdhSecp384r1UncompressKey(baUncompr, baCompr) Then
            GoTo QH
        End If
        If Not pvArrayFastEqual(baUncompr, baPublic) Then
            baCompr(0) = 3 '--- compressed negative
            If Not pvCryptoEcdhSecp384r1UncompressKey(baUncompr, baCompr) Then
                GoTo QH
            End If
            If Not pvArrayFastEqual(baUncompr, baPublic) Then
                GoTo QH
            End If
        End If
    End Select
    '--- success
    pvTlsCheckRemoteKey = True
QH:
End Function

Private Function pvTlsSetupServerCertificate(uCtx As UcsTlsContext, uKeyInfo As UcsKeyInfo) As Boolean
    Dim oCallback       As Object
    Dim cCerts          As Collection
    Dim cPrivKey        As Collection
    Dim bConfirmed      As Boolean
    
    With uCtx
        If LenB(uKeyInfo.AlgoObjId) = 0 Then
            If .CertCallback <> 0 Then
                Call vbaObjSetAddref(oCallback, .CertCallback)
                bConfirmed = oCallback.FireOnServerCertificate(cCerts, cPrivKey)
            End If
            If Not bConfirmed Or cCerts Is Nothing Then
                Set cCerts = .LocalCertificates
                Set cPrivKey = .LocalPrivateKey
            End If
            If Not pvAsn1DecodePrivateKey(cCerts, cPrivKey, uKeyInfo) Then
                GoTo QH
            End If
        End If
    End With
    '--- success
    pvTlsSetupServerCertificate = True
QH:
End Function

Private Function pvTlsIsSupportedExchGroup(ByVal lExchGroup As Long) As Boolean
    Select Case lExchGroup
    Case TLS_GROUP_X25519
        pvTlsIsSupportedExchGroup = pvCryptoIsSupported(ucsTlsAlgoExchX25519)
    Case TLS_GROUP_SECP256R1
        pvTlsIsSupportedExchGroup = pvCryptoIsSupported(ucsTlsAlgoExchSecp256r1)
    Case TLS_GROUP_SECP384R1
        pvTlsIsSupportedExchGroup = pvCryptoIsSupported(ucsTlsAlgoExchSecp384r1)
    End Select
End Function

Private Sub pvTlsSetupExchGroup(uCtx As UcsTlsContext, ByVal lExchGroup As Long)
    Const FUNC_NAME     As String = "pvTlsSetupExchGroup"
    
    With uCtx
        If .ExchGroup <> lExchGroup Then
            .ExchGroup = lExchGroup
            Select Case lExchGroup
            Case TLS_GROUP_X25519
                .ExchAlgo = ucsTlsAlgoExchX25519
                If Not pvCryptoEcdhCurve25519MakeKey(.LocalExchPrivate, .LocalExchPublic) Then
                    ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_GENER_KEYPAIR_FAILED, "%1", "Curve25519")
                End If
            Case TLS_GROUP_SECP256R1
                .ExchAlgo = ucsTlsAlgoExchSecp256r1
                If Not pvCryptoEcdhSecp256r1MakeKey(.LocalExchPrivate, .LocalExchPublic) Then
                    ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_GENER_KEYPAIR_FAILED, "%1", "secp256r1")
                End If
            Case TLS_GROUP_SECP384R1
                .ExchAlgo = ucsTlsAlgoExchSecp384r1
                If Not pvCryptoEcdhSecp384r1MakeKey(.LocalExchPrivate, .LocalExchPublic) Then
                    ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_GENER_KEYPAIR_FAILED, "%1", "secp384r1")
                End If
            Case Else
                ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_UNSUPPORTED_EXCH_GROUP, "%1", pvTlsGetExchGroupName(.ExchGroup))
            End Select
        End If
    End With
End Sub

Private Sub pvTlsSetupExchRsaCertificate(uCtx As UcsTlsContext, baCert() As Byte)
    Const FUNC_NAME     As String = "pvTlsSetupExchRsaCertificate"
    Dim uCertInfo       As UcsKeyInfo
    Dim baEnc()         As Byte
    
    With uCtx
        .ExchAlgo = ucsTlsAlgoExchCertificate
        pvTlsGetRandom .LocalExchPrivate, TLS_LEGACY_SECRET_SIZE
        Call CopyMemory(.LocalExchPrivate(0), TLS_LOCAL_LEGACY_VERSION, 2)
        If Not pvAsn1DecodeCertificate(baCert, uCertInfo) Then
            ErrRaise vbObjectError, FUNC_NAME, ERR_UNSUPPORTED_CERTIFICATE
        End If
        If Not pvCryptoEmePkcs1Encode(baEnc, .LocalExchPrivate, uCertInfo.BitLen) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoEmePkcs1Encode")
        End If
        If Not pvCryptoRsaModExp(baEnc, uCertInfo.PubExp, uCertInfo.Modulus, .LocalExchRsaEncrPriv) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoRsaModExp")
        End If
    End With
End Sub

Private Sub pvTlsSetupExchRsaPreMasterSecret(uCtx As UcsTlsContext, baEnc() As Byte)
    Const FUNC_NAME     As String = "pvTlsSetupExchRsaPreMasterSecret"
    Dim uKeyInfo        As UcsKeyInfo
    Dim baRandom()      As Byte
    Dim baPms()         As Byte
    Dim baDec()         As Byte
    Dim lSize           As Long
    Dim lMask           As Long
    Dim lIdx            As Long
    Dim bValid          As Boolean
    Dim hResult         As Long
    Dim sErrDesc        As String
    
    With uCtx
        .ExchAlgo = ucsTlsAlgoExchCertificate
        If Not pvAsn1DecodePrivateKey(.LocalCertificates, .LocalPrivateKey, uKeyInfo) Then
            sErrDesc = ERR_UNSUPPORTED_PRIVATE_KEY
            GoTo QH
        End If
        '--- RFC 5246 section 7.4.7.1: always generate random fallback PMS unconditionally
        pvTlsGetRandom baRandom, TLS_LEGACY_SECRET_SIZE
        pvArrayAllocate baPms, TLS_LEGACY_SECRET_SIZE, FUNC_NAME & ".baPms"
        If pvArraySize(baEnc) > 0 Then
            If uKeyInfo.hNKey <> 0 Then
                lSize = pvArraySize(baEnc)
                pvArrayAllocate baDec, Clamp(lSize, TLS_LEGACY_SECRET_SIZE), FUNC_NAME & ".baDec"
                hResult = NCryptDecrypt(uKeyInfo.hNKey, baEnc(0), UBound(baEnc) + 1, 0, baDec(0), lSize, lSize, NCRYPT_PAD_PKCS1_FLAG)
                bValid = (hResult >= 0 And lSize = TLS_LEGACY_SECRET_SIZE)
                Call CopyMemory(baPms(0), baDec(0), TLS_LEGACY_SECRET_SIZE)
            ElseIf uKeyInfo.hProv <> 0 And uKeyInfo.hKey <> 0 Then
                baDec = baEnc
                pvArrayReverse baDec
                lSize = UBound(baDec) + 1
                bValid = (CryptDecrypt(uKeyInfo.hKey, 0, 1, 0, baDec(0), lSize) <> 0 And lSize = TLS_LEGACY_SECRET_SIZE)
                If UBound(baDec) + 1 >= TLS_LEGACY_SECRET_SIZE Then
                    Call CopyMemory(baPms(0), baDec(0), TLS_LEGACY_SECRET_SIZE)
                End If
            Else
                If pvCryptoRsaCrtModExp(baEnc, uKeyInfo.PrivExp, uKeyInfo.Modulus, uKeyInfo.Prime1, uKeyInfo.Prime2, uKeyInfo.Coefficient, baDec) Then
                    bValid = pvCryptoEmePkcs1Decode(baPms, baDec, ExpectedSize:=TLS_LEGACY_SECRET_SIZE)
                End If
            End If
        End If
        '--- constant-time version check and selection between decrypted PMS and random fallback
        lMask = (CLng(bValid) And CLng((CLng(baPms(0)) * &H100& + baPms(1)) = .RemoteProtocolVersion)) And &HFF&
        pvArrayAllocate .LocalExchPrivate, TLS_LEGACY_SECRET_SIZE, FUNC_NAME & ".LocalExchPrivate"
        For lIdx = 0 To TLS_LEGACY_SECRET_SIZE - 1
            .LocalExchPrivate(lIdx) = (baPms(lIdx) And lMask) Or (baRandom(lIdx) And (&HFF& Xor lMask))
        Next
    End With
QH:
    If uKeyInfo.hKey <> 0 Then
        Call CryptDestroyKey(uKeyInfo.hKey)
    End If
    If uKeyInfo.hProv <> 0 Then
        Call CryptReleaseContext(uKeyInfo.hProv, 0)
    End If
    If uKeyInfo.hNKey <> 0 Then
        Call NCryptFreeObject(uKeyInfo.hNKey)
    End If
    If LenB(sErrDesc) <> 0 Then
        ErrRaise vbObjectError, FUNC_NAME, sErrDesc
    End If
End Sub

Private Sub pvTlsSetupCipherSuite(uCtx As UcsTlsContext, ByVal lCipherSuite As Long)
    Const FUNC_NAME     As String = "pvTlsSetupCipherSuite"
    
    With uCtx
        If .CipherSuite <> lCipherSuite Then
            .CipherSuite = lCipherSuite
            .BulkAlgo = 0
            .MacSize = 0
            .KeySize = 0
            .IvSize = 0
            .IvExplicitSize = 0
            .TagSize = 0
            .DigestAlgo = 0
            .DigestSize = 0
            .UseRsaKeyTransport = False
            Select Case lCipherSuite
            Case TLS_CS_CHACHA20_POLY1305_SHA256, TLS_CS_ECDHE_RSA_WITH_CHACHA20_POLY1305_SHA256, TLS_CS_ECDHE_ECDSA_WITH_CHACHA20_POLY1305_SHA256, _
                    TLS_CS_AES_128_GCM_SHA256, TLS_CS_ECDHE_RSA_WITH_AES_128_GCM_SHA256, TLS_CS_ECDHE_ECDSA_WITH_AES_128_GCM_SHA256, TLS_CS_RSA_WITH_AES_128_GCM_SHA256
                .DigestAlgo = ucsTlsAlgoDigestSha256
                .DigestSize = LNG_SHA256_HASHSZ
            Case TLS_CS_AES_256_GCM_SHA384, TLS_CS_ECDHE_RSA_WITH_AES_256_GCM_SHA384, TLS_CS_ECDHE_ECDSA_WITH_AES_256_GCM_SHA384, TLS_CS_RSA_WITH_AES_256_GCM_SHA384
                .DigestAlgo = ucsTlsAlgoDigestSha384
                .DigestSize = LNG_SHA384_HASHSZ
            Case TLS_CS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA, TLS_CS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA, TLS_CS_ECDHE_RSA_WITH_AES_256_CBC_SHA, TLS_CS_ECDHE_RSA_WITH_AES_128_CBC_SHA, _
                    TLS_CS_RSA_WITH_AES_128_CBC_SHA, TLS_CS_RSA_WITH_AES_256_CBC_SHA
                .DigestAlgo = ucsTlsAlgoDigestSha256
                .DigestSize = LNG_SHA256_HASHSZ
                .MacAlgo = ucsTlsAlgoDigestSha1
                .MacSize = LNG_SHA1_HASHSZ
#If ImplExoticCiphers Then
            Case TLS_CS_RSA_WITH_AES_128_CBC_SHA256, TLS_CS_RSA_WITH_AES_256_CBC_SHA256, TLS_CS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA256, TLS_CS_ECDHE_RSA_WITH_AES_128_CBC_SHA256
                .DigestAlgo = ucsTlsAlgoDigestSha256
                .DigestSize = LNG_SHA256_HASHSZ
                .MacAlgo = .DigestAlgo
                .MacSize = .DigestSize
            Case TLS_CS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA384, TLS_CS_ECDHE_RSA_WITH_AES_256_CBC_SHA384
                .DigestAlgo = ucsTlsAlgoDigestSha384
                .DigestSize = LNG_SHA384_HASHSZ
                .MacAlgo = .DigestAlgo
                .MacSize = .DigestSize
#End If
            End Select
            Select Case lCipherSuite
            Case TLS_CS_CHACHA20_POLY1305_SHA256, TLS_CS_ECDHE_RSA_WITH_CHACHA20_POLY1305_SHA256, TLS_CS_ECDHE_ECDSA_WITH_CHACHA20_POLY1305_SHA256
                .BulkAlgo = ucsTlsAlgoBulkChacha20Poly1305
                .KeySize = LNG_CHACHA20_KEYSZ
                .IvSize = LNG_CHACHA20POLY1305_IVSZ
                .TagSize = LNG_CHACHA20POLY1305_TAGSZ
            Case TLS_CS_AES_128_GCM_SHA256, TLS_CS_ECDHE_RSA_WITH_AES_128_GCM_SHA256, TLS_CS_ECDHE_ECDSA_WITH_AES_128_GCM_SHA256, TLS_CS_RSA_WITH_AES_128_GCM_SHA256
                .BulkAlgo = ucsTlsAlgoBulkAesGcm128
                .KeySize = LNG_AES128_KEYSZ
                .IvSize = LNG_AESGCM_IVSZ
                If lCipherSuite <> TLS_CS_AES_128_GCM_SHA256 Then
                    .IvExplicitSize = 8
                End If
                .TagSize = LNG_AESGCM_TAGSZ
            Case TLS_CS_AES_256_GCM_SHA384, TLS_CS_ECDHE_RSA_WITH_AES_256_GCM_SHA384, TLS_CS_ECDHE_ECDSA_WITH_AES_256_GCM_SHA384, TLS_CS_RSA_WITH_AES_256_GCM_SHA384
                .BulkAlgo = ucsTlsAlgoBulkAesGcm256
                .KeySize = LNG_AES256_KEYSZ
                .IvSize = LNG_AESGCM_IVSZ
                If lCipherSuite <> TLS_CS_AES_256_GCM_SHA384 Then
                    .IvExplicitSize = 8
                End If
                .TagSize = LNG_AESGCM_TAGSZ
            Case TLS_CS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA, TLS_CS_ECDHE_RSA_WITH_AES_128_CBC_SHA, TLS_CS_RSA_WITH_AES_128_CBC_SHA
                .BulkAlgo = ucsTlsAlgoBulkAesCbc128
                .KeySize = LNG_AES128_KEYSZ
                .IvSize = LNG_AESCBC_IVSZ
                .IvExplicitSize = .IvSize
            Case TLS_CS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA, TLS_CS_ECDHE_RSA_WITH_AES_256_CBC_SHA, TLS_CS_RSA_WITH_AES_256_CBC_SHA
                .BulkAlgo = ucsTlsAlgoBulkAesCbc256
                .KeySize = LNG_AES256_KEYSZ
                .IvSize = LNG_AESCBC_IVSZ
                .IvExplicitSize = .IvSize
#If ImplExoticCiphers Then
            Case TLS_CS_RSA_WITH_AES_128_CBC_SHA256, TLS_CS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA256, TLS_CS_ECDHE_RSA_WITH_AES_128_CBC_SHA256
                .BulkAlgo = ucsTlsAlgoBulkAesCbc128
                .KeySize = LNG_AES128_KEYSZ
                .IvSize = LNG_AESCBC_IVSZ
                .IvExplicitSize = .IvSize
            Case TLS_CS_RSA_WITH_AES_256_CBC_SHA256, TLS_CS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA384, TLS_CS_ECDHE_RSA_WITH_AES_256_CBC_SHA384
                .BulkAlgo = ucsTlsAlgoBulkAesCbc256
                .KeySize = LNG_AES256_KEYSZ
                .IvSize = LNG_AESCBC_IVSZ
                .IvExplicitSize = .IvSize
#End If
            End Select
            Select Case lCipherSuite
            Case TLS_CS_RSA_WITH_AES_128_CBC_SHA, TLS_CS_RSA_WITH_AES_256_CBC_SHA, _
                    TLS_CS_RSA_WITH_AES_128_GCM_SHA256, TLS_CS_RSA_WITH_AES_256_GCM_SHA384
                .UseRsaKeyTransport = True
#If ImplExoticCiphers Then
            Case TLS_CS_RSA_WITH_AES_128_CBC_SHA256, TLS_CS_RSA_WITH_AES_256_CBC_SHA256
                .UseRsaKeyTransport = True
#End If
            End Select
            Select Case lCipherSuite
            Case TLS_CS_AES_128_GCM_SHA256, TLS_CS_AES_256_GCM_SHA384, TLS_CS_CHACHA20_POLY1305_SHA256
                .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13
            End Select
            If .BulkAlgo = 0 Or .DigestAlgo = 0 Then
                ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_UNSUPPORTED_CIPHER_SUITE, "%1", pvTlsGetCipherSuiteName(.CipherSuite))
            End If
        End If
    End With
End Sub

Private Function pvTlsGetSortedCipherSuites(ByVal eFilter As UcsTlsLocalFeaturesEnum, Optional AlgoObjId As String) As Collection
    Const PREF      As Long = &H1000
    Dim oRetVal     As Collection
    Dim bNeedEcdsa  As Boolean
    Dim bNeedRsa    As Boolean
    
    Set oRetVal = New Collection
    If (eFilter And ucsTlsSupportTls13) <> 0 Then
        '--- first if AES preferred over Chacha20
        If pvCryptoIsSupported(PREF + ucsTlsAlgoBulkAesGcm128) And pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm128) Then
            oRetVal.Add TLS_CS_AES_128_GCM_SHA256
        End If
        If pvCryptoIsSupported(PREF + ucsTlsAlgoBulkAesGcm256) And pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm256) Then
            oRetVal.Add TLS_CS_AES_256_GCM_SHA384
        End If
        If pvCryptoIsSupported(ucsTlsAlgoBulkChacha20Poly1305) Then
            oRetVal.Add TLS_CS_CHACHA20_POLY1305_SHA256
        End If
        '--- least preferred AES
        If Not pvCryptoIsSupported(PREF + ucsTlsAlgoBulkAesGcm128) And pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm128) Then
            oRetVal.Add TLS_CS_AES_128_GCM_SHA256
        End If
        If Not pvCryptoIsSupported(PREF + ucsTlsAlgoBulkAesGcm256) And pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm256) Then
            oRetVal.Add TLS_CS_AES_256_GCM_SHA384
        End If
    End If
    If (eFilter And ucsTlsSupportTls12) <> 0 Then
        bNeedEcdsa = (AlgoObjId = szOID_ECC_PUBLIC_KEY Or AlgoObjId = szOID_ECC_CURVE_P256 Or AlgoObjId = szOID_ECC_CURVE_P384 Or AlgoObjId = szOID_ECC_CURVE_P521 Or LenB(AlgoObjId) = 0)
        bNeedRsa = (AlgoObjId = szOID_RSA_RSA Or AlgoObjId = szOID_RSA_SSA_PSS Or LenB(AlgoObjId) = 0)
        '--- first if AES preferred over Chacha20
        If pvCryptoIsSupported(PREF + ucsTlsAlgoBulkAesGcm128) And pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm128) Then
            If bNeedEcdsa Then
                oRetVal.Add TLS_CS_ECDHE_ECDSA_WITH_AES_128_GCM_SHA256
            End If
            If bNeedRsa Then
                oRetVal.Add TLS_CS_ECDHE_RSA_WITH_AES_128_GCM_SHA256
            End If
        End If
        If pvCryptoIsSupported(PREF + ucsTlsAlgoBulkAesGcm256) And pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm256) Then
            If bNeedEcdsa Then
                oRetVal.Add TLS_CS_ECDHE_ECDSA_WITH_AES_256_GCM_SHA384
            End If
            If bNeedRsa Then
                oRetVal.Add TLS_CS_ECDHE_RSA_WITH_AES_256_GCM_SHA384
            End If
        End If
        If pvCryptoIsSupported(ucsTlsAlgoBulkChacha20Poly1305) Then
            If bNeedEcdsa Then
                oRetVal.Add TLS_CS_ECDHE_ECDSA_WITH_CHACHA20_POLY1305_SHA256
            End If
            If bNeedRsa Then
                oRetVal.Add TLS_CS_ECDHE_RSA_WITH_CHACHA20_POLY1305_SHA256
            End If
        End If
        '--- least preferred AES
        If Not pvCryptoIsSupported(PREF + ucsTlsAlgoBulkAesGcm128) And pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm128) Then
            If bNeedEcdsa Then
                oRetVal.Add TLS_CS_ECDHE_ECDSA_WITH_AES_128_GCM_SHA256
            End If
            If bNeedRsa Then
                oRetVal.Add TLS_CS_ECDHE_RSA_WITH_AES_128_GCM_SHA256
            End If
        End If
        If Not pvCryptoIsSupported(PREF + ucsTlsAlgoBulkAesGcm256) And pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm256) Then
            If bNeedEcdsa Then
                oRetVal.Add TLS_CS_ECDHE_ECDSA_WITH_AES_256_GCM_SHA384
            End If
            If bNeedRsa Then
                oRetVal.Add TLS_CS_ECDHE_RSA_WITH_AES_256_GCM_SHA384
            End If
        End If
        '--- legacy AES in CBC mode
#If ImplExoticCiphers Then
        If pvCryptoIsSupported(ucsTlsAlgoBulkAesCbc128) Then
            If bNeedEcdsa Then
                oRetVal.Add TLS_CS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA256
            End If
            If bNeedRsa Then
                oRetVal.Add TLS_CS_ECDHE_RSA_WITH_AES_128_CBC_SHA256
            End If
        End If
        If pvCryptoIsSupported(ucsTlsAlgoBulkAesCbc256) Then
            If bNeedEcdsa Then
                oRetVal.Add TLS_CS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA384
            End If
            If bNeedRsa Then
                oRetVal.Add TLS_CS_ECDHE_RSA_WITH_AES_256_CBC_SHA384
            End If
        End If
#End If
        If pvCryptoIsSupported(ucsTlsAlgoBulkAesCbc128) And bNeedEcdsa Then
            oRetVal.Add TLS_CS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA
        End If
        If pvCryptoIsSupported(ucsTlsAlgoBulkAesCbc128) And bNeedRsa Then
            oRetVal.Add TLS_CS_ECDHE_RSA_WITH_AES_128_CBC_SHA
        End If
        If pvCryptoIsSupported(ucsTlsAlgoBulkAesCbc256) And bNeedEcdsa Then
            oRetVal.Add TLS_CS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA
        End If
        If pvCryptoIsSupported(ucsTlsAlgoBulkAesCbc256) And bNeedRsa Then
            oRetVal.Add TLS_CS_ECDHE_RSA_WITH_AES_256_CBC_SHA
        End If
        '--- no perfect forward secrecy -> least preferred
        If pvCryptoIsSupported(ucsTlsAlgoExchCertificate) And bNeedRsa Then
            If pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm128) Then
                oRetVal.Add TLS_CS_RSA_WITH_AES_128_GCM_SHA256
            End If
            If pvCryptoIsSupported(ucsTlsAlgoBulkAesGcm256) Then
                oRetVal.Add TLS_CS_RSA_WITH_AES_256_GCM_SHA384
            End If
#If ImplExoticCiphers Then
            If pvCryptoIsSupported(ucsTlsAlgoBulkAesCbc128) Then
                oRetVal.Add TLS_CS_RSA_WITH_AES_128_CBC_SHA256
            End If
            If pvCryptoIsSupported(ucsTlsAlgoBulkAesCbc256) Then
                oRetVal.Add TLS_CS_RSA_WITH_AES_256_CBC_SHA256
            End If
#End If
            If pvCryptoIsSupported(ucsTlsAlgoBulkAesCbc128) Then
                oRetVal.Add TLS_CS_RSA_WITH_AES_128_CBC_SHA
            End If
            If pvCryptoIsSupported(ucsTlsAlgoBulkAesCbc256) Then
                oRetVal.Add TLS_CS_RSA_WITH_AES_256_CBC_SHA
            End If
        End If
    End If
    Set pvTlsGetSortedCipherSuites = oRetVal
End Function

Private Sub pvTlsClearLastError(uCtx As UcsTlsContext)
    With uCtx
        .LastErrNumber = 0
        .LastErrSource = vbNullString
        .LastError = vbNullString
        .LastAlertCode = 0
        Set .BlocksStack = Nothing
    End With
End Sub

Private Sub pvTlsSetLastError( _
            uCtx As UcsTlsContext, _
            Optional ByVal ErrNumber As Long, _
            Optional ErrSource As String, _
            Optional ErrDescription As String, _
            Optional ByVal AlertCode As UcsTlsAlertDescriptionsEnum = -1)
    Const FUNC_NAME     As String = "pvTlsSetLastError"
    
    With uCtx
        .LastErrNumber = ErrNumber
        .LastErrSource = ErrSource
        .LastError = ErrDescription
        .LastAlertCode = AlertCode
        If LenB(ErrDescription) = 0 And AlertCode = -1 Then
            Set .BlocksStack = Nothing
        Else
            If AlertCode >= 0 And ErrDescription <> ERR_FATAL_ALERT Then
                pvTlsBuildAlert uCtx, .SendBuffer, AlertCode, TLS_ALERT_LEVEL_FATAL
            End If
            .State = ucsTlsStateClosed
        End If
        #If ImplCaptureTraffic <> 0 Then
            Clipboard.Clear
            Clipboard.SetText TlsConcatCollection(.TrafficDump, vbCrLf)
            #If ImplUseDebugLog Then
                DebugLog MODULE_NAME, FUNC_NAME, "Traffic dump copied to clipboard"
            #End If
        #End If
    End With
End Sub

'= HMAC-based key derivation functions ===================================

Private Sub pvTlsDeriveHandshakeSecrets(uCtx As UcsTlsContext)
    Const FUNC_NAME     As String = "pvTlsDeriveHandshakeSecrets"
    Dim baHandshakeHash() As Byte
    Dim baEarlySecret() As Byte
    Dim baEmptyHash()   As Byte
    Dim baDerivedSecret() As Byte
    Dim baSharedSecret() As Byte
    Dim baEmpty()       As Byte
    Dim baZeroes()      As Byte
    
    With uCtx
        If .HandshakeMessages.Size = 0 Then
            ErrRaise vbObjectError, FUNC_NAME, ERR_NO_HANDSHAKE_MESSAGES
        End If
        pvTlsGetHandshakeHash uCtx, baHandshakeHash
        pvArrayAllocate baZeroes, .DigestSize, FUNC_NAME & ".baZeroes"
        pvTlsHkdfExtract baEarlySecret, .DigestAlgo, baZeroes, baZeroes
        pvTlsGetHash baEmptyHash, .DigestAlgo, baEmpty
        pvTlsHkdfExpandLabel baDerivedSecret, .DigestAlgo, baEarlySecret, "derived", baEmptyHash, .DigestSize
        pvTlsGetSharedSecret baSharedSecret, .ExchAlgo, .LocalExchPrivate, .RemoteExchPublic
        pvTlsHkdfExtract .HandshakeSecret, .DigestAlgo, baDerivedSecret, baSharedSecret
        pvTlsHkdfExpandLabel .RemoteTrafficSecret, .DigestAlgo, .HandshakeSecret, IIf(.IsServer, "c", "s") & " hs traffic", baHandshakeHash, .DigestSize
        pvTlsHkdfExpandLabel .RemoteTrafficKey, .DigestAlgo, .RemoteTrafficSecret, "key", baEmpty, .KeySize
        pvTlsHkdfExpandLabel .RemoteTrafficIV, .DigestAlgo, .RemoteTrafficSecret, "iv", baEmpty, .IvSize
        .RemoteTrafficSeqNo = 0
        pvTlsLogSecret uCtx, IIf(.IsServer, "CLIENT", "SERVER") & "_HANDSHAKE_TRAFFIC_SECRET", .RemoteTrafficSecret
        pvTlsHkdfExpandLabel .LocalTrafficSecret, .DigestAlgo, .HandshakeSecret, IIf(.IsServer, "s", "c") & " hs traffic", baHandshakeHash, .DigestSize
        pvTlsHkdfExpandLabel .LocalTrafficKey, .DigestAlgo, .LocalTrafficSecret, "key", baEmpty, .KeySize
        pvTlsHkdfExpandLabel .LocalTrafficIV, .DigestAlgo, .LocalTrafficSecret, "iv", baEmpty, .IvSize
        .LocalTrafficSeqNo = 0
        pvTlsLogSecret uCtx, IIf(.IsServer, "SERVER", "CLIENT") & "_HANDSHAKE_TRAFFIC_SECRET", .LocalTrafficSecret
    End With
End Sub

Private Sub pvTlsDeriveApplicationSecrets(uCtx As UcsTlsContext, baHandshakeHash() As Byte)
    Const FUNC_NAME     As String = "pvTlsDeriveApplicationSecrets"
    Dim baEmptyHash()   As Byte
    Dim baDerivedSecret() As Byte
    Dim baEmpty()       As Byte
    Dim baZeroes()      As Byte
    
    With uCtx
        If .HandshakeMessages.Size = 0 Then
            ErrRaise vbObjectError, FUNC_NAME, ERR_NO_HANDSHAKE_MESSAGES
        End If
        pvTlsGetHash baEmptyHash, .DigestAlgo, baEmpty
        pvTlsHkdfExpandLabel baDerivedSecret, .DigestAlgo, .HandshakeSecret, "derived", baEmptyHash, .DigestSize
        pvArrayAllocate baZeroes, .DigestSize, FUNC_NAME & ".baZeroes"
        pvTlsHkdfExtract .MasterSecret, .DigestAlgo, baDerivedSecret, baZeroes
        pvTlsHkdfExpandLabel .RemoteTrafficSecret, .DigestAlgo, .MasterSecret, IIf(.IsServer, "c", "s") & " ap traffic", baHandshakeHash, .DigestSize
        pvTlsHkdfExpandLabel .RemoteTrafficKey, .DigestAlgo, .RemoteTrafficSecret, "key", baEmpty, .KeySize
        pvTlsHkdfExpandLabel .RemoteTrafficIV, .DigestAlgo, .RemoteTrafficSecret, "iv", baEmpty, .IvSize
        .RemoteTrafficSeqNo = 0
        pvTlsLogSecret uCtx, IIf(.IsServer, "CLIENT", "SERVER") & "_TRAFFIC_SECRET_0", .RemoteTrafficSecret
        pvTlsHkdfExpandLabel .LocalTrafficSecret, .DigestAlgo, .MasterSecret, IIf(.IsServer, "s", "c") & " ap traffic", baHandshakeHash, .DigestSize
        pvTlsHkdfExpandLabel .LocalTrafficKey, .DigestAlgo, .LocalTrafficSecret, "key", baEmpty, .KeySize
        pvTlsHkdfExpandLabel .LocalTrafficIV, .DigestAlgo, .LocalTrafficSecret, "iv", baEmpty, .IvSize
        .LocalTrafficSeqNo = 0
        pvTlsLogSecret uCtx, IIf(.IsServer, "SERVER", "CLIENT") & "_TRAFFIC_SECRET_0", .LocalTrafficSecret
    End With
End Sub

Private Sub pvTlsDeriveKeyUpdate(uCtx As UcsTlsContext, ByVal bLocalUpdate As Boolean)
    Const FUNC_NAME     As String = "pvTlsDeriveKeyUpdate"
    Dim baEmpty()       As Byte
    
    With uCtx
        If pvArraySize(.RemoteTrafficSecret) = 0 Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_NO_PREVIOUS_SECRET, "%1", "RemoteTrafficSecret")
        End If
        pvTlsHkdfExpandLabel .RemoteTrafficSecret, .DigestAlgo, .RemoteTrafficSecret, "traffic upd", baEmpty, .DigestSize
        pvTlsHkdfExpandLabel .RemoteTrafficKey, .DigestAlgo, .RemoteTrafficSecret, "key", baEmpty, .KeySize
        pvTlsHkdfExpandLabel .RemoteTrafficIV, .DigestAlgo, .RemoteTrafficSecret, "iv", baEmpty, .IvSize
        .RemoteTrafficSeqNo = 0
        pvTlsLogSecret uCtx, IIf(.IsServer, "CLIENT", "SERVER") & "_TRAFFIC_SECRET_0", .RemoteTrafficSecret
        If bLocalUpdate Then
            If pvArraySize(.LocalTrafficSecret) = 0 Then
                ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_NO_PREVIOUS_SECRET, "%1", "LocalTrafficSecret")
            End If
            pvTlsHkdfExpandLabel .LocalTrafficSecret, .DigestAlgo, .LocalTrafficSecret, "traffic upd", baEmpty, .DigestSize
            pvTlsHkdfExpandLabel .LocalTrafficKey, .DigestAlgo, .LocalTrafficSecret, "key", baEmpty, .KeySize
            pvTlsHkdfExpandLabel .LocalTrafficIV, .DigestAlgo, .LocalTrafficSecret, "iv", baEmpty, .IvSize
            .LocalTrafficSeqNo = 0
            pvTlsLogSecret uCtx, IIf(.IsServer, "SERVER", "CLIENT") & "_TRAFFIC_SECRET_0", .LocalTrafficSecret
        End If
    End With
End Sub

Private Sub pvTlsHkdfExpandLabel(baRetVal() As Byte, ByVal eHash As UcsTlsCryptoAlgorithmsEnum, baKey() As Byte, ByVal sLabel As String, baContext() As Byte, ByVal lSize As Long)
    Const FUNC_NAME     As String = "pvTlsHkdfExpandLabel"
    Dim uOutput         As UcsBuffer
    Dim uInfo           As UcsBuffer
    Dim uInput          As UcsBuffer
    Dim lIdx            As Long
    Dim baLast()        As Byte
    
    sLabel = "tls13 " & sLabel
    pvArrayAllocate uInfo.Data, 3 + Len(sLabel) + 1 + pvArraySize(baContext), FUNC_NAME & ".uInfo"
    pvBufferWriteLong uInfo, lSize, Size:=2
    pvBufferWriteLong uInfo, Len(sLabel)
    pvBufferWriteString uInfo, sLabel
    pvBufferWriteLong uInfo, pvArraySize(baContext)
    pvBufferWriteArray uInfo, baContext
    pvBufferWriteEOF uInfo
    lIdx = 1
    Do While uOutput.Size < lSize
        uInput.Size = 0
        pvBufferWriteArray uInput, baLast
        pvBufferWriteArray uInput, uInfo.Data
        pvBufferWriteLong uInput, lIdx
        pvBufferWriteEOF uInput
        pvTlsGetHmac baLast, eHash, baKey, uInput.Data
        pvBufferWriteArray uOutput, baLast
        lIdx = lIdx + 1
    Loop
    uOutput.Size = lSize
    pvBufferWriteEOF uOutput
    baRetVal = uOutput.Data
End Sub

Private Sub pvTlsHkdfExtract(baRetVal() As Byte, ByVal eHash As UcsTlsCryptoAlgorithmsEnum, baKey() As Byte, baInput() As Byte)
    pvTlsGetHmac baRetVal, eHash, baKey, baInput
End Sub

'= legacy PRF-based key derivation functions =============================

Private Sub pvTlsDeriveLegacySecrets(uCtx As UcsTlsContext)
    Const FUNC_NAME     As String = "pvTlsDeriveLegacySecrets"
    Dim baPreMasterSecret() As Byte
    Dim baHandshakeHash() As Byte
    Dim uRandom         As UcsBuffer
    Dim uExpanded       As UcsBuffer
    
    With uCtx
        If pvArraySize(.RemoteExchRandom) = 0 Then
            ErrRaise vbObjectError, FUNC_NAME, ERR_NO_REMOTE_RANDOM
        End If
        pvTlsGetSharedSecret baPreMasterSecret, .ExchAlgo, .LocalExchPrivate, .RemoteExchPublic
        #If (ImplCaptureTraffic And 2) <> 0 Then
            .TrafficDump.Add FUNC_NAME & ".baPreMasterSecret" & vbCrLf & TlsDesignDumpArray(baPreMasterSecret)
        #End If
        If SearchCollection(.RemoteExtensions, "#" & TLS_EXTENSION_EXTENDED_MASTER_SECRET) Then
            pvTlsGetHandshakeHash uCtx, baHandshakeHash
            pvTlsKdfLegacyPrf .MasterSecret, .DigestAlgo, baPreMasterSecret, "extended master secret", baHandshakeHash, TLS_LEGACY_SECRET_SIZE
        Else
            If uCtx.IsServer Then
                pvBufferWriteArray uRandom, .RemoteExchRandom
                pvBufferWriteArray uRandom, .LocalExchRandom
            Else
                pvBufferWriteArray uRandom, .LocalExchRandom
                pvBufferWriteArray uRandom, .RemoteExchRandom
            End If
            pvBufferWriteEOF uRandom
            pvTlsKdfLegacyPrf .MasterSecret, .DigestAlgo, baPreMasterSecret, "master secret", uRandom.Data, TLS_LEGACY_SECRET_SIZE
        End If
        pvTlsLogSecret uCtx, "CLIENT_RANDOM", .MasterSecret
        #If (ImplCaptureTraffic And 2) <> 0 Then
            .TrafficDump.Add FUNC_NAME & ".MasterSecret" & vbCrLf & TlsDesignDumpArray(.MasterSecret)
        #End If
        uRandom.Size = 0
        If uCtx.IsServer Then
            pvBufferWriteArray uRandom, .LocalExchRandom
            pvBufferWriteArray uRandom, .RemoteExchRandom
        Else
            pvBufferWriteArray uRandom, .RemoteExchRandom
            pvBufferWriteArray uRandom, .LocalExchRandom
        End If
        pvBufferWriteEOF uRandom
        pvTlsKdfLegacyPrf uExpanded.Data, .DigestAlgo, .MasterSecret, "key expansion", uRandom.Data, 2 * (.MacSize + .KeySize + .IvSize)
        #If (ImplCaptureTraffic And 2) <> 0 Then
            .TrafficDump.Add FUNC_NAME & ".uExpanded.Data" & vbCrLf & TlsDesignDumpArray(uExpanded.Data)
        #End If
        If uCtx.IsServer Then
            pvBufferReadArray uExpanded, .RemoteLegacyNextMacKey, .MacSize  '--- not used w/ AEAD
            pvBufferReadArray uExpanded, .LocalLegacyNextMacKey, .MacSize   '--- not used w/ AEAD
        Else
            pvBufferReadArray uExpanded, .LocalLegacyNextMacKey, .MacSize   '--- not used w/ AEAD
            pvBufferReadArray uExpanded, .RemoteLegacyNextMacKey, .MacSize  '--- not used w/ AEAD
        End If
        If uCtx.IsServer Then
            pvBufferReadArray uExpanded, .RemoteLegacyNextTrafficKey, .KeySize
            pvBufferReadArray uExpanded, .LocalLegacyNextTrafficKey, .KeySize
        Else
            pvBufferReadArray uExpanded, .LocalLegacyNextTrafficKey, .KeySize
            pvBufferReadArray uExpanded, .RemoteLegacyNextTrafficKey, .KeySize
        End If
        If uCtx.IsServer Then
            pvTlsGetRandom .RemoteLegacyNextTrafficIV, .IvSize
            pvBufferReadBlob uExpanded, VarPtr(.RemoteLegacyNextTrafficIV(0)), .IvSize - .IvExplicitSize
            pvTlsGetRandom .LocalLegacyNextTrafficIV, .IvSize
            pvBufferReadBlob uExpanded, VarPtr(.LocalLegacyNextTrafficIV(0)), .IvSize - .IvExplicitSize
        Else
            pvTlsGetRandom .LocalLegacyNextTrafficIV, .IvSize
            pvBufferReadBlob uExpanded, VarPtr(.LocalLegacyNextTrafficIV(0)), .IvSize - .IvExplicitSize
            pvTlsGetRandom .RemoteLegacyNextTrafficIV, .IvSize
            pvBufferReadBlob uExpanded, VarPtr(.RemoteLegacyNextTrafficIV(0)), .IvSize - .IvExplicitSize
        End If
    End With
End Sub

Private Sub pvTlsKdfLegacyPrf(baRetVal() As Byte, ByVal eHash As UcsTlsCryptoAlgorithmsEnum, baKey() As Byte, ByVal sLabel As String, baContext() As Byte, ByVal lSize As Long)
    Dim uOutput         As UcsBuffer
    Dim uSeed           As UcsBuffer
    Dim uInput          As UcsBuffer
    Dim baLast()        As Byte
    Dim baHmac()        As Byte
    Dim baTemp()        As Byte
    
    '--- for TLS 1.2 -- PRF(secret, label, seed) = P_<hash>(secret, label + seed)
    pvBufferWriteString uSeed, sLabel
    pvBufferWriteArray uSeed, baContext
    pvBufferWriteEOF uSeed
    baLast = uSeed.Data
    Do While uOutput.Size < lSize
        baTemp = baLast
        pvTlsGetHmac baLast, eHash, baKey, baTemp
        pvBufferWriteArray uInput, baLast
        pvBufferWriteArray uInput, uSeed.Data
        pvBufferWriteEOF uInput
        pvTlsGetHmac baHmac, eHash, baKey, uInput.Data
        pvBufferWriteArray uOutput, baHmac
    Loop
    uOutput.Size = lSize
    pvBufferWriteEOF uOutput
    baRetVal = uOutput.Data
End Sub

Private Sub pvTlsGetHandshakeHash(uCtx As UcsTlsContext, baRetVal() As Byte)
    Const FUNC_NAME     As String = "pvTlsGetHandshakeHash"
    
    With uCtx
        pvTlsGetHash baRetVal, .DigestAlgo, .HandshakeMessages.Data, Size:=.HandshakeMessages.Size
        #If (ImplCaptureTraffic And 2) <> 0 Then
            .TrafficDump.Add FUNC_NAME & ".baRetVal" & vbCrLf & TlsDesignDumpArray(baRetVal)
        #End If
    End With
End Sub

Private Sub pvTlsAppendHandshakeHash(uCtx As UcsTlsContext, baInput() As Byte, ByVal lPos As Long, ByVal lSize As Long)
    Const FUNC_NAME     As String = "pvTlsAppendHandshakeHash"
    
    With uCtx
        #If (ImplCaptureTraffic And 2) <> 0 Then
            .TrafficDump.Add FUNC_NAME & ".baInput(" & lSize & ")" & vbCrLf & TlsDesignDumpArray(baInput, lPos, lSize)
        #End If
        pvBufferWriteBlob .HandshakeMessages, VarPtr(baInput(lPos)), lSize
    End With
End Sub

Private Sub pvTlsResetHandshakeHash(uCtx As UcsTlsContext)
    With uCtx
        .HandshakeMessages.Size = 0
        pvBufferWriteEOF .HandshakeMessages
    End With
End Sub

Private Sub pvTlsLogSecret(uCtx As UcsTlsContext, sLabel As String, baSecret() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1)
    Dim sFileName       As String
    Dim nFile           As Integer
    
    On Error GoTo EH
    sFileName = String$(1000, 0)
    Call GetEnvironmentVariable("SSLKEYLOGFILE", sFileName, Len(sFileName) + 1)
    sFileName = Left$(sFileName, InStr(sFileName, vbNullChar) - 1)
    If LenB(sFileName) <> 0 Then
        If Size < 0 Then
            Size = pvArraySize(baSecret) - Pos
        End If
        nFile = FreeFile
        Open sFileName For Append Shared As nFile
        Print #nFile, sLabel & " " & pvToHex(VarPtr(uCtx.LocalExchRandom(0)), UBound(uCtx.LocalExchRandom) + 1) & " " & pvToHex(VarPtr(baSecret(Pos)), Size)
        Close nFile
    End If
EH:
End Sub

'= crypto wrappers =======================================================

Private Sub pvTlsGetRandom(baRetVal() As Byte, ByVal lSize As Long)
    Const FUNC_NAME     As String = "pvTlsGetRandom"
    
    If lSize > 0 Then
        pvArrayAllocate baRetVal, lSize, FUNC_NAME & ".baRetVal"
        pvCryptoRandomBytes VarPtr(baRetVal(0)), lSize
    Else
        baRetVal = vbNullString
    End If
End Sub

Private Sub pvTlsGetHash(baRetVal() As Byte, ByVal eHash As UcsTlsCryptoAlgorithmsEnum, baInput() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1)
    Const FUNC_NAME     As String = "pvTlsGetHash"

    Select Case eHash
    Case ucsTlsAlgoDigestSha1
        If Not pvCryptoHashSha1(baRetVal, baInput, Pos, Size) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha1")
        End If
    Case ucsTlsAlgoDigestSha256
        If Not pvCryptoHashSha256(baRetVal, baInput, Pos, Size) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha256")
        End If
    Case ucsTlsAlgoDigestSha384
        If Not pvCryptoHashSha384(baRetVal, baInput, Pos, Size) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha384")
        End If
    Case ucsTlsAlgoDigestSha512
        If Not pvCryptoHashSha512(baRetVal, baInput, Pos, Size) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha512")
        End If
    Case Else
        ErrRaise vbObjectError, FUNC_NAME, "Unsupported hash type " & eHash
    End Select
End Sub

Private Sub pvTlsGetHmac(baRetVal() As Byte, ByVal eHash As UcsTlsCryptoAlgorithmsEnum, baKey() As Byte, baInput() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1)
    Const FUNC_NAME     As String = "pvTlsGetHmac"
    
    Select Case eHash
    Case ucsTlsAlgoDigestSha1
        If Not pvCryptoHmacSha1(baRetVal, baKey, baInput, Pos, Size) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHmacSha1")
        End If
    Case ucsTlsAlgoDigestSha256
        If Not pvCryptoHmacSha256(baRetVal, baKey, baInput, Pos, Size) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHmacSha256")
        End If
    Case ucsTlsAlgoDigestSha384
        If Not pvCryptoHmacSha384(baRetVal, baKey, baInput, Pos, Size) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHmacSha384")
        End If
    Case Else
        ErrRaise vbObjectError, FUNC_NAME, "Unsupported HMAC type " & eHash
    End Select
End Sub

Private Sub pvTlsGetHelloRetryRandom(baRetVal() As Byte)
    pvArrayByte baRetVal, &HCF, &H21, &HAD, &H74, &HE5, &H9A, &H61, &H11, &HBE, &H1D, &H8C, &H2, &H1E, &H65, &HB8, &H91, &HC2, &HA2, &H11, &H16, &H7A, &HBB, &H8C, &H5E, &H7, &H9E, &H9, &HE2, &HC8, &HA8, &H33, &H9C
End Sub

Private Function pvTlsBulkDecrypt(ByVal eBulk As UcsTlsCryptoAlgorithmsEnum, baRemoteIV() As Byte, baRemoteKey() As Byte, baAad() As Byte, ByVal lAadPos As Long, ByVal lAadSize As Long, baBuffer() As Byte, ByVal lPos As Long, ByVal lSize As Long) As Boolean
    Const FUNC_NAME     As String = "pvTlsBulkDecrypt"
    
    Select Case eBulk
    Case ucsTlsAlgoBulkChacha20Poly1305
        If Not pvCryptoBulkChacha20Poly1305Decrypt(baRemoteIV, baRemoteKey, baAad, lAadPos, lAadSize, baBuffer, lPos, lSize) Then
            GoTo QH
        End If
    Case ucsTlsAlgoBulkAesGcm128, ucsTlsAlgoBulkAesGcm256
        If Not pvCryptoBulkAesGcmDecrypt(baRemoteIV, baRemoteKey, baAad, lAadPos, lAadSize, baBuffer, lPos, lSize) Then
            GoTo QH
        End If
    Case ucsTlsAlgoBulkAesCbc128, ucsTlsAlgoBulkAesCbc256
        If Not pvCryptoBulkAesCbcDecrypt(baRemoteIV, baRemoteKey, baBuffer, lPos, lSize) Then
            GoTo QH
        End If
    Case Else
        ErrRaise vbObjectError, FUNC_NAME, "Unsupported bulk type " & eBulk
    End Select
    '--- success
    pvTlsBulkDecrypt = True
QH:
End Function

Private Sub pvTlsBulkEncrypt(ByVal eBulk As UcsTlsCryptoAlgorithmsEnum, baLocalIV() As Byte, baLocalKey() As Byte, baAad() As Byte, ByVal lAadPos As Long, ByVal lAadSize As Long, baBuffer() As Byte, ByVal lPos As Long, ByVal lSize As Long)
    Const FUNC_NAME     As String = "pvTlsBulkEncrypt"
    
    Select Case eBulk
    Case ucsTlsAlgoBulkChacha20Poly1305
        If Not pvCryptoBulkChacha20Poly1305Encrypt(baLocalIV, baLocalKey, baAad, lAadPos, lAadSize, baBuffer, lPos, lSize) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_ENCRYPTION_FAILED, "%1", "CryptoBulkChacha20Poly1305Encrypt")
        End If
    Case ucsTlsAlgoBulkAesGcm128, ucsTlsAlgoBulkAesGcm256
        If Not pvCryptoBulkAesGcmEncrypt(baLocalIV, baLocalKey, baAad, lAadPos, lAadSize, baBuffer, lPos, lSize) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_ENCRYPTION_FAILED, "%1", "CryptoBulkAesGcmEncrypt")
        End If
    Case ucsTlsAlgoBulkAesCbc128, ucsTlsAlgoBulkAesCbc256
        If Not pvCryptoBulkAesCbcEncrypt(baLocalIV, baLocalKey, baBuffer, lPos, lSize) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_ENCRYPTION_FAILED, "%1", "CryptoBulkAesCbcEncrypt")
        End If
    Case Else
        ErrRaise vbObjectError, FUNC_NAME, "Unsupported bulk type " & eBulk
    End Select
End Sub

Private Sub pvTlsGetSharedSecret(baRetVal() As Byte, ByVal eKeyX As UcsTlsCryptoAlgorithmsEnum, baPriv() As Byte, baPub() As Byte)
    Const FUNC_NAME     As String = "pvTlsGetSharedSecret"
    
    Select Case eKeyX
    Case ucsTlsAlgoExchX25519
        If Not pvCryptoEcdhCurve25519SharedSecret(baRetVal, baPriv, baPub) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoEcdhCurve25519SharedSecret")
        End If
    Case ucsTlsAlgoExchSecp256r1
        If Not pvCryptoEcdhSecp256r1SharedSecret(baRetVal, baPriv, baPub) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoEcdhSecp256r1SharedSecret")
        End If
    Case ucsTlsAlgoExchSecp384r1
        If Not pvCryptoEcdhSecp384r1SharedSecret(baRetVal, baPriv, baPub) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoEcdhSecp384r1SharedSecret")
        End If
    Case ucsTlsAlgoExchCertificate
        baRetVal = baPriv
    Case Else
        ErrRaise vbObjectError, FUNC_NAME, "Unsupported exchange " & eKeyX
    End Select
End Sub

Private Function pvTlsGetExchGroupName(ByVal lExchGroup As Long) As String
    Select Case lExchGroup
    Case TLS_GROUP_X25519
        pvTlsGetExchGroupName = "X25519"
    Case TLS_GROUP_X448
        pvTlsGetExchGroupName = "X448"
    Case TLS_GROUP_SECP256R1
        pvTlsGetExchGroupName = "secp256r1"
    Case TLS_GROUP_SECP384R1
        pvTlsGetExchGroupName = "secp384r1"
    Case TLS_GROUP_SECP521R1
        pvTlsGetExchGroupName = "secp521r1"
    Case Else
        pvTlsGetExchGroupName = Replace(STR_UNKNOWN, "%1", "0x" & Hex$(lExchGroup))
    End Select
End Function

Private Function pvTlsGetCipherSuiteName(ByVal lCipherSuite As Long) As String
    Select Case lCipherSuite
    Case TLS_CS_AES_128_GCM_SHA256
        pvTlsGetCipherSuiteName = "TLS_AES_128_GCM_SHA256"
    Case TLS_CS_AES_256_GCM_SHA384
        pvTlsGetCipherSuiteName = "TLS_AES_256_GCM_SHA384"
    Case TLS_CS_CHACHA20_POLY1305_SHA256
        pvTlsGetCipherSuiteName = "TLS_CHACHA20_POLY1305_SHA256"
    Case TLS_CS_ECDHE_ECDSA_WITH_AES_128_GCM_SHA256
        pvTlsGetCipherSuiteName = "ECDHE-ECDSA-AES128-GCM-SHA256"
    Case TLS_CS_ECDHE_ECDSA_WITH_AES_256_GCM_SHA384
        pvTlsGetCipherSuiteName = "ECDHE-ECDSA-AES256-GCM-SHA384"
    Case TLS_CS_ECDHE_RSA_WITH_AES_128_GCM_SHA256
        pvTlsGetCipherSuiteName = "ECDHE-RSA-AES128-GCM-SHA256"
    Case TLS_CS_ECDHE_RSA_WITH_AES_256_GCM_SHA384
        pvTlsGetCipherSuiteName = "ECDHE-RSA-AES256-GCM-SHA384"
    Case TLS_CS_ECDHE_RSA_WITH_CHACHA20_POLY1305_SHA256
        pvTlsGetCipherSuiteName = "ECDHE-RSA-CHACHA20-POLY1305"
    Case TLS_CS_ECDHE_ECDSA_WITH_CHACHA20_POLY1305_SHA256
        pvTlsGetCipherSuiteName = "ECDHE-ECDSA-CHACHA20-POLY1305"
    Case TLS_CS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA
        pvTlsGetCipherSuiteName = "ECDHE-ECDSA-AES128-SHA"
    Case TLS_CS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA
        pvTlsGetCipherSuiteName = "ECDHE-ECDSA-AES256-SHA"
    Case TLS_CS_ECDHE_RSA_WITH_AES_128_CBC_SHA
        pvTlsGetCipherSuiteName = "ECDHE-RSA-AES128-SHA"
    Case TLS_CS_ECDHE_RSA_WITH_AES_256_CBC_SHA
        pvTlsGetCipherSuiteName = "ECDHE-RSA-AES256-SHA"
    Case TLS_CS_RSA_WITH_AES_128_GCM_SHA256
        pvTlsGetCipherSuiteName = "AES128-GCM-SHA256"
    Case TLS_CS_RSA_WITH_AES_256_GCM_SHA384
        pvTlsGetCipherSuiteName = "AES256-GCM-SHA384"
    Case TLS_CS_RSA_WITH_AES_128_CBC_SHA
        pvTlsGetCipherSuiteName = "AES128-SHA"
    Case TLS_CS_RSA_WITH_AES_256_CBC_SHA
        pvTlsGetCipherSuiteName = "AES256-SHA"
    Case TLS_CS_RSA_WITH_AES_128_CBC_SHA256
        pvTlsGetCipherSuiteName = "AES128-SHA256"
    Case TLS_CS_RSA_WITH_AES_256_CBC_SHA256
        pvTlsGetCipherSuiteName = "AES256-SHA256"
    Case TLS_CS_ECDHE_ECDSA_WITH_AES_128_CBC_SHA256
        pvTlsGetCipherSuiteName = "ECDHE-ECDSA-AES128-SHA256"
    Case TLS_CS_ECDHE_ECDSA_WITH_AES_256_CBC_SHA384
        pvTlsGetCipherSuiteName = "ECDHE-ECDSA-AES256-SHA384"
    Case TLS_CS_ECDHE_RSA_WITH_AES_128_CBC_SHA256
        pvTlsGetCipherSuiteName = "ECDHE-RSA-AES128-SHA256"
    Case TLS_CS_ECDHE_RSA_WITH_AES_256_CBC_SHA384
        pvTlsGetCipherSuiteName = "ECDHE-RSA-AES256-SHA384"
    Case Else
        pvTlsGetCipherSuiteName = Replace(STR_UNKNOWN, "%1", "0x" & Hex$(lCipherSuite))
    End Select
End Function

Private Function pvTlsGetSignatureName(ByVal lSignatureScheme As Long) As String
    Select Case lSignatureScheme
    Case TLS_SIGNATURE_RSA_PKCS1_SHA1
        pvTlsGetSignatureName = "RSA_PKCS1_SHA1"
    Case TLS_SIGNATURE_ECDSA_SHA1
        pvTlsGetSignatureName = "ECDSA_SHA1"
    Case TLS_SIGNATURE_RSA_PKCS1_SHA224
        pvTlsGetSignatureName = "RSA_PKCS1_SHA224"
    Case TLS_SIGNATURE_RSA_PKCS1_SHA256
        pvTlsGetSignatureName = "RSA_PKCS1_SHA256"
    Case TLS_SIGNATURE_RSA_PKCS1_SHA384
        pvTlsGetSignatureName = "RSA_PKCS1_SHA384"
    Case TLS_SIGNATURE_RSA_PKCS1_SHA512
        pvTlsGetSignatureName = "RSA_PKCS1_SHA512"
    Case TLS_SIGNATURE_ECDSA_SECP256R1_SHA256
        pvTlsGetSignatureName = "ECDSA_SECP256R1_SHA256"
    Case TLS_SIGNATURE_ECDSA_SECP384R1_SHA384
        pvTlsGetSignatureName = "ECDSA_SECP384R1_SHA384"
    Case TLS_SIGNATURE_ECDSA_SECP521R1_SHA512
        pvTlsGetSignatureName = "ECDSA_SECP521R1_SHA512"
    Case TLS_SIGNATURE_RSA_PSS_RSAE_SHA256
        pvTlsGetSignatureName = "RSA_PSS_RSAE_SHA256"
    Case TLS_SIGNATURE_RSA_PSS_RSAE_SHA384
        pvTlsGetSignatureName = "RSA_PSS_RSAE_SHA384"
    Case TLS_SIGNATURE_RSA_PSS_RSAE_SHA512
        pvTlsGetSignatureName = "RSA_PSS_RSAE_SHA512"
    Case TLS_SIGNATURE_RSA_PSS_PSS_SHA256
        pvTlsGetSignatureName = "RSA_PSS_PSS_SHA256"
    Case TLS_SIGNATURE_RSA_PSS_PSS_SHA384
        pvTlsGetSignatureName = "RSA_PSS_PSS_SHA384"
    Case TLS_SIGNATURE_RSA_PSS_PSS_SHA512
        pvTlsGetSignatureName = "RSA_PSS_PSS_SHA512"
    Case Else
        pvTlsGetSignatureName = Replace(STR_UNKNOWN, "%1", "0x" & Hex$(lSignatureScheme))
    End Select
End Function

Private Function pvTlsGetHashName(ByVal eAlgo As UcsTlsCryptoAlgorithmsEnum) As String
    Select Case eAlgo
    Case ucsTlsAlgoDigestMd5
        pvTlsGetHashName = "MD5"
    Case ucsTlsAlgoDigestSha1
        pvTlsGetHashName = "SHA1"
    Case ucsTlsAlgoDigestSha224
        pvTlsGetHashName = "SHA224"
    Case ucsTlsAlgoDigestSha256
        pvTlsGetHashName = "SHA256"
    Case ucsTlsAlgoDigestSha384
        pvTlsGetHashName = "SHA384"
    Case ucsTlsAlgoDigestSha512
        pvTlsGetHashName = "SHA512"
    Case Else
        pvTlsGetHashName = Replace(STR_UNKNOWN, "%1", "0x" & Hex$(eAlgo))
    End Select
End Function

Private Function pvTlsGetHashAlgId(ByVal eAlgo As UcsTlsCryptoAlgorithmsEnum) As Long
    Select Case eAlgo
    Case ucsTlsAlgoDigestMd5
        pvTlsGetHashAlgId = CALG_SSL3_SHAMD5
    Case ucsTlsAlgoDigestSha1
        pvTlsGetHashAlgId = CALG_SHA1
    Case ucsTlsAlgoDigestSha256
        pvTlsGetHashAlgId = CALG_SHA_256
    Case ucsTlsAlgoDigestSha384
        pvTlsGetHashAlgId = CALG_SHA_384
    Case ucsTlsAlgoDigestSha512
        pvTlsGetHashAlgId = CALG_SHA_512
    Case Else
        pvTlsGetHashAlgId = -1
    End Select
End Function

Private Sub pvTlsSignatureSign(baRetVal() As Byte, cCerts As Collection, cPrivKey As Collection, ByVal lSignatureScheme As Long, baVerifyData() As Byte)
    Const FUNC_NAME     As String = "pvTlsSignatureSign"
    Dim baSignature()   As Byte
    Dim uKeyInfo        As UcsKeyInfo
    Dim lHashSize       As Long
    Dim baEnc()         As Byte
    Dim baVerifyHash()  As Byte
    Dim baTemp()        As Byte
    Dim sHashAlg        As String
    Dim uPadInfo        As BCRYPT_PSS_PADDING_INFO
    Dim lPadPtr         As Long
    Dim lSize           As Long
    Dim dwFlags         As Long
    Dim lAlgId          As Long
    Dim hProvHash       As Long
    Dim hHash           As Long
    Dim hResult         As Long
    Dim sApiSource      As String
    Dim sErrDesc        As String
        
    #If ImplUseDebugLog Then
        DebugLog MODULE_NAME, FUNC_NAME, "Signing with " & pvTlsGetSignatureName(lSignatureScheme) & " signature"
    #End If
    If Not pvAsn1DecodePrivateKey(cCerts, cPrivKey, uKeyInfo) Then
        sErrDesc = ERR_UNSUPPORTED_PRIVATE_KEY
        GoTo QH
    End If
    lHashSize = pvTlsSignatureHashSize(lSignatureScheme)
    If uKeyInfo.hNKey <> 0 Then
        If uKeyInfo.AlgoObjId = szOID_RSA_RSA Then
            sHashAlg = pvTlsGetHashName(pvTlsSignatureDigestAlgo(lSignatureScheme))
            uPadInfo.pszAlgId = StrPtr(sHashAlg)
            If (lSignatureScheme And &HFF) = (TLS_SIGNATURE_RSA_PKCS1_SHA1 And &HFF) Then
                dwFlags = BCRYPT_PAD_PKCS1
            ElseIf (lSignatureScheme \ &H100) = (TLS_SIGNATURE_RSA_PSS_RSAE_SHA256 \ &H100) Then
                dwFlags = BCRYPT_PAD_PSS
                uPadInfo.cbSalt = lHashSize
            End If
            lPadPtr = VarPtr(uPadInfo)
        End If
        pvArrayHash lHashSize, baVerifyData, baVerifyHash
        hResult = NCryptSignHash(uKeyInfo.hNKey, lPadPtr, baVerifyHash(0), UBound(baVerifyHash) + 1, ByVal 0, 0, lSize, dwFlags)
        If hResult < 0 Then
            sApiSource = "NCryptSignHash"
            GoTo QH
        End If
        pvArrayAllocate baRetVal, lSize, FUNC_NAME & ".baRetVal"
        hResult = NCryptSignHash(uKeyInfo.hNKey, lPadPtr, baVerifyHash(0), UBound(baVerifyHash) + 1, baRetVal(0), lSize, lSize, dwFlags)
        If hResult < 0 Then
            sApiSource = "NCryptSignHash#2"
            GoTo QH
        End If
        pvArrayReallocate baRetVal, lSize, FUNC_NAME & ".baRetVal"
        If uKeyInfo.AlgoObjId = szOID_ECC_PUBLIC_KEY Then
            baSignature = baRetVal
            If Not pvAsn1EncodeEcdsaSignature(baRetVal, baSignature, (UBound(baSignature) + 1) \ 2) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "Asn1EncodeEcdsaSignature")
                GoTo QH
            End If
        End If
    ElseIf uKeyInfo.hProv <> 0 And uKeyInfo.hKey <> 0 Then
        Debug.Assert (lSignatureScheme And &HFF) = (TLS_SIGNATURE_RSA_PKCS1_SHA1 And &HFF)
        lAlgId = pvTlsGetHashAlgId(pvTlsSignatureDigestAlgo(lSignatureScheme))
        If CryptCreateHash(uKeyInfo.hProv, lAlgId, 0, 0, hHash) = 0 Then
            hResult = Err.LastDllError
            sApiSource = "CryptCreateHash"
            GoTo QH
        End If
        If CryptGetHashParam(hHash, HP_HASHSIZE, lSize, LenB(lSize), 0) = 0 Then
            hResult = Err.LastDllError
            sApiSource = "CryptGetHashParam(HP_HASHSIZE)"
            GoTo QH
        End If
        If lSize <> lHashSize Then
            sErrDesc = Replace(ERR_INVALID_HASH_SIZE, "%1", lSize & "<>" & lHashSize)
            GoTo QH
        End If
        pvArrayHash lHashSize, baVerifyData, baVerifyHash
        If CryptSetHashParam(hHash, HP_HASHVAL, baVerifyHash(0), 0) = 0 Then
            hResult = Err.LastDllError
            sApiSource = "CryptSetHashParam(HP_HASHVAL)"
            GoTo QH
        End If
        If CryptSignHash(hHash, uKeyInfo.dwKeySpec, vbNullString, 0, ByVal 0, lSize) = 0 Then
            hResult = Err.LastDllError
            sApiSource = "CryptSignHash"
            GoTo QH
        End If
        pvArrayAllocate baRetVal, lSize, FUNC_NAME & ".baRetVal"
        If CryptSignHash(hHash, uKeyInfo.dwKeySpec, vbNullString, 0, baRetVal(0), lSize) = 0 Then
            hResult = Err.LastDllError
            sApiSource = "CryptSignHash#2"
            GoTo QH
        End If
        pvArrayReallocate baRetVal, lSize, FUNC_NAME & ".baRetVal"
        pvArrayReverse baRetVal
    Else
        Select Case lSignatureScheme
        Case TLS_SIGNATURE_RSA_PKCS1_SHA1, TLS_SIGNATURE_RSA_PKCS1_SHA224, TLS_SIGNATURE_RSA_PKCS1_SHA256, TLS_SIGNATURE_RSA_PKCS1_SHA384, TLS_SIGNATURE_RSA_PKCS1_SHA512
            Debug.Assert uKeyInfo.AlgoObjId = szOID_RSA_RSA
            If Not pvCryptoEmsaPkcs1Encode(baEnc, baVerifyData, uKeyInfo.BitLen, lHashSize) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "CryptoEmsaPkcs1Encode")
                GoTo QH
            End If
            If Not pvCryptoRsaCrtModExp(baEnc, uKeyInfo.PrivExp, uKeyInfo.Modulus, uKeyInfo.Prime1, uKeyInfo.Prime2, uKeyInfo.Coefficient, baRetVal) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "CryptoRsaCrtModExp")
                GoTo QH
            End If
        Case TLS_SIGNATURE_RSA_PSS_RSAE_SHA256, TLS_SIGNATURE_RSA_PSS_RSAE_SHA384, TLS_SIGNATURE_RSA_PSS_RSAE_SHA512, _
                TLS_SIGNATURE_RSA_PSS_PSS_SHA256, TLS_SIGNATURE_RSA_PSS_PSS_SHA384, TLS_SIGNATURE_RSA_PSS_PSS_SHA512
            Debug.Assert uKeyInfo.AlgoObjId = szOID_RSA_RSA Or uKeyInfo.AlgoObjId = szOID_RSA_SSA_PSS
            If Not pvCryptoEmsaPssEncode(baEnc, baVerifyData, uKeyInfo.BitLen, lHashSize, lHashSize) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "CryptoEmsaPssEncode")
                GoTo QH
            End If
            If Not pvCryptoRsaCrtModExp(baEnc, uKeyInfo.PrivExp, uKeyInfo.Modulus, uKeyInfo.Prime1, uKeyInfo.Prime2, uKeyInfo.Coefficient, baRetVal) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "CryptoRsaCrtModExp")
                GoTo QH
            End If
        Case TLS_SIGNATURE_ECDSA_SHA1
            If Not pvCryptoHashSha1(baVerifyHash, baVerifyData) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha1")
                GoTo QH
            End If
            If uKeyInfo.AlgoObjId = szOID_ECC_CURVE_P256 Then
                baTemp = baVerifyHash
                pvArrayAllocate baVerifyHash, LNG_SECP256R1_KEYSZ, FUNC_NAME & ".baVerifyHash"
                Call CopyMemory(baVerifyHash(LNG_SECP256R1_KEYSZ - (UBound(baTemp) + 1)), baTemp(0), UBound(baTemp) + 1)
                GoTo Secp256r1Sign
            ElseIf uKeyInfo.AlgoObjId = szOID_ECC_CURVE_P384 Then
                baTemp = baVerifyHash
                pvArrayAllocate baVerifyHash, LNG_SECP384R1_KEYSZ, FUNC_NAME & ".baVerifyHash"
                Call CopyMemory(baVerifyHash(LNG_SECP384R1_KEYSZ - (UBound(baTemp) + 1)), baTemp(0), UBound(baTemp) + 1)
                GoTo Secp384r1Sign
            End If
        Case TLS_SIGNATURE_ECDSA_SECP256R1_SHA256
            Debug.Assert uKeyInfo.AlgoObjId = szOID_ECC_CURVE_P256
            If Not pvCryptoHashSha256(baVerifyHash, baVerifyData) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha256")
                GoTo QH
            End If
Secp256r1Sign:
            If Not pvCryptoEcdsaSecp256r1Sign(baSignature, uKeyInfo.KeyBlob, baVerifyHash) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "CryptoEcdsaSecp256r1Sign")
                GoTo QH
            End If
            If Not pvAsn1EncodeEcdsaSignature(baRetVal, baSignature, LNG_SECP256R1_KEYSZ) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "Asn1EncodeEcdsaSignature")
                GoTo QH
            End If
        Case TLS_SIGNATURE_ECDSA_SECP384R1_SHA384
            Debug.Assert uKeyInfo.AlgoObjId = szOID_ECC_CURVE_P384
            If Not pvCryptoHashSha384(baVerifyHash, baVerifyData) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha384")
                GoTo QH
            End If
Secp384r1Sign:
            If Not pvCryptoEcdsaSecp384r1Sign(baSignature, uKeyInfo.KeyBlob, baVerifyHash) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "CryptoEcdsaSecp384r1Sign")
                GoTo QH
            End If
            If Not pvAsn1EncodeEcdsaSignature(baRetVal, baSignature, LNG_SECP384R1_KEYSZ) Then
                sErrDesc = Replace(ERR_CALL_FAILED, "%1", "Asn1EncodeEcdsaSignature")
                GoTo QH
            End If
        Case Else
            sErrDesc = Replace(ERR_UNSUPPORTED_SIGNATURE_SCHEME, "%1", pvTlsGetSignatureName(lSignatureScheme))
            GoTo QH
        End Select
    End If
    If pvArraySize(baRetVal) = 0 Then
        sErrDesc = Replace(ERR_SIGNATURE_FAILED, "%1", pvTlsGetSignatureName(lSignatureScheme))
    End If
QH:
    If hHash <> 0 Then
        Call CryptDestroyHash(hHash)
    End If
    If hProvHash <> 0 Then
        Call CryptReleaseContext(hProvHash, 0)
    End If
    If uKeyInfo.hKey <> 0 Then
        Call CryptDestroyKey(uKeyInfo.hKey)
    End If
    If uKeyInfo.hProv <> 0 Then
        Call CryptReleaseContext(uKeyInfo.hProv, 0)
    End If
    If uKeyInfo.hNKey <> 0 Then
        Call NCryptFreeObject(uKeyInfo.hNKey)
    End If
    If LenB(sApiSource) <> 0 Then
        ErrRaise IIf(hResult < 0, hResult, hResult Or LNG_FACILITY_WIN32), FUNC_NAME & "." & sApiSource
    End If
    If LenB(sErrDesc) <> 0 Then
        ErrRaise vbObjectError, FUNC_NAME, sErrDesc
    End If
End Sub

Private Function pvTlsSignatureVerify(baCert() As Byte, ByVal lSignatureScheme As Long, baVerifyData() As Byte, baSignature() As Byte, sError As String, eAlertCode As UcsTlsAlertDescriptionsEnum, Optional ByVal ProtocolVersion As Long = TLS_PROTOCOL_VERSION_TLS12) As Boolean
    Const FUNC_NAME     As String = "pvTlsSignatureVerify"
    Dim uCertInfo       As UcsKeyInfo
    Dim lHashSize       As Long
    Dim baVerifyHash()  As Byte
    Dim baPlainSig()    As Byte
    Dim lCurveSize      As Long
    Dim bSkip           As Boolean
    Dim baTemp()        As Byte
    Dim bDeprecated     As Boolean
    Dim baDecr()        As Byte
    
    On Error GoTo EH
    If Not pvAsn1DecodeCertificate(baCert, uCertInfo) Then
        GoTo UnsupportedCertificate
    End If
    lHashSize = pvTlsSignatureHashSize(lSignatureScheme)
    Select Case lSignatureScheme
    Case TLS_SIGNATURE_RSA_PKCS1_SHA1, TLS_SIGNATURE_RSA_PKCS1_SHA224, TLS_SIGNATURE_RSA_PKCS1_SHA256, TLS_SIGNATURE_RSA_PKCS1_SHA384, TLS_SIGNATURE_RSA_PKCS1_SHA512
        If ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
            GoTo UnsupportedSignatureScheme
        End If
        If uCertInfo.AlgoObjId <> szOID_RSA_RSA Then
            GoTo UnsupportedPublicKey
        End If
        If Not pvCryptoRsaModExp(baSignature, uCertInfo.PubExp, uCertInfo.Modulus, baDecr) Then
            GoTo InvalidSignature
        End If
        If Not pvCryptoEmsaPkcs1Decode(baVerifyData, baDecr, lHashSize) Then
            GoTo InvalidSignature
        End If
    Case TLS_SIGNATURE_RSA_PSS_RSAE_SHA256, TLS_SIGNATURE_RSA_PSS_RSAE_SHA384, TLS_SIGNATURE_RSA_PSS_RSAE_SHA512, _
            TLS_SIGNATURE_RSA_PSS_PSS_SHA256, TLS_SIGNATURE_RSA_PSS_PSS_SHA384, TLS_SIGNATURE_RSA_PSS_PSS_SHA512
        If uCertInfo.AlgoObjId <> szOID_RSA_RSA Then
            GoTo UnsupportedPublicKey
        End If
        If Not pvCryptoRsaModExp(baSignature, uCertInfo.PubExp, uCertInfo.Modulus, baDecr) Then
            GoTo InvalidSignature
        End If
        If Not pvCryptoEmsaPssDecode(baVerifyData, baDecr, uCertInfo.BitLen, lHashSize, lHashSize) Then
            GoTo InvalidSignature
        End If
    Case TLS_SIGNATURE_ECDSA_SHA1, TLS_SIGNATURE_ECDSA_SECP256R1_SHA256, TLS_SIGNATURE_ECDSA_SECP384R1_SHA384, TLS_SIGNATURE_ECDSA_SECP521R1_SHA512
        If ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 And lSignatureScheme = TLS_SIGNATURE_ECDSA_SHA1 Then
            GoTo UnsupportedSignatureScheme
        End If
        If uCertInfo.AlgoObjId <> szOID_ECC_PUBLIC_KEY Then
            GoTo UnsupportedPublicKey
        End If
        pvArrayHash lHashSize, baVerifyData, baVerifyHash
        lCurveSize = UBound(uCertInfo.KeyBlob) \ 2
        If Not pvAsn1DecodeEcdsaSignature(baPlainSig, baSignature, lCurveSize) Then
            GoTo InvalidSignature
        End If
        If UBound(baVerifyHash) + 1 < lCurveSize Then
            '--- note: when hash size is less than curve size must left-pad w/ zeros (right-align hash) -> deprecated
            '---       incl. ECDSA_SECP384R1_SHA256 only
            baTemp = baVerifyHash
            pvArrayAllocate baVerifyHash, lCurveSize, FUNC_NAME & ".baVerifyHash"
            Call CopyMemory(baVerifyHash(lCurveSize - UBound(baTemp) - 1), baTemp(0), UBound(baTemp) + 1)
            bDeprecated = True
        ElseIf UBound(baVerifyHash) + 1 > lCurveSize Then
            '--- note: when hash size is above curve size the excess is ignored -> deprecated
            '---       incl. ECDSA_SECP256R1_SHA384, ECDSA_SECP256R1_SHA512 and ECDSA_SECP384R1_SHA512
            bDeprecated = True
        End If
        Select Case lCurveSize
        Case LNG_SECP256R1_KEYSZ
            If Not pvCryptoEcdsaSecp256r1Verify(uCertInfo.KeyBlob, baVerifyHash, baPlainSig) Then
                GoTo InvalidSignature
            End If
        Case LNG_SECP384R1_KEYSZ
            If Not pvCryptoEcdsaSecp384r1Verify(uCertInfo.KeyBlob, baVerifyHash, baPlainSig) Then
                GoTo InvalidSignature
            End If
        Case Else
            GoTo UnsupportedCurveSize
        End Select
    Case Else
        GoTo UnsupportedSignatureScheme
    End Select
    '--- success
    pvTlsSignatureVerify = True
QH:
    #If ImplUseDebugLog Then
        DebugLog MODULE_NAME, FUNC_NAME, IIf(pvTlsSignatureVerify, IIf(bSkip, "Skipping ", IIf(bDeprecated, "Deprecated ", "Valid ")), "Invalid ") & pvTlsGetSignatureName(lSignatureScheme) & " signature" & IIf(bDeprecated, " (lCurveSize=" & lCurveSize & " from server's public key)", vbNullString)
    #End If
    Exit Function
UnsupportedCertificate:
    sError = ERR_UNSUPPORTED_CERTIFICATE
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
InvalidSignature:
    sError = ERR_INVALID_SIGNATURE
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
UnsupportedPublicKey:
    sError = Replace(ERR_UNSUPPORTED_PUBLIC_KEY, "%1", uCertInfo.AlgoObjId)
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
UnsupportedCurveSize:
    sError = Replace(ERR_UNSUPPORTED_CURVE_SIZE, "%1", lCurveSize)
    eAlertCode = uscTlsAlertHandshakeFailure
    GoTo QH
UnsupportedSignatureScheme:
    sError = Replace(ERR_UNSUPPORTED_SIGNATURE_SCHEME, "%1", pvTlsGetSignatureName(lSignatureScheme))
    eAlertCode = uscTlsAlertInternalError
    GoTo QH
EH:
    sError = Err.Description & " [" & Err.Source & "]"
    eAlertCode = uscTlsAlertInternalError
    Resume QH
End Function

Private Function pvTlsSignatureHashSize(ByVal lSignatureScheme As Long) As Long
    pvTlsSignatureHashSize = pvTlsDigestHashSize(pvTlsSignatureDigestAlgo(lSignatureScheme))
End Function

Private Function pvTlsSignatureDigestAlgo(ByVal lSignatureScheme As Long) As UcsTlsCryptoAlgorithmsEnum
    Const TLS_SIGNATURE_ALGORITHM_RSA   As Long = 1
    Const TLS_SIGNATURE_ALGORITHM_DSA   As Long = 2
    Const TLS_SIGNATURE_ALGORITHM_ECDSA As Long = 3
    Const TLS_HASH_ALGORITHM_MD5        As Long = 1
    Const TLS_HASH_ALGORITHM_SHA1       As Long = 2
    Const TLS_HASH_ALGORITHM_SHA224     As Long = 3
    Const TLS_HASH_ALGORITHM_SHA256     As Long = 4
    Const TLS_HASH_ALGORITHM_SHA384     As Long = 5
    Const TLS_HASH_ALGORITHM_SHA512     As Long = 6
    
    Select Case (lSignatureScheme And &HFF)
    Case TLS_SIGNATURE_ALGORITHM_RSA, TLS_SIGNATURE_ALGORITHM_DSA, TLS_SIGNATURE_ALGORITHM_ECDSA
        Select Case lSignatureScheme \ &H100
        Case TLS_HASH_ALGORITHM_MD5
            pvTlsSignatureDigestAlgo = ucsTlsAlgoDigestMd5
        Case TLS_HASH_ALGORITHM_SHA1
            pvTlsSignatureDigestAlgo = ucsTlsAlgoDigestSha1
        Case TLS_HASH_ALGORITHM_SHA224
            pvTlsSignatureDigestAlgo = ucsTlsAlgoDigestSha224
        Case TLS_HASH_ALGORITHM_SHA256
            pvTlsSignatureDigestAlgo = ucsTlsAlgoDigestSha256
        Case TLS_HASH_ALGORITHM_SHA384
            pvTlsSignatureDigestAlgo = ucsTlsAlgoDigestSha384
        Case TLS_HASH_ALGORITHM_SHA512
            pvTlsSignatureDigestAlgo = ucsTlsAlgoDigestSha512
        End Select
    Case Else
        '--- 8 - Intrinsic for TLS 1.3
        Select Case lSignatureScheme
        Case TLS_SIGNATURE_RSA_PSS_RSAE_SHA256, TLS_SIGNATURE_RSA_PSS_PSS_SHA256
            pvTlsSignatureDigestAlgo = ucsTlsAlgoDigestSha256
        Case TLS_SIGNATURE_RSA_PSS_RSAE_SHA384, TLS_SIGNATURE_RSA_PSS_PSS_SHA384
            pvTlsSignatureDigestAlgo = ucsTlsAlgoDigestSha384
        Case TLS_SIGNATURE_RSA_PSS_RSAE_SHA512, TLS_SIGNATURE_RSA_PSS_PSS_SHA512
            pvTlsSignatureDigestAlgo = ucsTlsAlgoDigestSha512
        End Select
    End Select
End Function

Private Function pvTlsDigestHashSize(ByVal eDigestAlgo As UcsTlsCryptoAlgorithmsEnum) As Long
    Select Case eDigestAlgo
    Case ucsTlsAlgoDigestMd5
        pvTlsDigestHashSize = LNG_MD5_HASHSZ
    Case ucsTlsAlgoDigestSha1
        pvTlsDigestHashSize = LNG_SHA1_HASHSZ
    Case ucsTlsAlgoDigestSha224
        pvTlsDigestHashSize = LNG_SHA224_HASHSZ
    Case ucsTlsAlgoDigestSha256
        pvTlsDigestHashSize = LNG_SHA256_HASHSZ
    Case ucsTlsAlgoDigestSha384
        pvTlsDigestHashSize = LNG_SHA384_HASHSZ
    Case ucsTlsAlgoDigestSha512
        pvTlsDigestHashSize = LNG_SHA512_HASHSZ
    Case Else
        '--- do nothing
    End Select
End Function

'= buffer management =====================================================

Private Sub pvBufferWriteRecordStart(uOutput As UcsBuffer, ByVal lContentType As Long, uCtx As UcsTlsContext)
    Const FUNC_NAME     As String = "pvBufferWriteRecordStart"
    Dim lRecordPos      As Long
    Dim baLocalIV()     As Byte
    
    With uCtx
        If pvArraySize(.LocalTrafficKey) > 0 Then
            If .LocalTrafficSeqNo = -1 Then
                ErrRaise vbObjectError, FUNC_NAME, ERR_ENCRYPTION_FAILED
            End If
        End If
        lRecordPos = uOutput.Size
        '--- Record Header
        pvBufferWriteLong uOutput, lContentType
        pvBufferWriteLong uOutput, TLS_RECORD_VERSION, Size:=2
        pvBufferWriteBlockStart uOutput, Size:=2
            If pvArraySize(.LocalTrafficKey) > 0 Then
                If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 And .MacSize > 0 Then
                    '--- RFC 5246 section 6.2.3.2: TLS 1.2 CBC requires a fresh unpredictable explicit IV per record
                    pvTlsGetRandom baLocalIV, .IvSize
                Else
                    pvArrayXor baLocalIV, .LocalTrafficIV, .LocalTrafficSeqNo
                End If
                If .IvExplicitSize > 0 Then '--- AES in TLS 1.2
                    pvBufferWriteBlob uOutput, VarPtr(baLocalIV(.IvSize - .IvExplicitSize)), .IvExplicitSize
                End If
                uOutput.Stack.Add Array(lRecordPos, uOutput.Size, baLocalIV), Before:=1
                '--- to be continued in end-of-record. . .
            End If
    End With
End Sub

Private Sub pvBufferWriteRecordEnd(uOutput As UcsBuffer, uCtx As UcsTlsContext)
    Const FUNC_NAME     As String = "pvBufferWriteRecordEnd"
    Dim vRecordData     As Variant
    Dim lRecordPos      As Long
    Dim baLocalIV()     As Byte
    Dim lMessagePos     As Long
    Dim lMessageSize    As Long
    Dim uAad            As UcsBuffer
    Dim baHmac()        As Byte
    Dim lPadding        As Long
    
    With uCtx
        If pvArraySize(.LocalTrafficKey) > 0 Then
                '--- . . . continues from start-of-record
                vRecordData = uOutput.Stack.Item(1)
                uOutput.Stack.Remove 1
                lRecordPos = vRecordData(0)
                lMessagePos = vRecordData(1)
                baLocalIV = vRecordData(2)
                lMessageSize = uOutput.Size - lMessagePos
                pvBufferWriteBlob uOutput, 0, .TagSize
                If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                    pvBufferWriteLong uAad, 0, Size:=4
                    pvBufferWriteLong uAad, .LocalTrafficSeqNo, Size:=4
                    pvBufferWriteBlob uAad, VarPtr(uOutput.Data(lRecordPos)), 3
                    pvBufferWriteLong uAad, lMessageSize, Size:=2
                    Debug.Assert uAad.Size = TLS_LEGACY_AAD_SIZE
                    If .MacSize > 0 Then
                        If Not .LocalEncryptThenMac Then
                            pvBufferWriteBlob uAad, VarPtr(uOutput.Data(lMessagePos)), lMessageSize
                            pvTlsGetHmac baHmac, .MacAlgo, .LocalMacKey, uAad.Data, 0, uAad.Size
                            pvBufferWriteArray uOutput, baHmac
                        Else
                            pvArrayAllocate baHmac, .IvSize, FUNC_NAME & ".baHmac"
                        End If
                        lPadding = .IvSize - (uOutput.Size - lMessagePos) Mod .IvSize
                        Debug.Assert lPadding <= pvArraySize(baHmac)
                        Call FillMemory(baHmac(0), lPadding, lPadding - 1)
                        pvBufferWriteBlob uOutput, VarPtr(baHmac(0)), lPadding
                        lMessageSize = uOutput.Size - lMessagePos
                        If .LocalEncryptThenMac Then
                            pvBufferWriteBlob uOutput, 0, .MacSize
                        End If
                    End If
                End If
            pvBufferWriteBlockEnd uOutput
            #If (ImplCaptureTraffic And 1) <> 0 Then
                If lMessageSize <> 0 Then
                    .TrafficDump.Add FUNC_NAME & ".Output (unencrypted)" & vbCrLf & TlsDesignDumpArray(uOutput.Data, lRecordPos, uOutput.Size - lRecordPos - .TagSize - .MacSize)
                End If
            #End If
            If .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS13 Then
                pvTlsBulkEncrypt .BulkAlgo, baLocalIV, .LocalTrafficKey, uOutput.Data, lRecordPos, TLS_AAD_SIZE, uOutput.Data, lMessagePos, lMessageSize
            ElseIf .ProtocolVersion = TLS_PROTOCOL_VERSION_TLS12 Then
                pvTlsBulkEncrypt .BulkAlgo, baLocalIV, .LocalTrafficKey, uAad.Data, 0, uAad.Size, uOutput.Data, lMessagePos, lMessageSize
                If .LocalEncryptThenMac Then
                    uAad.Size = uAad.Size - 2
                    pvBufferWriteLong uAad, lMessageSize + .IvExplicitSize, Size:=2
                    pvBufferWriteBlob uAad, VarPtr(uOutput.Data(lMessagePos - .IvExplicitSize)), lMessageSize + .IvExplicitSize
                    pvTlsGetHmac baHmac, .MacAlgo, .LocalMacKey, uAad.Data, 0, uAad.Size
                    uOutput.Size = uOutput.Size - .MacSize
                    pvBufferWriteArray uOutput, baHmac
                End If
            End If
            .LocalTrafficSeqNo = UnsignedAdd(.LocalTrafficSeqNo, 1)
        Else
            pvBufferWriteBlockEnd uOutput
        End If
    End With
End Sub

Private Sub pvBufferWriteBlockStart(uOutput As UcsBuffer, Optional ByVal Size As Long = 1)
    Dim lPos            As Long
    
    With uOutput
        If .Stack Is Nothing Then
            Set .Stack = New Collection
        End If
        If .Stack.Count = 0 Then
            .Stack.Add .Size
        Else
            .Stack.Add .Size, Before:=1
        End If
        lPos = .Size
        pvBufferWriteBlob uOutput, 0, Size
        '--- note: keep Size in uOutput.Data
        .Data(lPos) = (Size And &HFF)
    End With
End Sub

Private Sub pvBufferWriteBlockEnd(uOutput As UcsBuffer)
    Dim lPos            As Long
    
    With uOutput
        lPos = .Size
        .Size = .Stack.Item(1)
        .Stack.Remove 1
        pvBufferWriteLong uOutput, lPos - .Size - .Data(.Size), Size:=.Data(.Size)
        .Size = lPos
    End With
End Sub

Private Sub pvBufferWriteString(uOutput As UcsBuffer, sValue As String)
    pvBufferWriteArray uOutput, StrConv(sValue, vbFromUnicode)
End Sub

Private Sub pvBufferWriteArray(uOutput As UcsBuffer, baSrc() As Byte)
    Dim lSize       As Long
    
    With uOutput
        lSize = pvArraySize(baSrc)
        If lSize > 0 Then
            .Size = pvArrayWriteBlob(.Data, .Size, VarPtr(baSrc(0)), lSize)
        End If
    End With
End Sub

Private Sub pvBufferWriteLong(uOutput As UcsBuffer, ByVal lValue As Long, Optional ByVal Size As Long = 1)
    Static baTemp(0 To 3) As Byte
    Dim lPos            As Long

    With uOutput
        If Size <= 1 Then
            pvBufferWriteBlob uOutput, VarPtr(lValue), Size
        Else
            lPos = .Size
            pvBufferWriteBlob uOutput, 0, Size
            Call CopyMemory(baTemp(0), lValue, LenB(lValue))
            .Data(lPos + 0) = baTemp(Size - 1)
            .Data(lPos + 1) = baTemp(Size - 2)
            If Size >= 3 Then .Data(lPos + 2) = baTemp(Size - 3)
            If Size >= 4 Then .Data(lPos + 3) = baTemp(Size - 4)
        End If
    End With
End Sub

Private Sub pvBufferWriteBlob(uOutput As UcsBuffer, ByVal lPtr As Long, ByVal lSize As Long)
    uOutput.Size = pvArrayWriteBlob(uOutput.Data, uOutput.Size, lPtr, lSize)
End Sub

Private Function pvArrayWriteBlob(baBuffer() As Byte, ByVal lPos As Long, ByVal lPtr As Long, ByVal lSize As Long) As Long
    Const FUNC_NAME     As String = "pvArrayWriteBlob"
    Dim lBufPtr         As Long
    
    '--- peek long at ArrPtr(baBuffer)
    Call CopyMemory(lBufPtr, ByVal ArrPtr(baBuffer), LenB(lBufPtr))
    If lBufPtr = 0 Then
        pvArrayAllocate baBuffer, Clamp(lPos + lSize, 256), FUNC_NAME & ".baBuffer"
    ElseIf UBound(baBuffer) < lPos + lSize - 1 Then
        pvArrayReallocate baBuffer, lPos + lSize, FUNC_NAME & ".baBuffer"
    End If
    If lSize > 0 And lPtr <> 0 Then
        Debug.Assert IsBadReadPtr(lPtr, lSize) = 0
        Call CopyMemory(baBuffer(lPos), ByVal lPtr, lSize)
    End If
    pvArrayWriteBlob = lPos + lSize
End Function

Private Sub pvBufferWriteEOF(uOutput As UcsBuffer)
    uOutput.Size = pvArrayWriteEOF(uOutput.Data, uOutput.Size)
End Sub

Private Function pvArrayWriteEOF(baBuffer() As Byte, ByVal lPos As Long) As Long
    Const FUNC_NAME     As String = "pvArrayWriteEOF"
    
    If pvArraySize(baBuffer) <> lPos Then
        pvArrayReallocate baBuffer, lPos, FUNC_NAME & ".baBuffer"
    End If
End Function

Private Sub pvBufferReadBlockStart(uInput As UcsBuffer, Optional ByVal Size As Long = 1, Optional BlockSize As Long)
    With uInput
        If .Stack Is Nothing Then
            Set .Stack = New Collection
        End If
        pvBufferReadLong uInput, BlockSize, Size
        If .Stack.Count = 0 Then
            .Stack.Add uInput.Pos + BlockSize
        Else
            .Stack.Add uInput.Pos + BlockSize, Before:=1
        End If
    End With
End Sub

Private Sub pvBufferReadBlockEnd(uInput As UcsBuffer)
    Dim lEnd          As Long
    
    With uInput
        lEnd = .Stack.Item(1)
        .Stack.Remove 1
        Debug.Assert .Pos = lEnd
    End With
End Sub

Private Sub pvBufferReadLong(uInput As UcsBuffer, lValue As Long, Optional ByVal Size As Long = 1)
    Static baTemp(0 To 3) As Byte
    
    lValue = 0
    With uInput
        If .Pos + Size <= pvArraySize(.Data) Then
            If Size <= 1 Then
                lValue = .Data(.Pos)
            Else
                baTemp(Size - 1) = .Data(.Pos + 0)
                baTemp(Size - 2) = .Data(.Pos + 1)
                If Size >= 3 Then baTemp(Size - 3) = .Data(.Pos + 2)
                If Size >= 4 Then baTemp(Size - 4) = .Data(.Pos + 3)
                Call CopyMemory(lValue, baTemp(0), Size)
            End If
        End If
        .Pos = .Pos + Size
    End With
End Sub

Private Sub pvBufferReadBlob(uInput As UcsBuffer, ByVal lPtr As Long, ByVal lSize As Long)
    Dim baDest()        As Byte
    
    pvBufferReadArray uInput, baDest, lSize
    lSize = pvArraySize(baDest)
    If lSize > 0 Then
        Call CopyMemory(ByVal lPtr, baDest(0), lSize)
    End If
End Sub

Private Sub pvBufferReadArray(uInput As UcsBuffer, baDest() As Byte, ByVal lSize As Long)
    Const FUNC_NAME     As String = "pvBufferReadArray"
    
    With uInput
        If lSize < 0 Then
            lSize = pvArraySize(.Data) - .Pos
        End If
        If lSize > 0 Then
            pvArrayAllocate baDest, lSize, FUNC_NAME & ".baDest"
            If .Pos + lSize <= pvArraySize(.Data) Then
                Call CopyMemory(baDest(0), .Data(.Pos), lSize)
            ElseIf .Pos < pvArraySize(.Data) Then
                Call CopyMemory(baDest(0), .Data(.Pos), pvArraySize(.Data) - .Pos)
            End If
        Else
            Erase baDest
        End If
        .Pos = .Pos + lSize
    End With
End Sub

Private Sub pvBufferReadString(uInput As UcsBuffer, sValue As String, ByVal lSize As Long)
    Dim baTemp()        As Byte
    
    pvBufferReadArray uInput, baTemp(), lSize
    sValue = StrConv(baTemp, vbUnicode)
End Sub

'= arrays helpers ========================================================

Private Sub pvArrayAllocate(baRetVal() As Byte, ByVal lSize As Long, sFuncName As String)
    If lSize > 0 Then
        ReDim baRetVal(0 To lSize - 1) As Byte
    Else
        baRetVal = vbNullString
    End If
    Debug.Assert RedimStats(MODULE_NAME & "." & sFuncName, UBound(baRetVal) + 1)
End Sub

Private Sub pvArrayReallocate(baArray() As Byte, ByVal lSize As Long, sFuncName As String)
    If lSize > 0 Then
        ReDim Preserve baArray(0 To lSize - 1) As Byte
    Else
        baArray = vbNullString
    End If
    Debug.Assert RedimStats(MODULE_NAME & "." & sFuncName, UBound(baArray) + 1)
End Sub

Private Property Get pvArraySize(baArray() As Byte) As Long
    Dim lPtr            As Long
    
    '--- peek long at ArrPtr(baArray)
    Call CopyMemory(lPtr, ByVal ArrPtr(baArray), LenB(lPtr))
    If lPtr <> 0 Then
        pvArraySize = UBound(baArray) + 1
    End If
End Property

Private Sub pvArrayXor(baRetVal() As Byte, baArray() As Byte, ByVal lSeqNo As Long)
    Dim lIdx            As Long
    
    baRetVal = baArray
    lIdx = pvArraySize(baRetVal)
    Do While lSeqNo <> 0 And lIdx > 0
        lIdx = lIdx - 1
        baRetVal(lIdx) = baRetVal(lIdx) Xor (lSeqNo And &HFF)
        If lSeqNo < 0 Then
            lSeqNo = ((lSeqNo And &H7FFFFF00) \ &H100&) Or &H800000
        Else
            lSeqNo = lSeqNo \ &H100&
        End If
    Loop
End Sub

Private Sub pvArraySwap(baBuffer() As Byte, lBufferPos As Long, baInput() As Byte, lInputPos As Long)
    Dim lTemp           As Long
    
    Call CopyMemory(lTemp, ByVal ArrPtr(baBuffer), LenB(lTemp))
    Call CopyMemory(ByVal ArrPtr(baBuffer), ByVal ArrPtr(baInput), LenB(lTemp))
    Call CopyMemory(ByVal ArrPtr(baInput), lTemp, LenB(lTemp))
    lTemp = lBufferPos
    lBufferPos = lInputPos
    lInputPos = lTemp
End Sub

Private Sub pvArrayByte(baRetVal() As Byte, ParamArray A() As Variant)
    Const FUNC_NAME     As String = "pvArrayByte"
    Dim vElem           As Variant
    Dim lIdx            As Long
    
    If UBound(A) >= 0 Then
        pvArrayAllocate baRetVal, UBound(A) + 1, FUNC_NAME & ".baRetVal"
        For Each vElem In A
            baRetVal(lIdx) = vElem And &HFF
            lIdx = lIdx + 1
        Next
    End If
End Sub

Private Sub pvArrayHash(ByVal lHashSize As Long, baInput() As Byte, baRetVal() As Byte)
    Const FUNC_NAME     As String = "pvArrayHash"
    
    Select Case lHashSize
    Case LNG_SHA1_HASHSZ
        If Not pvCryptoHashSha1(baRetVal, baInput) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha1")
        End If
    Case LNG_SHA224_HASHSZ
        If Not pvCryptoHashSha224(baRetVal, baInput) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha224")
        End If
    Case LNG_SHA256_HASHSZ
        If Not pvCryptoHashSha256(baRetVal, baInput) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha256")
        End If
    Case LNG_SHA384_HASHSZ
        If Not pvCryptoHashSha384(baRetVal, baInput) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha384")
        End If
    Case LNG_SHA512_HASHSZ
        If Not pvCryptoHashSha512(baRetVal, baInput) Then
            ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptoHashSha512")
        End If
    Case Else
        ErrRaise vbObjectError, FUNC_NAME, Replace(ERR_INVALID_HASH_SIZE, "%1", lHashSize)
    End Select
End Sub

Private Sub pvArrayIncCounter(baInput() As Byte, ByVal lPos As Long)
    Do While lPos >= 0
        If baInput(lPos) < 255 Then
            baInput(lPos) = baInput(lPos) + 1
            Exit Do
        Else
            baInput(lPos) = 0
            lPos = lPos - 1
        End If
    Loop
End Sub

Private Sub pvArrayReverse(baData() As Byte, Optional ByVal NewSize As Long = -1)
    Const FUNC_NAME     As String = "pvArrayReverse"
    Dim lIdx            As Long
    Dim bTemp           As Byte
    Dim baCopy()        As Byte
    
    If NewSize = 0 Then
        baData = vbNullString
    ElseIf NewSize > 0 Then
        baCopy = baData
        pvArrayAllocate baData, NewSize, FUNC_NAME & ".baData"
        Call CopyMemory(baData(0), baCopy(0), IIf(NewSize < UBound(baCopy) + 1, NewSize, UBound(baCopy) + 1))
    End If
    For lIdx = 0 To UBound(baData) \ 2
        bTemp = baData(lIdx)
        baData(lIdx) = baData(UBound(baData) - lIdx)
        baData(UBound(baData) - lIdx) = bTemp
    Next
End Sub

Private Function pvArrayAccumulateOr(baData() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1) As Byte
    Dim lIdx            As Long
    
    If Size < 0 Then
        Size = pvArraySize(baData)
    End If
    For lIdx = Pos To Size - 1
        pvArrayAccumulateOr = pvArrayAccumulateOr Or baData(lIdx)
    Next
End Function

Private Function pvArrayFastEqual(baFirst() As Byte, baSecond() As Byte) As Boolean
    If pvArraySize(baFirst) = pvArraySize(baSecond) Then
        pvArrayFastEqual = (InStrB(baFirst, baSecond) = 1)
    End If
End Function

Private Function pvArrayEqual(baFirst() As Byte, baSecond() As Byte) As Boolean
    Dim lIdx            As Long
    Dim lSize           As Long
    Dim lDiff           As Long

    lSize = pvArraySize(baFirst)
    If lSize <> pvArraySize(baSecond) Then
        Exit Function
    End If
    For lIdx = 0 To lSize - 1
        lDiff = lDiff Or (baFirst(lIdx) Xor baSecond(lIdx))
    Next
    pvArrayEqual = (lDiff = 0)
End Function

Private Function pvToStringA(ByVal lPtr As Long) As String
    If lPtr <> 0 Then
        pvToStringA = String$(lstrlenA(lPtr), 0)
        Call CopyMemory(ByVal pvToStringA, ByVal lPtr, Len(pvToStringA))
    End If
End Function

Private Function pvCollectionCount(oCol As Collection) As Long
    If Not oCol Is Nothing Then
        pvCollectionCount = oCol.Count
    End If
End Function

Private Function pvCollectionFirst(oCol As Collection, vKeys As Variant) As Variant
    Dim vElem       As Variant
    
    For Each vElem In vKeys
        If SearchCollection(oCol, vElem, RetVal:=pvCollectionFirst) Then
            Exit For
        End If
    Next
End Function

Private Function pvToHex(ByVal lPtr As Long, ByVal lSize As Long) As String
    Const FUNC_NAME     As String = "pvToHex"
    Dim aText()         As String
    Dim lByte           As Long
    Dim lIdx            As Long
    
    If lSize <> 0 Then
        ReDim aText(0 To lSize - 1) As String
        Debug.Assert RedimStats(FUNC_NAME & ".aText", 0)
        For lIdx = 0 To lSize - 1
            Call CopyMemory(lByte, ByVal lPtr, 1)
            lPtr = (lPtr Xor &H80000000) + 1 Xor &H80000000
            aText(lIdx) = Right$("0" & Hex$(lByte), 2)
        Next
        pvToHex = Join(aText, vbNullString)
    End If
End Function

Private Function pvIsValidServerName(sName As String) As Boolean
    Dim lIdx            As Long
    
    For lIdx = 1 To Len(sName)
        Select Case AscW(Mid$(sName, lIdx, 1))
        Case 65 To 90, 97 To 122, 48 To 57, 45, 46  '--- A-Z, a-z, 0-9, "-", "."
            '--- do nothing
        Case Else
            Exit Function
        End Select
    Next
    '--- success
    pvIsValidServerName = True
End Function

Private Function pvIsIpAddress(sHost As String) As Boolean
    Dim vSplit          As Variant
    Dim lIdx            As Long
    Dim sPart           As String
    
    If InStr(sHost, ":") > 0 Or Left$(sHost, 1) = "[" Then
        pvIsIpAddress = True
        Exit Function
    End If
    vSplit = Split(sHost, ".")
    If UBound(vSplit) <> 3 Then
        Exit Function
    End If
    For lIdx = 0 To 3
        sPart = vSplit(lIdx)
        If Len(sPart) = 0 Or Len(sPart) > 3 Or sPart Like "*[!0-9]*" Then
            Exit Function
        End If
        If CLng(sPart) > 255 Then
            Exit Function
        End If
    Next
    pvIsIpAddress = True
End Function

Private Function pvTlsIsObsoleteGroup(ByVal lGroup As Long) As Boolean
    Select Case lGroup
    Case 1 To 22, 26 To 28, &HFF01&, &HFF02&
        pvTlsIsObsoleteGroup = True
    End Select
End Function

'=========================================================================
' Crypto
'=========================================================================

Private Function pvCryptoIsSupported(ByVal eAlgo As UcsTlsCryptoAlgorithmsEnum) As Boolean
    Const PREF          As Long = &H1000
    
    Select Case eAlgo
    Case ucsTlsAlgoExchSecp521r1
        '--- not supported
    Case ucsTlsAlgoBulkAesGcm128, ucsTlsAlgoBulkAesGcm256
        pvCryptoIsSupported = True
    Case ucsTlsAlgoBulkChacha20Poly1305
        pvCryptoIsSupported = True
    Case PREF + ucsTlsAlgoBulkAesGcm128, PREF + ucsTlsAlgoBulkAesGcm256
        '--- signal if AES preferred over Chacha20
        pvCryptoIsSupported = True
    Case Else
        pvCryptoIsSupported = True
    End Select
End Function

Private Function pvCryptoEmePkcs1Encode(baRetVal() As Byte, baMessage() As Byte, ByVal lBitLen As Long) As Boolean
    Const FUNC_NAME     As String = "CryptoEmePkcs1Encode"
    Dim lIdx            As Long
    
    '--- from RFC 8017, Section  7.2.1
    pvArrayAllocate baRetVal, (lBitLen + 7) \ 8, FUNC_NAME & ".baRetVal"
    If UBound(baMessage) > UBound(baRetVal) - 11 Then
        GoTo QH
    End If
    baRetVal(1) = 2
    pvCryptoRandomBytes VarPtr(baRetVal(2)), UBound(baRetVal) - UBound(baMessage) - 3
    For lIdx = 2 To UBound(baRetVal) - UBound(baMessage) - 3
        If baRetVal(lIdx) = 0 Then
            baRetVal(lIdx) = 42
        End If
    Next
    Call CopyMemory(baRetVal(UBound(baRetVal) - UBound(baMessage)), baMessage(0), UBound(baMessage) + 1)
    '--- success
    pvCryptoEmePkcs1Encode = True
QH:
End Function

Private Function pvCryptoEmePkcs1Decode(baRetVal() As Byte, baMessage() As Byte, Optional ByVal ExpectedSize As Long = -1) As Boolean
    Const FUNC_NAME     As String = "CryptoEmePkcs1Decode"
    Dim lMsgSize        As Long
    Dim lIdx            As Long
    Dim lSepIdx         As Long
    Dim lBad            As Long
    Dim lFound          As Long
    Dim lIsZero         As Long
    
    '--- RFC 8017 section 7.2.2: EM = 0x00 || 0x02 || PS (>= 8 non-zero bytes) || 0x00 || M
    lMsgSize = pvArraySize(baMessage)
    If ExpectedSize > 0 Then
        If lMsgSize < ExpectedSize + 11 Then
            GoTo QH
        End If
        lSepIdx = lMsgSize - ExpectedSize - 1
        lBad = baMessage(0) Or (baMessage(1) Xor 2) Or baMessage(lSepIdx)
        For lIdx = 2 To lSepIdx - 1
            lBad = lBad Or ((CLng(baMessage(lIdx)) - 1) And &H100&)
        Next
        pvArrayAllocate baRetVal, ExpectedSize, FUNC_NAME & ".baRetVal"
        Call CopyMemory(baRetVal(0), baMessage(lSepIdx + 1), ExpectedSize)
        pvCryptoEmePkcs1Decode = (lBad = 0)
    Else
        If lMsgSize < 11 Then
            GoTo QH
        End If
        lBad = baMessage(0) Or (baMessage(1) Xor 2)
        lFound = 0
        lSepIdx = 0
        For lIdx = 2 To lMsgSize - 1
            '--- lIsZero is -1 when baMessage(lIdx) = 0, else 0
            lIsZero = -(((CLng(baMessage(lIdx)) - 1) And &H100&) \ &H100&)
            lSepIdx = lSepIdx Or (lIdx And (lIsZero And Not lFound))
            lFound = lFound Or lIsZero
        Next
        If lBad <> 0 Or lFound = 0 Or lSepIdx < 10 Or lSepIdx >= lMsgSize - 1 Then
            GoTo QH
        End If
        pvArrayAllocate baRetVal, lMsgSize - lSepIdx - 1, FUNC_NAME & ".baRetVal"
        Call CopyMemory(baRetVal(0), baMessage(lSepIdx + 1), UBound(baRetVal) + 1)
        pvCryptoEmePkcs1Decode = True
    End If
QH:
End Function

Private Function pvCryptoEmsaPkcs1Encode(baRetVal() As Byte, baMessage() As Byte, ByVal lBitLen As Long, ByVal lHashSize As Long) As Boolean
    Const FUNC_NAME     As String = "CryptoEmsaPkcs1Encode"
    Dim baHash()        As Byte
    Dim baDerHash()     As Byte
    Dim lPos            As Long
    
    '--- from RFC 8017, Section 9.2.
    pvArrayHash lHashSize, baMessage, baHash
    If Not pvAsn1EncodePkcs1Signature(baHash, baDerHash) Then
        GoTo QH
    End If
    pvArrayAllocate baRetVal, (lBitLen + 7) \ 8, FUNC_NAME & ".baRetVal"
    baRetVal(1) = 1
    For lPos = 2 To UBound(baRetVal) - UBound(baDerHash) - 2
        baRetVal(lPos) = &HFF
    Next
    lPos = lPos + 1
    Debug.Assert UBound(baRetVal) - lPos >= UBound(baDerHash)
    Call CopyMemory(baRetVal(lPos), baDerHash(0), UBound(baDerHash) + 1)
    '--- success
    pvCryptoEmsaPkcs1Encode = True
QH:
End Function

Private Function pvCryptoEmsaPkcs1Decode(baMessage() As Byte, baEnc() As Byte, ByVal lHashSize As Long) As Boolean
    Dim baHash()        As Byte
    Dim baDerHash()     As Byte
    Dim lIdx            As Long
    Dim lPos            As Long
    
    If pvArraySize(baEnc) < 11 Then
        GoTo QH
    End If
    If baEnc(0) <> &H0 Or baEnc(1) <> &H1 Then
        GoTo QH
    End If
    pvArrayHash lHashSize, baMessage, baHash
    If Not pvAsn1EncodePkcs1Signature(baHash, baDerHash) Then
        GoTo QH
    End If
    If pvArraySize(baEnc) < pvArraySize(baDerHash) + 11 Then
        GoTo QH
    End If
    For lPos = 2 To UBound(baEnc) - UBound(baDerHash) - 2
        If baEnc(lPos) <> &HFF Then
            GoTo QH
        End If
    Next
    If baEnc(lPos) <> &H0 Then
        GoTo QH
    End If
    lPos = lPos + 1
    For lIdx = 0 To UBound(baDerHash)
        If baEnc(lPos) <> baDerHash(lIdx) Then
            GoTo QH
        End If
        lPos = lPos + 1
    Next
    '--- success
    pvCryptoEmsaPkcs1Decode = True
QH:
End Function

Private Function pvCryptoEmsaPssEncode(baRetVal() As Byte, baMessage() As Byte, ByVal lBitLen As Long, ByVal lHashSize As Long, ByVal lSaltSize As Long) As Boolean
    Const FUNC_NAME     As String = "CryptoEmsaPssEncode"
    Dim lSize           As Long
    Dim lEmBits         As Long
    Dim lEmLen          As Long
    Dim baBuffer()      As Byte
    Dim baHash()        As Byte
    Dim baSalt()        As Byte
    Dim baSeed()        As Byte
    Dim lIdx            As Long
    Dim lPos            As Long
    Dim bMask           As Byte
    
    '--- from RFC 8017, Section 9.1.1.
    If lBitLen < 2 Or lSaltSize < 0 Then
        GoTo QH
    End If
    lSize = (lBitLen + 7) \ 8
    lEmBits = lBitLen - 1
    lEmLen = (lEmBits + 7) \ 8
    '--- 2. Let |mHash| = |Hash(M)|, an octet string of length hLen.
    pvArrayHash lHashSize, baMessage, baHash
    '--- 3. If |emLen| < |hLen + sLen + 2|, output "encoding error" and stop.
    If lEmLen < lHashSize + lSaltSize + 2 Then
        GoTo QH
    End If
    '--- 4. Generate a random octet string salt of length sLen; if |sLen| = 0, then salt is the empty string.
    If lSaltSize > 0 Then
        pvArrayAllocate baSalt, lSaltSize, FUNC_NAME & ".baSalt"
        pvCryptoRandomBytes VarPtr(baSalt(0)), lSaltSize
    Else
        baSalt = vbNullString
    End If
    '--- 5. Let |M'| = (0x)00 00 00 00 00 00 00 00 || mHash || salt;
    pvArrayAllocate baBuffer, 8 + lHashSize + lSaltSize, FUNC_NAME & ".baBuffer"
    Call CopyMemory(baBuffer(8), baHash(0), lHashSize)
    If lSaltSize > 0 Then
        Call CopyMemory(baBuffer(8 + lHashSize), baSalt(0), lSaltSize)
    End If
    '--- 6. Let |H| = Hash(M'), an octet string of length hLen.
    pvArrayHash lHashSize, baBuffer, baHash
    '--- 7. Generate an octet string |PS| consisting of |emLen - sLen - hLen - 2| zero octets. The length of PS may be 0.
    '--- 8. Let |DB| = PS || 0x01 || salt; DB is an octet string of length |emLen - hLen - 1|.
    pvArrayAllocate baRetVal, lEmLen, FUNC_NAME & ".baRetVal"
    baRetVal(lEmLen - lHashSize - lSaltSize - 2) = &H1
    If lSaltSize > 0 Then
        Call CopyMemory(baRetVal(lEmLen - lHashSize - lSaltSize - 1), baSalt(0), lSaltSize)
    End If
    Call CopyMemory(baRetVal(lEmLen - lHashSize - 1), baHash(0), lHashSize)
    '--- 9. Let |dbMask| = MGF(H, emLen - hLen - 1).
    '--- 10. Let |maskedDB| = DB \xor dbMask.
    pvArrayAllocate baSeed, lHashSize + 4, FUNC_NAME & ".baSeed" '--- leave 4 more bytes at the end for counter
    Call CopyMemory(baSeed(0), baRetVal(lEmLen - lHashSize - 1), lHashSize)
    Do
        pvArrayHash lHashSize, baSeed, baHash
        For lIdx = 0 To UBound(baHash)
            baRetVal(lPos) = baRetVal(lPos) Xor baHash(lIdx)
            lPos = lPos + 1
            If lPos >= lEmLen - lHashSize - 1 Then
                Exit Do
            End If
        Next
        pvArrayIncCounter baSeed, lHashSize + 3
    Loop
    '--- 11. Set the leftmost |8 * emLen - emBits| bits of the leftmost octet in |maskedDB| to zero.
    bMask = &HFF \ (2 ^ (lEmLen * 8 - lEmBits))
    baRetVal(0) = baRetVal(0) And bMask
    '--- 12. Let |EM| = maskedDB || H || 0xbc.
    baRetVal(lEmLen - 1) = &HBC
    If lEmLen < lSize Then
        '--- left-pad to modulus byte length for RSA modexp when lBitLen Mod 8 = 1
        baBuffer = baRetVal
        pvArrayAllocate baRetVal, lSize, FUNC_NAME & ".baRetVal"
        Call CopyMemory(baRetVal(lSize - lEmLen), baBuffer(0), lEmLen)
    End If
    '--- 13. Output EM.
    pvCryptoEmsaPssEncode = True
QH:
End Function

Private Function pvCryptoEmsaPssDecode(baMessage() As Byte, baEnc() As Byte, ByVal lBitLen As Long, ByVal lHashSize As Long, ByVal lSaltSize As Long) As Boolean
    Const FUNC_NAME     As String = "CryptoEmsaPssDecode"
    Dim lSize           As Long
    Dim lEmBits         As Long
    Dim lEmLen          As Long
    Dim baBuffer()      As Byte
    Dim baSeed()        As Byte
    Dim baHash()        As Byte
    Dim baSalt()        As Byte
    Dim lPos            As Long
    Dim lIdx            As Long
    Dim bMask           As Byte
    
    '--- from RFC 8017, Section 9.1.2.
    If lBitLen < 2 Or lSaltSize < 0 Then
        GoTo QH
    End If
    lSize = (lBitLen + 7) \ 8
    If pvArraySize(baEnc) <> lSize Then
        GoTo QH
    End If
    lEmBits = lBitLen - 1
    lEmLen = (lEmBits + 7) \ 8
    If lEmLen < lSize Then
        '--- RFC 8017 section 8.1.2: when modBits Mod 8 = 1, leading byte must be zero
        If baEnc(0) <> 0 Then
            GoTo QH
        End If
        Call CopyMemory(baEnc(0), baEnc(1), lEmLen)
        lSize = lEmLen
    End If
    '--- 3. If |emLen| < |hLen + sLen + 2|, output "inconsistent" and stop.
    If lSize < lHashSize + lSaltSize + 2 Then
        GoTo QH
    End If
    '--- 4. If the rightmost octet of |EM| does not have hexadecimal value 0xbc, output "inconsistent" and stop.
    If baEnc(lSize - 1) <> &HBC Then
        GoTo QH
    End If
    '--- 5. Let |maskedDB| be the leftmost |emLen - hLen - 1| octets of |EM|, and let |H| be the next |hLen| octets.
    '--- 6. If the leftmost |8 * emLen - emBits| bits of the leftmost octet in |maskedDB| are not all equal to zero,
    '---    output "inconsistent" and stop.
    bMask = &HFF \ (2 ^ (lSize * 8 - lEmBits))
    If (baEnc(0) And (&HFF Xor bMask)) <> 0 Then
        GoTo QH
    End If
    '--- 7. Let |dbMask| = MGF(H, emLen - hLen - 1).
    '--- 8. Let |DB| = maskedDB \xor dbMask.
    pvArrayAllocate baSeed, lHashSize + 4, FUNC_NAME & ".baSeed"  '--- leave 4 more bytes at the end for counter
    Call CopyMemory(baSeed(0), baEnc(lSize - lHashSize - 1), lHashSize)
    Do
        pvArrayHash lHashSize, baSeed, baHash
        For lIdx = 0 To UBound(baHash)
            baEnc(lPos) = baEnc(lPos) Xor baHash(lIdx)
            lPos = lPos + 1
            If lPos >= lSize - lHashSize - 1 Then
                Exit Do
            End If
        Next
        pvArrayIncCounter baSeed, lHashSize + 3
    Loop
    '--- 9. Set the leftmost |8 * emLen - emBits| bits of the leftmost octet in |DB| to zero.
    baEnc(0) = baEnc(0) And bMask
    '--- 10. If the |emLen - hLen - sLen - 2| leftmost octets of |DB| are not zero or if the octet at position
    '---     |emLen - hLen - sLen - 1| (the leftmost position is "position 1") does not have hexadecimal
    '---     value 0x01, output "inconsistent" and stop.
    For lIdx = 0 To lPos - lSaltSize - 2
        If baEnc(lIdx) <> 0 Then
            Exit For
        End If
    Next
    If lIdx <> lPos - lSaltSize - 1 Then
        GoTo QH
    End If
    If baEnc(lPos - lSaltSize - 1) <> &H1 Then
        GoTo QH
    End If
    '--- 11. Let |salt| be the last |sLen| octets of |DB|.
    If lSaltSize > 0 Then
        pvArrayAllocate baSalt, lSaltSize, FUNC_NAME & ".baSalt"
        Call CopyMemory(baSalt(0), baEnc(lPos - lSaltSize), lSaltSize)
    End If
    '--- 12. Let |M'| = (0x)00 00 00 00 00 00 00 00 || mHash || salt
    pvArrayAllocate baSeed, 8 + lHashSize + lSaltSize, FUNC_NAME & ".baSeed"
    pvArrayHash lHashSize, baMessage, baHash
    Call CopyMemory(baSeed(8), baHash(0), lHashSize)
    If lSaltSize > 0 Then
        Call CopyMemory(baSeed(8 + lHashSize), baSalt(0), lSaltSize)
    End If
    '--- 13. Let |H'| = Hash(M'), an octet string of length |hLen|.
    pvArrayHash lHashSize, baSeed, baHash
    '--- |H| is still not de-masked in decrypted buffer
    pvArrayAllocate baBuffer, lHashSize, FUNC_NAME & ".baBuffer"
    Call CopyMemory(baBuffer(0), baEnc(lPos), lHashSize)
    '--- 14. If |H| = |H'|, output "consistent." Otherwise, output "inconsistent."
    If Not pvArrayEqual(baHash, baBuffer) Then
        GoTo QH
    End If
    '--- success
    pvCryptoEmsaPssDecode = True
QH:
End Function

Private Function pvAsn1DecodePrivateKey(cCerts As Collection, cPrivKey As Collection, uRetVal As UcsKeyInfo) As Boolean
    Const FUNC_NAME     As String = "Asn1DecodePrivateKey"
    Const IDX_KEYNAME   As Long = 1
    Const IDX_PROVNAME  As Long = 2
    Const IDX_PROVTYPE  As Long = 3
    Const IDX_KEYSPEC   As Long = 4
    Dim baPrivKey()     As Byte
    Dim baCert()        As Byte
    Dim uCertInfo       As UcsKeyInfo
    Dim hNProv          As Long
    Dim hProv           As Long
    Dim lPkiPtr         As Long
    Dim uPrivKey        As CRYPT_PRIVATE_KEY_INFO
    Dim lKeyPtr         As Long
    Dim lKeySize        As Long
    Dim lSize           As Long
    Dim lHalfSize       As Long
    Dim uEccKeyInfo     As CRYPT_ECC_PRIVATE_KEY_INFO
    Dim lCount          As Long
    Dim hResult         As Long
    Dim sApiSource      As String
    
    lCount = pvCollectionCount(cPrivKey)
    If lCount > 0 Then
        If IsArray(cPrivKey.Item(lCount)) Then
            lCount = 0
        End If
    End If
    If lCount >= IDX_PROVNAME Then
        If Not SearchCollection(cCerts, 1, RetVal:=baCert) Then
            ErrRaise vbObjectError, FUNC_NAME, ERR_NO_CERTIFICATE
        End If
        If Not pvAsn1DecodeCertificate(baCert, uCertInfo) Then
            ErrRaise vbObjectError, FUNC_NAME, ERR_UNSUPPORTED_CERTIFICATE
        End If
        uRetVal.AlgoObjId = uCertInfo.AlgoObjId
        uRetVal.BitLen = uCertInfo.BitLen
        With cPrivKey
            If lCount = IDX_PROVNAME Then
                hResult = NCryptOpenStorageProvider(hNProv, StrPtr(.Item(IDX_PROVNAME)), 0)
                If hResult < 0 Then
                    sApiSource = "NCryptOpenStorageProvider"
                    GoTo QH
                End If
                hResult = NCryptOpenKey(hNProv, uRetVal.hNKey, StrPtr(.Item(IDX_KEYNAME)), 0, 0)
                If hResult < 0 Then
                    sApiSource = "NCryptOpenKey"
                    GoTo QH
                End If
            Else
                If .Item(IDX_PROVTYPE) = PROV_RSA_FULL Then
                    '--- try using PROV_RSA_AES to have SHA-2 available in pvTlsSignatureSign
                    Call CryptAcquireContext(hProv, .Item(IDX_KEYNAME), vbNullString, PROV_RSA_AES, 0)
                End If
                If hProv = 0 Then
                    If CryptAcquireContext(hProv, .Item(IDX_KEYNAME), .Item(IDX_PROVNAME), .Item(IDX_PROVTYPE), 0) = 0 Then
                        hResult = Err.LastDllError
                        sApiSource = "CryptAcquireContext"
                        GoTo QH
                    End If
                End If
                If CryptGetUserKey(hProv, .Item(IDX_KEYSPEC), uRetVal.hKey) = 0 Then
                    hResult = Err.LastDllError
                    sApiSource = "CryptGetUserKey"
                    GoTo QH
                End If
                uRetVal.hProv = hProv: hProv = 0
                uRetVal.dwKeySpec = .Item(IDX_KEYSPEC)
            End If
        End With
    ElseIf SearchCollection(cPrivKey, 1, RetVal:=baPrivKey) Then
        If CryptDecodeObjectEx(X509_ASN_ENCODING Or PKCS_7_ASN_ENCODING, PKCS_PRIVATE_KEY_INFO, baPrivKey(0), UBound(baPrivKey) + 1, CRYPT_DECODE_ALLOC_FLAG Or CRYPT_DECODE_NOCOPY_FLAG, 0, lPkiPtr, 0) <> 0 Then
            Call CopyMemory(uPrivKey, ByVal lPkiPtr, LenB(uPrivKey))
            If CryptDecodeObjectEx(X509_ASN_ENCODING Or PKCS_7_ASN_ENCODING, PKCS_RSA_PRIVATE_KEY, ByVal uPrivKey.PrivateKey.pbData, uPrivKey.PrivateKey.cbData, CRYPT_DECODE_ALLOC_FLAG Or CRYPT_DECODE_NOCOPY_FLAG, 0, lKeyPtr, lKeySize) = 0 Then
                hResult = Err.LastDllError
                sApiSource = "CryptDecodeObjectEx(PKCS_RSA_PRIVATE_KEY)"
                GoTo QH
            End If
            uRetVal.AlgoObjId = pvToStringA(uPrivKey.Algorithm.pszObjId)
            GoTo DecodeRsa
        ElseIf CryptDecodeObjectEx(X509_ASN_ENCODING Or PKCS_7_ASN_ENCODING, PKCS_RSA_PRIVATE_KEY, baPrivKey(0), UBound(baPrivKey) + 1, CRYPT_DECODE_ALLOC_FLAG Or CRYPT_DECODE_NOCOPY_FLAG, 0, lKeyPtr, lKeySize) <> 0 Then
            uRetVal.AlgoObjId = szOID_RSA_RSA
DecodeRsa:
            pvArrayAllocate uRetVal.KeyBlob, lKeySize, FUNC_NAME & ".uRetVal.KeyBlob"
            Call CopyMemory(uRetVal.KeyBlob(0), ByVal lKeyPtr, lKeySize)
            Debug.Assert UBound(uRetVal.KeyBlob) >= 16
            Call CopyMemory(uRetVal.BitLen, uRetVal.KeyBlob(12), LenB(uRetVal.BitLen))
            lSize = (uRetVal.BitLen + 7) \ 8
            lHalfSize = (uRetVal.BitLen + 15) \ 16
            '--- modulus (mod = p * q)
            pvArrayAllocate uRetVal.Modulus, lSize, FUNC_NAME & ".uRetVal.Modulus"
            Debug.Assert UBound(uRetVal.KeyBlob) - 20 >= UBound(uRetVal.Modulus)
            Call CopyMemory(uRetVal.Modulus(0), uRetVal.KeyBlob(20), UBound(uRetVal.Modulus) + 1)
            pvArrayReverse uRetVal.Modulus
            '--- prime1 (p)
            pvArrayAllocate uRetVal.Prime1, lHalfSize, FUNC_NAME & ".uRetVal.Prime1"
            Debug.Assert UBound(uRetVal.KeyBlob) >= 20 + lSize + 0 * lHalfSize + UBound(uRetVal.Prime1)
            Call CopyMemory(uRetVal.Prime1(0), uRetVal.KeyBlob(20 + lSize + 0 * lHalfSize), UBound(uRetVal.Prime1) + 1)
            pvArrayReverse uRetVal.Prime1
            '--- prime2 (q)
            pvArrayAllocate uRetVal.Prime2, lHalfSize, FUNC_NAME & ".uRetVal.Prime2"
            Debug.Assert UBound(uRetVal.KeyBlob) >= 20 + lSize + 1 * lHalfSize + UBound(uRetVal.Prime2)
            Call CopyMemory(uRetVal.Prime2(0), uRetVal.KeyBlob(20 + lSize + 1 * lHalfSize), UBound(uRetVal.Prime2) + 1)
            pvArrayReverse uRetVal.Prime2
            '--- coefficient (iqmp)
            pvArrayAllocate uRetVal.Coefficient, lHalfSize, FUNC_NAME & ".uRetVal.Coefficient"
            Debug.Assert UBound(uRetVal.KeyBlob) >= 20 + lSize + 4 * lHalfSize + UBound(uRetVal.Coefficient)
            Call CopyMemory(uRetVal.Coefficient(0), uRetVal.KeyBlob(20 + lSize + 4 * lHalfSize), UBound(uRetVal.Coefficient) + 1)
            pvArrayReverse uRetVal.Coefficient
            '--- privateExponent
            pvArrayAllocate uRetVal.PrivExp, lSize, FUNC_NAME & ".uRetVal.PrivExp"
            Debug.Assert UBound(uRetVal.KeyBlob) >= 20 + lSize + 5 * lHalfSize + UBound(uRetVal.PrivExp)
            Call CopyMemory(uRetVal.PrivExp(0), uRetVal.KeyBlob(20 + lSize + 5 * lHalfSize), UBound(uRetVal.PrivExp) + 1)
            pvArrayReverse uRetVal.PrivExp
        ElseIf CryptDecodeObjectEx(X509_ASN_ENCODING Or PKCS_7_ASN_ENCODING, X509_ECC_PRIVATE_KEY, baPrivKey(0), UBound(baPrivKey) + 1, CRYPT_DECODE_ALLOC_FLAG Or CRYPT_DECODE_NOCOPY_FLAG, 0, lKeyPtr, 0) <> 0 Then
            Call CopyMemory(uEccKeyInfo, ByVal lKeyPtr, LenB(uEccKeyInfo))
            uRetVal.AlgoObjId = pvToStringA(uEccKeyInfo.szCurveOid)
            pvArrayAllocate uRetVal.KeyBlob, uEccKeyInfo.PrivateKey.cbData, FUNC_NAME & ".uRetVal.KeyBlob"
            Call CopyMemory(uRetVal.KeyBlob(0), ByVal uEccKeyInfo.PrivateKey.pbData, uEccKeyInfo.PrivateKey.cbData)
        ElseIf Err.LastDllError = ERROR_FILE_NOT_FOUND Then
            '--- no X509_ECC_PRIVATE_KEY struct type on NT4 -> decode in a wildly speculative way
            Call CopyMemory(lSize, baPrivKey(6), 1)
            If 7 + lSize <= UBound(baPrivKey) Then
                uRetVal.AlgoObjId = szOID_ECC_CURVE_P256
                pvArrayAllocate uRetVal.KeyBlob, lSize, FUNC_NAME & ".uRetVal.KeyBlob"
                Call CopyMemory(uRetVal.KeyBlob(0), baPrivKey(7), lSize)
            Else
                hResult = ERROR_FILE_NOT_FOUND
                sApiSource = "CryptDecodeObjectEx(X509_ECC_PRIVATE_KEY)"
                GoTo QH
            End If
        Else
            '--- unsupported private key
            GoTo QH
        End If
    End If
    '--- success
    pvAsn1DecodePrivateKey = True
QH:
    If lKeyPtr <> 0 Then
        lKeyPtr = LocalFree(lKeyPtr)
        Debug.Assert lKeyPtr = 0
    End If
    If lPkiPtr <> 0 Then
        lPkiPtr = LocalFree(lPkiPtr)
        Debug.Assert lPkiPtr = 0
    End If
    If hProv <> 0 Then
        Call CryptReleaseContext(hProv, 0)
    End If
    If hNProv <> 0 Then
        Call NCryptFreeObject(hNProv)
    End If
    If LenB(sApiSource) <> 0 Then
        ErrRaise IIf(hResult < 0, hResult, hResult Or LNG_FACILITY_WIN32), FUNC_NAME & "." & sApiSource
    End If
End Function

Private Function pvAsn1DecodeCertificate(baCert() As Byte, uRetVal As UcsKeyInfo) As Boolean
    Const FUNC_NAME     As String = "Asn1DecodeCertificate"
    Dim pCertContext    As Long
    Dim lPtr            As Long
    Dim uPublicKeyInfo  As CERT_PUBLIC_KEY_INFO
    Dim hProv           As Long
    Dim hKey            As Long
    Dim lSize           As Long
    Dim baBuffer()      As Byte
    Dim hResult         As Long
    Dim sApiSource      As String

    pCertContext = CertCreateCertificateContext(X509_ASN_ENCODING Or PKCS_7_ASN_ENCODING, baCert(0), UBound(baCert) + 1)
    If pCertContext = 0 Then
        hResult = Err.LastDllError
        sApiSource = "CertCreateCertificateContext"
        GoTo QH
    End If
    Call CopyMemory(lPtr, ByVal UnsignedAdd(pCertContext, 12), LenB(lPtr))  '--- dereference pCertContext->pCertInfo
    lPtr = UnsignedAdd(lPtr, 56)                                            '--- &pCertContext->pCertInfo->SubjectPublicKeyInfo
    Call CopyMemory(uPublicKeyInfo, ByVal lPtr, LenB(uPublicKeyInfo))
    uRetVal.AlgoObjId = pvToStringA(uPublicKeyInfo.Algorithm.pszObjId)
    pvArrayAllocate uRetVal.KeyBlob, uPublicKeyInfo.PublicKey.cbData, FUNC_NAME & ".uRetVal.KeyBlob"
    Call CopyMemory(uRetVal.KeyBlob(0), ByVal uPublicKeyInfo.PublicKey.pbData, uPublicKeyInfo.PublicKey.cbData)
    If uRetVal.AlgoObjId = szOID_RSA_RSA Then
        If CryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_FULL, CRYPT_VERIFYCONTEXT) = 0 Then
            GoTo QH
        End If
        If CryptImportPublicKeyInfo(hProv, X509_ASN_ENCODING Or PKCS_7_ASN_ENCODING, ByVal lPtr, hKey) = 0 Then
            GoTo QH
        End If
        If CryptExportKey(hKey, 0, PUBLICKEYBLOB, 0, ByVal 0, lSize) = 0 Then
            GoTo QH
        End If
        pvArrayAllocate baBuffer, lSize, FUNC_NAME & ".baBuffer"
        If CryptExportKey(hKey, 0, PUBLICKEYBLOB, 0, baBuffer(0), lSize) = 0 Then
            GoTo QH
        End If
        '--- retrieve RSA key size (in bits)
        Debug.Assert UBound(baBuffer) >= 16
        Call CopyMemory(uRetVal.BitLen, baBuffer(12), LenB(uRetVal.BitLen))                     '--- 12 = sizeof(PUBLICKEYSTRUC) + offset(RSAPUBKEY, bitlen)
        lSize = (uRetVal.BitLen + 7) \ 8
        '--- retrieve RSA public exponent
        pvArrayAllocate uRetVal.PubExp, 4, FUNC_NAME & ".uRetVal.PubExp"
        Debug.Assert UBound(baBuffer) - 16 >= UBound(uRetVal.PubExp)
        Call CopyMemory(uRetVal.PubExp(0), baBuffer(16), UBound(uRetVal.PubExp) + 1)            '--- 16 = sizeof(PUBLICKEYSTRUC) + offset(RSAPUBKEY, pubexp)
        pvArrayReverse uRetVal.PubExp, lSize
        '--- retrieve RSA key modulus
        pvArrayAllocate uRetVal.Modulus, lSize, FUNC_NAME & ".uRetVal.Modulus"
        Debug.Assert UBound(baBuffer) - 20 >= UBound(uRetVal.Modulus)
        Call CopyMemory(uRetVal.Modulus(0), baBuffer(20), UBound(uRetVal.Modulus) + 1)          '--- 20 = sizeof(PUBLICKEYSTRUC) + sizeof(RSAPUBKEY)
        pvArrayReverse uRetVal.Modulus
    ElseIf uRetVal.AlgoObjId = szOID_ECC_PUBLIC_KEY Then
        Select Case uPublicKeyInfo.PublicKey.cbData
        Case 1 + LNG_SECP256R1_KEYSZ, 1 + 2 * LNG_SECP256R1_KEYSZ
            uRetVal.BitLen = 256
        Case 1 + LNG_SECP384R1_KEYSZ, 1 + 2 * LNG_SECP384R1_KEYSZ
            uRetVal.BitLen = 384
        Case 1 + 66, 1 + 2 * 66
            uRetVal.BitLen = 521
        End Select
    End If
    '--- success
    pvAsn1DecodeCertificate = True
QH:
    If hKey <> 0 Then
        Call CryptDestroyKey(hKey)
    End If
    If hProv <> 0 Then
        Call CryptReleaseContext(hProv, 0)
    End If
    If pCertContext <> 0 Then
        Call CertFreeCertificateContext(pCertContext)
    End If
    If LenB(sApiSource) <> 0 Then
        ErrRaise IIf(hResult < 0, hResult, hResult Or LNG_FACILITY_WIN32), FUNC_NAME & "." & sApiSource
    End If
End Function

Private Function pvAsn1EncodePkcs1Signature(baHash() As Byte, baRetVal() As Byte) As Boolean
    Const FUNC_NAME     As String = "Asn1EncodePkcs1Signature"
    Dim baPrefix()      As Byte
    
    Select Case UBound(baHash) + 1
    Case LNG_SHA1_HASHSZ
        pvArrayByte baPrefix, &H30, &H21, &H30, &H9, &H6, &H5, &H2B, &HE, &H3, &H2, &H1A, &H5, &H0, &H4, &H14
    Case LNG_SHA224_HASHSZ
        pvArrayByte baPrefix, &H30, &H2D, &H30, &HD, &H6, &H9, &H60, &H86, &H48, &H1, &H65, &H3, &H4, &H2, &H4, &H5, &H0, &H4, &H1C
    Case LNG_SHA256_HASHSZ
        pvArrayByte baPrefix, &H30, &H31, &H30, &HD, &H6, &H9, &H60, &H86, &H48, &H1, &H65, &H3, &H4, &H2, &H1, &H5, &H0, &H4, &H20
    Case LNG_SHA384_HASHSZ
        pvArrayByte baPrefix, &H30, &H41, &H30, &HD, &H6, &H9, &H60, &H86, &H48, &H1, &H65, &H3, &H4, &H2, &H2, &H5, &H0, &H4, &H30
    Case LNG_SHA512_HASHSZ
        pvArrayByte baPrefix, &H30, &H51, &H30, &HD, &H6, &H9, &H60, &H86, &H48, &H1, &H65, &H3, &H4, &H2, &H3, &H5, &H0, &H4, &H40
    End Select
    pvArrayAllocate baRetVal, UBound(baPrefix) + UBound(baHash) + 2, FUNC_NAME & ".baRetVal"
    Call CopyMemory(baRetVal(0), baPrefix(0), UBound(baPrefix) + 1)
    Call CopyMemory(baRetVal(UBound(baPrefix) + 1), baHash(0), UBound(baHash) + 1)
    '--- success
    pvAsn1EncodePkcs1Signature = True
QH:
End Function

Private Function pvAsn1ReadDerLength(baData() As Byte, lPos As Long, ByVal lEnd As Long, lLen As Long) As Boolean
    Dim lFirst          As Long
    Dim lNumBytes       As Long
    Dim lIdx            As Long
    
    If lPos >= lEnd Then
        Exit Function
    End If
    lFirst = baData(lPos)
    lPos = lPos + 1
    If lFirst < &H80 Then
        lLen = lFirst
    ElseIf lFirst = &H80 Or lFirst > &H82 Then
        '--- reject indefinite length and lengths > 2 bytes
        Exit Function
    Else
        lNumBytes = lFirst - &H80
        If lPos + lNumBytes > lEnd Then
            Exit Function
        End If
        '--- DER requires minimal encoding: first length byte must be non-zero
        If baData(lPos) = 0 Then
            Exit Function
        End If
        lLen = 0
        For lIdx = 1 To lNumBytes
            lLen = lLen * &H100& + baData(lPos)
            lPos = lPos + 1
        Next
        If lLen < &H80 Then
            Exit Function
        End If
    End If
    If lPos + lLen > lEnd Then
        Exit Function
    End If
    pvAsn1ReadDerLength = True
End Function

Private Function pvAsn1DecodeEcdsaSignature(baRetVal() As Byte, baDerSig() As Byte, ByVal lCurveSize As Long) As Boolean
    Const FUNC_NAME     As String = "Asn1DecodeEcdsaSignature"
    Dim lTotalSize      As Long
    Dim lPos            As Long
    Dim lSeqLen         As Long
    Dim lIntLen         As Long
    Dim lPart           As Long
    
    '--- ECDSA-Sig-Value ::= SEQUENCE { r INTEGER, s INTEGER }
    lTotalSize = pvArraySize(baDerSig)
    If lCurveSize <= 0 Or lTotalSize < 6 Then
        GoTo QH
    End If
    If baDerSig(0) <> LNG_ANS1_TYPE_SEQUENCE Then
        GoTo QH
    End If
    lPos = 1
    If Not pvAsn1ReadDerLength(baDerSig, lPos, lTotalSize, lSeqLen) Then
        GoTo QH
    End If
    If lPos + lSeqLen <> lTotalSize Then
        GoTo QH
    End If
    pvArrayAllocate baRetVal, 2 * lCurveSize, FUNC_NAME & ".baRetVal"
    For lPart = 0 To 1
        If lPos >= lTotalSize Then
            GoTo QH
        End If
        If baDerSig(lPos) <> LNG_ANS1_TYPE_INTEGER Then
            GoTo QH
        End If
        lPos = lPos + 1
        If Not pvAsn1ReadDerLength(baDerSig, lPos, lTotalSize, lIntLen) Then
            GoTo QH
        End If
        If lIntLen < 1 Then
            GoTo QH
        End If
        '--- reject negative DER INTEGERs
        If (baDerSig(lPos) And &H80) <> 0 Then
            GoTo QH
        End If
        '--- strip at most one canonical DER positive sign byte
        If baDerSig(lPos) = 0 Then
            If lIntLen = 1 Then
                '--- reject zero r or s
                GoTo QH
            ElseIf (baDerSig(lPos + 1) And &H80) = 0 Then
                '--- reject non-minimal leading zero byte
                GoTo QH
            End If
            lPos = lPos + 1
            lIntLen = lIntLen - 1
        End If
        If lIntLen > lCurveSize Then
            GoTo QH
        End If
        Call CopyMemory(baRetVal(lPart * lCurveSize + lCurveSize - lIntLen), baDerSig(lPos), lIntLen)
        lPos = lPos + lIntLen
    Next
    If lPos <> lTotalSize Then
        GoTo QH
    End If
    '--- success
    pvAsn1DecodeEcdsaSignature = True
QH:
    If Not pvAsn1DecodeEcdsaSignature Then
        Erase baRetVal
    End If
End Function

Private Function pvAsn1EncodeEcdsaSignature(baRetVal() As Byte, baPlainSig() As Byte, ByVal lPartSize As Long) As Boolean
    Dim uOutput         As UcsBuffer
    Dim lStart          As Long
    
    pvBufferWriteLong uOutput, LNG_ANS1_TYPE_SEQUENCE
    pvBufferWriteBlockStart uOutput
        pvBufferWriteLong uOutput, LNG_ANS1_TYPE_INTEGER
        pvBufferWriteBlockStart uOutput
            For lStart = 0 To lPartSize - 1
                If baPlainSig(lStart) <> 0 Then
                    Exit For
                End If
            Next
            If (baPlainSig(lStart) And &H80) <> 0 Then
                pvBufferWriteLong uOutput, 0
            End If
            pvBufferWriteBlob uOutput, VarPtr(baPlainSig(lStart)), lPartSize - lStart
        pvBufferWriteBlockEnd uOutput
        pvBufferWriteLong uOutput, LNG_ANS1_TYPE_INTEGER
        pvBufferWriteBlockStart uOutput
            For lStart = 0 To lPartSize - 1
                If baPlainSig(lPartSize + lStart) <> 0 Then
                    Exit For
                End If
            Next
            If (baPlainSig(lPartSize + lStart) And &H80) <> 0 Then
                pvBufferWriteLong uOutput, 0
            End If
            pvBufferWriteBlob uOutput, VarPtr(baPlainSig(lPartSize + lStart)), lPartSize - lStart
        pvBufferWriteBlockEnd uOutput
    pvBufferWriteBlockEnd uOutput
    pvBufferWriteEOF uOutput
    '--- success
    pvAsn1EncodeEcdsaSignature = True
    baRetVal = uOutput.Data
End Function

Private Function pvCryptoInit() As Boolean
    Const FUNC_NAME     As String = "CryptoInit"
    Dim lOffset         As Long
    Dim lIdx            As Long
    Dim baThunk()       As Byte
    Dim hResult         As Long
    Dim sApiSource      As String
    
    With m_uData
        If .hRandomProv = 0 Then
            If CryptAcquireContext(.hRandomProv, vbNullString, vbNullString, PROV_RSA_FULL, CRYPT_VERIFYCONTEXT) = 0 Then
                hResult = Err.LastDllError
                sApiSource = "CryptAcquireContext"
                GoTo QH
            End If
        End If
        If m_uData.Thunk = 0 Then
            '--- prepare thunk/context in executable memory
            pvGetThunkData baThunk
            .Thunk = VirtualAlloc(0, UBound(baThunk) + 1, MEM_COMMIT, PAGE_EXECUTE_READWRITE)
            If .Thunk = 0 Then
                hResult = Err.LastDllError
                sApiSource = "VirtualAlloc"
                GoTo QH
            End If
            Call CopyMemory(ByVal .Thunk, baThunk(0), UBound(baThunk) + 1)
            pvGetGlobData .Glob
            '--- init pfns from thunk addr + offsets stored at beginning of it
            For lIdx = LBound(.Pfn) To UBound(.Pfn)
                Call CopyMemory(lOffset, ByVal UnsignedAdd(.Thunk, LenB(lOffset) * lIdx), LenB(lOffset))
                .Pfn(lIdx) = UnsignedAdd(.Thunk, lOffset)
            Next
            '--- init pfns trampolines
            Call pvPatchTrampoline(AddressOf pvCallSecpMakeKey)
            Call pvPatchTrampoline(AddressOf pvCallSecpSharedSecret)
            Call pvPatchTrampoline(AddressOf pvCallSecpUncompressKey)
            Call pvPatchTrampoline(AddressOf pvCallSecpSign)
            Call pvPatchTrampoline(AddressOf pvCallSecpVerify)
            Call pvPatchTrampoline(AddressOf pvCallCurve25519Multiply)
            Call pvPatchTrampoline(AddressOf pvCallCurve25519MulBase)
            Call pvPatchTrampoline(AddressOf pvCallSha2Init)
            Call pvPatchTrampoline(AddressOf pvCallSha2Update)
            Call pvPatchTrampoline(AddressOf pvCallSha2Final)
            Call pvPatchTrampoline(AddressOf pvCallChacha20Poly1305Encrypt)
            Call pvPatchTrampoline(AddressOf pvCallChacha20Poly1305Decrypt)
            Call pvPatchTrampoline(AddressOf pvCallAesGcmEncrypt)
            Call pvPatchTrampoline(AddressOf pvCallAesGcmDecrypt)
            Call pvPatchTrampoline(AddressOf pvCallAesCbcEncrypt)
            Call pvPatchTrampoline(AddressOf pvCallAesCbcDecrypt)
            Call pvPatchTrampoline(AddressOf pvCallRsaModExp)
            Call pvPatchTrampoline(AddressOf pvCallRsaCrtModExp)
            '--- init thunk's first 4 bytes -> global data in C/C++
            Call CopyMemory(ByVal .Thunk, VarPtr(.Glob(0)), 4)
            Call CopyMemory(.Glob(0), GetProcAddress(GetModuleHandle("ole32"), "CoTaskMemAlloc"), 4)
            Call CopyMemory(.Glob(4), GetProcAddress(GetModuleHandle("ole32"), "CoTaskMemRealloc"), 4)
            Call CopyMemory(.Glob(8), GetProcAddress(GetModuleHandle("ole32"), "CoTaskMemFree"), 4)
        End If
    End With
    '--- success
    pvCryptoInit = True
QH:
    If LenB(sApiSource) <> 0 Then
        ErrRaise IIf(hResult < 0, hResult, hResult Or LNG_FACILITY_WIN32), FUNC_NAME & "." & sApiSource
    End If
End Function

#If False Then
Public Sub pvCryptoTerminate()
    With m_uData
        If .hRandomProv <> 0 Then
            Call CryptReleaseContext(.hRandomProv, 0)
            .hRandomProv = 0
        End If
    End With
End Sub
#End If

Private Function pvCryptoEcdhCurve25519MakeKey(baPrivate() As Byte, baPublic() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoEcdhCurve25519MakeKey"
    Const MAX_RETRIES   As Long = 16
    Dim lIdx            As Long
    
    pvArrayAllocate baPrivate, LNG_X25519_KEYSZ, FUNC_NAME & ".baPrivate"
    pvArrayAllocate baPublic, LNG_X25519_KEYSZ, FUNC_NAME & ".baPublic"
    For lIdx = 1 To MAX_RETRIES
        pvCryptoRandomBytes VarPtr(baPrivate(0)), LNG_X25519_KEYSZ
        If pvArrayAccumulateOr(baPrivate) <> 0 Then
            Exit For
        End If
    Next
    '--- fix privkey randomness
    baPrivate(0) = baPrivate(0) And &HF8
    baPrivate(LNG_X25519_KEYSZ - 1) = (baPrivate(LNG_X25519_KEYSZ - 1) And &H7F) Or &H40
    Debug.Assert pvPatchTrampoline(AddressOf pvCallCurve25519MulBase)
    pvCallCurve25519MulBase m_uData.Pfn(ucsPfnCurve25519ScalarMultBase), baPublic(0), baPrivate(0)
    '--- success
    pvCryptoEcdhCurve25519MakeKey = True
End Function

Private Function pvCryptoEcdhCurve25519SharedSecret(baRetVal() As Byte, baPrivate() As Byte, baPublic() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoEcdhCurve25519SharedSecret"
    
    If pvArraySize(baPrivate) = LNG_X25519_KEYSZ And pvArraySize(baPublic) = LNG_X25519_KEYSZ Then
        pvArrayAllocate baRetVal, LNG_X25519_KEYSZ, FUNC_NAME & ".baRetVal"
        Debug.Assert pvPatchTrampoline(AddressOf pvCallCurve25519Multiply)
        pvCallCurve25519Multiply m_uData.Pfn(ucsPfnCurve25519ScalarMultiply), baRetVal(0), baPrivate(0), baPublic(0)
        '--- RFC 7748 section 6.1 / RFC 8446 section 7.4.2: reject all-zero shared secret
        If pvArrayAccumulateOr(baRetVal) = 0 Then
            Erase baRetVal
            Exit Function
        End If
        '--- success
        pvCryptoEcdhCurve25519SharedSecret = True
    End If
End Function

Private Function pvCryptoEcdhSecp256r1MakeKey(baPrivate() As Byte, baPublic() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoEcdhSecp256r1MakeKey"
    Const MAX_RETRIES   As Long = 16
    Dim lIdx            As Long
    
    pvArrayAllocate baPrivate, LNG_SECP256R1_KEYSZ, FUNC_NAME & ".baPrivate"
    pvArrayAllocate baPublic, 2 * LNG_SECP256R1_KEYSZ + 1, FUNC_NAME & ".baPublic"
    For lIdx = 1 To MAX_RETRIES
        pvCryptoRandomBytes VarPtr(baPrivate(0)), LNG_SECP256R1_KEYSZ
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSecpMakeKey)
        If pvCallSecpMakeKey(m_uData.Pfn(ucsPfnSecp256r1MakeKey), baPublic(0), baPrivate(0)) = 1 Then
            Exit For
        End If
    Next
    If lIdx > MAX_RETRIES Then
        GoTo QH
    End If
    '--- success
    pvCryptoEcdhSecp256r1MakeKey = True
QH:
End Function

Private Function pvCryptoEcdhSecp256r1SharedSecret(baRetVal() As Byte, baPrivate() As Byte, baPublic() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoEcdhSecp256r1SharedSecret"
    
    If UBound(baPrivate) = LNG_SECP256R1_KEYSZ - 1 And UBound(baPublic) >= LNG_SECP256R1_KEYSZ Then
        pvArrayAllocate baRetVal, LNG_SECP256R1_KEYSZ, FUNC_NAME & ".baRetVal"
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSecpSharedSecret)
        If pvCallSecpSharedSecret(m_uData.Pfn(ucsPfnSecp256r1SharedSecret), baPublic(0), baPrivate(0), baRetVal(0)) = 0 Then
            GoTo QH
        End If
        '--- success
        pvCryptoEcdhSecp256r1SharedSecret = True
    End If
QH:
End Function

Private Function pvCryptoEcdhSecp256r1UncompressKey(baRetVal() As Byte, baPublic() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoEcdhSecp256r1UncompressKey"

    pvArrayAllocate baRetVal, 1 + 2 * LNG_SECP256R1_KEYSZ, FUNC_NAME & ".baRetVal"
    Debug.Assert pvPatchTrampoline(AddressOf pvCallSecpUncompressKey)
    If pvCallSecpUncompressKey(m_uData.Pfn(ucsPfnSecp256r1UncompressKey), baPublic(0), baRetVal(0)) = 0 Then
        GoTo QH
    End If
    '--- success
    pvCryptoEcdhSecp256r1UncompressKey = True
QH:
End Function

Private Function pvCryptoEcdsaSecp256r1Sign(baRetVal() As Byte, baPrivKey() As Byte, baHash() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoEcdsaSecp256r1Sign"
    Const MAX_RETRIES   As Long = 16
    Dim baRandom()      As Byte
    Dim lIdx            As Long
    
    If pvArraySize(baPrivKey) <> LNG_SECP256R1_KEYSZ Or pvArraySize(baHash) < LNG_SECP256R1_KEYSZ Then
        GoTo QH
    End If
    pvArrayAllocate baRandom, LNG_SECP256R1_KEYSZ, FUNC_NAME & ".baRandom"
    pvArrayAllocate baRetVal, 2 * LNG_SECP256R1_KEYSZ, FUNC_NAME & ".baRetVal"
    For lIdx = 1 To MAX_RETRIES
        pvCryptoRandomBytes VarPtr(baRandom(0)), LNG_SECP256R1_KEYSZ
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSecpSign)
        If pvCallSecpSign(m_uData.Pfn(ucsPfnSecp256r1Sign), baPrivKey(0), baHash(0), baRandom(0), baRetVal(0)) <> 0 Then
            Exit For
        End If
    Next
    If lIdx > MAX_RETRIES Then
        GoTo QH
    End If
    '--- success
    pvCryptoEcdsaSecp256r1Sign = True
QH:
End Function

Private Function pvCryptoEcdsaSecp256r1Verify(baPublic() As Byte, baHash() As Byte, baSignature() As Byte) As Boolean
    If pvArraySize(baPublic) < LNG_SECP256R1_KEYSZ + 1 Or pvArraySize(baHash) < LNG_SECP256R1_KEYSZ Or pvArraySize(baSignature) <> 2 * LNG_SECP256R1_KEYSZ Then
        Exit Function
    End If
    Debug.Assert pvPatchTrampoline(AddressOf pvCallSecpVerify)
    pvCryptoEcdsaSecp256r1Verify = (pvCallSecpVerify(m_uData.Pfn(ucsPfnSecp256r1Verify), baPublic(0), baHash(0), baSignature(0)) <> 0)
End Function

Private Function pvCryptoEcdhSecp384r1MakeKey(baPrivate() As Byte, baPublic() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoEcdhSecp384r1MakeKey"
    Const MAX_RETRIES   As Long = 16
    Dim lIdx            As Long
    
    pvArrayAllocate baPrivate, LNG_SECP384R1_KEYSZ, FUNC_NAME & ".baPrivate"
    pvArrayAllocate baPublic, 2 * LNG_SECP384R1_KEYSZ + 1, FUNC_NAME & ".baPublic"
    For lIdx = 1 To MAX_RETRIES
        pvCryptoRandomBytes VarPtr(baPrivate(0)), LNG_SECP384R1_KEYSZ
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSecpMakeKey)
        If pvCallSecpMakeKey(m_uData.Pfn(ucsPfnSecp384r1MakeKey), baPublic(0), baPrivate(0)) = 1 Then
            Exit For
        End If
    Next
    If lIdx > MAX_RETRIES Then
        GoTo QH
    End If
    '--- success
    pvCryptoEcdhSecp384r1MakeKey = True
QH:
End Function

Private Function pvCryptoEcdhSecp384r1SharedSecret(baRetVal() As Byte, baPrivate() As Byte, baPublic() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoEcdhSecp384r1SharedSecret"
    
    If UBound(baPrivate) = LNG_SECP384R1_KEYSZ - 1 And UBound(baPublic) >= LNG_SECP384R1_KEYSZ Then
        pvArrayAllocate baRetVal, LNG_SECP384R1_KEYSZ, FUNC_NAME & ".baRetVal"
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSecpSharedSecret)
        If pvCallSecpSharedSecret(m_uData.Pfn(ucsPfnSecp384r1SharedSecret), baPublic(0), baPrivate(0), baRetVal(0)) = 0 Then
            GoTo QH
        End If
        '--- success
        pvCryptoEcdhSecp384r1SharedSecret = True
    End If
QH:
End Function

Private Function pvCryptoEcdhSecp384r1UncompressKey(baRetVal() As Byte, baPublic() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoEcdhSecp384r1UncompressKey"

    pvArrayAllocate baRetVal, 1 + 2 * LNG_SECP384R1_KEYSZ, FUNC_NAME & ".baRetVal"
    Debug.Assert pvPatchTrampoline(AddressOf pvCallSecpUncompressKey)
    If pvCallSecpUncompressKey(m_uData.Pfn(ucsPfnSecp384r1UncompressKey), baPublic(0), baRetVal(0)) = 0 Then
        GoTo QH
    End If
    '--- success
    pvCryptoEcdhSecp384r1UncompressKey = True
QH:
End Function

Private Function pvCryptoEcdsaSecp384r1Sign(baRetVal() As Byte, baPrivKey() As Byte, baHash() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoEcdsaSecp384r1Sign"
    Const MAX_RETRIES   As Long = 16
    Dim baRandom()      As Byte
    Dim lIdx            As Long
    
    If pvArraySize(baPrivKey) <> LNG_SECP384R1_KEYSZ Or pvArraySize(baHash) < LNG_SECP384R1_KEYSZ Then
        GoTo QH
    End If
    pvArrayAllocate baRandom, LNG_SECP384R1_KEYSZ, FUNC_NAME & ".baRandom"
    pvArrayAllocate baRetVal, 2 * LNG_SECP384R1_KEYSZ, FUNC_NAME & ".baRetVal"
    For lIdx = 1 To MAX_RETRIES
        pvCryptoRandomBytes VarPtr(baRandom(0)), LNG_SECP384R1_KEYSZ
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSecpSign)
        If pvCallSecpSign(m_uData.Pfn(ucsPfnSecp384r1Sign), baPrivKey(0), baHash(0), baRandom(0), baRetVal(0)) <> 0 Then
            Exit For
        End If
    Next
    If lIdx > MAX_RETRIES Then
        GoTo QH
    End If
    '--- success
    pvCryptoEcdsaSecp384r1Sign = True
QH:
End Function

Private Function pvCryptoEcdsaSecp384r1Verify(baPublic() As Byte, baHash() As Byte, baSignature() As Byte) As Boolean
    If pvArraySize(baPublic) < LNG_SECP384R1_KEYSZ + 1 Or pvArraySize(baHash) < LNG_SECP384R1_KEYSZ Or pvArraySize(baSignature) <> 2 * LNG_SECP384R1_KEYSZ Then
        Exit Function
    End If
    Debug.Assert pvPatchTrampoline(AddressOf pvCallSecpVerify)
    pvCryptoEcdsaSecp384r1Verify = (pvCallSecpVerify(m_uData.Pfn(ucsPfnSecp384r1Verify), baPublic(0), baHash(0), baSignature(0)) <> 0)
End Function

Private Function pvCryptoHashSha1(baRetVal() As Byte, baInput() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1) As Boolean
    Const FUNC_NAME     As String = "CryptoHashSha256"
    Dim lPtr            As Long
    Dim hHash           As Long
    
    If Size < 0 Then
        Size = pvArraySize(baInput) - Pos
    Else
        Debug.Assert pvArraySize(baInput) >= Pos + Size
    End If
    If Size > 0 Or Pos < pvArraySize(baInput) Then
        lPtr = VarPtr(baInput(Pos))
    End If
    pvArrayAllocate baRetVal, LNG_SHA1_HASHSZ, FUNC_NAME & ".baRetVal"
    If CryptCreateHash(m_uData.hRandomProv, CALG_SHA1, 0, 0, hHash) = 0 Then
        GoTo QH
    End If
    If CryptHashData(hHash, ByVal lPtr, Size, 0) = 0 Then
        GoTo QH
    End If
    If CryptGetHashParam(hHash, HP_HASHVAL, baRetVal(0), LNG_SHA1_HASHSZ, 0) = 0 Then
        GoTo QH
    End If
    '--- success
    pvCryptoHashSha1 = True
QH:
    If hHash <> 0 Then
        Call CryptDestroyHash(hHash)
    End If
End Function

Private Function pvCryptoHashSha224(baRetVal() As Byte, baInput() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1) As Boolean
    Const FUNC_NAME     As String = "CryptoHashSha224"
    Dim lCtxPtr         As Long
    Dim lPtr            As Long
    Static H224(0 To 7) As Long
    
    If H224(0) = 0 Then
        H224(0) = &HC1059ED8
        H224(1) = &H367CD507
        H224(2) = &H3070DD17
        H224(3) = &HF70E5939
        H224(4) = &HFFC00B31
        H224(5) = &H68581511
        H224(6) = &H64F98FA7
        H224(7) = &HBEFA4FA4
    End If
    If Size < 0 Then
        Size = pvArraySize(baInput) - Pos
    Else
        Debug.Assert pvArraySize(baInput) >= Pos + Size
    End If
    If Size > 0 Then
        lPtr = VarPtr(baInput(Pos))
    End If
    pvArrayAllocate baRetVal, LNG_SHA256_HASHSZ, FUNC_NAME & ".baRetVal"
    With m_uData
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Init)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Update)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Final)
        lCtxPtr = VarPtr(.HashCtx(0))
        pvCallSha2Init .Pfn(ucsPfnSha256Init), lCtxPtr
        Call CopyMemory(ByVal lCtxPtr, H224(0), 32)
        pvCallSha2Update .Pfn(ucsPfnSha256Update), lCtxPtr, lPtr, Size
        pvCallSha2Final .Pfn(ucsPfnSha256Final), lCtxPtr, baRetVal(0)
    End With
    pvArrayReallocate baRetVal, LNG_SHA224_HASHSZ, FUNC_NAME & ".baRetVal"
    '--- success
    pvCryptoHashSha224 = True
End Function

Private Function pvCryptoHashSha256(baRetVal() As Byte, baInput() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1) As Boolean
    Const FUNC_NAME     As String = "CryptoHashSha256"
    Dim lCtxPtr         As Long
    Dim lPtr            As Long
    
    If Size < 0 Then
        Size = pvArraySize(baInput) - Pos
    Else
        Debug.Assert pvArraySize(baInput) >= Pos + Size
    End If
    If Size > 0 Then
        lPtr = VarPtr(baInput(Pos))
    End If
    pvArrayAllocate baRetVal, LNG_SHA256_HASHSZ, FUNC_NAME & ".baRetVal"
    With m_uData
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Init)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Update)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Final)
        lCtxPtr = VarPtr(.HashCtx(0))
        pvCallSha2Init .Pfn(ucsPfnSha256Init), lCtxPtr
        pvCallSha2Update .Pfn(ucsPfnSha256Update), lCtxPtr, lPtr, Size
        pvCallSha2Final .Pfn(ucsPfnSha256Final), lCtxPtr, baRetVal(0)
    End With
    '--- success
    pvCryptoHashSha256 = True
End Function

Private Function pvCryptoHashSha384(baRetVal() As Byte, baInput() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1) As Boolean
    Const FUNC_NAME     As String = "CryptoHashSha384"
    Dim lCtxPtr         As Long
    Dim lPtr            As Long
    
    If Size < 0 Then
        Size = pvArraySize(baInput) - Pos
    Else
        Debug.Assert pvArraySize(baInput) >= Pos + Size
    End If
    If Size > 0 Then
        lPtr = VarPtr(baInput(Pos))
    End If
    pvArrayAllocate baRetVal, LNG_SHA384_HASHSZ, FUNC_NAME & ".baRetVal"
    With m_uData
        lCtxPtr = VarPtr(.HashCtx(0))
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Init)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Update)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Final)
        pvCallSha2Init .Pfn(ucsPfnSha384Init), lCtxPtr
        pvCallSha2Update .Pfn(ucsPfnSha384Update), lCtxPtr, lPtr, Size
        pvCallSha2Final .Pfn(ucsPfnSha384Final), lCtxPtr, baRetVal(0)
    End With
    '--- success
    pvCryptoHashSha384 = True
End Function

Private Function pvCryptoHashSha512(baRetVal() As Byte, baInput() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1) As Boolean
    Const FUNC_NAME     As String = "CryptoHashSha512"
    Dim lCtxPtr         As Long
    Dim lPtr            As Long
    
    If Size < 0 Then
        Size = pvArraySize(baInput) - Pos
    Else
        Debug.Assert pvArraySize(baInput) >= Pos + Size
    End If
    If Size > 0 Then
        lPtr = VarPtr(baInput(Pos))
    End If
    pvArrayAllocate baRetVal, LNG_SHA512_HASHSZ, FUNC_NAME & ".baRetVal"
    With m_uData
        lCtxPtr = VarPtr(.HashCtx(0))
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Init)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Update)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Final)
        pvCallSha2Init .Pfn(ucsPfnSha512Init), lCtxPtr
        pvCallSha2Update .Pfn(ucsPfnSha512Update), lCtxPtr, lPtr, Size
        pvCallSha2Final .Pfn(ucsPfnSha512Final), lCtxPtr, baRetVal(0)
    End With
    '--- success
    pvCryptoHashSha512 = True
End Function

Private Function pvCryptoHmacSha1(baRetVal() As Byte, baKey() As Byte, baInput() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1) As Boolean
    Const FUNC_NAME     As String = "CryptoHmacSha1"
    Dim lPtr            As Long
    Dim lIdx            As Long
    Dim hHash           As Long
    
    Debug.Assert UBound(baKey) < LNG_SHA1_BLOCKSZ
    If Size < 0 Then
        Size = pvArraySize(baInput) - Pos
    Else
        Debug.Assert pvArraySize(baInput) >= Pos + Size
    End If
    If Size > 0 Then
        lPtr = VarPtr(baInput(Pos))
    End If
    With m_uData
        '-- inner hash
        Call FillMemory(.HashPad(0), LNG_SHA1_BLOCKSZ, LNG_HMAC_INNER_PAD)
        For lIdx = 0 To UBound(baKey)
            .HashPad(lIdx) = baKey(lIdx) Xor LNG_HMAC_INNER_PAD
        Next
        If CryptCreateHash(m_uData.hRandomProv, CALG_SHA1, 0, 0, hHash) = 0 Then
            GoTo QH
        End If
        If CryptHashData(hHash, .HashPad(0), LNG_SHA1_BLOCKSZ, 0) = 0 Then
            GoTo QH
        End If
        If CryptHashData(hHash, ByVal lPtr, Size, 0) = 0 Then
            GoTo QH
        End If
        If CryptGetHashParam(hHash, HP_HASHVAL, .HashFinal(0), LNG_SHA1_HASHSZ, 0) = 0 Then
            GoTo QH
        End If
        Call CryptDestroyHash(hHash)
        hHash = 0
        '-- outer hash
        Call FillMemory(.HashPad(0), LNG_SHA1_BLOCKSZ, LNG_HMAC_OUTER_PAD)
        For lIdx = 0 To UBound(baKey)
            .HashPad(lIdx) = baKey(lIdx) Xor LNG_HMAC_OUTER_PAD
        Next
        If CryptCreateHash(m_uData.hRandomProv, CALG_SHA1, 0, 0, hHash) = 0 Then
            GoTo QH
        End If
        If CryptHashData(hHash, .HashPad(0), LNG_SHA1_BLOCKSZ, 0) = 0 Then
            GoTo QH
        End If
        If CryptHashData(hHash, .HashFinal(0), LNG_SHA1_HASHSZ, 0) = 0 Then
            GoTo QH
        End If
        pvArrayAllocate baRetVal, LNG_SHA1_HASHSZ, FUNC_NAME & ".baRetVal"
        If CryptGetHashParam(hHash, HP_HASHVAL, baRetVal(0), LNG_SHA1_HASHSZ, 0) = 0 Then
            GoTo QH
        End If
    End With
    '--- success
    pvCryptoHmacSha1 = True
QH:
    If hHash <> 0 Then
        Call CryptDestroyHash(hHash)
    End If
End Function

Private Function pvCryptoHmacSha256(baRetVal() As Byte, baKey() As Byte, baInput() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1) As Boolean
    Const FUNC_NAME     As String = "CryptoHmacSha256"
    Dim lCtxPtr         As Long
    Dim lPtr            As Long
    Dim lIdx            As Long
    
    Debug.Assert UBound(baKey) < LNG_SHA256_BLOCKSZ
    If Size < 0 Then
        Size = pvArraySize(baInput) - Pos
    Else
        Debug.Assert pvArraySize(baInput) >= Pos + Size
    End If
    If Size > 0 Then
        lPtr = VarPtr(baInput(Pos))
    End If
    With m_uData
        lCtxPtr = VarPtr(.HashCtx(0))
        pvArrayAllocate baRetVal, LNG_SHA256_HASHSZ, FUNC_NAME & ".baRetVal"
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Init)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Update)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Final)
        '-- inner hash
        Call FillMemory(.HashPad(0), LNG_SHA256_BLOCKSZ, LNG_HMAC_INNER_PAD)
        For lIdx = 0 To UBound(baKey)
            .HashPad(lIdx) = baKey(lIdx) Xor LNG_HMAC_INNER_PAD
        Next
        pvCallSha2Init .Pfn(ucsPfnSha256Init), lCtxPtr
        pvCallSha2Update .Pfn(ucsPfnSha256Update), lCtxPtr, VarPtr(.HashPad(0)), LNG_SHA256_BLOCKSZ
        pvCallSha2Update .Pfn(ucsPfnSha256Update), lCtxPtr, lPtr, Size
        pvCallSha2Final .Pfn(ucsPfnSha256Final), lCtxPtr, .HashFinal(0)
        '-- outer hash
        Call FillMemory(.HashPad(0), LNG_SHA256_BLOCKSZ, LNG_HMAC_OUTER_PAD)
        For lIdx = 0 To UBound(baKey)
            .HashPad(lIdx) = baKey(lIdx) Xor LNG_HMAC_OUTER_PAD
        Next
        pvCallSha2Init .Pfn(ucsPfnSha256Init), lCtxPtr
        pvCallSha2Update .Pfn(ucsPfnSha256Update), lCtxPtr, VarPtr(.HashPad(0)), LNG_SHA256_BLOCKSZ
        pvCallSha2Update .Pfn(ucsPfnSha256Update), lCtxPtr, VarPtr(.HashFinal(0)), LNG_SHA256_HASHSZ
        pvCallSha2Final .Pfn(ucsPfnSha256Final), lCtxPtr, baRetVal(0)
    End With
    '--- success
    pvCryptoHmacSha256 = True
End Function

Private Function pvCryptoHmacSha384(baRetVal() As Byte, baKey() As Byte, baInput() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1) As Boolean
    Const FUNC_NAME     As String = "CryptoHmacSha384"
    Dim lCtxPtr         As Long
    Dim lPtr            As Long
    Dim lIdx            As Long
    
    Debug.Assert UBound(baKey) < LNG_SHA384_BLOCKSZ
    If Size < 0 Then
        Size = pvArraySize(baInput) - Pos
    Else
        Debug.Assert pvArraySize(baInput) >= Pos + Size
    End If
    If Size > 0 Then
        lPtr = VarPtr(baInput(Pos))
    End If
    With m_uData
        lCtxPtr = VarPtr(.HashCtx(0))
        pvArrayAllocate baRetVal, LNG_SHA384_HASHSZ, FUNC_NAME & ".baRetVal"
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Init)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Update)
        Debug.Assert pvPatchTrampoline(AddressOf pvCallSha2Final)
        '-- inner hash
        Call FillMemory(.HashPad(0), LNG_SHA384_BLOCKSZ, LNG_HMAC_INNER_PAD)
        For lIdx = 0 To UBound(baKey)
            .HashPad(lIdx) = baKey(lIdx) Xor LNG_HMAC_INNER_PAD
        Next
        pvCallSha2Init .Pfn(ucsPfnSha384Init), lCtxPtr
        pvCallSha2Update .Pfn(ucsPfnSha384Update), lCtxPtr, VarPtr(.HashPad(0)), LNG_SHA384_BLOCKSZ
        pvCallSha2Update .Pfn(ucsPfnSha384Update), lCtxPtr, lPtr, Size
        pvCallSha2Final .Pfn(ucsPfnSha384Final), lCtxPtr, .HashFinal(0)
        '-- outer hash
        Call FillMemory(.HashPad(0), LNG_SHA384_BLOCKSZ, LNG_HMAC_OUTER_PAD)
        For lIdx = 0 To UBound(baKey)
            .HashPad(lIdx) = baKey(lIdx) Xor LNG_HMAC_OUTER_PAD
        Next
        pvCallSha2Init .Pfn(ucsPfnSha384Init), lCtxPtr
        pvCallSha2Update .Pfn(ucsPfnSha384Update), lCtxPtr, VarPtr(.HashPad(0)), LNG_SHA384_BLOCKSZ
        pvCallSha2Update .Pfn(ucsPfnSha384Update), lCtxPtr, VarPtr(.HashFinal(0)), LNG_SHA384_HASHSZ
        pvCallSha2Final .Pfn(ucsPfnSha384Final), lCtxPtr, baRetVal(0)
    End With
    '--- success
    pvCryptoHmacSha384 = True
End Function

Private Function pvCryptoBulkChacha20Poly1305Encrypt( _
            baNonce() As Byte, baKey() As Byte, _
            baAad() As Byte, ByVal lAadPos As Long, ByVal lAadSize As Long, _
            baBuffer() As Byte, ByVal lPos As Long, ByVal lSize As Long) As Boolean
    Dim lAadPtr         As Long
    
    Debug.Assert pvArraySize(baNonce) = LNG_CHACHA20POLY1305_IVSZ
    Debug.Assert pvArraySize(baKey) = LNG_CHACHA20_KEYSZ
    Debug.Assert pvArraySize(baBuffer) >= lPos + lSize + LNG_CHACHA20POLY1305_TAGSZ
    If lAadSize > 0 Then
        lAadPtr = VarPtr(baAad(lAadPos))
    End If
    Debug.Assert pvPatchTrampoline(AddressOf pvCallChacha20Poly1305Encrypt)
    Call pvCallChacha20Poly1305Encrypt(m_uData.Pfn(ucsPfnChacha20Poly1305Encrypt), _
            baKey(0), baNonce(0), _
            lAadPtr, lAadSize, _
            baBuffer(lPos), lSize, _
            baBuffer(lPos), baBuffer(lPos + lSize))
    '--- success
    pvCryptoBulkChacha20Poly1305Encrypt = True
End Function

Private Function pvCryptoBulkChacha20Poly1305Decrypt( _
            baNonce() As Byte, baKey() As Byte, _
            baAad() As Byte, ByVal lAadPos As Long, ByVal lAadSize As Long, _
            baBuffer() As Byte, ByVal lPos As Long, ByVal lSize As Long) As Boolean
    Debug.Assert pvArraySize(baNonce) = LNG_CHACHA20POLY1305_IVSZ
    Debug.Assert pvArraySize(baKey) = LNG_CHACHA20_KEYSZ
    Debug.Assert pvArraySize(baBuffer) >= lPos + lSize
    If lSize < LNG_CHACHA20POLY1305_TAGSZ Or lPos < 0 Or lPos + lSize > pvArraySize(baBuffer) Then
        Exit Function
    End If
    Debug.Assert pvPatchTrampoline(AddressOf pvCallChacha20Poly1305Decrypt)
    If pvCallChacha20Poly1305Decrypt(m_uData.Pfn(ucsPfnChacha20Poly1305Decrypt), _
            baKey(0), baNonce(0), _
            baAad(lAadPos), lAadSize, _
            baBuffer(lPos), lSize - LNG_CHACHA20POLY1305_TAGSZ, _
            baBuffer(lPos + lSize - LNG_CHACHA20POLY1305_TAGSZ), baBuffer(lPos)) = 0 Then
        '--- success
        pvCryptoBulkChacha20Poly1305Decrypt = True
    End If
End Function

Private Function pvCryptoBulkAesGcmEncrypt( _
            baNonce() As Byte, baKey() As Byte, _
            baAad() As Byte, ByVal lAadPos As Long, ByVal lAadSize As Long, _
            baBuffer() As Byte, ByVal lPos As Long, ByVal lSize As Long) As Boolean
    Dim lAadPtr         As Long
    
    Debug.Assert pvArraySize(baNonce) = LNG_AESGCM_IVSZ
    Debug.Assert pvArraySize(baKey) = LNG_AES128_KEYSZ Or pvArraySize(baKey) = LNG_AES256_KEYSZ
    Debug.Assert pvArraySize(baBuffer) >= lPos + lSize + LNG_AESGCM_TAGSZ
    If lAadSize > 0 Then
        lAadPtr = VarPtr(baAad(lAadPos))
    End If
    Debug.Assert pvPatchTrampoline(AddressOf pvCallAesGcmEncrypt)
    Call pvCallAesGcmEncrypt(m_uData.Pfn(ucsPfnAesGcmEncrypt), _
            baBuffer(lPos), baBuffer(lPos + lSize), _
            baBuffer(lPos), lSize, _
            lAadPtr, lAadSize, _
            baNonce(0), baKey(0), UBound(baKey) + 1)
    '--- success
    pvCryptoBulkAesGcmEncrypt = True
End Function

Private Function pvCryptoBulkAesGcmDecrypt( _
            baNonce() As Byte, baKey() As Byte, _
            baAad() As Byte, ByVal lAadPos As Long, ByVal lAadSize As Long, _
            baBuffer() As Byte, ByVal lPos As Long, ByVal lSize As Long) As Boolean
    Debug.Assert pvArraySize(baNonce) = LNG_AESGCM_IVSZ
    Debug.Assert pvArraySize(baKey) = LNG_AES128_KEYSZ Or pvArraySize(baKey) = LNG_AES256_KEYSZ
    Debug.Assert pvArraySize(baBuffer) >= lPos + lSize
    If lSize < LNG_AESGCM_TAGSZ Or lPos < 0 Or lPos + lSize > pvArraySize(baBuffer) Then
        Exit Function
    End If
    Debug.Assert pvPatchTrampoline(AddressOf pvCallAesGcmDecrypt)
    If pvCallAesGcmDecrypt(m_uData.Pfn(ucsPfnAesGcmDecrypt), _
            baBuffer(lPos), _
            baBuffer(lPos), lSize - LNG_AESGCM_TAGSZ, _
            baBuffer(lPos + lSize - LNG_AESGCM_TAGSZ), _
            baAad(lAadPos), lAadSize, _
            baNonce(0), baKey(0), UBound(baKey) + 1) = 0 Then
        '--- success
        pvCryptoBulkAesGcmDecrypt = True
    End If
End Function

Private Function pvCryptoBulkAesCbcEncrypt( _
            baNonce() As Byte, baKey() As Byte, _
            baBuffer() As Byte, ByVal lPos As Long, ByVal lSize As Long) As Boolean
    Debug.Assert pvArraySize(baNonce) = LNG_AESCBC_IVSZ
    Debug.Assert pvArraySize(baKey) = LNG_AES128_KEYSZ Or pvArraySize(baKey) = LNG_AES256_KEYSZ
    Debug.Assert pvArraySize(baBuffer) >= lPos + lSize
    Debug.Assert lSize Mod pvArraySize(baNonce) = 0
    Debug.Assert pvPatchTrampoline(AddressOf pvCallAesCbcEncrypt)
    Call pvCallAesCbcEncrypt(m_uData.Pfn(ucsPfnAesCbcEncrypt), _
            baBuffer(lPos), baBuffer(lPos), lSize, _
            baNonce(0), baKey(0), UBound(baKey) + 1)
    '--- success
    pvCryptoBulkAesCbcEncrypt = True
End Function

Private Function pvCryptoBulkAesCbcDecrypt( _
            baNonce() As Byte, baKey() As Byte, _
            baBuffer() As Byte, ByVal lPos As Long, ByVal lSize As Long) As Boolean
    Debug.Assert pvArraySize(baNonce) = LNG_AESCBC_IVSZ
    Debug.Assert pvArraySize(baKey) = LNG_AES128_KEYSZ Or pvArraySize(baKey) = LNG_AES256_KEYSZ
    Debug.Assert pvArraySize(baBuffer) >= lPos + lSize
    If lSize > 0 And lPos >= 0 And lPos + lSize <= pvArraySize(baBuffer) And (lSize Mod pvArraySize(baNonce)) = 0 Then
        Debug.Assert pvPatchTrampoline(AddressOf pvCallAesCbcDecrypt)
        Call pvCallAesCbcDecrypt(m_uData.Pfn(ucsPfnAesCbcDecrypt), _
                baBuffer(lPos), baBuffer(lPos), lSize, _
                baNonce(0), baKey(0), UBound(baKey) + 1)
        '--- success
        pvCryptoBulkAesCbcDecrypt = True
    End If
End Function

Private Sub pvCryptoRandomBytes(ByVal lPtr As Long, ByVal lSize As Long)
    Const FUNC_NAME     As String = "pvCryptoRandomBytes"
    Dim hResult         As Long

    If CryptGenRandom(m_uData.hRandomProv, lSize, lPtr) = 0 Then
        hResult = Err.LastDllError
        ErrRaise IIf(hResult < 0, hResult, hResult Or LNG_FACILITY_WIN32), FUNC_NAME, Replace(ERR_CALL_FAILED, "%1", "CryptGenRandom")
    End If
End Sub

Private Function pvCryptoRsaModExp(baBase() As Byte, baExp() As Byte, baModulus() As Byte, baRetVal() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoRsaModExp"
    Dim lSize           As Long
    
    lSize = pvArraySize(baModulus)
    If lSize <= 0 Or pvArraySize(baBase) <> lSize Or pvArraySize(baExp) <> lSize Then
        Exit Function
    End If
    pvArrayAllocate baRetVal, lSize, FUNC_NAME & ".baRetVal"
    Debug.Assert pvPatchTrampoline(AddressOf pvCallRsaModExp)
    Call pvCallRsaModExp(m_uData.Pfn(ucsPfnRsaModExp), lSize, baBase(0), baExp(0), baModulus(0), baRetVal(0))
    '--- success
    pvCryptoRsaModExp = True
End Function

Private Function pvCryptoRsaCrtModExp(baBase() As Byte, baExp() As Byte, baModulus() As Byte, baPrime1() As Byte, baPrime2() As Byte, baCoefficient() As Byte, baRetVal() As Byte) As Boolean
    Const FUNC_NAME     As String = "CryptoRsaCrtModExp"
    Dim lSize           As Long
    
    lSize = pvArraySize(baModulus)
    If lSize < 2 Or (lSize And 1) <> 0 Then
        Exit Function
    End If
    If pvArraySize(baBase) <> lSize Or pvArraySize(baExp) <> lSize _
            Or pvArraySize(baPrime1) <> lSize \ 2 Or pvArraySize(baPrime2) <> lSize \ 2 Or pvArraySize(baCoefficient) <> lSize \ 2 Then
        Exit Function
    End If
    pvArrayAllocate baRetVal, lSize, FUNC_NAME & ".baRetVal"
    Debug.Assert pvPatchTrampoline(AddressOf pvCallRsaCrtModExp)
    Call pvCallRsaCrtModExp(m_uData.Pfn(ucsPfnRsaCrtModExp), lSize, baBase(0), baExp(0), baModulus(0), baPrime1(0), baPrime2(0), baCoefficient(0), baRetVal(0))
    '--- success
    pvCryptoRsaCrtModExp = True
End Function

'= private ===============================================================

Private Function pvThunkAllocate(sText As String, Optional ByVal ThunkPtr As Long) As Long
    Static Map(0 To &H3FF) As Long
    Dim baInput()       As Byte
    Dim lIdx            As Long
    Dim lChar           As Long
    Dim lPtr            As Long
    
    If ThunkPtr <> 0 Then
        pvThunkAllocate = ThunkPtr
    Else
        pvThunkAllocate = VirtualAlloc(0, (Len(sText) \ 4) * 3, MEM_COMMIT, PAGE_EXECUTE_READWRITE)
        If pvThunkAllocate = 0 Then
            Exit Function
        End If
    End If
    '--- init decoding maps
    If Map(65) = 0 Then
        baInput = StrConv("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/", vbFromUnicode)
        For lIdx = 0 To UBound(baInput)
            lChar = baInput(lIdx)
            Map(&H0 + lChar) = lIdx * (2 ^ 2)
            Map(&H100 + lChar) = (lIdx And &H30) \ (2 ^ 4) Or (lIdx And &HF) * (2 ^ 12)
            Map(&H200 + lChar) = (lIdx And &H3) * (2 ^ 22) Or (lIdx And &H3C) * (2 ^ 6)
            Map(&H300 + lChar) = lIdx * (2 ^ 16)
        Next
    End If
    '--- base64 decode loop
    baInput = StrConv(Replace(Replace(sText, vbCr, vbNullString), vbLf, vbNullString), vbFromUnicode)
    lPtr = pvThunkAllocate
    For lIdx = 0 To UBound(baInput) - 3 Step 4
        lChar = Map(baInput(lIdx + 0)) Or Map(&H100 + baInput(lIdx + 1)) Or Map(&H200 + baInput(lIdx + 2)) Or Map(&H300 + baInput(lIdx + 3))
        Call CopyMemory(ByVal lPtr, lChar, 3)
        lPtr = UnsignedAdd(lPtr, 3)
    Next
End Function

Private Function pvPatchTrampoline(ByVal Pfn As Long) As Boolean
    Dim bInIDE          As Boolean
 
    Debug.Assert pvSetTrue(bInIDE)
    If bInIDE Then
        '--- note: IDE is not large-address aware
        Call CopyMemory(Pfn, ByVal Pfn + &H16, LenB(Pfn))
    Else
        Call VirtualProtect(Pfn, 8, PAGE_EXECUTE_READWRITE, 0)
    End If
    ' 0:  58                      pop    eax
    ' 1:  59                      pop    ecx
    ' 2:  50                      push   eax
    ' 3:  ff e1                   jmp    ecx
    ' 5:  90                      nop
    ' 6:  90                      nop
    ' 7:  90                      nop
    Call CopyMemory(ByVal Pfn, -802975883527609.7192@, 8)
    '--- success
    pvPatchTrampoline = True
End Function

Private Function pvSetTrue(bValue As Boolean) As Boolean
    #If TWINBASIC = 0 Then
        bValue = True
    #End If
    pvSetTrue = True
End Function

#If Not ImplUseShared Then
Private Function RedimStats(sFuncName As String, ByVal lSize As Long) As Boolean
    #If sFuncName And lSize Then
    #End If
    RedimStats = True
End Function

Public Sub RemoveCollection(ByVal oCol As Collection, Index As Variant)
    If Not oCol Is Nothing Then
        pvCallCollectionRemove oCol, Index
    End If
End Sub

Public Function SearchCollection(ByVal oCol As Collection, Index As Variant, Optional RetVal As Variant) As Boolean
    Dim vItem           As Variant
    
    If oCol Is Nothing Then
        GoTo QH
    ElseIf pvCallCollectionItem(oCol, Index, vItem) < 0 Then
        GoTo QH
    End If
    If IsObject(vItem) Then
        Set RetVal = vItem
    Else
        RetVal = vItem
    End If
    '--- success
    SearchCollection = True
QH:
End Function

Public Function FromBase64Array(sText As String) As Byte()
    Const FUNC_NAME     As String = "FromBase64Array"
    Dim baRetVal()      As Byte
    Dim lSize           As Long

    lSize = (Len(sText) \ 4) * 3
    pvArrayAllocate baRetVal, lSize, FUNC_NAME & ".baRetVal"
    pvThunkAllocate sText, VarPtr(baRetVal(0))
    If Right$(sText, 2) = "==" Then
        pvArrayReallocate baRetVal, lSize - 2, FUNC_NAME & ".baRetVal"
    ElseIf Right$(sText, 1) = "=" Then
        pvArrayReallocate baRetVal, lSize - 1, FUNC_NAME & ".baRetVal"
    End If
    FromBase64Array = baRetVal
End Function

Private Function UnsignedAdd(ByVal lUnsignedPtr As Long, ByVal lSignedOffset As Long) As Long
    '--- note: safely add *signed* offset to *unsigned* ptr for *unsigned* retval w/o overflow in LARGEADDRESSAWARE processes
    UnsignedAdd = ((lUnsignedPtr Xor &H80000000) + lSignedOffset) Xor &H80000000
End Function

Private Function pvCallCollectionItem(ByVal oCol As Collection, Index As Variant, Optional RetVal As Variant) As Long
    Const IDX_COLLECTION_ITEM As Long = 7
    
    pvPatchMethodTrampoline AddressOf mdTlsThunks.pvCallCollectionItem, IDX_COLLECTION_ITEM
    pvCallCollectionItem = pvCallCollectionItem(oCol, Index, RetVal)
End Function

Private Function pvCallCollectionRemove(ByVal oCol As Collection, Index As Variant) As Long
    Const IDX_COLLECTION_REMOVE As Long = 10
    
    pvPatchMethodTrampoline AddressOf mdTlsThunks.pvCallCollectionRemove, IDX_COLLECTION_REMOVE
    pvCallCollectionRemove = pvCallCollectionRemove(oCol, Index)
End Function

Private Function pvPatchMethodTrampoline(ByVal Pfn As Long, ByVal lMethodIdx As Long) As Boolean
    Dim bInIDE          As Boolean

    Debug.Assert pvSetTrue(bInIDE)
    If bInIDE Then
        '--- note: IDE is not large-address aware
        Call CopyMemory(Pfn, ByVal Pfn + &H16, LenB(Pfn))
    Else
        Call VirtualProtect(Pfn, 12, PAGE_EXECUTE_READWRITE, 0)
    End If
    ' 0: 8B 44 24 04          mov         eax,dword ptr [esp+4]
    ' 4: 8B 00                mov         eax,dword ptr [eax]
    ' 6: FF A0 00 00 00 00    jmp         dword ptr [eax+lMethodIdx*4]
    Call CopyMemory(ByVal Pfn, -684575231150992.4725@, 8)
    Call CopyMemory(ByVal (Pfn Xor &H80000000) + 8 Xor &H80000000, lMethodIdx * PTR_SIZE, LenB(lMethodIdx))
    '--- success
    pvPatchMethodTrampoline = True
End Function

Private Function SplitOrReindex(Expression As String, Delimiter As String) As Variant
    Dim vResult         As Variant
    Dim vTemp           As Variant
    Dim lIdx            As Long
    Dim lSize           As Long
    
    vResult = Split(Expression, Delimiter)
    '--- check if reindex needed
    If IsNumeric(vResult(0)) Then
        vTemp = vResult
        For lIdx = 0 To UBound(vTemp) Step 2
            If lSize < vTemp(lIdx) Then
                lSize = vTemp(lIdx)
            End If
        Next
        ReDim vResult(0 To lSize) As Variant
        Debug.Assert RedimStats(MODULE_NAME & ".SplitOrReindex.vResult", 0)
        For lIdx = 0 To UBound(vTemp) Step 2
            vResult(vTemp(lIdx)) = vTemp(lIdx + 1)
        Next
        SplitOrReindex = vResult
    End If
End Function

Private Function Clamp( _
            ByVal lValue As Long, _
            Optional ByVal lMin As Long = -2147483647, _
            Optional ByVal lMax As Long = 2147483647) As Long
    Select Case lValue
    Case lMin To lMax
        Clamp = lValue
    Case Is < lMin
        Clamp = lMin
    Case Is > lMax
        Clamp = lMax
    End Select
End Function

Private Property Get OsVersion() As UcsOsVersionEnum
    Const sizeof_OSVERSIONINFO As Long = 148
    Static lVersion     As Long
    Dim aVer(0 To 69)   As Long
    
    If lVersion = 0 Then
        aVer(0) = sizeof_OSVERSIONINFO          '--- [0] = dwOSVersionInfoSize
        If GetVersionEx(aVer(0)) <> 0 Then
            lVersion = aVer(1) * 100 + aVer(2)  '--- [1] = dwMajorVersion, [2] = dwMinorVersion
        End If
    End If
    OsVersion = lVersion
End Property
#End If ' Not ImplUseShared

#If (ImplCaptureTraffic And 1) <> 0 Then
Public Function TlsDesignDumpArray(baData() As Byte, Optional ByVal Pos As Long, Optional ByVal Size As Long = -1) As String
    If Size < 0 Then
        Size = UBound(baData) + 1 - Pos
    End If
    If Size > 0 Then
        TlsDesignDumpArray = TlsDesignDumpMemory(VarPtr(baData(Pos)), Size)
    End If
End Function

Public Function TlsDesignDumpMemory(ByVal lPtr As Long, ByVal lSize As Long) As String
    Dim lIdx            As Long
    Dim sHex            As String
    Dim sChar           As String
    Dim lValue          As Long
    Dim aResult()       As String
    
    ReDim aResult(0 To (lSize + 15) \ 16) As String
    Debug.Assert RedimStats("TlsDesignDumpMemory.aResult", UBound(aResult) + 1)
    For lIdx = 0 To ((lSize + 15) \ 16) * 16
        If lIdx < lSize Then
            If IsBadReadPtr(lPtr, 1) = 0 Then
                Call CopyMemory(lValue, ByVal lPtr, 1)
                sHex = sHex & Right$("0" & Hex$(lValue), 2) & " "
                If lValue >= 32 Then
                    sChar = sChar & Chr$(lValue)
                Else
                    sChar = sChar & "."
                End If
            Else
                sHex = sHex & "?? "
                sChar = sChar & "."
            End If
        Else
            sHex = sHex & "   "
        End If
        If ((lIdx + 1) Mod 4) = 0 Then
            sHex = sHex & " "
        End If
        If ((lIdx + 1) Mod 16) = 0 Then
            aResult(lIdx \ 16) = Right$("000" & Hex$(lIdx - 15), 4) & " - " & sHex & sChar
            sHex = vbNullString
            sChar = vbNullString
        End If
        lPtr = (lPtr Xor &H80000000) + 1 Xor &H80000000
    Next
    TlsDesignDumpMemory = Join(aResult, vbCrLf)
End Function

Public Function TlsConcatCollection(oCol As Collection, Optional Separator As String = vbCrLf) As String
    Dim lSize           As Long
    Dim vElem           As Variant
    
    For Each vElem In oCol
        lSize = lSize + Len(vElem) + Len(Separator)
    Next
    If lSize > 0 Then
        TlsConcatCollection = String$(lSize - Len(Separator), 0)
        lSize = 1
        For Each vElem In oCol
            If lSize <= Len(TlsConcatCollection) Then
                Mid$(TlsConcatCollection, lSize, Len(vElem) + Len(Separator)) = vElem & Separator
            End If
            lSize = lSize + Len(vElem) + Len(Separator)
        Next
    End If
End Function
#End If ' ImplCaptureTraffic

#If ImplTestCrypto Then

Public Sub TestCryptoAesGcm(oJson As Object)
    Const FUNC_NAME     As String = "TlsTestCryptoAesGcm"
    Dim oGroup          As Object
    Dim oTest           As Object
    Dim sComment        As String
    Dim sResult         As String
    Dim lPassed         As Long
    Dim lFailed         As Long
    Dim lSkipped        As Long
    '--- local
    Dim baNonce()       As Byte
    Dim baKey()         As Byte
    Dim baAad()         As Byte
    Dim baMsg()         As Byte
    Dim baCt()          As Byte
    Dim baTag()         As Byte
    Dim baBuffer()      As Byte
    
    pvCryptoInit
    For Each oGroup In JsonValue(oJson, "testGroups")
        For Each oTest In JsonValue(oGroup, "tests")
            baNonce = FromHex(JsonValue(oTest, "iv"))
            If pvArraySize(baNonce) = LNG_AESGCM_IVSZ Then
                baKey = FromHex(JsonValue(oTest, "key"))
                If pvArraySize(baKey) = LNG_AES128_KEYSZ Or pvArraySize(baKey) = LNG_AES256_KEYSZ Then
                    baAad = FromHex(JsonValue(oTest, "aad"))
                    baMsg = FromHex(JsonValue(oTest, "msg"))
                    baCt = FromHex(JsonValue(oTest, "ct"))
                    baTag = FromHex(JsonValue(oTest, "tag"))
                    baBuffer = baMsg
                    ReDim Preserve baBuffer(0 To UBound(baMsg) + UBound(baTag) + 1) As Byte
                    sResult = "valid"
                    If Not pvCryptoBulkAesGcmEncrypt(baNonce, baKey, baAad, 0, UBound(baAad) + 1, baBuffer, 0, UBound(baMsg) + 1) Then
                        sResult = "invalid"
                    Else
                        pvArrayWriteBlob baCt, UBound(baCt) + 1, VarPtr(baTag(0)), UBound(baTag) + 1
                        If Not pvArrayFastEqual(baBuffer, baCt) Then
                            sResult = "invalid"
                        End If
                    End If
                    If JsonValue(oTest, "result") = sResult Then
                        lPassed = lPassed + 1
                    Else
                        lFailed = lFailed + 1
                        sComment = JsonValue(oTest, "comment")
                        DebugLog MODULE_NAME, FUNC_NAME, "[-] " & JsonValue(oTest, "tcId") & IIf(LenB(sComment) <> 0, " (" & sComment & ")", vbNullString)
                    End If
                Else
                    lSkipped = lSkipped + 1
                End If
            Else
                lSkipped = lSkipped + 1
            End If
        Next
    Next
    DebugLog MODULE_NAME, FUNC_NAME, "[+] Passed=" & lPassed & ", Failed=" & lFailed & ", Skipped=" & lSkipped
End Sub

Public Sub TestCryptoAesCbc(oJson As Object)
    Const FUNC_NAME     As String = "TlsTestCryptoAesCbc"
    Dim oGroup          As Object
    Dim oTest           As Object
    Dim sComment        As String
    Dim sResult         As String
    Dim lPassed         As Long
    Dim lFailed         As Long
    Dim lSkipped        As Long
    '--- local
    Dim baNonce()       As Byte
    Dim baKey()         As Byte
    Dim baMsg()         As Byte
    Dim baCt()          As Byte
    Dim baBuffer()      As Byte
    Dim lPadding        As Long
    Dim baHmac(0 To 15) As Byte
    
    pvCryptoInit
    For Each oGroup In JsonValue(oJson, "testGroups")
        For Each oTest In JsonValue(oGroup, "tests")
            baNonce = FromHex(JsonValue(oTest, "iv"))
            If pvArraySize(baNonce) = LNG_AESCBC_IVSZ Then
                baKey = FromHex(JsonValue(oTest, "key"))
                If pvArraySize(baKey) = LNG_AES128_KEYSZ Or pvArraySize(baKey) = LNG_AES256_KEYSZ Then
                    baMsg = FromHex(JsonValue(oTest, "msg"))
                    baCt = FromHex(JsonValue(oTest, "ct"))
                    baBuffer = baMsg
                    '--- PKCS5 padding (note: different than padding for TLS in pvBufferWriteRecordEnd)
                    lPadding = LNG_AESCBC_IVSZ - pvArraySize(baMsg) Mod LNG_AESCBC_IVSZ
                    Debug.Assert lPadding <= pvArraySize(baHmac)
                    Call FillMemory(baHmac(0), lPadding, lPadding)
                    pvArrayWriteBlob baBuffer, UBound(baBuffer) + 1, VarPtr(baHmac(0)), lPadding
                    sResult = "valid"
                    If Not pvCryptoBulkAesCbcEncrypt(baNonce, baKey, baBuffer, 0, UBound(baBuffer) + 1) Then
                        sResult = "invalid"
                    ElseIf Not pvArrayFastEqual(baBuffer, baCt) Then
                        sResult = "invalid"
                    End If
                    If JsonValue(oTest, "result") = sResult Then
                        lPassed = lPassed + 1
                    Else
                        lFailed = lFailed + 1
                        sComment = JsonValue(oTest, "comment")
                        DebugLog MODULE_NAME, FUNC_NAME, "[-] " & JsonValue(oTest, "tcId") & IIf(LenB(sComment) <> 0, " (" & sComment & ")", vbNullString)
                    End If
                Else
                    lSkipped = lSkipped + 1
                End If
            Else
                lSkipped = lSkipped + 1
            End If
        Next
    Next
    DebugLog MODULE_NAME, FUNC_NAME, "[+] Passed=" & lPassed & ", Failed=" & lFailed & ", Skipped=" & lSkipped
End Sub

Public Sub TestCryptoChacha20(oJson As Object)
    Const FUNC_NAME     As String = "TlsTestCryptoChacha20"
    Dim oGroup          As Object
    Dim oTest           As Object
    Dim sComment        As String
    Dim sResult         As String
    Dim lPassed         As Long
    Dim lFailed         As Long
    Dim lSkipped        As Long
    '--- local
    Dim baNonce()       As Byte
    Dim baKey()         As Byte
    Dim baAad()         As Byte
    Dim baMsg()         As Byte
    Dim baCt()          As Byte
    Dim baTag()         As Byte
    Dim baBuffer()      As Byte
    
    pvCryptoInit
    For Each oGroup In JsonValue(oJson, "testGroups")
        For Each oTest In JsonValue(oGroup, "tests")
            baNonce = FromHex(JsonValue(oTest, "iv"))
            If pvArraySize(baNonce) = LNG_CHACHA20POLY1305_IVSZ Then
                baKey = FromHex(JsonValue(oTest, "key"))
                If pvArraySize(baKey) = LNG_CHACHA20_KEYSZ Then
                    baAad = FromHex(JsonValue(oTest, "aad"))
                    baMsg = FromHex(JsonValue(oTest, "msg"))
                    baCt = FromHex(JsonValue(oTest, "ct"))
                    baTag = FromHex(JsonValue(oTest, "tag"))
                    baBuffer = baMsg
                    ReDim Preserve baBuffer(0 To UBound(baMsg) + UBound(baTag) + 1) As Byte
                    sResult = "valid"
                    If Not pvCryptoBulkChacha20Poly1305Encrypt(baNonce, baKey, baAad, 0, UBound(baAad) + 1, baBuffer, 0, UBound(baMsg) + 1) Then
                        sResult = "invalid"
                    Else
                        pvArrayWriteBlob baCt, UBound(baCt) + 1, VarPtr(baTag(0)), UBound(baTag) + 1
                        If Not pvArrayFastEqual(baBuffer, baCt) Then
                            sResult = "invalid"
                        End If
                    End If
                    If JsonValue(oTest, "result") = sResult Then
                        lPassed = lPassed + 1
                    Else
                        lFailed = lFailed + 1
                        sComment = JsonValue(oTest, "comment")
                        DebugLog MODULE_NAME, FUNC_NAME, "[-] " & JsonValue(oTest, "tcId") & IIf(LenB(sComment) <> 0, " (" & sComment & ")", vbNullString)
                    End If
                Else
                    lSkipped = lSkipped + 1
                End If
            Else
                lSkipped = lSkipped + 1
            End If
        Next
    Next
    DebugLog MODULE_NAME, FUNC_NAME, "[+] Passed=" & lPassed & ", Failed=" & lFailed & ", Skipped=" & lSkipped
End Sub

Public Sub TestCryptoEcdh(oJson As Object)
    Const FUNC_NAME     As String = "TestCryptoEcdh"
    Dim oGroup          As Object
    Dim oTest           As Object
    Dim sComment        As String
    Dim sResult         As String
    Dim lPassed         As Long
    Dim lFailed         As Long
    Dim lSkipped        As Long
    '--- local
    Dim baPublic()      As Byte
    Dim baPrivate()     As Byte
    Dim baShared()      As Byte
    Dim baBuffer()      As Byte
    Dim lPtr            As Long
    Dim lSize           As Long
    Dim uPublicKeyInfo  As CERT_PUBLIC_KEY_INFO
    Dim sFlags          As String
    Dim sCurve          As String

    pvCryptoInit
    For Each oGroup In JsonValue(oJson, "testGroups")
        sCurve = JsonValue(oGroup, "curve")
        If sCurve = "secp256r1" Or sCurve = "secp384r1" Then
            For Each oTest In JsonValue(oGroup, "tests")
                baPublic = FromHex(JsonValue(oTest, "public"))
                baPrivate = FromHex(JsonValue(oTest, "private"))
                baShared = FromHex(JsonValue(oTest, "shared"))
                sFlags = Join(JsonValue(oTest, "flags/*"), ", ")
                If InStr(sFlags, "InvalidAsn") = 0 Then
                    If UBound(baPublic) >= 0 Then
                        If CryptDecodeObjectEx(X509_ASN_ENCODING, X509_PUBLIC_KEY_INFO, baPublic(0), UBound(baPublic) + 1, CRYPT_DECODE_ALLOC_FLAG Or CRYPT_DECODE_NOCOPY_FLAG, 0, lPtr, lSize) <> 0 Then
                            Call CopyMemory(uPublicKeyInfo, ByVal lPtr, LenB(uPublicKeyInfo))
                            Debug.Assert pvToStringA(uPublicKeyInfo.Algorithm.pszObjId) = szOID_ECC_PUBLIC_KEY
                            If uPublicKeyInfo.PublicKey.cbData = 0 Then
                                baPublic = vbNullString
                            Else
                                ReDim baPublic(0 To uPublicKeyInfo.PublicKey.cbData - 1) As Byte
                                Call CopyMemory(baPublic(0), ByVal uPublicKeyInfo.PublicKey.pbData, UBound(baPublic) + 1)
                            End If
                            Call LocalFree(lPtr)
                        End If
                    End If
                    If UBound(baPrivate) >= 0 Then
                        If baPrivate(0) = 0 Then
                            Call CopyMemory(baPrivate(0), baPrivate(1), UBound(baPrivate))
                            ReDim Preserve baPrivate(0 To UBound(baPrivate) - 1) As Byte
                        End If
                    End If
                    If sCurve = "secp256r1" And UBound(baPrivate) = LNG_SECP256R1_KEYSZ - 1 And UBound(baPublic) >= LNG_SECP256R1_KEYSZ Then
                        sResult = "valid"
                        If Not pvCryptoEcdhSecp256r1SharedSecret(baBuffer, baPrivate, baPublic) Then
                            sResult = "invalid"
                        ElseIf Not pvArrayFastEqual(baBuffer, baShared) Then
                            sResult = "invalid"
                        End If
                        If JsonValue(oTest, "result") = "acceptable" And sResult = "valid" Then
                            lPassed = lPassed + 1
                        ElseIf JsonValue(oTest, "result") = sResult Then
                            lPassed = lPassed + 1
                        Else
                            lFailed = lFailed + 1
                            sComment = JsonValue(oTest, "comment")
                            DebugLog MODULE_NAME, FUNC_NAME, "[-] " & sCurve & ", " & JsonValue(oTest, "tcId") & IIf(LenB(sComment) <> 0, " (" & sComment & ")", vbNullString) & _
                                IIf(LenB(sFlags) <> 0, ", " & sFlags, vbNullString) & ", sResult=" & sResult & " vs " & JsonValue(oTest, "result")
                        End If
                    ElseIf sCurve = "secp384r1" And UBound(baPrivate) = LNG_SECP384R1_KEYSZ - 1 And UBound(baPublic) >= LNG_SECP384R1_KEYSZ Then
                        sResult = "valid"
                        If Not pvCryptoEcdhSecp384r1SharedSecret(baBuffer, baPrivate, baPublic) Then
                            sResult = "invalid"
                        ElseIf Not pvArrayFastEqual(baBuffer, baShared) Then
                            sResult = "invalid"
                        End If
                        If JsonValue(oTest, "result") = "acceptable" And sResult = "valid" Then
                            lPassed = lPassed + 1
                        ElseIf JsonValue(oTest, "result") = sResult Then
                            lPassed = lPassed + 1
                        Else
                            lFailed = lFailed + 1
                            sComment = JsonValue(oTest, "comment")
                            DebugLog MODULE_NAME, FUNC_NAME, "[-] " & sCurve & ", " & JsonValue(oTest, "tcId") & IIf(LenB(sComment) <> 0, " (" & sComment & ")", vbNullString) & _
                                IIf(LenB(sFlags) <> 0, ", " & sFlags, vbNullString) & ", sResult=" & sResult & " vs " & JsonValue(oTest, "result")
                        End If
                    Else
                        lSkipped = lSkipped + 1
                    End If
                Else
                    lSkipped = lSkipped + 1
                End If
            Next
        End If
    Next
    DebugLog MODULE_NAME, FUNC_NAME, "[+] Passed=" & lPassed & ", Failed=" & lFailed & ", Skipped=" & lSkipped
End Sub

Public Sub TestCryptoEcdsa(oJson As Object)
    Const FUNC_NAME     As String = "TestCryptoEcdsa"
    Dim oGroup          As Object
    Dim oTest           As Object
    Dim sComment        As String
    Dim sResult         As String
    Dim lPassed         As Long
    Dim lFailed         As Long
    Dim lSkipped        As Long
    '--- local
    Dim baPublic()      As Byte
    Dim baMsg()         As Byte
    Dim baSig()         As Byte
    Dim baBuffer()      As Byte
    Dim sFlags          As String
    Dim sCurve          As String
    Dim lCurveSize      As KeyCodeConstants
    Dim lHashSize       As Long
    Dim baTemp()        As Byte
    
    pvCryptoInit
    For Each oGroup In JsonValue(oJson, "testGroups")
        sCurve = JsonValue(oGroup, "key/curve")
        If sCurve = "secp256r1" Or sCurve = "secp384r1" Then
            baPublic = FromHex(JsonValue(oGroup, "key/uncompressed"))
            lCurveSize = JsonValue(oGroup, "key/keySize") / 8
            lHashSize = Replace(JsonValue(oGroup, "sha"), "SHA-", vbNullString) / 8
            For Each oTest In JsonValue(oGroup, "tests")
                baMsg = FromHex(JsonValue(oTest, "msg"))
                baTemp = FromHex(JsonValue(oTest, "sig"))
                If pvAsn1DecodeEcdsaSignature(baSig, baTemp, lCurveSize) Then
                    sFlags = Join(JsonValue(oTest, "flags/*"), ", ")
                    pvArrayHash lHashSize, baMsg, baBuffer
                    If UBound(baBuffer) + 1 < lCurveSize Then
                        baTemp = baBuffer
                        pvArrayAllocate baBuffer, lCurveSize, FUNC_NAME & ".baBuffer"
                        Call CopyMemory(baBuffer(lCurveSize - UBound(baTemp) - 1), baTemp(0), UBound(baTemp) + 1)
                    End If
                    If sCurve = "secp256r1" Then
                        sResult = "valid"
                        If Not pvCryptoEcdsaSecp256r1Verify(baPublic, baBuffer, baSig) Then
                            sResult = "invalid"
                        End If
                        If JsonValue(oTest, "result") = "acceptable" And sResult = "valid" Then
                            lPassed = lPassed + 1
                        ElseIf JsonValue(oTest, "result") = sResult Then
                            lPassed = lPassed + 1
                        Else
                            lFailed = lFailed + 1
                            sComment = JsonValue(oTest, "comment")
                            DebugLog MODULE_NAME, FUNC_NAME, "[-] " & sCurve & ", " & JsonValue(oTest, "tcId") & IIf(LenB(sComment) <> 0, " (" & sComment & ")", vbNullString) & _
                                IIf(LenB(sFlags) <> 0, ", " & sFlags, vbNullString) & ", sResult=" & sResult & " vs " & JsonValue(oTest, "result")
                        End If
                    Else ' If sCurve = "secp384r1" Then
                        sResult = "valid"
                        If Not pvCryptoEcdsaSecp384r1Verify(baPublic, baBuffer, baSig) Then
                            sResult = "invalid"
                        End If
                        If JsonValue(oTest, "result") = "acceptable" And sResult = "valid" Then
                            lPassed = lPassed + 1
                        ElseIf JsonValue(oTest, "result") = sResult Then
                            lPassed = lPassed + 1
                        Else
                            lFailed = lFailed + 1
                            sComment = JsonValue(oTest, "comment")
                            DebugLog MODULE_NAME, FUNC_NAME, "[-] " & sCurve & ", " & JsonValue(oTest, "tcId") & IIf(LenB(sComment) <> 0, " (" & sComment & ")", vbNullString) & _
                                IIf(LenB(sFlags) <> 0, ", " & sFlags, vbNullString) & ", sResult=" & sResult & " vs " & JsonValue(oTest, "result")
                        End If
                    End If
                Else
                    lSkipped = lSkipped + 1
                End If
            Next
        End If
    Next
    DebugLog MODULE_NAME, FUNC_NAME, "[+] Passed=" & lPassed & ", Failed=" & lFailed & ", Skipped=" & lSkipped
End Sub

#End If ' ImplTestCrypto

'= trampolines ===========================================================

Private Function pvCallCurve25519Multiply(ByVal Pfn As Long, pSecretPtr As Byte, pPubKeyPtr As Byte, pPrivKeyPtr As Byte) As Long
    ' void cf_curve25519_mul(uint8_t out[32], const uint8_t priv[32], const uint8_t pub[32])
End Function

Private Function pvCallCurve25519MulBase(ByVal Pfn As Long, pPubKeyPtr As Byte, pPrivKeyPtr As Byte) As Long
    ' void cf_curve25519_mul_base(uint8_t out[32], const uint8_t priv[32])
End Function

Private Function pvCallSecpMakeKey(ByVal Pfn As Long, pPubKeyPtr As Byte, pPrivKeyPtr As Byte) As Long
    ' int ecc_make_key(uint8_t p_publicKey[ECC_BYTES+1], uint8_t p_privateKey[ECC_BYTES]);
    ' int ecc_make_key384(uint8_t p_publicKey[ECC_BYTES_384+1], const uint8_t p_privateKey[ECC_BYTES_384])
End Function

Private Function pvCallSecpSharedSecret(ByVal Pfn As Long, pPubKeyPtr As Byte, pPrivKeyPtr As Byte, pSecretPtr As Byte) As Long
    ' int ecdh_shared_secret(const uint8_t p_publicKey[ECC_BYTES+1], const uint8_t p_privateKey[ECC_BYTES], uint8_t p_secret[ECC_BYTES]);
    ' int ecdh_shared_secret384(const uint8_t p_publicKey[ECC_BYTES_384+1], const uint8_t p_privateKey[ECC_BYTES_384], uint8_t p_secret[ECC_BYTES_384])
End Function

Private Function pvCallSecpUncompressKey(ByVal Pfn As Long, pPubKeyPtr As Byte, pUncompressedKeyPtr As Byte) As Long
    ' int ecdh_uncompress_key(const uint8_t p_publicKey[ECC_BYTES + 1], uint8_t p_uncompressedKey[2 * ECC_BYTES + 1])
    ' int ecdh_uncompress_key384(const uint8_t p_publicKey[ECC_BYTES_384 + 1], uint8_t p_uncompressedKey[2 * ECC_BYTES_384 + 1])
End Function

Private Function pvCallSecpSign(ByVal Pfn As Long, pPrivKeyPtr As Byte, pHashPtr As Byte, pRandomPtr As Byte, pSignaturePtr As Byte) As Long
    ' int ecdsa_sign(const uint8_t p_privateKey[ECC_BYTES], const uint8_t p_hash[ECC_BYTES], uint64_t k[NUM_ECC_DIGITS], uint8_t p_signature[ECC_BYTES*2])
    ' int ecdsa_sign384(const uint8_t p_privateKey[ECC_BYTES_384], const uint8_t p_hash[ECC_BYTES_384], uint64_t k[NUM_ECC_DIGITS_384], uint8_t p_signature[ECC_BYTES_384*2])
End Function

Private Function pvCallSecpVerify(ByVal Pfn As Long, pPubKeyPtr As Byte, pHashPtr As Byte, pSignaturePtr As Byte) As Long
    ' int ecdsa_verify(const uint8_t p_publicKey[ECC_BYTES+1], const uint8_t p_hash[ECC_BYTES], const uint8_t p_signature[ECC_BYTES*2])
    ' int ecdsa_verify384(const uint8_t p_publicKey[ECC_BYTES_384+1], const uint8_t p_hash[ECC_BYTES_384], const uint8_t p_signature[ECC_BYTES_384*2])
End Function

Private Function pvCallSha2Init(ByVal Pfn As Long, ByVal lCtxPtr As Long) As Long
    ' void cf_sha256_init(cf_sha256_context *ctx)
    ' void cf_sha384_init(cf_sha384_context *ctx)
    ' void cf_sha512_init(cf_sha512_context *ctx)
End Function

Private Function pvCallSha2Update(ByVal Pfn As Long, ByVal lCtxPtr As Long, ByVal lDataPtr As Long, ByVal lSize As Long) As Long
    ' void cf_sha256_update(cf_sha256_context *ctx, const void *data, size_t nbytes)
    ' void cf_sha384_update(cf_sha384_context *ctx, const void *data, size_t nbytes)
    ' void cf_sha512_update(cf_sha512_context *ctx, const void *data, size_t nbytes)
End Function

Private Function pvCallSha2Final(ByVal Pfn As Long, ByVal lCtxPtr As Long, pHashPtr As Byte) As Long
    ' void cf_sha256_digest_final(cf_sha256_context *ctx, uint8_t hash[LNG_SHA256_HASHSZ])
    ' void cf_sha384_digest_final(cf_sha384_context *ctx, uint8_t hash[LNG_SHA384_HASHSZ])
    ' void cf_sha512_digest_final(cf_sha512_context *ctx, uint8_t hash[LNG_SHA384_HASHSZ])
End Function

Private Function pvCallChacha20Poly1305Encrypt( _
            ByVal Pfn As Long, pKeyPtr As Byte, pNoncePtr As Byte, _
            ByVal lHeaderPtr As Long, ByVal lHeaderSize As Long, _
            pPlaintTextPtr As Byte, ByVal lPlaintTextSize As Long, _
            pCipherTextPtr As Byte, pTagPtr As Byte) As Long
    ' void cf_chacha20poly1305_encrypt(const uint8_t key[32], const uint8_t nonce[12], const uint8_t *header, size_t nheader,
    '                                  const uint8_t *plaintext, size_t nbytes, uint8_t *ciphertext, uint8_t tag[16])
End Function

Private Function pvCallChacha20Poly1305Decrypt( _
            ByVal Pfn As Long, pKeyPtr As Byte, pNoncePtr As Byte, _
            pHeaderPtr As Byte, ByVal lHeaderSize As Long, _
            pCipherTextPtr As Byte, ByVal lCipherTextSize As Long, _
            pTagPtr As Byte, pPlaintTextPtr As Byte) As Long
    ' int cf_chacha20poly1305_decrypt(const uint8_t key[32], const uint8_t nonce[12], const uint8_t *header, size_t nheader,
    '                                 const uint8_t *ciphertext, size_t nbytes, const uint8_t tag[16], uint8_t *plaintext)
End Function

Private Function pvCallAesGcmEncrypt( _
            ByVal Pfn As Long, pCipherTextPtr As Byte, pTagPtr As Byte, pPlaintTextPtr As Byte, ByVal lPlaintTextSize As Long, _
            ByVal lHeaderPtr As Long, ByVal lHeaderSize As Long, pNoncePtr As Byte, pKeyPtr As Byte, ByVal lKeySize As Long) As Long
    ' void cf_aesgcm_encrypt(uint8_t *c, uint8_t *mac, const uint8_t *m, const size_t mlen, const uint8_t *ad, const size_t adlen,
    '                        const uint8_t *npub, const uint8_t *k, size_t klen)
End Function

Private Function pvCallAesGcmDecrypt( _
            ByVal Pfn As Long, pPlaintTextPtr As Byte, pCipherTextPtr As Byte, ByVal lCipherTextSize As Long, pTagPtr As Byte, _
            pHeaderPtr As Byte, ByVal lHeaderSize As Long, pNoncePtr As Byte, pKeyPtr As Byte, ByVal lKeySize As Long) As Long
    ' void cf_aesgcm_decrypt(uint8_t *m, const uint8_t *c, const size_t clen, const uint8_t *mac, const uint8_t *ad, const size_t adlen,
    '                        const uint8_t *npub, const uint8_t *k, const size_t klen)
End Function

Private Function pvCallAesCbcEncrypt( _
            ByVal Pfn As Long, pCipherTextPtr As Byte, pPlaintTextPtr As Byte, ByVal lPlaintTextSize As Long, _
            pNoncePtr As Byte, pKeyPtr As Byte, ByVal lKeySize As Long) As Long
    ' static void cf_aescbc_encrypt(uint8_t *c, const uint8_t *m, const size_t mlen,
    '                               const uint8_t *npub, const uint8_t *k, const size_t klen)
End Function

Private Function pvCallAesCbcDecrypt( _
            ByVal Pfn As Long, pPlaintTextPtr As Byte, pCipherTextPtr As Byte, ByVal lCipherTextSize As Long, _
            pNoncePtr As Byte, pKeyPtr As Byte, ByVal lKeySize As Long) As Long
    ' static void cf_aescbc_decrypt(uint8_t *m, const uint8_t *c, const size_t clen,
    '                              const uint8_t *npub, const uint8_t *k, const size_t klen)
End Function

Private Function pvCallRsaModExp(ByVal Pfn As Long, ByVal lSize As Long, pBasePtr As Byte, pExpPtr As Byte, pModPtr As Byte, pRetPtr As Byte) As Long
    ' static void rsa_modexp(const uint32_t maxbytes, const uint8_t *base_in, const uint8_t *exp_in, const uint8_t *mod_in, uint8_t *ret_out)
End Function

Private Function pvCallRsaCrtModExp(ByVal Pfn As Long, ByVal lSize As Long, pBasePtr As Byte, pExpPtr As Byte, pModPtr As Byte, pPPtr As Byte, pQPtr As Byte, pIqmpPtr As Byte, pRetPtr As Byte) As Long
    ' static void rsa_crt_modexp(const uint32_t maxbytes, const uint8_t *base_in, const uint8_t *exp_in, const uint8_t *mod_in,
    '                            const uint8_t *p_in, const uint8_t *q_in, const uint8_t *iqmp_in, uint8_t *ret_out)
End Function

Private Sub pvAppendBuffer(ByVal a01 As Long, ByVal a02 As Long, ByVal a03 As Long, ByVal a04 As Long, ByVal a05 As Long, ByVal a06 As Long, ByVal a07 As Long, ByVal a08 As Long, ByVal a09 As Long, ByVal a10 As Long, ByVal a11 As Long, ByVal a12 As Long, ByVal a13 As Long, ByVal a14 As Long, ByVal a15 As Long, ByVal a16 As Long, ByVal a17 As Long, ByVal a18 As Long, ByVal a19 As Long, ByVal a20 As Long, ByVal a21 As Long, ByVal a22 As Long, ByVal a23 As Long, ByVal a24 As Long, ByVal a25 As Long, ByVal a26 As Long, ByVal a27 As Long, ByVal a28 As Long, ByVal a29 As Long, ByVal a30 As Long, ByVal a31 As Long, ByVal a32 As Long)
    #If a01 And a02 And a03 And a04 And a05 And a06 And a07 And a08 And a09 And a10 And a11 And a12 And a13 And a14 And a15 And a16 And a17 And a18 And a19 And a20 And a21 And a22 And a23 And a24 And a25 And a26 And a27 And a28 And a29 And a30 And a31 And a32 Then '--- touch args
    #End If
    Call CopyMemory(m_baBuffer(m_lBuffIdx), a01, 4 * 32)
    m_lBuffIdx = m_lBuffIdx + 4 * 32
End Sub

Private Sub pvGetGlobData(baBuffer() As Byte)
    ReDim m_baBuffer(0 To 2048 - 1) As Byte
    m_lBuffIdx = 0
    '--- begin thunk data
    pvAppendBuffer &H7551CEB0, &H755800C0, &H75519C00, &H0&, &HFFFFFFFF, &HFFFFFFFF, &HFFFFFFFF, &H0&, &H0&, &H0&, &H1&, &HFFFFFFFF, &H27D2604B, &H3BCE3C3E, &HCC53B0F6, &H651D06B0, &H769886BC, &HB3EBBD55, &HAA3A93E7, &H5AC635D8, &HD898C296, &HF4A13945, &H2DEB33A0, &H77037D81, &H63A440F2, &HF8BCE6E5, &HE12C4247, &H6B17D1F2, &H37BF51F5, &HCBB64068, &H6B315ECE, &H2BCE3357
    pvAppendBuffer &H7C0F9E16, &H8EE7EB4A, &HFE1A7F9B, &H4FE342E2, &HFC632551, &HF3B9CAC2, &HA7179E84, &HBCE6FAAD, &HFFFFFFFF, &HFFFFFFFF, &H0&, &HFFFFFFFF, &HFFFFFFFF, &H0&, &H0&, &HFFFFFFFF, &HFFFFFFFE, &HFFFFFFFF, &HFFFFFFFF, &HFFFFFFFF, &HFFFFFFFF, &HFFFFFFFF, &HFFFFFFFF, &HFFFFFFFF, &HD3EC2AEF, &H2A85C8ED, &H8A2ED19D, &HC656398D, &H5013875A, &H314088F, &HFE814112, &H181D9C6E
    pvAppendBuffer &HE3F82D19, &H988E056B, &HE23EE7E4, &HB3312FA7, &H72760AB7, &H3A545E38, &HBF55296C, &H5502F25D, &H82542A38, &H59F741E0, &H8BA79B98, &H6E1D3B62, &HF320AD74, &H8EB1C71E, &HBE8B0537, &HAA87CA22, &H90EA0E5F, &H7A431D7C, &H1D7E819D, &HA60B1CE, &HB5F0B8C0, &HE9DA3113, &H289A147C, &HF8F41DBD, &H9292DC29, &H5D9E98BF, &H96262C6F, &H3617DE4A, &HCCC52973, &HECEC196A, &H48B0A77A, &H581A0DB2
    pvAppendBuffer &HF4372DDF, &HC7634D81, &HFFFFFFFF, &HFFFFFFFF, &HFFFFFFFF, &HFFFFFFFF, &HFFFFFFFF, &HFFFFFFFF, &H428A2F98, &H71374491, &HB5C0FBCF, &HE9B5DBA5, &H3956C25B, &H59F111F1, &H923F82A4, &HAB1C5ED5, &HD807AA98, &H12835B01, &H243185BE, &H550C7DC3, &H72BE5D74, &H80DEB1FE, &H9BDC06A7, &HC19BF174, &HE49B69C1, &HEFBE4786, &HFC19DC6, &H240CA1CC, &H2DE92C6F, &H4A7484AA, &H5CB0A9DC, &H76F988DA
    pvAppendBuffer &H983E5152, &HA831C66D, &HB00327C8, &HBF597FC7, &HC6E00BF3, &HD5A79147, &H6CA6351, &H14292967, &H27B70A85, &H2E1B2138, &H4D2C6DFC, &H53380D13, &H650A7354, &H766A0ABB, &H81C2C92E, &H92722C85, &HA2BFE8A1, &HA81A664B, &HC24B8B70, &HC76C51A3, &HD192E819, &HD6990624, &HF40E3585, &H106AA070, &H19A4C116, &H1E376C08, &H2748774C, &H34B0BCB5, &H391C0CB3, &H4ED8AA4A, &H5B9CCA4F, &H682E6FF3
    pvAppendBuffer &H748F82EE, &H78A5636F, &H84C87814, &H8CC70208, &H90BEFFFA, &HA4506CEB, &HBEF9A3F7, &HC67178F2, &HD728AE22, &H428A2F98, &H23EF65CD, &H71374491, &HEC4D3B2F, &HB5C0FBCF, &H8189DBBC, &HE9B5DBA5, &HF348B538, &H3956C25B, &HB605D019, &H59F111F1, &HAF194F9B, &H923F82A4, &HDA6D8118, &HAB1C5ED5, &HA3030242, &HD807AA98, &H45706FBE, &H12835B01, &H4EE4B28C, &H243185BE, &HD5FFB4E2, &H550C7DC3
    pvAppendBuffer &HF27B896F, &H72BE5D74, &H3B1696B1, &H80DEB1FE, &H25C71235, &H9BDC06A7, &HCF692694, &HC19BF174, &H9EF14AD2, &HE49B69C1, &H384F25E3, &HEFBE4786, &H8B8CD5B5, &HFC19DC6, &H77AC9C65, &H240CA1CC, &H592B0275, &H2DE92C6F, &H6EA6E483, &H4A7484AA, &HBD41FBD4, &H5CB0A9DC, &H831153B5, &H76F988DA, &HEE66DFAB, &H983E5152, &H2DB43210, &HA831C66D, &H98FB213F, &HB00327C8, &HBEEF0EE4, &HBF597FC7
    pvAppendBuffer &H3DA88FC2, &HC6E00BF3, &H930AA725, &HD5A79147, &HE003826F, &H6CA6351, &HA0E6E70, &H14292967, &H46D22FFC, &H27B70A85, &H5C26C926, &H2E1B2138, &H5AC42AED, &H4D2C6DFC, &H9D95B3DF, &H53380D13, &H8BAF63DE, &H650A7354, &H3C77B2A8, &H766A0ABB, &H47EDAEE6, &H81C2C92E, &H1482353B, &H92722C85, &H4CF10364, &HA2BFE8A1, &HBC423001, &HA81A664B, &HD0F89791, &HC24B8B70, &H654BE30, &HC76C51A3
    pvAppendBuffer &HD6EF5218, &HD192E819, &H5565A910, &HD6990624, &H5771202A, &HF40E3585, &H32BBD1B8, &H106AA070, &HB8D2D0C8, &H19A4C116, &H5141AB53, &H1E376C08, &HDF8EEB99, &H2748774C, &HE19B48A8, &H34B0BCB5, &HC5C95A63, &H391C0CB3, &HE3418ACB, &H4ED8AA4A, &H7763E373, &H5B9CCA4F, &HD6B2B8A3, &H682E6FF3, &H5DEFB2FC, &H748F82EE, &H43172F60, &H78A5636F, &HA1F0AB72, &H84C87814, &H1A6439EC, &H8CC70208
    pvAppendBuffer &H23631E28, &H90BEFFFA, &HDE82BDE9, &HA4506CEB, &HB2C67915, &HBEF9A3F7, &HE372532B, &HC67178F2, &HEA26619C, &HCA273ECE, &H21C0C207, &HD186B8C7, &HCDE0EB1E, &HEADA7DD6, &HEE6ED178, &HF57D4F7F, &H72176FBA, &H6F067AA, &HA2C898A6, &HA637DC5, &HBEF90DAE, &H113F9804, &H131C471B, &H1B710B35, &H23047D84, &H28DB77F5, &H40C72493, &H32CAAB7B, &H15C9BEBC, &H3C9EBE0A, &H9C100D4C, &H431D67C4
    pvAppendBuffer &HCB3E42B6, &H4CC5D4BE, &HFC657E2A, &H597F299C, &H3AD6FAEC, &H5FCB6FAB, &H4A475817, &H6C44198C, &H61707865, &H3120646E, &H79622D36, &H6B206574, &H70786500, &H20646E61, &H622D3233, &H20657479, &H6B&, &H5&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&
    pvAppendBuffer &H0&, &HFC&, &H7B777C63, &HC56F6BF2, &H2B670130, &H76ABD7FE, &H7DC982CA, &HF04759FA, &HAFA2D4AD, &HC072A49C, &H2693FDB7, &HCCF73F36, &HF1E5A534, &H1531D871, &HC323C704, &H9A059618, &HE2801207, &H75B227EB, &H1A2C8309, &HA05A6E1B, &HB3D63B52, &H842FE329, &HED00D153, &H5BB1FC20, &H39BECB6A, &HCF584C4A, &HFBAAEFD0, &H85334D43, &H7F02F945, &HA89F3C50, &H8F40A351, &HF5389D92
    pvAppendBuffer &H21DAB6BC, &HD2F3FF10, &HEC130CCD, &H1744975F, &H3D7EA7C4, &H73195D64, &HDC4F8160, &H88902A22, &H14B8EE46, &HDB0B5EDE, &HA3A32E0, &H5C240649, &H62ACD3C2, &H79E49591, &H6D37C8E7, &HA94ED58D, &HEAF4566C, &H8AE7A65, &H2E2578BA, &HC6B4A61C, &H1F74DDE8, &H8A8BBD4B, &H66B53E70, &HEF60348, &HB9573561, &H9E1DC186, &H1198F8E1, &H948ED969, &HE9871E9B, &HDF2855CE, &HD89A18C, &H6842E6BF
    pvAppendBuffer &HF2D9941, &H16BB54B0, &H402018D, &H40201008, &H52361B80, &H30D56A09, &HBF38A536, &H819EA340, &H7CFBD7F3, &H9B8239E3, &H3487FF2F, &HC444438E, &H54CBE9DE, &HA632947B, &HEE3D23C2, &H420B954C, &H84EC3FA, &H2866A12E, &H76B224D9, &H6D49A25B, &H7225D18B, &H8664F6F8, &HD4169868, &H5DCC5CA4, &H6C92B665, &HFD504870, &H5EDAB9ED, &HA7574615, &H90849D8D, &H8C00ABD8, &HF70AD3BC, &HB80558E4
    pvAppendBuffer &HD00645B3, &HCA8F1E2C, &HC1020F3F, &H103BDAF, &H3A6B8A13, &H4F411191, &H97EADC67, &HF0CECFF2, &H9673E6B4, &HE72274AC, &HE28535AD, &H1CE837F9, &H476EDF75, &H1D711AF1, &H6F89C529, &HAA0E62B7, &HFC1BBE18, &HC64B3E56, &H9A2079D2, &H78FEC0DB, &H1FF45ACD, &H8833A8DD, &HB131C707, &H27591012, &H605FEC80, &H19A97F51, &H2D0D4AB5, &H939F7AE5, &HA0EF9CC9, &HAE4D3BE0, &HC8B0F52A, &H833CBBEB
    pvAppendBuffer &H17619953, &HBA7E042B, &HE126D677, &H55631469, &H7D0C21, &H0&, &H1&, &H1&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&
    '--- end thunk data
    ReDim baBuffer(0 To 1952 - 1) As Byte
    Call CopyMemory(baBuffer(0), m_baBuffer(0), UBound(baBuffer) + 1)
    Erase m_baBuffer
End Sub

Private Sub pvGetThunkData(baBuffer() As Byte)
    ReDim m_baBuffer(0 To 34816 - 1) As Byte
    m_lBuffIdx = 0
    '--- begin thunk data
    pvAppendBuffer &HFB1238, &H29DA&, &H2CD8&, &H3A3A&, &H3F79&, &H403E&, &H40C0&, &H436C&, &H3AE0&, &H3FD7&, &H407F&, &H420C&, &H4738&, &H3522&, &H3572&, &H3437&, &H35CE&, &H3659&, &H35A5&, &H378B&, &H3816&, &H365E&, &H2927&, &H28EA&, &H1FCC&, &H1F7D&, &H1F2A&, &H1ED7&, &H6ED4&, &H6C66&, &HA9C45C7, &H89000000
    pvAppendBuffer &H4D89AC55, &HB845C7B0, &H11&, &H12BC45C7, &H8B000000, &HFF788584, &H895FFFFF, &H5D89F075, &H45C75EE8, &H1C0&, &HC445C700, &H2&, &H3C845C7, &HC7000000, &H4CC45, &H45C70000, &H5D0&, &HD445C700, &H6&, &H7D845C7, &HC7000000, &H8DC45, &H45C70000, &H9E0&, &HE445C700, &HA&, &H89F45589, &H448BF84D, &H8B5BC085, &H4C25DE5, &HE800&, &H2D580000
    pvAppendBuffer &HFA40FE, &HFA400005, &HC3008B00, &HE8&, &H112D5800, &H500FA41, &HFA4000, &HEC8B55C3, &H5348EC83, &H56105D8B, &H565E046A, &H772EE853, &HC0850000, &H163850F, &H56570000, &H8D0C75FF, &HE850D845, &H80D5&, &H8D087D8B, &H5056D845, &HB8458D57, &H8096E850, &H8D560000, &H5050D845, &H80B8E8, &HFF535600, &H75FF0C75, &H807EE80C, &H53560000, &H80A3E853, &HE8560000, &HFFFFFF79
    pvAppendBuffer &H5010C083, &HE8575753, &H7B15&, &HFF67E856, &HC083FFFF, &H53535010, &H7B03E853, &HE8560000, &HFFFFFF55, &H5010C083, &HE8535753, &H8097&, &H57575356, &H8037E8, &H3AE85600, &H83FFFFFF, &H575010C0, &HD6E85357, &H5600007A, &HFFFF28E8, &H10C083FF, &H57575350, &H7AC4E8, &H57006A00, &H8498E8, &H56C20B00, &HAE82574, &H83FFFFFF, &H575010C0, &H756DE857, &H46A0000, &HE8F08B57
    pvAppendBuffer &H8204&, &H91FE6C1, &H46A1C77, &H5706EB5E, &H81F3E8, &H53575600, &H8000E8, &HD6E85600, &H83FFFFFE, &H8D5010C0, &H5350B845, &H8015E853, &HE8560000, &HFFFFFEC1, &H5010C083, &H50B8458D, &HE85353, &H56000080, &HFFFEACE8, &H10C083FF, &H458D5350, &HE85050B8, &H7FEB&, &HB8458D56, &HE8575750, &H7F88&, &HFE8BE856, &HC083FFFF, &H458D5010, &H505750D8, &H7FCAE8, &H57535600
    pvAppendBuffer &H81C8E8, &H75FF5600, &HBEE8530C, &H56000081, &H50D8458D, &HE80C75FF, &H81B1&, &H8B5B5E5F, &HCC25DE5, &HEC8B5500, &H5368EC83, &H56105D8B, &H565E066A, &H75A6E853, &HC0850000, &H177850F, &H56570000, &H8D0C75FF, &HE850C845, &H7F4D&, &H8D087D8B, &H5056C845, &H98458D57, &H7F0EE850, &H8D560000, &H5050C845, &H7F30E8, &HFF535600, &H75FF0C75, &H7EF6E80C, &H53560000, &H7F1BE853
    pvAppendBuffer &HE8560000, &HFFFFFDF1, &HB005&, &H57535000, &H798BE857, &HE8560000, &HFFFFFDDD, &HB005&, &H53535000, &H7977E853, &HE8560000, &HFFFFFDC9, &HB005&, &H57535000, &H7F09E853, &H53560000, &HA9E85757, &H5600007E, &HFFFDACE8, &HB005FF, &H57500000, &H46E85357, &H56000079, &HFFFD98E8, &HB005FF, &H53500000, &H32E85757, &H6A000079, &H6E85700, &HB000083, &H277456C2, &HFFFD78E8
    pvAppendBuffer &HB005FF, &H57500000, &H73D9E857, &H66A0000, &HE8F08B57, &H8070&, &H91FE6C1, &H66A2C77, &H5706EB5E, &H805FE8, &H53575600, &H7E6CE8, &H42E85600, &H5FFFFFD, &HB0&, &H98458D50, &HE8535350, &H7E7F&, &HFD2BE856, &HB005FFFF, &H50000000, &H5098458D, &H68E85353, &H5600007E, &HFFFD14E8, &HB005FF, &H53500000, &H5098458D, &H7E51E850, &H8D560000, &H57509845, &H7DEEE857
    pvAppendBuffer &HE8560000, &HFFFFFCF1, &HB005&, &H458D5000, &H505750C8, &H7E2EE8, &H57535600, &H802CE8, &H75FF5600, &H22E8530C, &H56000080, &H50C8458D, &HE80C75FF, &H8015&, &H8B5B5E5F, &HCC25DE5, &HEC8B5500, &H8758B56, &HE856046A, &H7410&, &H1474C085, &H468D046A, &H1E85020, &H85000074, &H330574C0, &H2EB40C0, &H5D5EC033, &H550004C2, &H8B56EC8B, &H66A0875, &H73E2E856, &HC0850000
    pvAppendBuffer &H66A1474, &H5030468D, &H73D3E8, &H74C08500, &H40C03305, &HC03302EB, &H4C25D5E, &HEC8B5500, &HA8EC81, &H8B530000, &H458D0C5D, &H6A5756B8, &HE8505304, &H7F95&, &H6A20438D, &H45895004, &H78858DF8, &H50FFFFFF, &H7F80E8, &H1475FF00, &HFF58858D, &H8D50FFFF, &H8D509845, &HFFFF7885, &H458D50FF, &H82E850B8, &H6A000008, &H1075FF04, &H7EB2E8, &H83F63300, &H894602E8, &HC0851445
    pvAppendBuffer &HFF50577E, &H72E81075, &HB000081, &H8B0475C2, &H3302EBCE, &H5E1C1C9, &HFF589D8D, &HD903FFFF, &H398458D, &H78B58DC1, &H53FFFFFF, &H4589D9F7, &HF10350FC, &H3B87D8D, &HE85756F9, &H4F3&, &HFF535756, &HBBE8FC75, &H8B000002, &H89481445, &H16A1445, &H7FC0855E, &HFF006AA9, &H1AE81075, &HB000081, &H330274C2, &H5E6C1F6, &HFF589D8D, &HDE03FFFF, &H53107589, &H398458D, &H78BD8DC6
    pvAppendBuffer &H2BFFFFFF, &HB8758DFE, &H5010752B, &HA0E85657, &H6A000004, &HFB5FE804, &HC083FFFF, &H458D5010, &H458D5098, &H458D50B8, &H98E850D8, &H6A00007C, &H458D5704, &HE85050D8, &H7C34&, &H75FF046A, &HD8458D0C, &H25E85050, &H6A00007C, &HFB27E804, &HC083FFFF, &H458D5010, &HE85050D8, &H7700&, &H75FF046A, &HD8458DF8, &H1E85050, &H6A00007C, &H458D5604, &HE85050D8, &H7BF4&, &H458D5657
    pvAppendBuffer &H10450398, &HFBE85053, &H8D000001, &H8D50D845, &HFFFF5885, &H458D50FF, &H52E85098, &H8B00000A, &H458D0875, &H50046A98, &H7E1FE856, &H46A0000, &HFF58858D, &H8D50FFFF, &HE8502046, &H7E0D&, &H8B5B5E5F, &H10C25DE5, &HEC8B5500, &HF8EC81, &H8B530000, &H458D0C5D, &H6A575698, &HE8505306, &H7DE9&, &H6A30438D, &H45895006, &H38858DF8, &H50FFFFFF, &H7DD4E8, &H1475FF00, &HFF08858D
    pvAppendBuffer &H8D50FFFF, &HFFFF6885, &H858D50FF, &HFFFFFF38, &H98458D50, &H74DE850, &H66A0000, &HE81075FF, &H7D03&, &HE883DB33, &H45894302, &H7EC08514, &H75FF505A, &H7FC3E810, &HC20B0000, &HC38B0475, &HC03302EB, &H8D30C06B, &HFFFF089D, &H688D8DFF, &H8DFFFFFF, &HFFFF38B5, &H987D8DFF, &HC803D803, &H89D8F753, &H351FC4D, &H56F803F0, &H4CCE857, &H57560000, &HFC75FF53, &H219E8, &H14458B00
    pvAppendBuffer &H14458948, &H855B016A, &H6AA67FC0, &H1075FF00, &H7F68E8, &H74C20B00, &H6BDB3302, &H8D8D30C3, &HFFFFFF68, &HFF089D8D, &HBD8DFFFF, &HFFFFFF38, &H398758D, &H53C803D8, &H89F82B51, &HF02B104D, &H77E85657, &H6A000004, &HF9ABE806, &HB005FFFF, &H50000000, &HFF68858D, &H8D50FFFF, &H8D509845, &HE850C845, &H7ADF&, &H8D57066A, &H5050C845, &H7A7BE8, &HFF066A00, &H458D0C75, &HE85050C8
    pvAppendBuffer &H7A6C&, &H6EE8066A, &H5FFFFF9, &HB0&, &HC8458D50, &H45E85050, &H6A000075, &HF875FF06, &H50C8458D, &H7A46E850, &H66A0000, &HC8458D56, &H39E85050, &H5700007A, &H75FF5356, &H154E810, &H458D0000, &H858D50C8, &HFFFFFF08, &H68858D50, &H50FFFFFF, &H8E3E8, &H8758B00, &HFF68858D, &H66AFFFF, &H62E85650, &H6A00007C, &H8858D06, &H50FFFFFF, &H5030468D, &H7C50E8, &H5B5E5F00
    pvAppendBuffer &HC25DE58B, &H8B550010, &H20EC83EC, &H6A575653, &HE8565E04, &HFFFFF8E1, &H83085D8B, &H535010C0, &H8D1075FF, &HE850E045, &H7A1B&, &HE0458D56, &HE6E85050, &H56000079, &H50E0458D, &HADE85353, &H56000079, &H50E0458D, &HFF1075FF, &H9DE81075, &H56000079, &HFFF8A0E8, &HC758BFF, &H8B10C083, &H5650147D, &HDCE85757, &H6A000079, &H458D5704, &HA6E850E0, &H6A000079, &HF87BE804, &HC083FFFF
    pvAppendBuffer &H8D535010, &H5050E045, &H79BAE8, &HE8046A00, &HFFFFF865, &H5010C083, &H8D1075FF, &H5050E045, &H79A2E8, &HE8046A00, &HFFFFF84D, &H5010C083, &H1075FF53, &HE81075FF, &H798B&, &H75FF046A, &HE8565610, &H7928&, &H2AE8046A, &H83FFFFF8, &H8D5010C0, &H5350E045, &HE81075FF, &H7967&, &H75FF046A, &HE8575710, &H7904&, &H6E8046A, &H83FFFFF8, &H565010C0, &H48E85757, &H6A000079
    pvAppendBuffer &HE0458D04, &H1075FF50, &H7B40E8, &H5B5E5F00, &HC25DE58B, &H8B550010, &H30EC83EC, &H6A575653, &HE8575F06, &HFFFFF7D1, &HBE085D8B, &HB0&, &H5350C603, &H8D1075FF, &HE850D045, &H7907&, &HD0458D57, &HD2E85050, &H57000078, &H50D0458D, &H99E85353, &H57000078, &H50D0458D, &HFF1075FF, &H89E81075, &H57000078, &HFFF78CE8, &H147D8BFF, &H758BC603, &H5756500C, &H78C9E857, &H66A0000
    pvAppendBuffer &HD0458D57, &H7893E850, &H66A0000, &HFFF768E8, &HB005FF, &H53500000, &H50D0458D, &H78A5E850, &H66A0000, &HFFF750E8, &HB005FF, &HFF500000, &H458D1075, &HE85050D0, &H788B&, &H36E8066A, &H5FFFFF7, &HB0&, &H75FF5350, &H1075FF10, &H7872E8, &HFF066A00, &H56561075, &H780FE8, &HE8066A00, &HFFFFF711, &HB005&, &H458D5000, &HFF5350D0, &H4CE81075, &H6A000078, &H1075FF06
    pvAppendBuffer &HE9E85757, &H6A000077, &HF6EBE806, &HB005FFFF, &H50000000, &HE8575756, &H782B&, &H458D066A, &H75FF50D0, &H7A23E810, &H5E5F0000, &H5DE58B5B, &H550010C2, &HEC83EC8B, &H57565360, &H535B046A, &HFFF6B4E8, &H107D8BFF, &H5010C083, &H8D0875FF, &H5057C045, &H77EEE8, &H458D5300, &HE85050C0, &H77B9&, &HC0458D53, &H875FF50, &HE80875FF, &H777C&, &HC0458D53, &HE8575750, &H7770&
    pvAppendBuffer &HF673E853, &H5D8BFFFF, &H10C0830C, &H5014758B, &H458D5653, &H6E850C0, &H6A000072, &HF657E804, &HC083FFFF, &H56535010, &H7799E856, &H46A0000, &HFFF644E8, &H10C083FF, &H875FF50, &H57E0458D, &H7781E850, &H46A0000, &H50E0458D, &H1DE85353, &H6A000077, &HF61FE804, &HC083FFFF, &HFF575010, &H458D0875, &HB6E850E0, &H6A000071, &HE8575604, &H7729&, &HFEE8046A, &H83FFFFF5, &H8D5010C0
    pvAppendBuffer &H5750E045, &H773DE857, &H46A0000, &HFFF5E8E8, &H10C083FF, &H75FF5750, &HA0458D08, &H7725E850, &H46A0000, &H50A0458D, &HC1E85656, &H6A000076, &HF5C3E804, &H106AFFFF, &H50C7035F, &HE8565653, &H7703&, &H565E046A, &H50C0458D, &H50A0458D, &H76C8E8, &H9EE85600, &H3FFFFF5, &H458D50C7, &H458D50E0, &HE85050A0, &H76DB&, &HF587E856, &HC703FFFF, &H875FF50, &H50A0458D, &H50E0458D
    pvAppendBuffer &H76C2E8, &H458D5600, &H458D50C0, &HE85050E0, &H765C&, &HF55FE856, &HC703FFFF, &H458D5350, &HE85350E0, &H769F&, &HA0458D56, &H875FF50, &H7898E8, &H5B5E5F00, &HC25DE58B, &H8B550010, &H90EC81EC, &H53000000, &H66A5756, &H26E8565E, &H8BFFFFF5, &HB0BB107D, &H3000000, &H75FF50C3, &HA0458D08, &H5CE85057, &H56000076, &H50A0458D, &H7627E850, &H8D560000, &HFF50A045, &H75FF0875
    pvAppendBuffer &H75EAE808, &H8D560000, &H5750A045, &H75DEE857, &HE8560000, &HFFFFF4E1, &H314758B, &HC5D8BC3, &H8D565350, &HE850A045, &H7075&, &HC6E8066A, &H5FFFFF4, &HB0&, &H56565350, &H7606E8, &HE8066A00, &HFFFFF4B1, &HB005&, &H75FF5000, &HD0458D08, &HECE85057, &H6A000075, &HD0458D06, &HE8535350, &H7588&, &H8AE8066A, &H5FFFFF4, &HB0&, &H75FF5750, &HD0458D08, &H701FE850
    pvAppendBuffer &H66A0000, &H92E85756, &H6A000075, &HF467E806, &HB005FFFF, &H50000000, &H50D0458D, &HA4E85757, &H6A000075, &HF44FE806, &HB005FFFF, &H50000000, &H875FF57, &HFF70858D, &HE850FFFF, &H7587&, &H858D066A, &HFFFFFF70, &HE8565650, &H7520&, &H22E8066A, &HBFFFFFF4, &HB0&, &H5350C703, &H60E85656, &H6A000075, &H8D565E06, &H8D50A045, &HFFFF7085, &H22E850FF, &H56000075, &HFFF3F8E8
    pvAppendBuffer &H50C703FF, &H50D0458D, &HFF70858D, &H5050FFFF, &H7532E8, &HDEE85600, &H3FFFFF3, &H75FF50C7, &H70858D08, &H50FFFFFF, &H50D0458D, &H7516E8, &H458D5600, &H458D50A0, &HE85050D0, &H74B0&, &HF3B3E856, &HC703FFFF, &H458D5350, &HE85350D0, &H74F3&, &H70858D56, &H50FFFFFF, &HE80875FF, &H76E9&, &H8B5B5E5F, &H10C25DE5, &HEC8B5500, &H6A20EC83, &H875FF04, &HE81075FF, &H76CD&
    pvAppendBuffer &H75FF046A, &H1475FF0C, &H76C0E8, &H8D046A00, &HE850E045, &H6A4C&, &HE46583, &H187D83, &H1E045C7, &H74000000, &HFF046A0B, &HE8501875, &H7699&, &H50E0458D, &HFF0C75FF, &HAEE80875, &H8D000002, &HFF50E045, &H75FF0C75, &HF34BE808, &H458DFFFF, &H75FF50E0, &H1075FF14, &H290E8, &H5DE58B00, &H550014C2, &HEC83EC8B, &HFF066A30, &H75FF0875, &H7653E810, &H66A0000, &HFF0C75FF
    pvAppendBuffer &H46E81475, &H6A000076, &HD0458D06, &H69D2E850, &H65830000, &H7D8300D4, &H45C70018, &H1D0&, &H6A0B7400, &H1875FF06, &H761FE850, &H458D0000, &H75FF50D0, &H875FF0C, &H27FE8, &HD0458D00, &HC75FF50, &HE80875FF, &HFFFFF459, &H50D0458D, &HFF1475FF, &H61E81075, &H8B000002, &H14C25DE5, &H448B5300, &H4C8B0C24, &HE1F71024, &H448BD88B, &H64F70824, &HD8031424, &H824448B, &HD303E1F7
    pvAppendBuffer &H10C25B, &H7340F980, &H20F98015, &HA50F0673, &HC3E0D3C2, &HC033D08B, &HD31FE180, &HC033C3E2, &H80C3D233, &H157340F9, &H7320F980, &HD0AD0F06, &H8BC3EAD3, &H80D233C2, &HE8D31FE1, &H33C033C3, &H8B55C3D2, &H10558BEC, &H758B5653, &H7D8B570C, &H6AF22B08, &H5BFA2B10, &H3160C8B, &H16448B0A, &H4421304, &H8D170C89, &H44890852, &HEB83FC17, &H5FE57501, &HC25D5B5E, &H8B55000C, &H1C558BEC
    pvAppendBuffer &H5620458B, &H5708758B, &H30C7D8B, &H104513D7, &H46891689, &H10453B04, &H4720D77, &H773D73B, &H3340C033, &H3304EBC9, &H3C88BC0, &H135F2445, &H4503284D, &H8468914, &H4D13C68B, &HC4E8918, &H24C25D5E, &HEC8B5500, &H8B0C558B, &H28B084D, &H428B0131, &H4413104, &H3108428B, &H428B0841, &HC41310C, &H8C25D, &H83EC8B55, &H4D8B0CEC, &H8B565308, &H18B1075, &HC104C183, &H335702EE
    pvAppendBuffer &H107589FF, &H8DFC4D89, &H48504, &H45890000, &H74F685F8, &HC4D292C, &H7589D98B, &HC758B08, &H8D087D8B, &HE8501E04, &H5BA5&, &H5B8D0389, &H1EF8304, &H758BED75, &H8BFE8B10, &H458BFC4D, &HC7DB33F8, &H10845, &HF83B0000, &H96830F, &HC78B0000, &H48DC62B, &H10458981, &HFCB9548B, &H3B0C5589, &HFF0575DE, &HDB330845, &H3475DB85, &HFFF104E8, &H58805FF, &H8B500000, &HC0C10C45
    pvAppendBuffer &HCEE85008, &H89000066, &HEAE80C45, &H8BFFFFF0, &H558B084D, &H84B60F0C, &H68808, &H18E0C100, &H20EBD033, &H7606FE83, &H4FB831E, &HC6E81975, &H5FFFFF0, &H588&, &HC458B50, &H6693E850, &HD08B0000, &H8B10458B, &HFC458B08, &HC89CA33, &H458B47B8, &HFC4D8B10, &H4304C083, &H3B104589, &H820FF87D, &HFFFFFF74, &H8B5B5E5F, &HCC25DE5, &HEC8B5500, &H8D20EC83, &H46AE045, &H501075FF
    pvAppendBuffer &H7198E8, &H8D046A00, &HFF50E045, &H75FF0875, &H715AE808, &H46A0000, &H8D1075FF, &H5050E045, &H714BE8, &H8D046A00, &HFF50E045, &H75FF0C75, &H713AE80C, &HE58B0000, &HCC25D, &H83EC8B55, &H458D30EC, &HFF066AD0, &HE8501075, &H714D&, &H458D066A, &H75FF50D0, &H875FF08, &H710FE8, &HFF066A00, &H458D1075, &HE85050D0, &H7100&, &H458D066A, &H75FF50D0, &HC75FF0C, &H70EFE8
    pvAppendBuffer &H5DE58B00, &H55000CC2, &HEC83EC8B, &H8B565318, &H8B570C75, &H78B087D, &H27F063B, &H588D068B, &H5D895301, &H53AAE8EC, &HD08B0000, &HC033C933, &H21E85589, &H2141F845, &H4589F445, &H7CD93BFC, &H8DC78B67, &HC62B045E, &H5589D62B, &H3BD08BF0, &H8B057F0F, &H2EB1A3C, &HE3BFF33, &H38B077F, &HEB0C4589, &HC658304, &H1C03300, &H7D8B0C7D, &H1C013F8, &H7D8B0C7D, &HF44513F0, &HF46583
    pvAppendBuffer &H8BF84589, &HC0850C45, &H8B1F0489, &H458B087D, &H3B0974FC, &H8B057EC8, &HFC4589C1, &H4C38341, &H7EEC4D3B, &HE8558BAA, &H2895E5F, &H8B5BC28B, &H8C25DE5, &HEC8B5500, &H5310EC83, &H7D8B5756, &H8B378B0C, &H2E3C1DE, &H89F87589, &H26E8F05D, &H53FFFFEF, &HD08B10FF, &H5589C933, &H7EF6850C, &H2B078B0F, &H87048BC1, &H418A0489, &HF17CCE3B, &H8B085D8B, &H7FDE3B1B, &H15E8D03, &HE7C1FB8B
    pvAppendBuffer &HFC7D8902, &HFFEEF0E8, &H10FF57FF, &H5589D08B, &H7EDB85F4, &H33CB8B08, &HF3FA8BC0, &H84D8BAB, &H3947FF33, &H8B1C7C39, &HFCC283C3, &H8B02E0C1, &H8BD003F7, &H8946B104, &HFC528D02, &HF37E313B, &H8BF8758B, &H8B0C45, &H8458950, &H4F7E8, &H8558B00, &H85F84589, &H8B1A74C0, &H3BE2D3C8, &H6A127EF7, &HC82B5920, &H8B0C458B, &HE8D30440, &H458BD00B, &HE85250F8, &H5925&, &H1475FF50
    pvAppendBuffer &HC75FF56, &H53F4758B, &H3B7FE856, &H458B0000, &H74C08510, &H7C383923, &HFC4D8B1F, &HFCC1834B, &HDB85CE03, &H118B0478, &HD23302EB, &H83B81489, &H4B4704E9, &HEA7E383B, &H8BF075FF, &HE8530C5D, &H6349&, &HFFEE30E8, &H50FF53FF, &HFC75FF08, &H6337E856, &H1EE80000, &H56FFFFEE, &H5F0850FF, &HE58B5B5E, &H10C25D, &H56EC8B55, &H570C758B, &HDDE836FF, &H6A000051, &H57F88B00, &H875FF56
    pvAppendBuffer &HFFFEB0E8, &H13F83FF, &H78B1076, &H873C83, &H89480875, &H1F88307, &HC78BF077, &HC25D5E5F, &H8B550008, &HFF006AEC, &H75FF0C75, &H4E808, &HC25D0000, &H8B550008, &H20EC83EC, &H85D8B53, &HC758B56, &H8B1B8B57, &HE45D89FB, &H4589068B, &H7FD83BE0, &H57F88B02, &H5153E8, &HC1CF8B00, &HC10302E1, &H8902E0C1, &H8AE8EC45, &HFFFFFFED, &H10FFEC75, &HF06583, &H4D89C88B, &H7EFF85F8
    pvAppendBuffer &H8BC78B6E, &H2E0C1D7, &H3081C8D, &HFC5D89C6, &H8BF44589, &HD88B0845, &H5D89DE2B, &HF45D8BE8, &HB7F103B, &H8BE8458B, &H45891804, &H8304EBF4, &H8B00F465, &H758BF045, &H813489F4, &H3B0C758B, &H8B077F16, &HF44D890B, &H658304EB, &H4D8B00F4, &H458340FC, &HEB8304FC, &HF4758B04, &HF045894A, &H458BC73B, &H8B318908, &HB47CF84D, &H8BE45D8B, &H4E0C1C7, &H8950C103, &H48D0845, &H8B5057F9
    pvAppendBuffer &H2E0C1C7, &H5150C103, &H3C9CE8, &HE0458B00, &H8BD80340, &H5D891045, &H74C0850C, &H3B008B0C, &H8D067FD8, &H5D890158, &HA5E8530C, &H8B000050, &H41C933F0, &HC18BD233, &H2A7C0E39, &H8D085D8B, &HC3833F0C, &H7FC13BFC, &HEB3B8B04, &H89FF3302, &HFF85863C, &HD08B0274, &H4EB8340, &HE57E063B, &H330C5D8B, &H458B41C9, &H85168910, &H836274C0, &H8300F065, &H3B00F465, &H8B567CD9, &H45E8DF8
    pvAppendBuffer &H7D89FE2B, &H7F0E3BFC, &H893B8B0A, &H7D8B087D, &H8304EBFC, &H3B000865, &H8B057F08, &H2EB1F3C, &HC033FF33, &H13087D03, &HF07D03C0, &H45133B89, &HF46583F4, &HF0458900, &H674FF85, &H27ECA3B, &H458BD18B, &H7D8B4110, &H4C383FC, &H7E0C4D3B, &HEC75FFB4, &H57F87D8B, &H2EE81689, &HE8000061, &HFFFFEC15, &H850FF57, &H5EC68B5F, &H5DE58B5B, &H55000CC2, &H4D8BEC8B, &HC985560C, &H758B3278
    pvAppendBuffer &HC1068B08, &HC83B02E0, &HC18B267D, &H3E28399, &HF8C1C203, &H3E18102, &H79800000, &HC9834905, &H448B41FC, &HE1C10486, &HFE8D303, &H2EBC0B6, &H5D5EC033, &H550008C2, &H5653EC8B, &H570C758B, &H8B087D8B, &H830F8B16, &H97501F9, &HF704478B, &H23C01BD8, &H1FA83C8, &H468B0975, &H1BD8F704, &H8BD023C0, &H7FCA3BC1, &H85C28B02, &H8D3174C0, &HFE2B861C, &H67EC13B, &H86583, &H348B06EB
    pvAppendBuffer &H875891F, &H47EC23B, &H7EBF633, &H7539338B, &H391B7208, &H11770875, &H8304EB83, &HD47501E8, &H5E5FC033, &H8C25D5B, &H40C03300, &HC883F4EB, &H55EFEBFF, &H8B53EC8B, &H57560C5D, &H9903438D, &H8D03E283, &HFFC1023C, &H7D895702, &H4F02E80C, &HF08B0000, &H7C01FF83, &HC4D8B0A, &H33047E8D, &H85ABF3C0, &H8B3A74DB, &H3E7C1FB, &H4B084D8B, &H8A08EF83, &H4D894101, &H85D38B08, &H830379D2
    pvAppendBuffer &HFAC103C2, &H81CF8B02, &H1FE1&, &H49057980, &H41E0C983, &HD3C0B60F, &H964409E0, &H75DB8504, &H13E83CB, &H68B1076, &H863C83, &H89480875, &H1F88306, &H8B5FF077, &H5D5B5EC6, &H550008C2, &H4D8BEC8B, &H78C9850C, &H758B563D, &HC1068B08, &HC83B05E0, &HC18B2F7D, &H1FE28399, &HF8C1C203, &H1FE18105, &H79800000, &HC9834905, &HD23341E0, &H83E2D342, &H7400107D, &H86540906, &HF706EB04
    pvAppendBuffer &H865421D2, &HC25D5E04, &H8B55000C, &H18EC83EC, &H85D8B53, &H7D8B5756, &H3B338B0C, &H8B027F37, &H2DE85637, &H8300004E, &H8B00F065, &H89C033D0, &H8B40E855, &H7CF03BC8, &HF8558971, &H2904478D, &HD233F87D, &H29FC5D89, &H8942FC7D, &HB3BF445, &H5D8B0B7F, &H31C8BFC, &HEBEC5D89, &HEC658304, &H7F0F3B00, &HEB188B04, &H8BDB3302, &HC033F87D, &H5D03D3F7, &H3C013EC, &HD083DA, &H458BD08B
    pvAppendBuffer &H71C89F4, &H850C7D8B, &H3B0874DB, &H37EF04D, &H8BF04D89, &H8341085D, &H458904C0, &H7ECE3BF4, &HC5589AD, &H8BE8558B, &H4D8B0C45, &H5F0A89F0, &HC0855B5E, &HE8520A75, &H33F1&, &H2EBC033, &HE58BC28B, &H8C25D, &H56EC8B55, &H87D8B57, &H106AF633, &H59206A5A, &HC78BCA2B, &HC085E8D3, &HCA8B0675, &HF203E7D3, &HE975FAD1, &H5EC68B5F, &H4C25D, &H8BEC8B55, &H83990845, &HC2031FE2
    pvAppendBuffer &H5605F8C1, &H49E85040, &H6A00004D, &H875FF01, &HE856F08B, &HFFFFFEA7, &H5D5EC68B, &H550004C2, &H5151EC8B, &H53084D8B, &HDB335756, &HD90481, &H8B000100, &H5483D914, &H8B0004D9, &H3304D944, &HC2AC0FC9, &H10F8C110, &H89F85589, &HFB83FC45, &H4103750F, &HD23304EB, &HFB83C033, &H17B8D0F, &HF61B006A, &HAF0FDEF7, &H6AD12BF7, &HD88325, &H6AE85250, &H3FFFFF6, &H4D8BF845, &HFC551308
    pvAppendBuffer &H8301E883, &H40100DA, &HFC458BF1, &H4F15411, &HFF8558B, &HC110D0A4, &H142910E2, &HD94419D9, &H83DF8B04, &H847210FB, &H8B5B5E5F, &H4C25DE5, &HEC8B5500, &H5610EC83, &H570C758B, &H530FE856, &H45890000, &H4468DF0, &H5303E850, &H45890000, &H8468DF4, &H52F7E850, &H45890000, &HC468DF8, &H52EBE850, &H4D8B0000, &HFC458908, &H798D318B, &HC1C68B04, &HF80304E0, &H57F0458D, &HF6C3E850
    pvAppendBuffer &H21EBFFFF, &H3CC7E8, &HF0458D00, &H3D54E850, &H8D570000, &HE850F045, &HFFFFF6A9, &H50F0458D, &H3C75E8, &H10EF8300, &H50F0458D, &H7501EE83, &H3C9AE8D3, &H458D0000, &H27E850F0, &H5700003D, &H50F0458D, &HFFF67CE8, &H10758BFF, &HF075FF56, &H6DD0E8, &H4468D00, &HF475FF50, &H6DC4E8, &H8468D00, &HF875FF50, &H6DB8E8, &HC468D00, &HFC75FF50, &H6DACE8, &H8B5E5F00, &HCC25DE5
    pvAppendBuffer &HEC8B5500, &H5310EC83, &HC758B56, &H3EE85657, &H89000052, &H468DF045, &H32E85004, &H89000052, &H468DF445, &H26E85008, &H89000052, &H468DF845, &H1AE8500C, &H8B000052, &H4589085D, &HF0458DFC, &H5604738D, &HF5FBE850, &HFF33FFFF, &H4710C683, &H2D763B39, &H50F0458D, &H5D1BE8, &HF0458D00, &H5C11E850, &H458D0000, &H70E850F0, &H5600003D, &H50F0458D, &HFFF5CCE8, &H10C683FF, &H723B3B47
    pvAppendBuffer &HF0458DD3, &H5CEEE850, &H458D0000, &HE4E850F0, &H5600005B, &H50F0458D, &HFFF5A8E8, &H10758BFF, &HF075FF56, &H6CFCE8, &H4468D00, &HF475FF50, &H6CF0E8, &H8468D00, &HF875FF50, &H6CE4E8, &HC468D00, &HFC75FF50, &H6CD8E8, &H5B5E5F00, &HC25DE58B, &H8B55000C, &H575653EC, &H8B1C75FF, &H75FF107D, &H57E85718, &H85000004, &HE81F74C0, &HFFFFE718, &HFA5BA0BE, &H4000BB00, &HF32B00FA
    pvAppendBuffer &H5E8F003, &HB9FFFFE7, &HFA5AAC, &H75FF2CEB, &H147D8B1C, &H571875FF, &H3CE8&, &HE6EAE800, &H1BEFFFF, &HBB00FA59, &HFA4000, &HF003F32B, &HFFE6D7E8, &H5831B9FF, &HCB2B00FA, &H4D8BC103, &H8418908, &H890C458B, &H1C70471, &H10&, &H5E5F3889, &H18C25D5B, &HEC8B5500, &H8758B56, &HF468&, &H56006A00, &H3C1DE8, &HCC48300, &H10107D83, &H7D832074, &H10741810, &H20107D83
    pvAppendBuffer &H6C72575, &HE&, &H12EB206A, &HC06C7, &H186A0000, &H6C708EB, &HA&, &H75FF106A, &HC1E8560C, &H5EFFFFF4, &HCC25D, &H51DC8B53, &HF0E48351, &H5504C483, &H89046B8B, &H8B04246C, &H2CEC83EC, &H8B084B8B, &H6A560C43, &H918B10, &HF000002, &H18B3810, &H2280F5E, &HF66D603, &H290FF8EF, &HE883F07D, &H483C740A, &H7401E883, &HE883481E, &H95850F01, &HF000000, &HD6030A28
    pvAppendBuffer &HDE380F66, &H2280FF9, &HF66D603, &HFF8DE38, &HD6030A28, &HDE380F66, &H2280FF9, &HF66D603, &HFF8DE38, &HFF07D29, &HD6033A28, &H332280F, &H75290FD6, &H75280FE0, &H380F66F0, &H280FF7DE, &HFD6032A, &HFF07529, &H66F07D28, &H7DDE380F, &H22280FE0, &HF66D603, &H66FDDE38, &HFCDE380F, &H31A280F, &H380F66D6, &H280FFBDE, &H66D60312, &HFADE380F, &H30A280F, &H380F66D6, &HF66F9DE
    pvAppendBuffer &H663ADE38, &H3CDE380F, &H380F6632, &H10327CDF, &H5E10438B, &H8B38110F, &HE38B5DE5, &HCC25B, &H51DC8B53, &HF0E48351, &H5504C483, &H89046B8B, &H8B04246C, &H2CEC83EC, &H8B084B8B, &H6A560C43, &HFC918B10, &HF000001, &H18B3810, &H2280F5E, &HF66D603, &H290FF8EF, &HE883F07D, &H483C740A, &H7401E883, &HE883481E, &H95850F01, &HF000000, &HD6030A28, &HDC380F66, &H2280FF9, &HF66D603
    pvAppendBuffer &HFF8DC38, &HD6030A28, &HDC380F66, &H2280FF9, &HF66D603, &HFF8DC38, &HFF07D29, &HD6033A28, &H332280F, &H75290FD6, &H75280FE0, &H380F66F0, &H280FF7DC, &HFD6032A, &HFF07529, &H66F07D28, &H7DDC380F, &H22280FE0, &HF66D603, &H66FDDC38, &HFCDC380F, &H31A280F, &H380F66D6, &H280FFBDC, &H66D60312, &HFADC380F, &H30A280F, &H380F66D6, &HF66F9DC, &H663ADC38, &H3CDC380F, &H380F6632
    pvAppendBuffer &H10327CDD, &H5E10438B, &H8B38110F, &HE38B5DE5, &HCC25B, &H81EC8B55, &H10CEC, &HC458B00, &H5756C933, &H1F445C7, &H8B080402, &H6788DF1, &H10F845C7, &H8D804020, &H4BD14, &HC7660000, &H361BFC45, &H89E47D89, &HD285E855, &HE7840F, &H7D8B0000, &HF4558D0C, &H8DF05589, &HFFFEF495, &H2E0C1FF, &H458BD02B, &HEC558908, &HFEF4958D, &HC22BFFFF, &H3B084589, &H8D1B73F7, &H8D8DB004
    pvAppendBuffer &HFFFFFEF4, &HE850C103, &H4E6D&, &H33EC558B, &H86E9C9, &H848B0000, &HFFFEF0B5, &H89D233FF, &HC68B0C45, &HFF83F7F7, &H8B0A7508, &H3C0724C6, &H7401B004, &H85C18A02, &H663275D2, &HC4D6E0F, &H570FC033, &H6E0F66D2, &HF0458BC0, &HC8620F66, &HD1620F66, &HDF3A0F66, &HB60F00C2, &H3A0F6600, &H3301C216, &HF045FFD0, &HEB0C5589, &H74C08427, &H6E0F6623, &HC0330C4D, &H66D2570F, &H66C06E0F
    pvAppendBuffer &H66C8620F, &H66D1620F, &HC2DF3A0F, &H3A0F6600, &HC4516, &H8BEC558B, &HC453302, &HF4B58489, &H83FFFFFE, &H458B04C2, &H55894608, &HE8753BEC, &HFF41820F, &H7D8BFFFF, &H10558BE4, &HFEF8858D, &HF08BFFFF, &H778DD62B, &H8758901, &H8310758B, &H6601086D, &H8586E0F, &H406E0F66, &H6E0F6604, &H6E0F6608, &HF66FC50, &HF66D062, &HF66CB62, &H290FD162, &H408D0214, &H68D47510, &HF0&
    pvAppendBuffer &HF4858D51, &H50FFFFFE, &H387DE8, &H83CF8B00, &HE1C10CC4, &H144D0304, &H280FD233, &H74D28506, &H2BC78B0B, &H660574C2, &HC0DB380F, &H4201290F, &H8310C683, &HD73B10E9, &H5E5FE076, &HC25DE58B, &H8B550010, &H10EC83EC, &H33575653, &HF07D8DC0, &H53C93340, &HF38BA20F, &H8907895B, &H4F890477, &HC578908, &HF845F7, &H74020000, &HF845F75F, &H80000, &H7D8B5674, &H8BC78B10, &HCE8B0875
    pvAppendBuffer &H83D1F799, &HEFC103E2, &HC1C20302, &HC08302F8, &H8D068906, &HD0F70446, &H2E8C140, &H4003E083, &H2E9C141, &H8303E183, &H148D40C1, &HFC968986, &H8D000001, &H52518E0C, &HC75FF57, &H2008E89, &HCDE80000, &H33FFFFFD, &H2EB40C0, &H5E5FC033, &H5DE58B5B, &H55000CC2, &HEC81EC8B, &H228&, &H8D1C75FF, &HFFFDD885, &H1875FFFF, &H458D5050, &H458D501C, &HDBE850F4, &HFFFFFFFA, &H458D1475
    pvAppendBuffer &H1C75FFF4, &HDC458D50, &H42FE850, &H458B0000, &H4E8C110, &H875FF50, &HFFDC458D, &HE8500C75, &H339&, &HC25DE58B, &H8B550018, &H28EC81EC, &HFF000002, &H858D1C75, &HFFFFFDD8, &H501875FF, &H1C458D50, &HF4458D50, &HFA88E850, &H75FFFFFF, &HF4458D14, &H501C75FF, &H50DC458D, &H3DCE8, &H10458B00, &H5004E8C1, &H8D0875FF, &H75FFDC45, &H57E8500C, &H8B000003, &H18C25DE5, &HEC8B5500
    pvAppendBuffer &H210EC81, &H75FF0000, &HF0858D28, &HFFFFFFFD, &H50502475, &H5028458D, &H50F4458D, &HFFFA35E8, &H875FFFF, &H6AF4458D, &H1475FF10, &H75FF0C6A, &H1C75FF20, &HFF1875FF, &H75FF1075, &H2875FF0C, &HD40E850, &HE58B0000, &H24C25D, &H81EC8B55, &H210EC, &H2875FF00, &HFDF0858D, &H75FFFFFF, &H8D505024, &H8D502845, &HE850F445, &HFFFFF9E6, &H75FF106A, &HF4458D0C, &H6A0875FF, &H2075FF0C
    pvAppendBuffer &HFF1C75FF, &H75FF1875, &H1075FF14, &H502875FF, &HE9FE8, &H5DE58B00, &H550024C2, &H5751EC8B, &H33187D8B, &HFC5589D2, &H6374FF85, &HC5D8B53, &H8B0B8B56, &HF12B1075, &H3B184D89, &H8B0273FE, &H75D285F7, &H45B60F1A, &H8B505614, &HC1030845, &H3634E850, &H4D8B0000, &HCC48318, &H85FC558B, &H3B0B75C9, &H6751075, &H8942D233, &H48DFC55, &H10453B0E, &H75FF1175, &H2075FF08, &H831C55FF
    pvAppendBuffer &H558B0023, &H102EBFC, &H75FE2B33, &H5F5B5EA4, &HC25DE58B, &H8B55001C, &H758B56EC, &H83C68B20, &H840F00E8, &H86&, &HFF2875FF, &H16A2475, &H7401E883, &H1E88361, &H5014458D, &HFF1075FF, &H75FF0C75, &HE8487408, &H67&, &H8B2875FF, &H75FF184D, &H1C4D3824, &H468D2074, &HFF5150FE, &H75FF1075, &H875FF0C, &HFFFF2EE8, &H2875FFFF, &HFF1C458D, &H16A2475, &H468D25EB, &HFF5150FF
    pvAppendBuffer &H75FF1075, &H875FF0C, &HFFFF0EE8, &HE81FEBFF, &H1F&, &H458AD7EB, &H1445301C, &H5014458D, &HFF1075FF, &H75FF0C75, &H5E808, &H5D5E0000, &H550024C2, &H75FFEC8B, &H1C75FF20, &HFF1C75FF, &H75FF1875, &H1075FF14, &HFF0C75FF, &H4E80875, &H5D000000, &H55001CC2, &H458BEC8B, &H5D8B530C, &H38835614, &H18758B00, &H107D8B57, &HF6856274, &HCF8B5E74, &H4D89082B, &H72CE3B18, &H89CE8B05
    pvAppendBuffer &H8B1875, &H51084503, &HD6E85053, &H8B000034, &HC4830C45, &H184D8B0C, &HF12BD903, &H38390801, &H75FF2E75, &H2475FF08, &H575F685, &HEB2055FF, &H1C55FF03, &H830C458B, &H14EB0020, &H2475FF53, &H575F73B, &HEB2055FF, &H1C55FF03, &HF72BDF03, &HE873F73B, &H2974F685, &H8B0C458B, &H3BF82B00, &H8B0272FE, &H84503FE, &HE8505357, &H3475&, &H30C458B, &HCC483DF, &HF72B3801, &H75107D8B
    pvAppendBuffer &H5B5E5FDA, &H20C25D, &H56EC8B55, &H851C758B, &H534574F6, &H570C5D8B, &H75003B83, &H875FF10, &HFF2475FF, &H458B2055, &HEB038910, &H10458B03, &HC72B3B8B, &H272FE3B, &H4503FE8B, &HFF505708, &H75FF1475, &H6532E818, &H3B290000, &H1187D01, &HF72B147D, &H5B5FC275, &H20C25D5E, &HEC8B5500, &H5310EC83, &H56145D8B, &H8B08758B, &H89008B06, &HDB850845, &H8B575074, &H7D290C7D, &H8D068B10
    pvAppendBuffer &H5751F04D, &HFF0476FF, &H75FF0850, &H8468D08, &HF0458D50, &HE1E85050, &HFF000064, &H468D0875, &HE8505708, &H33BD&, &H8D0875FF, &H8B50F045, &HC7031045, &H33ABE850, &H7D030000, &H18C48308, &H7501EB83, &H5B5E5FB8, &HC25DE58B, &H8B550010, &H10EC83EC, &H8758B56, &H147D8B57, &H88B068B, &H85084D89, &H8B4E74FF, &H568D0C45, &H5D8B5308, &H89C32B10, &H52510C45, &H8D50C303, &HE850F045
    pvAppendBuffer &H6478&, &H4E8D068B, &H4D8D5108, &H76FF51F0, &H450FF04, &H8D0875FF, &H53500846, &H3344E8, &H84D8B00, &H8B08568D, &HC4830C45, &H83D9030C, &HC27501EF, &H8B5E5F5B, &H10C25DE5, &HEC8B5500, &H8B08558B, &H458B0C4D, &H4428910, &H8908428D, &HFF31FF0A, &HE8501475, &H3309&, &H5D0CC483, &H550010C2, &HA1E8EC8B, &HB9FFFFDD, &HFA68B3, &H4000E981, &HC10300FA, &H51084D8B, &H1475FF50
    pvAppendBuffer &HFF74418D, &H75FF1075, &H50406A0C, &H5034418D, &HFFFE73E8, &H10C25DFF, &HEC8B5500, &H5370EC83, &H14758B56, &HCEE85657, &H8D000047, &HF88B044E, &HD07D8951, &H47C0E8, &H84E8D00, &H51F84589, &HE8CC4589, &H47B1&, &H890C4E8D, &H8951F445, &HA2E8C845, &H8B000047, &H89560875, &H4589F045, &H4793E8C4, &H4E8D0000, &HD4458904, &HC0458951, &H4784E8, &H84E8D00, &H51E84589, &HE8BC4589
    pvAppendBuffer &H4775&, &H890C4E8D, &H8951E445, &H66E8B845, &H8B000047, &H89560C75, &H4589E045, &H4757E8B4, &H4E8D0000, &HFC458904, &HB0458951, &H4748E8, &H84E8D00, &H51084589, &HE8AC4589, &H4739&, &H890C4E8D, &H89511445, &H2AE8A845, &H8B000047, &H89561075, &H45890C45, &H471BE8A4, &H4E8D0000, &H51D88B04, &HE8A05D89, &H470D&, &H89084E8D, &H8951DC45, &HFEE89C45, &H8D000046, &H45890C4E
    pvAppendBuffer &H458951D8, &H46EFE898, &H4D8B0000, &H8BF08BDC, &H7589D855, &H9045C794, &HA&, &H758B06EB, &H107D8BEC, &H8BD47D03, &HDF33FC45, &H310C3C1, &HFC4589C3, &HC1D44533, &HF8030CC0, &H7D89DF33, &HFC7D8B10, &H308C3C1, &HFC7D89FB, &H458BF833, &HE84503F8, &H4589C833, &H8458BF8, &H310C1C1, &H7C7C1C1, &H33084589, &HC0C1E845, &HF845010C, &HC1F84D33, &H4D0108C1, &HDC4D8908, &H33084D8B
    pvAppendBuffer &HF4458BC8, &H33E44503, &HF44589D0, &HC114458B, &HC20310C2, &H8907C1C1, &H45331445, &HCC0C1E4, &H33F44501, &HC2C1F455, &H14550108, &H89104D01, &H558BD855, &H8BD03314, &H4503F045, &H89F033E0, &H458BF045, &H10C6C10C, &HC2C1C603, &HC458907, &HC1E04533, &H45010CC0, &HF07533F0, &H108C6C1, &H75890C75, &HC758BEC, &H458BF033, &H104533EC, &H110C0C1, &H45891445, &H14458BEC, &HC6C1C133
    pvAppendBuffer &HCC0C107, &H8B104501, &H4D33EC4D, &H8C1C110, &H89144D01, &H4D8BEC4D, &H8BC83314, &HC1C10C45, &HE84D8907, &H3F84D8B, &HC1D933CA, &HC30310C3, &H330C4589, &HF4558BC2, &H30CC0C1, &H33C803D6, &HF84D89D9, &HC10C4D8B, &HCB0308C3, &H330C4D89, &HFC458BC8, &H8907C1C1, &H4D8BE44D, &HC1CA33DC, &HC10310C1, &H33FC4589, &HF0758BC6, &H30CC0C1, &H33D003F7, &HF45589CA, &HC1FC558B, &HD10308C1
    pvAppendBuffer &H33FC5589, &H8458BD0, &H8907C2C1, &H558BE055, &HC1D633D8, &HC20310C2, &H33084589, &H87D8BC7, &H30CC0C1, &H89D633F0, &HC2C1F075, &H89FA0308, &HF833087D, &H8307C7C1, &H8901906D, &H850FD47D, &HFFFFFE5A, &H3D0458B, &H45891045, &HCC458BD0, &H89F84503, &H458BCC45, &HF44503C8, &H8BC84589, &H4503BC45, &HBC4589E8, &H3B8458B, &H4589E445, &HB4458BB8, &H89E04503, &H458BB445, &H84503AC
    pvAppendBuffer &H89A05D01, &H458BAC45, &H144503A8, &H8B985501, &H5D8B1855, &HA84589D0, &H3A4458B, &H45890C45, &H94458BA4, &H88EC4503, &H9445891A, &HE8C1C38B, &H1428808, &HE8C1C38B, &H2428810, &HC1C47501, &H5A8818EB, &HCC5D8B03, &H5A88C38B, &H8E8C104, &H8B054288, &HC07D01C3, &H8810E8C1, &H7D8B0642, &HB07D01FC, &HC19C4D01, &H5A8818EB, &HC85D8B07, &H5A88C38B, &H8E8C108, &H8B094288, &H10E8C1C3
    pvAppendBuffer &HC10A4288, &H5A8818EB, &HC45D8B0B, &H5A88C38B, &H8E8C10C, &H8B0D4288, &H10E8C1C3, &HC10E4288, &H5A8818EB, &HC05D8B0F, &H5A88C38B, &H8E8C110, &H8B114288, &H10E8C1C3, &HC1124288, &H5A8818EB, &HBC5D8B13, &H5A88C38B, &H8E8C114, &H8B154288, &H10E8C1C3, &HC1164288, &H5A8818EB, &HB85D8B17, &H5A88C38B, &H8E8C118, &H8B194288, &H10E8C1C3, &HC11A4288, &H5A8818EB, &HB45D8B1B, &H5A88C38B
    pvAppendBuffer &H8E8C11C, &H8B1D4288, &H10E8C1C3, &HC11E4288, &H5A8818EB, &HB05D8B1F, &H5A88C38B, &H8E8C120, &H8B214288, &H10E8C1C3, &HC1224288, &H5A8818EB, &HAC5D8B23, &H5A88C38B, &H8E8C124, &H8B254288, &H10E8C1C3, &HC1264288, &H5A8818EB, &HA85D8B27, &H5A88C38B, &H8E8C128, &H8B294288, &H10E8C1C3, &HC12A4288, &H5A8818EB, &HA45D8B2B, &H5A88C38B, &H8E8C12C, &H8B2D4288, &H10E8C1C3, &HC12E4288
    pvAppendBuffer &H5A8818EB, &HA05D8B2F, &H5A88C38B, &H8E8C130, &H8D314288, &HC38B3C4A, &HC118EBC1, &H428810E8, &H335A8832, &H8B9C5D8B, &H345A88C3, &H8808E8C1, &HC38B3542, &H8810E8C1, &HEBC13642, &H375A8818, &H8B985D8B, &H385A88C3, &H8808E8C1, &HC38B3942, &H8810E8C1, &HEBC13A42, &H3B5A8818, &H8B94558B, &H8E8C1C2, &H41881188, &H5FC28B01, &HC110E8C1, &H885E18EA, &H51880241, &HE58B5B03, &H14C25D
    pvAppendBuffer &H56EC8B55, &H8B1075FF, &H75FF0875, &H80E8560C, &H6A000047, &H1475FF10, &H5020468D, &H2DC4E8, &H18458B00, &H830CC483, &H89007466, &H5D5E7846, &H550014C2, &H8B56EC8B, &HFF570875, &H76FF0C75, &H207E8D30, &H10468D57, &HCAE85650, &H8BFFFFFA, &HC9337856, &H75010780, &HCA3B410B, &H4800674, &HF5740139, &HC25D5E5F, &H8B550008, &H10EC83EC, &H6AF0458D, &H2075FF10, &H2D67E850, &HC4830000
    pvAppendBuffer &HF0458D0C, &HFF006A50, &H75FF2475, &H1875FF1C, &HFF1475FF, &H75FF1075, &H875FF0C, &H4028E8, &H5DE58B00, &H550020C2, &H75FFEC8B, &HFF016A24, &H75FF2075, &H1875FF1C, &HFF1475FF, &H75FF1075, &H875FF0C, &H4000E8, &H20C25D00, &HEC8B5500, &HFFD7B7E8, &H7886B9FF, &HE98100FA, &HFA4000, &H4D8BC103, &HFF505108, &H18B1475, &HFF1075FF, &H30FF0C75, &H5028418D, &H5018418D, &HFFF887E8
    pvAppendBuffer &H10C25DFF, &HEC8B5500, &H8B084D8B, &H41890C45, &H10458B2C, &H5D304189, &H55000CC2, &H8B56EC8B, &H346A0875, &HE856006A, &H2CDE&, &H830C4D8B, &H8B002C66, &H28668301, &H30468900, &H8910458B, &H468D0446, &HFF0E8908, &H1475FF31, &H2C93E850, &HC4830000, &HC25D5E18, &H8B550010, &H20EC81EC, &H53000004, &HDB335756, &HFD6085C7, &HDB41FFFF, &H706A0000, &HFD70858D, &H9D89FFFF, &HFFFFFD64
    pvAppendBuffer &H85C75053, &HFFFFFD68, &H1&, &HFD6C9D89, &H73E8FFFF, &H8B00002C, &H858D0C75, &HFFFFFF60, &H50561F6A, &H2C3CE8, &H1F468A00, &H8018C483, &HFFFF60A5, &H3F24F8FF, &H8588400C, &HFFFFFF7F, &HFBE0858D, &H75FFFFFF, &HCEE85010, &H6A00004C, &H1E6A591E, &HFE609D89, &HB58DFFFF, &HFFFFFE60, &HFE649D89, &HBD8DFFFF, &HFFFFFE68, &H8959A5F3, &H758D805D, &H845D8980, &HF3887D8D, &H591E6AA5
    pvAppendBuffer &HFEE09D89, &HB58DFFFF, &HFFFFFEE0, &HFEE49D89, &HBD8DFFFF, &HFFFFFEE8, &H206AA5F3, &HE0B58D59, &H89FFFFFB, &HFFFE649D, &HE0BD8DFF, &H89FFFFFD, &HA5F3845D, &HFEBBFF33, &H47000000, &HFE60BD89, &H7D89FFFF, &HFC38B80, &HF8C1CBB6, &H7E18303, &H5B4B60F, &HFFFFFF60, &HFDE0858D, &HEED3FFFF, &H5056F723, &H5080458D, &H44A2E8, &H858D5600, &HFFFFFE60, &HE0858D50, &H50FFFFFE, &H448EE8
    pvAppendBuffer &HE0858D00, &H50FFFFFE, &H5080458D, &HFCE0858D, &HE850FFFF, &HFFFFE3AA, &HFEE0858D, &H8D50FFFF, &H50508045, &H4B17E8, &H60858D00, &H50FFFFFE, &HFDE0858D, &H8D50FFFF, &HFFFEE085, &H7FE850FF, &H8DFFFFE3, &HFFFE6085, &H858D50FF, &HFFFFFDE0, &HE9E85050, &H8D00004A, &HFFFCE085, &H858D50FF, &HFFFFFE60, &H4AC1E850, &H458D0000, &H858D5080, &HFFFFFC60, &H4AB1E850, &H458D0000, &H858D5080
    pvAppendBuffer &HFFFFFEE0, &H80458D50, &H37ABE850, &H858D0000, &HFFFFFCE0, &HE0858D50, &H50FFFFFD, &HFEE0858D, &HE850FFFF, &H3791&, &HFEE0858D, &H8D50FFFF, &H8D508045, &HFFFCE085, &H3E850FF, &H8DFFFFE3, &HFFFEE085, &H458D50FF, &HE8505080, &H4A70&, &H5080458D, &HFDE0858D, &HE850FFFF, &H4A4B&, &HFC60858D, &H8D50FFFF, &HFFFE6085, &H858D50FF, &HFFFFFEE0, &H4A46E850, &H858D0000, &HFFFFFD60
    pvAppendBuffer &HE0858D50, &H50FFFFFE, &H5080458D, &H3728E8, &H60858D00, &H50FFFFFE, &H5080458D, &HE2A0E850, &H458DFFFF, &H858D5080, &HFFFFFEE0, &H6E85050, &H8D000037, &HFFFC6085, &H858D50FF, &HFFFFFE60, &H80458D50, &H36EFE850, &H858D0000, &HFFFFFBE0, &HE0858D50, &H50FFFFFD, &HFE60858D, &HE850FFFF, &H36D5&, &HFCE0858D, &H8D50FFFF, &HFFFDE085, &HB4E850FF, &H56000049, &HFDE0858D, &H8D50FFFF
    pvAppendBuffer &HE8508045, &H4307&, &H60858D56, &H50FFFFFE, &HFEE0858D, &HE850FFFF, &H42F3&, &HF01EB83, &HFFFE2089, &HE0858DFF, &H50FFFFFE, &H27CCE850, &H858D0000, &HFFFFFEE0, &H80458D50, &H76E85050, &H8D000036, &HFF508045, &HE7E80875, &H5F000038, &HE58B5B5E, &HCC25D, &H83EC8B55, &H6A5720EC, &HC0335907, &H9E045C6, &HF3E17D8D, &HAAAB66AB, &H50E0458D, &HFF0C75FF, &HDBE80875, &H5FFFFFFC
    pvAppendBuffer &HC25DE58B, &H8B550008, &H14EC81EC, &H53000001, &HC0335756, &H3308758B, &HE17D8DDB, &HABE05D88, &HAB66ABAB, &HE0458DAA, &H75FF5050, &H456FF0C, &HC247D83, &HC6A1E75, &H8D2075FF, &HE850F045, &H2921&, &H660CC483, &H88FD5D89, &H45C6FC5D, &H32EB01FF, &H50E0458D, &HFEEC858D, &HE850FFFF, &H1F77&, &H8D2475FF, &HFFFEEC85, &H2075FFFF, &H1E4EE850, &H458D0000, &H858D50F0, &HFFFFFEEC
    pvAppendBuffer &H1EDBE850, &H458D0000, &H858D50E0, &HFFFFFF3C, &H1F45E850, &H75FF0000, &H3C858D1C, &HFFFFFFFF, &HE8501875, &H1DFE&, &H5D88C033, &HD17D8DD0, &H66ABABAB, &H458DAAAB, &H75FF50F0, &H8C458D0C, &HD4E85056, &H6AFFFFFB, &H8D0C6A04, &HE8508C45, &HFFFFFBB1, &H458D106A, &H8D5050D0, &HE8508C45, &HFFFFFB69, &H8D1475FF, &HFFFF3C85, &H1075FFFF, &H1DCEE850, &H458D0000, &H858D50C0, &HFFFFFF3C
    pvAppendBuffer &H1E5BE850, &H758B0000, &HD0458D2C, &H458D5056, &HE85050C0, &H5964&, &H85C04D8D, &H8B1874F6, &HC18B2855, &H48AD02B, &HA01320A, &HEE8341D8, &H84F37501, &HFF1675DB, &H458D1475, &H3075FF8C, &H501075FF, &HFFFB04E8, &HEBF633FF, &H46F63303, &H7D8DC033, &H506AABE0, &HABAB006A, &HE0458AAB, &H33F07D8D, &HABABABC0, &HF0458AAB, &H33D07D8D, &HABABABC0, &HD0458AAB, &H33C07D8D, &HABABABC0
    pvAppendBuffer &HC0458AAB, &HFF3C858D, &HE850FFFF, &H27FA&, &HFF3C8D8A, &H458DFFFF, &H6A346A8C, &HE7E85000, &H8A000027, &HC4838C4D, &H5FC68B18, &HE58B5B5E, &H2CC25D, &H81EC8B55, &H114EC, &H57565300, &H758BC033, &H8DDB3308, &H5D88E17D, &HABABABE0, &H8DAAAB66, &H5050E045, &HFF0C75FF, &H7D830456, &H1E750C24, &H75FF0C6A, &HF0458D20, &H2773E850, &HC4830000, &H5D89660C, &HFC5D88FD, &H1FF45C6
    pvAppendBuffer &H458D32EB, &H858D50E0, &HFFFFFEEC, &H1DC9E850, &H75FF0000, &HEC858D24, &HFFFFFFFE, &HE8502075, &H1CA0&, &H50F0458D, &HFEEC858D, &HE850FFFF, &H1D2D&, &H50E0458D, &HFF3C858D, &HE850FFFF, &H1D97&, &H8D1C75FF, &HFFFF3C85, &H1875FFFF, &H1C50E850, &HC0330000, &H8DD05D88, &HABABD17D, &HAAAB66AB, &H50F0458D, &H8D0C75FF, &H50568C45, &HFFFA26E8, &H6A046AFF, &H8C458D0C, &HFA03E850
    pvAppendBuffer &H106AFFFF, &H50D0458D, &H8C458D50, &HF9BBE850, &H75FFFFFF, &H8C458D14, &HFF2875FF, &HE8501075, &HFFFFF9A9, &H8D1475FF, &HFFFF3C85, &H2875FFFF, &H1C0EE850, &HC0330000, &H8DC05D88, &HABABC17D, &HAAAB66AB, &H50C0458D, &HFF3C858D, &HE850FFFF, &H1C8D&, &H8D3075FF, &H8D50D045, &HFF50C045, &H95E82C75, &H33000057, &HE07D8DC0, &HABABABAB, &H8DE0458A, &HC033F07D, &HABABABAB, &H8DF0458A
    pvAppendBuffer &HC033D07D, &H53506AAB, &H8AABABAB, &H7D8DD045, &HABC033C0, &H8AABABAB, &H858DC045, &HFFFFFF3C, &H2664E850, &H858A0000, &HFFFFFF3C, &H458D346A, &HE850538C, &H2652&, &H838C458A, &H5E5F18C4, &H5DE58B5B, &H55002CC2, &H558BEC8B, &H104D8B0C, &H8758B56, &H233068B, &H468B0189, &H4423304, &H8B044189, &H42330846, &H8418908, &H330C468B, &H41890C42, &HC25D5E0C, &H8B55000C, &H8B5351EC
    pvAppendBuffer &H57560C5D, &H66087D8B, &HFC45C7, &H8B0F8BE1, &H83E8D1C1, &H38901E1, &H8B04578B, &H83E8D1C2, &HE1C101E2, &HC1C80B1F, &H4B891FE2, &H8778B04, &HE8D1C68B, &HB01E683, &H1FE6C1D0, &H8B085389, &HC18B0C4F, &HE183E8D1, &H5FF00B01, &HF0C7389, &HFC0D44B6, &H3118E0C1, &H8B5B5E03, &H8C25DE5, &HEC8B5500, &H8758B56, &H62E85657, &H8B00003A, &H7890C7D, &H5004468D, &H3A54E8, &H4478900
    pvAppendBuffer &H5008468D, &H3A48E8, &H8478900, &H500C468D, &H3A3CE8, &HC478900, &HC25D5E5F, &H8B550008, &H20EC83EC, &H56E0458D, &H6A106A57, &H57E85000, &H6A000025, &HC75FF10, &H50F0458D, &H2524E8, &H87D8B00, &H3318C483, &H83C68BF6, &H1F6A1FE0, &H8BC82B59, &H5F8C1C6, &HD387048B, &H7401A8E8, &H8BC93312, &H31F00D44, &H83E00D44, &HF98304C1, &H8DF07210, &H5050F045, &HFFFEFDE8, &HFE8146FF
    pvAppendBuffer &H80&, &H106AC37C, &H50E0458D, &HE81075FF, &H24D1&, &H5F0CC483, &H5DE58B5E, &H55000CC2, &H458BEC8B, &H100F08, &H660C458B, &H1BE8700F, &HFD5280F, &H100FDD28, &H10458B00, &HC8700F66, &HC5280F1B, &H443A0F66, &HF6601C1, &H10D1443A, &HD0EF0F66, &H443A0F66, &HF6600D9, &H11E9443A, &H66C2280F, &H8DA730F, &HF8730F66, &HEF0F6608, &HEF0F66EA, &HE5280FD8, &H66C3280F, &H1FD4720F
    pvAppendBuffer &HD0720F66, &H720F661F, &H280F01F3, &H730F66C8, &HF6604FC, &H660CD873, &H4F9730F, &HCBEB0F66, &HF5720F66, &HD9280F01, &HE5EB0F66, &HF3720F66, &HEB0F661F, &HC1280FE0, &HF0720F66, &HEF0F661E, &HC1280FD8, &HF0720F66, &HEF0F6619, &HD3280FD8, &HDB730F66, &H730F6604, &HF660CFA, &H280FD1EF, &HC2280FCA, &HD1720F66, &H720F6602, &HF6601D0, &H280FC8EF, &H720F66C2, &HF6607D0, &HF66C8EF
    pvAppendBuffer &HF66CBEF, &HF66CAEF, &HF66CCEF, &HF1BC170, &HC25D0011, &H8B55000C, &H758B56EC, &H7D8B570C, &H37FF5608, &H53FCE8, &H4468D00, &H477FF50, &H53F0E8, &H8468D00, &H877FF50, &H53E4E8, &HC468D00, &HC77FF50, &H53D8E8, &H5D5E5F00, &H550008C2, &HEC83EC8B, &H758B5644, &HA8BE8308, &H0&, &HE8560674, &H34F2&, &HB60FC933, &H880E84, &H44890000, &H8341BC8D, &HEE7210F9
    pvAppendBuffer &HFC6583, &H345FE856, &H458D0000, &HE85650BC, &H3407&, &H330C558B, &H8E048AC9, &H41110488, &H7210F983, &HAC68F4, &H6A0000, &H2358E856, &H68A0000, &H5E0CC483, &HC25DE58B, &H8B550008, &H758B56EC, &HAC6808, &H6A0000, &H2338E856, &H4D8B0000, &HFCBA0C, &H106A0000, &HF1075FF, &H468901B6, &H41B60F44, &H48468901, &H241B60F, &HF4C4689, &H830341B6, &H46890FE0, &H41B60F50
    pvAppendBuffer &H89C22304, &HB60F5446, &H46890541, &H41B60F58, &H5C468906, &H741B60F, &H890FE083, &HB60F6046, &HC2230841, &HF644689, &H890941B6, &HB60F6846, &H46890A41, &H41B60F6C, &HFE0830B, &HF704689, &H230C41B6, &H744689C2, &HD41B60F, &HF784689, &H890E41B6, &HB60F7C46, &HA6830F41, &H84&, &HFE08300, &H808689, &H868D0000, &H88&, &H226FE850, &HC4830000, &HC25D5E18, &H8B55000C
    pvAppendBuffer &HCD06E8EC, &H17B9FFFF, &H8100FAA9, &HFA4000E9, &H8BC10300, &H5051084D, &H8D1075FF, &HA881&, &HC75FF00, &H8D50106A, &H9881&, &HE85000, &H5DFFFFED, &H55000CC2, &HEC83EC8B, &H5756530C, &HFFCCC7E8, &H84D8BFF, &HFAB086BE, &H5A406A00, &H4000EE81, &HF00300FA, &H8B64798D, &HE2F76041, &H703006A, &H515ADA8B, &H13F08B56, &H58406ADA, &H83084E8D, &HC12B3FE1, &H68525250, &H80&
    pvAppendBuffer &H8B57406A, &H478D087D, &H7E85020, &H8DFFFFEC, &HF50F445, &H5303F3A4, &H5603E6C1, &H522BE8, &H8D086A00, &H5750F445, &HC5E8&, &HC758B00, &HE837FF56, &H51ED&, &H5004468D, &HE80477FF, &H51E1&, &H5008468D, &HE80877FF, &H51D5&, &H500C468D, &HE80C77FF, &H51C9&, &H5010468D, &HE81077FF, &H51BD&, &H5014468D, &HE81477FF, &H51B1&, &H5018468D, &HE81877FF, &H51A5&
    pvAppendBuffer &H501C468D, &HE81C77FF, &H5199&, &H6A686A, &H2174E857, &HC4830000, &H5B5E5F0C, &HC25DE58B, &H8B550008, &H758B56EC, &H6A686A08, &H57E85600, &H83000021, &H6C70CC4, &H6A09E667, &H850446C7, &HC7BB67AE, &HF3720846, &H46C73C6E, &H4FF53A0C, &H1046C7A5, &H510E527F, &H8C1446C7, &HC79B0568, &HD9AB1846, &H46C71F83, &HE0CD191C, &HC25D5E5B, &H8B550004, &HCB92E8EC, &H86B9FFFF, &H8100FAB0
    pvAppendBuffer &HFA4000E9, &H8BC10300, &H5051084D, &H8D1075FF, &H75FF6441, &H50406A0C, &H5020418D, &HFFEB92E8, &HCC25DFF, &HEC8B5500, &H8D40EC83, &HFF50C045, &HA7E80875, &H6A000000, &HC0458D30, &HC75FF50, &H20A0E8, &HCC48300, &HC25DE58B, &H8B550008, &H758B56EC, &HC86808, &H6A0000, &H20A8E856, &HC4830000, &HD806C70C, &HC7C1059E, &H9D5D0446, &H46C7CBBB, &H7CD50708, &HC46C736, &H629A292A
    pvAppendBuffer &H171046C7, &HC73070DD, &H15A1446, &H46C79159, &HE593918, &H1C46C7F7, &H152FECD8, &H312046C7, &HC7FFC00B, &H26672446, &H46C76733, &H58151128, &H2C46C768, &H8EB44A87, &HA73046C7, &HC764F98F, &H2E0D3446, &H46C7DB0C, &HFA4FA438, &H3C46C7BE, &H47B5481D, &H4C25D5E, &H1B8E900, &H8B550000, &H8B5151EC, &H80B90845, &H53000000, &HB08D5756, &HC4&, &HC0808B, &HE1F70000, &HFA8BD88B
    pvAppendBuffer &HD7831E03, &HCA82E800, &H558BFFFF, &HB22CB908, &H815200FA, &HFA4000E9, &H8DC10300, &H8350104B, &H80B87FE1, &H2B000000, &H6A50C1, &H80B8006A, &H50000000, &H428D5650, &HD7E85040, &H8DFFFFE9, &H6A50F845, &HE8006A00, &H5000&, &H458D086A, &H75FF50F8, &H13CE808, &H458D0000, &HA40F50F8, &HC15703DF, &HE85303E3, &H4FE0&, &H8D085D8B, &H86AF845, &H1BE85350, &H8B000001, &HFF560C75
    pvAppendBuffer &H33FF0473, &H4FC3E8, &H8468D00, &HC73FF50, &HE80873FF, &H4FB4&, &H5010468D, &HFF1473FF, &HA5E81073, &H8D00004F, &HFF501846, &H73FF1C73, &H4F96E818, &H468D0000, &H73FF5020, &H2073FF24, &H4F87E8, &H28468D00, &H2C73FF50, &HE82873FF, &H4F78&, &H5030468D, &HFF3473FF, &H69E83073, &H8D00004F, &HFF503846, &H73FF3C73, &H4F5AE838, &HC8680000, &H6A000000, &HBE85300, &H8300001F
    pvAppendBuffer &H5E5F0CC4, &H5DE58B5B, &H550008C2, &H8B56EC8B, &HC8680875, &H6A000000, &HEBE85600, &H8300001E, &H6C70CC4, &HF3BCC908, &H670446C7, &HC76A09E6, &HA73B0846, &H46C784CA, &H67AE850C, &H1046C7BB, &HFE94F82B, &H721446C7, &HC73C6EF3, &H36F11846, &H46C75F1D, &H4FF53A1C, &H2046C7A5, &HADE682D1, &H7F2446C7, &HC7510E52, &H6C1F2846, &H46C72B3E, &H5688C2C, &H3046C79B, &HFB41BD6B, &HAB3446C7
    pvAppendBuffer &HC71F83D9, &H21793846, &H46C7137E, &HE0CD193C, &HC25D5E5B, &H8B550004, &HC8EEE8EC, &H2CB9FFFF, &H8100FAB2, &HFA4000E9, &H8BC10300, &H5051084D, &H8D1075FF, &HC481&, &HC75FF00, &H8068&, &H418D5000, &HE8E85040, &H5DFFFFE8, &H55000CC2, &H5756EC8B, &HFFC8A0E8, &H87D8BFF, &HC8D0F8B, &H48D&, &H10FF5100, &HF08B0F8B, &H48D0C8D, &H51000000, &HEAE85657, &H8300001D, &HC68B0CC4
    pvAppendBuffer &HC25D5E5F, &H8B550004, &H758B56EC, &HC75FF08, &H468D0E8B, &H76FF5008, &H451FF04, &H8B2C568B, &HD603304E, &H8504EB5E, &H490874C9, &H80A4480, &H5DF47401, &H550008C2, &H4D8BEC8B, &H40C03308, &HF7E0139, &H813C83, &HC830975, &H3B40FF81, &HFFF17C01, &HC25D810C, &H8B550004, &HC458BEC, &H33575653, &H1A788DDB, &H8918C083, &HB60F0C45, &H8B99FF47, &H8BF28BC8, &H6D830C45, &HB60F080C
    pvAppendBuffer &HA40F9900, &HF20B08C2, &HB08E0C1, &H7B60FC8, &H8CEA40F, &HF87F8D99, &HB08E1C1, &HFC80BF2, &HF0947B6, &H9908CEA4, &HB08E1C1, &HFC80BF2, &HF0A47B6, &H9908CEA4, &HB08E1C1, &HFC80BF2, &HF0B47B6, &H9908CEA4, &HB08E1C1, &HFC80BF2, &HF0C47B6, &H9908CEA4, &HB08E1C1, &HFC80BF2, &HF0D47B6, &H9908CEA4, &HB08E1C1, &H8BC80BF2, &HC890845, &HD87489D8, &HFB834304, &H6B820F04
    pvAppendBuffer &H5FFFFFFF, &HC25D5B5E, &H8B550008, &HC458BEC, &H33575653, &H2A788DDB, &H8928C083, &HB60F0C45, &H8B99FF47, &H8BF28BC8, &H6D830C45, &HB60F080C, &HA40F9900, &HF20B08C2, &HB08E0C1, &H7B60FC8, &H8CEA40F, &HF87F8D99, &HB08E1C1, &HFC80BF2, &HF0947B6, &H9908CEA4, &HB08E1C1, &HFC80BF2, &HF0A47B6, &H9908CEA4, &HB08E1C1, &HFC80BF2, &HF0B47B6, &H9908CEA4, &HB08E1C1, &HFC80BF2
    pvAppendBuffer &HF0C47B6, &H9908CEA4, &HB08E1C1, &HFC80BF2, &HF0D47B6, &H9908CEA4, &HB08E1C1, &H8BC80BF2, &HC890845, &HD87489D8, &HFB834304, &H6B820F06, &H5FFFFFFF, &HC25D5B5E, &H8B550008, &H60EC83EC, &H56E0458D, &H500C75FF, &HFFFE8DE8, &H8D046AFF, &HE850E045, &HFFFFC6A1, &H90BE&, &H50C60300, &H3DACE8, &H1F88300, &H46A1474, &HFFC688E8, &H50C603FF, &H50E0458D, &H4B8AE850, &H46A0000
    pvAppendBuffer &H50E0458D, &H3DD7E8, &H74C08500, &HEBC03304, &H8D006A48, &HE850E045, &HFFFFC65D, &H5050C083, &H50A0458D, &HFFC9F4E8, &HA0458DFF, &HC98FE850, &HC085FFFF, &H758BD775, &HA04D8D08, &H14E8D51, &H510406C6, &HCBE8&, &HC04D8D00, &H214E8D51, &HBEE851, &HC0330000, &HE58B5E40, &H8C25D, &H81EC8B55, &H90EC&, &HD0458D00, &HC75FF56, &HFE94E850, &H66AFFFF, &H50D0458D, &HFFC5F8E8
    pvAppendBuffer &H170BEFF, &HC6030000, &H3D03E850, &HF8830000, &H6A147401, &HC5DFE806, &HC603FFFF, &HD0458D50, &HE1E85050, &H6A00004A, &HD0458D06, &H3D2EE850, &HC0850000, &HC0330474, &H6A53EB, &H50D0458D, &HFFC5B4E8, &H11005FF, &H8D500000, &HFFFF7085, &HF2E850FF, &H8DFFFFCA, &HFFFF7085, &HCE850FF, &H85FFFFC9, &H8BCF75C0, &H8D8D0875, &HFFFFFF70, &H14E8D51, &H510406C6, &HAEE8&, &HA04D8D00
    pvAppendBuffer &H314E8D51, &HA1E851, &HC0330000, &HE58B5E40, &H8C25D, &H8BEC8B55, &H56530845, &HC7D8B57, &H3318488D, &H84D89F6, &H8A1A588D, &H8807F744, &H8A28B101, &H8806F744, &H48BFF43, &HF7548BF7, &HD2DDE804, &H388FFFF, &H48B20B1, &HF7548BF7, &HD2CDE804, &H4388FFFF, &HF85B8D01, &H8BF70C8B, &HF04F744, &HC118C1AC, &H4B8818E8, &HF70C8B0A, &H4F7448B, &H10C1AC0F, &H8810E8C1, &HC8B0B4B
    pvAppendBuffer &HF7448BF7, &HC1AC0F04, &H8E8C108, &H8A0C4B88, &H8B46F704, &HE983084D, &HD438808, &H83084D89, &H877204FE, &H5D5B5E5F, &H550008C2, &H458BEC8B, &H57565308, &H8D0C7D8B, &HF6332848, &H8D084D89, &H448A2A58, &H18807F7, &H448A28B1, &H438806F7, &HF7048BFF, &H4F7548B, &HFFD246E8, &HB10388FF, &HF7048B20, &H4F7548B, &HFFD236E8, &H14388FF, &H8BF85B8D, &H448BF70C, &HAC0F04F7, &HE8C118C1
    pvAppendBuffer &HA4B8818, &H8BF70C8B, &HF04F744, &HC110C1AC, &H4B8810E8, &HF70C8B0B, &H4F7448B, &H8C1AC0F, &H8808E8C1, &H48A0C4B, &H4D8B46F7, &H8E98308, &H890D4388, &HFE83084D, &H5F877206, &HC25D5B5E, &H8B550008, &H40EC83EC, &HC5D8B53, &H5756C033, &H8959066A, &H7D8DC445, &HC045C7C8, &H3&, &H7D8BABF3, &H1438D08, &HEBE85750, &H6AFFFFFB, &H57565E04, &HFFC400E8, &H10C083FF, &H3B0FE850
    pvAppendBuffer &HF8830000, &H33077401, &HFFE9C0, &H57560000, &H50E0458D, &H4504E8, &HDAE85600, &H83FFFFC3, &H8D5010C0, &H8D50C045, &H5050E045, &H4516E8, &H8D575600, &H5050E045, &H44B3E8, &HB6E85600, &H83FFFFC3, &HE85010C0, &HFFFFC3AD, &H5030C083, &H50E0458D, &H3F47E850, &H38A0000, &H2575043C, &H5021438D, &H5620778D, &HFFFB6DE8, &H56046AFF, &HFFC384E8, &H10C083FF, &H3A93E850, &HF8830000
    pvAppendBuffer &HEB5C7401, &H74023C82, &HF033C08, &HFFFF7685, &H8D046AFF, &H8D50E045, &HE8562077, &H46AD&, &H196FE856, &H38A0000, &H1240E8B, &H83C0B60F, &H3B9901E1, &H330675C8, &H74C23BC0, &H56046A22, &H3A9BE8, &HFC08500, &HFFFF3A85, &H56046AFF, &HFFC324E8, &H10C083FF, &H29E85650, &H57000048, &HFFC65CE8, &HFC085FF, &HFFFF1A85, &H56046AFF, &H50C0458D, &H4424E8, &H8D046A00, &H8D50E045
    pvAppendBuffer &HE850C045, &H3A09&, &HC01BD8F7, &H5B5E5F40, &HC25DE58B, &H8B550008, &H60EC83EC, &HC5D8B53, &H5756C033, &H89590A6A, &H7D8DA445, &HA045C7A8, &H3&, &H7D8BABF3, &H1438D08, &H47E85750, &H6AFFFFFB, &H57565E06, &HFFC2ACE8, &HB005FF, &HE8500000, &H39B9&, &H7401F883, &HE9C03307, &H10C&, &H458D5756, &HAEE850D0, &H56000043, &HFFC284E8, &HB005FF, &H8D500000, &H8D50A045
    pvAppendBuffer &H5050D045, &H43BEE8, &H8D575600, &H5050D045, &H435BE8, &H5EE85600, &H5FFFFC2, &HB0&, &HC253E850, &HE005FFFF, &H50000000, &H50D0458D, &H3DEBE850, &H38A0000, &H2A75043C, &H5031438D, &H5630778D, &HFFFAC1E8, &H56066AFF, &HFFC228E8, &HB005FF, &HE8500000, &H3935&, &H7401F883, &HFF77E961, &H23CFFFF, &H33C0874, &HFF6B850F, &H66AFFFF, &H50D0458D, &H5630778D, &H454CE8
    pvAppendBuffer &HA2E85600, &H8A000018, &H240E8B03, &HC0B60F01, &H9901E183, &H675C83B, &HC23BC033, &H66A2474, &H393AE856, &HC0850000, &HFF2F850F, &H66AFFFF, &HC1C3E856, &HB005FFFF, &H50000000, &H46C6E856, &HE8570000, &HFFFFC527, &H850FC085, &HFFFFFF0D, &H8D56066A, &HE850A045, &H42C1&, &H458D066A, &H458D50D0, &HA6E850A0, &HF7000038, &H40C01BD8, &H8B5B5E5F, &H8C25DE5, &HEC8B5500, &HA0EC81
    pvAppendBuffer &H858D0000, &HFFFFFF60, &H500875FF, &HFFFD31E8, &H74C085FF, &HC75FF3C, &H50E0458D, &HFFF939E8, &H8D006AFF, &H8D50E045, &HFFFF6085, &H458D50FF, &HE6E850A0, &H8DFFFFC4, &HFF50A045, &HD1E81075, &H8DFFFFFB, &HE850A045, &HFFFFC475, &HC01BD8F7, &H5DE58B40, &H55000CC2, &HEC81EC8B, &HF0&, &HFF10858D, &H75FFFFFF, &H27E85008, &H85FFFFFE, &HFF4574C0, &H458D0C75, &H8BE850D0, &H6AFFFFF9
    pvAppendBuffer &HD0458D00, &H10858D50, &H50FFFFFF, &HFF70858D, &HE850FFFF, &HFFFFC631, &HFF70858D, &HFF50FFFF, &H4E81075, &H8DFFFFFC, &HFFFF7085, &H3CE850FF, &HF7FFFFC4, &H40C01BD8, &HC25DE58B, &H8B55000C, &H40EC83EC, &HFFC0458D, &HE8500875, &HFFFFFC72, &H2574C085, &HC758B56, &H50C0458D, &HC601468D, &HE8500406, &HFFFFFB2C, &H50E0458D, &H5021468D, &HFFFB1FE8, &H40C033FF, &H5DE58B5E, &H550008C2
    pvAppendBuffer &HEC83EC8B, &HA0458D60, &H500875FF, &HFFFD85E8, &H74C085FF, &H758B5625, &HA0458D0C, &H1468D50, &H500406C6, &HFFFB82E8, &HD0458DFF, &H31468D50, &HFB75E850, &HC033FFFF, &HE58B5E40, &H8C25D, &H81EC8B55, &H80EC&, &H8B565300, &H6A571075, &H56535B04, &HFFC020E8, &H90BFFF, &HC7030000, &H372BE850, &HF8830000, &H53107401, &HFFC008E8, &H50C703FF, &HDE85656, &H53000045, &H375EE856
    pvAppendBuffer &HC0850000, &HC0330774, &HF6E9&, &H56006A00, &HFFBFE4E8, &H50C083FF, &H80458D50, &HC37BE850, &H8D53FFFF, &HE8508045, &HFFFFBFCD, &HE850C703, &H36DD&, &H7401F883, &HBAE85313, &H3FFFFBF, &H458D50C7, &HE8505080, &H44BC&, &H80458D53, &H370AE850, &HC0850000, &H7D8BAC75, &H80458D14, &H2DE85750, &HFFFFFFFA, &H458D0875, &H67E850C0, &HE8FFFFF7, &HFFFFBF81, &H9005&, &H458D5000
    pvAppendBuffer &H458D50C0, &H458D5080, &H71E850E0, &HFF00003D, &H458D0C75, &H3FE850C0, &H53FFFFF7, &HFFBF58E8, &H9005FF, &H8D500000, &H8D50E045, &H8D50C045, &HE850E045, &H3AE9&, &HBF3BE853, &H9005FFFF, &H50000000, &H15E85656, &HE800003B, &HFFFFBF29, &H9005&, &H8D565000, &H5050E045, &H3D1FE8, &H458D5300, &H75E850E0, &H85000036, &H13850FC0, &H8DFFFFFF, &H8D51E04D, &HE851204F, &HFFFFF994
    pvAppendBuffer &H5F40C033, &HE58B5B5E, &H10C25D, &H81EC8B55, &HC0EC&, &H8B565300, &H6A571075, &H56535B06, &HFFBED4E8, &H170BFFF, &HC7030000, &H35DFE850, &HF8830000, &H53107401, &HFFBEBCE8, &H50C703FF, &HC1E85656, &H53000043, &H3612E856, &HC0850000, &HC0330774, &H10AE9, &H56006A00, &HFFBE98E8, &H11005FF, &H8D500000, &HFFFF4085, &HD6E850FF, &H53FFFFC3, &HFF40858D, &HE850FFFF, &HFFFFBE79
    pvAppendBuffer &HE850C703, &H3589&, &H7401F883, &H66E85316, &H3FFFFBE, &H858D50C7, &HFFFFFF40, &H65E85050, &H53000043, &HFF40858D, &HE850FFFF, &H35B0&, &H9E75C085, &H8D147D8B, &HFFFF4085, &HE85750FF, &HFFFFF967, &H8D0875FF, &HE850A045, &HFFFFF6BA, &HFFBE24E8, &H17005FF, &H8D500000, &H8D50A045, &HFFFF4085, &H458D50FF, &H78E850D0, &HFF00003D, &H458D0C75, &H8FE850A0, &H53FFFFF6, &HFFBDF8E8
    pvAppendBuffer &H17005FF, &H8D500000, &H8D50D045, &H8D50A045, &HE850D045, &H3989&, &HBDDBE853, &H7005FFFF, &H50000001, &HB5E85656, &HE8000039, &HFFFFBDC9, &H17005, &H8D565000, &H5050D045, &H3D26E8, &H458D5300, &H15E850D0, &H85000035, &HFF850FC0, &H8DFFFFFE, &H8D51D04D, &HE851304F, &HFFFFF8CB, &H5F40C033, &HE58B5B5E, &H10C25D, &H81EC8B55, &H1B0EC, &H50858D00, &HFFFFFFFE, &HE8500875
    pvAppendBuffer &HFFFFF93E, &H840FC085, &H3A6&, &H758B5653, &H30858D10, &H56FFFFFF, &HF53CE850, &H468DFFFF, &H458D5020, &H2FE85090, &H6AFFFFF5, &H8D535B04, &HFFFF3085, &HA5E850FF, &H85000034, &H6B850FC0, &H53000003, &H5090458D, &H3493E8, &HFC08500, &H35985, &H858D5300, &HFFFFFF30, &HBD17E850, &H90BEFFFF, &H3000000, &H22E850C6, &H83000034, &H850F01F8, &H336&, &H90458D53, &HBCF7E850
    pvAppendBuffer &HC603FFFF, &H3407E850, &HF8830000, &H1B850F01, &H57000003, &HBCDFE853, &HC603FFFF, &H90458D50, &HE0458D50, &H38B6E850, &H75FF0000, &H50858D0C, &H50FFFFFF, &HFFF4A1E8, &HBCBBE8FF, &HC603FFFF, &HE0458D50, &H50858D50, &H50FFFFFF, &H3AAEE850, &HA2E80000, &H3FFFFBC, &H458D50C6, &H858D50E0, &HFFFFFF30, &H10858D50, &H50FFFFFF, &H3A8FE8, &H858D5300, &HFFFFFE50, &HB0858D50, &H50FFFFFE
    pvAppendBuffer &H3FC8E8, &H858D5300, &HFFFFFE70, &HD0858D50, &H50FFFFFE, &H3FB4E8, &H5AE85300, &H83FFFFBC, &H8D5050C0, &HFFFF7085, &H9EE850FF, &H5300003F, &HFFBC44E8, &H70C083FF, &H90458D50, &H3F8BE850, &HE8530000, &HFFFFBC31, &H5010C083, &HFF70858D, &H8D50FFFF, &HFFFEB085, &H458D50FF, &H64E850E0, &H8D00003D, &HFFFED085, &H858D50FF, &HFFFFFEB0, &H90458D50, &H70858D50, &H50FFFFFF, &HFFC305E8
    pvAppendBuffer &HF2E853FF, &H83FFFFBB, &H8D5010C0, &H5050E045, &H37CBE8, &HE0458D00, &HD0858D50, &H50FFFFFE, &HFEB0858D, &HE850FFFF, &HFFFFCB45, &HD06583, &HFFBBC4E8, &H50C083FF, &H8DD44589, &HFFFE5085, &HD84589FF, &HFEB0858D, &H4589FFFF, &H10858DDC, &H53FFFFFF, &H3E4DE850, &HF08B0000, &HFF50858D, &H5053FFFF, &H3E3EE8, &H3BF88B00, &H8B0277FE, &HFF778DFE, &H50858D56, &H50FFFFFF, &H40FCE8
    pvAppendBuffer &H74C20B00, &H43DB3305, &HDB3302EB, &H10858D56, &H50FFFFFF, &H40E4E8, &H74C20B00, &H5E026A05, &HF63302EB, &HF30B046A, &H5BB0458D, &HB5748B53, &HE85056D0, &H3E95&, &H20468D53, &HF0858D50, &H50FFFFFE, &H3E84E8, &H458D5300, &H11E850E0, &H83000032, &H8D00E465, &H45C7FE77, &H1E0&, &HFF68500, &HD588&, &HE0458D00, &HF0858D50, &H50FFFFFE, &H50B0458D, &HFFBB20E8, &H858D56FF
    pvAppendBuffer &HFFFFFF50, &H4073E850, &HC20B0000, &HFF330574, &H3302EB47, &H858D56FF, &HFFFFFF10, &H405BE850, &HC20B0000, &H26A0574, &H3302EB58, &H8BF80BC0, &H85D0BD7C, &H537E74FF, &H70858D57, &H50FFFFFF, &H3E08E8, &H478D5300, &H458D5020, &HFAE85090, &H8D00003D, &H8D50E045, &H8D509045, &HFFFF7085, &HAE850FF, &H53FFFFCA, &HFFBA8CE8, &H10C083FF, &H70858D50, &H50FFFFFF, &H50B0458D, &HFE90858D
    pvAppendBuffer &HE850FFFF, &H3BBF&, &HFEF0858D, &H8D50FFFF, &H8D50B045, &H8D509045, &HFFFF7085, &H63E850FF, &H53FFFFC1, &HFE90858D, &H8D50FFFF, &H5050E045, &H3B3BE8, &H1EE8300, &HFF2B890F, &HE853FFFF, &HFFFFBA35, &H5010C083, &H50E0458D, &H360EE850, &H458D0000, &H858D50E0, &HFFFFFEF0, &HB0458D50, &HC98BE850, &H8D53FFFF, &HE850B045, &HFFFFBA09, &H90BE&, &H50C60300, &H3114E8, &HF8835F00
    pvAppendBuffer &H53137401, &HFFB9F0E8, &H50C603FF, &H50B0458D, &H3EF2E850, &H8D530000, &HFFFF3085, &H458D50FF, &HEAE850B0, &HF7000030, &H40C01BD8, &HC03302EB, &HE58B5B5E, &HCC25D, &H81EC8B55, &H280EC, &H80858D00, &HFFFFFFFD, &HE8500875, &HFFFFF6C6, &H840FC085, &H3CF&, &H758B5653, &HD0858D10, &H56FFFFFE, &HF220E850, &H468DFFFF, &H858D5030, &HFFFFFF60, &HF210E850, &H66AFFFF, &H858D535B
    pvAppendBuffer &HFFFFFED0, &H30D6E850, &HC0850000, &H391850F, &H8D530000, &HFFFF6085, &HC1E850FF, &H85000030, &H7C850FC0, &H53000003, &HFED0858D, &HE850FFFF, &HFFFFB945, &H170BE, &H50C60300, &H3050E8, &H1F88300, &H359850F, &H8D530000, &HFFFF6085, &H22E850FF, &H3FFFFB9, &H32E850C6, &H83000030, &H850F01F8, &H33B&, &HAE85357, &H3FFFFB9, &H858D50C6, &HFFFFFF60, &HC0458D50, &H34DEE850
    pvAppendBuffer &H75FF0000, &H858D0C, &H50FFFFFF, &HFFF179E8, &HB8E3E8FF, &HC603FFFF, &HC0458D50, &H858D50, &H50FFFFFF, &H383DE850, &HCAE80000, &H3FFFFB8, &H458D50C6, &H858D50C0, &HFFFFFED0, &HA0858D50, &H50FFFFFE, &H381EE8, &H858D5300, &HFFFFFD80, &H10858D50, &H50FFFFFE, &H3BF0E8, &H858D5300, &HFFFFFDB0, &H40858D50, &H50FFFFFE, &H3BDCE8, &H82E85300, &H83FFFFB8, &HC603A0C6, &H30858D50
    pvAppendBuffer &H50FFFFFF, &H3BC4E8, &H6AE85300, &H5FFFFB8, &H140&, &H60858D50, &H50FFFFFF, &H3BACE8, &H52E85300, &HBFFFFFB8, &HB0&, &H8D50C703, &HFFFF3085, &H858D50FF, &HFFFFFE10, &HC0458D50, &H3981E850, &H858D0000, &HFFFFFE40, &H10858D50, &H50FFFFFE, &HFF60858D, &H8D50FFFF, &HFFFF3085, &H2FE850FF, &H53FFFFC0, &HFFB80CE8, &H50C703FF, &H50C0458D, &H33E6E850, &H458D0000, &H858D50C0
    pvAppendBuffer &HFFFFFE40, &H10858D50, &H50FFFFFE, &HFFC7ABE8, &HF06583FF, &HB7DFE800, &HC603FFFF, &H8DF44589, &HFFFD8085, &HF84589FF, &HFE10858D, &H4589FFFF, &HA0858DFC, &H53FFFFFE, &H3A69E850, &HF08B0000, &HFF00858D, &H5053FFFF, &H3A5AE8, &H3BF88B00, &H8B0277FE, &HFF778DFE, &H858D56, &H50FFFFFF, &H3D18E8, &H74C20B00, &H43DB3305, &HDB3302EB, &HA0858D56, &H50FFFFFE, &H3D00E8, &H74C20B00
    pvAppendBuffer &H5E026A05, &HF63302EB, &HF30B066A, &H5B90458D, &HB5748B53, &HE85056F0, &H3AB1&, &H30468D53, &H70858D50, &H50FFFFFE, &H3AA0E8, &H458D5300, &H2DE850C0, &H8300002E, &H8D00C465, &H45C7FE77, &H1C0&, &HFF68500, &HE488&, &HC0458D00, &H70858D50, &H50FFFFFE, &H5090458D, &HFFB8C4E8, &H858D56FF, &HFFFFFF00, &H3C8FE850, &HC20B0000, &HFF330574, &H3302EB47, &H858D56FF, &HFFFFFEA0
    pvAppendBuffer &H3C77E850, &HC20B0000, &H26A0574, &H3302EB58, &H8BF80BC0, &H85F0BD7C, &H89840FFF, &H53000000, &H30858D57, &H50FFFFFF, &H3A20E8, &H478D5300, &H858D5030, &HFFFFFF60, &H3A0FE850, &H458D0000, &H858D50C0, &HFFFFFF60, &H30858D50, &H50FFFFFF, &HFFC667E8, &H9EE853FF, &H5FFFFB6, &HB0&, &H30858D50, &H50FFFFFF, &H5090458D, &HFDE0858D, &HE850FFFF, &H37CF&, &HFE70858D, &H8D50FFFF
    pvAppendBuffer &H8D509045, &HFFFF6085, &H858D50FF, &HFFFFFF30, &HBE80E850, &H8D53FFFF, &HFFFDE085, &H458D50FF, &HE85050C0, &H3748&, &HF01EE83, &HFFFF1C89, &H42E853FF, &H5FFFFB6, &HB0&, &HC0458D50, &H19E85050, &H8D000032, &H8D50C045, &HFFFE7085, &H458D50FF, &HE1E85090, &H53FFFFC5, &H5090458D, &HFFB614E8, &H170BEFF, &HC6030000, &H2D1FE850, &H835F0000, &H137401F8, &HB5FBE853, &HC603FFFF
    pvAppendBuffer &H90458D50, &HFDE85050, &H5300003A, &HFED0858D, &H8D50FFFF, &HE8509045, &H2CF5&, &HC01BD8F7, &H3302EB40, &H8B5B5EC0, &HCC25DE5, &HEC8B5500, &H8758B56, &H48D068B, &H485&, &HE8565000, &H2AC9&, &HFFB5B0E8, &H50FF56FF, &HC25D5E08, &H8B550004, &H84D8BEC, &HE8C1C18B, &H7FE18107, &H25FF7F7F, &H1010101, &HC06BC903, &H5DC1331B, &H550004C2, &H91E8EC8B, &HB9FFFFB5, &HFA8C2E
    pvAppendBuffer &H4000E981, &HC10300FA, &H51084D8B, &H1075FF50, &HFF30418D, &H106A0C75, &H20418D50, &HD591E850, &HC25DFFFF, &H8B55000C, &H84D8BEC, &H5010458B, &H10C75FF, &H83513841, &HE8003C51, &HFFFFFFB3, &HCC25D, &H56EC8B55, &H8308758B, &H7501487E, &H20E8560D, &HC7000000, &H24846, &H458B0000, &H40460110, &HC75FF50, &H445683, &HFF81E856, &H5D5EFFFF, &H55000CC2, &H8B56EC8B, &H4E8B0875
    pvAppendBuffer &H74C98530, &H58106A24, &H8D50C12B, &HC1032046, &HE850006A, &HA72&, &H8D0CC483, &H56502046, &H9E8&, &H30668300, &HC25D5E00, &H8B550004, &H10EC83EC, &H56F0458D, &H75FF5057, &HE49FE80C, &H7D8BFFFF, &HF0458D08, &H5610778D, &HF4E85056, &H56FFFFE3, &H57FF5657, &H8B5E5F4C, &H8C25DE5, &HEC8B5500, &H8B565151, &H7E830875, &H6740148, &H2487E83, &HE8560A75, &HFFFFFF7B, &H486683
    pvAppendBuffer &H8D384E8B, &H8B50F845, &HA40F3C46, &HE1C103C8, &HE8515003, &H3A34&, &H458D086A, &HE85650F8, &HFFFFFECF, &H8D404E8B, &H8B50F845, &HA40F4446, &HE1C103C8, &HE8515003, &H3A10&, &H458D086A, &HE85650F8, &HFFFFFEAB, &H8D0C75FF, &HE8501046, &HFFFFE5C2, &H5DE58B5E, &H550008C2, &HEC83EC8B, &H57565310, &H6A087D8B, &H57006A50, &H999E8, &HCC48300, &HC75FF57, &HFFE3E4E8, &H33C033FF
    pvAppendBuffer &H895340C9, &HA20F4847, &H8D5BF38B, &H389F05D, &H89047389, &H5389084B, &HB3EEE80C, &H45F6FFFF, &H9FB902F8, &H7500FA71, &H711EB905, &HE98100FA, &HFA4000, &H4789C103, &H5B5E5F4C, &HC25DE58B, &H8B550008, &H14558BEC, &H83F63356, &H307801EA, &H530C458B, &H57085D8B, &H3C8DD82B, &H10452990, &H333B0C8B, &H13CE03C0, &H830F03C0, &HEA8300D0, &H8BF08B01, &HC891045, &HFC7F8D38, &H5B5FE279
    pvAppendBuffer &H5D5EC68B, &H550010C2, &H5653EC8B, &H8B10758B, &HE28399C6, &H3C8D571F, &H5FFC102, &H1FE681, &H5798000, &HE0CE834E, &HC558B46, &H206ADE8B, &H8BCE2B59, &HF7E8D3C2, &H1BCE8BDB, &H23E2D3DB, &H89C933D8, &H5D8B105D, &H10758B08, &H4BB5401, &HF685C913, &HC9850475, &H448B2C74, &HD23308BB, &HD213C103, &H4489C603, &HD28308BB, &H3C78300, &H1274D285, &H33BB348D, &H8D1601C0, &HC0130476
    pvAppendBuffer &HD285D08B, &H5E5FF175, &HCC25D5B, &HEC8B5500, &H8B30EC83, &H8B531455, &HC38B0C5D, &HFF335756, &H4589C22B, &HEB880FEC, &H8B000001, &HC88BEC55, &HC108458B, &H4D8905E1, &HB8348BFC, &HC75F685, &H20E98347, &HE9FC4D89, &H1BC&, &HC8F6E856, &HD08BFFFF, &H5589CA8B, &H85E6D3D4, &H8D177ED2, &HC33B0147, &H458B107D, &H59206A08, &H548BCA2B, &HEAD304B8, &H5D8BF20B, &HF7C68B20, &H458B1C65
    pvAppendBuffer &HE1C383FC, &H8BD4452B, &H89D803F2, &H5D89F075, &H831F79F4, &H8E0FE0FB, &H174&, &HCB8BDBF7, &HEED3DB33, &H89F07589, &HF685F45D, &H15E840F, &HC38B0000, &H1F25&, &H48057980, &H40E0C883, &H890C4D8B, &HC38BDC45, &H1FE28399, &H558BC203, &H5F8C114, &H458BC82B, &H85CA2BDC, &H217575C0, &H214AF045, &HCA03DC45, &H89E45589, &H45C7E04D, &H1E8&, &HFCF3B00, &HEF8C&, &H8458B00
    pvAppendBuffer &H8D105D8B, &H45898804, &H79D285F8, &HEBC03304, &H93048B03, &H4503E6F7, &H83D0F7F0, &HC93300D2, &H8BF05589, &H203F855, &H4503C913, &H130289E8, &H558BDC4D, &HF86D83E4, &H65834A04, &H4D8900DC, &HE04D8BE8, &HE4558949, &H3BE04D89, &HE9BA7DCF, &H95&, &HE86583, &H89CA034A, &H4D89D855, &HFCF3BD4, &H838C&, &H5B206A00, &H45C7D82B, &H1E4&, &H8458B00, &HE06583, &H8BD05D89
    pvAppendBuffer &H48DDC5D, &HF8458988, &H479D285, &H6EBC033, &H8B10458B, &HE6F79004, &HF08BCB8B, &H83E07503, &HC03300D2, &H8BE05589, &HBE2D3D6, &H4D8BE855, &H3D2F7F8, &H3C01311, &HD083E455, &HE4458900, &H4D8BC18B, &H8B1089D0, &HF0758BD6, &HD304E883, &HD44D8BEA, &H8BE85589, &H894AD855, &H8949F845, &H4D89D855, &H7DCF3BD4, &HF45D8B9F, &H187D83, &H56530A74, &HE81875FF, &HFFFFFD8B, &H8BEC558B
    pvAppendBuffer &H458BFC4D, &HC5D8B08, &H8E0FFA3B, &HFFFFFE29, &H8B0C5D8B, &H7D8B1455, &H85C93308, &H8B247EDB, &HD32B1045, &H8D90348D, &HC0850A04, &HC0330479, &H68B02EB, &H728F0439, &H41087767, &H3B04C683, &H83E47CCB, &H8D000C65, &H45C7FF53, &H108&, &H78D28500, &H10458B39, &HF32BF28B, &H8D147503, &HF685B01C, &HC9330479, &HB8B02EB, &HD1F7C033, &H13970C03, &H84D03C0, &H13970C89, &H834E0C45
    pvAppendBuffer &H83000C65, &HEA8304EB, &H8458901, &H7D83D479, &HC740018, &H16A006A, &HE81875FF, &HFFFFFCE7, &H8B5B5E5F, &H1CC25DE5, &HEC8B5500, &H5328EC83, &H56145D8B, &H32FB8357, &H1B88E0F, &H758B0000, &H99C38B18, &HF88BC22B, &HD156C38B, &H75FF57FF, &H89C72B10, &H75FFF07D, &HFC45890C, &HE80875FF, &HFFFFFFC5, &H5610458B, &H56FC758B, &H8BF8148D, &H89520C45, &HC8DD855, &H8458BB8, &HDC4D8951
    pvAppendBuffer &H50B8048D, &HE8E44589, &HFFFFFF9D, &H8D184D8B, &HF6330146, &H148D046A, &H47A8D81, &H55893289, &H4518DF4, &H55893789, &H8B3289EC, &H7D89F055, &H5F3189E0, &H467ED285, &HC22BC003, &H8981048D, &H458BE845, &HC22B40FC, &H8B81048D, &H45890C4D, &H8458BF8, &H5589C12B, &HE8558B0C, &H8B084589, &H48BF85D, &HF87D0108, &H18B0389, &H5D8BCF03, &H3028914, &HC6D83D7, &H8458B01, &H75FFE175
    pvAppendBuffer &HEC458BFC, &HE475FF50, &HFBB4E850, &H4D8BFFFF, &HFC75FF18, &H458B0189, &H75FF50E0, &H9FE850DC, &H8BFFFFFB, &H558BF44D, &H18942FC, &H8D184D8B, &H4589D104, &HC1C28B0C, &HC10304E0, &H75FF5250, &HF475FF0C, &HFEDFE851, &H4D8BFFFF, &HF0558B18, &H8908418D, &H45890C71, &H8D3089DC, &H71891204, &H89318904, &HC0850845, &H458B1E7E, &H105D8BFC, &H8BC22B40, &HC8D0855, &HB3048BC1, &H3018946
    pvAppendBuffer &H7CF23BCF, &H145D8BF4, &H8DFC758B, &H8B503604, &HFF50DC45, &HE850D875, &HFFFFFB26, &H89EC4D8B, &H1468D01, &H8D184D8B, &H458B0034, &H5150560C, &H1F2E850, &H4D8B0000, &H418D56FC, &H8BD82B01, &HDB031045, &H48DD92B, &H75FF5098, &HEFE8500C, &H8BFFFFFA, &HFF685F0, &H8784&, &H10558B00, &H8DFCC283, &HC0339A14, &HC0133201, &HF08BD72B, &HF275F685, &H558B6EEB, &H1B0C8D10, &H67EC985
    pvAppendBuffer &HFA8BC033, &H458BABF3, &H980C8D08, &H5476C83B, &H8D0C758B, &HC283DA14, &H89046AFC, &H348D1055, &H1475899E, &H1865835F, &H8BCF2B00, &HC753BDA, &H18B2176, &H26F7F72B, &H83184503, &H30100D2, &H2B00D283, &H185589DF, &H770C753B, &H8458BE5, &H8B10558B, &HD72B1875, &H758B3389, &H10558914, &HC177C83B, &H8B5B5E5F, &H14C25DE5, &HEC8B5500, &H8B535151, &H5756145D, &HF32FB83, &HA18E&
    pvAppendBuffer &HC7D8B00, &H758BC38B, &HC22B9908, &HC88BD38B, &HD118458B, &H89D12BF9, &H5589FC4D, &HD81C8DF8, &H48D5253, &H48D50C8, &H48D508F, &H76E8508E, &H8BFFFFFD, &H458BFC4D, &H8D515318, &H8B508804, &H48DF845, &HE8565087, &HFFFFFFA1, &HFC75FF53, &H53185D8B, &HF87D8B57, &H50BE048D, &HFFFF8CE8, &HFC758BFF, &H1B7EFF85, &H8D10458B, &H48DB00C, &H83148D77, &H528D028B, &H8D018904, &HEF830449
    pvAppendBuffer &H56F17501, &HB3048D53, &HB3E85350, &H8BFFFFF9, &HFF561445, &H48D1075, &HE8535083, &HFFFFF9A2, &HDB857DEB, &H7D8B097E, &H33CB8B10, &H8BABF3C0, &H7D8B0845, &H980C8D10, &H899F348D, &HC83B1475, &H458B5D76, &H98048D0C, &H83085D8B, &H4589FCC0, &H106583FC, &H4E98300, &H186583, &H890C7589, &HF73BF845, &HDE8B2F76, &H68BF08B, &HF704EB83, &HFC768D21, &HD2830303, &H10450300, &H55130389
    pvAppendBuffer &H18658318, &H10558900, &HDE77DF3B, &H8B14758B, &H458B085D, &H4EE83FC, &H3B147589, &H5FB277CB, &HE58B5B5E, &H14C25D, &H51EC8B55, &H8314558B, &H8300FC65, &H45C701EA, &H114&, &H8B397800, &H56530845, &H570C758B, &H8D107D8B, &HF02B901C, &HC8BF82B, &HF7C0331E, &H130B03D1, &H144D03C0, &H8D1F0C89, &H4513FC5B, &HFC6583FC, &H1EA8300, &H79144589, &H5B5E5FDD, &HC25DE58B, &H8B550010
    pvAppendBuffer &H80EC81EC, &H56000000, &H570C758B, &H8D59206A, &HA5F3807D, &HFDBE&, &H80458D00, &H88E85050, &H83000021, &H127402FE, &H7404FE83, &HC75FF0D, &H5080458D, &HE7FE850, &HEE830000, &H8BDA7901, &H758D087D, &H59206A80, &H5E5FA5F3, &HC25DE58B, &H8B550008, &H575653EC, &HE80875FF, &HFFFFF672, &HE853D88B, &HFFFFF66A, &HE852D08B, &HFFFFF662, &H7D33F88B, &H8BF78B08, &HC1C333C7, &HF23308CF
    pvAppendBuffer &H8B08C0C1, &H10C9C1CE, &HC733C133, &H335FC633, &H84533C3, &HC25D5B5E, &H8B550004, &H758B56EC, &HE836FF08, &HFFFFFFAA, &H890476FF, &HFFA0E806, &H76FFFFFF, &H4468908, &HFFFF95E8, &HC76FFFF, &HE8084689, &HFFFFFF8A, &H5E0C4689, &H4C25D, &H53EC8B55, &H56085D8B, &H7BB60F57, &H43B60F07, &H73B60F02, &H53B60F0B, &H8E7C10F, &HB60FF80B, &HB60F034B, &HE7C10D43, &HC1F80B08, &HB60F08E6
    pvAppendBuffer &HE7C10843, &HC1F80B08, &HB60F08E2, &HF00B0643, &HF08E1C1, &HC10143B6, &HF00B08E6, &HC43B60F, &HB08E6C1, &H43B60FF0, &HFD00B0A, &HC10543B6, &HD00B08E2, &HC103B60F, &HD00B08E2, &HE43B60F, &H5389C80B, &H43B60F0C, &H8E1C109, &H7389C80B, &H43B60F08, &H47B8904, &H5F08E1C1, &H895EC80B, &HC25D5B0B, &H8B550004, &HE85756EC, &HFFFFAB09, &HBF08758B, &H693&, &HFF50C703, &H20D3E836
    pvAppendBuffer &H6890000, &HFFAAF0E8, &H50C703FF, &HE80476FF, &H20C1&, &HE8044689, &HFFFFAADD, &HFF50C703, &HAEE80876, &H89000020, &HCAE80846, &H3FFFFAA, &H76FF50C7, &H209BE80C, &H895F0000, &H5D5E0C46, &H550004C2, &H7D83EC8B, &H1574000C, &HC75FF56, &H6A08758B, &H2FE85600, &H8A000000, &HCC48306, &H8C25D5E, &HEC8B5500, &H8B10558B, &H8B560845, &H74D285F0, &H7D8B5712, &H8AF82B0C, &HE88370C
    pvAppendBuffer &H1EA8346, &H5E5FF575, &H8B55C35D, &H104D8BEC, &H1F74C985, &HC45B60F, &H69F18B56, &H10101C0, &H7D8B5701, &H2E9C108, &HCE8BABF3, &HF303E183, &H8B5E5FAA, &HC35D0845, &H56EC8B55, &H5608758B, &HFFF48DE8, &H8BD08BFF, &HC1D633CE, &HC2C110C9, &H8CEC108, &HD633D133, &H5D5EC233, &H550004C2, &H8B56EC8B, &H36FF0875, &HFFFFCBE8, &H476FFFF, &HC1E80689, &HFFFFFFFF, &H46890876, &HFFB6E804
    pvAppendBuffer &H76FFFFFF, &H846890C, &HFFFFABE8, &HC4689FF, &H4C25D5E, &HEC8B5500, &H8340EC83, &H3300C465, &HE44521C0, &H6A575653, &HDB335906, &H6AC87D8D, &H5D894306, &H59ABF3C0, &H7D8D046A, &HE05D89E8, &H575FABF3, &H50C0458D, &HFFA9ACE8, &H10C083FF, &HC0458D50, &H200DE850, &H8D570000, &HE850C045, &H2C43&, &HEBFF708D, &HE0458D26, &H2AABE850, &H8D560000, &HE850C045, &H2F01&, &HE74C20B
    pvAppendBuffer &H875FF57, &H50E0458D, &H2A62E850, &H8D4E0000, &H5057E045, &HD177F33B, &HE80875FF, &H2CAD&, &H8B5B5E5F, &H4C25DE5, &HEC8B5500, &H8360EC83, &H3300A465, &HD44521C0, &H6A575653, &HDB33590A, &H6AA87D8D, &H5D89430A, &H59ABF3A0, &H7D8D066A, &HD05D89D8, &H575FABF3, &H50A0458D, &HFFA918E8, &HB005FF, &H8D500000, &HE850A045, &H1F77&, &HA0458D57, &H2BADE850, &H708D0000, &H8D26EBFF
    pvAppendBuffer &HE850D045, &H2A15&, &HA0458D56, &H2E6BE850, &HC20B0000, &HFF570E74, &H458D0875, &HE85050D0, &H29CC&, &HD0458D4E, &HF33B5057, &H75FFD177, &H2C17E808, &H5E5F0000, &H5DE58B5B, &H550004C2, &HEC83EC8B, &H57565314, &HE80C75FF, &HFFFFDFFF, &H890875FF, &HF4E8FC45, &H8BFFFFDF, &HA897E8F0, &H9405FFFF, &H50000007, &HFFDFE2E8, &H84589FF, &HFFA884E8, &H79805FF, &HE8500000, &HFFFFDFCF
    pvAppendBuffer &HF88BDB33, &HF85D8943, &HE8EC5D89, &HFFFFA869, &HA6E9&, &HA85FE800, &H9405FFFF, &H50000007, &HBC91E856, &HC085FFFF, &H106840F, &H36FF0000, &HC1FE8, &HF4458900, &HFFFC458B, &HC12E830, &H89500000, &H458BF045, &HFF5650F4, &HE2E8FC75, &H8BFFFFB8, &H1939F44D, &H18B0F76, &H813C83, &H89480775, &H77C33B01, &HF04D8BF1, &HF761939, &H3C83018B, &H7750081, &H3B018948, &HFFF177C3
    pvAppendBuffer &H26E8FC75, &H8BFFFFF2, &H7589F445, &H8758BFC, &H75FF5756, &HF44589F0, &HE8087D89, &HFFFFBA16, &H8BEC5DF7, &H2E856F8, &HFFFFFFF2, &HFAE8F075, &HE8FFFFF1, &HFFFFA7C1, &H5F4758B, &H798&, &HF0E85650, &H85FFFFBB, &H46850FC0, &H56FFFFFF, &HFFF1D8E8, &HFC75FFFF, &HFFF1D0E8, &H875FFFF, &HFFF1C8E8, &HEC7D83FF, &HBE8D0F00, &H8B000000, &H30FF0C45, &HB5BE8, &H33F08B00, &H89C033C9
    pvAppendBuffer &H3940EC75, &H988C0F06, &H8B000000, &H568D0C45, &H89C72B04, &H7529FC7D, &HF44589FC, &H3B0C758B, &HEC758B1E, &H458B2E7F, &HF44503FC, &H8910048B, &H24EBF045, &HF173E856, &H75FFFFFF, &HF16BE8FC, &H75FFFFFF, &HF163E808, &HE857FFFF, &HFFFFF15D, &H5BEBC033, &HF06583, &HB7F1F3B, &H8BFC458B, &H45891004, &H8304EB08, &H8B000865, &H452BF045, &H855F708, &H289C12B, &H874C985, &H1B08453B
    pvAppendBuffer &H7EB41C9, &H1B084539, &H85D9F7C9, &HF8458BC0, &HC38B0574, &H43F84589, &H3B04C283, &H798E0F1E, &H57FFFFFF, &H2E80689, &H8BFFFFF1, &H5FC78BFE, &HE58B5B5E, &H8C25D, &H83EC8B55, &H56531CEC, &H107D8B57, &HDE8B378B, &H8902E3C1, &HA6E8E85D, &H53FFFFA6, &HD08B10FF, &H5589C933, &H7EF68510, &H2B078B0F, &H87048BC1, &H418A0489, &HF17CCE3B, &H8B087D8B, &H78B0C4D, &H276013B, &H198BCF8B
    pvAppendBuffer &H3B1B048D, &H8B0A7FC6, &HC22B99C6, &HFBD1D88B, &HC1C38B43, &H458902E0, &HA65BE8E4, &HCB8BFFFF, &H5102E1C1, &HD38B10FF, &H2BFC4589, &H7ED28517, &HFC7D8B0C, &HC033CA8B, &H7D8BABF3, &H33078B08, &H7EC085C9, &HFC7D8B1A, &H8B97148D, &HC12B087D, &H87048B41, &H528D0289, &H3B078B04, &HE8EF7CC8, &HFFFFA615, &HE1C1CB8B, &H10FF5102, &H8B0C558B, &H89F88BCB, &HA2BF87D, &H85084D89, &H33077EC9
    pvAppendBuffer &H8BABF3C0, &H28B084D, &HC085FF33, &H558B1A7E, &H8A0C8DF8, &H2B0C558B, &H48B47C7, &H8D018982, &H28B0449, &HEF7CF83B, &HE7C1FB8B, &HEC7D8903, &HFFA5C4E8, &H10FF57FF, &H8458953, &H96FE8, &HC1F88B00, &H7D8902E7, &HA5ABE8F0, &HFF57FFFF, &H107D8B10, &H8B0C4589, &HE9E8573F, &H89FFFFBB, &HC085F445, &HC88B1874, &HFE83E7D3, &H6A0F7E01, &HC82B5920, &H8B10458B, &HE8D30440, &H75FFF80B
    pvAppendBuffer &H75FF530C, &HF875FF08, &HE8FC75FF, &HFFFFF519, &H3F475FF, &H6E857DB, &H50000010, &HFF56006A, &HFF531075, &H62E80875, &H3BFFFFF2, &H8B027CF3, &H1DE856F3, &H33000009, &H85F88BD2, &H8B197EF6, &HDE2B0845, &H8B981C8D, &H2B038B0F, &H5B8D42CA, &H8F048904, &HEF7CD63B, &H76013F83, &H83078B10, &H7500873C, &H7894808, &H7701F883, &HF075FFF0, &H530C5D8B, &H1A14E8, &HA4FBE800, &HFF53FFFF
    pvAppendBuffer &H75FF0850, &H85D8BEC, &H19FFE853, &HE6E80000, &H53FFFFA4, &HFF0850FF, &H5D8BE875, &HEAE85310, &HE8000019, &HFFFFA4D1, &H850FF53, &H8BE4758B, &H5356FC5D, &H19D4E8, &HA4BBE800, &HFF53FFFF, &H5D8B0850, &HE85356F8, &H19C1&, &HFFA4A8E8, &H50FF53FF, &H5FC78B08, &HE58B5B5E, &HCC25D, &H83EC8B55, &H8B532CEC, &H438D105D, &H100F604, &H75E04589, &H75FF5311, &H875FF0C, &H36AE8
    pvAppendBuffer &H35EE900, &H57560000, &H875FF53, &HFFB657E8, &H8B1B8BFF, &H89CB8BF0, &HE1C1DC5D, &HD1E85105, &H8BFFFFBA, &H75FF57F8, &HFB91E810, &H75FFFFFF, &H8458910, &H7DE85657, &H56FFFFFD, &HE8F04589, &HFFFFEE69, &H571075FF, &HFFB61BE8, &H458957FF, &HEE57E8FC, &HFB8BFFFF, &H8902E7C1, &H16E8D87D, &H57FFFFA4, &H458910FF, &H7EDB85EC, &HE04D8B19, &H3FC578D, &H8BF38BD0, &H4498D01, &H528D0289
    pvAppendBuffer &H1EE83FC, &HEEE8F175, &H57FFFFA3, &HF08B10FF, &H7589C933, &H7EDB85F4, &H8558B2D, &H83FCC783, &HF70304C2, &H3B087D8B, &H8B047D0F, &H3302EB02, &H410689C0, &H8304C283, &HCB3B04EE, &H758BE97C, &HC1FB8BF4, &H458B02E7, &HDEE85008, &HE8FFFFED, &HFFFFA3A5, &H8B10FF57, &HE85589D0, &HD7EDB85, &HCB8BC033, &HABF3FA8B, &HE7C1FB8B, &H56565302, &HF6B2E852, &HC033FFFF, &H2D7EDB85, &H8BE8558B
    pvAppendBuffer &HC283F04D, &H4C183FC, &H7D8BD703, &H7D073BF0, &HEB318B04, &H89F63302, &HC1834032, &H4EA8304, &HE97CC33B, &HE7C1FB8B, &HF04D8B02, &HED7BE851, &HF38BFFFF, &H8903E6C1, &H3AE8E075, &H56FFFFA3, &HF08B10FF, &HE8087589, &HFFFFA32D, &HE1C1CB8B, &H10FF5103, &H4589C933, &H7EDB85F8, &HFC7D8B2C, &HE0C1C38B, &HFCC08303, &H578DF003, &H7D0F3B04, &HEB028B04, &H89C03302, &HC2834106, &H4EE8304
    pvAppendBuffer &HE97CCB3B, &HE7C1FB8B, &HFC75FF02, &HFFED1CE8, &H99E853FF, &H6B000006, &HF00303F3, &H8902E6C1, &HD2E8D475, &H56FFFFA2, &H4D8B10FF, &H89D2330C, &H1F6AFC45, &H8BF05589, &HE4458901, &H7EC0855E, &H8DD88B31, &HC033993C, &HD340CE8B, &H750785E0, &H1EE8310, &H1F6A0779, &H4EF8342, &H7CD33B5E, &HDC5D8BE5, &H458BFB8B, &HC4D8BE4, &HC1F05589, &HD03B02E7, &H978D0F, &HF6850000, &H80880F
    pvAppendBuffer &H4D8B0000, &HFC75FF08, &H530F048D, &H50F875FF, &HF213E850, &HFF53FFFF, &H75FFFC75, &HEC75FFF4, &HE8F875FF, &H3E6&, &H8B0C458B, &H33108BCE, &HF0552BC0, &H8BE0D340, &H4850C4D, &HFF2C7491, &H458BFC75, &H75FF53F8, &HFFC70308, &HE850E875, &HFFFFF1D5, &HFC75FF53, &HFFF475FF, &H75FFEC75, &H3A8E808, &H4D8B0000, &H8B0CEB08, &H4D8B0845, &H84D89F8, &H83F84589, &H897901EE, &H8BF0558B
    pvAppendBuffer &H6A420C4D, &HF055891F, &HF113B5E, &HFFFF698C, &H75FF53FF, &HF475FFFC, &HFFEC75FF, &H6BE80875, &H8B000003, &H30FF1045, &H5A7E8, &H8BD23300, &H7EDB85F0, &H8458B1E, &H4589C703, &H8BF88B0C, &H2B078B0E, &H7F8D42CA, &H8E048904, &HEF7CD33B, &H83D87D8B, &H1076013E, &H3C83068B, &H8750086, &H83068948, &HF07701F8, &H8BD475FF, &HE853FC5D, &H1699&, &HFFA180E8, &H50FF53FF, &HE075FF08
    pvAppendBuffer &H53085D8B, &H1684E8, &HA16BE800, &HFF53FFFF, &H75FF0850, &HF85D8BE0, &H166FE853, &H56E80000, &H53FFFFA1, &H8B0850FF, &H5357F45D, &H165CE8, &HA143E800, &HFF53FFFF, &H5D8B0850, &HE85357EC, &H1649&, &HFFA130E8, &H50FF53FF, &HE85D8B08, &H36E85357, &HE8000016, &HFFFFA11D, &H850FF53, &H5EC68B5F, &H5DE58B5B, &H55000CC2, &HEC83EC8B, &H8B56532C, &H56571075, &HE80875FF, &HFFFFB2E8
    pvAppendBuffer &HFB8B1E8B, &H8902E7C1, &H5D89E045, &HD47D89E4, &HFFA0E4E8, &H10FF57FF, &HC933D08B, &H85F85589, &H8B0F7EDB, &H8BC12B06, &H4898604, &HCB3B418A, &HC2E8F17C, &H57FFFFA0, &H758B10FF, &H8BD38BE0, &HEC7D89F8, &HD285162B, &HCA8B097E, &HABF3C033, &H8BEC7D8B, &H85C93306, &H8D147EC0, &HC12B9714, &H86048B41, &H528D0289, &H3B068B04, &H8BEF7CC8, &H3E7C1FB, &HE8DC7D89, &HFFFFA07D, &H8B10FF57
    pvAppendBuffer &HF47589F0, &HFFA070E8, &H10FF57FF, &H8D084589, &HC0851B04, &HC88B0D7E, &HC033FE8B, &HFB8BABF3, &H5303E7C1, &HFC3744C7, &H1&, &H3FFE8, &HC1F08B00, &H758902E6, &HA03BE8D8, &HFF56FFFF, &HC4D8B10, &H4589F633, &H891F6AF0, &H18BFC75, &H7EC0855F, &H81148D26, &HC033D98B, &HD340CF8B, &H750285E0, &H1EF8310, &H1F6A0779, &H4EA8346, &H7C333B5F, &HE45D8BE5, &H8BFC7589, &H368BF875
    pvAppendBuffer &HB642E856, &H4589FFFF, &H74C085E8, &HD3C88B18, &H1FB83E6, &H206A0F7E, &H8BC82B59, &H408BF845, &HBE8D304, &H76E856F0, &H8B00000A, &H45890C4D, &HFC458BE4, &H94E9&, &HFFF8500, &H8588&, &HF4758B00, &H8DF075FF, &HFF539E04, &H50500875, &HFFEF54E8, &HE875FFFF, &HFF1B048D, &H6AE475, &HF875FF53, &H875FF50, &HFFECA0E8, &HC458BFF, &H108BCF8B, &H552BC033, &HE0D340FC, &H850C4D8B
    pvAppendBuffer &H2F749104, &H8BF075FF, &H56530845, &H8DEC75FF, &HE8509804, &HFFFFEF11, &H8DE875FF, &H75FF1B04, &H53006AE4, &H50F875FF, &HEC5FE856, &H4D8BFFFF, &H8B08EB0C, &H8758BC6, &H83084589, &H847901EF, &H89FC458B, &H6A40F475, &HFC45891F, &HF013B5F, &HFFFF648C, &H10458BFF, &HF5E830FF, &H33000002, &H85F08BD2, &H8B177EDB, &H3C8DF445, &H8B0E8B98, &H42CA2B07, &H89047F8D, &HD33B8E04, &H3E83EF7C
    pvAppendBuffer &H8B107601, &H863C8306, &H48087500, &HF8830689, &H8BF07701, &H5D8BDC7D, &HE85357F4, &H13ED&, &HFF9ED4E8, &H50FF53FF, &HD875FF08, &H53F05D8B, &H13D8E8, &H9EBFE800, &HFF53FFFF, &H5D8B0850, &HE8535708, &H13C5&, &HFF9EACE8, &H50FF53FF, &HD45D8B08, &H53F87D8B, &H13AFE857, &H96E80000, &H57FFFF9E, &H530850FF, &H53EC5D8B, &H139CE8, &H9E83E800, &HFF53FFFF, &H458B0850, &HAAE850E0
    pvAppendBuffer &H5FFFFFE8, &H5B5EC68B, &HC25DE58B, &H8B55000C, &H8458BEC, &H145D8B53, &H7D8B5756, &HCF76B18, &H89B8048D, &HF3031445, &HFF535756, &HE8501075, &HFFFFF039, &H18758B56, &H56BB3C8D, &HC75FF57, &HEDE3E853, &H5D8BFFFF, &H36048D08, &H53575350, &HFFEA6DE8, &H14558BFF, &H4589C933, &H85F98B10, &H8B167EF6, &H289BB04, &H8904528D, &H3B47BB0C, &H8BF07CFE, &H458B1455, &H75C08510, &H7EF6852A
    pvAppendBuffer &HC5D8B26, &H78BFA8B, &H758B043B, &HC7834108, &H7CCE3B04, &H7DCE3BF1, &H87D8B0E, &H8B31048D, &H43B8704, &H560B768B, &HC75FF52, &HF0F6E852, &H5E5FFFFF, &H14C25D5B, &HEC8B5500, &H108EC81, &HA5830000, &HFFFFFEF8, &HFCA58300, &HFFFFFE, &H560C458B, &H593C6A57, &HFEF8B58D, &H45C7FFFF, &H10F8&, &HBD8D00, &HF3FFFFFF, &HF8B58DA5, &H8BFFFFFE, &HFC7589CE, &H4589C12B, &HC8B530C
    pvAppendBuffer &H8BFE8B30, &H33043044, &H10758BDB, &H89F44D89, &H5150F045, &H4DE74FF, &HE8DE34FF, &HFFFFAAC1, &H4D8B0701, &H45711F4, &HF0458B43, &H83087F8D, &HDE7210FB, &H8BFC758B, &HC6830C45, &HF86D8308, &HFC758901, &HF633B875, &H6A006A5B, &HF5B4FF26, &HFFFFFF7C, &H78F5B4FF, &HE8FFFFFF, &HFFFFAA81, &HF8F58401, &H11FFFFFE, &HFEFCF594, &H8346FFFF, &HD5720FFE, &H8D087D8B, &HFFFEF8B5, &H59206AFF
    pvAppendBuffer &HF30875FF, &HB395E8A5, &H75FFFFFF, &HB38DE808, &H5E5FFFFF, &HC25DE58B, &H8B55000C, &H10EC83EC, &H33575653, &H75FF53DB, &H75FF530C, &HAA2FE814, &HFF53FFFF, &H45890C75, &H53F28BF0, &HE81875FF, &HFFFFAA1D, &H1075FF53, &H8BF44589, &H75FF53FA, &HAA0BE818, &HFF53FFFF, &H45891075, &H75FF53FC, &HF8558914, &HFFA9F8E8, &H8BD88BFF, &HDE03F445, &H135E006A, &H13D803D6, &H77D73BD7, &H3B04720D
    pvAppendBuffer &H10773D8, &H5583FC75, &H458B01F8, &HBC93308, &HDE0BF04D, &H8895E5F, &H5503C933, &H45889FC, &H89F84D13, &H48890850, &HE58B5B0C, &H14C25D, &H8BEC8B55, &H3356084D, &H8B0DEBF6, &HC22B99C1, &HC82BF8D1, &H8E348D41, &H7F32F983, &H5EC68BEE, &H4C25D, &H53EC8B55, &H56085D8B, &H9D348D57, &H4&, &HFF9C10E8, &H10FF56FF, &H6AF88B56, &H93E85700, &H83FFFFF1, &H1F890CC4, &H5E5FC78B
    pvAppendBuffer &H4C25D5B, &HEC8B5500, &H5330EC83, &H56085D8B, &HFF066A57, &HE8530C75, &H1F31&, &H206A066A, &H8D0C75FF, &HE850D045, &H135B&, &HF08B066A, &H8D084B8D, &HFA8BD045, &H83515150, &H24E838C3, &H3000012, &HFF066AC6, &H3890C75, &H458BD713, &H10C08308, &H50045389, &H1209E850, &H4D8B0000, &H89066A08, &H458D4041, &H515150D0, &HE8445189, &H2094&, &H3084D8B, &H8BFA13F0, &HD62B3051
    pvAppendBuffer &H1B34718B, &H34713BF7, &H5771D72, &H7630513B, &HFFCF8316, &H5B8D03EB, &H113B0108, &H38B047B, &H3B044323, &H5FEF74C7, &H5E347189, &H5B305189, &HC25DE58B, &H8B550008, &H8EC81EC, &H53000001, &H75FF5756, &H78858D0C, &H50FFFFFF, &HA1AE8, &H78858D00, &H50FFFFFF, &HFFB1C2E8, &H78858DFF, &H50FFFFFF, &HFFB1B6E8, &H78858DFF, &H50FFFFFF, &HFFB1AAE8, &HF89D8DFF, &HC7FFFFFE, &H20C45
    pvAppendBuffer &HF6330000, &HFF788D8B, &H858BFFFF, &HFFFFFF7C, &HFFEDE981, &H86A0000, &H8D89C61B, &HFFFFFEF8, &HFEFC8589, &H8B5FFFFF, &H8BF83B54, &H8BFC3B44, &HFF783D8C, &H5589FFFF, &HC2AC0FF8, &H3D848B10, &HFFFFFF7C, &H8901E283, &H2BFC3B74, &H81C61BCA, &HFFFFE9, &H3D8C8900, &HFFFFFEF8, &H8489C61B, &HFFFEFC3D, &H45B70FFF, &H3B4489F8, &H8C783F8, &H7278FF83, &H688D8BB2, &H8BFFFFFF, &HFFFF6C85
    pvAppendBuffer &HF0558BFF, &H10C1AC0F, &H6885B70F, &H83FFFFFF, &H858901E1, &HFFFFFF68, &HB589D12B, &HFFFFFF6C, &H1BF44D8B, &HFFEA81CE, &H8900007F, &HFFFF7095, &H33CE1BFF, &H748D89C0, &H40FFFFFF, &H10CAAC0F, &HC101E283, &HC22B10F9, &HF8858D50, &H50FFFFFE, &HFF78858D, &HE850FFFF, &H8B3&, &H10C6D83, &HFF1E850F, &H558BFFFF, &HF5848A08, &HFFFFFF78, &H78F58C8B, &H88FFFFFF, &H848B7204, &HFFFF7CF5
    pvAppendBuffer &HC1AC0FFF, &H8F8C108, &H1724C88, &H10FE8346, &H5E5FD772, &H5DE58B5B, &H550008C2, &H4D8BEC8B, &H56D23308, &H570C758B, &HF12B116A, &HE048B5F, &HD0030103, &HC1C2B60F, &H18908EA, &H8304498D, &HE97501EF, &HC25D5E5F, &H8B550008, &H75FF56EC, &H8758B0C, &HFFC1E856, &H468DFFFF, &HE8565044, &H115&, &H8C25D5E, &HEC8B5500, &H5344EC83, &H56085D8B, &H59116A57, &H7D8DF38B, &HE8A5F3BC
    pvAppendBuffer &HFFFF9975, &H54405, &H458D5000, &H88E850BC, &H8BFFFFFF, &HD0F7FC45, &H8025&, &H5E116A00, &HF7FF508D, &H1FEAC1D0, &H231FE8C1, &HBC458DD0, &HC32BD2F7, &H8D084589, &HD7F7017A, &H8D180C8B, &H3230142, &HC80BCF23, &H8908458B, &H45B8D0B, &H7501EE83, &H5B5E5FE7, &HC25DE58B, &H8B550004, &H44EC83EC, &H56BC458D, &HF633446A, &H97E85056, &H8BFFFFEE, &HC483084D, &HA8918B0C, &H85000000
    pvAppendBuffer &HF1174D2, &H983184B6, &H89000000, &H46BCB544, &HEF72F23B, &HC7BC458D, &H1BC9544, &H50000000, &HFF24E851, &H8B5EFFFF, &H4C25DE5, &HEC8B5500, &H56084D8B, &H8B57F633, &H3FE8BD6, &HB60FB914, &H8EAC1C2, &H47B90489, &H7C10FF83, &H405103EE, &HEAC1C28B, &H3E08302, &H8905D26B, &H14034041, &HC2B60FB1, &H8908EAC1, &H8346B104, &HEE7C10FE, &H5F405101, &H4C25D5E, &HEC8B5500, &H534CEC83
    pvAppendBuffer &H8D0C5D8B, &HD233B445, &H5756D82B, &H33FC5D89, &H85C933FF, &H8D1E78D2, &H5D8B9304, &HB4758D08, &H48BF003, &H6AF0F8B, &H3FC768D, &HCA3B41F8, &H5D8BF07E, &H1728DFC, &H8BF87589, &H11FE83CE, &H5D8B2D7D, &H2BC28B08, &HC758BC6, &H8D44C683, &H48B8634, &H6AF0F8B, &H69FC768D, &H140C0, &H41F80300, &H7C11F983, &HF8758BE9, &H89FC5D8B, &H8BB4957C, &H11FA83D6, &H458D957C, &H2AE850B4
    pvAppendBuffer &H8BFFFFFF, &H758D087D, &H59116AB4, &H5E5FA5F3, &H5DE58B5B, &H550008C2, &H558BEC8B, &H44EC830C, &HB60FC933, &H44891104, &H8341BC8D, &HF27C10F9, &HC7BC458D, &H1FC45, &HFF500000, &H7E80875, &H8BFFFFFE, &H8C25DE5, &HEC8B5500, &H178EC81, &H56530000, &H8DC03357, &HDB33B17D, &HABB05D88, &H75FF0C6A, &H66ABAB0C, &H458DAAAB, &HF2E850B4, &H83FFFFEC, &H5D880CC4, &H8DC033D0, &H76AD17D
    pvAppendBuffer &H6AABF359, &HAAAB6604, &H50B0458D, &H75FF206A, &H34858D08, &H50FFFFFF, &HFFBEE3E8, &H8D206AFF, &H5050D045, &HFF34858D, &HE850FFFF, &HFFFFB9B3, &H50E0458D, &H50D0458D, &HFE88858D, &HE850FFFF, &HFFFFC97A, &H3359086A, &HD07D8DC0, &H458AABF3, &H8D206AD0, &H5050D045, &HFF34858D, &HE850FFFF, &HFFFFB97F, &H7D8DC033, &H59086AD0, &HF31475FF, &HD0458AAB, &HFFF17D8D, &HC0331075, &HABF05D88
    pvAppendBuffer &HAB66ABAB, &H88858DAA, &H50FFFFFE, &HFFC9EDE8, &H14458BFF, &HE083D8F7, &H458D500F, &H858D50F0, &HFFFFFE88, &HC9D4E850, &H758BFFFF, &H8BC0331C, &H8940187D, &H39560C45, &H16752445, &H8D2075FF, &HFFFF3485, &HE85057FF, &HFFFFB917, &H2075FF56, &H8D5701EB, &HFFFE8885, &H9FE850FF, &H8BFFFFC9, &H83D8F7C6, &H8D500FE0, &H8D50F045, &HFFFE8885, &H87E850FF, &H8DFFFFC9, &H5350F045, &HE81475FF
    pvAppendBuffer &H1CA1&, &H50F8458D, &H96E85653, &H6A00001C, &H8D535B10, &H8D50F045, &HFFFE8885, &H5BE850FF, &H83FFFFC9, &H7501247D, &H2875FF2C, &HFE88858D, &HE850FFFF, &HFFFFC81B, &H858D7C6A, &HFFFFFF34, &HE850006A, &HFFFFEBC2, &HFF34858A, &HC483FFFF, &HEBC0330C, &HC0458D73, &H88858D50, &H50FFFFFE, &HFFC7EEE8, &H287D8BFF, &H8BC04D8D, &H2BD232C1, &HF048AF8, &HD00A0132, &H1EB8341, &H7D8BF375
    pvAppendBuffer &H75FF5618, &H75D28420, &H858D5712, &HFFFFFF34, &HB84DE850, &H5D21FFFF, &HE805EB0C, &HFFFFEB23, &H858D7C6A, &HFFFFFF34, &HE850006A, &HFFFFEB5A, &HFF348D8A, &H7D8DFFFF, &HCC483C0, &HABABC033, &H4D8AABAB, &HC458BC0, &H8B5B5E5F, &H24C25DE5, &HEC8B5500, &HF08558B, &HB60F02B6, &HE0C1014A, &HFC10B08, &HC1024AB6, &HC10B08E0, &H34AB60F, &HB08E0C1, &H4C25DC1, &HEC8B5500, &HF08558B
    pvAppendBuffer &HF0342B6, &HC1024AB6, &HC10B08E0, &H14AB60F, &HB08E0C1, &HAB60FC1, &HB08E0C1, &H4C25DC1, &HEC8B5500, &H85D8B53, &HCB8BD233, &H4110E9C1, &H6A5756, &HFFFF818D, &HF1F77FFF, &HE6C1F08B, &HF7C68B10, &H3C88BE3, &H83D1F7CE, &HC03300D2, &HF701C183, &H3C013D2, &HC1E6F7C2, &HFA8B1FE8, &HF80BFF03, &HE3F7C78B, &HCA8BF08B, &HBAF703, &H58800000, &HCA3BC813, &HD3F71872, &HF303C033
    pvAppendBuffer &HC683C013, &HD08301, &H4FC80349, &HEC73CA3B, &HD23319EB, &HD013F303, &H334707EB, &H13F303C9, &H81D103C8, &HFA&, &H8BEF7280, &H5B5E5FC7, &H4C25D, &H8BEC8B55, &H558B0845, &H6A57560C, &H4D2B5940, &HA23AE810, &H4D8BFFFF, &H8BF08B10, &HFA8B0845, &HE80C558B, &HFFFFA247, &HD70BC60B, &HC25D5E5F, &H8B55000C, &H28EC83EC, &H87D8B57, &H7302FF83, &HFFF851B, &H25084, &H6A5700
    pvAppendBuffer &HE82475FF, &HFFFFEA02, &HE90CC483, &H23D&, &HFF575653, &H18E80C75, &H57FFFFA9, &H891075FF, &HCE8FC45, &H57FFFFA9, &H891475FF, &HE81045, &H8BFFFFA9, &H144589F7, &HFF56EED1, &HF0E81875, &H56FFFFA8, &H8B1C75FF, &HE05D89D8, &HFFA8E2E8, &H75FF56FF, &HC458920, &HFFA8D6E8, &H184589FF, &HFF9414E8, &H798BEFF, &HC6030000, &H44E85350, &H85FFFFA8, &H8F8E0FC0, &HE8000001, &HFFFF93F9
    pvAppendBuffer &H758BC603, &HE856500C, &HFFFFA82B, &H8E0FC085, &H179&, &HFF93E0E8, &H79805FF, &HFF500000, &H10E81475, &H85FFFFA8, &H5E8E0FC0, &H53000001, &HFFCB1AE8, &H458950FF, &HCB79E81C, &HE856FFFF, &HFFFFCB0B, &H20458950, &HFFCB6AE8, &H1C75FFFF, &HE81075FF, &HFFFFA590, &H892075FF, &H75FFF845, &HA582E810, &HFF53FFFF, &H4589F875, &HFC75FFF4, &HFFEEEBE8, &H75FF56FF, &H84589F4, &HE8FC75FF
    pvAppendBuffer &HFFFFEEDC, &H45895053, &HA55AE8F0, &HFF50FFFF, &H45890875, &HA79DE8EC, &HC085FFFF, &H458B1879, &H53F08B08, &HA35DE850, &H8956FFFF, &H7AE80845, &H8BFFFFDD, &H75FF0C75, &H875FFEC, &HFFA8C9E8, &H75FF56FF, &HE8458918, &HFFA555E8, &HF075FFFF, &HFFDC4589, &HE850E875, &HFFFFA55A, &H891475FF, &HE850D845, &HFFFFA500, &H85E44589, &H8B1A74FF, &HD88B2475, &HE853574F, &HFFFFA6F7, &H85460688
    pvAppendBuffer &H8BF175FF, &H758BE05D, &H1C75FF0C, &HFFDD1CE8, &H2075FFFF, &HFFDD14E8, &HF875FFFF, &HFFDD0CE8, &HF475FFFF, &HFFDD04E8, &H875FFFF, &HFFDCFCE8, &HF075FFFF, &HFFDCF4E8, &HEC75FFFF, &HFFDCECE8, &HE875FFFF, &HFFDCE4E8, &HDC75FFFF, &HFFDCDCE8, &HD875FFFF, &HFFDCD4E8, &HFC75FFFF, &HFFDCCCE8, &H1075FFFF, &HFFDCC4E8, &H1475FFFF, &HFFDCBCE8, &HB6E853FF, &H56FFFFDC, &HFFDCB0E8, &H1875FFFF
    pvAppendBuffer &HFFDCA8E8, &HE475FFFF, &H758B3CEB, &H74FF850C, &H6A570E, &HE82475FF, &HFFFFE7EE, &HFF0CC483, &H86E8FC75, &HFFFFFFDC, &H7EE81075, &HFFFFFFDC, &H76E81475, &H53FFFFDC, &HFFDC70E8, &H6AE856FF, &HFFFFFFDC, &H62E81875, &H5EFFFFDC, &HE58B5F5B, &H20C25D, &H56EC8B55, &H8508758B, &HA7840FF6, &H53000000, &H75FF5657, &HA6C5E80C, &HFF56FFFF, &HD88B1075, &HE80C5D89, &HFFFFA6B7, &H1475FF56
    pvAppendBuffer &HE8084589, &HFFFFA6AB, &H7D89F88B, &H91E7E810, &H9805FFFF, &H50000007, &HA619E857, &HC085FFFF, &HF685237F, &H6A560E74, &H1875FF00, &HFFE759E8, &HCC483FF, &HDBF3E853, &H75FFFFFF, &HDBEBE808, &HEB57FFFF, &H75FF573E, &H11E85308, &H8BFFFFED, &HD88B187D, &H4E145D89, &H94E85356, &H88FFFFA5, &HF6854707, &H5D8BF175, &HBEE8530C, &HFFFFFFDB, &HB6E80875, &H8BFFFFDB, &HE857107D, &HFFFFDBAD
    pvAppendBuffer &HE81475FF, &HFFFFDBA5, &H5D5E5B5F, &H550014C2, &H5151EC8B, &H5310458B, &H48085D8B, &HC7D0F756, &H101045, &H57990000, &H2B0C7D8B, &HFC4589DF, &H8BF85589, &H548B3B34, &H78B043B, &H33044F8B, &HFC4523C6, &H4D23CA33, &H33F033F8, &H3B3489D1, &H43B5489, &H7F8D0731, &HFC4F3108, &H1106D83, &H5E5FD175, &H5DE58B5B, &H55000CC2, &H558BEC8B, &H84D8B0C, &H6A56D12B, &H48B5E10, &H8D01890A
    pvAppendBuffer &H448B0849, &H4189FC0A, &H1EE83FC, &H5D5EEC75, &H550008C2, &H5653EC8B, &H395B106A, &H3674105D, &H20107D83, &H758B5A75, &H7D8B570C, &H57565308, &HFFE630E8, &H468D53FF, &H478D5010, &H22E85010, &H83FFFFE6, &HAEE818C4, &H5FFFF90, &H531&, &H5F304789, &H758B2AEB, &H75FF5308, &H2E8560C, &H53FFFFE6, &H8D0C75FF, &HE8501046, &HFFFFE5F5, &HE818C483, &HFFFF9081, &H52005, &H30468900
    pvAppendBuffer &HC25D5B5E, &H8B55000C, &H6CEC83EC, &H85D8B53, &HF6335756, &H1A0BF, &H8B038B00, &H4589104B, &H4438BF8, &H8BF04589, &H45890843, &HC438BEC, &H8BE04589, &H45891443, &H18438BE8, &H8BE44589, &H5D8D1C43, &HF44D8994, &H4589DF2B, &HD87589DC, &H83D47D89, &H177310FE, &H560C758B, &HFFFA70E8, &H4C683FF, &H89FC4589, &H75893B04, &H8D5DEB0C, &HE683017E, &HFD478D0F, &H8B0FE083, &H8B948554
    pvAppendBuffer &HFE083C7, &H94854C8B, &HC0C1C18B, &HFC45890E, &HC8C1C18B, &HFC453107, &HE9C1C28B, &HFC4D3103, &HC0C1CA8B, &HFC1C10D, &HEAC1C833, &H8DCA330A, &H558BF847, &HFE083FC, &H3D47D8B, &H855403D1, &HB5540394, &HFC558994, &H94B55489, &HFF8FA8E8, &HF4758BFF, &HCE8BD68B, &HC10BCAC1, &HD13307C1, &HC9C1CE8B, &H23D6F706, &HD133E475, &H83380C8B, &H458B04C7, &H23CA03E8, &H4D03F445, &H3F033FC
    pvAppendBuffer &HD47D89F1, &H8BF84D8B, &HDC7503D1, &HC0C1C18B, &HDCAC10A, &HC18BD033, &H3302C8C1, &HF0458BD0, &H4523C88B, &HF84D33F8, &H33EC4D23, &HE4458BC8, &H3DC4589, &HE8458BD1, &H89E04D8B, &HCE03E445, &H89F4458B, &H458BE845, &HE04589EC, &H89F0458B, &H458BEC45, &HF04589F8, &H8B32048D, &H8946D875, &H4589F44D, &HD87589F8, &H2A0FF81, &H820F0000, &HFFFFFEDF, &H5F085D8B, &H8B03015E, &H4301F045
    pvAppendBuffer &HEC458B04, &H8B084301, &H4301E045, &HE8458B0C, &H8B144301, &H4301E445, &H104B0118, &H1DC458B, &H43FF1C43, &HE58B5B60, &H8C25D, &H81EC8B55, &HDCEC&, &H8458B00, &H8B575653, &H4D890448, &H8488BF8, &H4D89108B, &HC488BD8, &H8BEC4D89, &H4D891048, &H14488BD4, &H8BD04D89, &H4D891848, &H1C488BB8, &H8BB44D89, &H4D892048, &H24488BE8, &H8BFC4D89, &H4D892848, &H2C488BCC, &H8BC84D89
    pvAppendBuffer &H4D893048, &H34488BC4, &H8BC04D89, &H408B3848, &HAC45893C, &HFF24858D, &H4D89FFFF, &H2A0B9B0, &H55890000, &H2BD233E0, &HBC5589C1, &H89DC4D89, &HFA83A445, &H8B367310, &H478D0C7D, &H8EE85004, &H57FFFFF8, &HF633D88B, &HFFF884E8, &HDC4D8BFF, &H458BF00B, &H8C783A4, &H89F45D89, &H7D89F075, &H81C890C, &H4087489, &HD6E9&, &HFE428D00, &H6A0FE083, &HC5BC8B3D, &HFFFFFF24, &H28C5B48B
    pvAppendBuffer &H8DFFFFFF, &HE0830142, &HFE2830F, &H55895756, &HC58C8BA8, &HFFFFFF24, &H28C59C8B, &H89FFFFFF, &HDE8E44D, &H6AFFFFF9, &H89575613, &H5589F445, &HF8FEE8F0, &H4D8BFFFF, &H8BC833F4, &HAC0FF045, &H86A06F7, &HEEC1C233, &H75FF5306, &H33CF33E4, &HF44D89C6, &HE8F04589, &HFFFFF8D8, &HFF53016A, &HF08BE475, &HC9E8FA8B, &H8BFFFFF8, &HF033F44D, &H33E4458B, &HF0558BFA, &H7D8AC0F, &HEBC1F033
    pvAppendBuffer &HBC458B07, &HCE03FB33, &HC083D713, &HFE083F9, &H24C58C03, &H13FFFFFF, &HFF28C594, &H458BFFFF, &HC58C03A8, &HFFFFFF24, &H13F44D89, &HFF28C594, &H8C89FFFF, &HFFFF24C5, &HF05589FF, &H28C59489, &H8BFFFFFF, &H296AE875, &H56FC75FF, &HFFF863E8, &HFF126AFF, &HD88BFC75, &HE856FA8B, &HFFFFF854, &H75FF0E6A, &H33D833FC, &H45E856FA, &H33FFFFF8, &HE8FA33D8, &HFFFF8D01, &HF7DC4D8B, &HFC558BD6
    pvAppendBuffer &H276AD2F7, &HFF081C03, &H7C13F875, &H75230408, &HC05523C4, &H23CC4D8B, &H458BE84D, &H23F133C8, &HD033FC45, &H758BDE03, &H3FA13E0, &H1356F45D, &H5D03F07D, &HA85D89B0, &H89AC7D13, &HF1E8E47D, &H6AFFFFF7, &HF875FF22, &HDA8BF88B, &HF7E2E856, &H1C6AFFFF, &H33F875FF, &H56DA33F8, &HFFF7D3E8, &HD84D8BFF, &H558BDA33, &H33F833EC, &HF18BF855, &H23E07533, &H458BD055, &HF84523EC, &H33D47523
    pvAppendBuffer &HE04D23D0, &H33C4458B, &HB04589F1, &H458BF703, &HAC4589C0, &H458BDA13, &HC44589CC, &H8BC8458B, &H4D03A84D, &HE4558BB8, &H3B45513, &H4589A875, &HE8458BC0, &H89E45D13, &H458BCC45, &HFC5589FC, &H89D4558B, &H558BB855, &HB45589D0, &H89D8558B, &H558BD455, &HD05589EC, &H89E0558B, &H558BD855, &HE84D89F8, &H89DC4D8B, &HC183EC55, &HBC558B08, &HC8458942, &H89E07589, &H5589F85D, &HDC4D89BC
    pvAppendBuffer &H520F981, &H820F0000, &HFFFFFDA6, &H8B08458B, &H4D8BD855, &H30015FD4, &H11B4758B, &H50010458, &HEC558B08, &H10C5011, &H4D8B1048, &H144811D0, &H1B8558B, &H4D8B1850, &H1C7011E8, &H8B204801, &H4811FC4D, &HCC4D8B24, &H8B284801, &H4811C84D, &HC44D8B2C, &H8B304801, &H4811C04D, &HB04D8B34, &H8B384801, &H4811AC4D, &HC080FF3C, &H5E000000, &H5DE58B5B, &H550008C2, &H8B53EC8B, &H5756085D
    pvAppendBuffer &H77BB60F, &HA43B60F, &HB73B60F, &HF53B60F, &HB08E7C1, &H4BB60FF8, &H43B60F03, &H8E7C10D, &HE6C1F80B, &H3B60F08, &HB08E7C1, &H8E2C1F8, &HE43B60F, &HE1C1F00B, &H43B60F08, &H8E6C101, &HB60FF00B, &HE6C10443, &HFF00B08, &HB0243B6, &H43B60FD0, &H8E2C105, &HB60FD00B, &HE2C10843, &HFD00B08, &HB0643B6, &H47B89C8, &H943B60F, &HB08E1C1, &H87389C8, &HC43B60F, &H5F08E1C1
    pvAppendBuffer &H5389C80B, &HB895E0C, &H4C25D5B, &HEC8B5500, &H8508458B, &H8B1074C0, &HC9850C4D, &HC60974, &HE9834000, &H5DF77501, &H550008C2, &H75FFEC8B, &HC75FF0C, &HE80875FF, &HFFFFECFD, &H8C25D, &H8BEC8B55, &H56531055, &H570C758B, &H2B087D8B, &H2B106AF2, &HC8B5BFA, &H8B0A2B16, &H1B041644, &HC890442, &H8528D17, &HFC174489, &H7501EB83, &H5B5E5FE5, &HCC25D, &H56EC8B55, &H8A77E857
    pvAppendBuffer &H758BFFFF, &H588BF08, &HC7030000, &HE836FF50, &H41&, &H5EE80689, &H3FFFF8A, &H76FF50C7, &H2FE804, &H46890000, &H8A4BE804, &HC703FFFF, &H876FF50, &H1CE8&, &H8468900, &HFF8A38E8, &H50C703FF, &HE80C76FF, &H9&, &HC46895F, &H4C25D5E, &HEC8B5500, &H530C558B, &H8B085D8B, &H18E8C1C3, &HC156CB8B, &HB60F08E9, &H34B60FC9, &HC1C38B10, &HB60F10E8, &HCB60FC0, &H8E6C111
    pvAppendBuffer &H1004B60F, &HE0C1C60B, &HFC10B08, &HE0C1CBB6, &HF5B5E08, &HB110CB6, &H8C25DC1, &HEC8B5500, &H8B575653, &HDB33087D, &HF0C458B, &H15844B6, &H8BC88B99, &HC458BF2, &H8CEA40F, &HF08E1C1, &H995804B6, &HC89C803, &H89F213DF, &H4304DF74, &H7210FB83, &H786781D3, &H7FFF&, &H7C6783, &H5D5B5E5F, &H550008C2, &H8B53EC8B, &HC933145D, &HDB85D233, &H458B6774, &H758B560C, &H29F02B10
    pvAppendBuffer &H89570845, &H348B1075, &H89300306, &H758B0C75, &HC7D8B10, &H406748B, &H3047013, &HC7D89F9, &H383BF213, &H75087D8B, &H4703B05, &H703B1774, &H720E7704, &H39088B07, &H5730C4D, &HEB41C933, &H33C93302, &HC5D8BD2, &H4077489, &H8910758B, &HC083071C, &H146D8308, &H5FAB7501, &H5BC18B5E, &H10C25D, &H8BEC8B55, &HC9850C4D, &H57561F74, &H8D087D8B, &HFFFBCD0C, &HF78BFFFF, &H8302E9C1
    pvAppendBuffer &H67830027, &HC7830004, &H5FA5F308, &H8C25D5E, &HEC8B5500, &H83104D8B, &H575601E9, &H458B3078, &H8758B0C, &H148DF02B, &H167C8BC8, &H16048B04, &H77047A3B, &H3B1F7226, &H3B207702, &H1672047A, &H23B0477, &HEA831072, &H1E98308, &HC033DB79, &HC25D5E5F, &HC883000C, &H33F5EBFF, &HF0EB40C0, &H33EC8B55, &HC4D39C9, &H558B1276, &HCA048B08, &H4CA440B, &H3B410D75, &HF1720C4D, &H5D40C033
    pvAppendBuffer &H330008C2, &H55F8EBC0, &H5151EC8B, &H8BDB3353, &HFC5589D3, &H76145539, &H84D8B5B, &H2B58406A, &H45891045, &HC458BF8, &H8956C12B, &H8B570C45, &H8B040874, &H83C8BD6, &H4D8BC78B, &H95C2E810, &H4D8BFFFF, &HBC30B08, &H189FC55, &H5189C78B, &H8BD68B04, &HC8E8F84D, &H8BFFFF95, &HD88B084D, &H830C458B, &H6D8308C1, &H55890114, &H84D89FC, &H5E5FBD75, &H8B5BC38B, &H10C25DE5, &HEC8B5500
    pvAppendBuffer &H5328EC83, &HC758B56, &H87D8B57, &H5756046A, &HB38E8, &H2C468B00, &H4589C933, &H30468BE4, &H8BE84589, &H45893446, &H38468BEC, &H8BF04589, &H46A3C46, &H8DF44589, &H16AD845, &H4D895050, &HDC4D89D8, &HE8E04D89, &HFFFFFF3B, &HD88B046A, &H50D8458D, &HCE85757, &H8BFFFFFE, &HD803384E, &H8B30468B, &H65833C56, &H658300E0, &H458900F4, &HBC033E4, &H46A3446, &H8DE84589, &H16AD845
    pvAppendBuffer &H4D895050, &HF05589EC, &HFFFEFAE8, &H3046AFF, &HD8458DD8, &HE8575750, &HFFFFFDCB, &H468BD803, &HD8458920, &H8924468B, &H468BDC45, &HE0458928, &H4589C033, &HE84589E4, &H8BEC4589, &H45893846, &H3C468BF0, &H4589046A, &HD8458DF4, &HE8575750, &HFFFFFD93, &H4E8BD803, &H8BC03324, &H460B3456, &HDC458928, &H8930468B, &HC033F845, &H892C460B, &H468BE045, &HE8458938, &H893C468B, &HC033EC45
    pvAppendBuffer &H6A20460B, &HF4458904, &H50D8458D, &H8BD84D89, &H895757CA, &H5589E44D, &HFD49E8F0, &H568BFFFF, &H8BD80334, &HC0332C4E, &H8930460B, &H468BDC45, &HE0558920, &HC20BD233, &H6AD84D89, &HF0458904, &H4E0BC933, &HD8458D28, &H89575750, &H5589E455, &HEC5589E8, &HE8F44D89, &HBAC&, &H2B24568B, &H30468BD8, &H658320B1, &H658300E8, &H458900EC, &H34468BD8, &H8BDC4589, &H45893846, &H3C468BE0
    pvAppendBuffer &H8BE44589, &H18E82046, &HBFFFF94, &H46A2C56, &H8DF04589, &H5750D845, &HF4558957, &HB67E8, &H344E8B00, &H5D89D82B, &H305E8BFC, &H3320568B, &H38460BC0, &H89247E8B, &HC033DC45, &H333C460B, &HE45589F6, &H890C558B, &H4D89E045, &H8B20B1D8, &H528B2842, &H93AAE82C, &H6583FFFF, &HF80B00F0, &H5D89046A, &HD8458DF4, &H8950535B, &HF20BE87D, &H57087D8B, &HEC758957, &HB0BE8, &HC4D8B00
    pvAppendBuffer &H83FC758B, &H2B00E065, &HF06583F0, &H38418B00, &H8BD84589, &H45893C41, &H24418BDC, &H8BE44589, &H45892841, &H2C418BE8, &H8BEC4589, &H89533441, &H458DF445, &H575750D8, &HACBE8, &H79F02B00, &HB2E8531E, &H83FFFF85, &H575010C0, &HFC15E857, &HF003FFFF, &H5E5FEB78, &H5DE58B5B, &H850008C2, &H531575F6, &H858FE857, &HC083FFFF, &H9EE85010, &H83FFFFFC, &HDE7401F8, &H857BE853, &HC083FFFF
    pvAppendBuffer &H57575010, &HA7FE8, &HEBF02B00, &HEC8B55D2, &H5668EC83, &H570C758B, &H7E8D066A, &HBDE85730, &H85FFFFFC, &H93850FC0, &H53000000, &H2B985D8D, &HFC6583DE, &H98458D00, &HF86583, &HE850066A, &HFFFFFC20, &H458D066A, &H15E850C8, &H57FFFFFC, &H5098458D, &HFFE92CE8, &H57066AFF, &HFFFC03E8, &H8B096AFF, &H148B5EC6, &H8B100303, &H1304034C, &H55030448, &HF84D13FC, &H575103B, &H7404483B
    pvAppendBuffer &H4483B1C, &H4720F77, &H973103B, &H1FC45C7, &HEB000000, &HFC658304, &HF8658300, &H89108900, &HC0830448, &H1EE8308, &H66ABC75, &HFC2EE857, &H758BFFFF, &HFC0850C, &HFFFF7484, &H66A5BFF, &HFF84B4E8, &HB0BFFF, &H16EB0000, &HFF84A8E8, &H50C703FF, &HADE85656, &H6A000009, &H8497E806, &HC703FFFF, &HA6E85650, &H6AFFFFFB, &H79C08506, &H75FF56DB, &H7D3E808, &H5E5F0000, &HC25DE58B
    pvAppendBuffer &H8B550008, &H107D83EC, &HC75FF04, &H750875FF, &HFC67E807, &H5EBFFFF, &HFFFEF0E8, &HCC25DFF, &HEC8B5500, &HFF1875FF, &H75FF1075, &H875FF0C, &HFFFAB2E8, &H75C20BFF, &H1875FF12, &HFF1475FF, &H4AE80875, &H85FFFFFB, &HFF1178C0, &H75FF1875, &H875FF14, &HE80875FF, &H92C&, &H14C25D, &H81EC8B55, &HC0EC&, &H758B5600, &H75FF5614, &HFB6AE80C, &H8556FFFF, &HFF0D74C0, &HE1E80875
    pvAppendBuffer &HE9FFFFFA, &H1F1&, &H8D0C75FF, &HFFFF4085, &H36E850FF, &H56000007, &H8D1075FF, &HFFFF7085, &H26E850FF, &H56000007, &H50D0458D, &HFFFAB3E8, &HD46583FF, &HA0458D00, &H45C75056, &H1D0&, &HFA9EE800, &H8D56FFFF, &HFFFF7085, &H858D50FF, &HFFFFFF40, &HFAB7E850, &HC88BFFFF, &H840FC985, &H188&, &H858B5753, &HFFFFFF40, &HE083DB33, &HBFF3301, &HE7556C3, &HFF40858D, &HE850FFFF
    pvAppendBuffer &H684&, &H858B77EB, &HFFFFFF70, &H8301E083, &H117500C8, &HFF70858D, &HE850FFFF, &H668&, &HECE9&, &HFC98500, &H948E&, &H70858D00, &H50FFFFFF, &HFF40858D, &H5050FFFF, &H847E8, &H858D5600, &HFFFFFF40, &H63AE850, &H8D560000, &H8D50A045, &HE850D045, &HFFFFFA35, &HE79C085, &H1075FF56, &H50D0458D, &HF979E850, &H8D56FFFF, &H8D50A045, &H5050D045, &H80BE8, &HD0458B00
    pvAppendBuffer &H8301E083, &H127400C8, &H1075FF56, &H50D0458D, &HF951E850, &HF88BFFFF, &H8D56DA8B, &HE850D045, &H5E4&, &H840FFB0B, &HA0&, &HC8F5448B, &HCCF54C81, &H80000000, &HC8F54489, &H8BE9&, &H40858D00, &H50FFFFFF, &HFF70858D, &H5050FFFF, &H7B3E8, &H858D5600, &HFFFFFF70, &H5A6E850, &H8D560000, &H8D50D045, &HE850A045, &HFFFFF9A1, &HE79C085, &H1075FF56, &H50A0458D, &HF8E5E850
    pvAppendBuffer &H8D56FFFF, &H8D50D045, &H5050A045, &H777E8, &HA0458B00, &H8301E083, &H127400C8, &H1075FF56, &H50A0458D, &HF8BDE850, &HF88BFFFF, &H8D56DA8B, &HE850A045, &H550&, &H1074FB0B, &H98F5448B, &H9CF54C81, &H80000000, &H98F54489, &H70858D56, &H50FFFFFF, &HFF40858D, &HE850FFFF, &HFFFFF931, &HC985C88B, &HFE7C850F, &H5B5FFFFF, &HD0458D56, &H875FF50, &H554E8, &HE58B5E00, &H10C25D
    pvAppendBuffer &H81EC8B55, &H80EC&, &H57565300, &H535B046A, &HE81475FF, &H48F&, &H1075FF53, &H458DF08B, &HC75FF80, &H34AE850, &H8D530000, &HE850A045, &H473&, &HFF85F88B, &HC7810874, &H100&, &H8D530CEB, &HE8508045, &H45B&, &H3B53F88B, &H8D0C73FE, &HFF508045, &HFAE90875, &H8D000000, &HE850C045, &HFFFFF87C, &HE0458D53, &HF872E850, &HC78BFFFF, &HF08BC62B, &H5306EEC1, &H743FE083
    pvAppendBuffer &H75FF501A, &HC0458D14, &H50F0048D, &HFFF8F6E8, &HF54489FF, &HF55489E0, &HFF0FEBE4, &H458D1475, &HF0048DC0, &H4A3E850, &H8B530000, &HE853085D, &HFFFFF830, &H46383, &H103C7, &H46A0000, &HFF815E, &H77000001, &H75FF5611, &HC0458D14, &HF83BE850, &HC085FFFF, &H8D567978, &H8D50A045, &HE850E045, &HFFFFF829, &H1478C085, &H8D564075, &H8D508045, &HE850C045, &HFFFFF815, &H2E7FC085
    pvAppendBuffer &HC0458D56, &H80458D50, &HF9E85050, &HB000005, &H560C74C2, &HA0458D53, &HE9E85050, &H56000005, &H50E0458D, &H50A0458D, &H5DAE850, &H758B0000, &HE0458DE0, &HC150046A, &HC9E81FE6, &H6A000003, &HC0458D04, &H3BEE850, &H75090000, &H6BE94FDC, &H56FFFFFF, &H5080458D, &H3EFE853, &H5E5F0000, &H5DE58B5B, &H550010C2, &HEC81EC8B, &HC0&, &H6A575653, &HFF535B06, &H28E81475, &H53000003
    pvAppendBuffer &H8B1075FF, &H40858DF0, &HFFFFFFFF, &HE8500C75, &H1E0&, &H70858D53, &H50FFFFFF, &H306E8, &H85F88B00, &H810874FF, &H180C7, &H530FEB00, &HFF40858D, &HE850FFFF, &H2EB&, &H3B53F88B, &H8D0F73FE, &HFFFF4085, &H75FF50FF, &H110E908, &H458D0000, &H9E850A0, &H53FFFFF7, &H50D0458D, &HFFF6FFE8, &H2BC78BFF, &HC1F08BC6, &H835306EE, &H1A743FE0, &H1475FF50, &H8DA0458D, &HE850F004
    pvAppendBuffer &HFFFFF783, &HD0F54489, &HD4F55489, &H75FF0FEB, &HA0458D14, &H50F0048D, &H330E8, &H5D8B5300, &HBDE85308, &H83FFFFF6, &HC7000463, &H103&, &H5E066A00, &H180FF81, &H15770000, &H1475FF56, &H50A0458D, &HFFF6C8E8, &HFC085FF, &H8888&, &H858D5600, &HFFFFFF70, &HD0458D50, &HF6AFE850, &HC085FFFF, &H4C751778, &H40858D56, &H50FFFFFF, &H50A0458D, &HFFF698E8, &H7FC085FF, &H458D5637
    pvAppendBuffer &H858D50A0, &HFFFFFF40, &H79E85050, &HB000004, &H560F74C2, &H70858D53, &H50FFFFFF, &H466E850, &H8D560000, &H8D50D045, &HFFFF7085, &HE85050FF, &H454&, &H8DD0758B, &H66AD045, &H1FE6C150, &H243E8, &H8D066A00, &HE850A045, &H238&, &H4FCC7509, &HFFFF58E9, &H858D56FF, &HFFFFFF40, &H66E85350, &H5F000002, &HE58B5B5E, &H10C25D, &H83EC8B55, &H458D60EC, &H1475FFA0, &HFF1075FF
    pvAppendBuffer &HE8500C75, &H6C&, &H8D1475FF, &HFF50A045, &H6BE80875, &H8BFFFFFA, &H10C25DE5, &HEC8B5500, &H8D60EC83, &H75FFA045, &HC75FF10, &H247E850, &H75FF0000, &HA0458D10, &H875FF50, &HFFFA41E8, &H5DE58BFF, &H55000CC2, &H75FFEC8B, &H1075FF18, &HFF0C75FF, &HADE80875, &HB000003, &HFF1174C2, &H75FF1875, &H875FF14, &HE80875FF, &HFFFFF4F7, &H14C25D, &H83EC8B55, &H558B54EC, &H53C03314
    pvAppendBuffer &H33F63356, &HE47521C9, &HE8752140, &H89FF3357, &HC22BDC75, &H89E07D89, &H4589F04D, &H3BC103EC, &H83DB1BCA, &H8300FC65, &HF700F865, &H3BD823D3, &HA3870FD9, &H8B000000, &HC18B1075, &H348DC32B, &HE4458BC6, &H3BF47589, &H83830FDA, &HFF000000, &H458B0476, &HFF36FF0C, &HFF04D874, &H458DD834, &H33E850BC, &H8BFFFFE1, &HCC7D8DF0, &HA510EC83, &H8BA5A5A5, &H83F08BFC, &H458D10EC, &HA5A5A5AC
    pvAppendBuffer &H8DFC8BA5, &HA550DC75, &HE8A5A5A5, &HFFFF8BEA, &H7D8DF08B, &HA5A5A5DC, &HE8458BA5, &H8BD8453B, &HC77E445, &H453B0572, &H330573D4, &H2EB41C9, &H758BC933, &H1D233F4, &H4D8BFC4D, &HF85511F0, &H14558B43, &H8908EE83, &HD93BF475, &HFF75860F, &H7D8BFFFF, &HDC758BE0, &H458B03EB, &H85D8BE4, &H8BCB3489, &HFC458BF0, &H8BE44589, &H7C89F845, &H8B4104CB, &H4589E87D, &H55048DE8, &HFFFFFFFF
    pvAppendBuffer &H7589C83B, &HEC458BDC, &H89E07D89, &H820FF04D, &HFFFFFF09, &H7C89D203, &H895FFCD3, &H5EF8D374, &H5DE58B5B, &H550010C2, &HFF56EC8B, &H758B0C75, &H2EE85608, &H8B000000, &H74C985C8, &HCE548B23, &H7C8B57FC, &HF633F8CE, &HAC0F07EB, &HEAD101D7, &HBC78B46, &HC1F375C2, &H8D5F06E1, &HC603C041, &H8C25D5E, &HEC8B5500, &H830C4D8B, &H117801E9, &H8B08558B, &H440BCA04, &H57504CA, &H7901E983
    pvAppendBuffer &H1418DF2, &H8C25D, &H8BEC8B55, &H56530C45, &H87D8B57, &H86583, &H348DDB33, &H8B23EBC7, &HEE83FC4E, &H8B168B08, &HC8AC0FC2, &H8450B01, &HCB0BE9D1, &HDA8B0689, &HC1044E89, &H65831FE3, &HF73B0008, &H5E5FD977, &H8C25D5B, &HEC8B5500, &H8510558B, &H8B1E74D2, &H8B56084D, &HF12B0C75, &H890E048B, &H8498D01, &HFC0E448B, &H83FC4189, &HEC7501EA, &HCC25D5E, &HEC8B5500, &H8B5CEC83
    pvAppendBuffer &HC0331055, &HF6335653, &H7521C933, &H752140DC, &HFF3357E0, &H2BD47589, &HD87D89C2, &H89E84D89, &HC103E445, &HDB1BCA3B, &HFC6583, &HF86583, &HD823D3F7, &H870FD93B, &HFF&, &H8B0C7D8B, &H8DC32BC1, &H458BC734, &HEC7589DC, &HD32BD18B, &H3BF05589, &HD5870FDA, &HFF000000, &H458D0476, &HFF36FFB4, &HFF04DF74, &HE850DF34, &HFFFFDF2A, &H8BC47D8D, &HA5A5A5F0, &HF05D3BA5, &H4D8B4373
    pvAppendBuffer &H8BC18BD0, &HF28BC855, &H11FE8C1, &H458BFC45, &HF85583CC, &HFFF3300, &HC101C1A4, &HC0031FEE, &HF00BF90B, &H8BF47D89, &HA40FC445, &H758901C2, &H89C003F0, &H7D89CC75, &HC44589D0, &HEBC85589, &HD0458B0C, &H8BF44589, &H4589CC45, &H10EC83F0, &H8BC4758D, &HA4458DFC, &HA510EC83, &H8BA5A5A5, &HD4758DFC, &HA5A5A550, &H898CE8A5, &HF08BFFFF, &HA5D47D8D, &H8BA5A5A5, &H453BE045, &HDC458BF4
    pvAppendBuffer &H5720C77, &H73F0453B, &H41C93305, &HC93302EB, &H33EC758B, &HFC4D01D2, &H11E84D8B, &H8B43F855, &HEE830C7D, &HEC758908, &H860FD93B, &HFFFFFF1C, &H8BD87D8B, &H558BD475, &H8B03EB10, &H5D8BDC45, &HCB348908, &H458BF08B, &HDC4589FC, &H89F8458B, &H4104CB7C, &H89E07D8B, &H48DE045, &HFFFFFF55, &H89C83BFF, &H458BD475, &HD87D89E4, &HFE84D89, &HFFFEAD82, &H89D203FF, &H5FFCD37C, &HF8D37489
    pvAppendBuffer &HE58B5B5E, &HCC25D, &H53EC8B55, &H33145D8B, &H85D233C9, &H8B5F74DB, &H45290C45, &H8452910, &H7D8B5756, &H2B308B10, &H75890734, &H4708B0C, &H407741B, &H2B0C7D8B, &HC7D89F9, &H383BF21B, &H75087D8B, &H4703B05, &H703B1774, &H770E7204, &H39088B07, &H5760C4D, &HEB41C933, &H33C93302, &HC5D8BD2, &H89071C89, &H83040774, &H6D8308C0, &HAE750114, &HC18B5E5F, &H10C25D5B, &HEC8B5500
    pvAppendBuffer &HC758B56, &HCE8BC033, &H3FE18340, &HF1E8D233, &H8BFFFF87, &HEEC1084D, &HF1042306, &H4F15423, &H8C25D5E, &HEC8B5500, &H8B08558B, &HC4D8BC2, &H8818E8C1, &HC1C28B01, &H418810E8, &HC1C28B01, &H418808E8, &H3518802, &H8C25D, &H8BEC8B55, &HCA8B0855, &HC5D8B53, &HE8C1C38B, &H758B5618, &H8B068810, &H10E8C1C3, &H8B014688, &H8E8C1C3, &H8B024688, &HC1AC0FC3, &H35E8818, &H8818E8C1
    pvAppendBuffer &HC38B044E, &HAC0FCA8B, &HE8C110C1, &H88C28B10, &HAC0F054E, &H468808D8, &H7568806, &H5E08EBC1, &HCC25D5B, &HEC8B5500, &H8B08558B, &H5D8B53CA, &HFC38B0C, &H5608C1AC, &HC110758B, &HC38B08E8, &H4E881688, &HFCA8B01, &HC110C1AC, &HC38B10E8, &HF024E88, &HC118C2AC, &H568818E8, &H88C38B03, &HE8C1045E, &H5468808, &HE8C1C38B, &H18EBC110, &H88064688, &H5B5E075E, &HCC25D, &H8BEC8B55
    pvAppendBuffer &HD2851455, &H4D8B1F74, &H758B5610, &H7D8B570C, &H2BF12B08, &HE048AF9, &H4880132, &HEA83410F, &H5FF27501, &H10C25D5E, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&
    '--- end thunk data
    ReDim baBuffer(0 To 34731 - 1) As Byte
    Call CopyMemory(baBuffer(0), m_baBuffer(0), UBound(baBuffer) + 1)
    Erase m_baBuffer
End Sub

