VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cTlsSocket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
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
Option Explicit
DefObj A-Z
Private Const MODULE_NAME As String = "cTlsSocket"


'=========================================================================
' Public events
'=========================================================================

Event OnResolve(IpAddress As String)
Event OnClose()
Event OnConnect()
Event OnReceive()
Event OnSend()
Event OnError(ByVal ErrorCode As Long, ByVal EventMask As UcsAsyncSocketEventMaskEnum)
Event OnMessagePending(Handled As Boolean)
Event BeforeNotify(ByVal EventMask As UcsAsyncSocketEventMaskEnum, Cancel As Boolean)
Event AfterNotify(ByVal EventMask As UcsAsyncSocketEventMaskEnum)
Event OnCertificate(Issuers As Object, Confirmed As Boolean)

Public Enum UcsTlsLocalFeaturesEnum '--- bitmask
    ucsTlsSupportTls10 = 2 ^ 0
    ucsTlsSupportTls11 = 2 ^ 1
    ucsTlsSupportTls12 = 2 ^ 2
    ucsTlsSupportTls13 = 2 ^ 3
    ucsTlsIgnoreServerCertificateErrors = 2 ^ 4
    ucsTlsIgnoreServerCertificateRevocation = 2 ^ 5
    ucsTlsSupportAll = ucsTlsSupportTls10 Or ucsTlsSupportTls11 Or ucsTlsSupportTls12 Or ucsTlsSupportTls13
End Enum

'=========================================================================
' API
'=========================================================================

'--- for CryptAcquireContext
Private Const PROV_RSA_FULL                             As Long = 1
Private Const CRYPT_DELETEKEYSET                        As Long = &H10
Private Const CRYPT_VERIFYCONTEXT                       As Long = &HF0000000
'--- for CryptDecodeObjectEx
Private Const X509_ASN_ENCODING                         As Long = 1
Private Const PKCS_7_ASN_ENCODING                       As Long = &H10000
Private Const X509_OCTET_STRING                         As Long = 25
Private Const X509_INTEGER                              As Long = 27
Private Const X509_SEQUENCE_OF_ANY                      As Long = 34
Private Const PKCS_RSA_PRIVATE_KEY                      As Long = 43
Private Const PKCS_PRIVATE_KEY_INFO                     As Long = 44
Private Const PKCS_ENCRYPTED_PRIVATE_KEY_INFO           As Long = 45
Private Const X509_OBJECT_IDENTIFIER                    As Long = 73
Private Const X509_ECC_PRIVATE_KEY                      As Long = 82
Private Const CRYPT_DECODE_NOCOPY_FLAG                  As Long = &H1
Private Const CRYPT_DECODE_SHARE_OID_STRING_FLAG        As Long = &H4
Private Const CRYPT_DECODE_ALLOC_FLAG                   As Long = &H8000
Private Const X509_NAME                                 As Long = 7
'--- for CryptSignHash
Private Const AT_KEYEXCHANGE                            As Long = 1
Private Const RSA1024BIT_KEY                            As Long = &H4000000
Private Const NTE_BAD_ALGID                             As Long = &H80090008
'--- for CertGetCertificateContextProperty
Private Const CERT_KEY_PROV_HANDLE_PROP_ID              As Long = 1
Private Const CERT_KEY_PROV_INFO_PROP_ID                As Long = 2
'--- for CertSetCertificateContextProperty
Private Const CERT_STORE_NO_CRYPT_RELEASE_FLAG          As Long = 1
'--- for PFXImportCertStore
Private Const CRYPT_EXPORTABLE                          As Long = &H1
Private Const PKCS12_NO_PERSIST_KEY                     As Long = &H8000&
'--- for CryptExportKey
Private Const PRIVATEKEYBLOB                            As Long = 7
'--- for CryptAcquireCertificatePrivateKey
Private Const CRYPT_ACQUIRE_CACHE_FLAG                  As Long = &H1
Private Const CRYPT_ACQUIRE_SILENT_FLAG                 As Long = &H40
Private Const CRYPT_ACQUIRE_ALLOW_NCRYPT_KEY_FLAG       As Long = &H10000
'Private Const CRYPT_ACQUIRE_PREFER_NCRYPT_KEY_FLAG      As Long = &H20000
'--- for CertStrToName
Private Const CERT_OID_NAME_STR                         As Long = 2
'--- for CertOpenStore
Private Const CERT_STORE_PROV_MEMORY                    As Long = 2
Private Const CERT_STORE_PROV_SYSTEM                    As Long = 10
Private Const CERT_STORE_MAXIMUM_ALLOWED_FLAG           As Long = &H1000
Private Const CERT_STORE_CREATE_NEW_FLAG                As Long = &H2000
Private Const CERT_SYSTEM_STORE_CURRENT_USER            As Long = &H10000
Private Const CERT_SYSTEM_STORE_LOCAL_MACHINE           As Long = &H20000
Private Const CERT_SYSTEM_STORE_CURRENT_SERVICE         As Long = &H40000
Private Const CERT_SYSTEM_STORE_SERVICES                As Long = &H50000
Private Const CERT_SYSTEM_STORE_USERS                   As Long = &H60000
'--- for CertAddEncodedCertificateToStore
Private Const CERT_STORE_ADD_USE_EXISTING               As Long = 2
'--- for CertGetCertificateChain
Private Const CERT_CHAIN_REVOCATION_CHECK_CHAIN         As Long = &H20000000
Private Const CERT_CHAIN_REVOCATION_CHECK_CHAIN_EXCLUDE_ROOT As Long = &H40000000
Private Const CERT_TRUST_IS_NOT_TIME_VALID              As Long = &H1
Private Const CERT_TRUST_IS_NOT_TIME_NESTED             As Long = &H2
Private Const CERT_TRUST_IS_REVOKED                     As Long = &H4
Private Const CERT_TRUST_IS_NOT_SIGNATURE_VALID         As Long = &H8
Private Const CERT_TRUST_IS_UNTRUSTED_ROOT              As Long = &H20
Private Const CERT_TRUST_REVOCATION_STATUS_UNKNOWN      As Long = &H40
Private Const CERT_TRUST_IS_PARTIAL_CHAIN               As Long = &H10000
'--- for CertFindCertificateInStore
Private Const CERT_FIND_ANY                             As Long = 0
Private Const CERT_FIND_HASH                            As Long = &H10000
Private Const CERT_FIND_EXISTING                        As Long = &HD0000
Private Const CERT_FIND_ISSUER_ATTR                     As Long = &H30004
Private Const CERT_FIND_SUBJECT_STR                     As Long = &H80007
'--- for CERT_ALT_NAME_ENTRY
Private Const CERT_ALT_NAME_DNS_NAME                    As Long = 3
'--- for CertCreateCertificateChainEngine
Private Const CERT_CHAIN_CACHE_END_CERT                 As Long = 1
'--- for CertSetCertificateContextProperty
Private Const CERT_OCSP_RESPONSE_PROP_ID                As Long = 70
Private Const CERT_SET_PROPERTY_IGNORE_PERSIST_ERROR_FLAG As Long = &H80000000
'--- for CryptQueryObject
Private Const CERT_QUERY_OBJECT_BLOB                    As Long = 2
Private Const CERT_QUERY_CONTENT_FLAG_ALL               As Long = &H3FFE
Private Const CERT_QUERY_FORMAT_FLAG_BINARY             As Long = 2
'--- OIDs
Private Const szOID_RSA_RSA                             As String = "1.2.840.113549.1.1.1"
Private Const szOID_ECC_CURVE_P256                      As String = "1.2.840.10045.3.1.7"
Private Const szOID_ECC_CURVE_P384                      As String = "1.3.132.0.34"
Private Const szOID_ECC_CURVE_P521                      As String = "1.3.132.0.35"
Private Const szOID_SUBJECT_ALT_NAME2                   As String = "2.5.29.17"
'--- BLOBs magic
Private Const BCRYPT_RSAPRIVATE_MAGIC                   As Long = &H32415352
Private Const BCRYPT_ECDH_PRIVATE_P256_MAGIC            As Long = &H324B4345
Private Const BCRYPT_ECDH_PRIVATE_P384_MAGIC            As Long = &H344B4345
Private Const BCRYPT_ECDH_PRIVATE_P521_MAGIC            As Long = &H364B4345
'--- errors
Private Const WSAENOTCONN                               As Long = 10057
Private Const ERR_TIMEOUT                               As Long = &H800705B4

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function IsBadReadPtr Lib "kernel32" (ByVal lp As Long, ByVal ucb As Long) As Long
Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesA" (ByVal lpFileName As String) As Long
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function lstrlenA Lib "kernel32" (ByVal lpStr As Long) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpStr As Long) As Long
Private Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" (lpVersionInformation As Any) As Long
Private Declare Function GetVersion Lib "kernel32" () As Long
'--- msvbvm60
Private Declare Function ArrPtr Lib "msvbvm60" Alias "VarPtr" (Ptr() As Any) As Long
Private Declare Function vbaObjSetAddref Lib "msvbvm60" Alias "__vbaObjSetAddref" (oDest As Any, ByVal lSrcPtr As Long) As Long
'--- advapi32
Private Declare Function CryptAcquireContext Lib "advapi32" Alias "CryptAcquireContextA" (phProv As Long, pszContainer As Any, pszProvider As Any, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptReleaseContext Lib "advapi32" (ByVal hProv As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptGenKey Lib "advapi32" (ByVal hProv As Long, ByVal AlgId As Long, ByVal dwFlags As Long, phKey As Long) As Long
Private Declare Function CryptDestroyKey Lib "advapi32" (ByVal hKey As Long) As Long
Private Declare Function CryptGetUserKey Lib "advapi32" (ByVal hProv As Long, ByVal dwKeySpec As Long, phUserKey As Long) As Long
Private Declare Function CryptExportKey Lib "advapi32" (ByVal hKey As Long, ByVal hExpKey As Long, ByVal dwBlobType As Long, ByVal dwFlags As Long, pbData As Any, pdwDataLen As Long) As Long
'--- Crypt32
Private Declare Function CryptDecodeObjectEx Lib "crypt32" (ByVal dwCertEncodingType As Long, ByVal lpszStructType As Any, pbEncoded As Any, ByVal cbEncoded As Long, ByVal dwFlags As Long, ByVal pDecodePara As Long, pvStructInfo As Any, pcbStructInfo As Long) As Long
Private Declare Function CryptEncodeObjectEx Lib "crypt32" (ByVal dwCertEncodingType As Long, ByVal lpszStructType As Any, pvStructInfo As Any, ByVal dwFlags As Long, ByVal pEncodePara As Long, pvEncoded As Any, pcbEncoded As Long) As Long
Private Declare Function CryptAcquireCertificatePrivateKey Lib "crypt32" (ByVal pCert As Long, ByVal dwFlags As Long, ByVal pvParameters As Long, phCryptProvOrNCryptKey As Long, pdwKeySpec As Long, pfCallerFreeProvOrNCryptKey As Long) As Long
Private Declare Function PFXImportCertStore Lib "crypt32" (pPFX As Any, ByVal szPassword As Long, ByVal dwFlags As Long) As Long
Private Declare Function CertFreeCertificateContext Lib "crypt32" (ByVal pCertContext As Long) As Long
Private Declare Function CertEnumCertificatesInStore Lib "crypt32" (ByVal hCertStore As Long, ByVal pPrevCertContext As Long) As Long
Private Declare Function CertGetCertificateContextProperty Lib "crypt32" (ByVal pCertContext As Long, ByVal dwPropId As Long, pvData As Any, pcbData As Long) As Long
Private Declare Function CertStrToNameW Lib "crypt32" (ByVal dwCertEncodingType As Long, ByVal pszX500 As Long, ByVal dwStrType As Long, ByVal pvReserved As Long, pbEncoded As Any, pcbEncoded As Long, ByVal ppszError As Long) As Long
Private Declare Function CertStrToNameA Lib "crypt32" (ByVal dwCertEncodingType As Long, ByVal pszX500 As String, ByVal dwStrType As Long, ByVal pvReserved As Long, pbEncoded As Any, pcbEncoded As Long, ByVal ppszError As Long) As Long
Private Declare Function CertCreateSelfSignCertificate Lib "crypt32" (ByVal hCryptProvOrNCryptKey As Long, pSubjectIssuerBlob As Any, ByVal dwFlags As Long, pKeyProvInfo As Any, ByVal pSignatureAlgorithm As Long, pStartTime As Any, pEndTime As Any, ByVal pExtensions As Long) As Long
Private Declare Function CertOpenStore Lib "crypt32" (ByVal lpszStoreProvider As Long, ByVal dwEncodingType As Long, ByVal hCryptProv As Long, ByVal dwFlags As Long, ByVal pvPara As Long) As Long
Private Declare Function CertCloseStore Lib "crypt32" (ByVal hCertStore As Long, ByVal dwFlags As Long) As Long
Private Declare Function CertAddEncodedCertificateToStore Lib "crypt32" (ByVal hCertStore As Long, ByVal dwCertEncodingType As Long, pbCertEncoded As Any, ByVal cbCertEncoded As Long, ByVal dwAddDisposition As Long, ppCertContext As Any) As Long
Private Declare Function CertCreateCertificateChainEngine Lib "crypt32" (pConfig As Any, phChainEngine As Long) As Long
Private Declare Function CertFreeCertificateChainEngine Lib "crypt32" (ByVal hChainEngine As Long) As Long
Private Declare Function CertGetCertificateChain Lib "crypt32" (ByVal hChainEngine As Long, ByVal pCertContext As Long, ByVal pTime As Long, ByVal hAdditionalStore As Long, pChainPara As Any, ByVal dwFlags As Long, ByVal pvReserved As Long, ppChainContext As Long) As Long
Private Declare Function CertFreeCertificateChain Lib "crypt32" (ByVal pChainContext As Long) As Long
Private Declare Function CertFindExtension Lib "crypt32" (ByVal pszObjId As String, ByVal cExtensions As Long, ByVal rgExtensions As Long) As Long
Private Declare Function CertFindCertificateInStore Lib "crypt32" (ByVal hCertStore As Long, ByVal dwCertEncodingType As Long, ByVal dwFindFlags As Long, ByVal dwFindType As Long, pvFindPara As Any, ByVal pPrevCertContext As Long) As Long
Private Declare Function CertSetCertificateContextProperty Lib "crypt32" (ByVal pCertContext As Long, ByVal dwPropId As Long, ByVal dwFlags As Long, pvData As Any) As Long
Private Declare Function CertAddCertificateContextToStore Lib "crypt32" (ByVal hCertStore As Long, ByVal pCertContext As Long, ByVal dwAddDisposition As Long, ppStoreContext As Any) As Long
Private Declare Function CryptQueryObject Lib "crypt32" (ByVal dwObjectType As Long, pvObject As Any, ByVal dwExpectedContentTypeFlags As Long, ByVal dwExpectedFormatTypeFlags As Long, ByVal dwFlags As Long, pdwMsgAndCertEncodingType As Long, pdwContentType As Long, pdwFormatType As Long, phCertStore As Long, phMsg As Long, ppvContext As Long) As Long
Private Declare Function CryptMsgClose Lib "crypt32" (ByVal hCryptMsg As Long) As Long
'--- cryptdlg
Private Declare Function CertSelectCertificate Lib "cryptdlg" Alias "CertSelectCertificateA" (pCertSelectInfo As Any) As Long
'--- NCrypt
Private Declare Function NCryptFreeObject Lib "ncrypt" (ByVal hKey As Long) As Long
Private Declare Function NCryptGetProperty Lib "ncrypt" (ByVal hObject As Long, ByVal pszProperty As Long, pbOutput As Any, ByVal cbOutput As Long, pcbResult As Long, ByVal dwFlags As Long) As Long
'--- BCrypt
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long

Private Type CRYPT_DATA_BLOB
    cbData              As Long
    pbData              As Long
End Type
Private Const sizeof_CRYPT_DATA_BLOB As Long = 8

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

Private Type CRYPT_KEY_PROV_INFO
    pwszContainerName   As Long
    pwszProvName        As Long
    dwProvType          As Long
    dwFlags             As Long
    cProvParam          As Long
    rgProvParam         As Long
    dwKeySpec           As Long
End Type

Private Type CERT_CONTEXT
    dwCertEncodingType  As Long
    pbCertEncoded       As Long
    cbCertEncoded       As Long
    pCertInfo           As Long
    hCertStore          As Long
End Type

Private Type CRYPT_PRIVATE_KEY_INFO
    dwVersion           As Long
    Algorithm           As CRYPT_ALGORITHM_IDENTIFIER
    PrivateKey          As CRYPT_DATA_BLOB
    pAttributes         As Long
End Type

Private Type CERT_ALT_NAME_ENTRY
    dwAltNameChoice     As Long
    pwszDNSName         As Long
    Padding             As Long
End Type

Private Type CERT_ALT_NAME_INFO
    cAltEntry           As Long
    rgAltEntry          As Long
End Type

Private Type FILETIME
    dwLowDateTime       As Long
    dwHighDateTime      As Long
End Type

Private Type CERT_INFO
    dwVersion           As Long
    SerialNumber        As CRYPT_DATA_BLOB
    SignatureAlgorithm  As CRYPT_ALGORITHM_IDENTIFIER
    Issuer              As CRYPT_DATA_BLOB
    NotBefore           As FILETIME
    NotAfter            As FILETIME
    Subject             As CRYPT_DATA_BLOB
    SubjectPublicKeyInfo As CERT_PUBLIC_KEY_INFO
    IssuerUniqueId      As CRYPT_BIT_BLOB
    SubjectUniqueId     As CRYPT_BIT_BLOB
    cExtension          As Long
    rgExtension         As Long
End Type

Private Type CERT_TRUST_STATUS
    dwErrorStatus       As Long
    dwInfoStatus        As Long
End Type

Private Type CERT_CHAIN_CONTEXT
    cbSize              As Long
    TrustStatus         As CERT_TRUST_STATUS
    cElems              As Long
    rgElem              As Long
    '--- more here
End Type

Private Type CTL_USAGE
    cUsageIdentifier    As Long
    rgpszUsageIdentifier As Long
End Type

Private Type CERT_USAGE_MATCH
    dwType              As Long
    Usage               As CTL_USAGE
End Type

Private Type CERT_CHAIN_PARA
    cbSize              As Long
    RequestedUsage      As CERT_USAGE_MATCH
End Type

Private Type CERT_EXTENSION
    pszObjId            As Long
    fCritical           As Long
    Value               As CRYPT_DATA_BLOB
End Type

Private Type CERT_CHAIN_ENGINE_CONFIG
    cbSize              As Long
    hRestrictedRoot     As Long
    hRestrictedTrust    As Long
    hRestrictedOther    As Long
    cAdditionalStore    As Long
    rghAdditionalStore  As Long
    dwFlags             As Long
    dwUrlRetrievalTimeout As Long
    MaximumCachedCertificates As Long
    CycleDetectionModulus As Long
    '--- following are Win7+ only
    hExclusiveRoot      As Long
    hExclusiveTrustedPeople As Long
    '--- following are Win8+ only
'    dwExclusiveFlags    As Long
End Type

Private Type CERT_CHAIN_ELEMENT
    cbSize              As Long
    pCertContext        As Long
    TrustStatus         As CERT_TRUST_STATUS
    pRevocationInfo     As Long
    pIssuanceUsage      As Long
    pApplicationUsage   As Long
    pwszExtendedErrorInfo As Long
End Type

Private Type CERT_RDN_ATTR
    pszObjId            As Long
    dwValueType         As Long
    cbData              As Long
    pbData              As Long
End Type
Private Const sizeof_CERT_RDN_ATTR As Long = 16

Private Type CERT_RDN
    cRDNAttr            As Long
    rgRDNAttr           As Long
    Buffer()            As CERT_RDN_ATTR
End Type

Private Type CERT_SELECT_STRUCT_W
    dwSize              As Long
    hWndParent          As Long
    hInstance           As Long
    pTemplateName       As Long
    dwFlags             As Long
    szTitle             As Long
    cCertStore          As Long
    arrayCertStore      As Long
    szPurposeOid        As Long
    cCertContext        As Long
    arrayCertContext    As Long
    lCustData           As Long
    pfnHook             As Long
    pfnFilter           As Long
    szHelpFileName      As Long
    dwHelpId            As Long
    hProv               As Long
End Type

Private Type CRYPT_ENCRYPTED_PRIVATE_KEY_INFO
    EncryptionAlgorithm As CRYPT_ALGORITHM_IDENTIFIER
    EncryptedPrivateKey As CRYPT_DATA_BLOB
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_CHR1                                  As String = "" '--- CHAR(1)
Private Const DEF_TIMEOUT                               As Long = 5000
Private Const LNG_FACILITY_WIN32                        As Long = &H80070000
Private Const LNG_STATUS_DATA_ERROR                     As Long = &HC000003E
'--- errors
Private Const ERR_NO_MATCHING_ALT_NAME                  As String = "No certificate subject name matches target host name"
Private Const ERR_NO_CERTIFICATE                        As String = "No certificate is available"
Private Const ERR_TRUST_IS_REVOKED                      As String = "Trust for this certificate or one of the certificates in the certificate chain has been revoked"
Private Const ERR_TRUST_IS_NOT_SIGNATURE_VALID          As String = "The certificate or one of the certificates in the certificate chain does not have a valid signature"
Private Const ERR_TRUST_IS_PARTIAL_CHAIN                As String = "The certificate chain is not complete"
Private Const ERR_TRUST_IS_UNTRUSTED_ROOT               As String = "The certificate or certificate chain is based on an untrusted root"
Private Const ERR_TRUST_IS_NOT_TIME_VALID               As String = "The certificate has expired"
Private Const ERR_TRUST_REVOCATION_STATUS_UNKNOWN       As String = "The revocation status of the certificate or one of the certificates in the certificate chain is unknown"
Private Const ERR_UNKNOWN_CAPI_MAGIC                    As String = "Unknown CAPI private key magic (%1)"
Private Const ERR_UNKNOWN_CERTIFICATECHAIN_ERROR_MASK   As String = "Unknown CertGetCertificateChain error mask (%1)"
Private Const ERR_UNKNOWN_OID                           As String = "Unknown %1 OID (%2)"
Private Const ERR_INCORRECT_PASSWORD                    As String = "Incorrect password"
Private Const ERR_NO_SERVER_COMPILED                    As String = "Server-side TLS not compiled (ASYNCSOCKET_NO_TLSSERVER = 1)"

Private WithEvents m_oAsyncSocket As cAsyncSocket
Attribute m_oAsyncSocket.VB_VarHelpID = -1
Private m_oSocket               As Object
Private m_bUseTls               As Boolean
Private m_bIsServer             As Boolean
Private m_sRemoteHostName       As String
Private m_eLocalFeatures        As UcsTlsLocalFeaturesEnum
Private m_uCtx                  As UcsTlsContext
Private m_hRootStore            As Long
Private m_oRootCa               As cTlsSocket
Private m_sAlpnProtocols        As String
Private m_lSendActual           As Long
Private m_lSendBytes            As Long
Private m_lLastSendBytes        As Long
Private m_baRecvBuffer()        As Byte
Private m_lRecvPos              As Long
Private m_baSendBuffer()        As Byte
Private m_lSendPos              As Long
Private m_lCallbackPtr          As Long
Private m_eRaisedEvent          As UcsAsyncSocketEventMaskEnum
Private m_lLastErrNumber        As Long
Private m_sLastErrSource        As String
Private m_sLastError            As String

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

'=========================================================================
' Error handling
'=========================================================================

Private Sub PrintError(sFunction As String)
        Debug.Print "Critical error: " & Err.Description & " [" & MODULE_NAME & "." & sFunction & "]"
End Sub

Private Sub ErrRaise(ByVal Number As Long, Optional Source As Variant, Optional Description As Variant)
    Err.Raise Number, Source, Description
End Sub

'=========================================================================
' Properties
'=========================================================================

Public Property Get Socket() As Object
    Set Socket = m_oSocket
End Property

Public Property Set Socket(oValue As Object)
    Set m_oSocket = oValue
End Property

Public Property Get SocketHandle() As Long
    SocketHandle = m_oSocket.SocketHandle
End Property

Public Property Get LastError() As VBA.ErrObject
    Const LNG_FACILITY_WIN32 As Long = &H80070000
    Dim lErrNumber      As Long
    Dim sErrSource      As String
    
    Set LastError = Err
    With LastError
        If m_lLastErrNumber <> 0 Then
            .Description = m_sLastError
            .Number = m_lLastErrNumber
            .Source = m_sLastErrSource
        Else
            .Description = TlsGetLastError(m_uCtx, lErrNumber, sErrSource)
            If LenB(.Description) <> 0 And lErrNumber <> 0 Then
                .Number = IIf(lErrNumber < 0, lErrNumber, lErrNumber Or LNG_FACILITY_WIN32)
                .Source = sErrSource
            ElseIf m_oSocket.HasPendingEvent Then
                .Number = 0
            Else
                Set LastError = m_oSocket.LastError
            End If
        End If
    End With
End Property

Public Property Get IsClosed() As Boolean
    If m_bUseTls Then
        IsClosed = TlsIsClosed(m_uCtx) Or TlsIsShutdown(m_uCtx)
    Else
        IsClosed = m_oSocket.IsClosed
    End If
End Property

Public Property Get AvailableBytes() As Long
    If m_bUseTls Then
        AvailableBytes = m_lRecvPos
    Else
        AvailableBytes = m_oSocket.AvailableBytes
    End If
End Property



Public Property Get HasPendingEvent() As Boolean
    HasPendingEvent = m_oSocket.HasPendingEvent
End Property

Public Property Get UseTls() As Boolean
    UseTls = m_bUseTls
End Property

Public Property Get IsServer() As Boolean
    IsServer = m_bIsServer
End Property

Public Property Get RemoteHostName() As String
    RemoteHostName = m_sRemoteHostName
End Property

Public Property Get LocalFeatures() As UcsTlsLocalFeaturesEnum
    LocalFeatures = m_eLocalFeatures
End Property

Public Property Get LocalCertificates() As Collection
    Set LocalCertificates = m_uCtx.LocalCertificates
End Property

Public Property Set LocalCertificates(oValue As Collection)
    Set m_uCtx.LocalCertificates = oValue
End Property

Public Property Get LocalPrivateKey() As Collection
    Set LocalPrivateKey = m_uCtx.LocalPrivateKey
End Property

Public Property Set LocalPrivateKey(oValue As Collection)
    Set m_uCtx.LocalPrivateKey = oValue
End Property

Public Property Get RemoteCertificates() As Collection
    Set RemoteCertificates = m_uCtx.RemoteCertificates
End Property

Public Property Get RemoteCertStatuses() As Collection
    Set RemoteCertStatuses = m_uCtx.RemoteCertStatuses
End Property

Public Property Get AlpnNegotiated() As String
    AlpnNegotiated = m_uCtx.AlpnNegotiated
End Property


Public Property Get SockOpt(ByVal OptionName As UcsAsyncSocketOptionNameEnum, Optional ByVal Level As UcsAsyncSocketOptionLevelEnum = ucsSolSocket) As Long
    SockOpt = m_oSocket.SockOpt(OptionName, Level)
End Property

Public Property Let SockOpt(ByVal OptionName As UcsAsyncSocketOptionNameEnum, Optional ByVal Level As UcsAsyncSocketOptionLevelEnum = ucsSolSocket, ByVal Value As Long)
    m_oSocket.SockOpt(OptionName, Level) = Value
End Property

Public Property Get CallbackWeakRef() As Object
    Call vbaObjSetAddref(CallbackWeakRef, m_lCallbackPtr)
End Property

Public Property Set CallbackWeakRef(oValue As Object)
    m_lCallbackPtr = ObjPtr(oValue)
End Property

Friend Property Get frRootStore() As Long
    If Not m_oRootCa Is Nothing Then
        frRootStore = m_oRootCa.frRootStore
    Else
        frRootStore = m_hRootStore
    End If
End Property

'=========================================================================
' Methods
'=========================================================================



Public Function Connect( _
            HostAddress As String, _
            ByVal HostPort As Long, _
            Optional ByVal UseTls As Boolean = True, _
            Optional ByVal LocalFeatures As UcsTlsLocalFeaturesEnum, _
            Optional RootCa As cTlsSocket, _
            Optional AlpnProtocols As String) As Boolean
    Const FUNC_NAME     As String = "Connect"
    Dim uEmpty          As UcsTlsContext
    
    On Error GoTo EH
    pvSetLastError
    If UseTls Then
        m_uCtx = uEmpty
    End If
    m_bUseTls = UseTls
    m_sRemoteHostName = HostAddress
    m_eLocalFeatures = LocalFeatures
    Set m_oRootCa = RootCa
    m_sAlpnProtocols = AlpnProtocols
    If Not m_oSocket.Connect(HostAddress, HostPort) Then
        GoTo QH
    End If
    '-- success
    Connect = True
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function

Public Function StartTls( _
            Optional RemoteHostName As String, _
            Optional ByVal LocalFeatures As UcsTlsLocalFeaturesEnum, _
            Optional RootCa As cTlsSocket, _
            Optional AlpnProtocols As String) As Boolean
    Const FUNC_NAME     As String = "StartTls"
    Dim uEmpty          As UcsTlsContext
    Dim bResult         As Boolean
    Dim baEmpty()       As Byte
    Dim cCerts          As Collection
    Dim cPrivKey        As Collection
    
    On Error GoTo EH
    pvSetLastError
    If TlsIsStarted(m_uCtx) Then
        GoTo QH
    End If
    m_uCtx = uEmpty
    m_bUseTls = True
    m_bIsServer = False
    If LenB(RemoteHostName) <> 0 Then
        m_sRemoteHostName = RemoteHostName
    End If
    If (LocalFeatures And ucsTlsSupportAll) = 0 Then
        m_eLocalFeatures = LocalFeatures Or ucsTlsSupportAll _
            Or IIf(OsVersion < ucsOsvXp, ucsTlsIgnoreServerCertificateErrors, 0) _
            Or IIf(OsVersion < ucsOsvWin8, ucsTlsIgnoreServerCertificateRevocation, 0)
    Else
        m_eLocalFeatures = LocalFeatures
    End If
    If Not RootCa Is Nothing Then
        Set m_oRootCa = RootCa
        If m_hRootStore <> 0 Then
            Call CertCloseStore(m_hRootStore, 0)
            m_hRootStore = 0
        End If
    End If
    If LenB(AlpnProtocols) <> 0 Then
        m_sAlpnProtocols = AlpnProtocols
    End If
    Set cCerts = LocalCertificates
    Set cPrivKey = LocalPrivateKey
    If Not TlsInitClient(m_uCtx, m_sRemoteHostName, m_eLocalFeatures, Me, m_sAlpnProtocols) Then
        GoTo QH
    End If
    Set LocalCertificates = cCerts
    Set LocalPrivateKey = cPrivKey
    bResult = TlsHandshake(m_uCtx, baEmpty, 0, m_baSendBuffer, m_lSendPos)
    If Not pvHandleSend() Then
        GoTo QH
    End If
    If Not bResult Then
        pvFireOnError LastError.Number, ucsSfdConnect
        GoTo QH
    End If
    '--- success
    StartTls = True
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function


Public Function ReceiveArray( _
            Buffer() As Byte, _
            Optional HostAddress As String = STR_CHR1, _
            Optional HostPort As Long) As Boolean
    Const FUNC_NAME     As String = "ReceiveArray"
    
    On Error GoTo EH
    pvSetLastError
    If m_bUseTls Then
        If m_lRecvPos = 0 Then
            If TlsIsClosed(m_uCtx) Then
                GoTo QH
            End If
            If Not pvHandleReceive() Then
                GoTo QH
            End If
        End If
        If m_lRecvPos > 0 Then
            Buffer = m_baRecvBuffer
            Erase m_baRecvBuffer
            m_lRecvPos = 0
        Else
            Buffer = vbNullString
        End If
        '--- success
        ReceiveArray = True
    Else
        ReceiveArray = m_oSocket.ReceiveArray(Buffer, HostAddress, HostPort)
    End If
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function

Public Function Receive( _
            ByVal BufPtr As Long, _
            ByVal BufLen As Long, _
            Optional HostAddress As String = STR_CHR1, _
            Optional HostPort As Long) As Long
    Const FUNC_NAME     As String = "Receive"
    
    On Error GoTo EH
    pvSetLastError
    If m_bUseTls Then
        If m_lRecvPos = 0 Then
            If TlsIsClosed(m_uCtx) Then
                GoTo QH
            End If
            If Not pvHandleReceive() Then
                GoTo QH
            End If
        End If
        If m_lRecvPos > 0 Then
            If m_lRecvPos <= BufLen Then
                Receive = m_lRecvPos
                Call CopyMemory(ByVal BufPtr, m_baRecvBuffer(0), Receive)
                Erase m_baRecvBuffer
                m_lRecvPos = 0
            Else
                Receive = BufLen
                Call CopyMemory(ByVal BufPtr, m_baRecvBuffer(0), Receive)
                m_lRecvPos = m_lRecvPos - BufLen
                Call CopyMemory(m_baRecvBuffer(0), m_baRecvBuffer(BufLen), m_lRecvPos)
            End If
        End If
    Else
        Receive = m_oSocket.Receive(BufPtr, BufLen, HostAddress, HostPort)
    End If
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function

Public Function SendText( _
            Text As String, _
            Optional HostAddress As String, _
            Optional ByVal HostPort As Long, _
            Optional ByVal CodePage As UcsAsyncSocketCodePageEnum = ucsScpUtf8) As Boolean
    Const FUNC_NAME     As String = "SendText"
    Dim baTemp()        As Byte
    
    On Error GoTo EH
    pvSetLastError
    If m_bUseTls Then
        baTemp = m_oSocket.ToTextArray(Text, CodePage)
        SendText = SendArray(baTemp, HostAddress, HostPort)
    Else
        SendText = m_oSocket.SendText(Text, HostAddress, HostPort, CodePage)
    End If
    Exit Function
EH:
    PrintError FUNC_NAME
End Function

Public Function SendArray( _
            Buffer() As Byte, _
            Optional HostAddress As String, _
            Optional ByVal HostPort As Long) As Boolean
    Const FUNC_NAME     As String = "SendArray"
    Dim lInputSize      As Long
    
    On Error GoTo EH
    pvSetLastError
    If m_bUseTls Then
        If TlsIsClosed(m_uCtx) Then
            GoTo QH
        End If
        lInputSize = pvArraySize(Buffer)
        m_lSendBytes = m_lSendBytes + lInputSize
        If Not TlsSend(m_uCtx, Buffer, lInputSize, m_baSendBuffer, m_lSendPos) Then
            pvFireOnError LastError.Number, ucsSfdWrite
            GoTo QH
        End If
        If TlsIsReady(m_uCtx) Then
            If Not pvHandleSend() Then
                GoTo QH
            End If
        End If
        '--- success
        SendArray = True
    Else
        SendArray = m_oSocket.SendArray(Buffer, HostAddress, HostPort)
    End If
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function

Public Function Send( _
            ByVal BufPtr As Long, _
            ByVal BufLen As Long, _
            Optional HostAddress As String, _
            Optional ByVal HostPort As Long) As Long
    Const FUNC_NAME     As String = "Send"
    Dim baBuffer()      As Byte
    
    On Error GoTo EH
    pvSetLastError
    If BufLen = 0 Then
        '--- do nothing
    ElseIf m_bUseTls Then
        pvWriteBuffer baBuffer, 0, BufPtr, BufLen
        If Not SendArray(baBuffer) Then
            Send = -1
        Else
            Send = BufLen
        End If
    Else
        Send = m_oSocket.Send(BufPtr, BufLen, HostAddress, HostPort)
    End If
    Exit Function
EH:
    PrintError FUNC_NAME
End Function

Public Function ShutDown() As Boolean
    Const FUNC_NAME     As String = "ShutDown"
    
    On Error GoTo EH
    pvSetLastError
    If m_bUseTls Then
        If TlsIsReady(m_uCtx) And Not TlsIsShutdown(m_uCtx) Then
            If Not pvHandleShutdown() Then
                GoTo QH
            End If
        End If
        pvFlushSend DEF_TIMEOUT
        pvResetSendBuffer
        m_oSocket.Close_
        '--- success
        ShutDown = True
    Else
        ShutDown = m_oSocket.ShutDown
    End If
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function

Public Function GetErrorDescription(ByVal ErrorCode As Long) As String
    If ErrorCode = vbObjectError Then
        GetErrorDescription = TlsGetLastError(m_uCtx)
    Else
        GetErrorDescription = m_oSocket.GetErrorDescription(ErrorCode)
    End If
End Function

Public Sub Close_()
    pvSetLastError
    If m_bUseTls Then
        If TlsIsReady(m_uCtx) And Not TlsIsShutdown(m_uCtx) Then
            pvHandleShutdown
        End If
        pvFlushSend DEF_TIMEOUT
        pvResetSendBuffer
    End If
    m_oSocket.Close_
End Sub

Public Sub PostEvent(ByVal EventMask As UcsAsyncSocketEventMaskEnum, Optional ByVal Immediate As Boolean)
    If Immediate Then
        Select Case EventMask
        Case ucsSfdRead
            pvFireOnReceive
        Case ucsSfdWrite
            pvFireOnSend
        Case ucsSfdConnect
            pvFireOnConnect
        Case ucsSfdClose
            pvFireOnClose
            TlsTerminate m_uCtx
        End Select
        pvFireAfterNotify EventMask
        If EventMask = ucsSfdRead And AvailableBytes = 0 Then
            If m_oSocket.AvailableBytes > 0 Then
                pvFireOnReceive
                pvFireAfterNotify EventMask
            End If
            m_oSocket.Receive 0, 0 '--- enable FD_READ notification
        End If
    Else
        m_oSocket.PostEvent EventMask, Immediate
    End If
End Sub

'= forwarded =============================================================

Public Function Create( _
            Optional ByVal SocketPort As Long, _
            Optional ByVal SocketType As UcsAsyncSocketTypeEnum = ucsSckStream, _
            Optional ByVal EventMask As UcsAsyncSocketEventMaskEnum = ucsSfdAll, _
            Optional SocketAddress As String) As Boolean
    pvSetLastError
    If m_bUseTls Then
        If IsClosed And Not m_oSocket.IsClosed Then
            m_oSocket.Close_
        End If
    End If
    Create = m_oSocket.Create(SocketPort, SocketType, EventMask, SocketAddress)
End Function









Public Function ToTextArray(sText As String, Optional ByVal CodePage As UcsAsyncSocketCodePageEnum = ucsScpUtf8) As Byte()
    ToTextArray = m_oSocket.ToTextArray(sText, CodePage)
End Function




'= sync ==================================================================


'= private ===============================================================

Private Function pvHandleConnect() As Boolean
    Const FUNC_NAME     As String = "pvHandleConnect"
    
    On Error GoTo EH
    If Not StartTls(m_sRemoteHostName, m_eLocalFeatures) Then
        GoTo QH
    End If
    '--- success
    pvHandleConnect = True
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function

Private Function pvHandleReceive(Optional ByVal Flush As Boolean) As Boolean
    Const FUNC_NAME     As String = "pvHandleReceive"
    Dim baRecv()        As Byte
    Dim bResult         As Boolean
    Dim lPrevSize       As Long
    Dim sError          As String
    
    On Error GoTo EH
    bResult = True
    lPrevSize = m_lRecvPos
    Do
        If TlsIsClosed(m_uCtx) Then
            Exit Do
        End If
        If Not m_oSocket.ReceiveArray(baRecv) Then
            Exit Do
        End If
        Do While Not TlsIsReady(m_uCtx) And pvArraySize(baRecv) > 0
            bResult = TlsHandshake(m_uCtx, baRecv, -1, m_baSendBuffer, m_lSendPos)
            If Not pvHandleSend() Then
                GoTo QH
            End If
            If Not bResult Then
                pvFireOnError LastError.Number, ucsSfdRead
            End If
            If TlsIsClosed(m_uCtx) Then
                If pvFireBeforeNotify(ucsSfdClose) Then
                    pvFireOnClose
                    pvFireAfterNotify ucsSfdClose
                End If
                GoTo QH
            End If
            If Not TlsIsReady(m_uCtx) Or Not bResult Then
                GoTo QH
            End If
            If Not m_bIsServer Then
                If (LocalFeatures And ucsTlsIgnoreServerCertificateErrors) <> 0 Then
                ElseIf RemoteCertificates Is Nothing Then
                    pvSetLastError vbObjectError, MODULE_NAME & "." & FUNC_NAME, ERR_NO_CERTIFICATE
                    pvFireOnError vbObjectError, ucsSfdRead
                    GoTo QH
                ElseIf Not pvPkiCertValidate(RemoteHostName, RemoteCertificates, RemoteCertStatuses, frRootStore, sError) Then
                    pvSetLastError vbObjectError, MODULE_NAME & ".pvPkiCertValidate", sError
                    pvFireOnError vbObjectError, ucsSfdRead
                    GoTo QH
                End If
            End If
            If pvFireBeforeNotify(ucsSfdConnect) Then
                pvFireOnConnect
                pvFireAfterNotify ucsSfdConnect
            End If
            If Not m_bIsServer Then
                If pvFireBeforeNotify(ucsSfdWrite) Then
                    pvFireOnSend
                    pvFireAfterNotify ucsSfdWrite
                End If
            End If
            bResult = m_oSocket.ReceiveArray(baRecv)
            If Not bResult Then
                Exit Do
            End If
        Loop
        bResult = TlsReceive(m_uCtx, baRecv, -1, m_baRecvBuffer, m_lRecvPos, m_baSendBuffer, m_lSendPos)
        Call pvHandleSend
        If Not bResult Then
            Exit Do
        End If
    Loop While Flush And pvArraySize(baRecv) > 0
    If m_lRecvPos > lPrevSize Then
        If pvFireBeforeNotify(ucsSfdRead) Then
            pvFireOnReceive
            pvFireAfterNotify ucsSfdRead
        End If
    End If
    If Not bResult Then
        pvFireOnError LastError.Number, ucsSfdRead
        GoTo QH
    End If
    '--- success
    pvHandleReceive = True
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function

Private Function pvHandleSend() As Boolean
    Const FUNC_NAME     As String = "pvHandleSend"
    Dim lBytes          As Long
    Dim lBufferSize     As Long
    
    On Error GoTo EH
    lBufferSize = m_oSocket.SockOpt(ucsSsoSendBuffer)
    Do While m_lSendActual < m_lSendPos
        lBytes = IIf(m_lSendPos - m_lSendActual > lBufferSize, lBufferSize, m_lSendPos - m_lSendActual)
        lBytes = m_oSocket.Send(VarPtr(m_baSendBuffer(m_lSendActual)), lBytes)
        If m_oSocket.HasPendingEvent Then
            Exit Do
        ElseIf lBytes < 0 Then
            GoTo QH
        Else
            m_lSendActual = m_lSendActual + lBytes
        End If
    Loop
    If m_lSendActual > 0 Then
        If m_lSendActual >= m_lSendPos Then
            m_lSendActual = 0
            m_lSendPos = 0
            m_eRaisedEvent = m_eRaisedEvent Or ucsSfdWrite
        End If
    End If
    '--- success
    pvHandleSend = True
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function

Private Function pvHandleShutdown() As Boolean
    Const FUNC_NAME     As String = "pvHandleShutdown"
    
    On Error GoTo EH
    If Not TlsShutdown(m_uCtx, m_baSendBuffer, m_lSendPos) Then
        pvFireOnError LastError.Number, ucsSfdWrite
        GoTo QH
    End If
    If Not pvHandleSend() Then
        GoTo QH
    End If
    '--- success
    pvHandleShutdown = True
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function

Private Function pvFlushSend(ByVal Timeout As Long) As Boolean
    Const FUNC_NAME     As String = "pvFlushSend"
    Dim dblTimer        As Double
    Dim lElapsed        As Long
    
    On Error GoTo EH
    dblTimer = TimerEx
    Do While m_lSendActual < m_lSendPos
        If Not pvHandleSend() Then
            GoTo QH
        End If
        If m_lSendActual >= m_lSendPos Then
            Exit Do
        End If
            GoTo QH
    Loop
    '--- success
    pvFlushSend = True
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
    Resume QH
End Function

Private Sub pvResetSendBuffer()
    Erase m_baSendBuffer
    m_lSendPos = 0
    m_lSendActual = 0
    m_lSendBytes = 0
End Sub

Private Function pvSetLastError( _
            Optional ByVal ErrNumber As Long, _
            Optional ErrSource As String, _
            Optional ErrDescription As String)
    m_lLastErrNumber = ErrNumber
    m_sLastErrSource = ErrSource
    If LenB(ErrDescription) <> 0 Then
        m_sLastError = ErrDescription
    Else
        m_sLastError = GetErrorDescription(ErrNumber)
    End If
    '--- ToDo: use TlsSetLastError
    m_uCtx.LastErrNumber = m_lLastErrNumber
    m_uCtx.LastErrSource = m_sLastErrSource
    m_uCtx.LastError = m_sLastError
End Function

Private Sub pvFireOnResolve(IpAddress As String)
    Dim oCallback       As Object
    
    Set oCallback = CallbackWeakRef
    m_eRaisedEvent = m_eRaisedEvent Or [_ucsSfdResolve]
    RaiseEvent OnResolve(IpAddress)
    If Not oCallback Is Nothing Then
        On Error Resume Next
        Call oCallback.NotifyOnResolve(IpAddress)
        On Error GoTo 0
    End If
End Sub

Private Sub pvFireOnClose()
    Dim oCallback       As Object
    
    Set oCallback = CallbackWeakRef
    m_eRaisedEvent = m_eRaisedEvent Or ucsSfdClose
    RaiseEvent OnClose
    If Not oCallback Is Nothing Then
        On Error Resume Next
        Call oCallback.NotifyOnClose
        On Error GoTo 0
    End If
End Sub

Private Sub pvFireOnConnect()
    Dim oCallback       As Object
    
    Set oCallback = CallbackWeakRef
    m_eRaisedEvent = m_eRaisedEvent Or ucsSfdConnect
    RaiseEvent OnConnect
    If Not oCallback Is Nothing Then
        On Error Resume Next
        Call oCallback.NotifyOnConnect
        On Error GoTo 0
    End If
End Sub

Private Sub pvFireOnReceive()
    Dim oCallback       As Object
    
    Set oCallback = CallbackWeakRef
    m_eRaisedEvent = m_eRaisedEvent Or ucsSfdRead
    RaiseEvent OnReceive
    If Not oCallback Is Nothing Then
        On Error Resume Next
        Call oCallback.NotifyOnReceive
        On Error GoTo 0
    End If
End Sub

Private Sub pvFireOnSend()
    Dim oCallback       As Object
    
    Set oCallback = CallbackWeakRef
    m_eRaisedEvent = m_eRaisedEvent Or ucsSfdWrite
    RaiseEvent OnSend
    If Not oCallback Is Nothing Then
        On Error Resume Next
        Call oCallback.NotifyOnSend
        On Error GoTo 0
    End If
End Sub

Private Sub pvFireOnError(ByVal ErrorCode As Long, ByVal EventMask As UcsAsyncSocketEventMaskEnum)
    Dim oCallback       As Object
    
    With m_oSocket.LastError
        If .Number <> 0 Then
            '--- ToDo: use TlsSetLastError
            m_uCtx.LastErrNumber = .Number
            m_uCtx.LastErrSource = .Source
            m_uCtx.LastError = .Description
        End If
    End With
    Set oCallback = CallbackWeakRef
    RaiseEvent OnError(ErrorCode, EventMask)
    If Not oCallback Is Nothing Then
        On Error Resume Next
        Call oCallback.NotifyOnError(ErrorCode, EventMask)
        On Error GoTo 0
    End If
End Sub

Private Sub pvFireOnMessagePending(Handled As Boolean)
    Dim oCallback       As Object
    
    Set oCallback = CallbackWeakRef
    RaiseEvent OnMessagePending(Handled)
    If Not oCallback Is Nothing Then
        On Error Resume Next
        Call oCallback.NotifyOnMessagePending(Handled)
        On Error GoTo 0
    End If
End Sub

Private Function pvFireBeforeNotify(ByVal EventMask As UcsAsyncSocketEventMaskEnum) As Boolean
    Dim oCallback       As Object
    
    Set oCallback = CallbackWeakRef
    RaiseEvent BeforeNotify(EventMask, pvFireBeforeNotify)
    If Not oCallback Is Nothing Then
        On Error Resume Next
        Call oCallback.NotifyBeforeNotify(EventMask, pvFireBeforeNotify)
        On Error GoTo 0
    End If
    pvFireBeforeNotify = Not pvFireBeforeNotify
End Function

Private Sub pvFireAfterNotify(ByVal EventMask As UcsAsyncSocketEventMaskEnum)
    Dim oCallback       As Object
    
    Set oCallback = CallbackWeakRef
    RaiseEvent AfterNotify(EventMask)
    If Not oCallback Is Nothing Then
        On Error Resume Next
        Call oCallback.NotifyAfterNotify(EventMask)
        On Error GoTo 0
    End If
End Sub

Public Function FireOnCertificate(Issuers As Collection) As Boolean
Attribute FireOnCertificate.VB_MemberFlags = "40"
    Dim oCallback       As Object
    
    Set oCallback = CallbackWeakRef
    RaiseEvent OnCertificate(Issuers, FireOnCertificate)
    If Not oCallback Is Nothing Then
        On Error Resume Next
        Call oCallback.NotifyOnCertificate(Issuers, FireOnCertificate)
        On Error GoTo 0
    End If
End Function


'= callbacks =============================================================

Public Sub NotifyOnConnect()
Attribute NotifyOnConnect.VB_MemberFlags = "40"
    m_oAsyncSocket_OnConnect
End Sub

Public Sub NotifyOnReceive()
Attribute NotifyOnReceive.VB_MemberFlags = "40"
    m_oAsyncSocket_OnReceive
End Sub

Public Sub NotifyOnSend()
Attribute NotifyOnSend.VB_MemberFlags = "40"
    m_oAsyncSocket_OnSend
End Sub

Public Sub NotifyOnClose()
Attribute NotifyOnClose.VB_MemberFlags = "40"
    m_oAsyncSocket_OnClose
End Sub

Public Sub NotifyOnError(ByVal ErrorCode As Long, ByVal EventMask As UcsAsyncSocketEventMaskEnum)
Attribute NotifyOnError.VB_MemberFlags = "40"
    m_oAsyncSocket_OnError ErrorCode, EventMask
End Sub

Public Sub NotifyOnMessagePending(Handled As Boolean)
Attribute NotifyOnMessagePending.VB_MemberFlags = "40"
    m_oAsyncSocket_OnMessagePending Handled
End Sub

Public Sub NotifyBeforeNotify(ByVal EventMask As UcsAsyncSocketEventMaskEnum, Cancel As Boolean)
Attribute NotifyBeforeNotify.VB_MemberFlags = "40"
    m_oAsyncSocket_BeforeNotify EventMask, Cancel
End Sub

Public Sub NotifyAfterNotify(ByVal EventMask As UcsAsyncSocketEventMaskEnum)
Attribute NotifyAfterNotify.VB_MemberFlags = "40"
    m_oAsyncSocket_AfterNotify EventMask
End Sub

'=========================================================================
' Socket events
'=========================================================================

Private Sub m_oAsyncSocket_OnConnect()
    Const FUNC_NAME     As String = "m_oAsyncSocket_OnConnect"
    
    On Error GoTo EH
    If m_bUseTls Then
        If Not pvHandleConnect() Then
            GoTo QH
        End If
    Else
        pvFireOnConnect
    End If
QH:
    Exit Sub
EH:
    PrintError FUNC_NAME
    Resume QH
End Sub

Private Sub m_oAsyncSocket_OnReceive()
    Const FUNC_NAME     As String = "m_oAsyncSocket_OnReceive"
    
    On Error GoTo EH
    If m_bUseTls Then
        If m_lRecvPos = 0 Or TlsIsShutdown(m_uCtx) Then
            If Not pvHandleReceive() Then
                GoTo QH
            End If
        End If
    Else
        pvFireOnReceive
    End If
QH:
    Exit Sub
EH:
    PrintError FUNC_NAME
    Resume QH
End Sub

Private Sub m_oAsyncSocket_OnSend()
    Const FUNC_NAME     As String = "m_oAsyncSocket_OnSend"
    
    On Error GoTo EH
    If m_bUseTls Then
        If Not TlsIsReady(m_uCtx) Then
            GoTo QH
        End If
        If Not pvHandleSend() Then
            GoTo QH
        End If
        If m_lSendPos = 0 Then
            m_lLastSendBytes = m_lSendBytes
            m_lSendBytes = 0
            If pvFireBeforeNotify(ucsSfdWrite) Then
                pvFireOnSend
                pvFireAfterNotify ucsSfdWrite
            End If
        End If
    Else
        pvFireOnSend
    End If
QH:
    Exit Sub
EH:
    PrintError FUNC_NAME
    Resume QH
End Sub

Private Sub m_oAsyncSocket_OnClose()
    Const FUNC_NAME     As String = "m_oAsyncSocket_OnClose"
    
    On Error GoTo EH
    If m_bUseTls Then
        If Not pvHandleReceive(Flush:=True) Then
            '--- do nothing
        End If
        If pvFireBeforeNotify(ucsSfdClose) Then
            pvFireOnClose
            TlsTerminate m_uCtx
            pvFireAfterNotify ucsSfdClose
        End If
    Else
        pvFireOnClose
    End If
QH:
    Exit Sub
EH:
    PrintError FUNC_NAME
    Resume QH
End Sub

Private Sub m_oAsyncSocket_OnError(ByVal ErrorCode As Long, ByVal EventMask As UcsAsyncSocketEventMaskEnum)
    pvFireOnError ErrorCode, EventMask
End Sub

Private Sub m_oAsyncSocket_OnMessagePending(Handled As Boolean)
    pvFireOnMessagePending Handled
End Sub

Private Sub m_oAsyncSocket_OnResolve(IpAddress As String)
    pvFireOnResolve IpAddress
End Sub

Private Sub m_oAsyncSocket_BeforeNotify(ByVal EventMask As UcsAsyncSocketEventMaskEnum, Cancel As Boolean)
    If Not m_bUseTls Then
        Cancel = Not pvFireBeforeNotify(EventMask)
    End If
End Sub

Private Sub m_oAsyncSocket_AfterNotify(ByVal EventMask As UcsAsyncSocketEventMaskEnum)
    Const FUNC_NAME     As String = "m_oAsyncSocket_AfterNotify"
    
    On Error GoTo EH
    If m_bUseTls Then
        If EventMask = ucsSfdRead And AvailableBytes = 0 Then
            m_oSocket.Receive 0, 0 '--- enable FD_READ notification
        End If
    Else
        pvFireAfterNotify EventMask
    End If
    Exit Sub
EH:
    PrintError FUNC_NAME
    Resume Next
End Sub

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Set m_oSocket = New cAsyncSocket
    Set m_oAsyncSocket = m_oSocket
End Sub

Private Sub Class_Terminate()
    Set m_oSocket = Nothing
    Set m_oAsyncSocket = Nothing
    If m_hRootStore <> 0 Then
        Call CertCloseStore(m_hRootStore, 0)
    End If
End Sub

'=========================================================================
' PKI
'=========================================================================





'= private ===============================================================








Private Function pvPkiCertValidate(ByVal sHostName As String, cCerts As Collection, cStatuses As Collection, ByVal hRootStore As Long, sError As String) As Boolean
    Const FUNC_NAME     As String = "pvPkiCertValidate"
    Dim hCertStore      As Long
    Dim lIdx            As Long
    Dim baCert()        As Byte
    Dim pCertContext    As Long
    Dim pLeafContext    As Long
    Dim vElem           As Variant
    Dim sDnsName        As String
    Dim bMatched        As Boolean
    Dim uProp           As CRYPT_DATA_BLOB
    Dim hResult         As Long
    Dim sApiSource      As String
    Dim vErr            As Variant
    
    On Error GoTo EH
    '--- load server X.509 certificates to an in-memory certificate store
    hCertStore = CertOpenStore(CERT_STORE_PROV_MEMORY, 0, 0, CERT_STORE_CREATE_NEW_FLAG, 0)
    If hCertStore = 0 Then
        hResult = Err.LastDllError
        sApiSource = "CertOpenStore"
        GoTo QH
    End If
    For lIdx = 1 To pvCollectionCount(cCerts)
        baCert = cCerts.Item(lIdx)
        If CertAddEncodedCertificateToStore(hCertStore, X509_ASN_ENCODING, baCert(0), UBound(baCert) + 1, CERT_STORE_ADD_USE_EXISTING, pCertContext) = 0 Then
            hResult = Err.LastDllError
            sApiSource = "CertAddEncodedCertificateToStore"
            GoTo QH
        End If
        If SearchCollection(cStatuses, lIdx, RetVal:=baCert) Then
            If pvArraySize(baCert) > 0 Then
                uProp.cbData = pvArraySize(baCert)
                uProp.pbData = VarPtr(baCert(0))
                If CertSetCertificateContextProperty(pCertContext, CERT_OCSP_RESPONSE_PROP_ID, CERT_SET_PROPERTY_IGNORE_PERSIST_ERROR_FLAG, uProp) = 0 Then
                    hResult = Err.LastDllError
                    sApiSource = "CertSetCertificateContextProperty(CERT_OCSP_RESPONSE_PROP_ID)"
                    GoTo QH
                End If
            End If
        End If
        If lIdx = 1 Then
            pLeafContext = pCertContext
        Else
            Call CertFreeCertificateContext(pCertContext)
        End If
        pCertContext = 0
    Next
    '--- search remote host FQDN in server X.509 certificate's "Subject Alternative Name" list of DNS names (incl. wildcards)
    '---   must be the first one as this is the certificate the handshake signature was verified with
    sHostName = LCase$(sHostName)
    sError = Replace(ERR_NO_MATCHING_ALT_NAME, "%1", sHostName)
    If pLeafContext = 0 Then
        GoTo QH
    End If
    For Each vElem In pvPkiCertGetSubjectAltName2(pLeafContext, CERT_ALT_NAME_DNS_NAME)
        sDnsName = LCase$(vElem)
        If Left$(sDnsName, 1) = "*" Then
            If sHostName Like sDnsName And Not sHostName Like "*." & sDnsName Then
                bMatched = True
                Exit For
            End If
        Else
            If sHostName = sDnsName Or "www." & sHostName = sDnsName Then
                bMatched = True
                Exit For
            End If
        End If
    Next
    If Not bMatched Then
        GoTo QH
    End If
    sError = vbNullString
    If Not pvPkiCertBuildChain(pLeafContext, hCertStore, hRootStore, sError) Then
        GoTo QH
    End If
    '--- success
    pvPkiCertValidate = True
QH:
    On Error GoTo 0
    If pCertContext <> 0 Then
        Call CertFreeCertificateContext(pCertContext)
    End If
    If pLeafContext <> 0 Then
        Call CertFreeCertificateContext(pLeafContext)
    End If
    If hCertStore <> 0 Then
        Call CertCloseStore(hCertStore, 0)
    End If
    If LenB(sApiSource) <> 0 Then
        ErrRaise IIf(hResult < 0, hResult, hResult Or LNG_FACILITY_WIN32), FUNC_NAME & "." & sApiSource
    End If
    If IsArray(vErr) Then
        ErrRaise vErr(0), vErr(1), vErr(2)
    End If
    Exit Function
EH:
    vErr = Array(Err.Number, Err.Source, Err.Description)
    PrintError FUNC_NAME
    Resume QH
End Function

Private Function pvPkiCertGetSubjectAltName2(ByVal pCertContext As Long, ByVal lNameForm As Long) As Variant
    Dim lIdx            As Long
    Dim lPtr            As Long
    Dim uInfo           As CERT_INFO
    Dim uExtension      As CERT_EXTENSION
    Dim lAltInfoPtr     As Long
    Dim uAltInfo        As CERT_ALT_NAME_INFO
    Dim uEntry          As CERT_ALT_NAME_ENTRY
    Dim vRetVal         As Variant

    vRetVal = Array()
    Call CopyMemory(lPtr, ByVal UnsignedAdd(pCertContext, 12), LenB(lPtr))          '--- dereference pCertContext->pCertInfo->cExtension
    Call CopyMemory(uInfo, ByVal lPtr, LenB(uInfo))
    lPtr = CertFindExtension(szOID_SUBJECT_ALT_NAME2, uInfo.cExtension, uInfo.rgExtension)
    If lPtr = 0 Then
        GoTo QH
    End If
    Call CopyMemory(uExtension, ByVal lPtr, LenB(uExtension))
    If CryptDecodeObjectEx(X509_ASN_ENCODING Or PKCS_7_ASN_ENCODING, szOID_SUBJECT_ALT_NAME2, ByVal uExtension.Value.pbData, uExtension.Value.cbData, _
            CRYPT_DECODE_ALLOC_FLAG Or CRYPT_DECODE_NOCOPY_FLAG Or CRYPT_DECODE_SHARE_OID_STRING_FLAG, 0, lAltInfoPtr, 0) = 0 Then
        GoTo QH
    End If
    Debug.Assert lAltInfoPtr <> 0
    Call CopyMemory(uAltInfo, ByVal lAltInfoPtr, LenB(uAltInfo))
    For lIdx = 0 To uAltInfo.cAltEntry - 1
        lPtr = UnsignedAdd(uAltInfo.rgAltEntry, lIdx * LenB(uEntry))                '--- dereference lAltInfoPtr->rgAltEntry[lidx].dwAltNameChoice
        Call CopyMemory(uEntry, ByVal lPtr, LenB(uEntry))
        If uEntry.dwAltNameChoice = lNameForm Then
            ReDim Preserve vRetVal(0 To UBound(vRetVal) + 1) As Variant
            vRetVal(UBound(vRetVal)) = pvToStringW(uEntry.pwszDNSName)
        End If
    Next
    lAltInfoPtr = LocalFree(lAltInfoPtr)
    Debug.Assert lAltInfoPtr = 0
QH:
    pvPkiCertGetSubjectAltName2 = vRetVal
End Function

Private Function pvPkiCertBuildChain(ByVal pCertContext As Long, ByVal hCertStore As Long, ByVal hRootStore As Long, sError As String) As Boolean
    Const FUNC_NAME     As String = "pvPkiCertBuildChain"
    Dim hStores(0 To 1) As Long
    Dim hChainEngine    As Long
    Dim uEngineConfig   As CERT_CHAIN_ENGINE_CONFIG
    Dim pChainContext   As Long
    Dim lPtr            As Long
    Dim dwErrorStatus   As Long
    Dim dwFlags         As Long
    Dim uChainParams    As CERT_CHAIN_PARA
    Dim uChain          As CERT_CHAIN_CONTEXT
    Dim uChainSmall     As CERT_CHAIN_CONTEXT
    Dim uChainElem      As CERT_CHAIN_ELEMENT
    Dim pExistContext   As Long
    Dim lIdx            As Long
    Dim lElemIdx        As Long
    Dim lElemStatus     As Long
    Dim hResult         As Long
    Dim sApiSource      As String
    Dim vErr            As Variant
    
    On Error GoTo EH
    '--- build custom chain engine that trusts the additional stores if provided
    uEngineConfig.cbSize = LenB(uEngineConfig) - IIf(OsVersion < ucsOsvWin7, 8, 0)
    If hCertStore <> 0 Then
        hStores(lIdx) = hCertStore: lIdx = lIdx + 1
    End If
    If hRootStore <> 0 Then
        hStores(lIdx) = hRootStore: lIdx = lIdx + 1
    End If
    uEngineConfig.cAdditionalStore = lIdx
    uEngineConfig.rghAdditionalStore = VarPtr(hStores(0))
    uEngineConfig.dwFlags = CERT_CHAIN_CACHE_END_CERT
    uEngineConfig.hExclusiveRoot = hRootStore
    If CertCreateCertificateChainEngine(uEngineConfig, hChainEngine) = 0 Then
        hResult = Err.LastDllError
        sApiSource = "CertCreateCertificateChainEngine"
        GoTo QH
    End If
    '--- for the matched server certificate try to build a chain of certificates from the ones in the in-memory certificate store
    '---    and check this chain for revocation, expiry or missing link to a trust anchor
    uChainParams.cbSize = LenB(uChainParams)
    dwFlags = IIf((m_eLocalFeatures And ucsTlsIgnoreServerCertificateRevocation) <> 0, 0, CERT_CHAIN_REVOCATION_CHECK_CHAIN Or CERT_CHAIN_REVOCATION_CHECK_CHAIN_EXCLUDE_ROOT)
    If CertGetCertificateChain(hChainEngine, pCertContext, 0, 0, uChainParams, dwFlags, 0, pChainContext) = 0 Then
        hResult = Err.LastDllError
        sApiSource = "CertGetCertificateChain"
        GoTo QH
    End If
    Debug.Assert pChainContext <> 0
    Call CopyMemory(uChain, ByVal pChainContext, LenB(uChain))
    For lIdx = 0 To uChain.cElems - 1
        '--- dereference pChainContext->rgpChain[lidx]->TrustStatus.dwErrorStatus
        Call CopyMemory(lPtr, ByVal UnsignedAdd(uChain.rgElem, lIdx * LenB(lPtr)), LenB(lPtr))
        Debug.Assert lPtr <> 0
        Call CopyMemory(uChainSmall, ByVal lPtr, LenB(uChainSmall))
        dwErrorStatus = uChainSmall.TrustStatus.dwErrorStatus And Not CERT_TRUST_IS_NOT_TIME_NESTED
        If hRootStore <> 0 And uChainSmall.cElems > 0 Then
            '--- check if the last certificate in the chain is from our custom hRootStore and remove untrusted flags from status
            Call CopyMemory(lPtr, ByVal UnsignedAdd(uChainSmall.rgElem, (uChainSmall.cElems - 1) * LenB(lPtr)), LenB(lPtr))
            Call CopyMemory(uChainElem, ByVal lPtr, LenB(uChainElem))
            pExistContext = CertFindCertificateInStore(hRootStore, X509_ASN_ENCODING, 0, CERT_FIND_EXISTING, ByVal uChainElem.pCertContext, 0)
            If pExistContext <> 0 Then
                Call CertFreeCertificateContext(pExistContext)
                pExistContext = 0
                lElemStatus = 0
                For lElemIdx = 0 To uChainSmall.cElems - 2
                    Call CopyMemory(lPtr, ByVal UnsignedAdd(uChainSmall.rgElem, lElemIdx * LenB(lPtr)), LenB(lPtr))
                    Call CopyMemory(uChainElem, ByVal lPtr, LenB(uChainElem))
                    lElemStatus = lElemStatus Or uChainElem.TrustStatus.dwErrorStatus
                Next
                dwErrorStatus = dwErrorStatus And Not CERT_TRUST_IS_UNTRUSTED_ROOT
                If (lElemStatus And CERT_TRUST_IS_NOT_SIGNATURE_VALID) = 0 Then
                    dwErrorStatus = dwErrorStatus And Not CERT_TRUST_IS_NOT_SIGNATURE_VALID
                End If
            End If
        End If
        If dwErrorStatus = 0 Then
            '--- success
            pvPkiCertBuildChain = True
            Exit For
        ElseIf (dwErrorStatus And CERT_TRUST_IS_NOT_TIME_VALID) <> 0 Then
            sError = ERR_TRUST_IS_NOT_TIME_VALID
        ElseIf (dwErrorStatus And CERT_TRUST_IS_REVOKED) <> 0 Then
            sError = ERR_TRUST_IS_REVOKED
        ElseIf (dwErrorStatus And CERT_TRUST_IS_NOT_SIGNATURE_VALID) <> 0 Then
            sError = ERR_TRUST_IS_NOT_SIGNATURE_VALID
        ElseIf (dwErrorStatus And CERT_TRUST_IS_UNTRUSTED_ROOT) <> 0 Then
            sError = ERR_TRUST_IS_UNTRUSTED_ROOT
        ElseIf (dwErrorStatus And CERT_TRUST_REVOCATION_STATUS_UNKNOWN) <> 0 Then
            sError = ERR_TRUST_REVOCATION_STATUS_UNKNOWN
        ElseIf (dwErrorStatus And CERT_TRUST_IS_PARTIAL_CHAIN) <> 0 Then
            sError = ERR_TRUST_IS_PARTIAL_CHAIN
        Else
            sError = Replace(ERR_UNKNOWN_CERTIFICATECHAIN_ERROR_MASK, "%1", "&H" & Hex$(dwErrorStatus))
        End If
    Next
QH:
    On Error GoTo 0
    If pChainContext <> 0 Then
        Call CertFreeCertificateChain(pChainContext)
    End If
    If hChainEngine <> 0 Then
        Call CertFreeCertificateChainEngine(hChainEngine)
    End If
    If LenB(sApiSource) <> 0 Then
        ErrRaise IIf(hResult < 0, hResult, hResult Or LNG_FACILITY_WIN32), FUNC_NAME & "." & sApiSource
    End If
    If IsArray(vErr) Then
        ErrRaise vErr(0), vErr(1), vErr(2)
    End If
    Exit Function
EH:
    vErr = Array(Err.Number, Err.Source, Err.Description)
    PrintError FUNC_NAME
    Resume QH
End Function












Private Function pvToStringA(ByVal lPtr As Long) As String
    If lPtr <> 0 Then
        pvToStringA = String$(lstrlenA(lPtr), 0)
        Call CopyMemory(ByVal pvToStringA, ByVal lPtr, Len(pvToStringA))
    End If
End Function

Private Function pvToStringW(ByVal lPtr As Long) As String
    If lPtr <> 0 Then
        pvToStringW = String$(lstrlenW(lPtr), 0)
        Call CopyMemory(ByVal StrPtr(pvToStringW), ByVal lPtr, LenB(pvToStringW))
    End If
End Function

Private Function pvCollectionCount(oCol As Collection) As Long
    If Not oCol Is Nothing Then
        pvCollectionCount = oCol.Count
    End If
End Function

Private Sub pvArrayAllocate(baRetVal() As Byte, ByVal lSize As Long, sFuncName As String)
    If lSize > 0 Then
        ReDim baRetVal(0 To lSize - 1) As Byte
    Else
        baRetVal = vbNullString
    End If
    Debug.Assert RedimStats(MODULE_NAME & "." & sFuncName, lSize)
End Sub

Private Sub pvArrayReallocate(baArray() As Byte, ByVal lSize As Long, sFuncName As String)
    If lSize > 0 Then
        ReDim Preserve baArray(0 To lSize - 1) As Byte
    Else
        baArray = vbNullString
    End If
    Debug.Assert RedimStats(MODULE_NAME & "." & sFuncName, lSize)
End Sub

Private Property Get pvArraySize(baArray() As Byte) As Long
    Dim lPtr            As Long

    '--- peek long at ArrPtr(baArray)
    Call CopyMemory(lPtr, ByVal ArrPtr(baArray), LenB(lPtr))
    If lPtr <> 0 Then
        pvArraySize = UBound(baArray) + 1
    End If
End Property


Private Function pvWriteBuffer(baBuffer() As Byte, ByVal lPos As Long, ByVal lPtr As Long, ByVal lSize As Long) As Long
    Const FUNC_NAME     As String = "pvWriteBuffer"
    Dim lBufPtr         As Long
    
    '--- peek long at ArrPtr(baBuffer)
    Call CopyMemory(lBufPtr, ByVal ArrPtr(baBuffer), LenB(lBufPtr))
    If lBufPtr = 0 Then
        pvArrayAllocate baBuffer, lPos + lSize, FUNC_NAME & ".baBuffer"
    ElseIf UBound(baBuffer) < lPos + lSize - 1 Then
        pvArrayReallocate baBuffer, lPos + lSize, FUNC_NAME & ".baRetVal"
    End If
    If lSize > 0 And lPtr <> 0 Then
        Debug.Assert IsBadReadPtr(lPtr, lSize) = 0
        Call CopyMemory(baBuffer(lPos), ByVal lPtr, lSize)
    End If
    pvWriteBuffer = lPos + lSize
End Function

'= shared ================================================================

Private Function RedimStats(sFuncName As String, ByVal lSize As Long) As Boolean
    #If sFuncName And lSize Then
    #End If
    RedimStats = True
End Function

Private Function UnsignedAdd(ByVal lUnsignedPtr As Long, ByVal lSignedOffset As Long) As Long
    '--- note: safely add *signed* offset to *unsigned* ptr for *unsigned* retval w/o overflow in LARGEADDRESSAWARE processes
    UnsignedAdd = ((lUnsignedPtr Xor &H80000000) + lSignedOffset) Xor &H80000000
End Function

Private Property Get TimerEx() As Double
    Dim cFreq           As Currency
    Dim cValue          As Currency
    
    Call QueryPerformanceFrequency(cFreq)
    Call QueryPerformanceCounter(cValue)
    TimerEx = cValue / cFreq
End Property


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
