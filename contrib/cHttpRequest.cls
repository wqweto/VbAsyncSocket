VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cHttpRequest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' VbAsyncSocket Project (c) 2018-2026 by wqweto@gmail.com
'
' Simple and thin WinSock API wrappers for VB6
'
' This project is licensed under the terms of the MIT license
' See the LICENSE file in the project root for more information
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const MODULE_NAME As String = "cHttpRequest"

#Const ImplUseShared = (ASYNCSOCKET_USE_SHARED <> 0)
#Const ImplUseTls = True
#Const ImplUseDebugLog = (USE_DEBUG_LOG <> 0)

'=========================================================================
' Public enums
'=========================================================================

Public Enum WinHttpRequestOption
    WinHttpRequestOption_UserAgentString = 0
    WinHttpRequestOption_URL = 1
    WinHttpRequestOption_URLCodePage = 2
    WinHttpRequestOption_EscapePercentInURL = 3
    WinHttpRequestOption_SslErrorIgnoreFlags = 4
    WinHttpRequestOption_SelectCertificate = 5
    WinHttpRequestOption_EnableRedirects = 6
    WinHttpRequestOption_UrlEscapeDisable = 7
    WinHttpRequestOption_UrlEscapeDisableQuery = 8
    WinHttpRequestOption_SecureProtocols = 9
    WinHttpRequestOption_EnableTracing = 10
    WinHttpRequestOption_RevertImpersonationOverSsl = 11
    WinHttpRequestOption_EnableHttpsToHttpRedirects = 12
    WinHttpRequestOption_EnablePassportAuthentication = 13
    WinHttpRequestOption_MaxAutomaticRedirects = 14
    WinHttpRequestOption_MaxResponseHeaderSize = 15
    WinHttpRequestOption_MaxResponseDrainSize = 16
    WinHttpRequestOption_EnableHttp1_1 = 17
    WinHttpRequestOption_EnableCertificateRevocationCheck = 18
    WinHttpRequestOption_RejectUserpwd = 19
    WinHttpRequestOption_RootCA = 20
End Enum
Private Const sizeof_WinHttpRequestOption As Long = WinHttpRequestOption_RootCA

Public Enum WinHttpRequestAutoLogonPolicy
    AutoLogonPolicy_Always = 0
    AutoLogonPolicy_OnlyIfBypassProxy = 1
    AutoLogonPolicy_Never = 2
End Enum

Public Enum WinHttpRequestSslErrorFlags '--- bitmask
    SslErrorFlag_UnknownCA = 2 ^ 8
    SslErrorFlag_CertWrongUsage = 2 ^ 9
    SslErrorFlag_CertCNInvalid = 2 ^ 12
    SslErrorFlag_CertDateInvalid = 2 ^ 13
    SslErrorFlag_Ignore_All = SslErrorFlag_UnknownCA Or SslErrorFlag_CertWrongUsage Or SslErrorFlag_CertCNInvalid Or SslErrorFlag_CertDateInvalid
End Enum

Public Enum WinHttpRequestSecureProtocols '--- bitmask
    SecureProtocol_SSL2 = 2 ^ 3
    SecureProtocol_SSL3 = 2 ^ 5
    SecureProtocol_TLS1 = 2 ^ 7
    SecureProtocol_TLS1_1 = 2 ^ 9
    SecureProtocol_TLS1_2 = 2 ^ 11
    SecureProtocol_TLS1_3 = 2 ^ 13
    SecureProtocol_ALL = SecureProtocol_SSL2 Or SecureProtocol_SSL3 Or SecureProtocol_TLS1 '-- nothing past TLS1
End Enum

'=========================================================================
' Events
'=========================================================================

Event OnResponseStart(ByVal Status As Long, ByVal ContentType As String)
Event OnResponseDataAvailable(Data() As Byte)
Event OnResponseFinished()
Event OnError(ByVal ErrorNumber As Long, ByVal ErrorDescription As String)

'=========================================================================
' API
'=========================================================================

'--- for IStream_Seek
Private Const STREAM_SEEK_SET               As Long = 0
Private Const STREAM_SEEK_END               As Long = 2
'--- errors
Private Const WINHTTP_ERROR_BASE                    As Long = &H80070000 + 12000
Private Const ERROR_WINHTTP_TIMEOUT                 As Long = (WINHTTP_ERROR_BASE + 2)
Private Const ERROR_WINHTTP_INVALID_URL             As Long = (WINHTTP_ERROR_BASE + 5)
Private Const ERROR_WINHTTP_UNRECOGNIZED_SCHEME     As Long = (WINHTTP_ERROR_BASE + 6)
Private Const ERROR_WINHTTP_NAME_NOT_RESOLVED       As Long = (WINHTTP_ERROR_BASE + 7)
Private Const ERROR_WINHTTP_INVALID_SERVER_RESPONSE As Long = (WINHTTP_ERROR_BASE + 152)
Private Const ERROR_WINHTTP_SECURE_INVALID_CERT     As Long = (WINHTTP_ERROR_BASE + 169)
Private Const ERROR_WINHTTP_HEADER_SIZE_OVERFLOW    As Long = (WINHTTP_ERROR_BASE + 182)
Private Const ERROR_INVALID_PARAMETER               As Long = &H80070057
Private Const E_NOTIMPL                             As Long = &H80004001
Private Const E_POINTER                             As Long = &H80004003
Private Const E_INSUFFICIENTMEMORY                  As Long = &H80030008
'--- for Modern Subclassing Thunk (MST)
Private Const MEM_COMMIT                    As Long = &H1000
Private Const MEM_RELEASE                   As Long = &H8000&
Private Const PAGE_EXECUTE_READWRITE        As Long = &H40
Private Const SIGN_BIT                      As Long = &H80000000

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function ArrPtr Lib "msvbvm60" Alias "VarPtr" (Ptr() As Any) As Long
Private Declare Function IsBadReadPtr Lib "kernel32" (ByVal lp As Long, ByVal ucb As Long) As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flAllocationType As Long, ByVal flProtect As Long) As Long
Private Declare Function VirtualFree Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal dwFreeType As Long) As Long
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Function GetVersion Lib "kernel32" () As Long
Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As Long, ByVal oVft As Long, ByVal lCc As Long, ByVal vtReturn As VbVarType, ByVal cActuals As Long, prgVt As Any, prgpVarg As Any, pvargResult As Variant) As Long
Private Declare Function WinHttpGetDefaultProxyConfiguration Lib "winhttp" (pProxyInfo As Any) As Long
'--- shlwapi
Private Declare Function SHCreateMemStream Lib "shlwapi" Alias "#12" (pInit As Any, ByVal cbInit As Long) As stdole.IUnknown
Private Declare Function UrlEscapeW Lib "shlwapi" (ByVal pszURL As Long, ByVal pszEscaped As Long, pcchEscaped As Long, ByVal dwFlags As Long) As Long
Private Declare Function UrlEscapeA Lib "shlwapi" (ByVal pszURL As String, ByVal pszEscaped As String, pcchEscaped As Long, ByVal dwFlags As Long) As Long
'--- libarchive (Win10 exports are stdcall-decorated, Win11 exports are undecorated)
Private Declare Function archive_read_new_d Lib "archiveint" Alias "_archive_read_new@0" () As Long
Private Declare Function archive_read_new_u Lib "archiveint" Alias "archive_read_new" () As Long
Private Declare Function archive_read_free_d Lib "archiveint" Alias "_archive_read_free@4" (ByVal hArchive As Long) As Long
Private Declare Function archive_read_free_u Lib "archiveint" Alias "archive_read_free" (ByVal hArchive As Long) As Long
Private Declare Function archive_read_support_filter_gzip_d Lib "archiveint" Alias "_archive_read_support_filter_gzip@4" (ByVal hArchive As Long) As Long
Private Declare Function archive_read_support_filter_gzip_u Lib "archiveint" Alias "archive_read_support_filter_gzip" (ByVal hArchive As Long) As Long
Private Declare Function archive_read_support_format_raw_d Lib "archiveint" Alias "_archive_read_support_format_raw@4" (ByVal hArchive As Long) As Long
Private Declare Function archive_read_support_format_raw_u Lib "archiveint" Alias "archive_read_support_format_raw" (ByVal hArchive As Long) As Long
Private Declare Function archive_read_open_d Lib "archiveint" Alias "_archive_read_open@20" (ByVal hArchive As Long, ByVal pClientData As Long, ByVal lOpener As Long, ByVal lReader As Long, ByVal lCloser As Long) As Long
Private Declare Function archive_read_open_u Lib "archiveint" Alias "archive_read_open" (ByVal hArchive As Long, ByVal pClientData As Long, ByVal lOpener As Long, ByVal lReader As Long, ByVal lCloser As Long) As Long
Private Declare Function archive_read_next_header_d Lib "archiveint" Alias "_archive_read_next_header@8" (ByVal hArchive As Long, pHeader As Long) As Long
Private Declare Function archive_read_next_header_u Lib "archiveint" Alias "archive_read_next_header" (ByVal hArchive As Long, pHeader As Long) As Long
Private Declare Function archive_read_data_d Lib "archiveint" Alias "_archive_read_data@12" (ByVal hArchive As Long, pBuffer As Any, ByVal lSize As Long) As Long
Private Declare Function archive_read_data_u Lib "archiveint" Alias "archive_read_data" (ByVal hArchive As Long, pBuffer As Any, ByVal lSize As Long) As Long
#If Not ImplUseShared Then
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
    '--- for Modern Subclassing Thunk (MST)
    Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
    Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
    '--- end MST
#End If

Private Type WINHTTP_PROXY_INFO
    dwAccessType        As Long
    lpszProxy           As Long
    lpszProxyBypass     As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const HDR_HOST              As String = "Host"
Private Const HDR_USER_AGENT        As String = "User-Agent"
Private Const HDR_CONTENT_TYPE      As String = "Content-Type"
Private Const HDR_CONTENT_LENGTH    As String = "Content-Length"
Private Const HDR_LOCATION          As String = "Location"
Private Const HDR_CONNECTION        As String = "Connection"
Private Const HDR_AUTHORIZATION     As String = "Authorization"
Private Const HDR_PROXY_AUTH        As String = "Proxy-Authorization"
Private Const HDR_PROXY_CONNECTION  As String = "Proxy-Connection"
Private Const HDR_SET_COOKIE        As String = "Set-Cookie"
Private Const HDR_COOKIE            As String = "Cookie"
Private Const HDR_DELIM             As String = vbCrLf & vbCrLf
Private Const DEF_BUFFER_SIZE       As Long = 256& * 1024
Private Const MAX_DECOMPRESS_SIZE   As Long = 64& * 1024 * 1024
Private Const DEF_USER_AGENT        As String = "Mozilla/4.0 (compatible; Win32; VbAsyncSocket)"
Private Const DEF_CONTENT_TYPE      As String = "text/plain"
Private Const DEF_CHARSET           As String = "charset=utf-8"
Private Const STR_KEEP_ALIVE        As String = "Keep-Alive"

#If ImplUseTls Then
    Private WithEvents m_oSocket As cTlsSocket
Attribute m_oSocket.VB_VarHelpID = -1
#Else
    Private WithEvents m_oSocket As cAsyncSocket
Attribute m_oSocket.VB_VarHelpID = -1
#End If
Private m_vLastError            As Variant
Private m_eState                As UcsStateEnum
Private m_vOptions(0 To sizeof_WinHttpRequestOption) As Variant
Private m_uRequest              As UcsRequestType
Private m_uResponse             As UcsResponseType
Private m_oCookies              As Object '--- keyed on domains, contains collections of path + cookie per domain
Private m_lArchiveDecorated     As Long   '--- 0 = unknown, 1 = decorated exports (Win10), 2 = undecorated (Win11)

Private Enum UcsStateEnum
    ucsIdle
    ucsWaitResolve
    ucsWaitConnect
    ucsWaitSendProxy
    ucsWaitRecvProxy
    ucsWaitSendBody
    ucsWaitRecvHeaders
    ucsWaitRecvBody
End Enum

Private Type UcsParsedUrl
    Protocol            As String
    Host                As String
    UserPort            As String
    Port                As Long
    Path                As String
    QueryString         As String
    Anchor              As String
    User                As String
    Pass                As String
End Type

Private Type UcsBuffer
    Data()              As Byte
    Pos                 As Long
    Size                As Long
End Type

Private Type UcsRequestType
    ResolveTimeout      As Long
    ConnectTimeout      As Long
    SendTimeout         As Long
    ReceiveTimeout      As Long
    Method              As String
    Remote              As UcsParsedUrl
    ProxyList()         As UcsParsedUrl
    BypassList          As Variant
    CurrentProxy        As UcsParsedUrl
    Async               As Boolean
    Headers             As Object
    NumOfRedirects      As Long
    SendStream          As IUnknown
    SendBuffer          As UcsBuffer
End Type

Private Type UcsResponseType
    Status              As Long
    StatusText          As String
    AllHeaders          As String
    Headers             As Object
    RecvStream          As IUnknown
    Text                As String
    BytesProgress       As Double
    ContentLength       As Double
    CurrentRedirect     As Long
    TransferEncoding    As String
    TransferChunks()    As UcsBuffer
    ChunkedDone         As Boolean
    ContentEncoding     As String
    ContentData()       As Byte
    RecvBuffer          As UcsBuffer
    ChunksBuffer        As UcsBuffer
End Type

Private Type UcsRedirectReaderThunk
    Code(0 To 8)        As Long
End Type

'=========================================================================
' Error handling
'=========================================================================

Private Sub PrintError(sFunction As String)
    #If ImplUseDebugLog Then
        DebugLog MODULE_NAME, sFunction & "(" & Erl & ")", Err.Description & " &H" & Hex$(Err.Number), vbLogEventTypeError
    #Else
        Debug.Print "Critical error: " & Err.Description & " [" & MODULE_NAME & "." & sFunction & "]"
    #End If
End Sub

Private Sub RaiseError(sFunction As String)
    Dim vErr                As Variant
    
    vErr = Array(Err.Number, Err.Source, Err.Description)
    #If ImplUseDebugLog Then
        DebugLog MODULE_NAME, sFunction & "(" & Erl & ")", Err.Description & " &H" & Hex$(Err.Number), vbLogEventTypeError
    #Else
        Debug.Print "Critical error: " & Err.Description & " [" & MODULE_NAME & "." & sFunction & "]"
    #End If
    Err.Raise vErr(0), MODULE_NAME & "." & sFunction & vbCrLf & vErr(1), vErr(2)
End Sub

'=========================================================================
' Properties
'=========================================================================

Public Property Get ResponseStream() As Variant
    Set ResponseStream = m_uResponse.RecvStream
End Property

Public Property Get ResponseBody() As Byte()
    Const FUNC_NAME     As String = "ResponseBody"
    Dim lSize           As Long
    Dim baData()        As Byte
    Dim hResult         As Long
    
    On Error GoTo EH
    m_vLastError = Empty
    lSize = IStream_GetSize(m_uResponse.RecvStream)
    If lSize > 0 Then
        ReDim baData(0 To lSize - 1) As Byte
        hResult = IStream_Read(m_uResponse.RecvStream, baData)
        If hResult < 0 Then
            pvSetError hResult, "IStream_Read"
            GoTo QH
        End If
    Else
        baData = vbNullString
    End If
    ResponseBody = baData
QH:
    If IsArray(m_vLastError) Then
        On Error GoTo 0
        Err.Raise m_vLastError(0), MODULE_NAME & "." & FUNC_NAME & vbCrLf & m_vLastError(1), m_vLastError(2)
    End If
    Exit Property
EH:
    RaiseError FUNC_NAME
End Property

Public Property Get ResponseText() As String
    Dim eCodePage       As UcsAsyncSocketCodePageEnum
    Dim sCharset        As String
    
    With m_uResponse
        If .Text = vbNullChar Then
            eCodePage = ucsScpUtf8
            If .Headers.Exists(HDR_CONTENT_TYPE) Then
                sCharset = pvParseHeaderAttribs(.Headers.Item(HDR_CONTENT_TYPE)).Item("charset")
                If LenB(sCharset) <> 0 Then
                    eCodePage = pvMapCharset(sCharset)
                End If
            End If
            .Text = pvFromTextArray(ResponseBody, eCodePage)
        End If
        ResponseText = .Text
    End With
End Property

Public Property Get Status() As Long
    Status = m_uResponse.Status
End Property

Public Property Get StatusText() As String
    StatusText = m_uResponse.StatusText
End Property

Public Property Get Option_(ByVal eOption As WinHttpRequestOption) As Variant
    If eOption < LBound(m_vOptions) Or eOption > UBound(m_vOptions) Then
        Err.Raise ERROR_INVALID_PARAMETER, MODULE_NAME & ".Option_"
    End If
    If IsObject(m_vOptions(eOption)) Then
        Set Option_ = m_vOptions(eOption)
    Else
        Option_ = m_vOptions(eOption)
    End If
End Property

Public Property Let Option_(ByVal eOption As WinHttpRequestOption, ByVal RHS As Variant)
    If eOption < LBound(m_vOptions) Or eOption > UBound(m_vOptions) Then
        Err.Raise ERROR_INVALID_PARAMETER, MODULE_NAME & ".Option_"
    End If
    If IsObject(m_vOptions(eOption)) Then
        If eOption = WinHttpRequestOption_RootCA And Not IsObject(RHS) Then
            Dim oRootCa As New cTlsSocket
            oRootCa.ImportPemRootCaCertStore CStr(RHS)
            Set m_vOptions(eOption) = oRootCa
        Else
            Set m_vOptions(eOption) = RHS
        End If
    Else
        Select Case VarType(m_vOptions(eOption))
        Case vbBoolean
            RHS = CBool(RHS)
        Case vbLong
            RHS = CLng(RHS)
        Case vbString
            RHS = CStr(RHS)
        End Select
        m_vOptions(eOption) = RHS
    End If
End Property

Private Property Get pvAddressOfReaderCallback() As cHttpRequest
    Set pvAddressOfReaderCallback = InitAddressOfMethod(Me, 3)
End Property

#If ImplUseTls Then
Private Property Get pvLocalFeatures() As UcsTlsLocalFeaturesEnum
    Dim eProt           As WinHttpRequestSecureProtocols
        
    eProt = m_vOptions(WinHttpRequestOption_SecureProtocols)
    If eProt = SecureProtocol_ALL Then
        pvLocalFeatures = ucsTlsSupportAll
    Else
        pvLocalFeatures = ucsTlsSupportTls13 * -((eProt And SecureProtocol_TLS1_3) <> 0) _
            Or ucsTlsSupportTls12 * -((eProt And SecureProtocol_TLS1_2) <> 0) _
            Or ucsTlsSupportTls11 * -((eProt And SecureProtocol_TLS1_1) <> 0) _
            Or ucsTlsSupportTls10 * -((eProt And SecureProtocol_TLS1) <> 0)
    End If
    If (m_vOptions(WinHttpRequestOption_SslErrorIgnoreFlags) And SslErrorFlag_Ignore_All) = SslErrorFlag_Ignore_All Then
        pvLocalFeatures = pvLocalFeatures Or ucsTlsIgnoreServerCertificateErrors
    End If
    If Not m_vOptions(WinHttpRequestOption_EnableCertificateRevocationCheck) Then
        pvLocalFeatures = pvLocalFeatures Or ucsTlsIgnoreServerCertificateRevocation
    End If
End Property
#End If

'=========================================================================
' Methods
'=========================================================================

Public Sub Open_(ByVal Method As String, ByVal Url As String, Optional ByVal Async As Variant)
    Const FUNC_NAME     As String = "Open"
    Dim sEscaped        As String
    Dim uParsed         As UcsParsedUrl
    
    On Error GoTo EH
    m_vLastError = Empty
    Method = Trim$(Method)
    If LenB(Method) = 0 Or pvContainsCrLf(Method) Or InStr(Method, " ") > 0 Or InStr(Method, vbTab) > 0 Then
        pvSetError ERROR_INVALID_PARAMETER
        GoTo QH
    End If
    If pvContainsCrLf(Url) Then
        pvSetError ERROR_WINHTTP_INVALID_URL
        GoTo QH
    End If
    sEscaped = pvEscapeUrl(Url)
    If pvContainsCrLf(sEscaped) Then
        pvSetError ERROR_WINHTTP_INVALID_URL
        GoTo QH
    End If
    m_vOptions(WinHttpRequestOption_URL) = sEscaped
    If Not pvParseUrl(sEscaped, uParsed, "http") Or LenB(uParsed.Host) = 0 Then
        pvSetError ERROR_WINHTTP_INVALID_URL
        GoTo QH
    End If
    If Not pvIsProtocolSupported(uParsed.Protocol) Then
        pvSetError ERROR_WINHTTP_UNRECOGNIZED_SCHEME
        GoTo QH
    End If
    If m_vOptions(WinHttpRequestOption_RejectUserpwd) Then
        uParsed.User = vbNullString
        uParsed.Pass = vbNullString
    End If
    With m_uRequest
        If LenB(.CurrentProxy.Host) <> 0 And pvIsEqual(GetResponseHeader(HDR_PROXY_CONNECTION), STR_KEEP_ALIVE) And pvIsEqual(.Remote.Protocol, "http") Then
            '--- keep proxy connection alive
        ElseIf LenB(.CurrentProxy.Host) = 0 And pvIsEqual(GetResponseHeader(HDR_CONNECTION), STR_KEEP_ALIVE) And pvIsSameOrigin(.Remote, uParsed) Then
            '--- keep host connection alive
        Else
            m_oSocket.Close_
            Set m_oSocket = pvCreateNewSocket
        End If
        .Method = UCase$(Method)
        .Remote = uParsed
        .Async = IIf(Not IsMissing(Async), Async, False)
        .NumOfRedirects = 0
        '--- init headers
        SetRequestHeader HDR_HOST, pvFormatHostHeader(.Remote)
        SetRequestHeader HDR_COOKIE, pvGetAllCookies(.Remote.Host, .Remote.Path, pvIsProtocolSecure(.Remote.Protocol))
        SetRequestHeader HDR_USER_AGENT, m_vOptions(WinHttpRequestOption_UserAgentString)
        If m_vOptions(WinHttpRequestOption_EnableHttp1_1) Then
            SetRequestHeader HDR_CONNECTION, STR_KEEP_ALIVE
        End If
        SetRequestHeader "Accept", "*/*"
    End With
QH:
    If IsArray(m_vLastError) Then
        On Error GoTo 0
        Err.Raise m_vLastError(0), MODULE_NAME & "." & FUNC_NAME & vbCrLf & m_vLastError(1), m_vLastError(2)
    End If
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

Public Sub Send(Optional ByVal Body As Variant)
    Const FUNC_NAME     As String = "Send"
    Dim baData()        As Byte
    Dim eCodePage       As UcsAsyncSocketCodePageEnum
    Dim sCharset        As String
    
    On Error GoTo EH
    m_vLastError = Empty
    With m_uRequest
        '--- preapare request stream from body
        If IsObject(Body) Then
            Set .SendStream = AsIStream(Body)
        ElseIf IsMissing(Body) Or IsEmpty(Body) Or IsNull(Body) Then
            Set .SendStream = Nothing
        ElseIf VarType(Body) = vbByte + vbArray Then
            If UBound(Body) >= LBound(Body) Then
                Set .SendStream = SHCreateMemStream(ByVal pvGetByteArrayPtr(Body), UBound(Body) - LBound(Body) + 1)
            Else
                Set .SendStream = Nothing
            End If
        ElseIf VarType(Body) = vbString Then
            If LenB(Body) <> 0 Then
                eCodePage = ucsScpUtf8
                If Not .Headers.Exists(HDR_CONTENT_TYPE) Then
                    SetRequestHeader HDR_CONTENT_TYPE, DEF_CONTENT_TYPE & "; " & DEF_CHARSET
                ElseIf LCase$(.Headers.Item(HDR_CONTENT_TYPE)) <> "application/json" Then
                    sCharset = pvParseHeaderAttribs(.Headers.Item(HDR_CONTENT_TYPE)).Item("charset")
                    If LenB(sCharset) <> 0 Then
                        eCodePage = pvMapCharset(sCharset)
                    Else
                        SetRequestHeader HDR_CONTENT_TYPE, .Headers.Item(HDR_CONTENT_TYPE) & "; " & DEF_CHARSET
                    End If
                End If
                baData = pvToTextArray(CStr(Body), eCodePage)
                If UBound(baData) >= 0 Then
                    Set .SendStream = SHCreateMemStream(baData(0), UBound(baData) + 1)
                Else
                    Set .SendStream = Nothing
                End If
            Else
                Set .SendStream = Nothing
            End If
        Else
            pvSetError ERROR_INVALID_PARAMETER
            GoTo QH
        End If
        '--- prepare headers
        If Not .SendStream Is Nothing Or .Method <> "GET" Then
            SetRequestHeader HDR_CONTENT_LENGTH, IStream_GetSize(.SendStream)
        End If
        If LenB(.Remote.User) <> 0 Or LenB(.Remote.Pass) <> 0 Then
            SetRequestHeader HDR_AUTHORIZATION, "Basic " & Replace(ToBase64Array( _
                pvToTextArray(.Remote.User & ":" & .Remote.Pass, ucsScpAcp)), vbCrLf, vbNullString)
        End If
        SetRequestHeader HDR_HOST, pvFormatHostHeader(.Remote)
        SetRequestHeader HDR_COOKIE, pvGetAllCookies(.Remote.Host, .Remote.Path, pvIsProtocolSecure(.Remote.Protocol))
        pvResetResponse m_uResponse
        '--- try to reuse socket if not closed (keep-alive)
        pvSetState ucsWaitResolve
        If Not m_oSocket.IsClosed Then
            If Not pvDrainKeepAlive() Then
                m_oSocket.Close_
                Set m_oSocket = pvCreateNewSocket
            End If
        End If
        If m_oSocket.IsClosed Then
            If Not m_oSocket.Create(SocketType:=ucsSckStream) Then
                pvSetError m_oSocket.LastError, "m_oSocket.Create"
                GoTo QH
            End If
            If Not pvConnectRemote(m_uRequest) Then
                pvSetError m_oSocket.LastError, "m_oSocket.Connect"
                GoTo QH
            End If
        Else
            m_oSocket.PostEvent ucsSfdWrite
        End If
        '--- handle synchronous mode
        If Not .Async Then
            If Not pvWaitForState(ucsWaitResolve, .ResolveTimeout) Then
                GoTo QH
            End If
            If Not pvWaitForState(ucsWaitConnect, .ConnectTimeout) Then
                GoTo QH
            End If
            If Not pvWaitForState(ucsWaitSendBody, .SendTimeout) Then
                GoTo QH
            End If
            If Not pvWaitForState(ucsWaitRecvBody, .ReceiveTimeout) Then
                GoTo QH
            End If
        End If
    End With
QH:
    If IsArray(m_vLastError) Then
        On Error GoTo 0
        Err.Raise m_vLastError(0), MODULE_NAME & "." & FUNC_NAME & vbCrLf & m_vLastError(1), m_vLastError(2)
    End If
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

Public Function WaitForResponse(Optional ByVal Timeout As Variant) As Boolean
    Const FUNC_NAME     As String = "WaitForResponse"
    Dim lTimeoutMs      As Long
    
    On Error GoTo EH
    m_vLastError = Empty
    If Not IsMissing(Timeout) Then
        lTimeoutMs = IIf(Timeout < 100, Timeout * 1000, Timeout)
    Else
        lTimeoutMs = -1
    End If
    If Not pvWaitForState(ucsWaitRecvBody, lTimeoutMs) Then
        GoTo QH
    End If
    '--- success
    WaitForResponse = True
QH:
    If IsArray(m_vLastError) Then
        On Error GoTo 0
        Err.Raise m_vLastError(0), MODULE_NAME & "." & FUNC_NAME & vbCrLf & m_vLastError(1), m_vLastError(2)
    End If
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Public Sub SetTimeouts(ByVal ResolveTimeout As Long, ByVal ConnectTimeout As Long, ByVal SendTimeout As Long, ByVal ReceiveTimeout As Long)
    With m_uRequest
        .ResolveTimeout = ResolveTimeout
        .ConnectTimeout = ConnectTimeout
        .SendTimeout = SendTimeout
        .ReceiveTimeout = ReceiveTimeout
    End With
End Sub

Public Sub SetRequestHeader(ByVal Header As String, ByVal Value As String)
    If LenB(Header) = 0 Or pvContainsCrLf(Header) Or InStr(Header, ":") > 0 Or pvContainsCrLf(Value) Then
        Err.Raise ERROR_INVALID_PARAMETER, MODULE_NAME & ".SetRequestHeader"
    End If
    With m_uRequest
        If LenB(Value) <> 0 Then
            .Headers.Item(Header) = Value
        ElseIf .Headers.Exists(Header) Then
            .Headers.Remove Header
        End If
    End With
End Sub

Public Sub Abort()
    pvSetState ucsIdle
    Set m_oSocket = pvCreateNewSocket
    Set m_uRequest.SendStream = Nothing
    m_uRequest.Headers.RemoveAll
    Set m_uResponse.RecvStream = Nothing
    m_uResponse.Text = vbNullChar
End Sub

Public Function GetAllResponseHeaders() As String
    Dim lPos            As Long
    
    lPos = InStr(m_uResponse.AllHeaders, vbCrLf)
    If lPos > 0 Then
        GetAllResponseHeaders = Mid$(m_uResponse.AllHeaders, lPos + 2)
    End If
End Function

Public Function GetResponseHeader(ByVal Header As String) As String
    With m_uResponse
        If .Headers.Exists(Header) Then
            GetResponseHeader = .Headers.Item(Header)
        End If
    End With
End Function

Public Sub SetCredentials(ByVal UserName As String, ByVal Password As String, ByVal Flags As Long)
    Const HTTPREQUEST_SETCREDENTIALS_FOR_SERVER As Long = 0
    Const HTTPREQUEST_SETCREDENTIALS_FOR_PROXY As Long = 1
    
    Select Case Flags
    Case HTTPREQUEST_SETCREDENTIALS_FOR_SERVER
        With m_uRequest.Remote
            .User = UserName
            .Pass = Password
        End With
    Case HTTPREQUEST_SETCREDENTIALS_FOR_PROXY
        With m_uRequest.CurrentProxy
            .User = UserName
            .Pass = Password
        End With
    Case Else
        Err.Raise E_NOTIMPL, MODULE_NAME & ".SetCredentials", m_oSocket.GetErrorDescription(E_NOTIMPL)
    End Select
End Sub

Public Sub SetProxy(ByVal ProxySetting As Long, Optional ByVal ProxyServer As Variant, Optional ByVal BypassList As Variant)
    Const FUNC_NAME     As String = "SetProxy"
    Const HTTPREQUEST_PROXYSETTING_PRECONFIG As Long = 0
    Const HTTPREQUEST_PROXYSETTING_DIRECT As Long = 1
    Const HTTPREQUEST_PROXYSETTING_PROXY As Long = 2
    Const WINHTTP_ACCESS_TYPE_NAMED_PROXY As Long = 3
    Dim uProxyList()    As UcsParsedUrl
    Dim vBypassList     As Variant
    Dim uParsed         As UcsParsedUrl
    Dim uInfo           As WINHTTP_PROXY_INFO
    Dim vElem           As Variant
    Dim lSize           As Long
    
    On Error GoTo EH
    m_vLastError = Empty
    If ProxySetting = HTTPREQUEST_PROXYSETTING_PRECONFIG Then
         If WinHttpGetDefaultProxyConfiguration(uInfo) = 0 Then
            pvSetError Err.LastDllError
            GoTo QH
        End If
        ProxyServer = pvToStringAndFree(uInfo.lpszProxy)
        BypassList = pvToStringAndFree(uInfo.lpszProxyBypass)
        If uInfo.dwAccessType = WINHTTP_ACCESS_TYPE_NAMED_PROXY Then
            ProxySetting = HTTPREQUEST_PROXYSETTING_PROXY
        Else
            ProxySetting = HTTPREQUEST_PROXYSETTING_DIRECT
        End If
    End If
    Select Case ProxySetting
    Case HTTPREQUEST_PROXYSETTING_DIRECT
        '--- will clear proxy settings
        ReDim uProxyList(-1 To -1) As UcsParsedUrl
    Case HTTPREQUEST_PROXYSETTING_PROXY
        '--- comma/semicolon/whitespace separated list of [<scheme>=][<scheme>"://"]<server>[":"<port>]
        For Each vElem In Split(Replace(Replace(IIf(IsMissing(ProxyServer), vbNullString, ProxyServer), ";", " "), ",", " "))
            If LenB(Trim$(vElem)) <> 0 Then
                vElem = Split(vElem, "=", Limit:=2)
                If UBound(vElem) < 0 Then
                    pvSetError ERROR_WINHTTP_INVALID_URL
                    GoTo QH
                End If
                If Not pvParseUrl(Trim$(vElem(UBound(vElem))), uParsed, "http") Or LenB(uParsed.Host) = 0 Then
                    pvSetError ERROR_WINHTTP_INVALID_URL
                    GoTo QH
                End If
                If Not pvIsProtocolSupported(uParsed.Protocol) Then
                    pvSetError ERROR_WINHTTP_UNRECOGNIZED_SCHEME
                    GoTo QH
                End If
                '--- keep proxy's target remote protocol in unused anchor member
                uParsed.Anchor = IIf(UBound(vElem) > 0, Trim$(vElem(0)), vbNullString)
                If lSize = 0 Then
                    ReDim uProxyList(0 To lSize) As UcsParsedUrl
                Else
                    ReDim Preserve uProxyList(0 To lSize) As UcsParsedUrl
                End If
                uProxyList(lSize) = uParsed
                lSize = lSize + 1
            End If
        Next
        vBypassList = Split(Replace(Replace(IIf(IsMissing(BypassList) Or IsEmpty(BypassList), "<local>", BypassList), ";", " "), ",", " "))
    Case Else
        pvSetError E_NOTIMPL
        GoTo QH
    End Select
    m_uRequest.ProxyList = uProxyList
    m_uRequest.BypassList = vBypassList
QH:
    If IsArray(m_vLastError) Then
        On Error GoTo 0
        Err.Raise m_vLastError(0), MODULE_NAME & "." & FUNC_NAME & vbCrLf & m_vLastError(1), m_vLastError(2)
    End If
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

Public Sub SetClientCertificate(ByVal ClientCertificate As String)
#If ImplUseTls Then
    Const FUNC_NAME     As String = "SetClientCertificate"
    
    On Error GoTo EH
    m_vLastError = Empty
    If Not m_oSocket.ImportSystemStoreCertificates(ClientCertificate) Then
        pvSetError ERROR_WINHTTP_SECURE_INVALID_CERT
        GoTo QH
    End If
    m_vOptions(WinHttpRequestOption_SelectCertificate) = ClientCertificate
QH:
    If IsArray(m_vLastError) Then
        On Error GoTo 0
        Err.Raise m_vLastError(0), MODULE_NAME & "." & FUNC_NAME & vbCrLf & m_vLastError(1), m_vLastError(2)
    End If
    Exit Sub
EH:
    RaiseError FUNC_NAME
#Else
    Err.Raise E_NOTIMPL, MODULE_NAME & ".SetClientCertificate", m_oSocket.GetErrorDescription(E_NOTIMPL)
#End If
End Sub

'= not implemented =======================================================

Public Sub SetAutoLogonPolicy(ByVal AutoLogonPolicy As WinHttpRequestAutoLogonPolicy)
    #If AutoLogonPolicy Then '--- touch args for MZ-Tools
    #End If
    Err.Raise E_NOTIMPL, MODULE_NAME & ".SetAutoLogonPolicy", m_oSocket.GetErrorDescription(E_NOTIMPL)
End Sub

'= private ===============================================================

Private Function pvSendHeaders(uRequest As UcsRequestType) As Boolean
    Const FUNC_NAME     As String = "pvSendHeaders"
    Dim sHttpVersion    As String
    Dim sProxyAuth      As String
    Dim sRequestLine    As String
    
    On Error GoTo EH
    With uRequest
        .SendBuffer.Size = 0
        .SendBuffer.Pos = 0
        sHttpVersion = "HTTP/1." & -m_vOptions(WinHttpRequestOption_EnableHttp1_1)
        If LenB(.CurrentProxy.User) <> 0 Or LenB(.CurrentProxy.Pass) <> 0 Then
            sProxyAuth = "Basic " & Replace(ToBase64Array(pvToTextArray(.CurrentProxy.User & ":" & .CurrentProxy.Pass, ucsScpAcp)), vbCrLf, vbNullString)
        End If
        If m_eState < ucsWaitSendProxy And pvIsEqual(.Remote.Protocol, "https") And LenB(.CurrentProxy.Host) <> 0 Then
            pvBufferWriteArray .SendBuffer, pvToTextArray( _
                "CONNECT " & .Remote.Host & ":" & .Remote.Port & " " & sHttpVersion & vbCrLf & _
                HDR_HOST & ": " & .Remote.Host & ":" & .Remote.Port & IIf(LenB(sProxyAuth) <> 0, vbCrLf & _
                HDR_PROXY_AUTH & ": " & sProxyAuth, vbNullString) & HDR_DELIM, ucsScpAcp)
            pvSetState ucsWaitSendProxy
        Else
            sRequestLine = .Remote.Path & .Remote.QueryString & " " & sHttpVersion
            If pvIsEqual(.Remote.Protocol, "http") And LenB(.CurrentProxy.Host) <> 0 Then
                sRequestLine = pvFormatHost(.Remote) & sRequestLine
                SetRequestHeader HDR_PROXY_AUTH, sProxyAuth
                SetRequestHeader HDR_PROXY_CONNECTION, STR_KEEP_ALIVE
            Else
                SetRequestHeader HDR_PROXY_AUTH, vbNullString
                SetRequestHeader HDR_PROXY_CONNECTION, vbNullString
            End If
            pvBufferWriteArray .SendBuffer, pvToTextArray( _
                .Method & " " & sRequestLine & vbCrLf & _
                pvJoinHeaders(.Headers) & HDR_DELIM, ucsScpAcp)
            pvSetState ucsWaitSendBody
        End If
    End With
    '--- success
    pvSendHeaders = True
QH:
    Exit Function
EH:
    pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, Err.Description
End Function

Private Function pvSendBody(uRequest As UcsRequestType) As Boolean
    Const FUNC_NAME     As String = "pvSendBody"
    Dim lSize           As Long
    Dim lResult         As Long
    Dim hResult         As Long
    
    On Error GoTo EH
    With uRequest
        Do
            lSize = .SendBuffer.Size - .SendBuffer.Pos
            If lSize <= 0 Then
                If m_eState < ucsWaitRecvProxy Then
                    pvSetState ucsWaitRecvProxy
                    pvSendBody = True
                    GoTo QH
                Else
                    If pvArraySize(.SendBuffer.Data) <> DEF_BUFFER_SIZE Then
                        ReDim .SendBuffer.Data(0 To DEF_BUFFER_SIZE - 1) As Byte
                    End If
                    hResult = IStream_Read(.SendStream, .SendBuffer.Data, lSize)
                    If hResult < 0 Then
                        pvSetError hResult, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "IStream_Read"
                        GoTo QH
                    End If
                    If lSize = 0 Then
                        m_uResponse.RecvBuffer.Size = 0
                        m_uResponse.ChunksBuffer.Size = 0
                        pvSetState ucsWaitRecvHeaders
                        pvSendBody = True
                        GoTo QH
                    End If
                    .SendBuffer.Size = lSize
                    .SendBuffer.Pos = 0
                End If
            End If
            If lSize <= 0 Then
                Exit Do
            End If
            lResult = m_oSocket.Send(VarPtr(.SendBuffer.Data(.SendBuffer.Pos)), lSize)
            If lResult < 0 Then
                If Not m_oSocket.HasPendingEvent Then
                    pvSetError m_oSocket.LastError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "m_oSocket.Send"
                    GoTo QH
                End If
            Else
                .SendBuffer.Pos = .SendBuffer.Pos + lResult
            End If
            If m_oSocket.HasPendingEvent Then
                Exit Do
            End If
        Loop
    End With
    '--- success
    pvSendBody = True
QH:
    Exit Function
EH:
    pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, Err.Description
End Function

Private Function pvRecvHeaders(baData() As Byte, uResponse As UcsResponseType, uRequest As UcsRequestType) As Boolean
    Const FUNC_NAME     As String = "pvRecvHeaders"
    Const sizeof_HDR_DELIM As Long = 4   '-- vbCrLf & vbCrLf
    Const sizeof_HTTP_VER As Long = 8    '-- "HTTP/1.1"
    Const sizeof_HTTP_STATUS As Long = 3 '-- "200"
    Dim lPos            As Long
    Dim vSplit          As Variant
    Dim vElem           As Variant
    Dim uRedirect       As UcsParsedUrl
    Dim lIdx            As Long
    Dim sLocation       As String
    Dim sEscaped        As String
    Dim hResult         As Long
    
    On Error GoTo EH
    With uResponse
        pvBufferWriteArray .RecvBuffer, baData
        Do
            lPos = InStrB(1, .RecvBuffer.Data, StrConv(HDR_DELIM, vbFromUnicode))
            If lPos = 0 Or lPos + sizeof_HDR_DELIM - 1 > .RecvBuffer.Size Then
                If .RecvBuffer.Size > m_vOptions(WinHttpRequestOption_MaxResponseHeaderSize) Then
                    pvSetError ERROR_WINHTTP_HEADER_SIZE_OVERFLOW, MODULE_NAME & "." & FUNC_NAME
                    GoTo QH
                End If
                Exit Do
            End If
            .AllHeaders = Left$(pvFromTextArray(.RecvBuffer.Data, ucsScpAcp), lPos - 1)
            '--- unfold headers
            If InStr(.AllHeaders, vbCrLf & " ") > 0 Or InStr(.AllHeaders, vbCrLf & vbTab) > 0 Then
                .AllHeaders = Replace(.AllHeaders, vbCrLf & " ", " ")
                .AllHeaders = Replace(.AllHeaders, vbCrLf & vbTab, vbTab)
            End If
            vSplit = Split(.AllHeaders, vbCrLf)
            If UBound(vSplit) < 0 Then
                pvSetError ERROR_WINHTTP_INVALID_SERVER_RESPONSE, MODULE_NAME & "." & FUNC_NAME
                GoTo QH
            End If
            If StrComp(Left$(vSplit(0), 5), "HTTP/", vbTextCompare) <> 0 Then
                pvSetError ERROR_WINHTTP_INVALID_SERVER_RESPONSE, MODULE_NAME & "." & FUNC_NAME
                GoTo QH
            End If
            lIdx = 0
            For Each vElem In vSplit
                vElem = Split(vElem, ":", Limit:=2)
                If UBound(vElem) >= 0 Then
                    vElem(0) = Trim$(vElem(0))
                    If UBound(vElem) > 0 Then
                        vElem(1) = Trim$(vElem(1))
                        If Not .Headers.Exists(vElem(0)) Then
                            .Headers.Item(vElem(0)) = vElem(1)
                        End If
                        If pvIsEqual(CStr(vElem(0)), HDR_SET_COOKIE) Then
                            With pvParseHeaderAttribs(vElem(1))
                                pvSetResponseCookie uRequest.Remote.Host, .Item("domain"), .Item("path"), .Item(0), .Exists("secure"), IIf(.Exists("max-age"), CStr(.Item("max-age")), vbNullString)
                            End With
                        End If
                    Else
                        .Headers.Item(lIdx) = vElem(0)
                    End If
                End If
                lIdx = lIdx + 1
            Next
            .Status = Val(Mid$(vSplit(0), 1 + sizeof_HTTP_VER + 1, sizeof_HTTP_STATUS))
            .StatusText = Mid$(vSplit(0), 1 + sizeof_HTTP_VER + 1 + sizeof_HTTP_STATUS + 1)
            Select Case .Status
            Case Is < 100, Is > 599
                pvSetError ERROR_WINHTTP_INVALID_SERVER_RESPONSE, MODULE_NAME & "." & FUNC_NAME
                GoTo QH
            Case 100 To 199
                If m_eState = ucsWaitRecvProxy Or .Status = 101 Then
                    GoTo TryDownload
                End If
                '--- discard interim 1xx response headers and continue reading final response
                lPos = lPos + sizeof_HDR_DELIM - 1
                If .RecvBuffer.Size > lPos Then
                    Call CopyMemory(.RecvBuffer.Data(0), .RecvBuffer.Data(lPos), .RecvBuffer.Size - lPos)
                    .RecvBuffer.Size = .RecvBuffer.Size - lPos
                Else
                    .RecvBuffer.Size = 0
                    Erase .RecvBuffer.Data
                End If
                .Status = 0
                .StatusText = vbNullString
                .AllHeaders = vbNullString
                .Headers.RemoveAll
            Case 301, 302, 303, 307, 308
                If m_eState = ucsWaitRecvProxy Or Not m_vOptions(WinHttpRequestOption_EnableRedirects) Or Not .Headers.Exists(HDR_LOCATION) Then
                    GoTo TryDownload
                End If
                sLocation = Trim$(.Headers.Item(HDR_LOCATION))
                If LenB(sLocation) = 0 Or pvContainsCrLf(sLocation) Then
                    pvSetError ERROR_WINHTTP_INVALID_URL, MODULE_NAME & "." & FUNC_NAME
                    GoTo QH
                End If
                With uRequest
                    .NumOfRedirects = .NumOfRedirects + 1
                    If .NumOfRedirects > m_vOptions(WinHttpRequestOption_MaxAutomaticRedirects) Then
                        GoTo TryDownload
                    End If
                    sLocation = pvResolveRedirectUrl(sLocation, .Remote)
                    sEscaped = pvEscapeUrl(sLocation)
                    If pvContainsCrLf(sEscaped) Then
                        pvSetError ERROR_WINHTTP_INVALID_URL, MODULE_NAME & "." & FUNC_NAME
                        GoTo QH
                    End If
                    #If ImplUseDebugLog Then
                        DebugLog MODULE_NAME, FUNC_NAME, "Redirecting to " & sEscaped
                    #End If
                    If Not pvParseUrl(sEscaped, uRedirect, .Remote.Protocol) Or LenB(uRedirect.Host) = 0 Then
                        pvSetError ERROR_WINHTTP_INVALID_URL, MODULE_NAME & "." & FUNC_NAME
                        GoTo QH
                    End If
                    If m_vOptions(WinHttpRequestOption_RejectUserpwd) Then
                        uRedirect.User = vbNullString
                        uRedirect.Pass = vbNullString
                    End If
                    If Not pvIsProtocolSupported(uRedirect.Protocol) Then
                        pvSetError ERROR_WINHTTP_UNRECOGNIZED_SCHEME, MODULE_NAME & "." & FUNC_NAME
                        GoTo QH
                    End If
                    If Not m_vOptions(WinHttpRequestOption_EnableHttpsToHttpRedirects) Then
                        If pvIsProtocolSecure(.Remote.Protocol) And Not pvIsProtocolSecure(uRedirect.Protocol) Then
                            GoTo TryDownload
                        End If
                    End If
                    m_vOptions(WinHttpRequestOption_URL) = sEscaped
                    If Not pvIsSameOrigin(.Remote, uRedirect) Then
                        SetRequestHeader HDR_AUTHORIZATION, vbNullString
                    ElseIf LenB(uRedirect.User) = 0 And LenB(uRedirect.Pass) = 0 Then
                        uRedirect.User = .Remote.User
                        uRedirect.Pass = .Remote.Pass
                    End If
                    If (uResponse.Status = 301 Or uResponse.Status = 302) And .Method = "POST" _
                            Or uResponse.Status = 303 And .Method <> "GET" And .Method <> "HEAD" Then
                        .Method = "GET"
                        Set .SendStream = Nothing
                        SetRequestHeader HDR_CONTENT_LENGTH, vbNullString
                        SetRequestHeader HDR_CONTENT_TYPE, vbNullString
                    ElseIf Not .SendStream Is Nothing Then
                        hResult = IStream_Seek(.SendStream, 0, STREAM_SEEK_SET)
                        If hResult < 0 Then
                            pvSetError hResult, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "IStream_Seek(STREAM_SEEK_SET)"
                            GoTo QH
                        End If
                    End If
                    If LenB(.CurrentProxy.Host) <> 0 And pvIsEqual(GetResponseHeader(HDR_PROXY_CONNECTION), STR_KEEP_ALIVE) And pvIsEqual(.Remote.Protocol, "http") Then
                        '--- keep proxy connection alive
                    ElseIf LenB(.CurrentProxy.Host) = 0 And pvIsEqual(GetResponseHeader(HDR_CONNECTION), STR_KEEP_ALIVE) And pvIsSameOrigin(.Remote, uRedirect) Then
                        '--- keep host connection alive
                    Else
                        m_oSocket.Close_
                        Set m_oSocket = pvCreateNewSocket
                    End If
                    .Remote = uRedirect
                    '--- prepare headers
                    If LenB(.Remote.User) <> 0 Or LenB(.Remote.Pass) <> 0 Then
                        SetRequestHeader HDR_AUTHORIZATION, "Basic " & Replace(ToBase64Array( _
                            pvToTextArray(.Remote.User & ":" & .Remote.Pass, ucsScpAcp)), vbCrLf, vbNullString)
                    End If
                    SetRequestHeader HDR_HOST, pvFormatHostHeader(.Remote)
                    SetRequestHeader HDR_COOKIE, pvGetAllCookies(.Remote.Host, .Remote.Path, pvIsProtocolSecure(.Remote.Protocol))
                    pvResetResponse uResponse
                    '--- try to reuse socket if not closed (keep-alive)
                    pvSetState ucsWaitResolve
                    If Not m_oSocket.IsClosed Then
                        If Not pvDrainKeepAlive() Then
                            m_oSocket.Close_
                            Set m_oSocket = pvCreateNewSocket
                        End If
                    End If
                    If m_oSocket.IsClosed Then
                        If Not m_oSocket.Create(SocketType:=ucsSckStream) Then
                            pvSetError m_oSocket.LastError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "m_oSocket.Create"
                            GoTo QH
                        End If
                        If Not pvConnectRemote(uRequest) Then
                            pvSetError m_oSocket.LastError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "m_oSocket.Connect"
                            GoTo QH
                        End If
                    Else
                        m_oSocket.PostEvent ucsSfdWrite
                    End If
                End With
                Exit Do
            Case Else
TryDownload:
                If m_eState = ucsWaitRecvProxy Then
                    If .Status >= 200 And .Status <= 299 Then
                        #If ImplUseTls Then
                            If pvIsProtocolSecure(uRequest.Remote.Protocol) Then
                                Dim oRootCa As cTlsSocket
                                If pvIsProtocolSecure(uRequest.CurrentProxy.Protocol) Then
                                    Dim oBaseSocket As cTlsSocket
                                    Set oBaseSocket = m_oSocket
                                    Set m_oSocket = pvCreateNewSocket
                                    Set m_oSocket.Socket = oBaseSocket
                                    Set oBaseSocket.CallbackWeakRef = m_oSocket
                                End If
                                Set oRootCa = m_vOptions(WinHttpRequestOption_RootCA)
                                If Not m_oSocket.StartTls(uRequest.Remote.Host, pvLocalFeatures, RootCa:=oRootCa) Then
                                    pvSetError m_oSocket.LastError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "m_oSocket.StartTls"
                                    GoTo QH
                                End If
                            End If
                        #End If
                        pvResetResponse uResponse
                        pvSendHeaders uRequest
                    Else
                        pvSetError ERROR_WINHTTP_INVALID_SERVER_RESPONSE, MODULE_NAME & "." & FUNC_NAME, "Proxy CONNECT failed: " & .Status & " " & .StatusText
                        GoTo QH
                    End If
                Else
                    Set uRequest.SendStream = Nothing
                    uRequest.Headers.RemoveAll
                    '--- Message Body Length section from https://www.rfc-editor.org/rfc/rfc7230#section-3.3.3
                    Select Case .Status
                    Case 100 To 199, 204, 304
                        .ContentLength = 0
                    Case Else
                        If uRequest.Method = "HEAD" Then
                            .ContentLength = 0
                        ElseIf .Headers.Exists(HDR_CONTENT_LENGTH) Then
                            .ContentLength = Val(.Headers.Item(HDR_CONTENT_LENGTH))
                        End If
                    End Select
                    .TransferEncoding = GetResponseHeader("Transfer-Encoding")
                    .ContentEncoding = GetResponseHeader("Content-Encoding")
                    pvSetState ucsWaitRecvBody
                    lPos = lPos + sizeof_HDR_DELIM - 1
                    If .RecvBuffer.Size <= lPos Then
                        baData = vbNullString
                    Else
                        ReDim baData(0 To .RecvBuffer.Size - lPos - 1) As Byte
                        Call CopyMemory(baData(0), .RecvBuffer.Data(lPos), UBound(baData) + 1)
                    End If
                    RaiseEvent OnResponseStart(.Status, GetResponseHeader(HDR_CONTENT_TYPE))
                    .RecvBuffer.Size = 0
                    Erase .RecvBuffer.Data
                    Set .RecvStream = SHCreateMemStream(ByVal 0, 0)
                    .Text = vbNullChar
                End If
                Exit Do
            End Select
        Loop
    End With
    '--- success
    pvRecvHeaders = True
QH:
    Exit Function
EH:
    pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, Err.Description
End Function

Private Function pvRecvBody(baData() As Byte, uResponse As UcsResponseType, Optional ByVal Flush As Boolean) As Boolean
    Const FUNC_NAME     As String = "pvRecvBody"
    Dim hResult         As Long
    Dim baTemp()        As Byte
    Dim lConsumed       As Long
    Dim lSize           As Long
    Dim lIdx            As Long
    Dim uChunk          As UcsBuffer
    Dim pOutput         As IUnknown
    
    On Error GoTo EH
    With uResponse
        If UBound(baData) >= 0 Then
            If pvIsEqual(.TransferEncoding, "chunked") Then
                pvBufferWriteArray .ChunksBuffer, baData
                If Not pvParseChunks(.ChunksBuffer, .TransferChunks, lSize, lConsumed) Then
                    pvSetError ERROR_WINHTTP_INVALID_SERVER_RESPONSE, MODULE_NAME & "." & FUNC_NAME
                    GoTo QH
                End If
                For lIdx = 0 To lSize - 1
                    uChunk = .TransferChunks(lIdx)
                    If uChunk.Size = 0 Then
                        .ChunkedDone = True
                        pvSetState ucsIdle
                        Flush = True
                        Exit For
                    End If
                    ReDim baTemp(0 To uChunk.Size - 1) As Byte
                    Call CopyMemory(baTemp(0), .ChunksBuffer.Data(uChunk.Pos), UBound(baTemp) + 1)
                    .BytesProgress = .BytesProgress + UBound(baTemp) + 1
                    RaiseEvent OnResponseDataAvailable(baTemp)
                    pvBufferWriteArray .RecvBuffer, baTemp
                Next
                If lConsumed > 0 Then
                    lSize = .ChunksBuffer.Size - lConsumed
                    If lSize > 0 Then
                        Call CopyMemory(.ChunksBuffer.Data(0), .ChunksBuffer.Data(lConsumed), lSize)
                        .ChunksBuffer.Size = lSize
                    Else
                        .ChunksBuffer.Size = 0
                        Erase .ChunksBuffer.Data
                    End If
                End If
            Else
                .BytesProgress = .BytesProgress + UBound(baData) + 1
                RaiseEvent OnResponseDataAvailable(baData)
                pvBufferWriteArray .RecvBuffer, baData
                If .BytesProgress >= .ContentLength And .ContentLength >= 0 Then
                    pvSetState ucsIdle
                    Flush = True
                End If
            End If
        ElseIf .BytesProgress >= .ContentLength And .ContentLength >= 0 Then
            pvSetState ucsIdle
            Flush = True
        End If
        If .RecvBuffer.Size > 0 Then
            If .RecvBuffer.Size >= DEF_BUFFER_SIZE Or Flush Then
                If .RecvBuffer.Size < UBound(.RecvBuffer.Data) + 1 Then
                    ReDim Preserve .RecvBuffer.Data(0 To .RecvBuffer.Size - 1) As Byte
                End If
                hResult = IStream_Write(.RecvStream, .RecvBuffer.Data)
                .RecvBuffer.Size = 0
                Erase .RecvBuffer.Data
                If hResult = E_INSUFFICIENTMEMORY Then
                    Set .RecvStream = Nothing
                ElseIf hResult < 0 Then
                    pvSetError hResult, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "IStream_Write"
                    GoTo QH
                End If
            End If
        End If
        If Flush Then
            If pvIsEqual(.ContentEncoding, "gzip") And Not .RecvStream Is Nothing Then
                hResult = IStream_Seek(.RecvStream, 0, STREAM_SEEK_SET)
                If hResult < 0 Then
                    pvSetError hResult, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "IStream_Seek(STREAM_SEEK_SET)"
                    GoTo QH
                End If
                If Not pvUngzipStream(.RecvStream, pOutput) Then
                    GoTo QH
                End If
                Set .RecvStream = pOutput
                .ContentEncoding = vbNullString
            End If
            RaiseEvent OnResponseFinished
        End If
    End With
    '--- success
    pvRecvBody = True
QH:
    Exit Function
EH:
    pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, Err.Description
End Function

Private Function pvEscapeUrl(sUrl As String) As String
    Const URL_ESCAPE_PERCENT As Long = &H1000
    Dim sEncoded        As String
    Dim lFlags          As Long
    Dim vSplit          As Variant
    
    sEncoded = StrConv(pvToTextArray(sUrl, m_vOptions(WinHttpRequestOption_URLCodePage)), vbUnicode)
    If Not m_vOptions(WinHttpRequestOption_UrlEscapeDisable) Then
        If m_vOptions(WinHttpRequestOption_EscapePercentInURL) Then
            lFlags = lFlags Or URL_ESCAPE_PERCENT
        End If
        vSplit = Split(sEncoded, "?", Limit:=2)
        pvEscapeUrl = pvEscapePart(vSplit(0), lFlags)
        '--- append query string and anchor
        If UBound(vSplit) > 0 Then
            If Not m_vOptions(WinHttpRequestOption_UrlEscapeDisableQuery) Then
                pvEscapeUrl = pvEscapeUrl & "?" & pvEscapePart(vSplit(1), lFlags)
            Else
                pvEscapeUrl = pvEscapeUrl & "?" & vSplit(1)
            End If
        End If
    Else
        pvEscapeUrl = sEncoded
    End If
End Function

Private Function pvEscapePart(ByVal sPart As String, ByVal lFlags As Long) As String
    Dim sOutput         As String
    Dim lSize           As Long
    Dim hResult         As Long
    Dim baTemp()        As Byte
    
    lSize = Len(sPart)
    sOutput = String$(lSize, 0)
    If IsNT Then
        hResult = UrlEscapeW(StrPtr(sPart), StrPtr(sOutput), lSize, lFlags)
    Else
        hResult = UrlEscapeA(sPart, sOutput, lSize, lFlags)
    End If
    If hResult = E_POINTER Then
        sOutput = String$(lSize, 0)
        If IsNT Then
            hResult = UrlEscapeW(StrPtr(sPart), StrPtr(sOutput), lSize, lFlags)
        Else
            hResult = UrlEscapeA(sPart, sOutput, lSize, lFlags)
        End If
    End If
    If hResult < 0 Then
        Err.Raise hResult, "UrlEscape", m_oSocket.GetErrorDescription(hResult)
    End If
    baTemp = pvToTextArray(Left$(sOutput, lSize), ucsScpAcp)
    For lSize = 0 To UBound(baTemp)
        If baTemp(lSize) < &H80 Then
            pvEscapePart = pvEscapePart & Chr$(baTemp(lSize))
        Else
            pvEscapePart = pvEscapePart & "%" & Right$("0" & Hex$(baTemp(lSize)), 2)
        End If
    Next
End Function

Private Function pvCreateNewSocket() As Object
    #If ImplUseTls Then
        Set pvCreateNewSocket = New cTlsSocket
    #Else
        Set pvCreateNewSocket = New cAsyncSocket
    #End If
End Function

Private Function pvGetBaseSocket() As Object
    #If ImplUseTls Then
        Set pvGetBaseSocket = m_oSocket.Socket
    #Else
        Set pvGetBaseSocket = m_oSocket
    #End If
End Function

Private Function pvConnectRemote(uRequest As UcsRequestType) As Boolean
    Const FUNC_NAME     As String = "pvConnectRemote"
    Dim lIdx            As Long
    Dim uRemote         As UcsParsedUrl

    With uRequest
        .CurrentProxy.Host = vbNullString
        For lIdx = 0 To UBound(.ProxyList)
            If LenB(.ProxyList(lIdx).Host) <> 0 Then
                If (pvIsEqual(.ProxyList(lIdx).Anchor, .Remote.Protocol) Or LenB(.ProxyList(lIdx).Anchor) = 0) Then
                    If Not pvMatchBypassList(.Remote, .BypassList) Then
                        .CurrentProxy.Protocol = .ProxyList(lIdx).Protocol
                        .CurrentProxy.Host = .ProxyList(lIdx).Host
                        .CurrentProxy.Port = .ProxyList(lIdx).Port
                        If LenB(.ProxyList(lIdx).User) <> 0 Or LenB(.ProxyList(lIdx).Pass) <> 0 Then
                            .CurrentProxy.User = .ProxyList(lIdx).User
                            .CurrentProxy.Pass = .ProxyList(lIdx).Pass
                        End If
                    Else
                        #If ImplUseDebugLog Then
                            DebugLog MODULE_NAME, FUNC_NAME, "Bypass proxy for " & pvFormatHost(.Remote)
                        #End If
                    End If
                    Exit For
                End If
            End If
        Next
        If LenB(.CurrentProxy.Host) <> 0 Then
            uRemote = .CurrentProxy
        Else
            uRemote = .Remote
        End If
        #If ImplUseTls Then
            Dim oRootCa         As cTlsSocket
            
            Set oRootCa = m_vOptions(WinHttpRequestOption_RootCA)
            pvConnectRemote = m_oSocket.Connect(uRemote.Host, uRemote.Port, _
                UseTls:=pvIsProtocolSecure(uRemote.Protocol), LocalFeatures:=pvLocalFeatures, _
                RootCa:=oRootCa)
        #Else
            pvConnectRemote = m_oSocket.Connect(uRemote.Host, uRemote.Port)
        #End If
    End With
End Function

Private Function pvMatchBypassList(uRemote As UcsParsedUrl, vBypassList As Variant) As Boolean
    Dim vElem           As Variant
    
    If IsArray(vBypassList) Then
        For Each vElem In vBypassList
            If pvMatchRemote(uRemote, LCase$(vElem)) Then
                pvMatchBypassList = True
                Exit For
            End If
        Next
    End If
End Function

Private Function pvMatchRemote(uRemote As UcsParsedUrl, sBypass As String) As Boolean
    Dim sHost           As String
    
    If LenB(sBypass) = 0 Then
        Exit Function
    End If
    If sBypass = "<local>" Then
        If InStr(uRemote.Host, ".") = 0 Then
            pvMatchRemote = True
        ElseIf pvIsPrivateIpv4(uRemote.Host) Then
            pvMatchRemote = True
        End If
    Else
        sHost = LCase$(uRemote.Host)
        If sHost Like sBypass Then
            pvMatchRemote = True
        ElseIf "." & sHost Like sBypass Then
            pvMatchRemote = True
        ElseIf sHost & ":" & uRemote.Port Like sBypass Then
            pvMatchRemote = True
        ElseIf "." & sHost & ":" & uRemote.Port Like sBypass Then
            pvMatchRemote = True
        End If
    End If
End Function

Private Function pvIsPrivateIpv4(sHost As String) As Boolean
    Dim vOctets         As Variant
    Dim lIdx            As Long
    Dim aVal(0 To 3)    As Long
    Dim sPart           As String
    Dim lChar           As Long
    
    vOctets = Split(sHost, ".")
    If UBound(vOctets) <> 3 Then
        Exit Function
    End If
    For lIdx = 0 To 3
        sPart = CStr(vOctets(lIdx))
        If Len(sPart) = 0 Or Len(sPart) > 3 Then
            Exit Function
        End If
        For lChar = 1 To Len(sPart)
            If Asc(Mid$(sPart, lChar, 1)) < 48 Or Asc(Mid$(sPart, lChar, 1)) > 57 Then
                Exit Function
            End If
        Next
        aVal(lIdx) = CLng(sPart)
        If aVal(lIdx) > 255 Then
            Exit Function
        End If
    Next
    If aVal(0) = 10 Or aVal(0) = 127 Then
        pvIsPrivateIpv4 = True
    ElseIf aVal(0) = 192 And aVal(1) = 168 Then
        pvIsPrivateIpv4 = True
    ElseIf aVal(0) = 172 And aVal(1) >= 16 And aVal(1) <= 31 Then
        pvIsPrivateIpv4 = True
    ElseIf aVal(0) = 169 And aVal(1) = 254 Then
        pvIsPrivateIpv4 = True
    End If
End Function

Private Function pvIsProtocolSupported(sProtocol As String) As Boolean
    #If ImplUseTls Then
        pvIsProtocolSupported = (pvIsEqual(sProtocol, "http") Or pvIsEqual(sProtocol, "https"))
    #Else
        pvIsProtocolSupported = pvIsEqual(sProtocol, "http")
    #End If
End Function

Private Function pvIsProtocolSecure(sProtocol As String) As Boolean
    pvIsProtocolSecure = pvIsEqual(sProtocol, "https")
End Function

Private Function pvContainsCrLf(sText As String) As Boolean
    pvContainsCrLf = (InStr(sText, vbCr) > 0 Or InStr(sText, vbLf) > 0 Or InStr(sText, vbNullChar) > 0)
End Function

Private Function pvIsSameOrigin(uFirst As UcsParsedUrl, uSecond As UcsParsedUrl) As Boolean
    pvIsSameOrigin = pvIsEqual(uFirst.Protocol, uSecond.Protocol) And _
        pvIsEqual(uFirst.Host, uSecond.Host) And _
        uFirst.Port = uSecond.Port
End Function

Private Function pvFormatHostHeader(uRemote As UcsParsedUrl) As String
    Dim lDefPort        As Long
    
    lDefPort = IIf(pvIsProtocolSecure(uRemote.Protocol), 443, 80)
    If uRemote.Port <> 0 And uRemote.Port <> lDefPort Then
        pvFormatHostHeader = uRemote.Host & ":" & uRemote.Port
    Else
        pvFormatHostHeader = uRemote.Host
    End If
End Function

Private Function pvFormatHost(uRemote As UcsParsedUrl) As String
    If LenB(uRemote.Host) <> 0 Then
        pvFormatHost = uRemote.Protocol & "://" & pvFormatHostHeader(uRemote)
    End If
End Function

Private Function pvResolveRedirectUrl(sLocation As String, uBase As UcsParsedUrl) As String
    Dim lIdx            As Long
    Dim sCh             As String
    Dim sBaseOrigin     As String
    Dim sBaseDir        As String
    Dim lSlash          As Long
    
    sLocation = Trim$(sLocation)
    If LenB(sLocation) = 0 Then
        Exit Function
    End If
    sBaseOrigin = pvFormatHost(uBase)
    If Left$(sLocation, 2) = "//" Then
        pvResolveRedirectUrl = uBase.Protocol & ":" & sLocation
        Exit Function
    End If
    '--- check for explicit scheme before any /, ?, #
    For lIdx = 1 To Len(sLocation)
        sCh = Mid$(sLocation, lIdx, 1)
        If sCh = ":" Then
            If lIdx > 1 Then
                pvResolveRedirectUrl = sLocation
                Exit Function
            End If
            Exit For
        ElseIf sCh = "/" Or sCh = "?" Or sCh = "#" Then
            Exit For
        End If
    Next
    Select Case Left$(sLocation, 1)
    Case "/"
        pvResolveRedirectUrl = sBaseOrigin & pvNormalizeUrlPath(sLocation)
    Case "?"
        pvResolveRedirectUrl = sBaseOrigin & uBase.Path & sLocation
    Case "#"
        pvResolveRedirectUrl = sBaseOrigin & uBase.Path & uBase.QueryString & sLocation
    Case Else
        lSlash = InStrRev(uBase.Path, "/")
        If lSlash > 0 Then
            sBaseDir = Left$(uBase.Path, lSlash)
        Else
            sBaseDir = "/"
        End If
        pvResolveRedirectUrl = sBaseOrigin & pvNormalizeUrlPath(sBaseDir & sLocation)
    End Select
End Function

Private Function pvNormalizeUrlPath(sPathWithSuffix As String) As String
    Dim lQPos           As Long
    Dim lHPos           As Long
    Dim lSplitPos       As Long
    Dim sPath           As String
    Dim sSuffix         As String
    Dim vParts          As Variant
    Dim aStack()        As String
    Dim lTop            As Long
    Dim lIdx            As Long
    Dim sSeg            As String
    Dim bTrailingSlash  As Boolean
    
    lQPos = InStr(sPathWithSuffix, "?")
    lHPos = InStr(sPathWithSuffix, "#")
    If lQPos > 0 And (lHPos = 0 Or lQPos < lHPos) Then
        lSplitPos = lQPos
    ElseIf lHPos > 0 Then
        lSplitPos = lHPos
    End If
    If lSplitPos > 0 Then
        sPath = Left$(sPathWithSuffix, lSplitPos - 1)
        sSuffix = Mid$(sPathWithSuffix, lSplitPos)
    Else
        sPath = sPathWithSuffix
    End If
    bTrailingSlash = (Right$(sPath, 1) = "/" Or Right$(sPath, 2) = "/." Or Right$(sPath, 3) = "/..")
    vParts = Split(sPath, "/")
    ReDim aStack(0 To UBound(vParts) + 1) As String
    For lIdx = 0 To UBound(vParts)
        sSeg = CStr(vParts(lIdx))
        Select Case sSeg
        Case vbNullString, "."
            '--- skip
        Case ".."
            If lTop > 0 Then
                lTop = lTop - 1
            End If
        Case Else
            aStack(lTop) = sSeg
            lTop = lTop + 1
        End Select
    Next
    If lTop = 0 Then
        pvNormalizeUrlPath = "/" & sSuffix
    Else
        ReDim Preserve aStack(0 To lTop - 1) As String
        pvNormalizeUrlPath = "/" & Join(aStack, "/") & IIf(bTrailingSlash, "/", vbNullString) & sSuffix
    End If
End Function

Private Function pvDrainKeepAlive() As Boolean
    Dim baData()        As Byte
    Dim lTotal          As Long
    Dim lMaxDrain       As Long
    
    lMaxDrain = m_vOptions(WinHttpRequestOption_MaxResponseDrainSize)
    With m_oSocket
        .ReceiveArray baData
        lTotal = pvArraySize(baData)
        If lTotal > 0 Then
            Do While lTotal < lMaxDrain
                If Not .SyncWaitForEvent(100, ucsSfdRead) Then
                    Exit Do
                End If
                .ReceiveArray baData
                If pvArraySize(baData) = 0 Then
                    Exit Do
                End If
                lTotal = lTotal + pvArraySize(baData)
            Loop
        End If
    End With
    pvDrainKeepAlive = (lTotal < lMaxDrain)
End Function

Private Function pvWaitForState(ByVal eState As UcsStateEnum, ByVal Timeout As Long) As Boolean
    Const WSAEWOULDBLOCK As Long = 10035
    Dim dblTimerEx      As Double
    Dim lRemaining      As Long
    
    dblTimerEx = TimerEx
    lRemaining = -1
    Do While m_eState <> ucsIdle And m_eState <= eState
        If Timeout > 0 Then
            lRemaining = Timeout - Int((TimerEx - dblTimerEx) * 1000)
            If lRemaining <= 0 Then
                pvSetError ERROR_WINHTTP_TIMEOUT
                GoTo QH
            End If
        End If
        '--- note: call pvGetBaseSocket on each iteration because socket instance might change on redirect
        With pvGetBaseSocket
            If .HasPendingResolve Then
                If Not .SyncWaitForEvent(lRemaining, [_ucsSfdResolve]) Then
                    GoTo QH
                End If
            Else
                If Not .SyncWaitForEvent(lRemaining) Then
                    GoTo QH
                End If
            End If
            .SyncProcessMsgQueue
            If .LastError.Number <> 0 And .LastError.Number <> WSAEWOULDBLOCK Then
                GoTo QH
            End If
        End With
    Loop
    '--- success
    pvWaitForState = True
QH:
    With pvGetBaseSocket.LastError
        If .Number <> 0 And .Number <> WSAEWOULDBLOCK Then
            pvSetError .Number, .Source, .Description
            pvWaitForState = False
        End If
    End With
End Function

Private Sub pvResetResponse(uResponse As UcsResponseType)
    With uResponse
        .Status = 0
        .StatusText = vbNullString
        .AllHeaders = vbNullString
        .Headers.RemoveAll
        .BytesProgress = 0
        .ContentLength = -1
        .TransferEncoding = vbNullString
        .ChunkedDone = False
        .ContentEncoding = vbNullString
        .RecvBuffer.Size = 0
        Erase .RecvBuffer.Data
        .ChunksBuffer.Size = 0
        Erase .ChunksBuffer.Data
        Set .RecvStream = Nothing
        .Text = vbNullChar
    End With
End Sub

Private Sub pvSetState(ByVal eValue As UcsStateEnum)
    m_eState = eValue
End Sub

Private Sub pvSetError(ByVal ErrNumber As Long, Optional ErrSource As String, Optional ErrDescription As String)
    Const FUNC_NAME     As String = "pvSetError"
    
    On Error GoTo EH
    If LenB(ErrDescription) = 0 Then
        If Not m_oSocket Is Nothing Then
            ErrDescription = m_oSocket.GetErrorDescription(ErrNumber)
        Else
            ErrDescription = "Error " & ErrNumber
        End If
    End If
    #If ImplUseDebugLog Then
        DebugLog MODULE_NAME, "pvSetError", ErrDescription & " &H" & Hex$(ErrNumber) & " [" & Replace(ErrSource, vbCrLf, "; ") & "]"
    #End If
    m_vLastError = Array(ErrNumber, ErrSource, ErrDescription)
    RaiseEvent OnError(ErrNumber, ErrDescription & IIf(LenB(ErrSource) <> 0, " [" & Replace(ErrSource, vbCrLf, "; ") & "]", vbNullString))
    Abort
    Exit Sub
EH:
    PrintError FUNC_NAME
End Sub

Private Function pvJoinHeaders(oDict As Object) As String
    Const FUNC_NAME     As String = "pvJoinHeaders"
    Dim vSplit          As Variant
    Dim vKey            As Variant
    Dim lIdx            As Long
    
    On Error GoTo EH
    vSplit = oDict.Keys
    For Each vKey In vSplit
        vSplit(lIdx) = vSplit(lIdx) & ": " & oDict.Item(vKey)
        lIdx = lIdx + 1
    Next
    pvJoinHeaders = Join(vSplit, vbCrLf)
    Exit Function
EH:
    PrintError FUNC_NAME
End Function

Private Function pvParseChunks(uBuffer As UcsBuffer, aOutput() As UcsBuffer, lOutSize As Long, lConsumed As Long) As Boolean
    Const FUNC_NAME     As String = "pvParseChunks"
    Const sizeof_CrLf   As Long = 2
    Const MAX_CHUNK_LINE As Long = 4096
    Dim lPtr            As Long
    Dim lStart          As Long
    Dim lPos            As Long
    Dim lDataPos        As Long
    Dim lTrailerEnd     As Long
    Dim sTemp           As String
    Dim lSemi           As Long
    Dim lCharIdx        As Long
    Dim lChar           As Long
    Dim lSize           As Long
    
    On Error GoTo EH
    lOutSize = 0
    lConsumed = 0
    If uBuffer.Size <= 0 Then
        pvParseChunks = True
        Exit Function
    End If
    Call CopyMemory(lPtr, ByVal ArrPtr(aOutput), 4)
    If lPtr = 0 Then
        ReDim aOutput(0 To 7) As UcsBuffer
    End If
    lStart = 1
    Do
        lPos = InStrB(lStart, uBuffer.Data, StrConv(vbCrLf, vbFromUnicode))
        If lPos = 0 Or lPos + sizeof_CrLf - 1 > uBuffer.Size Then
            If uBuffer.Size - (lStart - 1) > MAX_CHUNK_LINE Then
                GoTo QH
            End If
            Exit Do
        End If
        If lPos <= lStart Then
            GoTo QH
        End If
        sTemp = String$(lPos - lStart, 0)
        Call CopyMemory(ByVal sTemp, uBuffer.Data(lStart - 1), Len(sTemp))
        lSemi = InStr(sTemp, ";")
        If lSemi > 0 Then
            sTemp = Left$(sTemp, lSemi - 1)
        End If
        sTemp = Trim$(sTemp)
        Do While Len(sTemp) > 1 And Left$(sTemp, 1) = "0"
            sTemp = Mid$(sTemp, 2)
        Loop
        If Len(sTemp) = 0 Or Len(sTemp) > 7 Then
            GoTo QH
        End If
        lSize = 0
        For lCharIdx = 1 To Len(sTemp)
            lChar = Asc(Mid$(sTemp, lCharIdx, 1))
            Select Case lChar
            Case 48 To 57
                lSize = lSize * 16 + (lChar - 48)
            Case 65 To 70
                lSize = lSize * 16 + (lChar - 55)
            Case 97 To 102
                lSize = lSize * 16 + (lChar - 87)
            Case Else
                GoTo QH
            End Select
        Next
        lDataPos = lPos + sizeof_CrLf - 1
        If lSize = 0 Then
            If lDataPos + sizeof_CrLf > uBuffer.Size Then
                Exit Do
            End If
            If uBuffer.Data(lDataPos) = 13 And uBuffer.Data(lDataPos + 1) = 10 Then
                lConsumed = lDataPos + sizeof_CrLf
            Else
                lTrailerEnd = InStrB(lDataPos + 1, uBuffer.Data, StrConv(HDR_DELIM, vbFromUnicode))
                If lTrailerEnd = 0 Or lTrailerEnd + 3 > uBuffer.Size Then
                    If uBuffer.Size - lDataPos > m_vOptions(WinHttpRequestOption_MaxResponseHeaderSize) Then
                        GoTo QH
                    End If
                    Exit Do
                End If
                lConsumed = lTrailerEnd + 3
            End If
            If UBound(aOutput) < lOutSize Then
                ReDim Preserve aOutput(0 To 2 * UBound(aOutput) + 1) As UcsBuffer
            End If
            With aOutput(lOutSize)
                .Pos = lDataPos
                .Size = 0
            End With
            lOutSize = lOutSize + 1
            Exit Do
        End If
        If lSize > uBuffer.Size - lDataPos - sizeof_CrLf Then
            Exit Do
        End If
        If uBuffer.Data(lDataPos + lSize) <> 13 Or uBuffer.Data(lDataPos + lSize + 1) <> 10 Then
            GoTo QH
        End If
        If UBound(aOutput) < lOutSize Then
            ReDim Preserve aOutput(0 To 2 * UBound(aOutput) + 1) As UcsBuffer
        End If
        With aOutput(lOutSize)
            .Pos = lDataPos
            .Size = lSize
        End With
        lOutSize = lOutSize + 1
        lConsumed = lDataPos + lSize + sizeof_CrLf
        lStart = lConsumed + 1
        If lStart > uBuffer.Size Then
            Exit Do
        End If
    Loop
    '--- success
    pvParseChunks = True
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
End Function

Private Function pvParseUrl(sUrl As String, uParsed As UcsParsedUrl, Optional DefProtocol As String) As Boolean
    Const STR_PATTERN   As String = "^(?:(?:([^:/?#]+):)?//)?(?:([^:@/?#]*)(?::([^@/?#]*))?@)?(\[[^\]]*\]|[A-Za-z0-9_.-]*)(?::([0-9]+))?(/[^?#]*)?(\?[^#]*)?(#.*)?$"
    Dim uEmpty          As UcsParsedUrl
    Dim aMatches()      As String
    
    uParsed = uEmpty
    If Not pvRegExpExec(sUrl, STR_PATTERN, aMatches) Then
        Exit Function
    End If
    uParsed.Protocol = aMatches(0)
    If LenB(uParsed.Protocol) = 0 Then
        uParsed.Protocol = DefProtocol
    End If
    uParsed.User = aMatches(1)
    uParsed.Pass = aMatches(2)
    uParsed.Host = aMatches(3)
    uParsed.UserPort = aMatches(4)
    uParsed.Port = Val(uParsed.UserPort)
    If uParsed.Port = 0 Then
        Select Case LCase$(uParsed.Protocol)
        Case "https"
            uParsed.Port = 443
        Case "socks5"
            uParsed.Port = 1080
        Case Else
            uParsed.Port = 80
        End Select
    End If
    uParsed.Path = aMatches(5)
    If LenB(uParsed.Path) = 0 Then
        uParsed.Path = "/"
    End If
    uParsed.QueryString = aMatches(6)
    uParsed.Anchor = aMatches(7)
    pvParseUrl = True
End Function

Private Function pvParseHeaderAttribs(ByVal sHeader As String) As Object
    Dim lLen            As Long
    Dim lStart          As Long
    Dim lPos            As Long
    Dim bInQuotes       As Boolean
    Dim sCh             As String
    Dim sToken          As String
    Dim lEqPos          As Long
    Dim lScan           As Long
    Dim sKey            As String
    Dim sValue          As String
    Dim lIdx            As Long
    
    Set pvParseHeaderAttribs = CreateObject("Scripting.Dictionary")
    pvParseHeaderAttribs.CompareMode = vbTextCompare
    lLen = Len(sHeader)
    lStart = 1
    Do While lStart <= lLen
        bInQuotes = False
        lPos = lStart
        Do While lPos <= lLen
            sCh = Mid$(sHeader, lPos, 1)
            If sCh = """" Then
                bInQuotes = Not bInQuotes
            ElseIf sCh = ";" And Not bInQuotes Then
                Exit Do
            End If
            lPos = lPos + 1
        Loop
        sToken = Trim$(Mid$(sHeader, lStart, lPos - lStart))
        pvParseHeaderAttribs.Item(lIdx) = sToken
        If LenB(sToken) <> 0 Then
            lEqPos = 0
            bInQuotes = False
            For lScan = 1 To Len(sToken)
                sCh = Mid$(sToken, lScan, 1)
                If sCh = """" Then
                    bInQuotes = Not bInQuotes
                ElseIf sCh = "=" And Not bInQuotes Then
                    lEqPos = lScan
                    Exit For
                End If
            Next
            If lEqPos > 0 Then
                sKey = Trim$(Left$(sToken, lEqPos - 1))
                sValue = Trim$(Mid$(sToken, lEqPos + 1))
            Else
                sKey = sToken
                sValue = vbNullString
            End If
            If Len(sKey) >= 2 And Left$(sKey, 1) = """" And Right$(sKey, 1) = """" Then
                sKey = Mid$(sKey, 2, Len(sKey) - 2)
            End If
            If Len(sValue) >= 2 And Left$(sValue, 1) = """" And Right$(sValue, 1) = """" Then
                sValue = Mid$(sValue, 2, Len(sValue) - 2)
            End If
            If LenB(sKey) <> 0 And Not pvParseHeaderAttribs.Exists(sKey) Then
                pvParseHeaderAttribs.Item(sKey) = sValue
            End If
        End If
        lIdx = lIdx + 1
        lStart = lPos + 1
    Loop
End Function

Private Function pvRegExpExec(sText As String, sPattern As String, aMatches() As String) As Boolean
    '--- matches sText (in whole) against a minimal regexp subset: literals, "\" escapes, ".",
    '--- char classes w/ ranges and negation, "?"/"*"/"+" on atoms, capturing "(...)" and
    '--- non-capturing "(?:...)" groups w/ alternation "|" inside and optional "?" quantifier
    Dim aMap()          As Long
    Dim aStack()        As Long
    Dim aCapStart()     As Long
    Dim aCapLen()       As Long
    Dim lIdx            As Long
    Dim lTop            As Long
    Dim lCount          As Long
    
    ReDim aMap(0 To Len(sPattern) + 1) As Long
    ReDim aStack(0 To Len(sPattern) + 1) As Long
    lIdx = 1
    Do While lIdx <= Len(sPattern)
        Select Case Mid$(sPattern, lIdx, 1)
        Case "\"
            lIdx = lIdx + 1
        Case "["
            lIdx = pvRegExpClassEnd(sPattern, lIdx)
        Case "("
            aStack(lTop) = lIdx
            lTop = lTop + 1
            If Mid$(sPattern, lIdx + 1, 2) <> "?:" Then
                lCount = lCount + 1
                aMap(lIdx) = lCount
            End If
        Case ")"
            lTop = lTop - 1
            aMap(lIdx) = aMap(aStack(lTop))
        End Select
        lIdx = lIdx + 1
    Loop
    ReDim aCapStart(0 To lCount) As Long
    ReDim aCapLen(0 To lCount) As Long
    If Not pvRegExpMatch(sPattern, 1, sText, 1, aMap, aCapStart, aCapLen) Then
        Exit Function
    End If
    If lCount > 0 Then
        ReDim aMatches(0 To lCount - 1) As String
        For lIdx = 1 To lCount
            If aCapLen(lIdx) > 0 Then
                aMatches(lIdx - 1) = Mid$(sText, aCapStart(lIdx), aCapLen(lIdx))
            End If
        Next
    Else
        Erase aMatches
    End If
    pvRegExpExec = True
End Function

Private Function pvRegExpMatch(sPat As String, ByVal lPatPos As Long, sText As String, ByVal lTxtPos As Long, aMap() As Long, aCapStart() As Long, aCapLen() As Long) As Boolean
    Dim lNext           As Long
    Dim lClose          As Long
    Dim lBody           As Long
    Dim lGroup          As Long
    Dim lCount          As Long
    Dim lMin            As Long
    Dim aSaveStart()    As Long
    Dim aSaveLen()      As Long
    
    Do
        If lPatPos > Len(sPat) Then
            pvRegExpMatch = (lTxtPos > Len(sText))
            Exit Function
        End If
        Select Case Mid$(sPat, lPatPos, 1)
        Case "^"
            If lTxtPos <> 1 Then
                Exit Function
            End If
            lPatPos = lPatPos + 1
        Case "$"
            If lTxtPos <= Len(sText) Then
                Exit Function
            End If
            lPatPos = lPatPos + 1
        Case "("
            lClose = pvRegExpGroupEnd(sPat, lPatPos + 1)
            lGroup = aMap(lPatPos)
            lBody = lPatPos + 1
            If Mid$(sPat, lBody, 2) = "?:" Then
                lBody = lBody + 2
            End If
            aSaveStart = aCapStart
            aSaveLen = aCapLen
            Do
                If lGroup <> 0 Then
                    aCapStart(lGroup) = lTxtPos
                End If
                If pvRegExpMatch(sPat, lBody, sText, lTxtPos, aMap, aCapStart, aCapLen) Then
                    pvRegExpMatch = True
                    Exit Function
                End If
                aCapStart = aSaveStart
                aCapLen = aSaveLen
                lBody = pvRegExpGroupEnd(sPat, lBody, StopAtPipe:=True)
                If Mid$(sPat, lBody, 1) <> "|" Then
                    Exit Do
                End If
                lBody = lBody + 1
            Loop
            If Mid$(sPat, lClose + 1, 1) <> "?" Then
                Exit Function
            End If
            lPatPos = lClose + 2
        Case ")"
            If aMap(lPatPos) <> 0 Then
                aCapLen(aMap(lPatPos)) = lTxtPos - aCapStart(aMap(lPatPos))
            End If
            lPatPos = lPatPos + 1
            If Mid$(sPat, lPatPos, 1) = "?" Then
                lPatPos = lPatPos + 1
            End If
        Case "|"
            '--- current alternative matched -> close enclosing group and continue after it
            lClose = pvRegExpGroupEnd(sPat, lPatPos + 1)
            If aMap(lClose) <> 0 Then
                aCapLen(aMap(lClose)) = lTxtPos - aCapStart(aMap(lClose))
            End If
            lPatPos = lClose + 1
            If Mid$(sPat, lPatPos, 1) = "?" Then
                lPatPos = lPatPos + 1
            End If
        Case Else
            If Mid$(sPat, lPatPos, 1) = "\" Then
                lNext = lPatPos + 2
            ElseIf Mid$(sPat, lPatPos, 1) = "[" Then
                lNext = pvRegExpClassEnd(sPat, lPatPos) + 1
            Else
                lNext = lPatPos + 1
            End If
            Select Case Mid$(sPat, lNext, 1)
            Case "?"
                If pvRegExpAtom(sPat, lPatPos, sText, lTxtPos) Then
                    aSaveStart = aCapStart
                    aSaveLen = aCapLen
                    If pvRegExpMatch(sPat, lNext + 1, sText, lTxtPos + 1, aMap, aCapStart, aCapLen) Then
                        pvRegExpMatch = True
                        Exit Function
                    End If
                    aCapStart = aSaveStart
                    aCapLen = aSaveLen
                End If
                lPatPos = lNext + 1
            Case "*", "+"
                If Mid$(sPat, lNext, 1) = "+" Then
                    lMin = 1
                Else
                    lMin = 0
                End If
                lCount = 0
                Do While pvRegExpAtom(sPat, lPatPos, sText, lTxtPos + lCount)
                    lCount = lCount + 1
                Loop
                aSaveStart = aCapStart
                aSaveLen = aCapLen
                Do While lCount >= lMin
                    If pvRegExpMatch(sPat, lNext + 1, sText, lTxtPos + lCount, aMap, aCapStart, aCapLen) Then
                        pvRegExpMatch = True
                        Exit Function
                    End If
                    aCapStart = aSaveStart
                    aCapLen = aSaveLen
                    lCount = lCount - 1
                Loop
                Exit Function
            Case Else
                If Not pvRegExpAtom(sPat, lPatPos, sText, lTxtPos) Then
                    Exit Function
                End If
                lPatPos = lNext
                lTxtPos = lTxtPos + 1
            End Select
        End Select
    Loop
End Function

Private Function pvRegExpAtom(sPat As String, ByVal lPatPos As Long, sText As String, ByVal lTxtPos As Long) As Boolean
    If lTxtPos > Len(sText) Then
        Exit Function
    End If
    Select Case Mid$(sPat, lPatPos, 1)
    Case "\"
        pvRegExpAtom = (Mid$(sPat, lPatPos + 1, 1) = Mid$(sText, lTxtPos, 1))
    Case "."
        pvRegExpAtom = True
    Case "["
        pvRegExpAtom = pvRegExpClass(sPat, lPatPos, Mid$(sText, lTxtPos, 1))
    Case Else
        pvRegExpAtom = (Mid$(sPat, lPatPos, 1) = Mid$(sText, lTxtPos, 1))
    End Select
End Function

Private Function pvRegExpClass(sPat As String, ByVal lPatPos As Long, sChar As String) As Boolean
    Dim bNegate         As Boolean
    Dim bFound          As Boolean
    Dim sCh             As String
    
    lPatPos = lPatPos + 1
    If Mid$(sPat, lPatPos, 1) = "^" Then
        bNegate = True
        lPatPos = lPatPos + 1
    End If
    Do While lPatPos <= Len(sPat)
        sCh = Mid$(sPat, lPatPos, 1)
        If sCh = "]" Then
            Exit Do
        ElseIf sCh = "\" Then
            bFound = bFound Or (Mid$(sPat, lPatPos + 1, 1) = sChar)
            lPatPos = lPatPos + 2
        ElseIf Mid$(sPat, lPatPos + 1, 1) = "-" And Mid$(sPat, lPatPos + 2, 1) <> "]" And lPatPos + 2 <= Len(sPat) Then
            bFound = bFound Or (sChar >= sCh And sChar <= Mid$(sPat, lPatPos + 2, 1))
            lPatPos = lPatPos + 3
        Else
            bFound = bFound Or (sCh = sChar)
            lPatPos = lPatPos + 1
        End If
    Loop
    pvRegExpClass = bFound Xor bNegate
End Function

Private Function pvRegExpClassEnd(sPat As String, ByVal lPatPos As Long) As Long
    lPatPos = lPatPos + 1
    If Mid$(sPat, lPatPos, 1) = "^" Then
        lPatPos = lPatPos + 1
    End If
    Do While lPatPos <= Len(sPat)
        Select Case Mid$(sPat, lPatPos, 1)
        Case "\"
            lPatPos = lPatPos + 1
        Case "]"
            Exit Do
        End Select
        lPatPos = lPatPos + 1
    Loop
    pvRegExpClassEnd = lPatPos
End Function

Private Function pvRegExpGroupEnd(sPat As String, ByVal lPatPos As Long, Optional ByVal StopAtPipe As Boolean) As Long
    Dim lDepth          As Long
    
    Do While lPatPos <= Len(sPat)
        Select Case Mid$(sPat, lPatPos, 1)
        Case "\"
            lPatPos = lPatPos + 1
        Case "["
            lPatPos = pvRegExpClassEnd(sPat, lPatPos)
        Case "("
            lDepth = lDepth + 1
        Case ")"
            If lDepth = 0 Then
                Exit Do
            End If
            lDepth = lDepth - 1
        Case "|"
            If lDepth = 0 And StopAtPipe Then
                Exit Do
            End If
        End Select
        lPatPos = lPatPos + 1
    Loop
    pvRegExpGroupEnd = lPatPos
End Function

Private Function pvMapCharset(sCharset As String) As UcsAsyncSocketCodePageEnum
    Dim vElem           As Variant
    
    ' https://www.iana.org/assignments/character-sets/character-sets.xhtml
    ' https://docs.microsoft.com/en-us/windows/win32/intl/code-page-identifiers
    Select Case LCase$(sCharset)
    Case "utf-8"
        pvMapCharset = ucsScpUtf8
    Case "utf-7"
        pvMapCharset = 65000
    Case "utf-16"
        pvMapCharset = 1200
    Case "utf-32"
        pvMapCharset = 12000
    Case "iso-8859-1", "latin1"
        pvMapCharset = 28591
    Case "iso-8859-2", "latin2"
        pvMapCharset = 28592
    Case "iso-8859-3", "latin3"
        pvMapCharset = 28593
    Case "iso-8859-4", "latin4"
        pvMapCharset = 28594
    Case "iso-8859-5", "cyrillic"
        pvMapCharset = 28595
    Case "iso-8859-6", "arabic"
        pvMapCharset = 28596
    Case "iso-8859-7", "greek"
        pvMapCharset = 28597
    Case "iso-8859-8", "hebrew"
        pvMapCharset = 28598
    Case "iso-8859-9", "latin5"
        pvMapCharset = 28599
    Case "iso-8859-13"
        pvMapCharset = 28603
    Case "iso-8859-15", "latin-9"
        pvMapCharset = 28605
    Case "koi8-r"
        pvMapCharset = 20866
    Case "koi8-u"
        pvMapCharset = 21866
    Case "us-ascii"
        pvMapCharset = 20127
    Case "shift_jis"
        pvMapCharset = 932
    Case "gb2312"
        pvMapCharset = 936
    Case "ks_c_5601-1987"
        pvMapCharset = 949
    Case "big5"
        pvMapCharset = 950
    Case "cp1025"
        pvMapCharset = 21025
    Case Else
        For Each vElem In Split("windows- dos- cp x-cp ibm")
            If pvIsEqual(Left$(sCharset, Len(vElem)), CStr(vElem)) Then
                pvMapCharset = Val(Mid$(sCharset, Len(vElem) + 1))
                If pvMapCharset <> 0 Then
                    Exit Function
                End If
            End If
        Next
        '--- fallback
        pvMapCharset = ucsScpAcp
    End Select
End Function

Private Function archive_read_new() As Long
    If m_lArchiveDecorated = 0 Then
        '--- initial check: probe decorated export first, error 453 -> undecorated (Win11)
        On Error Resume Next
        archive_read_new = archive_read_new_d()
        If Err.Number = 453 Then '--- Specified DLL function not found
            m_lArchiveDecorated = 2
        ElseIf Err.Number = 0 Then
            m_lArchiveDecorated = 1
        End If
        On Error GoTo 0
        If m_lArchiveDecorated = 1 Then
            Exit Function
        End If
    End If
    If m_lArchiveDecorated = 2 Then
        archive_read_new = archive_read_new_u()
    Else
        archive_read_new = archive_read_new_d()
    End If
End Function

Private Function archive_read_free(ByVal hArchive As Long) As Long
    If m_lArchiveDecorated = 2 Then
        archive_read_free = archive_read_free_u(hArchive)
    Else
        archive_read_free = archive_read_free_d(hArchive)
    End If
End Function

Private Function archive_read_support_filter_gzip(ByVal hArchive As Long) As Long
    If m_lArchiveDecorated = 2 Then
        archive_read_support_filter_gzip = archive_read_support_filter_gzip_u(hArchive)
    Else
        archive_read_support_filter_gzip = archive_read_support_filter_gzip_d(hArchive)
    End If
End Function

Private Function archive_read_support_format_raw(ByVal hArchive As Long) As Long
    If m_lArchiveDecorated = 2 Then
        archive_read_support_format_raw = archive_read_support_format_raw_u(hArchive)
    Else
        archive_read_support_format_raw = archive_read_support_format_raw_d(hArchive)
    End If
End Function

Private Function archive_read_open(ByVal hArchive As Long, ByVal pClientData As Long, ByVal lOpener As Long, ByVal lReader As Long, ByVal lCloser As Long) As Long
    If m_lArchiveDecorated = 2 Then
        archive_read_open = archive_read_open_u(hArchive, pClientData, lOpener, lReader, lCloser)
    Else
        archive_read_open = archive_read_open_d(hArchive, pClientData, lOpener, lReader, lCloser)
    End If
End Function

Private Function archive_read_next_header(ByVal hArchive As Long, pHeader As Long) As Long
    If m_lArchiveDecorated = 2 Then
        archive_read_next_header = archive_read_next_header_u(hArchive, pHeader)
    Else
        archive_read_next_header = archive_read_next_header_d(hArchive, pHeader)
    End If
End Function

Private Function archive_read_data(ByVal hArchive As Long, pBuffer As Byte, ByVal lSize As Long) As Long
    If m_lArchiveDecorated = 2 Then
        archive_read_data = archive_read_data_u(hArchive, pBuffer, lSize)
    Else
        archive_read_data = archive_read_data_d(hArchive, pBuffer, lSize)
    End If
End Function

Private Function pvUngzipStream(pInput As IUnknown, pOutput As IUnknown) As Boolean
    Const FUNC_NAME     As String = "pvUngzipStream"
    Const BUFF_SIZE     As Long = 65536
    Dim baData()        As Byte
    Dim hArchive        As Long
    Dim lSize           As Long
    Dim lTotalSize      As Long
    Dim lResult         As Long
    Dim lReaderPfn      As Long
    Dim lThunkPtr       As Long
    Dim hResult         As Long
        
    On Error GoTo EH
    ReDim m_uResponse.ContentData(0 To BUFF_SIZE - 1) As Byte
    hArchive = archive_read_new()
    If hArchive = 0 Then
        pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "archive_read_new", "Decompression init failed"
        GoTo QH
    End If
    lResult = archive_read_support_filter_gzip(hArchive)
    If lResult <> 0 Then
        pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "archive_read_support_filter_gzip", "Decompression init failed (" & lResult & ")"
        GoTo QH
    End If
    lResult = archive_read_support_format_raw(hArchive)
    If lResult <> 0 Then
        pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "archive_read_support_format_raw", "Decompression init failed (" & lResult & ")"
        GoTo QH
    End If
    lReaderPfn = pvAddressOfReaderCallback.ArchiveReaderCallback(0, Nothing, 0)
    lThunkPtr = InitRedirectReaderThunk(ObjPtr(Me), lReaderPfn)
    If lThunkPtr = 0 Then
        pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, "Failed to allocate reader thunk"
        GoTo QH
    End If
    lResult = archive_read_open(hArchive, ObjPtr(pInput), 0, lThunkPtr, 0)
    If lResult <> 0 Then
        pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "archive_read_open", "Decompression error (" & lResult & ")"
        GoTo QH
    End If
    lResult = archive_read_next_header(hArchive, 0)
    If lResult <> 0 Then
        pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "archive_read_next_header", "Decompression error (" & lResult & ")"
        GoTo QH
    End If
    ReDim baData(0 To BUFF_SIZE - 1) As Byte
    Do
        lSize = archive_read_data(hArchive, baData(0), BUFF_SIZE)
        If lSize < 0 Then
            pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "archive_read_data", "Decompression error (" & lSize & ")"
            GoTo QH
        End If
        If lSize = 0 Then
            Exit Do
        End If
        If lTotalSize > MAX_DECOMPRESS_SIZE - lSize Then
            pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, "Decompressed response exceeds maximum size"
            GoTo QH
        End If
        lTotalSize = lTotalSize + lSize
        If pOutput Is Nothing Then
            Set pOutput = SHCreateMemStream(baData(0), lSize)
            If pOutput Is Nothing Then
                pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "SHCreateMemStream", "Out of memory"
                GoTo QH
            End If
            hResult = IStream_Seek(pOutput, 0, STREAM_SEEK_END, 0)
            If hResult < 0 Then
                pvSetError hResult, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "IStream_Seek"
                GoTo QH
            End If
        Else
            hResult = IStream_Write(pOutput, baData, Length:=lSize)
            If hResult < 0 Then
                pvSetError hResult, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "IStream_Write"
                GoTo QH
            End If
        End If
    Loop
    If pOutput Is Nothing Then
        Set pOutput = SHCreateMemStream(ByVal 0, 0)
    End If
    '--- success
    pvUngzipStream = True
QH:
    If hArchive <> 0 Then
        Call archive_read_free(hArchive)
    End If
    If lThunkPtr <> 0 Then
        Call VirtualFree(lThunkPtr, 0, MEM_RELEASE)
    End If
    Erase m_uResponse.ContentData
    Exit Function
EH:
    pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, Err.Description
    Resume QH
End Function

Public Function ArchiveReaderCallback(ByVal hArchive As Long, ByVal pInput As IUnknown, lBufferPtr As Long) As Long
Attribute ArchiveReaderCallback.VB_MemberFlags = "40"
    Const FUNC_NAME     As String = "ArchiveReaderCallback"
    Dim hResult         As Long
    Dim lSize           As Long

    On Error GoTo EH
    #If hArchive Then '--- touch args
    #End If
    hResult = IStream_Read(pInput, m_uResponse.ContentData, lSize)
    If hResult < 0 Then
        GoTo QH
    End If
    If lSize > 0 Then
        lBufferPtr = VarPtr(m_uResponse.ContentData(0))
        '--- success
        ArchiveReaderCallback = lSize
    End If
QH:
    Exit Function
EH:
    PrintError FUNC_NAME
End Function

Private Function InitRedirectReaderThunk(ByVal ParamValue As Long, ByVal pfnDest As Long) As Long
    ' 54                   push        esp
    ' 54                   push        esp
    ' 33 C0                xor         eax,eax
    ' B0 14                mov         al,14h
    ' FF 34 04             push        dword ptr [esp+eax]
    ' FF 34 04             push        dword ptr [esp+eax]
    ' FF 34 04             push        dword ptr [esp+eax]
    ' B8 XX XX XX XX       mov         eax,XXXXXXXXXX
    ' 50                   push        eax
    ' 90                   nop
    ' 90                   nop
    ' B8 YY YY YY YY       mov         eax,YYYYYYYYYY
    ' FF D0                call        eax
    ' 58                   pop         eax
    ' C2 0C 00             ret         0Ch
    ' 90                   nop
    ' 90                   nop
    Dim uThunk          As UcsRedirectReaderThunk
    Dim lPtr            As Long
    
    With uThunk
        .Code(0) = &HC0335454
        .Code(1) = &H34FF14B0
        .Code(2) = &H434FF04
        .Code(3) = &HB80434FF
        .Code(4) = ParamValue
        .Code(5) = &HB8909050
        .Code(6) = pfnDest
        .Code(7) = &HC258D0FF
        .Code(8) = &H9090000C
    End With
    lPtr = VirtualAlloc(0, LenB(uThunk), MEM_COMMIT, PAGE_EXECUTE_READWRITE)
    If lPtr <> 0 Then
        Call CopyMemory(ByVal lPtr, uThunk.Code(0), LenB(uThunk))
        InitRedirectReaderThunk = lPtr
    End If
End Function

Private Function pvToTextArray(sText As String, Optional ByVal CodePage As UcsAsyncSocketCodePageEnum = ucsScpUtf8) As Byte()
    pvToTextArray = m_oSocket.ToTextArray(sText, CodePage)
End Function

Private Function pvFromTextArray(baText() As Byte, Optional ByVal CodePage As UcsAsyncSocketCodePageEnum = ucsScpUtf8) As String
    pvFromTextArray = m_oSocket.FromTextArray(baText, CodePage)
End Function

Private Function pvToStringAndFree(ByVal lPtr As Long) As Variant
    If lPtr Then
        pvToStringAndFree = String$(lstrlenW(lPtr), 0)
        Call CopyMemory(ByVal StrPtr(pvToStringAndFree), ByVal lPtr, LenB(pvToStringAndFree))
        Call GlobalFree(lPtr)
    End If
End Function

Public Sub SetCookie(ByVal sDomain As String, ByVal sPath As String, ByVal sValue As String)
    Dim bHostOnly       As Boolean
    
    bHostOnly = (LenB(Trim$(sDomain)) = 0)
    pvStoreCookie sDomain, sPath, sValue, False, bHostOnly, False
End Sub

Private Sub pvSetResponseCookie(sHost As String, ByVal sDomain As String, ByVal sPath As String, ByVal sValue As String, ByVal IsSecure As Boolean, sMaxAge As String)
    Dim bHostOnly       As Boolean
    Dim bDelete         As Boolean
    
    sDomain = Trim$(sDomain)
    If LenB(sDomain) <> 0 Then
        If Not pvIsValidCookieDomain(sHost, sDomain) Then
            Exit Sub
        End If
    Else
        sDomain = sHost
        bHostOnly = True
    End If
    If LenB(sMaxAge) <> 0 And IsNumeric(sMaxAge) Then
        If Val(sMaxAge) <= 0 Then
            bDelete = True
        End If
    End If
    pvStoreCookie sDomain, sPath, sValue, IsSecure, bHostOnly, bDelete
End Sub

Private Sub pvStoreCookie(ByVal sDomain As String, ByVal sPath As String, ByVal sValue As String, ByVal IsSecure As Boolean, ByVal IsHostOnly As Boolean, ByVal IsDelete As Boolean)
    Dim oCol            As Collection
    Dim lEqPos          As Long
    Dim sName           As String
    Dim lIdx            As Long
    Dim vParts          As Variant
    Dim sExistingName   As String
    Dim sFlags          As String
    
    sValue = Trim$(sValue)
    If LenB(sValue) = 0 Or pvContainsCrLf(sValue) Or pvContainsCrLf(sDomain) Or pvContainsCrLf(sPath) Then
        Exit Sub
    End If
    sDomain = LCase$(Trim$(sDomain))
    If Left$(sDomain, 1) = "." Then
        sDomain = Mid$(sDomain, 2)
    End If
    If Right$(sDomain, 1) = "." Then
        sDomain = Left$(sDomain, Len(sDomain) - 1)
    End If
    If LenB(sDomain) = 0 Then
        sDomain = LCase$(m_uRequest.Remote.Host)
        If Right$(sDomain, 1) = "." Then
            sDomain = Left$(sDomain, Len(sDomain) - 1)
        End If
    End If
    If LenB(sDomain) = 0 Then
        Exit Sub
    End If
    If Left$(sPath, 1) <> "/" Then
        sPath = pvDefaultCookiePath(m_uRequest.Remote.Path)
    End If
    If m_oCookies.Exists(sDomain) Then
        Set oCol = m_oCookies.Item(sDomain)
    ElseIf IsDelete Then
        Exit Sub
    Else
        Set oCol = New Collection
        Set m_oCookies.Item(sDomain) = oCol
    End If
    lEqPos = InStr(sValue, "=")
    If lEqPos > 0 Then
        sName = Trim$(Left$(sValue, lEqPos - 1))
    Else
        sName = sValue
    End If
    For lIdx = oCol.Count To 1 Step -1
        vParts = Split(oCol.Item(lIdx), Chr$(1), Limit:=3)
        If UBound(vParts) >= 2 Then
            If CStr(vParts(0)) = sPath And ((InStr(CStr(vParts(1)), "H") > 0) = IsHostOnly) Then
                lEqPos = InStr(CStr(vParts(2)), "=")
                If lEqPos > 0 Then
                    sExistingName = Trim$(Left$(CStr(vParts(2)), lEqPos - 1))
                Else
                    sExistingName = CStr(vParts(2))
                End If
                If sExistingName = sName Then
                    oCol.Remove lIdx
                End If
            End If
        End If
    Next
    If Not IsDelete Then
        sFlags = IIf(IsSecure, "S", vbNullString) & IIf(IsHostOnly, "H", vbNullString)
        oCol.Add sPath & Chr$(1) & sFlags & Chr$(1) & sValue
    End If
End Sub

Private Function pvDefaultCookiePath(sReqPath As String) As String
    Dim lSlash          As Long
    
    If LenB(sReqPath) = 0 Or Left$(sReqPath, 1) <> "/" Then
        pvDefaultCookiePath = "/"
    Else
        lSlash = InStrRev(sReqPath, "/")
        If lSlash <= 1 Then
            pvDefaultCookiePath = "/"
        Else
            pvDefaultCookiePath = Left$(sReqPath, lSlash - 1)
        End If
    End If
End Function

Private Function pvMatchCookiePath(sReqPath As String, sCookiePath As String) As Boolean
    If sReqPath = sCookiePath Then
        pvMatchCookiePath = True
    ElseIf Left$(sReqPath, Len(sCookiePath)) = sCookiePath Then
        If Right$(sCookiePath, 1) = "/" Then
            pvMatchCookiePath = True
        ElseIf Mid$(sReqPath, Len(sCookiePath) + 1, 1) = "/" Then
            pvMatchCookiePath = True
        End If
    End If
End Function

Private Function pvIsIpHost(sHost As String) As Boolean
    Dim lIdx            As Long
    Dim lChar           As Long
    
    If LenB(sHost) = 0 Then
        Exit Function
    End If
    If Left$(sHost, 1) = "[" Then
        pvIsIpHost = True
        Exit Function
    End If
    For lIdx = 1 To Len(sHost)
        lChar = Asc(Mid$(sHost, lIdx, 1))
        If Not ((lChar >= 48 And lChar <= 57) Or lChar = 46) Then
            Exit Function
        End If
    Next
    pvIsIpHost = True
End Function

Private Function pvIsValidCookieDomain(ByVal sHost As String, ByVal sDomain As String) As Boolean
    sHost = LCase$(Trim$(sHost))
    If Right$(sHost, 1) = "." Then
        sHost = Left$(sHost, Len(sHost) - 1)
    End If
    sDomain = LCase$(Trim$(sDomain))
    If Left$(sDomain, 1) = "." Then
        sDomain = Mid$(sDomain, 2)
    End If
    If Right$(sDomain, 1) = "." Then
        sDomain = Left$(sDomain, Len(sDomain) - 1)
    End If
    If LenB(sHost) = 0 Or LenB(sDomain) = 0 Or pvContainsCrLf(sDomain) Then
        Exit Function
    End If
    If sHost = sDomain Then
        pvIsValidCookieDomain = True
    ElseIf pvIsIpHost(sHost) Then
        pvIsValidCookieDomain = False
    ElseIf InStr(sDomain, ".") = 0 Then
        '--- reject bare TLD / single-label domain attributes
        pvIsValidCookieDomain = False
    ElseIf Len(sHost) > Len(sDomain) + 1 Then
        pvIsValidCookieDomain = (Right$(sHost, Len(sDomain) + 1) = "." & sDomain)
    End If
End Function

Private Function pvGetAllCookies(ByVal sDomain As String, ByVal sPath As String, Optional ByVal IsSecure As Boolean) As String
    Dim vRetVal         As Variant
    Dim oCol            As Collection
    Dim vKey            As Variant
    Dim bExactHost      As Boolean
    Dim bIsIp           As Boolean
    Dim lDot            As Long
    
    vRetVal = Array()
    sDomain = LCase$(Trim$(sDomain))
    If Right$(sDomain, 1) = "." Then
        sDomain = Left$(sDomain, Len(sDomain) - 1)
    End If
    If Left$(sPath, 1) <> "/" Then
        sPath = "/"
    End If
    bExactHost = True
    bIsIp = pvIsIpHost(sDomain)
    Do While LenB(sDomain) <> 0
        If m_oCookies.Exists(sDomain) Then
            Set oCol = m_oCookies.Item(sDomain)
            For Each vKey In oCol
                vKey = Split(vKey, Chr$(1), Limit:=3)
                If UBound(vKey) >= 2 Then
                    If (InStr(CStr(vKey(1)), "S") = 0 Or IsSecure) And (InStr(CStr(vKey(1)), "H") = 0 Or bExactHost) Then
                        If pvMatchCookiePath(sPath, CStr(vKey(0))) Then
                            ReDim Preserve vRetVal(0 To UBound(vRetVal) + 1) As Variant
                            vRetVal(UBound(vRetVal)) = vKey(2)
                        End If
                    End If
                End If
            Next
        End If
        If bIsIp Then
            Exit Do
        End If
        lDot = InStr(sDomain, ".")
        If lDot = 0 Then
            Exit Do
        End If
        sDomain = Mid$(sDomain, lDot + 1)
        If InStr(sDomain, ".") = 0 Then
            Exit Do
        End If
        bExactHost = False
    Loop
    pvGetAllCookies = Join(vRetVal, "; ")
End Function

Private Function pvIsEqual(sFirst As String, sSecond As String) As Boolean
    If Len(sFirst) = Len(sSecond) Then
        pvIsEqual = (StrComp(sFirst, sSecond, vbTextCompare) = 0)
    End If
End Function

Private Function pvGetByteArrayPtr(vValue As Variant) As Long
    Dim lPtr            As Long
    
    Call CopyMemory(lPtr, ByVal VarPtr(vValue) + 8, 4)
    Call CopyMemory(pvGetByteArrayPtr, ByVal lPtr + 12, 4)
End Function

'= buffers ===============================================================

Private Function AsIStream(ByVal pUnk As IUnknown) As IUnknown
    Const IDX_QueryInterface As Long = 0
    Static IID_IStream(0 To 3) As Long
    Dim hResult         As Long
    
    If IID_IStream(0) = 0 Then
        IID_IStream(0) = &HC: IID_IStream(1) = &H0
        IID_IStream(2) = &HC0: IID_IStream(3) = &H46000000
    End If
    If Not pUnk Is Nothing Then
        hResult = DispCallByVtbl(pUnk, IDX_QueryInterface, VarPtr(IID_IStream(0)), VarPtr(AsIStream))
        If hResult < 0 Then
            Err.Raise hResult, "IUnknown.QueryInterface(IID_IStream)"
        End If
    End If
End Function

Private Function IStream_Read(pStm As IUnknown, baData() As Byte, Optional BytesRead As Long) As Long
    If Not pStm Is Nothing And UBound(baData) >= 0 Then
        IStream_Read = DispCallByVtbl(pStm, 3, VarPtr(baData(0)), UBound(baData) + 1, VarPtr(BytesRead))
    End If
End Function

Private Function IStream_Write(pStm As IUnknown, baData() As Byte, Optional BytesWritten As Long, Optional ByVal Length As Long = -1) As Long
    If Not pStm Is Nothing And UBound(baData) >= 0 Then
        If Length < 0 Then
            Length = UBound(baData) + 1
        End If
        If Length > 0 Then
            IStream_Write = DispCallByVtbl(pStm, 4, VarPtr(baData(0)), Length, VarPtr(BytesWritten))
        End If
    End If
End Function

Private Function IStream_Seek(pStm As stdole.IUnknown, ByVal cMove As Currency, ByVal dwOrigin As Long, Optional NewPosition As Currency) As Long
    If Not pStm Is Nothing Then
        IStream_Seek = DispCallByVtbl(pStm, 5, cMove, dwOrigin, VarPtr(NewPosition))
    Else
        IStream_Seek = -1
    End If
End Function

Private Function IStream_GetSize(pStream As IUnknown) As Double
    Dim hResult         As Long
    Dim cPos            As Currency
    
    If Not pStream Is Nothing Then
        hResult = IStream_Seek(pStream, 0, STREAM_SEEK_END, cPos)
        If hResult < 0 Then
            Err.Raise hResult, "IStream_Seek(STREAM_SEEK_END)"
        End If
        hResult = IStream_Seek(pStream, 0, STREAM_SEEK_SET)
        If hResult < 0 Then
            Err.Raise hResult, "IStream_Seek(STREAM_SEEK_SET)"
        End If
    End If
    IStream_GetSize = CDbl(cPos) * 10000#
End Function

Private Function DispCallByVtbl(pUnk As IUnknown, ByVal lIndex As Long, ParamArray A() As Variant) As Variant
    Const CC_STDCALL    As Long = 4
    Dim lIdx            As Long
    Dim vParam()        As Variant
    Dim vType(0 To 63)  As Integer
    Dim vPtr(0 To 63)   As Long
    Dim hResult         As Long
    
    vParam = A
    For lIdx = 0 To UBound(vParam)
        vType(lIdx) = VarType(vParam(lIdx))
        vPtr(lIdx) = VarPtr(vParam(lIdx))
    Next
    hResult = DispCallFunc(ObjPtr(pUnk), lIndex * 4, CC_STDCALL, vbLong, lIdx, vType(0), vPtr(0), DispCallByVtbl)
    If hResult < 0 Then
        Err.Raise hResult, "DispCallFunc"
    End If
End Function

Private Function IsNT() As Boolean
    IsNT = (GetVersion() >= 0)
End Function

Private Sub pvBufferWriteArray(uOutput As UcsBuffer, baSrc() As Byte)
    Dim lSize       As Long
    
    With uOutput
        lSize = pvArraySize(baSrc)
        If lSize > 0 Then
            .Size = pvArrayWriteBlob(.Data, .Size, VarPtr(baSrc(0)), lSize)
        End If
    End With
End Sub

Private Property Get pvArraySize(baArray() As Byte) As Long
    Dim lPtr            As Long

    '--- peek long at ArrPtr(baArray)
    Call CopyMemory(lPtr, ByVal ArrPtr(baArray), 4)
    If lPtr <> 0 Then
        pvArraySize = UBound(baArray) + 1
    End If
End Property

Private Function pvArrayWriteBlob(baArray() As Byte, ByVal lPos As Long, ByVal lPtr As Long, ByVal lSize As Long) As Long
    Dim lBufPtr         As Long
    
    '--- peek long at ArrPtr(baArray)
    Call CopyMemory(lBufPtr, ByVal ArrPtr(baArray), 4)
    If lBufPtr = 0 Then
        ReDim baArray(0 To lPos + lSize - 1) As Byte
    ElseIf UBound(baArray) < lPos + lSize - 1 Then
        ReDim Preserve baArray(0 To lPos + lSize - 1) As Byte
    End If
    If lSize > 0 And lPtr <> 0 Then
        Debug.Assert IsBadReadPtr(lPtr, lSize) = 0
        Call CopyMemory(baArray(lPos), ByVal lPtr, lSize)
    End If
    pvArrayWriteBlob = lPos + lSize
End Function

'= shared ================================================================

#If Not ImplUseShared Then
Private Property Get TimerEx() As Double
    Dim cFreq           As Currency
    Dim cValue          As Currency
    
    Call QueryPerformanceFrequency(cFreq)
    Call QueryPerformanceCounter(cValue)
    TimerEx = cValue / cFreq
End Property

Private Function ToBase64Array(baData() As Byte) As String
    Static aEnc()       As Byte
    Dim lIdx            As Long
    Dim lLen            As Long
    Dim lTriplet        As Long
    Dim baOut()         As Byte
    Dim lOutIdx         As Long
    
    lLen = pvArraySize(baData)
    If lLen = 0 Then
        Exit Function
    End If
    If pvArraySize(aEnc) = 0 Then
        aEnc = StrConv("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/", vbFromUnicode)
    End If
    ReDim baOut(0 To ((lLen + 2) \ 3) * 4 - 1) As Byte
    For lIdx = 0 To lLen - 3 Step 3
        lTriplet = baData(lIdx) * &H10000 Or baData(lIdx + 1) * &H100& Or baData(lIdx + 2)
        baOut(lOutIdx + 0) = aEnc((lTriplet \ &H40000) And &H3F)
        baOut(lOutIdx + 1) = aEnc((lTriplet \ &H1000&) And &H3F)
        baOut(lOutIdx + 2) = aEnc((lTriplet \ &H40&) And &H3F)
        baOut(lOutIdx + 3) = aEnc(lTriplet And &H3F)
        lOutIdx = lOutIdx + 4
    Next
    Select Case lLen - lIdx
    Case 1
        lTriplet = baData(lIdx) * &H10000
        baOut(lOutIdx + 0) = aEnc((lTriplet \ &H40000) And &H3F)
        baOut(lOutIdx + 1) = aEnc((lTriplet \ &H1000&) And &H3F)
        baOut(lOutIdx + 2) = 61
        baOut(lOutIdx + 3) = 61
    Case 2
        lTriplet = baData(lIdx) * &H10000 Or baData(lIdx + 1) * &H100&
        baOut(lOutIdx + 0) = aEnc((lTriplet \ &H40000) And &H3F)
        baOut(lOutIdx + 1) = aEnc((lTriplet \ &H1000&) And &H3F)
        baOut(lOutIdx + 2) = aEnc((lTriplet \ &H40&) And &H3F)
        baOut(lOutIdx + 3) = 61
    End Select
    ToBase64Array = StrConv(baOut, vbUnicode)
End Function

'=========================================================================
' The Modern Subclassing Thunk (MST)
'=========================================================================

Private Function InitAddressOfMethod(pObj As Object, ByVal MethodParamCount As Long) As Object
    Dim STR_THUNK       As String: STR_THUNK = "6AAAAABag+oFV4v6ge9QEMEAgcekEcEAuP9EJAS5+QcAAPOri8LB4AgFuQAAAKuLwsHoGAUAjYEAq7gIAAArq7hEJASLq7hJCIsEq7iBi1Qkq4tEJAzB4AIFCIkCM6uLRCQMweASBcDCCACriTrHQgQBAAAAi0QkCIsAiUIIi0QkEIlCDIHqUBDBAIvCBTwRwQCri8IFUBHBAKuLwgVgEcEAq4vCBYQRwQCri8IFjBHBAKuLwgWUEcEAq4vCBZwRwQCri8IFpBHBALn5BwAAq4PABOL6i8dfgcJQEMEAi0wkEIkRK8LCEAAPHwCLVCQE/0IEi0QkDIkQM8DCDABmkItUJAT/QgSLQgTCBAAPHwCLVCQE/0oEi0IEg/gAfgPCBABZWotCDGgAgAAAagBSUf/gZpC4AUAAgMIIALgBQACAwhAAuAFAAIDCGAC4AUAAgMIkAA==" ' 25.3.2019 14:01:08
    Const THUNK_SIZE    As Long = 16728
    Dim hThunk          As Long
    Dim lSize           As Long
    
    hThunk = pvThunkAllocate(STR_THUNK, THUNK_SIZE)
    lSize = CallWindowProc(hThunk, ObjPtr(pObj), MethodParamCount, GetProcAddress(GetModuleHandle("kernel32"), "VirtualFree"), VarPtr(InitAddressOfMethod))
    Debug.Assert lSize = THUNK_SIZE
End Function

Private Function pvThunkAllocate(sText As String, Optional ByVal Size As Long) As Long
    Static Map(0 To &H3FF) As Long
    Dim baInput()       As Byte
    Dim lIdx            As Long
    Dim lChar           As Long
    Dim lPtr            As Long
    
    pvThunkAllocate = VirtualAlloc(0, IIf(Size > 0, Size, (Len(sText) \ 4) * 3), MEM_COMMIT, PAGE_EXECUTE_READWRITE)
    If pvThunkAllocate = 0 Then
        Exit Function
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
        lPtr = (lPtr Xor SIGN_BIT) + 3 Xor SIGN_BIT
    Next
End Function
#End If

'=========================================================================
' Socket events
'=========================================================================

Private Sub m_oSocket_OnResolve(IpAddress As String)
    If m_eState = ucsWaitResolve Then
        pvSetState ucsWaitConnect
    End If
End Sub

Private Sub m_oSocket_OnConnect()
    m_oSocket_OnSend
End Sub

Private Sub m_oSocket_OnSend()
    Const FUNC_NAME     As String = "m_oSocket_OnSend"
    
    On Error GoTo EH
    If m_eState = ucsWaitResolve Or m_eState = ucsWaitConnect Then
        If Not pvSendHeaders(m_uRequest) Then
            GoTo QH
        End If
    End If
    If m_eState = ucsWaitSendProxy Or m_eState = ucsWaitSendBody Then
        If Not pvSendBody(m_uRequest) Then
            GoTo QH
        End If
    End If
QH:
    Exit Sub
EH:
    pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, Err.Description
End Sub

Private Sub m_oSocket_OnReceive()
    Const FUNC_NAME     As String = "m_oSocket_OnReceive"
    Dim baData()        As Byte
    
    On Error GoTo EH
    If Not m_oSocket.ReceiveArray(baData) Then
        If m_uResponse.BytesProgress >= m_uResponse.ContentLength And m_uResponse.ContentLength >= 0 Then
            GoTo QH
        End If
        If m_oSocket.LastError <> 0 Then
            pvSetError m_oSocket.LastError, MODULE_NAME & "." & FUNC_NAME & vbCrLf & "m_oSocket.ReceiveArray"
        End If
        GoTo QH
    End If
    If UBound(baData) < 0 Then
        GoTo QH
    End If
    If m_eState = ucsWaitRecvProxy Or m_eState = ucsWaitRecvHeaders Then
        If Not pvRecvHeaders(baData, m_uResponse, m_uRequest) Then
            GoTo QH
        End If
    End If
    If m_eState = ucsWaitRecvBody Then
        If Not pvRecvBody(baData, m_uResponse) Then
            GoTo QH
        End If
    End If
QH:
    Exit Sub
EH:
    pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, Err.Description
End Sub

Private Sub m_oSocket_OnClose()
    Const FUNC_NAME     As String = "m_oSocket_OnClose"
    Dim baData()        As Byte
    Dim dblBytes        As Double
    Dim lPrevSize       As Long
    Dim ePrevState      As UcsStateEnum
    
    On Error GoTo EH
    Do While m_eState = ucsWaitRecvHeaders Or m_eState = ucsWaitRecvProxy
        lPrevSize = m_uResponse.RecvBuffer.Size
        ePrevState = m_eState
        m_oSocket_OnReceive
        If m_uResponse.RecvBuffer.Size <= lPrevSize And m_eState = ePrevState Then
            Exit Do
        End If
    Loop
    If m_eState = ucsWaitRecvBody Then
        Do
            dblBytes = m_uResponse.BytesProgress
            m_oSocket_OnReceive
            If m_eState <> ucsWaitRecvBody Then
                Exit Do
            End If
        Loop While m_uResponse.BytesProgress > dblBytes
        If m_eState = ucsWaitRecvBody Then
            If pvIsEqual(m_uResponse.TransferEncoding, "chunked") And Not m_uResponse.ChunkedDone Then
                pvSetError ERROR_WINHTTP_INVALID_SERVER_RESPONSE, MODULE_NAME & "." & FUNC_NAME, "Connection closed before final chunk"
                GoTo QH
            ElseIf m_uResponse.ContentLength >= 0 And m_uResponse.BytesProgress < m_uResponse.ContentLength Then
                pvSetError ERROR_WINHTTP_INVALID_SERVER_RESPONSE, MODULE_NAME & "." & FUNC_NAME, "Connection closed prematurely"
                GoTo QH
            Else
                baData = vbNullString
                pvSetState ucsIdle
                pvRecvBody baData, m_uResponse, Flush:=True
            End If
        End If
    ElseIf m_eState <> ucsIdle Then
        pvSetError ERROR_WINHTTP_INVALID_SERVER_RESPONSE, MODULE_NAME & "." & FUNC_NAME, "Connection closed unexpectedly"
        GoTo QH
    End If
    pvSetState ucsIdle
    m_oSocket.Close_
QH:
    Exit Sub
EH:
    pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, Err.Description
End Sub

Private Sub m_oSocket_OnError(ByVal ErrorCode As Long, ByVal EventMask As UcsAsyncSocketEventMaskEnum)
    Const FUNC_NAME     As String = "m_oSocket_OnError"
    Const WSAHOST_NOT_FOUND As Long = 11001
    
    On Error GoTo EH
    With m_oSocket.LastError
        Select Case .Number
        Case WSAHOST_NOT_FOUND
            pvSetError ERROR_WINHTTP_NAME_NOT_RESOLVED
        Case Is <> 0
            pvSetError .Number, .Source, .Description
        End Select
    End With
    Exit Sub
EH:
    pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, Err.Description
End Sub

#If ImplUseTls Then
Private Sub m_oSocket_OnCertificate(Issuers As Object, Confirmed As Boolean)
    Const FUNC_NAME     As String = "m_oSocket_OnCertificate"
    
    On Error GoTo EH
    '--- try to match a client certificate in CURRENT_USER\MY certificate store by Issuer's RDN
    If Issuers.Count > 0 Then
        If m_oSocket.ImportSystemStoreCertificates(Issuers) Then
            Confirmed = True
            GoTo QH
        End If
    End If
    If LenB(m_vOptions(WinHttpRequestOption_SelectCertificate)) <> 0 Then
        If m_oSocket.ImportSystemStoreCertificates(m_vOptions(WinHttpRequestOption_SelectCertificate)) Then
            Confirmed = True
            GoTo QH
        End If
    End If
QH:
    Exit Sub
EH:
    pvSetError vbObjectError, MODULE_NAME & "." & FUNC_NAME, Err.Description
End Sub
#End If

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Set m_oSocket = pvCreateNewSocket
    m_vOptions(WinHttpRequestOption_UserAgentString) = DEF_USER_AGENT
    m_vOptions(WinHttpRequestOption_URLCodePage) = CLng(65001)
    m_vOptions(WinHttpRequestOption_EscapePercentInURL) = False
    m_vOptions(WinHttpRequestOption_SslErrorIgnoreFlags) = 0
    m_vOptions(WinHttpRequestOption_SelectCertificate) = vbNullString
    m_vOptions(WinHttpRequestOption_EnableRedirects) = True
    m_vOptions(WinHttpRequestOption_UrlEscapeDisable) = False
    m_vOptions(WinHttpRequestOption_UrlEscapeDisableQuery) = True
    m_vOptions(WinHttpRequestOption_SecureProtocols) = SecureProtocol_ALL
    m_vOptions(WinHttpRequestOption_EnableTracing) = False                     '--- ignored
    m_vOptions(WinHttpRequestOption_RevertImpersonationOverSsl) = True         '--- ignored
    m_vOptions(WinHttpRequestOption_EnableHttpsToHttpRedirects) = False
    m_vOptions(WinHttpRequestOption_EnablePassportAuthentication) = False      '--- ignored
    m_vOptions(WinHttpRequestOption_MaxAutomaticRedirects) = CLng(10)
    m_vOptions(WinHttpRequestOption_MaxResponseHeaderSize) = CLng(65536)
    m_vOptions(WinHttpRequestOption_MaxResponseDrainSize) = CLng(1024000)
    m_vOptions(WinHttpRequestOption_EnableHttp1_1) = True
    m_vOptions(WinHttpRequestOption_EnableCertificateRevocationCheck) = False
    m_vOptions(WinHttpRequestOption_RejectUserpwd) = False
    Set m_vOptions(WinHttpRequestOption_RootCA) = Nothing
    SetTimeouts 5000, 5000, 30000, 30000
    Set m_uRequest.Headers = CreateObject("Scripting.Dictionary")
    m_uRequest.Headers.CompareMode = vbTextCompare
    Set m_uResponse.Headers = CreateObject("Scripting.Dictionary")
    m_uResponse.Headers.CompareMode = vbTextCompare
    Set m_oCookies = CreateObject("Scripting.Dictionary")
    m_oCookies.CompareMode = vbTextCompare
    ReDim m_uRequest.ProxyList(-1 To -1) As UcsParsedUrl
End Sub

Private Sub Class_Terminate()
    Set m_oSocket = Nothing
End Sub
