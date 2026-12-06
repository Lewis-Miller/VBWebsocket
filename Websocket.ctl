VERSION 5.00
Begin VB.UserControl Websocket 
   CanGetFocus     =   0   'False
   ClientHeight    =   1965
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2805
   HasDC           =   0   'False
   ScaleHeight     =   1965
   ScaleWidth      =   2805
   ToolboxBitmap   =   "Websocket.ctx":0000
   Windowless      =   -1  'True
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Closed"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   465
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   1590
   End
End
Attribute VB_Name = "Websocket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=============================================================================

'VB6 Client Websocket UserControl
'Date created: July 25, 2021
'Author: Lewis Miller (aka vbLewis) dethbomb@hotmail.com
'License: portions of this source code fall under MIT license (see project directory)
'         everything else is submitted to public domain
'
'Special Thanks to:
'Vladimir Vissoultchev (wqweto@gmail.com) for VbAsyncSocket and zZipArchive Project
'Youran (chinese source) For source code and inspiration
'Matooh for creating the first vb6 secure websocket example
'=============================================================================

'VBWebsocket 1.14 - BETA
'release date: 12/03/2026

'please note that error handling is minimal to allow for finding errors and bugs more easily.
'after the code has been more thoroughly tested and matured, the BETA status will be removed and
'more aggressive error handling will be added.

'Alot of times i will code a procedure with single letter variables to save typing and then
'use the replace dialog to give the variable names better meaning. My apologies if i forgot
'to do so on some functions.

'NOTES
'the Websocket Usercontrol, mWebsocket module, and Project1 example are my primary
'contributions. The mWebsocket module is a heavily modified version of Youran's online
'source code found at https://www.cnblogs.com/xiii/p/7135233.html

'cAsyncSocket.cls,cTlsSocket.cls, cZipArchive, and mTlsThunks.bas are all
'related to wqweto's VBAsyncSocket and ZipArchive projects and remain largely unchanged. Please direct
'any questions related to those modules to him. (because I'm dumb and dont know anything about SSL/TLS)
'Please note his license in the source code and give proper credit.

'If you use this websocket in an application, credit would be appreciated but not needed.
'please report any bugs or feedback to the related post on the vbForums at
'https://www.vbforums.com/showthread.php?892835-VB6-Visual-Basic-6-Client-Websocket-Control
'==============================================================================

'see the IANA websocket registry for a list of protocols and extensions
'https://www.iana.org/assignments/websocket/websocket.xml

'see the rfc for the websocket protocol
'https://www.rfc-editor.org/rfc/rfc6455.txt


'the version of the protocol this websocket supports
Private Const PROTOCOL_VERSION As String = "13"



'===================================
'USERCONTROL EVENTS
'===================================

'events from the server
Event OnMessage(ByVal Msg As Variant, ByVal OpCode As WebsocketOpCode)
Event OnConnect(ByVal RemoteHost As String, ByVal RemoteIP As String, ByVal RemotePort As String)
Event OnReConnect(ByVal newURI As String)
Event OnClose(ByVal eCode As WebsocketStatus, ByVal Reason As String)
Event OnError(ByVal eCode As WebsocketStatus, ByVal Reason As String)
Event OnPong(ByVal IncludedMsg As String)

'this event happens on large sends greater than the ChunkSize property, could be used to implement a status or progress bar
Event onProgress(ByVal bytesSent As Long, ByVal bytesMax As Long, Cancel As Boolean)


'=============================
'OBJECT VARIABLES
'=============================

'underlying TLS socket object
Private WithEvents TlsSock As cTlsSocket
Attribute TlsSock.VB_VarHelpID = -1

'deflate/inflate handler
Private Compressor As cZipArchive

'tracks whether the server reset its LZ77 dictionary per message (RFC 7692)
Private m_ServerNoContextTakeover As Boolean

'=====================================
'SERVER VARIABLES
'=====================================

'websocket server information
Private ServerScheme As ProtocolScheme    'aka ws:// or wss://
Private ServerAddress As String
Private ServerPort As Long
Private ServerPath As String    'everything after the slash / and before the question mark ?
Private ServerUrl As String  'complete passed in uri
Private ServerVersion As String
Private ServerProtocols As String    'the desired protocols wanted by the client
Private ServerExtensions As String
Private ServerIP As String

'holds extra user supplied header lines
Private ServerHeaders As String

'if port is included in uri this holds that value
Private ServerPortParsed As String

'uri query paramters, raw and encoded in url encoding
Private ServerParams_Raw As String
Private ServerParams_Enc As String

'client secret key, raw and encoded in base64
Private ClientSecret_Raw As String
Private ClientSecret_Enc As String

'connection state of the websocket
Private ConnectionState As WebSocketState



'======================================
'BUFFER HANDLING
'======================================
'Two kinds of fragmenting can occur, websocket frames and winsock data
'1) winsock returns 16kb at most per data event, so a wait buffer has to
'   implemented for winsock if the data expected in a message exceeds that amount.
'2) totally seperate from the winsock buffer fragmenting is websocket frame fragmenting which
'   is outlined in the spec rfc6455. Both issues are handled by this control.

'congestion
'3) Another issue is multiple frames or messages can be contained in 1 winsock buffer (congested buffer)
'   this is also handled transparently to the user.

'buffer handling has been greatly simplified and changed.
'All incoming data is put onto the end of one continuous FIFO buffer, and frames
'are removed from the beginning of the buffer as they are completed.


'first in, first out
Private Type FIFOBuffer
    ReadOffset As Long
    WriteOffset As Long
    B() As Byte
End Type

'queued interleaved control frame for CollapseFramesEx
Private Type QueuedCtrlFrame
    DF As DataFrame
    Payload() As Byte
End Type


Private IncomingData As FIFOBuffer


'==============================
'PROPERTIES
'===============================
'true if the socket is in the process of sending/recieving data
Private m_IsReceiving As Boolean
Private m_IsSending As Boolean

'holds the value for usecompression property
Private Use_Compression As Boolean

'holds the value for chunksize property
Private mvarChunkSize As Double


'internal use flags
Private DisconnectAttempts As Long
Private m_RedirectCount As Long
Private TrimmingData As Boolean




Private Sub UserControl_Initialize()
    'size the control
    UserControl.Width = Label1.Width
    UserControl.Height = Label1.Height

    'this is needed for random number generator
    Randomize Timer

    mvarChunkSize = DEFAULT_CHUNK_SIZE

    'this is needed to init the crypto subsystem for sha1 and sha256
    Set TlsSock = New cTlsSocket

    Set Compressor = New cZipArchive

End Sub

Private Sub UserControl_Terminate()
    ForceShutdown
    Set TlsSock = Nothing
    Set Compressor = Nothing
End Sub


Private Sub SetStatus(ByVal StatusText As String, ByVal vbCol As ColorConstants)
    Label1.Caption = StatusText
    Label1.ForeColor = vbCol
End Sub

Private Sub UserControl_Resize()
    UserControl.Width = Label1.Width
    UserControl.Height = Label1.Height
End Sub

'Connect()
'**********************************************************************************************************

'components surrounded by square brackets are optional, all shown are just examples an not actual values

'INPUT:  ws[s]://server.example.net[:80|443][/chat/path][?examplekey=YMTSSYASGTSRSEWSJKUASGS&notify_self=true]

'Uri - this should be at minimum the address of the server prefixed with "ws://" or "wss://", with an optional
'      port, path, and any query parameters


'[Port]- if not included in the uri, Port should be used as port 80 (non-secure) or 443 (secure) or a custom port.
'       any port found in the URI will override any passed in or default port. If no port is specified
'       a default port of 80 for "ws://" and 443 for "wss://" will be used.


'[SubProtocols] - Specify what protocols you wish to use (JSON, AMPQ, MSTT, STOMP, COAP etc) these are server specific.
'                 After the server handshake the 'Protocols' Property of the control will reflect
'                 what the server has accepted. Seperate multiple protocols with comma's like so: "chat, echo, json"

'[ProtocolExtensions] - specify what extensions you want to support, same format as subprotocols ex: "bbf-usp-protocol, permessage-deflate"
'                       Note: if you set useCompression to True before connecting the websocket will automatically handle the permessage-deflate
'                       header

'[Headers] - This is a collection of addition header lines to include in the initial GET header, see sample piesocket code for an example

'**********************************************************************************************************

'connect to a websocket server
Public Sub Connect(ByVal URI As String, Optional ByVal Port As String, Optional ByVal SubProtocols As String, Optional ByVal ProtocolExtensions As String, Optional Headers As Collection)

    Dim HeaderOpt As Variant

    On Error GoTo Error_Handle

    ClearLocalVariables

    If Not (Headers Is Nothing) Then
        If Headers.Count Then
            For Each HeaderOpt In Headers
                ServerHeaders = ServerHeaders & HeaderOpt & vbCrLf
            Next
        End If
    End If

    'sub-protocols
    If Len(SubProtocols) Then
        ServerProtocols = FormatProtocols(SubProtocols)    'make sure protocols are properly formatted
    End If

    'extensions use the same format as sub-protocols
    If Len(ProtocolExtensions) Then
        ServerExtensions = FormatProtocols(ProtocolExtensions)
    End If

    'check for port
    If Len(Port) Then
        Port = Trim$(Port)
        If IsNumeric(Port) Then
            ServerPort = CLng(Port)
        End If
    End If

    'parsing of URI has been separated to allow for multiuse
    If Not ParseServerUri(URI) Then
        GoTo Error_Handle
    End If

    ConnectionState = STATE_CLOSED

    'make sure socket is closed before entering STATE_CONNECTING
    If Not (TlsSock Is Nothing) Then
        If Not TlsSock.IsClosed Then
            TlsSock.Close_
        End If
        Set TlsSock = Nothing
    End If

    'we now have all the info needed to connect
    ConnectionState = STATE_CONNECTING
    SetStatus "Connecting...", vbYellow

    'create a new instance (cTlsSocket doesnt seem to support re-use (or maybe im just to low IQ to figure it out))
    Set TlsSock = New cTlsSocket

    If Not TlsSock.Connect(ServerAddress, ServerPort, ServerScheme, ucsTlsSupportAll) Then
        RaiseEvent OnError(InternalError, "Unable to connect.")
        GoTo Connect_Error
    End If

    Exit Sub

Error_Handle:
    RaiseEvent OnError(InternalError, "Invalid Connection Data or URL Parsing Error.")
Connect_Error:
    ForceShutdown
    SetStatus "Error", vbRed
    ClearLocalVariables

End Sub


'the intent of this method is to reconnect using the current state of the websocket
'without resetting everything. An optional new Uri can be passed in.
'this was created primarily for use by the location header redirect
Sub ReConnect(Optional ByVal newURI As String)

    On Error GoTo Error_Handle

    If Len(newURI) Then
        'Reset ServerPort so ParseServerUri uses the new URI's port (or defaults to 80/443)
        ServerPort = 0
        ServerPortParsed = ""
        If Not ParseServerUri(newURI) Then
            GoTo Error_Handle
        End If
    End If

    'we want to only clear the buffers, not server vars
    ClearBuffers
    DisconnectAttempts = 0
    ConnectionState = STATE_CLOSED

    'make sure socket is closed before entering STATE_CONNECTING
    If Not (TlsSock Is Nothing) Then
        If Not TlsSock.IsClosed Then
            TlsSock.Close_
        End If
        Set TlsSock = Nothing
    End If

    'we have all the info needed to connect
    ConnectionState = STATE_CONNECTING
    SetStatus "Connecting...", vbYellow

    Set TlsSock = New cTlsSocket

    If Not TlsSock.Connect(ServerAddress, ServerPort, ServerScheme, ucsTlsSupportAll) Then
        RaiseEvent OnError(InternalError, "Unable to connect.")
        GoTo Connect_Error
    End If

    Exit Sub

Error_Handle:
    RaiseEvent OnError(InternalError, "Invalid Connection Data or URL Parsing Error. (" & newURI & ")")
Connect_Error:
    ForceShutdown
    SetStatus "Error", vbRed
    ClearLocalVariables
End Sub

'reset everything to default
Private Sub ClearLocalVariables()

    ConnectionState = STATE_CLOSED

    ServerScheme = ProtocolSchemeWS   'aka 0
    ServerPort = 0

    ServerUrl = ""
    ServerPath = ""
    ServerAddress = ""
    ServerParams_Raw = ""
    ServerParams_Enc = ""
    ServerPortParsed = ""
    ServerExtensions = ""
    ServerProtocols = ""
    ServerVersion = ""
    ServerIP = ""
    ClientSecret_Raw = ""
    ClientSecret_Enc = ""

    ServerHeaders = ""

    DisconnectAttempts = 0
    m_RedirectCount = 0
    ClearBuffers
End Sub

Private Sub ClearBuffers()
    With IncomingData
        .ReadOffset = 0
        .WriteOffset = 0
        Erase .B
    End With
End Sub

Private Sub AdvanceBuffer(ByVal ByteCount As Long)
    With IncomingData
        .ReadOffset = .ReadOffset + ByteCount
        ' Reset pointers if buffer is completely drained
        If .ReadOffset >= .WriteOffset Then
            .ReadOffset = 0
            .WriteOffset = 0
            If ArrayCount(.B) > 65536 Then Erase .B
            ' Compact buffer only when dead space exceeds 64KB
        ElseIf .ReadOffset > 65536 Then
            Dim Remaining As Long
            Remaining = .WriteOffset - .ReadOffset
            CopyMemory .B(0), .B(.ReadOffset), Remaining
            .ReadOffset = 0
            .WriteOffset = Remaining
        End If
    End With
End Sub

'parsing of the connection URI is seperated to allow for use from different functions
' caller should call clearlocalvariables() if needed
Private Function ParseServerUri(ByVal URI As String) As Boolean

    Dim Pos As Long, sChar As String
    Dim Length As Long, sTemp As String

    URI = Trim$(URI)
    ServerUrl = URI
    Length = Len(URI)

    'parse the uri (aka websocket url)
    'ws[s]://address[:port][/path][?param=value]
    If Length > 7 Then
        'parse scheme
        Pos = InStr(URI, ":")
        If Pos = 0 Or Pos > 4 Then
            Exit Function
        End If
        sChar = Left$(URI, Pos - 1)
        If StrComp(sChar, "ws", vbTextCompare) = 0 Then
            ServerScheme = ProtocolSchemeWS
        Else
            If StrComp(sChar, "wss", vbTextCompare) = 0 Then
                ServerScheme = ProtocolSchemeWSS
            Else
                Exit Function
            End If
        End If

        'parse server address (supports domain names, IPv4, and bracketed IPv6 literals like [::1])
        Pos = InStr(URI, "//")
        If Pos = 0 Then
            Exit Function
        End If
        Pos = Pos + 2
        If Pos > Length Then Exit Function

        sChar = Mid$(URI, Pos, 1)
        ServerAddress = ""

        If sChar = "[" Then
            'IPv6 literal: extract address between [ and ]
            Dim EndBracket As Long
            EndBracket = InStr(Pos + 1, URI, "]")
            If EndBracket = 0 Then Exit Function    'malformed IPv6 URI (missing closing bracket)

            ServerAddress = Mid$(URI, Pos + 1, EndBracket - (Pos + 1))
            Pos = EndBracket + 1
            If Pos <= Length Then
                sChar = Mid$(URI, Pos, 1)
            Else
                sChar = ""
            End If
        Else
            'Domain name or IPv4 address: stop at ":", "/", or "?"
            Do While (sChar <> ":") And (sChar <> "/") And (sChar <> "?")
                ServerAddress = ServerAddress & sChar
                Pos = Pos + 1
                If Pos > Length Then
                    Exit Do
                End If
                sChar = Mid$(URI, Pos, 1)
            Loop
        End If

        If Len(ServerAddress) = 0 Then Exit Function

        'parse server port
        ServerPortParsed = ""
        If sChar <> ":" Then    'no port
            If ServerPort = 0 Then
                If ServerScheme = ProtocolSchemeWS Then
                    ServerPort = 80
                Else
                    ServerPort = 443
                End If
            End If
        Else
            'parse server port included in server uri
            Pos = Pos + 1
            If Pos > Length Then Exit Function
            sChar = Mid$(URI, Pos, 1)
            Do While (sChar <> "/") And (sChar <> "?")
                sTemp = sTemp & sChar
                Pos = Pos + 1
                If Pos > Length Then
                    Exit Do
                End If
                sChar = Mid$(URI, Pos, 1)
            Loop

            'if any port was included in the uri it will override any passed in or default port
            ServerPortParsed = sTemp

            If Len(sTemp) Then
                If IsNumeric(sTemp) Then
                    ServerPort = CLng(sTemp)
                Else    'malformed uri
                    Exit Function
                End If
            Else
                Exit Function
            End If
        End If

        'parse any server path
        ServerPath = ""
        If sChar = "/" Then    'path
            Do While (sChar <> "?")
                ServerPath = ServerPath & sChar
                Pos = Pos + 1
                If Pos > Length Then
                    Exit Do
                End If
                sChar = Mid$(URI, Pos, 1)
            Loop
        Else
            'default path
            ServerPath = "/"
        End If

        'parse query params
        ServerParams_Raw = ""
        ServerParams_Enc = ""
        If sChar = "?" Then
            Pos = Pos + 1
            ServerParams_Raw = Mid$(URI, Pos)
            'we have to pass a flag to not encode ("=" and "&") for some non-standard compatability.
            ServerParams_Enc = URLEncode_UTF8(ServerParams_Raw, True)
        End If

        ParseServerUri = True
    End If

End Function


'ping the server
Sub Ping(Optional ByVal ExtraMsg As String)

    Dim Bytes() As Byte
    Dim Length As Long

    If (TlsSock Is Nothing) Or (ConnectionState <> STATE_OPEN) Then Exit Sub
    If TlsSock.IsClosed Then Exit Sub

    If Len(ExtraMsg) Then
        Bytes = ByteUTF8(ExtraMsg)
        Length = ArrayCount(Bytes)
    End If

    TlsSock.SendArray PingFrame(Bytes, Length)
End Sub

'VB6 reserves the Close keyword so we use Disconnect
Public Sub Disconnect(Optional ByVal StatusCode As WebsocketStatus = NormalClosure, Optional ByVal Reason As String = "")

    Dim ClosePayload() As Byte
    Dim ReasonBytes() As Byte
    Dim ReasonLen As Long
    Dim IsSocketAlive As Boolean

    If ConnectionState = STATE_CLOSED Then
        Exit Sub
    End If

    If Not (TlsSock Is Nothing) Then
        'Check both cTlsSocket's TLS state AND the underlying Winsock handle:
        'cTlsSocket.IsClosed can report True after a TLS close_notify while the raw TCP socket is still open.
        If Not (TlsSock.IsClosed = True And TlsSock.Socket.SocketHandle = -1) Then
            IsSocketAlive = True
        End If
    End If

    If IsSocketAlive And ConnectionState = STATE_OPEN And DisconnectAttempts = 0 Then
        'RFC 6455 Section 5.5.1: Graceful close sends an opClose frame containing a
        '2 byte big endian unsigned status code (e.g. 1000 = NormalClosure) plus optional utf8 reason.
        ConnectionState = STATE_CLOSING
        DisconnectAttempts = 1

        If Len(Reason) > 0 Then
            ReasonBytes = ByteUTF8(Reason)
            ReasonLen = ArrayCount(ReasonBytes)
            'control frame payloads cannot exceed 125 bytes total (2 bytes status + max 123 bytes reason)
            If ReasonLen > 123 Then ReasonLen = 123
        End If

        ReDim ClosePayload(1 + ReasonLen) As Byte
        ClosePayload(0) = CByte((StatusCode \ 256) And &HFF&)
        ClosePayload(1) = CByte(StatusCode And &HFF&)
        If ReasonLen > 0 Then
            CopyMemory ClosePayload(2), ReasonBytes(0), ReasonLen
        End If

        TlsSock.SendArray CloseFrame(ClosePayload, 2 + ReasonLen)
        Exit Sub
    End If

    'second call to Disconnect() or both TLS + Winsock layers are already closed: force immediate teardown
    DisconnectAttempts = 0
    ConnectionState = STATE_CLOSED
    ForceShutdown
    RaiseEvent OnClose(StatusCode, IIf(Len(Reason) > 0, Reason, GetStatusCodeText(StatusCode)))

End Sub




'this forces an immediate shutdown
Public Sub ShutDown()
    ConnectionState = STATE_CLOSED
    ForceShutdown
    ClearLocalVariables
End Sub



'(read-only) reflects the current connection state of the websocket
Public Property Get readyState() As WebSocketState
    readyState = ConnectionState
End Property

'(read-only) returns the protocols that the websocket server accepted
Public Property Get Protocols() As String
    Protocols = ServerProtocols
End Property

'(read-only) true if the server is sending or recieveing data
Public Property Get isBusy() As Boolean
    isBusy = (m_IsSending Or m_IsReceiving)
End Property


'(read-write) set this to true if you want to use the 'permessage-deflate' compression extension
Public Property Let UseCompression(ByVal newValue As Boolean)

    If ConnectionState <> STATE_CLOSED Then
        RaiseEvent OnError(InternalError, "You must set the compression state before connecting!")
        Exit Property
    End If

    Use_Compression = newValue
    If newValue = True Then
        If Compressor Is Nothing Then
            Set Compressor = New cZipArchive
        End If
    Else
        If Not (Compressor Is Nothing) Then
            Set Compressor = Nothing
        End If
    End If

End Property

Public Property Get UseCompression() As Boolean
    UseCompression = Use_Compression
End Property

'read this property to determine if the server accepted your requested extension
'note that websocket handles compression extension internally through the UseCompression property
'     which should be set before connecting
Public Property Get Extensions() As String
    Extensions = ServerExtensions
End Property


'this property lets you set the maximum chunk size used to send data. 4kb is default, max 16kb recommended.
'If for some reason you need to send data in a packet larger than 64kb you will need to use this to
'up the chunk size (max &H7FFFFFFF)  to use the larger msg packet send feature, or else the websocket
'will send in chunks
Public Property Get ChunkSize() As Double
    ChunkSize = mvarChunkSize
End Property

'the reason we want to break up large sends into chunks is memory constraints... stuffing 16kb chunks into winsock
'is much faster then trying to stuff a large packet like 120 Mb's into winsock an letting the system try to handle our memory
'and winsocks memory buffer. not sending in chunks also creates 2 copies of our data which uses more memory.
Public Property Let ChunkSize(ByVal newValue As Double)

    If newValue > CDbl(&H7FFFFFFF) Then
        RaiseEvent OnError(InternalError, "Chunk size to large. Maximum supported chunk size is &H7FFFFFFF (2,147,483,647) bytes.")
        Exit Property
    End If

    mvarChunkSize = newValue
End Property






'Send()
'************************************************************************************************
'send data to the websocket server...
'data can be formatted in anyway that the server requires (plain text, JSON, XML etc).
' VB's unicode (normal string) is UTF16 and is converted to UTF8 encoding and sent as text.
' Byte Arrays are sent as Binary and unencoded.
'You can send a string as binary by setting NoUTF8Conversion to True, but the string must actually be binary not unicode
'you create a binary string by assigning a byte array directly to a string
'************************************************************************************************
Public Sub Send(ByVal Data As Variant, Optional ByVal NoUTF8Conversion As Boolean)

    Dim Compressed() As Byte    'compressed data
    Dim Encoded() As Byte       'encoded data
    Dim Chunk() As Byte
    Dim ChunkLength As Long     'max payload bytes per frame
    Dim BaseIdx As Long         'lower bound of Encoded()
    Dim SendOffset As Long      'current read cursor inside Encoded()
    Dim Remaining As Long       'bytes left to send
    Dim wOpCode As WebsocketOpCode

    Dim bSent As Boolean        'flag to indicate first chunk has been sent
    Dim bCompressed As Boolean  'flag to indicate that data is compressed

    'used for onProgress event
    Dim lTotal As Long
    Dim bCancel As Boolean

    On Error GoTo ErrorHandle

    If TlsSock Is Nothing Then
        RaiseEvent OnError(InternalError, "Cant send data. Websocket is not connected.")
        Exit Sub
    End If

    If m_IsSending Then
        RaiseEvent OnError(InternalError, "Send() cannot be called re-entrantly while a send is already in progress.")
        Exit Sub
    End If

    'ensure both TCP/TLS and the HTTP 101 WebSocket handshake are complete
    If (Not TlsSock.IsClosed) And (ConnectionState = STATE_OPEN) Then
        m_IsSending = True

        'send data in chunks if need be, minus 8-14 bytes for overhead
        If mvarChunkSize < 126# Or mvarChunkSize > 2147483647# Then
            mvarChunkSize = DEFAULT_CHUNK_SIZE
        End If

        'allow for protocol overhead
        If mvarChunkSize > 65535# Then
            ChunkLength = CLng(mvarChunkSize - 14#)
        Else
            ChunkLength = CLng(mvarChunkSize - 8#)
        End If

        'data integrity & encoding checks
        If (VarType(Data) = vbString) Then
            'Use LenB() instead of Len() so 1-byte binary strings (s = bByte(0)) are not treated as empty
            If LenB(Data) = 0 Then GoTo ExitProc

            If NoUTF8Conversion Then
                'True VB6 binary string (e.g. s = ByteArray() or ChrB$):
                'Direct assignment copies raw BSTR bytes without UTF-16/ANSI translation,
                'and sends as opBinary so the server does not reject non-UTF8 bytes.
                Encoded = Data
                wOpCode = opBinary
            Else
                'Standard VB6 Unicode string: encode to UTF-8 and send as an opText frame
                Encoded = ByteUTF8(Data)
                wOpCode = opText
            End If
            Data = vbNullString

        Else
            If Not IsArray(Data) Then
                RaiseEvent OnError(UnsupportedData, "Data in the Send() function contains an unsupported data type. Only Byte Arrays and Strings are supported.")
                GoTo ExitProc
            End If

            If VarType(Data) <> vbByte + vbArray Then
                'unsupported data type, you can of course write more code to handle other types such as long, currency, double etc
                RaiseEvent OnError(UnsupportedData, "Data in the Send() function contains an unsupported data type. Only Byte Arrays and Strings are supported.")
                GoTo ExitProc
            End If

            If NoUTF8Conversion = True Then
                RaiseEvent OnError(UnsupportedData, "You have specified the NoUTF8Conversion flag but data is not a String type.")
                GoTo ExitProc
            End If

            wOpCode = opBinary
            Encoded = Data
            Erase Data
        End If

        'compress data?
        If (Use_Compression = True And ServerSupportsCompression = True) Then
            If CompressData(Encoded, Compressed) Then
                bCompressed = True
                Encoded = Compressed
                Erase Compressed
            Else
                GoTo ExitProc
            End If
        End If

        'get length of data
        lTotal = ArrayCount(Encoded)
        If lTotal = 0 Then GoTo ExitProc

        BaseIdx = LBound(Encoded)
        SendOffset = BaseIdx
        Remaining = lTotal

        'send data in chunks using a read offset cursor (avoids buffer shifting)
        Do While (Remaining > ChunkLength)
            ReDim Chunk(ChunkLength - 1) As Byte
            CopyMemory Chunk(0), Encoded(SendOffset), ChunkLength

            If bSent Then
                If Not TlsSock.SendArray(CompileMessage(Chunk, ChunkLength, False, opContinue, False)) Then
                    RaiseEvent OnError(InternalError, "Failed to send WebSocket frame.")
                    GoTo ExitProc
                End If
            Else
                If Not TlsSock.SendArray(CompileMessage(Chunk, ChunkLength, bCompressed, wOpCode, False)) Then   'dont set FIN bit
                    RaiseEvent OnError(InternalError, "Failed to send WebSocket frame.")
                    GoTo ExitProc
                End If
            End If

            SendOffset = SendOffset + ChunkLength
            Remaining = Remaining - ChunkLength
            bSent = True

            'check connection state before raising progress or sending another chunk
            If ConnectionState <> STATE_OPEN Then
                RaiseEvent OnError(InternalError, "Data send aborted. Websocket is not connected.")
                GoTo ExitProc
            End If

            RaiseEvent onProgress(SendOffset - BaseIdx, lTotal, bCancel)
            If bCancel Then
                m_IsSending = False
                On Error GoTo 0
                Disconnect GoingAway, "Transfer cancelled."
                Exit Sub
            End If
            If ConnectionState <> STATE_OPEN Then GoTo ExitProc
        Loop

        'send final data with FIN bit set
        If Remaining > 0 Then
            If bSent Then
                ReDim Chunk(Remaining - 1) As Byte
                CopyMemory Chunk(0), Encoded(SendOffset), Remaining
                If Not TlsSock.SendArray(CompileMessage(Chunk, Remaining, False, opContinue, True)) Then
                    RaiseEvent OnError(InternalError, "Failed to send WebSocket frame.")
                    GoTo ExitProc
                End If
            Else
                If Not TlsSock.SendArray(CompileMessage(Encoded, Remaining, bCompressed, wOpCode, True)) Then
                    RaiseEvent OnError(InternalError, "Failed to send WebSocket frame.")
                    GoTo ExitProc
                End If
            End If
        End If

        If bSent Then
            RaiseEvent onProgress(lTotal, lTotal, bCancel)
        End If

    Else
        'socket closed
        RaiseEvent OnError(InternalError, "Cant send data. Websocket is not connected.")
    End If

    m_IsSending = False
    On Error GoTo 0
    Exit Sub

ErrorHandle:
    RaiseEvent OnError(InternalError, Err.Description)
ExitProc:
    m_IsSending = False
    On Error GoTo 0
End Sub




'SendAdvanced()
'************************************************************************************************
'Allows fine-grained control of the message construction, and sending extension data...
'for now we dont send in a loop or split into continue frames
'************************************************************************************************
Public Sub SendAdvanced(ByVal Data As Variant, ByVal OpCode As Long, Optional ByVal blnUTF8Encode As Boolean, Optional ByVal blnCompressData As Boolean, Optional ByVal blnSetFinBit As Boolean = True, Optional ByVal RSV1 As Boolean, Optional ByVal RSV2 As Boolean, Optional ByVal RSV3 As Boolean)

    Dim Bytes() As Byte     'temp data
    Dim Encoded() As Byte   'encoded data
    Dim bDidCompress As Boolean

    On Error GoTo ErrorHandle

    If OpCode < 0 Or OpCode > 15 Then
        RaiseEvent OnError(InvalidData, "Invalid opcode specified in the SendAdvanced() procedure!")
        Exit Sub
    End If

    If TlsSock Is Nothing Then
        RaiseEvent OnError(InternalError, "SendAdvanced(): Can't send data. Websocket is not connected.")
        Exit Sub
    End If

    If m_IsSending Then
        RaiseEvent OnError(InternalError, "SendAdvanced() cannot be called re-entrantly while a send is already in progress.")
        Exit Sub
    End If

    If (Not TlsSock.IsClosed) And (ConnectionState = STATE_OPEN) Then
        m_IsSending = True

        'data integrity checks
        If (VarType(Data) = vbString) Then
            If LenB(Data) > 0 Then
                If blnUTF8Encode Then
                    Encoded = ByteUTF8(Data)
                Else
                    'Direct BSTR byte assignment for true VB6 binary strings (s = ByteArray())
                    Encoded = Data
                End If
                Data = vbNullString
            End If
        Else
            If Not IsArray(Data) Then
                RaiseEvent OnError(UnsupportedData, "Data in the SendAdvanced() function contains an unsupported data type. Only Byte Arrays and Strings are supported.")
                GoTo ExitProc
            End If

            If VarType(Data) <> (vbByte + vbArray) Then
                RaiseEvent OnError(UnsupportedData, "Data in the SendAdvanced() function contains an unsupported data type. Only Byte Arrays and Strings are supported.")
                GoTo ExitProc
            End If

            If blnUTF8Encode = True Then
                RaiseEvent OnError(UnsupportedData, "You have specified the UTF8 Encode flag in the SendAdvanced() procedure, but data is not a String type.")
                GoTo ExitProc
            End If

            Encoded = Data
            Erase Data
        End If

        'compress data if requested and negotiated
        If blnCompressData = True And ArrayCount(Encoded) > 0 Then
            If ServerSupportsCompression = True Then
                If CompressData(Encoded, Bytes) Then
                    bDidCompress = True
                    Encoded = Bytes
                    Erase Bytes
                Else
                    RaiseEvent OnError(InternalError, "SendAdvanced(): Websocket was unable to compress data!")
                    GoTo ExitProc
                End If
            Else
                RaiseEvent OnError(InternalError, "Unable to compress data! You have specified the compression flag in SendAdvanced() but the compression option was not enabled by the server.")
                GoTo ExitProc
            End If
        End If

        'build final frame
        Bytes = CompileMessage(Encoded, ArrayCount(Encoded), bDidCompress, OpCode, blnSetFinBit)
        Erase Encoded

        If ArrayCount(Bytes) > 0 Then
            If RSV1 = True And bDidCompress = False Then
                Bytes(0) = CByte(Bytes(0) Or &H40&)
            End If
            If RSV2 Then
                Bytes(0) = CByte(Bytes(0) Or &H20&)
            End If
            If RSV3 Then
                Bytes(0) = CByte(Bytes(0) Or &H10&)
            End If

            TlsSock.SendArray Bytes
        End If
    Else
        RaiseEvent OnError(InternalError, "SendAdvanced(): Can't send data. Websocket is not connected.")
    End If

    m_IsSending = False
    Exit Sub

ErrorHandle:
    RaiseEvent OnError(InternalError, "SendAdvanced(): " & Err.Description)
ExitProc:
    m_IsSending = False
End Sub



'======================================================
'PRIVATE FUNCTIONS
'=====================================================



'process complete websocket messages. Payload() contains ONLY the extracted frame payload (no header).
Private Sub ProcessWebSocketMessage(Payload() As Byte, DF As DataFrame)
    Dim eCode As Long
    Dim eMsg As String
    Dim EmptyArr() As Byte
    Dim EchoLen As Long
    Dim WasOpen As Boolean

    If ConnectionState = STATE_CLOSING Or DF.OpCode = opClose Then
        'only process close frames if closing connection
        If DF.OpCode = opClose Then
            WasOpen = (ConnectionState = STATE_OPEN)

            If DF.PayloadLen = 1 Then
                eCode = ProtocolError
                eMsg = GetStatusCodeText(ProtocolError)
            ElseIf DF.PayloadLen >= 2 Then
                'contains a 2-byte big-endian unsigned status code
                eCode = (CLng(Payload(0)) * 256&) Or CLng(Payload(1))
                If DF.PayloadLen > 2 Then
                    Dim MsgBytes() As Byte
                    ReDim MsgBytes(DF.PayloadLen - 3) As Byte
                    CopyMemory MsgBytes(0), Payload(2), DF.PayloadLen - 2
                    eMsg = StringUTF8(MsgBytes)
                Else
                    eMsg = GetStatusCodeText(eCode)
                End If
            Else
                eCode = NoStatusReceived
                eMsg = GetStatusCodeText(NoStatusReceived)
            End If

            'RFC 6455 Section 5.5.1: Echo Close frame back when server initiated close
            If WasOpen Then
                If Not (TlsSock Is Nothing) Then
                    If Not TlsSock.IsClosed Then
                        EchoLen = IIf(DF.PayloadLen = 1, 0, DF.PayloadLen)
                        TlsSock.SendArray CloseFrame(Payload, EchoLen)
                    End If
                End If
            End If

            ConnectionState = STATE_CLOSED
            ForceShutdown
            RaiseEvent OnClose(eCode, eMsg)
        End If
        Exit Sub
    End If

    Select Case DF.OpCode
        Case OpPing
            'auto answer pings (control frames are never compressed)
            If DF.PayloadLen > 0 Then
                TlsSock.SendArray CompileMessage(Payload, DF.PayloadLen, False, opPong, True)
            Else
                TlsSock.SendArray PongFrame(EmptyArr, 0)
            End If

        Case opPong
            'the server has just answered our ping
            If DF.PayloadLen > 0 Then eMsg = StringUTF8(Payload)
            RaiseEvent OnPong(eMsg)

        Case opText, opBinary
            'RaiseData handles decompression (RFC 7692) and strict UTF-8 validation (RFC 6455 Section 8.1)
            If Not RaiseData(Payload, DF) Then
                Disconnect InvalidData, "Invalid UTF-8 or decompression failure."
                Exit Sub
            End If

        Case 3 To 7, 11 To 15    'extension opcodes
            RaiseEvent OnMessage(Payload, DF.OpCode)

        Case Else
            RaiseEvent OnError(ProtocolError, "Invalid opCode received. (" & DF.OpCode & ")")
            Disconnect ProtocolError, "Invalid opcode"
            Exit Sub
    End Select
End Sub


'force close the socket
Private Sub ForceShutdown()

    On Error Resume Next
    TlsSock.Close_
    TlsSock.ShutDown
    TlsSock.Socket.Close_
    SetStatus "Closed", vbWhite
    On Error GoTo 0
    ClearBuffers
    DisconnectAttempts = 0
    m_ServerNoContextTakeover = False
    If Use_Compression Then
        Set Compressor = New cZipArchive
    End If
    ConnectionState = STATE_CLOSED

End Sub


'generate the websocket handshake packet, the first thing that is sent
Private Function Handshake() As String

    Dim sPath As String
    Dim sAddr As String
    Dim sHttpOrigin As String
    Dim K() As Byte
    Dim SubProtoHeader As String
    Dim ExtensionHeader As String
    Dim ExtraHeaders As String

    'GET /chat HTTP/1.1
    'Host: server.example.com
    'Upgrade: WebSocket
    'Connection: Upgrade
    'Origin: http://example.com
    'Sec-WebSocket-Key: dGhlIHNhbXBsZSBub25jZQ==
    'Sec-WebSocket-protocol: chat , superchat
    'Sec-WebSocket-Version: 13

    sPath = ServerPath

    If Len(ServerParams_Enc) Then
        sPath = sPath & "?" & ServerParams_Enc
    End If

    'make a random 16 byte key for client secret
    K = GenerateSecretKey(16)

    'store raw key in a string
    ClientSecret_Raw = StrConv(K, vbUnicode)

    'encode key with base64
    ClientSecret_Enc = EncBase64(K)
    
    
    sAddr = ServerAddress

    'if ipv6 wrap back in brackets
    If InStr(sAddr, ":") Then
         sAddr = "[" & sAddr & "]"
    End If

    'if port is not default for the scheme, include it in Host and Origin
    If (ServerScheme = ProtocolSchemeWS And ServerPort <> 80) Or _
       (ServerScheme = ProtocolSchemeWSS And ServerPort <> 443) Then
        sAddr = sAddr & ":" & CStr(ServerPort)
    End If

    If ServerScheme = ProtocolSchemeWS Then
        sHttpOrigin = "http://" & sAddr
    Else
        sHttpOrigin = "https://" & sAddr
    End If

    If Len(ServerProtocols) Then
        SubProtoHeader = "Sec-WebSocket-Protocol: " & ServerProtocols & vbCrLf
    End If

    'specify compression extension, if needed...
    If Use_Compression Then
        If Len(ServerExtensions) Then
            If InStr(1, ServerExtensions, "permessage-deflate", vbTextCompare) = 0 Then
                ServerExtensions = ServerExtensions & ", permessage-deflate; server_no_context_takeover"
            End If
        Else
            ServerExtensions = "permessage-deflate; server_no_context_takeover"
        End If
    End If

    If Len(ServerExtensions) Then
        ExtensionHeader = "Sec-Websocket-Extensions: " & ServerExtensions & vbCrLf
    End If

    ExtraHeaders = ServerHeaders

    'include an Origin header if the user did not supply one in the Headers collection
    If InStr(1, ExtraHeaders, "origin:", vbTextCompare) = 0 Then
        ExtraHeaders = ExtraHeaders & "Origin: " & sHttpOrigin & vbCrLf
    End If

    Handshake = "GET " & sPath & " HTTP/1.1" & vbCrLf & _
                "Host: " & sAddr & vbCrLf & _
                "Upgrade: websocket" & vbCrLf & _
                "Connection: Upgrade" & vbCrLf & _
                ExtraHeaders & _
                "Sec-WebSocket-Key: " & ClientSecret_Enc & vbCrLf & _
                "Sec-WebSocket-Version: " & PROTOCOL_VERSION & vbCrLf & _
                SubProtoHeader & _
                ExtensionHeader & _
                vbCrLf

End Function

'the winsock socket connection has closed
Private Sub TlsSock_OnClose()
    Dim CloseCode As WebsocketStatus

    On Error Resume Next
    If ConnectionState = STATE_CLOSED Then Exit Sub

    If ConnectionState = STATE_CLOSING Then
        CloseCode = NormalClosure
    Else
        CloseCode = AbNormalClosure
    End If

    ConnectionState = STATE_CLOSED
    ForceShutdown
    RaiseEvent OnClose(CloseCode, GetStatusCodeText(CloseCode))
    On Error GoTo 0
End Sub

Private Sub TlsSock_OnConnect()

    'send the handshake packet
    If Not TlsSock.SendText(Handshake) Then
        'error
        ForceShutdown
        RaiseEvent OnError(InternalError, "Couldnt send handshake to server.")
    End If

    'we dont raise onConnect event till we recieve the "101 Switching Protocols" header from the server

End Sub


' socket error
Private Sub TlsSock_OnError(ByVal ErrorCode As Long, ByVal EventMask As UcsAsyncSocketEventMaskEnum)

    Dim S As String, E As String

    If EventMask = ucsSfdAccept Then
        S = "Event Type: Accept"
    ElseIf EventMask = ucsSfdAll Then
        S = "Event Type: Unknown/All"
    ElseIf EventMask = ucsSfdClose Then
        S = "Event Type: Close"
    ElseIf EventMask = ucsSfdConnect Then
        S = "Event Type: Connect"
    ElseIf EventMask = ucsSfdOob Then
        S = "Event Type: OOB Out-Of-Band"
    ElseIf EventMask = ucsSfdRead Then
        S = "Event Type: Recieve/Read"
    ElseIf EventMask = ucsSfdWrite Then
        S = "Event Type: Send/Write"
    Else
        S = "Event Type: Unknown (" & CStr(EventMask) & ")"
    End If

    E = TlsSock.GetErrorDescription(ErrorCode)
    S = S & " " & CStr(ErrorCode) & ":  Description: " & E

    ConnectionState = STATE_CLOSED
    ForceShutdown
    RaiseEvent OnError(WinSockError, S)


End Sub

'raw incoming data starts here, all available winsock data is put into a FIFO buffer
'then processed by the InspectBuffer() function.
Private Sub TlsSock_OnReceive()
    Dim Buff() As Byte
    Dim BuffLen As Long
    Dim Needed As Long
    Dim CurCap As Long
    Dim NewCap As Long

    m_IsReceiving = True

    Do While (TlsSock.AvailableBytes > 0)
        If TlsSock.ReceiveArray(Buff) Then
            BuffLen = ArrayCount(Buff)
            If BuffLen > 0 Then
                With IncomingData
                    Needed = .WriteOffset + BuffLen
                    CurCap = ArrayCount(.B)
                    'Allocate initial buffer before using ReDim Preserve to avoid Error 9 on erased arrays
                    If CurCap = 0 Then
                        ReDim .B(Needed + 16384) As Byte
                    ElseIf CurCap < Needed Then
                        If CurCap <= 1073741823 Then
                            NewCap = CurCap * 2
                        Else
                            NewCap = MAX_LONG - 1
                        End If
                        If NewCap < Needed + 16384 Then NewCap = Needed + 16384
                        ReDim Preserve .B(NewCap) As Byte
                    End If
                    CopyMemory .B(.WriteOffset), Buff(0), BuffLen
                    .WriteOffset = .WriteOffset + BuffLen
                End With
            End If
        Else
            Exit Do
        End If

        'we approach maximum density (added loop safety) (MAX_LONG - 16kb)
        If IncomingData.WriteOffset > 2147467263 Then Exit Do
    Loop

    InspectBuffer
    m_IsReceiving = False
End Sub

'store server ip address
Private Sub TlsSock_OnResolve(IpAddress As String)
    ServerIP = IpAddress
End Sub


'the goal of this proc is to parse complete webwocket Messages from the
'incoming websocket Frames in the FIFO buffer before they are processed.
'It seperates the HTTP headers from the websocket frames. Complete messages are
'sent to ProcessWebsocketMessages() and continued (fragmented) frames are handled by CollapseFramesEx()
Private Sub InspectBuffer()
    Dim Avail As Long
    Dim HeaderEnd As Long
    Dim HttpBytes() As Byte
    Dim HttpBuff As String
    Dim DF As DataFrame
    Dim TotalFrameLen As Long
    Dim MsgPayload() As Byte

    With IncomingData
        Do While (.WriteOffset - .ReadOffset) > 0
            Avail = .WriteOffset - .ReadOffset

            If ConnectionState = STATE_CONNECTING Then
                ' Look for \r\n\r\n directly in raw bytes to avoid UTF-8/ANSI corruption
                HeaderEnd = FindCRLFCRLF(.B, .ReadOffset, .WriteOffset - 1)
                If HeaderEnd = -1 Then
                    ' Header is incomplete; wait for next TCP packet
                    Exit Sub
                End If

                ' Extract just the HTTP header bytes
                ReDim HttpBytes(HeaderEnd - .ReadOffset) As Byte
                CopyMemory HttpBytes(0), .B(.ReadOffset), UBound(HttpBytes) + 1
                AdvanceBuffer UBound(HttpBytes) + 1

                HttpBuff = StrConv(HttpBytes, vbUnicode)
                ProcessHTTPData HttpBuff

            ElseIf (ConnectionState = STATE_OPEN) Or (ConnectionState = STATE_CLOSING) Then
                If Not IsHeaderComplete(.B, .ReadOffset, .WriteOffset) Then Exit Sub

                DF = AnalyzeData(.B, .ReadOffset)

                ' RFC 6455 Protocol Validation
                If Not ValidateFrameHeader(DF) Then
                    ClearBuffers
                    RaiseEvent OnError(ProtocolError, "Invalid WebSocket frame header received.")
                    Disconnect ProtocolError, "Invalid WebSocket frame header received."
                    Exit Sub
                End If

                ' Case 1: Unfragmented frame (Control frames or single-frame messages)
                If DF.FIN And DF.OpCode <> opContinue Then
                    TotalFrameLen = DF.DataOffset + DF.PayloadLen
                    If TotalFrameLen > Avail Then Exit Sub    ' Wait for full payload

                    MsgPayload = ExtractPayload(.B, DF, .ReadOffset)
                    AdvanceBuffer TotalFrameLen

                    ProcessWebSocketMessage MsgPayload, DF

                    ' Case 2: Fragmented message starting with FIN = False
                Else
                    If CollapseFramesEx(MsgPayload, DF) Then
                        ProcessWebSocketMessage MsgPayload, DF
                    Else
                        ' Incomplete fragment sequence; wait for more data
                        Exit Sub
                    End If
                End If

            Else
                RaiseEvent OnError(InvalidData, "Data received in invalid connection state.")
                ClearBuffers
                Exit Sub
            End If
        Loop
    End With
End Sub

Private Function FindCRLFCRLF(B() As Byte, ByVal StartIdx As Long, ByVal EndIdx As Long) As Long
    Dim i As Long
    For i = StartIdx To EndIdx - 3
        If B(i) = 13 And B(i + 1) = 10 And B(i + 2) = 13 And B(i + 3) = 10 Then
            FindCRLFCRLF = i + 3
            Exit Function
        End If
    Next i
    FindCRLFCRLF = -1
End Function

Private Function ValidateFrameHeader(DF As DataFrame) As Boolean
    Dim HasCustomExtension As Boolean
    Dim ExtParts() As String
    Dim ExtName As String
    Dim SemiPos As Long
    Dim i As Long

    ' Reject negative/overflowed payload lengths
    If DF.PayloadLen < 0 Then Exit Function

    ' Servers MUST NOT mask frames sent to clients (RFC 6455 Section 5.1)
    If DF.hasMASK Then Exit Function

    ' Check if any extension other than permessage-deflate was negotiated
    If Len(ServerExtensions) > 0 Then
        ExtParts = Split(ServerExtensions, ",")
        For i = 0 To UBound(ExtParts)
            ExtName = ExtParts(i)
            SemiPos = InStr(ExtName, ";")
            If SemiPos > 0 Then
                ExtName = Left$(ExtName, SemiPos - 1)
            End If
            ExtName = Trim$(ExtName)
            If Len(ExtName) > 0 Then
                If StrComp(ExtName, "permessage-deflate", vbTextCompare) <> 0 Then
                    HasCustomExtension = True
                    Exit For
                End If
            End If
        Next i
    End If

    ' RFC 6455 Section 5.2 & RFC 7692 Section 6: Validate RSV1/RSV2/RSV3 bits
    If (DF.RSV2 Or DF.RSV3) And (Not HasCustomExtension) Then Exit Function
    If DF.RSV1 Then
        If (DF.OpCode >= 8) Or (DF.OpCode = opContinue) Then Exit Function
        If (Not ServerSupportsCompression) And (Not HasCustomExtension) Then Exit Function
    End If

    ' RFC 6455 Section 5.2: Opcodes 3-7 (non-control) and 11-15 (control) are reserved
    ' unless a negotiated extension defines them.
    If (DF.OpCode >= 3 And DF.OpCode <= 7) Or (DF.OpCode >= 11) Then
        If Not HasCustomExtension Then Exit Function
    End If

    ' Control frames (Close=8, Ping=9, Pong=10, and reserved control 11-15)
    ' MUST NOT be fragmented and MUST be <= 125 bytes
    If DF.OpCode >= 8 Then
        If (Not DF.FIN) Or (DF.PayloadLen > 125) Then Exit Function
    End If

    ValidateFrameHeader = True
End Function


'fragmented frames (from rfc 6455)
'---------------------------------
'      A fragmented message consists of a single frame with the FIN bit
'      clear and an opcode other than 0, followed by zero or more frames
'      with the FIN bit clear and the opcode set to 0, and terminated by
'      a single frame with the FIN bit set and an opcode of 0.  A
'      fragmented message is conceptually equivalent to a single larger
'      message whose payload is equal to the concatenation of the
'      payloads of the fragments in order; however, in the presence of
'      extensions, this may not hold true as the extension defines the
'      interpretation of the "Extension data" present.  For instance,
'      "Extension data" may only be present at the beginning of the first
'      fragment and apply to subsequent fragments, or there may be
'      "Extension data" present in each of the fragments that applies
'      only to that particular fragment.  In the absence of "Extension
'      Data ", the following example demonstrates how fragmentation works."
'
'      EXAMPLE: For a text message sent as three fragments, the first
'      fragment would have an opcode of 0x1 and a FIN bit clear, the
'      second fragment would have an opcode of 0x0 and a FIN bit clear,
'      and the third fragment would have an opcode of 0x0 and a FIN bit
'      that is set.
'
'      Control frames (see Section 5.5) MAY be injected in the middle of
'      a fragmented message.  Control frames themselves MUST NOT be
'      fragmented.

'version 2.0
'byref args: Data() is the return buffer with all the data, Length is the length of that buffer, FirstFrame is data frame of that buffer.
' seems to work... not gonna lie, this code was a headache to get right
Private Function CollapseFramesEx(OutPayload() As Byte, FirstFrame As DataFrame) As Boolean
    Dim Cursor As Long
    Dim NextFrame As DataFrame
    Dim FrameTotalLen As Long
    Dim TotalPayloadLen As Long
    Dim MsgComplete As Boolean
    Dim CtrlQueue() As QueuedCtrlFrame
    Dim CtrlCount As Long
    Dim i As Long

    With IncomingData
        Cursor = .ReadOffset

        ' First frame must not be opContinue
        If FirstFrame.OpCode = opContinue Then
            ClearBuffers
            RaiseEvent OnError(ProtocolError, "Unexpected continuation frame.")
            Disconnect ProtocolError, "Unexpected continuation frame."
            Exit Function
        End If

        FrameTotalLen = FirstFrame.DataOffset + FirstFrame.PayloadLen
        If (Cursor + FrameTotalLen) > .WriteOffset Then Exit Function

        TotalPayloadLen = FirstFrame.PayloadLen
        Cursor = Cursor + FrameTotalLen

        ' Scan ahead to verify ALL fragments have arrived before mutating the buffer
        Do Until MsgComplete
            If Not IsHeaderComplete(.B, Cursor, .WriteOffset) Then Exit Function
            NextFrame = AnalyzeData(.B, Cursor)

            If Not ValidateFrameHeader(NextFrame) Then
                ClearBuffers
                RaiseEvent OnError(ProtocolError, "Invalid frame inside fragmented sequence.")
                Disconnect ProtocolError, "Invalid frame inside fragmented sequence."
                Exit Function
            End If

            FrameTotalLen = NextFrame.DataOffset + NextFrame.PayloadLen
            If (Cursor + FrameTotalLen) > .WriteOffset Then Exit Function

            If NextFrame.OpCode >= 8 Then
                ' Control frame injected mid-stream (allowed by RFC 6455)
                ' Will be collected during the assembly pass and dispatched after AdvanceBuffer
            ElseIf NextFrame.OpCode = opContinue Then
                TotalPayloadLen = TotalPayloadLen + NextFrame.PayloadLen
                If NextFrame.FIN Then MsgComplete = True
            Else
                ' A new data opcode arrived before the previous message finished
                ClearBuffers
                RaiseEvent OnError(ProtocolError, "Data frame interleaved before FIN bit set.")
                Disconnect ProtocolError, "Data frame interleaved before FIN bit set."
                Exit Function
            End If

            Cursor = Cursor + FrameTotalLen
        Loop

        ' All fragments are present! Assemble payload in a single allocation
        If TotalPayloadLen > 0 Then
            ReDim OutPayload(TotalPayloadLen - 1) As Byte
        Else
            Erase OutPayload
        End If

        Dim WritePos As Long
        Dim ScanPos As Long

        ScanPos = .ReadOffset
        ' Copy first fragment payload
        If FirstFrame.PayloadLen > 0 Then
            CopyMemory OutPayload(0), .B(ScanPos + FirstFrame.DataOffset), FirstFrame.PayloadLen
            WritePos = FirstFrame.PayloadLen
        End If
        ScanPos = ScanPos + FirstFrame.DataOffset + FirstFrame.PayloadLen

        ' Copy continuation fragments and collect any interleaved control frames
        Do While ScanPos < Cursor
            NextFrame = AnalyzeData(.B, ScanPos)
            If NextFrame.OpCode >= 8 Then
                ReDim Preserve CtrlQueue(CtrlCount) As QueuedCtrlFrame
                CtrlQueue(CtrlCount).DF = NextFrame
                CtrlQueue(CtrlCount).Payload = ExtractPayload(.B, NextFrame, ScanPos)
                CtrlCount = CtrlCount + 1
            Else
                If NextFrame.PayloadLen > 0 Then
                    CopyMemory OutPayload(WritePos), .B(ScanPos + NextFrame.DataOffset), NextFrame.PayloadLen
                    WritePos = WritePos + NextFrame.PayloadLen
                End If
            End If
            ScanPos = ScanPos + NextFrame.DataOffset + NextFrame.PayloadLen
        Loop

        ' Advance buffer past the entire reassembled sequence before dispatching control frames
        AdvanceBuffer (Cursor - .ReadOffset)
    End With

    ' Dispatch collected interleaved control frames safely after buffer consumption
    For i = 0 To CtrlCount - 1
        ProcessWebSocketMessage CtrlQueue(i).Payload, CtrlQueue(i).DF
        If ConnectionState = STATE_CLOSED Then Exit Function
    Next i

    FirstFrame.FIN = True
    FirstFrame.PayloadLen = TotalPayloadLen
    CollapseFramesEx = True
End Function



'===============================================================
'HELPER FUNCTIONS
'===============================================================


'determine of the server supports compression,
Private Function ServerSupportsCompression() As Boolean
    If Len(ServerExtensions) Then
        ServerSupportsCompression = (InStr(1, ServerExtensions, "permessage-deflate", vbTextCompare) <> 0)
    End If
End Function


'get a text representation of a websocket status code
'this function is accessible from the usercontrol
Public Function GetStatusCodeText(ByVal statcode As WebsocketStatus) As String
    Dim S As String

    If statcode = AbNormalClosure Then
        GetStatusCodeText = "Abnormal Closure or connection closed unexpectedly."
    ElseIf statcode = GoingAway Then
        GetStatusCodeText = "Server is Going Away."
    ElseIf statcode = InternalError Then
        GetStatusCodeText = "An Internal Error has Occurred."
    ElseIf statcode = InvalidData Then
        GetStatusCodeText = "Invalid Data was Received."
    ElseIf statcode = MandatoryExtension Then
        GetStatusCodeText = "The server has required a Mandatory Extension."
    ElseIf statcode = MessageToLarge Then
        GetStatusCodeText = "A Message was To Large or Corrupted."
    ElseIf statcode = NormalClosure Then
        GetStatusCodeText = "Normal Closure."
    ElseIf statcode = NoStatusReceived Then
        GetStatusCodeText = "No Status Received."
    ElseIf statcode = PolicyViolation Then
        GetStatusCodeText = "A Policy Violation has Occurred."
    ElseIf statcode = ProtocolError Then
        GetStatusCodeText = "There was a Protocol Error."
    ElseIf statcode = SslTlsHandshake Then
        GetStatusCodeText = "TLS Handshake Error."
    ElseIf statcode = StatusReserved Then
        GetStatusCodeText = "Reserved Error Code (should not be Used)"
    ElseIf statcode = UnsupportedData Then
        GetStatusCodeText = "Unsupported data format or encoding."
    ElseIf statcode = BadGateWay Then
        GetStatusCodeText = "Bad GateWay, DNS Error, or Server Not Responding."
    ElseIf statcode = TryAgainLater Then
        GetStatusCodeText = "Try Again Later."
    ElseIf statcode = ServiceRestart Then
        GetStatusCodeText = "Service is Restarting."
    ElseIf statcode = WinSockError Then
        GetStatusCodeText = "Winsock Socket Error."
    Else
        If Not (TlsSock Is Nothing) Then S = TlsSock.GetErrorDescription(statcode)
        If Len(S) Then
            GetStatusCodeText = S
        Else
            Select Case statcode
                Case 0 To 999, 1016 To 1999
                    GetStatusCodeText = "Unknown Error. Error number is in an Unused range."
                Case 2000 To 2999
                    GetStatusCodeText = "Websocket Extension Error."
                Case 3000 To 3999
                    GetStatusCodeText = "Library or Framework Error."
                Case 4000 To 4999
                    GetStatusCodeText = "Application Layer Error."
                Case Else
                    GetStatusCodeText = "Error code not recognized. Means nothing to WebSocket Protocol."
            End Select
        End If
    End If


End Function



'processing of http data and websocket frames is now seperate
'this function assumes we are in a connecting state
Private Sub ProcessHTTPData(ByVal Buff As String)

    Dim FirstLine As String
    Dim Pos As Long
    Dim HttpCode As Long
    Dim URI As String
    Dim ServerAccept As String

    Pos = InStr(Buff, vbCrLf)
    If Pos = 0 Then
        'data is not a valid http response header
        ForceShutdown
        RaiseEvent OnError(InvalidData, "Invalid HTTP handshake response received.")
        Exit Sub
    End If

    FirstLine = Left$(Buff, Pos - 1)
    If Not (UCase$(FirstLine) Like "HTTP/1.# ###*") Then
        ForceShutdown
        RaiseEvent OnError(ProtocolError, "Malformed HTTP status line: " & FirstLine)
        Exit Sub
    End If

    'extract the 3-digit HTTP status code (e.g., "HTTP/1.1 101 Switching Protocols" -> 101)
    Pos = InStr(FirstLine, " ")
    HttpCode = StrToNum(Mid$(FirstLine, Pos + 1, 3))

    Select Case HttpCode

        Case 101    'Switching Protocols (Handshake Success)

            'RFC 6455 Section 4.1: Validate Upgrade and Connection headers
            If StrComp(getHeaderValue(Buff, "Upgrade"), "websocket", vbTextCompare) <> 0 Then
                ForceShutdown
                RaiseEvent OnError(ProtocolError, "Invalid handshake received. Upgrade header missing or invalid.")
                Exit Sub
            End If

            'Note: Some proxies send "Connection: keep-alive, Upgrade", so check with InStr rather than exact match
            If InStr(1, getHeaderValue(Buff, "Connection"), "upgrade", vbTextCompare) = 0 Then
                ForceShutdown
                RaiseEvent OnError(ProtocolError, "Invalid handshake received. Connection header missing 'Upgrade'.")
                Exit Sub
            End If

            'Validate the server's Sec-WebSocket-Accept SHA-1 hash against our client nonce
            ServerAccept = getHeaderValue(Buff, "Sec-WebSocket-Accept")
            If StrComp(MakeAcceptKey(ClientSecret_Enc), ServerAccept, vbBinaryCompare) <> 0 Then
                ForceShutdown
                RaiseEvent OnError(ProtocolError, "The client-server secret key challenge failed.")
                Exit Sub
            End If

            'Store server-accepted subprotocols and extensions
            ServerProtocols = FormatProtocols(getHeaderValue(Buff, "Sec-WebSocket-Protocol"))
            ServerExtensions = FormatProtocols(getHeaderValue(Buff, "Sec-WebSocket-Extensions"))

            If Use_Compression Then
                If InStr(1, ServerExtensions, "permessage-deflate", vbTextCompare) = 0 Then
                    Use_Compression = False
                    m_ServerNoContextTakeover = False
                    RaiseEvent OnError(MandatoryExtension, "The server does not support deflate compression. Data will be sent uncompressed.")
                    If ConnectionState <> STATE_CONNECTING Then Exit Sub
                Else
                    'Track whether the server accepted server_no_context_takeover (RFC 7692)
                    m_ServerNoContextTakeover = (InStr(1, ServerExtensions, "server_no_context_takeover", vbTextCompare) > 0)
                    Set Compressor = New cZipArchive
                End If
            End If

            'Reset redirect counter and mark connection open
            m_RedirectCount = 0
            ConnectionState = STATE_OPEN
            SetStatus "Connected!", vbGreen
            RaiseEvent OnConnect(TlsSock.RemoteHostName, ServerIP, CStr(ServerPort))

        Case 301, 302, 303, 307, 308    'HTTP Redirects

            m_RedirectCount = m_RedirectCount + 1
            If m_RedirectCount > 5 Then
                ForceShutdown
                RaiseEvent OnError(ProtocolError, "Too many HTTP redirects (max 5).")
                Exit Sub
            End If

            URI = getHeaderValue(Buff, "Location")
            If Len(URI) = 0 Then
                ForceShutdown
                RaiseEvent OnError(BadGateWay, "Server returned redirect (" & CStr(HttpCode) & ") without a Location header.")
                Exit Sub
            End If

            'Convert http(s):// schemes to ws(s)://, or resolve protocol-relative and path-relative redirects
            If StrComp(Left$(URI, 8), "https://", vbTextCompare) = 0 Then
                URI = "wss://" & Mid$(URI, 9)
            ElseIf StrComp(Left$(URI, 7), "http://", vbTextCompare) = 0 Then
                URI = "ws://" & Mid$(URI, 8)
            ElseIf Left$(URI, 2) = "//" Then
                URI = IIf(ServerScheme = ProtocolSchemeWSS, "wss:", "ws:") & URI
            ElseIf Left$(URI, 1) = "/" Then
                Dim RedirectHost As String
                RedirectHost = IIf(InStr(ServerAddress, ":") > 0, "[" & ServerAddress & "]", ServerAddress)
                URI = IIf(ServerScheme = ProtocolSchemeWSS, "wss://", "ws://") & RedirectHost & ":" & CStr(ServerPort) & URI
            ElseIf (StrComp(Left$(URI, 6), "wss://", vbTextCompare) <> 0) And (StrComp(Left$(URI, 5), "ws://", vbTextCompare) <> 0) Then
                ForceShutdown
                RaiseEvent OnError(BadGateWay, "Unsupported redirect Location URI: " & URI)
                Exit Sub
            End If

            RaiseEvent OnReConnect(URI)
            ReConnect URI

        Case 426    'Upgrade Required (subprotocol or version mismatch)
            ForceShutdown
            RaiseEvent OnError(ProtocolError, "426: Upgrade Required. Check WebSocket version or sub-protocols.")

        Case Else   'All other 4xx/5xx HTTP errors
            ForceShutdown
            RaiseGeneralHttpError HttpCode, FirstLine

    End Select

End Sub


'processes general http errors during the initial handshake
Private Sub RaiseGeneralHttpError(ByVal HttpCode As Long, Optional ByVal StatusLine As String)

    Dim ErrType As WebsocketStatus
    Dim Desc As String

    'Map HTTP status codes to the closest WebSocket status category
    Select Case HttpCode
        Case 402
            ErrType = PolicyViolation
        Case 502, 503, 504, 521, 522, 523, 524
            ErrType = BadGateWay
        Case 400 To 599
            ErrType = ProtocolError
        Case Else
            ErrType = UnsupportedData
    End Select

    'Provide clear descriptions for common handshake failures, falling back to the server's status line
    Select Case HttpCode
        Case 218: Desc = "This is fine."
        Case 400: Desc = "Bad Request."
        Case 401: Desc = "Unauthorized (authentication or token required)."
        Case 403: Desc = "Forbidden (check Origin header or credentials)."
        Case 404: Desc = "Endpoint Not Found (check URL path)."
        Case 405: Desc = "Method Not Allowed."
        Case 407: Desc = "Proxy Authentication Required."
        Case 408: Desc = "Request Timeout."
        Case 413: Desc = "Payload Too Large."
        Case 414: Desc = "URI Too Long."
        Case 418: Desc = "I'm a teapot (the server got jokes)."
        Case 420: Desc = "Enhance Your Calm (Rate Limit Exceeded)."
        Case 429: Desc = "Too Many Requests (Rate Limit Exceeded)."
        Case 431: Desc = "Request Header Fields Too Large."
        Case 500: Desc = "Internal Server Error."
        Case 502: Desc = "Bad Gateway."
        Case 503: Desc = "Service Unavailable."
        Case 504: Desc = "Gateway Timeout."
        Case 525, 526: Desc = "SSL/TLS Handshake or Certificate Error."
        Case Else
            If Len(StatusLine) > 0 Then
                Desc = StatusLine
            Else
                Desc = "HTTP Handshake Failed."
            End If
    End Select

    RaiseEvent OnError(ErrType, CStr(HttpCode) & ": " & Desc)

End Sub

'this procedure prepares the incoming data and sends it to the onMessage event
Private Function RaiseData(Data() As Byte, DF As DataFrame) As Boolean

    Dim Decompressed() As Byte
    Dim sText As String
    Dim bValidUtf8 As Boolean

    'note: Data() already contains the extracted payload from InspectBuffer / CollapseFramesEx.
    'if DF.RSV1 is set, the payload was compressed by the server using permessage-deflate (RFC 7692).
    If DF.RSV1 = True And Use_Compression = True Then
        If Not DecompressData(Data, Decompressed) Then
            Exit Function
        End If
    Else
        Decompressed = Data
    End If

    If DF.OpCode = opText Then
        'text (utf8) - RFC 6455 Section 8.1 requires failing the connection on invalid UTF-8
        sText = StringUTF8(Decompressed, 65001, True, bValidUtf8)
        If Not bValidUtf8 Then
            RaiseEvent OnError(InvalidData, "Invalid UTF-8 sequence received in text message.")
            Exit Function
        End If
        RaiseEvent OnMessage(sText, opText)
    Else
        'binary - pass raw byte array directly to user
        RaiseEvent OnMessage(Decompressed, opBinary)
    End If

    RaiseData = True

End Function

'compress and decompress data helper functions
'Bytes() is the input data and Decompressed() is the output, while function returns success or failure
'**************************************************************************
Private Function DecompressData(Bytes() As Byte, Decompressed() As Byte) As Boolean
    Dim Length As Long
    Dim ByteCount As Long
    Dim HasTail As Boolean

    ByteCount = ArrayCount(Bytes)

    'guard against empty compressed frames
    If ByteCount = 0 Then
        Erase Decompressed
        DecompressData = True
        Exit Function
    End If

    'If the server negotiated server_no_context_takeover, start with a fresh inflate context per message.
    'Otherwise, reuse the persistent Compressor instance so LZ77 dictionary references across messages resolve.
    If m_ServerNoContextTakeover Or (Compressor Is Nothing) Then
        Set Compressor = New cZipArchive
    End If

    Length = UBound(Bytes)

    'RFC 7692 Section 7.2.2: permessage-deflate strips the trailing 4-byte empty
    'uncompressed block (0x00 0x00 0xFF 0xFF) before transmission. We must append
    'it back so standard zlib/deflate inflate routines recognize the block boundary.
    If ByteCount >= 4 Then
        If Bytes(Length) = 255 And Bytes(Length - 1) = 255 And Bytes(Length - 2) = 0 And Bytes(Length - 3) = 0 Then
            HasTail = True
        End If
    End If

    If Not HasTail Then
        ReDim Preserve Bytes(Length + 4) As Byte
        Bytes(Length + 1) = 0
        Bytes(Length + 2) = 0
        Bytes(Length + 3) = 255
        Bytes(Length + 4) = 255
    End If

    'Note: If your version of cZipArchive exposes a stateful streaming Inflate method (e.g. InflateStream / z_stream),
    'call that here when m_ServerNoContextTakeover = False so the 32KB window is preserved between calls.
    If Not Compressor.Inflate(Bytes, Decompressed) Then
        RaiseEvent OnError(InternalError, "VBWebsocket was unable to decompress incoming data.")
        Exit Function
    End If

    DecompressData = True

End Function

Private Function CompressData(Bytes() As Byte, Compressed() As Byte) As Boolean
    Dim Length As Long
    Dim CompCount As Long

    If ArrayCount(Bytes) = 0 Then
        Erase Compressed
        CompressData = True
        Exit Function
    End If
    
    If Compressor Is Nothing Then
        Set Compressor = New cZipArchive
    End If
    
    If Not Compressor.Deflate(Bytes, Compressed) Then
        RaiseEvent OnError(InternalError, "VBWebsocket was unable to compress outgoing data.")
        Exit Function
    End If
    
    CompCount = ArrayCount(Compressed)
    
    If CompCount >= 4 Then
        Length = UBound(Compressed)
        
        'RFC 7692 Section 7.2.1: Strip the trailing 4-byte sync-flush marker (0x00 0x00 0xFF 0xFF)
        If Compressed(Length) = 255 And Compressed(Length - 1) = 255 And Compressed(Length - 2) = 0 And Compressed(Length - 3) = 0 Then
            If CompCount > 4 Then
                ReDim Preserve Compressed(Length - 4) As Byte
            Else
                'Edge case: payload compressed down to just the 4-byte empty block; keep a single 0x00 byte
                ReDim Compressed(0) As Byte
                Compressed(0) = 0
            End If
        End If
    End If
    
    CompressData = True
    
End Function




'internal use, dumps a packet into a string for viewing
'useage: debug.print dumppacket(data,dataframe)
''Private Function DumpPacket(Data() As Byte, DF As DataFrame, Optional ByVal bDisplayAllData As Boolean, Optional ByVal bDisplayBinaryData As Boolean) As String
''
''    Dim S As String, A As String, Bytes() As Byte
''    Dim X As Long
''
''    With DF
''        If .FIN Then
''            S = "FIN "
''        Else
''            S = "NOFIN "
''        End If
''
''        If .RSV1 Then
''            S = S & "RSV1 "
''        Else
''            S = S & "NORSV1 "
''        End If
''
''        S = S & "OPCODE(" & CStr(.OpCode) & ") "
''
''        If .hasMASK Then
''            S = S & "MASK(" & CStr(Data(2)) & " " & CStr(Data(3)) & " " & CStr(Data(4)) & " " & CStr(Data(5)) & ") "
''        Else
''            S = S & "NOMASK "
''        End If
''
''        S = S & " PayLoadLen(" & CStr(.PayloadLen) & ") "
''        S = S & " DataOffSet(" & CStr(.DataOffset) & ") "
''
''        If .PayloadLen Then
''            Bytes = ExtractPayload(Data, DF)
''            If bDisplayBinaryData Then
''                If .OpCode = opText Then
''                    A = "Data String(" & StringUTF8(Bytes) & ") Binary: "
''                Else
''                    A = "Data: String(" & StrConv(Bytes, vbUnicode) & ") Binary: "
''                End If
''            End If
''
''            For X = .DataOffset To ((.PayloadLen + .DataOffset) - 1)
''                A = A & CStr(Data(X)) & "(" & Hex$(Data(X)) & ") "
''                If X > 256 Then
''                    If (Not bDisplayAllData) Then
''                        A = A & " ... (" & ((.PayloadLen + .DataOffset) - X) & " bytes not displayed.)"
''                        Exit For
''                    End If
''                End If
''            Next X
''            S = S & A
''        End If
''    End With
''
''    DumpPacket = S
''
''End Function
'''


'compression test, (currently passes all test)
'============================================
''Public Sub Compression_Test()
''
''    Dim B() As Byte
''    Dim C() As Byte
''    Dim D() As Byte
''    Dim S As String
''    Dim F As String
''
''    Dim X As Long
''
''    Open App.Path & "\readme.txt" For Binary As #1
''    S = CStr(LOF(1)) & " Original - "
''    ReDim B(LOF(1) - 1) As Byte
''    Get #1, , B
''    F = Space$(LOF(1))
''    Get #1, 1, F
''    Close 1
''
''    If CompressData(B, C) Then
''        S = S & CStr(UBound(C) + 1) & " compressed: "
''        For X = 0 To UBound(C)
''            S = S & "&H" & Hex$(C(X)) & "(" & CStr(C(X)) & ") "
''        Next X
''Debug.Print S
''    Else
''        MsgBox "Compression failed"
''    End If
''
''    S = ""
''    If DecompressData(C, D) Then
''        S = StrConv(D, vbUnicode)
''        If S <> F Then
''            MsgBox "decompressed data not same as original!"
''        End If
''
''
''        If UBound(B) <> UBound(D) Then
''            MsgBox "decompressed data not same length as original!"
''        End If
''
''        For X = 0 To UBound(B)
''            If B(X) <> D(X) Then
''                MsgBox "decompressed data arrays not same as original array!"
''                Exit For
''            End If
''        Next X
''
''Debug.Print vbCrLf & Len(S) & " uncompressed: " & S
''    Else
''        MsgBox "decompression failed"
''    End If
''
''End Sub
''
















'this is it, go home, your children are waiting...




