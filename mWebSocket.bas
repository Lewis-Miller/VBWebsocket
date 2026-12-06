Attribute VB_Name = "mWebSocket"
Option Explicit

'VBWebsocket 1.14 BETA
' =============================================================
' -Original Header-
' By: Youran
' QQ: 2,860,898,817
' E-mail: ur1986@foxmail.com
' complete sample run discharge Q Group file sharing: 369088586
' ============================================================
' -Updated Header-
' Original Source: https://www.cnblogs.com/xiii/p/7135233.html
' 7/25/2021 - Chinese source translated with Google Translator
' Heavily Modified by Lewis Miller (vbLewis on VbForums.com)
' Note: some of the original comments remain
' email: dethbomb@hotmail.com
' Websocket Protocol Version 13
' rfc6455 (https://www.rfc-editor.org/rfc/rfc6455.txt)
'==============================================================

'road map:
' 1) future specs in the works include time-out handling, and multi-plexing support


'the highest positive value a Long can hold
Public Const MAX_LONG As Long = &H7FFFFFFF  '2147483647

'the default size of data chunks that the websocket will send
'should be a even modulo of 1024 (1 kb)
Public Const DEFAULT_CHUNK_SIZE As Long = 4096&  '4kb

'Win32 flag for MultiByteToWideChar: fails with ERROR_NO_UNICODE_TRANSLATION (1113)
'instead of silently inserting replacement characters when invalid UTF-8 bytes are encountered.
Private Const MB_ERR_INVALID_CHARS As Long = &H8&


'============================
'ENUMS
'============================

'error codes
Public Enum WebsocketStatus
    NormalClosure = 1000
    GoingAway = 1001
    ProtocolError = 1002
    UnsupportedData = 1003
    StatusReserved = 1004
    NoStatusReceived = 1005
    AbNormalClosure = 1006
    InvalidData = 1007
    PolicyViolation = 1008
    MessageToLarge = 1009
    MandatoryExtension = 1010
    InternalError = 1011
    ServiceRestart = 1012
    TryAgainLater = 1013
    BadGateWay = 1014
    SslTlsHandshake = 1015    'added ssl because "tlshandshake" is a internal function call in the ssl/tls code
    WinSockError = 1016
End Enum

'these declarations preserve case of the enum members
#If False Then
Dim NormalClosure, ServiceRestart, GoingAway, BadGateWay, TryAgainLater, WinSockError, ProtocolError, _
    UnsupportedData, StatusReserved, NoStatusReceived, AbNormalClosure, InvalidData, PolicyViolation, _
    MessageToLarge, MandatoryExtension, InternalError, SslTlsHandshake
#End If

'enum to state whether url scheme is ws:// or wss://
Public Enum ProtocolScheme
    ProtocolSchemeWS
    ProtocolSchemeWSS
End Enum
#If False Then
Dim ProtocolSchemeWS, ProtocolSchemeWSS
#End If

'websocket connection state, these are from the java api (readyState)
Public Enum WebSocketState
    STATE_CLOSED
    STATE_OPEN
    STATE_CONNECTING
    STATE_CLOSING
End Enum
#If False Then
Dim STATE_CONNECTING, STATE_OPEN, STATE_CLOSING, STATE_CLOSED
#End If

'websocket frame operation codes aka opcodes
Public Enum WebsocketOpCode
    opContinue = 0     ' successive message frame
    opText = 1        ' text message frame
    opBinary = 2     ' binary message frame
    opClose = 8       ' connection closing
    OpPing = 9       ' ping heartbeat check
    opPong = 10      ' ping heartbeat answer
End Enum
#If False Then
Dim opContinue, opText, opBinary, opClose, OpPing, opPong
#End If



'===============================
'TYPES
'===============================

'(internal use) holds info on an incoming websocket frame (old translated comments)
Public Type DataFrame
    FIN As Boolean              'if 0 indicates the current frame is part of a series, and there are more messages, 1 indicates that this is the last frame of the current message;
    RSV1 As Boolean             'if set indicates that the data is compressed, uses deflate to uncompress
    RSV2 As Boolean             ' 1 bit, if there is no custom extension, it must be 0, otherwise it must be disconnected.
    RSV3 As Boolean             ' 1 bit, if There is no custom extension, it must be 0, otherwise it must be disconnected.
    OpCode As WebsocketOpCode   ' 4-bit opcode, which defines the payload data. If an unknown opcode is received, the connection must be disconnected.
    hasMASK As Boolean          ' 1 bit defining whether a transmission mask, if so the mask is stored in MaskingKey. Masking keys are only used in outgoing data
    MaskingKey(3) As Byte       ' 32-bit mask
    PayloadLen As Long          ' length of the transmission data
    DataOffset As Long          ' The start bit of the data source
End Type


'misc win32 api calls
Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Public Declare Function timeGetTime Lib "winmm.dll" () As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, lpMultiByteStr As Any, ByVal cchMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, lpMultiByteStr As Any, ByVal cchMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
Private Declare Function ArrPtr Lib "msvbvm60" Alias "VarPtr" (Ptr() As Any) As Long
Private Declare Function SafeArrayGetDim Lib "oleaut32" (ByVal pSA As Long) As Long
Private Declare Function CryptAcquireContext Lib "advapi32" Alias "CryptAcquireContextA" (ByRef phProv As Long, ByVal pszContainer As String, ByVal pszProvider As String, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptReleaseContext Lib "advapi32" (ByVal hProv As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptCreateHash Lib "advapi32" (ByVal hProv As Long, ByVal Algid As Long, ByVal hKey As Long, ByVal dwFlags As Long, ByRef phHash As Long) As Long
Private Declare Function CryptHashData Lib "advapi32" (ByVal hHash As Long, pbData As Any, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptGetHashParam Lib "advapi32" (ByVal hHash As Long, ByVal dwParam As Long, pbData As Any, ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptDestroyHash Lib "advapi32" (ByVal hHash As Long) As Long

Private Const PROV_RSA_FULL As Long = 1
Private Const CRYPT_VERIFYCONTEXT As Long = &HF0000000
Private Const CALG_SHA1 As Long = &H8004&
Private Const HP_HASHVAL As Long = 2

'this key is specified in rfc6455
Private Const MagicKey = "258EAFA5-E914-47DA-95CA-C5AB0DC85B11"

'used by the encbase64 function
Private Const B64_CHAR_DICT = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/="


'get a header value from a http header
Public Function getHeaderValue(ByVal strSearch As String, ByVal pName As String) As String

    Dim i As Long, j As Long


    If Len(pName) = 0 Or Len(strSearch) = 0 Then
        Exit Function
    End If

    pName = Trim$(pName)
    If Right$(pName, 1) <> ":" Then
        pName = pName & ":"
    End If

    i = InStr(1, strSearch, vbCrLf & pName, vbTextCompare)
    If i > 0 Then
        i = i + 2 + Len(pName)
    ElseIf StrComp(Left$(strSearch, Len(pName)), pName, vbTextCompare) = 0 Then
        i = 1 + Len(pName)
    End If

    If i > 0 Then
        j = InStr(i, strSearch, vbCrLf)
        If j > 0 Then
            getHeaderValue = Trim$(Mid$(strSearch, i, j - i))
        Else
            getHeaderValue = Trim$(Mid$(strSearch, i))
        End If
    End If

End Function

'compute a 20-byte SHA-1 digest via Win32 CryptoAPI
Public Function ComputeSha1(baInput() As Byte, baOutput() As Byte) As Boolean

    Dim hProv As Long
    Dim hHash As Long
    Dim lInputLen As Long
    Dim lHashLen As Long

    lInputLen = ArrayCount(baInput)
    If CryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_FULL, CRYPT_VERIFYCONTEXT) = 0 Then
        GoTo Cleanup
    End If
    If CryptCreateHash(hProv, CALG_SHA1, 0, 0, hHash) = 0 Then
        GoTo Cleanup
    End If
    If lInputLen > 0 Then
        If CryptHashData(hHash, baInput(LBound(baInput)), lInputLen, 0) = 0 Then
            GoTo Cleanup
        End If
    End If
    lHashLen = 20
    ReDim baOutput(0 To lHashLen - 1) As Byte
    If CryptGetHashParam(hHash, HP_HASHVAL, baOutput(0), lHashLen, 0) <> 0 Then
        ComputeSha1 = True
    End If

Cleanup:
    If hHash <> 0 Then CryptDestroyHash hHash
    If hProv <> 0 Then CryptReleaseContext hProv, 0

End Function

'make the server challenge key
Public Function MakeAcceptKey(ByVal strKey As String) As String

    Dim Bytes() As Byte, retBytes() As Byte

    Bytes = StrConv(strKey & MagicKey, vbFromUnicode)

    If ComputeSha1(Bytes, retBytes) Then
        MakeAcceptKey = EncBase64(retBytes)
    End If

End Function

'base64 encoder
Function EncBase64(ByteArr() As Byte) As String

    Dim ByteBuf() As Byte, byteLen As Long, ModVal As Long
    Dim i As Long, X As Long

    On Error GoTo over

    ModVal = (UBound(ByteArr) + 1) Mod 3
    byteLen = UBound(ByteArr) + 1 - ModVal

    If ModVal <> 0 Then
        ReDim ByteBuf((byteLen / 3 * 4 + 4) - 1)
    Else
        ReDim ByteBuf((byteLen / 3 * 4) - 1)
    End If

    For i = 0 To byteLen - 1 Step 3
        ByteBuf(i / 3 * 4) = (ByteArr(i) And &HFC) / &H4
        ByteBuf(i / 3 * 4 + 1) = (ByteArr(i) And &H3) * &H10 + (ByteArr(i + 1) And &HF0) / &H10
        ByteBuf(i / 3 * 4 + 2) = (ByteArr(i + 1) And &HF) * &H4 + (ByteArr(i + 2) And &HC0) / &H40
        ByteBuf(i / 3 * 4 + 3) = ByteArr(i + 2) And &H3F
    Next

    If ModVal = 1 Then
        ByteBuf(byteLen / 3 * 4) = (ByteArr(byteLen) And &HFC) / &H4
        ByteBuf(byteLen / 3 * 4 + 1) = (ByteArr(byteLen) And &H3) * &H10
        ByteBuf(byteLen / 3 * 4 + 2) = 64
        ByteBuf(byteLen / 3 * 4 + 3) = 64
    ElseIf ModVal = 2 Then
        ByteBuf(byteLen / 3 * 4) = (ByteArr(byteLen) And &HFC) / &H4
        ByteBuf(byteLen / 3 * 4 + 1) = (ByteArr(byteLen) And &H3) * &H10 + (ByteArr(byteLen + 1) And &HF0) / &H10
        ByteBuf(byteLen / 3 * 4 + 2) = (ByteArr(byteLen + 1) And &HF) * &H4
        ByteBuf(byteLen / 3 * 4 + 3) = 64
    End If

    byteLen = UBound(ByteBuf) + 1
    EncBase64 = Space$(byteLen)
    X = 1
    For i = 0 To byteLen - 1
        Mid(EncBase64, X, 1) = Mid$(B64_CHAR_DICT, ByteBuf(i) + 1, 1)
        X = X + 1
    Next

over:
    On Error GoTo 0
End Function

'url query parameters encoder
Public Function URLEncode_UTF8(ByVal sText As String, Optional ByVal WeakEncode As Boolean = False) As String

    Dim Utf8Bytes() As Byte
    Dim ByteCount As Long
    Dim x1 As Long
    Dim b As Byte
    Dim b1 As Byte
    Dim b2 As Byte
    Dim FinalPos As Long
    Dim sHex As String
    Dim PassThrough As Boolean

    Utf8Bytes = ByteUTF8(sText)
    ByteCount = ArrayCount(Utf8Bytes)
    If ByteCount = 0 Then Exit Function

    URLEncode_UTF8 = Space$(ByteCount * 3)
    FinalPos = 1

    For x1 = 0 To ByteCount - 1
        b = Utf8Bytes(x1)
        PassThrough = False

        Select Case b
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126  ' 0-9, A-Z, a-z, -, ., _, ~
                PassThrough = True
            Case 61, 38, 43  ' "=", "&", "+"
                If WeakEncode Then PassThrough = True
            Case 37  ' "%" - preserve existing %XX escapes in WeakEncode mode
                If WeakEncode And (x1 + 2 < ByteCount) Then
                    b1 = Utf8Bytes(x1 + 1)
                    b2 = Utf8Bytes(x1 + 2)
                    If ((b1 >= 48 And b1 <= 57) Or (b1 >= 65 And b1 <= 70) Or (b1 >= 97 And b1 <= 102)) And _
                       ((b2 >= 48 And b2 <= 57) Or (b2 >= 65 And b2 <= 70) Or (b2 >= 97 And b2 <= 102)) Then
                        PassThrough = True
                    End If
                End If
        End Select

        If PassThrough Then
            Mid$(URLEncode_UTF8, FinalPos, 1) = Chr$(b)
            FinalPos = FinalPos + 1
        Else
            sHex = "%" & Right$("0" & Hex$(b), 2)
            Mid$(URLEncode_UTF8, FinalPos, 3) = sHex
            FinalPos = FinalPos + 3
        End If
    Next x1

    URLEncode_UTF8 = Left$(URLEncode_UTF8, FinalPos - 1)

End Function



'incoming data can be incomplete, this special function makes sure there are enough bytes
'to be able to completely analyze the frame header without error. The payload is not examined.
'there must be a minimum of 2 bytes. StartIndex is 0 based
Function IsHeaderComplete(Data() As Byte, Optional ByVal StartIndex As Long, Optional ByVal Length As Long = -1) As Boolean

    Dim PacketType As Byte
    Dim PacketLen As Long
    Dim MinHeaderLen As Long

    If Length = -1 Then
        Length = ArrayCount(Data)
    End If

    If (StartIndex + 1) >= Length Then
        Exit Function
    End If

    PacketLen = Length - StartIndex
    If PacketLen < 2 Then
        Exit Function
    End If

    PacketType = Data(StartIndex + 1) And &H7F

    'determine minimum header bytes required based on payload length indicator
    If PacketType = 126 Then
        MinHeaderLen = 4
    ElseIf PacketType = 127 Then
        MinHeaderLen = 10
    Else
        MinHeaderLen = 2
    End If

    'account for 4-byte masking key if the MASK bit (0x80) is set
    If (Data(StartIndex + 1) And &H80) = &H80 Then
        MinHeaderLen = MinHeaderLen + 4
    End If

    If PacketLen < MinHeaderLen Then
        Exit Function
    End If

    IsHeaderComplete = True

End Function

'this function analyzes an incoming data packet and puts the resulting values in a dataframe structure.
'assumes header is complete. Optional StartIndex is 0 based.
Public Function AnalyzeData(ByteBuff() As Byte, Optional ByVal StartIndex As Long) As DataFrame

    Dim DF As DataFrame
    Dim PacketType As Byte
    Dim L(3) As Byte
    Dim Offset As Long

    Offset = StartIndex

    DF.FIN = ((ByteBuff(Offset) And &H80) = &H80)
    DF.RSV1 = ((ByteBuff(Offset) And &H40) = &H40)
    DF.RSV2 = ((ByteBuff(Offset) And &H20) = &H20)
    DF.RSV3 = ((ByteBuff(Offset) And &H10) = &H10)

    ' FIX: Mask with &HF (lower 4 bits), not &H7F, so RSV bits don't corrupt OpCode
    DF.OpCode = ByteBuff(Offset) And &HF

    PacketType = ByteBuff(Offset + 1) And &H7F
    DF.hasMASK = ((ByteBuff(Offset + 1) And &H80) = &H80)

    ' RFC 6455 Section 5.2: Extended payload length precedes the 4-byte Masking-key
    If PacketType < 126 Then
        DF.PayloadLen = PacketType
        Offset = Offset + 2

    ElseIf PacketType = 126 Then
        L(0) = ByteBuff(Offset + 3)
        L(1) = ByteBuff(Offset + 2)
        CopyMemory DF.PayloadLen, L(0), 4&
        Offset = Offset + 4

    ElseIf PacketType = 127 Then
        ' Reject lengths exceeding signed 32-bit Long (high 4 bytes non-zero or bit 31 set)
        If ByteBuff(Offset + 2) <> 0 Or ByteBuff(Offset + 3) <> 0 Or _
           ByteBuff(Offset + 4) <> 0 Or ByteBuff(Offset + 5) <> 0 Or _
           (ByteBuff(Offset + 6) And &H80) <> 0 Then
            DF.PayloadLen = -1
        Else
            L(0) = ByteBuff(Offset + 9)
            L(1) = ByteBuff(Offset + 8)
            L(2) = ByteBuff(Offset + 7)
            L(3) = ByteBuff(Offset + 6)
            CopyMemory DF.PayloadLen, L(0), 4&
        End If
        Offset = Offset + 10
    End If

    If DF.hasMASK Then
        CopyMemory DF.MaskingKey(0), ByteBuff(Offset), 4&
        Offset = Offset + 4
    End If

    ' Convert DataOffset to be relative to the frame's StartIndex
    DF.DataOffset = Offset - StartIndex
    AnalyzeData = DF

End Function

Public Function ExtractPayload(ByteData() As Byte, DF As DataFrame, Optional ByVal FrameStart As Long = 0) As Byte()

    Dim B() As Byte

    ' FIX: Guard against 0-byte payloads throwing Subscript Out of Range
    If DF.PayloadLen <= 0 Then Exit Function

    ReDim B(DF.PayloadLen - 1) As Byte
    CopyMemory B(0), ByteData(FrameStart + DF.DataOffset), DF.PayloadLen

    ExtractPayload = B

End Function

'version 2.0, includes a buffer starting point
Public Function ExtractPayloadEx(ByteData() As Byte, ByVal StartIndex As Long, DF As DataFrame) As Byte()

    Dim B() As Byte

    If DF.PayloadLen <= 0 Then Exit Function

    ReDim B(DF.PayloadLen - 1) As Byte

    CopyMemory B(0), ByteData(StartIndex + DF.DataOffset), DF.PayloadLen

    ExtractPayloadEx = B

End Function

'prepares a message for sending, prepends a header, masks the data and set flags
Public Function CompileMessage(ByteData() As Byte, ByVal ByteLength As Long, Optional ByVal isCompressed As Boolean, Optional ByVal OpCode As WebsocketOpCode = opText, Optional ByVal SetFINBit As Boolean = True) As Byte()

    Dim mKey(3) As Byte
    Dim i As Long, j As Long
    Dim ByteBuff() As Byte
    Dim PayloadOffset As Long
    Dim L(3) As Byte

    'guard against negative lengths or size exceeding VB6 signed Long limit
    If ByteLength < 0 Then ByteLength = 0

    'generate a random 32-bit masking key per RFC 6455 Section 5.3 (all client-to-server frames MUST be masked)
    mKey(0) = CByte(RandomNumber(0, 255))
    mKey(1) = CByte(RandomNumber(0, 255))
    mKey(2) = CByte(RandomNumber(0, 255))
    mKey(3) = CByte(RandomNumber(0, 255))

    'create 1 of 3 types of packets depending on the length of the data
    If ByteLength < 126 Then    'small chatty packet (2-byte header + 4-byte mask = 6-byte overhead)

        ReDim ByteBuff(ByteLength + 5) As Byte
        PayloadOffset = 6

        If SetFINBit Then
            ByteBuff(0) = CByte(&H80& Or OpCode)
        Else
            ByteBuff(0) = CByte(OpCode)
        End If

        If isCompressed Then
            ByteBuff(0) = CByte(ByteBuff(0) Or &H40&)
        End If

        'the length + mask bit (0x80) is stored in the 2nd byte
        ByteBuff(1) = CByte(ByteLength Or &H80&)
        CopyMemory ByteBuff(2), mKey(0), 4&

    ElseIf ByteLength <= 65535 Then     'medium packet (4-byte header + 4-byte mask = 8-byte overhead)

        ReDim ByteBuff(ByteLength + 7) As Byte
        PayloadOffset = 8

        If SetFINBit Then
            ByteBuff(0) = CByte(&H80& Or OpCode)
        Else
            'FIN bit is clear when a large buffer is split across multiple continuation frames
            ByteBuff(0) = CByte(OpCode)
        End If

        If isCompressed Then
            ByteBuff(0) = CByte(ByteBuff(0) Or &H40&)
        End If

        ByteBuff(1) = CByte(&HFE)       'mask bit (0x80) + extended 16-bit length indicator (126)

        'copy low-order 16 bits of length and swap to network byte order (big-endian)
        CopyMemory L(0), ByteLength, 2&
        ByteBuff(2) = L(1)
        ByteBuff(3) = L(0)
        CopyMemory ByteBuff(4), mKey(0), 4&

    ElseIf ByteLength <= 2147483633 Then     'large packet (10-byte header + 4-byte mask = 14-byte overhead)

        ReDim ByteBuff(ByteLength + 13) As Byte
        PayloadOffset = 14

        If SetFINBit Then
            ByteBuff(0) = CByte(&H80& Or OpCode)
        Else
            ByteBuff(0) = CByte(OpCode)
        End If

        If isCompressed Then
            ByteBuff(0) = CByte(ByteBuff(0) Or &H40&)
        End If

        ByteBuff(1) = CByte(&HFF)       'mask bit (0x80) + extended 64-bit length indicator (127)

        'bytes 2-5 remain 0 (high 32 bits of 64-bit length). bytes 6-9 hold 32-bit length in big-endian order
        CopyMemory L(0), ByteLength, 4&
        ByteBuff(9) = L(0)
        ByteBuff(8) = L(1)
        ByteBuff(7) = L(2)
        ByteBuff(6) = L(3)
        CopyMemory ByteBuff(10), mKey(0), 4&

    Else
        Exit Function
    End If

    'copy payload into output frame and apply XOR mask without mutating ByteData()
    If ByteLength > 0 Then
        CopyMemory ByteBuff(PayloadOffset), ByteData(LBound(ByteData)), ByteLength
        j = 0
        For i = PayloadOffset To PayloadOffset + ByteLength - 1
            ByteBuff(i) = ByteBuff(i) Xor mKey(j)
            j = (j + 1) And 3&
        Next i
    End If

    CompileMessage = ByteBuff

End Function


' ==================== =========================================
' control frames
' ================================= ============================
Public Function PingFrame(P() As Byte, ByVal pLen As Long) As Byte()
    Dim EmptyArr() As Byte
    If pLen <= 0 Then
        PingFrame = CompileMessage(EmptyArr, 0, False, OpPing, True)
    Else
        If pLen > 125 Then pLen = 125
        PingFrame = CompileMessage(P, pLen, False, OpPing, True)
    End If
End Function

Public Function PongFrame(P() As Byte, ByVal pLen As Long) As Byte()
    Dim EmptyArr() As Byte
    If pLen <= 0 Then
        PongFrame = CompileMessage(EmptyArr, 0, False, opPong, True)
    Else
        If pLen > 125 Then pLen = 125
        PongFrame = CompileMessage(P, pLen, False, opPong, True)
    End If
End Function

Public Function CloseFrame(P() As Byte, ByVal pLen As Long) As Byte()
    Dim EmptyArr() As Byte
    If pLen <= 0 Then
        CloseFrame = CompileMessage(EmptyArr, 0, False, opClose, True)
    Else
        If pLen > 125 Then pLen = 125
        CloseFrame = CompileMessage(P, pLen, False, opClose, True)
    End If
End Function

'generate a random number
Function RandomNumber(Optional ByVal Minval As Long, Optional ByVal Maxval As Long) As Long

    'make sure to call randomize(timer) at least once on program start up
    'before using this function

    RandomNumber = ((Maxval - Minval) * Rnd) + Minval
    If RandomNumber > Maxval Or RandomNumber < Minval Then
        RandomNumber = RandomNumber(Minval, Maxval)
    End If

End Function


'generate the client secret key
Function GenerateSecretKey(ByVal nSize As Long) As Byte()

    Dim K() As Byte, X As Long

    ReDim K(nSize - 1) As Byte

    For X = 0 To nSize - 1
        K(X) = CByte(RandomNumber(33, 255))    'using (mostly) printable characters
    Next X

    GenerateSecretKey = K

    'could also use pvCryptoRandomBytes()

End Function


'makes sure user passed in protocol string is properly formatted
Function FormatProtocols(ByVal strProts As String) As String

    Dim X As Long
    Dim Arr() As String

    strProts = Trim$(strProts)

    If Len(strProts) Then
        If InStr(strProts, ",") Then
            Arr = Split(strProts, ",")
        Else
            ReDim Arr(0) As String
            Arr(0) = strProts
        End If

        For X = 0 To UBound(Arr)
            FormatProtocols = FormatProtocols & Trim$(Arr(X)) & ", "
        Next

        FormatProtocols = Left$(FormatProtocols, Len(FormatProtocols) - 2)
    End If

End Function



'utf8 byte array to vb string
'Set StrictValidation = True for RFC 6455 Section 8.1 compliance on incoming opText frames.
'If StrictValidation is True and invalid UTF-8 is detected, IsValid returns False.
Public Function StringUTF8(baText() As Byte, Optional ByVal CodePage As Long = 65001, Optional ByVal StrictValidation As Boolean = False, Optional ByRef IsValid As Boolean = True) As String
    Dim lSize As Long
    Dim lCount As Long
    Dim dwFlags As Long

    IsValid = True

    lCount = ArrayCount(baText)
    If lCount > 0 Then
        If StrictValidation And (CodePage = 65001) Then
            dwFlags = MB_ERR_INVALID_CHARS
        End If

        'UTF-16 code units never exceed the UTF-8 byte count, so lCount characters is always sufficient
        StringUTF8 = String$(lCount, 0)
        lSize = MultiByteToWideChar(CodePage, dwFlags, baText(0), lCount, StrPtr(StringUTF8), lCount)
        If lSize > 0 Then
            If lSize <> lCount Then
                StringUTF8 = Left$(StringUTF8, lSize)
            End If
        Else
            'MultiByteToWideChar returns 0 when MB_ERR_INVALID_CHARS detects malformed UTF-8
            IsValid = False
            StringUTF8 = vbNullString
        End If
    End If

End Function



'vb string to utf8 byte array
Public Function ByteUTF8(ByVal sText As String, Optional ByVal CodePage As Long = 65001) As Byte()
    Dim baRetVal() As Byte
    Dim lSize As Long

    On Error GoTo EH
    If LenB(sText) <> 0 Then
        ReDim baRetVal(2 * Len(sText)) As Byte
        lSize = WideCharToMultiByte(CodePage, 0, StrPtr(sText), Len(sText), baRetVal(0), UBound(baRetVal) + 1, 0, 0)
        If lSize > 0 Then
            ReDim Preserve baRetVal(lSize - 1) As Byte
        Else
            lSize = WideCharToMultiByte(CodePage, 0, StrPtr(sText), Len(sText), ByVal 0, 0, 0, 0)
            ReDim baRetVal(lSize - 1) As Byte
            lSize = WideCharToMultiByte(CodePage, 0, StrPtr(sText), Len(sText), baRetVal(0), UBound(baRetVal) + 1, 0, 0)
        End If
    Else
        baRetVal = vbNullString
    End If

    ByteUTF8 = baRetVal
EH:
    On Error GoTo 0
End Function

'utf16 byte array to utf8 byte array
Public Function ByteUTF16ToUTF8(Bytes() As Byte, Optional ByVal CodePage As Long = 65001) As Byte()
    Dim baRetVal() As Byte
    Dim lSize As Long
    Dim ByteCount As Long
    Dim CharCount As Long
    Dim Ptr As Long

    On Error GoTo EH
    ByteCount = ArrayCount(Bytes)
    If ByteCount < 2 Then Exit Function

    CharCount = ByteCount \ 2
    Ptr = VarPtr(Bytes(LBound(Bytes)))

    lSize = WideCharToMultiByte(CodePage, 0, Ptr, CharCount, ByVal 0, 0, 0, 0)
    If lSize <= 0 Then Exit Function

    ReDim baRetVal(lSize - 1) As Byte
    lSize = WideCharToMultiByte(CodePage, 0, Ptr, CharCount, baRetVal(0), UBound(baRetVal) + 1, 0, 0)
    If lSize <= 0 Then Exit Function

    ByteUTF16ToUTF8 = baRetVal
EH:
    On Error GoTo 0
End Function


'test a string to see if it is a number
Function IsNumber(ByVal strTest As String) As Boolean

    If Len(strTest) Then
        IsNumber = IsNumeric(strTest)
    End If

End Function

'safely convert a string to a number
Function StrToNum(ByVal strNum As String, Optional ByVal DefaultNum As Long) As Long

    strNum = Trim$(strNum)

    If IsNumber(strNum) Then
        StrToNum = CLng(strNum)
    Else
        StrToNum = DefaultNum
    End If

End Function


'safely check byte array count
Function ArrayCount(arrBytes() As Byte) As Long
    Dim lPtr As Long

    '    On Error Resume Next
    '    ArrayCount = UBound(arrBytes) + 1
    '    On Error GoTo 0
    
    CopyMemory lPtr, ByVal ArrPtr(arrBytes), 4
    If lPtr Then
        If SafeArrayGetDim(lPtr) = 1 Then
            ArrayCount = UBound(arrBytes) - LBound(arrBytes) + 1
        End If
    End If

End Function


