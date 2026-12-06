VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "VBWebsocket Example "
   ClientHeight    =   8040
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11340
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8040
   ScaleWidth      =   11340
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command11 
      Caption         =   "View rfc6455"
      Height          =   540
      Left            =   8850
      TabIndex        =   27
      Top             =   7125
      Width           =   1740
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Ping Server"
      Height          =   540
      Left            =   6525
      TabIndex        =   26
      Top             =   2175
      Width           =   1440
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Check For Update"
      Height          =   540
      Left            =   8850
      TabIndex        =   25
      Top             =   5775
      Width           =   1740
   End
   Begin VB.CommandButton Command8 
      Caption         =   "View Help File"
      Height          =   540
      Left            =   8850
      TabIndex        =   24
      Top             =   6450
      Width           =   1740
   End
   Begin VB.CommandButton Command7 
      Caption         =   "stop"
      Height          =   390
      Left            =   5175
      TabIndex        =   23
      Top             =   7275
      Width           =   1065
   End
   Begin VB.CommandButton Command6 
      Caption         =   "start"
      Height          =   390
      Left            =   5175
      TabIndex        =   22
      Top             =   6750
      Width           =   1065
   End
   Begin VB.ListBox List3 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   11.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000C000&
      Height          =   960
      ItemData        =   "Form1.frx":030A
      Left            =   150
      List            =   "Form1.frx":0314
      TabIndex        =   21
      Top             =   6750
      Width           =   4440
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Use Compression"
      Height          =   315
      Left            =   8550
      TabIndex        =   19
      Top             =   2775
      Width           =   1815
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Send Data As Binary"
      Height          =   315
      Left            =   6315
      TabIndex        =   18
      Top             =   3525
      Width           =   1800
   End
   Begin VB.TextBox Text4 
      Height          =   390
      Index           =   1
      Left            =   8475
      TabIndex        =   17
      Top             =   1125
      Width           =   2490
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Echo WebSocket Demo"
      Height          =   540
      Left            =   8475
      TabIndex        =   16
      Top             =   4275
      Width           =   2640
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Spawn PieSocket Client(s)"
      Height          =   540
      Left            =   8475
      TabIndex        =   15
      Top             =   3525
      Width           =   2640
   End
   Begin VB.TextBox Text5 
      Height          =   390
      Left            =   8475
      TabIndex        =   13
      Top             =   2100
      Width           =   2490
   End
   Begin VB.TextBox Text4 
      Height          =   390
      Index           =   0
      Left            =   8475
      TabIndex        =   11
      Top             =   600
      Width           =   2490
   End
   Begin VB.ListBox List2 
      Height          =   1620
      Left            =   150
      TabIndex        =   9
      Top             =   4575
      Width           =   7815
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Send"
      Height          =   540
      Left            =   5025
      TabIndex        =   8
      Top             =   3450
      Width           =   1065
   End
   Begin VB.TextBox Text3 
      Height          =   465
      Left            =   225
      TabIndex        =   7
      Text            =   "Hello World"
      Top             =   3450
      Width           =   4665
   End
   Begin VB.ListBox List1 
      Height          =   2595
      Left            =   225
      TabIndex        =   6
      Top             =   750
      Width           =   5865
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Disconnect"
      Height          =   540
      Left            =   6525
      TabIndex        =   5
      Top             =   1425
      Width           =   1440
   End
   Begin VB.TextBox Text2 
      Height          =   390
      Left            =   5400
      TabIndex        =   4
      Text            =   "443"
      Top             =   225
      Width           =   690
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Connect"
      Height          =   540
      Left            =   6525
      TabIndex        =   1
      Top             =   750
      Width           =   1440
   End
   Begin VB.TextBox Text1 
      Height          =   390
      Left            =   1500
      TabIndex        =   0
      Text            =   "wss://echo.websocket.events/.ws"
      Top             =   225
      Width           =   3240
   End
   Begin Project1.Websocket ws 
      Height          =   465
      Left            =   6525
      Top             =   150
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   820
   End
   Begin VB.Line Line2 
      X1              =   8475
      X2              =   11100
      Y1              =   3300
      Y2              =   3300
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Real Time Bitcoin Price  (Coinbase Pro Demo)"
      Height          =   315
      Left            =   150
      TabIndex        =   20
      Top             =   6450
      Width           =   4440
   End
   Begin VB.Line Line1 
      Index           =   0
      X1              =   8250
      X2              =   8250
      Y1              =   7650
      Y2              =   150
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Sub Protocols:"
      Height          =   315
      Left            =   8475
      TabIndex        =   14
      Top             =   1800
      Width           =   1665
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Extra Headers:"
      Height          =   315
      Left            =   8475
      TabIndex        =   12
      Top             =   300
      Width           =   1665
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Status:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   150
      TabIndex        =   10
      Top             =   4200
      Width           =   1965
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Port:"
      Height          =   315
      Left            =   4950
      TabIndex        =   3
      Top             =   300
      Width           =   540
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Websocket Url:"
      Height          =   390
      Left            =   225
      TabIndex        =   2
      Top             =   300
      Width           =   1590
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00C0C0C0&
      BorderWidth     =   5
      Index           =   1
      X1              =   8250
      X2              =   8250
      Y1              =   7725
      Y2              =   150
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Websocket sample by lewis (dethbomb@hotmail.com)

'This project is intended to show the basics of how to use the websocket.
'error handling is omitted in order to keep the code more clear.
'added a btc ticker example using the coinbase pro websocket server

'see the included html help page for more info on how to use the websocket

'DISCLAIMER:
'THE SOFTWARE (AND SOURCE CODE) IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
'IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
'FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
'AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
'LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
'OUT OF OR IN CONNECTION WITH THE SOFTWARE OR SOURCE CODE, OR THE USE OR OTHER DEALINGS IN THE
'SOFTWARE OR SOURCE CODE.


Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" ( _
    ByVal hWnd As Long, ByVal lpOperation As String, ByVal lpFile As String, _
    ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Private Const SW_SHOWNORMAL As Long = 1
Private Const MAX_LIST_ITEMS As Long = 500


'flag to let onMessage know we are in demo mode
Dim BtcDemo As Boolean


'connect to the websocket server
Private Sub Command1_Click()

    Dim Headers As New Collection    'collection of extra headers
    Dim X As Long

    If Len(Text1) < 8 Then
        MsgBox "Please enter a valid websocket address!", vbCritical
        Exit Sub
    End If

    'if not disconnected, then disconnect
    If ws.readyState <> STATE_CLOSED Then
        Command2_Click    'disconnect
    End If

    'see if we need to add an additional header
    'the headers option in Connect() takes a collection of header strings
    'note: DO NOT append vbcrlf to the header line, the websocket control does any formatting
    'You can add multiple headers lines to the collection
    For X = 0 To Text4.Count - 1
        If Len(Text4(X).Text) Then
            Headers.Add Text4(X).Text
        End If
    Next X
    'this would also work
    'Headers.Add "Content-Type: application/json"
    'or
    'Headers.Add Text4(0).Text
    'Headers.Add Text4(1).Text


    'use compression?
    'If you plan on using compression at anytime during sends
    'you should set this before connecting so that the proper
    'extension is negotiated in the initial headers.
    'NOTE: VBWebsocket handles all compression and decompression internally
    ws.UseCompression = CBool(Check2.Value)


    'set chunk size for sending large data, default is 4kb, max 16kb recommended
    'only set this if you need to send larger data packets such as binary 1 gigabyte sends in one Msg or something
    'max is  2,147,483,647 (2.1 Gb), this should be in evenly divisble numbers (modulo) of 1024
    'Note: winsock frame sizes on older windows was 4kb on most windows 10 systems it is 16kb
    ws.ChunkSize = 4096

    'clear lists
    List1.Clear
    List2.Clear

    AddListItem List2, "Connecting to address " & ParseServerAddress(Text1) & " on port " & Text2

    'connect (address, port, protocols, extensions, headers)
    ws.Connect Text1, Text2, Text5, "", Headers

End Sub



'disconnect from the websocket server
Private Sub Command2_Click()

    If ws.readyState <> STATE_CLOSED Then
        ''close' is a VB reserved keyword so we use 'disconnect'
        ws.Disconnect
    End If

End Sub


'send chat/data to the websocket server
Private Sub Command3_Click()
    Dim Bytes() As Byte
    Dim aBinaryString As String

    If ws.readyState = STATE_OPEN Then

        If Len(Text3.Text) Then
            'send as text?
            If Check1.Value Then    'send as binary
                'convert unicode string to ansi byte array
                Bytes = StrConv(Text3, vbFromUnicode)

                'ws.Send Bytes

                'here is how to use the new feature to send a string as binary
                'note: The string must be binary, such as a string loaded from a file... not vb's utf16 encoded strings
                aBinaryString = Bytes
                ws.Send aBinaryString, True

            Else
                'default is text (aka string)
                'ws.Send Text3.Text
                 
                'here is how to use the new SendAdvanced() function, you could also use opText instead of 1
                 ws.SendAdvanced Text3.Text, 1, True, False, True, False, False, False
            End If

            AddListItem List1, "Me: " & Text3
            Text3 = ""
            
        End If

    Else
        MsgBox "VBWebsocket is NOT connected", vbCritical
    End If

End Sub

'start piesocket demo
Private Sub Command4_Click()

    Dim NewClient As Form
    
    'spawn at least 2 clients the first time
    Do
        Set NewClient = New frmPieSocket
        NewClient.Show , Me
    Loop While Forms.Count < 3

End Sub

'echo server demo
Private Sub Command5_Click()
    BtcDemo = False
    Text1 = "wss://echo.websocket.org"
    Text4(0) = ""
    Text4(1) = ""
    Text5 = ""
    Check2.Value = 0
    Check1.Value = 0
    MsgBox "All values for echo websocket demo server have been set. To try the demo please press connect.", vbInformation
End Sub


'start btc ticker
Private Sub Command6_Click()

    'already running
    If BtcDemo = True Then Exit Sub

    BtcDemo = True

    'Text1 = "wss://ws-feed.pro.coinbase.com/"
    Text1 = "wss://ws-feed.exchange.coinbase.com"
    
    'make sure all values are clear

    'no headers
    Text4(0) = ""
    Text4(1) = ""

    'no sub protocol
    Text5 = ""

    'no compression
    Check2.Value = 0

    'send as text
    Check1.Value = 0

    'hit the connect button
    Command1_Click

End Sub

'stop btc demo
Private Sub Command7_Click()

    BtcDemo = False

    List3.List(0) = "BTC SELL:"
    List3.List(1) = "BTC BUY:"

    'hit disconnect button
    Command2_Click

End Sub


'view the help file
Private Sub Command8_Click()

    OpenTarget App.Path & "\HELP.html"

End Sub

'visit forum post regarding vbwebsocket
Private Sub Command9_Click()

    OpenTarget "https://www.vbforums.com/showthread.php?892835-VB6-Visual-Basic-6-Client-Websocket-Control"

End Sub

'ping the server
Private Sub Command10_Click()
    If ws.readyState = STATE_OPEN Then
        AddListItem List1, "Me: [Ping]"
        ws.Ping "ping-" & Format$(Now, "hhnnss")
    End If
End Sub


'open the rfc for webwocket protocol
Private Sub Command11_Click()
    If Dir$(App.Path & "\rfc6455.txt") <> "" Then
        OpenTarget App.Path & "\rfc6455.txt"
    Else
        OpenTarget "https://rfc-editor.org"
    End If
End Sub


Private Sub OpenTarget(ByVal Target As String)
    ShellExecute Me.hWnd, "open", Target, vbNullString, vbNullString, SW_SHOWNORMAL
End Sub


Private Sub Form_Load()
    Text1.Text = "wss://echo.websocket.org"
    Text2.Text = "443"
    If List3.ListCount < 2 Then
        List3.Clear
        List3.AddItem "BTC SELL: --"
        List3.AddItem "BTC BUY:  --"
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim F As Form
    If ws.readyState <> STATE_CLOSED Then ws.ShutDown

    For Each F In Forms
        If Not (F Is Me) Then
            Unload F
        End If
    Next F
End Sub


'==================================================================
' misc GUI functions
'==================================================================

'set list1 tooltip to selected text
Private Sub List1_Click()

    If List1.ListIndex <> -1 Then
        List1.ToolTipText = List1.List(List1.ListIndex)
    End If

End Sub

'set list2 tooltip to selected text
Private Sub List2_Click()
    With List2
        If .ListIndex <> -1 Then
            .ToolTipText = .List(.ListIndex)
        End If
    End With
End Sub

'change port automatically depending on url
Private Sub Text1_Change()
    If Len(Text1) > 3 Then
        If Left$(Text1, 3) = "wss" Then
            Text2 = "443"
        ElseIf Left$(Text1, 2) = "ws" Then
            Text2 = "80"
        End If
    End If
End Sub


'if user hits enter key, send chat text
Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0  'eliminates the windows DING sound
        Command3_Click
    End If
End Sub

'add an item to the list and scroll
Private Sub AddListItem(lstBox As ListBox, ByVal newVal As String)
    ' Prevent ListBox 32k item overflow on high-volume feeds
    If lstBox.ListCount >= MAX_LIST_ITEMS Then
        lstBox.RemoveItem 0
    End If
    lstBox.AddItem newVal
    lstBox.ListIndex = lstBox.NewIndex
End Sub



'==================================================================
'websocket events
'==================================================================

'server has closed
Private Sub ws_OnClose(ByVal eCode As WebsocketStatus, ByVal Reason As String)
    AddListItem List2, "Disconnected (" & CStr(eCode) & "): " & Reason
End Sub

'websocket is connected
Private Sub ws_OnConnect(ByVal RemoteHost As String, ByVal RemoteIP As String, ByVal RemotePort As String)

    AddListItem List2, "Connected to " & RemoteHost & " (" & RemoteIP & "):" & RemotePort

    If Len(ws.Protocols) > 0 Then
        AddListItem List2, "Accepted Sub-Protocol: " & ws.Protocols
    End If

    If Len(ws.Extensions) > 0 Then
        AddListItem List2, "Accepted Extensions: " & ws.Extensions
    End If

    'if in btc demo mode then send subscribe request
    If BtcDemo Then
        ws.Send "{""type"":""subscribe"",""product_ids"":[""BTC-USD""],""channels"":[""ticker""]}"
    End If

End Sub

'websocket server error
Private Sub ws_onError(ByVal eCode As WebsocketStatus, ByVal Reason As String)
    'note: you can use ws.getstatuscodetext(ecode) for a status text which is usually similar or same as reason
    AddListItem List2, "Error! (" & CStr(eCode) & "): " & Reason
End Sub



Private Sub ws_OnMessage(ByVal Msg As Variant, ByVal OpCode As WebsocketOpCode)
    ' if coinbase stock ticker is active, display btc price
    If BtcDemo Then
        If InStr(Msg, """ticker""") Then
            ShowBtcPrice Msg
            Exit Sub
        End If
    End If

    'if coinbase demo not active proceed as normal
    Select Case OpCode

        Case opText     'normal text string
            AddListItem List1, "Server: " & Msg

        Case opBinary  'handle binary data
            If VarType(Msg) = (vbArray + vbByte) Then
                Dim Bytes() As Byte
                Bytes = Msg
                'do something with binary data
                AddListItem List1, "Server [Binary " & CStr(UBound(Bytes) + 1) & " bytes]: " & StrConv(Bytes, vbUnicode)
            Else
                'error, data type cannot be handled
                AddListItem List1, "Error: Unexpected binary payload type."
            End If

            If VarType(Msg) = vbArray + vbByte Then
                AddListItem List1, "Server: Binary data recieved"
            Else
                AddListItem List1, "Error, invalid data type received."
            End If

        Case 3 To 7, 11 To 15
            AddListItem List1, "Extension opCode and data received. ( " & CStr(OpCode) & " )"
            'Msg is the raw untouched data (byte array) from the web server, not uncompressed or unencoded

    End Select


End Sub

'server has answered ping
Private Sub ws_OnPong(ByVal IncludedMsg As String)
    AddListItem List1, "Server: [Pong]" & IIf(Len(IncludedMsg) > 0, " (" & IncludedMsg & ")", "")
End Sub


'NEW EVENT: the remote server is redirecting our connection
Private Sub ws_OnReConnect(ByVal newURI As String)
    Text1 = newURI
    AddListItem List2, "The server is redirecting the connection to " & newURI
End Sub


'====================================================================
'helper functions
'====================================================================

'display the BTC price for coinbase demo
Sub ShowBtcPrice(ByVal strData As String)
    '    "type":"ticker",
    '    "trade_id":20153558,
    '    "sequence":3262786978,
    '    "time":"2017-09-02T17:05:49.250000Z",
    '    "product_id":"BTC-USD",
    '    "price":"4388.01000000",
    '    "side":"buy", // Taker side
    '    "last_size":"0.03000000",
    '    "best_bid":"4388",
    '    "best_ask":"4388.01"

    Dim Price As String
    Dim Side As String

    Price = ExtractJsonString(strData, "price")
    Side = ExtractJsonString(strData, "side")

    If Len(Price) > 0 Then
        If StrComp(Side, "buy", vbTextCompare) = 0 Then
            List3.List(1) = "BTC BUY:  $" & Price
        Else
            List3.List(0) = "BTC SELL: $" & Price
        End If
    End If

End Sub


Private Function ExtractJsonString(ByVal Json As String, ByVal Key As String) As String
    Dim KeyPos As Long, ValStart As Long, ValEnd As Long
    Dim Token As String

    Token = """" & Key & """:"
    KeyPos = InStr(1, Json, Token, vbBinaryCompare)
    If KeyPos = 0 Then Exit Function

    ValStart = InStr(KeyPos + Len(Token), Json, """", vbBinaryCompare)
    If ValStart = 0 Then Exit Function
    ValStart = ValStart + 1

    ValEnd = InStr(ValStart, Json, """", vbBinaryCompare)
    If ValEnd > ValStart Then
        ExtractJsonString = Mid$(Json, ValStart, ValEnd - ValStart)
    End If
End Function


'parse server address from server URL
Function ParseServerAddress(ByVal sUri As String) As String

    Dim lPos As Long
    Dim lEnd As Long

    lPos = InStr(sUri, "//")
    If lPos Then
        lPos = lPos + 2
        lEnd = InStr(lPos, sUri, "/")
        If lEnd = 0 Then
            lEnd = Len(sUri)
        End If
        ParseServerAddress = Mid$(sUri, lPos, lEnd - lPos)
        'check for port and remove
        lPos = InStr(ParseServerAddress, ":")
        If lPos Then
            ParseServerAddress = Left$(ParseServerAddress, lPos - 1)
        End If
    End If

End Function




