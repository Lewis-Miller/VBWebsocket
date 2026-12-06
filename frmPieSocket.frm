VERSION 5.00
Begin VB.Form frmPieSocket 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "PieSocket Demo"
   ClientHeight    =   4035
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9165
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4035
   ScaleWidth      =   9165
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer Timer1 
      Interval        =   59000
      Left            =   6825
      Top             =   75
   End
   Begin VB.ListBox List2 
      Height          =   3180
      Left            =   75
      TabIndex        =   5
      Top             =   600
      Width           =   1665
   End
   Begin VB.ListBox List1 
      Height          =   2595
      Left            =   1800
      TabIndex        =   2
      Top             =   600
      Width           =   7140
   End
   Begin VB.TextBox Text3 
      Height          =   465
      Left            =   1800
      TabIndex        =   1
      Text            =   "Hello World"
      Top             =   3300
      Width           =   5865
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Send"
      Height          =   540
      Left            =   7875
      TabIndex        =   0
      Top             =   3300
      Width           =   1065
   End
   Begin Project1.Websocket PieSocket 
      Height          =   465
      Left            =   7425
      Top             =   75
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   820
   End
   Begin VB.Label Label2 
      Caption         =   "Users:"
      Height          =   315
      Left            =   75
      TabIndex        =   6
      Top             =   300
      Width           =   1140
   End
   Begin VB.Label lblName 
      Caption         =   "Chatter"
      Height          =   315
      Left            =   2400
      TabIndex        =   4
      Top             =   300
      Width           =   2640
   End
   Begin VB.Label Label1 
      Caption         =   "Name:"
      Height          =   315
      Left            =   1800
      TabIndex        =   3
      Top             =   300
      Width           =   615
   End
End
Attribute VB_Name = "frmPieSocket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Default keyless endpoint (echoes JSON messages back so chat/presence works immediately).
' If you have a PieSocket v3 cluster URL, paste it here:
' e.g., "wss://https://piesocket.com"
Private Const DEMO_WS_URL As String = "wss://echo.websocket.org"

Private Sub Form_Load()
    Dim Headers As New Collection

    Randomize Timer

    Headers.Add "Content-Type: application/json"
    Headers.Add "Origin: http://localhost"

    AddListItem "Connecting to chat server..."
    PieSocket.Connect DEMO_WS_URL, "443", , , Headers
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim StartTick As Long

    Timer1.Enabled = False

    If PieSocket.readyState = STATE_OPEN Then
        PieSocket.Send "{""event"":""member_leaving"",""sender"":""" & EscapeJson(lblName.Caption) & """}"
        PieSocket.Disconnect

        ' Wait up to 750ms for graceful close, then force shutdown so the app never hangs
        StartTick = timeGetTime
        Do While PieSocket.readyState <> STATE_CLOSED
            DoEvents
            If (timeGetTime - StartTick) > 750 Then
                PieSocket.ShutDown
                Exit Do
            End If
        Loop
    ElseIf PieSocket.readyState <> STATE_CLOSED Then
        PieSocket.ShutDown
    End If
End Sub

Private Sub Command3_Click()
    Dim CleanText As String
    CleanText = Trim$(Text3.Text)

    If Len(CleanText) = 0 Then Exit Sub

    If PieSocket.readyState = STATE_OPEN Then
        PieSocket.Send "{""event"":""new_message"",""sender"":""" & EscapeJson(lblName.Caption) & """,""text"":""" & EscapeJson(CleanText) & """}"
        Text3.Text = ""
    Else
        AddListItem "Cannot send: Not connected."
    End If
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Command3_Click
    End If
End Sub

Private Sub Timer1_Timer()
    If PieSocket.readyState = STATE_OPEN Then
        PieSocket.Ping "keepalive"
    End If
End Sub

'===========================================================
' WebSocket Events
'===========================================================

Private Sub PieSocket_OnConnect(ByVal RemoteHost As String, ByVal RemoteIP As String, ByVal RemotePort As String)
    lblName.Caption = "Chatter_" & CStr(RandomNumber(1111, 9999))
    Me.Caption = "WebSocket Chat Demo - " & lblName.Caption

    AddListItem "Connected to " & RemoteHost & " as " & lblName.Caption
    AddUserToList lblName.Caption

    PieSocket.Send "{""event"":""new_joining"",""sender"":""" & EscapeJson(lblName.Caption) & """}"
End Sub

Private Sub PieSocket_OnMessage(ByVal Msg As Variant, ByVal OpCode As WebsocketOpCode)
    Dim sMsg As String
    Dim EvtName As String
    Dim SenderName As String
    Dim ChatText As String

    If OpCode <> opText Then Exit Sub
    sMsg = CStr(Msg)

    ' Ignore echo server greeting banners
    If InStr(1, sMsg, """event"":", vbBinaryCompare) = 0 Then
        AddListItem "[Server]: " & sMsg
        Exit Sub
    End If

    EvtName = ExtractJsonString(sMsg, "event")
    SenderName = ExtractJsonString(sMsg, "sender")

    Select Case EvtName
        Case "new_joining"
            If Len(SenderName) > 0 Then
                AddUserToList SenderName
                AddListItem "* " & SenderName & " joined the channel"
            End If

        Case "member_leaving"
            If Len(SenderName) > 0 Then
                RemoveUserFromList SenderName
                AddListItem "* " & SenderName & " left the channel"
            End If

        Case "new_message"
            ChatText = ExtractJsonString(sMsg, "text")
            If Len(SenderName) > 0 Then AddUserToList SenderName
            AddListItem SenderName & ": " & ChatText

        Case "system:member_joined"
            AddListItem "* Somebody new joined the channel"

        Case "system:member_left"
            AddListItem "* Somebody left the channel"

        Case Else
            AddListItem sMsg
    End Select
End Sub

Private Sub PieSocket_OnPong(ByVal IncludedMsg As String)
    AddListItem "[Pong]" & IIf(Len(IncludedMsg) > 0, " (" & IncludedMsg & ")", "")
End Sub

Private Sub PieSocket_OnClose(ByVal eCode As WebsocketStatus, ByVal Reason As String)
    AddListItem "Disconnected (" & CStr(eCode) & "): " & Reason
End Sub

Private Sub PieSocket_OnError(ByVal eCode As WebsocketStatus, ByVal Reason As String)
    AddListItem "Error (" & CStr(eCode) & "): " & Reason
End Sub

'===========================================================
' Helpers
'===========================================================

Private Sub AddUserToList(ByVal UserName As String)
    Dim i As Long
    For i = 0 To List2.ListCount - 1
        If StrComp(List2.List(i), UserName, vbTextCompare) = 0 Then Exit Sub
    Next i
    List2.AddItem UserName
End Sub

Private Sub RemoveUserFromList(ByVal UserName As String)
    Dim i As Long
    ' Iterate backwards so removing items never shifts remaining indices
    For i = List2.ListCount - 1 To 0 Step -1
        If StrComp(List2.List(i), UserName, vbTextCompare) = 0 Then
            List2.RemoveItem i
        End If
    Next i
End Sub

Private Sub AddListItem(ByVal newVal As String)
    If List1.ListCount >= 500 Then List1.RemoveItem 0
    List1.AddItem newVal
    List1.ListIndex = List1.NewIndex
End Sub

Private Function EscapeJson(ByVal Text As String) As String
    Dim S As String
    S = Replace$(Text, "\", "\\")
    S = Replace$(S, """", "\""")
    S = Replace$(S, vbCrLf, "\n")
    S = Replace$(S, vbCr, "\n")
    S = Replace$(S, vbLf, "\n")
    EscapeJson = S
End Function

Private Function ExtractJsonString(ByVal Json As String, ByVal Key As String) As String
    Dim KeyPos As Long, ValStart As Long, ValEnd As Long
    Dim Token As String

    Token = """" & Key & """:"
    KeyPos = InStr(1, Json, Token, vbBinaryCompare)
    If KeyPos = 0 Then Exit Function

    ValStart = InStr(KeyPos + Len(Token), Json, """", vbBinaryCompare)
    If ValStart = 0 Then Exit Function
    ValStart = ValStart + 1

    ValEnd = ValStart
    Do While ValEnd <= Len(Json)
        ValEnd = InStr(ValEnd, Json, """", vbBinaryCompare)
        If ValEnd = 0 Then Exit Function
        ' Skip escaped quotes (\")
        If Mid$(Json, ValEnd - 1, 1) <> "\" Then Exit Do
        ValEnd = ValEnd + 1
    Loop

    If ValEnd > ValStart Then
        ExtractJsonString = Replace$(Mid$(Json, ValStart, ValEnd - ValStart), "\""", """")
    End If
End Function

