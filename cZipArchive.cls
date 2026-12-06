VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cZipArchive"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' cZipArchive (c) 2017-2025 by wqweto@gmail.com
'
' A single-class pure VB6 library for zip archives management
' Stripped to raw Deflate/Inflate essentials for VBWebsocket
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const MODULE_NAME As String = "cZipArchive"

'=========================================================================
' API
'=========================================================================

Private Const MEM_COMMIT                    As Long = &H1000
Private Const PAGE_EXECUTE_READWRITE        As Long = &H40

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flAllocationType As Long, ByVal flProtect As Long) As Long
Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleW" (ByVal lpModuleName As Long) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcW" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, Optional ByVal Msg As Long, Optional ByVal wParam As Long, Optional ByVal lParam As Long) As Long
Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal pv As Long)
Private Declare Function GetEnvironmentVariable Lib "kernel32" Alias "GetEnvironmentVariableW" (ByVal lpName As Long, ByVal lpBuffer As Long, ByVal nSize As Long) As Long
Private Declare Function SetEnvironmentVariable Lib "kernel32" Alias "SetEnvironmentVariableW" (ByVal lpName As Long, ByVal lpValue As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const ERR_INIT_COMPRESSOR   As String = "Cannot init deflate compressor"
Private Const ERR_COMPRESSING       As String = "Error compressing"
Private Const ERR_INIT_DECOMPRESSOR As String = "Cannot init inflate decompressor"
Private Const ERR_DECOMPRESSING     As String = "Error decompressing"
Private Const STR_THUNK_OFFSETS     As String = "592|656|704|784|800|912|0|288|368|416|0|0|0|6896|7264|6640|7244"
Private Const STR_THUNK_BUILDDATE   As String = "12.1.2018 17:15:52"

Private m_uRtbl                 As ZipRelocTableType
Private m_sLastError            As String
Private m_baBuffer()            As Byte
Private m_lBuffIdx              As Long

Private Type ZipRelocTableType
    CompressInit        As Long
    CompressCleanup     As Long
    CompressBlock       As Long
    DecompressInit      As Long
    DecompressCleanup   As Long
    DecompressBlock     As Long
    CalcCrc32           As Long
    MemNonce            As Long
    MemXor              As Long
    ZipCrypt            As Long
    MallocImpl          As Long
    ReallocImpl         As Long
    FreeImpl            As Long
    LenCodes            As Long
    DistCodes           As Long
    MirrorBytes         As Long
    LenLenMap           As Long
    Crc32Table          As Long
End Type

Private Type ZipBuffersType
    InBlock             As Long
    InLen               As Long
    OutBlock            As Long
    OutLen              As Long
    Final               As Long
    Greedy              As Long
    MaxMatch            As Long
    NiceLen             As Long
End Type

Private Enum ZipRelocationIndexesEnum
    zipRelCompressInit = 0
    zipRelCompressCleanup
    zipRelCompressBlock
    zipRelDecompressInit
    zipRelDecompressCleanup
    zipRelDecompressBlock
    zipRelCalcCrc32
    zipRelMemNonce
    zipRelMemXor
    zipRelZipCrypt
    zipRelMallocImpl
    zipRelReallocImpl
    zipRelFreeImpl
    zipRelLenCodes
    zipRelDistCodes
    zipRelMirrorBytes
    zipRelLenLenMap
End Enum

'=========================================================================
' Properties
'=========================================================================

Public Property Get SemVersion() As String
    SemVersion = "0.3.2"
End Property

Public Property Get ThunkBuildDate() As String
    ThunkBuildDate = STR_THUNK_BUILDDATE
End Property

Public Property Get LastError() As String
    LastError = m_sLastError
End Property

Public Property Let LastError(sValue As String)
    m_sLastError = sValue
End Property

'=========================================================================
' Methods
'=========================================================================

Public Function Inflate(baBuffer() As Byte, baOutput() As Byte) As Boolean
    Const FUNC_NAME     As String = "Inflate"
    Dim hCtx            As Long
    Dim lOutputPtr      As Long
    Dim lOutputSize     As Long
    Dim lInputSize      As Long

    On Error GoTo EH
    lInputSize = UBound(baBuffer) - LBound(baBuffer) + 1
    hCtx = InflateInit()
    If Not InflateBlob(hCtx, VarPtr(baBuffer(LBound(baBuffer))), lInputSize, lOutputPtr, lOutputSize) Then
        GoTo QH
    End If
    If lOutputSize > 0 Then
        ReDim baOutput(0 To lOutputSize - 1) As Byte
        Call CopyMemory(baOutput(0), ByVal lOutputPtr, lOutputSize)
    Else
        Erase baOutput
    End If
    '--- success
    Inflate = True
QH:
    On Error Resume Next
    If lOutputPtr <> 0 Then
        Call CoTaskMemFree(lOutputPtr)
    End If
    If hCtx <> 0 Then
        InflateEnd hCtx
    End If
    Exit Function
EH:
    pvSetError MODULE_NAME & "." & FUNC_NAME & vbCrLf & Err.Source, Err.Description
    Resume QH
End Function

Public Function InflateInit() As Long
    InflateInit = CallWindowProc(m_uRtbl.DecompressInit, VarPtr(m_uRtbl))
    If InflateInit = 0 Then
        Err.Raise vbObjectError, , ERR_INIT_DECOMPRESSOR
    End If
End Function

Public Function InflateBlob(ByVal hCtx As Long, ByVal lInputPtr As Long, ByVal lInputSize As Long, lOutputPtr As Long, lOutputSize As Long) As Boolean
    Const FUNC_NAME     As String = "InflateBlob"
    Dim uBuf            As ZipBuffersType
    Dim lResult         As Long

    On Error GoTo EH
    uBuf.InBlock = lInputPtr
    uBuf.InLen = lInputSize
    lResult = CallWindowProc(m_uRtbl.DecompressBlock, hCtx, VarPtr(uBuf))
    If lResult = 0 Or uBuf.OutBlock = 0 Then
        Err.Raise vbObjectError, , ERR_DECOMPRESSING
    End If
    '--- commit
    lOutputPtr = uBuf.OutBlock
    lOutputSize = uBuf.OutLen
    uBuf.OutBlock = 0
    '--- success
    InflateBlob = True
QH:
    On Error Resume Next
    If uBuf.OutBlock <> 0 Then
        Call CoTaskMemFree(uBuf.OutBlock)
        uBuf.OutBlock = 0
    End If
    Exit Function
EH:
    pvSetError MODULE_NAME & "." & FUNC_NAME & vbCrLf & Err.Source, Err.Description
    Resume QH
End Function

Public Sub InflateEnd(ByVal hCtx As Long)
    If hCtx <> 0 Then
        Call CallWindowProc(m_uRtbl.DecompressCleanup, hCtx)
    End If
End Sub

Public Function Deflate(baBuffer() As Byte, baOutput() As Byte, Optional ByVal Level As Long = 6) As Boolean
    Const FUNC_NAME     As String = "Deflate"
    Dim hCtx            As Long
    Dim lOutputPtr      As Long
    Dim lOutputSize     As Long
    Dim lInputSize      As Long

    On Error GoTo EH
    lInputSize = UBound(baBuffer) - LBound(baBuffer) + 1
    hCtx = DeflateInit()
    If Not DeflateBlob(hCtx, VarPtr(baBuffer(LBound(baBuffer))), lInputSize, lOutputPtr, lOutputSize, Level, True) Then
        GoTo QH
    End If
    If lOutputSize > 0 Then
        ReDim baOutput(0 To lOutputSize - 1) As Byte
        Call CopyMemory(baOutput(0), ByVal lOutputPtr, lOutputSize)
    Else
        Erase baOutput
    End If
    '--- success
    Deflate = True
QH:
    On Error Resume Next
    If lOutputPtr <> 0 Then
        Call CoTaskMemFree(lOutputPtr)
    End If
    If hCtx <> 0 Then
        DeflateEnd hCtx
    End If
    Exit Function
EH:
    pvSetError MODULE_NAME & "." & FUNC_NAME & vbCrLf & Err.Source, Err.Description
    Resume QH
End Function

Public Function DeflateInit() As Long
    DeflateInit = CallWindowProc(m_uRtbl.CompressInit, VarPtr(m_uRtbl))
    If DeflateInit = 0 Then
        Err.Raise vbObjectError, , ERR_INIT_COMPRESSOR
    End If
End Function

Public Function DeflateBlob(ByVal hCtx As Long, ByVal lInputPtr As Long, ByVal lInputSize As Long, lOutputPtr As Long, lOutputSize As Long, Optional ByVal Level As Long = 6, Optional ByVal Final As Boolean) As Boolean
    Const FUNC_NAME     As String = "DeflateBlob"
    Dim uBuf            As ZipBuffersType
    Dim lResult         As Long

    On Error GoTo EH
    uBuf.Greedy = (Level <= 4)
    uBuf.MaxMatch = At(Array(0, 2, 6, 12, 24, 8, 16, 32, 64, 1000), Level)
    uBuf.NiceLen = At(Array(0, 8, 10, 14, 24, 30, 65, 130, 200, 32768), Level)
    uBuf.InBlock = lInputPtr
    uBuf.InLen = lInputSize
    uBuf.Final = -Final
    lResult = CallWindowProc(m_uRtbl.CompressBlock, hCtx, VarPtr(uBuf))
    If lResult = 0 Or uBuf.OutBlock = 0 Then
        Err.Raise vbObjectError, , ERR_COMPRESSING
    End If
    '--- commit
    lOutputPtr = uBuf.OutBlock
    lOutputSize = uBuf.OutLen
    uBuf.OutBlock = 0
    '--- success
    DeflateBlob = True
QH:
    On Error Resume Next
    If uBuf.OutBlock <> 0 Then
        Call CoTaskMemFree(uBuf.OutBlock)
        uBuf.OutBlock = 0
    End If
    Exit Function
EH:
    pvSetError MODULE_NAME & "." & FUNC_NAME & vbCrLf & Err.Source, Err.Description
    Resume QH
End Function

Public Sub DeflateEnd(ByVal hCtx As Long)
    If hCtx <> 0 Then
        Call CallWindowProc(m_uRtbl.CompressCleanup, hCtx)
    End If
End Sub

'= common ================================================================

Private Function pvSetError(Optional Source As String, Optional Description As String) As Boolean
    If StrPtr(Source) = 0 And StrPtr(Description) = 0 Then
        m_sLastError = vbNullString
    Else
        m_sLastError = Description
    End If
End Function

Private Function At(vArray As Variant, ByVal lIdx As Long) As Variant
    On Error GoTo QH
    At = vArray(lIdx)
QH:
End Function

'= zlib thunks ===========================================================

Private Function pvInitRelocTable(uRtbl As ZipRelocTableType) As Long
    Dim lpThunk         As Long
    Dim vSplit          As Variant

    lpThunk = pvGetThunkAddress()
    vSplit = Split(STR_THUNK_OFFSETS, "|")
    With uRtbl
        .CompressInit = lpThunk + vSplit(zipRelCompressInit)
        .CompressCleanup = lpThunk + vSplit(zipRelCompressCleanup)
        .CompressBlock = lpThunk + vSplit(zipRelCompressBlock)
        .DecompressInit = lpThunk + vSplit(zipRelDecompressInit)
        .DecompressCleanup = lpThunk + vSplit(zipRelDecompressCleanup)
        .DecompressBlock = lpThunk + vSplit(zipRelDecompressBlock)
        .CalcCrc32 = lpThunk + vSplit(zipRelCalcCrc32)
        .MemNonce = lpThunk + vSplit(zipRelMemNonce)
        .MemXor = lpThunk + vSplit(zipRelMemXor)
        .ZipCrypt = lpThunk + vSplit(zipRelZipCrypt)
        .MallocImpl = GetProcAddress(GetModuleHandle(StrPtr("ole32")), "CoTaskMemAlloc")
        .ReallocImpl = GetProcAddress(GetModuleHandle(StrPtr("ole32")), "CoTaskMemRealloc")
        .FreeImpl = GetProcAddress(GetModuleHandle(StrPtr("ole32")), "CoTaskMemFree")
        .LenCodes = lpThunk + vSplit(zipRelLenCodes)
        .DistCodes = lpThunk + vSplit(zipRelDistCodes)
        .MirrorBytes = lpThunk + vSplit(zipRelMirrorBytes)
        .LenLenMap = lpThunk + vSplit(zipRelLenLenMap)
        .Crc32Table = pvGetCrc32Table()
    End With
End Function

Private Function pvGetThunkAddress() As Long
    Static lpThunk      As Long
    Dim baThunk()       As Byte
    Dim sBuffer         As String

    If lpThunk = 0 Then
        sBuffer = String$(50, 0)
        Call GetEnvironmentVariable(StrPtr("_ZIP_THUNK_" & GetCurrentProcessId() & "_" & STR_THUNK_BUILDDATE), StrPtr(sBuffer), Len(sBuffer) - 1)
        lpThunk = Val(sBuffer)
        If lpThunk = 0 Then
            pvGetThunkData baThunk
            lpThunk = VirtualAlloc(0, UBound(baThunk) + 1, MEM_COMMIT, PAGE_EXECUTE_READWRITE)
            Call CopyMemory(ByVal lpThunk, baThunk(0), UBound(baThunk) + 1)
            Call SetEnvironmentVariable(StrPtr("_ZIP_THUNK_" & GetCurrentProcessId() & "_" & STR_THUNK_BUILDDATE), StrPtr(lpThunk))
        End If
    End If
    pvGetThunkAddress = lpThunk
End Function

Private Function pvGetCrc32Table() As Long
    Static aTable()     As Long
    Static bIsInit      As Boolean
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim lReminder       As Long
    Dim lValue          As Long

    If Not bIsInit Then
        '--- table mem allocated: 4KB
        ReDim aTable(0 To &H3FF) As Long
        For lIdx = 0 To &H3FF
            If lIdx < &H100 Then
                lReminder = 0
                lValue = lIdx
            Else
                lReminder = aTable(lIdx - &H100)
                lValue = 0
            End If
            For lJdx = 1 To 8
                If ((lReminder Xor lValue) And 1) <> 0 Then
                    lReminder = (lReminder And &HFFFFFFFE) \ 2 And &H7FFFFFFF Xor &HEDB88320
                Else
                    lReminder = (lReminder And &HFFFFFFFE) \ 2 And &H7FFFFFFF
                End If
                lValue = (lValue And &HFFFFFFFE) \ 2 And &H7FFFFFFF
            Next
            aTable(lIdx) = lReminder
        Next
        bIsInit = True
    End If
    pvGetCrc32Table = VarPtr(aTable(0))
End Function

Private Sub pvAppendBuffer(ByVal a01 As Long, ByVal a02 As Long, ByVal a03 As Long, ByVal a04 As Long, ByVal a05 As Long, ByVal a06 As Long, ByVal a07 As Long, ByVal a08 As Long, ByVal a09 As Long, ByVal a10 As Long, ByVal a11 As Long, ByVal a12 As Long, ByVal a13 As Long, ByVal a14 As Long, ByVal a15 As Long, ByVal a16 As Long, ByVal a17 As Long, ByVal a18 As Long, ByVal a19 As Long, ByVal a20 As Long, ByVal a21 As Long, ByVal a22 As Long, ByVal a23 As Long, ByVal a24 As Long, ByVal a25 As Long, ByVal a26 As Long, ByVal a27 As Long, ByVal a28 As Long, ByVal a29 As Long, ByVal a30 As Long, ByVal a31 As Long, ByVal a32 As Long)
    #If a01 And a02 And a03 And a04 And a05 And a06 And a07 And a08 And a09 And a10 And a11 And a12 And a13 And a14 And a15 And a16 And a17 And a18 And a19 And a20 And a21 And a22 And a23 And a24 And a25 And a26 And a27 And a28 And a29 And a30 And a31 And a32 Then '--- touch args
    #End If
    Call CopyMemory(m_baBuffer(m_lBuffIdx), a01, 4 * 32)
    m_lBuffIdx = m_lBuffIdx + 4 * 32
End Sub

Private Sub pvGetThunkData(baBuffer() As Byte)
    ReDim m_baBuffer(0 To 7680 - 1) As Byte
    m_lBuffIdx = 0
    '--- begin thunk data
    pvAppendBuffer &H24448B51, &H5C8B5308, &H8B551024, &H5618246C, &H44788B57, &H448BEB03, &H6C892424, &H8B1024, &H7403C3F6, &H74DD3B1C, &H13B60F14, &HC8B60F43, &HE8C1D133, &H97043308, &H7503C3F6, &H245C89E8, &HC7D58B1C, &H182444, &H2B000000, &HFCE283D3, &H831A0C8D, &HEAC103C2, &H1BCB3B02, &H23D1F7C9, &H244C89CA, &H8B797420, &H24A48DE9, &H0&, &HCB8B1B8B, &HF08E9C1, &HC88BF1B6, &HF08E9C1
    pvAppendBuffer &HF133C9B6, &HE9C1CB8B, &HD1B60F10, &HE9C1C88B, &HB7B48B10, &H800&, &H33C9B60F, &HC1C88BD1, &HB43318E9, &H40097, &HC1D38B00, &HD13318EA, &HFC8B60F, &H5C8BC3B6, &HC8331C24, &H3304C383, &H5C899734, &HB4331C24, &HC008F, &H244C8B00, &H41C68B18, &H18244C89, &H9475CD3B, &H10246C8B, &HF633CD8B, &HEB3BCB2B, &HD5F7ED1B, &H1674E923, &H8D13B60F, &HB60F015B, &HD13346C8, &H3308E8C1
    pvAppendBuffer &HF53B9704, &H4C8BEA75, &H5E5F2424, &H5B01895D, &H10C259, &HCCCCCCCC, &HCCCCCCCC, &HCCCCCCCC, &H24748B56, &H7EF68510, &H24548B35, &H448B4E0C, &HEEC10824, &H2834604, &H750A8B01, &H442FF03, &H4A8B0889, &H4488904, &H840C7, &HC7000000, &HC40&, &HC0830000, &H1EE8310, &HC25ED875, &HCCCC0010, &HCCCCCCCC, &HCCCCCCCC, &HCCCCCCCC, &HC24548B, &H1A74D285, &H824448B, &H24748B56
    pvAppendBuffer &H8AF02B08, &H408D060C, &HFF483001, &H7501EA83, &H10C25EF2, &HCCCCCC00, &HCCCCCCCC, &HCCCCCCCC, &HC247C83, &H24448B00, &HC488B04, &H4244C89, &H8E8E0F, &H55530000, &H24748B56, &H7C8B5714, &HEF8B2024, &H8301E583, &H9B8D02E7, &H0&, &HED851E8A, &H488B1574, &H2C98308, &HF283D18B, &HD1AF0F01, &H3208EAC1, &H851688D3, &H8A0274FF, &H10B60F1E, &HCBB60F46, &H14245C8B, &H88BD133
    pvAppendBuffer &H8B08E9C1, &H588B9314, &HFD13308, &H4803CAB6, &H5C96904, &H89080884, &HD3B60F10, &H4108EBC1, &HF044889, &H330748B6, &H244C8BD1, &H911C3314, &H1C244C8B, &H8588949, &H1C244C89, &H907FC985, &H5B5D5E5F, &HCC0010C2, &HCCCCCCCC, &HCCCCCCCC, &H24748B56, &HC6A5708, &HFF28468B, &H57F88BD0, &H9E83789, &H8B000009, &H146A284E, &H40C7D1FF, &H10&, &HC40C700, &H0&, &H8B084789
    pvAppendBuffer &HC25E5FC7, &HCCCC0010, &HCCCCCCCC, &HCCCCCCCC, &H24748B56, &H3E8B5708, &H8B0876FF, &HD0FF3047, &H8B0476FF, &HD0FF3047, &H5630478B, &H5E5FD0FF, &HCC0010C2, &HCCCCCCCC, &HCCCCCCCC, &HCCCCCCCC, &HC24448B, &H24748B56, &H7C8B570C, &HC0850C24, &HFF500D74, &H36FF0476, &H21E837FF, &HFFFFFFFD, &H468D1C76, &H1876FF0C, &HFF1476FF, &H8D501076, &HFF500846, &H36FF0476, &H922E857, &H5E5F0000
    pvAppendBuffer &HCC0010C2, &HCCCCCCCC, &HCCCCCCCC, &HCCCCCCCC, &H42474FF, &HFE7E8, &H10C200, &HCCCCCCCC, &H24748B56, &HC4E8B08, &H570C468D, &HC9853E8B, &H4E3B0C74, &H50077404, &H1182E856, &H4E8B0000, &H10468D10, &HC74C985, &H74084E3B, &HE8565007, &H116C&, &H147E83, &H7414468D, &HE8565007, &H115C&, &H5004468D, &H1152E856, &H468D0000, &HE8565008, &H1148&, &H5630478B, &H5E5FD0FF
    pvAppendBuffer &HCC0010C2, &HCCCCCCCC, &HCCCCCCCC, &HCCCCCCCC, &H824448B, &H6C8B5553, &H57560C24, &H530C588D, &H5708788D, &HFF0470FF, &H21E85530, &H8B000009, &H8B1C244C, &H74C985F0, &H74F68518, &H85078B14, &H510C74C0, &HFF5033FF, &H31E80075, &H8BFFFFFC, &H5D5E5FC6, &H10C25B, &HCCCCCCCC, &HCCCCCCCC, &H24748B56, &HFFCA8308, &H8004868B, &HB70F0004, &H8D02C64C, &H3B66C604, &HF0974CA, &H8966C1BF
    pvAppendBuffer &H10EBC614, &H8304408B, &H874FFF8, &H46948966, &H48008, &H8004868B, &H4C8B0004, &H4C891024, &H868B04C6, &H48004, &HC6548966, &H4E148D02, &H80048E8B, &HB70F0004, &H4800882, &H4896600, &H4868BCE, &HF000480, &HFC60CBF, &H8966C0B7, &H4800882, &HFFF98300, &H8B660C74, &H4800486, &H44896600, &H8E8B02CE, &H48004, &HC24448A, &HE8488, &H8B000400, &H4800486, &HFF254000
    pvAppendBuffer &H8900007F, &H4800486, &HCC25E00, &HCCCCCC00, &H530CEC83, &H246C8B55, &H8B575620, &H3320247C, &H47F8BF6, &H18247C89, &H800CB739, &H8E0F0006, &HE2&, &H800C8F8B, &HC18B0006, &HC503C62B, &HF04F883, &H9C8C&, &H24548B00, &H7DF13B24, &H84B60F0A, &H680083E, &H8B08EB00, &HFC12BC6, &H8D1004B6, &H4488025E, &H438D1424, &H7DC13BFF, &H84B60F0A, &H680093E, &H8B09EB00, &HFC12BC6
    pvAppendBuffer &H11044B6, &H15244488, &HA7DD93B, &H3E84B60F, &H6800A, &HC68B09EB, &HB60FC12B, &H88021044, &H8D162444, &HC13B0143, &HB60F0A7D, &H800B3E84, &H9EB0006, &HC12BC68B, &H1044B60F, &H24448803, &H24448B17, &HBDC86914, &HC11E35A7, &H505110E9, &HFE8AE857, &H3B46FFFF, &H6800CB7, &H518C0F00, &HEBFFFFFF, &H3BCE8B31, &H6800CB7, &H8D277D00, &H6800897, &H8D09EB00, &H24A4&, &HFF8B0000
    pvAppendBuffer &H80F848A, &H8D000680, &H42880152, &H8F3B41FF, &H6800C, &HB729EA7C, &H6800C, &H8E0FED85, &H1F5&, &HA48D0AEB, &H24&, &H498D00, &H24245C8B, &HF04FD83, &H1598C, &H878B00, &H33000400, &H8789ED, &H69000480, &H35A7BD03, &H10E8C11E, &H4794BF0F, &H48008, &HFFFFA83, &H13184, &H48F8B00, &H8B000480, &HBEC12BC2, &H8000&, &H7FFF25, &H2BF02B00, &HFFE181CE
    pvAppendBuffer &H8B00007F, &H3984&, &H33B0004, &HB4890E75, &H68010AF, &H6C3B4500, &H97D2C24, &HD714BF0F, &H75FFFA83, &HFED85C0, &HE98E&, &H24448B00, &H24443928, &H89067E30, &HEB302444, &H24448B04, &H4BE30, &HC63B0000, &H9B8D717E, &H0&, &H331E048A, &H88DB33C9, &H85132444, &H90587EED, &H108F948B, &H8B000680, &H79C22BC6, &H4878B18, &H2B000480, &H25C603C2, &H7FFF&, &H38848A
    pvAppendBuffer &HEB000400, &H247C8B0B, &H38048A24, &H18247C8B, &H13244438, &H94890875, &H680109F, &H3B414300, &H83BD7CCD, &HF7E01FB, &H3024448B, &H8BEB8B46, &H3B24245C, &H8B997CF0, &H8B24245C, &H3B28246C, &H8B3D7DF5, &H6801097, &H2BCE8B00, &H1A2C8DCA, &H1879C985, &H8004878B, &HC22B0004, &HFF25C603, &H8A00007F, &H3884&, &H3EB0004, &H3819048A, &H8752904, &H743B4146, &HD47C2824, &H28246C8B
    pvAppendBuffer &H10B7FF56, &HFF000680, &HE8282474, &HEA0&, &H7D7EF685, &H4C8B38EB, &H38A2024, &H118B8F3C, &HF08718B, &H428BC8B6, &HF09773C, &H300844B6, &HDEB086A, &H804B60F, &H48D096A, &H145&, &H52565000, &H1247E8, &H1BE00, &H6C8B0000, &HFD832824, &H69167C04, &H35A7BD03, &H10E8C11E, &H3B60F50, &H75E85750, &HEBFFFFFC, &HC8F8B15, &H8A000680, &HF848803, &H68008, &H800C87FF
    pvAppendBuffer &H434E0006, &H7FF6854D, &H246C89C9, &H245C8928, &HFED8524, &HFFFE178F, &H5D5E5FFF, &HCC4835B, &HCC0014C2, &HCCCCCCCC, &HCCCCCCCC, &HCCCCCCCC, &H5314EC83, &H246C8B55, &H8B575628, &H3328247C, &H47F8BF6, &H20247C89, &H800CB739, &H8E0F0006, &HE2&, &H800C8F8B, &HC18B0006, &HC503C62B, &HF04F883, &H9C8C&, &H24548B00, &H7DF13B2C, &H84B60F0A, &H680083E, &H8B08EB00, &HFC12BC6
    pvAppendBuffer &H8D1004B6, &H4488025E, &H438D1824, &H7DC13BFF, &H84B60F0A, &H680093E, &H8B09EB00, &HFC12BC6, &H11044B6, &H19244488, &HA7DD93B, &H3E84B60F, &H6800A, &HC68B09EB, &HB60FC12B, &H88021044, &H8D1A2444, &HC13B0143, &HB60F0A7D, &H800B3E84, &H9EB0006, &HC12BC68B, &H1044B60F, &H24448803, &H24448B1B, &HBDC86918, &HC11E35A7, &H505110E9, &HFB6AE857, &H3B46FFFF, &H6800CB7, &H518C0F00
    pvAppendBuffer &HEBFFFFFF, &H3BCE8B31, &H6800CB7, &H8D277D00, &H6800897, &H8D09EB00, &H24A4&, &HFF8B0000, &H80F848A, &H8D000680, &H42880152, &H8F3B41FF, &H6800C, &HB729EA7C, &H6800C, &HC933C033, &H14244489, &H18244C89, &H1C244489, &H8E0FED85, &H209&, &HA48D0AEB, &H24&, &H498D00, &H2C245C8B, &HF04FD83, &H1C08C, &H878B00, &H33000400, &H8789ED, &H69000480, &H35A7BD03
    pvAppendBuffer &H10E8C11E, &H4794BF0F, &H48008, &HFFFFA83, &H19884, &H48F8B00, &H8B000480, &HBEC12BC2, &H8000&, &H7FFF25, &H2BF02B00, &HFFE181CE, &H8B00007F, &H3984&, &H33B0004, &HB4890E75, &H68010AF, &H6C3B4500, &H97D3424, &HD714BF0F, &H75FFFA83, &HFED85C0, &H14C8E, &H24548B00, &H24448B30, &H7EC23B38, &H89C28B06, &HBE382444, &H4&, &H777EC63B, &H331E048A, &H88DB33C9
    pvAppendBuffer &H85132444, &HEB607EED, &H24A48D07, &H0&, &H108F948B, &H8B000680, &H79C22BC6, &H4878B18, &H2B000480, &H25C603C2, &H7FFF&, &H38848A, &HEB000400, &H247C8B0B, &H38048A2C, &H20247C8B, &H13244438, &H94890875, &H680109F, &H3B414300, &H83BD7CCD, &HF7E01FB, &H3824448B, &H8BEB8B46, &H3B2C245C, &H8B917CF0, &H8B2C245C, &H3B302454, &H8B397DF2, &H6801097, &H2BCE8B00, &H1A2C8DCA
    pvAppendBuffer &H1879C985, &H8004878B, &HC22B0004, &HFF25C603, &H8A00007F, &H3884&, &H3EB0004, &H3819048A, &H8752904, &H743B4146, &HD47C3024, &H14246C8B, &H5E7EED85, &H3B01458D, &H8B4F7EF0, &H8B282444, &H8688B10, &H1C24448B, &HB60F8F3C, &H3C428BC8, &HB60F0977, &H6A300844, &HF0DEB08, &H6A0804B6, &H45048D09, &H1&, &HE8525550, &HF20&, &H8B03B60F, &H680108F, &H244C8900, &H24748918
    pvAppendBuffer &H24448914, &H90E91C, &H448B0000, &H50551824, &H878B25EB, &H68010, &H18244489, &H8903B60F, &H89142474, &HEB1C2444, &H244C8B71, &H246C8B18, &H7EED8514, &HFF515532, &HE8302474, &HAF0&, &H758DC033, &H244489FF, &H7FF68514, &H246C8B52, &H244C8B30, &HFED8518, &HFFFE038F, &H5D5E5FFF, &H14C4835B, &H8B0014C2, &H8A28244C, &H8B8F3C03, &H8718B11, &H8BC8B60F, &H9773C42, &H844B60F
    pvAppendBuffer &HEB086A30, &H4B60F0D, &H8D096A08, &H14504, &H56500000, &HE76E852, &H1BE0000, &H8B000000, &H8330246C, &H167C04FD, &HA7BD0369, &HE8C11E35, &HB60F5010, &HE8575003, &HFFFFF8A4, &H8F8B15EB, &H6800C, &H8488038A, &H680080F, &HC87FF00, &H4E000680, &HF6854D43, &H6C89C97F, &H5C893024, &H6AE92C24, &HCCFFFFFF, &HCCCCCCCC, &HCCCCCCCC, &H7C8B5756, &HB0680C24, &H8B00068F, &H28408B07
    pvAppendBuffer &HF08BD0FF, &H575F685, &H4C25E5F, &H4778900, &HBA024E8D, &H8000&, &HEBFFC883, &H498D03, &HFF0241C7, &H8DFFFFFF, &H89660849, &H8966F841, &HEA83F641, &H8DE97501, &H48008BE, &H8000B900, &HABF30000, &H496895F, &H8D000480, &H96890142, &H6800C, &H4C25E, &HCCCCCCCC, &HCCCCCCCC, &H7C8B5756, &H12B90C24, &HBE000000, &H55E75000, &HE72990B8, &H8BA5F355, &H8310244C, &H5E5F60C0
    pvAppendBuffer &H100001C7, &H418955E7, &H841C704, &H55E740A0, &H780C41C7, &HC255E744, &HCCCC0008, &HCCCCCCCC, &H245C8B53, &H68575608, &H8000&, &H738B3B8B, &H28478B08, &H689D0FF, &H4439C033, &H36A2424, &HC7C0950F, &H80000846, &HC0830000, &H446C702, &H0&, &HE8575650, &HD34&, &H28247C83, &H2474FF00, &H2474FF30, &H2474FF30, &H2474FF20, &H7745320, &HFFF817E8, &HE805EBFF, &HFFFFFB30
    pvAppendBuffer &H6A076A, &H5E85756, &H8300000D, &H24247C, &H4E8B1874, &H74C98510, &H8B811, &HC12B0000, &H56006A50, &HCE6E857, &H448B0000, &HE8B1C24, &H8B08895F, &H8B1C2444, &H5B5E044E, &H1B80889, &HC2000000, &HCCCC0024, &HCCCCCCCC, &HCCCCCCCC, &H56555351, &H1424748B, &H80006857, &H1E8B0000, &H1C245C89, &HFF28438B, &H246C8BD0, &HA4868920, &HC7000081, &H81AC86, &H800000, &HA886C700
    pvAppendBuffer &H81&, &H85000000, &H830D7FED, &H19CBE, &H8E0F0000, &H5B6&, &H19CBE83, &H8D180000, &H19CBE, &H8B2A7D00, &HEB1C2454, &H498D03, &H197EED85, &H4D02B60F, &HD3420F8B, &H988609E0, &H8D000001, &H7890841, &H7C18F883, &H245489E3, &H18468B1C, &H975C085, &H11846C7, &HEB000000, &H1F883A6, &H178B7375, &HF03FA83, &H55D8C, &H98868B00, &H83000001, &HE8D1FDC2, &H1789C88B
    pvAppendBuffer &H8902E8C1, &H19886, &H3E18300, &HCA8B1D75, &HA1846C7, &H83000000, &HD12B07E1, &H1789E8D3, &H1988689, &H5CE90000, &H83FFFFFF, &H187501F9, &H8904468B, &H468B0C46, &H10468908, &H61846C7, &HE9000000, &HFFFFFF3F, &HF02F983, &HFFFF3685, &H184E89FF, &HFFFF2EE9, &H2F883FF, &H178B6E75, &HF0EFA83, &H4E58C, &H988E8B00, &H8B000001, &H1FE083C1, &H505E9C1, &H101&, &H2C46C7
    pvAppendBuffer &H89000000, &HC18B2046, &HC11FE083, &HC74005E9, &H31846, &H46890000, &H83C18B24, &HE9C10FE0, &H4C08304, &H1988E89, &H46890000, &HF2428D28, &HC0330789, &H89444689, &H46894846, &H5046894C, &H54468966, &HE9564688, &HFFFFFEBB, &H7503F883, &HF07396F, &H4758C, &H2C468B00, &H7D28463B, &H33F8331, &H4B8B2C7C, &H2C468B40, &H198968A, &HE2800000, &H4B60F07, &H30548801, &H2C46FF44
    pvAppendBuffer &H832C468B, &HAEC1FD07, &H198&, &H28463B03, &H468BCF7C, &H28463B2C, &HFE69850F, &H136AFFFF, &H5044468D, &H9C6E856, &H46890000, &H1846C714, &H4&, &H2C46C7, &HE9000000, &HFFFFFE47, &HF04F883, &HE285&, &H24468B00, &H3204E8B, &H2C4639C1, &H8D513F7C, &H56505746, &H98FE8, &H2476FF00, &H8B0C4689, &HC0832046, &H50C60357, &H97AE856, &H7E8D0000, &H10468914, &HBDE85657
    pvAppendBuffer &HC7000005, &H7&, &H1846C700, &H6&, &HFFFDF2E9, &H1476FFFF, &H198868D, &H50570000, &H61BE8, &H83C88B00, &H840FFFF9, &H39E&, &HFFEF983, &H36284, &H10F98300, &H468B0F7D, &H304C882C, &H2C46FF57, &HFFFDBAE9, &HB80775FF, &H2&, &HC0330FEB, &HF11F983, &H48DC095, &H385&, &H30468900, &HF983C033, &HC0940F12, &H3C5048D, &H89000000, &HF9833446, &H8B1B7510
    pvAppendBuffer &HC0852C46, &HB60F147E, &H89563044, &H46C73C46, &H518&, &HFD6DE900, &HC033FFFF, &H51846C7, &H89000000, &H5CE93C46, &H83FFFFFD, &H5C7505F8, &H4E8B1F8B, &HFD93B30, &H3118C, &H98868B00, &HBA000001, &H1&, &HD92BE2D3, &H231F894A, &H3E8D3D0, &H86893456, &H198&, &H1C7ED285, &H324468B, &H4E8B2046, &H7DC83B2C, &H3C468A0F, &H3144884A, &H2C46FF57, &HE47FD285, &H18245C8B
    pvAppendBuffer &H41846C7, &HE9000000, &HFFFFFCFB, &HF06F883, &H9C85&, &HC76FF00, &H570C5E8D, &H198868D, &HE8500000, &H518&, &HFFFF883, &H29D84, &HFEF88300, &H25D840F, &H3D0000, &H7D000001, &HE8565010, &H408&, &H18245C8B, &HFFFCB6E9, &H8B4075FF, &H1846C703, &H1&, &H7404463B, &HE856530D, &H458&, &H3C7&, &H468B0000, &H107E8D10, &H18245C8B, &HF08463B, &HFFFC8684
    pvAppendBuffer &HE85657FF, &H438&, &H7C7&, &H74E90000, &H8BFFFFFC, &H3D18245C, &H11E&, &HFC658D0F, &H46C7FFFF, &H718&, &H1C468900, &HFFFC56E9, &H7F883FF, &H468B5475, &H1012D1C, &HC8D0000, &H34438B40, &HF881C8D, &H39024BBF, &HFB8C0F0F, &H8B000001, &H19896, &H1B800, &HE0D30000, &H3C22348, &H46890443, &H43BF0F38, &H8A072902, &H5C8B024B, &HEAD31824, &H1989689, &H46C70000
    pvAppendBuffer &H818&, &HFBFDE900, &HF883FFFF, &HFF3A7508, &H868D1076, &H198&, &H21E85057, &H83000004, &H840FFFF8, &H1A6&, &HFFEF883, &H16A84, &H1EF88300, &H1618D0F, &H46C70000, &H918&, &H1C468900, &HFFFBBEE9, &H9F883FF, &H8F850F, &H468B0000, &H8D178B1C, &H438B400C, &H88048D38, &H248BF0F, &H20244489, &H10244C89, &H8C0FD13B, &H15A&, &H198868B, &H1BB0000, &H2B000000
    pvAppendBuffer &HD3102454, &H244C8BE3, &HD8234B20, &H89045903, &H2498A17, &H7E83E8D3, &H86890038, &H198&, &H61846C7, &H74000000, &H24A48D2C, &H0&, &H81A0868B, &H4EFF0000, &H25C32B38, &H7FFF&, &H3084B60F, &H1A0&, &H81E85650, &H83000002, &H7500387E, &H384EFFDB, &H18245C8B, &HFFFB26E9, &HAF883FF, &H178B3175, &HF10FA83, &HDD8C&, &H988E8B00, &HF000001, &H4689C1B7, &HF0428D40
    pvAppendBuffer &H8910E9C1, &H988E8907, &HC7000001, &HB1846, &HF0E90000, &H83FFFFFA, &H3F750BF8, &HF883078B, &HA78C0F10, &H8B000000, &H1988E, &HF0C08300, &H89D1B70F, &HFFF28107, &H8B0000FF, &HE9C14046, &H988E8910, &H3B000001, &HF75075C2, &H83C01BD8, &H89400BE0, &HACE91846, &H83FFFFFA, &H850F0CF8, &HFFFFFAA3, &H7C083F83, &H86B60F65, &H198&, &HD9E85650, &H83000001, &HAEC1F807, &H198&
    pvAppendBuffer &H40468308, &H7C850FFF, &HC7FFFFFA, &H11846, &H70E90000, &H8BFFFFFA, &HFF18245C, &H81A4B6, &H30438B00, &H448BD0FF, &H86C72424, &H81A4&, &H0&, &HC75E5F, &H0&, &H2024448B, &HC75B5D, &H0&, &HC259C033, &H4C8B0014, &H1B82424, &H8B000000, &H81A496, &H11895F00, &H81A8968B, &H4C8B0000, &H5D5E2424, &H5911895B, &HCC0014C2, &HCCCCCCCC, &HCCCCCCCC, &HCCCCCCCC
    pvAppendBuffer &H120EC81, &H56530000, &H2C24B48B, &H57000001, &H81B068, &H28468B00, &HD88BD0FF, &HC247C8D, &H80808B8, &H24B908, &H20680000, &H89000001, &HB8ABF333, &H9090909, &HA024BC8D, &HB9000000, &H1C&, &H448DABF3, &H84C71024, &H11024, &H7070700, &HC7535007, &H11C2484, &H7070000, &H84C70707, &H12024, &H7070700, &H2484C707, &H124&, &H7070707, &H282484C7, &H7000001
    pvAppendBuffer &HC7070707, &H12C2484, &H7070000, &H84C70707, &H13024, &H8080800, &H2484C708, &H134&, &H8080808, &H4C7E8, &H4438900, &HC24448D, &H5350206A, &H182444C7, &H5050505, &H1C2444C7, &H5050505, &H202444C7, &H5050505, &H242444C7, &H5050505, &H282444C7, &H5050505, &H2C2444C7, &H5050505, &H302444C7, &H5050505, &H342444C7, &H5050505, &H477E8, &H43895F00, &H5EC38B08
    pvAppendBuffer &H1843C7, &HC7000000, &H1443&, &H43C70000, &H10&, &HC43C700, &H0&, &H19883C7, &H0&, &H83C70000, &H19C&, &H0&, &H81A083C7, &H0&, &H815B0000, &H120C4, &H4C200, &HCCCCCCCC, &HCCCCCCCC, &HCCCCCCCC, &H245C8B53, &H748B560C, &H868B0C24, &H81A0&, &H9C880E8B, &H1A030, &HA0868B00, &H40000081, &H7FFF25, &HA0868900, &H8B000081, &H81A886
    pvAppendBuffer &HAC863B00, &H7C000081, &H50C0031A, &H81A4B6FF, &H86890000, &H81AC&, &HFF2C418B, &HA48689D0, &H8B000081, &H81A886, &HA48E8B00, &H88000081, &H86FF011C, &H81A8&, &H8C25B5E, &HCCCCCC00, &H245C8B53, &H6C8B5508, &H38B1024, &HC244489, &H875ED85, &HFFC8835D, &H8C25B, &H7D8B57, &H4B74FF85, &H39F63356, &HEB237C37, &H498D03, &H8D04478B, &HC083F004, &H388304, &H53500774
    pvAppendBuffer &HFFFFBBE8, &H373B46FF, &H448BE67E, &H77FF1424, &H30408B04, &H448BD0FF, &H47C71424, &H4&, &H408B5700, &HC7D0FF30, &H45&, &H5F5E0000, &H5BC0335D, &HCC0008C2, &HCCCCCCCC, &HCCCCCCCC, &HC24448B, &H245C8B53, &H88B560C, &H8B04408B, &H7C8B5733, &H178B1024, &H48DCA23, &H8B60FC8, &H267FCE3B, &HD308B60F, &H66F12BEA, &HFF027883, &H408B2C75, &H74C08504, &H8B088B1A, &HCA230440
    pvAppendBuffer &HFC8048D, &HCE3B08B6, &H5E5FDA7E, &H5BFFC883, &H5F000CC2, &HFFFEB85E, &HC25BFFFF, &H1789000C, &HBF0F3389, &H5E5F0240, &HCC25B, &HCCCCCCCC, &H8B08EC83, &H550C2444, &H408B288B, &H24448908, &H24448B10, &H246C8918, &HFC08504, &H12D8E, &H57565300, &H1043D, &HBE077E00, &H102&, &HF08B0CEB, &H1023D, &H8D037E00, &HC62BFD70, &H1DBB&, &H24448900, &HFFCF8324, &H8B34458B
    pvAppendBuffer &H244489E8, &H3B048D14, &HD1C22B99, &H400C8DF8, &H48D743B, &HD88B047D, &H743BEBEB, &H47E088D, &HE1EBF88B, &H1C245C8B, &H8D40048D, &H853C&, &H17B90000, &HF000001, &H32F04B7, &H246C8BFD, &HC13B6610, &H8BC8BF0F, &HC7F3C45, &H4884B60F, &HFFFFFE00, &H7EB076A, &H144B60F, &H50086AA8, &H29E85553, &HF000003, &H660247B7, &HD74C085, &H9804772B, &H55535650, &H313E8, &H38458B00
    pvAppendBuffer &H8BFFCE83, &HBF20245C, &H1E&, &HFF8BE88B, &H9937048D, &HF8D1C22B, &H3B400C8D, &H7D048D5C, &HEBF88B04, &H8D5C3BEB, &H8B047E08, &H8BE1EBF0, &H8D1C247C, &H348D4004, &H85&, &H8BF50300, &H6A10246C, &HEBF0F05, &HF3C458B, &H50C804B6, &HB9E85557, &HF000002, &H660246B7, &HF74C085, &HC38B5098, &H5004462B, &HA1E85557, &H8B000002, &H85242444, &HD98F0FC0, &H5FFFFFFE, &H835D5B5E
    pvAppendBuffer &HCC208C4, &HCCCCCC00, &HCCCCCCCC, &HCCCCCCCC, &H6C8B5553, &H57560C24, &H458B086A, &H8BD0FF28, &H8B28245C, &HB8CB8BF8, &H1&, &H1BEE0D3, &H8B000000, &H482C244C, &H4489E6D3, &H48D2824, &HF5&, &H458B5000, &H89D0FF28, &HC9330447, &H83FF468D, &H789FFCA, &H2378C085, &H24648D, &H6604478B, &H2C85489, &HC604478B, &H8B00C804, &H44C70447, &H4C8&, &H3B410000, &H33E17E0F
    pvAppendBuffer &H246C39ED, &H8B697E20, &HEB1C2474, &H498D03, &H2E04B60F, &H517EC33B, &H1824448B, &H8BA8048B, &H244C23C8, &H244C3B28, &H8B3E7524, &H23F8D3CB, &H7F073B07, &H44F8B34, &HC16C8966, &H44F8B02, &H2E14B60F, &H348DD32B, &HEB60FC1, &H27DCA3B, &H748B1688, &H1BA1C24, &HF000000, &H2B2E0CB6, &H3E2D3CB, &H7E073BC2, &H6C3B45CC, &HA07C2024, &H3739F633, &H548B677C, &H6C8B2C24, &HFF8B1C24
    pvAppendBuffer &H8D04478B, &HB60FF00C, &H7EC23B01, &HFFC8834B, &H2418966, &H8D04478B, &HB60FF00C, &H83C22B01, &H57E07F8, &H7B8&, &H48D5000, &H50118813, &HC68BCB8B, &H440BE0D3, &HFF502C24, &H552C2474, &H2C2474FF, &H2C2474FF, &HFFFEC3E8, &H44F8BFF, &H2C24548B, &H4F14489, &H7E373B46, &H5FC78BA3, &HC25B5D5E, &HCCCC001C, &HCCCCCCCC, &HCCCCCCCC, &H504EC81, &HC0330000, &H8B55D233, &H51424AC
    pvAppendBuffer &H54890000, &H44890424, &H44890C24, &H44891024, &H44891424, &H44891824, &H44891C24, &H44892024, &H44892424, &H44892824, &H44892C24, &H44893024, &H44893424, &H44893824, &H44893C24, &H44894024, &H8B564424, &H51424B4, &HED850000, &HFF8B197E, &H300CB60F, &HC8C44FF, &H27DD13B, &H3B40D18B, &H89ED7CC5, &H33082454, &HEBC933D2, &H498D03, &H500C5489, &H100C5403, &H304C183, &H3CF983D2
    pvAppendBuffer &H3357EE7C, &H7EED85FF, &H9C8D5349, &H9424&, &H34B60F00, &H3C737, &H8B000000, &H8D54B454, &H44890142, &HF68554B4, &HC0331874, &H24648D, &HC003CA8B, &HD101E183, &H83C10BFA, &HF07501EE, &HB48B0389, &H51C24, &HC3834700, &H7CFD3B04, &H448B5BC0, &H835F0C24, &H57C09F8, &H9B8&, &H6A5000, &HFF55006A, &H52424B4, &H848D0000, &HA024&, &H848B5000, &H52824, &HE830FF00
    pvAppendBuffer &HFFFFFD8C, &HC4815D5E, &H504&, &HCC000CC2, &HC24448B, &H24748B56, &H104E8B0C, &H4609E0D3, &H24448B0C, &H89C10314, &HF8831046, &H57397C08, &HC247C8B, &H3908468B, &HF7C0446, &HFF50C003, &H8468936, &HFF2C478B, &H8B0689D0, &HE8B0456, &H880C468A, &H46FF0A04, &HC6EC104, &H10468308, &H107E83F8, &H5FCD7D08, &H10C25E, &H8BEC8B55, &HC0408000, &HE060A020, &HD0509010, &HF070B030
    pvAppendBuffer &HC8488808, &HE868A828, &HD8589818, &HF878B838, &HC4448404, &HE464A424, &HD4549414, &HF474B434, &HCC4C8C0C, &HEC6CAC2C, &HDC5C9C1C, &HFC7CBC3C, &HC2428202, &HE262A222, &HD2529212, &HF272B232, &HCA4A8A0A, &HEA6AAA2A, &HDA5A9A1A, &HFA7ABA3A, &HC6468606, &HE666A626, &HD6569616, &HF676B636, &HCE4E8E0E, &HEE6EAE2E, &HDE5E9E1E, &HFE7EBE3E, &HC1418101, &HE161A121, &HD1519111, &HF171B131
    pvAppendBuffer &HC9498909, &HE969A929, &HD9599919, &HF979B939, &HC5458505, &HE565A525, &HD5559515, &HF575B535, &HCD4D8D0D, &HED6DAD2D, &HDD5D9D1D, &HFD7DBD3D, &HC3438303, &HE363A323, &HD3539313, &HF373B333, &HCB4B8B0B, &HEB6BAB2B, &HDB5B9B1B, &HFB7BBB3B, &HC7478707, &HE767A727, &HD7579717, &HF777B737, &HCF4F8F0F, &HEF6FAF2F, &HDF5F9F1F, &HFF7FBF3F, &H101&, &H3&, &H3&, &H102&
    pvAppendBuffer &H4&, &H4&, &H103&, &H5&, &H5&, &H104&, &H6&, &H6&, &H105&, &H7&, &H7&, &H106&, &H8&, &H8&, &H107&, &H9&, &H9&, &H108&, &HA&, &HA&, &H10109, &HB&, &HC&, &H1010A, &HD&, &HE&, &H1010B, &HF&, &H10&, &H1010C, &H11&, &H12&
    pvAppendBuffer &H2010D, &H13&, &H16&, &H2010E, &H17&, &H1A&, &H2010F, &H1B&, &H1E&, &H20110, &H1F&, &H22&, &H30111, &H23&, &H2A&, &H30112, &H2B&, &H32&, &H30113, &H33&, &H3A&, &H30114, &H3B&, &H42&, &H40115, &H43&, &H52&, &H40116, &H53&, &H62&, &H40117, &H63&
    pvAppendBuffer &H72&, &H40118, &H73&, &H82&, &H50119, &H83&, &HA2&, &H5011A, &HA3&, &HC2&, &H5011B, &HC3&, &HE2&, &H5011C, &HE3&, &H101&, &H11D&, &H102&, &H102&, &H121110, &H6090708, &H40B050A, &H20D030C, &HF010E, &H0&, &H1&, &H1&, &H1&, &H2&, &H2&, &H2&, &H3&
    pvAppendBuffer &H3&, &H3&, &H4&, &H4&, &H10004, &H5&, &H6&, &H10005, &H7&, &H8&, &H20006, &H9&, &HC&, &H20007, &HD&, &H10&, &H30008, &H11&, &H18&, &H30009, &H19&, &H20&, &H4000A, &H21&, &H30&, &H4000B, &H31&, &H40&, &H5000C, &H41&, &H60&, &H5000D
    pvAppendBuffer &H61&, &H80&, &H6000E, &H81&, &HC0&, &H6000F, &HC1&, &H100&, &H70010, &H101&, &H180&, &H70011, &H181&, &H200&, &H80012, &H201&, &H300&, &H80013, &H301&, &H400&, &H90014, &H401&, &H600&, &H90015, &H601&, &H800&, &HA0016, &H801&, &HC00&, &HA0017, &HC01&, &H1000&
    pvAppendBuffer &HB0018, &H1001&, &H1800&, &HB0019, &H1801&, &H2000&, &HC001A, &H2001&, &H3000&, &HC001B, &H3001&, &H4000&, &HD001C, &H4001&, &H6000&, &HD001D, &H6001&, &H8000&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&, &H0&
    '--- end thunk data
    ReDim baBuffer(0 To 7624 - 1) As Byte
    Call CopyMemory(baBuffer(0), m_baBuffer(0), UBound(baBuffer) + 1)
    Erase m_baBuffer
End Sub

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    pvInitRelocTable m_uRtbl
End Sub