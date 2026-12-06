# VBWebsocket

Pure Visual Basic 6 Client WebSocket Control (`ws://` and `wss://`), compliant with RFC 6455 and RFC 7692 (`permessage-deflate` compression).

## Download

- **[Download Latest Release (OCX Binary & Source Zip)](https://github.com/Lewis-Miller/VBWebsocket/releases/latest)**

## TLS Backends: `mdTlsThunks.bas` vs `mdTlsNative.bas`

VBWebsocket ships with two drop-in TLS 1.2/1.3 backend modules so you can choose between maximum OS compatibility or minimum binary size:

- **`mdTlsThunks.bas` (Default - Broad OS Compatibility):**
  - Uses self-contained assembly thunks (adapted from wqweto's `VbAsyncSocket`) for TLS 1.2 / 1.3 support across **Windows XP through Windows 11**, even on older systems whose built-in Schannel does not support modern TLS ciphers or TLS 1.3.
- **`mdTlsNative.bas` (Optional Drop-In Swap - Smaller Win 10/11 Binaries):**
  - Uses the native Windows **SSPI / Schannel** API directly with zero embedded thunks.
  - Ideal when targeting **Windows 10 / Windows 11** and newer OSes and you want a noticeably smaller compiled `.exe` or `.ocx` (about ~310 KB smaller source module).
  - **How to switch:** In the VB6 IDE (either `Project1.vbp` or `VBWebsocket.vbp`), remove `mdTlsThunks.bas` from the project and add `mdTlsNative.bas` instead, then recompile. Both expose the same TLS interface expected by `cTlsSocket.cls`.

## Features

- Full RFC 6455 WebSocket client (`ws://` and `wss://`) with automatic HTTP/HTTPS upgrade handshake, 301/302 redirect handling, and custom port / IPv6 literal (`ws://[::1]:8080/...`) support.
- RFC 7692 `permessage-deflate` per-message compression via pure VB6 `cZipArchive.cls` (stripped to raw Deflate/Inflate essentials).
- Text (`opText` with strict UTF-8 validation), Binary (`opBinary`), Ping/Pong (`opPing`/`opPong`), Close status codes, fragmented continuation frames, and `SendAdvanced()` for fine-grained frame/extension control.
- Asynchronous Winsock + TLS I/O with FIFO pointer buffering (`cAsyncSocket.cls`, `cTlsSocket.cls`).
- Zero external runtime dependencies beyond standard Windows / VB6 runtimes.

## Usage: Std-EXE vs Compiled OCX

### Option A: Include Directly in Your EXE (Recommended)
Open `Project1.vbp` to run the sample client, or add `Websocket.ctl`, `Websocket.ctx`, `mWebSocket.bas`, `cAsyncSocket.cls`, `cTlsSocket.cls`, `cZipArchive.cls`, and your chosen TLS module (`mdTlsThunks.bas` or `mdTlsNative.bas`) directly into your Std-EXE project for dependency-free deployment.

### Option B: Use Compiled `VBWebsocket.ocx`
1. Download `VBWebsocket-1.14-OCX.zip` from **[Releases](https://github.com/Lewis-Miller/VBWebsocket/releases/latest)** (or compile `VBWebsocket.vbp` yourself).
2. Extract `VBWebsocket.ocx` to a permanent folder and register it from an elevated Command Prompt:
   ```cmd
   regsvr32 "C:\Path\To\VBWebsocket.ocx"
   ```
3. Add **VBWebsocket** in VB6 via **Project -> Components**.

## v1.14 Highlights

- Fixed `URLEncode_UTF8()`, `Origin` / `Host` headers, anchored header parsing, and protocol-relative / IPv6 redirect handling.
- Fixed Close frame echo, protocol-error disconnect codes, `AbNormalClosure` (1006) detection, and clean reconnect teardown.
- Fixed interleaved `opClose` during fragmented `CollapseFramesEx()`, extended 64-bit length parsing, RSV bit validation, send re-entrancy guards, and exponential FIFO buffer growth/shrinking.
- Upgraded `cAsyncSocket.cls`, `cTlsSocket.cls`, `mdTlsThunks.bas`, and `cZipArchive.cls`, and added `mdTlsNative.bas` as a lightweight native SSPI/Schannel alternative.

See [changelog.txt](changelog.txt) for full version history and [HELP.html](HELP.html) for documentation.

## Community & Credits

- VBForums Thread: https://www.vbforums.com/showthread.php?892835-VB6-Visual-Basic-6-Client-Websocket-Control
- Socket, TLS (`mdTlsThunks.bas`, `mdTlsNative.bas`, `cAsyncSocket.cls`, `cTlsSocket.cls`), and compression (`cZipArchive.cls`) modules are adapted from Vladimir Vissoultchev (`wqweto`) under the MIT License ([LICENSE.txt](LICENSE.txt)).
