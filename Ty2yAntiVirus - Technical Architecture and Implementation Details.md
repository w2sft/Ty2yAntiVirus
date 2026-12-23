# Ty2yAntiVirus Technical Architecture and Implementation Details

> **Subtitle**: A Source-Level Anatomy of a Lightweight Windows Antivirus Built with VB6 + MinHook
> **Document Type**: Developer Technical Guide
> **Intended Audience**: Programmers who need to understand, maintain, or extend this project
> **Code Baseline**: `Ty2yAntiVirus.vbp` v1.0.7 (MajorVer=1, MinorVer=0, RevisionVer=7), accompanied by the reference book *Antivirus Software Development* (by Wang Liwen, 2013)
> **License**: GPL (see `LICENSE`)

---

## Table of Contents

1. [Project Overview](#1-project-overview)
2. [Overall Architecture](#2-overall-architecture)
3. [Core Principle I: Signature-Based Virus Detection Engine](#3-core-principle-i-signature-based-virus-detection-engine)
4. [Core Principle II: Active Defense and API Hooking](#4-core-principle-ii-active-defense-and-api-hooking)
5. [Core Principle III: Scanning Engine and Virus Handling](#5-core-principle-iii-scanning-engine-and-virus-handling)
6. [Auxiliary Subsystems](#6-auxiliary-subsystems)
7. [Configuration and Data File Specifications](#7-configuration-and-data-file-specifications)
8. [Automatic Update Mechanism](#8-automatic-update-mechanism)
9. [UI and Skinning Mechanism](#9-ui-and-skinning-mechanism)
10. [Key Win32 API Quick Reference](#10-key-win32-api-quick-reference)
11. [Build and Deployment](#11-build-and-deployment)
12. [Development Guide](#12-development-guide)
13. [Appendix](#13-appendix)

---

## 1. Project Overview

### 1.1 What Is It

Ty2yAntiVirus (UI brand "Ty2y Antivirus") is a **lightweight, standalone antivirus for Windows**. Its design philosophy is "compact, portable, driverless, and with no extra processes": it uses no kernel driver and does not take over large numbers of file/registry operations, implementing signature-based detection and process-launch interception entirely in user mode (Ring 3) to minimize the impact on system performance.

The author is Wang Liwen. This project is the engineering source code used when the author developed an antivirus over a decade ago, accompanied by a 302-page technical book *Antivirus Software Development* that walks through the very same code segment by segment — the authoritative reference for understanding this project.

### 1.2 Technology Stack

| Layer | Technology | Notes |
| --- | --- | --- |
| Main program | **Visual Basic 6.0** | All UI, scan scheduling, configuration, and update logic; project file `Ty2yAntiVirus.vbp` |
| Active defense DLL | **VC++ (VS2010, v140 / v140_xp)** | `OnTimeProtectDll.cpp`, inline hooking of `CreateProcessW` based on **MinHook 1.3.3** |
| Protection service process | **VC++ (VS2010)** | `OnTimeProtectService.cpp`, loads the DLL, installs the global hook, guards configuration |
| Hash algorithm | **WinCrypto API (CryptoAPI)** | `CryptAcquireContext` / `CryptCreateHash` / `CryptHashData` / `CryptGetHashParam` from `advapi32.dll`, algorithm **CALG_MD5** |
| Process/file enumeration | **Toolhelp32 + FindFirstFile** | `kernel32.dll` |
| Inter-process communication | **WM_COPYDATA + window subclassing** | Custom window procedure `SubClassMessage` |
| Networking | **WinInet** | `wininet.dll`, for updates and the (reserved) cloud security query |
| UI skinning | **BMP bitmap control replacement** | Dynamic `LoadPicture` from `Skin\<skin name>\*.bmp` |

> One-sentence summary of the technical approach: **VB6 handles "detection and decision-making", the VC++ DLL handles "interception and injection", the two handshake via `WM_COPYDATA` and the `915` magic number, and signatures are fixed-length 32-character hashes — MD5 of ("PE section size + section MD5") — stored in buckets by first character.**

### 1.3 Directory Structure

```
Ty2yAntiVirus-master/
├── Ty2yAntiVirus.vbp          # VB6 main project file (entry: FormScan)
├── Ty2yAntiVirus.vbw          # VB6 workspace file (window positions)
├── Command.ctl / .ctx         # Owner-drawn XP-style button UserControl
├── UserControlUpdate.ctl/.ctx # Update download UserControl (WinInet streaming download)
├── Form*.frm / .frx           # 16 forms (source + binary resources)
├── Module*.bas                # 17 standard modules
├── OnTimeProtect/             # VC++ solution (VS2010)
│   ├── OnTimeProtect.sln
│   ├── OnTimeProtectDll/      # Global hook + MinHook interception DLL
│   │   ├── OnTimeProtectDll.cpp
│   │   ├── OnTimeProtectDll.def   # Exports OnTimeProtectON/OFF
│   │   └── packages.config        # minhook 1.3.3
│   └── OnTimeProtectService/  # Host / guard EXE
│       └── OnTimeProtectService.cpp
├── 《杀毒软件开发》.pdf         # Author's companion book (line-by-line code walkthrough)
├── 更新记录.txt                # Changelog v0.0.2 ~ v1.0.5
├── LICENSE                    # GPL license
└── README.md
```

> **Important note**: The repository contains only source code, not the runtime external files such as the virus signature database (`*.sig`), skins (`Skin\`), configuration (`Settings.ini`, `Version.ini`), icons, or sounds. Obtain them from the official installation package (see `README.md` and Section 11).

---

## 2. Overall Architecture

### 2.1 Layered Architecture

```mermaid
flowchart TB
    subgraph Ring3["User Mode (Ring 3)"]
        subgraph AV["VB6 Main Program Ty2yAntiVirus.exe"]
            UI["UI Layer<br/>FormScan / FormSetting / FormSkin ..."]
            ENGINE["Detection Engine<br/>ModulePeOperation + ModuleHashFileStream<br/>+ ModuleLoadSignatures + ModuleMatchSignature"]
            CONFIG["Configuration & Persistence<br/>ModuleIniFileOperation"]
            UI --> ENGINE
            UI --> CONFIG
        end
        subgraph DEF["Active Defense Subsystem (VC++)"]
            SVC["OnTimeProtectService32/64.exe<br/>Load DLL / Poll config / Guard"]
            DLL["OnTimeProtectDll32/64.dll<br/>Inject into all processes / MinHook CreateProcessW"]
            SVC -->|LoadLibrary + OnTimeProtectON| DLL
        end
        SIG[("Signature DB 0~9,A~F,G.sig")]
        INI[("Settings.ini / Version.ini<br/>ActiveDefense.ini / Quarantine.ini")]
    end
    K32[("Windows API<br/>kernel32 / advapi32 / user32 / shell32 / wininet")]

    ENGINE --> SIG
    CONFIG --> INI
    SVC --> INI
    UI --> K32
    ENGINE --> K32
    DLL -->|"WM_COPYDATA (0x4A)<br/>Wait for return 915"| UI
    DLL --> K32
```

### 2.2 Process and Thread Model

- **Single-process main program**: `Form_Load` prevents multiple instances via `App.PrevInstance`; `App.TaskVisible = False` hides it from the Task Manager "Applications" tab; the main logic is single-threaded VB6 with cooperative yielding via `DoEvents`, called heavily inside scan loops to keep the UI responsive and cancellable.
- **Resident guard process**: When protection is enabled, the main program launches `OnTimeProtectService32/64.exe` via `ShellExecute`. It enforces a single instance with the named mutex `OnTimeProtectDll`, polls configuration and main-window existence every 100ms in its main loop, and unhooks and exits when conditions are no longer met.
- **Global injection**: The DLL is injected into all (same-bitness) processes via `SetWindowsHookEx(WH_GETMESSAGE, ..., 0)`, and each injected process independently hooks `CreateProcessW` within its own address space.

### 2.3 Two Core Data Flows

1. **Detection flow (actively triggered)**: User clicks a scan button → enumerate target files → `ScanFile` → parse PE sections → double MD5 to generate signature → `MatchSignature` bucket lookup → on match return virus name → perform delete / alert / ignore per configuration.
2. **Protection flow (passively intercepted)**: Any process calls `CreateProcessW` → DLL detour pauses → `SendMessage(WM_COPYDATA)` synchronously queries the main program → main program's `SubClassMessage` calls `ScanFile` → returns `915` (allow) or non-`915` (block) → detour calls the original function or returns `FALSE` accordingly.

### 2.4 Module Inventory

VB6 standard modules (`.bas`):

| Module | Responsibility |
| --- | --- |
| `ModulePublicVariables` | Global variables: `lSubClassOldAddress`, `bEnableUnloadForm`, `bDoCustmerScan`, `sSkin` |
| `ModulePublicFunctions` | `TrimNull`, `TrueEnd` (full shutdown), `MiniUseMemory`, `RndChr`, `ReSkinAll` |
| `ModuleIniFileOperation` | `ReadIni` / `WriteIni`, wrapping `GetPrivateProfileString` / `WritePrivateProfileString` |
| `ModuleHashFileStream` | `HashFileStream` (byte-stream MD5), `HashFile` (whole-file MD5) |
| `ModuleLoadSignatures` | `CheckSignatureFile` / `LoadSignatures`, defines the `Signature` structure and 17 signature arrays |
| `ModuleMatchSignature` | `MatchSignature`, linear matching within buckets by first character |
| `ModulePeOperation` | `ScanFile` / `ScanSections`, PE parsing and section signature scanning (**detection engine core**) |
| `ModuleActiveDefense` | `OnTimeProtectON`, detects OS bitness and launches the matching protection service |
| `ModuleSubClass` | `SubClassMessage`, subclassed window procedure: receives DLL messages, tray messages, rebuilds tray icon |
| `ModuleTrayIcon` | `AddTrayIcon` / `RemoveTrayIcon` |
| `ModuleAutorun` | `SetAutoRun` / `StopAutoRun`, modifies the HKLM Run key |
| `ModuleGetMorePrivilege` | `GetMorePrivilege`, enables `SeDebugPrivilege` |
| `ModuleProcessPriority` | `SetProcessPriority`, lowers/restores process priority during scans |
| `ModuleGetFileIcon` | `GetFileIcon` / `IconToPicture`, `SHGetFileInfo` + `OleCreatePictureIndirect` |
| `ModuleRightClickMenu` | Adds/removes Explorer context menu entries (registry) |
| `ModuleSafeGuard` | Wraps `SafeGuard.dll` self-protection |
| `ModuleCloudShield` | `CloudMatch` cloud query |

Forms (`.frm`, code sections all follow `Attribute VB_Name`):

| Form | Responsibility |
| --- | --- |
| `FormScan` | Main UI and scan scheduling (~1,900 lines of code, program entry point) |
| `FormSetting` | Settings panel, reads/writes `Settings.ini` |
| `FormMenu` | Tray / context popup menus |
| `FormUpdate` | Manual and automatic updates |
| `FormAlertVirus` | Handling prompt when a virus is found during scanning |
| `FormAlertMessage` | Informational popup for defense interception / update completion (auto-closable) |
| `FormSelectFolders` | Custom scan target selection |
| `FormScanFinish` | Scan completion / abort prompt |
| `FormSkin` | Skin selection |
| `FormAbout` | About window |
| `FormActiveDefense` / `FormBlackAndWhiteList` / `FormQuarantine` / `FormRightClickScanResult` / `FormSoftware` | Forms for active-defense interception, black/white lists, quarantine management, right-click scan results, and common software display |

---

## 3. Core Principle I: Signature-Based Virus Detection Engine

This is the most core technique in the entire software, implemented collaboratively by 4 modules: `ModulePeOperation` → `ModuleHashFileStream` → `ModuleLoadSignatures` → `ModuleMatchSignature`.

### 3.1 Design Concept: Section Fingerprint + Double MD5

A traditional signature is "a characteristic byte string picked from a virus sample". This project uses a more compact, encrypted variant:

- **Virus feature source**: A PE file section's "size + content MD5".
- **Encryption / fixed-length normalization**: MD5 the string `section_size:section_MD5` once more to obtain a fixed 32-character hexadecimal string as the section's final signature (i.e., a hash of a hash). This both "keeps it confidential and prevents signatures from being directly reused" and unifies the length of all signatures for fixed-length storage and bulk reads.
- **Naming convention**: A 32-byte fixed-length virus name follows the signature (e.g., `Trojan.OnlineGame-1376`, `Virus.Spy-62220`), padded with spaces.
- **Bucketing for speed**: Distribute 16 classes of signatures into 16 `.sig` files by the **first character of the final signature (0~9, A~F)**; during matching, only linear-scan the corresponding bucket, giving a theoretical ~16× speedup. A 17th `G.sig` bucket holds recently added signatures so routine incremental updates download only a small file, and are re-classified into the 16 main buckets once enough accumulate.

### 3.2 Signature Database File Format

Files: `0.sig` ~ `9.sig`, `A.sig` ~ `F.sig`, `G.sig` (17 files total; suffix `.sig` = signature).

Each record is a fixed **66 bytes**, corresponding to the structure in `ModuleLoadSignatures.bas`:

```vb
Private Type Signature
    sHash   As String * 32   ' 32-character hex signature (final MD5)
    sName   As String * 32   ' Virus name, fixed 32 bytes, space-padded
    sVbCrlf As String * 2    ' Carriage return + line feed Chr(13) & Chr(10)
End Type
```

That is `32 + 32 + 2 = 66` bytes per record. Hence loading requires no per-record parsing — simply:

```vb
lFileLen = LOF(lFile)
ReDim uSignature0(1 To lFileLen / 66) As Signature
Get lFile, , uSignature0          ' Read the entire file into a fixed-length struct array in one shot
```

`CheckSignatureFile()` verifies that all 17 files (0~9 and A~G, ASCII 65~71) are present; `LoadSignatures()` loads them one by one, returns the total signature count, and is called once at the end of the main form's `Form_Load`.

### 3.3 Signature Generation Flow (ScanSections)

`ScanFile(sFile)` in `ModulePeOperation.bas` performs two quick filters first:

1. **Size filter**: `GetFileSizeEx` obtains the file size; if `> 15 MB`, allow it directly (the author considers a file this large unlikely to be a virus, and this avoids slowing scans with huge files).
2. **PE header check**: Read `IMAGE_DOS_HEADER`, check `Magic == "MZ"`; jump via `lfanew` to the PE signature and check `"PE\0\0"`. Non-PE files are skipped.

After passing both checks, `ScanSections(hFile)` is called to parse the DOS header → file header (`NumberOfSections`, required to be 1~99) → optional header → section header array `IMAGE_SECTION_HEADER()`, then iterate over each section:

```vb
If uSections(I).SizeOfRawData > 0 And (uSections(I).SizeOfRawData / 1024 / 1024) <= 10 Then
    ReDim bTempMemory(1 To uSections(I).SizeOfRawData) As Byte
    SetFilePointer hFile, ByVal uSections(I).PointerToRawData, 0, 0
    ReadFile hFile, bTempMemory(1), uSections(I).SizeOfRawData, lBytesRead, ByVal 0&

    ' First layer: MD5 of section content, concatenated with section size
    sTargetStr = uSections(I).SizeOfRawData & ":" & LCase(HashFileStream(bTempMemory))
    bTempStrByte = sTargetStr
    ' Second layer: MD5 of the concatenated string to get the final 32-char signature
    sTargetStr = HashFileStream(bTempStrByte)

    sMatchResult = MatchSignature(sTargetStr)
    If sMatchResult <> "" Then
        ScanSections = Trim(sMatchResult)   ' Match: return virus name
        Exit Function
    End If
End If
```

Key points:
- Maximum single-section size is **10 MB** (`SizeOfRawData / 1024 / 1024 <= 10`), preventing abnormal sections from consuming memory.
- `DoEvents` before processing each section to avoid prolonged CPU occupancy and UI freeze.
- Algorithm sketch: `feature = MD5( MD5(section_raw_bytes)_as_hex_lower_prefixed_by_section_size_colon )`.
  - Let `h = MD5(section)` be a 32-char lowercase hex string, then `s = "<SizeOfRawData>:" + h`, and the final `feature = MD5(ASCII(s))` is a 32-char uppercase hex string.

### 3.4 MD5 Implementation (HashFileStream / HashFile)

`ModuleHashFileStream.bas` uses CryptoAPI, feeding data in **32 KB (`BLOCK_SIZE = 32 * 1024`)** chunks:

```
CryptAcquireContext(lCtx, "", "", PROV_RSA_FULL, 0)   ' Acquire default CSP handle
CryptCreateHash(lCtx, CALG_MD5, 0, 0, lHash)          ' ALG_CLASS_HASH|ALG_TYPE_ANY|ALG_SID_MD5
Loop CryptHashData(lHash, chunk, chunk_len, 0)
CryptGetHashParam(lHash, HP_HASHSIZE, ...)            ' Get digest length (16)
CryptGetHashParam(lHash, HP_HASHVAL, ...)             ' Get digest bytes
Concatenate Right("0" & Hex(b), 2) byte by byte into a hex string
CryptDestroyHash / CryptReleaseContext
```

- `HashFileStream(ByteStream() As Byte)`: computes MD5 of an in-memory byte array (for section scanning).
- `HashFile(sFilename)`: computes MD5 of an entire file (for cloud security / black-white list rules, see 6.2, 6.3).

### 3.5 Matching Algorithm (MatchSignature)

The matching logic in `ModuleMatchSignature.bas` is as follows:

1. `sFlagWord = UCase(Left(sHash, 1))` takes the first character of the signature.
2. `Select Case sFlagWord` routes to one of the 16 global arrays `uSignature0` ~ `uSignatureF`, performing `For I = 1 To UBound(...) : If array(I).sHash = sHash Then return sName`.
3. Regardless of the first character, finally **check the fallback bucket `uSignatureG` once more** (holding incremental new signatures).
4. On match return the virus name (`sName`, trimmed by the caller); otherwise return the empty string `""`.

```
Signature sHash (32-char MD5)
        │
        ├─ First char '0'..'F' ──► corresponding uSignatureX array ──► linear compare sHash
        │                                                              ├─ match → return sName
        │                                                              └─ no match → continue
        └─ unconditionally ─────► uSignatureG array ─────────────────► linear compare sHash
                                                                        ├─ match → return sName
                                                                        └─ no match → return ""
```

---

## 4. Core Principle II: Active Defense and API Hooking

The goal of active defense (real-time protection) is "scan a process before it starts, and block it if it is a virus". The author explicitly chose **Ring 3 global DLL injection + API Hooking** over a kernel driver, for the reasons given in Section 3.2 of the book: avoid driver instability, avoid conflicts with similar antivirus products, and keep system overhead low.

### 4.1 Complete Call Chain

```mermaid
sequenceDiagram
    participant U as User / Any Program
    participant D as OnTimeProtectDll<br/>(injected into the process)
    participant M as VB6 Main Program<br/>FormScan.SubClassMessage
    participant S as OnTimeProtectService

    S->>D: LoadLibrary + GetProcAddress("OnTimeProtectON")
    Note over D: SetWindowsHookEx(WH_GETMESSAGE,0)<br/>Inject into all same-bitness processes
    Note over D: DllMain → StartHook()<br/>MinHook Hook CreateProcessW
    U->>D: CreateProcessW(...)
    D->>D: DetourCreateProcessW<br/>FindWindow("Ty2y杀毒软件")
    D->>M: SendMessage(WM_COPYDATA=0x4A, pid, &COPYDATASTRUCT)
    Note over M: Strict mode? → Block<br/>Size>15MB? → Allow<br/>ScanFile(sFile)
    M-->>D: Return 915 (allow) / other (block)
    alt ret == 915
        D->>D: fpCreateProcessW (original) allow
    else ret != 915
        D-->>U: return FALSE block launch
    end
    loop every 100ms
        S->>S: Read Settings.ini [Shield] EnableShield<br/>FindWindow main window
        Note over S: Config is 0 or main window gone → OFF() and exit
    end
```

### 4.2 Starting Protection: ModuleActiveDefense → Service

`FormScan.Form_Load` reads `[Shield] EnableShield` from `Settings.ini`; if it is `1`, it calls `OnTimeProtectON()` (`ModuleActiveDefense.bas`):

- Uses `APIFunctionPresent("GetNativeSystemInfo", "kernel32")` + `GetNativeSystemInfo` to detect `PROCESSOR_ARCHITECTURE_AMD64`;
- On 64-bit systems `ShellExecute` launches `OnTimeProtectService64.exe`, on 32-bit systems `OnTimeProtectService32.exe`;
- `FormSetting` also calls `OnTimeProtectON` when protection is turned on.

`main` in `OnTimeProtectService.cpp`:

```cpp
hMutex = CreateMutex(NULL, FALSE, L"OnTimeProtectDll");
if (GetLastError() == ERROR_ALREADY_EXISTS) { CloseHandle(hMutex); return; }  // singleton
ON();  // Load the matching-bitness DLL, call exported function OnTimeProtectON
while (1) {
    Sleep(100);
    shieldValue = getShieldValue();          // Read settings.ini [Shield] EnableShield
    if (strcmp(shieldValue, "0") == 0) { OFF(); return; }   // protection off → exit
    if (FindWindow(NULL, L"Ty2y杀毒软件") == NULL) { OFF(); return; } // main program exited → exit
}
```

> **Cross-bitness design**: A 32-bit DLL can only be injected into 32-bit processes, and a 64-bit DLL only into 64-bit processes, so both the service and the DLL are built in 32/64 pairs (output names suffixed with `32`/`64`), and the main program selects by OS bitness.

### 4.3 Global Injection and Inline Hooking: OnTimeProtectDll

`OnTimeProtectDll.def` exports two functions: `OnTimeProtectON`, `OnTimeProtectOFF`.

- **Injection**: `OnTimeProtectON()` calls `SetWindowsHookEx(WH_GETMESSAGE, HookProc, hMod, 0)`. A null thread ID + global hook causes the system to map the DLL into all process address spaces; `HookProc` merely passes through `CallNextHookEx`, its real purpose being "using the hook to achieve injection".
- **Hook installation**: `DllMain` calls `StartHook()` on `DLL_PROCESS_ATTACH`, taking over `CreateProcessW` with **MinHook**:

```cpp
MH_Initialize();
MH_CreateHook(&CreateProcessW, &DetourCreateProcessW,
              reinterpret_cast<LPVOID*>(&fpCreateProcessW));
MH_EnableHook(&CreateProcessW);
```

MinHook is more robust than the hand-written 5-byte `0xE9` relative jump (`WriteProcessMemory` patching the function entry) described in the earlier part of the book, automatically handling x64, hot patches, and trampolines.

- **Interception and verdict**: `DetourCreateProcessW` has an identical signature to `CreateProcessW`:

```cpp
HWND hWnd = FindWindow(NULL, L"Ty2y杀毒软件");
if (hWnd != NULL) {
    char *AppName = wtoc(lpApplicationName);      // wide-char to multi-byte
    COPYDATASTRUCT cpd = {0, (DWORD)strlen(AppName), AppName};
    LRESULT ret = SendMessage(hWnd, WM_COPYDATA,
                              (WPARAM)GetCurrentProcessId(), (LPARAM)&cpd);
    if (ret == 915) return fpCreateProcessW(...);  // allow: call original function
    else return FALSE;                             // block: launch fails
} else {
    return fpCreateProcessW(...);                  // no main window found, do not intercept
}
```

`SendMessage` is **synchronously blocking**: the DLL waits here until the main program finishes scanning and returns a result — this is the key to "completing the virus check before the process starts". `WM_COPYDATA` has the system marshal read-only memory across processes, so passing a `char*` pointer is safe.

> **The `915` allow magic number**: This is a private handshake value agreed between the DLL and the VB6 main program (`915` = allow, any other value = block). It runs throughout the book and all the code, and is the "key" to understanding active defense.

### 4.4 Main Program Verdict: SubClassMessage

`FormScan.Form_Load` takes over the main window's message procedure via window subclassing:

```vb
lSubClassOldAddress = GetWindowLong(FormScan.hWnd, -4)   ' GWL_WNDPROC
SetWindowLong hWnd, -4, AddressOf SubClassMessage
```

`SubClassMessage(lHwnd, lMessage, lParentPID, lParam)` in `ModuleSubClass.bas` (corresponding to the standard `hwnd, msg, wParam, lParam` window-procedure parameters):

1. `lParam = &H203` → tray double-click, show the main window centered;
2. `lParam = &H204` → tray right-click, `FormMenu.PopupMenu`;
3. **`lMessage = &H4A` (i.e. `WM_COPYDATA`)** → active-defense core branch:
   - `CopyMemory` extracts the pending program path `sFile` from `COPYDATASTRUCT`;
   - Empty path, nonexistent file, or the program itself → return `915` (allow);
   - `FormSetting.OptionHighShildLevel = True` (strict protection level) → log, pop `FormAlertMessage`, and **do not return 915** (default returns 0), blocking all launches;
   - File `> 15 MB` → return `915` (allow) and log "safe file";
   - `ScanFile(sFile)` hits a virus → log "blocked", pop `FormAlertMessage` ("virus found… intercepted"), do not return 915 → block;
   - No hit → return `915` (allow) and log "no virus detected";
4. `lMessage = WM_TASKBARCREATED` (`RegisterWindowMessage("TaskbarCreated")`) → after Explorer restarts, `AddTrayIcon` rebuilds the tray icon;
5. All other messages are passed to `CallWindowProc(lSubClassOldAddress, ...)`.

### 4.5 Self-Protection (Design Principle)

Sections 3.4 and 5.6.2 of the book design `SafeGuard.dll`: by globally hooking `OpenProcess`, if someone opens the protected PID (passed via the shared data segment `.Shared2`) with `PROCESS_TERMINATE` access, `OpenProcess` is made to return `NULL`, preventing Task Manager and similar tools from terminating the antivirus process.

`ModuleSafeGuard.bas` wraps the two exported functions `SafeGuardON/SafeGuardOFF` (with a special comment on the difference between VC's `true=1` and VB's `True=-1` return values). Passing the current process PID enables self-protection; passing `False` disables it.

---

## 5. Core Principle III: Scanning Engine and Virus Handling

All logic resides in `FormScan.frm`. The software provides **three classic buttons + drag-and-drop + right-click** scan entry points.

### 5.1 Three Scan Modes

| Mode | Entry Event | Target Enumeration |
| --- | --- | --- |
| **Quick Scan (memory scan)** | `ImageMemoryScan_Click` | `CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS)` + `Process32First/Next` to enumerate processes; for each PID, `CreateToolhelp32Snapshot(TH32CS_SNAPMODULE, pid)` + `Module32First/Next` to enumerate loaded modules, taking `szExePath` to `ScanFile` |
| **Full Disk Scan** | `ImageFullDiskScan_Click` | `GetLogicalDriveStrings` obtains all drive letters and pushes them into the `ListFolders` queue |
| **Custom Scan** | `ImageCustomerScan_Click` | `FormSelectFolders` selects drives/directories and pushes them into `ListFolders` |

Additional entry points:
- **Drag-and-drop scan**: `ImageCustomerScan_OLEDragDrop` (`OLEDropMode=1`), iterates `Data.Files`, directories go to `OleScanFolder`, files go to `OleScanFile`.
- **Right-click scan**: `ModuleRightClickMenu` writes `"<exe path> %1"` into `HKCR\*\shell\<menu item name>\command` and `HKCR\Directory\shell\<menu item name>\command` (exact menu item name per source constants), passing the selected path as a command-line argument; the main program enters scanning accordingly (added in v1.0.0, see `更新记录.txt`).

### 5.2 Directory Traversal: ListFolders Queue + DoEvents

`ScanFolder(sFolder)` (and `OleScanFolder`) uses `FindFirstFile(sFolder & "*.*")` / `FindNextFile` / `FindClose` to traverse:

- Subdirectories encountered (excluding `.` and `..`) → appended to `ListFolders`;
- The outer `Do While ListFolders.ListCount <> 0` takes `ListFolders.List(0)` each time, scans it, then `RemoveItem 0`, forming a **breadth-first** traversal;
- `DoEvents` after each entry and checks `bStopScanFlag` (set by the "Stop Scan" button), enabling cancellation at any time and UI responsiveness.

### 5.3 File Type Filtering

Reads `Settings.ini` `[Scan] ScanAllFiles`:
- `1`: call `ScanFile` on all files;
- otherwise call `ScanFile` only on files with extensions `.dll` / `.exe` / `.com` / `.ocx` / `.scr` (since the engine only recognizes PE).

### 5.4 Detection and Handling

When `ScanFile` returns a virus name (non-empty), `lTrojanFiles` is incremented and one of three mutually exclusive configurations is applied:

| Config Key | Behavior |
| --- | --- |
| `ClearVirus` | Directly `DeleteFile(sFile)`, log "cleared" / "clear failed" |
| `AlertVirus` | Modally pop `FormAlertVirus`; user chooses "Clear" (`DeleteFile`) or "Ignore" |
| `IgnoreVirus` | Only log "not cleared" |

During scanning, if `[Scan] CheckLowCPU = 1`, `SetProcessPriority(16384)` (below normal) lowers CPU contention, restored to `SetProcessPriority(32)` (normal) afterward. On completion, `ShowAndRecordScanResult` writes elapsed time, file count, and virus count to `[History]` and pops `FormScanFinish`. While running, `MiniUseMemory()` calls `SetProcessWorkingSetSize(-1, -1)` to trim the working set and reduce memory usage.

---

## 6. Auxiliary Subsystems

### 6.1 Auto-Start and Context Menu (Registry)

- `ModuleAutorun.SetAutoRun` / `StopAutoRun`: writes/deletes the `"HQ"` value under `HKLM\Software\Microsoft\Windows\CurrentVersion\Run`, pointing to its own exe (requires administrator privileges, working with `GetMorePrivilege`).
- `ModuleRightClickMenu.AddFileRightClickMenu` / `AddFolderRightClickMenu` / `DeleteRightClickMenu`: writes `"<path> %1"` into `HKCR\*\shell\<menu item name>\command` and `HKCR\Directory\shell\<menu item name>\command`; deletion must remove non-empty subkeys bottom-up one level at a time.

### 6.2 Cloud Security

Sections 3.2.1/3.2.2 of the book and `ModuleCloudShield.bas` design cloud-based defense: the client uses `HashFile` to take the **whole-file MD5** as the cloud signature, requests `ask.asp?Hash=<md5>` via WinInet, with a response starting with `"Cloud$"` indicating a match, followed by `1/0` (virus/trusted) and a name. The server side is ASP + Access/MSSQL (`select * from Cloud where Hash='...'`). The author advocates "cloud for protection rather than scanning" to avoid network latency slowing down scans.

### 6.3 Black/White List and Quarantine

- **Black/White List** (`FormBlackAndWhiteList.frm` + `ActiveDefense.ini`): uses whole-file MD5 as the rule key, `DefenseFlag=1` allows (white list), `0` blocks (black list); users can add an `.exe` via a file dialog, with rules written to `[Count] MaxID` and the `00001`-numbered keys of `[File]/[Signature]/[Description]/[DefenseFlag]`. The matching logic given in Section 3.5 of the book resides in `SubClassMessage`.
- **Quarantine** (`FormQuarantine.frm` + `Quarantine.ini`): records `[SourceFile]` (original path) and `[QuarantineFile]` (quarantined copy path), supporting `CommandRestore` (`CopyFile` restore then `DeleteFile` the quarantine copy) and `CommandDelete` (permanently delete the quarantine copy).

### 6.4 Privilege Elevation

`ModuleGetMorePrivilege.GetMorePrivilege` enables `SeDebugPrivilege` via `OpenProcessToken` + `LookupPrivilegeValue(SE_DEBUG_NAME)` + `AdjustTokenPrivileges`, so that quick scans can read other processes and their module information.

---

## 7. Configuration and Data File Specifications

All data files reside in `App.Path` (the program's directory), read and written uniformly through `ModuleIniFileOperation`.

### 7.1 Settings.ini

| Section | Key | Meaning |
| --- | --- | --- |
| `[Normal]` | `Skin` | Current skin directory name |
| | `AutoRun` | Whether to auto-start at boot (1/0) |
| | `AutoTray` | Whether to auto-minimize to tray on startup (1/0) |
| `[Scan]` | `CheckLowCPU` | Lower process priority during scans (1/0) |
| | `ScanAllFiles` | Scan all files vs PE files only (1/0) |
| | `ScanPeFiles` | Scan PE files option (written by settings panel) |
| | `ClearVirus` / `AlertVirus` / `IgnoreVirus` | Virus handling method (choose one of three) |
| `[Shield]` | `EnableShield` | Active defense switch (1/0), **read by Service every 100ms** |
| | `EnableAlertMessage` / `AutoCloseAlertMessage` / `AutoCloseAlertMessageInterval` | Defense alerts and auto-close |
| | `ShieldLevel` | Protection level (1 = normal, 2 = strict) |
| `[Update]` | `AutoUpdate` / `AutoUpdateIntervel` | Auto-update switch and interval (hours, 1/3/5) |
| `[History]` | `LastScanUsedTime` / `LastScanFiles` / `LastDetectedSpywares` | Last scan statistics |

### 7.2 Version.ini

`[Version]` section: `WholeVersion` (overall version number, used for update comparison), `SoftwareVersion` (software version), `SignatureVersion` (signature database version). Periodically refreshed for display by `FormScan.TimerUpdateRefresh`.

### 7.3 ActiveDefense.ini / Quarantine.ini

See Section 6.3.

### 7.4 *.sig Signature Database

See Section 3.2: 17 files, 66-byte fixed-length records.

---

## 8. Automatic Update Mechanism

Implemented in `FormUpdate.frm` and `UserControlUpdate.ctl`.

### 8.1 Update Check Protocol

Accesses `update.txt` on the update server (the hardcoded URL in `FormUpdate.CommandUpdate_Click` is per source); `DetectUpdateFile` expects the response format:

```
"Update" (fixed 6-byte marker) + overall version (6 digits) + file_to_update_1 + "$" + file_2 + "$" ...
```

- Verify `Left(content, 6) == "Update"`, otherwise treat as a server error;
- Take the next 6 digits as the new `WholeVersion`, compare with `lOldWholeVersion` in `Version.ini`: if `<=`, "already the latest version";
- Split the remainder by `"$"` to obtain the list of files to download (`ListUpdate`).

### 8.2 Download and File Replacement

- Each file URL = `.../update/<filename>`, saved locally as `App.Path & "\" & filename`, performed by `UserControlUpdate`:
  - `Init()`: `InternetOpen` → `InternetOpenUrl` → `HttpQueryInfo(HTTP_QUERY_CONTENT_LENGTH=21)` to fetch response headers;
  - `StartUpdate()`: uses `InternetReadFile` to write `<target>.bak` in 1024-byte chunks, raising `DownloadProcess` per chunk to report progress; once downloaded bytes match `Content-Length`, deletes the original file and atomically replaces it via `Name <bak> As <target>`, finally raising `DownLoadFinish`;
  - `GetHeader()`: manually parses `Content-Length` / `Content-Type` and other response headers.
- **Replacing a running exe**: before downloading, `MoveFileEx(filename, RndChr(6), 1)` renames the old exe to a 6-character random name (`RndChr` generates uppercase letters), working around the OS restriction on deleting/overrunning a running file; after download, `WinExec(sRunFile, 1)` executes the new exe.
- **Automatic updates**: `Form_Load` enables/disables `TimerAutoUpdate` based on `[Update] AutoUpdate`, incrementing `lCurrentSecond` each second; when it reaches `AutoUpdateIntervel * 3600` seconds, `CommandUpdate_Click` is triggered (running hidden, then popping `FormAlertMessage` listing updated files); the `FormUpdate.Hide` call in `FormScan` is what activates the auto-update timer at startup.

---

## 9. UI and Skinning Mechanism

- **Bitmap control replacement**: Forms have no system border appearance; buttons are built from overlapping `Image` controls (e.g., `ImageExit(0/1/2)` for normal/hover/pressed states), switching `.Visible` and `.Picture` to create interaction effects; borderless forms are dragged via `ReleaseCapture + SendMessage(WM_NCLBUTTONDOWN=0xA1, HTCAPTION=2, 0)` in `Form_MouseDown`.
- **Skinning**: All skin resources are stored in `Skin\<skin name>\` (e.g., `Scan.bmp`, `Exit0.bmp`, `Setting2.bmp`). `FormSkin.InitSkins` enumerates subdirectories under `Skin\` using `FindFirstFile/FindNextFile` to populate a dropdown; on selection, sets the global `sSkin` and calls `ReSkinAll()` (`ModulePublicFunctions`), which triggers each form's `ReSkinMe()` to reload bitmaps via `LoadPicture`; the skin name is written to `[Normal] Skin`.
- **Borderless owner-drawn button control**: `Command.ctl` is a UserControl that owner-draws XP/Mac/Longhorn/Office-style buttons (based on GDI `FillRect`/`FrameRect`/`DrawText`/`SetWindowRgn` etc.) with an `XpTypes` color-scheme enum — generic reusable control code.
- **Tray icon**: `ModuleTrayIcon` loads `Ty2yAntiVirus.ico` via `Shell_NotifyIcon(NIM_ADD/NIM_DELETE)`, with callback message `TRAY_CALLBACK = WM_USER + 1001`; combined with `RegisterWindowMessage("TaskbarCreated")` to rebuild the icon after Explorer restarts.

---

## 10. Key Win32 API Quick Reference

| Domain | API | DLL | Purpose |
| --- | --- | --- | --- |
| Crypto hash | `CryptAcquireContext` / `CryptCreateHash` / `CryptHashData` / `CryptGetHashParam` | advapi32 | MD5 signature computation |
| File I/O | `CreateFile` / `ReadFile` / `SetFilePointer` / `GetFileSizeEx` / `CloseHandle` | kernel32 | PE header and section reading |
| File enumeration | `FindFirstFile` / `FindNextFile` / `FindClose` | kernel32 | Directory traversal, skin enumeration |
| Process/module | `CreateToolhelp32Snapshot` / `Process32First/Next` / `Module32First/Next` | kernel32 | Quick scan enumerating in-memory modules |
| Process privilege | `OpenProcessToken` / `LookupPrivilegeValue` / `AdjustTokenPrivileges` | advapi32 | Enable SeDebugPrivilege |
| Process priority | `OpenProcess` / `SetPriorityClass` | kernel32 | Lower scan CPU usage |
| Window subclassing | `GetWindowLong` / `SetWindowLong` / `CallWindowProc` | user32 | Take over messages, receive WM_COPYDATA |
| IPC | `FindWindow` / `SendMessage` / `WM_COPYDATA` | user32 | DLL ↔ main program verdict handshake |
| Global hook | `SetWindowsHookEx` / `UnhookWindowsHookEx` / `CallNextHookEx` | user32 | Inject DLL into all processes |
| Inline hook | `MH_Initialize` / `MH_CreateHook` / `MH_EnableHook` | MinHook | Take over CreateProcessW |
| Tray | `Shell_NotifyIcon` / `LoadImage` / `RegisterWindowMessage` | shell32 / user32 | Tray icon and rebuild |
| Network | `InternetOpen` / `InternetOpenUrl` / `InternetReadFile` / `HttpQueryInfo` | wininet | Updates and cloud query |
| Registry | `RegCreateKey` / `RegSetValueEx` / `RegDeleteValue` / `RegDeleteKey` | advapi32 | Auto-start, context menu |
| Memory optimization | `SetProcessWorkingSetSize` | kernel32 | Trim working set |
| Icons | `SHGetFileInfo` / `OleCreatePictureIndirect` | shell32 / oleaut32 | File icon to Picture |

---

## 11. Build and Deployment

### 11.1 Build Outputs

| Project | Tool | Output |
| --- | --- | --- |
| `Ty2yAntiVirus.vbp` | Visual Basic 6.0 | `bin\Ty2yAntiVirus.exe` (`Path32=bin`) |
| `OnTimeProtectDll.vcxproj` | VS2010 (v140), Release Win32/x64 + NuGet `minhook 1.3.3` | `OnTimeProtectDll32.dll` / `OnTimeProtectDll64.dll` |
| `OnTimeProtectService.vcxproj` | VS2010 (v140_xp for Release), Release Win32/x64 | `OnTimeProtectService32.exe` / `OnTimeProtectService64.exe` |

`OnTimeProtectDll.vcxproj` distinguishes bitness in Release via `<OutputFile>$(OutDir)$(TargetName)32/64$(TargetExt)</OutputFile>`; exports `OnTimeProtectON`/`OnTimeProtectOFF` via `.def`; links `libMinHook.x86.lib` / `libMinHook.x64.lib` (imported by `minhook.targets`).

### 11.2 Runtime External Dependencies (obtained from the official installation package)

- Signature database: `0.sig`~`9.sig`, `A.sig`~`F.sig`, `G.sig`
- Configuration: `Settings.ini`, `Version.ini`, optional `ActiveDefense.ini`, `Quarantine.ini`
- Skins: `Skin\<skin name>\*.bmp`
- Resources: `Ty2yAntiVirus.ico`, `alert.wav`, `notify.wav`, `software.html`
- Protection components: `OnTimeProtectService32/64.exe`, `OnTimeProtectDll32/64.dll`
- Optional components: `SafeGuard.dll`, `MsgCallBack.dll`

### 11.3 Packaging and Privilege Requirements

Because auto-start writes to `HKLM\...\Run`, enables `SeDebugPrivilege`, and injects into system processes, the main program and protection service normally require **administrator privileges**; under UAC on Vista and later, a manifest requesting `requireAdministrator` is also needed to reliably write to HKLM and inject into high-integrity processes.

---

## 12. Development Guide

To continue development on this project, the following entry points are recommended:

1. **Understand the mainline**: First read `FormScan.Form_Load` → `ScanFolder`/`ImageMemoryScan_Click` → `ModulePeOperation.ScanFile` → `ModuleHashFileStream` → `ModuleLoadSignatures` → `ModuleMatchSignature` to trace the "detection" loop; then read `ModuleActiveDefense` → `OnTimeProtectService.cpp` → `OnTimeProtectDll.cpp` → `ModuleSubClass.SubClassMessage` to trace the "protection" loop.
2. **Cross-reference the book**: The companion PDF *Antivirus Software Development* walks through the same code segment by segment, making it the best resource for understanding design intent (why bucket by first character, why only hook CreateProcess, why use 915).
3. **Feature extension**: Combining `FormBlackAndWhiteList`, `FormQuarantine`, `ModuleCloudShield` and other modules, you can extend black/white list matching, `CloudMatch` cloud queries, and quarantine handling, integrating with `SubClassMessage` and the virus-handling branches of `FormScan`.
4. **Technology evolution directions**: As needed, migrate to modern compilers/languages, introduce driver-level minifilter file protection, switch signatures to a hash index, add 64-bit tray and UAC manifest support, and so on.

---

## 13. Appendix

### 13.1 Source-to-Function Quick Reference

| What you want to know | Where to look |
| --- | --- |
| How the program starts, loads signatures, installs hooks | `FormScan.frm: Form_Load` |
| How virus signatures are computed | `ModulePeOperation.bas: ScanSections` + `ModuleHashFileStream.bas: HashFileStream` |
| What the signature database looks like and how it is read | `ModuleLoadSignatures.bas` |
| How a hash is judged to be a virus | `ModuleMatchSignature.bas: MatchSignature` |
| How active defense launches the 32/64-bit service | `ModuleActiveDefense.bas: OnTimeProtectON` |
| Global injection and hooking | `OnTimeProtectDll.cpp: DllMain / StartHook / OnTimeProtectON` |
| How the DLL queries the main program after interception | `OnTimeProtectDll.cpp: DetourCreateProcessW` |
| How the main program decides allow/block | `ModuleSubClass.bas: SubClassMessage` |
| How the service guards itself and exits | `OnTimeProtectService.cpp: main` |
| The three scan modes and directory traversal | `FormScan.frm: ImageMemoryScan_Click / ImageFullDiskScan_Click / ScanFolder` |
| Settings read/write | `FormSetting.frm` + `ModuleIniFileOperation.bas` |
| Update protocol and download | `FormUpdate.frm` + `UserControlUpdate.ctl` |
| Skinning | `ModulePublicFunctions.bas: ReSkinAll` + `FormSkin.frm` |

### 13.2 Glossary

| Term | Meaning |
| --- | --- |
| `.sig` | Signature database file, 17 files total (`0~9`, `A~F`, `G`) |
| `Signature` | 66-byte fixed-length signature record (hash32 + name32 + CRLF2) |
| `915` | Private "allow" magic-number return value agreed between DLL and main program |
| `WM_COPYDATA (0x4A)` | Cross-process read-only data passing message, used by the DLL to query the main program |
| `WH_GETMESSAGE` | Global message hook type, used to inject the DLL into all processes |
| `MinHook` | Open-source x86/x64 inline hooking library (NuGet `minhook 1.3.3`) |
| `CALG_MD5` | CryptoAPI identifier for the MD5 hash algorithm |
| `G.sig` / `G bucket` | Fallback bucket holding recent incremental signatures, always checked once more during matching |
| `ActiveDefense.ini` | Black/white list rule file (keyed by whole-file MD5) |
| `SeDebugPrivilege` | Debug privilege allowing access to other processes' memory |

---

*This document was written from static analysis of the source code together with the author's companion book *Antivirus Software Development*; all conclusions can be verified at the file locations cited above.*
