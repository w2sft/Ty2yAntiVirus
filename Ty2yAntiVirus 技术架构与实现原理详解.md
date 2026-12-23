# Ty2yAntiVirus 技术架构与实现原理详解

> **副标题**：VB6 + MinHook 轻量级 Windows 杀毒软件源码级剖析
> **文档类型**：面向开发者的技术开发文档（Developer Technical Guide）
> **适用读者**：需要理解、维护或二次开发本项目的程序员
> **代码基线**：`Ty2yAntiVirus.vbp` v1.0.7（MajorVer=1, MinorVer=0, RevisionVer=7），配套参考书《杀毒软件开发》（王丽文 著，2013）
> **开源协议**：GPL（详见 `LICENSE`）

---

## 目录

1. [项目概览](#1-项目概览)
2. [整体架构](#2-整体架构)
3. [核心原理一：特征码病毒检测引擎](#3-核心原理一特征码病毒检测引擎)
4. [核心原理二：主动防御与 API Hook](#4-核心原理二主动防御与-api-hook)
5. [核心原理三：扫描引擎与病毒处置](#5-核心原理三扫描引擎与病毒处置)
6. [辅助子系统](#6-辅助子系统)
7. [配置与数据文件规范](#7-配置与数据文件规范)
8. [自动升级机制](#8-自动升级机制)
9. [界面与换肤机制](#9-界面与换肤机制)
10. [关键 Win32 API 速查](#10-关键-win32-api-速查)
11. [编译构建与运行部署](#11-编译构建与运行部署)
12. [二次开发指引](#12-二次开发指引)
13. [附录](#13-附录)

---

## 1. 项目概览

### 1.1 这是什么

Ty2yAntiVirus（界面品牌"Ty2y杀毒软件"）是一款面向 Windows 的**轻量级单机杀毒软件**。其设计哲学是"小巧、轻便、无驱动、无多余进程"：不使用内核驱动、不接管文件/注册表等大量系统操作，仅在用户态（Ring 3）实现特征码查杀与进程启动拦截，以最小化对系统性能的影响。

作者为王丽文，本项目为其十多年前开发杀毒软件时所使用的工程源码，配套有 302 页的技术书籍《杀毒软件开发》，书中对同一套代码逐段做了讲解，是理解本项目的权威参考资料。

### 1.2 技术栈

| 层次 | 技术 | 说明 |
| --- | --- | --- |
| 主程序 | **Visual Basic 6.0** | 全部 UI、扫描调度、配置、升级逻辑；工程文件 `Ty2yAntiVirus.vbp` |
| 主动防御 DLL | **VC++ (VS2010, v140 / v140_xp)** | `OnTimeProtectDll.cpp`，基于 **MinHook 1.3.3** 做 `CreateProcessW` 内联 Hook |
| 防护服务进程 | **VC++ (VS2010)** | `OnTimeProtectService.cpp`，加载 DLL、安装全局钩子、守护配置 |
| 哈希算法 | **WinCrypto API (CryptoAPI)** | `advapi32.dll` 的 `CryptAcquireContext` / `CryptCreateHash` / `CryptHashData` / `CryptGetHashParam`，算法为 **CALG_MD5** |
| 进程/文件枚举 | **Toolhelp32 + FindFirstFile** | `kernel32.dll` |
| 跨进程通信 | **WM_COPYDATA + 窗口子类化** | 自定义窗口过程 `SubClassMessage` |
| 网络通信 | **WinInet** | `wininet.dll`，用于升级与（预留的）云安全查询 |
| 界面皮肤 | **BMP 位图替换控件法** | `Skin\<皮肤名>\*.bmp` 动态 `LoadPicture` |

> 一句话概括技术路线：**VB6 负责"查杀与决策"，VC++ DLL 负责"拦截与注入"，两者通过 `WM_COPYDATA` 消息和 `915` 魔数握手，特征码采用"PE 节大小 + 节 MD5"再做一次 MD5 的 32 位定长哈希并按首字母分桶存储。**

### 1.3 目录结构

```
Ty2yAntiVirus-master/
├── Ty2yAntiVirus.vbp          # VB6 工程主文件（入口 FormScan）
├── Ty2yAntiVirus.vbw          # VB6 工作区文件（窗体位置）
├── Command.ctl / .ctx         # 自绘 XP 风格按钮 UserControl
├── UserControlUpdate.ctl/.ctx # 升级下载 UserControl（WinInet 流式下载）
├── Form*.frm / .frx           # 16 个窗体（源码 + 二进制资源）
├── Module*.bas                # 17 个标准模块
├── OnTimeProtect/             # VC++ 解决方案（VS2010）
│   ├── OnTimeProtect.sln
│   ├── OnTimeProtectDll/      # 全局钩子 + MinHook 拦截 DLL
│   │   ├── OnTimeProtectDll.cpp
│   │   ├── OnTimeProtectDll.def   # 导出 OnTimeProtectON/OFF
│   │   └── packages.config        # minhook 1.3.3
│   └── OnTimeProtectService/  # 宿主/守护 EXE
│       └── OnTimeProtectService.cpp
├── 《杀毒软件开发》.pdf         # 作者配套技术书（代码逐段讲解）
├── 更新记录.txt                # v0.0.2 ~ v1.0.5 更新日志
├── LICENSE                    # GPL 授权
└── README.md
```

> **重要说明**：仓库中只含源码，不含病毒库（`*.sig`）、皮肤（`Skin\`）、配置（`Settings.ini`、`Version.ini`）、图标、音效等运行时外部文件，需从官网下载安装包后获取（详见 `README.md` 与第 11 节）。

---

## 2. 整体架构

### 2.1 分层架构

```mermaid
flowchart TB
    subgraph Ring3["用户态 (Ring 3)"]
        subgraph AV["VB6 主程序 Ty2yAntiVirus.exe"]
            UI["UI 层<br/>FormScan / FormSetting / FormSkin ..."]
            ENGINE["查杀引擎<br/>ModulePeOperation + ModuleHashFileStream<br/>+ ModuleLoadSignatures + ModuleMatchSignature"]
            CONFIG["配置与持久化<br/>ModuleIniFileOperation"]
            UI --> ENGINE
            UI --> CONFIG
        end
        subgraph DEF["主动防御子系统 (VC++)"]
            SVC["OnTimeProtectService32/64.exe<br/>加载 DLL / 轮询配置 / 守护"]
            DLL["OnTimeProtectDll32/64.dll<br/>注入全部进程 / MinHook CreateProcessW"]
            SVC -->|LoadLibrary + OnTimeProtectON| DLL
        end
        SIG[("病毒库 0~9,A~F,G.sig")]
        INI[("Settings.ini / Version.ini<br/>ActiveDefense.ini / Quarantine.ini")]
    end
    K32[("Windows API<br/>kernel32 / advapi32 / user32 / shell32 / wininet")]

    ENGINE --> SIG
    CONFIG --> INI
    SVC --> INI
    UI --> K32
    ENGINE --> K32
    DLL -->|"WM_COPYDATA (0x4A)<br/>等待返回值 915"| UI
    DLL --> K32
```

### 2.2 进程与线程模型

- **单进程主程序**：`Form_Load` 通过 `App.PrevInstance` 防止重复运行；`App.TaskVisible = False` 使其在任务管理器"应用程序"页隐藏；主逻辑基于 VB6 单线程 + `DoEvents` 协作式让出，扫描循环中大量调用 `DoEvents` 以保持界面响应与取消能力。
- **常驻守护进程**：开启防护时由主程序 `ShellExecute` 拉起 `OnTimeProtectService32/64.exe`，它通过命名互斥体 `OnTimeProtectDll` 保证单例，主循环每 100ms 轮询配置与主窗口存在性，条件不满足则卸载钩子并退出。
- **全局注入**：DLL 通过 `SetWindowsHookEx(WH_GETMESSAGE, ..., 0)` 注入到系统所有（同位数）进程，在每个被注入进程的地址空间内独立 Hook `CreateProcessW`。

### 2.3 两条核心数据流

1. **查杀流（主动触发）**：用户点扫描按钮 → 枚举目标文件 → `ScanFile` → 解析 PE 节 → 双重 MD5 生成特征码 → `MatchSignature` 分桶查表 → 命中返回病毒名 → 按配置执行删除/弹窗/忽略。
2. **防护流（被动拦截）**：任意进程调用 `CreateProcessW` → DLL Detour 暂停 → `SendMessage(WM_COPYDATA)` 同步询问主程序 → 主程序 `SubClassMessage` 调 `ScanFile` → 返回 `915`（放行）或非 `915`（阻止）→ Detour 据此调用原函数或返回 `FALSE`。

### 2.4 模块清单

VB6 标准模块（`.bas`）：

| 模块 | 职责 |
| --- | --- |
| `ModulePublicVariables` | 全局变量：`lSubClassOldAddress`、`bEnableUnloadForm`、`bDoCustmerScan`、`sSkin` |
| `ModulePublicFunctions` | `TrimNull`、`TrueEnd`（完整退出）、`MiniUseMemory`、`RndChr`、`ReSkinAll` |
| `ModuleIniFileOperation` | `ReadIni` / `WriteIni`，封装 `GetPrivateProfileString` / `WritePrivateProfileString` |
| `ModuleHashFileStream` | `HashFileStream`（字节流 MD5）、`HashFile`（整文件 MD5） |
| `ModuleLoadSignatures` | `CheckSignatureFile` / `LoadSignatures`，定义 `Signature` 结构与 17 个特征码数组 |
| `ModuleMatchSignature` | `MatchSignature`，按首字符分桶的线性匹配 |
| `ModulePeOperation` | `ScanFile` / `ScanSections`，PE 解析与节特征码扫描（**查杀引擎核心**） |
| `ModuleActiveDefense` | `OnTimeProtectON`，判断系统位数并拉起对应防护服务 |
| `ModuleSubClass` | `SubClassMessage`，子类化窗口过程：接收 DLL 消息、托盘消息、重建托盘图标 |
| `ModuleTrayIcon` | `AddTrayIcon` / `RemoveTrayIcon` |
| `ModuleAutorun` | `SetAutoRun` / `StopAutoRun`，改写 HKLM Run 键 |
| `ModuleGetMorePrivilege` | `GetMorePrivilege`，启用 `SeDebugPrivilege` |
| `ModuleProcessPriority` | `SetProcessPriority`，扫描时降低/恢复进程优先级 |
| `ModuleGetFileIcon` | `GetFileIcon` / `IconToPicture`，`SHGetFileInfo` + `OleCreatePictureIndirect` |
| `ModuleRightClickMenu` | 关联/解除资源管理器右键菜单（注册表） |
| `ModuleSafeGuard` | 封装 `SafeGuard.dll` 自保护 |
| `ModuleCloudShield` | `CloudMatch` 云查询 |

窗体（`.frm`，代码部分均在 `Attribute VB_Name` 之后）：

| 窗体 | 职责 |
| --- | --- |
| `FormScan` | 主界面与扫描调度（约 1900 行代码，程序入口） |
| `FormSetting` | 设置面板，读写 `Settings.ini` |
| `FormMenu` | 托盘/右键弹出菜单 |
| `FormUpdate` | 手动与自动升级 |
| `FormAlertVirus` | 扫描发现病毒时的处理弹窗 |
| `FormAlertMessage` | 防护拦截/升级完成的信息提示弹窗（可自动关闭） |
| `FormSelectFolders` | 自定义扫描目标选择 |
| `FormScanFinish` | 扫描完成/中止提示 |
| `FormSkin` | 换肤选择 |
| `FormAbout` | 关于窗口 |
| `FormActiveDefense` / `FormBlackAndWhiteList` / `FormQuarantine` / `FormRightClickScanResult` / `FormSoftware` | 主动防御拦截、黑白名单、隔离区管理、右键扫描结果与常用软件展示窗体 |

---

## 3. 核心原理一：特征码病毒检测引擎

这是整个软件最核心的技术，全部由 4 个模块协作完成：`ModulePeOperation` → `ModuleHashFileStream` → `ModuleLoadSignatures` → `ModuleMatchSignature`。

### 3.1 设计思想：节指纹 + 双重 MD5

传统特征码是"从病毒样本中挑一段特征字节串"。本项目采用一种更紧凑、加密的变体：

- **病毒特征来源**：PE 文件的某个节（Section）的"大小 + 内容 MD5"。
- **加密/定长化**：把 `节大小:节MD5` 这个字符串再做一次 MD5，得到固定 32 位十六进制字符串，作为该节的最终特征码（即哈希的哈希）。这样既起到了"保密、防止特征码被直接套用"的作用，又让所有特征码长度统一，便于定长存储与整块读取。
- **命名规范**：特征码后附 32 字节定长的病毒名（如 `Trojan.OnlineGame-1376`、`Virus.Spy-62220`），不足补空格。
- **分桶加速**：按最终特征码的**首字母（0~9, A~F）**把 16 类特征码分散到 16 个 `.sig` 文件，匹配时只在线性扫描对应桶，理论提速约 16 倍；另有第 17 个 `G.sig` 桶存放近期新增特征码，日常增量升级只下载小文件，累积到一定量再重新归类到 16 个主桶。

### 3.2 病毒库文件格式

文件：`0.sig` ~ `9.sig`、`A.sig` ~ `F.sig`、`G.sig`（共 17 个，后缀 `.sig` = signature）。

每条记录定长 **66 字节**，对应 `ModuleLoadSignatures.bas` 中的结构：

```vb
Private Type Signature
    sHash   As String * 32   ' 32 位十六进制特征码（最终 MD5）
    sName   As String * 32   ' 病毒名称，定长 32 字节，不足补空格
    sVbCrlf As String * 2    ' 回车换行 Chr(13) & Chr(10)
End Type
```

即 `32 + 32 + 2 = 66` 字节/条。因此加载时无需逐条解析，直接：

```vb
lFileLen = LOF(lFile)
ReDim uSignature0(1 To lFileLen / 66) As Signature
Get lFile, , uSignature0          ' 一次性把整个文件读入定长结构数组
```

`CheckSignatureFile()` 校验 0~9 与 A~G（ASCII 65~71）共 17 个文件是否齐全；`LoadSignatures()` 逐一加载并返回总特征码数，在主窗体 `Form_Load` 末尾调用一次。

### 3.3 特征码生成流程（ScanSections）

`ModulePeOperation.bas` 中 `ScanFile(sFile)` 先做两道快速过滤：

1. **大小过滤**：`GetFileSizeEx` 取文件大小，若 `> 15 MB` 直接放行（作者认为如此大的文件不可能是病毒，同时避免大文件拖慢扫描）。
2. **PE 头校验**：读取 `IMAGE_DOS_HEADER`，检查 `Magic == "MZ"`；按 `lfanew` 跳到 PE 签名处，检查 `"PE\0\0"`。非 PE 文件直接跳过。

通过校验后调用 `ScanSections(hFile)`，解析 DOS 头 → 文件头（`NumberOfSections`，要求 1~99）→ 可选头 → 节表数组 `IMAGE_SECTION_HEADER()`，然后遍历每个节：

```vb
If uSections(I).SizeOfRawData > 0 And (uSections(I).SizeOfRawData / 1024 / 1024) <= 10 Then
    ReDim bTempMemory(1 To uSections(I).SizeOfRawData) As Byte
    SetFilePointer hFile, ByVal uSections(I).PointerToRawData, 0, 0
    ReadFile hFile, bTempMemory(1), uSections(I).SizeOfRawData, lBytesRead, ByVal 0&

    ' 第一层：节内容 MD5，与节大小拼接
    sTargetStr = uSections(I).SizeOfRawData & ":" & LCase(HashFileStream(bTempMemory))
    bTempStrByte = sTargetStr
    ' 第二层：对拼接串再取 MD5，得到最终 32 位特征码
    sTargetStr = HashFileStream(bTempStrByte)

    sMatchResult = MatchSignature(sTargetStr)
    If sMatchResult <> "" Then
        ScanSections = Trim(sMatchResult)   ' 命中，返回病毒名
        Exit Function
    End If
End If
```

要点：
- 单个节上限 **10 MB**（`SizeOfRawData / 1024 / 1024 <= 10`），防止异常节消耗内存。
- 每节处理前 `DoEvents`，避免 CPU 长时间占用与界面卡死。
- 算法示意：`feature = MD5( MD5(section_raw_bytes)_as_hex_lower_prefixed_by_section_size_colon )`。
  - 设 `h = MD5(section)` 为 32 位小写十六进制串，则 `s = "<SizeOfRawData>:" + h`，最终 `feature = MD5(ASCII(s))` 为 32 位大写十六进制串。

### 3.4 MD5 实现（HashFileStream / HashFile）

`ModuleHashFileStream.bas` 使用 CryptoAPI，以 **32 KB (`BLOCK_SIZE = 32 * 1024`)** 分块 feeding：

```
CryptAcquireContext(lCtx, "", "", PROV_RSA_FULL, 0)   ' 获取默认 CSP 句柄
CryptCreateHash(lCtx, CALG_MD5, 0, 0, lHash)          ' ALG_CLASS_HASH|ALG_TYPE_ANY|ALG_SID_MD5
循环 CryptHashData(lHash, 块, 块长, 0)
CryptGetHashParam(lHash, HP_HASHSIZE, ...)            ' 取摘要长度(16)
CryptGetHashParam(lHash, HP_HASHVAL, ...)             ' 取摘要字节
逐字节 Right("0" & Hex(b), 2) 拼接成十六进制字符串
CryptDestroyHash / CryptReleaseContext
```

- `HashFileStream(ByteStream() As Byte)`：对内存字节数组求 MD5（供节扫描用）。
- `HashFile(sFilename)`：对整文件求 MD5（供云安全/黑白名单规则用，见 6.2、6.3）。

### 3.5 匹配算法（MatchSignature）

`ModuleMatchSignature.bas` 的匹配逻辑如下：

1. `sFlagWord = UCase(Left(sHash, 1))` 取特征码首位。
2. `Select Case sFlagWord` 路由到 `uSignature0` ~ `uSignatureF` 共 16 个全局数组之一，执行 `For I = 1 To UBound(...) : If 数组(I).sHash = sHash Then 返回 sName`。
3. 无论首位为何，最后**再查一次兜底桶 `uSignatureG`**（存放增量新特征码）。
4. 命中返回病毒名（`sName`，调用方会 `Trim` 去尾部空格），未命中返回空串 `""`。

```
特征码 sHash (32位MD5)
        │
        ├─ 首位 '0'..'F' ──► 对应 uSignatureX 数组 ──► 线性比对 sHash
        │                                              ├─ 命中 → 返回 sName
        │                                              └─ 未命中 → 继续
        └─ 无条件 ────────► uSignatureG 数组 ─────────► 线性比对 sHash
                                                        ├─ 命中 → 返回 sName
                                                        └─ 未命中 → 返回 ""
```

---

## 4. 核心原理二：主动防御与 API Hook

主动防御（实时防护）目标是"在进程启动前先查毒，是病毒则阻止"。作者明确选择 **Ring 3 全局 DLL 注入 + API Hook**，而非内核驱动，理由见书中 3.2 节：避免驱动不稳定、避免与同类杀软冲突、系统开销小。

### 4.1 完整调用链

```mermaid
sequenceDiagram
    participant U as 用户/任意程序
    participant D as OnTimeProtectDll<br/>(注入到该进程)
    participant M as VB6 主程序<br/>FormScan.SubClassMessage
    participant S as OnTimeProtectService

    S->>D: LoadLibrary + GetProcAddress("OnTimeProtectON")
    Note over D: SetWindowsHookEx(WH_GETMESSAGE,0)<br/>注入所有同位数进程
    Note over D: DllMain → StartHook()<br/>MinHook Hook CreateProcessW
    U->>D: CreateProcessW(...)
    D->>D: DetourCreateProcessW<br/>FindWindow("Ty2y杀毒软件")
    D->>M: SendMessage(WM_COPYDATA=0x4A, pid, &COPYDATASTRUCT)
    Note over M: 严格模式? → 阻止<br/>大小>15MB? → 放行<br/>ScanFile(sFile)
    M-->>D: 返回 915(放行) / 其他(阻止)
    alt ret == 915
        D->>D: fpCreateProcessW(原始函数) 放行
    else ret != 915
        D-->>U: return FALSE 阻止启动
    end
    loop 每 100ms
        S->>S: 读 Settings.ini [Shield] EnableShield<br/>FindWindow 主窗口
        Note over S: 配置为 0 或主窗口消失 → OFF() 并退出
    end
```

### 4.2 启动防护：ModuleActiveDefense → Service

`FormScan.Form_Load` 读取 `Settings.ini` 的 `[Shield] EnableShield`，若为 `1` 则调用 `OnTimeProtectON()`（`ModuleActiveDefense.bas`）：

- 用 `APIFunctionPresent("GetNativeSystemInfo", "kernel32")` + `GetNativeSystemInfo` 判断 `PROCESSOR_ARCHITECTURE_AMD64`；
- 64 位系统 `ShellExecute` 启动 `OnTimeProtectService64.exe`，32 位启动 `OnTimeProtectService32.exe`；
- `FormSetting` 开启防护时也会调用 `OnTimeProtectON`。

`OnTimeProtectService.cpp` 的 `main`：

```cpp
hMutex = CreateMutex(NULL, FALSE, L"OnTimeProtectDll");
if (GetLastError() == ERROR_ALREADY_EXISTS) { CloseHandle(hMutex); return; }  // 单例
ON();  // 加载对应位数 DLL，调用导出函数 OnTimeProtectON
while (1) {
    Sleep(100);
    shieldValue = getShieldValue();          // 读 settings.ini [Shield] EnableShield
    if (strcmp(shieldValue, "0") == 0) { OFF(); return; }   // 关闭防护则退出
    if (FindWindow(NULL, L"Ty2y杀毒软件") == NULL) { OFF(); return; } // 主程序退出则退出
}
```

> **跨位数设计**：32 位 DLL 只能注入 32 位进程，64 位 DLL 只能注入 64 位进程，因此服务与 DLL 均编译出 32/64 两套（输出名带 `32`/`64` 后缀），由主程序按系统位数选择。

### 4.3 全局注入与内联 Hook：OnTimeProtectDll

`OnTimeProtectDll.def` 导出两个函数：`OnTimeProtectON`、`OnTimeProtectOFF`。

- **注入**：`OnTimeProtectON()` 调用 `SetWindowsHookEx(WH_GETMESSAGE, HookProc, hMod, 0)`。空线程 ID + 全局钩子会使系统将 DLL 映射到所有进程地址空间；`HookProc` 仅透传 `CallNextHookEx`，其真正作用是"借钩子完成注入"。
- **Hook 安装**：`DllMain` 在 `DLL_PROCESS_ATTACH` 时调用 `StartHook()`，用 **MinHook** 接管 `CreateProcessW`：

```cpp
MH_Initialize();
MH_CreateHook(&CreateProcessW, &DetourCreateProcessW,
              reinterpret_cast<LPVOID*>(&fpCreateProcessW));
MH_EnableHook(&CreateProcessW);
```

用 MinHook 相比书中早期的手写 5 字节 `0xE9` 相对跳转（`WriteProcessMemory` 改函数入口）更稳定，能自动处理 x64、热补丁与蹦床（trampoline）。

- **拦截与裁决**：`DetourCreateProcessW` 参数与 `CreateProcessW` 完全一致：

```cpp
HWND hWnd = FindWindow(NULL, L"Ty2y杀毒软件");
if (hWnd != NULL) {
    char *AppName = wtoc(lpApplicationName);      // 宽字符转多字节
    COPYDATASTRUCT cpd = {0, (DWORD)strlen(AppName), AppName};
    LRESULT ret = SendMessage(hWnd, WM_COPYDATA,
                              (WPARAM)GetCurrentProcessId(), (LPARAM)&cpd);
    if (ret == 915) return fpCreateProcessW(...);  // 放行：调用原函数
    else return FALSE;                             // 阻止：启动失败
} else {
    return fpCreateProcessW(...);                  // 找不到主窗口则不拦截
}
```

`SendMessage` 是**同步阻塞**的：DLL 在此等待主程序扫描完毕并返回结果，这正是"进程启动前完成查毒"的关键。`WM_COPYDATA` 由系统负责跨进程封送只读内存，因此传递 `char*` 指针是安全的。

> **915 放行魔数**：这是 DLL 与 VB6 主程序之间约定的私有握手值（`915` = 放行，其它值 = 阻止）。它贯穿全书与全部代码，是理解主动防御的"钥匙"。

### 4.4 主程序裁决：SubClassMessage

`FormScan.Form_Load` 用窗口子类化接管主窗口消息过程：

```vb
lSubClassOldAddress = GetWindowLong(FormScan.hWnd, -4)   ' GWL_WNDPROC
SetWindowLong hWnd, -4, AddressOf SubClassMessage
```

`ModuleSubClass.bas` 的 `SubClassMessage(lHwnd, lMessage, lParentPID, lParam)`（对应标准的 `hwnd, msg, wParam, lParam` 四个窗口过程参数）：

1. `lParam = &H203` → 托盘双击，居中显示主窗口；
2. `lParam = &H204` → 托盘右键，`FormMenu.PopupMenu`；
3. **`lMessage = &H4A`（即 `WM_COPYDATA`）** → 主动防御核心分支：
   - `CopyMemory` 从 `COPYDATASTRUCT` 取出待启动程序路径 `sFile`；
   - 空路径、文件不存在、是自身程序 → 返回 `915` 放行；
   - `FormSetting.OptionHighShildLevel = True`（严格防护等级）→ 记录日志、弹 `FormAlertMessage`、**不返回 915**（默认返回 0）即阻止一切启动；
   - 文件 `> 15 MB` → 返回 `915` 放行并记"安全文件"；
   - `ScanFile(sFile)` 命中病毒 → 记录"阻止"、弹 `FormAlertMessage`（"发现病毒…已拦截"）、不返回 915 即阻止；
   - 未命中 → 返回 `915` 放行并记"未检测到病毒"；
4. `lMessage = WM_TASKBARCREATED`（`RegisterWindowMessage("TaskbarCreated")`）→ Explorer 重启后 `AddTrayIcon` 重建托盘图标；
5. 其它消息交还 `CallWindowProc(lSubClassOldAddress, ...)`。

### 4.5 自保护（设计原理）

书中 3.4、5.6.2 节设计了 `SafeGuard.dll`：通过全局 Hook `OpenProcess`，若发现有人以 `PROCESS_TERMINATE` 权限打开受保护 PID（通过共享数据段 `.Shared2` 传递），则令 `OpenProcess` 返回 `NULL`，从而阻止任务管理器等结束杀软进程。

`ModuleSafeGuard.bas` 封装了 `SafeGuardON/SafeGuardOFF` 两个导出函数（其中特别注释了 VC 的 `true=1` 与 VB 的 `True=-1` 返回值差异），调用时传入当前进程 PID 即可开启自保护，传入 `False` 则关闭。

---

## 5. 核心原理三：扫描引擎与病毒处置

全部逻辑集中在 `FormScan.frm`。软件提供**经典三按钮 + 拖放 + 右键**的扫描入口。

### 5.1 三种扫描模式

| 模式 | 入口事件 | 目标枚举方式 |
| --- | --- | --- |
| **快速扫描（内存扫描）** | `ImageMemoryScan_Click` | `CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS)` + `Process32First/Next` 枚举进程；对每个 PID 再 `CreateToolhelp32Snapshot(TH32CS_SNAPMODULE, pid)` + `Module32First/Next` 枚举已加载模块，取 `szExePath` 交 `ScanFile` |
| **全盘扫描** | `ImageFullDiskScan_Click` | `GetLogicalDriveStrings` 获取所有盘符，推入 `ListFolders` 队列 |
| **自定义扫描** | `ImageCustomerScan_Click` | `FormSelectFolders` 选择盘符/目录，推入 `ListFolders` |

补充入口：
- **拖放扫描**：`ImageCustomerScan_OLEDragDrop`（`OLEDropMode=1`），遍历 `Data.Files`，目录走 `OleScanFolder`、文件走 `OleScanFile`。
- **右键扫描**：`ModuleRightClickMenu` 在注册表 `HKCR\*\shell\<菜单项名称>\command` 与 `HKCR\Directory\shell\<菜单项名称>\command` 写入 `"<exe路径> %1"`（具体菜单项名称以源码常量为准），把用户选中的路径作为命令行参数传入；主程序据此进入扫描（v1.0.0 起新增，见 `更新记录.txt`）。

### 5.2 目录遍历：ListFolders 队列 + DoEvents

`ScanFolder(sFolder)`（及 `OleScanFolder`）使用 `FindFirstFile(sFolder & "*.*")` / `FindNextFile` / `FindClose` 遍历：

- 遇到子目录（排除 `.` 与 `..`）→ 追加到 `ListFolders`；
- 外层 `Do While ListFolders.ListCount <> 0` 每次取 `ListFolders.List(0)` 扫描后 `RemoveItem 0`，构成**广度优先**遍历；
- 每处理一个条目执行 `DoEvents` 并检查 `bStopScanFlag`（由"停止扫描"按钮置位），实现随时中止与界面响应。

### 5.3 文件类型过滤

读取 `Settings.ini` `[Scan] ScanAllFiles`：
- 为 `1`：对所有文件调用 `ScanFile`；
- 否则仅对扩展名为 `.dll` / `.exe` / `.com` / `.ocx` / `.scr` 的文件调用 `ScanFile`（因引擎只认 PE）。

### 5.4 查杀与处置

`ScanFile` 返回病毒名（非空）时，`lTrojanFiles` 累加，按三项互斥配置处理：

| 配置项 | 行为 |
| --- | --- |
| `ClearVirus` | 直接 `DeleteFile(sFile)`，记录"已清除"/"清除失败" |
| `AlertVirus` | 模态弹出 `FormAlertVirus`，用户选"清除"(`DeleteFile`) 或"忽略" |
| `IgnoreVirus` | 仅记录"未清除" |

扫描期间若 `[Scan] CheckLowCPU = 1`，调用 `SetProcessPriority(16384)`（低于标准）降低 CPU 抢占，结束后恢复 `SetProcessPriority(32)`（标准）；结束时 `ShowAndRecordScanResult` 把用时、文件数、病毒数写入 `[History]` 并弹 `FormScanFinish`。运行期间 `MiniUseMemory()` 调用 `SetProcessWorkingSetSize(-1, -1)` 让工作集最小化以降低内存占用。

---

## 6. 辅助子系统

### 6.1 开机自启与右键菜单（注册表）

- `ModuleAutorun.SetAutoRun` / `StopAutoRun`：写/删 `HKLM\Software\Microsoft\Windows\CurrentVersion\Run` 下的 `"HQ"` 值，指向自身 exe（需管理员权限，与 `GetMorePrivilege` 配合）。
- `ModuleRightClickMenu.AddFileRightClickMenu` / `AddFolderRightClickMenu` / `DeleteRightClickMenu`：在 `HKCR\*\shell\<菜单项名称>\command` 和 `HKCR\Directory\shell\<菜单项名称>\command` 写入 `"<路径> %1"`；删除时必须自底向上逐层删非空子键。

### 6.2 云安全

书中 3.2.1/3.2.2 与 `ModuleCloudShield.bas` 设计了云安全防毒：客户端用 `HashFile` 取**整文件 MD5** 作为云特征码，通过 WinInet 请求 `ask.asp?Hash=<md5>`，约定返回 `"Cloud$"` 开头表示命中，后接 `1/0`（病毒/可信）与名称。服务端为 ASP + Access/MSSQL（`select * from Cloud where Hash='...'`）。作者主张"云用于防护而非查杀"，以避免联网拖慢扫描。

### 6.3 黑白名单与隔离区

- **黑白名单**（`FormBlackAndWhiteList.frm` + `ActiveDefense.ini`）：以整文件 MD5 为规则键，`DefenseFlag=1` 放行（白名单）、`0` 阻止（黑名单）；用户可以通过文件对话框把 `.exe` 加入名单，规则写入 `[Count] MaxID` 与 `[File]/[Signature]/[Description]/[DefenseFlag]` 的 `00001` 序号键。书中 3.5 节给出的匹配逻辑位于 `SubClassMessage`。
- **隔离区**（`FormQuarantine.frm` + `Quarantine.ini`）：记录 `[SourceFile]`（原路径）与 `[QuarantineFile]`（隔离副本路径），支持 `CommandRestore`（`CopyFile` 还原后 `DeleteFile` 隔离副本）与 `CommandDelete`（永久删除隔离副本）。

### 6.4 权限提升

`ModuleGetMorePrivilege.GetMorePrivilege` 通过 `OpenProcessToken` + `LookupPrivilegeValue(SE_DEBUG_NAME)` + `AdjustTokenPrivileges` 启用 `SeDebugPrivilege`，以便快速扫描时能读取其他进程及其模块信息。

---

## 7. 配置与数据文件规范

所有数据文件均位于 `App.Path`（程序所在目录），读写统一走 `ModuleIniFileOperation`。

### 7.1 Settings.ini

| 节 | 键 | 含义 |
| --- | --- | --- |
| `[Normal]` | `Skin` | 当前皮肤目录名 |
| | `AutoRun` | 是否开机自启（1/0） |
| | `AutoTray` | 启动后是否自动最小化到托盘（1/0） |
| `[Scan]` | `CheckLowCPU` | 扫描时降低进程优先级（1/0） |
| | `ScanAllFiles` | 扫描所有文件 vs 仅 PE 文件（1/0） |
| | `ScanPeFiles` | 扫描 PE 文件选项（设置面板写入） |
| | `ClearVirus` / `AlertVirus` / `IgnoreVirus` | 病毒处置方式（三选一） |
| `[Shield]` | `EnableShield` | 主动防御开关（1/0），**Service 每 100ms 读取此键** |
| | `EnableAlertMessage` / `AutoCloseAlertMessage` / `AutoCloseAlertMessageInterval` | 防护提示与自动关闭 |
| | `ShieldLevel` | 防护等级（1=普通，2=严格） |
| `[Update]` | `AutoUpdate` / `AutoUpdateIntervel` | 自动升级开关与频率（小时，1/3/5） |
| `[History]` | `LastScanUsedTime` / `LastScanFiles` / `LastDetectedSpywares` | 上次扫描统计 |

### 7.2 Version.ini

`[Version]` 节：`WholeVersion`（整体版本号，用于升级比对）、`SoftwareVersion`（软件版本）、`SignatureVersion`（病毒库版本）。由 `FormScan.TimerUpdateRefresh` 定时刷新显示。

### 7.3 ActiveDefense.ini / Quarantine.ini

见 6.3 节。

### 7.4 *.sig 病毒库

见 3.2 节，17 个文件、66 字节定长记录。

---

## 8. 自动升级机制

实现位于 `FormUpdate.frm` 与 `UserControlUpdate.ctl`。

### 8.1 升级校验协议

访问升级服务器上的 `update.txt`（`FormUpdate.CommandUpdate_Click` 中硬编码的 URL 以源码为准），`DetectUpdateFile` 约定响应格式：

```
"Update" (固定6字节标识) + 整体版本号(6位数字) + 待升级文件名1 + "$" + 文件名2 + "$" ...
```

- 校验 `Left(content, 6) == "Update"`，否则视为服务器错误；
- 取随后 6 位为新 `WholeVersion`，与 `Version.ini` 中 `lOldWholeVersion` 比较：若 `<=` 则"已是最新版本"；
- 剩余串按 `"$"` 拆分得到待下载文件列表（`ListUpdate`）。

### 8.2 下载与文件替换

- 每个文件 URL = `.../update/<文件名>`，本地保存为 `App.Path & "\" & 文件名`，由 `UserControlUpdate` 完成：
  - `Init()`：`InternetOpen` → `InternetOpenUrl` → `HttpQueryInfo(HTTP_QUERY_CONTENT_LENGTH=21)` 取响应头；
  - `StartUpdate()`：以 `InternetReadFile` 按 1024 字节分块写入 `<目标>.bak`，每块 `RaiseEvent DownloadProcess` 报告进度；下载字节数与 `Content-Length` 一致后，删除原文件、`Name <bak> As <目标>` 原子替换，最后 `RaiseEvent DownLoadFinish`；
  - `GetHeader()`：手工解析 `Content-Length`/`Content-Type` 等响应头。
- **正在执行的 exe 替换**：下载前先 `MoveFileEx(文件名, RndChr(6), 1)` 把旧 exe 改名为 6 位随机名（`RndChr` 生成大写字母），绕开"运行中文件无法删除/覆盖"的限制；下载完成后用 `WinExec(sRunFile, 1)` 执行新 exe。
- **自动升级**：`Form_Load` 依据 `[Update] AutoUpdate` 启停 `TimerAutoUpdate`，每秒累加 `lCurrentSecond`，达到 `AutoUpdateIntervel * 3600` 秒时触发 `CommandUpdate_Click`（隐藏方式运行，完成后弹 `FormAlertMessage` 列出已升级文件）；`FormScan` 中 `FormUpdate.Hide` 的调用即是为了在启动时激活自动升级计时器。

---

## 9. 界面与换肤机制

- **图片替换控件法**：窗体无系统边框外观，按钮由重叠的 `Image` 控件（如 `ImageExit(0/1/2)` 对应常态/悬停/按下三态）实现，通过切换 `.Visible` 和 `.Picture` 制造交互效果；无标题栏窗体靠 `Form_MouseDown` 中 `ReleaseCapture + SendMessage(WM_NCLBUTTONDOWN=0xA1, HTCAPTION=2, 0)` 实现拖动。
- **换肤**：所有皮肤资源放在 `Skin\<皮肤名>\` 目录（如 `Scan.bmp`、`Exit0.bmp`、`Setting2.bmp` 等）。`FormSkin.InitSkins` 用 `FindFirstFile/FindNextFile` 枚举 `Skin\` 下的子目录填充下拉框；选中后设置全局 `sSkin` 并调用 `ReSkinAll()`（`ModulePublicFunctions`），依次触发每个窗体的 `ReSkinMe()`，用 `LoadPicture` 重新加载位图；皮肤名写入 `[Normal] Skin`。
- **无边框自绘按钮控件**：`Command.ctl` 是一个自绘 XP/Mac/Longhorn/Office 风格按钮的 UserControl（基于 GDI `FillRect`/`FrameRect`/`DrawText`/`SetWindowRgn` 等），带 `XpTypes` 配色枚举，属于通用控件代码。
- **托盘图标**：`ModuleTrayIcon` 用 `Shell_NotifyIcon(NIM_ADD/NIM_DELETE)` 加载 `Ty2yAntiVirus.ico`，回调消息 `TRAY_CALLBACK = WM_USER + 1001`；配合 `RegisterWindowMessage("TaskbarCreated")` 在 Explorer 崩溃重启后重建图标。

---

## 10. 关键 Win32 API 速查

| 领域 | API | 所在 DLL | 用途 |
| --- | --- | --- | --- |
| 加密哈希 | `CryptAcquireContext` / `CryptCreateHash` / `CryptHashData` / `CryptGetHashParam` | advapi32 | MD5 特征码计算 |
| 文件 I/O | `CreateFile` / `ReadFile` / `SetFilePointer` / `GetFileSizeEx` / `CloseHandle` | kernel32 | PE 头与节读取 |
| 文件枚举 | `FindFirstFile` / `FindNextFile` / `FindClose` | kernel32 | 目录遍历、皮肤枚举 |
| 进程/模块 | `CreateToolhelp32Snapshot` / `Process32First/Next` / `Module32First/Next` | kernel32 | 快速扫描枚举内存模块 |
| 进程权限 | `OpenProcessToken` / `LookupPrivilegeValue` / `AdjustTokenPrivileges` | advapi32 | 启用 SeDebugPrivilege |
| 进程优先级 | `OpenProcess` / `SetPriorityClass` | kernel32 | 降低扫描 CPU 占用 |
| 窗口子类化 | `GetWindowLong` / `SetWindowLong` / `CallWindowProc` | user32 | 接管消息、接收 WM_COPYDATA |
| 跨进程通信 | `FindWindow` / `SendMessage` / `WM_COPYDATA` | user32 | DLL ↔ 主程序裁决握手 |
| 全局钩子 | `SetWindowsHookEx` / `UnhookWindowsHookEx` / `CallNextHookEx` | user32 | DLL 注入所有进程 |
| 内联 Hook | `MH_Initialize` / `MH_CreateHook` / `MH_EnableHook` | MinHook | 接管 CreateProcessW |
| 托盘 | `Shell_NotifyIcon` / `LoadImage` / `RegisterWindowMessage` | shell32 / user32 | 托盘图标与重建 |
| 网络 | `InternetOpen` / `InternetOpenUrl` / `InternetReadFile` / `HttpQueryInfo` | wininet | 升级与云查询 |
| 注册表 | `RegCreateKey` / `RegSetValueEx` / `RegDeleteValue` / `RegDeleteKey` | advapi32 | 自启、右键菜单 |
| 内存优化 | `SetProcessWorkingSetSize` | kernel32 | Trim 工作集 |
| 图标 | `SHGetFileInfo` / `OleCreatePictureIndirect` | shell32 / oleaut32 | 文件图标转 Picture |

---

## 11. 编译构建与运行部署

### 11.1 构建产物

| 工程 | 工具 | 产物 |
| --- | --- | --- |
| `Ty2yAntiVirus.vbp` | Visual Basic 6.0 | `bin\Ty2yAntiVirus.exe`（`Path32=bin`） |
| `OnTimeProtectDll.vcxproj` | VS2010 (v140), Release Win32/x64 + NuGet `minhook 1.3.3` | `OnTimeProtectDll32.dll` / `OnTimeProtectDll64.dll` |
| `OnTimeProtectService.vcxproj` | VS2010 (v140_xp for Release), Release Win32/x64 | `OnTimeProtectService32.exe` / `OnTimeProtectService64.exe` |

`OnTimeProtectDll.vcxproj` 在 Release 下通过 `<OutputFile>$(OutDir)$(TargetName)32/64$(TargetExt)</OutputFile>` 区分位数；通过 `.def` 导出 `OnTimeProtectON`/`OnTimeProtectOFF`；链接 `libMinHook.x86.lib` / `libMinHook.x64.lib`（由 `minhook.targets` 引入）。

### 11.2 运行时外部依赖（需从官网安装包获取）

- 病毒库：`0.sig`~`9.sig`、`A.sig`~`F.sig`、`G.sig`
- 配置：`Settings.ini`、`Version.ini`、可选 `ActiveDefense.ini`、`Quarantine.ini`
- 皮肤：`Skin\<皮肤名>\*.bmp`
- 资源：`Ty2yAntiVirus.ico`、`alert.wav`、`notify.wav`、`software.html`
- 防护组件：`OnTimeProtectService32/64.exe`、`OnTimeProtectDll32/64.dll`
- 可选组件：`SafeGuard.dll`、`MsgCallBack.dll`

### 11.3 打包与权限要求

由于自启写 `HKLM\...\Run`、启用 `SeDebugPrivilege`、注入系统进程，主程序与防护服务通常需要**管理员权限**运行；在 Vista 之后的 UAC 环境下还需清单文件（manifest）请求 `requireAdministrator` 才能稳定写入 HKLM 与注入高完整性进程。

---

## 12. 二次开发指引

若要在此工程上继续开发，建议按以下切入点：

1. **理解主线**：先读 `FormScan.Form_Load` → `ScanFolder`/`ImageMemoryScan_Click` → `ModulePeOperation.ScanFile` → `ModuleHashFileStream` → `ModuleLoadSignatures` → `ModuleMatchSignature`，打通"查杀"闭环；再读 `ModuleActiveDefense` → `OnTimeProtectService.cpp` → `OnTimeProtectDll.cpp` → `ModuleSubClass.SubClassMessage`，打通"防护"闭环。
2. **对照原书**：配套 PDF《杀毒软件开发》对同样代码逐段讲解，是理解设计意图（为何分桶、为何只拦 CreateProcess、为何用 915）的最佳资料。
3. **功能扩展**：结合 `FormBlackAndWhiteList`、`FormQuarantine`、`ModuleCloudShield` 等模块，可拓展黑白名单匹配、`CloudMatch` 云查询与隔离区处置，与 `SubClassMessage` 和 `FormScan` 的病毒处置分支联动。
4. **技术演进方向**：可按需迁移至现代编译器/语言、引入驱动级 minifilter 做文件防护、特征码改用哈希索引、支持 64 位托盘与 UAC 清单等。

---

## 13. 附录

### 13.1 源码—功能快速对照

| 想了解的功能 | 看哪里 |
| --- | --- |
| 程序如何启动、加载病毒库、装钩子 | `FormScan.frm: Form_Load` |
| 病毒特征码怎么算出来的 | `ModulePeOperation.bas: ScanSections` + `ModuleHashFileStream.bas: HashFileStream` |
| 病毒库长什么样、怎么读 | `ModuleLoadSignatures.bas` |
| 怎么判断一个哈希是不是病毒 | `ModuleMatchSignature.bas: MatchSignature` |
| 主动防御如何启动 32/64 位服务 | `ModuleActiveDefense.bas: OnTimeProtectON` |
| 全局注入与 Hook | `OnTimeProtectDll.cpp: DllMain / StartHook / OnTimeProtectON` |
| 拦截后如何向主程序请示 | `OnTimeProtectDll.cpp: DetourCreateProcessW` |
| 主程序如何裁决放行/阻止 | `ModuleSubClass.bas: SubClassMessage` |
| 服务如何守护与退出 | `OnTimeProtectService.cpp: main` |
| 三种扫描与目录遍历 | `FormScan.frm: ImageMemoryScan_Click / ImageFullDiskScan_Click / ScanFolder` |
| 设置项读写 | `FormSetting.frm` + `ModuleIniFileOperation.bas` |
| 自动升级协议与下载 | `FormUpdate.frm` + `UserControlUpdate.ctl` |
| 换肤 | `ModulePublicFunctions.bas: ReSkinAll` + `FormSkin.frm` |

### 13.2 术语表

| 术语 | 含义 |
| --- | --- |
| `.sig` | 病毒特征码库文件，共 17 个（`0~9`、`A~F`、`G`） |
| `Signature` | 66 字节定长特征码记录（hash32 + name32 + CRLF2） |
| `915` | DLL 与主程序约定的"放行"魔数返回值 |
| `WM_COPYDATA (0x4A)` | 跨进程只读数据传递消息，用于 DLL 请示主程序 |
| `WH_GETMESSAGE` | 全局消息钩子类型，用于把 DLL 注入所有进程 |
| `MinHook` | 开源 x86/x64 内联 Hook 库（NuGet `minhook 1.3.3`） |
| `CALG_MD5` | CryptoAPI 的 MD5 哈希算法标识 |
| `G.sig` / `G 桶` | 存放近期增量特征码的兜底分桶，匹配时无条件再查一次 |
| `ActiveDefense.ini` | 黑白名单规则文件（以整文件 MD5 为键） |
| `SeDebugPrivilege` | 允许访问其他进程内存的调试权限 |

---

*本文档由源码静态分析并结合作者配套书籍《杀毒软件开发》编写，所有结论均可在上述文件中定位核实。*
