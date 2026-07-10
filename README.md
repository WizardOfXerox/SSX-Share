# SSX Gallery v11 — Secret Society of Xerox
### Technical Documentation & Operations Manual

SSX Gallery v11 is a desktop-first media database, secure vault explorer, steganographic packer/extractor, and encrypted messaging client. The application is designed to run natively as a **Windows HTML Application (HTA)** utilizing the IE11 rendering engine and ActiveX controls (FileSystemObject, WScript Shell, ADODB.Stream, MSXML2), while maintaining full compatibility with modern web browsers via a simulated, sandboxed Web virtualization layer.

---

## 1. Upstream Repository
The original upstream repository for the base application is available at:
* Upstream URL: [WizardOfXerox/HTA-Gallery](https://github.com/WizardOfXerox/HTA-Gallery.git)

*Note: The current v11 release incorporates extensive client-side security improvements, local cache systems, runic command overlays, steganographic extraction tools, file expiry management, and web virtualization shims that are not present in the outdated public repository.*

---

## 2. Platform Architecture & Runtime Modes

The application automatically detects its runtime environment at bootstrap using the `window.__SSX_WEB_MODE` flag.

```mermaid
graph TD
    A[Launch ssx_share_v11] --> B{ActiveX / HTA Available?}
    B -- Yes [HTA Mode] --> C[Direct FileSystem & Shell Access]
    B -- No [Web Mode] --> D[Initialize Web Virtualization Shim]
    C --> E[ActiveXObject Scripting.FileSystemObject]
    C --> F[ActiveXObject WScript.Shell / ADODB.Stream]
    D --> G[Simulate ActiveX via LocalStorage]
    D --> H[Virtual File Import / Blob Export]
```

### 2.1 HTA Mode (Windows Native Integration)
* **Execution Environment:** Runs in `mshta.exe` using IE11 standards emulation (`<meta http-equiv="x-ua-compatible" content="IE=11">`).
* **ActiveX Permissions:** Accesses full desktop APIs through Microsoft JScript scripting engines.
* **Storage Path:** Direct reads/writes to `%APPDATA%\SSXGallery_cache` for configuration, logs, vaults, media caches, and staging.
* **Shell Integration:** Runs external processes, invokes Explorer, and interacts with system dialogs.

### 2.2 Web Mode (Modern Browser Virtualization)
* **Execution Environment:** Pure HTML page (`ssx_share_v11_web.html`) loaded in Chrome, Firefox, Edge, or Safari.
* **ActiveX Polyfill Shim:** Replaces the global `ActiveXObject` constructor to intercept instantiation of:
  * `Scripting.FileSystemObject` $\rightarrow$ Mapped to `WebFSO` (stores file trees as metadata, and contents inside browser `LocalStorage` prefixed with `ssx_file:` and `ssx_folder:`).
  * `WScript.Shell` $\rightarrow$ Mapped to `WebShell` (logs calls, opens URLs, blocks execution commands).
  * `ADODB.Stream` $\rightarrow$ Mapped to `WebStream` (handles binary buffer serialization, utf-8 translation, and base64 translation in memory).
  * `MSXML2.DOMDocument` $\rightarrow$ Mapped to `WebDomDocument` (handles JScript base64 data encoding/decoding helper nodes).
  * `MSXML2.XMLHTTP` $\rightarrow$ Mapped to `WebHttp` (translates MSXML headers and methods into standard `XMLHttpRequest` or `fetch` commands).
  * `Shell.Application` $\rightarrow$ Mapped to `WebShellApp` (virtualizes browse-for-folder selectors).
* **Guards & Banner:** Renders an informational banner at the top of the interface. Desktop-only actions (like file packing, unpacking, opening directories, and backup managers) are disabled.
* **Virtual Import/Export:**
  * **Imports:** Listeners intercept `<input type="file">` elements, read selected files via browser `FileReader.readAsArrayBuffer()`, cache the bytes as base64 inside LocalStorage keys under `SSX_WEB_IMPORTS\...`, and attach a virtual `.path` getter to the files to fool the underlying JScript modules.
  * **Exports:** Stream writes directed to virtual paths matching `SSX_WEB_EXPORTS/...` trigger a client-side download anchor (`URL.createObjectURL` with a `Blob`).

---

## 3. Storage Directory & Schema Specifications

### 3.1 Local Cache Layout (HTA Mode)
All persistent settings, cache matrices, logs, and downloaded attachments reside under `%APPDATA%\SSXGallery_cache\`:

* `/vaults.json` — Defined repository targets.
* `/gallery_cache.json` — Metadata structures of public vaults.
* `/chat_cache.json` — Local caches of chat logs.
* `/rollback_state.json` — Database rollback tracking coordinates.
* `/settings.json` — Configuration variables.
* `/allowed_tokens.json` — Locally cached user permit list.
* `/owner_cache.json` — Repository owners data.
* `/system.log` — Debugging statements.
* `/media/` — Cached images/videos from galleries (indexed by SHA keys).
* `/extracts/` — Subdirectory where steganographic slices are reconstructed and written.
* `/chat_media/` — Cached base64 chat attachments.

### 3.2 Database JSON Structures

#### 3.2.1 Vaults Registry (`vaults.json`)
```json
{
  "public": [
    {
      "repo": "user/public-repo",
      "path": "data",
      "branch": "main",
      "status": "connected",
      "_sourceUrl": "https://api.github.com/..."
    }
  ],
  "private": [
    {
      "repo": "user/private-repo",
      "path": "secure",
      "branch": "dev"
    }
  ],
  "history": [],
  "chat": [
    {
      "repo": "group/chat-repo",
      "path": "channels",
      "file": "general.json",
      "token": "enc:..."
    }
  ]
}
```

#### 3.2.2 Gallery Ledger (`gallery.json`)
This file is synced on GitHub repositories as `gallery.json` or cached locally as `gallery_cache.json`.
```json
[
  {
    "id": "item_1719943288",
    "name": "artifact.png",
    "sha": "b53a3c94d0c1...",
    "size": 1048576,
    "date": "2026-07-10T12:00:00.000Z",
    "deleteAfter": "2026-07-15T12:00:00.000Z",
    "ttl": 432000,
    "status": "active",
    "_sourceUrl": "https://raw.githubusercontent.com/..."
  }
]
```

#### 3.2.3 Chat Messaging Format (`chat.json`)
```json
[
  {
    "id": "msg_1719943288_1",
    "nick": "☬",
    "date": "2026-07-10T12:01:30.000Z",
    "text": "Hello world",
    "attachment": {
      "name": "key_info.zip",
      "type": "application/octet-stream",
      "base64": "UEsDBAoAAAAAA..."
    }
  }
]
```

---

## 4. Architectural Code Module Specifications

Both the HTA and Web layouts contain JScript logic partitioned into contiguous commented blocks. Below is the technical breakdown of each module.

### Module 1: Global Defaults (Settings)
* **Purpose:** Sets configuration variables like fallback URLs, network timeout thresholds, maximum retries, caching policies, and default layouts.
* **Key Configs:**
  * `settingsDefaults.cfgPublicCachePolicy`: `"lkg"` (Last Known Good) or `"rebuild"`.
  * `settingsDefaults.cfgPublicConflictPolicy`: `"active-wins"` or `"strict-approval"`.

### Module 2: Bootstrap Selector Shim (jQuery Fallback)
* **Purpose:** Small helper shim simulating basic selector bindings to accelerate element manipulation without loading heavy library frameworks under the IE11 execution context.

### Module 3: Early OnError Fallback (Pre-Init Alert)
* **Purpose:** Sets basic error handling before modules load to prevent silent app crashes, providing standard feedback if runtime libraries or browsers break.

### Module 4: Enhanced Global Error Handler + Logging
* **Purpose:** Catches runtime exceptions and routes messages to both an in-app console overlay (`systemLogArea`) and the local `system.log` file.

### Module 5: Utils + Final Logging System
* **Purpose:** Houses helpers for text escaping, base64 operations (utilizing JScript and DOMDocument nodes), schema verification, string parsing, and JSON loads.
* **Method highlight:** `loadJSON(filePath)` safely intercepts parse errors and returns null instead of throwing.

### Module 6: Environment & Paths
* **Purpose:** Detects system layouts, builds the cache path under `%APPDATA%\SSXGallery_cache` (or coordinates virtual environments in Web mode), and checks folder read/write permissions.

### Module 7: Theme + Token
* **Purpose:** Derives personalized color systems directly from a user's GitHub Personal Access Token (PAT) and configures the active theme.
* **Theme Generation:** `tokenToHues(token)` sums up character codes in the user's token. The resulting remainder determines two HSL values (Primary and Accent) to apply dynamic CSS styling:
  $$H_1 = \left(\sum \text{charCodes}\right) \bmod 360$$
  $$H_2 = (H_1 + 60) \bmod 360$$
* **Nicknames:** `extractGlyph(token)` looks for non-ASCII characters or substring chunks to serve as the user's nickname signature in the chat vault.

### Module 8: Network (GitHub)
* **Purpose:** A robust network layer targeting the GitHub API, supporting caching, token authorizations, and retries.
* **Key Functions:**
  * `Net.request(method, url, body)`: Synced network engine.
  * `Net.requestAsync(method, url, body, callback)`: Async XMLHTTP loader preventing UI freezes. Includes exponential backoff with jitter on status failures (401, 403, 404, 429, 5xx).

### Module 9: Vaults (Public/Private/History)
* **Purpose:** Handles CRUD updates for vaults, sorting criteria, searching indexes, state markers (online, offline), and cache states.

### Module 10: Public Sync Source Manager
* **Purpose:** Governs imports from public source lists. Scans source nodes, tracks connection states, and maintains public catalogs.

### Module 11: Gallery (Fetch/Render/Export/Delete)
* **Purpose:** Manages gallery operations, media prefetching, validation tools, and item pruning.
* **Pruner:** Reconciles the local disk cache with files listed in the database to prevent orphaned cached files and remove old data.

### Module 12: Uploads + Per-File Metadata + Batch Edit
* **Purpose:** Stages files locally for upload. Generates base64 payloads, computes sizes, handles time-to-live settings (TTL), and packages details for batch commits to GitHub.

### Module 13: Rollback Center
* **Purpose:** Scans target repositories for previous commits, displays version history, and runs rollbacks if repository contents need restoration.

### Module 14: Packer / Unpacker + INSPECT (Multi-Signature)
* **Purpose:** A steganographic appending and extraction engine.
* **Packer:** Executes `cmd /c copy /b HostFile.png + Payload.zip OutFile.png` to append an archive payload directly onto the end of a host media file.
* **Unpacker:** Performs an asynchronous binary search through the host file to locate the boundary signatures of embedded formats.
* **Signatures Scanned:**
  * `ZIP_EOCD` (End of Central Directory): `[0x50, 0x4B, 0x05, 0x06]`
  * `ZIP` (Local File Header): `[0x50, 0x4B, 0x03, 0x04]`
  * `RAR` (v4/v5): `[0x52, 0x61, 0x72, 0x21, 0x1A, 0x07, 0x00/0x01]`
  * `7Z`: `[0x37, 0x7A, 0xBC, 0xAF, 0x27, 0x1C]`
  * `TAR`: Scans for `"ustar\x00"` at offset 257 and validates the 512-byte tar header checksum.
  * Payloads: `PDF`, `PNG`, `JPG`, `GIF`, and `EXE` (MZ).
* **Extraction Security:** Copies the source file into `%APPDATA%\SSXGallery_cache\extracts\<nameNoExt>\` before performing the extraction. This process protects the original file and separates different extraction processes.

### Module 15: Runic Commands (Ctrl+Alt+R)
* **Purpose:** Renders the 3x3 administrator combo pad and handles shortcuts (described in Section 6).

### Module 16: Loader Lifecycle + Deferred Startup Tasks
* **Purpose:** Coordinates the application's boot sequence, verifies cached settings, handles migrations, and clears old files.

### Module 17: Rune Field Renderer
* **Purpose:** Controls the background animation using a 2D HTML5 canvas. Users can disable these effects in performance mode.

### Module 18: Public Sync Override
* **Purpose:** Merges data from multiple public sources. Uses an queue and debounce system to prevent redundant API calls during rapid sync requests.

### Module 19: Smart Vault Manager
* **Purpose:** Caches connection statuses, manages network timeouts, and lists directories to optimize navigation speeds.

### Module 20: Chat Vault Auto-Connector
* **Purpose:** Automatically establishes chat vault connections at startup using the active profile settings.

### Module 21: File Expiry Engine
* **Purpose:** Runs cleanups based on item time-to-live settings (TTL) or specific expiration timestamps.
* **Flow:** Scans `gallery.json` entries. When an expired file is found, it deletes the file from both the remote GitHub repository (via the Contents API) and the local disk cache, and updates `gallery.json` to reflect the change.

### Module 22: Chat Core + Attachment Local Cache + Pagination
* **Purpose:** Powers the chat module, managing local attachment caches, message formats, and inline base64 attachments.

---

## 5. Security & Cryptographic Handshakes

### 5.1 Symmetric Authentication Flows
```mermaid
sequenceDiagram
    participant App as SSX Application
    participant Disk as Local Cache (Disk)
    participant User as Session User
    participant GH as GitHub API

    App->>Disk: Read allowed_tokens.json
    alt Token has mp1: Prefix
        App->>User: Prompt for Master Passphrase
        User-->>App: Enter Passphrase
        App->>App: Decrypt Token using PBKDF2/AES Simulation
    else Token has enc: Prefix
        App->>App: Decode using standard base64/XOR obfuscation
    end
    App->>GH: Validate credentials
```

### 5.2 Encryption Schemas
* **Obfuscation Mode (`enc:`):** Performs basic XOR operations combined with base64 encoding. This mode is designed to prevent accidental token exposure in plain text on screen or in logs.
* **Secure Mode (`mp1:`):** Implements strong encryption using a key derived from a user-supplied Master Passphrase. This key is used to decrypt files and settings.
* **Pre-Login Passphrase Flow:** If the local cache contains credentials prefixed with `mp1:`, startup pauses and prompts the user for a master passphrase. This key is held in memory for the active session and is never written to disk.

---

## 6. Runic Commands & 3x3 Combo Pad

The **Runic Commands** module provides administrators with a keyboard-driven command console.

### 6.1 Keyboard Trigger
* **Shortcut:** `Ctrl + Alt + R`
* Pressing this key combination opens the virtual **Runic Pad Overlay**.

### 6.2 The 3x3 Combo Grid
The Runic Pad maps a 3x3 matrix of symbols corresponding to numerical keys `1` through `9`:

$$\begin{array}{|c|c|c|}
\hline
\text{1 (☬)} & \text{2 (⫷)} & \text{3 (⫸)} \\
\hline
\text{4 (⟠)} & \text{5 (⟡)} & \text{6 (⟁)} \\
\hline
\text{7 (⟐)} & \text{8 (⚶)} & \text{9 (⚳)} \\
\hline
\end{array}$$

### 6.3 Combos & Command Mappings

Entering combos on the Runic Pad triggers specific administrative actions:

| Combo Sequence | Numerical Key | Target Action Command | Description |
| :--- | :--- | :--- | :--- |
| `☬-⫷-⫸` | `123` | `PAD_HELP` | Displays the combo reference guide on the overlay. |
| `⟠--⟁` | `456` | `§TOKENS` | Reloads the token allowlist from the remote repository. |
| `⟐-⚶-⚳` | `789` | `§PUBLICSYNC` | Forces a full sync across all active public repositories. |
| `☬--⚳` | `159` | `§DIAG` | Toggles the diagnostic panel to show live system log outputs. |
| `⫸--⟐` | `357` | `§CHECK` | Re-evaluates connection speeds and statuses for all configured vaults. |
| `☬-⟠-⟐` | `147` | `§RESET` | Clears local cache configurations, log records, and temporary directories. |
| `⫷--⚶` | `258` | `§PURGE` | Triggers the file expiry cleanup engine manually. |
| `⫸-⟁-⚳` | `369` | `§DECRYPT` | Decrypts configuration strings or tokens using the master key. |
| `⟐-⟠-☬` | `741` | `§ENCRYPT` | Encrypts a GitHub PAT into the `mp1:` or legacy `enc:` format. |
| `⟐-⟠-⫷` | `742` | `§ENCLEGACY` | Encrypts a token into the legacy `enc:` format. |
| `⚳-⟁-⫸` | `963` | `§MASTER` | Toggles or clears the Master Passphrase configuration. |

### 6.4 Text Commands List
If the graphical overlay fails to render (e.g. in older HTA engines), the system falls back to a standard text input prompt. Users can type these command tags directly:

* `§SYNC` — Triggers owner upload synchronization.
* `§PUBLICSYNC` or `§LIVE` — Triggers a sync across all public repositories.
* `§WIZARD` — Opens the Rollback UI.
* `§PENDING` — Toggles the visibility of pending public vaults.
* `§DIAG` — Opens or closes the real-time log viewer.
* `§EXPORT` — Packages registered vaults into an encrypted `.ssx` export archive.
* `§CHECK` — Rechecks network connection states.
* `§RESET` — Deletes local files.
* `§TOKEN` — Refreshes theme styling based on the active token.
* `§THEME` — Cycles through accent colors.
* `§RUNE` — Shows the character symbol corresponding to the active token.
* `§TOKENS` — Prints the total count of recognized user permits.
* `§ENCRYPT` — Encrypts a PAT.
* `§ENCLEGACY` — Generates a legacy `enc:` string.
* `§DECRYPT` — Decrypts a token.
* `§MASTER` — Manages the master passphrase mode.
* `§PURGE` — Deletes expired entries and files.
* `§HELP` — Displays help documentation.

---

## 7. Troubleshooting & Operational Guide

### 7.1 Managing ActiveX Warnings in HTA Mode
* If Windows displays security warnings when executing native commands:
  1. Ensure the HTA file contains the correct `<HTA:APPLICATION>` tag.
  2. Verify that the file exists in a trusted local folder (e.g. outside user directories that have strict execution constraints).

### 7.2 Debugging Network Connectivity
* Open the **Runic Command Pad** (`Ctrl+Alt+R`) and enter `1-5-9` to open the console overlay.
* This logs the status codes of GitHub API queries. Look for common status code hints:
  * **401 Unauthorized:** The active PAT has expired or lacks correct permissions.
  * **403 Forbidden:** The IP has been rate-limited, or the repository requires Single Sign-On (SSO) authorization.
  * **404 Not Found:** The configured repo path, branch, or file name is incorrect.

### 7.3 Verifying Web Mode Shim Logs
* If you run `ssx_share_v11_web.html` in a modern browser, open the browser's developer tools (F12) to inspect virtualization actions.
* The shim outputs warnings prefixed with `[SSX WEB]` to log simulated ActiveX actions, blocked commands, and file operations.
