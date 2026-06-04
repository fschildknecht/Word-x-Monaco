# Word x Monaco

A COM add-in for Microsoft Word (Windows) that lets you embed **Monaco-style
code blocks** in a document. Double-click / click into a block and a sidebar
opens with the real **Monaco editor** (the editor that powers VS Code) for
syntax-highlighted editing. On save, the block is re-rendered into the document
as a dark, VSCode-looking snippet — with per-token colors applied directly to
the Word text.

Runs **100% offline**: no server, no internet dependency. Monaco is bundled
locally and served to an embedded WebView2 from `https://wordxmonaco.local/`.

## How it works

```
Word document
 └─ Content control  "monaco-{id}"   ← a locked 2-row table (header + code)
                                       rendered to look like a VSCode block

Task pane (sidebar)
 └─ WebView2 → https://wordxmonaco.local/editor.html → Monaco editor
```

- **Insert:** `Add-ins` ribbon tab → **Insert Code** button. A block is created
  and the editor opens.
- **Edit:** click into a block → the sidebar loads its code.
- **Save:** the editor sends the code + per-token colors to C#, which rewrites
  the block in the document.

### Code block storage (on the content control)

| Field | Value |
|-------|-------|
| Tag   | `monaco-{id}` |
| Title | `monaco\|{language}\|{theme}` |
| Body  | the rendered table (header bar + colored code) |

## Project layout

| File | Role |
|------|------|
| `AddIn.cs` | COM add-in entry point (`IDTExtensibility2` + `ICustomTaskPaneConsumer`); creates the task pane, the ribbon button, and wires selection events |
| `OfficeInterop.cs` | Hand-written COM interfaces (no Office/Extensibility PIAs) |
| `MonacoPaneControl.cs` | ActiveX WinForms control hosting WebView2; maps the local `web/` folder |
| `Bridge.cs` | JS ↔ C# messaging; load-on-click and save-and-render logic |
| `BlockRenderer.cs` | Renders/updates the in-document block (table + per-token colors) |
| `Log.cs` | File logger → `%LOCALAPPDATA%\WordxMonaco\addin.log` |
| `web/editor.*` | Monaco UI (HTML/CSS/JS) |
| `web/monaco/` | Monaco 0.55.1, downloaded offline by `setup-monaco.ps1` |

## Build & install

```powershell
# 1. Download Monaco offline (only needed once, or if web\monaco\ is missing)
.\setup-monaco.ps1

# 2. Build
dotnet build -c Release

# 3. Register the add-in (self-elevates to admin; needed for COM registration)
.\install.ps1

# 4. (Re)start Word.  Look under the "Add-ins" ribbon tab for "Insert Code".
```

To remove:

```powershell
.\uninstall.ps1
```

Troubleshooting: check `%LOCALAPPDATA%\WordxMonaco\addin.log`.

## Color model

Word stores colors as `R + G*256 + B*65536` (not BGR). `BlockRenderer.Hex()`
converts `#RRGGBB` accordingly. The editor (`editor.js`) tokenizes the code with
Monaco on the main thread, maps each token scope to a VSCode "Dark+" color, and
sends `{start, length, color}` runs that the renderer applies as character
formatting.

## Known limitations / follow-ups

- **Worker-backed language services are disabled.** Monaco 0.55's `min/vs`
  bundle is AMD on the main thread but expects ESM web workers, which can't be
  loaded from the AMD bundle. Syntax highlighting and editing work fully
  (main-thread tokenization); rich IntelliSense and the built-in formatters for
  TS/JS/JSON/CSS/HTML do not. To enable them, switch the front-end to Monaco's
  ESM distribution loaded via native ES modules / import maps.
- The "open on click" uses Word's selection-change event (the block is locked,
  so clicking into it opens the editor). A true double-click gesture is not a
  native Word event.
- Single active editor pane shared across all blocks (loads the clicked block).
