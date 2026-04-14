---
name: onlyoffice-plugin
description: >
  OnlyOffice plugin/add-in builder. Creates, scaffolds, and adapts plugins for
  OnlyOffice Desktop Editors and Document Server. Covers config.json manifests,
  panel/window/background plugin types, Document Builder API (callCommand),
  executeMethod API, event system, toolbar and context menu customization,
  i18n, installation, and distribution. Can port Microsoft Office add-ins to
  OnlyOffice. Triggers on: "OnlyOffice", "OnlyOffice plugin", "ONLYOFFICE",
  "office plugin", "document editor plugin", "port Word add-in to OnlyOffice".
---

# OnlyOffice Plugin Builder

Create, scaffold, debug, and port plugins for OnlyOffice editors (word, cell, slide, pdf).

## Quick Reference

| Command | What it does |
|---------|-------------|
| `/onlyoffice-plugin create <name>` | Scaffold a new plugin (config.json + index.html + code.js) |
| `/onlyoffice-plugin port <path>` | Port a Microsoft Office add-in to OnlyOffice |
| `/onlyoffice-plugin validate <path>` | Validate config.json and plugin structure |
| `/onlyoffice-plugin package <path>` | Package as .plugin file for distribution |

---

## 1. Plugin Anatomy

Every plugin needs at minimum:

```
my-plugin/
  config.json        # Manifest (required)
  index.html         # Entry point loaded in iframe (required)
  scripts/
    code.js          # Plugin logic (required)
  resources/
    img/
      icon.png       # 40x40 toolbar icon
      icon@2x.png    # 80x80 HiDPI variant
```

### index.html Template

```html
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8" />
    <title>Plugin Name</title>
    <script type="text/javascript" src="https://onlyoffice.github.io/sdkjs-plugins/v1/plugins.js"></script>
    <script type="text/javascript" src="https://onlyoffice.github.io/sdkjs-plugins/v1/plugins-ui.js"></script>
    <link rel="stylesheet" href="https://onlyoffice.github.io/sdkjs-plugins/v1/plugins.css">
    <link rel="stylesheet" href="styles/main.css">
</head>
<body style="width:100%;height:100%;margin:0;padding:0;overflow:hidden;">
    <div id="container"></div>
    <script type="text/javascript" src="scripts/code.js"></script>
</body>
</html>
```

**SDK scripts:**
- `plugins.js` — **Required**. Provides `window.Asc.plugin` object.
- `plugins-ui.js` — Optional. Pre-built UI components matching editor theme.
- `plugins.css` — Optional. Stylesheet for visual consistency with editor.

---

## 2. config.json Schema

### Root-Level Fields

| Field | Type | Required | Description |
|---|---|---|---|
| `guid` | string | **Yes** | `"asc.{UUID}"` — unique plugin ID |
| `name` | string | **Yes** | Display name in toolbar |
| `nameLocale` | object | No | `{"fr":"Nom","de":"Name","it":"Nome"}` |
| `version` | string | No | `"1.0"` |
| `baseUrl` | string | No | Base path for relative URLs |
| `group` | object | No | `{"name":"Group","rank":2}` |
| `help` | string | No | URL to help page |
| `minVersion` | string | No | Minimum editor version `"6.3.0"` |
| `offered` | string | No | Author name |
| `variations` | array | **Yes** | At least one variation object |

### Variation Object

| Field | Type | Description |
|---|---|---|
| `type` | string | **`"panel"`**, `"panelRight"`, `"window"`, `"background"`, `"system"`, `"unvisible"` |
| `url` | string | Entry HTML file, e.g. `"index.html"` |
| `description` | string | Description for marketplace |
| `descriptionLocale` | object | Localized descriptions |
| `EditorsSupport` | array | `["word"]`, `["word","cell","slide","pdf"]` |
| `icons` | string | Path to icon, e.g. `"resources/img/icon.png"` |
| `size` | array | Modal dimensions `[width, height]` px (window type only) |
| `buttons` | array | `[{"text":"OK","primary":true,"textLocale":{"fr":"Valider"}}]` |
| `initData` | string | `""`, `"text"`, `"encryption"` |
| `initDataType` | string | `"none"`, `"text"`, `"html"`, `"ole"`, `"desktop"` |
| `initOnSelectionChanged` | boolean | Re-fire init when selection changes |
| `isCustomWindow` | boolean | Custom window without standard borders |
| `isDisplayedInViewer` | boolean | Show in viewer mode |
| `isViewer` | boolean | Only work in viewer mode |
| `store` | object | Marketplace metadata |

### Plugin Types

| Type | Behavior |
|---|---|
| `"panel"` | **Left sidebar** — multiple can run simultaneously |
| `"panelRight"` | **Right sidebar** — same as panel but on right |
| `"window"` | **Modal dialog** — blocks editor interaction |
| `"background"` | **No UI** — starts automatically, persists, cannot be disabled |
| `"system"` | Same as background |
| `"unvisible"` | No UI on launch but can create windows/panels later |

### Example config.json

```json
{
  "guid": "asc.{FFE1F462-1EA2-4391-990D-4CC84940B754}",
  "name": "Swiss Case Law",
  "nameLocale": {
    "fr": "Jurisprudence suisse",
    "de": "Schweizer Rechtsprechung",
    "it": "Giurisprudenza svizzera"
  },
  "version": "1.0",
  "offered": "OpenCaseLaw",
  "variations": [
    {
      "type": "panel",
      "url": "index.html",
      "description": "Search Swiss court decisions",
      "EditorsSupport": ["word"],
      "icons": "resources/img/icon.png",
      "initDataType": "none",
      "initOnSelectionChanged": false,
      "isDisplayedInViewer": true,
      "buttons": []
    }
  ]
}
```

---

## 3. Plugin Lifecycle & Events

### Mandatory Methods

```javascript
// Called when plugin initializes (or on selection change if initOnSelectionChanged=true)
window.Asc.plugin.init = function(data) {
    // data depends on initDataType
};

// Called when buttons are clicked. id = button index, -1 = close/cancel
window.Asc.plugin.button = function(id) {
    if (id === -1) {
        this.executeCommand("close", "");
    }
};
```

### Key Events

| Event | When |
|---|---|
| `onDocumentContentReady` | Document loaded |
| `onTargetPositionChanged` | Cursor moves |
| `onClick` | User clicks in editor |
| `onAddComment` | Comment added |
| `onRemoveComment` | Comment removed |
| `onContextMenuShow` | Context menu displayed |
| `onToolbarMenuClick` | Toolbar button clicked |
| `onExternalPluginMessage` | Message from another plugin |
| `onMethodReturn` | executeMethod returns value |

### Event Attachment (v8.2+)

```javascript
Asc.plugin.attachEditorEvent("onDocumentContentReady", () => {
    console.log("Document ready");
});

// Legacy (still works):
Asc.plugin.event_onAddComment = (data) => { console.log(data); };
```

---

## 4. Document Manipulation API

### A) callCommand — Run Document Builder API Code

Code runs in an **isolated context**. No access to plugin variables, DOM, or closures.
Pass data via `Asc.scope` (strings, numbers, arrays, plain objects — NOT functions).

```javascript
Asc.scope.myText = "Hello World";
Asc.plugin.callCommand(function() {
    var oDocument = Api.GetDocument();
    var oParagraph = Api.CreateParagraph();
    oParagraph.AddText(Asc.scope.myText);
    oDocument.InsertContent([oParagraph]);
}, false,  // isClose: close plugin after?
   true,   // isCalc: recalculate document?
   function(returnValue) { /* callback */ }
);
```

**Key Builder API objects (word):**
- `Api.GetDocument()` — returns CDocumentContent
- `Api.CreateParagraph()` — new paragraph
- `Api.CreateRun()` — new text run
- `Api.CreateHyperlink(url, text)` — hyperlink
- `oDocument.InsertContent([paragraphs])` — insert at cursor
- `oDocument.GetAllParagraphs()` — all paragraphs
- `oParagraph.AddText(text)` — add text
- `oParagraph.SetBold(true)` / `SetItalic(true)` — formatting
- `oRun.SetFontSize(24)` / `SetColor(r,g,b)` — run formatting

### B) executeMethod — Call Editor Methods

```javascript
Asc.plugin.executeMethod("MethodName", [params], (result) => {
    console.log(result);
});
```

**Text/Content:**
- `GetSelectedText()` — returns selected text
- `PasteText(text)` — paste plain text
- `PasteHtml(html)` — paste HTML
- `InputText(text, textReplace)` — insert/replace
- `ReplaceCurrentWord(word)` — replace word at cursor
- `SearchAndReplace(params)` — find and replace
- `GetCurrentWord()` / `GetCurrentSentence()`

**Comments:**
- `AddComment(data)` — add comment (data: `{Text, UserName, Solved}`)
- `GetAllComments()` — list all
- `ChangeComment(id, data)` — edit
- `RemoveComments(ids)` — delete

**Content Controls:**
- `AddContentControl(type)` — add content control
- `GetAllContentControls()` — list all
- `InsertAndReplaceContentControls(data)` — bulk operations

**Navigation:**
- `MoveCursorToStart()` / `MoveCursorToEnd()`
- `FocusEditor()` — return focus to editor

**Document Info:**
- `GetVersion()` / `GetDocumentLang()`
- `GetFileHTML()` — get document as HTML

**UI Feedback:**
- `StartAction(type, desc)` / `EndAction(type, desc)` — progress indicator
- `ShowError(msg)` — error dialog

---

## 5. UI Customization

### Toolbar Buttons

```javascript
Asc.plugin.executeMethod("AddToolbarMenuItem", [{
    guid: Asc.plugin.guid,
    tabs: [{
        id: "Plugins",  // or "Home", "Insert", etc.
        items: [{
            id: "myBtn",
            type: "button",        // or "big-button"
            text: "My Button",
            hint: "Tooltip",
            icons: "resources/img/icon.png",
            disabled: false,
            enableToggle: false,
            lockInViewMode: true
        }]
    }]
}]);

window.Asc.plugin.event_onToolbarMenuClick = (id) => {
    if (id === "myBtn") { /* handle */ }
};
```

### Context Menu

```javascript
Asc.plugin.attachEvent("onContextMenuShow", (options) => {
    Asc.plugin.executeMethod("AddContextMenuItem", [{
        guid: Asc.plugin.guid,
        items: [{
            id: "myAction",
            text: "My Action",
            data: "custom-data",
            disabled: false
        }]
    }]);
});

Asc.plugin.attachContextMenuClickEvent("myAction", (data) => {
    // handle click
});
```

### Creating Additional Windows at Runtime

```javascript
let windowObj = {
    url: "settings.html",
    description: "Settings",
    type: "window",
    size: [400, 300],
    buttons: [{ text: "Save", primary: true }],
    isActivated: true
};
```

---

## 6. Installation & Distribution

### Desktop Editors
1. **Plugin Manager** (v7.4+): Plugins tab > Plugin Manager > Install
2. **Manual .plugin file**: Zip plugin folder → rename `.zip` to `.plugin` → install via Plugin Manager
3. **Direct folder**: Copy to `sdkjs-plugins/` directory using GUID as folder name

### Server / On-Premises
1. Copy plugin folder to:
   - Linux: `/var/www/onlyoffice/documentserver/sdkjs-plugins/`
   - Windows: `%ProgramFiles%\ONLYOFFICE\DocumentServer\sdkjs-plugins\`
2. Or via editor config:
   ```javascript
   {
     editorConfig: {
       plugins: {
         autostart: ["asc.{GUID}"],
         pluginsData: ["https://example.com/plugin/config.json"]
       }
     }
   }
   ```

### Development Install (Web Editors)
```javascript
// Browser dev console:
Asc.editor.installDeveloperPlugin("https://yourserver/config.json");
```

---

## 7. Porting from Microsoft Office Add-ins

When converting an Office.js add-in to OnlyOffice:

| Office.js | OnlyOffice Equivalent |
|---|---|
| `manifest.xml` | `config.json` |
| TaskPane | `"type": "panel"` or `"panelRight"` |
| `Office.onReady()` | `window.Asc.plugin.init = function(data) {}` |
| `Word.run(ctx => { ... ctx.sync() })` | `Asc.plugin.callCommand(function() { ... })` |
| `context.document.getSelection()` | `executeMethod("GetSelectedText", [])` |
| `range.insertText()` | `Asc.scope.text = ...; callCommand(function() { ... Api.CreateParagraph().AddText(Asc.scope.text) ... })` |
| `range.insertHtml()` | `executeMethod("PasteHtml", [html])` |
| `context.document.body.insertComment()` | `executeMethod("AddComment", [{Text: ..., UserName: ...}])` |
| `Office.context.roamingSettings` | `localStorage` (plugin iframe has its own origin) |
| Fluent UI / Fabric UI | `plugins-ui.js` + `plugins.css` |
| Ribbon XML (ExtensionPoint) | `AddToolbarMenuItem` via executeMethod |
| `Office.context.ui.displayDialogAsync()` | Create window-type variation or runtime window |

### Porting Checklist

1. **Replace manifest**: Convert `manifest.xml` → `config.json` with matching metadata
2. **Replace Office.js SDK**: Remove `office.js` script, add `plugins.js` + `plugins-ui.js`
3. **Replace initialization**: `Office.onReady()` → `window.Asc.plugin.init`
4. **Replace document API calls**: Word.run() → callCommand() with Builder API
5. **Replace selection reads**: `getSelection().load("text")` → `executeMethod("GetSelectedText")`
6. **Replace text insertion**: `insertText/insertHtml` → `callCommand` with `Api.CreateParagraph` or `executeMethod("PasteHtml")`
7. **Replace comments**: Office comment API → `executeMethod("AddComment")`
8. **Replace settings storage**: `roamingSettings` → `localStorage`
9. **Replace UI components**: Swap Fluent UI classes for OnlyOffice plugin CSS classes
10. **Test in all target editors**: Check `EditorsSupport` matches actual compatibility

### Key Differences to Watch

- **callCommand isolation**: Unlike Word.run() closures, callCommand code cannot access outer variables. Use `Asc.scope`.
- **No proxy objects**: OnlyOffice doesn't use the load/sync pattern. Builder API calls are synchronous within callCommand.
- **Strict mode**: Since v7.1, all callCommand code runs in strict mode.
- **Multiple panels**: OnlyOffice allows multiple panel plugins simultaneously (Office only allows one taskpane per add-in).

---

## 8. Gotchas & Limitations

1. **callCommand isolation**: Code inside runs in a separate sandbox. No DOM, window, plugin variables, or closures. Use `Asc.scope` to pass data (no functions).
2. **Strict mode (v7.1+)**: All callCommand code uses `"use strict"`.
3. **Iframe isolation**: Each plugin is in its own iframe. Cross-plugin: use `onExternalPluginMessage`.
4. **Modal windows block editor**: Window-type plugins are modal.
5. **Background plugins can't be disabled**: Once installed, they persist.
6. **CORS required**: For web deployment, plugin server needs CORS headers.
7. **Icon sizes**: Provide `icon.png` (40x40), `icon@2x.png` (80x80) for HiDPI.
8. **No direct document model refs**: Each callCommand is a fresh execution context.

---

## 9. Scaffolding Rules

When creating a new plugin:

1. **Generate a fresh GUID** in format `asc.{UUID}` — use `crypto.randomUUID()` or `uuidgen`.
2. **Choose the right type**: panel for sidebars, window for dialogs, background for headless.
3. **Set EditorsSupport** to only the editors the plugin actually works with.
4. **Include localized names** at minimum for EN, DE, FR if targeting Swiss/European users.
5. **Keep index.html minimal** — load SDK first, then your CSS, then your JS.
6. **Use plugins-ui.js** for theme-consistent UI components (buttons, inputs, checkboxes).
7. **Test with both light and dark themes** — OnlyOffice has theme support.

---

## References

- Official docs: https://api.onlyoffice.com/docs/plugin-and-macros/get-started/
- Config reference: https://api.onlyoffice.com/docs/plugin-and-macros/structure/configuration/
- Methods: https://api.onlyoffice.com/docs/plugin-and-macros/interacting-with-editors/text-document-api/Methods/
- Events: https://api.onlyoffice.com/docs/plugin-and-macros/interacting-with-editors/overview/how-to-attach-events/
- Toolbar: https://api.onlyoffice.com/docs/plugin-and-macros/customization/toolbar/
- Context menu: https://api.onlyoffice.com/docs/plugin-and-macros/customization/context-menu/
- Plugin examples: https://github.com/ONLYOFFICE/sdkjs-plugins
