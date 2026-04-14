# OnlyOffice Plugin Skill for Claude Code

A Claude Code skill for building and porting OnlyOffice plugins (Desktop Editors + Document Server).

## What it does

When loaded into Claude Code, this skill lets Claude:

- Scaffold new OnlyOffice panel / window / background plugins
- Port existing Microsoft Office add-ins to OnlyOffice
- Generate valid `config.json` manifests
- Wire up the plugins SDK (`plugins.js`, `plugins-ui.js`)
- Use `callCommand` (Document Builder API) and `executeMethod` correctly
- Add toolbar buttons, context menu items, and custom windows
- Validate and package plugins as `.plugin` files

## Coverage

- All plugin types: `panel`, `panelRight`, `window`, `background`, `system`, `unvisible`
- Full `config.json` schema reference
- Document Builder API (text, comments, content controls, forms, OLE)
- Event system (`attachEditorEvent`, `onDocumentContentReady`, `onAddComment`, etc.)
- UI customization (toolbar, context menu, runtime windows)
- Installation paths (Desktop, on-premises, Docker, web editor config)
- Porting guide: Office.js → OnlyOffice equivalents

## Installation

### As a Claude Code skill (user-level)

```bash
git clone https://github.com/dacasine/onlyoffice-plugin-skill.git ~/.claude/skills/onlyoffice-plugin
```

The skill is loaded automatically by Claude Code at startup. Trigger it with:

```
/onlyoffice-plugin create my-plugin
/onlyoffice-plugin port ./tools/word-addin
```

…or just say things like *"create an OnlyOffice plugin"* or *"port this Word add-in to OnlyOffice"* in any conversation.

### As a project-level skill

Drop the `SKILL.md` and `templates/` into your project's `.claude/skills/onlyoffice-plugin/` directory.

## Files

| File | Purpose |
|---|---|
| `SKILL.md` | Main skill definition with full reference |
| `templates/minimal-panel/` | Barebones panel plugin scaffold |

## License

MIT
