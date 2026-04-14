# Minimal OnlyOffice Panel Plugin Template

A barebones OnlyOffice panel plugin showing:
- `config.json` with panel-type variation
- `index.html` loading the plugins SDK
- `code.js` implementing `init`, `button`, and `callCommand`

## Usage

1. Copy this folder to your project
2. Replace `{REPLACE-WITH-UUID}` in `config.json` with a real UUID (`uuidgen` on macOS/Linux)
3. Add a 40x40 `icon.png` to `resources/img/`
4. Customize `name`, `nameLocale`, `offered`, and `description`
5. Install into OnlyOffice (see main skill docs)
