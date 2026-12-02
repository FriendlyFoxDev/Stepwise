<p align="center">
  <img src="docs/icon.png" width="96" alt="Stepwise icon">
</p>

<h1 align="center">Stepwise</h1>

<p align="center">
  <b>Record your clicks. Get a finished step-by-step guide.</b><br>
  A modern replacement for the Windows Steps Recorder (<code>psr.exe</code>).
</p>

<p align="center">
  Word · PDF · HTML · PowerPoint · animated GIF · Markdown &nbsp;|&nbsp; English · Deutsch · Română
</p>

<p align="center">
  <img src="docs/screenshot.png" width="880" alt="Stepwise main window">
</p>

---

## Why Stepwise?

Microsoft is retiring the Steps Recorder, and its output was never pretty. Stepwise records what you do – clicks, typing, shortcuts, scrolling – takes a screenshot of each step and writes the instruction for you:

> **5. Type “Printer on 2nd floor is offline” into “Subject”.**
> **6. Select “High”.**
> **7. Press [Ctrl] + [Enter].**

You polish the result in a WYSIWYG editor and export a clean, well-designed guide in one click.

<p align="center">
  <img src="docs/guide.png" width="880" alt="Exported guide in the Premium style">
</p>

## Features

**Recording**
- Runs in the background. A small **recording indicator** at the top of the screen shows a timer and the step count. Hover over it to see all shortcuts and the Pause / Note / Stop buttons. It never appears in your screenshots.
- **Written like a real guide**: “Click …”, “Type … into …”, “Select …” – formal or informal (German “Sie”/“du”, Romanian “dvs.”/“tu”), or as a plain log if you prefer.
- **Smart steps**:
  - A click into a field, the text you type and a final <kbd>Enter</kbd>/<kbd>Tab</kbd> become **one** step.
  - **Menu paths** are combined: “Choose “File › Save as” from the menu” instead of three clicks, context menus included.
  - Keyboard shortcuts appear as **keycaps** instead of a meaningless screenshot.
  - Repeated keys are merged (“(3×)”).
- **Auto zoom**: in large windows the image is cropped to the area around the click – one click on “Whole image” brings the full screenshot back.
- **Title suggestion** from the program and page you worked in.
- **Double-clicks** stay separate steps, and the program or window they open is named (“– opens ‘Report.xlsx – Excel’”).
- **Browsers**: the page name and host are used instead of the window title.
- **Privacy built in**:
  - Password fields are never stored and are **blacked out automatically** in the screenshot.
  - **Email addresses, phone numbers, IBANs and card numbers** are found with the built-in Windows text recognition and pixelated automatically.
  - Every automatic black-out or pixelation can be removed again with one click if you don't need it.
  - Typed text can be hidden completely.
- Screenshot area: **active window** (incl. menus and dropdowns, without the taskbar), **full screen**, or **area around the click**.
- Notes and extra screenshots via hotkey. Clicks without a target are moved to a **trash bin** you can restore from.
- Crash recovery: an interrupted recording is offered for restore on the next start.

**Editing**
- Step list on the left, selected step on the right exactly as it appears in the document. **Click the text and type**; changes apply instantly.
- Image tools: **crop, black out, pixelate**, plus **magnifier, arrow, text label and numbered markers**. Numbered markers get a **legend below the image** (“① Describe the problem …”) – real text in the document, translatable per language.
- Everything you put on an image stays a separate layer: **click a mark to move or delete it**, any time.
- **Click marker style** of your choice – for the whole document or per step:

<p align="center">
  <img src="docs/click-styles.png" width="720" alt="Click marker styles">
</p>

- **Re-record a single step** or **record more steps after any step** – no need to start over.
- **Sections** (sub-headings), an **introduction**, a **conclusion** and an optional document header for controlled documents: document no., revision, author, reviewer, release date.
- Drag & drop to reorder; <kbd>↑</kbd>/<kbd>↓</kbd> to navigate; full undo.
- Projects (`.stepwise`) can be saved and exported again later in any language or style.

**Export**

| Format | Good for |
|---|---|
| **Word / PDF / HTML** | the complete guide with overview, sections and cover |
| **PowerPoint** | training – one 16:9 slide per step, details in the speaker notes |
| **GIF** | a quick animated walkthrough to drop into Teams, Slack or an email |
| **Markdown** | wikis, Confluence, GitHub/GitLab, Azure DevOps (images go into a folder next to it) |

- Three styles:
  - **Simple:** a plain document.
  - **Modern:** soft shadows.
  - **Premium:** cover page, timeline and large step numbers, with a magnifier on the click spot.
- Your own **logo and brand colour**. The interface adopts the colour as well – in **light and dark mode**.
- Several languages at once (`Guide_EN.pdf`, `Guide_DE.pdf`, …), a **Preview** button and an optional **default export folder**.

<p align="center">
  <img src="docs/indicator.png" width="300" alt="Recording indicator">
  &nbsp;&nbsp;
  <img src="docs/screenshot-dark.png" width="520" alt="Stepwise in dark mode">
</p>

## Download

Pre-built files are attached to each [release](../../releases):

- `Stepwise-Setup-x.y.z.exe`: Windows installer. Needs no admin rights, adds a Start menu entry and opens `.stepwise` files on double-click.
- `Stepwise.exe`: portable single file, no installation needed.
- `Stepwise-linux-x64.tar.gz`: Linux build (glibc 2.38+, e.g. Ubuntu 24.04).

> **Recording works on Windows 10/11 only.** On Linux you can open, edit, preview and export projects.

## Shortcuts

| Action | Default |
|---|---|
| Stop recording | <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>F12</kbd> |
| Pause / resume | <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>F11</kbd> |
| Add a note | <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>F10</kbd> |
| Screenshot as a step | <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>F9</kbd> |
| Undo / Save / Open / Export / Preview | <kbd>Ctrl</kbd> + <kbd>Z</kbd> / <kbd>S</kbd> / <kbd>O</kbd> / <kbd>E</kbd> / <kbd>P</kbd> |

The recording shortcuts can be changed under **Settings → General**. They are swallowed while recording, so they never reach the program you are documenting.

## Build it yourself

**Windows**
1. Install [Python](https://www.python.org) 3.10–3.13 and tick *“Add python.exe to PATH”*.
2. Double-click **`build.bat`**. After a minute or two you get **`dist\Stepwise.exe`**, a single file with icon.
3. Optional extras:
   - With [Inno Setup 6](https://jrsoftware.org/isdl.php) installed, the script also builds **`dist\Stepwise-Setup-<version>.exe`**.
   - With [WSL](https://learn.microsoft.com/windows/wsl/install), it also builds the Linux version.
   - **Code signing:** set `STEPWISE_SIGN_THUMB=<certificate thumbprint>` or `STEPWISE_SIGN_PFX=<file.pfx>` (plus `STEPWISE_SIGN_PASS`) before running `build.bat`. The EXE and the installer are then signed with `signtool`.

**Linux**
```bash
sudo apt install python3 python3-venv python3-tk   # Debian/Ubuntu
bash build.sh                                       # → dist/linux/Stepwise
```

**Run from source**
```bash
pip install -r requirements.txt
pip install -r requirements-ocr.txt   # optional, Windows: text recognition for "Pixelate sensitive data"
python stepwise.py
```

**GitHub Actions:** the included workflow builds the Windows EXE, the installer and the Linux binary.
- Run it manually under *Actions → Build*.
- Or push a tag like `v1.0.0`, and the files are attached to a release automatically.

## Organisation-wide defaults

Want the same logo, colour, style and export folder for everyone in a team?

1. Configure Stepwise once.
2. Choose **Settings → Storage → Save as …**. This writes a `stepwise-central.json` with your logo embedded.
3. Make it available in one of these ways (first match wins):
   1. environment variable `STEPWISE_CENTRAL=<path to the file>`
   2. **Settings → Storage → Central file**, e.g. on a network drive
   3. put it **next to `Stepwise.exe`**. The installer copies it automatically if it lies next to `installer.iss`.

Centrally defined values are applied at every start. Personal preferences stay with the user: interface language, appearance and hotkeys.

<details>
<summary>Example <code>stepwise-central.json</code></summary>

```json
{
  "stepwise_central": 1,
  "settings": {
    "brand_color": "#0F766E",
    "doc_style": "modern",
    "formats": { "docx": true, "pdf": true, "html": false, "pptx": false, "gif": false, "md": false },
    "export_langs": ["en"],
    "export_dir": "\\\\server\\share\\Guides"
  },
  "logo_png": "<base64-encoded PNG – written for you by “Save as …”>"
}
```
Remove any entry you don't want to enforce.
</details>

> `stepwise-central.json` is listed in `.gitignore`. It usually contains your organisation's logo and paths, so keep it out of public repositories.

## Good to know

- **Antivirus:** a program that reads keyboard and mouse input globally looks like a keylogger to some scanners, and PyInstaller builds are sometimes flagged by mistake. Signing the EXE (see above) helps.
- **Sensitive data detection** uses the Windows text recognition (Windows 10/11, the OCR language pack of your Windows language). If it is not available, the option simply does nothing.
- **Elevated windows** (e.g. UAC prompts or programs run as administrator) can only be recorded if Stepwise itself runs as administrator.
- **Recording indicator:** hiding a window from screenshots needs Windows 10 version 2004 or later. On older systems the indicator is left out automatically.
- **Settings, recovery data and a log file** are stored in `%APPDATA%\Stepwise` (Linux: `~/.config/Stepwise`).

## Contributing

Issues and pull requests are welcome. Everything lives in a single file, `stepwise.py`, and the code comments are in German.

## License

[MIT](LICENSE)
