<p align="center">
  <img src="docs/icon.png" width="96" alt="Stepwise icon">
</p>

<h1 align="center">Stepwise</h1>

<p align="center">
  <b>Record your clicks. Get a finished step-by-step guide.</b><br>
  A modern replacement for the Windows Steps Recorder (<code>psr.exe</code>).
</p>

<p align="center">
  Word · PDF · HTML · PowerPoint · animated GIF · Markdown · OneNote &nbsp;|&nbsp; English · Deutsch · Română
</p>

<p align="center">
  <img src="docs/screenshot.png" width="880" alt="Editing a guide in Stepwise">
</p>

---

## Why Stepwise?

Microsoft is retiring the Steps Recorder, and its output was never pretty. Stepwise records what you do – clicks, typing, shortcuts, scrolling – takes a screenshot of each step and writes the instruction for you:

> **5. Type “Printer on 2nd floor is offline” into “Subject”.**
> **6. Select “High”.**
> **7. Press [Ctrl] + [Enter].**

You tidy up the result right on the picture and export a clean, well-designed guide in one click.

<p align="center">
  <img src="docs/guide.png" width="880" alt="Exported guide in the Premium style">
</p>

## Features

**Recording**
- Runs in the background. A small **recording bar** at the top of the screen shows a timer, the step count and buttons for Pause, Note, Photo and Stop; hover over a button to see its shortcut. It never appears in your screenshots.
- **Written like a real guide**: “Click …”, “Type … into …”, “Select …” – formal or informal (German “Sie”/“du”, Romanian “dvs.”/“tu”), or as a plain log if you prefer.
- **Smart steps**:
  - A click into a field, the text you type and a final <kbd>Enter</kbd>/<kbd>Tab</kbd> become **one** step.
  - **Menu paths** are combined: “Choose “File › Save as” from the menu” instead of three clicks, context menus included.
  - Keyboard shortcuts appear as **keycaps** instead of a meaningless screenshot.
  - Repeated keys are merged (“(3×)”).
- **Auto zoom**: in large windows the image is cropped to the area around the click – one click on “Whole image” brings the full screenshot back.
- **Title suggestion** from the program and page you worked in.
- **Double-clicks** stay separate steps, and the program or window they open is named (“– opens ‘Report.xlsx – Excel’”).
- **Clean documents**: no timestamps, window titles or program names under the steps (only in the plain log style: time and program).
- **Privacy built in**:
  - Password fields are never stored and are **blacked out automatically** in the screenshot.
  - **Email addresses, phone numbers, IBANs and card numbers** are found with the built-in Windows text recognition and pixelated automatically.
  - Every automatic black-out or pixelation can be removed again with one click if you don't need it.
  - Typed text can be hidden completely.
- Screenshot area: **active window** (incl. menus and dropdowns, without the taskbar), **full screen**, or **area around the click**.
- Notes and extra screenshots via hotkey. Clicks without a target are moved to a **trash bin** you can restore from.
- **Nothing to save by hand**: every guide is stored automatically while you record and edit, and appears under “Recent guides”.

**Editing**
- Step list on the left, selected step on the right with its picture exactly as it will be exported. **Click the text and type**; changes apply instantly.
- Image tools: **crop, black out, pixelate**, plus **magnifier, arrow, text label and numbered markers**. Numbered markers get a **legend below the image** (“① Describe the problem …”) – real text in the document, translatable per language.
- Everything you put on an image stays a separate layer: **drag a mark to move it or remove it**, any time.
- **Click marker style** of your choice – for the whole document or per step:

<p align="center">
  <img src="docs/click-styles.png" width="720" alt="Click marker styles">
</p>

- **Merge two steps** by dragging one onto its neighbour.
- **Re-record a single step** or **record more steps after any step** – no need to start over.
- **Sections** (sub-headings), an **introduction**, a **conclusion** and an optional document header for controlled documents: document no., revision, author, reviewer, release date.
- Drag & drop to reorder; <kbd>↑</kbd>/<kbd>↓</kbd> to navigate; undo.
- Hand a guide to a colleague as a `.stepwise` file (**Export → Save as file**). The file contains the original screenshots, so blacked-out areas can be uncovered in it.

**Export**

| Format | Good for |
|---|---|
| **Word / PDF / HTML** | the complete guide with overview, sections and cover |
| **PowerPoint** | training – one 16:9 slide per step, details in the speaker notes |
| **GIF** | a quick animated walkthrough to drop into Teams, Slack or an email |
| **Markdown** | wikis, Confluence, GitHub/GitLab, Azure DevOps (images go into a folder next to it) |
| **OneNote** | a OneNote section file (`.one`) with the whole guide on one page – double-click opens it in OneNote, where you can move it into any notebook; needs the OneNote desktop app |

- Three styles:
  - **Simple:** a plain document.
  - **Modern:** soft shadows.
  - **Premium:** cover page, timeline and large step numbers.
- Your own **logo and brand colour** in the documents.
- Several languages at once (`Guide_EN.pdf`, `Guide_DE.pdf`, …), a **live preview** (PDF, HTML, GIF) and an optional **default export folder**.
- The interface speaks English, German and Romanian, in **light and dark mode**.

<p align="center">
  <img src="docs/indicator.png" width="420" alt="Recording bar">
</p>

<p align="center">
  <img src="docs/screenshot-dark.png" width="880" alt="Export with live preview, dark mode">
</p>

## Download

Pre-built files are attached to each [release](../../releases):

- `Stepwise-Setup-x.y.z.exe` (**recommended**): Windows installer. Needs no admin rights, adds a Start menu entry, opens `.stepwise` files on double-click and starts fastest.
- `Stepwise.exe`: portable single file, no installation needed. Starts a little slower because it unpacks itself first.

> **Windows 10/11 only.** The window uses the Microsoft Edge WebView2 runtime, which Windows 11 already includes.

## Shortcuts

| Action | Default |
|---|---|
| Stop recording | <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>F12</kbd> |
| Pause / resume | <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>F11</kbd> |
| Add a note | <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>F10</kbd> |
| Screenshot as a step | <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>F9</kbd> |
| Undo while editing | <kbd>Ctrl</kbd> + <kbd>Z</kbd> |
| Delete the selected step or mark | <kbd>Del</kbd> |

The recording shortcuts can be changed under **Settings → Hotkeys**. They are swallowed while recording, so they never reach the program you are documenting.

## Build it yourself

1. Install [Python](https://www.python.org) 3.10–3.13 and tick *“Add python.exe to PATH”*.
2. Double-click **`build.bat`**. After a few minutes you get **`dist\Stepwise.exe`**, a portable single file with icon (and the folder `dist\Stepwise` the installer is built from).
3. Optional extras:
   - With [Inno Setup 6](https://jrsoftware.org/isdl.php) installed, the script also builds **`dist\Stepwise-Setup-<version>.exe`**.
   - **Code signing:** set `STEPWISE_SIGN_THUMB=<certificate thumbprint>` or `STEPWISE_SIGN_PFX=<file.pfx>` (plus `STEPWISE_SIGN_PASS`) before running `build.bat`. The EXE and the installer are then signed with `signtool`.

**Run from source**
```bash
pip install -r requirements.txt
pip install -r requirements-ocr.txt   # optional: text recognition for "Pixelate sensitive data"
python stepwise_web.py
```

**GitHub Actions:** the included workflow builds the EXE and the installer.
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
- **Recording bar:** hiding a window from screenshots needs Windows 10 version 2004 or later. On older systems the bar is left out automatically.
- **Settings, your guides (with the original screenshots) and a log file** are stored in `%APPDATA%\Stepwise`. Guides stay until you delete them.

## Contributing

Issues and pull requests are welcome. The core lives in `stepwise.py`, the interface in `stepwise_web.py` and `web/`. The code comments are in German.

## License

[MIT](LICENSE)
