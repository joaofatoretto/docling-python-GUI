<p align="center">
  <img src="banner.png" width="100%" alt="DocuMark: documents and web pages, converted to clean Markdown">
</p>

<p align="center">
  <a href="https://github.com/joaofatoretto/docling-python-GUI/stargazers"><img src="https://img.shields.io/github/stars/joaofatoretto/docling-python-GUI?style=flat-square&logo=github&logoColor=E8ECF7&label=Star&labelColor=141A2C&color=5CF2B0" alt="Star DocuMark on GitHub"></a>
  <a href="https://www.python.org/downloads/"><img src="https://img.shields.io/badge/python-3.10%2B-3DD6E0?style=flat-square&labelColor=141A2C" alt="Python 3.10+"></a>
  <a href="https://doc.qt.io/qtforpython/"><img src="https://img.shields.io/badge/GUI-PySide6-9D7BFF?style=flat-square&labelColor=141A2C" alt="GUI: PySide6"></a>
  <a href="https://github.com/docling-project/docling"><img src="https://img.shields.io/badge/converter-Docling-8D96B2?style=flat-square&labelColor=141A2C" alt="Converter: Docling"></a>
</p>

<p align="center">
  A desktop app that turns documents (PDF, Word, PowerPoint, HTML) and web pages into clean Markdown,<br>
  built with Python and PySide6 on top of <a href="https://github.com/docling-project/docling">Docling</a>.<br>
  Drop a file or paste a link, read the Markdown, copy it or save it.
</p>

<p align="center"><sub>Formerly Docling Python GUI</sub></p>

<p align="center">
  <img src="screenshot_start.png" width="49%" alt="The start screen: an aurora glows along the top of a dark window, above &quot;Drop a document&quot;, a &quot;Choose a file&quot; button and a field to paste a link">
  <img src="screenshot_result.png" width="49%" alt="A converted report shown as Markdown, with the file name, word count and actions in the top bar">
</p>

---

## 🚀 Features

* 📄 **Documents:** Converts `.pdf`, `.docx`, `.pptx`, `.html` and `.htm` files.
* 🔗 **Web Pages from a Link:** Paste a link (in the field on the start screen, with Ctrl+V anywhere, or with Ctrl+L) or drag one in from your browser, and get that page as Markdown. DocuMark keeps the page's main content and drops menus, sidebars, footers and notice banners. Images stay as `![description](address)` links to the original image, links and footnote citations are made absolute, tracking parameters are removed, and saving suggests a file name from the page title. Links to PDFs and other documents work too.
* 🖼️ **Images from Files (optional):** Turn on "Include images from PDF, Word and PowerPoint files" (start screen, or the "Convert another…" menu). The Markdown then links to `name_images/image-01.png`, the Preview shows the images, and saving writes the `.md` with a `name_images` folder next to it, named after the saved file. Nothing else is written to disk. PDFs convert about 20% slower with this on, so it's off by default.
* M↓ **Markdown First:** The result opens as Markdown text with highlighted syntax (headings, lists, **bold**, *italic*, links, tables). Switch to Preview to check how it renders (Ctrl+1 / Ctrl+2). A web page's images load in the Preview in the background, only when it's opened, and are kept in memory only. The file name, word count and conversion time are shown above.
* 🖱️ **Easy Input:** Drop a file anywhere on the window, or choose one with the file dialog (Ctrl+O). Unsupported files are flagged while you drag them, before you drop.
* 📋 **Copy or Save:** Copy all the Markdown (Ctrl+Shift+C) or save it as a `.md` file (Ctrl+S), then open its folder with "Show in folder".
* 📁 **Remembers Folders:** The open and save dialogs start in the folders you last used, even after a restart. The window remembers its size too.
* ⚡ **Fast Startup:** The window opens and accepts files instantly; Docling loads in the background (see [Performance](#-performance)).
* ⏳ **No Blocking Pop-ups:** Progress, elapsed time and Cancel (Esc) appear in the window itself, and short messages (copied, saved, unsupported file) fade in at the bottom.
* ❗ **Clear Errors:** When a conversion fails, the window says what happened and what to do next, for files ("Try again", "Choose another file") and for links ("page not found", "the site refused the download", "Edit the link"), with the technical details below.
* 🛠️ **Platform Workarounds:**
    * Hugging Face Hub symlink errors on Windows (`OSError [WinError 1314]`).
    * Drag-and-drop path resolution on newer macOS versions.
    * Runs without a console (`pythonw.exe`), for a desktop shortcut.

### Keyboard shortcuts

| Action | Keys |
|---|---|
| Choose a file | Ctrl+O |
| Convert a web page (focus the link field) | Ctrl+L |
| Convert the link or file path on the clipboard | Ctrl+V |
| Markdown view / Preview | Ctrl+1 / Ctrl+2 |
| Copy all the Markdown | Ctrl+Shift+C |
| Save as .md | Ctrl+S |
| Cancel a conversion, close the link field | Esc |

---

## 🌌 Design: Polar Night

DocuMark is a minimal dark tool lit by an aurora. The window is polar night: no cards, panels or decoration. The only light is the aurora along the top edge, and it is also the app's status display.

### The aurora shows what's happening

| State | Aurora |
|---|---|
| Waiting for a file | Calm green, teal and violet curtains |
| Converting | Brighter, and the light starts to move |
| A file or link dragged over the window | Brightest; the page steps aside and only the aurora and "Release to convert" remain |
| A result on screen | Dimmed and raised behind the top bar, clear of the text |
| Something failed, or an unsupported file is dragged over | A red aurora (rose, magenta and violet) |

Changes between states cross-fade over 0.7 s, always starting from what's on screen, so nothing ever snaps.

### How it's drawn and how it moves

* Each of the three curtains (violet at the back, teal, green at the front) is a band of vertical rays on a wavy line, brightest at its lower edge, over a faint haze, the way real auroras look.
* Motion means work: the aurora only moves while a file converts. The curtains stay in place while their rays travel slowly sideways along them, the way light ripples along a real aurora. The front curtain moves faster than the others for depth, and each curtain gently brightens and dims.
* The loop is seamless: each curtain repeats exactly across the window width, and every movement completes whole cycles (a 90-second loop), so the end of the loop is identical to its start. The drift also resumes where it stopped instead of restarting.
* Curtains are drawn once per state and window size into images, so the animation only moves and fades those images. That keeps it light on the CPU.
* Reduced motion: the animation is skipped when Windows' "Show animations" setting is off, or with `DOCUMARK_REDUCED_MOTION=1`.

### Palette

| Role | Colour |
|---|---|
| Night (window background) | `#0A0E1A` |
| Raised surfaces (buttons, fields, messages) | `#141A2C` |
| Outlines | `#3A4670` |
| Text / body text / secondary text | `#E8ECF7` / `#CDD3E4` / `#8D96B2` |
| Aurora green: primary actions, Markdown headings | `#5CF2B0` |
| Teal: links, Markdown symbols, keyboard focus | `#3DD6E0` |
| Violet: the back curtain | `#9D7BFF` |
| Rose: errors (a red aurora) | `#FF6B81` |

### Type and layout

* **Type:** iA Writer Duo for the interface and the Preview, and iA Writer Mono for the Markdown text, from the family of the classic Markdown writing app. Both are bundled in `fonts/` (SIL Open Font License); the app falls back to Segoe UI and Consolas if the folder is missing.
* **Layout:** waiting, converting and error screens are a few centred lines. A result fills the window: a top bar (file name and stats on the left; Convert another, Markdown / Preview, Copy Markdown and Save as .md on the right) above a full-height text column of readable width. Narrow windows stack the top bar into two rows rather than squeezing it.
* **Feedback:** short messages fade in at the bottom of the window; the keyboard focus ring appears only when you navigate with the keyboard.

---

## 📂 Supported Input

* PDF Files (`.pdf`)
* Word Documents (`.docx`)
* PowerPoint Presentations (`.pptx`)
* HTML Files (`.html`, `.htm`)
* Web pages and online documents (`http://` and `https://` links)

---

## 📋 Requirements

* **Python:** Version 3.10 or higher (required by current Docling).
* **pip:** Python package installer (usually comes with Python).
* **Operating System:** Windows, macOS, or Linux (developed and tested on Windows and Linux).
* **Internet:** for converting links, and once on the first launch, when Docling downloads its models.

---

## ⚙️ Installation & Setup

1.  **Clone or Download:**
    * Clone the repository:
        ```bash
        git clone <your-repository-url>
        cd <your-repository-directory>
        ```
    * Or download the source code ZIP and extract it.

2.  **Create a Virtual Environment (Recommended):**
    ```bash
    python -m venv venv
    # On Windows
    .\venv\Scripts\activate
    # On macOS/Linux
    source venv/bin/activate
    ```

3.  **Install Dependencies:**
    ```bash
    pip install -r requirements.txt
    ```
    * **Note:** On the very first launch, Docling downloads its PDF models (layout, tables, OCR) from Hugging Face Hub in the background. This happens once and requires an internet connection.
    * If you install with `uv`, add `--compile-bytecode` (`uv pip install --compile-bytecode -r requirements.txt`). Otherwise Python compiles thousands of files on the first launch, which makes that launch noticeably slower.
    * **Upgrading from an old Docling (before the `docling-slim` split):** if the app then reports `No module named 'docling.datamodel.base_models'`, pip left Docling's files half-removed. Repair it with `pip install --force-reinstall --no-deps docling-slim docling`.

---

## ▶️ Usage

1.  Make sure you have activated your virtual environment (if you created one).
2.  Navigate to the directory containing the script.
3.  Run the application from your terminal (or with `pythonw docling_gui.py` on Windows, without a console window):

    ```bash
    python docling_gui.py
    ```

4.  Drop a supported file onto the window or click "Choose a file" (Ctrl+O), or paste a link to a web page.
5.  Read the Markdown, or switch to Preview to check how it renders.
6.  Click "Copy Markdown" or "Save as .md". To convert something else, drop it on the window or use "Convert another…".

---

## ⚡ Performance

The slow part of this app is not the GUI: it is importing Docling (and PyTorch under it) and loading its PDF models. The app is built around that:

* **Instant window.** Only Qt is imported before the window appears. You can pick or drop a file right away; it is queued and converts as soon as Docling is ready.
* **Background loading.** Docling is imported in a background thread, then the PDF models are preloaded, so the first PDF does not pay for them. A file picked during loading is converted *before* the model preload.
* **One converter per session.** Models are loaded once, not once per file. (A second converter, for PDFs with their images, is created only the first time it's needed.)
* **A plain Python thread for Docling.** Conversion runs in a `threading.Thread` fed by a queue, never inside Qt's event dispatch: on Windows, building PyTorch models from a Qt timer in a worker thread crashed the app a few seconds after start.
* **No LangChain.** The app calls Docling directly; `langchain-docling` added extra imports (chunking, tokenizers) the app never used. The Markdown output is identical.

Measured on Linux (32 cores, SSD) with Docling 2.29, same machine and documents, before → after:

| | Before | After |
|---|---|---|
| Window can accept a file (cold cache) | 4.2 s | **0.25 s** |
| First DOCX converted, picked at launch (cold cache) | 5.8 s | **3.9 s** |
| First PDF converted, picked at launch | 7.7 s | **6.9 s** |
| Each later PDF in the same session | 2.6 s | **1.2 s** |

Newer Docling versions (2.150 and later) are noticeably slower on PDFs: a two-page PDF that took about 3.4 s with Docling 2.29 takes about 17 s with 2.158 on a Windows laptop. Web pages, Word and PowerPoint files are not affected.

To see the timings on your own machine:

```bash
DOCUMARK_TIMING=1 python docling_gui.py          # macOS / Linux
set DOCUMARK_TIMING=1 && python docling_gui.py   # Windows (cmd)
```

---

## Platform Notes

* **Windows:**
    * **Hugging Face Symlink Issue:** Docling uses Hugging Face Hub for model management. On Windows, creating symbolic links (symlinks) often requires administrator privileges or enabling "Developer Mode". This can cause an `OSError: [WinError 1314] A required privilege is not held by the client` when models are downloaded/cached.
    * **Workaround:** This script *automatically* sets the environment variable `HF_HUB_DISABLE_SYMLINKS=1` before importing relevant libraries. This tells Hugging Face Hub to *copy* files instead of using symlinks, avoiding the privilege error. This might use slightly more disk space in the cache (`C:\Users\<YourUser>\.cache\huggingface`).
    * **If Errors Persist:** Although the script tries to prevent it, if you still see WinError 1314, try:
        * Enabling [Developer Mode](https://learn.microsoft.com/en-us/windows/apps/get-started/enable-your-device-for-development) in Windows Settings.
        * Running the script as an Administrator (right-click -> Run as administrator).
        * Checking permissions on your Hugging Face cache directory.

* **macOS:**
    * **Drag and Drop:** Newer macOS versions have stricter sandboxing for drag-and-drop operations. If Qt cannot resolve a dropped file, the app falls back to the `Foundation` library (pyobjc, if installed) to resolve the path.

---

## 🔧 Troubleshooting

* **`ImportError: No module named 'docling'`:** Install the dependencies with `pip install -r requirements.txt` and make sure your virtual environment is active.
* **`No module named 'docling.datamodel.base_models'`:** see the upgrade note under [Installation & Setup](#️-installation--setup).
* **A file fails to convert, or the result is empty:**
    * Ensure the file is not corrupted or password-protected.
    * The document might be empty, or made only of images.
* **A web page fails to convert, or comes out nearly empty:**
    * The error screen says whether the page couldn't be reached, wasn't found, or the site refused the download.
    * Pages that build their content with JavaScript have little text in their HTML. Open the page in your browser, save it as a web page (Ctrl+S), and drop that file on DocuMark instead.
* **`OSError` / Permission Denied:** Ensure the application has read permissions for the file you are trying to open and write permissions for the Hugging Face cache directory. Check if the file is open in another application.
* **Application Doesn't Start:** Ensure `PySide6` is installed correctly. If the `fonts/` folder is missing, the app falls back to system fonts.

---

## 📦 Core Dependencies

* **PySide6:** Qt for Python bindings (GUI framework, including the network module that loads web images in the Preview).
* **docling:** Handles the core document loading and conversion to Markdown, and fetches web pages safely.
* **iA Writer Duo and Mono:** Bundled fonts in `fonts/` (SIL Open Font License, see `fonts/LICENSE.md`).
* **(Indirect) beautifulsoup4:** Installed with Docling; used to keep a web page's main content.
* **(Indirect) huggingface_hub:** Used by Docling for model management.

---

## 📄 License

This project is currently unlicensed. The bundled fonts keep their own license (`fonts/LICENSE.md`).

---

<p align="center">
  If DocuMark saves you time, a ⭐ helps other people find it.<br><br>
  <a href="https://github.com/joaofatoretto/docling-python-GUI/stargazers"><img src="https://img.shields.io/github/stars/joaofatoretto/docling-python-GUI?style=flat-square&logo=github&logoColor=E8ECF7&label=Star&labelColor=141A2C&color=5CF2B0" alt="Star DocuMark on GitHub"></a>
</p>
