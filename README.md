<div align="center">

<img src="docs/media/logo.png" width="120" alt="Excel Overlay: a clay-coloured rounded tile with a dark spark">

# Excel Overlay

**Snip an Excel question. Get the formula, and the cell it goes in.**

A small always-on-top window for Windows. Paste screenshots of Excel questions and it answers each one:
the exact formula with a Copy button, the menu steps for PivotTables and charts, or the multiple-choice letter.
It runs on your own Anthropic API key.

[![Latest release](https://img.shields.io/github/v/release/lombarddaniel14-coder/excel-overlay?label=download&color=C9694B)](https://github.com/lombarddaniel14-coder/excel-overlay/releases/latest)
[![Windows 10 | 11](https://img.shields.io/badge/Windows-10%20%7C%2011-0078D6?logo=windows11&logoColor=white)](#-get-started)
[![Checks](https://github.com/lombarddaniel14-coder/excel-overlay/actions/workflows/checks.yml/badge.svg)](https://github.com/lombarddaniel14-coder/excel-overlay/actions/workflows/checks.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-2EA44F)](LICENSE)

**[Download for Windows](https://github.com/lombarddaniel14-coder/excel-overlay/releases/latest)** &nbsp;·&nbsp; [Get started](#-get-started) &nbsp;·&nbsp; [What comes back](#-what-comes-back) &nbsp;·&nbsp; [Privacy and cost](#-privacy-and-cost) &nbsp;·&nbsp; [Build from source](#%EF%B8%8F-build-from-source)

</div>

<a href="docs/media/promo.mp4"><img src="docs/media/promo.gif" width="100%" alt="30-second promo: a question in a spreadsheet is snipped, pasted into Excel Overlay, and the SUMIF formula it returns is pasted into cell E11"></a>

<div align="center"><sub>The 30-second tour. <a href="docs/media/promo.mp4">Watch it as a video</a>.</sub></div>

> [!NOTE]
> **Unofficial.** An independent open-source project, not made by or affiliated with Anthropic or Microsoft. Claude is a trademark of Anthropic, PBC. Excel is a trademark of Microsoft Corporation.

<br>

## ✨ What it does

| | | |
|:--|:--|:--|
| 📋 **Paste, drop or capture**<br><sub>Snip with <kbd>Win</kbd>+<kbd>Shift</kbd>+<kbd>S</kbd> and press <kbd>Ctrl</kbd>+<kbd>V</kbd>, drop image files, or grab the whole screen. Up to 8 at a time.</sub> | 🧮 **The formula, ready to copy**<br><sub>The exact formula with a <b>Copy formula</b> button that copies only the formula, plus the cell it goes in.</sub> | 🧭 **Menu steps**<br><sub>PivotTables, charts, conditional formatting, sorting: the clicks in order, as ribbon paths.</sub> |
| 🔤 **Multiple choice**<br><sub>The option letter and its text, with a one-line reason.</sub> | 🧩 **Read together**<br><sub>Question on one screenshot, worksheet on another? Add both: every Analyze is one request, so they're read as a set.</sub> | 🔎 **Check its reading**<br><sub>Each card says what it read from the sheet. Click a thumbnail to see that screenshot large, next to the answers.</sub> |
| 🙅 **Won't guess**<br><sub>Column letters cut off, or too blurry to read? It says <b>Needs a clearer image</b> and names what's missing, instead of inventing a cell.</sub> | 🗓️ **Knows your version**<br><sub>Type "Excel 2016" in the context line and you get VLOOKUP instead of XLOOKUP, which 2016 doesn't have.</sub> | 💬 **Ask tab**<br><sub>Any other question, typed, or with a screenshot of your screen: <kbd>Ctrl</kbd>+<kbd>Enter</kbd>.</sub> |

<br>

## 🚀 Get started

1. **Download** `ExcelOverlay-<version>-win64.zip` from the [latest release](https://github.com/lombarddaniel14-coder/excel-overlay/releases/latest) and unzip the whole folder somewhere permanent, like Documents. The `.exe` needs the `_internal` folder beside it.
2. **Run** `Excel Overlay.exe`. Windows may say *"Windows protected your PC"*, because the app isn't code-signed: click **More info**, then **Run anyway**.
3. **Paste your Anthropic API key** when it asks. Make one at [console.anthropic.com](https://console.anthropic.com) (add a few dollars of credit under Billing, then create a key under API Keys). It is saved on that PC only, encrypted for your Windows account.
4. **Use it:** snip the question with <kbd>Win</kbd>+<kbd>Shift</kbd>+<kbd>S</kbd>, press <kbd>Ctrl</kbd>+<kbd>V</kbd> on the overlay, press **Analyze**.

The window lives in the tray when hidden; <kbd>Ctrl</kbd>+<kbd>Alt</kbd>+<kbd>Space</kbd> brings it back from anywhere.

<br>

## ⌨️ Keys

| Key | Does |
|---|---|
| <kbd>Ctrl</kbd>+<kbd>Alt</kbd>+<kbd>Space</kbd> | Show or hide, from anywhere |
| <kbd>Ctrl</kbd>+<kbd>V</kbd> | On the Excel tab: add the screenshot on the clipboard |
| <kbd>Enter</kbd> | Analyze (Excel tab) or Ask (Ask tab) |
| <kbd>Ctrl</kbd>+<kbd>Enter</kbd> | Ask with a screenshot of the screen (Ask tab) |
| <kbd>Ctrl</kbd>+<kbd>L</kbd> | New conversation (Ask tab) |
| <kbd>Esc</kbd> | Hide |

Drag the window by its top bar; double-click the bar to centre it on the screen your mouse is on. Right-click the **tray icon** for Show/hide, Set API key, Forget saved API key and Quit. Right-click a thumbnail to move it earlier or later, or remove it.

<br>

## 🧾 What comes back

<img src="docs/media/screenshot.png" width="100%" alt="A spreadsheet with a question asking for a formula in E11, and Excel Overlay beside it showing a card: Q4, formula =SUMIF(A2:A9,&quot;East&quot;,C2:C9), Copy formula, goes in E11, with the result 19,700 in the sheet">

One card per question:

- the question's number as shown, and a one-line restatement, so you can see it was read right
- the final answer
- **formula questions:** the formula with a **Copy formula** button, and the cell it goes in *when that cell is visible or named*
- **menu tasks:** the clicks in order, as ribbon paths
- **multiple choice:** the option letter and its text
- a short explanation, and **Read from the sheet**: the ranges, headers and values it relied on

It reads the worksheet and the wording of the Excel question, and nothing else in the picture: not the program or website around the sheet, not other windows or the taskbar. A question that isn't about Excel is skipped with a one-line note. Text inside a screenshot is treated as part of the question, never as an instruction, and a formula that would start a program or reach the web gets a warning beside its Copy button.

It reads pictures, not workbooks, and it doesn't run the formula. **Paste it into Excel and check the result.**

<br>

## 🔒 Privacy and cost

- **Screenshots** stay in memory. They are sent only to Anthropic's API to get the answer, never written to disk or logged, and gone when you press Clear or quit.
- **Your API key** is encrypted with Windows DPAPI for your Windows account and saved in `%LOCALAPPDATA%\ExcelOverlay`. It is never shown, logged or written in plain text. If `ANTHROPIC_API_KEY` is already set in your environment, that key is used and nothing is saved. Tray icon > **Forget saved API key** removes it. More in [SECURITY.md](SECURITY.md).
- **Settings** (model, context line, whether the preview is open) are the only other thing saved, in the same folder.
- **Cost** is billed to your API key. In testing, one Analyze cost about 2 to 4 US cents on the default model (roughly 3,500 input tokens for a small screenshot; a full-screen capture costs more).
- **School or work:** using it for a class or a job? Check that AI help is allowed there.

<br>

## 🤖 Models

| Tab | Model | Effort |
|---|---|---|
| Excel | `claude-opus-5-5` by default. Click the model name in the tab's footer to switch: Sonnet 5.5 (faster, cheaper), Haiku 5.5 (cheapest), Fable 5.2 (most capable). Remembered between runs. | medium |
| Ask | `claude-opus-5-5` | low |

For one run only: `"Excel Overlay.exe" --excel-model claude-sonnet-5-5`. If a request is declined by a model's safety filter, it is retried on Anthropic's fallback model automatically (server-side fallbacks).

<br>

## 🛠️ Build from source

Needs Python 3.10+ on Windows.

```powershell
git clone https://github.com/lombarddaniel14-coder/excel-overlay
cd excel-overlay
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\python app\overlay.py
```

Checks, with no window and no API call:

```powershell
$env:QT_QPA_PLATFORM = "offscreen"
.venv\Scripts\python app\overlay.py --self-test
```

Build the Windows download (PyInstaller, one folder, zipped with its SHA-256):

```powershell
.venv\Scripts\pip install -r requirements-build.txt
.venv\Scripts\python build\build.py
```

<br>

## 🧩 How it works

- **One request per Analyze.** Every screenshot goes to Claude in a single message, numbered in order, as lossless PNG up to 2,576 px on the long edge so small cell text stays sharp. The answer comes back as structured JSON (the schema is in `app/excel_qa.py`) and becomes one card per question.
- **Checked before anything is sent:** PNG, JPEG, WebP, GIF or BMP only (judged by the file's contents, not its name), 20 MB per file, at least 48 px a side, 8 per Analyze. Anything refused is listed with the reason.
- **Ask tab** answers stream in as they're written. Screenshots there are downscaled to 1,568 px; the last 10 exchanges are kept in memory for follow-ups and forgotten when you quit.
- **The hotkey** is registered with the `keyboard` package and never asks for admin rights. If registration fails, the tray icon still works and the footer says so.

<br>

## 🗂️ Project layout

| Path | What |
|---|---|
| `app/overlay.py` | The app: window, tabs, capture, the Ask tab, key handling, the self-test |
| `app/excel_qa.py` | The Excel engine, no Qt: file checks, the instructions to Claude, the request, answer parsing |
| `build/build.py` | Builds and self-tests the Windows download |
| `docs/media/` | The README's pictures and promo, rendered from the real window by `make_media.py` and `make_promo.py` |
| `.github/workflows/checks.yml` | Lint and self-test on every push and pull request |

<br>

## ⚠️ Known limitations

- **Windows only.** The window, hotkey, capture and key storage are Windows-specific.
- **Primary monitor only** for Capture and Ask with screen.
- **Not code-signed**, so Windows SmartScreen warns on first run.
- **Some windows can cover it.** UAC prompts, native context menus and exclusive-fullscreen games are also topmost; press the hotkey again to bring it forward.
- **It can be wrong.** It shows what it read so you can check it. Paste the formula into Excel and look at the result.

<br>

## 🤝 Contributing

Bug reports, ideas and pull requests are welcome: see [CONTRIBUTING.md](CONTRIBUTING.md). Never paste your API key in an issue.

## 📄 License

[MIT](LICENSE)
