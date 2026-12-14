# Contributing to Excel Overlay

Thanks for wanting to help. Bug reports and ideas are just as welcome as code: use the issue forms. Never paste your API key, and crop screenshots to the Excel part.

## Running it from source

```powershell
python -m venv .venv
.venv\Scripts\pip install -r requirements-build.txt
.venv\Scripts\python app\overlay.py
```

## Before you open a pull request

```powershell
$env:QT_QPA_PLATFORM = "offscreen"
.venv\Scripts\python app\overlay.py --self-test     # no window, no API call; should end with exit code 0
.venv\Scripts\python -m pyflakes app build docs\media
```

The same two checks run on every pull request.

- **Keep the self-test offline.** It must never call the API or need a key. Add a check to it for anything you add or fix.
- **Keep it honest.** The app must never invent a cell reference it couldn't read: a cropped or blurry screenshot gets "Needs a clearer image", not a guess. Changes to the instructions in `app/excel_qa.py` need an example of what improved.
- **Keep screenshots private.** They stay in memory only: never written to disk, never logged.
- **Keep the key private.** Never print, log or show the API key, and never store it in plain text.
- Changed how it looks? Re-render the README's media with `python docs\media\make_media.py` and `python docs\media\make_promo.py`.

## Building the Windows download

```powershell
.venv\Scripts\python build\build.py
```

It builds into `%USERPROFILE%\.excel-overlay-build`, runs the frozen exe's self-test, and zips it with a SHA-256.

## Licence

By contributing you agree that your work is released under the [MIT License](LICENSE), like the rest of the project.
