# Laxi's Filenames Translator

Rename files and folders into any language, using Google Translate or DeepL. Windows, no install.

<img width="626" height="448" alt="preview" src="https://github.com/user-attachments/assets/a157be32-834a-41fc-a9ce-ec4322c917b9" />
<img width="536" height="556" alt="preview-options" src="https://github.com/user-attachments/assets/63bac513-6eea-45a6-8fc7-f751b0def3d1" />

## Download

Get the latest release zip from
[Releases](https://github.com/Hey-Its-Laxi/Laxis-Filenames-Translator/releases/latest).
It holds `Laxi's Filenames Translator.exe`, `README.md` and `LICENSE`. Unzip it
and run the exe. To run from these script files instead, double-click `Translate.vbs`.

## Use

1. Run `Laxi's Filenames Translator.exe` (or double-click `Translate.vbs` when using the script files).
2. Drop a folder or files onto the window.
3. Check the languages, click **Preview translations**, fix any name in place, then **Apply renames**.

Needs Windows 10+ and a connection for translating. **Offline (cached only)**
reuses cached names without touching the network; glossary, editing and undo
work offline too.

## Try the sample files

`Sample/` holds folders and files named in 16 languages: release tags
(`[SubsPlease] 君の名は。 - S01E02 [1080p][x265].mkv`), accents, right-to-left
scripts and mixed-script names. Drop `Sample` onto the window and click
**Preview translations**.

## What it does

- Drag in a folder, several folders, or single files; the list fills first, nothing is sent until Preview
- 132 languages, Google (batched, up to 24 names per request) or DeepL, and a **Swap** button for the language pair
- When Google throttles the network (HTTP 429), the stop prompt offers to open Google Translate in your browser so you can clear the block, then retry; **Options** has the same `Open Google Translate` button
- Preview every rename before anything moves: collisions, chains and parent/child moves are planned, never overwritten
- Double-click any row to fix the name yourself; Find, Failed only, Conflicts only and Hide unchanged filters
- In-app glossary editor (quoted CSV supported) and a before/after breakdown in the Help window
- Undo the last apply, even after the app was killed mid-apply; crash-safe journal
- Clean modern window with one **Options** dialog for provider, naming, filters and output; light and dark, follows Windows

## Optional

`Build-SingleExe.ps1` packs it into one windowless `LaxisFilenamesTranslator.exe`.
`TESTING.md` covers the failure suite, `BUILDING.md` the packaging, and
`CHANGELOG.md` the history.

Upgrading from 4.0: data stays in `%LOCALAPPDATA%\TranslateNames` (portable:
`TranslateNames.portable` and `TranslateNamesData`), so settings, cache,
glossary, undo history and the context-menu entry keep working.

MIT licensed.
