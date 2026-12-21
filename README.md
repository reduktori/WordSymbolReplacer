English | [Русский](README.ru.md)

# WordSymbolReplacer

A lightweight Windows WinForms utility that replaces characters, words, and phrases across entire Microsoft Word documents (body text, tables, headers, footers, footnotes, and text boxes).

Written in pure C# with zero external dependencies — compiles with the built-in .NET Framework compiler (`csc.exe`).

![WordSymbolReplacer GUI](screenshot_en.png)

## Features
- Simple WinForms window with a **RU / EN** language switcher (auto-detected from Windows locale) and drag-and-drop support for **files and entire folders** (scans subfolders recursively, skipping Word temp files `~$*` and existing `*_fixed.docx` copies).
- Works directly on **`.docx`** files while preserving formatting and styles.
- Automatically converts **`.doc`**, **`.rtf`**, and **`.odt`** to `.docx` via installed Microsoft Word.
- Editable rules stored next to the `.exe` with **separate presets per language**: `replacements.txt` (**RU**: dashes, guillemets, `ё`/`ъ`) and `replacements_en.txt` (**EN**: dashes, curly quotes, ellipsis, PDF ligatures `ﬁ`/`ﬂ`/`ﬀ`/`ﬃ`/`ﬄ`, `\nbsp`, `\shy`). Both are auto-created on demand with a special-character cheat sheet.
- Supports characters, words, phrases (including runs split across multiple XML tags), text deletion, and full collapsing of repeated spaces (`\s\s => \s`).
- Built-in **post-replacement verification** (`Remaining target matches: 0`).
- Optional **overwrite original file** checkbox (creates a safe `*_fixed.docx` copy by default).

## Usage
1. Download `WordSymbolReplacer.exe` from the **Releases** tab (or build it locally with `build.bat`).
2. Double-click `WordSymbolReplacer.exe` (or drag files/folders directly onto the `.exe` icon).
3. Drop your documents or a whole folder into the window (or click **Choose files...** / **Choose folder...**).
4. Click **Edit rules** to open `replacements.txt` in Notepad.

> For scripting without a window, CLI flags `--no-gui`, `--in-place`, and `--config <path>` are supported.
> If Windows SmartScreen warns about an unknown publisher, click **More info → Run anyway** (normal for an unsigned open-source build).

## `replacements.txt` Format
```text
# Default typographic & Cyrillic cleanup
--- => -
— => -
– => -
« => "
» => "
ё => е
Ё => Е
ъ => ь
Ъ => Ь

# English AI-text & PDF ligature cleanup (copy what you need)
“ => "
” => "
‘ => '
’ => '
… => ...
ﬁ => fi
ﬂ => fl
ﬀ => ff
ﬃ => ffi
ﬄ => ffl
\nbsp => \s
\shy =>
```
- Lines starting with `#` are comments.
- Leave the right side empty (`word =>`) to delete matching text.
- Special tokens: `\s` (space), `\t` (tab), `\nbsp` (non-breaking space), `\shy` (soft hyphen), `\\` (backslash).

## Build from Source
Run `build.bat` (only requires .NET Framework 4.x, built into Windows 10/11) to produce `WordSymbolReplacer.exe`.
