# Visio Batch Export to Images (vsd2png)

[**中文**](README.md) | English

Pick a folder, and batch-export all `.vsd` / `.vsdx` files to PNG/JPG images in one click, preserving the folder structure. Powered by a locally installed Microsoft Visio (via COM automation).

## Features

- **Batch export**: recursively scans the selected directory for all `.vsd` / `.vsdx` files.
- **Page range**: skip the last N pages of each file and/or export only the first N pages.
- **Skip background pages**: automatically detects Visio background pages (PageType) and skips them.
- **Separate output folder (`xxx-en`)**: optionally outputs to `<input directory>-en`, keeping the original folder structure and appending `-en` to file names — handy for keeping different versions apart.
- **Image formats**: supports `.png` / `.jpg`.
- **UI logging**: background thread + queue echo, so converting large directories doesn't freeze the UI.

## How to Run

### Directly from source (requires Python + dependencies)

```bash
pip install pywin32
python vsd2png.py
```

> Requires Windows + Microsoft Visio installed (this tool drives Visio.Application through COM).

### Standalone exe (from Releases)

Download `Vsd2Png.exe` from the [Releases](https://github.com/RoyYang567/VISIO-.vsd-batch-export/releases) page and double-click to run (Visio must still be installed on the machine).

## Usage

1. Click "Browse…" and select the root directory containing the `.vsd` files.
2. (Optional) Set "Skip last N pages" / "Export only first N pages".
3. Choose the image format and whether to output into a `xxx-en` directory.
4. Click "Start", and watch the live progress in the log area.

## Building the exe (optional)

```bash
pip install pyinstaller pywin32
pyinstaller Vsd2Png.spec
```

The executable is generated at `dist/Vsd2Png.exe`.
