# PPTX Converter

This project converts PowerPoint presentations (`.pptx`) into template files (`*_TPL.pptx`) by exporting slide images and rebuilding a new deck.

## Quick Start

Use the launcher script:

```bash
./start.sh
```

By default it processes files from:

- `./templates`

Generated templates are saved to:

- `./output`

Temporary exported images are saved to:

- `./tmp`

## What `start.sh` Does

`start.sh` automatically:

1. Detects whether you are on macOS or Windows-like shell environment.
2. Creates a virtual environment in `./venv` (if missing).
3. Installs required Python packages when missing:
   - `python-pptx`
   - `Pillow`
   - `pywin32` (Windows only)
4. Runs `convert.py` with any arguments you pass.

## Examples

Process default `./templates`:

```bash
./start.sh
```

Process a custom folder:

```bash
./start.sh "/path/to/pptx/folder"
```

Use custom DPI:

```bash
./start.sh "./templates" --dpi 220
```

Skip files that already have `_TPL` output:

```bash
./start.sh "./templates" --skip-existing
```

## Requirements

- Microsoft PowerPoint installed
- Python 3.10+
- macOS or Windows

On macOS, `osascript` is used for PowerPoint automation.
