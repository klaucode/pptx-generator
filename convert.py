#!/usr/bin/env python3
"""
pptx_to_template.py
-------------------
Vytvorí _TPL.pptx šablóny zo screenshotov každej snímky.
Používa natívny Microsoft PowerPoint pre 100% verné renderovanie.

  Windows + MS Office  →  COM automation (pywin32)
  macOS   + MS Office  →  AppleScript (osascript, bez extra knižníc)

Použitie:
  python pptx_to_template.py                          # aktuálny priečinok
  python pptx_to_template.py /cesta/k/priecinku
  python pptx_to_template.py --dpi 220                # vyššie rozlíšenie
  python pptx_to_template.py --skip-existing

Závislosti:
  pip install python-pptx Pillow
  Windows: pip install pywin32
  macOS:   nič extra (osascript je súčasť systému)
"""

import sys
import os
import shutil
import subprocess
import argparse
import platform
import time
import re
from pathlib import Path

# ── Kontrola python-pptx a Pillow ───────────────────────────────────────────

try:
    from pptx import Presentation
    from pptx.util import Emu
except ImportError:
    print("[CHYBA] Chýba knižnica python-pptx.  →  pip install python-pptx")
    sys.exit(1)

try:
    from PIL import Image
except ImportError:
    print("[CHYBA] Chýba knižnica Pillow.  →  pip install Pillow")
    sys.exit(1)

# ── Detekcia platformy ───────────────────────────────────────────────────────

PLATFORM = platform.system()   # "Windows" | "Darwin" | "Linux"
SCRIPT_DIR = Path(__file__).resolve().parent
TMP_ROOT = SCRIPT_DIR / "tmp"
OUTPUT_ROOT = SCRIPT_DIR / "output"


def debug_print_lines(title: str, text: str):
    print(f"  [DEBUG] {title}")
    for idx, line in enumerate(text.splitlines(), 1):
        print(f"    {idx:03d}: {line}")


def debug_list_images(label: str, root: Path):
    images = collect_exported_images(root)
    print(f"  [DEBUG] {label}: {len(images)} image(s) in {root}")
    for p in images[:30]:
        try:
            size = p.stat().st_size
        except OSError:
            size = -1
        print(f"    - {p} ({size} B)")


def run_osascript(script: str, label: str) -> subprocess.CompletedProcess:
    debug_print_lines(f"AppleScript ({label})", script)
    result = subprocess.run(["osascript", "-e", script], capture_output=True, text=True)
    print(f"  [DEBUG] AppleScript ({label}) return code: {result.returncode}")
    if result.stdout.strip():
        print(f"  [DEBUG] AppleScript ({label}) stdout:\n{result.stdout.strip()}")
    if result.stderr.strip():
        print(f"  [DEBUG] AppleScript ({label}) stderr:\n{result.stderr.strip()}")
    return result


def run_command_debug(cmd: list[str], label: str) -> subprocess.CompletedProcess:
    print(f"  [DEBUG] CMD ({label}): {' '.join(cmd)}")
    result = subprocess.run(cmd, capture_output=True, text=True)
    print(f"  [DEBUG] CMD ({label}) return code: {result.returncode}")
    if result.stdout.strip():
        print(f"  [DEBUG] CMD ({label}) stdout:\n{result.stdout.strip()}")
    if result.stderr.strip():
        print(f"  [DEBUG] CMD ({label}) stderr:\n{result.stderr.strip()}")
    return result


def collect_exported_images(out_dir: Path) -> list:
    """Nájde exportované obrázky zo snímok (rôzne názvy a prípony podľa Office verzie)."""
    exts = {".png", ".jpg", ".jpeg"}
    images = [p for p in out_dir.rglob("*") if p.is_file() and p.suffix.lower() in exts]

    def sort_key(path: Path):
        nums = re.findall(r"\d+", path.stem)
        first_num = int(nums[0]) if nums else 10**9
        return (first_num, path.name.lower())

    return sorted(images, key=sort_key)


def collect_recent_slide_images(search_dir: Path, since_ts: float, min_count: int = 1) -> list:
    """Fallback: nájde čerstvo vytvorené obrázky snímok v inom priečinku."""
    exts = {".png", ".jpg", ".jpeg"}
    recent = []

    for p in search_dir.rglob("*"):
        if not p.is_file() or p.suffix.lower() not in exts:
            continue
        try:
            if p.stat().st_mtime < since_ts:
                continue
        except OSError:
            continue
        if "slide" in p.stem.lower():
            recent.append(p)

    recent = sorted(recent, key=lambda p: p.stat().st_mtime)
    return recent if len(recent) >= min_count else []


def wait_for_macos_exports(
    out_dir: Path,
    source_dir: Path,
    since_ts: float,
    expected_count: int,
    timeout_sec: int = 20
) -> list:
    """Po exporte chvíľu počká, kým PowerPoint fyzicky dopíše obrázky na disk."""
    deadline = time.time() + timeout_sec
    best = []
    tick = 0

    while time.time() < deadline:
        tick += 1
        images = collect_exported_images(out_dir)
        print(f"  [DEBUG] Poll {tick}: {len(images)} image(s) in {out_dir}")
        if len(images) >= expected_count:
            return images
        if images:
            best = images

        recovered = collect_recent_slide_images(source_dir, since_ts, min_count=1)
        if recovered:
            print(f"  [DEBUG] Poll {tick}: našiel som {len(recovered)} čerstvých obrázkov pri zdroji")
            for src in recovered:
                dst = out_dir / src.name
                if not dst.exists():
                    shutil.copy2(src, dst)
                    print(f"  [DEBUG] Poll {tick}: skopírované {src.name} -> {dst}")
            images = collect_exported_images(out_dir)
            if len(images) >= expected_count:
                return images
            if images:
                best = images

        time.sleep(1)

    return best

# ── Windows: COM automation (pywin32) ───────────────────────────────────────

def export_slides_windows(pptx_path: Path, out_dir: Path, dpi: int) -> list:
    """Otvorí PowerPoint cez COM a exportuje každú snímku ako PNG."""
    try:
        import win32com.client
        import pythoncom
    except ImportError:
        print("[CHYBA] Chýba pywin32.  →  pip install pywin32")
        sys.exit(1)

    pythoncom.CoInitialize()
    ppt_app = None
    presentation = None

    try:
        ppt_app = win32com.client.Dispatch("PowerPoint.Application")
        ppt_app.Visible = True

        presentation = ppt_app.Presentations.Open(
            str(pptx_path.resolve()),
            ReadOnly=True,
            Untitled=False,
            WithWindow=False
        )

        slide_width  = presentation.PageSetup.SlideWidth
        slide_height = presentation.PageSetup.SlideHeight

        scale = dpi / 72.0
        export_width  = int(slide_width  * scale)
        export_height = int(slide_height * scale)

        images = []
        slide_count = presentation.Slides.Count
        print(f"  Exportujem {slide_count} snímok cez PowerPoint (Windows) …")

        for i in range(1, slide_count + 1):
            img_path = out_dir / f"slide-{i:04d}.png"
            presentation.Slides(i).Export(
                str(img_path.resolve()),
                "PNG",
                export_width,
                export_height
            )
            images.append(img_path)
            print(f"    Snímka {i}/{slide_count} ✓")

        return images

    finally:
        if presentation:
            presentation.Close()
        if ppt_app:
            ppt_app.Quit()
        pythoncom.CoUninitialize()


# ── macOS: AppleScript (osascript) ──────────────────────────────────────────

def export_slides_macos(pptx_path: Path, out_dir: Path, dpi: int) -> list:
    """Otvorí PowerPoint cez AppleScript a exportuje každú snímku ako PNG."""

    pptx_abs = str(pptx_path.resolve())
    out_abs  = str(out_dir.resolve())

    prs = Presentation(pptx_abs)
    slide_count  = len(prs.slides)
    width_inch   = prs.slide_width  / 914400
    height_inch  = prs.slide_height / 914400
    export_width  = int(width_inch  * dpi)
    export_height = int(height_inch * dpi)

    print(f"  Exportujem {slide_count} snímok cez PowerPoint (macOS) …")
    print(f"  Rozlíšenie: {export_width}×{export_height} px (DPI={dpi})")

    script_primary = f"""
set pptxFile to POSIX file "{pptx_abs}"
set outputPath to (POSIX file "{out_abs}/slides-export.png") as text

tell application "Microsoft PowerPoint"
    set wasRunning to running
    open pptxFile
    activate
    delay 2
    set prs to active presentation
    tell prs
        -- PowerPoint na macOS exportuje PNG snímky cez "save in ... as save as PNG".
        with timeout of 600 seconds
            save in outputPath as save as PNG
        end timeout
    end tell
    delay 4

    close prs saving no
    if not wasRunning then quit
end tell
"""
    script_open_returned_doc = f"""
set pptxFile to POSIX file "{pptx_abs}"
set outputPath to (POSIX file "{out_abs}/slides-export.png") as text

tell application "Microsoft PowerPoint"
    set wasRunning to running
    set prs to open pptxFile
    activate
    delay 2
    with timeout of 600 seconds
        save prs in outputPath as "PNG"
    end timeout
    delay 4
    close prs saving no
    if not wasRunning then quit
end tell
"""
    script_open_returned_doc_no_format = f"""
set pptxFile to POSIX file "{pptx_abs}"
set outputPath to (POSIX file "{out_abs}/slides-export.png") as text

tell application "Microsoft PowerPoint"
    set wasRunning to running
    set prs to open pptxFile
    activate
    delay 2
    with timeout of 600 seconds
        save prs in outputPath
    end timeout
    delay 4
    close prs saving no
    if not wasRunning then quit
end tell
"""

    print(f"  [DEBUG] Výstupný priečinok existuje: {out_dir.exists()}")
    print(f"  [DEBUG] Výstupný priečinok zapisovateľný: {os.access(out_dir, os.W_OK)}")
    debug_list_images("Pred exportom", out_dir)

    export_started = time.time() - 2  # malá rezerva na čas zápisu súborov

    attempt_scripts = [
        ("primary", script_primary),
        ("open-returned-doc", script_open_returned_doc),
        ("open-returned-doc-no-format", script_open_returned_doc_no_format),
    ]

    images = []
    last_result = None
    for label, script in attempt_scripts:
        result = run_osascript(script, label)
        last_result = result
        if result.returncode != 0:
            continue

        images = wait_for_macos_exports(
            out_dir=out_dir,
            source_dir=pptx_path.parent,
            since_ts=export_started,
            expected_count=slide_count,
            timeout_sec=25
        )
        if images:
            print(f"  [DEBUG] Úspešný export cez variant: {label}")
            break

    if not images:
        if last_result and last_result.stderr.strip():
            print(f"  [DEBUG] AppleScript stderr: {last_result.stderr.strip()}")
        if last_result and last_result.stdout.strip():
            print(f"  [DEBUG] AppleScript stdout: {last_result.stdout.strip()}")
        print(f"  [DEBUG] Po exporte nula obrázkov v: {out_dir}")
        debug_list_images("Po exporte", out_dir)
        recent = collect_recent_slide_images(pptx_path.parent, export_started, min_count=1)
        print(f"  [DEBUG] Čerstvé obrázky pri PPTX priečinku: {len(recent)}")
        for p in recent[:30]:
            print(f"    - {p}")
        print("  [WARN] Všetky AppleScript varianty bez obrázkov, skúšam bulk export …")
        return export_slides_macos_bulk(pptx_path, out_dir, slide_count)

    for i, img in enumerate(images, 1):
        print(f"    Snímka {i}/{len(images)} ✓")
    return images


def export_slides_macos_bulk(pptx_path: Path, out_dir: Path, slide_count: int) -> list:
    """Záložná metóda: exportuje všetky snímky naraz."""
    pptx_abs = str(pptx_path.resolve())
    out_abs  = str(out_dir.resolve())

    script = f"""
set pptxFile to POSIX file "{pptx_abs}"
set outputPath to (POSIX file "{out_abs}/slides-export.png") as text

tell application "Microsoft PowerPoint"
    set prs to open pptxFile
    activate
    delay 2
    with timeout of 600 seconds
        save prs in outputPath as "PNG"
    end timeout
    delay 4
    close prs saving no
end tell
"""
    debug_print_lines("AppleScript (bulk)", script)
    debug_list_images("Pred bulk exportom", out_dir)
    result = run_osascript(script, "bulk")

    if result.returncode != 0:
        print(f"  [DEBUG] Bulk AppleScript return code: {result.returncode}")
        if result.stdout.strip():
            print(f"  [DEBUG] Bulk AppleScript stdout:\n{result.stdout.strip()}")
        print(f"[CHYBA] Záložný export tiež zlyhal:\n{result.stderr}")
        return []

    print(f"  [DEBUG] Bulk AppleScript return code: {result.returncode}")
    if result.stdout.strip():
        print(f"  [DEBUG] Bulk AppleScript stdout:\n{result.stdout.strip()}")
    if result.stderr.strip():
        print(f"  [DEBUG] Bulk AppleScript stderr:\n{result.stderr.strip()}")

    images = collect_exported_images(out_dir)
    debug_list_images("Po bulk exporte", out_dir)
    return images


def export_slides_macos_soffice(pptx_path: Path, out_dir: Path, dpi: int, expected_count: int) -> list:
    """Fallback pre macOS: LibreOffice -> PDF -> PNG."""
    print("  [INFO] Skúšam fallback cez LibreOffice (soffice) …")
    soffice = shutil.which("soffice")
    pdftoppm = shutil.which("pdftoppm")

    if not soffice:
        print("  [DEBUG] Fallback preskočený: 'soffice' nie je dostupný.")
        return []
    if not pdftoppm:
        print("  [DEBUG] Fallback preskočený: 'pdftoppm' nie je dostupný.")
        return []

    started = time.time() - 1
    pdf_res = run_command_debug(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
        "soffice-pdf"
    )
    if pdf_res.returncode != 0:
        return []

    pdf_candidates = sorted(
        [p for p in out_dir.glob("*.pdf") if p.stat().st_mtime >= started],
        key=lambda p: p.stat().st_mtime,
        reverse=True
    )
    if not pdf_candidates:
        print("  [DEBUG] Soffice fallback: nenašiel sa vygenerovaný PDF súbor.")
        return []

    pdf_path = pdf_candidates[0]
    ppm_prefix = out_dir / "slide"
    ppm_res = run_command_debug(
        [pdftoppm, "-png", "-rx", str(dpi), "-ry", str(dpi), str(pdf_path), str(ppm_prefix)],
        "pdftoppm"
    )
    if ppm_res.returncode != 0:
        return []

    generated = sorted(out_dir.glob("slide-*.png"))
    for idx, src in enumerate(generated, 1):
        dst = out_dir / f"slide-{idx:04d}.png"
        if src != dst:
            src.rename(dst)

    images = collect_exported_images(out_dir)
    debug_list_images("Po soffice fallback exporte", out_dir)
    if expected_count and len(images) < expected_count:
        print(f"  [DEBUG] Soffice fallback exportoval {len(images)}/{expected_count} obrázkov.")
    return images


# ── Dispatch podľa platformy ─────────────────────────────────────────────────

def export_slides(pptx_path: Path, out_dir: Path, dpi: int) -> list:
    if PLATFORM == "Windows":
        return export_slides_windows(pptx_path, out_dir, dpi)
    elif PLATFORM == "Darwin":
        images = export_slides_macos(pptx_path, out_dir, dpi)
        if images:
            return images

        # Posledný fallback na macOS, ak AppleScript API v konkrétnej verzii Office nefunguje.
        prs = Presentation(str(pptx_path))
        return export_slides_macos_soffice(
            pptx_path=pptx_path,
            out_dir=out_dir,
            dpi=dpi,
            expected_count=len(prs.slides)
        )
    else:
        print(f"[CHYBA] Platforma '{PLATFORM}' nie je podporovaná.")
        print("        Skript funguje len na Windows a macOS s nainštalovaným MS Office.")
        sys.exit(1)


# ── Vytvorenie _TPL.pptx ─────────────────────────────────────────────────────

def get_slide_size(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    return prs.slide_width, prs.slide_height


def create_template_pptx(pptx_path: Path, images: list, output_path: Path):
    slide_width, slide_height = get_slide_size(pptx_path)

    prs = Presentation()
    prs.slide_width  = slide_width
    prs.slide_height = slide_height

    blank_layout = prs.slide_layouts[6]

    for i, img_path in enumerate(images):
        slide = prs.slides.add_slide(blank_layout)

        pic = slide.shapes.add_picture(
            str(img_path),
            left=0, top=0,
            width=slide_width,
            height=slide_height
        )

        # Presuň obrázok na najnižšiu z-vrstvu
        slide.shapes._spTree.remove(pic._element)
        slide.shapes._spTree.insert(2, pic._element)

        print(f"    Snímka {i + 1}/{len(images)} → šablóna ✓")

    prs.save(str(output_path))
    print(f"  → Uložené: {output_path.name}")


# ── Hlavná slučka ────────────────────────────────────────────────────────────

def process_directory(target_dir: Path, dpi: int, skip_existing: bool):
    pptx_files = [
        p for p in sorted(target_dir.glob("*.pptx"))
        if not p.stem.endswith("_TPL") and not p.name.startswith("~$")
    ]

    if not pptx_files:
        print(f"Nenašli sa žiadne .pptx súbory v: {target_dir}")
        return

    print(f"Nájdené prezentácie ({len(pptx_files)}):")
    for p in pptx_files:
        print(f"  • {p.name}")
    print()
    TMP_ROOT.mkdir(parents=True, exist_ok=True)
    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    print(f"Výstupný priečinok: {OUTPUT_ROOT}")
    print()

    for pptx_path in pptx_files:
        output_path = OUTPUT_ROOT / (pptx_path.stem + "_TPL.pptx")

        if skip_existing and output_path.exists():
            print(f"[PRESKOČENÉ] {pptx_path.name} → _TPL už existuje")
            continue

        print(f"Spracovávam: {pptx_path.name}")
        safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", pptx_path.stem).strip("._") or "presentation"
        tmp_dir = TMP_ROOT / safe_stem
        if tmp_dir.exists():
            shutil.rmtree(tmp_dir, ignore_errors=True)
        tmp_dir.mkdir(parents=True, exist_ok=True)
        print(f"  Temp export: {tmp_dir}")

        images = export_slides(pptx_path, tmp_dir, dpi)

        if not images:
            print(f"  [CHYBA] Žiadne obrázky, preskakujem.\n")
            continue

        print(f"  Exportovaných {len(images)} snímok, skladám šablónu …")
        create_template_pptx(pptx_path, images, output_path)

        print()

    print("Hotovo! ✓")


# ── CLI ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Vytvorí _TPL.pptx šablóny pomocou natívneho MS PowerPoint.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__
    )
    parser.add_argument(
        "directory", nargs="?", default="./templates",
        help="Priečinok s .pptx súbormi (predvolene aktuálny)"
    )
    parser.add_argument(
        "--dpi", type=int, default=150,
        help="Rozlíšenie exportu v DPI (predvolene 150; odporúčam 220 pre Full HD)"
    )
    parser.add_argument(
        "--skip-existing", action="store_true",
        help="Preskočiť prezentácie, pre ktoré _TPL súbor už existuje"
    )

    args = parser.parse_args()
    target_dir = Path(args.directory).resolve()

    if not target_dir.is_dir():
        print(f"[CHYBA] Priečinok neexistuje: {target_dir}")
        sys.exit(1)

    print(f"Platforma:  {PLATFORM}")
    print(f"Priečinok:  {target_dir}")
    print(f"DPI:        {args.dpi}")
    print()

    process_directory(target_dir, dpi=args.dpi, skip_existing=args.skip_existing)


if __name__ == "__main__":
    main()