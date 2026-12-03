from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import fitz
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation


def _run(command: list[str], timeout: int = 240) -> subprocess.CompletedProcess:
    result = subprocess.run(command, capture_output=True, text=True, errors="replace", timeout=timeout)
    if result.returncode != 0:
        details = "\n".join(part.strip() for part in (result.stdout, result.stderr) if part.strip())
        raise RuntimeError(f"Command failed ({result.returncode}): {command[0]}\n{details}")
    return result


def _find_soffice(explicit: Path | None) -> Path | None:
    if explicit:
        path = explicit.expanduser().resolve()
        if not path.is_file():
            raise ValueError(f"LibreOffice executable not found: {path}")
        return path
    for name in ("soffice", "libreoffice"):
        executable = shutil.which(name)
        if executable:
            return Path(executable)
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
    ]
    for variable in ("PROGRAMFILES", "PROGRAMFILES(X86)"):
        base = os.environ.get(variable)
        if base:
            candidates.append(str(Path(base) / "LibreOffice" / "program" / "soffice.exe"))
    for candidate in candidates:
        path = Path(candidate)
        if path.is_file():
            return path
    return None


def _convert_libreoffice(pptx: Path, pdf: Path, soffice: Path) -> None:
    with tempfile.TemporaryDirectory(prefix="ppt-skill-lo-") as directory:
        temporary = Path(directory)
        conversion = temporary / "conversion"
        profile = temporary / "profile"
        conversion.mkdir()
        profile.mkdir()
        _run([
            str(soffice), f"-env:UserInstallation={profile.as_uri()}", "--headless",
            "--convert-to", "pdf", "--outdir", str(conversion), str(pptx),
        ])
        generated = conversion / f"{pptx.stem}.pdf"
        if not generated.is_file():
            raise RuntimeError("LibreOffice completed without producing the expected PDF")
        shutil.copy2(generated, pdf)


def _convert_powerpoint(pptx: Path, pdf: Path) -> None:
    powershell = shutil.which("powershell.exe") or shutil.which("powershell")
    if not powershell:
        raise RuntimeError("Windows PowerPoint fallback requires powershell.exe")
    script = Path(__file__).with_name("export_powerpoint.ps1")
    with tempfile.TemporaryDirectory(prefix="ppt-skill-powerpoint-") as directory:
        generated = Path(directory) / f"{pptx.stem}.pdf"
        _run([
            powershell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
            "-File", str(script), "-InputPath", str(pptx), "-OutputPath", str(generated),
        ])
        if not generated.is_file():
            raise RuntimeError("PowerPoint completed without producing the expected PDF")
        shutil.copy2(generated, pdf)


def _convert_to_pdf(pptx: Path, pdf: Path, backend: str, soffice_arg: Path | None) -> str:
    soffice = _find_soffice(soffice_arg) if backend in {"auto", "libreoffice"} else None
    if backend == "libreoffice":
        if soffice is None:
            raise RuntimeError("LibreOffice not found; install it or use --backend powerpoint on Windows")
        _convert_libreoffice(pptx, pdf, soffice)
        return "libreoffice"
    if backend == "powerpoint":
        if os.name != "nt":
            raise RuntimeError("PowerPoint PDF export is only available on Windows")
        _convert_powerpoint(pptx, pdf)
        return "powerpoint"
    failures: list[str] = []
    if soffice is not None:
        try:
            _convert_libreoffice(pptx, pdf, soffice)
            return "libreoffice"
        except (RuntimeError, OSError, subprocess.TimeoutExpired) as error:
            failures.append(f"LibreOffice: {error}")
    else:
        failures.append("LibreOffice: executable not found")
    if os.name == "nt":
        try:
            _convert_powerpoint(pptx, pdf)
            return "powerpoint"
        except (RuntimeError, OSError, subprocess.TimeoutExpired) as error:
            failures.append(f"PowerPoint: {error}")
    else:
        failures.append("PowerPoint: fallback is only available on Windows")
    raise RuntimeError("No PDF backend succeeded.\n" + "\n".join(failures))


def _contact_sheet(images: list[Path], output: Path) -> None:
    columns = min(3, len(images))
    rows = (len(images) + columns - 1) // columns
    cell_width, cell_height = 520, 326
    canvas = Image.new("RGB", (columns * cell_width + 20, rows * cell_height + 20), "#E9EEF4")
    draw = ImageDraw.Draw(canvas)
    try:
        font = ImageFont.load_default(size=20)
    except TypeError:
        font = ImageFont.load_default()
    for index, image_path in enumerate(images):
        row, column = divmod(index, columns)
        x = 20 + column * cell_width
        y = 20 + row * cell_height
        with Image.open(image_path) as source:
            image = source.convert("RGB")
            image.thumbnail((480, 270), Image.Resampling.LANCZOS)
            image_x = x + (480 - image.width) // 2
            image_y = y + (270 - image.height) // 2
            canvas.paste(image, (image_x, image_y))
            draw.rectangle(
                (image_x - 1, image_y - 1, image_x + image.width, image_y + image.height),
                outline="#B8C4D1", width=1,
            )
        draw.text((x, y + 282), f"Slide {index + 1:02d}", fill="#17324D", font=font)
    canvas.save(output)


def _render_pdf(pdf: Path, pptx: Path, output_dir: Path, dpi: int) -> list[Path]:
    expected_pages = len(Presentation(pptx).slides)
    images: list[Path] = []
    with fitz.open(pdf) as document:
        if len(document) != expected_pages:
            raise RuntimeError(
                f"PDF page count {len(document)} does not match PPTX slide count {expected_pages}"
            )
        for old_image in output_dir.glob("slide-*.png"):
            old_image.unlink()
        scale = dpi / 72.0
        matrix = fitz.Matrix(scale, scale)
        for index, page in enumerate(document, start=1):
            image_path = output_dir / f"slide-{index:03d}.png"
            page.get_pixmap(matrix=matrix, alpha=False).save(image_path)
            images.append(image_path)
    _contact_sheet(images, output_dir / "contact-sheet.png")
    return images


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Render PPTX through PDF to full-page PNGs and a contact sheet.")
    parser.add_argument("pptx", type=Path, help="Presentation to render")
    parser.add_argument("--output-dir", type=Path, help="Defaults to <pptx-stem>_rendered beside the deck")
    parser.add_argument("--dpi", type=int, default=144, help="PNG resolution; 144 produces 1920×1080 for 16:9")
    parser.add_argument("--backend", choices=("auto", "libreoffice", "powerpoint"), default="auto")
    parser.add_argument("--soffice", type=Path, help="Explicit LibreOffice executable path")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        pptx = args.pptx.expanduser().resolve()
        if not pptx.is_file() or pptx.suffix.lower() != ".pptx":
            raise ValueError(f"Valid .pptx file required: {pptx}")
        if not 72 <= args.dpi <= 300:
            raise ValueError("--dpi must be between 72 and 300")
        output_dir = (args.output_dir or pptx.with_name(f"{pptx.stem}_rendered")).expanduser().resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
        pdf = output_dir / f"{pptx.stem}.pdf"
        backend = _convert_to_pdf(pptx, pdf, args.backend, args.soffice)
        images = _render_pdf(pdf, pptx, output_dir, args.dpi)
        print(f"Rendered {len(images)} slide(s) with {backend} at {args.dpi} DPI")
        print(f"PDF: {pdf}")
        print(f"PNGs and contact sheet: {output_dir}")
        return 0
    except (ValueError, RuntimeError, OSError, subprocess.TimeoutExpired, fitz.FileDataError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
