"""Isolated LibreOffice command-line PDF rendering."""
from __future__ import annotations

import os
import json
import shutil
import subprocess
from dataclasses import dataclass
from pathlib import Path

from pypdf import PdfReader


class ConversionError(RuntimeError):
    pass


@dataclass(frozen=True)
class PdfExportOptions:
    lossless_images: bool = True
    embed_standard_fonts: bool = True
    export_form_fields: bool = False


def pdf_filter(options: PdfExportOptions | None) -> str:
    if options is None:
        # Backwards-compatible LibreOffice defaults when not configured.
        return "pdf:calc_pdf_Export"
    values = {
        "UseLosslessCompression": options.lossless_images,
        "ReduceImageResolution": False,
        "EmbedStandardFonts": options.embed_standard_fonts,
        "ExportFormFields": options.export_form_fields,
        # Do not force one page per sheet or ignore its original print range.
        "SinglePageSheets": False,
    }
    properties = {key: {"type": "boolean", "value": str(value).lower()} for key, value in values.items()}
    return "pdf:calc_pdf_Export:" + json.dumps(properties, separators=(",", ":"))


def validate_pdf(path: Path, options: PdfExportOptions | None = None):
    """Check the PDF without saving, normalizing, or rewriting it."""
    try:
        with path.open("rb") as handle:
            if handle.read(5) != b"%PDF-":
                raise ValueError("Invalid PDF magic header")
            handle.seek(0)
            reader = PdfReader(handle, strict=True)
            if not len(reader.pages):
                raise ValueError("PDF contains no pages")
            if options is not None and not options.export_form_fields:
                form = reader.trailer["/Root"].get("/AcroForm")
                if form is not None:
                    fields = form.get_object().get("/Fields", [])
                    if hasattr(fields, "get_object"):
                        fields = fields.get_object()
                    if fields:
                        raise ValueError("The static PDF still contains interactive form fields")
                for page in reader.pages:
                    annotations = page.get("/Annots", [])
                    if hasattr(annotations, "get_object"):
                        annotations = annotations.get_object()
                    for annotation in annotations:
                        if annotation.get_object().get("/Subtype") == "/Widget":
                            raise ValueError("The static PDF still contains an interactive widget")
    except Exception as exc:
        raise ConversionError(f"Invalid PDF {path.name}: {exc}") from exc
    # qpdf is included in Docker. Native installations may use the strict
    # pypdf check alone if qpdf is not installed. Neither changes the file.
    checker = shutil.which("qpdf")
    if checker:
        try:
            result = subprocess.run([checker, "--check", str(path.resolve())], capture_output=True,
                                    encoding="utf-8", errors="replace", timeout=120, check=False)
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise ConversionError(f"PDF integrity check failed for {path.name}: {exc}") from exc
        if result.returncode:
            raise ConversionError(f"PDF integrity check reported errors or warnings for {path.name}:\n"
                                  + (result.stdout + "\n" + result.stderr).strip())


def find_soffice(explicit: str | None = None) -> str:
    preferred = explicit or os.environ.get("SOFFICE_PATH")
    if preferred:
        path = Path(preferred).expanduser()
        if path.is_file():
            return str(path.resolve())
        found = shutil.which(preferred)
        if found:
            return found
        raise ConversionError(f"LibreOffice executable not found: {preferred}")
    candidates = ["soffice.com", "soffice", "libreoffice"] if os.name == "nt" else ["soffice", "libreoffice"]
    for name in candidates:
        found = shutil.which(name)
        if found:
            return found
    if os.name == "nt":
        for var in ("ProgramFiles", "ProgramFiles(x86)", "ProgramW6432"):
            base = os.environ.get(var)
            if base:
                for exe in ("soffice.com", "soffice.exe"):
                    path = Path(base) / "LibreOffice" / "program" / exe
                    if path.is_file():
                        return str(path)
    mac = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    if mac.is_file():
        return str(mac)
    raise ConversionError(
        "LibreOffice Calc was not found. Install LibreOffice, use --soffice, "
        "or run the Docker version."
    )


def prepare_profile(profile: Path):
    user = profile / "user"
    user.mkdir(parents=True, exist_ok=True)
    preferences = user / "registrymodifications.xcu"
    if not preferences.exists():
        # Very high macro security in a fresh, isolated profile.
        preferences.write_text(
            """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry">
  <item oor:path="/org.openoffice.Office.Common/Security/Scripting">
    <prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>
  </item>
</oor:items>
""",
            encoding="utf-8",
        )


def convert_pdf(
    soffice: str,
    inputs: list[Path],
    pdf_dir: Path,
    profile: Path,
    timeout_per_sheet: int,
    options: PdfExportOptions | None = None,
) -> list[Path]:
    if not inputs:
        return []
    prepare_profile(profile)
    pdf_dir.mkdir(parents=True, exist_ok=True)
    command = [
        soffice,
        f"-env:UserInstallation={profile.resolve().as_uri()}",
        "--headless", "--nologo", "--nodefault", "--nofirststartwizard", "--norestore",
        "--convert-to", pdf_filter(options),
        "--outdir", str(pdf_dir.resolve()),
        *(str(path.resolve()) for path in inputs),
    ]
    try:
        result = subprocess.run(
            command, capture_output=True, encoding="utf-8", errors="replace",
            timeout=timeout_per_sheet * len(inputs), check=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise ConversionError(
            f"LibreOffice timed out while converting {len(inputs)} worksheet(s). "
            "Increase pdf_timeout_seconds in config.json if necessary."
        ) from exc
    except OSError as exc:
        raise ConversionError(f"Unable to launch LibreOffice: {exc}") from exc
    details = (result.stdout + "\n" + result.stderr).strip()
    if result.returncode:
        raise ConversionError(f"LibreOffice exited with code {result.returncode}.\n{details}")

    generated = []
    for input_path in inputs:
        expected = pdf_dir / f"{input_path.stem}.pdf"
        if not expected.is_file() or expected.stat().st_size == 0:
            raise ConversionError(f"LibreOffice did not produce {expected.name}.\n{details}")
        validate_pdf(expected, options)
        generated.append(expected)
    return generated
