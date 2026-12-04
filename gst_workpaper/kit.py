"""Package the workbook and the VBA modules into something downloadable.

The server usually runs on Linux, and a macro-enabled workbook cannot be
compiled without Excel (the VBA project is a binary OLE part). So:

* on a Windows host with Excel, the workbook is opened once, the modules are
  imported and the .xlsm is saved - the user downloads a finished workbook;
* everywhere else the download is a kit: the generated workbook, the VBA
  source, a one-click installer and this README. Running the installer on a
  Windows machine with Excel produces the same .xlsm.

Either way the accountant maintains one thing: the LLM API key.
"""

from __future__ import annotations

import shutil
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from .builder import build_workbook, workbook_filename

VBA_DIR = Path(__file__).with_name("vba")
ASSETS = Path(__file__).with_name("assets")

MEDIA_XLSM = "application/vnd.ms-excel.sheet.macroEnabled.12"
MEDIA_ZIP = "application/zip"

KIT_DIR_NAME = "GST_Workpaper_VBA"


@dataclass
class Download:
    path: Path
    filename: str
    media_type: str

    @property
    def is_macro_workbook(self) -> bool:
        return self.path.suffix.lower() == ".xlsm"


def build_download(
    *,
    client: Optional[dict] = None,
    period: Optional[tuple] = None,
    out_dir: Optional[Path] = None,
) -> Download:
    """Generate the download and return its path, name and media type."""
    # Refuse before building anything: an .xlsm or a kit without macros installs nothing.
    # (Until 2026-12-04 the Excel build path always failed to open the workbook, so only the
    # kit path ever reached this check.)
    if not any(path.suffix.lower() in (".bas", ".cls") for path in VBA_DIR.glob("*")):
        raise RuntimeError(
            f"No VBA modules in {VBA_DIR}. The kit would install nothing; "
            "package the vba folder with the Python package."
        )
    target_dir = Path(out_dir) if out_dir else Path(tempfile.mkdtemp(prefix="gstwp-"))
    target_dir.mkdir(parents=True, exist_ok=True)

    base_name = workbook_filename(
        (client or {}).get("name", "client"),
        *(period or (None, None)),
    )[:-len(".xlsx")]

    xlsx = build_workbook(
        target_dir / f"{base_name}.xlsx",
        client=client,
        period=period,
    )

    xlsm = try_build_xlsm(xlsx, target_dir / f"{base_name}.xlsm")
    if xlsm is not None:
        return Download(xlsm, xlsm.name, MEDIA_XLSM)

    archive = target_dir / f"{base_name}_VBA-kit.zip"
    _write_kit(archive, xlsx)
    return Download(archive, archive.name, MEDIA_ZIP)


def try_build_xlsm(xlsx: Path, xlsm: Path) -> Optional[Path]:
    """Compile the VBA into the workbook on a Windows host with Excel.

    Returns None whenever Excel or the VBProject trust setting is unavailable;
    the caller then serves the kit, so a Linux server still downloads fine.
    """
    try:  # pragma: no cover - Windows only
        import win32com.client  # type: ignore
    except Exception:
        return None

    excel = None
    workbook = None
    try:  # pragma: no cover - Windows only
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        workbook = excel.Workbooks.Open(str(xlsx.resolve()))

        for module in sorted(VBA_DIR.glob("*.bas")):
            workbook.VBProject.VBComponents.Import(str(module.resolve()))

        this_workbook = VBA_DIR / "ThisWorkbook.cls"
        if this_workbook.exists():
            code = "\n".join(
                line for line in this_workbook.read_text(encoding="utf-8").splitlines()
                if not line.startswith("Attribute ")
            )
            workbook.VBProject.VBComponents("ThisWorkbook").CodeModule.AddFromString(code)

        # 52 = xlOpenXMLWorkbookMacroEnabled
        workbook.SaveAs(str(xlsm.resolve()), 52)
        return xlsm if xlsm.exists() else None
    except Exception:
        return None
    finally:  # pragma: no cover - Windows only
        # Release every COM proxy while Excel is still alive. A proxy that is
        # garbage-collected after Quit makes a call into a dead server
        # (RPC_E_DISCONNECTED, 0x80010108), which faulthandler reports as a
        # "Windows fatal exception" in the middle of an unrelated test.
        import gc

        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        workbook = None
        gc.collect()
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        excel = None
        gc.collect()


def _write_kit(archive: Path, xlsx: Path) -> None:
    """Zip the workbook, the VBA source, the installer and the guide."""
    readme = Path(__file__).with_name("README.md")
    installer = Path(__file__).with_name("Install-GST-Workpaper.ps1")
    modules = sorted(path for path in VBA_DIR.glob("*") if path.is_file())
    if not any(path.suffix.lower() in (".bas", ".cls") for path in modules):
        raise RuntimeError(
            f"No VBA modules in {VBA_DIR}. The kit would install nothing; "
            "package the vba folder with the Python package."
        )

    with zipfile.ZipFile(archive, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.write(xlsx, f"{KIT_DIR_NAME}/{xlsx.name}")
        for module in modules:
            zf.write(module, f"{KIT_DIR_NAME}/vba/{module.name}")
        if installer.exists():
            zf.write(installer, f"{KIT_DIR_NAME}/{installer.name}")
        if readme.exists():
            zf.write(readme, f"{KIT_DIR_NAME}/README.md")


def clean(download: Download) -> None:
    """Remove the generated file and its temporary folder, ignoring errors."""
    parent = download.path.parent
    try:
        download.path.unlink(missing_ok=True)
    except OSError:
        pass
    if parent.name.startswith("gstwp-"):
        shutil.rmtree(parent, ignore_errors=True)


if __name__ == "__main__":  # pragma: no cover - manual build helper
    import argparse

    parser = argparse.ArgumentParser(description="Build the GST workpaper kit")
    parser.add_argument("--out", default="dist", help="output folder")
    parser.add_argument("--client", default="", help="client name")
    parser.add_argument("--gst", default="", help="GST number")
    parser.add_argument("--start", default=None, help="period start YYYY-MM-DD")
    parser.add_argument("--end", default=None, help="period end YYYY-MM-DD")
    args = parser.parse_args()

    result = build_download(
        client={"name": args.client, "gst_number": args.gst},
        period=(args.start, args.end),
        out_dir=Path(args.out),
    )
    print(result.path)
