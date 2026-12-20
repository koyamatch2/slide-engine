"""Export PowerPoint (.pptx) slides to numbered PNG images via PowerPoint COM.

Outputs a single-line JSON result to STDOUT and exits with:
  0: success
  1: validation / argument error
  2: PowerPoint COM / unavailable / timeout / unexpected error
  3: filesystem I/O / output verification error
"""

from __future__ import annotations

import argparse
import base64
import contextlib
import json
import os
import shutil
import subprocess
import sys
import zipfile
from collections.abc import Sequence
from pathlib import Path
from typing import Any, Final, NoReturn

__all__ = [
    "DEFAULT_TIMEOUT",
    "DEFAULT_WIDTH",
    "EXIT_IO_ERROR",
    "EXIT_OK",
    "EXIT_POWERPOINT_ERROR",
    "EXIT_VALIDATION_ERROR",
    "MAX_WIDTH",
    "MIN_WIDTH",
    "SlideExportError",
    "export_slides_to_png",
    "main",
]

EXIT_OK: Final[int] = 0
EXIT_VALIDATION_ERROR: Final[int] = 1
EXIT_POWERPOINT_ERROR: Final[int] = 2
EXIT_IO_ERROR: Final[int] = 3

DEFAULT_WIDTH: Final[int] = 1600
DEFAULT_TIMEOUT: Final[int] = 120
MIN_WIDTH: Final[int] = 320
MAX_WIDTH: Final[int] = 4096
_PID_QUERY_TIMEOUT: Final[int] = 10


class SlideExportError(RuntimeError):
    """Structured error carrying CLI exit code and JSON event metadata."""

    def __init__(self, exit_code: int, event: str, message: str) -> None:
        super().__init__(message)
        self.exit_code = exit_code
        self.event = event
        self.message = message

    def to_dict(self) -> dict[str, Any]:
        return {
            "status": "error",
            "event": self.event,
            "message": self.message,
        }


def _coerce_path(value: Any, label: str) -> Path:
    if isinstance(value, Path):
        return value
    if isinstance(value, str) and value.strip():
        return Path(value)
    raise SlideExportError(
        EXIT_VALIDATION_ERROR,
        "validation_error",
        f"{label} must be a non-empty Path or str: {value!r}",
    )


def _validate_numeric_options(width: Any, timeout: Any) -> None:
    if type(width) is not int or not (MIN_WIDTH <= width <= MAX_WIDTH):
        raise SlideExportError(
            EXIT_VALIDATION_ERROR,
            "validation_error",
            f"--width must be an integer between {MIN_WIDTH} and {MAX_WIDTH}: {width!r}",
        )
    if type(timeout) is not int or timeout <= 0:
        raise SlideExportError(
            EXIT_VALIDATION_ERROR,
            "validation_error",
            f"--timeout must be a positive integer: {timeout!r}",
        )


def _validate_inputs(pptx_path: Path | str, width: Any, timeout: Any) -> Path:
    resolved = _coerce_path(pptx_path, "pptx_path").expanduser()
    if not resolved.exists():
        raise SlideExportError(
            EXIT_VALIDATION_ERROR,
            "validation_error",
            f"Input file does not exist: {pptx_path}",
        )
    if not resolved.is_file():
        raise SlideExportError(
            EXIT_VALIDATION_ERROR,
            "validation_error",
            f"Input path is not a regular file: {pptx_path}",
        )
    if resolved.suffix.lower() != ".pptx":
        raise SlideExportError(
            EXIT_VALIDATION_ERROR,
            "validation_error",
            f"Input file must have .pptx extension: {pptx_path}",
        )
    if not zipfile.is_zipfile(resolved):
        raise SlideExportError(
            EXIT_VALIDATION_ERROR,
            "validation_error",
            f"Input file is not a valid .pptx (ZIP) archive: {pptx_path}",
        )
    _validate_numeric_options(width, timeout)
    return resolved.resolve()


def _default_out_dir(pptx_resolved: Path) -> Path:
    repo_candidate = Path(__file__).resolve().parents[4]
    base = repo_candidate if (repo_candidate / "pyproject.toml").is_file() else Path.cwd()
    return base / "output" / "qa" / pptx_resolved.stem


def _clean_output_artifacts(out_dir: Path) -> None:
    for pattern in ("slide_*.png", "._export_tmp_*.pptx"):
        for artifact in out_dir.glob(pattern):
            artifact.unlink()


def _prepare_out_dir(out_dir: Path) -> Path:
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        _clean_output_artifacts(out_dir)
    except OSError as exc:
        raise SlideExportError(
            EXIT_IO_ERROR,
            "io_error",
            f"Failed to prepare output directory '{out_dir}': {exc}",
        ) from exc
    return out_dir.resolve()


def _find_powershell() -> str:
    exe = shutil.which("powershell.exe") or shutil.which("powershell")
    if exe is None:
        raise SlideExportError(
            EXIT_POWERPOINT_ERROR,
            "powerpoint_unavailable",
            "Windows PowerShell is not available to drive PowerPoint COM.",
        )
    return exe


def _to_windows_path(path: Path) -> str:
    if os.name == "nt":
        return str(path)
    wslpath = shutil.which("wslpath")
    if wslpath is None:
        raise SlideExportError(
            EXIT_POWERPOINT_ERROR,
            "powerpoint_unavailable",
            "wslpath is unavailable; cannot translate POSIX path for PowerPoint COM.",
        )
    proc = subprocess.run(
        [wslpath, "-w", str(path)],
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )
    if proc.returncode != 0 or not proc.stdout.strip():
        detail = proc.stderr.strip() or f"exit code {proc.returncode}"
        raise SlideExportError(
            EXIT_IO_ERROR,
            "io_error",
            f"Failed to convert path '{path}' via wslpath: {detail}",
        )
    return proc.stdout.strip()


def _list_powerpoint_pids(ps_exe: str) -> set[int]:
    cmd = "Get-Process -Name POWERPNT -ErrorAction SilentlyContinue | ForEach-Object { $_.Id }"
    try:
        proc = subprocess.run(
            [
                ps_exe,
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                cmd,
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=_PID_QUERY_TIMEOUT,
            check=False,
        )
    except (OSError, subprocess.TimeoutExpired):
        return set()
    if proc.returncode != 0:
        return set()
    pids: set[int] = set()
    for line in proc.stdout.splitlines():
        text = line.strip()
        if text.isdigit():
            pids.add(int(text))
    return pids


def _cleanup_new_powerpoint_pids(ps_exe: str, pre_pids: set[int]) -> None:
    new_pids = sorted(_list_powerpoint_pids(ps_exe) - pre_pids)
    if not new_pids:
        return
    id_list = ",".join(str(pid) for pid in new_pids)
    cmd = f"Stop-Process -Id {id_list} -Force -ErrorAction SilentlyContinue"
    with contextlib.suppress(OSError, subprocess.TimeoutExpired):
        subprocess.run(
            [
                ps_exe,
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                cmd,
            ],
            capture_output=True,
            timeout=_PID_QUERY_TIMEOUT,
            check=False,
        )


def _build_ps_script(win_pptx: str, win_out_dir: str, width: int) -> str:
    pptx_b64 = base64.b64encode(win_pptx.encode("utf-8")).decode("ascii")
    out_b64 = base64.b64encode(win_out_dir.encode("utf-8")).decode("ascii")
    return f"""
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$pptxPath = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{pptx_b64}'))
$outDir = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{out_b64}'))
$width = {width}
$wasRunning = $null -ne (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue)
$app = $null
$pres = $null
$stage = 'com_init'
$exitCode = 0
try {{
    $app = New-Object -ComObject PowerPoint.Application
    $stage = 'open'
    $pres = $app.Presentations.Open($pptxPath, -1, 0, 0)
    $slideW = [double]$pres.PageSetup.SlideWidth
    $slideH = [double]$pres.PageSetup.SlideHeight
    if ($slideW -le 0 -or $slideH -le 0) {{
        throw "Invalid slide dimensions: ${{slideW}}x${{slideH}}"
    }}
    $height = [int][Math]::Round($width * ($slideH / $slideW))
    $count = [int]$pres.Slides.Count
    $digits = [Math]::Max(2, ([string]$count).Length)
    $stage = 'export'
    if ($count -gt 0) {{
        for ($i = 1; $i -le $count; $i++) {{
            $slide = $pres.Slides.Item($i)
            $name = 'slide_' + $i.ToString('D' + $digits) + '.png'
            $dest = Join-Path $outDir $name
            $slide.Export($dest, 'PNG', $width, $height)
            $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($slide)
        }}
    }}
    $payload = @{{ ok = $true; slide_count = $count; width = $width; height = $height; digits = $digits }}
    Write-Output ($payload | ConvertTo-Json -Compress)
}}
catch {{
    $exitCode = 1
    $errMsg = $_.Exception.Message
    if ([string]::IsNullOrWhiteSpace($errMsg)) {{
        $errMsg = [string]$_
    }}
    $errPayload = @{{ ok = $false; stage = $stage; error = $errMsg }}
    Write-Output ($errPayload | ConvertTo-Json -Compress)
}}
finally {{
    if ($null -ne $pres) {{
        try {{ $pres.Close() }} catch {{}}
        try {{ $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }} catch {{}}
    }}
    if ($null -ne $app) {{
        try {{
            if ((-not $wasRunning) -and ($app.Presentations.Count -eq 0)) {{
                $app.Quit()
            }}
        }} catch {{}}
        try {{ $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) }} catch {{}}
    }}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}}
exit $exitCode
""".strip()


def _parse_ps_metadata(proc: subprocess.CompletedProcess[str]) -> dict[str, int]:
    lines = [line.strip() for line in proc.stdout.splitlines() if line.strip()]
    if lines:
        with contextlib.suppress(json.JSONDecodeError, KeyError, TypeError, ValueError):
            parsed = json.loads(lines[-1])
            if isinstance(parsed, dict) and parsed.get("ok") is False:
                stage = str(parsed.get("stage", ""))
                event = "powerpoint_unavailable" if stage == "com_init" else "powerpoint_error"
                msg = str(parsed.get("error") or "PowerPoint COM export failed.")
                raise SlideExportError(EXIT_POWERPOINT_ERROR, event, msg)
            if isinstance(parsed, dict) and parsed.get("ok") is True and proc.returncode == 0:
                meta = {
                    "slide_count": int(parsed["slide_count"]),
                    "width": int(parsed["width"]),
                    "height": int(parsed["height"]),
                    "digits": int(parsed["digits"]),
                }
                if meta["slide_count"] <= 0:
                    raise SlideExportError(
                        EXIT_VALIDATION_ERROR,
                        "validation_error",
                        "Presentation contains no slides.",
                    )
                return meta

    if proc.returncode != 0:
        detail = proc.stderr.strip() or proc.stdout.strip() or f"exit code {proc.returncode}"
        raise SlideExportError(
            EXIT_POWERPOINT_ERROR,
            "powerpoint_error",
            f"PowerPoint COM export failed: {detail}",
        )
    raise SlideExportError(
        EXIT_POWERPOINT_ERROR,
        "powerpoint_error",
        "PowerPoint COM export produced invalid or missing metadata.",
    )


def _invoke_ps_export(
    ps_exe: str,
    win_tmp_pptx: str,
    win_out_dir: str,
    width: int,
    timeout: int,
) -> subprocess.CompletedProcess[str]:
    script = _build_ps_script(win_tmp_pptx, win_out_dir, width)
    encoded = base64.b64encode(script.encode("utf-16le")).decode("ascii")
    pre_pids = _list_powerpoint_pids(ps_exe)
    try:
        return subprocess.run(
            [
                ps_exe,
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-EncodedCommand",
                encoded,
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            check=False,
        )
    except subprocess.TimeoutExpired as exc:
        _cleanup_new_powerpoint_pids(ps_exe, pre_pids)
        raise SlideExportError(
            EXIT_POWERPOINT_ERROR,
            "timeout_error",
            f"PowerPoint export timed out after {timeout} seconds.",
        ) from exc


def _run_powerpoint_export(
    pptx_resolved: Path,
    out_resolved: Path,
    width: int,
    timeout: int,
) -> tuple[dict[str, int], str]:
    ps_exe = _find_powershell()
    win_out_dir = _to_windows_path(out_resolved).rstrip("\\/")
    tmp_pptx = out_resolved / f"._export_tmp_{os.getpid()}.pptx"
    try:
        shutil.copy2(pptx_resolved, tmp_pptx)
    except OSError as exc:
        raise SlideExportError(
            EXIT_IO_ERROR,
            "io_error",
            f"Failed to stage temporary copy '{tmp_pptx}': {exc}",
        ) from exc

    try:
        win_tmp_pptx = _to_windows_path(tmp_pptx)
        proc = _invoke_ps_export(ps_exe, win_tmp_pptx, win_out_dir, width, timeout)
        meta = _parse_ps_metadata(proc)
    except Exception:
        with contextlib.suppress(OSError):
            _clean_output_artifacts(out_resolved)
        raise
    finally:
        with contextlib.suppress(OSError):
            tmp_pptx.unlink(missing_ok=True)

    return meta, win_out_dir


def _verify_exported_images(
    out_resolved: Path,
    slide_count: int,
    digits: int,
) -> list[Path]:
    expected = [out_resolved / f"slide_{idx:0{digits}d}.png" for idx in range(1, slide_count + 1)]
    actual = sorted(out_resolved.glob("slide_*.png"))
    if actual != expected:
        raise SlideExportError(
            EXIT_IO_ERROR,
            "io_error",
            f"Exported PNG mismatch: expected {len(expected)} files, found {len(actual)}.",
        )
    for image_path in expected:
        if not image_path.is_file() or image_path.stat().st_size <= 0:
            raise SlideExportError(
                EXIT_IO_ERROR,
                "io_error",
                f"Exported PNG is missing or empty: {image_path}",
            )
    return expected


def export_slides_to_png(
    pptx_path: Path | str,
    out_dir: Path | str | None = None,
    *,
    width: int = DEFAULT_WIDTH,
    timeout: int = DEFAULT_TIMEOUT,
) -> dict[str, Any]:
    """Export all slides in *pptx_path* to numbered PNG files and return metadata."""
    pptx_resolved = _validate_inputs(pptx_path, width, timeout)
    target_dir = (
        _coerce_path(out_dir, "out_dir").expanduser()
        if out_dir is not None
        else _default_out_dir(pptx_resolved)
    )
    out_resolved = _prepare_out_dir(target_dir)
    meta, win_out_dir = _run_powerpoint_export(pptx_resolved, out_resolved, width, timeout)
    try:
        images = _verify_exported_images(out_resolved, meta["slide_count"], meta["digits"])
    except Exception:
        with contextlib.suppress(OSError):
            _clean_output_artifacts(out_resolved)
        raise
    return {
        "status": "ok",
        "pptx": str(pptx_resolved),
        "out_dir": str(out_resolved),
        "slide_count": meta["slide_count"],
        "width": meta["width"],
        "height": meta["height"],
        "images": [str(img) for img in images],
        "windows_images": [f"{win_out_dir}\\{img.name}" for img in images],
    }


class _JsonArgumentParser(argparse.ArgumentParser):
    """ArgumentParser that raises SlideExportError instead of writing to stderr."""

    def error(self, message: str) -> NoReturn:
        raise SlideExportError(EXIT_VALIDATION_ERROR, "validation_error", message)


def _parse_args(argv: Sequence[str] | None) -> argparse.Namespace:
    parser = _JsonArgumentParser(
        prog="export_slides.py",
        description="Export .pptx slides to numbered PNG images using PowerPoint COM.",
    )
    parser.add_argument("pptx_path", type=Path, help="Path to the input .pptx file.")
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=None,
        help="Destination directory for slide_NN.png (default: output/qa/<stem>).",
    )
    parser.add_argument(
        "--width",
        type=int,
        default=DEFAULT_WIDTH,
        help=f"Output PNG width in pixels (default: {DEFAULT_WIDTH}).",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=DEFAULT_TIMEOUT,
        help=f"PowerPoint COM timeout in seconds (default: {DEFAULT_TIMEOUT}).",
    )
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None) -> int:
    """CLI entry point."""
    try:
        args = _parse_args(argv)
        result = export_slides_to_png(
            args.pptx_path,
            args.out_dir,
            width=args.width,
            timeout=args.timeout,
        )
    except SlideExportError as exc:
        sys.stdout.write(json.dumps(exc.to_dict(), ensure_ascii=False) + "\n")
        return exc.exit_code
    except OSError as exc:
        err = SlideExportError(EXIT_IO_ERROR, "io_error", str(exc))
        sys.stdout.write(json.dumps(err.to_dict(), ensure_ascii=False) + "\n")
        return EXIT_IO_ERROR
    except Exception as exc:
        err = SlideExportError(
            EXIT_POWERPOINT_ERROR,
            "unexpected_error",
            f"{type(exc).__name__}: {exc}",
        )
        sys.stdout.write(json.dumps(err.to_dict(), ensure_ascii=False) + "\n")
        return EXIT_POWERPOINT_ERROR

    sys.stdout.write(json.dumps(result, ensure_ascii=False) + "\n")
    return EXIT_OK


if __name__ == "__main__":
    raise SystemExit(main())
