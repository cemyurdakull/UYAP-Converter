"""UYAP Dönüştürücü Komut Satırı Arayüzü (CLI) & Sessiz Sağ Tık Çalıştırıcısı."""

from __future__ import annotations

import argparse
import ctypes
import subprocess
import sys
from pathlib import Path
from typing import List, Optional

from .converter import SUPPORTED_OUTPUT_FORMATS, convert_batch


def _show_windows_toast(title: str, message: str, is_error: bool = False) -> None:
    """Windows bildirim (PowerShell Balloon/Toast) veya hata durumunda MessageBox gösterir."""
    if sys.platform != "win32":
        return
    if is_error:
        try:
            ctypes.windll.user32.MessageBoxW(0, message, title, 0x10)
        except Exception:
            pass
        return

    # Sessiz, hızlı sistem tepsisi balonu (harici paket gerektirmez)
    safe_title = title.replace("'", "''")
    safe_msg = message.replace("'", "''")
    ps_script = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "Add-Type -AssemblyName System.Drawing; "
        "$n = New-Object System.Windows.Forms.NotifyIcon; "
        "$n.Icon = [System.Drawing.SystemIcons]::Information; "
        "$n.Visible = $true; "
        f"$n.ShowBalloonTip(3500, '{safe_title}', '{safe_msg}', [System.Windows.Forms.ToolTipIcon]::Info); "
        "Start-Sleep -Milliseconds 3800; "
        "$n.Dispose()"
    )
    try:
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        subprocess.Popen(
            ["powershell.exe", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps_script],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=creationflags,
        )
    except Exception:
        pass


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="uyap-converter",
        description="Tam Çift Yönlü Belge Dönüştürücü: UYAP (.udf) ↔ Word (.docx) ↔ PDF (.pdf) ↔ Markdown (.md) → HTML",
    )
    parser.add_argument(
        "files",
        nargs="+",
        help="Dönüştürülecek .udf, .docx, .pdf veya .md dosya yolları",
    )
    parser.add_argument(
        "--to",
        "-t",
        required=True,
        choices=sorted(SUPPORTED_OUTPUT_FORMATS),
        help="Hedef format: docx, udf, pdf, md, html",
    )
    parser.add_argument(
        "--output-dir",
        "-o",
        default=None,
        help="Çıktı klasörü (boş bırakılırsa kaynak dosyanın yanına kaydeder)",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Aynı isimli dosya varsa üzerine yaz",
    )
    parser.add_argument(
        "--notify",
        action="store_true",
        help="Dönüştürme sonunda Windows bildirimi göster (sağ tık menüsü için)",
    )
    parser.add_argument(
        "--open-folder",
        action="store_true",
        help="Dönüştürme sonrası çıktı dosyasını Explorer'da seçerek aç",
    )

    args = parser.parse_args(argv)
    results = convert_batch(
        sources=args.files,
        target_format=args.to,
        output_dir=args.output_dir,
        overwrite=args.overwrite,
    )

    ok = [r for r in results if r.success]
    failed = [r for r in results if not r.success]

    for r in ok:
        print(f"[TAMAM] {r.source.name} -> {r.target}")
    for r in failed:
        print(f"[HATA]  {r.source.name}: {r.error}", file=sys.stderr)

    if args.notify:
        if failed and not ok:
            err_text = "\n".join(f"{r.source.name}: {r.error}" for r in failed[:5])
            _show_windows_toast("UYAP Dönüştürücü — Hata", err_text, is_error=True)
        elif len(ok) == 1 and not failed:
            target = ok[0].target
            _show_windows_toast(
                "UYAP Dönüştürücü",
                f"Dönüştürüldü: {target.name if target else ''}",
            )
        else:
            msg = f"{len(ok)} dosya .{args.to} formatına dönüştürüldü."
            if failed:
                msg += f" ({len(failed)} hata)"
            _show_windows_toast("UYAP Dönüştürücü", msg)

    if args.open_folder and ok and ok[0].target and sys.platform == "win32":
        try:
            subprocess.Popen(["explorer.exe", "/select,", str(ok[0].target.resolve())])
        except Exception:
            pass

    return 0 if not failed else 1


if __name__ == "__main__":
    raise SystemExit(main())
