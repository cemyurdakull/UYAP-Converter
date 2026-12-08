"""UYAP Dönüştürücü Masaüstü Arayüzü (Tkinter).

Sade, hızlı ve bağımsız çalışan Windows masaüstü uygulaması:
- Çoklu .udf ve .docx seçimi
- Hedef format seçimi (Word .docx, UYAP .udf, PDF, Markdown, HTML)
- Tek tıkla Windows Sağ Tık Menüsü kurulumu ve kaldırma
"""

from __future__ import annotations

import os
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import List

from . import __version__
from .converter import convert_batch

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = PROJECT_ROOT / "scripts"


class UyapConverterApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"UYAP Dönüştürücü v{__version__}")
        self.geometry("760x560")
        self.minsize(680, 500)
        self.configure(bg="#F5F7FA")

        self.selected_files: List[Path] = []
        self.target_format = tk.StringVar(value="docx")
        self.overwrite_var = tk.BooleanVar(value=False)
        self.open_after_var = tk.BooleanVar(value=True)

        self._build_ui()

    def _build_ui(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass

        # Üst başlık çubuğu
        header = tk.Frame(self, bg="#1E3A5F", height=72)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(
            header,
            text="UYAP Belge Dönüştürücü",
            font=("Segoe UI", 16, "bold"),
            fg="#FFFFFF",
            bg="#1E3A5F",
        ).pack(anchor="w", padx=20, pady=(12, 0))
        tk.Label(
            header,
            text="UDF ↔ Word (.docx) ↔ PDF (.pdf) ↔ Markdown (.md)  •  Tam Çift Yönlü Dönüşüm",
            font=("Segoe UI", 9),
            fg="#CBD5E1",
            bg="#1E3A5F",
        ).pack(anchor="w", padx=20, pady=(2, 8))

        body = tk.Frame(self, bg="#F5F7FA")
        body.pack(fill="both", expand=True, padx=18, pady=14)

        # Dosya seçim araç çubuğu
        file_bar = tk.Frame(body, bg="#F5F7FA")
        file_bar.pack(fill="x", pady=(0, 8))

        tk.Button(
            file_bar,
            text="+ Dosya Ekle (.udf / .docx / .pdf / .md)",
            command=self._add_files,
            bg="#2563EB",
            fg="#FFFFFF",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
        ).pack(side="left")

        tk.Button(
            file_bar,
            text="Seçileni Kaldır",
            command=self._remove_selected,
            bg="#E2E8F0",
            fg="#1E293B",
            relief="flat",
            font=("Segoe UI", 9),
            padx=10,
            pady=6,
            cursor="hand2",
        ).pack(side="left", padx=(8, 0))

        tk.Button(
            file_bar,
            text="Listeyi Temizle",
            command=self._clear_files,
            bg="#E2E8F0",
            fg="#1E293B",
            relief="flat",
            font=("Segoe UI", 9),
            padx=10,
            pady=6,
            cursor="hand2",
        ).pack(side="left", padx=(8, 0))

        # Dosya listesi
        list_frame = tk.Frame(body, bg="#FFFFFF", bd=1, relief="solid")
        list_frame.pack(fill="both", expand=True, pady=(0, 12))

        self.file_listbox = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            font=("Segoe UI", 9),
            bd=0,
            highlightthickness=0,
            activestyle="none",
        )
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.file_listbox.yview)
        self.file_listbox.configure(yscrollcommand=sb.set)
        self.file_listbox.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        sb.pack(side="right", fill="y")

        # Hedef format paneli
        fmt_box = tk.LabelFrame(
            body,
            text=" Hedef Format ",
            font=("Segoe UI", 9, "bold"),
            bg="#F5F7FA",
            fg="#1E293B",
            padx=12,
            pady=8,
        )
        fmt_box.pack(fill="x", pady=(0, 10))

        formats = [
            ("Word (.docx)", "docx"),
            ("UYAP (.udf)", "udf"),
            ("PDF (.pdf)", "pdf"),
            ("Markdown (.md)", "md"),
            ("HTML (.html)", "html"),
        ]
        for label, val in formats:
            tk.Radiobutton(
                fmt_box,
                text=label,
                variable=self.target_format,
                value=val,
                bg="#F5F7FA",
                font=("Segoe UI", 9),
                cursor="hand2",
            ).pack(side="left", padx=(0, 16))

        # Seçenekler & Dönüştür düğmesi
        action_bar = tk.Frame(body, bg="#F5F7FA")
        action_bar.pack(fill="x", pady=(0, 10))

        tk.Checkbutton(
            action_bar,
            text="Varsa üzerine yaz",
            variable=self.overwrite_var,
            bg="#F5F7FA",
            font=("Segoe UI", 9),
        ).pack(side="left")

        tk.Checkbutton(
            action_bar,
            text="Dönüştürme sonrası klasörü aç",
            variable=self.open_after_var,
            bg="#F5F7FA",
            font=("Segoe UI", 9),
        ).pack(side="left", padx=(14, 0))

        self.convert_btn = tk.Button(
            action_bar,
            text="Dönüştür",
            command=self._start_convert,
            bg="#059669",
            fg="#FFFFFF",
            activebackground="#047857",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padx=22,
            pady=7,
            cursor="hand2",
        )
        self.convert_btn.pack(side="right")

        # Durum & Log alanı
        self.log_text = tk.Text(
            body,
            height=6,
            font=("Consolas", 8),
            bg="#0F172A",
            fg="#E2E8F0",
            bd=0,
            padx=8,
            pady=6,
            state="disabled",
        )
        self.log_text.pack(fill="x", pady=(0, 10))

        # Alt panel: Windows Sağ Tık Menüsü yönetimi
        ctx_bar = tk.Frame(body, bg="#F5F7FA")
        ctx_bar.pack(fill="x")

        tk.Label(
            ctx_bar,
            text="Windows Sağ Tık Menüsü:",
            font=("Segoe UI", 9, "bold"),
            fg="#334155",
            bg="#F5F7FA",
        ).pack(side="left")

        tk.Button(
            ctx_bar,
            text="Sağ Tık Menüsünü Kur",
            command=lambda: self._run_context_script("install_context_menu.ps1", "kuruldu"),
            bg="#0EA5E9",
            fg="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=5,
            cursor="hand2",
        ).pack(side="left", padx=(10, 6))

        tk.Button(
            ctx_bar,
            text="Sağ Tık Menüsünü Kaldır",
            command=lambda: self._run_context_script("uninstall_context_menu.ps1", "kaldırıldı"),
            bg="#CBD5E1",
            fg="#1E293B",
            relief="flat",
            font=("Segoe UI", 9),
            padx=12,
            pady=5,
            cursor="hand2",
        ).pack(side="left")

    def _log(self, msg: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Dönüştürülecek dosyaları seçin",
            filetypes=[
                ("Desteklenen Belgeler", "*.udf *.docx *.pdf *.md *.markdown"),
                ("UYAP Belgesi (*.udf)", "*.udf"),
                ("Word Belgesi (*.docx)", "*.docx"),
                ("PDF Belgesi (*.pdf)", "*.pdf"),
                ("Markdown Belgesi (*.md)", "*.md *.markdown"),
                ("Tüm Dosyalar", "*.*"),
            ],
        )
        for p in paths:
            path = Path(p)
            if path not in self.selected_files:
                self.selected_files.append(path)
                self.file_listbox.insert("end", str(path))

        # Tek tür dosya eklendiyse akıllı varsayılan hedef seç
        if self.selected_files:
            exts = {f.suffix.lower() for f in self.selected_files}
            if exts <= {".docx", ".pdf", ".md", ".markdown"} and self.target_format.get() != "udf":
                self.target_format.set("udf")
            elif exts == {".udf"} and self.target_format.get() == "udf":
                self.target_format.set("docx")

    def _remove_selected(self) -> None:
        idxs = list(self.file_listbox.curselection())
        for i in reversed(idxs):
            self.file_listbox.delete(i)
            del self.selected_files[i]

    def _clear_files(self) -> None:
        self.file_listbox.delete(0, "end")
        self.selected_files.clear()

    def _start_convert(self) -> None:
        if not self.selected_files:
            messagebox.showinfo("Uyarı", "Lütfen önce en az bir .udf, .docx, .pdf veya .md dosyası ekleyin.")
            return

        fmt = self.target_format.get()
        files_copy = list(self.selected_files)
        overwrite = self.overwrite_var.get()
        open_after = self.open_after_var.get()

        self.convert_btn.configure(state="disabled", text="Dönüştürülüyor...")
        self._log(f"--- {len(files_copy)} dosya '.{fmt}' formatına dönüştürülüyor ---")

        def _worker() -> None:
            results = convert_batch(files_copy, target_format=fmt, overwrite=overwrite)
            self.after(0, lambda: self._on_convert_done(results, open_after))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_convert_done(self, results, open_after: bool) -> None:
        self.convert_btn.configure(state="normal", text="Dönüştür")
        first_target = None
        ok_count = 0
        for r in results:
            if r.success and r.target:
                ok_count += 1
                if first_target is None:
                    first_target = r.target
                sig_note = " (e-imzalı kaynaktan)" if r.had_signature else ""
                self._log(f"[TAMAM] {r.source.name} -> {r.target.name}{sig_note}")
            else:
                self._log(f"[HATA]  {r.source.name}: {r.error}")

        if ok_count == len(results):
            self._log(f"Tüm dosyalar başarıyla dönüştürüldü ({ok_count}/{len(results)}).")
        else:
            messagebox.showwarning(
                "Kısmi Hata",
                f"{ok_count}/{len(results)} dosya dönüştürüldü. Ayrıntılar için alt günlüğe bakın.",
            )

        if open_after and first_target and sys.platform == "win32":
            try:
                subprocess.Popen(["explorer.exe", "/select,", str(first_target.resolve())])
            except Exception:
                pass

    def _run_context_script(self, script_name: str, verb: str) -> None:
        script_path = SCRIPTS_DIR / script_name
        if not script_path.is_file():
            messagebox.showerror("Hata", f"Betik bulunamadı: {script_path}")
            return
        try:
            creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            res = subprocess.run(
                [
                    "powershell.exe",
                    "-NoProfile",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-File",
                    str(script_path),
                ],
                capture_output=True,
                text=True,
                creationflags=creationflags,
            )
            if res.returncode == 0:
                self._log(f"[SAĞ TIK] Windows sağ tık menüsü başarıyla {verb}.")
                messagebox.showinfo(
                    "Başarılı",
                    f"Windows sağ tık menüsü başarıyla {verb}!\n\n"
                    "Not: Windows 11'de sağ tıkladıktan sonra 'Diğer seçenekleri göster' "
                    "(veya Shift + Sağ Tık) menüsünde 'UYAP Dönüştürücü' alt menüsü görünür.",
                )
            else:
                self._log(f"[HATA] {res.stderr or res.stdout}")
                messagebox.showerror("Hata", res.stderr or res.stdout)
        except Exception as exc:
            messagebox.showerror("Hata", str(exc))


def main() -> None:
    app = UyapConverterApp()
    app.mainloop()


if __name__ == "__main__":
    main()
