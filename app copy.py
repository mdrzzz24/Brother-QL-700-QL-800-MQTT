import tkinter as tk
from tkinter import ttk, messagebox
import threading
import urllib.request
import urllib.error
import json
import os
import shutil
import time

# ============================================================
# KONFIGURASI
# ============================================================
SERVER_URL      = "https://indomarketservices.com/EventLabel/index.php"
TARGET_DIR      = r"C:\Printing"
AUTO_REFRESH_SEC = 30   # interval auto refresh (detik)
# ============================================================

# ── Palet warna (light, biru-putih profesional) ──────────────
C_BG         = "#F0F4F8"   # background utama
C_WHITE      = "#FFFFFF"
C_PANEL      = "#FFFFFF"
C_BORDER     = "#D1DCE8"
C_PRIMARY    = "#2563EB"   # biru utama
C_PRIMARY_H  = "#1D4ED8"   # hover
C_SUCCESS    = "#16A34A"
C_DANGER     = "#DC2626"
C_TEXT       = "#1E293B"
C_TEXT_SUB   = "#64748B"
C_HEADER_BG  = "#2563EB"
C_ROW_EVEN   = "#F8FAFC"
C_ROW_HOVER  = "#EFF6FF"
C_ACCENT     = "#DBEAFE"


class HoverButton(tk.Button):
    """Tombol dengan efek hover."""
    def __init__(self, master, bg_normal, bg_hover, **kwargs):
        super().__init__(master, bg=bg_normal, **kwargs)
        self._bg_normal = bg_normal
        self._bg_hover  = bg_hover
        self.bind("<Enter>", lambda e: self.config(bg=self._bg_hover))
        self.bind("<Leave>", lambda e: self.config(bg=self._bg_normal))


class FileRow(tk.Frame):
    """Satu baris file di list."""
    def __init__(self, master, fname, size_kb, modified, var, index, **kwargs):
        bg = C_ROW_EVEN if index % 2 == 0 else C_WHITE
        super().__init__(master, bg=bg, **kwargs)
        self._bg = bg
        self.configure(pady=6)

        # Checkbox
        cb = tk.Checkbutton(
            self, variable=var,
            bg=bg, activebackground=bg,
            selectcolor=C_ACCENT,
            relief="flat", bd=0,
            cursor="hand2"
        )
        cb.pack(side="left", padx=(12, 6))

        # Ikon file
        tk.Label(self, text="📄", font=("Segoe UI Emoji", 14),
                 bg=bg, fg=C_PRIMARY).pack(side="left", padx=(0, 8))

        # Nama file
        tk.Label(self, text=fname,
                 font=("Segoe UI", 10, "bold"),
                 bg=bg, fg=C_TEXT,
                 anchor="w", width=26).pack(side="left")

        # Ukuran
        tk.Label(self, text=size_kb,
                 font=("Segoe UI", 9),
                 bg=bg, fg=C_TEXT_SUB,
                 width=10, anchor="e").pack(side="left", padx=8)

        # Tanggal modifikasi
        tk.Label(self, text=modified,
                 font=("Segoe UI", 9),
                 bg=bg, fg=C_TEXT_SUB,
                 anchor="w").pack(side="left")

        # Hover highlight
        for widget in [self, cb]:
            widget.bind("<Enter>", self._on_enter)
            widget.bind("<Leave>", self._on_leave)

    def _on_enter(self, e):
        self._set_bg(C_ROW_HOVER)

    def _on_leave(self, e):
        self._set_bg(self._bg)

    def _set_bg(self, color):
        try:
            self.configure(bg=color)
            for child in self.winfo_children():
                child.configure(bg=color)
        except Exception:
            pass


class PrintingDownloader:
    def __init__(self, root):
        self.root = root
        self.root.title("LBX File Downloader")
        self.root.geometry("740x580")
        self.root.resizable(False, False)
        self.root.configure(bg=C_BG)

        self.files          = []
        self.selected_vars  = {}
        self._auto_after_id = None
        self._countdown_id  = None
        self._next_refresh  = 0

        self._style_ttk()
        self._build_ui()
        self._load_files()           # langsung load saat start
        self._schedule_auto_refresh()

    # ── TTK Style ──────────────────────────────────────────────
    def _style_ttk(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TProgressbar",
                        troughcolor=C_BORDER,
                        background=C_PRIMARY,
                        thickness=6)
        style.configure("TScrollbar",
                        troughcolor=C_BG,
                        background=C_BORDER,
                        arrowcolor=C_TEXT_SUB)

    # ── Build UI ────────────────────────────────────────────────
    def _build_ui(self):
        # ── HEADER ──
        header = tk.Frame(self.root, bg=C_HEADER_BG, pady=0)
        header.pack(fill="x")

        header_inner = tk.Frame(header, bg=C_HEADER_BG, pady=16, padx=24)
        header_inner.pack(fill="x")

        left_head = tk.Frame(header_inner, bg=C_HEADER_BG)
        left_head.pack(side="left")

        tk.Label(left_head, text="LBX  File  Downloader",
                 font=("Segoe UI", 17, "bold"),
                 fg=C_WHITE, bg=C_HEADER_BG).pack(anchor="w")

        tk.Label(left_head,
                 text=f"Server → {SERVER_URL}",
                 font=("Segoe UI", 8),
                 fg="#BFDBFE", bg=C_HEADER_BG).pack(anchor="w", pady=(2, 0))

        # Badge target folder
        badge = tk.Frame(header_inner, bg="#1D4ED8", padx=10, pady=4)
        badge.pack(side="right")
        tk.Label(badge,
                 text=f"📁  {TARGET_DIR}",
                 font=("Segoe UI", 9, "bold"),
                 fg=C_WHITE, bg="#1D4ED8").pack()

        # ── TOOLBAR ──
        toolbar = tk.Frame(self.root, bg=C_BG, pady=10, padx=20)
        toolbar.pack(fill="x")

        # Tombol Refresh manual
        self.btn_refresh = HoverButton(
            toolbar,
            bg_normal=C_PRIMARY, bg_hover=C_PRIMARY_H,
            text="⟳  Refresh",
            font=("Segoe UI", 9, "bold"),
            fg=C_WHITE, relief="flat",
            padx=16, pady=7, cursor="hand2",
            command=self._manual_refresh
        )
        self.btn_refresh.pack(side="left")

        # Toggle auto refresh
        self.auto_var = tk.BooleanVar(value=True)
        self.chk_auto = tk.Checkbutton(
            toolbar, text="Auto Refresh",
            variable=self.auto_var,
            font=("Segoe UI", 9),
            bg=C_BG, fg=C_TEXT,
            activebackground=C_BG,
            selectcolor=C_ACCENT,
            cursor="hand2",
            command=self._toggle_auto_refresh
        )
        self.chk_auto.pack(side="left", padx=(14, 0))

        # Interval auto refresh
        tk.Label(toolbar, text="setiap",
                 font=("Segoe UI", 9), fg=C_TEXT_SUB, bg=C_BG).pack(side="left", padx=(8, 4))

        self.interval_var = tk.StringVar(value=str(AUTO_REFRESH_SEC))
        spin = tk.Spinbox(
            toolbar,
            from_=5, to=300,
            textvariable=self.interval_var,
            font=("Segoe UI", 9),
            width=4,
            relief="flat", bd=1,
            bg=C_WHITE, fg=C_TEXT,
            buttonbackground=C_BORDER
        )
        spin.pack(side="left")
        tk.Label(toolbar, text="detik",
                 font=("Segoe UI", 9), fg=C_TEXT_SUB, bg=C_BG).pack(side="left", padx=(4, 0))

        # Countdown label
        self.lbl_countdown = tk.Label(
            toolbar, text="",
            font=("Segoe UI", 9, "italic"),
            fg=C_TEXT_SUB, bg=C_BG
        )
        self.lbl_countdown.pack(side="left", padx=(16, 0))

        # Pilih semua di toolbar kanan
        self.select_all_var = tk.BooleanVar()
        tk.Checkbutton(
            toolbar, text="Pilih Semua",
            variable=self.select_all_var,
            font=("Segoe UI", 9),
            bg=C_BG, fg=C_TEXT,
            activebackground=C_BG,
            selectcolor=C_ACCENT,
            cursor="hand2",
            command=self._toggle_all
        ).pack(side="right")

        # ── PANEL FILE LIST ──
        panel = tk.Frame(self.root, bg=C_PANEL,
                         relief="flat", bd=0,
                         highlightthickness=1,
                         highlightbackground=C_BORDER)
        panel.pack(fill="both", expand=True, padx=20, pady=(0, 12))

        # Header kolom
        col_header = tk.Frame(panel, bg=C_ACCENT, pady=6)
        col_header.pack(fill="x")

        tk.Label(col_header, text="    Nama File",
                 font=("Segoe UI", 9, "bold"),
                 fg=C_PRIMARY, bg=C_ACCENT,
                 anchor="w", width=36).pack(side="left", padx=(32, 0))
        tk.Label(col_header, text="Ukuran",
                 font=("Segoe UI", 9, "bold"),
                 fg=C_TEXT_SUB, bg=C_ACCENT,
                 width=10, anchor="e").pack(side="left", padx=8)
        tk.Label(col_header, text="Terakhir Diubah",
                 font=("Segoe UI", 9, "bold"),
                 fg=C_TEXT_SUB, bg=C_ACCENT,
                 anchor="w").pack(side="left")

        # Separator
        tk.Frame(panel, bg=C_BORDER, height=1).pack(fill="x")

        # Scrollable area
        wrap = tk.Frame(panel, bg=C_WHITE)
        wrap.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(wrap, bg=C_WHITE, highlightthickness=0)
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.canvas.yview)
        self.scroll_frame = tk.Frame(self.canvas, bg=C_WHITE)

        self.scroll_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(
                scrollregion=self.canvas.bbox("all"))
        )
        self.canvas.create_window((0, 0), window=self.scroll_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=sb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        # Mouse wheel scroll
        self.canvas.bind_all("<MouseWheel>",
            lambda e: self.canvas.yview_scroll(-1 * (e.delta // 120), "units"))

        # Placeholder
        self.lbl_placeholder = tk.Label(
            self.scroll_frame,
            text="Menghubungi server...",
            font=("Segoe UI", 10, "italic"),
            fg=C_TEXT_SUB, bg=C_WHITE, pady=30
        )
        self.lbl_placeholder.pack()

        # ── BOTTOM BAR ──
        bottom = tk.Frame(self.root, bg=C_BG, padx=20, pady=0)
        bottom.pack(fill="x", side="bottom")

        # Progress bar
        self.progress = ttk.Progressbar(bottom, mode="determinate", style="TProgressbar")
        self.progress.pack(fill="x", pady=(0, 6))

        # Status + tombol download
        action_row = tk.Frame(bottom, bg=C_BG)
        action_row.pack(fill="x", pady=(0, 14))

        self.status_var = tk.StringVar(value="Memuat data dari server...")
        tk.Label(action_row, textvariable=self.status_var,
                 font=("Segoe UI", 9),
                 fg=C_TEXT_SUB, bg=C_BG,
                 anchor="w").pack(side="left", fill="x", expand=True)

        self.btn_download = HoverButton(
            action_row,
            bg_normal=C_SUCCESS, bg_hover="#15803D",
            text="⬇   Download & Replace ke C:\\Printing",
            font=("Segoe UI", 10, "bold"),
            fg=C_WHITE, relief="flat",
            padx=20, pady=9, cursor="hand2",
            command=self._start_download
        )
        self.btn_download.pack(side="right")

    # ── Auto Refresh Logic ──────────────────────────────────────
    def _schedule_auto_refresh(self):
        if not self.auto_var.get():
            return
        try:
            interval = max(5, int(self.interval_var.get()))
        except ValueError:
            interval = AUTO_REFRESH_SEC

        self._next_refresh = time.time() + interval
        self._tick_countdown()
        self._auto_after_id = self.root.after(interval * 1000, self._auto_refresh)

    def _tick_countdown(self):
        if not self.auto_var.get():
            self.lbl_countdown.config(text="")
            return
        remaining = int(self._next_refresh - time.time())
        if remaining > 0:
            self.lbl_countdown.config(text=f"(refresh dalam {remaining}d)")
            self._countdown_id = self.root.after(1000, self._tick_countdown)
        else:
            self.lbl_countdown.config(text="")

    def _auto_refresh(self):
        self._load_files(auto=True)
        self._schedule_auto_refresh()

    def _manual_refresh(self):
        # Cancel auto, load manual, restart auto
        if self._auto_after_id:
            self.root.after_cancel(self._auto_after_id)
        if self._countdown_id:
            self.root.after_cancel(self._countdown_id)
        self._load_files(auto=False)
        self._schedule_auto_refresh()

    def _toggle_auto_refresh(self):
        if self.auto_var.get():
            self._schedule_auto_refresh()
        else:
            if self._auto_after_id:
                self.root.after_cancel(self._auto_after_id)
            if self._countdown_id:
                self.root.after_cancel(self._countdown_id)
            self.lbl_countdown.config(text="")

    # ── Load Files ──────────────────────────────────────────────
    def _load_files(self, auto=False):
        if not auto:
            self.btn_refresh.config(state="disabled", text="⟳  Loading...")
        self.status_var.set("Menghubungi server...")
        threading.Thread(target=self._fetch_file_list, daemon=True).start()

    def _fetch_file_list(self):
        try:
            req = urllib.request.Request(
                SERVER_URL, headers={"User-Agent": "LBXDownloader/1.0"})
            with urllib.request.urlopen(req, timeout=10) as resp:
                data = json.loads(resp.read().decode("utf-8"))

            if data.get("status") != "ok":
                raise ValueError("Response tidak valid.")

            files = data.get("files", [])
            self.root.after(0, self._update_file_list, files)

        except urllib.error.URLError as e:
            self.root.after(0, self._show_error, f"Tidak bisa konek ke server:\n{e.reason}")
        except json.JSONDecodeError:
            self.root.after(0, self._show_error,
                "Response bukan JSON.\nPastikan index.php sudah terupload.")
        except Exception as e:
            self.root.after(0, self._show_error, str(e))
        finally:
            self.root.after(0, lambda: self.btn_refresh.config(
                state="normal", text="⟳  Refresh"))

    def _update_file_list(self, files):
        # Simpan state checkbox
        prev_checked = {
            fname for fname, item in self.selected_vars.items()
            if item["var"].get()
        }

        self.files = files
        self.selected_vars.clear()

        for widget in self.scroll_frame.winfo_children():
            widget.destroy()

        if not files:
            tk.Label(
                self.scroll_frame,
                text="Tidak ada file .lbx ditemukan di server.",
                font=("Segoe UI", 10, "italic"),
                fg=C_DANGER, bg=C_WHITE, pady=30
            ).pack()
            self.status_var.set("Tidak ada file .lbx ditemukan.")
            return

        now = time.strftime("%H:%M:%S")
        for i, f in enumerate(files):
            fname   = f["name"]
            fsize   = f.get("size", 0)
            fmod    = f.get("modified", "")
            size_kb = f"{fsize / 1024:.1f} KB" if fsize else "—"

            var = tk.BooleanVar(value=(fname in prev_checked))
            self.selected_vars[fname] = {"var": var, "url": f["url"]}

            row = FileRow(
                self.scroll_frame,
                fname=fname, size_kb=size_kb,
                modified=fmod, var=var, index=i
            )
            row.pack(fill="x")
            tk.Frame(self.scroll_frame, bg=C_BORDER, height=1).pack(fill="x")

        self.status_var.set(
            f"{len(files)} file .lbx ditemukan  •  Terakhir diperbarui: {now}"
        )

    def _toggle_all(self):
        state = self.select_all_var.get()
        for item in self.selected_vars.values():
            item["var"].set(state)

    # ── Download ────────────────────────────────────────────────
    def _start_download(self):
        selected = [
            (fname, item["url"])
            for fname, item in self.selected_vars.items()
            if item["var"].get()
        ]
        if not selected:
            messagebox.showwarning("Peringatan", "Pilih minimal satu file untuk di-download.")
            return

        msg = (f"Download dan replace {len(selected)} file ke folder:\n"
               f"{TARGET_DIR}\n\nLanjutkan?")
        if not messagebox.askyesno("Konfirmasi Download", msg):
            return

        self.btn_download.config(state="disabled", text="⏳  Downloading...")
        self.btn_refresh.config(state="disabled")
        threading.Thread(
            target=self._download_files, args=(selected,), daemon=True
        ).start()

    def _download_files(self, selected):
        os.makedirs(TARGET_DIR, exist_ok=True)
        total, success, failed = len(selected), 0, []

        for i, (fname, file_url) in enumerate(selected, 1):
            self.root.after(0, self.status_var.set,
                            f"Downloading {fname} ({i}/{total})...")
            self.root.after(0, self._set_progress,
                            int((i - 1) / total * 100))

            dest_path = os.path.join(TARGET_DIR, "QRCode.lbx")  # selalu simpan sebagai QRCode.lbx
            tmp_path  = dest_path + ".tmp"

            try:
                req = urllib.request.Request(
                    file_url, headers={"User-Agent": "LBXDownloader/1.0"})
                with urllib.request.urlopen(req, timeout=30) as resp, \
                     open(tmp_path, "wb") as out:
                    shutil.copyfileobj(resp, out)

                if os.path.exists(dest_path):
                    os.remove(dest_path)
                shutil.move(tmp_path, dest_path)
                success += 1

            except Exception as e:
                failed.append(f"{fname}: {e}")
                if os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except Exception:
                        pass

        self.root.after(0, self._set_progress, 100)
        self.root.after(0, self._download_done, success, failed)

    def _download_done(self, success, failed):
        self.btn_download.config(
            state="normal",
            text="⬇   Download & Replace ke C:\\Printing"
        )
        self.btn_refresh.config(state="normal")
        self.root.after(1500, lambda: self._set_progress(0))

        if failed:
            fail_msg = "\n".join(failed)
            messagebox.showwarning(
                "Selesai dengan Error",
                f"✅ Berhasil: {success} file\n❌ Gagal:\n{fail_msg}"
            )
            self.status_var.set(
                f"Selesai — {success} berhasil, {len(failed)} gagal.")
        else:
            messagebox.showinfo(
                "Download Berhasil! 🎉",
                f"✅ {success} file berhasil disimpan ke:\n{TARGET_DIR}"
            )
            self.status_var.set(
                f"✅ {success} file berhasil di-download ke {TARGET_DIR}.")

    def _set_progress(self, val):
        self.progress["value"] = val

    def _show_error(self, msg):
        self.btn_refresh.config(state="normal", text="⟳  Refresh")
        self.status_var.set("⚠ Gagal konek ke server.")
        messagebox.showerror("Koneksi Error", msg)


if __name__ == "__main__":
    root = tk.Tk()
    # Ikon dan DPI scaling
    try:
        root.tk.call("tk", "scaling", 1.3)
    except Exception:
        pass
    app = PrintingDownloader(root)
    root.mainloop()