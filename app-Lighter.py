import tkinter as tk
from tkinter import ttk, messagebox
import threading
import urllib.request
import json
import os
import shutil
import time
import subprocess
import win32print

# ============================================================
# CONFIGURATION
# ============================================================
SERVER_URL      = "https://indomarketservices.com/EventLabel/index.php"
TARGET_DIR      = r"C:\Printing"
AUTO_REFRESH_SEC = 30
# ============================================================

C_BG         = "#F0F4F8"
C_WHITE      = "#FFFFFF"
C_PANEL      = "#FFFFFF"
C_BORDER     = "#D1DCE8"
C_PRIMARY    = "#2563EB"
C_PRIMARY_H  = "#1D4ED8"
C_SUCCESS    = "#16A34A"
C_DANGER     = "#DC2626"
C_TEXT       = "#1E293B"
C_TEXT_SUB   = "#64748B"
C_HEADER_BG  = "#2563EB"
C_ROW_EVEN   = "#F8FAFC"
C_ROW_HOVER  = "#EFF6FF"
C_ACCENT     = "#DBEAFE"

class HoverButton(tk.Button):
    def __init__(self, master, bg_normal, bg_hover, **kwargs):
        super().__init__(master, bg=bg_normal, **kwargs)
        self._bg_normal = bg_normal
        self._bg_hover  = bg_hover
        self.bind("<Enter>", lambda e: self.config(bg=self._bg_hover))
        self.bind("<Leave>", lambda e: self.config(bg=self._bg_normal))

class FileRow(tk.Frame):
    def __init__(self, master, fname, size_kb, modified, var, index, **kwargs):
        bg = C_ROW_EVEN if index % 2 == 0 else C_WHITE
        super().__init__(master, bg=bg, **kwargs)
        self._bg = bg
        self.configure(pady=6)
        cb = tk.Checkbutton(self, variable=var, bg=bg, activebackground=bg, selectcolor=C_ACCENT, relief="flat", bd=0, cursor="hand2")
        cb.pack(side="left", padx=(12, 6))
        tk.Label(self, text="📄", font=("Segoe UI Emoji", 14), bg=bg, fg=C_PRIMARY).pack(side="left", padx=(0, 8))
        tk.Label(self, text=fname, font=("Segoe UI", 10, "bold"), bg=bg, fg=C_TEXT, anchor="w", width=26).pack(side="left")
        tk.Label(self, text=size_kb, font=("Segoe UI", 9), bg=bg, fg=C_TEXT_SUB, width=10, anchor="e").pack(side="left", padx=8)
        tk.Label(self, text=modified, font=("Segoe UI", 9), bg=bg, fg=C_TEXT_SUB, anchor="w").pack(side="left")
        for widget in [self, cb]:
            widget.bind("<Enter>", self._on_enter)
            widget.bind("<Leave>", self._on_leave)
    def _on_enter(self, e): self._set_bg(C_ROW_HOVER)
    def _on_leave(self, e): self._set_bg(self._bg)
    def _set_bg(self, color):
        try:
            self.configure(bg=color)
            for child in self.winfo_children(): child.configure(bg=color)
        except Exception: pass

class PrintingDownloader:
    def __init__(self, root):
        self.root = root
        self.root.title("Brother QL-800 Manager & Downloader")
        self.root.geometry("760x600")
        self.root.resizable(False, False)
        self.root.configure(bg=C_BG)

        self.files          = []
        self.label_presets  = []
        self.selected_vars  = {}
        self.selected_preset = None
        self._auto_after_id = None
        self._countdown_id  = None
        self._next_refresh  = 0
        self._loaded_tabs   = {"printer": False, "mqtt": False}

        self._style_ttk()
        self._build_main_structure()
        self._build_tab_downloader()
        self._build_tab_printer_manager()
        self._build_tab_mqtt()
        
        # Add tab changed listener
        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)
        
        # Staggered startup to keep UI snappy
        self.root.after(200, self._initial_load)

    def _on_tab_changed(self, event):
        tab_id = self.notebook.index(self.notebook.select())
        if tab_id == 1 and not self._loaded_tabs["printer"]: # Printer Tab
            self._loaded_tabs["printer"] = True
            self.refresh_local_printers()
        elif tab_id == 2 and not self._loaded_tabs["mqtt"]: # MQTT Tab
            self._loaded_tabs["mqtt"] = True
            self.refresh_mqtt_files()

    def _initial_load(self):
        # Load downloader first as it's the main view
        self._load_files()
        self._schedule_auto_refresh()

    def _style_ttk(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TProgressbar", troughcolor=C_BORDER, background=C_PRIMARY, thickness=6)
        style.configure("TScrollbar", troughcolor=C_BG, background=C_BORDER, arrowcolor=C_TEXT_SUB)
        style.configure("TNotebook", background=C_BG, borderwidth=0)
        style.configure("TNotebook.Tab", font=("Segoe UI", 10), padding=[12, 4], background=C_BORDER, foreground=C_TEXT_SUB)
        style.map("TNotebook.Tab", background=[("selected", C_WHITE)], foreground=[("selected", C_PRIMARY)])

    def _build_main_structure(self):
        header = tk.Frame(self.root, bg=C_HEADER_BG)
        header.pack(fill="x")
        header_inner = tk.Frame(header, bg=C_HEADER_BG, pady=14, padx=20)
        header_inner.pack(fill="x")

        left_head = tk.Frame(header_inner, bg=C_HEADER_BG)
        left_head.pack(side="left")
        tk.Label(left_head, text="Brother QL-800 Management System", font=("Segoe UI", 15, "bold"), fg=C_WHITE, bg=C_HEADER_BG).pack(anchor="w")
        tk.Label(left_head, text=f"Server Endpoint: {SERVER_URL}", font=("Segoe UI", 8), fg="#BFDBFE", bg=C_HEADER_BG).pack(anchor="w", pady=(2, 0))

        badge = tk.Frame(header_inner, bg="#1D4ED8", padx=10, pady=4)
        badge.pack(side="right")
        tk.Label(badge, text=f"📁  {TARGET_DIR}", font=("Segoe UI", 9, "bold"), fg=C_WHITE, bg="#1D4ED8").pack()

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=15, pady=10)

        self.tab_download = tk.Frame(self.notebook, bg=C_BG)
        self.tab_printer = tk.Frame(self.notebook, bg=C_BG)
        self.tab_mqtt = tk.Frame(self.notebook, bg=C_BG)

        self.notebook.add(self.tab_download, text=" 📥  File Downloader ")
        self.notebook.add(self.tab_printer, text=" 🖨  Printer Configuration ")
        self.notebook.add(self.tab_mqtt, text=" 🚀  MQTT Launcher ")

        self.bottom_bar = tk.Frame(self.root, bg=C_BG, padx=20, pady=10)
        self.bottom_bar.pack(fill="x", side="bottom")
        self.progress = ttk.Progressbar(self.bottom_bar, mode="determinate", style="TProgressbar")
        self.progress.pack(fill="x", pady=(0, 4))
        self.status_var = tk.StringVar(value="System ready.")
        tk.Label(self.bottom_bar, textvariable=self.status_var, font=("Segoe UI", 9), fg=C_TEXT_SUB, bg=C_BG, anchor="w").pack(fill="x")

    def _build_tab_downloader(self):
        toolbar = tk.Frame(self.tab_download, bg=C_BG, pady=10)
        toolbar.pack(fill="x")
        self.btn_refresh = HoverButton(toolbar, bg_normal=C_PRIMARY, bg_hover=C_PRIMARY_H, text="⟳  Refresh", font=("Segoe UI", 9, "bold"), fg=C_WHITE, relief="flat", padx=12, pady=5, cursor="hand2", command=self._manual_refresh)
        self.btn_refresh.pack(side="left")
        self.auto_var = tk.BooleanVar(value=True)
        self.chk_auto = tk.Checkbutton(toolbar, text="Auto Refresh", variable=self.auto_var, font=("Segoe UI", 9), bg=C_BG, fg=C_TEXT, activebackground=C_BG, selectcolor=C_ACCENT, cursor="hand2", command=self._toggle_auto_refresh)
        self.chk_auto.pack(side="left", padx=(10, 0))
        self.interval_var = tk.StringVar(value=str(AUTO_REFRESH_SEC))
        spin = tk.Spinbox(toolbar, from_=5, to=300, textvariable=self.interval_var, font=("Segoe UI", 9), width=3, relief="flat", bd=1, bg=C_WHITE, buttonbackground=C_BORDER)
        spin.pack(side="left", padx=5)
        self.lbl_countdown = tk.Label(toolbar, text="", font=("Segoe UI", 9, "italic"), fg=C_TEXT_SUB, bg=C_BG)
        self.lbl_countdown.pack(side="left")
        self.select_all_var = tk.BooleanVar()
        tk.Checkbutton(toolbar, text="Select All", variable=self.select_all_var, font=("Segoe UI", 9), bg=C_BG, fg=C_TEXT, activebackground=C_BG, selectcolor=C_ACCENT, cursor="hand2", command=self._toggle_all).pack(side="right")

        panel = tk.Frame(self.tab_download, bg=C_PANEL, highlightthickness=1, highlightbackground=C_BORDER)
        panel.pack(fill="both", expand=True, pady=(0, 10))
        col_header = tk.Frame(panel, bg=C_ACCENT, pady=5)
        col_header.pack(fill="x")
        tk.Label(col_header, text="    File Name", font=("Segoe UI", 9, "bold"), fg=C_PRIMARY, bg=C_ACCENT, anchor="w", width=36).pack(side="left", padx=(32, 0))
        tk.Label(col_header, text="Size", font=("Segoe UI", 9, "bold"), fg=C_TEXT_SUB, bg=C_ACCENT, width=10, anchor="e").pack(side="left", padx=8)
        tk.Label(col_header, text="Last Modified", font=("Segoe UI", 9, "bold"), fg=C_TEXT_SUB, bg=C_ACCENT, anchor="w").pack(side="left")

        wrap = tk.Frame(panel, bg=C_WHITE)
        wrap.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(wrap, bg=C_WHITE, highlightthickness=0)
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.canvas.yview)
        self.scroll_frame = tk.Frame(self.canvas, bg=C_WHITE)
        self.scroll_frame.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.create_window((0, 0), window=self.scroll_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=sb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.lbl_placeholder = tk.Label(self.scroll_frame, text="Contacting server...", font=("Segoe UI", 10, "italic"), fg=C_TEXT_SUB, bg=C_WHITE, pady=20)
        self.lbl_placeholder.pack()

        self.btn_download = HoverButton(self.tab_download, bg_normal=C_SUCCESS, bg_hover="#15803D", text="⬇   Download & Replace to C:\\Printing", font=("Segoe UI", 10, "bold"), fg=C_WHITE, relief="flat", padx=15, pady=8, cursor="hand2", command=self._start_download)
        self.btn_download.pack(fill="x", pady=(0, 5))

    def _build_tab_printer_manager(self):
        main_split = tk.Frame(self.tab_printer, bg=C_BG)
        main_split.pack(fill="both", expand=True, pady=10)

        # --- LEFT: WINDOWS PRINTER LIST ---
        left_panel = tk.LabelFrame(main_split, text=" Printers Detected in Windows ", font=("Segoe UI", 9, "bold"), bg=C_PANEL, fg=C_TEXT, relief="flat", highlightthickness=1, highlightbackground=C_BORDER)
        left_panel.pack(side="left", fill="both", expand=True, padx=(0, 5))

        self.printer_listbox = tk.Listbox(left_panel, font=("Segoe UI", 10), bd=0, highlightthickness=0, selectbackground=C_ACCENT, selectforeground=C_TEXT)
        self.printer_listbox.pack(fill="both", expand=True, padx=10, pady=10)
        
        btn_refresh_p = HoverButton(left_panel, bg_normal=C_PRIMARY, bg_hover=C_PRIMARY_H, text="🔄  Rescan Printers", font=("Segoe UI", 9), fg=C_WHITE, relief="flat", pady=5, command=self.refresh_local_printers)
        btn_refresh_p.pack(fill="x", padx=10, pady=(0, 10))

        # --- RIGHT: SIZE PRESETS & EXECUTION ---
        right_panel = tk.Frame(main_split, bg=C_BG, width=340)
        right_panel.pack(side="right", fill="both", padx=(5, 0))

        self.preset_box = tk.LabelFrame(right_panel, text=" Select Brother QL-800 Label Size ", font=("Segoe UI", 9, "bold"), bg=C_PANEL, fg=C_TEXT, relief="flat", highlightthickness=1, highlightbackground=C_BORDER)
        self.preset_box.pack(fill="both", expand=True, pady=(0, 10))

        self.lbl_preset_status = tk.Label(self.preset_box, text="Loading presets from server...", font=("Segoe UI", 9, "italic"), fg=C_TEXT_SUB, bg=C_WHITE, pady=10)
        self.lbl_preset_status.pack(fill="x")

        # Main button for Wipe, Rename & Set Configuration
        self.btn_execute_printer = HoverButton(right_panel, bg_normal=C_SUCCESS, bg_hover="#15803D", text="⚙️  Wipe, Rename & Set Printer Profile", font=("Segoe UI", 10, "bold"), fg=C_WHITE, relief="flat", pady=12, state="disabled", command=self.start_printer_optimization)
        self.btn_execute_printer.pack(fill="x")

    def _build_tab_mqtt(self):
        main_panel = tk.Frame(self.tab_mqtt, bg=C_BG, padx=20, pady=20)
        main_panel.pack(fill="both", expand=True)

        header_label = tk.Label(main_panel, text=" MQTT Executable Launcher ", font=("Segoe UI", 11, "bold"), bg=C_BG, fg=C_PRIMARY)
        header_label.pack(anchor="w", pady=(0, 10))

        # Listbox panel
        list_panel = tk.Frame(main_panel, bg=C_PANEL, highlightthickness=1, highlightbackground=C_BORDER)
        list_panel.pack(fill="both", expand=True)

        self.mqtt_listbox = tk.Listbox(list_panel, font=("Segoe UI", 10), bd=0, highlightthickness=0, selectbackground=C_ACCENT, selectforeground=C_TEXT)
        self.mqtt_listbox.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        
        sb = ttk.Scrollbar(list_panel, orient="vertical", command=self.mqtt_listbox.yview)
        sb.pack(side="right", fill="y")
        self.mqtt_listbox.config(yscrollcommand=sb.set)

        # Control panel
        control_panel = tk.Frame(main_panel, bg=C_BG, pady=15)
        control_panel.pack(fill="x")

        self.btn_launch_mqtt = HoverButton(control_panel, bg_normal=C_SUCCESS, bg_hover="#15803D", text="🚀  Launch Selected Application", font=("Segoe UI", 10, "bold"), fg=C_WHITE, relief="flat", pady=10, command=self.launch_selected_mqtt)
        self.btn_launch_mqtt.pack(fill="x")

        btn_refresh_m = HoverButton(control_panel, bg_normal=C_PRIMARY, bg_hover=C_PRIMARY_H, text="🔄  Refresh File List", font=("Segoe UI", 9), fg=C_WHITE, relief="flat", pady=5, command=self.refresh_mqtt_files)
        btn_refresh_m.pack(fill="x", pady=(10, 0))

    def refresh_mqtt_files(self):
        self.mqtt_listbox.delete(0, tk.END)
        self.mqtt_listbox.insert(tk.END, "Loading...")
        threading.Thread(target=self._sync_mqtt_files, daemon=True).start()

    def _sync_mqtt_files(self):
        mqtt_path = r"C:\MQTT\mqtt"
        try:
            if not os.path.exists(mqtt_path):
                items = ["Folder C:\\MQTT\\mqtt not found."]
            else:
                files = [f for f in os.listdir(mqtt_path) if f.lower().endswith(('.exe', '.lnk'))]
                if not files:
                    items = ["No executable files or shortcuts."]
                else:
                    items = [f" ⚡  {f}" for f in sorted(files)]
        except Exception as e:
            items = [f"Error: {str(e)}"]
        
        self.root.after(0, lambda: self._update_mqtt_listbox(items))

    def _update_mqtt_listbox(self, items):
        self.mqtt_listbox.delete(0, tk.END)
        for item in items:
            self.mqtt_listbox.insert(tk.END, item)

    def launch_selected_mqtt(self):
        selection = self.mqtt_listbox.curselection()
        if not selection:
            messagebox.showwarning("Warning", "Please select a file to launch first.")
            return
        
        filename_text = self.mqtt_listbox.get(selection[0])
        filename = filename_text.replace(" ⚡  ", "").strip()
        full_path = os.path.join(r"C:\MQTT\mqtt", filename)

        if not os.path.exists(full_path):
            messagebox.showerror("Error", f"File not found: {full_path}")
            return

        try:
            # Use os.startfile to handle .lnk and .exe correctly on Windows
            os.startfile(full_path)
            self.status_var.set(f"Successfully launched: {filename}")
        except Exception as e:
            messagebox.showerror("Launch Failed", f"Error: {str(e)}")

    def refresh_local_printers(self):
        self.printer_listbox.delete(0, tk.END)
        self.printer_listbox.insert(tk.END, "Scanning printers...")
        threading.Thread(target=self._sync_local_printers, daemon=True).start()

    def _sync_local_printers(self):
        try:
            # 1. Get list of all Present devices
            cmd_present = 'powershell -Command "Get-PnpDevice | Where-Object { $_.Present } | Select-Object -ExpandProperty InstanceId"'
            present_ids = subprocess.check_output(cmd_present, shell=True, text=True).splitlines()
            
            # 2. Get mapping of printer to Parent ID
            cmd_parents = 'powershell -Command "Get-PnpDevice -Class Printer | Select-Object InstanceId, @{n=\'Parent\';e={($_ | Get-PnpDeviceProperty -KeyName \'DEVPKEY_Device_Parent\').Data}}"'
            parent_data_raw = subprocess.check_output(cmd_parents, shell=True, text=True).splitlines()
            
            parent_map = {}
            for line in parent_data_raw:
                if "USBPRINT" in line and "USB\\" in line:
                    parts = line.split()
                    inst_id = next((p for p in parts if "USBPRINT" in p), None)
                    parent_id = next((p for p in parts if "USB\\" in p), None)
                    if inst_id and parent_id:
                        port_part = inst_id.split("&")[-1].upper()
                        parent_map[port_part] = parent_id.upper()

            # 3. Get all printers from Spooler
            printers = win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS, None, 2)
            
            discovered_printers = []
            for prt in printers:
                name = prt['pPrinterName']
                port = prt['pPortName'].upper()
                
                if "Brother QL-" in name:
                    is_offline_attr = prt['Attributes'] & win32print.PRINTER_ATTRIBUTE_WORK_OFFLINE
                    is_present = False
                    if "USB" in port:
                        port_match = [p for p in port.split(",") if "USB" in p]
                        if port_match:
                            p_part = port_match[0].strip().upper()
                            is_self_present = any(p_part in pid.upper() for pid in present_ids if "USBPRINT" in pid.upper())
                            parent_id = parent_map.get(p_part)
                            is_parent_present = (parent_id in [pid.upper() for pid in present_ids]) if parent_id else False
                            is_present = is_self_present or is_parent_present
                    else:
                        is_present = True
                    
                    if not is_offline_attr and is_present:
                        discovered_printers.append(f" 🖨  {name}")
            
            self.root.after(0, lambda: self._update_printer_listbox(discovered_printers))
        except Exception as e:
            self.root.after(0, lambda: self._update_printer_listbox([f"Scan failed: {str(e)}"]))

    def _update_printer_listbox(self, items):
        self.printer_listbox.delete(0, tk.END)
        if not items:
            self.printer_listbox.insert(tk.END, "No active Brother QL printers.")
        else:
            for item in items:
                self.printer_listbox.insert(tk.END, item)

    def select_preset_size(self, preset_data, clicked_button):
        self.selected_preset = preset_data
        for child in self.preset_box.winfo_children():
            if isinstance(child, HoverButton):
                child.config(bg=C_WHITE, fg=C_TEXT)
        clicked_button.config(bg=C_ACCENT, fg=C_PRIMARY)
        self.btn_execute_printer.config(state="normal")

    def start_printer_optimization(self):
        if not self.selected_preset: return
        
        # Get selected printer name from listbox
        selection = self.printer_listbox.curselection()
        if not selection:
            messagebox.showwarning("Warning", "Please select an active printer from the list on the left first.")
            return
        
        target_printer_text = self.printer_listbox.get(selection[0])
        target_printer_name = target_printer_text.replace(" 🖨  ", "").strip()

        msg = f"The application will rename the printer:\n'{target_printer_name}' -> 'Brother QL-800'\n\n" \
              f"If another 'Brother QL-800' already exists, it will be automatically renamed to avoid conflict. Continue?"
        if not messagebox.askyesno("Confirm Printer Rename", msg): return
        
        self.btn_execute_printer.config(state="disabled", text="⏳ Processing...")
        threading.Thread(target=self._run_printer_spooler_sequence, args=(target_printer_name,), daemon=True).start()

    def _run_printer_spooler_sequence(self, source_name):
        # PowerShell script to handle name collision with 4 random digits
        ps_script = f"""
        $ErrorActionPreference = "Continue"
        $random = Get-Random -Minimum 1000 -Maximum 9999
        $targetName = "Brother QL-800"
        $sourceName = "{source_name}"

        # 1. If target name exists (Brother QL-800), rename it first to free up the name
        $existingTarget = Get-Printer | Where-Object {{ $_.Name -eq $targetName }}
        if ($existingTarget) {{
            $collisionName = "$targetName ($random)"
            Rename-Printer -Name $targetName -NewName $collisionName
            Start-Sleep -s 1
        }}

        # 2. Rename selected printer (source) to Brother QL-800
        if ($sourceName -ne $targetName) {{
            $sourcePrinter = Get-Printer | Where-Object {{ $_.Name -eq $sourceName }}
            if ($sourcePrinter) {{
                Rename-Printer -Name $sourceName -NewName $targetName
                Start-Sleep -s 1
            }}
        }}

        # 3. Final Verification & Set Default
        $finalPrinter = Get-Printer | Where-Object {{ $_.Name -eq $targetName }}
        if ($finalPrinter) {{
            # Set Default using CIM/WMI
            Get-CimInstance Win32_Printer -Filter "Name='$targetName'" | Invoke-CimMethod -MethodName SetDefaultPrinter
            
            # Set Paper Size Custom
            Set-PrintConfiguration -PrinterName $targetName -PaperSize "Custom" -ErrorAction SilentlyContinue
            
            # Force UI Refresh
            Set-Printer -Name $targetName -Comment "Refreshed $random"
            exit 0
        }} else {{
            exit 1
        }}
        """

        try:
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            process = subprocess.run(["powershell", "-Command", ps_script], capture_output=True, text=True, startupinfo=startupinfo)
           
            if process.returncode == 0:
                self.root.after(0, self._printer_done, True, "Brother QL-800 profile successfully activated and set as Default!")
            else:
                self.root.after(0, self._printer_done, False, "Synchronization failed. Make sure the printer is turned on and appears as a 'Copy' in Windows.")
        except Exception as e:
            self.root.after(0, self._printer_done, False, str(e))

    def _printer_done(self, success, msg):
        self.btn_execute_printer.config(state="normal", text="⚙️  Wipe, Rename & Set Printer Profile")
        self.refresh_local_printers()
        if success: messagebox.showinfo("Success", msg)
        else: messagebox.showerror("Spooler Error", msg)

    # ── Downloader Engine Core ──────────────────────────────────────────────────────────
    def _schedule_auto_refresh(self):
        if not self.auto_var.get(): return
        try: interval = max(5, int(self.interval_var.get()))
        except ValueError: interval = AUTO_REFRESH_SEC
        self._next_refresh = time.time() + interval
        self._tick_countdown()
        self._auto_after_id = self.root.after(interval * 1000, self._auto_refresh)

    def _tick_countdown(self):
        if not self.auto_var.get():
            self.lbl_countdown.config(text="")
            return
        remaining = int(self._next_refresh - time.time())
        if remaining > 0:
            self.lbl_countdown.config(text=f"(refresh in {remaining}s)")
            self._countdown_id = self.root.after(1000, self._tick_countdown)
        else: self.lbl_countdown.config(text="")

    def _auto_refresh(self):
        self._load_files(auto=True)
        self._schedule_auto_refresh()

    def _manual_refresh(self):
        if self._auto_after_id: self.root.after_cancel(self._auto_after_id)
        if self._countdown_id: self.root.after_cancel(self._countdown_id)
        self._load_files(auto=False)
        self._schedule_auto_refresh()

    def _toggle_auto_refresh(self):
        if self.auto_var.get(): self._schedule_auto_refresh()
        else:
            if self._auto_after_id: self.root.after_cancel(self._auto_after_id)
            if self._countdown_id: self.root.after_cancel(self._countdown_id)
            self.lbl_countdown.config(text="")

    def _load_files(self, auto=False):
        if not auto: self.btn_refresh.config(state="disabled", text="⟳  Loading...")
        self.status_var.set("Contacting server...")
        threading.Thread(target=self._fetch_file_list, daemon=True).start()

    def _fetch_file_list(self):
        try:
            req = urllib.request.Request(SERVER_URL, headers={"User-Agent": "LBXDownloader/1.0"})
            with urllib.request.urlopen(req, timeout=10) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            if data.get("status") != "ok": raise ValueError("Invalid response.")
            self.root.after(0, self._update_ui_data, data.get("files", []), data.get("label_presets", []))
        except Exception as e: self.root.after(0, self._show_error, str(e))
        finally: self.root.after(0, lambda: self.btn_refresh.config(state="normal", text="⟳  Refresh"))

    def _update_ui_data(self, files, presets):
        prev_checked = {fname for fname, item in self.selected_vars.items() if item["var"].get()}
        self.files = files
        self.selected_vars.clear()
        for widget in self.scroll_frame.winfo_children(): widget.destroy()

        if not files:
            tk.Label(self.scroll_frame, text="No .lbx files.", font=("Segoe UI", 10, "italic"), fg=C_DANGER, bg=C_WHITE, pady=20).pack()
        else:
            for i, f in enumerate(files):
                fname, fsize, fmod = f["name"], f.get("size", 0), f.get("modified", "")
                size_kb = f"{fsize / 1024:.1f} KB" if fsize else "—"
                var = tk.BooleanVar(value=(fname in prev_checked))
                self.selected_vars[fname] = {"var": var, "url": f["url"]}
                row = FileRow(self.scroll_frame, fname=fname, size_kb=size_kb, modified=fmod, var=var, index=i)
                row.pack(fill="x")
                tk.Frame(self.scroll_frame, bg=C_BORDER, height=1).pack(fill="x")

        self.label_presets = presets
        for widget in self.preset_box.winfo_children():
            if widget != self.lbl_preset_status: widget.destroy()
        if presets:
            self.lbl_preset_status.pack_forget()
            for p in presets:
                btn_p = HoverButton(self.preset_box, bg_normal=C_WHITE, bg_hover=C_ROW_HOVER, text=f"📐 {p['display_name']}", font=("Segoe UI", 9), fg=C_TEXT, relief="flat", anchor="w", padx=10, pady=6)
                btn_p.pack(fill="x", padx=10, pady=2)
                btn_p.config(command=lambda bp=btn_p, data=p: self.select_preset_size(data, bp))
                tk.Frame(self.preset_box, bg=C_BORDER, height=1).pack(fill="x", padx=10)
        else: self.lbl_preset_status.pack(fill="x")

        now = time.strftime("%H:%M:%S")
        self.status_var.set(f"{len(files)} files & {len(presets)} presets loaded  •  Last updated: {now}")

    def _toggle_all(self):
        state = self.select_all_var.get()
        for item in self.selected_vars.values(): item["var"].set(state)

    def _start_download(self):
        selected = [(fname, item["url"]) for fname, item in self.selected_vars.items() if item["var"].get()]
        if not selected:
            messagebox.showwarning("Warning", "Please select at least one file to download.")
            return
        if not messagebox.askyesno("Confirmation", f"Download and replace {len(selected)} files to {TARGET_DIR}?"): return
        self.btn_download.config(state="disabled", text="⏳  Downloading...")
        self.btn_refresh.config(state="disabled")
        threading.Thread(target=self._download_files, args=(selected,), daemon=True).start()

    def _download_files(self, selected):
        os.makedirs(TARGET_DIR, exist_ok=True)
        total, success, failed = len(selected), 0, []
        for i, (fname, file_url) in enumerate(selected, 1):
            self.root.after(0, self.status_var.set, f"Downloading {fname} ({i}/{total})...")
            self.root.after(0, lambda v=int((i-1)/total*100): self._set_progress(v))
            dest_path = os.path.join(TARGET_DIR, "QRCode.lbx")
            tmp_path  = dest_path + ".tmp"
            try:
                req = urllib.request.Request(file_url, headers={"User-Agent": "LBXDownloader/1.0"})
                with urllib.request.urlopen(req, timeout=30) as resp, open(tmp_path, "wb") as out:
                    shutil.copyfileobj(resp, out)
                if os.path.exists(dest_path): os.remove(dest_path)
                shutil.move(tmp_path, dest_path)
                success += 1
            except Exception as e: failed.append(f"{fname}: {e}")
        self.root.after(0, lambda: self._set_progress(100))
        self.root.after(0, self._download_done, success, failed)

    def _download_done(self, success, failed):
        self.btn_download.config(state="normal", text="⬇   Download & Replace to C:\\Printing")
        self.btn_refresh.config(state="normal")
        self.root.after(1500, lambda: self._set_progress(0))
        if failed: messagebox.showwarning("Error", f"Success: {success}\nFailed:\n" + "\n".join(failed))
        else: messagebox.showinfo("Success", f"Successfully saved to {TARGET_DIR}")

    def _set_progress(self, val): self.progress["value"] = val
    def _show_error(self, msg):
        self.btn_refresh.config(state="normal", text="⟳  Refresh")
        self.status_var.set("⚠ Sync failed.")
        messagebox.showerror("Error", msg)

if __name__ == "__main__":
    root = tk.Tk()
    try: root.tk.call("tk", "scaling", 1.3)
    except Exception: pass
    app = PrintingDownloader(root)
    root.mainloop()
