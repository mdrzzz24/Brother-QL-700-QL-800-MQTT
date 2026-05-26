import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import threading
import urllib.request
import json
import os
import shutil
import time
import subprocess
import win32print
import pymysql
import socket
import urllib.error
import win32com.client
import pythoncom
import paho.mqtt.client as mqtt
import base64
import io
from PIL import Image

# ============================================================
# CONFIGURATION
# ============================================================
ACCESS_PASSWORD = "Jove2026"
SERVER_URL      = "https://indomarketservices.com/EventLabel/index.php"
TARGET_DIR      = r"C:\Printing"
AUTO_REFRESH_SEC = 30

def load_config():
    default_config = {
        "DB_HOST": "165.22.50.240",
        "DB_USER": "jovUser22",
        "DB_PASS": "!0vU5er-2os2",
        "DB_NAME": "onreg_reguler"
    }
    if os.path.exists("config.json"):
        with open("config.json", "r") as f:
            return {**default_config, **json.load(f)}
    return default_config

config = load_config()

def save_config(new_config):
    with open("config.json", "w") as f:
        json.dump(new_config, f, indent=4)
    global config
    config = new_config

# MQTT Config
MQTT_BROKER = "165.22.50.240"
MQTT_PORT = 1883
MQTT_USER = "registration_app"
MQTT_PASS = "OmG1joVe"
MQTT_TOPIC = "PRINTER-01"
# ============================================================

class MySQLConnector:
    @staticmethod
    def fetch_record(reg_code):
        print(f"DEBUG: Attempting DB connection with: host={config['DB_HOST']}, user={config['DB_USER']}, db={config['DB_NAME']}")
        conn = pymysql.connect(host=config['DB_HOST'], port=3306, user=config['DB_USER'], password=config['DB_PASS'], database=config['DB_NAME'])
        try:
            with conn.cursor() as cursor:
                query = "SELECT FULLNAME, FIRSTNAME, LASTNAME, OCCUPATION, COMPANY, QRCODE, TABLE_NUM, REG_CODE, TRACK_CODE, OFFICE_ADDRESS, SAL FROM registration WHERE REG_CODE = %s"
                cursor.execute(query, (reg_code,))
                return cursor.fetchone()
        finally:
            conn.close()

class PrintController:
    @staticmethod
    def _save_img(base64_str, reg_code):
        image_data = base64.b64decode(base64_str)
        image = Image.open(io.BytesIO(image_data))
        path = os.path.join(r"C:\Printing", f"{reg_code}.bmp")
        image.save(path, "BMP")
        return path

    @staticmethod
    def print_label(data, template_path):
        """Prints label directly using b-PAC COM object."""
        pythoncom.CoInitialize()
        try:
            full_name, first_name, last_name, occupation, company, qr_data, table_num, reg_code, track_code, office_address, sal = data
            
            doc = win32com.client.Dispatch("{B940C105-7F01-46FE-BF41-E040B9BDA83D}")
            if not os.path.exists(template_path):
                print(f"Printing Error: Template not found at {template_path}")
                return False
            
            if doc.Open(template_path):
                try:
                    img_path = PrintController._save_img(qr_data, reg_code)
                    
                    # Set objects
                    doc.GetObject("objQRCode").SetData(0, img_path, 4)
                    doc.GetObject("objCompany").Text = company or ""
                    doc.GetObject("objName").Text = full_name or ""
                    doc.GetObject("objFirstName").Text = first_name or ""
                    doc.GetObject("objLastName").Text = last_name or ""
                    doc.GetObject("objJob").Text = occupation or ""
                    doc.GetObject("objTableNum").Text = table_num or ""
                    doc.GetObject("objTrackCode").Text = track_code or ""
                    doc.StartPrint("", 0)
                    doc.PrintOut(1, 0)
                    return True
                except Exception as inner_e:
                    print(f"Printing Error (Inner): {inner_e}")
                    return False
            else:
                print(f"Printing Error: Failed to open template at {template_path}")
                return False
        except Exception as e:
            print(f"Printing Error: {e}")
            return False
        finally:
            pythoncom.CoUninitialize()

class MQTTService(threading.Thread):
    def __init__(self, root, app_instance, topic):
        super().__init__(daemon=True)
        self.root = root
        self.app = app_instance
        self.topic = topic
        self.client = mqtt.Client(mqtt.CallbackAPIVersion.VERSION2)
        self.client.on_connect = self.on_connect
        self.client.on_message = self.on_message
        self.client.on_disconnect = self.on_disconnect
        self.running = True
        self.last_msg_time = time.time()

    def on_connect(self, client, userdata, flags, rc, properties=None):
        if rc == 0:
            self.app._update_mqtt_status(f"Connected to {self.topic}", C_SUCCESS)
            self.app._log_mqtt(f"Connected to broker. Subscribed to {self.topic}")
            client.subscribe(self.topic)
            self.last_msg_time = time.time()
        else:
            self.app._update_mqtt_status(f"Failed (Code {rc})", C_DANGER)
            self.app._log_mqtt(f"Connection failed with code {rc}")

    def on_disconnect(self, client, userdata, flags, rc, properties=None):
        if self.running:
            status_text = "Disconnected. Retrying..." if rc != 0 else "Disconnected"
            self.app._update_mqtt_status(status_text, C_DANGER)
            self.app._log_mqtt(f"Disconnected from broker (rc: {rc}).")

    def on_message(self, client, userdata, msg):
        self.last_msg_time = time.time()
        try:
            payload_str = msg.payload.decode()
            self.app._log_mqtt(f"MESSAGE: Received message on [{msg.topic}]: {payload_str}")
            
            payload = json.loads(payload_str)
            if isinstance(payload, list) and len(payload) > 0:
                reg_code = payload[0]
                self.app._log_mqtt(f"PRINTING: Fetching data for: {reg_code}")
                
                data = MySQLConnector.fetch_record(reg_code)
                template = r"C:\Printing\QRCode.lbx"
                
                if data and PrintController.print_label(data, template):
                    self.app._log_mqtt(f"PRINTING: Print command completed successfully")
                else:
                    self.app._log_mqtt(f"PRINTING: Print command failed")
        except Exception as e:
            self.app._log_mqtt(f"ERROR: {str(e)}")

    def run(self):
        self.client.username_pw_set(MQTT_USER, MQTT_PASS)
        # Paho's reconnect_delay_set handles exponential backoff automatically
        self.client.reconnect_delay_set(min_delay=1, max_delay=10)
        
        try:
            self.app._update_mqtt_status("Connecting...", C_TEXT_SUB)
            self.client.connect(MQTT_BROKER, MQTT_PORT, 60)
            self.client.loop_forever() # Handles auto-reconnect automatically
        except Exception as e:
            if self.running:
                self.app._update_mqtt_status("Disconnected", C_DANGER)
                self.app._log_mqtt(f"MQTT Fatal Error: {str(e)}")

    def stop(self):
        self.running = False
        try:
            self.client.disconnect()
            self.client.loop_stop()
        except:
            pass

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
        self._loaded_tabs   = {"printer": False, "mqtt": False, "settings": False}

        self._style_ttk()
        self._build_main_structure()
        self._build_tab_downloader()
        self._build_tab_printer_manager()
        self._build_tab_mqtt_status()
        
        # Initialize default before building settings
        self.current_mqtt_topic = None
        self._build_tab_app_settings()
        
        # Add tab changed listener
        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)
        
        # Staggered startup to keep UI snappy
        self.root.after(200, self._initial_load)
        
        # Ask for Station after UI initialized
        self.root.after(500, self._prompt_station_selection)

    def _prompt_station_selection(self):
        # Create custom Toplevel dialog
        dialog = tk.Toplevel(self.root)
        dialog.title("Station Selection")
        dialog.geometry("300x150")
        dialog.attributes('-topmost', True) # Force on top
        dialog.grab_set() # Make it modal
        dialog.transient(self.root)
        
        # Disable close button
        dialog.protocol("WM_DELETE_WINDOW", lambda: None)
        
        tk.Label(dialog, text="Select Station to continue:", font=("Segoe UI", 10)).pack(pady=10)
        
        station_names = list(self.topic_map.keys())
        selected_station = tk.StringVar(value=station_names[0])
        
        tk.OptionMenu(dialog, selected_station, *station_names).pack(pady=10)
        
        def on_ok():
            self.current_mqtt_topic = self.topic_map[selected_station.get()]
            self.topic_combo.set(selected_station.get())
            # Initialize MQTT Background Service with selected
            self.mqtt_service = MQTTService(self.root, self, self.current_mqtt_topic)
            self.mqtt_service.start()
            dialog.destroy()
            
        tk.Button(dialog, text="OK", command=on_ok).pack(pady=10)

    def _on_tab_changed(self, event):
        tab_id = self.notebook.index(self.notebook.select())
        if tab_id == 1 and not self._loaded_tabs["printer"]: # Printer Tab
            self._loaded_tabs["printer"] = True
            self.refresh_local_printers()
        elif tab_id == 2 and not self._loaded_tabs["mqtt"]: # MQTT Status Tab
            self._loaded_tabs["mqtt"] = True
            # Assuming mqtt status logic might still exist or just empty
            pass
        elif tab_id == 3 and not self._loaded_tabs["settings"]: # Settings Tab
            self._loaded_tabs["settings"] = True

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
        self.tab_mqtt_status = tk.Frame(self.notebook, bg=C_BG)
        self.tab_settings = tk.Frame(self.notebook, bg=C_BG)

        self.notebook.add(self.tab_download, text=" 📥  File Downloader ")
        self.notebook.add(self.tab_printer, text=" 🖨  Printer Configuration ")
        self.notebook.add(self.tab_mqtt_status, text=" 📡  MQTT Status ")
        self.notebook.add(self.tab_settings, text=" ⚙️  App Settings ")

        self.bottom_bar = tk.Frame(self.root, bg=C_BG, padx=20, pady=10)
        self.bottom_bar.pack(fill="x", side="bottom")
        self.progress = ttk.Progressbar(self.bottom_bar, mode="determinate", style="TProgressbar")
        self.progress.pack(fill="x", pady=(0, 4))
        self.status_var = tk.StringVar(value="System ready.")
        tk.Label(self.bottom_bar, textvariable=self.status_var, font=("Segoe UI", 9), fg=C_TEXT_SUB, bg=C_BG, anchor="w").pack(fill="x")

    def _build_tab_app_settings(self):
        main_panel = tk.Frame(self.tab_settings, bg=C_BG, padx=20, pady=20)
        main_panel.pack(fill="both", expand=True)

        tk.Label(main_panel, text="MQTT Topic Settings", font=("Segoe UI", 12, "bold"), bg=C_BG, fg=C_TEXT).pack(anchor="w", pady=(0, 10))
        
        tk.Label(main_panel, text="Select Station:", font=("Segoe UI", 10), bg=C_BG, fg=C_TEXT).pack(anchor="w")
        
        # Display: RegisXX, Value: PRINTER-XX
        self.topic_map = {f"Regis{i:02d}": f"PRINTER-{i:02d}" for i in range(1, 11)}
        display_topics = list(self.topic_map.keys())
        
        self.topic_combo = ttk.Combobox(main_panel, values=display_topics, font=("Segoe UI", 10), state="readonly")
        # Find display key for current topic
        current_display = next((k for k, v in self.topic_map.items() if v == self.current_mqtt_topic), display_topics[0])
        self.topic_combo.set(current_display)
        self.topic_combo.pack(fill="x", pady=10)
        
        HoverButton(main_panel, bg_normal=C_PRIMARY, bg_hover=C_PRIMARY_H, text="Apply & Restart MQTT", font=("Segoe UI", 10, "bold"), fg=C_WHITE, relief="flat", pady=8, command=self._apply_mqtt_topic).pack(fill="x")

        tk.Label(main_panel, text="Database Settings", font=("Segoe UI", 12, "bold"), bg=C_BG, fg=C_TEXT).pack(anchor="w", pady=(20, 10))
        
        # Password unlock section
        self.unlock_frame = tk.Frame(main_panel, bg=C_BG)
        self.unlock_frame.pack(fill="x", pady=5)
        tk.Label(self.unlock_frame, text="Password:", font=("Segoe UI", 9), bg=C_BG, width=10, anchor="w").pack(side="left")
        self.pass_entry = tk.Entry(self.unlock_frame, font=("Segoe UI", 9), show="*")
        self.pass_entry.pack(side="left", expand=True, fill="x", padx=5)
        HoverButton(self.unlock_frame, bg_normal=C_PRIMARY, bg_hover=C_PRIMARY_H, text="Unlock", font=("Segoe UI", 9, "bold"), fg=C_WHITE, relief="flat", padx=10, command=self._unlock_db_settings).pack(side="right")
        
        # DB Fields container (hidden by default)
        self.db_settings_frame = tk.Frame(main_panel, bg=C_BG)
        self.db_entries = {}
        for key in ["DB_HOST", "DB_USER", "DB_PASS", "DB_NAME"]:
            frame = tk.Frame(self.db_settings_frame, bg=C_BG)
            frame.pack(fill="x", pady=2)
            tk.Label(frame, text=key.replace("DB_", ""), font=("Segoe UI", 9), bg=C_BG, width=10, anchor="w").pack(side="left")
            entry = tk.Entry(frame, font=("Segoe UI", 9))
            entry.insert(0, config.get(key, ""))
            entry.pack(side="right", expand=True, fill="x")
            self.db_entries[key] = entry
            
        HoverButton(self.db_settings_frame, bg_normal=C_SUCCESS, bg_hover="#15803D", text="Save Database Settings", font=("Segoe UI", 10, "bold"), fg=C_WHITE, relief="flat", pady=8, command=self._save_db_settings).pack(fill="x", pady=10)

    def _unlock_db_settings(self):
        if self.pass_entry.get() == ACCESS_PASSWORD:
            self.db_settings_frame.pack(fill="x", pady=5)
            self.pass_entry.config(state="disabled")
            self.unlock_frame.pack_forget()
        else:
            messagebox.showerror("Error", "Incorrect Password")

    def _save_db_settings(self):
        new_config = {key: entry.get() for key, entry in self.db_entries.items()}
        save_config({**config, **new_config})
        messagebox.showinfo("Settings", "Database settings saved successfully.")
        
        # Lock back
        self.db_settings_frame.pack_forget()
        self.unlock_frame.pack(fill="x", pady=5)
        self.pass_entry.config(state="normal")
        self.pass_entry.delete(0, tk.END)

    def _apply_mqtt_topic(self):
        selected_display = self.topic_combo.get()
        new_topic = self.topic_map.get(selected_display)
        
        if new_topic and new_topic != self.current_mqtt_topic:
            self.current_mqtt_topic = new_topic
            self._log_mqtt(f"Switching topic to {new_topic}...")
            
            # Disconnect/Stop old service
            try:
                self.mqtt_service.stop()
            except: pass
            
            # Start new service
            self.mqtt_service = MQTTService(self.root, self, self.current_mqtt_topic)
            self.mqtt_service.start()
            messagebox.showinfo("MQTT Settings", f"Topic updated to {new_topic} and service restarted.")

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
        self.btn_execute_printer.pack(fill="x", pady=5)
        
        # ADDED: Manual Print Trigger
        self.btn_manual_print = HoverButton(right_panel, bg_normal=C_PRIMARY, bg_hover=C_PRIMARY_H, text="🖨️  Manual Print Label", font=("Segoe UI", 10, "bold"), fg=C_WHITE, relief="flat", pady=12, command=self.manual_print_trigger)
        self.btn_manual_print.pack(fill="x")
    
    def manual_print_trigger(self):
        reg_code = simpledialog.askstring("Print", "Enter Registration Code:")
        if reg_code:
            data = MySQLConnector.fetch_record(reg_code)
            if data:
                template = r"C:\Printing\QRCode.lbx"
                if PrintController.print_label(data, template):
                    messagebox.showinfo("Success", f"Label {reg_code} printed.")
                else:
                    messagebox.showerror("Error", "Print failed.")
            else:
                messagebox.showerror("Error", "Record not found.")

    def _build_tab_mqtt_status(self):
        main_panel = tk.Frame(self.tab_mqtt_status, bg=C_BG, padx=20, pady=20)
        main_panel.pack(fill="both", expand=True)

        self.lbl_mqtt_status = tk.Label(main_panel, text="Status: Connecting...", font=("Segoe UI", 12, "bold"), fg=C_TEXT_SUB, bg=C_BG)
        self.lbl_mqtt_status.pack(anchor="w", pady=(0, 10))

        self.mqtt_log = tk.Listbox(main_panel, font=("Consolas", 9), bd=0, bg=C_WHITE)
        self.mqtt_log.pack(fill="both", expand=True)

    def _log_mqtt(self, message):
        timestamp = time.strftime("%H:%M:%S")
        self.root.after(0, lambda: self.mqtt_log.insert(0, f"[{timestamp}] {message}"))
        if self.mqtt_log.size() > 50: self.mqtt_log.delete(50, tk.END)

    def _update_mqtt_status(self, text, color=C_TEXT_SUB):
        self.root.after(0, lambda: self.lbl_mqtt_status.config(text=f"Status: {text}", fg=color))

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
        # Escaping single quotes in source_name for PowerShell
        safe_source_name = source_name.replace("'", "''")
        
        ps_script = f"""
        $ErrorActionPreference = "Stop"
        $targetName = "Brother QL-800"
        $sourceName = "{safe_source_name}"
        
        try {{
            Write-Host "Starting configuration for: $sourceName"

            # 1. If the printer we selected IS ALREADY named 'Brother QL-800', just update its configuration
            if ($sourceName -eq $targetName) {{
                Write-Host "Printer is already named $targetName."
            }} else {{
                # 2. Rename existing 'Brother QL-800' if it exists to something else to avoid collision
                $existingTarget = Get-Printer | Where-Object {{ $_.Name -eq $targetName }}
                if ($existingTarget) {{
                    $timestamp = Get-Date -Format "HHmmss"
                    $collisionName = "$targetName (Old-$timestamp)"
                    Write-Host "Moving existing target to $collisionName"
                    Rename-Printer -Name $targetName -NewName $collisionName
                    Start-Sleep -s 1
                }}
                
                # 3. Rename selected source printer to 'Brother QL-800'
                $sourcePrinter = Get-Printer | Where-Object {{ $_.Name -eq $sourceName }}
                if (-not $sourcePrinter) {{ 
                    throw "Source printer '$sourceName' not found. It might have been renamed or disconnected." 
                }}
                
                Write-Host "Renaming $sourceName to $targetName"
                Rename-Printer -Name $sourceName -NewName $targetName
                Start-Sleep -s 2
            }}

            # 4. Final Verification & Set Default
            $finalPrinter = Get-Printer | Where-Object {{ $_.Name -eq $targetName }}
            if (-not $finalPrinter) {{ throw "Failed to find $targetName after rename operation." }}
            
            # Set Default
            Write-Host "Setting $targetName as default printer..."
            (Get-WmiObject -Query "Select * from Win32_Printer Where Name = '$targetName'").SetDefaultPrinter() | Out-Null
            
            # Set Paper Size Custom (Best effort)
            Write-Host "Applying configuration settings..."
            Set-PrintConfiguration -PrinterName $targetName -PaperSize "Custom" -ErrorAction SilentlyContinue
            
            Write-Host "Configuration completed successfully."
            exit 0
        }} catch {{
            Write-Error $_.Exception.Message
            exit 1
        }}
        """

        try:
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            process = subprocess.run(["powershell", "-Command", ps_script], capture_output=True, text=True, startupinfo=startupinfo)
           
            if process.returncode == 0:
                self.root.after(0, self._printer_done, True, "Brother QL-800 profile successfully configured!")
            else:
                self.root.after(0, self._printer_done, False, f"Configuration failed: {process.stderr.strip()}")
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
        except (socket.gaierror, urllib.error.URLError):
            self.root.after(0, lambda: self.status_var.set("Offline (No Network)"))
        except Exception as e: 
            self.root.after(0, self._show_error, str(e))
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
