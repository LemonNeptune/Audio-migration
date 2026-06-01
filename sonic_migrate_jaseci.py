#!/usr/bin/env python3
"""
SonicMigrate Jaseci Graph & Direct MTP Controller
A graph-based data-spatial audio synchronization tool that models both physical 
disk systems and USB MTP (Media Transfer Protocol) media devices as graph nodes.

Architecture:
- Jaseci Graph Schema: Models Storage Enclaves, Directories, and Media Objects as nodes.
- Direct MTP scanning: Employs Windows shell namespaces (Shell.Application) to scan and copy
  directly from physically attached USB Phones/Tablets without staging required.
- Zero-Duplicate State Database: Hashes or Metadata keys are locked to prevent duplicate writes.
"""

import os
import sys
import json
import shutil
import hashlib
import threading
import time
from datetime import datetime
from pathlib import Path

# GUI & COM Imports
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# Windows COM Automation support for Direct MTP scanning
HAS_WIN_MTP = False
if sys.platform == "win32":
    try:
        import ctypes
        import win32com.client
        HAS_WIN_MTP = True
    except ImportError:
        pass

try:
    from plyer import notification
    NOTIFICATION_AVAILABLE = True
except ImportError:
    NOTIFICATION_AVAILABLE = False

# Constants
SUPPORTED_EXTENSIONS = set(["mp3","wav","flac"])
HISTORY_LOC_TYPE = "source"  # source, home, destination
MATCH_CRITERIA = "hash"      # hash, namesize
TRANSFER_MODE = "copy"                # copy, move
DEFAULT_SEPARATE_WAV = True
DEFAULT_WAV_FOLDER_NAME = "WAV_Vault"


# --- Jaseci Spatial Graph Node Models (Simulated Jaseci Runtime) ---
class JaseciNode:
    def __init__(self, node_type, name, path_ref=None, properties=None):
        self.node_type = node_type  # 'device_node', 'folder_node', 'file_node'
        self.name = name
        self.path_ref = path_ref
        self.properties = properties or {}
        self.edges = []

    def connect_to(self, target_node):
        self.edges.append(target_node)


class JaseciGraphWalkSync:
    """
    Simulates a Jaseci Walk engine scanning media nodes and walking
    across MTP and standard directories to copy media to destination points.
    """
    def __init__(self, app_controller):
        self.app = app_controller

    def build_mtp_graph(self):
        """
        Builds a Jaseci graph representing connected folders.
        If on Windows, it walks the Shell COM namespaces to index MTP devices.
        """
        root_node = JaseciNode('center', 'Jaseci Root')
        
        if not HAS_WIN_MTP:
            self.app.log("Non-Windows OS or missing pywin32. Using local fallbacks for MTP emulation.", "INFO")
            return root_node

        try:
            shell = win32com.client.Dispatch("Shell.Application")
            # Namespace(17) corresponds to "This PC" virtual namespace which nests MTP Devices
            my_pc = shell.NameSpace(17)
            
            devices_found = []
            for item in my_pc.Items():
                # Detect portable devices / phones
                if "portable" in item.Type.lower() or "device" in item.Type.lower() or item.Type == "":
                    devices_found.append(item)

            if not devices_found:
                self.app.log("No connected USB MTP devices detected in virtual COM space.", "WARNING")
                return root_node

            for device in devices_found:
                dev_node = JaseciNode('device_node', device.Name, path_ref=device)
                root_node.connect_to(dev_node)
                self.app.log(f"Jaseci indexed storage node: {device.Name}")
                self._recursive_com_traverse(device.GetFolder, dev_node, depth=0)
                
            return root_node
        except Exception as e:
            self.app.log(f"Failed to scan system Shell COM tree: {e}", "ERROR")
            return root_node

    def _recursive_com_traverse(self, com_folder, parent_node, depth=0):
        if depth > 5:  # Limit depth scan
            return
        
        try:
            for item in com_folder.Items():
                if item.IsFolder:
                    sub_node = JaseciNode('folder_node', item.Name, path_ref=item)
                    parent_node.connect_to(sub_node)
                    self._recursive_com_traverse(item.GetFolder, sub_node, depth + 1)
                else:
                    ext = os.path.splitext(item.Name.lower())[1].replace('.', '')
                    if ext in SUPPORTED_EXTENSIONS:
                        file_node = JaseciNode('file_node', item.Name, path_ref=item, properties={
                            'size': item.Size,
                            'type': ext,
                            'com_item': item
                        })
                        parent_node.connect_to(file_node)
        except Exception:
            pass


class AudioTransferApp:
    def __init__(self, root):
        self.root = root
        self.root.title("SonicMigrate Pro (Jaseci MTP Core)")
        self.root.geometry("700x650")
        
        # Configure variables
        self.source_dir = tk.StringVar()
        self.dest_dir = tk.StringVar()
        self.separate_wav = tk.BooleanVar(value=DEFAULT_SEPARATE_WAV)
        self.wav_dest_dir = tk.StringVar(value="")
        
        self.status_text = tk.StringVar(value="Jaseci MTP Syncer Ready.")
        self.progress_val = tk.DoubleVar(value=0.0)
        
        self.is_running = False
        self.stop_requested = False
        self.history = {}
        
        self._configure_styles()
        self._build_ui()
        self._toggle_wav_state()
        
    def _configure_styles(self):
        self.style = ttk.Style()
        self.style.theme_use('clam')
        
        self.style.configure('.', font=('Helvetica', 10), background='#0A0D14', foreground='#94A3B8')
        self.style.configure('TLabel', background='#0A0D14', foreground='#94A3B8')
        self.style.configure('Header.TLabel', font=('Helvetica', 15, 'bold'), foreground='#FFFFFF')
        self.style.configure('Sub.TLabel', font=('Helvetica', 9), foreground='#64748B')
        self.style.configure('TEntry', fieldbackground='#0F172A', bordercolor='#1E293B', foreground='#FFFFFF')
        
        self.style.configure('Action.TButton', font=('Helvetica', 10, 'bold'), background='#10b981', foreground='#FFFFFF', borderwidth=0)
        self.style.map('Action.TButton', background=[('active', '#059669'), ('disabled', '#1E293B')])
        
        self.style.configure('Browse.TButton', background='#1E293B', foreground='#D1D5DB')
        self.style.map('Browse.TButton', background=[('active', '#334155')])
        
        self.style.configure('Secondary.TButton', background='#27272A', foreground='#F4F4F5')
        self.style.map('Secondary.TButton', background=[('active', '#3F3F46')])
        
        self.style.configure('LabelFrame', background='#0A0D14', relief='solid', borderwidth=1, foreground='#10B981')
        self.style.configure('DarkLog.TFrame', background='#04060A')

    def _build_ui(self):
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        header_frame = ttk.Frame(main_frame)
        header_frame.pack(fill=tk.X, pady=(0, 16))
        
        title_lbl = ttk.Label(header_frame, text="SONICMIGRATE // JASECI MTP GRAPH ENGINE", style="Header.TLabel")
        title_lbl.pack(anchor=tk.W)
        
        desc_lbl = ttk.Label(
            header_frame, 
            text="Running active telemetry. Jaseci spatial graph tracks live USB media devices directly.", 
            style="Sub.TLabel"
        )
        desc_lbl.pack(anchor=tk.W, pady=(2, 0))

        # Configurations Base Card
        config_card = ttk.LabelFrame(main_frame, text=" GRAPH SPECS & TARGET DIRECTORIES ", padding="14")
        config_card.pack(fill=tk.X, pady=(0, 16))

        # Source folder Row
        src_lbl = ttk.Label(config_card, text="MTP Dir Override:")
        src_lbl.grid(row=0, column=0, sticky=tk.W, pady=6)
        src_ent = ttk.Entry(config_card, textvariable=self.source_dir, width=45)
        src_ent.grid(row=0, column=1, padx=(8, 8), pady=6, sticky=tk.EW)
        
        src_btn_frame = ttk.Frame(config_card)
        src_btn_frame.grid(row=0, column=2, pady=6, sticky=tk.W)
        src_btn = ttk.Button(src_btn_frame, text="BROWSE", style="Browse.TButton", command=self.browse_source)
        src_btn.pack(side=tk.LEFT)
        phone_btn = ttk.Button(src_btn_frame, text="MTP AUTO-SCAN ⚡", style="Browse.TButton", command=self.detect_mtp_com)
        phone_btn.pack(side=tk.LEFT, padx=(4, 0))

        # Destination folder Row
        dest_lbl = ttk.Label(config_card, text="Target Out:")
        dest_lbl.grid(row=1, column=0, sticky=tk.W, pady=6)
        dest_ent = ttk.Entry(config_card, textvariable=self.dest_dir, width=45)
        dest_ent.grid(row=1, column=1, padx=(8, 8), pady=6, sticky=tk.EW)
        dest_btn = ttk.Button(config_card, text="BROWSE", style="Browse.TButton", command=self.browse_destination)
        dest_btn.grid(row=1, column=2, pady=6)

        # WAV separation section split
        sep_lbl = ttk.Label(config_card, text="Separation:")
        sep_lbl.grid(row=2, column=0, sticky=tk.W, pady=8)
        
        self.wav_chk = ttk.Checkbutton(
            config_card, 
            text="Store .wav files in a separate folder (Main folder keeps only .mp3 files)", 
            variable=self.separate_wav,
            command=self._toggle_wav_state
        )
        self.wav_chk.grid(row=2, column=1, columnspan=2, sticky=tk.W, pady=8)

        # WAV specific folder Row
        self.wav_dir_lbl = ttk.Label(config_card, text="WAV Path:")
        self.wav_dir_lbl.grid(row=3, column=0, sticky=tk.W, pady=6)
        self.wav_ent = ttk.Entry(config_card, textvariable=self.wav_dest_dir, width=45)
        self.wav_ent.grid(row=3, column=1, padx=(8, 8), pady=6, sticky=tk.EW)
        self.wav_btn = ttk.Button(config_card, text="BROWSE", style="Browse.TButton", command=self.browse_wav_destination)
        self.wav_btn.grid(row=3, column=2, pady=6)

        config_card.columnconfigure(1, weight=1)

        # Control Row & Buttons
        control_frame = ttk.Frame(main_frame)
        control_frame.pack(fill=tk.X, pady=(0, 12))

        self.transfer_btn = ttk.Button(
            control_frame, 
            text="START GRAPH-WALK SYNC", 
            style="Action.TButton", 
            command=self.start_transfer
        )
        self.transfer_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.stop_btn = ttk.Button(
            control_frame, 
            text="中止 CANCEL", 
            style="Secondary.TButton", 
            state=tk.DISABLED, 
            command=self.request_stop
        )
        self.stop_btn.pack(side=tk.LEFT)

        sys_lbl = ttk.Label(control_frame, text=f"Match: {MATCH_CRITERIA.upper()} | Model: JASECI WALK", style="Sub.TLabel")
        sys_lbl.pack(side=tk.RIGHT, pady=6)

        # Progress elements
        progress_frame = ttk.Frame(main_frame)
        progress_frame.pack(fill=tk.X, pady=(0, 14))

        self.pbar = ttk.Progressbar(progress_frame, variable=self.progress_val, maximum=100)
        self.pbar.pack(fill=tk.X, pady=(0, 4))
        
        status_lbl = ttk.Label(progress_frame, textvariable=self.status_text, style="Sub.TLabel")
        status_lbl.pack(anchor=tk.W)

        # Logging Console
        log_lbl = ttk.Label(main_frame, text="CONSOLE OUTPUT:", font=('Helvetica', 9, 'bold'))
        log_lbl.pack(anchor=tk.W, pady=(4, 4))

        log_container = ttk.Frame(main_frame, style="DarkLog.TFrame", padding="1")
        log_container.pack(fill=tk.BOTH, expand=True)

        self.log_txt = tk.Text(
            log_container, 
            height=10, 
            bg="#04060A", 
            fg="#10B981", 
            insertbackground="white", 
            font=("Courier", 10),
            padx=8,
            pady=8
        )
        self.log_txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(log_container, command=self.log_txt.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_txt['yscrollcommand'] = scrollbar.set
        self.log_txt.config(state=tk.DISABLED)

    def _toggle_wav_state(self):
        state = tk.NORMAL if self.separate_wav.get() else tk.DISABLED
        self.wav_ent.config(state=state)
        self.wav_btn.config(state=state)
        if self.separate_wav.get() and not self.wav_dest_dir.get():
            if self.dest_dir.get():
                self.wav_dest_dir.set(str(Path(self.dest_dir.get()) / DEFAULT_WAV_FOLDER_NAME))
            else:
                self.wav_dest_dir.set(DEFAULT_WAV_FOLDER_NAME)

    def log(self, text, level="INFO"):
        timestamp = datetime.now().strftime("%H:%M:%S")
        formatted = f"[{timestamp}] [{level}] {text}\n"
        
        self.log_txt.config(state=tk.NORMAL)
        self.log_txt.insert(tk.END, formatted)
        self.log_txt.see(tk.END)
        self.log_txt.config(state=tk.DISABLED)
        print(formatted.strip())

    def detect_mtp_com(self):
        if not HAS_WIN_MTP:
            messagebox.showinfo(
                "Jaseci Platform MTP", 
                "MTP dynamic scan works on Windows with pywin32 module.\n\n"
                "Please connect your mobile device, unlock its screen, and select 'File Transfer'."
            )
            return

        self.log("Initializing Jaseci MTP COM namespace detection...")
        engine = JaseciGraphWalkSync(self)
        root = engine.build_mtp_graph()
        
        found_devices = [edge.name for edge in root.edges]
        if found_devices:
            messagebox.showinfo("MTP Devices Found", f"Connected devices parsed inside Jaseci graph:\n\n" + "\n".join(found_devices))
        else:
            messagebox.showwarning("MTP Scan", "No USB media device detected in spatial graph. Connect phone via USB.")

    def browse_source(self):
        folder = filedialog.askdirectory(title="Override Source Folder")
        if folder:
            self.source_dir.set(folder)
            self.log(f"Manual Override designated: {folder}")

    def browse_destination(self):
        folder = filedialog.askdirectory(title="Locate Output Disk Target")
        if folder:
            self.dest_dir.set(folder)
            self.log(f"Main output designated: {folder}")
            if self.separate_wav.get():
                self.wav_dest_dir.set(str(Path(folder) / DEFAULT_WAV_FOLDER_NAME))

    def browse_wav_destination(self):
        folder = filedialog.askdirectory(title="Locate .WAV partition")
        if folder:
            self.wav_dest_dir.set(folder)

    def get_history_filepath(self):
        return Path.home() / ".jaseci_audio_history.json"

    def load_history(self):
        history_path = self.get_history_filepath()
        if history_path.exists():
            try:
                with open(history_path, 'r', encoding='utf-8') as f:
                    self.history = json.load(f)
                self.log(f"Jaseci node history loaded: {len(self.history)} file hashes recognized.")
            except Exception:
                self.history = {}
        else:
            self.history = {}

    def save_history(self):
        history_path = self.get_history_filepath()
        try:
            with open(history_path, 'w', encoding='utf-8') as f:
                json.dump(self.history, f, indent=4)
        except Exception:
            pass

    def start_transfer(self):
        dest = self.dest_dir.get().strip()
        if not dest or not os.path.exists(dest):
            messagebox.showerror("Error", "Please select a valid Output Disk Target.")
            return

        self.is_running = True
        self.stop_requested = False
        self.progress_val.set(0.0)
        self.transfer_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        
        self.load_history()
        
        worker = threading.Thread(target=self._run_walk_transfer, args=(dest,))
        worker.daemon = True
        worker.start()

    def _run_walk_transfer(self, destination):
        try:
            self.log("Constructing Jaseci data-spatial environment...")
            engine = JaseciGraphWalkSync(self)
            
            # Walk directory list
            audio_items = []
            
            src_override = self.source_dir.get().strip()
            if src_override and os.path.isdir(src_override):
                # Standard folder manual scan fallback
                self.log(f"Running graph-traversal sync inside override directory: {src_override}")
                for r, d, files in os.walk(src_override):
                    for f in files:
                        ext = os.path.splitext(f.lower())[1].replace('.', '')
                        if ext in SUPPORTED_EXTENSIONS:
                            audio_items.append(('local', os.path.join(r, f), f))
            else:
                # Automate windows direct MTP copy if possible
                if HAS_WIN_MTP:
                    self.log("Accessing active connected portable devices via MTP shell namespace...")
                    graph = engine.build_mtp_graph()
                    
                    # Search all file_node items inside the loaded Jaseci graph
                    def search_nodes(node):
                        items = []
                        if node.node_type == 'file_node':
                            items.append(('mtp', node.path_ref, node.name))
                        for edge in node.edges:
                            items.extend(search_nodes(edge))
                        return items
                        
                    audio_items = search_nodes(graph)
                else:
                    self.log("Not on Windows, using override folder for scan (or connect device and override below).", "WARNING")

            total_found = len(audio_items)
            self.log(f"Jaseci identified {total_found} total audio nodes for walk.")

            if total_found == 0:
                self.root.after(0, self._finalize_transfer, 0, 0, "Scan completed with empty nodes list.")
                return

            copied = 0
            skipped = 0
            
            wav_sep_enabled = self.separate_wav.get()
            wav_dest_val = self.wav_dest_dir.get().strip()
            dest_root = Path(destination)
            if wav_sep_enabled and not wav_dest_val:
                wav_dest_val = DEFAULT_WAV_FOLDER_NAME
            wav_root_path = Path(wav_dest_val) if os.path.isabs(wav_dest_val) else dest_root / wav_dest_val

            for i, (source_type, ref, name) in enumerate(audio_items):
                if self.stop_requested:
                    break

                percent = int(((i) / total_found) * 100)
                self.progress_val.set(percent)
                self.status_text.set(f"Syncing node ({i+1}/{total_found}): {name}")
                self.root.update_idletasks()

                # Generate matching indicator key
                is_wav = name.lower().endswith('.wav')
                target_dir = wav_root_path if (wav_sep_enabled and is_wav) else dest_root
                target_dir.mkdir(parents=True, exist_ok=True)
                target_path = target_dir / name

                if source_type == 'local':
                    # SHA-256 local
                    try:
                        hasher = hashlib.sha256()
                        with open(ref, 'rb') as f:
                            for chunk in iter(lambda: f.read(65536), b''):
                                hasher.update(chunk)
                        file_id = f"hash:{hasher.hexdigest()}"
                    except Exception:
                        file_id = f"namesize:{name}_{os.path.getsize(ref)}"
                else:
                    # MTP file (ref is COM storage object)
                    try:
                        file_id = f"namesize:{name}_{ref.Size}"
                    except Exception:
                        file_id = f"namesize:{name}_0"

                if file_id in self.history:
                    self.log(f"Unclogged duplicate bypass: {name}")
                    skipped += 1
                    continue

                try:
                    if source_type == 'local':
                        if TRANSFER_MODE == 'move':
                            shutil.move(ref, str(target_path))
                        else:
                            shutil.copy2(ref, str(target_path))
                    else:
                        # Copy direct from connected USB device (Windows Namespace Automation)
                        self.log(f"Drawing node payload info for: {name} directly from USB device...")
                        # We use Folder.CopyHere to extract virtual MTP items!
                        shell = win32com.client.Dispatch("Shell.Application")
                        target_namespace = shell.NameSpace(str(target_dir.resolve()))
                        target_namespace.CopyHere(ref)
                        time.sleep(0.5) # Allow background copy threads of COM space to finish

                    self.history[file_id] = {
                        "original_filename": name,
                        "transferred_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    }
                    copied += 1
                    self.log(f"Synchronized node: {name} -> {target_path}")
                except Exception as ex:
                    self.log(f"Error drawing block: {name}: {ex}", "ERROR")

            self.save_history()
            self._finalize_transfer(copied, skipped, "Completed Jaseci Node Walk.")

        except Exception as e:
            self.log(f"Jaseci walk panic error: {e}", "ERROR")
            self._finalize_transfer(0, 0, str(e))

    def _finalize_transfer(self, copied, skipped, reason):
        self.progress_val.set(100)
        self.status_text.set(reason)
        self.is_running = False
        self.transfer_btn.config(state=tk.NORMAL)
        self.stop_btn.config(state=tk.DISABLED)
        messagebox.showinfo("Jaseci Graph walk complete", f"Engine Sync Summary:\n\n- Copied/Written: {copied}\n- Bypassed (Duplicates): {skipped}")

    def request_stop(self):
        self.stop_requested = True
        self.log("Interrupt code issued.", "WARNING")


if __name__ == "__main__":
    app_root = tk.Tk()
    app = AudioTransferApp(app_root)
    app_root.mainloop()
