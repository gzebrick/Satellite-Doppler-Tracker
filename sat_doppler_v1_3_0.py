import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import threading
import time
import math
import os
import sys
import json
import gzip
import urllib.request
import urllib.parse
import pythoncom
import win32com.client
from skyfield.api import load, wgs84, EarthSatellite

# App Metadata & Constants
APP_NAME = "Satellite Doppler Tracker -> OmniRig"
APP_VERSION = "v1.3.0"
C_KM_S = 299792.458  # Speed of light in km/s
GROUP_CACHE_TTL_SEC = 7500  # Respect CelesTrak's 2-hour update cycle

# Resolve base directory safely for both .py scripts and PyInstaller .exe builds
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))

CACHE_DIR = os.path.join(APP_DIR, "tle_cache")
CONFIG_FILE = os.path.join(APP_DIR, "sat_doppler_config.json")

os.makedirs(CACHE_DIR, exist_ok=True)

# Built-in Satellite Presets: Display Name -> {norad, freqs}
BUILTIN_SATELLITES = {
    "ISS (ZARYA) - NORAD 25544": {
        "norad": "25544",
        "freqs": {
            "145.800 MHz - ISS Voice / SSTV Downlink (FM)": 145_800_000,
            "145.825 MHz - ISS APRS / Packet Downlink (FM)": 145_825_000,
            "437.800 MHz - ISS Cross-Band Repeater Downlink (FM)": 437_800_000,
        },
    },
    "SO-50 (SaudiSat-1C) - NORAD 27607": {
        "norad": "27607",
        "freqs": {
            "436.795 MHz - SO-50 FM Voice Downlink": 436_795_000,
        },
    },
    "AO-91 (RadFxSat) - NORAD 43017": {
        "norad": "43017",
        "freqs": {
            "145.960 MHz - AO-91 FM Voice Downlink": 145_960_000,
        },
    },
    "PO-101 (Diwata-2B) - NORAD 43678": {
        "norad": "43678",
        "freqs": {
            "145.900 MHz - PO-101 FM Voice Downlink": 145_900_000,
        },
    },
    "LilacSat-2 (CAS-3H) - NORAD 40908": {
        "norad": "40908",
        "freqs": {
            "437.200 MHz - LilacSat-2 FM Voice Downlink": 437_200_000,
        },
    },
    "NOAA-19 (APT Weather) - NORAD 33591": {
        "norad": "33591",
        "freqs": {
            "137.100 MHz - NOAA-19 APT Downlink": 137_100_000,
        },
    },
}

CUSTOM_SAT_KEY = "Custom Satellite (Enter 5 or 6-digit NORAD ID)"

RADIO_PROFILES = [
    "Yaesu FT-991 / FT-991A",
    "Kenwood TS-890S / TS-2000",
    "Icom IC-9700 / IC-705",
    "Generic OmniRig Transceiver",
]

DEFAULT_CONFIG = {
    "lat": "36.1627",
    "lon": "-86.7816",
    "alt": "180",
    "radio": RADIO_PROFILES[0],
    "rig": "Rig 2",
    "satellite": list(BUILTIN_SATELLITES.keys())[0],
    "custom_norad": "100478",
    "freq_label": "145.800 MHz - ISS Voice / SSTV Downlink (FM)",
    "custom_freq_mhz": "145.800000",
    "favorites": [],
}

ALPHA5_MAP = "0123456789ABCDEFGHJKLMNPQRSTUVWXYZ"


def norad_to_alpha5(norad_int):
    """Convert a 5 or 6-digit integer NORAD ID (0..339999) to a 5-char TLE catalog string."""
    if 0 <= norad_int <= 99999:
        return f"{norad_int:05d}"
    if 100000 <= norad_int <= 339999:
        prefix = ALPHA5_MAP[norad_int // 10000]
        return f"{prefix}{norad_int % 10000:04d}"
    return str(norad_int)


def alpha5_to_norad_int(cat_str):
    """Convert a 5-char Alpha-5 or numeric TLE catalog string to integer NORAD ID."""
    s = cat_str.strip().upper()
    if not s:
        return None
    if s.isdigit():
        return int(s)
    if len(s) == 5 and s[0] in ALPHA5_MAP and s[1:].isdigit():
        return ALPHA5_MAP.index(s[0]) * 10000 + int(s[1:])
    return None


def normalize_norad_input(raw_str):
    """Accept 5/6-digit numeric or 5-char Alpha-5 and return clean numeric NORAD string."""
    s = str(raw_str).strip().upper()
    if s.isdigit():
        val = int(s)
        return str(val) if val > 0 else ""
    parsed = alpha5_to_norad_int(s)
    return str(parsed) if (parsed is not None and parsed > 0) else ""


class MultiLinePasteDialog(tk.Toplevel):
    """Multi-line text dialog so Windows clipboard newlines are never truncated."""

    def __init__(self, parent, title, prompt):
        super().__init__(parent)
        self.title(title)
        self.geometry("560x320")
        self.resizable(True, True)
        self.transient(parent)
        self.grab_set()
        self.result = None

        ttk.Label(self, text=prompt, wraplength=530).pack(anchor="w", padx=10, pady=(10, 5))

        text_frame = ttk.Frame(self)
        text_frame.pack(fill="both", expand=True, padx=10, pady=5)

        scrollbar = ttk.Scrollbar(text_frame)
        scrollbar.pack(side="right", fill="y")

        self.text_box = tk.Text(
            text_frame,
            wrap="none",
            font=("Consolas", 9),
            yscrollcommand=scrollbar.set,
            height=12,
        )
        self.text_box.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.text_box.yview)

        try:
            clip = parent.clipboard_get()
            if clip and any(tok in clip for tok in ("1 ", "2 ", "NORAD_CAT_ID", "norad_cat_id", "tle1")):
                self.text_box.insert("1.0", clip.strip())
        except tk.TclError:
            pass

        btn_row = ttk.Frame(self)
        btn_row.pack(fill="x", padx=10, pady=(5, 10))

        ttk.Button(btn_row, text="Paste from Clipboard", command=self.paste_clipboard).pack(side="left")
        ttk.Button(btn_row, text="Clear", command=lambda: self.text_box.delete("1.0", "end")).pack(side="left", padx=5)
        ttk.Button(btn_row, text="Cancel", command=self.destroy).pack(side="right")
        ttk.Button(btn_row, text="Load Elements", command=self.submit).pack(side="right", padx=5)

        self.text_box.focus_set()
        self.wait_window(self)

    def paste_clipboard(self):
        try:
            clip = self.clipboard_get()
            self.text_box.delete("1.0", "end")
            self.text_box.insert("1.0", clip.strip())
        except tk.TclError:
            messagebox.showwarning("Clipboard Empty", "No text found on the clipboard.", parent=self)

    def submit(self):
        self.result = self.text_box.get("1.0", "end").strip()
        self.destroy()


class FavoritesManagerDialog(tk.Toplevel):
    """Dialog to add, edit, reorder, or delete favorite satellites."""

    def __init__(self, parent, favorites):
        super().__init__(parent)
        self.title("Manage Favorite Satellites")
        self.geometry("620x420")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        # Work on a deep copy until user clicks Save & Close
        self.favorites = [dict(item) for item in favorites]
        self.result = None
        self.selected_idx = None

        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill="both", expand=True)

        # Left side: Listbox + Up/Down/Delete buttons
        left_frame = ttk.LabelFrame(main_frame, text="Saved Favorites")
        left_frame.pack(side="left", fill="both", expand=True, padx=(0, 8))

        list_container = ttk.Frame(left_frame)
        list_container.pack(fill="both", expand=True, padx=6, pady=6)

        sb = ttk.Scrollbar(list_container)
        sb.pack(side="right", fill="y")

        self.listbox = tk.Listbox(list_container, yscrollcommand=sb.set, exportselection=False, font=("Consolas", 9))
        self.listbox.pack(side="left", fill="both", expand=True)
        sb.config(command=self.listbox.yview)
        self.listbox.bind("<<ListboxSelect>>", self.on_select)

        order_row = ttk.Frame(left_frame)
        order_row.pack(fill="x", padx=6, pady=(0, 6))
        ttk.Button(order_row, text="Move Up", width=10, command=lambda: self.move_item(-1)).pack(side="left")
        ttk.Button(order_row, text="Move Down", width=10, command=lambda: self.move_item(1)).pack(side="left", padx=4)
        ttk.Button(order_row, text="Delete", width=9, command=self.delete_item).pack(side="right")

        # Right side: Edit / Add Form
        right_frame = ttk.LabelFrame(main_frame, text="Add / Edit Details")
        right_frame.pack(side="right", fill="y")

        ttk.Label(right_frame, text="Satellite Name:").pack(anchor="w", padx=8, pady=(8, 2))
        self.name_var = tk.StringVar()
        ttk.Entry(right_frame, textvariable=self.name_var, width=30).pack(padx=8, pady=(0, 8))

        ttk.Label(right_frame, text="NORAD ID (5/6-digit or Alpha-5):").pack(anchor="w", padx=8, pady=(2, 2))
        self.norad_var = tk.StringVar()
        ttk.Entry(right_frame, textvariable=self.norad_var, width=30).pack(padx=8, pady=(0, 8))

        ttk.Label(right_frame, text="Downlink Frequency (MHz):").pack(anchor="w", padx=8, pady=(2, 2))
        self.freq_var = tk.StringVar()
        ttk.Entry(right_frame, textvariable=self.freq_var, width=30).pack(padx=8, pady=(0, 8))

        ttk.Label(right_frame, text="Label / Mode Note (optional):").pack(anchor="w", padx=8, pady=(2, 2))
        self.note_var = tk.StringVar()
        ttk.Entry(right_frame, textvariable=self.note_var, width=30).pack(padx=8, pady=(0, 12))

        form_btns = ttk.Frame(right_frame)
        form_btns.pack(fill="x", padx=8, pady=4)
        ttk.Button(form_btns, text="Update Selected", command=self.update_selected).pack(fill="x", pady=2)
        ttk.Button(form_btns, text="Add as New Favorite", command=self.add_new).pack(fill="x", pady=2)
        ttk.Button(form_btns, text="Clear Form", command=self.clear_form).pack(fill="x", pady=2)

        # Bottom action bar
        bottom_bar = ttk.Frame(self, padding=(10, 0, 10, 10))
        bottom_bar.pack(fill="x")
        ttk.Button(bottom_bar, text="Cancel", command=self.destroy).pack(side="right")
        ttk.Button(bottom_bar, text="Save & Close", command=self.save_and_close).pack(side="right", padx=6)

        self.refresh_list()
        if self.favorites:
            self.listbox.selection_set(0)
            self.on_select()

        self.wait_window(self)

    def refresh_list(self, select_idx=None):
        self.listbox.delete(0, "end")
        for fav in self.favorites:
            mhz = fav["freq_hz"] / 1_000_000.0
            self.listbox.insert("end", f"{fav['name']} ({fav['norad']}) - {mhz:.3f} MHz")
        if select_idx is not None and 0 <= select_idx < len(self.favorites):
            self.listbox.selection_set(select_idx)
            self.listbox.see(select_idx)
            self.on_select()

    def on_select(self, _event=None):
        sel = self.listbox.curselection()
        if not sel:
            self.selected_idx = None
            return
        idx = sel[0]
        self.selected_idx = idx
        fav = self.favorites[idx]
        self.name_var.set(fav.get("name", ""))
        self.norad_var.set(fav.get("norad", ""))
        self.freq_var.set(f"{fav.get('freq_hz', 145_800_000) / 1_000_000:.6f}")
        self.note_var.set(fav.get("note", ""))

    def clear_form(self):
        self.listbox.selection_clear(0, "end")
        self.selected_idx = None
        self.name_var.set("")
        self.norad_var.set("")
        self.freq_var.set("")
        self.note_var.set("")

    def validate_fields(self):
        name = self.name_var.get().strip()
        if not name:
            messagebox.showerror("Missing Name", "Please enter a name for the satellite.", parent=self)
            return None

        norad = normalize_norad_input(self.norad_var.get())
        if not norad:
            messagebox.showerror("Invalid NORAD ID", "Enter a valid 5-digit, 6-digit, or Alpha-5 NORAD ID.", parent=self)
            return None

        try:
            mhz = float(self.freq_var.get().strip())
            if mhz <= 0:
                raise ValueError
            freq_hz = int(round(mhz * 1_000_000))
        except ValueError:
            messagebox.showerror("Invalid Frequency", "Enter a valid downlink frequency in MHz (e.g. 437.800).", parent=self)
            return None

        note = self.note_var.get().strip() or "Favorite Downlink"
        return {
            "name": name,
            "norad": norad,
            "freq_hz": freq_hz,
            "note": note,
        }

    def update_selected(self):
        if self.selected_idx is None:
            messagebox.showinfo("No Selection", "Select a favorite on the left to update, or click 'Add as New Favorite'.", parent=self)
            return
        entry = self.validate_fields()
        if entry is None:
            return
        self.favorites[self.selected_idx] = entry
        self.refresh_list(self.selected_idx)

    def add_new(self):
        entry = self.validate_fields()
        if entry is None:
            return
        self.favorites.append(entry)
        self.refresh_list(len(self.favorites) - 1)

    def delete_item(self):
        if self.selected_idx is None:
            return
        idx = self.selected_idx
        del self.favorites[idx]
        self.clear_form()
        next_idx = min(idx, len(self.favorites) - 1) if self.favorites else None
        self.refresh_list(next_idx)

    def move_item(self, direction):
        if self.selected_idx is None:
            return
        idx = self.selected_idx
        new_idx = idx + direction
        if 0 <= new_idx < len(self.favorites):
            self.favorites[idx], self.favorites[new_idx] = self.favorites[new_idx], self.favorites[idx]
            self.refresh_list(new_idx)

    def save_and_close(self):
        self.result = self.favorites
        self.destroy()


class SatDopplerApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_NAME} ({APP_VERSION})")
        self.root.geometry("560x585")
        self.root.resizable(False, False)

        self.tracking = False
        self.satellite = None
        self.loaded_sat_name = ""
        self.ts = load.timescale()
        self.last_sent_freq = 0
        self.fetch_token = 0

        self.satellites_map = {}
        self.config = self.load_config()
        self.rebuild_satellites_map()

        if self.config.get("satellite") not in self.satellites_map:
            self.config["satellite"] = list(self.satellites_map.keys())[0]

        self.build_ui()

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.on_satellite_changed(initial=True)
        self.probe_omnirig_status()

    def load_config(self):
        cfg = DEFAULT_CONFIG.copy()
        cfg["favorites"] = []
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    saved = json.load(f)
                if isinstance(saved, dict):
                    cfg.update(saved)
            except Exception:
                pass
        if not isinstance(cfg.get("favorites"), list):
            cfg["favorites"] = []
        if cfg.get("radio") not in RADIO_PROFILES:
            cfg["radio"] = DEFAULT_CONFIG["radio"]
        if cfg.get("rig") not in ("Rig 1", "Rig 2"):
            cfg["rig"] = DEFAULT_CONFIG["rig"]
        return cfg

    def rebuild_satellites_map(self):
        """Combine user Favorites (top), Built-in Presets, and Custom Satellite."""
        combined = {}
        used_keys = set()

        for fav in self.config.get("favorites", []):
            if not isinstance(fav, dict):
                continue
            name = str(fav.get("name", "Favorite")).strip()
            norad = normalize_norad_input(fav.get("norad", ""))
            try:
                freq_hz = int(fav.get("freq_hz", 145_800_000))
            except (ValueError, TypeError):
                freq_hz = 145_800_000
            note = str(fav.get("note", "Favorite Downlink")).strip()

            if not norad or freq_hz <= 0:
                continue

            base_key = f"★ {name} - NORAD {norad}"
            disp_key = base_key
            suffix = 2
            while disp_key in used_keys:
                disp_key = f"{base_key} ({suffix})"
                suffix += 1
            used_keys.add(disp_key)

            mhz_str = f"{freq_hz / 1_000_000:.3f} MHz - {note}"
            combined[disp_key] = {
                "norad": norad,
                "is_favorite": True,
                "fav_record": fav,
                "freqs": {
                    mhz_str: freq_hz,
                },
            }

        for k, v in BUILTIN_SATELLITES.items():
            combined[k] = v

        combined[CUSTOM_SAT_KEY] = {
            "norad": self.config.get("custom_norad", "100478"),
            "freqs": {
                "Custom Frequency (MHz)": 435_175_000,
            },
        }
        self.satellites_map = combined

    def save_config(self):
        data = {
            "lat": self.lat_var.get().strip(),
            "lon": self.lon_var.get().strip(),
            "alt": self.alt_var.get().strip(),
            "radio": self.radio_var.get(),
            "rig": self.rig_var.get(),
            "satellite": self.sat_choice.get(),
            "custom_norad": self.custom_norad_var.get().strip(),
            "freq_label": self.freq_choice.get(),
            "custom_freq_mhz": self.custom_freq_var.get().strip(),
            "favorites": self.config.get("favorites", []),
        }
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=4)
        except Exception:
            pass

    def on_close(self):
        self.tracking = False
        self.save_config()
        self.root.destroy()

    def build_ui(self):
        pad = {"padx": 10, "pady": 5}

        # 1. Ground Station Coordinates
        loc_frame = ttk.LabelFrame(self.root, text="Ground Station Coordinates")
        loc_frame.pack(fill="x", **pad)

        ttk.Label(loc_frame, text="Latitude (°N):").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        self.lat_var = tk.StringVar(value=self.config["lat"])
        ttk.Entry(loc_frame, textvariable=self.lat_var, width=12).grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(loc_frame, text="Longitude (°E, neg for W):").grid(row=0, column=2, padx=5, pady=5, sticky="e")
        self.lon_var = tk.StringVar(value=self.config["lon"])
        ttk.Entry(loc_frame, textvariable=self.lon_var, width=12).grid(row=0, column=3, padx=5, pady=5)

        ttk.Label(loc_frame, text="Elevation (m):").grid(row=1, column=0, padx=5, pady=5, sticky="e")
        self.alt_var = tk.StringVar(value=self.config["alt"])
        ttk.Entry(loc_frame, textvariable=self.alt_var, width=12).grid(row=1, column=1, padx=5, pady=5)

        # 2. Radio & OmniRig Selection
        radio_frame = ttk.LabelFrame(self.root, text="Radio & OmniRig Configuration")
        radio_frame.pack(fill="x", **pad)

        ttk.Label(radio_frame, text="Radio Profile:").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        self.radio_var = tk.StringVar(value=self.config["radio"])
        radio_cb = ttk.Combobox(radio_frame, textvariable=self.radio_var, values=RADIO_PROFILES, state="readonly", width=28)
        radio_cb.grid(row=0, column=1, padx=5, pady=5, sticky="w")
        radio_cb.bind("<<ComboboxSelected>>", lambda _e: self.on_radio_changed())

        ttk.Label(radio_frame, text="OmniRig Slot:").grid(row=0, column=2, padx=5, pady=5, sticky="e")
        self.rig_var = tk.StringVar(value=self.config["rig"])
        rig_cb = ttk.Combobox(radio_frame, textvariable=self.rig_var, values=["Rig 1", "Rig 2"], state="readonly", width=8)
        rig_cb.grid(row=0, column=3, padx=5, pady=5, sticky="w")
        rig_cb.bind("<<ComboboxSelected>>", lambda _e: self.on_radio_changed())

        self.omnirig_info_var = tk.StringVar(value="OmniRig Detected Rig: Checking...")
        ttk.Label(radio_frame, textvariable=self.omnirig_info_var, foreground="#444444").grid(
            row=1, column=0, columnspan=4, padx=6, pady=(0, 5), sticky="w"
        )

        # 3. Satellite & Frequency Selection + Favorites Controls
        sat_frame = ttk.LabelFrame(self.root, text="Satellite, Favorites & Downlink Frequency")
        sat_frame.pack(fill="x", **pad)

        ttk.Label(sat_frame, text="Satellite:").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        self.sat_choice = tk.StringVar(value=self.config["satellite"])
        self.sat_cb = ttk.Combobox(
            sat_frame,
            textvariable=self.sat_choice,
            values=list(self.satellites_map.keys()),
            state="readonly",
            width=40,
        )
        self.sat_cb.grid(row=0, column=1, padx=5, pady=5, sticky="w")
        self.sat_cb.bind("<<ComboboxSelected>>", lambda _e: self.on_satellite_changed())

        ttk.Label(sat_frame, text="NORAD:").grid(row=0, column=2, padx=3, pady=5, sticky="e")
        self.custom_norad_var = tk.StringVar(value=self.config["custom_norad"])
        self.norad_entry = ttk.Entry(sat_frame, textvariable=self.custom_norad_var, width=9)
        self.norad_entry.grid(row=0, column=3, padx=5, pady=5, sticky="w")
        self.norad_entry.bind("<Return>", lambda _e: self.fetch_tle_async(force_refresh=True))

        ttk.Label(sat_frame, text="Downlink:").grid(row=1, column=0, padx=5, pady=5, sticky="e")
        self.freq_choice = tk.StringVar(value=self.config["freq_label"])
        self.freq_cb = ttk.Combobox(sat_frame, textvariable=self.freq_choice, state="readonly", width=54)
        self.freq_cb.grid(row=1, column=1, columnspan=3, padx=5, pady=5, sticky="w")
        self.freq_cb.bind("<<ComboboxSelected>>", lambda _e: self.on_freq_changed())

        ttk.Label(sat_frame, text="Custom (MHz):").grid(row=2, column=0, padx=5, pady=5, sticky="e")
        self.custom_freq_var = tk.StringVar(value=self.config["custom_freq_mhz"])
        self.custom_freq_entry = ttk.Entry(sat_frame, textvariable=self.custom_freq_var, width=16)
        self.custom_freq_entry.grid(row=2, column=1, padx=5, pady=5, sticky="w")

        fav_btn_row = ttk.Frame(sat_frame)
        fav_btn_row.grid(row=2, column=1, columnspan=3, padx=5, pady=5, sticky="e")
        ttk.Button(fav_btn_row, text="Save Favorite", command=self.save_current_as_favorite).pack(side="left", padx=3)
        ttk.Button(fav_btn_row, text="Edit Favorites", command=self.open_favorites_manager).pack(side="left", padx=3)

        # 4. Telemetry & Doppler Display Frame
        data_frame = ttk.LabelFrame(self.root, text="Live Orbital & Doppler Telemetry")
        data_frame.pack(fill="x", **pad)

        self.tle_status_var = tk.StringVar(value="Orbital Data Status: Initializing...")
        ttk.Label(data_frame, textvariable=self.tle_status_var, foreground="blue", wraplength=520).pack(anchor="w", padx=8, pady=2)

        self.az_el_var = tk.StringVar(value="Azimuth: ---°   |   Elevation: ---°")
        ttk.Label(data_frame, textvariable=self.az_el_var, font=("Consolas", 10)).pack(anchor="w", padx=8, pady=2)

        self.range_rate_var = tk.StringVar(value="Range: ---- km  |   Range Rate: --- km/s")
        ttk.Label(data_frame, textvariable=self.range_rate_var, font=("Consolas", 10)).pack(anchor="w", padx=8, pady=2)

        self.doppler_var = tk.StringVar(value="Doppler Shift: 0 Hz")
        ttk.Label(data_frame, textvariable=self.doppler_var, font=("Consolas", 11, "bold")).pack(anchor="w", padx=8, pady=4)

        self.rig_freq_var = tk.StringVar(value="VFO-A Target: ---.---.--- Hz")
        ttk.Label(data_frame, textvariable=self.rig_freq_var, font=("Consolas", 11, "bold"), foreground="darkgreen").pack(anchor="w", padx=8, pady=4)

        # 5. Controls & Version Footer
        btn_frame = ttk.Frame(self.root)
        btn_frame.pack(fill="x", **pad)

        self.toggle_btn = ttk.Button(btn_frame, text="Start OmniRig Tracking", command=self.toggle_tracking)
        self.toggle_btn.pack(side="left", expand=True, fill="x", padx=5)

        ttk.Button(btn_frame, text="Refresh Elements", command=lambda: self.fetch_tle_async(force_refresh=True)).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Paste TLE / OMM", command=self.manual_tle_dialog).pack(side="right", padx=5)

        footer = ttk.Label(self.root, text=f"{APP_NAME}  |  Version {APP_VERSION}", foreground="gray")
        footer.pack(side="bottom", pady=(0, 6))

    def save_current_as_favorite(self):
        norad = normalize_norad_input(self.get_active_norad())
        if not norad:
            messagebox.showerror("Invalid NORAD ID", "Enter a valid numeric or Alpha-5 NORAD ID first.")
            return

        try:
            freq_hz = self.get_base_freq_hz()
            if freq_hz <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Invalid Frequency", "Enter a valid downlink frequency in MHz first.")
            return

        sat_key = self.sat_choice.get()
        if sat_key == CUSTOM_SAT_KEY:
            suggested_name = self.loaded_sat_name or f"SAT-{norad}"
        elif sat_key.startswith("★ "):
            suggested_name = self.satellites_map[sat_key]["fav_record"]["name"]
        else:
            suggested_name = sat_key.split(" - NORAD")[0].strip()

        fav_name = simpledialog.askstring(
            "Save Favorite Satellite",
            f"Enter a display name for NORAD {norad} ({freq_hz / 1_000_000:.3f} MHz):",
            initialvalue=suggested_name,
            parent=self.root,
        )
        if not fav_name or not fav_name.strip():
            return

        fav_name = fav_name.strip()
        selected_freq_label = self.freq_choice.get()
        note = (
            selected_freq_label.split(" - ", 1)[1]
            if " - " in selected_freq_label
            else "Favorite Downlink"
        )

        new_entry = {
            "name": fav_name,
            "norad": norad,
            "freq_hz": freq_hz,
            "note": note,
        }

        favs = self.config.setdefault("favorites", [])
        # Update in place if exact same name + NORAD already exists, otherwise append
        replaced = False
        for i, existing in enumerate(favs):
            if existing.get("name", "").lower() == fav_name.lower() and existing.get("norad") == norad:
                favs[i] = new_entry
                replaced = True
                break
        if not replaced:
            favs.append(new_entry)

        self.rebuild_satellites_map()
        self.sat_cb["values"] = list(self.satellites_map.keys())

        # Select the newly saved favorite
        for k, v in self.satellites_map.items():
            if v.get("fav_record") == new_entry:
                self.sat_choice.set(k)
                break

        self.on_satellite_changed(initial=False)
        self.save_config()

    def open_favorites_manager(self):
        current_key = self.sat_choice.get()
        dlg = FavoritesManagerDialog(self.root, self.config.get("favorites", []))
        if dlg.result is None:
            return

        self.config["favorites"] = dlg.result
        self.rebuild_satellites_map()
        keys = list(self.satellites_map.keys())
        self.sat_cb["values"] = keys

        if current_key in self.satellites_map:
            self.sat_choice.set(current_key)
        else:
            self.sat_choice.set(keys[0])
            self.on_satellite_changed(initial=False)

        self.save_config()

    def get_active_norad(self):
        sat_key = self.sat_choice.get()
        if sat_key == CUSTOM_SAT_KEY:
            return normalize_norad_input(self.custom_norad_var.get()) or "0"
        return self.satellites_map[sat_key]["norad"]

    def get_base_freq_hz(self):
        sat_key = self.sat_choice.get()
        freqs = self.satellites_map[sat_key]["freqs"]
        selected = self.freq_choice.get()
        if selected == "Custom Frequency (MHz)":
            return int(round(float(self.custom_freq_var.get()) * 1_000_000))
        return freqs[selected]

    def on_radio_changed(self):
        self.save_config()
        self.probe_omnirig_status()

    def probe_omnirig_status(self):
        def worker():
            pythoncom.CoInitialize()
            try:
                omnirig = win32com.client.Dispatch("Omnirig.OmnirigX")
                rig = omnirig.Rig1 if self.rig_var.get() == "Rig 1" else omnirig.Rig2
                rig_type = getattr(rig, "RigType", "Unknown") or "None Configured"
                status = getattr(rig, "StatusStr", "Ready")
                self.root.after(
                    0,
                    lambda: self.omnirig_info_var.set(
                        f"OmniRig {self.rig_var.get()} Active Type: {rig_type} ({status})"
                    ),
                )
            except Exception:
                self.root.after(
                    0,
                    lambda: self.omnirig_info_var.set(
                        f"OmniRig {self.rig_var.get()}: Not connected yet (will connect on Start)"
                    ),
                )
            finally:
                pythoncom.CoUninitialize()

        threading.Thread(target=worker, daemon=True).start()

    def on_satellite_changed(self, initial=False):
        sat_key = self.sat_choice.get()
        is_custom_sat = (sat_key == CUSTOM_SAT_KEY)

        if is_custom_sat:
            self.norad_entry.config(state="normal")
            if not initial:
                self.custom_norad_var.set(self.config.get("custom_norad", "100478"))
        else:
            self.custom_norad_var.set(self.satellites_map[sat_key]["norad"])
            self.norad_entry.config(state="disabled")

        freq_options = list(self.satellites_map[sat_key]["freqs"].keys())
        if "Custom Frequency (MHz)" not in freq_options:
            freq_options.append("Custom Frequency (MHz)")

        self.freq_cb["values"] = freq_options
        if not initial or self.freq_choice.get() not in freq_options:
            self.freq_choice.set(freq_options[0])

        self.on_freq_changed(save=False)
        self.save_config()
        self.fetch_tle_async(force_refresh=False)

    def on_freq_changed(self, save=True):
        if self.freq_choice.get() == "Custom Frequency (MHz)":
            self.custom_freq_entry.config(state="normal")
        else:
            sat_key = self.sat_choice.get()
            hz = self.satellites_map[sat_key]["freqs"].get(self.freq_choice.get(), 145_800_000)
            self.custom_freq_var.set(f"{hz / 1_000_000:.6f}")
            self.custom_freq_entry.config(state="disabled")
        if save:
            self.save_config()

    def parse_tle_for_norad(self, text, norad_id=None):
        """Parse 2-line or 3-line TLE text (supports 5-digit, Alpha-5, and 6-digit IDs)."""
        target_int = int(norad_id) if (norad_id and str(norad_id).isdigit()) else None
        lines = [line.strip() for line in text.strip().splitlines() if line.strip()]

        for i in range(len(lines) - 1):
            l1, l2 = lines[i], lines[i + 1]
            if not (l1.startswith("1 ") and l2.startswith("2 ")):
                continue

            parts1 = l1.split()
            parts2 = l2.split()
            if len(parts1) < 2 or len(parts2) < 2:
                continue

            raw_cat1 = parts1[1][:-1] if parts1[1][-1].isalpha() else parts1[1]
            raw_cat2 = parts2[1]
            parsed_id = alpha5_to_norad_int(raw_cat2) or alpha5_to_norad_int(raw_cat1)
            if parsed_id is None:
                continue

            if target_int is not None and parsed_id != target_int:
                continue

            if parsed_id >= 100000 and raw_cat2.isdigit() and len(raw_cat2) == 6:
                a5 = norad_to_alpha5(parsed_id)
                l1 = l1.replace(f"1 {raw_cat2}", f"1 {a5}", 1)
                l2 = l2.replace(f"2 {raw_cat2}", f"2 {a5}", 1)

            name = lines[i - 1] if i > 0 and not lines[i - 1].startswith(("1 ", "2 ")) else f"NORAD {parsed_id}"
            try:
                sat = EarthSatellite(l1, l2, name, self.ts)
                if not math.isnan(sat.epoch.tt):
                    return sat, name, f"{name}\n{l1}\n{l2}", str(parsed_id)
            except Exception:
                continue

        return None, None, None, None

    def parse_omm_for_norad(self, text, norad_id=None):
        """Parse CelesTrak OMM JSON or SatNOGS TLE JSON (supports 5 & 6-digit NORAD IDs)."""
        try:
            payload = json.loads(text.strip())
        except Exception:
            return None, None, None, None

        if isinstance(payload, list):
            records = payload
        elif isinstance(payload, dict):
            if isinstance(payload.get("results"), list):
                records = payload["results"]
            elif isinstance(payload.get("data"), list):
                records = payload["data"]
            else:
                records = [payload]
        else:
            records = []

        target_id = int(norad_id) if (norad_id and str(norad_id).isdigit()) else None

        for rec in records:
            if not isinstance(rec, dict):
                continue
            raw_id = rec.get("NORAD_CAT_ID", rec.get("norad_cat_id", -1))
            try:
                rec_id = int(raw_id)
            except (ValueError, TypeError):
                continue

            if target_id is not None and rec_id != target_id:
                continue

            try:
                if "tle1" in rec and "tle2" in rec:
                    name = rec.get("tle0") or f"NORAD {rec_id}"
                    sat = EarthSatellite(rec["tle1"], rec["tle2"], name, self.ts)
                else:
                    sat = EarthSatellite.from_omm(self.ts, rec)
                    name = rec.get("OBJECT_NAME") or f"NORAD {rec_id}"

                if not math.isnan(sat.epoch.tt):
                    return sat, name, json.dumps([rec], indent=2), str(rec_id)
            except Exception:
                continue

        return None, None, None, None

    def get_cache_files(self, norad_id):
        return (
            os.path.join(CACHE_DIR, f"omm_{norad_id}.json"),
            os.path.join(CACHE_DIR, f"tle_{norad_id}.txt"),
        )

    def download_text(self, url, group_cache_name=None, force_refresh=False, timeout=15):
        cache_path = os.path.join(CACHE_DIR, group_cache_name) if group_cache_name else None
        if cache_path and not force_refresh and os.path.exists(cache_path):
            age = time.time() - os.path.getmtime(cache_path)
            if age < GROUP_CACHE_TTL_SEC:
                with open(cache_path, "r", encoding="utf-8", errors="ignore") as f:
                    return f.read(), True

        req = urllib.request.Request(
            url,
            headers={
                "User-Agent": f"SatDopplerTracker/{APP_VERSION} (Amateur Radio)",
                "Accept": "application/json, text/plain, */*",
                "Accept-Encoding": "gzip",
            },
        )
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read()
            if resp.headers.get("Content-Encoding", "").lower() == "gzip" or raw[:2] == b"\x1f\x8b":
                raw = gzip.decompress(raw)
            text = raw.decode("utf-8", errors="ignore")

        if cache_path and text.strip().startswith("["):
            try:
                with open(cache_path, "w", encoding="utf-8") as f:
                    f.write(text)
            except Exception:
                pass

        return text, False

    def manual_tle_dialog(self):
        norad_id = self.get_active_norad()
        is_custom_sat = (self.sat_choice.get() == CUSTOM_SAT_KEY)

        dlg = MultiLinePasteDialog(
            self.root,
            "Paste TLE or OMM JSON",
            f"Paste 2/3-line TLE or CelesTrak/SatNOGS JSON (target NORAD {norad_id}):",
        )
        raw = dlg.result
        if not raw:
            return

        # 1. Try matching the active NORAD ID first
        sat, name, clean_omm, matched_id = self.parse_omm_for_norad(raw, norad_id if norad_id.isdigit() else None)
        if sat is not None:
            omm_cache, _ = self.get_cache_files(matched_id)
            self.satellite = sat
            self.loaded_sat_name = name
            with open(omm_cache, "w", encoding="utf-8") as f:
                f.write(clean_omm)
            self.tle_status_var.set(f"OMM Loaded (Manual): {name} (Epoch: {sat.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})")
            return

        sat, name, clean_tle, matched_id = self.parse_tle_for_norad(raw, norad_id if norad_id.isdigit() else None)
        if sat is not None:
            _, tle_cache = self.get_cache_files(matched_id)
            self.satellite = sat
            self.loaded_sat_name = name
            with open(tle_cache, "w", encoding="utf-8") as f:
                f.write(clean_tle)
            self.tle_status_var.set(f"TLE Loaded (Manual): {name} (Epoch: {sat.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})")
            return

        # 2. If Custom Satellite is selected and pasted text has a different valid satellite, auto-adopt its NORAD ID
        if is_custom_sat:
            sat, name, clean_omm, matched_id = self.parse_omm_for_norad(raw, None)
            if sat is not None:
                self.custom_norad_var.set(matched_id)
                self.save_config()
                omm_cache, _ = self.get_cache_files(matched_id)
                self.satellite = sat
                self.loaded_sat_name = name
                with open(omm_cache, "w", encoding="utf-8") as f:
                    f.write(clean_omm)
                self.tle_status_var.set(
                    f"OMM Loaded (NORAD {matched_id}): {name} (Epoch: {sat.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})"
                )
                return

            sat, name, clean_tle, matched_id = self.parse_tle_for_norad(raw, None)
            if sat is not None:
                self.custom_norad_var.set(matched_id)
                self.save_config()
                _, tle_cache = self.get_cache_files(matched_id)
                self.satellite = sat
                self.loaded_sat_name = name
                with open(tle_cache, "w", encoding="utf-8") as f:
                    f.write(clean_tle)
                self.tle_status_var.set(
                    f"TLE Loaded (NORAD {matched_id}): {name} (Epoch: {sat.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})"
                )
                return

        messagebox.showerror(
            "Invalid Orbital Data",
            f"Could not parse valid TLE or OMM JSON for NORAD {norad_id}.\n\n"
            "Make sure you pasted either:\n"
            "• A complete 2-line or 3-line TLE (lines starting with '1 ' and '2 ')\n"
            "• Complete CelesTrak OMM JSON or SatNOGS TLE JSON.",
        )

    def fetch_tle_async(self, force_refresh=False):
        norad_id = self.get_active_norad()
        if not norad_id.isdigit() or int(norad_id) <= 0:
            self.tle_status_var.set("Orbital Data Error: NORAD ID must be numeric or Alpha-5.")
            return

        self.save_config()
        self.satellite = None
        self.loaded_sat_name = ""
        self.fetch_token += 1
        token = self.fetch_token
        self.tle_status_var.set(f"Orbital Data: Fetching NORAD {norad_id}...")

        is_six_digit = int(norad_id) >= 100000

        base_gp = "https://" + "celestrak.org" + "/NORAD/elements/gp.php?"
        amateur_url = base_gp + urllib.parse.urlencode({"GROUP": "amateur", "FORMAT": "json"})
        stations_url = base_gp + urllib.parse.urlencode({"GROUP": "stations", "FORMAT": "json"})
        last30_url = base_gp + urllib.parse.urlencode({"GROUP": "last-30-days", "FORMAT": "json"})
        active_url = base_gp + urllib.parse.urlencode({"GROUP": "active", "FORMAT": "json"})
        satnogs_url = "https://" + "db.satnogs.org" + "/api/tle/?" + urllib.parse.urlencode({"norad_cat_id": norad_id, "format": "json"})
        ariss_url = "https://" + "ariss.org" + "/iss.txt"
        amsat_url = "https://" + "amsat.org" + "/tle/dailytle.txt"

        sources = [
            ("CelesTrak Amateur JSON", "json", amateur_url, "group_amateur.json"),
        ]
        if norad_id == "25544":
            sources.insert(0, ("CelesTrak Stations JSON", "json", stations_url, "group_stations.json"))
            sources.append(("ARISS Live TLE", "tle", ariss_url, None))
            sources.append(("AMSAT Daily TLE", "tle", amsat_url, None))
        elif is_six_digit:
            sources.append(("CelesTrak Last-30d JSON", "json", last30_url, "group_last30.json"))
            sources.append(("CelesTrak Active JSON", "json", active_url, "group_active.json"))
            sources.append(("SatNOGS DB API", "json", satnogs_url, None))
        else:
            sources.append(("AMSAT Daily TLE", "tle", amsat_url, None))
            sources.append(("SatNOGS DB API", "json", satnogs_url, None))

        def worker():
            errors = []
            celestrak_timed_out = False
            omm_cache, tle_cache = self.get_cache_files(norad_id)

            for label, fmt, url, grp_cache in sources:
                if token != self.fetch_token:
                    return
                if celestrak_timed_out and "celestrak.org" in url:
                    continue
                try:
                    self.root.after(0, lambda l=label: self.tle_status_var.set(f"Checking {l} for NORAD {norad_id}..."))
                    safe_force = False if grp_cache else force_refresh
                    text, from_grp_cache = self.download_text(url, grp_cache, force_refresh=safe_force, timeout=15)

                    if fmt == "json":
                        sat, name, clean_data, _ = self.parse_omm_for_norad(text, norad_id)
                        cache_target = omm_cache
                    else:
                        sat, name, clean_data, _ = self.parse_tle_for_norad(text, norad_id)
                        cache_target = tle_cache

                    if sat is not None and token == self.fetch_token:
                        self.satellite = sat
                        self.loaded_sat_name = name
                        with open(cache_target, "w", encoding="utf-8") as f:
                            f.write(clean_data)
                        tag = f"{label} - Cached" if from_grp_cache else label
                        self.root.after(
                            0,
                            lambda n=name, t=tag, s=sat: self.tle_status_var.set(
                                f"Loaded ({t}): {n} (Epoch: {s.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})"
                            ),
                        )
                        return
                    else:
                        errors.append(f"{label}: NORAD {norad_id} not in feed")
                except Exception as e:
                    err_str = str(e)
                    if "celestrak.org" in url and "timed out" in err_str.lower():
                        celestrak_timed_out = True
                        errors.append("CelesTrak: IP rate-limited/timed out (wait 2h or switch IP)")
                    else:
                        errors.append(f"{label}: {err_str}")
                    continue

            # Fallback to local single-satellite OMM JSON or TLE cache
            for cache_path, parser in ((omm_cache, self.parse_omm_for_norad), (tle_cache, self.parse_tle_for_norad)):
                if os.path.exists(cache_path) and token == self.fetch_token:
                    try:
                        with open(cache_path, "r", encoding="utf-8") as f:
                            sat, name, _, _ = parser(f.read(), norad_id)
                        if sat is not None:
                            self.satellite = sat
                            self.loaded_sat_name = name
                            self.root.after(
                                0,
                                lambda n=name, s=sat: self.tle_status_var.set(
                                    f"Loaded (Local Cache): {n} (Epoch: {s.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})"
                                ),
                            )
                            return
                    except Exception:
                        pass

            if token == self.fetch_token:
                summary = " | ".join(errors[-2:])
                self.root.after(0, lambda err=summary: self.tle_status_var.set(f"Fetch Error -> {err}"))

        threading.Thread(target=worker, daemon=True).start()

    def toggle_tracking(self):
        if not self.tracking:
            if self.satellite is None:
                messagebox.showwarning("No Orbital Data", "Wait for orbital elements to load or click 'Paste TLE / OMM'.")
                return
            try:
                float(self.lat_var.get())
                float(self.lon_var.get())
                float(self.alt_var.get())
                base_hz = self.get_base_freq_hz()
                if base_hz <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("Invalid Input", "Check that Latitude, Longitude, Elevation, and Frequency are valid numbers.")
                return

            self.save_config()
            self.tracking = True
            self.last_sent_freq = 0
            self.toggle_btn.config(text="Stop OmniRig Tracking")
            threading.Thread(target=self.tracking_loop, daemon=True).start()
        else:
            self.tracking = False
            self.toggle_btn.config(text="Start OmniRig Tracking")

    def tracking_loop(self):
        pythoncom.CoInitialize()
        try:
            omnirig = win32com.client.Dispatch("Omnirig.OmnirigX")
            rig = omnirig.Rig1 if self.rig_var.get() == "Rig 1" else omnirig.Rig2

            rig_type = getattr(rig, "RigType", "Unknown") or "Unknown"
            radio_label = self.radio_var.get().split()[0]
            self.root.after(
                0,
                lambda: self.omnirig_info_var.set(
                    f"Connected: {self.radio_var.get()} via {self.rig_var.get()} ({rig_type})"
                ),
            )

            lat = float(self.lat_var.get())
            lon = float(self.lon_var.get())
            alt = float(self.alt_var.get())
            observer = wgs84.latlon(lat, lon, elevation_m=alt)

            while self.tracking:
                t = self.ts.now()
                difference = self.satellite - observer
                topocentric = difference.at(t)

                alt_deg, az_deg, distance = topocentric.altaz()
                _, _, _, _, _, range_rate = topocentric.frame_latlon_and_rates(observer)

                rr_km_s = range_rate.km_per_s
                if math.isnan(rr_km_s) or math.isnan(alt_deg.degrees):
                    raise ValueError("Orbital propagation returned NaN. Refresh or paste valid elements.")

                base_freq = self.get_base_freq_hz()
                doppler_hz = -base_freq * (rr_km_s / C_KM_S)
                corrected_freq = int(round((base_freq + doppler_hz) / 10.0) * 10)

                self.root.after(
                    0,
                    lambda az=az_deg.degrees, el=alt_deg.degrees, dist=distance.km, rr=rr_km_s, dop=doppler_hz, cf=corrected_freq: (
                        self.az_el_var.set(f"Azimuth: {az:6.1f}°  |   Elevation: {el:5.1f}°"),
                        self.range_rate_var.set(f"Range: {dist:6.1f} km |   Range Rate: {rr:+5.2f} km/s"),
                        self.doppler_var.set(f"Doppler Shift: {dop:+.0f} Hz"),
                        self.rig_freq_var.set(f"{radio_label} VFO-A Target: {cf:,} Hz"),
                    ),
                )

                if corrected_freq != self.last_sent_freq:
                    rig.FreqA = corrected_freq
                    self.last_sent_freq = corrected_freq

                pythoncom.PumpWaitingMessages()
                time.sleep(0.5)

        except Exception as e:
            self.root.after(0, lambda err=e: messagebox.showerror("Tracking Error", f"Stopped tracking:\n{err}"))
            self.tracking = False
            self.root.after(0, lambda: self.toggle_btn.config(text="Start OmniRig Tracking"))
        finally:
            pythoncom.CoUninitialize()


if __name__ == "__main__":
    root = tk.Tk()
    app = SatDopplerApp(root)
    root.mainloop()
