# gui.py
import base64
import json
import logging
import queue
import re
import sys
import threading
import tkinter as tk
import webbrowser
from dataclasses import dataclass, field
from datetime import datetime
from io import BytesIO
from pathlib import Path
from tkinter import colorchooser, filedialog, messagebox, ttk

from PIL import Image, ImageOps, ImageTk

import backend
import styles
from constants import (
    APP_VERSION,
    IMAGE_FORMATS,
    META_LOAD,
    META_SAVE,
    PAGE_NUMBER_POSITIONS,
    PDF_FONTS,
    POS_CENTER,
    ROTATION_MAP,
    SPLIT_CUSTOM,
    SPLIT_EVERY_N,
    SPLIT_SINGLE,
    STAMP_IMAGE,
    STAMP_POSITIONS,
    STAMP_TEXT,
    ToolNotFound,
)
from tooltips import TOOLTIP_TEXT
from ui_components import (
    CompressionGauge,
    CustomSlider,
    DropZone,
    FileSelector,
    ModernToggle,
    PositionSelector,
    ScrolledFrame,
    Tooltip,
)

logger = logging.getLogger(__name__)


IS_WINDOWS = sys.platform == "win32"
if IS_WINDOWS:
    try:
        import windnd
    except ImportError:
        logger.warning("windnd library not found. Drag and drop will be disabled.")
        IS_WINDOWS = False

COFFEE_ICON_B64 = "iVBORw0KGgoAAAANSUhEUgAAADAAAAAwCAYAAABXAvmHAAAACXBIWXMAAA7EAAAOxAGVKw4bAAAE6ElEQVRogdWZX2hcRRTGf67LstQYQgghlBBCjHkIWm0oQfNQi4oU8UGLiNQipcQHixQtIr74ICKCoYhIn6QPElsJUYtIUYs+VFGordSoaatpTaRqtCk2prba/On68J2be/fm7mZ2906jH1zu3NmZb87MnHPmnFnwh3qgxyM/ABmP3M8B5zzye0UDMInfBQKPA9wLzAJXPPEvwtcEbvfIXQRfgzQCLUCdJ/5FpD2BXntPA1ngvpT5vWO3vTcDBWCEq6RKaaAZGLNyHXAeTaJ/xSSqEOuBBaDNvp9HE5gCmlZKqEpwExJ40L7rgF+sbnepTv8lZIAjSOD7ra7fvueAzhWSqyKsQ8L+jlxpFjiNJjHgY8BrU+b7FYURdyN7+Bip0l3IyF9LeTwvaAL+RisPsAbtQAFFqP8LfABcRiqUs3IBD3bg65A5DswA8yiom7b62bQHyqbA0QR0If//JfAj8CfwRWycS8hGQHbxVwpjV4Um5B6HCf188NxjbXYRxkGrkGf6KNJ/DtnIILCFq2QbLcAeQn1eAEaBN4BngYcjgmwnVM8ea7/FvruBITSBBfvtAnKz3ibSSbjah9EOtJRpn4+Ut6MYKZfQrg3YAZww7hN4Cjv22gDPVNF3mFC1SiGDwo0C8EIl5K5eKHB/uQr6gIz3K+CggxzBDrVXwO+MM4SGegypRatDvzzlJ9yFdnUswn8AqdYGlCAlqd4irnEQAuQWAd4EtiLPAnKZR4GTwDhyk9PIRc5bmywyzkZgNXADMuQewkWYBt5GtnWF4kmfBR4H3nWUNREXUFwPinUeRS4w6kkqeeaQB3sdeBAtSGvk9xHk3Q4Y/xwKFJfAdQembJDrEn6rRzbShjxTI3A94SE5awvwB/AbMAGcQgdbFB1oQT4F7ojUP4GCwH3AI47yLsEoWomGagkc0ItWfzhW32D1o0mdXD3KKWvbVa10Duiw98+x+rKXY64T+NrevWVb1Ya19h6J1ffZ+2Qt5HeibdxfC8kyOGxjxHf5E6vfXAt5HrnSi/i5bVuNbGw8Vv80YYhR9jxwwaCRba2VKAE7jXuXfdcBr1jdRVJS3fWEJ3GaiVA08X8RxURT9n0e5depIdDTh1Lk3EbyQbcXt3ClIgTGfIZ0zoQmdAWzgAQeQHlDcwrcS9ABPImMuQC8Q22qlAHeN65JtBOpC54BNgGfURzzBOVXqW4S0fg/+lxGrrqvdFd3tCPBA/LTwEtGvgZtfQFtfSWudRVhgjQJ3ApsRBMKOAvAW9SQYrYSppDH0H9e8ZXuBn4inNymhDZRZNCdaRD7jxtHFDnkpoP84wjF6akzAp+/h/JXL83AexTv0gAKkfuA26w8QHHSsp/yuW8D4e7vrGYC31vnRsf2G4FDLNXp+HPI2rpgg/UZKteo1OoeRzFJP/Cyw2Af2tOODp6bCT3KWeBbdNE74cAVyPWYlRPD6OXQTeguh/AbRsfRB3xuY49Rw3mzjlBvF9DN2jbK3wdVi06k68EfJAVkA8uexMullHl0A/FUjOwHdA86YuUJlNDPUPoCN0+Y2LejXb4FBWpR7m+Q0e/D4Z9+15w4i4zqAaTjnSS7zFngH5TvBrcSOeT78yTb3LwJfRCd7kcdZQLcJxBHM7oW6QZuRCvaglxjvQkcTeovoauTc2inJpCn+w5lezNVysG/s35Qp+p2ynIAAAAASUVORK5CYII="


@dataclass
class GeneralSettings:
    dark_mode_enabled: tk.BooleanVar = field(
        default_factory=lambda: tk.BooleanVar(value=True)
    )
    logging_enabled: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    window_geometry: tk.StringVar = field(default_factory=tk.StringVar)


@dataclass
class OutputSettings:
    use_default_folder: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    default_folder: tk.StringVar = field(default_factory=tk.StringVar)
    prefix: tk.StringVar = field(default_factory=tk.StringVar)
    suffix: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value="_compressed")
    )
    add_date: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    add_time: tk.BooleanVar = field(default_factory=tk.BooleanVar)


@dataclass
class CompressSettings:
    files: list = field(default_factory=list)
    output_path: tk.StringVar = field(default_factory=tk.StringVar)
    compress_mode: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value="Compression")
    )
    dpi: tk.IntVar = field(default_factory=lambda: tk.IntVar(value=72))
    pdfa_dpi: tk.IntVar = field(default_factory=lambda: tk.IntVar(value=300))
    use_bicubic: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    safe_mode: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    downsample_threshold_enabled: tk.BooleanVar = field(
        default_factory=lambda: tk.BooleanVar(value=True)
    )
    detect_duplicate_images: tk.BooleanVar = field(
        default_factory=lambda: tk.BooleanVar(value=True)
    )
    quantize_colors: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    quantize_level: tk.IntVar = field(default_factory=lambda: tk.IntVar(value=4))
    convert_to_grayscale: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    convert_to_cmyk: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    darken_text: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    strip_metadata: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    remove_interactive: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    remove_open_action: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    fast_web_view: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    only_if_smaller: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    fast_mode: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    true_lossless: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    pdfa_compression: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    lossless_encoding: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    preserve_ocr: tk.BooleanVar = field(
        default_factory=lambda: tk.BooleanVar(value=True)
    )
    delete_original: tk.BooleanVar = field(default_factory=tk.BooleanVar)


@dataclass
class MergeSettings:
    files: list = field(default_factory=list)
    output_path: tk.StringVar = field(default_factory=tk.StringVar)


@dataclass
class SplitSettings:
    input_path: tk.StringVar = field(default_factory=tk.StringVar)
    output_dir: tk.StringVar = field(default_factory=tk.StringVar)
    mode: tk.StringVar = field(default_factory=lambda: tk.StringVar(value=SPLIT_SINGLE))
    value: tk.StringVar = field(default_factory=lambda: tk.StringVar(value="2"))


@dataclass
class RotateSettings:
    input_path: tk.StringVar = field(default_factory=tk.StringVar)
    output_path: tk.StringVar = field(default_factory=tk.StringVar)
    angle: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value=list(ROTATION_MAP.keys())[1])
    )


@dataclass
class DeleteSettings:
    input_path: tk.StringVar = field(default_factory=tk.StringVar)
    output_path: tk.StringVar = field(default_factory=tk.StringVar)
    page_range: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value="1, 3-5")
    )


@dataclass
class StampSettings:
    input_path: tk.StringVar = field(default_factory=tk.StringVar)
    output_path: tk.StringVar = field(default_factory=tk.StringVar)
    mode: tk.StringVar = field(default_factory=lambda: tk.StringVar(value=STAMP_IMAGE))
    image_path: tk.StringVar = field(default_factory=tk.StringVar)
    image_scale: tk.DoubleVar = field(default_factory=lambda: tk.DoubleVar(value=100.0))
    text: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value="CONFIDENTIAL")
    )
    font: tk.StringVar = field(default_factory=lambda: tk.StringVar(value=PDF_FONTS[0]))
    font_size: tk.StringVar = field(default_factory=lambda: tk.StringVar(value="48"))
    font_color: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value="#ff0000")
    )
    pos: tk.StringVar = field(default_factory=lambda: tk.StringVar(value=POS_CENTER))
    opacity: tk.DoubleVar = field(default_factory=lambda: tk.DoubleVar(value=0.5))
    on_top: tk.BooleanVar = field(default_factory=lambda: tk.BooleanVar(value=True))
    bates_enabled: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    bates_start: tk.StringVar = field(default_factory=lambda: tk.StringVar(value="1"))


@dataclass
class PageNumberSettings:
    input_path: tk.StringVar = field(default_factory=tk.StringVar)
    output_path: tk.StringVar = field(default_factory=tk.StringVar)
    mode: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value="Page X of Y")
    )
    custom_text: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value="%File")
    )
    page_range: tk.StringVar = field(default_factory=tk.StringVar)
    pos: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value="Bottom Center")
    )
    font: tk.StringVar = field(default_factory=lambda: tk.StringVar(value=PDF_FONTS[0]))
    font_size: tk.StringVar = field(default_factory=lambda: tk.StringVar(value="12"))
    font_color: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value="#000000")
    )


@dataclass
class MetadataSettings:
    input_path: tk.StringVar = field(default_factory=tk.StringVar)
    title: tk.StringVar = field(default_factory=tk.StringVar)
    author: tk.StringVar = field(default_factory=tk.StringVar)
    subject: tk.StringVar = field(default_factory=tk.StringVar)
    keywords: tk.StringVar = field(default_factory=tk.StringVar)


@dataclass
class ConvertSettings:
    input_path: tk.StringVar = field(default_factory=tk.StringVar)
    output_dir: tk.StringVar = field(default_factory=tk.StringVar)
    format: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value=IMAGE_FORMATS[0])
    )
    dpi: tk.StringVar = field(default_factory=lambda: tk.StringVar(value="300"))
    dpi_slider: tk.IntVar = field(default_factory=lambda: tk.IntVar(value=300))


@dataclass
class RepairSettings:
    input_path: tk.StringVar = field(default_factory=tk.StringVar)
    output_path: tk.StringVar = field(default_factory=tk.StringVar)


@dataclass
class TocSettings:
    input_path: tk.StringVar = field(default_factory=tk.StringVar)
    output_path: tk.StringVar = field(default_factory=tk.StringVar)
    title: tk.StringVar = field(
        default_factory=lambda: tk.StringVar(value="Table of Contents")
    )
    font: tk.StringVar = field(default_factory=lambda: tk.StringVar(value=PDF_FONTS[0]))
    font_size: tk.StringVar = field(default_factory=lambda: tk.StringVar(value="12"))
    dot_leaders: tk.BooleanVar = field(
        default_factory=lambda: tk.BooleanVar(value=True)
    )
    no_bookmark: tk.BooleanVar = field(default_factory=tk.BooleanVar)


@dataclass
class PasswordSettings:
    input_path: tk.StringVar = field(default_factory=tk.StringVar)
    output_path: tk.StringVar = field(default_factory=tk.StringVar)
    user_password: tk.StringVar = field(default_factory=tk.StringVar)
    owner_password: tk.StringVar = field(default_factory=tk.StringVar)
    decrypt_password: tk.StringVar = field(default_factory=tk.StringVar)
    show_passwords: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    allow_printing: tk.BooleanVar = field(
        default_factory=lambda: tk.BooleanVar(value=True)
    )
    allow_modification: tk.BooleanVar = field(default_factory=tk.BooleanVar)
    allow_copy_and_extract: tk.BooleanVar = field(
        default_factory=lambda: tk.BooleanVar(value=True)
    )
    allow_annotations_and_forms: tk.BooleanVar = field(
        default_factory=lambda: tk.BooleanVar(value=True)
    )


class GhostscriptGUI:
    def __init__(self, root):
        self.root = root
        self.root.title(f"MinimalPDF Compress v{APP_VERSION}")
        self.root.minsize(860, 640)
        self.settings_file = Path("settings.json")
        self.status = tk.StringVar(value="Ready")
        self.compress_progress_status = tk.StringVar()
        self.progress_var = tk.DoubleVar()
        self.overall_progress_var = tk.DoubleVar()
        self.compression_ratio_var = tk.DoubleVar(value=0.0)

        self.general_settings = GeneralSettings()
        self.output_settings = OutputSettings()
        self.compress_settings = CompressSettings()
        self.merge_settings = MergeSettings()
        self.split_settings = SplitSettings()
        self.rotate_settings = RotateSettings()
        self.delete_settings = DeleteSettings()
        self.stamp_settings = StampSettings()
        self.page_number_settings = PageNumberSettings()
        self.meta_settings = MetadataSettings()
        self.convert_settings = ConvertSettings()
        self.repair_settings = RepairSettings()
        self.toc_settings = TocSettings()
        self.password_settings = PasswordSettings()

        self.settings_groups = {
            "general": self.general_settings,
            "output": self.output_settings,
            "compress": self.compress_settings,
            "merge": self.merge_settings,
            "split": self.split_settings,
            "rotate": self.rotate_settings,
            "delete": self.delete_settings,
            "stamp": self.stamp_settings,
            "page_number": self.page_number_settings,
            "metadata": self.meta_settings,
            "convert": self.convert_settings,
            "repair": self.repair_settings,
            "toc": self.toc_settings,
            "password": self.password_settings,
        }

        self.palette = {}
        self.toggles = []
        self.gs_path, self.cpdf_path, self.ect_path = None, None, None
        self.active_process_button = None
        self.tab_frames = {}
        self.drop_zones = {}
        self.progress_queue = queue.Queue()
        self._preview_image_cache = {}
        self.tab_statuses = {}
        self.active_status_var = None
        self.log_handler = None
        self.coffee_img_label = None
        self.coffee_icon_light = None
        self.coffee_icon_dark = None
        self.merge_tree = None
        self.compress_tree = None
        self._preview_job = None

        self.vcmd_int = (self.root.register(self._validate_integer), "%P")
        self.vcmd_pagerange = (self.root.register(self._validate_page_range), "%P")
        self.icon_path = backend.resource_path("pdf.ico")
        try:
            if self.icon_path.exists():
                self.root.iconbitmap(self.icon_path)
        except (OSError, tk.TclError) as e:
            logger.warning(f"Failed to set icon: {e}")

        self.main_frame = ttk.Frame(self.root, padding="10")
        self.main_frame.grid(row=0, column=0, sticky="nsew")
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        self.load_settings()

        if self.general_settings.window_geometry.get():
            try:
                self.root.geometry(self.general_settings.window_geometry.get())
            except tk.TclError:
                self.root.state("zoomed")
        else:
            try:
                self.root.state("zoomed")
            except tk.TclError:
                pass

        self.configure_logging()
        self.palette = styles.apply_theme(
            self.root,
            "dark" if self.general_settings.dark_mode_enabled.get() else "light",
        )
        self.build_gui()
        self.toggle_password_visibility()
        self._update_widget_colors()
        self.setup_drag_and_drop()
        self.check_tools()
        self.setup_traces()
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.root.after(100, self.check_progress_queue)

    def _hex_to_cpdf_color(self, hex_color):
        try:
            hex_color = hex_color.lstrip("#")
            r, g, b = tuple(int(hex_color[i : i + 2], 16) for i in (0, 2, 4))
            return f"{r / 255:.3f} {g / 255:.3f} {b / 255:.3f}"
        except (AttributeError, TypeError, ValueError):
            return "0 0 0"

    def _validate_integer(self, P):
        return P.isdigit() or P == ""

    def _validate_page_range(self, P):
        return all(c in "0123456789,-endEND " for c in P)

    def _clamp_var(self, var, min_val, max_val, default):
        try:
            val = var.get()
            var.set(max(min_val, min(max_val, val)))
        except (ValueError, tk.TclError):
            var.set(default)

    def check_progress_queue(self):
        try:
            while not self.progress_queue.empty():
                message = self.progress_queue.get_nowait()
                msg_type, value = message
                if msg_type == "overall":
                    self.overall_progress_var.set(value)
                elif msg_type == "status":
                    max_chars = 55
                    status_text = (
                        value[:max_chars] + "..." if len(value) > max_chars else value
                    )
                    self.compress_progress_status.set(status_text)
                    if self.active_status_var:
                        self.active_status_var.set(status_text)
                elif msg_type == "complete":
                    self.on_task_complete(value)
        except queue.Empty:
            pass
        finally:
            self.root.after(100, self.check_progress_queue)

    def on_closing(self):
        if self.root.state() != "iconic":
            self.general_settings.window_geometry.set(self.root.winfo_geometry())
        self.save_settings()
        self.root.destroy()

    def _get_tk_vars_as_dict(self, obj):
        if isinstance(obj, (tk.Variable)):
            return obj.get()
        if isinstance(obj, list):
            return [self._get_tk_vars_as_dict(i) for i in obj]
        if hasattr(obj, "__dict__"):
            return {
                key: self._get_tk_vars_as_dict(value)
                for key, value in obj.__dict__.items()
                if not key.startswith("_")
            }
        return obj

    def save_settings(self):
        settings = {
            k: self._get_tk_vars_as_dict(v) for k, v in self.settings_groups.items()
        }
        try:
            with open(self.settings_file, "w") as f:
                json.dump(settings, f, indent=4)
        except (OSError, TypeError, ValueError) as e:
            logger.warning(f"Failed to save settings: {e}")

    def _set_tk_vars_from_dict(self, obj, data):
        for key, value in data.items():
            if hasattr(obj, key):
                attr = getattr(obj, key)
                if isinstance(attr, tk.Variable):
                    try:
                        attr.set(value)
                    except (tk.TclError, TypeError, ValueError):
                        logger.debug("Could not restore setting %s", key, exc_info=True)
                elif isinstance(attr, list) and isinstance(value, list):
                    attr.clear()
                    attr.extend(value)

    def load_settings(self):
        if not self.settings_file.exists():
            return
        try:
            with open(self.settings_file, "r") as f:
                s = json.load(f)
            for k, v in self.settings_groups.items():
                self._set_tk_vars_from_dict(v, s.get(k, {}))

            self.update_merge_view()
            self.update_compress_view()
        except Exception:
            logger.warning("Failed to load settings", exc_info=True)

    def configure_logging(self):
        root_logger = logging.getLogger()
        if self.log_handler:
            root_logger.removeHandler(self.log_handler)
            self.log_handler.close()
            self.log_handler = None

        if self.general_settings.logging_enabled.get():
            log_file = Path("app.log")
            self.log_handler = logging.FileHandler(log_file, "w", "utf-8")
            formatter = logging.Formatter(
                "%(asctime)s - %(levelname)s - [%(module)s.%(funcName)s:%(lineno)d] - %(message)s"
            )
            self.log_handler.setFormatter(formatter)
            root_logger.addHandler(self.log_handler)
            root_logger.setLevel(logging.INFO)
            logger.info("File logging enabled.")
        else:
            root_logger.setLevel(logging.CRITICAL + 1)

    def _on_utility_tab_changed(self, event):
        for var in self.tab_statuses.values():
            var.set("")
        try:
            selected_tab_text = event.widget.tab(event.widget.select(), "text")
            preview_triggers = {
                "Rotate": (
                    self.rotate_settings.input_path,
                    self._trigger_rotate_preview,
                ),
                "Delete Pages": (
                    self.delete_settings.input_path,
                    lambda: self._update_preview(
                        self.delete_settings.input_path.get(),
                        self.delete_preview_canvas,
                    ),
                ),
                "Stamp/Watermark": (
                    self.stamp_settings.input_path,
                    self._trigger_stamp_preview,
                ),
                "Header/Footer": (
                    self.page_number_settings.input_path,
                    self._trigger_page_number_preview,
                ),
            }
            if selected_tab_text in preview_triggers:
                path_var, trigger_func = preview_triggers[selected_tab_text]
                if path_var.get():
                    trigger_func()
        except tk.TclError:
            pass
        except Exception:
            logger.warning("Error handling tab change", exc_info=True)

    def build_gui(self):
        self.main_frame.rowconfigure(0, weight=1)
        self.main_frame.columnconfigure(0, weight=1)

        main_notebook = ttk.Notebook(self.main_frame)
        main_notebook.grid(row=0, column=0, sticky="nsew")
        self.main_notebook = main_notebook

        compress_tab = ScrolledFrame(main_notebook)
        main_notebook.add(compress_tab, text="Compress")
        self._build_compress_tab(compress_tab.scrollable_frame)

        utilities_notebook = ttk.Notebook(main_notebook)
        main_notebook.add(utilities_notebook, text="Utilities")
        utilities_notebook.bind("<<NotebookTabChanged>>", self._on_utility_tab_changed)
        self.utilities_notebook = utilities_notebook

        utility_tab_configs = [
            ("merge", "Merge", self._build_merge_tab),
            ("split", "Split/Extract", self._build_split_tab),
            ("rotate", "Rotate", self._build_rotate_tab),
            ("delete", "Delete Pages", self._build_delete_tab),
            ("password", "Password", self._build_password_tab),
            ("stamp", "Stamp/Watermark", self._build_stamp_tab),
            ("page_number", "Header/Footer", self._build_page_number_tab),
            ("toc", "Table of Contents", self._build_toc_tab),
            ("metadata", "Metadata", self._build_metadata_tab),
            ("convert", "PDF to Image", self._build_convert_tab),
            ("repair", "PDF Repair", self._build_repair_tab),
        ]

        for name, text, builder in utility_tab_configs:
            frame = ScrolledFrame(utilities_notebook)
            self.tab_frames[name] = frame
            utilities_notebook.add(frame, text=text)
            self.tab_statuses[name] = tk.StringVar()
            builder(frame.scrollable_frame)

        settings_tab = ScrolledFrame(main_notebook)
        main_notebook.add(settings_tab, text="Settings")
        self.tab_frames["settings"] = settings_tab
        self._build_settings_tab(settings_tab.scrollable_frame)

        status_bar = ttk.Frame(self.main_frame, style="Card.TFrame", padding=(5, 2))
        status_bar.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        ttk.Label(
            status_bar, textvariable=self.status, anchor="w", style="Card.TLabel"
        ).pack(fill="x")

    def setup_traces(self):
        self.compress_settings.compress_mode.trace_add(
            "write", self._update_compress_options
        )

        # Consolidate all path mappings for initial binding and re-evaluations
        self._path_vars_mapping = [
            (
                self.split_settings.input_path,
                self.split_settings.output_dir,
                {"is_dir": True},
            ),
            (self.rotate_settings.input_path, self.rotate_settings.output_path, {}),
            (self.delete_settings.input_path, self.delete_settings.output_path, {}),
            (self.password_settings.input_path, self.password_settings.output_path, {}),
            (self.stamp_settings.input_path, self.stamp_settings.output_path, {}),
            (
                self.page_number_settings.input_path,
                self.page_number_settings.output_path,
                {},
            ),
            (self.toc_settings.input_path, self.toc_settings.output_path, {}),
            (
                self.convert_settings.input_path,
                self.convert_settings.output_dir,
                {"is_dir": True},
            ),
            (self.repair_settings.input_path, self.repair_settings.output_path, {}),
        ]

        # Apply path auto-fill traces using the unified mapping
        for in_var, out_var, kwargs in self._path_vars_mapping:
            in_var.trace_add(
                "write",
                lambda *a, iv=in_var, ov=out_var, kw=kwargs: self._update_output_path(
                    iv, ov, **kw
                ),
            )

        # Setup preview triggers
        self.rotate_settings.input_path.trace_add("write", self._trigger_rotate_preview)
        self.rotate_settings.angle.trace_add("write", self._trigger_rotate_preview)
        self.delete_settings.input_path.trace_add(
            "write",
            lambda *a: self._update_preview(
                self.delete_settings.input_path.get(), self.delete_preview_canvas
            ),
        )

        for var in self.stamp_settings.__dict__.values():
            if isinstance(var, tk.Variable):
                var.trace_add("write", self._trigger_stamp_preview)

        for var in self.page_number_settings.__dict__.values():
            if isinstance(var, tk.Variable):
                var.trace_add("write", self._trigger_page_number_preview)

        # Misc state updates
        self.split_settings.mode.trace_add("write", self._update_split_validation)
        self.convert_settings.dpi_slider.trace_add(
            "write",
            lambda *a: self.convert_settings.dpi.set(
                self.convert_settings.dpi_slider.get()
            ),
        )
        self.meta_settings.input_path.trace_add("write", self.load_metadata)

        # Connect Output Setting changes to re-evaluate paths globally
        os_cfg = self.output_settings
        for var in [
            os_cfg.use_default_folder,
            os_cfg.default_folder,
            os_cfg.prefix,
            os_cfg.suffix,
            os_cfg.add_date,
            os_cfg.add_time,
        ]:
            var.trace_add("write", self._re_evaluate_all_paths)

    def _re_evaluate_all_paths(self, *args):
        self._update_compress_output_path()
        for in_var, out_var, kwargs in self._path_vars_mapping:
            if in_var.get():
                self._update_output_path(in_var, out_var, **kwargs)

    def browse_file(self, var):
        var.set(filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")]))

    def browse_files(self, file_list):
        is_first_addition = not file_list
        files = filedialog.askopenfilenames(filetypes=[("PDF files", "*.pdf")])
        if files:
            file_list.extend(files)
            self.update_merge_view()
            if is_first_addition:
                first_file = Path(files[0])
                output_path = first_file.parent / f"{first_file.stem}_merged.pdf"
                self.merge_settings.output_path.set(str(output_path))

    def browse_save_file(self, var):
        var.set(
            filedialog.asksaveasfilename(
                defaultextension=".pdf", filetypes=[("PDF files", "*.pdf")]
            )
        )

    def browse_dir(self, var):
        var.set(filedialog.askdirectory(mustexist=True))

    def browse_image(self, var):
        var.set(
            filedialog.askopenfilename(
                filetypes=[("Image files", "*.png *.jpg *.jpeg")]
            )
        )

    def browse_files_compress(self, files=None):
        if not files:
            files = filedialog.askopenfilenames(filetypes=[("PDF files", "*.pdf")])
        if files:
            self.compress_settings.files.extend(list(files))
            self.update_compress_view()
            self._update_compress_output_path()

    def browse_folder_compress(self, folder=None):
        if not folder:
            folder = filedialog.askdirectory(mustexist=True)
        if folder:
            folder_path = Path(folder)
            pdf_files = sorted(folder_path.glob("*.pdf"))
            if pdf_files:
                self.compress_settings.files.extend([str(f) for f in pdf_files])
                self.update_compress_view()
                self._update_compress_output_path()
            else:
                messagebox.showinfo(
                    "No Files",
                    "No PDF files were found in that folder.",
                    parent=self.root,
                )

    def browse_output(self):
        var = self.compress_settings.output_path
        var.set(filedialog.askdirectory())

    def _create_drop_zone(self, parent, input_var, is_folder=False):
        cmd = (
            (lambda: self.browse_dir(input_var))
            if is_folder
            else (lambda: self.browse_file(input_var))
        )
        dz = DropZone(
            parent,
            height=100,
            browse_file_cmd=cmd,
            browse_folder_cmd=lambda: self.browse_dir(input_var),
            palette=self.palette,
        )
        dz.grid(row=0, column=0, sticky="nsew", pady=(0, 15))
        Tooltip(dz, TOOLTIP_TEXT.get("drop_zone"))
        return dz

    def _create_process_button(
        self, parent, text, command, row, columnspan=1, tooltip_key=None
    ):
        btn_shadow = ttk.Frame(parent, style="AccentBG.TFrame")
        btn_shadow.grid(
            row=row, column=0, columnspan=columnspan, sticky="ew", pady=(15, 12), padx=3
        )
        btn = ttk.Button(btn_shadow, text=text, command=command, style="Accent.TButton")
        btn.pack(fill="x", ipady=10, pady=(0, 3), padx=(0, 3))
        if tooltip_key:
            Tooltip(btn, TOOLTIP_TEXT.get(tooltip_key))
        return btn

    def _create_toggle(
        self,
        parent,
        text,
        variable,
        tooltip_key,
        command=None,
        layout="pack",
        **layout_kwargs,
    ):
        toggle = ModernToggle(
            parent, text=text, variable=variable, command=command, palette=self.palette
        )
        if layout == "pack":
            toggle.pack(**layout_kwargs)
        else:
            toggle.grid(**layout_kwargs)
        if tooltip_key:
            Tooltip(toggle, TOOLTIP_TEXT.get(tooltip_key))
        self.toggles.append(toggle)
        return toggle

    def _create_checkbutton(
        self,
        parent,
        text,
        variable,
        tooltip_key,
        command=None,
        layout="pack",
        **layout_kwargs,
    ):
        cb = ttk.Checkbutton(parent, text=text, variable=variable, command=command)
        if layout == "pack":
            cb.pack(**layout_kwargs)
        else:
            cb.grid(**layout_kwargs)
        if tooltip_key:
            Tooltip(cb, TOOLTIP_TEXT.get(tooltip_key))
        return cb

    def _build_io_card(self, parent, tab_name, s, is_dir=False, padding=20):
        io_frame = ttk.Frame(parent, style="Card.TFrame", padding=padding)
        io_frame.grid(
            row=0, column=0, sticky="ew", pady=(0, 10) if tab_name == "toc" else 0
        )
        io_frame.columnconfigure(0, weight=1)
        self.drop_zones[tab_name] = self._create_drop_zone(io_frame, s.input_path)
        out_var = s.output_dir if is_dir else s.output_path
        browse_cmd = (
            (lambda: self.browse_dir(out_var))
            if is_dir
            else (lambda: self.browse_save_file(out_var))
        )
        FileSelector(io_frame, s.input_path, out_var, browse_cmd).grid(
            row=1, column=0, sticky="ew"
        )
        return io_frame

    def _build_preview_layout(
        self, parent, tab_name, settings, is_dir=False, preview_rowspan=1
    ):
        main_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        main_card.grid(row=0, column=0, sticky="nsew")
        main_card.columnconfigure(0, weight=1)
        main_card.columnconfigure(1, weight=1)

        left_panel = self._build_io_card(
            main_card, tab_name, settings, is_dir=is_dir, padding=0
        )
        left_panel.grid(row=0, column=0, sticky="nsew", padx=(0, 20))

        preview_frame = ttk.Frame(main_card, style="Card.TFrame")
        preview_frame.grid(row=0, column=1, sticky="nsew", rowspan=preview_rowspan)
        preview_frame.rowconfigure(0, weight=1)
        preview_frame.columnconfigure(0, weight=1)
        canvas = tk.Canvas(preview_frame, highlightthickness=1)
        canvas.grid(row=0, column=0, sticky="nsew")

        return main_card, left_panel, canvas

    def _build_footer(self, parent, tab_name, btn_text, command, row):
        ttk.Label(
            parent, textvariable=self.tab_statuses[tab_name], anchor="center"
        ).grid(row=row, column=0, sticky="ew", pady=(10, 0))
        return self._create_process_button(
            parent,
            btn_text,
            command,
            row=row + 1,
            tooltip_key=f"{tab_name}_process_btn",
        )

    def _update_color_conversion_checks(self, changed_var):
        cs = self.compress_settings
        if changed_var == "cmyk" and cs.convert_to_cmyk.get():
            cs.convert_to_grayscale.set(False)
        elif changed_var == "grayscale" and cs.convert_to_grayscale.get():
            cs.convert_to_cmyk.set(False)

    def _build_compress_tab(self, parent):
        cs = self.compress_settings
        parent.columnconfigure(0, weight=1)

        io_frame = ttk.Frame(parent, style="Card.TFrame", padding=20)
        io_frame.grid(row=0, column=0, sticky="nsew", pady=(0, 10))
        io_frame.columnconfigure(0, weight=1)
        io_frame.rowconfigure(1, weight=1)

        self.drop_zones["compress"] = DropZone(
            io_frame,
            height=150,
            browse_file_cmd=self.browse_files_compress,
            browse_folder_cmd=self.browse_folder_compress,
            palette=self.palette,
        )
        self.drop_zones["compress"].grid(row=0, column=0, sticky="nsew", pady=(0, 15))
        Tooltip(self.drop_zones["compress"], TOOLTIP_TEXT.get("drop_zone_compress"))

        self.compress_file_list_frame = ttk.Frame(
            io_frame, style="Card.TFrame", padding=10
        )
        self.compress_file_list_frame.grid(row=1, column=0, sticky="nsew", pady=(0, 10))
        self.compress_file_list_frame.columnconfigure(0, weight=1)
        self.compress_file_list_frame.rowconfigure(0, weight=1)

        tree_frame = ttk.Frame(self.compress_file_list_frame)
        tree_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        self.compress_tree = ttk.Treeview(
            tree_frame, columns=("name", "pages", "size"), show="headings", height=5
        )
        self.compress_tree.grid(row=0, column=0, sticky="nsew")
        Tooltip(self.compress_tree, TOOLTIP_TEXT.get("compress_tree"))
        vsb = ttk.Scrollbar(
            tree_frame, orient="vertical", command=self.compress_tree.yview
        )
        vsb.grid(row=0, column=1, sticky="ns")
        self.compress_tree.configure(yscrollcommand=vsb.set)

        self.compress_tree.heading("name", text="File Name")
        self.compress_tree.heading("pages", text="Pages")
        self.compress_tree.heading("size", text="Size")
        self.compress_tree.column("name", stretch=True, minwidth=250)
        self.compress_tree.column("pages", width=60, anchor="center", stretch=False)
        self.compress_tree.column("size", width=100, anchor="e", stretch=False)

        btn_frame = ttk.Frame(self.compress_file_list_frame, style="Card.TFrame")
        btn_frame.grid(row=0, column=1, sticky="ns")
        btn1 = ttk.Button(
            btn_frame,
            text="Add Files",
            style="Outline.TButton",
            command=lambda: self.browse_files_compress(),
        )
        btn1.pack(fill="x", pady=2)
        Tooltip(btn1, TOOLTIP_TEXT.get("compress_add_btn"))
        btn2 = ttk.Button(
            btn_frame,
            text="Remove",
            style="Outline.TButton",
            command=self.remove_compress_file,
        )
        btn2.pack(fill="x", pady=2)
        Tooltip(btn2, TOOLTIP_TEXT.get("compress_remove_btn"))
        btn3 = ttk.Button(
            btn_frame,
            text="Clear All",
            style="Outline.TButton",
            command=self.clear_compress_list,
        )
        btn3.pack(fill="x", pady=2)

        output_frame = ttk.Frame(io_frame, style="Card.TFrame")
        output_frame.grid(row=2, column=0, sticky="nsew", pady=(10, 5))
        output_frame.columnconfigure(1, weight=1)
        ttk.Label(output_frame, text="Output Folder", style="Card.TLabel").grid(
            row=0, column=0, sticky="e", padx=(0, 10)
        )
        out_entry = ttk.Entry(output_frame, textvariable=cs.output_path)
        out_entry.grid(row=0, column=1, sticky="we")
        Tooltip(out_entry, "Destination folder for the processed file(s).")
        browse_btn = ttk.Button(
            output_frame, text="...", command=self.browse_output, width=4
        )
        browse_btn.grid(row=0, column=2, sticky="e", padx=(5, 0))
        Tooltip(browse_btn, "Browse for output folder.")

        control_panel = ttk.Frame(parent, style="Card.TFrame", padding=20)
        control_panel.grid(row=2, column=0, sticky="nsew", pady=10)
        control_panel.columnconfigure(0, weight=1, minsize=200)
        control_panel.columnconfigure(1, weight=2, minsize=300)
        control_panel.rowconfigure(0, weight=1)

        gauge_frame = ttk.Frame(control_panel, style="Card.TFrame")
        gauge_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 20))
        gauge_frame.rowconfigure(0, weight=1)
        self.gauge = CompressionGauge(
            gauge_frame, variable=self.compression_ratio_var, palette=self.palette
        )
        self.gauge.grid(row=0, column=0, sticky="nsew")

        options_frame = ttk.Frame(control_panel, style="Card.TFrame")
        options_frame.grid(row=0, column=1, sticky="nsew")
        options_frame.columnconfigure(0, weight=1)

        ttk.Label(
            options_frame,
            text="Mode",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).grid(row=0, column=0, sticky="w", pady=(0, 15))
        mode_frame = ttk.Frame(options_frame, style="TFrame")
        mode_frame.grid(row=1, column=0, sticky="ew", pady=5)

        rb_comp = ttk.Radiobutton(
            mode_frame,
            text="Compression",
            variable=cs.compress_mode,
            value="Compression",
            style="Segmented.TRadiobutton",
        )
        rb_comp.pack(side="left", fill="x", expand=True)
        Tooltip(rb_comp, TOOLTIP_TEXT.get("compress_mode_compression"))
        ttk.Separator(mode_frame, orient="vertical").pack(side="left", fill="y", padx=2)
        rb_lossless = ttk.Radiobutton(
            mode_frame,
            text="Lossless",
            variable=cs.compress_mode,
            value="Lossless",
            style="Segmented.TRadiobutton",
        )
        rb_lossless.pack(side="left", fill="x", expand=True)
        Tooltip(rb_lossless, TOOLTIP_TEXT.get("compress_mode_lossless"))
        ttk.Separator(mode_frame, orient="vertical").pack(side="left", fill="y", padx=2)
        rb_pdfa = ttk.Radiobutton(
            mode_frame,
            text="PDF/A",
            variable=cs.compress_mode,
            value="PDF/A",
            style="Segmented.TRadiobutton",
        )
        rb_pdfa.pack(side="left", fill="x", expand=True)
        Tooltip(rb_pdfa, TOOLTIP_TEXT.get("compress_mode_pdfa"))
        ttk.Separator(mode_frame, orient="vertical").pack(side="left", fill="y", padx=2)
        rb_rem_img = ttk.Radiobutton(
            mode_frame,
            text="Remove Images",
            variable=cs.compress_mode,
            value="Remove Images",
            style="Segmented.TRadiobutton",
        )
        rb_rem_img.pack(side="left", fill="x", expand=True)
        Tooltip(rb_rem_img, TOOLTIP_TEXT.get("compress_mode_remove_images"))

        dpi_frame = ttk.Frame(options_frame, style="TFrame")
        dpi_frame.grid(row=2, column=0, sticky="ew", pady=(20, 0))
        dpi_frame.columnconfigure(0, weight=1)

        dpi_label_frame = ttk.Frame(dpi_frame, style="TFrame")
        dpi_label_frame.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 5))
        ttk.Label(
            dpi_label_frame,
            text="Image Quality",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).pack(side="left")
        self.dpi_label = ttk.Label(
            dpi_label_frame, text=f"({cs.dpi.get()} DPI)", style="Card.TLabel"
        )
        self.dpi_label.pack(side="left", padx=5)

        def update_dpi_label(*args):
            mode = cs.compress_mode.get()
            if mode == "Compression":
                self.dpi_label.config(text=f"({cs.dpi.get()} DPI)")
            elif mode == "PDF/A":
                self.dpi_label.config(text=f"({cs.pdfa_dpi.get()} DPI)")
            else:
                self.dpi_label.config(text="")

        cs.dpi.trace_add("write", update_dpi_label)
        cs.pdfa_dpi.trace_add("write", update_dpi_label)
        cs.compress_mode.trace_add("write", update_dpi_label)

        self.dpi_slider = CustomSlider(
            dpi_frame, from_=50, to=150, variable=cs.dpi, palette=self.palette
        )
        self.dpi_slider.grid(row=1, column=0, sticky="ew", padx=(0, 10))

        self.dpi_entry = ttk.Entry(
            dpi_frame,
            textvariable=cs.dpi,
            width=5,
            validate="key",
            validatecommand=self.vcmd_int,
        )
        self.dpi_entry.grid(row=1, column=1, sticky="w")
        self.dpi_entry.bind("<FocusOut>", lambda e: self._clamp_var(cs.dpi, 0, 600, 72))
        Tooltip(dpi_frame, TOOLTIP_TEXT.get("compress_dpi_slider"))

        self.pdfa_dpi_slider = CustomSlider(
            dpi_frame, from_=72, to=600, variable=cs.pdfa_dpi, palette=self.palette
        )
        self.pdfa_dpi_entry = ttk.Entry(
            dpi_frame,
            textvariable=cs.pdfa_dpi,
            width=5,
            validate="key",
            validatecommand=self.vcmd_int,
        )
        self.pdfa_dpi_entry.bind(
            "<FocusOut>", lambda e: self._clamp_var(cs.pdfa_dpi, 0, 600, 300)
        )

        progress_frame = ttk.Frame(options_frame, style="TFrame")
        progress_frame.grid(row=3, column=0, sticky="ew", pady=(20, 0))
        progress_frame.columnconfigure(0, weight=1)
        ttk.Label(progress_frame, textvariable=self.compress_progress_status).grid(
            row=0, column=0, sticky="w"
        )
        self.main_progress_bar = ttk.Progressbar(progress_frame, mode="indeterminate")
        self.main_progress_bar.grid(row=1, column=0, sticky="ew", pady=2)
        self.main_overall_progress_bar = ttk.Progressbar(
            progress_frame, variable=self.overall_progress_var, maximum=100
        )
        self.main_overall_progress_bar.grid(row=2, column=0, sticky="ew", pady=2)

        self.compress_button = self._create_process_button(
            control_panel,
            "PROCESS PDF",
            self.process_compression,
            row=1,
            columnspan=2,
            tooltip_key="compress_process_btn",
        )

        adv_frame = ttk.LabelFrame(parent, text="Advanced Settings", padding=10)
        adv_frame.grid(row=3, column=0, sticky="nsew", pady=5)
        adv_frame.columnconfigure(1, weight=1)
        f1 = ttk.Frame(adv_frame)
        f1.grid(row=0, column=0, sticky="nsew")
        f2 = ttk.Frame(adv_frame)
        f2.grid(row=0, column=1, sticky="nsew", padx=20)
        self._create_checkbutton(
            f1,
            "Remove Interactive (Compression)",
            cs.remove_interactive,
            "output_remove_interactive",
            anchor="w",
        )
        self._create_checkbutton(
            f1,
            "Strip All Metadata",
            cs.strip_metadata,
            "output_strip_metadata",
            anchor="w",
        )
        self.bicubic_check = self._create_checkbutton(
            f1,
            "Use Bicubic Sampling (Higher Quality)",
            cs.use_bicubic,
            "output_bicubic",
            anchor="w",
        )

        self.safe_mode_check = self._create_checkbutton(
            f1,
            "Safe Mode (prevents graphic artifacts)",
            cs.safe_mode,
            "compress_safe_mode",
            anchor="w",
        )
        self.lossless_enc_check = self._create_checkbutton(
            f1,
            "Lossless Image Encoding (Flate)",
            cs.lossless_encoding,
            "compress_lossless_enc",
            anchor="w",
        )
        self.preserve_ocr_check = self._create_checkbutton(
            f1,
            "Preserve OCR Layer / Fonts",
            cs.preserve_ocr,
            "compress_preserve_ocr",
            anchor="w",
        )

        self.downsample_threshold_check = self._create_checkbutton(
            f1,
            "Only Downsample Larger Images (Recommended)",
            cs.downsample_threshold_enabled,
            "compress_downsample_threshold",
            anchor="w",
        )
        self.detect_duplicate_images_check = self._create_checkbutton(
            f1,
            "Detect Duplicate Images",
            cs.detect_duplicate_images,
            "compress_detect_duplicate_images",
            anchor="w",
        )
        self._create_checkbutton(
            f1,
            "Linearize for Fast Web View",
            cs.fast_web_view,
            "output_fast_web",
            anchor="w",
        )
        self._create_checkbutton(
            f1, "Darken Text", cs.darken_text, "output_darken_text", anchor="w"
        )
        self._create_checkbutton(
            f1,
            "Remove Open Action",
            cs.remove_open_action,
            "output_remove_openaction",
            anchor="w",
        )

        self.grayscale_check = self._create_checkbutton(
            f2,
            "Convert to Grayscale",
            cs.convert_to_grayscale,
            "compress_grayscale_check",
            command=lambda: self._update_color_conversion_checks("grayscale"),
            anchor="w",
        )
        self.cmyk_check = self._create_checkbutton(
            f2,
            "Convert to CMYK (for printing)",
            cs.convert_to_cmyk,
            "compress_cmyk_check",
            command=lambda: self._update_color_conversion_checks("cmyk"),
            anchor="w",
        )

        quantize_frame = ttk.Frame(f2)
        quantize_frame.pack(anchor="w", fill="x", pady=(10, 0))
        self.quantize_toggle = self._create_toggle(
            quantize_frame,
            "Quantize Colors (Posterize)",
            cs.quantize_colors,
            "compress_quantize",
            side="left",
        )

        self.quantize_level_entry = ttk.Entry(
            quantize_frame,
            textvariable=cs.quantize_level,
            width=3,
            validate="key",
            validatecommand=self.vcmd_int,
        )
        self.quantize_level_entry.pack(side="left", padx=5)
        ttk.Label(quantize_frame, text="Levels (2-8)").pack(side="left")
        self.quantize_level_entry.bind(
            "<FocusOut>", lambda e: self._clamp_var(cs.quantize_level, 2, 8, 4)
        )

        def toggle_quantize_entry_state(*args):
            state = "normal" if cs.quantize_colors.get() else "disabled"
            if hasattr(self, "quantize_level_entry"):
                self.quantize_level_entry.config(state=state)

        cs.quantize_colors.trace_add("write", toggle_quantize_entry_state)
        toggle_quantize_entry_state()

        self._create_checkbutton(
            f2,
            "Don't save if larger than original",
            cs.only_if_smaller,
            "compress_only_if_smaller",
            anchor="w",
            pady=(10, 0),
        )
        self._create_checkbutton(
            f2,
            "Fast Mode (lower compression)",
            cs.fast_mode,
            "compress_fast_mode",
            anchor="w",
        )
        self.true_lossless_check = self._create_checkbutton(
            f2,
            "True Lossless (preserves JPEGs)",
            cs.true_lossless,
            "compress_true_lossless",
            anchor="w",
            pady=(5, 0),
        )

        self.pdfa_compress_check = self._create_checkbutton(
            f2,
            "Compress PDF/A Output",
            cs.pdfa_compression,
            None,
            anchor="w",
            pady=(5, 0),
        )
        Tooltip(
            self.pdfa_compress_check,
            "Applies compression to the PDF/A file, which can reduce size but may affect quality.",
        )

        self.delete_original_check = self._create_checkbutton(
            f2,
            "Delete original file if compressed",
            cs.delete_original,
            None,
            anchor="w",
            pady=(5, 0),
        )
        Tooltip(
            self.delete_original_check,
            "Automatically deletes the original input file if compression successfully reduces its size.",
        )

        self._update_compress_options()
        self.update_compress_view()

    def _build_merge_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)
        s = self.merge_settings

        main_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        main_card.grid(row=0, column=0, sticky="nsew")
        main_card.columnconfigure(0, weight=1)
        main_card.rowconfigure(1, weight=1)

        ttk.Label(
            main_card,
            text="Merge Files",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 15))

        tree_frame = ttk.Frame(main_card)
        tree_frame.grid(row=1, column=0, sticky="nsew", padx=(0, 10))
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        self.merge_tree = ttk.Treeview(
            tree_frame, columns=("name", "pages", "size"), show="headings"
        )
        self.merge_tree.grid(row=0, column=0, sticky="nsew")
        Tooltip(self.merge_tree, TOOLTIP_TEXT.get("merge_tree"))
        vsb = ttk.Scrollbar(
            tree_frame, orient="vertical", command=self.merge_tree.yview
        )
        vsb.grid(row=0, column=1, sticky="ns")
        self.merge_tree.configure(yscrollcommand=vsb.set)

        btn_frame = ttk.Frame(main_card, style="Card.TFrame")
        btn_frame.grid(row=1, column=1, sticky="ns")
        btn1 = ttk.Button(
            btn_frame,
            text="Add Files",
            style="Outline.TButton",
            command=lambda: self.browse_files(s.files),
        )
        btn1.pack(fill="x", pady=2)
        Tooltip(btn1, TOOLTIP_TEXT.get("merge_add_btn"))
        btn2 = ttk.Button(
            btn_frame,
            text="Remove",
            style="Outline.TButton",
            command=self.remove_merge_file,
        )
        btn2.pack(fill="x", pady=2)
        Tooltip(btn2, TOOLTIP_TEXT.get("merge_remove_btn"))
        btn5 = ttk.Button(
            btn_frame,
            text="Clear All",
            style="Outline.TButton",
            command=self.clear_merge_list,
        )
        btn5.pack(fill="x", pady=2)
        btn3 = ttk.Button(
            btn_frame,
            text="Move Up",
            style="Outline.TButton",
            command=self.move_merge_up,
        )
        btn3.pack(fill="x", pady=(10, 2))
        Tooltip(btn3, TOOLTIP_TEXT.get("merge_move_up_btn"))
        btn4 = ttk.Button(
            btn_frame,
            text="Move Down",
            style="Outline.TButton",
            command=self.move_merge_down,
        )
        btn4.pack(fill="x", pady=2)
        Tooltip(btn4, TOOLTIP_TEXT.get("merge_move_down_btn"))

        self.merge_tree.heading("name", text="File Name")
        self.merge_tree.heading("pages", text="Pages")
        self.merge_tree.heading("size", text="Size")
        self.merge_tree.column("name", stretch=True, minwidth=250)
        self.merge_tree.column("pages", width=60, anchor="center", stretch=False)
        self.merge_tree.column("size", width=100, anchor="e", stretch=False)

        FileSelector(
            main_card, None, s.output_path, lambda: self.browse_save_file(s.output_path)
        ).grid(row=2, column=0, columnspan=2, sticky="ew", pady=(15, 0))

        ttk.Label(
            parent, textvariable=self.tab_statuses["merge"], anchor="center"
        ).grid(row=1, column=0, sticky="ew", pady=(10, 0))
        self.merge_button = self._create_process_button(
            parent,
            "MERGE PDFS",
            self.process_merge,
            row=2,
            tooltip_key="merge_process_btn",
        )
        self.update_merge_view()

    def _build_split_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.split_settings
        self._build_io_card(parent, "split", s, is_dir=True)

        options_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        options_card.grid(row=1, column=0, sticky="ew", pady=10)
        ttk.Label(
            options_card,
            text="Split Mode",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).pack(anchor="w", pady=(0, 15))

        mode_frame = ttk.Frame(options_card, style="Card.TFrame")
        mode_frame.pack(fill="x")
        rb1 = ttk.Radiobutton(
            mode_frame,
            text="Split to Single Pages",
            variable=s.mode,
            value=SPLIT_SINGLE,
            style="Card.TRadiobutton",
        )
        rb1.pack(fill="x")
        Tooltip(rb1, TOOLTIP_TEXT.get("split_mode_single"))

        n_frame = ttk.Frame(options_card, style="Card.TFrame")
        n_frame.pack(fill="x")
        rb2 = ttk.Radiobutton(
            n_frame,
            text="Split Every N Pages. N =",
            variable=s.mode,
            value=SPLIT_EVERY_N,
            style="Card.TRadiobutton",
        )
        rb2.pack(side="left")
        self.split_value_entry = ttk.Entry(n_frame, textvariable=s.value, width=5)
        self.split_value_entry.pack(side="left", ipady=1)
        Tooltip(n_frame, TOOLTIP_TEXT.get("split_mode_every_n"))

        custom_frame = ttk.Frame(options_card, style="Card.TFrame")
        custom_frame.pack(fill="x")
        rb3 = ttk.Radiobutton(
            custom_frame,
            text="Custom Range(s):",
            variable=s.mode,
            value=SPLIT_CUSTOM,
            style="Card.TRadiobutton",
        )
        rb3.pack(side="left", fill="x")
        self.split_custom_entry = ttk.Entry(custom_frame, textvariable=s.value)
        self.split_custom_entry.pack(
            side="left", expand=True, fill="x", ipady=1, padx=5
        )
        Tooltip(custom_frame, TOOLTIP_TEXT.get("split_mode_custom"))

        self.split_button = self._build_footer(
            parent, "split", "SPLIT PDF", self.process_split, row=2
        )
        self._update_split_validation()

    def _update_split_validation(self, *args):
        if not hasattr(self, "split_value_entry"):
            return
        mode = self.split_settings.mode.get()
        self.split_value_entry.config(state="disabled")
        self.split_custom_entry.config(state="disabled")
        if mode == SPLIT_EVERY_N:
            self.split_value_entry.config(
                state="normal", validate="key", validatecommand=self.vcmd_int
            )
        elif mode == SPLIT_CUSTOM:
            self.split_custom_entry.config(
                state="normal", validate="key", validatecommand=self.vcmd_pagerange
            )
        else:
            self.split_value_entry.config(validate="none")
            self.split_custom_entry.config(validate="none")

    def _build_rotate_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.rotate_settings

        _main_card, left_panel, self.rotate_preview_canvas = self._build_preview_layout(
            parent, "rotate", s
        )
        Tooltip(self.rotate_preview_canvas, TOOLTIP_TEXT.get("rotate_preview"))

        options_card = ttk.Frame(left_panel, style="Card.TFrame", padding=(0, 20))
        options_card.grid(row=2, column=0, sticky="ew", pady=(20, 0))
        options_card.columnconfigure(0, weight=1)
        ttk.Label(
            options_card,
            text="Rotation Angle",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).pack(anchor="w", pady=(0, 15))

        btn_frame = ttk.Frame(options_card, style="Card.TFrame")
        btn_frame.pack(fill="both", expand=True)
        btn_frame.columnconfigure(0, weight=1)
        btn_frame.columnconfigure(1, weight=1)
        btn_frame.columnconfigure(2, weight=1)
        Tooltip(btn_frame, TOOLTIP_TEXT.get("rotate_angle_btns"))

        angles = list(ROTATION_MAP.keys())[1:]
        for i, angle_text in enumerate(angles):
            btn = ttk.Radiobutton(
                btn_frame,
                text=angle_text,
                variable=s.angle,
                value=angle_text,
                style="Card.TRadiobutton",
            )
            btn.grid(row=0, column=i, sticky="ew", padx=5)

        self.rotate_button = self._build_footer(
            parent, "rotate", "ROTATE PDF", self.process_rotate, row=1
        )

    def _build_delete_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.delete_settings

        _main_card, left_panel, self.delete_preview_canvas = self._build_preview_layout(
            parent, "delete", s
        )
        Tooltip(self.delete_preview_canvas, TOOLTIP_TEXT.get("delete_preview"))

        options_card = ttk.Frame(left_panel, style="Card.TFrame", padding=(0, 20))
        options_card.grid(row=2, column=0, sticky="ew", pady=(20, 0))
        options_card.columnconfigure(0, weight=1)
        ttk.Label(
            options_card,
            text="Pages to Delete",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).grid(row=0, column=0, sticky="w", pady=(0, 5))
        ttk.Label(options_card, text="e.g., 1, 3-5, 8-end", style="Card.TLabel").grid(
            row=1, column=0, sticky="w", pady=(0, 15)
        )

        entry = ttk.Entry(
            options_card,
            textvariable=s.page_range,
            validate="key",
            validatecommand=self.vcmd_pagerange,
            font=(styles.FONT_FAMILY, 12),
        )
        entry.grid(row=2, column=0, sticky="ew")
        Tooltip(entry, TOOLTIP_TEXT.get("delete_pages_entry"))

        self.delete_button = self._build_footer(
            parent, "delete", "DELETE PAGES", self.process_delete_pages, row=1
        )

    def _get_stamp_text_content(self):
        s = self.stamp_settings
        text_content = s.text.get()
        if s.bates_enabled.get() and "%Bates" not in text_content:
            if text_content:
                text_content = f"%Bates\\n{text_content}"
            else:
                text_content = "%Bates"
        return text_content.replace("\n", "\\n")

    def _build_password_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.password_settings

        io_frame = ttk.Frame(parent, style="Card.TFrame", padding=20)
        io_frame.grid(row=0, column=0, sticky="ew")
        io_frame.columnconfigure(0, weight=1)
        self.drop_zones["password"] = self._create_drop_zone(io_frame, s.input_path)
        FileSelector(
            io_frame,
            s.input_path,
            s.output_path,
            lambda: self.browse_save_file(s.output_path),
        )

        encrypt_frame = ttk.LabelFrame(parent, text="Encrypt PDF", padding=15)
        encrypt_frame.grid(row=1, column=0, sticky="ew", pady=(10, 5))
        encrypt_frame.columnconfigure(1, weight=1)

        ttk.Label(encrypt_frame, text="User Password:", style="Card.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 10), pady=4
        )
        self.pass_encrypt_user_entry = ttk.Entry(
            encrypt_frame, textvariable=s.user_password, show="*"
        )
        self.pass_encrypt_user_entry.grid(row=0, column=1, sticky="ew", pady=4)
        Tooltip(self.pass_encrypt_user_entry, TOOLTIP_TEXT.get("password_user_entry"))

        ttk.Label(encrypt_frame, text="Owner Password:", style="Card.TLabel").grid(
            row=1, column=0, sticky="w", padx=(0, 10), pady=4
        )
        self.pass_encrypt_owner_entry = ttk.Entry(
            encrypt_frame, textvariable=s.owner_password, show="*"
        )
        self.pass_encrypt_owner_entry.grid(row=1, column=1, sticky="ew", pady=4)
        Tooltip(self.pass_encrypt_owner_entry, TOOLTIP_TEXT.get("password_owner_entry"))

        self.permissions_frame = ttk.LabelFrame(
            encrypt_frame, text="Permissions (when using User Password)", padding=10
        )
        self.permissions_frame.grid(
            row=2, column=0, columnspan=2, sticky="ew", pady=(10, 0)
        )
        self._create_checkbutton(
            self.permissions_frame,
            "Allow Printing",
            s.allow_printing,
            "password_allow_printing",
            anchor="w",
        )
        self._create_checkbutton(
            self.permissions_frame,
            "Allow Modification",
            s.allow_modification,
            "password_allow_modification",
            anchor="w",
        )
        self._create_checkbutton(
            self.permissions_frame,
            "Allow Copy & Extract",
            s.allow_copy_and_extract,
            "password_allow_copy",
            anchor="w",
        )
        self._create_checkbutton(
            self.permissions_frame,
            "Allow Annotations & Forms",
            s.allow_annotations_and_forms,
            "password_allow_annotations",
            anchor="w",
        )

        self.encrypt_button = self._create_process_button(
            encrypt_frame,
            "ENCRYPT PDF",
            self.process_encrypt,
            row=3,
            columnspan=2,
            tooltip_key="password_encrypt_btn",
        )

        decrypt_frame = ttk.LabelFrame(parent, text="Decrypt PDF", padding=15)
        decrypt_frame.grid(row=2, column=0, sticky="ew", pady=5)
        decrypt_frame.columnconfigure(1, weight=1)

        ttk.Label(decrypt_frame, text="Current Password:", style="Card.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 10), pady=4
        )
        self.pass_decrypt_entry = ttk.Entry(
            decrypt_frame, textvariable=s.decrypt_password, show="*"
        )
        self.pass_decrypt_entry.grid(row=0, column=1, sticky="ew", pady=4)
        Tooltip(self.pass_decrypt_entry, TOOLTIP_TEXT.get("password_decrypt_entry"))

        self.decrypt_button = self._create_process_button(
            decrypt_frame,
            "DECRYPT PDF",
            self.process_decrypt,
            row=1,
            columnspan=2,
            tooltip_key="password_decrypt_btn",
        )

        show_pass_cb = ttk.Checkbutton(
            parent,
            text="Show Passwords",
            variable=s.show_passwords,
            command=self.toggle_password_visibility,
        )
        show_pass_cb.grid(row=3, column=0, sticky="w", pady=(5, 10), padx=5)

        ttk.Label(
            parent, textvariable=self.tab_statuses["password"], anchor="center"
        ).grid(row=4, column=0, sticky="ew", pady=(10, 0))

    def _build_stamp_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.stamp_settings

        _main_card, left_panel, self.stamp_preview_canvas = self._build_preview_layout(
            parent, "stamp", s, preview_rowspan=4
        )

        notebook = ttk.Notebook(left_panel)
        notebook.grid(row=2, column=0, sticky="ew", pady=(20, 0))
        notebook.bind(
            "<<NotebookTabChanged>>",
            lambda e, nb=notebook: self._on_stamp_mode_change(nb),
        )

        image_tab = ttk.Frame(notebook, padding=15)
        text_tab = ttk.Frame(notebook, padding=15)
        notebook.add(image_tab, text="Image")
        notebook.add(text_tab, text="Text")

        image_tab.columnconfigure(1, weight=1)
        ttk.Label(image_tab, text="Image File:").grid(
            row=0, column=0, sticky="w", padx=(0, 10), pady=4
        )
        ttk.Entry(image_tab, textvariable=s.image_path).grid(
            row=0, column=1, sticky="ew", pady=4
        )
        btn_img_browse = ttk.Button(
            image_tab, text="Browse", command=lambda: self.browse_image(s.image_path)
        )
        btn_img_browse.grid(row=0, column=2, sticky="e", padx=(10, 0), pady=4)
        Tooltip(btn_img_browse, TOOLTIP_TEXT.get("stamp_image_browse"))

        size_frame = ttk.Frame(image_tab)
        size_frame.grid(row=1, column=0, columnspan=3, sticky="ew", pady=4)
        size_frame.columnconfigure(1, weight=1)
        ttk.Label(size_frame, text="Scale:").grid(
            row=0, column=0, sticky="w", padx=(0, 10)
        )
        scale_slider = ttk.Scale(
            size_frame,
            from_=10,
            to=200,
            orient="horizontal",
            variable=s.image_scale,
            style="Horizontal.TScale",
        )
        scale_slider.grid(row=0, column=1, sticky="ew")
        scale_label = ttk.Label(size_frame, text="100%")
        scale_label.grid(row=0, column=2, sticky="e", padx=(10, 0))

        def update_scale_label(*args):
            scale_label.config(text=f"{s.image_scale.get():.0f}%")

        s.image_scale.trace_add("write", update_scale_label)
        update_scale_label()
        Tooltip(size_frame, TOOLTIP_TEXT.get("stamp_image_scale"))

        text_tab.columnconfigure(1, weight=1)
        ttk.Label(text_tab, text="Text:").grid(
            row=0, column=0, sticky="nw", pady=4, padx=(0, 10)
        )
        text_entry = tk.Text(
            text_tab,
            height=4,
            width=30,
            wrap="word",
            bg=self.palette.get("WIDGET_BG"),
            fg=self.palette.get("TEXT"),
            relief="solid",
            bd=1,
            highlightbackground=self.palette.get("BORDER"),
            highlightcolor=self.palette.get("ACCENT"),
            insertbackground=self.palette.get("TEXT"),
            font=(styles.FONT_FAMILY, 10),
        )
        text_entry.grid(row=0, column=1, columnspan=2, sticky="ew", pady=4)
        Tooltip(text_entry, TOOLTIP_TEXT.get("stamp_text_entry"))
        if s.text.get():
            text_entry.insert("1.0", s.text.get())
        text_entry.bind("<<Modified>>", lambda e: self._on_text_modified(e, text_entry))

        bates_frame = ttk.Frame(text_tab)
        bates_frame.grid(row=1, column=1, columnspan=2, sticky="w")
        cb_bates = ttk.Checkbutton(
            bates_frame,
            text="Enable Bates Numbering (%Bates)",
            variable=s.bates_enabled,
        )
        cb_bates.pack(side="left")
        Tooltip(cb_bates, TOOLTIP_TEXT.get("stamp_bates_check"))
        ttk.Label(bates_frame, text="Start at:").pack(side="left", padx=(10, 5))
        entry_bates = ttk.Entry(bates_frame, textvariable=s.bates_start, width=8)
        entry_bates.pack(side="left")
        Tooltip(entry_bates, TOOLTIP_TEXT.get("stamp_bates_start"))

        ttk.Label(text_tab, text="Font:").grid(
            row=2, column=0, sticky="w", pady=4, padx=(0, 10)
        )
        font_combo = ttk.Combobox(
            text_tab, textvariable=s.font, values=PDF_FONTS, state="readonly"
        )
        font_combo.grid(row=2, column=1, sticky="ew", pady=4)
        Tooltip(font_combo, TOOLTIP_TEXT.get("stamp_font_combo"))
        ttk.Label(text_tab, text="Size:").grid(
            row=3, column=0, sticky="w", pady=4, padx=(0, 10)
        )
        font_size_entry = ttk.Entry(text_tab, textvariable=s.font_size, width=5)
        font_size_entry.grid(row=3, column=1, sticky="w", pady=4)
        Tooltip(font_size_entry, TOOLTIP_TEXT.get("stamp_font_size"))
        btn_color = ttk.Button(
            text_tab, text="Pick Color", command=self.pick_stamp_color
        )
        btn_color.grid(row=3, column=2, sticky="e", padx=(10, 0), pady=4)
        Tooltip(btn_color, TOOLTIP_TEXT.get("stamp_font_color"))

        options_card = ttk.Frame(left_panel, style="Card.TFrame")
        options_card.grid(row=3, column=0, sticky="ew", pady=(20, 0))
        options_card.columnconfigure(1, weight=1)
        ttk.Label(options_card, text="Position:").grid(
            row=0, column=0, sticky="nw", padx=(0, 10), pady=5
        )
        pos_selector = PositionSelector(
            options_card, variable=s.pos, positions=STAMP_POSITIONS
        )
        pos_selector.grid(row=0, column=1, sticky="w", pady=5)
        Tooltip(pos_selector, TOOLTIP_TEXT.get("stamp_position"))

        ttk.Label(options_card, text="Opacity:").grid(
            row=1, column=0, sticky="w", padx=(0, 10), pady=5
        )
        opacity_slider = ttk.Scale(
            options_card,
            from_=0.1,
            to=1.0,
            orient="horizontal",
            variable=s.opacity,
            style="Horizontal.TScale",
        )
        opacity_slider.grid(row=1, column=1, sticky="ew", pady=5)
        Tooltip(opacity_slider, TOOLTIP_TEXT.get("stamp_opacity"))

        self._create_toggle(
            options_card,
            "Stamp on Top",
            s.on_top,
            "stamp_on_top",
            layout="grid",
            row=2,
            column=0,
            columnspan=2,
            sticky="w",
            pady=10,
        )

        self.stamp_button = self._build_footer(
            parent, "stamp", "APPLY STAMP", self.process_stamp, row=1
        )

    def _on_text_modified(self, event, widget):
        widget.edit_modified(False)
        self.stamp_settings.text.set(widget.get("1.0", "end-1c"))

    def _on_stamp_mode_change(self, notebook):
        try:
            selected_tab_text = notebook.tab(notebook.select(), "text")
            current_mode = self.stamp_settings.mode.get()
            new_mode = STAMP_IMAGE if selected_tab_text == "Image" else STAMP_TEXT
            if current_mode != new_mode:
                self.stamp_settings.mode.set(new_mode)
        except tk.TclError:
            pass

    def _build_page_number_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.page_number_settings

        _main_card, left_panel, self.page_number_preview_canvas = (
            self._build_preview_layout(parent, "page_number", s, preview_rowspan=3)
        )

        options_card = ttk.Frame(left_panel, style="Card.TFrame")
        options_card.grid(row=2, column=0, sticky="ew", pady=(20, 0))
        options_card.columnconfigure(1, weight=1)

        ttk.Label(
            options_card,
            text="Header/Footer Options",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 15))

        mode_frame = ttk.Frame(options_card, style="Card.TFrame")
        mode_frame.grid(row=1, column=0, columnspan=3, sticky="ew", pady=5)

        MODES = ["Page Number", "Page X of Y", "Custom"]

        def toggle_custom_entry_state(*args):
            state = "normal" if s.mode.get() == "Custom" else "disabled"
            if hasattr(self, "pn_custom_entry"):
                self.pn_custom_entry.config(state=state)

        s.mode.trace_add("write", toggle_custom_entry_state)

        rb_pn1 = ttk.Radiobutton(
            mode_frame,
            text="Page Number (e.g., 1)",
            variable=s.mode,
            value=MODES[0],
            style="Card.TRadiobutton",
        )
        rb_pn1.pack(anchor="w")
        Tooltip(rb_pn1, TOOLTIP_TEXT.get("hf_mode_page_num"))
        rb_pn2 = ttk.Radiobutton(
            mode_frame,
            text="Page X of Y (e.g., 1 of 10)",
            variable=s.mode,
            value=MODES[1],
            style="Card.TRadiobutton",
        )
        rb_pn2.pack(anchor="w")
        Tooltip(rb_pn2, TOOLTIP_TEXT.get("hf_mode_page_x_of_y"))

        custom_frame = ttk.Frame(mode_frame, style="Card.TFrame")
        custom_frame.pack(fill="x", expand=True)
        rb_pn3 = ttk.Radiobutton(
            custom_frame,
            text="Custom:",
            variable=s.mode,
            value=MODES[2],
            style="Card.TRadiobutton",
        )
        rb_pn3.pack(side="left", anchor="n")
        self.pn_custom_entry = ttk.Entry(custom_frame, textvariable=s.custom_text)
        self.pn_custom_entry.pack(side="left", fill="x", expand=True)
        Tooltip(custom_frame, TOOLTIP_TEXT.get("hf_mode_custom"))

        ttk.Label(options_card, text="Position:", style="Card.TLabel").grid(
            row=2, column=0, sticky="nw", pady=5, padx=(0, 10)
        )
        pos_selector = PositionSelector(
            options_card, variable=s.pos, positions=PAGE_NUMBER_POSITIONS
        )
        pos_selector.grid(row=2, column=1, sticky="w", pady=5)
        Tooltip(pos_selector, TOOLTIP_TEXT.get("hf_position"))

        ttk.Label(options_card, text="Font:", style="Card.TLabel").grid(
            row=3, column=0, sticky="w", pady=5, padx=(0, 10)
        )
        font_frame = ttk.Frame(options_card, style="Card.TFrame")
        font_frame.grid(row=3, column=1, sticky="ew", pady=5)
        font_frame.columnconfigure(0, weight=1)
        combo_font = ttk.Combobox(
            font_frame, textvariable=s.font, values=PDF_FONTS, state="readonly"
        )
        combo_font.grid(row=0, column=0, sticky="ew")
        Tooltip(combo_font, TOOLTIP_TEXT.get("hf_font_combo"))

        ttk.Label(font_frame, text="Size:", style="Card.TLabel").grid(
            row=0, column=1, sticky="w", padx=(10, 5)
        )
        entry_size = ttk.Entry(
            font_frame,
            textvariable=s.font_size,
            width=5,
            validate="key",
            validatecommand=self.vcmd_int,
        )
        entry_size.grid(row=0, column=2, sticky="w")
        Tooltip(entry_size, TOOLTIP_TEXT.get("hf_font_size"))
        btn_color = ttk.Button(
            font_frame, text="Color", command=self.pick_page_number_color
        )
        btn_color.grid(row=0, column=3, sticky="e", padx=(10, 0))
        Tooltip(btn_color, TOOLTIP_TEXT.get("hf_font_color"))

        ttk.Label(options_card, text="Page Range:", style="Card.TLabel").grid(
            row=4, column=0, sticky="w", pady=5, padx=(0, 10)
        )
        page_range_entry = ttk.Entry(
            options_card,
            textvariable=s.page_range,
            validate="key",
            validatecommand=self.vcmd_pagerange,
        )
        page_range_entry.grid(row=4, column=1, sticky="ew", pady=5)
        Tooltip(page_range_entry, TOOLTIP_TEXT.get("hf_page_range"))

        toggle_custom_entry_state()

        self.page_number_button = self._build_footer(
            parent, "page_number", "ADD HEADER/FOOTER", self.process_page_number, row=2
        )

    def _build_toc_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.toc_settings
        self._build_io_card(parent, "toc", s)

        options_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        options_card.grid(row=1, column=0, sticky="ew", pady=10)
        options_card.columnconfigure(1, weight=1)

        ttk.Label(
            options_card,
            text="Table of Contents",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 15))

        ttk.Label(options_card, text="Title:", style="Card.TLabel").grid(
            row=1, column=0, sticky="w", pady=5, padx=(0, 10)
        )
        entry_title = ttk.Entry(options_card, textvariable=s.title)
        entry_title.grid(row=1, column=1, sticky="ew", pady=5)
        Tooltip(entry_title, TOOLTIP_TEXT.get("toc_title"))

        ttk.Label(options_card, text="Font:", style="Card.TLabel").grid(
            row=2, column=0, sticky="w", pady=5, padx=(0, 10)
        )
        combo_font = ttk.Combobox(
            options_card, textvariable=s.font, values=PDF_FONTS, state="readonly"
        )
        combo_font.grid(row=2, column=1, sticky="ew", pady=5)
        Tooltip(combo_font, TOOLTIP_TEXT.get("toc_font"))

        ttk.Label(options_card, text="Font Size:", style="Card.TLabel").grid(
            row=3, column=0, sticky="w", pady=5, padx=(0, 10)
        )
        entry_size = ttk.Entry(
            options_card,
            textvariable=s.font_size,
            width=8,
            validate="key",
            validatecommand=self.vcmd_int,
        )
        entry_size.grid(row=3, column=1, sticky="w", pady=5)
        Tooltip(entry_size, TOOLTIP_TEXT.get("toc_font_size"))

        toggle_frame = ttk.Frame(options_card, style="Card.TFrame")
        toggle_frame.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(15, 0))

        self._create_toggle(
            toggle_frame,
            "Use Dot Leaders",
            s.dot_leaders,
            "toc_dot_leaders",
            anchor="w",
            pady=2,
        )
        self._create_toggle(
            toggle_frame,
            "Don't Bookmark the ToC",
            s.no_bookmark,
            "toc_no_bookmark",
            anchor="w",
            pady=2,
        )

        self.toc_button = self._build_footer(
            parent, "toc", "GENERATE TOC", self.process_toc, row=2
        )

    def _build_metadata_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.meta_settings

        io_frame = ttk.Frame(parent, style="Card.TFrame", padding=20)
        io_frame.grid(row=0, column=0, sticky="ew")
        io_frame.columnconfigure(1, weight=1)
        ttk.Label(io_frame, text="Input", style="Card.TLabel").grid(
            row=0, column=0, sticky="e", padx=(0, 10), pady=(0, 10)
        )
        in_entry = ttk.Entry(io_frame, textvariable=s.input_path)
        in_entry.grid(row=0, column=1, sticky="we", pady=(0, 10))
        btn_browse = ttk.Button(
            io_frame,
            text="Browse",
            command=lambda: self.browse_file(s.input_path),
            width=8,
        )
        btn_browse.grid(row=0, column=2, padx=(5, 0), pady=(0, 10))
        Tooltip(btn_browse, TOOLTIP_TEXT.get("meta_browse_btn"))

        fields_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        fields_card.grid(row=1, column=0, sticky="ew", pady=10)
        fields_card.columnconfigure(1, weight=1)

        fields = [
            ("Title:", s.title, "meta_title"),
            ("Author:", s.author, "meta_author"),
            ("Subject:", s.subject, "meta_subject"),
            ("Keywords:", s.keywords, "meta_keywords"),
        ]
        for i, (label, var, key) in enumerate(fields):
            ttk.Label(fields_card, text=label, style="Card.TLabel").grid(
                row=i, column=0, sticky="w", padx=(0, 10), pady=4
            )
            entry = ttk.Entry(fields_card, textvariable=var)
            entry.grid(row=i, column=1, sticky="ew", pady=4)
            Tooltip(entry, TOOLTIP_TEXT.get(key))

        self.meta_button = self._build_footer(
            parent, "metadata", "SAVE METADATA (OVERWRITE)", self.save_metadata, row=2
        )

    def _build_convert_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.convert_settings
        self._build_io_card(parent, "convert", s, is_dir=True)

        options_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        options_card.grid(row=1, column=0, sticky="ew", pady=10)
        options_card.columnconfigure(1, weight=1)

        ttk.Label(
            options_card,
            text="Output Format",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 15))
        format_frame = ttk.Frame(options_card, style="Card.TFrame")
        format_frame.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 15))
        Tooltip(format_frame, TOOLTIP_TEXT.get("convert_format_btns"))
        for fmt in IMAGE_FORMATS:
            ttk.Radiobutton(
                format_frame,
                text=fmt.upper(),
                variable=s.format,
                value=fmt,
                style="Card.TRadiobutton",
            ).pack(side="left", expand=True, fill="x")

        ttk.Label(
            options_card,
            text="Resolution (DPI)",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(0, 5))
        dpi_frame = ttk.Frame(options_card, style="Card.TFrame")
        dpi_frame.grid(row=3, column=0, columnspan=2, sticky="ew")
        dpi_frame.columnconfigure(0, weight=1)
        Tooltip(dpi_frame, TOOLTIP_TEXT.get("convert_dpi_slider"))
        ttk.Scale(
            dpi_frame,
            from_=72,
            to=600,
            orient="horizontal",
            variable=s.dpi_slider,
            style="Horizontal.TScale",
        ).grid(row=0, column=0, sticky="ew", padx=(0, 15))
        ttk.Entry(
            dpi_frame,
            textvariable=s.dpi,
            width=5,
            validate="key",
            validatecommand=self.vcmd_int,
        ).grid(row=0, column=1, sticky="e")

        self.convert_button = self._build_footer(
            parent, "convert", "CONVERT TO IMAGES", self.process_convert, row=2
        )

    def _build_repair_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.repair_settings
        self._build_io_card(parent, "repair", s)

        info_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        info_card.grid(row=1, column=0, sticky="ew", pady=10)
        ttk.Label(
            info_card,
            text="This tool attempts to repair corrupted or damaged PDF files by rebuilding them. Results may vary.",
            style="Card.TLabel",
            wraplength=1500,
            justify="left",
        ).pack(fill="x")

        self.repair_button = self._build_footer(
            parent, "repair", "ATTEMPT REPAIR", self.process_repair, row=2
        )

    def _build_settings_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        s = self.general_settings
        os = self.output_settings

        appearance_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        appearance_card.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ttk.Label(
            appearance_card,
            text="Appearance",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).pack(anchor="w", pady=(0, 15))
        self._create_toggle(
            appearance_card,
            "Dark Mode",
            s.dark_mode_enabled,
            "settings_dark_mode",
            command=self.toggle_theme,
            anchor="w",
        )

        logging_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        logging_card.grid(row=1, column=0, sticky="ew", pady=10)
        ttk.Label(
            logging_card,
            text="Logging",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).pack(anchor="w", pady=(0, 15))
        self._create_toggle(
            logging_card,
            "Enable File Logging (app.log)",
            s.logging_enabled,
            "settings_logging",
            command=self.configure_logging,
            anchor="w",
        )

        output_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        output_card.grid(row=2, column=0, sticky="ew", pady=10)
        output_card.columnconfigure(1, weight=1)

        ttk.Label(
            output_card,
            text="Default Output",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 15))
        self._create_toggle(
            output_card,
            "Use Default Output Folder",
            os.use_default_folder,
            "settings_use_default_folder",
            layout="grid",
            row=1,
            column=0,
            columnspan=3,
            sticky="w",
            pady=5,
        )

        default_folder_frame = ttk.Frame(output_card, style="Card.TFrame")
        default_folder_frame.grid(
            row=2, column=0, columnspan=3, sticky="ew", pady=(0, 20), padx=(20, 0)
        )
        default_folder_frame.columnconfigure(1, weight=1)
        Tooltip(default_folder_frame, TOOLTIP_TEXT.get("settings_default_folder_entry"))
        ttk.Label(default_folder_frame, text="Folder:", style="Card.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 10)
        )
        self.default_folder_entry = ttk.Entry(
            default_folder_frame, textvariable=os.default_folder
        )
        self.default_folder_entry.grid(row=0, column=1, sticky="ew")
        ttk.Button(
            default_folder_frame,
            text="Browse",
            command=lambda: self.browse_dir(os.default_folder),
        ).grid(row=0, column=2, sticky="e", padx=(10, 0))

        def toggle_default_folder_state(*args):
            state = "normal" if os.use_default_folder.get() else "disabled"
            if hasattr(self, "default_folder_entry"):
                self.default_folder_entry.config(state=state)

        os.use_default_folder.trace_add("write", toggle_default_folder_state)
        toggle_default_folder_state()

        ttk.Label(
            output_card,
            text="Output File Naming",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(10, 15))
        pattern_frame = ttk.Frame(output_card, style="Card.TFrame")
        pattern_frame.grid(row=4, column=0, columnspan=3, sticky="ew", padx=(20, 0))

        ttk.Label(pattern_frame, text="Prefix:", style="Card.TLabel").grid(
            row=0, column=0, sticky="w", pady=2
        )
        entry_prefix = ttk.Entry(pattern_frame, textvariable=os.prefix, width=15)
        entry_prefix.grid(row=0, column=1, sticky="ew", pady=2, padx=5)
        Tooltip(entry_prefix, TOOLTIP_TEXT.get("settings_prefix"))
        ttk.Label(pattern_frame, text="Suffix:", style="Card.TLabel").grid(
            row=0, column=3, sticky="w", pady=2, padx=5
        )
        entry_suffix = ttk.Entry(pattern_frame, textvariable=os.suffix, width=15)
        entry_suffix.grid(row=0, column=4, sticky="ew", pady=2, padx=5)
        Tooltip(entry_suffix, TOOLTIP_TEXT.get("settings_suffix"))

        self._create_toggle(
            pattern_frame,
            "Add Date (YYYY-MM-DD)",
            os.add_date,
            "settings_add_date",
            layout="grid",
            row=1,
            column=0,
            columnspan=5,
            sticky="w",
            pady=5,
        )
        self._create_toggle(
            pattern_frame,
            "Add Time (HH-MM-SS)",
            os.add_time,
            "settings_add_time",
            layout="grid",
            row=2,
            column=0,
            columnspan=5,
            sticky="w",
            pady=5,
        )

        coffee_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        coffee_card.grid(row=3, column=0, sticky="ew", pady=10)
        coffee_card.columnconfigure(1, weight=1)

        try:
            img_data = base64.b64decode(COFFEE_ICON_B64.encode("ascii"))
            resample = (
                Image.Resampling.LANCZOS
                if hasattr(Image, "Resampling")
                else Image.LANCZOS
            )

            pil_img_light = Image.open(BytesIO(img_data)).convert("RGBA")
            pil_img_light = pil_img_light.resize((48, 48), resample)
            self.coffee_icon_light = ImageTk.PhotoImage(pil_img_light)

            r, g, b, a = pil_img_light.split()
            rgb_image = Image.merge("RGB", (r, g, b))
            inverted_rgb = ImageOps.invert(rgb_image)
            r2, g2, b2 = inverted_rgb.split()
            pil_img_dark = Image.merge("RGBA", (r2, g2, b2, a))
            pil_img_dark = pil_img_dark.resize((48, 48), resample)
            self.coffee_icon_dark = ImageTk.PhotoImage(pil_img_dark)

            initial_icon = (
                self.coffee_icon_dark
                if self.general_settings.dark_mode_enabled.get()
                else self.coffee_icon_light
            )
            self.coffee_img_label = ttk.Label(
                coffee_card, image=initial_icon, style="Card.TLabel", cursor="hand2"
            )
            self.coffee_img_label.grid(row=0, column=0, rowspan=2, padx=(0, 15))
            self.coffee_img_label.bind("<Button-1>", self.open_coffee_link)
            self.coffee_img_label.image = initial_icon
            Tooltip(self.coffee_img_label, TOOLTIP_TEXT.get("settings_buy_coffee"))

        except Exception:
            logger.warning("Could not load coffee icon", exc_info=True)
            self.coffee_img_label = ttk.Label(
                coffee_card,
                text="☕",
                style="Card.TLabel",
                font=(styles.FONT_FAMILY, 24),
            )
            self.coffee_img_label.grid(row=0, column=0, rowspan=2, padx=(0, 15))

        coffee_label = ttk.Label(
            coffee_card,
            text="If you enjoy using my app, please consider supporting its development.",
            style="Card.TLabel",
            wraplength=600,
        )
        coffee_label.grid(row=0, column=1, sticky="w")

        link_label = ttk.Label(
            coffee_card,
            text="Buy me a coffee",
            style="Card.TLabel",
            foreground=self.palette.get("ACCENT"),
            cursor="hand2",
        )
        link_label.grid(row=1, column=1, sticky="w")
        link_label.bind("<Button-1>", self.open_coffee_link)
        Tooltip(link_label, TOOLTIP_TEXT.get("settings_buy_coffee"))

        updates_card = ttk.Frame(parent, style="Card.TFrame", padding=20)
        updates_card.grid(row=4, column=0, sticky="ew", pady=10)
        updates_card.columnconfigure(0, weight=1)
        ttk.Label(
            updates_card,
            text="Updates",
            font=(styles.FONT_FAMILY, 14, "bold"),
            style="Card.TLabel",
        ).pack(anchor="w", pady=(0, 15))
        btn_updates = ttk.Button(
            updates_card,
            text="Check for Updates",
            command=self.check_for_updates,
            style="Outline.TButton",
        )
        btn_updates.pack(anchor="w")
        Tooltip(btn_updates, TOOLTIP_TEXT.get("settings_check_updates"))

    def open_coffee_link(self, event=None):
        webbrowser.open_new("https://www.buymeacoffee.com/deminimis")

    def check_for_updates(self, event=None):
        webbrowser.open_new("https://github.com/deminimis/minimalpdfcompress/releases")

    def _update_compress_options(self, *args):
        mode = self.compress_settings.compress_mode.get()
        is_lossy = mode == "Compression"
        is_lossless = mode == "Lossless"
        is_pdfa = mode == "PDF/A"

        lossy_state = "normal" if is_lossy else "disabled"
        pdfa_state = "normal" if is_pdfa else "disabled"

        if hasattr(self, "dpi_slider"):
            self.dpi_slider.grid(row=1, column=0, sticky="ew", padx=(0, 10))
            self.dpi_entry.grid(row=1, column=1, sticky="w")
            self.pdfa_dpi_slider.grid_forget()
            self.pdfa_dpi_entry.grid_forget()

            self.dpi_slider.config(state=lossy_state)
            self.dpi_entry.config(state=lossy_state)

            if is_pdfa:
                self.dpi_slider.grid_forget()
                self.dpi_entry.grid_forget()
                self.pdfa_dpi_slider.grid(row=1, column=0, sticky="ew", padx=(0, 10))
                self.pdfa_dpi_entry.grid(row=1, column=1, sticky="w")
                self.pdfa_dpi_slider.config(state=pdfa_state)
                self.pdfa_dpi_entry.config(state=pdfa_state)

        if hasattr(self, "bicubic_check"):
            self.bicubic_check.config(state=lossy_state)

        if hasattr(self, "safe_mode_check"):
            self.safe_mode_check.config(state=lossy_state)
            if not is_lossy:
                self.compress_settings.safe_mode.set(False)

        if hasattr(self, "lossless_enc_check"):
            self.lossless_enc_check.config(state=lossy_state)
            if not is_lossy:
                self.compress_settings.lossless_encoding.set(False)

        if hasattr(self, "preserve_ocr_check"):
            self.preserve_ocr_check.config(state=lossy_state)
            if not is_lossy:
                self.compress_settings.preserve_ocr.set(True)

        if hasattr(self, "downsample_threshold_check"):
            self.downsample_threshold_check.config(state=lossy_state)
        if hasattr(self, "detect_duplicate_images_check"):
            self.detect_duplicate_images_check.config(state=lossy_state)
        if hasattr(self, "grayscale_check"):
            self.grayscale_check.config(state=lossy_state)
        if hasattr(self, "cmyk_check"):
            self.cmyk_check.config(state=lossy_state)
        if hasattr(self, "quantize_toggle"):
            self.quantize_toggle.config(state=lossy_state)
            if not is_lossy:
                self.compress_settings.quantize_colors.set(False)

        if hasattr(self, "true_lossless_check"):
            self.true_lossless_check.config(
                state="normal" if is_lossless else "disabled"
            )
            if not is_lossless:
                self.compress_settings.true_lossless.set(False)

        if hasattr(self, "pdfa_compress_check"):
            self.pdfa_compress_check.config(state=pdfa_state)
            if not is_pdfa:
                self.compress_settings.pdfa_compression.set(False)

        if not is_lossy:
            self.compress_settings.use_bicubic.set(False)
            self.compress_settings.convert_to_grayscale.set(False)
            self.compress_settings.convert_to_cmyk.set(False)

    def toggle_password_visibility(self):
        show = "" if self.password_settings.show_passwords.get() else "*"
        if hasattr(self, "pass_encrypt_user_entry"):
            self.pass_encrypt_user_entry.config(show=show)
        if hasattr(self, "pass_encrypt_owner_entry"):
            self.pass_encrypt_owner_entry.config(show=show)
        if hasattr(self, "pass_decrypt_entry"):
            self.pass_decrypt_entry.config(show=show)

    def _update_compress_output_path(self, *args):
        if not self.compress_settings.files:
            return

        first_file = Path(self.compress_settings.files[0])
        os_settings = self.output_settings

        if os_settings.use_default_folder.get() and os_settings.default_folder.get():
            output_dir = Path(os_settings.default_folder.get())
        else:
            output_dir = first_file.parent

        suffix = os_settings.suffix.get() or "_compressed"

        try:
            all_same_parent = all(
                Path(f).parent == first_file.parent
                for f in self.compress_settings.files
            )
        except (TypeError, ValueError):
            all_same_parent = False

        if all_same_parent and first_file.parent.name:
            output_folder_name = f"{first_file.parent.name}{suffix}"
        else:
            output_folder_name = f"compressed_batch{suffix}"

        output_p = output_dir / output_folder_name
        self.compress_settings.output_path.set(str(output_p))

    def _update_output_path(self, in_var, out_var, is_folder=False, is_dir=False):
        in_path_str = in_var.get()
        if not in_path_str:
            return

        try:
            p = Path(in_path_str)
            os_settings = self.output_settings

            if (
                os_settings.use_default_folder.get()
                and os_settings.default_folder.get()
            ):
                output_dir = Path(os_settings.default_folder.get())
            else:
                output_dir = p.parent

            if is_dir:
                output_p = output_dir / f"{p.stem}_output"
                out_var.set(str(output_p))
                return

            if p.is_file():
                filename = ""
                if os_settings.prefix.get():
                    filename += os_settings.prefix.get()

                filename += p.stem

                if os_settings.suffix.get():
                    filename += os_settings.suffix.get()

                if os_settings.add_date.get():
                    filename += f"_{datetime.now().strftime('%Y-%m-%d')}"

                if os_settings.add_time.get():
                    filename += f"_{datetime.now().strftime('%H-%M-%S')}"

                filename += p.suffix

                output_p = output_dir / filename
                out_var.set(str(output_p))
            elif p.is_dir():
                suffix = os_settings.suffix.get() or "_processed"
                output_p = output_dir / f"{p.name}{suffix}.pdf"
                out_var.set(str(output_p))

        except (OSError, ValueError, tk.TclError) as e:
            logger.warning(f"Could not auto-set output path for {in_path_str}: {e}")

    def check_tools(self):
        tools = [
            ("gs_path", backend.find_ghostscript, "Ghostscript", True),
            ("cpdf_path", backend.find_cpdf, "cpdf", False),
            ("ect_path", backend.find_ect, "ECT", False),
        ]
        for attr, finder, name, critical in tools:
            try:
                setattr(self, attr, finder())
            except ToolNotFound as e:
                if critical:
                    self.status.set(f"Error: {e}")
                    messagebox.showerror(
                        "Tool Not Found",
                        f"{e}\nThe application may not function correctly.",
                        parent=self.root,
                    )
                else:
                    logger.warning(f"{name} not found: {e}")

    def start_task(self, button, target_func, args, status_var):
        if self.active_process_button:
            messagebox.showwarning(
                "Busy", "A process is already running.", parent=self.root
            )
            return
        self.active_process_button = button
        button.config(state="disabled")

        self.active_status_var = status_var
        self.active_status_var.set("Starting...")

        self.compress_progress_status.set("Starting...")
        self.main_progress_bar.start(10)
        self.overall_progress_var.set(0)

        thread = threading.Thread(target=target_func, args=args, daemon=True)
        thread.start()

    def on_task_complete(self, message):
        self.status.set("Ready")
        self.compress_progress_status.set(message)
        if self.active_status_var:
            self.active_status_var.set(message)
            self.active_status_var = None

        match = re.search(r"\(([-]?\d+\.\d+)%\)", message)
        if match:
            percent_saved = float(match.group(1))
            self.compression_ratio_var.set(percent_saved)
        elif (
            "increased" in message
            or "did not decrease" in message
            or "No change" in message
        ):
            self.compression_ratio_var.set(0.0)

        if "Error" in message:
            messagebox.showerror("Error", message, parent=self.root)

        self.main_progress_bar.stop()
        self.main_progress_bar["value"] = 0

        if self.active_process_button:
            self.active_process_button.config(state="normal")
            self.active_process_button = None

    def _update_preview(
        self, pdf_path, canvas, page_num=0, rotate_angle=0, page_number_options=None
    ):
        if not pdf_path:
            canvas.delete("all")
            return

        operation = "rotate"
        options = {"angle": rotate_angle}

        if page_number_options:
            operation = "page_number"
            options = page_number_options

        args = (pdf_path, page_num, operation, options)
        threading.Thread(
            target=self._render_thread_target, args=(args, canvas), daemon=True
        ).start()

    def _render_thread_target(self, args, canvas):
        try:
            pdf_path, _, operation, options = args
            image = backend.generate_preview(
                self.gs_path, self.cpdf_path, pdf_path, operation, options
            )
            self.root.after(0, self._display_preview_image, image, canvas)
        except Exception:
            logger.exception("Error in render thread")
            self.root.after(0, self._display_preview_image, None, canvas)

    def _display_preview_image(self, pil_image, canvas):
        canvas.delete("all")
        canvas.update_idletasks()

        canvas_width = canvas.winfo_width()
        canvas_height = canvas.winfo_height()

        if pil_image:
            img_width, img_height = pil_image.size
            ratio = min(canvas_width / img_width, canvas_height / img_height)
            new_width = int(img_width * ratio)
            new_height = int(img_height * ratio)

            resample_method = (
                Image.Resampling.LANCZOS
                if hasattr(Image, "Resampling")
                else Image.ANTIALIAS
            )
            resized_image = pil_image.resize((new_width, new_height), resample_method)

            photo_image = ImageTk.PhotoImage(resized_image)
            self._preview_image_cache[id(canvas)] = photo_image
            canvas.create_image(
                canvas_width / 2, canvas_height / 2, anchor=tk.CENTER, image=photo_image
            )
        else:
            if canvas_width > 1 and canvas_height > 1:
                canvas.create_text(
                    canvas_width / 2,
                    canvas_height / 2,
                    text="Preview N/A",
                    anchor=tk.CENTER,
                    fill=self.palette.get("DISABLED"),
                )

    def _debounce_trigger(self, callback, delay=300):
        if self._preview_job is not None:
            self.root.after_cancel(self._preview_job)
        self._preview_job = self.root.after(delay, callback)

    def _trigger_rotate_preview(self, *args):
        self._debounce_trigger(self._execute_rotate_preview)

    def _execute_rotate_preview(self):
        s = self.rotate_settings
        angle = ROTATION_MAP.get(s.angle.get(), 0)
        self._update_preview(
            s.input_path.get(), self.rotate_preview_canvas, rotate_angle=angle
        )

    def _trigger_stamp_preview(self, *args):
        self._debounce_trigger(self._execute_stamp_preview)

    def _execute_stamp_preview(self):
        s = self.stamp_settings
        if not s.input_path.get():
            self.stamp_preview_canvas.delete("all")
            return

        stamp_opts = {
            "pos": s.pos.get(),
            "opacity": s.opacity.get(),
            "on_top": s.on_top.get(),
        }

        text_content = self._get_stamp_text_content()

        mode_opts = {
            "image_path": s.image_path.get(),
            "image_scale": s.image_scale.get() / 100.0,
            "text": text_content,
            "font": s.font.get(),
            "size": s.font_size.get(),
            "color": self._hex_to_cpdf_color(s.font_color.get()),
            "bates_start": s.bates_start.get() if s.bates_enabled.get() else None,
        }
        options = {
            "stamp_opts": stamp_opts,
            "mode": s.mode.get(),
            "mode_opts": mode_opts,
        }

        def render_stamp_preview():
            image = backend.generate_preview(
                self.gs_path, self.cpdf_path, s.input_path.get(), "stamp", options
            )
            self.root.after(
                0, self._display_preview_image, image, self.stamp_preview_canvas
            )

        threading.Thread(target=render_stamp_preview, daemon=True).start()

    def _trigger_page_number_preview(self, *args):
        self._debounce_trigger(self._execute_page_number_preview)

    def _execute_page_number_preview(self):
        s = self.page_number_settings
        if not s.input_path.get():
            self.page_number_preview_canvas.delete("all")
            return

        text_map = {
            "Page Number": "%Page",
            "Page X of Y": "%Page of %EndPage",
            "Custom": s.custom_text.get(),
        }
        options = {
            "text": text_map.get(s.mode.get(), ""),
            "pos": s.pos.get(),
            "font": s.font.get(),
            "font_size": s.font_size.get(),
            "color": self._hex_to_cpdf_color(s.font_color.get()),
            "page_range": s.page_range.get(),
        }

        def render_hf_preview():
            image = backend.generate_preview(
                self.gs_path, self.cpdf_path, s.input_path.get(), "page_number", options
            )
            self.root.after(
                0, self._display_preview_image, image, self.page_number_preview_canvas
            )

        threading.Thread(target=render_hf_preview, daemon=True).start()

    def update_merge_view(self):
        if not self.merge_tree:
            return
        self.merge_tree.delete(*self.merge_tree.get_children())
        for file_path in self.merge_settings.files:
            metadata = backend.get_pdf_metadata(file_path)
            self.merge_tree.insert(
                "",
                "end",
                values=(metadata["name"], metadata["pages"], metadata["size"]),
            )

    def clear_merge_list(self):
        self.merge_settings.files.clear()
        self.update_merge_view()

    def update_compress_view(self):
        if not self.compress_tree:
            return
        self.compress_tree.delete(*self.compress_tree.get_children())
        for file_path in self.compress_settings.files:
            metadata = backend.get_pdf_metadata(file_path)
            self.compress_tree.insert(
                "",
                "end",
                values=(metadata["name"], metadata["pages"], metadata["size"]),
            )

    def clear_compress_list(self):
        self.compress_settings.files.clear()
        self.update_compress_view()
        self._update_compress_output_path()

    def remove_merge_file(self):
        selected_items = self.merge_tree.selection()
        if not selected_items:
            return
        indices_to_remove = [self.merge_tree.index(item) for item in selected_items]
        for index in sorted(indices_to_remove, reverse=True):
            del self.merge_settings.files[index]
        self.update_merge_view()

    def remove_compress_file(self):
        selected_items = self.compress_tree.selection()
        if not selected_items:
            return
        indices_to_remove = [self.compress_tree.index(item) for item in selected_items]
        for index in sorted(indices_to_remove, reverse=True):
            del self.compress_settings.files[index]
        self.update_compress_view()
        self._update_compress_output_path()

    def move_merge_up(self):
        selected_items = self.merge_tree.selection()
        if not selected_items:
            return
        for item in selected_items:
            index = self.merge_tree.index(item)
            if index > 0:
                self.merge_settings.files.insert(
                    index - 1, self.merge_settings.files.pop(index)
                )
        self.update_merge_view()

    def move_merge_down(self):
        selected_items = self.merge_tree.selection()
        if not selected_items:
            return
        for item in reversed(selected_items):
            index = self.merge_tree.index(item)
            if index < len(self.merge_settings.files) - 1:
                self.merge_settings.files.insert(
                    index + 1, self.merge_settings.files.pop(index)
                )
        self.update_merge_view()

    def pick_stamp_color(self):
        color_code = colorchooser.askcolor(title="Choose color")
        if color_code and color_code[1]:
            self.stamp_settings.font_color.set(color_code[1])

    def pick_page_number_color(self):
        color_code = colorchooser.askcolor(title="Choose color")
        if color_code and color_code[1]:
            self.page_number_settings.font_color.set(color_code[1])

    def load_metadata(self, *args):
        s = self.meta_settings
        pdf_path = s.input_path.get()
        if pdf_path and Path(pdf_path).exists() and self.cpdf_path:
            try:
                info = backend.run_metadata_task(META_LOAD, pdf_path, self.cpdf_path)
                s.title.set(info.get("title", ""))
                s.author.set(info.get("author", ""))
                s.subject.set(info.get("subject", ""))
                s.keywords.set(info.get("keywords", ""))
                self.tab_statuses["metadata"].set(
                    f"Loaded metadata from {Path(pdf_path).name}"
                )
            except Exception as e:
                logger.exception("Error loading metadata")
                self.tab_statuses["metadata"].set(f"Error loading metadata: {e}")
        else:
            s.title.set("")
            s.author.set("")
            s.subject.set("")
            s.keywords.set("")

    def save_metadata(self):
        s = self.meta_settings
        pdf_path = s.input_path.get()
        if not pdf_path or not Path(pdf_path).exists():
            messagebox.showerror(
                "Error", "Please select a valid PDF file first.", parent=self.root
            )
            return

        if messagebox.askyesno(
            "Confirm Overwrite",
            "This will modify the metadata of the original file. Are you sure you want to continue?",
            parent=self.root,
        ):
            try:
                metadata_dict = {
                    "title": s.title.get(),
                    "author": s.author.get(),
                    "subject": s.subject.get(),
                    "keywords": s.keywords.get(),
                }
                backend.run_metadata_task(
                    META_SAVE, pdf_path, self.cpdf_path, metadata_dict
                )
                self.tab_statuses["metadata"].set("Metadata saved successfully.")
            except Exception as e:
                logger.exception("Error saving metadata")
                self.tab_statuses["metadata"].set(f"Error saving metadata: {e}")
                messagebox.showerror(
                    "Error", f"Could not save metadata: {e}", parent=self.root
                )

    def process_compression(self):
        s = self.compress_settings

        if not self.compress_settings.files:
            messagebox.showerror(
                "Input Error",
                "Please add one or more PDF files to the list.",
                parent=self.root,
            )
            return
        if not s.output_path.get():
            messagebox.showerror(
                "Input Error", "Please specify an output folder.", parent=self.root
            )
            return

        params = {
            "gs_path": self.gs_path,
            "cpdf_path": self.cpdf_path,
            "ect_path": self.ect_path,
            "output_path": s.output_path.get(),
            "mode": s.compress_mode.get(),
            "dpi": s.dpi.get(),
            "pdfa_dpi": s.pdfa_dpi.get(),
            "darken_text": s.darken_text.get(),
            "strip_metadata": s.strip_metadata.get(),
            "remove_interactive": s.remove_interactive.get(),
            "remove_open_action": s.remove_open_action.get(),
            "fast_web_view": s.fast_web_view.get(),
            "use_bicubic": s.use_bicubic.get(),
            "safe_mode": s.safe_mode.get(),
            "downsample_threshold_enabled": s.downsample_threshold_enabled.get(),
            "detect_duplicate_images": s.detect_duplicate_images.get(),
            "quantize_colors": s.quantize_colors.get(),
            "quantize_level": s.quantize_level.get(),
            "convert_to_grayscale": s.convert_to_grayscale.get(),
            "convert_to_cmyk": s.convert_to_cmyk.get(),
            "only_if_smaller": s.only_if_smaller.get(),
            "fast_mode": s.fast_mode.get(),
            "true_lossless": s.true_lossless.get(),
            "pdfa_compression": s.pdfa_compression.get(),
            "lossless_encoding": s.lossless_encoding.get(),
            "preserve_ocr": s.preserve_ocr.get(),
            "delete_original": s.delete_original.get(),
            "input_files": self.compress_settings.files,
        }

        self.start_task(
            self.compress_button,
            backend.run_compress_task,
            args=(params, "batch", self.progress_queue),
            status_var=self.compress_progress_status,
        )

    def process_merge(self):
        s = self.merge_settings
        if not s.files or not s.output_path.get():
            messagebox.showerror(
                "Input Error",
                "Please add files to merge and specify an output path.",
                parent=self.root,
            )
            return
        self.start_task(
            self.merge_button,
            backend.run_merge_task,
            args=(s.files, s.output_path.get(), self.progress_queue),
            status_var=self.tab_statuses["merge"],
        )

    def _start_if_valid(
        self, settings_obj, out_field, button, task_func, args_tuple, status_key
    ):
        in_val = settings_obj.input_path.get()
        out_val = getattr(settings_obj, out_field).get()
        if not in_val or not out_val:
            messagebox.showerror(
                "Input Error",
                "Please select an input file and an output path/directory.",
                parent=self.root,
            )
            return
        self.start_task(
            button, task_func, args=args_tuple, status_var=self.tab_statuses[status_key]
        )

    def process_split(self):
        s = self.split_settings
        self._start_if_valid(
            s,
            "output_dir",
            self.split_button,
            backend.run_split_task,
            (
                s.input_path.get(),
                s.output_dir.get(),
                s.mode.get(),
                s.value.get(),
                self.progress_queue,
            ),
            "split",
        )

    def process_rotate(self):
        s = self.rotate_settings
        angle = ROTATION_MAP.get(s.angle.get(), 0)
        self._start_if_valid(
            s,
            "output_path",
            self.rotate_button,
            backend.run_rotate_task,
            (s.input_path.get(), s.output_path.get(), angle, self.progress_queue),
            "rotate",
        )

    def process_delete_pages(self):
        s = self.delete_settings
        self._start_if_valid(
            s,
            "output_path",
            self.delete_button,
            backend.run_delete_pages_task,
            (
                s.input_path.get(),
                s.output_path.get(),
                s.page_range.get(),
                self.progress_queue,
            ),
            "delete",
        )

    def _process_password(self, mode, button):
        s = self.password_settings
        params = {
            "input_path": s.input_path.get(),
            "output_path": s.output_path.get(),
            "mode": mode,
        }
        if mode == "add":
            params.update(
                {
                    "user_password": s.user_password.get(),
                    "owner_password": s.owner_password.get(),
                    "allow_printing": s.allow_printing.get(),
                    "allow_modification": s.allow_modification.get(),
                    "allow_copy_and_extract": s.allow_copy_and_extract.get(),
                    "allow_annotations_and_forms": s.allow_annotations_and_forms.get(),
                }
            )
        elif mode == "remove":
            params["user_password"] = s.decrypt_password.get()
        self._start_if_valid(
            s,
            "output_path",
            button,
            backend.run_password_task,
            (params, self.progress_queue),
            "password",
        )

    def process_encrypt(self):
        self._process_password("add", self.encrypt_button)

    def process_decrypt(self):
        self._process_password("remove", self.decrypt_button)

    def process_stamp(self):
        s = self.stamp_settings
        stamp_opts = {
            "pos": s.pos.get(),
            "opacity": s.opacity.get(),
            "on_top": s.on_top.get(),
        }
        mode = s.mode.get()
        mode_opts = {
            "image_path": s.image_path.get(),
            "image_scale": s.image_scale.get() / 100.0,
            "text": self._get_stamp_text_content(),
            "font": s.font.get(),
            "size": s.font_size.get(),
            "color": self._hex_to_cpdf_color(s.font_color.get()),
            "bates_start": s.bates_start.get() if s.bates_enabled.get() else None,
        }
        self._start_if_valid(
            s,
            "output_path",
            self.stamp_button,
            backend.run_stamp_task,
            (
                s.input_path.get(),
                s.output_path.get(),
                stamp_opts,
                self.cpdf_path,
                self.progress_queue,
                mode,
                mode_opts,
            ),
            "stamp",
        )

    def process_page_number(self):
        s = self.page_number_settings
        text_map = {
            "Page Number": "%Page",
            "Page X of Y": "%Page of %EndPage",
            "Custom": s.custom_text.get(),
        }
        options = {
            "text": text_map.get(s.mode.get(), ""),
            "pos": s.pos.get(),
            "font": s.font.get(),
            "font_size": s.font_size.get(),
            "color": self._hex_to_cpdf_color(s.font_color.get()),
            "page_range": s.page_range.get(),
        }
        self._start_if_valid(
            s,
            "output_path",
            self.page_number_button,
            backend.run_page_number_task,
            (
                s.input_path.get(),
                s.output_path.get(),
                self.cpdf_path,
                self.progress_queue,
                options,
            ),
            "page_number",
        )

    def process_toc(self):
        s = self.toc_settings
        options = {
            "title": s.title.get(),
            "font": s.font.get(),
            "font_size": s.font_size.get(),
            "dot_leaders": s.dot_leaders.get(),
            "no_bookmark": s.no_bookmark.get(),
        }
        self._start_if_valid(
            s,
            "output_path",
            self.toc_button,
            backend.run_toc_task,
            (
                self.cpdf_path,
                s.input_path.get(),
                s.output_path.get(),
                options,
                self.progress_queue,
            ),
            "toc",
        )

    def process_convert(self):
        s = self.convert_settings
        options = {"format": s.format.get(), "dpi": s.dpi.get()}
        self._start_if_valid(
            s,
            "output_dir",
            self.convert_button,
            backend.run_pdf_to_image_task,
            (
                self.gs_path,
                s.input_path.get(),
                s.output_dir.get(),
                options,
                self.progress_queue,
            ),
            "convert",
        )

    def process_repair(self):
        s = self.repair_settings
        self._start_if_valid(
            s,
            "output_path",
            self.repair_button,
            backend.run_repair_task,
            (s.input_path.get(), s.output_path.get(), self.progress_queue),
            "repair",
        )

    def setup_drag_and_drop(self):
        if IS_WINDOWS:
            windnd.hook_dropfiles(self.root, func=self._handle_drop)

    def _handle_drop(self, files):
        try:
            paths = [f.decode("utf-8") for f in files]
            if not paths:
                return

            main_tab_text = self.main_notebook.tab(self.main_notebook.select(), "text")

            if main_tab_text == "Compress":
                pdf_files = [p for p in paths if p.lower().endswith(".pdf")]
                folders = [p for p in paths if Path(p).is_dir()]

                if folders:
                    for folder in folders:
                        self.browse_folder_compress(folder)
                elif pdf_files:
                    self.browse_files_compress(pdf_files)

            elif main_tab_text == "Utilities":
                util_tab_text = self.utilities_notebook.tab(
                    self.utilities_notebook.select(), "text"
                )
                if util_tab_text == "Merge":
                    pdf_files = [p for p in paths if p.lower().endswith(".pdf")]
                    self.merge_settings.files.extend(pdf_files)
                    self.update_merge_view()
                else:
                    var_map = {
                        "Split/Extract": self.split_settings.input_path,
                        "Rotate": self.rotate_settings.input_path,
                        "Delete Pages": self.delete_settings.input_path,
                        "Password": self.password_settings.input_path,
                        "Stamp/Watermark": self.stamp_settings.input_path,
                        "Header/Footer": self.page_number_settings.input_path,
                        "Table of Contents": self.toc_settings.input_path,
                        "Metadata": self.meta_settings.input_path,
                        "PDF to Image": self.convert_settings.input_path,
                        "PDF Repair": self.repair_settings.input_path,
                    }
                    first_pdf = next(
                        (p for p in paths if p.lower().endswith(".pdf")), None
                    )
                    input_path_to_set = first_pdf if first_pdf else paths[0]
                    if util_tab_text in var_map:
                        var_map[util_tab_text].set(input_path_to_set)
        except Exception:
            logger.exception("Drag and drop failed")

    def toggle_theme(self):
        mode = "dark" if self.general_settings.dark_mode_enabled.get() else "light"
        self.palette = styles.apply_theme(self.root, mode)
        self._update_widget_colors()

    def _update_widget_colors(self):
        self.root.configure(bg=self.palette.get("BG"))
        for frame in self.tab_frames.values():
            if isinstance(frame, ScrolledFrame):
                frame.update_colors(self.palette)
        for toggle in self.toggles:
            toggle.update_colors(self.palette)
        if hasattr(self, "gauge"):
            self.gauge.update_colors(self.palette)
        if hasattr(self, "dpi_slider"):
            self.dpi_slider.update_colors(self.palette)
        if hasattr(self, "pdfa_dpi_slider"):
            self.pdfa_dpi_slider.update_colors(self.palette)
        for drop_zone in self.drop_zones.values():
            drop_zone.update_colors(self.palette)
        canvases = [
            getattr(self, "rotate_preview_canvas", None),
            getattr(self, "delete_preview_canvas", None),
            getattr(self, "stamp_preview_canvas", None),
            getattr(self, "page_number_preview_canvas", None),
        ]
        for canvas in canvases:
            if canvas:
                canvas.configure(
                    bg=self.palette.get("WIDGET_BG"),
                    highlightbackground=self.palette.get("BORDER"),
                )

        if self.coffee_img_label:
            icon = (
                self.coffee_icon_dark
                if self.general_settings.dark_mode_enabled.get()
                else self.coffee_icon_light
            )
            self.coffee_img_label.config(image=icon)
            self.coffee_img_label.image = icon
