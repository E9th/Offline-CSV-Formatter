"""
Offline CSV Formatter - Main Application
A privacy-first desktop app that converts CSV files to formatted XLSX.
"""

import os
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

# Add src to path for imports
if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys._MEIPASS)
else:
    BASE_DIR = Path(__file__).resolve().parent

sys.path.insert(0, str(BASE_DIR.parent))

from src.engine import convert_csv_to_xlsx, get_csv_preview


# ─── Theme & Constants ────────────────────────────────────────────────────────

APP_NAME = "Offline CSV Formatter"
APP_VERSION = "1.0.0"
WINDOW_WIDTH = 720
WINDOW_HEIGHT = 580
ACCENT_COLOR = "#2563EB"  # Blue
SUCCESS_COLOR = "#16A34A"  # Green
DROP_ZONE_COLOR = "#1E293B"
DROP_ZONE_HOVER = "#334155"


# ─── Settings Window ─────────────────────────────────────────────────────────

class SettingsWindow(ctk.CTkToplevel):
    """Settings dialog for configuring conversion options."""

    def __init__(self, parent, current_settings: dict):
        super().__init__(parent)
        self.title("Settings")
        self.geometry("400x280")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.result = None

        # Center on parent
        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - 400) // 2
        y = parent.winfo_y() + (parent.winfo_height() - 280) // 2
        self.geometry(f"+{x}+{y}")

        # Main frame
        frame = ctk.CTkFrame(self, fg_color="transparent")
        frame.pack(fill="both", expand=True, padx=24, pady=20)

        # Title
        ctk.CTkLabel(
            frame, text="⚙️  Conversion Settings",
            font=ctk.CTkFont(size=18, weight="bold"),
        ).pack(anchor="w", pady=(0, 16))

        # Date Format
        date_frame = ctk.CTkFrame(frame, fg_color="transparent")
        date_frame.pack(fill="x", pady=(0, 12))

        ctk.CTkLabel(
            date_frame, text="Date Format:",
            font=ctk.CTkFont(size=14),
        ).pack(anchor="w")

        self.date_format_var = ctk.StringVar(value=current_settings.get("date_format", "DD/MM/YYYY"))
        date_options = ["DD/MM/YYYY", "MM/DD/YYYY", "YYYY-MM-DD", "YYYY/MM/DD"]
        self.date_menu = ctk.CTkOptionMenu(
            date_frame,
            values=date_options,
            variable=self.date_format_var,
            width=220,
            font=ctk.CTkFont(size=13),
        )
        self.date_menu.pack(anchor="w", pady=(4, 0))

        # Output location
        out_frame = ctk.CTkFrame(frame, fg_color="transparent")
        out_frame.pack(fill="x", pady=(0, 12))

        ctk.CTkLabel(
            out_frame, text="Output Location:",
            font=ctk.CTkFont(size=14),
        ).pack(anchor="w")

        self.output_var = ctk.StringVar(value=current_settings.get("output_location", "Same folder as input"))
        output_options = ["Same folder as input", "Choose folder each time"]
        self.output_menu = ctk.CTkOptionMenu(
            out_frame,
            values=output_options,
            variable=self.output_var,
            width=220,
            font=ctk.CTkFont(size=13),
        )
        self.output_menu.pack(anchor="w", pady=(4, 0))

        # Buttons
        btn_frame = ctk.CTkFrame(frame, fg_color="transparent")
        btn_frame.pack(fill="x", pady=(16, 0))

        ctk.CTkButton(
            btn_frame, text="Cancel", width=100,
            fg_color="gray40", hover_color="gray50",
            command=self.destroy,
        ).pack(side="right", padx=(8, 0))

        ctk.CTkButton(
            btn_frame, text="Save", width=100,
            fg_color=ACCENT_COLOR,
            command=self._save,
        ).pack(side="right")

    def _save(self):
        self.result = {
            "date_format": self.date_format_var.get(),
            "output_location": self.output_var.get(),
        }
        self.destroy()


# ─── Main Application ────────────────────────────────────────────────────────

class App(ctk.CTk):
    """Main application window."""

    def __init__(self):
        super().__init__()

        self.title(APP_NAME)
        self.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
        self.minsize(600, 480)

        # Center window on screen
        self.update_idletasks()
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        x = (screen_w - WINDOW_WIDTH) // 2
        y = (screen_h - WINDOW_HEIGHT) // 2
        self.geometry(f"+{x}+{y}")

        # Settings state
        self.settings = {
            "date_format": "DD/MM/YYYY",
            "output_location": "Same folder as input",
        }
        self.current_file = None
        self._is_converting = False

        # Build UI
        self._build_ui()

        # Setup drag-and-drop via tkdnd
        self._setup_dnd()

    def _build_ui(self):
        """Construct the entire UI layout."""
        # Configure grid
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        # ── Top Bar ──
        top_bar = ctk.CTkFrame(self, height=50, corner_radius=0)
        top_bar.grid(row=0, column=0, sticky="ew")
        top_bar.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            top_bar,
            text=f"📄 {APP_NAME}",
            font=ctk.CTkFont(size=18, weight="bold"),
        ).grid(row=0, column=0, padx=16, pady=12)

        ctk.CTkLabel(
            top_bar,
            text=f"v{APP_VERSION}",
            font=ctk.CTkFont(size=11),
            text_color="gray60",
        ).grid(row=0, column=1, sticky="w", padx=(0, 8))

        settings_btn = ctk.CTkButton(
            top_bar,
            text="⚙️ Settings",
            width=100,
            height=32,
            fg_color="gray30",
            hover_color="gray40",
            font=ctk.CTkFont(size=13),
            command=self._open_settings,
        )
        settings_btn.grid(row=0, column=2, padx=16, pady=12)

        # ── Main Content ──
        content = ctk.CTkFrame(self, fg_color="transparent")
        content.grid(row=1, column=0, sticky="nsew", padx=24, pady=(16, 8))
        content.grid_columnconfigure(0, weight=1)
        content.grid_rowconfigure(0, weight=1)

        # Drop zone
        self.drop_frame = ctk.CTkFrame(
            content,
            fg_color=DROP_ZONE_COLOR,
            corner_radius=16,
            border_width=2,
            border_color="gray40",
        )
        self.drop_frame.grid(row=0, column=0, sticky="nsew")
        self.drop_frame.grid_columnconfigure(0, weight=1)
        self.drop_frame.grid_rowconfigure(0, weight=1)

        inner = ctk.CTkFrame(self.drop_frame, fg_color="transparent")
        inner.place(relx=0.5, rely=0.5, anchor="center")

        self.drop_icon = ctk.CTkLabel(
            inner,
            text="📂",
            font=ctk.CTkFont(size=48),
        )
        self.drop_icon.pack(pady=(0, 8))

        self.drop_label = ctk.CTkLabel(
            inner,
            text="Drag & Drop CSV file here",
            font=ctk.CTkFont(size=18, weight="bold"),
        )
        self.drop_label.pack(pady=(0, 4))

        self.drop_sublabel = ctk.CTkLabel(
            inner,
            text="or click the button below to browse",
            font=ctk.CTkFont(size=13),
            text_color="gray60",
        )
        self.drop_sublabel.pack(pady=(0, 16))

        self.upload_btn = ctk.CTkButton(
            inner,
            text="📁  Upload CSV",
            width=180,
            height=42,
            font=ctk.CTkFont(size=15, weight="bold"),
            fg_color=ACCENT_COLOR,
            hover_color="#1D4ED8",
            command=self._browse_file,
        )
        self.upload_btn.pack()

        # File info label (shown after file is loaded)
        self.file_info_label = ctk.CTkLabel(
            content,
            text="",
            font=ctk.CTkFont(size=12),
            text_color="gray60",
        )
        self.file_info_label.grid(row=1, column=0, pady=(8, 0), sticky="w")

        # ── Bottom Section ──
        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.grid(row=2, column=0, sticky="ew", padx=24, pady=(4, 16))
        bottom.grid_columnconfigure(0, weight=1)

        # Progress bar
        self.progress = ctk.CTkProgressBar(bottom, height=8, corner_radius=4)
        self.progress.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.progress.set(0)

        # Status label
        self.status_label = ctk.CTkLabel(
            bottom,
            text="Ready — waiting for a CSV file",
            font=ctk.CTkFont(size=13),
            text_color="gray60",
        )
        self.status_label.grid(row=1, column=0, sticky="w")

        # Convert button
        self.convert_btn = ctk.CTkButton(
            bottom,
            text="🚀  Convert to XLSX",
            width=180,
            height=40,
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color=SUCCESS_COLOR,
            hover_color="#15803D",
            state="disabled",
            command=self._start_conversion,
        )
        self.convert_btn.grid(row=1, column=1, padx=(16, 0))

    def _setup_dnd(self):
        """Set up drag-and-drop using tkdnd if available, otherwise bind click events on the drop zone."""
        try:
            from tkinterdnd2 import DND_FILES, TkinterDnD
            # Re-initialize with DnD support - this requires the window to be TkinterDnD.Tk
            # Since we inherit ctk.CTk, we try to register drop target on the frame
            self.drop_frame.drop_target_register(DND_FILES)
            self.drop_frame.dnd_bind("<<Drop>>", self._on_drop)
            self.drop_frame.dnd_bind("<<DragEnter>>", self._on_drag_enter)
            self.drop_frame.dnd_bind("<<DragLeave>>", self._on_drag_leave)
        except Exception:
            # DnD not available; the Upload button still works
            # Make the entire drop zone clickable as fallback
            self.drop_frame.bind("<Button-1>", lambda e: self._browse_file())
            self.drop_label.bind("<Button-1>", lambda e: self._browse_file())
            self.drop_sublabel.bind("<Button-1>", lambda e: self._browse_file())
            self.drop_icon.bind("<Button-1>", lambda e: self._browse_file())

    def _on_drag_enter(self, event):
        self.drop_frame.configure(border_color=ACCENT_COLOR, fg_color=DROP_ZONE_HOVER)

    def _on_drag_leave(self, event):
        self.drop_frame.configure(border_color="gray40", fg_color=DROP_ZONE_COLOR)

    def _on_drop(self, event):
        self.drop_frame.configure(border_color="gray40", fg_color=DROP_ZONE_COLOR)
        # Parse dropped file path(s)
        data = event.data
        # Handle paths with spaces wrapped in braces: {/path/to file.csv}
        if data.startswith("{"):
            file_path = data.strip("{}")
        else:
            file_path = data.strip()
            # If multiple files, take the first
            if " " in file_path:
                # Could be space-separated or a path with spaces
                if os.path.exists(file_path):
                    pass
                else:
                    file_path = file_path.split()[0]

        if file_path.lower().endswith(".csv"):
            self._load_file(file_path)
        else:
            messagebox.showwarning("Invalid File", "Please drop a CSV file (.csv)")

    def _browse_file(self):
        """Open file dialog to select a CSV file."""
        if self._is_converting:
            return
        file_path = filedialog.askopenfilename(
            title="Select CSV File",
            filetypes=[("CSV Files", "*.csv"), ("All Files", "*.*")],
        )
        if file_path:
            self._load_file(file_path)

    def _load_file(self, file_path: str):
        """Load and preview a CSV file."""
        self.current_file = file_path
        file_name = Path(file_path).name
        file_size = os.path.getsize(file_path)

        # Format file size
        if file_size < 1024:
            size_str = f"{file_size} B"
        elif file_size < 1024 * 1024:
            size_str = f"{file_size / 1024:.1f} KB"
        else:
            size_str = f"{file_size / (1024 * 1024):.1f} MB"

        # Update UI
        self.drop_icon.configure(text="✅")
        self.drop_label.configure(text=file_name)
        self.drop_sublabel.configure(text="Click 'Upload CSV' to choose a different file")
        self.file_info_label.configure(text=f"📊 File size: {size_str}  •  Path: {file_path}")
        self.convert_btn.configure(state="normal")
        self.status_label.configure(text=f"File loaded: {file_name}", text_color="gray60")
        self.progress.set(0)

    def _start_conversion(self):
        """Begin CSV to XLSX conversion in a background thread."""
        if not self.current_file or self._is_converting:
            return

        self._is_converting = True
        self.convert_btn.configure(state="disabled", text="⏳  Converting...")
        self.upload_btn.configure(state="disabled")
        self.status_label.configure(text="Converting...", text_color="gray60")
        self.progress.set(0)

        # Determine output path
        output_path = None
        if self.settings["output_location"] == "Choose folder each time":
            folder = filedialog.askdirectory(title="Select Output Folder")
            if not folder:
                self._is_converting = False
                self.convert_btn.configure(state="normal", text="🚀  Convert to XLSX")
                self.upload_btn.configure(state="normal")
                self.status_label.configure(text="Conversion cancelled")
                return
            output_path = str(Path(folder) / Path(self.current_file).with_suffix(".xlsx").name)

        # Run conversion in thread to keep UI responsive
        thread = threading.Thread(
            target=self._run_conversion,
            args=(self.current_file, output_path, self.settings["date_format"]),
            daemon=True,
        )
        thread.start()

    def _run_conversion(self, input_path: str, output_path, date_format: str):
        """Run conversion (called from background thread)."""
        try:
            def on_progress(pct):
                self.after(0, lambda p=pct: self.progress.set(p / 100.0))
                self.after(0, lambda p=pct: self.status_label.configure(text=f"Converting... {p}%"))

            result_path = convert_csv_to_xlsx(
                input_path,
                output_path=output_path,
                date_format=date_format,
                progress_callback=on_progress,
            )
            self.after(0, lambda: self._on_conversion_done(result_path))
        except Exception as e:
            self.after(0, lambda: self._on_conversion_error(str(e)))

    def _on_conversion_done(self, output_path: str):
        """Handle successful conversion."""
        self._is_converting = False
        self.progress.set(1.0)
        self.convert_btn.configure(state="normal", text="🚀  Convert to XLSX")
        self.upload_btn.configure(state="normal")
        self.status_label.configure(
            text=f"✅ Saved: {Path(output_path).name}",
            text_color=SUCCESS_COLOR,
        )
        self.drop_icon.configure(text="🎉")
        self.drop_label.configure(text="Conversion Complete!")
        self.drop_sublabel.configure(text=f"Output: {output_path}")

    def _on_conversion_error(self, error_msg: str):
        """Handle conversion error."""
        self._is_converting = False
        self.progress.set(0)
        self.convert_btn.configure(state="normal", text="🚀  Convert to XLSX")
        self.upload_btn.configure(state="normal")
        self.status_label.configure(text=f"❌ Error: {error_msg}", text_color="#EF4444")
        messagebox.showerror("Conversion Error", f"An error occurred:\n\n{error_msg}")

    def _open_settings(self):
        """Open the settings dialog."""
        if self._is_converting:
            return
        dialog = SettingsWindow(self, self.settings)
        self.wait_window(dialog)
        if dialog.result:
            self.settings.update(dialog.result)


# ─── Entry Point ──────────────────────────────────────────────────────────────

def main():
    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("blue")

    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
