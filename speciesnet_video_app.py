import warnings

warnings.filterwarnings("ignore", message="pkg_resources is deprecated")

import ctypes
import json
import os
import re
import sys
import tempfile
import threading
import tkinter as tk
from collections import defaultdict
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import cv2
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --- KONFIGURACJA ---
COUNTRY_CODE = "POL"  # ISO 3166-1 alpha-3 dla Polski
VIDEO_EXTENSIONS = {".mp4", ".avi", ".mov", ".mkv", ".wmv", ".m4v"}

# Słowa kluczowe określające poszukiwane "zwierzę małe" (dopasowanie w nazwie angielskiej)
SMALL_ANIMAL_KEYWORDS = ("vole", "mouse", "mice", "rodent", "rodentia", "squirrel")

# Etykiety puste / niebędące zwierzętami
BLANK_LABELS = {"", "blank", "empty", "no cv result", "unknown"}
NON_ANIMAL_LABELS = {"human", "vehicle"}
GENERIC_ANIMAL_LABELS = {"animal", "mammal", "mammalia", "bird", "aves", "vertebrate"}

# --- PALETA CIEMNEGO MOTYWU ---
COLORS = {
    "bg_main": "#0f141c",
    "bg_card": "#171e2b",
    "bg_input": "#101620",
    "border": "#283347",
    "fg_text": "#e6edf3",
    "fg_muted": "#8b98b1",
    "accent": "#22c55e",
    "accent_hover": "#16a34a",
    "accent_active": "#15803d",
    "danger": "#ef4444",
    "danger_hover": "#dc2626",
    "btn_sec": "#243044",
    "btn_sec_hover": "#31415c",
    "progress": "#38bdf8",
    "tag_tak": "#4ade80",
    "tag_inne": "#fbbf24",
    "tag_nie": "#94a3b8",
    "tag_err": "#f87171",
    "tag_info": "#7dd3fc",
}


def enable_windows_dpi_awareness() -> None:
    """Zapobiega rozmyciu czcionek na ekranach o wysokim skalowaniu w Windows."""
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass


def natural_sort_key(value: Path | str | int) -> list[tuple[int, int | str]]:
    """
    Klucz sortowania naturalnego: 1, 2, ..., 10, ..., 200 (oraz CAM_2 przed CAM_10).
    Krotki (0, int) i (1, str) zapobiegają błędom porównania przy mieszanych nazwach plików.
    """
    text = value.stem if isinstance(value, Path) else str(value)
    parts = re.split(r"(\d+)", text)
    return [
        (0, int(part)) if part.isdigit() else (1, part.lower())
        for part in parts
        if part
    ]


def format_video_id(stem: str) -> int | str:
    """Konwertuje czyste numery ID (np. '1'..'200') na int, zachowując zera wiodące (np. '001')."""
    if stem.isdigit() and (stem == "0" or not stem.startswith("0")):
        return int(stem)
    return stem


def clean_species_name(raw_label: str) -> str:
    """Wyciąga czytelną nazwę gatunku/grupy z taksonomicznego ciągu SpeciesNet."""
    if not raw_label:
        return ""
    parts = [p.strip() for p in str(raw_label).split(";") if p.strip()]
    return parts[-1] if parts else ""


def is_small_animal(species_name: str) -> bool:
    """Sprawdza, czy rozpoznana nazwa należy do grupy: vole, mouse, rodent, squirrel."""
    name_lower = species_name.lower()
    return any(keyword in name_lower for keyword in SMALL_ANIMAL_KEYWORDS)


def extract_predictions_from_item(pred_item: dict) -> list[tuple[str, float]]:
    """
    Odczytuje klasyfikacje z pojedynczej klatki.
    Obsługuje zarówno SpeciesNet 5.x (processed_classification), jak i 4.x (prediction).
    """
    results: list[tuple[str, float]] = []

    detections = pred_item.get("detections") or []
    for det in detections:
        proc = det.get("processed_classification")
        if isinstance(proc, dict) and proc.get("class"):
            cls_name = clean_species_name(proc.get("class", ""))
            score = float(proc.get("score", det.get("conf", 0.0)))
            results.append((cls_name, score))

    if not results and pred_item.get("prediction"):
        cls_name = clean_species_name(pred_item.get("prediction", ""))
        score = float(pred_item.get("prediction_score", 0.0))
        results.append((cls_name, score))

    return results


def pick_best_species(hits: dict[str, list[float]]) -> tuple[str, float]:
    """
    Wybiera najbardziej wiarygodny gatunek z wykrytych na klatkach filmu.
    Preferuje konkretne gatunki nad ogólnym 'animal', a następnie najwyższą pewność.
    """
    specific = {k: v for k, v in hits.items() if k.lower() not in GENERIC_ANIMAL_LABELS}
    pool = specific if specific else hits

    best_name = max(
        pool.keys(),
        key=lambda name: (max(pool[name]), len(pool[name])),
    )
    return best_name, max(pool[best_name])


def extract_frames(video_path: Path, output_dir: Path, interval_sec: float) -> list[str]:
    """Wyciąga klatki z filmu w zadanym odstępie czasowym (w sekundach)."""
    cap = cv2.VideoCapture(str(video_path))
    if not cap.isOpened():
        raise RuntimeError(f"Nie można otworzyć pliku wideo: {video_path.name}")

    fps = cap.get(cv2.CAP_PROP_FPS)
    if not fps or fps != fps or fps <= 0:
        fps = 25.0

    frame_step = max(1, int(round(fps * interval_sec)))
    frame_paths: list[str] = []
    frame_idx = 0
    saved_idx = 0

    try:
        while True:
            ret, frame = cap.read()
            if not ret:
                break
            if frame_idx % frame_step == 0:
                out_file = output_dir / f"frame_{saved_idx:05d}.jpg"
                cv2.imwrite(str(out_file), frame)
                frame_paths.append(str(out_file))
                saved_idx += 1
            frame_idx += 1
    finally:
        cap.release()

    return frame_paths


def save_to_excel(rows: list[dict], output_path: Path) -> None:
    """Zapisuje wyniki posortowane rosnąco po video_ID do sformatowanego pliku Excel."""
    sorted_rows = sorted(rows, key=lambda r: natural_sort_key(r["video_ID"]))
    df = pd.DataFrame(sorted_rows)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Wyniki")
        ws = writer.sheets["Wyniki"]

        # Zamrożenie nagłówka i autofiltr
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        # Styl wiersza nagłówkowego
        header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 24

        # Kolorowanie kolumny 'present'
        present_styles = {
            "tak": (
                PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"),
                Font(bold=True, color="166534"),
            ),
            "inne": (
                PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid"),
                Font(bold=True, color="92400E"),
            ),
            "nie": (
                PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid"),
                Font(color="475569"),
            ),
            "błąd": (
                PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"),
                Font(bold=True, color="991B1B"),
            ),
        }

        present_col_idx = list(df.columns).index("present") + 1
        for row_idx in range(2, len(df) + 2):
            cell = ws.cell(row=row_idx, column=present_col_idx)
            val = str(cell.value).lower()
            if val in present_styles:
                fill, font = present_styles[val]
                cell.fill = fill
                cell.font = font
                cell.alignment = Alignment(horizontal="center", vertical="center")

        # Dopasowanie szerokości kolumn
        for col_idx, col_name in enumerate(df.columns, start=1):
            max_len = max(
                len(str(col_name)),
                *(len(str(val)) for val in df[col_name].tolist()),
            )
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 5, 52)


class SpeciesNetVideoApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("SpeciesNet – Analizator Filmów (Polska)")
        self.root.geometry("840x660")
        self.root.minsize(720, 580)
        self.root.configure(bg=COLORS["bg_main"])

        self.model = None
        self.stop_event = threading.Event()
        self.is_running = False

        self.folder_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.interval_var = tk.DoubleVar(value=0.5)
        self.threshold_var = tk.DoubleVar(value=0.75)

        self.font_ui = "Segoe UI" if sys.platform == "win32" else "Helvetica Neue"
        self.font_mono = "Consolas" if sys.platform == "win32" else "Menlo"

        self._configure_styles()
        self._build_ui()

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        style.theme_use("clam")

        style.configure(
            "Dark.TEntry",
            fieldbackground=COLORS["bg_input"],
            foreground=COLORS["fg_text"],
            insertcolor=COLORS["fg_text"],
            bordercolor=COLORS["border"],
            lightcolor=COLORS["border"],
            darkcolor=COLORS["border"],
            padding=(8, 6),
        )
        style.map(
            "Dark.TEntry",
            bordercolor=[("focus", COLORS["progress"])],
            lightcolor=[("focus", COLORS["progress"])],
        )

        style.configure(
            "Dark.TSpinbox",
            fieldbackground=COLORS["bg_input"],
            background=COLORS["btn_sec"],
            foreground=COLORS["fg_text"],
            arrowcolor=COLORS["fg_text"],
            insertcolor=COLORS["fg_text"],
            bordercolor=COLORS["border"],
            lightcolor=COLORS["border"],
            darkcolor=COLORS["border"],
            padding=(6, 5),
        )
        style.map(
            "Dark.TSpinbox",
            bordercolor=[("focus", COLORS["progress"])],
            background=[("active", COLORS["btn_sec_hover"])],
        )

        style.configure(
            "Primary.TButton",
            background=COLORS["accent"],
            foreground="#052e16",
            font=(self.font_ui, 10, "bold"),
            borderwidth=0,
            focusthickness=0,
            padding=(18, 9),
        )
        style.map(
            "Primary.TButton",
            background=[
                ("disabled", "#1e3a29"),
                ("pressed", COLORS["accent_active"]),
                ("active", COLORS["accent_hover"]),
            ],
            foreground=[("disabled", "#4b6b57")],
        )

        style.configure(
            "Danger.TButton",
            background=COLORS["danger"],
            foreground="#ffffff",
            font=(self.font_ui, 10, "bold"),
            borderwidth=0,
            focusthickness=0,
            padding=(16, 9),
        )
        style.map(
            "Danger.TButton",
            background=[
                ("disabled", "#382226"),
                ("active", COLORS["danger_hover"]),
            ],
            foreground=[("disabled", "#7a5359")],
        )

        style.configure(
            "Secondary.TButton",
            background=COLORS["btn_sec"],
            foreground=COLORS["fg_text"],
            font=(self.font_ui, 9, "bold"),
            borderwidth=0,
            focusthickness=0,
            padding=(14, 7),
        )
        style.map(
            "Secondary.TButton",
            background=[
                ("disabled", "#1a2230"),
                ("active", COLORS["btn_sec_hover"]),
            ],
            foreground=[("disabled", COLORS["fg_muted"])],
        )

        style.configure(
            "Dark.Horizontal.TProgressbar",
            troughcolor=COLORS["bg_input"],
            background=COLORS["progress"],
            bordercolor=COLORS["border"],
            lightcolor=COLORS["progress"],
            darkcolor=COLORS["progress"],
            thickness=10,
        )

        style.configure(
            "Dark.Vertical.TScrollbar",
            background=COLORS["btn_sec"],
            troughcolor=COLORS["bg_input"],
            arrowcolor=COLORS["fg_muted"],
            bordercolor=COLORS["bg_input"],
        )
        style.map("Dark.Vertical.TScrollbar", background=[("active", COLORS["btn_sec_hover"])])

    def _create_card(self, parent: tk.Widget, title: str) -> tk.Frame:
        outer = tk.Frame(
            parent,
            bg=COLORS["bg_card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=14,
            pady=11,
        )
        outer.pack(fill=tk.X, pady=(0, 10))

        tk.Label(
            outer,
            text=title,
            bg=COLORS["bg_card"],
            fg=COLORS["fg_muted"],
            font=(self.font_ui, 9, "bold"),
        ).pack(anchor=tk.W, pady=(0, 7))
        return outer

    def _build_ui(self) -> None:
        container = tk.Frame(self.root, bg=COLORS["bg_main"], padx=20, pady=16)
        container.pack(fill=tk.BOTH, expand=True)

        # Nagłówek
        header = tk.Frame(container, bg=COLORS["bg_main"])
        header.pack(fill=tk.X, pady=(0, 14))

        tk.Label(
            header,
            text="SpeciesNet Video Analyzer",
            bg=COLORS["bg_main"],
            fg=COLORS["fg_text"],
            font=(self.font_ui, 16, "bold"),
        ).pack(side=tk.LEFT)

        badge = tk.Label(
            header,
            text="  POLSKA [POL]  •  vole, mouse, rodent, squirrel  ",
            bg="#1c2a3a",
            fg=COLORS["progress"],
            font=(self.font_ui, 9, "bold"),
            pady=4,
        )
        badge.pack(side=tk.RIGHT, pady=(2, 0))

        # Karta 1: Ścieżki plików
        card_paths = self._create_card(container, "ŹRÓDŁO FILMÓW I PLIK WYNIKOWY")

        row1 = tk.Frame(card_paths, bg=COLORS["bg_card"])
        row1.pack(fill=tk.X, pady=(0, 8))
        tk.Label(
            row1,
            text="Folder z filmami:",
            width=16,
            anchor=tk.W,
            bg=COLORS["bg_card"],
            fg=COLORS["fg_text"],
            font=(self.font_ui, 10),
        ).pack(side=tk.LEFT)
        ttk.Entry(row1, textvariable=self.folder_var, style="Dark.TEntry").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10)
        )
        ttk.Button(
            row1, text="Wybierz folder", style="Secondary.TButton", command=self.select_folder
        ).pack(side=tk.RIGHT)

        row2 = tk.Frame(card_paths, bg=COLORS["bg_card"])
        row2.pack(fill=tk.X)
        tk.Label(
            row2,
            text="Plik Excel (.xlsx):",
            width=16,
            anchor=tk.W,
            bg=COLORS["bg_card"],
            fg=COLORS["fg_text"],
            font=(self.font_ui, 10),
        ).pack(side=tk.LEFT)
        ttk.Entry(row2, textvariable=self.output_var, style="Dark.TEntry").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10)
        )
        ttk.Button(
            row2, text="Zapisz jako...", style="Secondary.TButton", command=self.select_output
        ).pack(side=tk.RIGHT)

        # Karta 2: Parametry i przyciski
        card_opts = self._create_card(container, "PARAMETRY ANALIZY")
        opts_row = tk.Frame(card_opts, bg=COLORS["bg_card"])
        opts_row.pack(fill=tk.X)

        tk.Label(
            opts_row,
            text="Klatka co [sek]:",
            bg=COLORS["bg_card"],
            fg=COLORS["fg_text"],
            font=(self.font_ui, 10),
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Spinbox(
            opts_row,
            from_=0.2,
            to=10.0,
            increment=0.1,
            textvariable=self.interval_var,
            width=7,
            style="Dark.TSpinbox",
        ).pack(side=tk.LEFT, padx=(0, 24))

        tk.Label(
            opts_row,
            text="Min. pewność:",
            bg=COLORS["bg_card"],
            fg=COLORS["fg_text"],
            font=(self.font_ui, 10),
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Spinbox(
            opts_row,
            from_=0.10,
            to=0.99,
            increment=0.05,
            textvariable=self.threshold_var,
            width=7,
            style="Dark.TSpinbox",
        ).pack(side=tk.LEFT)

        self.stop_btn = ttk.Button(
            opts_row,
            text="■ Przerwij i zapisz",
            style="Danger.TButton",
            command=self.stop_analysis,
            state=tk.DISABLED,
        )
        self.stop_btn.pack(side=tk.RIGHT)

        self.start_btn = ttk.Button(
            opts_row,
            text="▶ Rozpocznij analizę",
            style="Primary.TButton",
            command=self.start_analysis,
        )
        self.start_btn.pack(side=tk.RIGHT, padx=(0, 10))

        # Pasek postępu + statystyki na żywo
        status_card = tk.Frame(
            container,
            bg=COLORS["bg_card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=14,
            pady=10,
        )
        status_card.pack(fill=tk.X, pady=(0, 10))

        top_status = tk.Frame(status_card, bg=COLORS["bg_card"])
        top_status.pack(fill=tk.X, pady=(0, 6))

        self.status_label = tk.Label(
            top_status,
            text="Gotowy do pracy.",
            bg=COLORS["bg_card"],
            fg=COLORS["fg_text"],
            font=(self.font_ui, 9, "bold"),
        )
        self.status_label.pack(side=tk.LEFT)

        # Liczniki kategorii
        stats_box = tk.Frame(top_status, bg=COLORS["bg_card"])
        stats_box.pack(side=tk.RIGHT)

        self.stat_tak = tk.Label(
            stats_box, text="tak: 0", bg=COLORS["bg_card"], fg=COLORS["tag_tak"],
            font=(self.font_ui, 9, "bold")
        )
        self.stat_tak.pack(side=tk.LEFT, padx=(0, 12))

        self.stat_inne = tk.Label(
            stats_box, text="inne: 0", bg=COLORS["bg_card"], fg=COLORS["tag_inne"],
            font=(self.font_ui, 9, "bold")
        )
        self.stat_inne.pack(side=tk.LEFT, padx=(0, 12))

        self.stat_nie = tk.Label(
            stats_box, text="nie: 0", bg=COLORS["bg_card"], fg=COLORS["tag_nie"],
            font=(self.font_ui, 9, "bold")
        )
        self.stat_nie.pack(side=tk.LEFT)

        self.progress = ttk.Progressbar(
            status_card, mode="determinate", style="Dark.Horizontal.TProgressbar"
        )
        self.progress.pack(fill=tk.X)

        # Dziennik zdarzeń
        log_card = tk.Frame(
            container,
            bg=COLORS["bg_card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=14,
            pady=10,
        )
        log_card.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            log_card,
            text="DZIENNIK ANALIZY",
            bg=COLORS["bg_card"],
            fg=COLORS["fg_muted"],
            font=(self.font_ui, 9, "bold"),
        ).pack(anchor=tk.W, pady=(0, 6))

        log_inner = tk.Frame(log_card, bg=COLORS["bg_input"])
        log_inner.pack(fill=tk.BOTH, expand=True)

        self.log_text = tk.Text(
            log_inner,
            height=12,
            state=tk.DISABLED,
            wrap=tk.WORD,
            bg=COLORS["bg_input"],
            fg=COLORS["fg_text"],
            insertbackground=COLORS["fg_text"],
            relief=tk.FLAT,
            borderwidth=0,
            padx=10,
            pady=8,
            font=(self.font_mono, 9),
        )
        scrollbar = ttk.Scrollbar(
            log_inner,
            orient=tk.VERTICAL,
            command=self.log_text.yview,
            style="Dark.Vertical.TScrollbar",
        )
        self.log_text.configure(yscrollcommand=scrollbar.set)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Kolory tagów w dzienniku
        self.log_text.tag_configure("tak", foreground=COLORS["tag_tak"])
        self.log_text.tag_configure("inne", foreground=COLORS["tag_inne"])
        self.log_text.tag_configure("nie", foreground=COLORS["tag_nie"])
        self.log_text.tag_configure("err", foreground=COLORS["tag_err"])
        self.log_text.tag_configure("info", foreground=COLORS["tag_info"])

    def log(self, message: str, tag: str | None = None) -> None:
        def _append() -> None:
            self.log_text.configure(state=tk.NORMAL)
            if tag:
                self.log_text.insert(tk.END, message + "\n", tag)
            else:
                self.log_text.insert(tk.END, message + "\n")
            self.log_text.see(tk.END)
            self.log_text.configure(state=tk.DISABLED)

        self.root.after(0, _append)

    def clear_log(self) -> None:
        def _clear() -> None:
            self.log_text.configure(state=tk.NORMAL)
            self.log_text.delete("1.0", tk.END)
            self.log_text.configure(state=tk.DISABLED)

        self.root.after(0, _clear)

    def set_status(self, text: str, progress_val: float | None = None) -> None:
        def _update() -> None:
            self.status_label.config(text=text)
            if progress_val is not None:
                self.progress["value"] = progress_val

        self.root.after(0, _update)

    def update_stats(self, counts: dict[str, int]) -> None:
        snapshot = dict(counts)

        def _update() -> None:
            self.stat_tak.config(text=f"tak: {snapshot.get('tak', 0)}")
            self.stat_inne.config(text=f"inne: {snapshot.get('inne', 0)}")
            self.stat_nie.config(text=f"nie: {snapshot.get('nie', 0)}")

        self.root.after(0, _update)

    def select_folder(self) -> None:
        folder = filedialog.askdirectory(title="Wybierz folder z filmami")
        if folder:
            self.folder_var.set(folder)
            if not self.output_var.get():
                default_excel = Path(folder) / "wyniki_speciesnet.xlsx"
                self.output_var.set(str(default_excel))

    def select_output(self) -> None:
        filepath = filedialog.asksaveasfilename(
            title="Zapisz wyniki jako Excel",
            defaultextension=".xlsx",
            filetypes=[("Plik Excel", "*.xlsx")],
        )
        if filepath:
            self.output_var.set(filepath)

    def start_analysis(self) -> None:
        folder = Path(self.folder_var.get().strip())
        output_str = self.output_var.get().strip()

        if not folder.is_dir():
            messagebox.showerror("Błąd", "Wybierz prawidłowy folder z filmami.")
            return
        if not output_str:
            messagebox.showerror("Błąd", "Wskaż ścieżkę zapisu pliku Excel.")
            return

        output_file = Path(output_str)

        self.is_running = True
        self.stop_event.clear()
        self.start_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        self.clear_log()
        self.update_stats({"tak": 0, "inne": 0, "nie": 0})

        worker = threading.Thread(
            target=self._run_worker,
            args=(folder, output_file, self.interval_var.get(), self.threshold_var.get()),
            daemon=True,
        )
        worker.start()

    def stop_analysis(self) -> None:
        if self.is_running:
            self.stop_event.set()
            self.log("Zatrzymywanie po zakończeniu bieżącego filmu...", "info")

    def _finish_ui(self) -> None:
        def _reset() -> None:
            self.is_running = False
            self.start_btn.config(state=tk.NORMAL)
            self.stop_btn.config(state=tk.DISABLED)

        self.root.after(0, _reset)

    def _run_worker(
        self, folder: Path, output_file: Path, interval_sec: float, threshold: float
    ) -> None:
        rows: list[dict] = []
        counts = {"tak": 0, "inne": 0, "nie": 0}
        try:
            # Naturalne sortowanie: 1, 2, ..., 10, ..., 200
            videos = sorted(
                (p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in VIDEO_EXTENSIONS),
                key=natural_sort_key,
            )
            if not videos:
                self.log("Brak plików wideo w wybranym folderze.", "err")
                self.root.after(
                    0, lambda: messagebox.showwarning("Brak filmów", "Nie znaleziono plików wideo.")
                )
                return

            self.log(f"Znaleziono {len(videos)} filmów (posortowane rosnąco). Ładowanie SpeciesNet...", "info")
            self.set_status("Ładowanie modelu SpeciesNet (przy 1. uruchomieniu pobiera wagi)...", 0)

            if self.model is None:
                from speciesnet import DEFAULT_MODEL, SpeciesNet

                self.model = SpeciesNet(DEFAULT_MODEL)
                self.log("Model SpeciesNet załadowany pomyślnie.\n", "info")

            total = len(videos)
            for idx, video_path in enumerate(videos, start=1):
                if self.stop_event.is_set():
                    self.log("\nAnaliza przerwana przez użytkownika.", "info")
                    break

                video_id = format_video_id(video_path.stem)
                self.set_status(
                    f"Analiza [{idx}/{total}]: {video_path.name}", ((idx - 1) / total) * 100
                )

                try:
                    row = self._analyze_single_video(video_path, video_id, interval_sec, threshold)
                except Exception as exc:
                    self.log(f"[{idx}/{total}] {video_path.name} -> BŁĄD: {exc}", "err")
                    row = {
                        "video_ID": video_id,
                        "present": "błąd",
                        "species": f"Błąd odczytu: {exc}",
                        "confidence": 0.0,
                        "all_detected": "",
                    }

                rows.append(row)
                present_val = row["present"]
                if present_val in counts:
                    counts[present_val] += 1
                    self.update_stats(counts)

                tag = present_val if present_val in ("tak", "inne", "nie") else "err"
                self.log(
                    f"[{idx:>3}/{total}] {video_path.name:<22} | present: {present_val:<4} | "
                    f"species: {row['species']} (pewność: {row['confidence']:.2f})",
                    tag,
                )
                self.set_status(f"Zakończono [{idx}/{total}]: {video_path.name}", (idx / total) * 100)

            if rows:
                save_to_excel(rows, output_file)
                self.log(f"\nZapisano wyniki ({len(rows)} wierszy) do:\n{output_file}", "info")
                self.set_status("Zakończono pomyślnie!", 100)
                self.root.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Gotowe",
                        f"Analiza zakończona.\n\n"
                        f"tak: {counts['tak']} | inne: {counts['inne']} | nie: {counts['nie']}\n\n"
                        f"Wyniki zapisano w:\n{output_file}",
                    ),
                )
        except Exception as exc:
            self.log(f"KRYTYCZNY BŁĄD: {exc}", "err")
            self.root.after(0, lambda: messagebox.showerror("Błąd krytyczny", str(exc)))
        finally:
            self._finish_ui()

    def _analyze_single_video(
        self, video_path: Path, video_id: int | str, interval_sec: float, threshold: float
    ) -> dict:
        with tempfile.TemporaryDirectory() as tmp_dir_str:
            tmp_dir = Path(tmp_dir_str)
            frame_paths = extract_frames(video_path, tmp_dir, interval_sec)

            if not frame_paths:
                return {
                    "video_ID": video_id,
                    "present": "nie",
                    "species": "brak klatek",
                    "confidence": 0.0,
                    "all_detected": "",
                }

            temp_json = str(tmp_dir / "preds.json")
            raw_output = self.model.predict(
                filepaths=frame_paths,
                country=COUNTRY_CODE,
                predictions_json=temp_json,
            )
            if raw_output is None and os.path.exists(temp_json):
                with open(temp_json, "r", encoding="utf-8") as f:
                    raw_output = json.load(f)

            predictions = (raw_output or {}).get("predictions", [])

        small_hits: dict[str, list[float]] = defaultdict(list)
        other_hits: dict[str, list[float]] = defaultdict(list)

        for pred_item in predictions:
            for cls_name, score in extract_predictions_from_item(pred_item):
                cls_lower = cls_name.lower()
                if score < threshold or cls_lower in BLANK_LABELS or cls_lower in NON_ANIMAL_LABELS:
                    continue

                if is_small_animal(cls_name):
                    small_hits[cls_name].append(score)
                else:
                    other_hits[cls_name].append(score)

        all_unique = sorted(set(small_hits.keys()) | set(other_hits.keys()))

        if small_hits:
            best_small, best_conf = pick_best_species(small_hits)
            species_text = best_small
            if other_hits:
                best_other, _ = pick_best_species(other_hits)
                species_text = f"{best_small} (inne: {best_other})"
            return {
                "video_ID": video_id,
                "present": "tak",
                "species": species_text,
                "confidence": round(best_conf, 3),
                "all_detected": ", ".join(all_unique),
            }

        if other_hits:
            best_other, best_conf = pick_best_species(other_hits)
            return {
                "video_ID": video_id,
                "present": "inne",
                "species": best_other,
                "confidence": round(best_conf, 3),
                "all_detected": ", ".join(all_unique),
            }

        return {
            "video_ID": video_id,
            "present": "nie",
            "species": "brak",
            "confidence": 0.0,
            "all_detected": "",
        }


if __name__ == "__main__":
    enable_windows_dpi_awareness()
    root = tk.Tk()
    app = SpeciesNetVideoApp(root)
    root.mainloop()