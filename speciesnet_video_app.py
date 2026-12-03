import warnings

warnings.filterwarnings("ignore", message="pkg_resources is deprecated")

import ctypes
import inspect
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
import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --- KONFIGURACJA ---
COUNTRY_CODE = "POL"  # ISO 3166-1 alpha-3 dla Polski
VIDEO_EXTENSIONS = {".mp4", ".avi", ".mov", ".mkv", ".wmv", ".m4v"}
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff"}

# Maksymalna rozdzielczość generowanego filmu .mp4 (zapobiega zawieszaniu kodeka na zdjęciach 16-24 MP)
MAX_VIDEO_WIDTH = 1920
MAX_VIDEO_HEIGHT = 1080

# Liczba klatek/zdjęć wysyłanych do SpeciesNet w jednej paczce (pozwala na płynny postęp i szybkie przerwanie)
AI_CHUNK_SIZE = 4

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


def natural_sort_key(
    value: Path | str | int,
) -> tuple[list[tuple[int, int | str]], str]:
    """
    Klucz sortowania naturalnego po nazwie:
    np. F000001 < F000023 < F000041 oraz 1 < 2 < 10 < 200.
    """
    text = value.stem if isinstance(value, Path) else str(value)
    parts = re.split(r"(\d+)", text)
    tokens: list[tuple[int, int | str]] = [
        (0, int(part)) if part.isdigit() else (1, part.lower())
        for part in parts
        if part
    ]
    return tokens, text.lower()


def natural_relpath_sort_key(
    folder: Path, root: Path
) -> list[tuple[list[tuple[int, int | str]], str]]:
    """Sortuje naturalnie ścieżki podfolderów względem folderu głównego."""
    if folder == root:
        return [natural_sort_key(folder.name)]
    return [natural_sort_key(part) for part in folder.relative_to(root).parts]


def format_video_id(name: str) -> int | str:
    """
    Konwertuje czyste numery ID (np. '1'..'200') na int.
    Nazwy z literami lub zerami wiodącymi (np. 'F000001', 'EV00003') pozostają bez zmian.
    """
    if name.isdigit() and (name == "0" or not name.startswith("0")):
        return int(name)
    return name


def sanitize_filename(name: str) -> str:
    """Usuwa znaki niedozwolone w nazwach plików na Windows/macOS."""
    return re.sub(r'[<>:"/\\|?*]', "_", name).strip() or "film"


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
    Odczytuje klasyfikacje z pojedynczego obrazu.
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
    Wybiera najbardziej wiarygodny gatunek z wykrytych na klatkach/zdjęciach.
    Preferuje konkretne gatunki nad ogólnym 'animal', a następnie najwyższą pewność.
    """
    specific = {k: v for k, v in hits.items() if k.lower() not in GENERIC_ANIMAL_LABELS}
    pool = specific if specific else hits

    best_name = max(
        pool.keys(),
        key=lambda name: (max(pool[name]), len(pool[name])),
    )
    return best_name, max(pool[best_name])


def summarize_predictions(predictions: list[dict], threshold: float) -> dict:
    """Zamienia surowe predykcje SpeciesNet na pola present / species / confidence / all_detected."""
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
            "present": "tak",
            "species": species_text,
            "confidence": round(best_conf, 3),
            "all_detected": ", ".join(all_unique),
        }

    if other_hits:
        best_other, best_conf = pick_best_species(other_hits)
        return {
            "present": "inne",
            "species": best_other,
            "confidence": round(best_conf, 3),
            "all_detected": ", ".join(all_unique),
        }

    return {
        "present": "nie",
        "species": "brak",
        "confidence": 0.0,
        "all_detected": "",
    }


def extract_frames(
    video_path: Path,
    output_dir: Path,
    interval_sec: float,
    stop_event: threading.Event | None = None,
) -> tuple[list[str], bool]:
    """Wyciąga klatki z filmu w zadanym odstępie czasowym z możliwością przerwania."""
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
    interrupted = False

    try:
        while True:
            if stop_event is not None and stop_event.is_set():
                interrupted = True
                break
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

    return frame_paths, interrupted


def imread_unicode(image_path: Path) -> np.ndarray | None:
    """Bezpiecznie wczytuje zdjęcie w OpenCV również ze ścieżek z polskimi znakami."""
    try:
        data = np.fromfile(str(image_path), dtype=np.uint8)
        if data.size == 0:
            return None
        return cv2.imdecode(data, cv2.IMREAD_COLOR)
    except Exception:
        return None


def compute_video_dimensions(width: int, height: int) -> tuple[int, int]:
    """Skaluje wymiary filmu do maks. Full HD i wymusza parzyste wartości wymagane przez kodeki."""
    if width > MAX_VIDEO_WIDTH or height > MAX_VIDEO_HEIGHT:
        scale = min(MAX_VIDEO_WIDTH / width, MAX_VIDEO_HEIGHT / height)
        width = int(width * scale)
        height = int(height * scale)
    width = max(2, width - (width % 2))
    height = max(2, height - (height % 2))
    return width, height


def discover_photo_folders(
    root_folder: Path, exclude_dir: Path | None = None
) -> list[tuple[Path, list[Path]]]:
    """
    Przeszukuje folder główny i wszystkie podfoldery w poszukiwaniu folderów ze zdjęciami.
    Pomija ukryte foldery/pliki (zaczynające się od kropki) oraz folder zapisu filmów.
    """
    found: list[tuple[Path, list[Path]]] = []
    exclude_resolved = exclude_dir.resolve() if exclude_dir else None

    for dirpath, dirnames, filenames in os.walk(root_folder):
        current = Path(dirpath)

        dirnames[:] = [
            d
            for d in dirnames
            if not d.startswith(".")
            and (
                exclude_resolved is None
                or (current / d).resolve() != exclude_resolved
            )
        ]

        if exclude_resolved is not None and current.resolve() == exclude_resolved:
            continue

        images = [
            current / fname
            for fname in filenames
            if not fname.startswith(".")
            and Path(fname).suffix.lower() in IMAGE_EXTENSIONS
        ]
        if images:
            found.append((current, images))

    found.sort(key=lambda item: natural_relpath_sort_key(item[0], root_folder))
    return found


def create_video_from_images(
    image_paths: list[Path],
    output_video_path: Path,
    duration_sec: float,
    stop_event: threading.Event | None = None,
    progress_cb=None,
) -> tuple[int, float, bool]:
    """
    Tworzy film .mp4 ze zdjęć o dokładnie zadanej długości (duration_sec),
    skalując klatki do maks. Full HD. Obsługuje natychmiastowe przerywanie i raportowanie postępu.
    """
    duration_sec = max(0.5, float(duration_sec))

    valid_paths: list[Path] = []
    first_frame = None
    for p in image_paths:
        if stop_event is not None and stop_event.is_set():
            return 0, 0.0, True
        if first_frame is None:
            img = imread_unicode(p)
            if img is not None:
                first_frame = img
                valid_paths.append(p)
        else:
            valid_paths.append(p)

    if first_frame is None or not valid_paths:
        raise RuntimeError("Brak poprawnych zdjęć do złożenia filmu.")

    orig_h, orig_w = first_frame.shape[:2]
    width, height = compute_video_dimensions(orig_w, orig_h)
    if orig_w != width or orig_h != height:
        first_frame = cv2.resize(first_frame, (width, height), interpolation=cv2.INTER_AREA)

    n_images = len(valid_paths)
    effective_fps = n_images / duration_sec

    out_fps = 25.0 if effective_fps <= 25.0 else min(effective_fps, 60.0)
    total_frames = max(1, int(round(duration_sec * out_fps)))

    output_video_path.parent.mkdir(parents=True, exist_ok=True)
    fourcc = cv2.VideoWriter_fourcc(*"mp4v")
    writer = cv2.VideoWriter(str(output_video_path), fourcc, out_fps, (width, height))

    if not writer.isOpened():
        raise RuntimeError(
            f"Nie udało się utworzyć pliku wideo: {output_video_path.name} "
            "(sprawdź uprawnienia lub znaki w ścieżce)."
        )

    cached_idx = 0
    cached_frame = first_frame
    last_good_frame = first_frame
    interrupted = False

    try:
        for frame_idx in range(total_frames):
            if stop_event is not None and stop_event.is_set():
                interrupted = True
                break

            img_idx = min(n_images - 1, int(frame_idx * n_images / total_frames))
            if img_idx != cached_idx:
                img = imread_unicode(valid_paths[img_idx])
                if img is not None:
                    if img.shape[1] != width or img.shape[0] != height:
                        img = cv2.resize(img, (width, height), interpolation=cv2.INTER_AREA)
                    cached_frame = img
                    last_good_frame = img
                else:
                    cached_frame = last_good_frame
                cached_idx = img_idx

            writer.write(cached_frame)

            if progress_cb is not None and (frame_idx % 15 == 0 or frame_idx == total_frames - 1):
                progress_cb(frame_idx + 1, total_frames)
    finally:
        writer.release()

    if interrupted and output_video_path.exists():
        try:
            output_video_path.unlink()
        except OSError:
            pass

    return n_images, effective_fps, interrupted


def save_to_excel(rows: list[dict], output_path: Path) -> None:
    """Zapisuje wyniki posortowane rosnąco po nazwie video_ID do sformatowanego pliku Excel."""
    sorted_rows = sorted(rows, key=lambda r: natural_sort_key(r["video_ID"]))
    df = pd.DataFrame(sorted_rows)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Wyniki")
        ws = writer.sheets["Wyniki"]

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 24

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

        if "present" in df.columns:
            present_col_idx = list(df.columns).index("present") + 1
            for row_idx in range(2, len(df) + 2):
                cell = ws.cell(row=row_idx, column=present_col_idx)
                val = str(cell.value).lower()
                if val in present_styles:
                    fill, font = present_styles[val]
                    cell.fill = fill
                    cell.font = font
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        for col_idx, col_name in enumerate(df.columns, start=1):
            max_len = max(
                len(str(col_name)),
                *(len(str(val)) for val in df[col_name].tolist()),
            )
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 5, 52)


class SpeciesNetVideoApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("SpeciesNet – Analizator Filmów i Zdjęć z Fotopułapek (Polska)")
        self.root.geometry("880x740")
        self.root.minsize(760, 640)
        self.root.configure(bg=COLORS["bg_main"])

        self.model = None
        self.predict_params: set[str] = set()
        self.stop_event = threading.Event()
        self.is_running = False

        # Zmienne – Tryb 1 (Filmy)
        self.folder_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.interval_var = tk.DoubleVar(value=0.5)
        self.threshold_var = tk.DoubleVar(value=0.75)

        # Zmienne – Tryb 2 (Foldery ze zdjęciami z fotopułapki)
        self.photo_root_var = tk.StringVar()
        self.photo_video_out_var = tk.StringVar()
        self.photo_excel_out_var = tk.StringVar()
        self.photo_duration_var = tk.DoubleVar(value=10.0)
        self.photo_threshold_var = tk.DoubleVar(value=0.75)
        self.photo_make_video_var = tk.BooleanVar(value=True)
        self.photo_run_ai_var = tk.BooleanVar(value=True)

        self.font_ui = "Segoe UI" if sys.platform == "win32" else "Helvetica Neue"
        self.font_mono = "Consolas" if sys.platform == "win32" else "Menlo"

        self._configure_styles()
        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _on_close(self) -> None:
        self.stop_event.set()
        self.root.destroy()

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        style.theme_use("clam")

        style.configure(
            "Dark.TNotebook",
            background=COLORS["bg_main"],
            borderwidth=0,
            tabmargins=[0, 0, 0, 0],
        )
        style.configure(
            "Dark.TNotebook.Tab",
            background=COLORS["bg_card"],
            foreground=COLORS["fg_muted"],
            font=(self.font_ui, 10, "bold"),
            padding=(18, 9),
            borderwidth=0,
            focuscolor=COLORS["bg_card"],
        )
        style.map(
            "Dark.TNotebook.Tab",
            background=[("selected", COLORS["btn_sec"]), ("active", "#1f293b")],
            foreground=[("selected", COLORS["progress"]), ("active", COLORS["fg_text"])],
        )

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
            "Dark.TCheckbutton",
            background=COLORS["bg_card"],
            foreground=COLORS["fg_text"],
            font=(self.font_ui, 9),
            indicatorbackground=COLORS["bg_input"],
            indicatorforeground=COLORS["accent"],
            bordercolor=COLORS["border"],
            focuscolor=COLORS["bg_card"],
        )
        style.map(
            "Dark.TCheckbutton",
            background=[("active", COLORS["bg_card"])],
            indicatorbackground=[("selected", COLORS["accent"])],
            indicatorforeground=[("selected", "#052e16")],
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
            pady=10,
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
        container = tk.Frame(self.root, bg=COLORS["bg_main"], padx=20, pady=14)
        container.pack(fill=tk.BOTH, expand=True)

        header = tk.Frame(container, bg=COLORS["bg_main"])
        header.pack(fill=tk.X, pady=(0, 12))

        tk.Label(
            header,
            text="SpeciesNet Analyzer",
            bg=COLORS["bg_main"],
            fg=COLORS["fg_text"],
            font=(self.font_ui, 16, "bold"),
        ).pack(side=tk.LEFT)

        tk.Label(
            header,
            text="  POLSKA [POL]  •  vole, mouse, rodent, squirrel  ",
            bg="#1c2a3a",
            fg=COLORS["progress"],
            font=(self.font_ui, 9, "bold"),
            pady=4,
        ).pack(side=tk.RIGHT, pady=(2, 0))

        self.notebook = ttk.Notebook(container, style="Dark.TNotebook")
        self.notebook.pack(fill=tk.X, pady=(0, 8))

        tab_videos = tk.Frame(self.notebook, bg=COLORS["bg_main"], pady=10)
        tab_photos = tk.Frame(self.notebook, bg=COLORS["bg_main"], pady=10)

        self.notebook.add(tab_videos, text="  Tryb 1: Analiza filmów  ")
        self.notebook.add(tab_photos, text="  Tryb 2: Zdjęcia z fotopułapki → Film + Analiza  ")

        self._build_mode1_tab(tab_videos)
        self._build_mode2_tab(tab_photos)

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
            height=11,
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

        self.log_text.tag_configure("tak", foreground=COLORS["tag_tak"])
        self.log_text.tag_configure("inne", foreground=COLORS["tag_inne"])
        self.log_text.tag_configure("nie", foreground=COLORS["tag_nie"])
        self.log_text.tag_configure("err", foreground=COLORS["tag_err"])
        self.log_text.tag_configure("info", foreground=COLORS["tag_info"])

    def _build_mode1_tab(self, parent: tk.Frame) -> None:
        card_paths = self._create_card(parent, "ŹRÓDŁO FILMÓW I PLIK WYNIKOWY")

        row1 = tk.Frame(card_paths, bg=COLORS["bg_card"])
        row1.pack(fill=tk.X, pady=(0, 8))
        tk.Label(
            row1, text="Folder z filmami:", width=18, anchor=tk.W,
            bg=COLORS["bg_card"], fg=COLORS["fg_text"], font=(self.font_ui, 10)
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
            row2, text="Plik Excel (.xlsx):", width=18, anchor=tk.W,
            bg=COLORS["bg_card"], fg=COLORS["fg_text"], font=(self.font_ui, 10)
        ).pack(side=tk.LEFT)
        ttk.Entry(row2, textvariable=self.output_var, style="Dark.TEntry").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10)
        )
        ttk.Button(
            row2, text="Zapisz jako...", style="Secondary.TButton", command=self.select_output
        ).pack(side=tk.RIGHT)

        card_opts = self._create_card(parent, "PARAMETRY ANALIZY FILMÓW (SORT. ROSNĄCO PO NAZWIE)")
        opts_row = tk.Frame(card_opts, bg=COLORS["bg_card"])
        opts_row.pack(fill=tk.X)

        tk.Label(
            opts_row, text="Klatka co [sek]:", bg=COLORS["bg_card"],
            fg=COLORS["fg_text"], font=(self.font_ui, 10)
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Spinbox(
            opts_row, from_=0.2, to=10.0, increment=0.1,
            textvariable=self.interval_var, width=7, style="Dark.TSpinbox"
        ).pack(side=tk.LEFT, padx=(0, 22))

        tk.Label(
            opts_row, text="Min. pewność:", bg=COLORS["bg_card"],
            fg=COLORS["fg_text"], font=(self.font_ui, 10)
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Spinbox(
            opts_row, from_=0.10, to=0.99, increment=0.05,
            textvariable=self.threshold_var, width=7, style="Dark.TSpinbox"
        ).pack(side=tk.LEFT)

        self.stop_btn1 = ttk.Button(
            opts_row, text="■ Przerwij i zapisz", style="Danger.TButton",
            command=self.stop_analysis, state=tk.DISABLED
        )
        self.stop_btn1.pack(side=tk.RIGHT)

        self.start_btn1 = ttk.Button(
            opts_row, text="▶ Rozpocznij analizę", style="Primary.TButton",
            command=self.start_mode1
        )
        self.start_btn1.pack(side=tk.RIGHT, padx=(0, 10))

    def _build_mode2_tab(self, parent: tk.Frame) -> None:
        card_paths = self._create_card(parent, "FOLDERY ZE ZDJĘCIAMI Z FOTOPUŁAPKI")

        r1 = tk.Frame(card_paths, bg=COLORS["bg_card"])
        r1.pack(fill=tk.X, pady=(0, 7))
        tk.Label(
            r1, text="Folder główny zdjęć:", width=18, anchor=tk.W,
            bg=COLORS["bg_card"], fg=COLORS["fg_text"], font=(self.font_ui, 10)
        ).pack(side=tk.LEFT)
        ttk.Entry(r1, textvariable=self.photo_root_var, style="Dark.TEntry").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10)
        )
        ttk.Button(
            r1, text="Wybierz folder", style="Secondary.TButton", command=self.select_photo_root
        ).pack(side=tk.RIGHT)

        r2 = tk.Frame(card_paths, bg=COLORS["bg_card"])
        r2.pack(fill=tk.X, pady=(0, 7))
        tk.Label(
            r2, text="Folder na filmy .mp4:", width=18, anchor=tk.W,
            bg=COLORS["bg_card"], fg=COLORS["fg_text"], font=(self.font_ui, 10)
        ).pack(side=tk.LEFT)
        ttk.Entry(r2, textvariable=self.photo_video_out_var, style="Dark.TEntry").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10)
        )
        ttk.Button(
            r2, text="Wybierz folder", style="Secondary.TButton", command=self.select_photo_video_out
        ).pack(side=tk.RIGHT)

        r3 = tk.Frame(card_paths, bg=COLORS["bg_card"])
        r3.pack(fill=tk.X)
        tk.Label(
            r3, text="Plik Excel (.xlsx):", width=18, anchor=tk.W,
            bg=COLORS["bg_card"], fg=COLORS["fg_text"], font=(self.font_ui, 10)
        ).pack(side=tk.LEFT)
        ttk.Entry(r3, textvariable=self.photo_excel_out_var, style="Dark.TEntry").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10)
        )
        ttk.Button(
            r3, text="Zapisz jako...", style="Secondary.TButton", command=self.select_photo_excel_out
        ).pack(side=tk.RIGHT)

        card_opts = self._create_card(parent, "USTAWIENIA FILMU I ANALIZY (SORT. ROSNĄCO PO NAZWIE)")

        top_row = tk.Frame(card_opts, bg=COLORS["bg_card"])
        top_row.pack(fill=tk.X, pady=(0, 9))

        tk.Label(
            top_row, text="Czas filmiku [sek]:", bg=COLORS["bg_card"],
            fg=COLORS["fg_text"], font=(self.font_ui, 10)
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Spinbox(
            top_row, from_=1.0, to=300.0, increment=1.0,
            textvariable=self.photo_duration_var, width=7, style="Dark.TSpinbox"
        ).pack(side=tk.LEFT, padx=(0, 22))

        tk.Label(
            top_row, text="Min. pewność:", bg=COLORS["bg_card"],
            fg=COLORS["fg_text"], font=(self.font_ui, 10)
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Spinbox(
            top_row, from_=0.10, to=0.99, increment=0.05,
            textvariable=self.photo_threshold_var, width=7, style="Dark.TSpinbox"
        ).pack(side=tk.LEFT)

        self.stop_btn2 = ttk.Button(
            top_row, text="■ Przerwij i zapisz", style="Danger.TButton",
            command=self.stop_analysis, state=tk.DISABLED
        )
        self.stop_btn2.pack(side=tk.RIGHT)

        self.start_btn2 = ttk.Button(
            top_row, text="▶ Przetwórz foldery", style="Primary.TButton",
            command=self.start_mode2
        )
        self.start_btn2.pack(side=tk.RIGHT, padx=(0, 10))

        chk_row = tk.Frame(card_opts, bg=COLORS["bg_card"])
        chk_row.pack(fill=tk.X)

        ttk.Checkbutton(
            chk_row, text="Twórz film (.mp4) z każdego folderu",
            variable=self.photo_make_video_var, style="Dark.TCheckbutton"
        ).pack(side=tk.LEFT, padx=(0, 20))

        ttk.Checkbutton(
            chk_row, text="Analizuj zdjęcia przez SpeciesNet (Excel)",
            variable=self.photo_run_ai_var, style="Dark.TCheckbutton"
        ).pack(side=tk.LEFT)

    # --- POMOCNICZE UI ---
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

    def _set_running_ui(self, running: bool) -> None:
        self.is_running = running

        def _apply() -> None:
            start_state = tk.DISABLED if running else tk.NORMAL
            stop_state = tk.NORMAL if running else tk.DISABLED
            self.start_btn1.config(state=start_state)
            self.start_btn2.config(state=start_state)
            self.stop_btn1.config(state=stop_state, text="■ Przerwij i zapisz")
            self.stop_btn2.config(state=stop_state, text="■ Przerwij i zapisz")

        self.root.after(0, _apply)

    def _ensure_model_loaded(self) -> None:
        if self.model is None:
            self.log("Ładowanie modelu SpeciesNet (przy 1. uruchomieniu pobiera wagi)...", "info")
            self.set_status("Ładowanie modelu SpeciesNet...", 0)
            from speciesnet import DEFAULT_MODEL, SpeciesNet

            self.model = SpeciesNet(DEFAULT_MODEL)
            try:
                self.predict_params = set(inspect.signature(self.model.predict).parameters.keys())
            except Exception:
                self.predict_params = set()
            self.log("Model SpeciesNet załadowany pomyślnie.\n", "info")

    def _predict_images_chunked(
        self,
        image_paths: list[str],
        tmp_dir: Path,
        status_prefix: str,
        base_progress: float,
        progress_span: float,
    ) -> tuple[list[dict], bool]:
        """
        Uruchamia SpeciesNet w małych paczkach (po AI_CHUNK_SIZE obrazów),
        dzięki czemu pasek postępu aktualizuje się na żywo, a przerwanie działa w kilka sekund.
        """
        all_preds: list[dict] = []
        total_imgs = len(image_paths)
        if total_imgs == 0:
            return all_preds, False

        for start in range(0, total_imgs, AI_CHUNK_SIZE):
            if self.stop_event.is_set():
                return all_preds, True

            chunk = image_paths[start : start + AI_CHUNK_SIZE]
            done_after = min(start + len(chunk), total_imgs)
            pct = base_progress + progress_span * (start / total_imgs)
            self.set_status(
                f"{status_prefix} – SpeciesNet ({start + 1}–{done_after}/{total_imgs})...",
                pct,
            )

            temp_json = str(tmp_dir / f"preds_{start}.json")
            kwargs: dict = {
                "filepaths": chunk,
                "country": COUNTRY_CODE,
                "predictions_json": temp_json,
            }
            if "batch_size" in self.predict_params:
                kwargs["batch_size"] = min(AI_CHUNK_SIZE, len(chunk))
            if "progress_bars" in self.predict_params:
                kwargs["progress_bars"] = False

            raw_output = self.model.predict(**kwargs)
            if raw_output is None and os.path.exists(temp_json):
                with open(temp_json, "r", encoding="utf-8") as f:
                    raw_output = json.load(f)

            chunk_preds = (raw_output or {}).get("predictions", [])
            all_preds.extend(chunk_preds)

            pct_done = base_progress + progress_span * (done_after / total_imgs)
            self.set_status(
                f"{status_prefix} – SpeciesNet ({done_after}/{total_imgs})",
                pct_done,
            )

        return all_preds, self.stop_event.is_set()

    # --- DIALOGI WYBORU PLIKÓW ---
    def select_folder(self) -> None:
        folder = filedialog.askdirectory(title="Wybierz folder z filmami")
        if folder:
            self.folder_var.set(folder)
            if not self.output_var.get():
                self.output_var.set(str(Path(folder) / "wyniki_speciesnet.xlsx"))

    def select_output(self) -> None:
        filepath = filedialog.asksaveasfilename(
            title="Zapisz wyniki jako Excel",
            defaultextension=".xlsx",
            filetypes=[("Plik Excel", "*.xlsx")],
        )
        if filepath:
            self.output_var.set(filepath)

    def select_photo_root(self) -> None:
        folder = filedialog.askdirectory(title="Wybierz główny folder z podfolderami zdjęć")
        if folder:
            self.photo_root_var.set(folder)
            base = Path(folder)
            if not self.photo_video_out_var.get():
                self.photo_video_out_var.set(str(base / "wygenerowane_filmy"))
            if not self.photo_excel_out_var.get():
                self.photo_excel_out_var.set(str(base / "wyniki_zdjecia_speciesnet.xlsx"))

    def select_photo_video_out(self) -> None:
        folder = filedialog.askdirectory(title="Wybierz folder zapisu wygenerowanych filmów")
        if folder:
            self.photo_video_out_var.set(folder)

    def select_photo_excel_out(self) -> None:
        filepath = filedialog.asksaveasfilename(
            title="Zapisz wyniki ze zdjęć jako Excel",
            defaultextension=".xlsx",
            filetypes=[("Plik Excel", "*.xlsx")],
        )
        if filepath:
            self.photo_excel_out_var.set(filepath)

    def stop_analysis(self) -> None:
        if self.is_running and not self.stop_event.is_set():
            self.stop_event.set()
            self.stop_btn1.config(state=tk.DISABLED, text="Zatrzymywanie...")
            self.stop_btn2.config(state=tk.DISABLED, text="Zatrzymywanie...")
            self.set_status("Zatrzymywanie po bieżącej paczce (kilka sekund)...")
            self.log("Zatrzymywanie po zakończeniu bieżącej paczki klatek...", "info")

    # =========================================================================
    # TRYB 1: ANALIZA FILMÓW
    # =========================================================================
    def start_mode1(self) -> None:
        if self.is_running:
            return

        folder = Path(self.folder_var.get().strip())
        output_str = self.output_var.get().strip()
        if not folder.is_dir():
            messagebox.showerror("Błąd", "Wybierz prawidłowy folder z filmami.")
            return
        if not output_str:
            messagebox.showerror("Błąd", "Wskaż ścieżkę zapisu pliku Excel.")
            return

        try:
            interval_sec = float(self.interval_var.get())
            threshold = float(self.threshold_var.get())
            if interval_sec <= 0 or not (0 < threshold <= 1):
                raise ValueError
        except (tk.TclError, ValueError):
            messagebox.showerror("Błąd", "Podaj poprawne wartości parametrów analizy.")
            return

        self.stop_event.clear()
        self._set_running_ui(True)
        self.clear_log()
        self.update_stats({"tak": 0, "inne": 0, "nie": 0})
        self.set_status("Inicjalizacja...", 0)

        worker = threading.Thread(
            target=self._run_mode1_worker,
            args=(folder, Path(output_str), interval_sec, threshold),
            daemon=True,
        )
        worker.start()

    def _run_mode1_worker(
        self, folder: Path, output_file: Path, interval_sec: float, threshold: float
    ) -> None:
        rows: list[dict] = []
        counts = {"tak": 0, "inne": 0, "nie": 0}
        try:
            videos = sorted(
                (
                    p
                    for p in folder.iterdir()
                    if p.is_file()
                    and not p.name.startswith(".")
                    and p.suffix.lower() in VIDEO_EXTENSIONS
                ),
                key=natural_sort_key,
            )
            if not videos:
                self.log("Brak plików wideo w wybranym folderze.", "err")
                self.set_status("Brak plików wideo.", 0)
                self.root.after(
                    0, lambda: messagebox.showwarning("Brak filmów", "Nie znaleziono plików wideo.")
                )
                return

            self.log(f"[TRYB 1] Znaleziono {len(videos)} filmów (posortowane rosnąco po nazwie).", "info")
            self._ensure_model_loaded()

            if self.stop_event.is_set():
                self.log("Przerwano przed rozpoczęciem analizy.", "info")
                self.set_status("Przerwano.", 0)
                return

            total = len(videos)
            item_span = 100.0 / total

            for idx, video_path in enumerate(videos, start=1):
                if self.stop_event.is_set():
                    break

                base_pct = (idx - 1) * item_span
                video_id = format_video_id(video_path.stem)
                prefix = f"Film [{idx}/{total}]: {video_path.name}"
                self.set_status(f"{prefix} – wycinanie klatek...", base_pct)

                try:
                    with tempfile.TemporaryDirectory() as tmp_dir_str:
                        tmp_dir = Path(tmp_dir_str)
                        frame_paths, interrupted = extract_frames(
                            video_path, tmp_dir, interval_sec, stop_event=self.stop_event
                        )
                        if interrupted:
                            break

                        if not frame_paths:
                            summary = {
                                "present": "nie",
                                "species": "brak klatek",
                                "confidence": 0.0,
                                "all_detected": "",
                            }
                        else:
                            preds, interrupted = self._predict_images_chunked(
                                frame_paths,
                                tmp_dir,
                                status_prefix=prefix,
                                base_progress=base_pct,
                                progress_span=item_span,
                            )
                            if interrupted:
                                break
                            summary = summarize_predictions(preds, threshold)

                    row = {"video_ID": video_id, **summary}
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
                self.set_status(f"Zakończono [{idx}/{total}]: {video_path.name}", idx * item_span)

            was_stopped = self.stop_event.is_set()
            if rows:
                save_to_excel(rows, output_file)
                self.log(f"\nZapisano wyniki ({len(rows)} wierszy) do:\n{output_file}", "info")
                status_msg = "Przerwano i zapisano wyniki." if was_stopped else "Zakończono pomyślnie!"
                self.set_status(status_msg, None if was_stopped else 100)
                self.root.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Przerwano i zapisano" if was_stopped else "Gotowe",
                        f"{'Analiza przerwana.' if was_stopped else 'Analiza filmów zakończona.'}\n\n"
                        f"Zapisane filmy: {len(rows)}\n"
                        f"tak: {counts['tak']} | inne: {counts['inne']} | nie: {counts['nie']}\n\n"
                        f"Plik Excel:\n{output_file}",
                    ),
                )
            elif was_stopped:
                self.log("Przerwano przed ukończeniem pierwszego filmu – brak wierszy do zapisu.", "info")
                self.set_status("Przerwano przez użytkownika.", 0)

        except Exception as exc:
            self.log(f"KRYTYCZNY BŁĄD: {exc}", "err")
            self.set_status("Wystąpił błąd.", None)
            self.root.after(0, lambda: messagebox.showerror("Błąd krytyczny", str(exc)))
        finally:
            self._set_running_ui(False)

    # =========================================================================
    # TRYB 2: FOLDERY ZE ZDJĘCIAMI Z FOTOPUŁAPKI -> FILM + ANALIZA
    # =========================================================================
    def start_mode2(self) -> None:
        if self.is_running:
            return

        root_folder = Path(self.photo_root_var.get().strip())
        video_out_str = self.photo_video_out_var.get().strip()
        excel_out_str = self.photo_excel_out_var.get().strip()
        make_video = self.photo_make_video_var.get()
        run_ai = self.photo_run_ai_var.get()

        if not root_folder.is_dir():
            messagebox.showerror("Błąd", "Wybierz prawidłowy folder główny ze zdjęciami.")
            return
        if not make_video and not run_ai:
            messagebox.showerror(
                "Błąd", "Zaznacz przynajmniej jedną opcję: tworzenie filmu lub analizę SpeciesNet."
            )
            return
        if make_video and not video_out_str:
            messagebox.showerror("Błąd", "Wskaż folder zapisu wygenerowanych filmów.")
            return
        if run_ai and not excel_out_str:
            messagebox.showerror("Błąd", "Wskaż ścieżkę zapisu pliku Excel.")
            return

        try:
            duration_sec = float(self.photo_duration_var.get())
            threshold = float(self.photo_threshold_var.get())
            if duration_sec < 0.5 or not (0 < threshold <= 1):
                raise ValueError
        except (tk.TclError, ValueError):
            messagebox.showerror("Błąd", "Podaj poprawne wartości czasu trwania i pewności.")
            return

        self.stop_event.clear()
        self._set_running_ui(True)
        self.clear_log()
        self.update_stats({"tak": 0, "inne": 0, "nie": 0})
        self.set_status("Inicjalizacja...", 0)

        worker = threading.Thread(
            target=self._run_mode2_worker,
            args=(
                root_folder,
                Path(video_out_str) if make_video else None,
                Path(excel_out_str) if run_ai else None,
                duration_sec,
                threshold,
                make_video,
                run_ai,
            ),
            daemon=True,
        )
        worker.start()

    def _run_mode2_worker(
        self,
        root_folder: Path,
        video_out_dir: Path | None,
        excel_out_file: Path | None,
        duration_sec: float,
        threshold: float,
        make_video: bool,
        run_ai: bool,
    ) -> None:
        rows: list[dict] = []
        counts = {"tak": 0, "inne": 0, "nie": 0}
        videos_created = 0

        try:
            photo_folders = discover_photo_folders(root_folder, exclude_dir=video_out_dir)
            if not photo_folders:
                self.log("Nie znaleziono żadnych folderów ze zdjęciami.", "err")
                self.set_status("Brak zdjęć.", 0)
                self.root.after(
                    0,
                    lambda: messagebox.showwarning(
                        "Brak zdjęć", "Nie znaleziono zdjęć (.jpg/.png/.bmp/.tif) w tym folderze."
                    ),
                )
                return

            self.log(
                f"[TRYB 2] Znaleziono {len(photo_folders)} folderów ze zdjęciami "
                f"(sortowanie rosnące po nazwie | czas filmu: {duration_sec:.1f} s).",
                "info",
            )
            if run_ai:
                self._ensure_model_loaded()

            if self.stop_event.is_set():
                self.log("Przerwano przed rozpoczęciem przetwarzania.", "info")
                self.set_status("Przerwano.", 0)
                return

            total = len(photo_folders)
            item_span = 100.0 / total
            video_weight = 0.25 if (make_video and run_ai) else (1.0 if make_video else 0.0)
            ai_weight = 1.0 - video_weight

            for idx, (folder_path, raw_images) in enumerate(photo_folders, start=1):
                if self.stop_event.is_set():
                    break

                if folder_path == root_folder:
                    raw_id = root_folder.name
                else:
                    rel_parts = folder_path.relative_to(root_folder).parts
                    raw_id = rel_parts[0] if len(rel_parts) == 1 else "_".join(rel_parts)

                video_id = format_video_id(raw_id)
                safe_name = sanitize_filename(str(video_id))
                base_pct = (idx - 1) * item_span
                prefix = f"Folder [{idx}/{total}]: {raw_id}"

                sorted_images = sorted(raw_images, key=natural_sort_key)
                n_photos = len(sorted_images)
                eff_fps = n_photos / duration_sec
                video_filename = ""

                try:
                    # 1. Składanie filmu .mp4
                    if make_video and video_out_dir is not None:
                        self.log(
                            f"[{idx:>3}/{total}] {raw_id}: składanie filmu .mp4 ({n_photos} zdj. -> {duration_sec:.1f} s)...",
                            "info",
                        )
                        out_video_path = video_out_dir / f"{safe_name}.mp4"

                        def _video_prog(done_f: int, tot_f: int) -> None:
                            pct = base_pct + (item_span * video_weight) * (done_f / tot_f)
                            self.set_status(
                                f"{prefix} – tworzenie filmu ({done_f}/{tot_f} kl.)...", pct
                            )

                        n_valid, eff_fps, interrupted = create_video_from_images(
                            sorted_images,
                            out_video_path,
                            duration_sec,
                            stop_event=self.stop_event,
                            progress_cb=_video_prog,
                        )
                        if interrupted:
                            break
                        video_filename = out_video_path.name
                        videos_created += 1
                    else:
                        n_valid = n_photos

                    # 2. Analiza SpeciesNet w paczkach po AI_CHUNK_SIZE zdjęć
                    if run_ai:
                        with tempfile.TemporaryDirectory() as tmp_dir_str:
                            preds, interrupted = self._predict_images_chunked(
                                [str(p) for p in sorted_images],
                                Path(tmp_dir_str),
                                status_prefix=prefix,
                                base_progress=base_pct + (item_span * video_weight),
                                progress_span=item_span * ai_weight,
                            )
                        if interrupted:
                            break

                        summary = summarize_predictions(preds, threshold)
                        row = {
                            "video_ID": video_id,
                            "photo_count": n_valid,
                            "video_duration_s": round(duration_sec, 2),
                            "effective_fps": round(eff_fps, 2),
                            **summary,
                        }
                        if video_filename:
                            row["video_file"] = video_filename

                        rows.append(row)
                        present_val = row["present"]
                        if present_val in counts:
                            counts[present_val] += 1
                            self.update_stats(counts)

                        tag = present_val if present_val in ("tak", "inne", "nie") else "err"
                        self.log(
                            f"[{idx:>3}/{total}] {str(video_id):<16} | {n_valid:>3} zdj. "
                            f"({eff_fps:>4.1f} zdj./s) | present: {present_val:<4} | "
                            f"species: {row['species']} ({row['confidence']:.2f})",
                            tag,
                        )
                    else:
                        self.log(
                            f"[{idx:>3}/{total}] {str(video_id):<16} | {n_valid:>3} zdj. "
                            f"({eff_fps:>4.1f} zdj./s) -> zapisano {video_filename}",
                            "info",
                        )

                except Exception as exc:
                    self.log(f"[{idx:>3}/{total}] {raw_id} -> BŁĄD: {exc}", "err")
                    if run_ai:
                        rows.append(
                            {
                                "video_ID": video_id,
                                "photo_count": n_photos,
                                "video_duration_s": round(duration_sec, 2),
                                "effective_fps": round(eff_fps, 2),
                                "present": "błąd",
                                "species": f"Błąd: {exc}",
                                "confidence": 0.0,
                                "all_detected": "",
                            }
                        )

                self.set_status(f"Zakończono [{idx}/{total}]: {raw_id}", idx * item_span)

            was_stopped = self.stop_event.is_set()
            summary_lines: list[str] = []

            if make_video and video_out_dir is not None and videos_created > 0:
                summary_lines.append(f"Utworzone filmy ({videos_created}):\n{video_out_dir}")
                self.log(f"\nZapisano {videos_created} filmów w:\n{video_out_dir}", "info")

            if run_ai and rows and excel_out_file is not None:
                save_to_excel(rows, excel_out_file)
                summary_lines.append(
                    f"Zapisane foldery: {len(rows)}\n"
                    f"tak: {counts['tak']} | inne: {counts['inne']} | nie: {counts['nie']}\n"
                    f"Plik Excel:\n{excel_out_file}"
                )
                self.log(f"Zapisano wyniki ({len(rows)} wierszy) do:\n{excel_out_file}", "info")

            if summary_lines:
                status_msg = "Przerwano i zapisano wyniki." if was_stopped else "Zakończono pomyślnie!"
                self.set_status(status_msg, None if was_stopped else 100)
                title = "Przerwano i zapisano" if was_stopped else "Gotowe"
                lead = "Przetwarzanie przerwane." if was_stopped else "Przetwarzanie folderów zakończone."
                msg = lead + "\n\n" + "\n\n".join(summary_lines)
                self.root.after(0, lambda: messagebox.showinfo(title, msg))
            elif was_stopped:
                self.log(
                    "Przerwano przed ukończeniem pierwszego folderu – brak gotowych wyników do zapisu.",
                    "info",
                )
                self.set_status("Przerwano przez użytkownika.", 0)

        except Exception as exc:
            self.log(f"KRYTYCZNY BŁĄD: {exc}", "err")
            self.set_status("Wystąpił błąd.", None)
            self.root.after(0, lambda: messagebox.showerror("Błąd krytyczny", str(exc)))
        finally:
            self._set_running_ui(False)


if __name__ == "__main__":
    enable_windows_dpi_awareness()
    root = tk.Tk()
    app = SpeciesNetVideoApp(root)
    root.mainloop()