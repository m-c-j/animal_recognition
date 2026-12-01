import json
import os
import tempfile
import threading
import tkinter as tk
from collections import defaultdict
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import cv2
import pandas as pd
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

    # Format SpeciesNet 5.x (klasyfikacja przypisana do detekcji)
    detections = pred_item.get("detections") or []
    for det in detections:
        proc = det.get("processed_classification")
        if isinstance(proc, dict) and proc.get("class"):
            cls_name = clean_species_name(proc.get("class", ""))
            score = float(proc.get("score", det.get("conf", 0.0)))
            results.append((cls_name, score))

    # Format SpeciesNet 4.x (klasyfikacja na poziomie całego obrazu)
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
    """Zapisuje wyniki do pliku Excel z automatycznym dopasowaniem szerokości kolumn."""
    df = pd.DataFrame(rows)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Wyniki")
        ws = writer.sheets["Wyniki"]
        for col_idx, col_name in enumerate(df.columns, start=1):
            max_len = max(
                len(str(col_name)),
                *(len(str(val)) for val in df[col_name].tolist()),
            )
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 50)


class SpeciesNetVideoApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Analizator Filmów – SpeciesNet (Polska)")
        self.root.geometry("760x560")
        self.root.minsize(680, 500)

        self.model = None
        self.stop_event = threading.Event()
        self.is_running = False

        self.folder_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.interval_var = tk.DoubleVar(value=1.0)
        self.threshold_var = tk.DoubleVar(value=0.50)

        self._build_ui()

    def _build_ui(self) -> None:
        pad = {"padx": 10, "pady": 6}
        main_frame = ttk.Frame(self.root, padding=12)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Wybór folderu z filmami
        folder_frame = ttk.LabelFrame(main_frame, text="1. Folder z filmami", padding=8)
        folder_frame.pack(fill=tk.X, **pad)

        ttk.Entry(folder_frame, textvariable=self.folder_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8)
        )
        ttk.Button(folder_frame, text="Wybierz folder...", command=self.select_folder).pack(
            side=tk.RIGHT
        )

        # Ścieżka pliku Excel
        out_frame = ttk.LabelFrame(main_frame, text="2. Plik wynikowy Excel (.xlsx)", padding=8)
        out_frame.pack(fill=tk.X, **pad)

        ttk.Entry(out_frame, textvariable=self.output_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8)
        )
        ttk.Button(out_frame, text="Zapisz jako...", command=self.select_output).pack(
            side=tk.RIGHT
        )

        # Ustawienia analizy
        opts_frame = ttk.LabelFrame(
            main_frame,
            text="3. Ustawienia analizy (Filtr: Polska [POL] | Małe zwierzęta: vole, mouse, rodent, squirrel)",
            padding=8,
        )
        opts_frame.pack(fill=tk.X, **pad)

        ttk.Label(opts_frame, text="Klatka co [sek]:").grid(row=0, column=0, sticky=tk.W, padx=(0, 6))
        ttk.Spinbox(
            opts_frame, from_=0.2, to=10.0, increment=0.2, textvariable=self.interval_var, width=8
        ).grid(row=0, column=1, sticky=tk.W, padx=(0, 20))

        ttk.Label(opts_frame, text="Min. pewność (0.1–0.99):").grid(
            row=0, column=2, sticky=tk.W, padx=(0, 6)
        )
        ttk.Spinbox(
            opts_frame, from_=0.1, to=0.99, increment=0.05, textvariable=self.threshold_var, width=8
        ).grid(row=0, column=3, sticky=tk.W)

        # Przyciski sterujące
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, **pad)

        self.start_btn = ttk.Button(
            btn_frame, text="▶ Rozpocznij analizę", command=self.start_analysis
        )
        self.start_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.stop_btn = ttk.Button(
            btn_frame, text="■ Przerwij i zapisz", command=self.stop_analysis, state=tk.DISABLED
        )
        self.stop_btn.pack(side=tk.LEFT)

        # Pasek postępu
        self.status_label = ttk.Label(main_frame, text="Gotowy do pracy.")
        self.status_label.pack(anchor=tk.W, padx=10, pady=(4, 0))

        self.progress = ttk.Progressbar(main_frame, mode="determinate")
        self.progress.pack(fill=tk.X, padx=10, pady=(4, 8))

        # Log zdarzeń
        log_frame = ttk.LabelFrame(main_frame, text="Dziennik analizy", padding=6)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 6))

        self.log_text = tk.Text(log_frame, height=12, state=tk.DISABLED, wrap=tk.WORD)
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

    def log(self, message: str) -> None:
        def _append() -> None:
            self.log_text.configure(state=tk.NORMAL)
            self.log_text.insert(tk.END, message + "\n")
            self.log_text.see(tk.END)
            self.log_text.configure(state=tk.DISABLED)

        self.root.after(0, _append)

    def set_status(self, text: str, progress_val: float | None = None) -> None:
        def _update() -> None:
            self.status_label.config(text=text)
            if progress_val is not None:
                self.progress["value"] = progress_val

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
        output_file = Path(self.output_var.get().strip())

        if not folder.is_dir():
            messagebox.showerror("Błąd", "Wybierz prawidłowy folder z filmami.")
            return
        if not str(output_file):
            messagebox.showerror("Błąd", "Wskaż ścieżkę zapisu pliku Excel.")
            return

        self.is_running = True
        self.stop_event.clear()
        self.start_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)

        worker = threading.Thread(
            target=self._run_worker,
            args=(folder, output_file, self.interval_var.get(), self.threshold_var.get()),
            daemon=True,
        )
        worker.start()

    def stop_analysis(self) -> None:
        if self.is_running:
            self.stop_event.set()
            self.log("Zatrzymywanie po zakończeniu bieżącego filmu...")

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
        try:
            videos = sorted(
                p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in VIDEO_EXTENSIONS
            )
            if not videos:
                self.log("Brak plików wideo w wybranym folderze.")
                self.root.after(
                    0, lambda: messagebox.showwarning("Brak filmów", "Nie znaleziono plików wideo.")
                )
                return

            self.log(f"Znaleziono {len(videos)} filmów. Ładowanie modelu SpeciesNet...")
            self.set_status("Ładowanie modelu SpeciesNet (przy 1. uruchomieniu pobiera wagi)...", 0)

            if self.model is None:
                from speciesnet import DEFAULT_MODEL, SpeciesNet

                self.model = SpeciesNet(DEFAULT_MODEL)
                self.log("Model SpeciesNet załadowany pomyślnie.")

            total = len(videos)
            for idx, video_path in enumerate(videos, start=1):
                if self.stop_event.is_set():
                    self.log("Analiza przerwana przez użytkownika.")
                    break

                video_id = video_path.stem
                self.set_status(
                    f"Analiza [{idx}/{total}]: {video_path.name}", ((idx - 1) / total) * 100
                )
                self.log(f"[{idx}/{total}] Przetwarzanie: {video_path.name}")

                try:
                    row = self._analyze_single_video(video_path, interval_sec, threshold)
                except Exception as exc:
                    self.log(f"  BŁĄD przy pliku {video_path.name}: {exc}")
                    row = {
                        "video_ID": video_id,
                        "present": "Błąd",
                        "species": f"Błąd odczytu: {exc}",
                        "category": "błąd",
                        "confidence": 0.0,
                        "all_detected": "",
                    }

                rows.append(row)
                self.log(
                    f"  -> present: {row['present']} | species: {row['species']} "
                    f"(pewność: {row['confidence']:.2f})"
                )
                self.set_status(f"Zakończono [{idx}/{total}]: {video_path.name}", (idx / total) * 100)

            if rows:
                save_to_excel(rows, output_file)
                self.log(f"\nZapisano wyniki do: {output_file}")
                self.set_status("Zakończono pomyślnie!", 100)
                self.root.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Gotowe", f"Analiza zakończona.\nWyniki zapisano w:\n{output_file}"
                    ),
                )
        except Exception as exc:
            self.log(f"KRYTYCZNY BŁĄD: {exc}")
            self.root.after(0, lambda: messagebox.showerror("Błąd krytyczny", str(exc)))
        finally:
            self._finish_ui()

    def _analyze_single_video(
        self, video_path: Path, interval_sec: float, threshold: float
    ) -> dict:
        video_id = video_path.stem

        with tempfile.TemporaryDirectory() as tmp_dir_str:
            tmp_dir = Path(tmp_dir_str)
            frame_paths = extract_frames(video_path, tmp_dir, interval_sec)

            if not frame_paths:
                return {
                    "video_ID": video_id,
                    "present": "Nie",
                    "species": "brak klatek",
                    "category": "brak",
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
                "present": "Tak",
                "species": species_text,
                "category": "małe zwierzę",
                "confidence": round(best_conf, 3),
                "all_detected": ", ".join(all_unique),
            }

        if other_hits:
            best_other, best_conf = pick_best_species(other_hits)
            return {
                "video_ID": video_id,
                "present": "Nie",
                "species": best_other,
                "category": "inne zwierzę",
                "confidence": round(best_conf, 3),
                "all_detected": ", ".join(all_unique),
            }

        return {
            "video_ID": video_id,
            "present": "Nie",
            "species": "brak",
            "category": "brak",
            "confidence": 0.0,
            "all_detected": "",
        }


if __name__ == "__main__":
    root = tk.Tk()
    app = SpeciesNetVideoApp(root)
    root.mainloop()