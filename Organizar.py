"""
╔══════════════════════════════════════════╗
║       ORGANIZADOR DE ARCHIVOS v5.0       ║
║  Spec v6.0 · Duplicados · Paralelismo    ║
║  EXIF · Filtros · Undo · Reporte         ║
╚══════════════════════════════════════════╝
"""

import argparse
import hashlib
import json
import logging
import shutil
import sys
from collections import defaultdict
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, Iterable, List, Optional

# Forzar UTF-8 en stdout/stderr para emojis (seguro contra None/redirecciones)
for stream_name in ("stdout", "stderr"):
    stream = getattr(sys, stream_name, None)
    if stream is not None and hasattr(stream, "reconfigure"):
        try:
            stream.reconfigure(encoding="utf-8")
        except Exception:
            pass

# ──────────────────────────────────────────
# IMPORTACIONES OPCIONALES
# ──────────────────────────────────────────
try:
    from PIL import Image
    HAS_PILLOW = True
except ImportError:
    HAS_PILLOW = False

try:
    from tqdm import tqdm
    HAS_TQDM = True
except ImportError:
    HAS_TQDM = False

# ──────────────────────────────────────────
# CONFIGURACIÓN DE REGLAS — SPEC v6.0
# ──────────────────────────────────────────
DEFAULT_RULES: Dict[str, List[str]] = {
    # ── Documentos ──────────────────────────
    "Word":              [".docx", ".doc"],
    "Excel":             [".xlsx", ".xls", ".csv"],
    "PowerPoint":        [".pptx", ".ppt"],
    "PDF":               [".pdf"],
    "Texto":             [".txt", ".md", ".rtf"],          # .log/.rst → Otros (no en spec)
    "OpenDocument":      [".odt", ".ods", ".odp"],
    "Bases_de_Datos":    [".sql", ".db", ".sqlite", ".mdb", ".json"],
    "Cisco_PT":          [".pkt", ".pka"],
    # ── Otros tipos ─────────────────────────
    "Imágenes":          [".jpg", ".jpeg", ".png", ".gif", ".svg",
                          ".bmp", ".webp", ".heic", ".tiff", ".ico"],  # +.ico (spec)
    "Video":             [".mp4", ".mkv", ".avi", ".mov", ".flv", ".wmv"],
    "Audio":             [".mp3", ".wav", ".flac", ".aac", ".ogg", ".opus"],
    "Programas":         [".exe", ".msi", ".deb", ".app", ".rpm",
                          ".apk", ".iso"],                 # +.apk (spec)
    "Comprimidos":       [".zip", ".rar", ".7z", ".tar", ".gz",
                          ".tgz", ".bz2", ".xz"],          # +.xz (spec)
    "Código_Fuente":     [".py", ".java", ".c", ".cpp", ".cs",
                          ".js", ".ts", ".jsx", ".tsx",    # +.jsx .tsx (spec)
                          ".html", ".css", ".php", ".rb",
                          ".sh", ".go", ".kt",
                          ".swift", ".rs"],                # +.swift (spec)
    "Otros":             [],
}

# Carpetas destino para cada categoría (relativas a la raíz de salida)
DEFAULT_DEST_MAP: Dict[str, str] = {
    "Word":           "Documentos/Word",
    "Excel":          "Documentos/Excel",
    "PowerPoint":     "Documentos/PowerPoint",
    "PDF":            "Documentos/PDF",
    "Texto":          "Documentos/Texto",
    "OpenDocument":   "Documentos/OpenDocument",
    "Bases_de_Datos": "Documentos/Bases_de_Datos",
    "Cisco_PT":       "Documentos/Cisco_Packet_Tracer",
    "Imágenes":       "Imágenes",
    "Video":          "Videos",
    "Audio":          "Audio_Música",
    "Programas":      "Programas_Instaladores",
    "Comprimidos":    "Comprimidos",
    "Código_Fuente":  "Código_Fuente",
    "Otros":          "Otros",
}

# Categorías con subcarpetas cronológicas AAAA/MM-Mes
DATED_CATEGORIES = {
    "Word", "Excel", "PowerPoint", "PDF", "Texto",
    "OpenDocument", "Bases_de_Datos",                      # spec indica fecha para Documentos
}

# Extensiones de archivos temporales/incompletos a ignorar
TEMP_EXTENSIONS = {".crdownload", ".part", ".tmp", ".download"}

# Directorios protegidos a excluir — spec v6.0
EXCLUDED_DIRS = {
    "__pycache__", ".git", "node_modules",
    "venv", ".env", ".venv",
}

MONTHS_ES = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
]


# ──────────────────────────────────────────
# ESTRUCTURAS DE DATOS
# ──────────────────────────────────────────
@dataclass
class MoveResult:
    source:      Path
    destination: Path
    category:    str
    status:      str   # 'moved' | 'skipped' | 'error' | 'duplicate' | 'deleted'
    reason:      str = ""


@dataclass
class OrganizerConfig:
    root:               Path
    rules:              Dict[str, List[str]]
    dest_map:           Dict[str, str]
    output_root:        Optional[Path] = None   # None → usar root
    dry_run:            bool = False
    no_clean:           bool = False
    recursive:          bool = False
    delete_duplicates:  bool = False
    no_subdirs:         bool = False
    workers:            int  = 4
    min_size:           int  = 0
    max_size:           int  = 0
    since:              Optional[datetime] = None
    skip_categories:    Optional[List[str]] = None
    undo_log_path:      Optional[Path] = None


# ──────────────────────────────────────────
# LOGGING CON SOPORTE PARA TQDM
# ──────────────────────────────────────────
class TqdmLoggingHandler(logging.StreamHandler):
    def emit(self, record: logging.LogRecord) -> None:
        try:
            msg = self.format(record)
            tqdm.write(msg)
            self.flush()
        except Exception:
            self.handleError(record)


def setup_logging(verbose: bool, log_file: Optional[Path]) -> None:
    level = logging.DEBUG if verbose else logging.INFO

    stream_handler: logging.Handler = (
        TqdmLoggingHandler(sys.stdout) if HAS_TQDM
        else logging.StreamHandler(sys.stdout)
    )
    stream_handler.setFormatter(
        logging.Formatter("%(asctime)s %(levelname)-8s %(message)s", datefmt="%H:%M:%S")
    )

    handlers: List[logging.Handler] = [stream_handler]

    if log_file:
        log_file.parent.mkdir(parents=True, exist_ok=True)
        file_handler = logging.FileHandler(log_file, encoding="utf-8")
        file_handler.setFormatter(
            logging.Formatter("%(asctime)s %(levelname)-8s %(message)s")
        )
        handlers.append(file_handler)

    root_logger = logging.getLogger()
    root_logger.setLevel(level)
    root_logger.handlers.clear()
    for h in handlers:
        root_logger.addHandler(h)


# ──────────────────────────────────────────
# UTILIDADES DE ARCHIVOS
# ──────────────────────────────────────────
def calculate_file_hash(path: Path) -> str:
    """SHA-256 en bloques para detectar duplicados exactos."""
    sha256 = hashlib.sha256()
    try:
        with open(path, "rb") as f:
            while chunk := f.read(65_536):
                sha256.update(chunk)
        return sha256.hexdigest()
    except OSError:
        return ""


def get_date_taken(path: Path) -> datetime:
    """
    Fecha real del archivo.
    Para imágenes intenta EXIF DateTimeOriginal (Pillow).
    Fallback: fecha de modificación del sistema.
    """
    if HAS_PILLOW and path.suffix.lower() in {".jpg", ".jpeg", ".heic", ".tiff", ".png"}:
        try:
            with Image.open(path) as img:
                exif = img.getexif()
                date_str = exif.get(36867)  # Tag 36867 = DateTimeOriginal
                if date_str:
                    return datetime.strptime(date_str, "%Y:%m:%d %H:%M:%S")
        except Exception:
            pass
    return datetime.fromtimestamp(path.stat().st_mtime)


def iter_files(root: Path, recursive: bool) -> Iterable[Path]:
    """
    Itera archivos respetando EXCLUDED_DIRS.
    En modo recursivo salta automáticamente los directorios protegidos.
    """
    if recursive:
        for entry in root.rglob("*"):
            # Ignorar si algún componente del path es un directorio excluido
            if any(part in EXCLUDED_DIRS for part in entry.parts):
                continue
            if entry.is_file():
                yield entry
    else:
        for entry in root.iterdir():
            if entry.is_file():
                yield entry


# Lock global para nombres únicos thread-safe
_name_lock = threading.Lock()


def generate_non_conflicting_name(target: Path) -> Path:
    """
    Genera nombre(1).ext, nombre(2).ext … si el destino ya existe.
    Formato según spec v6.0: paréntesis, no guión bajo.
    Thread-safe.
    """
    with _name_lock:
        if not target.exists():
            return target
        stem, suffix, directory = target.stem, target.suffix, target.parent
        counter = 1
        while True:
            candidate = directory / f"{stem}({counter}){suffix}"
            if not candidate.exists():
                return candidate
            counter += 1


def _fmt_bytes(b: int) -> str:
    """Formatea bytes a unidad legible (B/KB/MB/GB/TB)."""
    for unit in ("B", "KB", "MB", "GB"):
        if b < 1024:
            return f"{b:.1f} {unit}"
        b //= 1024
    return f"{b:.1f} TB"


# ──────────────────────────────────────────
# REGLAS Y CONFIGURACIÓN
# ──────────────────────────────────────────
def load_rules(rules_path: Optional[Path]) -> Dict[str, List[str]]:
    if not rules_path:
        return DEFAULT_RULES
    try:
        with rules_path.open("r", encoding="utf-8") as f:
            data = json.load(f)
        rules: Dict[str, List[str]] = {}
        for category, exts in data.items():
            rules[category] = [
                e.lower() if e.startswith(".") else f".{e.lower()}" for e in exts
            ]
        rules.setdefault("Otros", [])
        return rules
    except Exception as exc:
        logging.warning("⚠️  Error cargando reglas: %s — usando predeterminadas.", exc)
        return DEFAULT_RULES


def build_dest_map(rules: Dict[str, List[str]]) -> Dict[str, str]:
    """
    Combina DEFAULT_DEST_MAP con categorías personalizadas.
    Las nuevas usan su propio nombre como carpeta destino.
    """
    dest_map = dict(DEFAULT_DEST_MAP)
    for cat in rules:
        dest_map.setdefault(cat, cat)
    return dest_map


def build_ext_map(rules: Dict[str, List[str]]) -> Dict[str, str]:
    """Mapa inverso extensión → categoría para búsqueda O(1)."""
    ext_map: Dict[str, str] = {}
    for category, exts in rules.items():
        for ext in exts:
            ext_map.setdefault(ext, category)
    return ext_map


def pick_category(path: Path, ext_map: Dict[str, str]) -> str:
    return ext_map.get(path.suffix.lower(), "Otros")


# ──────────────────────────────────────────
# UNDO (DESHACER)
# ──────────────────────────────────────────
def save_moves(moves: List[MoveResult], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    serializable = [
        {
            "source":      str(m.source),
            "destination": str(m.destination),
            "category":    m.category,
            "status":      m.status,
            "reason":      m.reason,
        }
        for m in moves
        if m.status == "moved"
    ]
    payload = {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "moves":        serializable,
    }
    with output_path.open("w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    logging.info("💾 Log de deshacer guardado en: %s", output_path)


def undo_moves(moves_json: Path, dry_run: bool) -> None:
    logging.info("↩️  Revirtiendo movimientos desde: %s", moves_json)
    try:
        with moves_json.open("r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception as exc:
        logging.error("No se pudo leer el archivo de deshacer: %s", exc)
        return

    items = data.get("moves", [])
    iterator = tqdm(items, desc="Revertiendo", unit="archivo") if HAS_TQDM else items

    restored = errors = 0
    for item in iterator:
        src = Path(item["source"])
        dst = Path(item["destination"])

        if not dst.exists():
            logging.debug("No encontrado para restaurar: %s", dst)
            continue

        try:
            src.parent.mkdir(parents=True, exist_ok=True)
            target = generate_non_conflicting_name(src)
            if dry_run:
                logging.info("Simulación: %s → %s", dst.name, target)
            else:
                shutil.move(str(dst), str(target))
                restored += 1
        except Exception as exc:
            errors += 1
            logging.error("Error restaurando %s: %s", dst, exc)

    logging.info("Finalizado. Restaurados: %d | Errores: %d", restored, errors)


# ──────────────────────────────────────────
# PROCESAMIENTO DE UN ARCHIVO
# ──────────────────────────────────────────
def _is_in_excluded_dir(path: Path, root: Path) -> bool:
    """
    Verifica si el archivo está dentro de un directorio excluido
    según la spec v6.0 (relativo a la raíz de organización).
    """
    try:
        relative = path.relative_to(root)
    except ValueError:
        return False
    return any(part in EXCLUDED_DIRS for part in relative.parts)


def _process_file(
    file_path: Path,
    cfg: OrganizerConfig,
    destination_roots: set,
    ext_map: Dict[str, str],
    root: Optional[Path] = None,
) -> MoveResult:
    """Clasifica y mueve un único archivo. Thread-safe."""
    try:
        # ── Exclusión por directorio protegido ──────────────────────────
        if _is_in_excluded_dir(file_path, root or cfg.root):
            return MoveResult(file_path, file_path, "", "skipped", "excluded dir")

        # ── stat() una sola vez ─────────────────────────────────────────
        st = file_path.stat()
        size = st.st_size

        # ── Filtros de tamaño ───────────────────────────────────────────
        if cfg.min_size and size < cfg.min_size:
            return MoveResult(file_path, file_path, "", "skipped", "too small")
        if cfg.max_size and size > cfg.max_size:
            return MoveResult(file_path, file_path, "", "skipped", "too large")

        # ── Filtro de fecha ─────────────────────────────────────────────
        if cfg.since:
            mtime = datetime.fromtimestamp(st.st_mtime)
            if mtime < cfg.since:
                return MoveResult(file_path, file_path, "", "skipped", "too old")

        category = pick_category(file_path, ext_map)

        # ── Categorías ignoradas ────────────────────────────────────────
        if cfg.skip_categories and category in cfg.skip_categories:
            return MoveResult(file_path, file_path, category, "skipped", "category skipped")

        base_dest_str = cfg.dest_map.get(category, category)
        out_root = cfg.output_root or cfg.root
        destination_dir = out_root / base_dest_str

        # ── Evitar reorganizar archivos ya organizados ──────────────────
        if any(dest_root in file_path.parents for dest_root in destination_roots):
            return MoveResult(file_path, file_path, category, "skipped", "already organized")

        # ── Subcarpeta año/mes (solo categorías con fecha) ──────────────
        if not cfg.no_subdirs and category in DATED_CATEGORIES:
            dt = get_date_taken(file_path)
            month_name = MONTHS_ES[dt.month - 1]
            destination_dir = destination_dir / str(dt.year) / f"{dt.month:02d}-{month_name}"

        target_path = destination_dir / file_path.name

        # ── Detección de duplicados exactos (SHA-256) ───────────────────
        if target_path.exists():
            src_hash = calculate_file_hash(file_path)
            dst_hash = calculate_file_hash(target_path)
            if src_hash and src_hash == dst_hash:
                logging.debug("♻️  Duplicado exacto: %s", file_path.name)
                if cfg.delete_duplicates and not cfg.dry_run:
                    file_path.unlink()
                    return MoveResult(
                        file_path, target_path, category,
                        "deleted", "exact duplicate removed"
                    )
                return MoveResult(file_path, target_path, category, "duplicate", "hash match")

        # ── Nombre final sin conflictos — formato (N) según spec ────────
        final_target = generate_non_conflicting_name(target_path)

        if cfg.dry_run:
            return MoveResult(file_path, final_target, category, "moved", "dry-run")

        final_target.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(file_path), str(final_target))
        return MoveResult(file_path, final_target, category, "moved", str(size))

    except Exception as exc:
        logging.error("❌ Error procesando %s: %s", file_path.name, exc)
        return MoveResult(file_path, file_path, "", "error", str(exc))


# ──────────────────────────────────────────
# LÓGICA PRINCIPAL
# ──────────────────────────────────────────
def organize_directory(cfg: OrganizerConfig) -> None:
    logging.info("📁 Organizando:  %s", cfg.root)
    if cfg.output_root:
        logging.info("📤 Destino ext:  %s", cfg.output_root)
    logging.info(
        "🔁 Recursivo: %s | Hilos: %d | Subdirs: %s",
        cfg.recursive, cfg.workers, not cfg.no_subdirs,
    )
    if cfg.skip_categories:
        logging.info("⛔ Categorías ignoradas: %s", ", ".join(cfg.skip_categories))
    if cfg.dry_run:
        logging.info("🧪 MODO SIMULACIÓN (DRY-RUN) — nada será movido")

    out_root = cfg.output_root or cfg.root

    destination_roots = {
        out_root / dest_str for dest_str in cfg.dest_map.values()
    }

    ext_map = build_ext_map(cfg.rules)

    script_names_lower = {
        Path(sys.argv[0]).name.lower(),
        "organizar.py",
        "organizador.py",
    }

    # ── Escaneo ─────────────────────────────────────────────────────────
    logging.info("⏳ Escaneando archivos...")
    all_files = list(iter_files(cfg.root, cfg.recursive))

    undo_res = cfg.undo_log_path.resolve() if cfg.undo_log_path else None
    valid_files: List[Path] = []
    skipped_hidden = 0

    for f in all_files:
        # Ignorar ocultos y temporales
        if f.name.startswith(".") or f.suffix.lower() in TEMP_EXTENSIONS:
            skipped_hidden += 1
            continue
        # Ignorar el propio script
        if f.name.lower() in script_names_lower:
            continue
        # Ignorar el archivo de undo log
        if undo_res and f.resolve() == undo_res:
            continue
        valid_files.append(f)

    logging.info(
        "📋 Archivos a procesar: %d  (ocultos/temporales omitidos: %d)",
        len(valid_files), skipped_hidden,
    )

    # ── Procesamiento paralelo ───────────────────────────────────────────
    moves: List[MoveResult] = []
    stats: Dict[str, int] = defaultdict(int)
    category_stats: Dict[str, int] = defaultdict(int)

    progress = (
        tqdm(total=len(valid_files), desc="Organizando", unit="archivo")
        if HAS_TQDM else None
    )

    total_bytes_moved = 0

    with ThreadPoolExecutor(max_workers=cfg.workers) as executor:
        futures = {
            executor.submit(_process_file, f, cfg, destination_roots, ext_map): f
            for f in valid_files
        }
        for future in as_completed(futures):
            result = future.result()
            moves.append(result)
            stats[result.status] += 1
            if result.status in ("moved", "deleted") and result.category:
                category_stats[result.category] += 1
                try:
                    total_bytes_moved += int(result.reason)
                except (ValueError, TypeError):
                    pass
            if progress:
                progress.update(1)

    if progress:
        progress.close()

    # ── Guardar log de deshacer ──────────────────────────────────────────
    if cfg.undo_log_path and not cfg.dry_run:
        save_moves(moves, cfg.undo_log_path)

    # ── Limpieza de carpetas vacías ──────────────────────────────────────
    if not cfg.no_clean and not cfg.dry_run:
        removed = 0
        for dir_path in sorted(
            cfg.root.rglob("*"),
            key=lambda p: len(p.parts),
            reverse=True,
        ):
            if dir_path.is_dir() and dir_path != cfg.root:
                try:
                    if not any(dir_path.iterdir()):
                        dir_path.rmdir()
                        removed += 1
                except OSError:
                    pass
        stats["folders_removed"] = removed

    # ── Reporte final ────────────────────────────────────────────────────
    def _fmt_bytes(b: int) -> str:
        for unit in ("B", "KB", "MB", "GB"):
            if b < 1024:
                return f"{b:.1f} {unit}"
            b //= 1024
        return f"{b:.1f} TB"

    skip_reasons: Dict[str, int] = defaultdict(int)
    for m in moves:
        if m.status == "skipped":
            skip_reasons[m.reason] += 1

    print()
    logging.info("══════════════════ REPORTE FINAL ══════════════════")
    logging.info("✅ Movidos:               %d  (%s)",
                 stats["moved"], _fmt_bytes(total_bytes_moved))
    logging.info("🗑️  Duplicados eliminados: %d", stats["deleted"])
    logging.info("♻️  Duplicados omitidos:   %d", stats["duplicate"])
    logging.info("⏭️  Omitidos total:        %d", stats["skipped"])
    for reason, count in sorted(skip_reasons.items(), key=lambda x: -x[1]):
        logging.info("       ↳ %-22s %d", reason, count)
    logging.info("❌ Errores:               %d", stats["error"])
    if stats["folders_removed"]:
        logging.info("🧹 Carpetas vacías:       %d", stats["folders_removed"])

    if category_stats:
        logging.info("─── Por categoría (movidos + eliminados) ─────────")
        for cat, count in sorted(category_stats.items(), key=lambda x: -x[1]):
            logging.info("   %-22s %d archivo(s)", cat, count)
    logging.info("═══════════════════════════════════════════════════")


# ──────────────────────────────────────────
# MODO STATS
# ──────────────────────────────────────────
def analyze_directory(cfg: OrganizerConfig) -> None:
    """Escanea y muestra estadísticas del directorio sin mover nada."""
    ext_map = build_ext_map(cfg.rules)
    all_files = list(iter_files(cfg.root, cfg.recursive))

    valid: List[Path] = []
    skipped_hidden = 0
    for f in all_files:
        if f.name.startswith(".") or f.suffix.lower() in TEMP_EXTENSIONS:
            skipped_hidden += 1
            continue
        valid.append(f)

    total_size = 0
    cat_stats: Dict[str, dict] = {}
    ext_stats: Dict[str, dict] = {}
    unclassified: List[Path] = []

    for f in valid:
        try:
            sz = f.stat().st_size
        except OSError:
            sz = 0
        total_size += sz
        ext = f.suffix.lower()
        cat = pick_category(f, ext_map)

        cat_stats.setdefault(cat, {"count": 0, "size": 0})
        cat_stats[cat]["count"] += 1
        cat_stats[cat]["size"] += sz

        ext_stats.setdefault(ext, {"count": 0, "size": 0})
        ext_stats[ext]["count"] += 1
        ext_stats[ext]["size"] += sz

        if cat == "Otros":
            unclassified.append(f)

    dup_groups: Dict[tuple, list] = defaultdict(list)
    for f in valid:
        try:
            key = (f.stat().st_size, f.name.lower())
        except OSError:
            continue
        dup_groups[key].append(f)
    duplicates = {k: v for k, v in dup_groups.items() if len(v) > 1}

    print()
    print("================== ESTADISTICAS ==================")
    print(f"  Total archivos:       {len(valid)}")
    print(f"  Tamano total:         {_fmt_bytes(total_size)}")
    print(f"  Omitidos (ocultos):   {skipped_hidden}")
    print()

    print("-- Por categoria --")
    for cat, st in sorted(cat_stats.items(), key=lambda x: -x[1]["count"]):
        print(f"  {cat:22s}  {st['count']:5d} archivos  ({_fmt_bytes(st['size'])})")

    print()
    print("-- Por extension --")
    for ext, st in sorted(ext_stats.items(), key=lambda x: -x[1]["count"], reverse=True)[:15]:
        label = ext if ext else "(sin extension)"
        print(f"  {label:15s}  {st['count']:5d} archivos  ({_fmt_bytes(st['size'])})")

    if unclassified:
        print()
        print(f"-- No clasificados ({len(unclassified)} archivos) --")
        for f in unclassified[:25]:
            print(f"    {f}")
        if len(unclassified) > 25:
            print(f"    ... y {len(unclassified) - 25} mas")

    if duplicates:
        print()
        print(f"-- Posibles duplicados ({len(duplicates)} grupos) --")
        for (sz, name), files in sorted(duplicates.items(), key=lambda x: -x[0][0])[:10]:
            print(f"  '{name}' ({_fmt_bytes(sz)}) -- {len(files)} copias:")
            for f in files[:5]:
                print(f"    {f}")
            if len(files) > 5:
                print(f"    ... y {len(files) - 5} mas")

    print("==================================================")


# ──────────────────────────────────────────
# MODO CATEGORIZAR (INTERACTIVO)
# ──────────────────────────────────────────
def interactive_categorize(cfg: OrganizerConfig) -> None:
    """Clasifica archivos 'Otros' de forma interactiva."""
    ext_map = build_ext_map(cfg.rules)
    all_files = list(iter_files(cfg.root, cfg.recursive))

    unclassified: List[Path] = []
    for f in all_files:
        if f.name.startswith(".") or f.suffix.lower() in TEMP_EXTENSIONS:
            continue
        if pick_category(f, ext_map) == "Otros":
            unclassified.append(f)

    if not unclassified:
        print("\nNo hay archivos sin clasificar.")
        return

    categories = sorted(cat for cat in cfg.rules if cat != "Otros")
    custom_rules = dict(cfg.rules)
    custom_ext_map = dict(ext_map)
    new_categories: List[str] = []
    categorized_count = 0
    skipped_count = 0

    print(f"\nHay {len(unclassified)} archivo(s) sin clasificar.\n")

    for idx, f in enumerate(unclassified, 1):
        try:
            sz = f.stat().st_size
            mtime = datetime.fromtimestamp(f.stat().st_mtime)
        except OSError:
            sz = 0
            mtime = datetime.now()

        print(f"[{idx}/{len(unclassified)}] {f.name}")
        print(f"      Tamaño: {_fmt_bytes(sz)}  |  Modificado: {mtime.strftime('%Y-%m-%d %H:%M')}")
        print(f"      Ruta: {f}")

        while True:
            print(f"  Categorías:")
            for j, cat in enumerate(categories, 1):
                print(f"    {j}. {cat}")
            print(f"    n. Nueva categoría")
            print(f"    s. Saltar")
            print(f"    q. Salir")

            choice = input("  → ").strip().lower()

            if choice == "q":
                print()
                print(f"Categorizados: {categorized_count} | Saltados: {skipped_count}")
                if new_categories:
                    print(f"Nuevas categorías: {', '.join(new_categories)}")
                return

            if choice == "s":
                skipped_count += 1
                break

            if choice == "n":
                new_cat = input("  Nombre nueva categoría: ").strip()
                if not new_cat:
                    continue
                if new_cat not in categories:
                    categories.append(new_cat)
                    new_categories.append(new_cat)
                cat = new_cat
                ext = f.suffix.lower()
                custom_rules.setdefault(cat, [])
                if ext not in custom_rules[cat]:
                    custom_rules[cat].append(ext)
                custom_ext_map[ext] = cat
                categorized_count += 1
                break

            try:
                cidx = int(choice) - 1
                if 0 <= cidx < len(categories):
                    cat = categories[cidx]
                    ext = f.suffix.lower()
                    custom_rules.setdefault(cat, [])
                    if ext not in custom_rules[cat]:
                        custom_rules[cat].append(ext)
                    custom_ext_map[ext] = cat
                    categorized_count += 1
                    break
                print("  Opción inválida.")
            except ValueError:
                print("  Opción inválida.")

        base_dest = cfg.dest_map.get(cat, cat)
        out_root = cfg.output_root or cfg.root
        dest_dir = out_root / base_dest
        if not cfg.no_subdirs and cat in DATED_CATEGORIES:
            dt = get_date_taken(f)
            dest_dir = dest_dir / str(dt.year) / f"{dt.month:02d}-{MONTHS_ES[dt.month - 1]}"

        dest_path = generate_non_conflicting_name(dest_dir / f.name)

        if cfg.dry_run:
            print(f"  → [SIMULACIÓN] {dest_path}\n")
        else:
            dest_dir.mkdir(parents=True, exist_ok=True)
            shutil.move(str(f), str(dest_path))
            print(f"  → Movido a: {dest_path}\n")

    print(f"\nFinalizado. Categorizados: {categorized_count} | Saltados: {skipped_count}")
    if new_categories:
        print(f"Nuevas categorías: {', '.join(new_categories)}")
        resp = input("\nGuardar reglas actualizadas para usos futuros? [s/N]: ").strip().lower()
        if resp in ("s", "si", "sí", "y", "yes"):
            rules_path = Path.home() / ".config" / "organizador" / "rules.json"
            rules_path.parent.mkdir(parents=True, exist_ok=True)
            with rules_path.open("w", encoding="utf-8") as f:
                json.dump(custom_rules, f, ensure_ascii=False, indent=2)
            print(f"Reglas guardadas en: {rules_path}")


# ──────────────────────────────────────────
# MODO FUSIONAR (MERGE)
# ──────────────────────────────────────────
def merge_directories(
    sources: List[Path],
    output: Path,
    cfg: OrganizerConfig,
) -> None:
    """Fusiona archivos de múltiples directorios en un destino organizado."""
    ext_map = build_ext_map(cfg.rules)
    out_root = output.resolve()

    destination_roots = {
        out_root / dest_str for dest_str in cfg.dest_map.values()
    }

    logging.info("Fusionando %d directorio(s) → %s", len(sources), out_root)

    all_tasks: List[tuple] = []

    for src in sources:
        src = src.resolve()
        if not src.is_dir():
            logging.warning("No es un directorio válido, saltando: %s", src)
            continue
        if src == out_root:
            logging.warning("Origen y destino son iguales, saltando: %s", src)
            continue
        src_files = [
            f for f in iter_files(src, cfg.recursive)
            if not f.name.startswith(".") and f.suffix.lower() not in TEMP_EXTENSIONS
        ]
        logging.info("  %s → %d archivos", src, len(src_files))
        for f in src_files:
            all_tasks.append((f, src))

    moves: List[MoveResult] = []
    stats: Dict[str, int] = defaultdict(int)
    total_bytes = 0

    progress = (
        tqdm(total=len(all_tasks), desc="Fusionando", unit="archivo")
        if HAS_TQDM else None
    )

    for f, src_root in all_tasks:
        result = _process_file(f, cfg, destination_roots, ext_map, root=src_root)
        moves.append(result)
        stats[result.status] += 1
        if result.status == "moved":
            try:
                total_bytes += int(result.reason)
            except (ValueError, TypeError):
                pass
        if progress:
            progress.update(1)

    if progress:
        progress.close()

    if cfg.undo_log_path and not cfg.dry_run:
        save_moves(moves, cfg.undo_log_path)

    print()
    logging.info("═══════════ REPORTE DE FUSIÓN ═══════════")
    logging.info("✅ Movidos:   %d  (%s)", stats["moved"], _fmt_bytes(total_bytes))
    logging.info("♻️  Duplicados: %d", stats["duplicate"])
    logging.info("🗑️  Eliminados: %d", stats["deleted"])
    logging.info("⏭️  Omitidos:  %d", stats["skipped"])
    logging.info("❌ Errores:   %d", stats["error"])
    logging.info("══════════════════════════════════════════")


# ──────────────────────────────────────────
# CLI
# ──────────────────────────────────────────
def _parse_bytes(value: str) -> int:
    value = value.strip().upper()
    units = {"KB": 1_024, "MB": 1_024**2, "GB": 1_024**3, "B": 1}
    for suffix, multiplier in units.items():
        if value.endswith(suffix):
            return int(float(value[: -len(suffix)]) * multiplier)
    return int(value)


def _parse_date(value: str) -> datetime:
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue
    raise argparse.ArgumentTypeError(
        f"Formato de fecha no reconocido: '{value}'. Usa YYYY-MM-DD o DD/MM/YYYY."
    )


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Organizador de Archivos v5.0 — "
            "Spec v6.0 · Duplicados · EXIF · Paralelismo · Filtros"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )

    # ── Directorio ───────────────────────────────────────────────────────
    parser.add_argument(
        "path", nargs="?", type=Path,
        help="Carpeta a organizar (sobreescribe --dir)",
    )
    parser.add_argument(
        "--dir", dest="directory", type=Path,
        help="Carpeta a organizar",
    )
    parser.add_argument(
        "--output-dir", dest="output_dir", type=Path,
        help="Carpeta destino externa (default: misma que origen)",
    )

    # ── Reglas ───────────────────────────────────────────────────────────
    parser.add_argument("--rules", type=Path,
                        help="JSON de reglas personalizadas de extensiones")

    # ── Modos ────────────────────────────────────────────────────────────
    parser.add_argument("--dry-run", action="store_true",
                        help="Solo simular, no mover nada")
    parser.add_argument("--confirm", action="store_true",
                        help="Mostrar resumen y pedir confirmación antes de mover")
    parser.add_argument("--recursive", "-r", action="store_true",
                        help="Buscar archivos en subcarpetas")
    parser.add_argument("--no-clean", action="store_true",
                        help="No eliminar carpetas vacías al finalizar")
    parser.add_argument("--no-subdirs", action="store_true",
                        help="No crear subcarpetas por año/mes")

    # ── Duplicados ───────────────────────────────────────────────────────
    parser.add_argument("--delete-duplicates", action="store_true",
                        help="Eliminar duplicados exactos (SHA-256) en lugar de omitirlos")

    # ── Categorías ───────────────────────────────────────────────────────
    parser.add_argument(
        "--skip-categories", nargs="+", metavar="CAT",
        help="Categorías a ignorar (ej: --skip-categories Otros Código_Fuente)",
    )

    # ── Rendimiento ──────────────────────────────────────────────────────
    parser.add_argument("--workers", type=int, default=4, metavar="N",
                        help="Hilos de procesamiento paralelo (default: 4)")

    # ── Filtros ──────────────────────────────────────────────────────────
    parser.add_argument("--min-size", type=_parse_bytes, default=0, metavar="SIZE",
                        help="Tamaño mínimo (ej: 100KB, 1MB)")
    parser.add_argument("--max-size", type=_parse_bytes, default=0, metavar="SIZE",
                        help="Tamaño máximo (ej: 500MB, 2GB)")
    parser.add_argument("--since", type=_parse_date, metavar="FECHA",
                        help="Solo archivos modificados desde esta fecha (YYYY-MM-DD)")

    # ── Logging ──────────────────────────────────────────────────────────
    parser.add_argument("--verbose", "-v", action="store_true",
                        help="Logs detallados (DEBUG)")
    parser.add_argument("--log-file", type=Path, metavar="ARCHIVO",
                        help="Guardar log en un archivo de texto")

    # ── Undo ─────────────────────────────────────────────────────────────
    parser.add_argument("--undo", type=Path, metavar="JSON",
                        help="Revertir sesión anterior (pasa el JSON de deshacer)")
    parser.add_argument(
        "--undo-log", type=Path,
        default=Path.home() / "Downloads" / "_organizar_undo.json",
        metavar="JSON",
        help="Ruta del log de deshacer (default: ~/Downloads/_organizar_undo.json)",
    )

    # ── Modos especiales ──────────────────────────────────────────────────
    parser.add_argument("--stats", action="store_true",
                        help="Mostrar estadísticas del directorio sin organizar")
    parser.add_argument("--categorize", action="store_true",
                        help="Clasificar archivos 'Otros' de forma interactiva")
    parser.add_argument("--merge", nargs="+", type=Path, metavar="DIR",
                        help="Fusionar múltiples directorios en uno organizado "
                             "(ej: --merge DIR1 DIR2 --output-dir DEST)")

    args = parser.parse_args()
    setup_logging(args.verbose, args.log_file)

    # ── Modo deshacer ────────────────────────────────────────────────────
    if args.undo:
        undo_moves(args.undo, args.dry_run)
        return

    target_dir: Optional[Path] = args.path if args.path else args.directory
    if target_dir is None:
        default = Path.home() / "Downloads"
        try:
            raw = input(f"Ruta a organizar (Enter para {default}): ").strip()
            target_dir = Path(raw) if raw else default
        except (EOFError, KeyboardInterrupt):
            print()
            sys.exit(0)

    # ── Modo stats ──────────────────────────────────────────────────────
    if args.stats:
        if not target_dir.exists() or not target_dir.is_dir():
            logging.error("El directorio no existe o no es válido: %s", target_dir)
            sys.exit(1)
        if not HAS_PILLOW:
            logging.warning("Pillow no instalado — EXIF deshabilitado. pip install Pillow")
        if not HAS_TQDM:
            logging.warning("tqdm no instalado — sin barra de progreso. pip install tqdm")
        rules = load_rules(args.rules)
        cfg = OrganizerConfig(
            root=target_dir.resolve(), rules=rules,
            dest_map=build_dest_map(rules),
            output_root=args.output_dir.resolve() if args.output_dir else None,
            dry_run=args.dry_run, no_clean=True,
            recursive=args.recursive, delete_duplicates=args.delete_duplicates,
            no_subdirs=args.no_subdirs, workers=max(1, args.workers),
            min_size=args.min_size, max_size=args.max_size,
            since=args.since, skip_categories=args.skip_categories,
            undo_log_path=args.undo_log,
        )
        analyze_directory(cfg)
        return

    # ── Modo categorizar ────────────────────────────────────────────────
    if args.categorize:
        if not target_dir.exists() or not target_dir.is_dir():
            logging.error("El directorio no existe o no es válido: %s", target_dir)
            sys.exit(1)
        if not HAS_TQDM:
            logging.warning("tqdm no instalado — sin barra de progreso. pip install tqdm")
        rules = load_rules(args.rules)
        cfg = OrganizerConfig(
            root=target_dir.resolve(), rules=rules,
            dest_map=build_dest_map(rules),
            output_root=args.output_dir.resolve() if args.output_dir else None,
            dry_run=args.dry_run, no_clean=True,
            recursive=args.recursive, delete_duplicates=args.delete_duplicates,
            no_subdirs=args.no_subdirs, workers=max(1, args.workers),
            min_size=args.min_size, max_size=args.max_size,
            since=args.since, skip_categories=args.skip_categories,
            undo_log_path=args.undo_log,
        )
        interactive_categorize(cfg)
        return

    # ── Modo fusionar ───────────────────────────────────────────────────
    if args.merge:
        output = (args.output_dir or target_dir).resolve()
        output.mkdir(parents=True, exist_ok=True)
        if not HAS_TQDM:
            logging.warning("tqdm no instalado — sin barra de progreso. pip install tqdm")
        rules = load_rules(args.rules)
        cfg = OrganizerConfig(
            root=output, rules=rules,
            dest_map=build_dest_map(rules),
            output_root=output,
            dry_run=args.dry_run, no_clean=True,
            recursive=args.recursive, delete_duplicates=args.delete_duplicates,
            no_subdirs=args.no_subdirs, workers=max(1, args.workers),
            min_size=args.min_size, max_size=args.max_size,
            since=args.since, skip_categories=args.skip_categories,
            undo_log_path=args.undo_log,
        )
        merge_directories(args.merge, output, cfg)
        return

    # ── Modo normal ─────────────────────────────────────────────────────
    if not target_dir.exists() or not target_dir.is_dir():
        logging.error("El directorio no existe o no es válido: %s", target_dir)
        sys.exit(1)

    if args.confirm and not args.dry_run:
        target_preview = target_dir
        print(f"\n  Carpeta : {target_preview}")
        print(f"  Modo    : {'Recursivo' if args.recursive else 'Solo raíz'}")
        if args.skip_categories:
            print(f"  Ignorar : {', '.join(args.skip_categories)}")
        print()
        resp = input("Continuar con la organización? [s/N]: ").strip().lower()
        if resp not in ("s", "si", "sí", "y", "yes"):
            print("Cancelado.")
            sys.exit(0)

    if not HAS_PILLOW:
        logging.warning(
            "Pillow no instalado — clasificación EXIF deshabilitada. "
            "pip install Pillow"
        )
    if not HAS_TQDM:
        logging.warning(
            "tqdm no instalado — sin barra de progreso. "
            "pip install tqdm"
        )

    rules = load_rules(args.rules)
    dest_map = build_dest_map(rules)

    cfg = OrganizerConfig(
        root=target_dir.resolve(), rules=rules, dest_map=dest_map,
        output_root=args.output_dir.resolve() if args.output_dir else None,
        dry_run=args.dry_run, no_clean=args.no_clean,
        recursive=args.recursive, delete_duplicates=args.delete_duplicates,
        no_subdirs=args.no_subdirs, workers=max(1, args.workers),
        min_size=args.min_size, max_size=args.max_size,
        since=args.since, skip_categories=args.skip_categories,
        undo_log_path=args.undo_log,
    )

    organize_directory(cfg)


if __name__ == "__main__":
    main()