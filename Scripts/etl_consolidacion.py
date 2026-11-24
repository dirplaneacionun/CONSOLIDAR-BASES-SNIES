"""
ETL — Consolidación SNIES Colombia

Consolida los archivos Excel anuales del SNIES (admitidos, inscritos, matriculados en
primer curso, matriculados y graduados) en un Parquet por grupo y en un
Consolidado.parquet. Aplica normalización de encabezados y valores, filtrado de códigos
SNIES inválidos y validaciones de integridad previas a la escritura de cada archivo.

Dependencias: pip install -r requirements.txt
"""

import argparse
import atexit
import difflib
import functools
import gc
import logging
import os
import re
import sys
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, NamedTuple, Optional

import warnings

import pandas as pd

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


def _resolve_excel_engine() -> str:
    """Selecciona el motor de lectura Excel: calamine (Rust, más rápido y apto para
    hilos) si está disponible; en caso contrario, openpyxl."""
    try:
        import python_calamine  # noqa: F401
    except ImportError:
        return "openpyxl"
    major, minor = (int(p) for p in pd.__version__.split(".")[:2])
    if (major, minor) < (2, 2):  # El motor "calamine" requiere pandas >= 2.2
        return "openpyxl"
    return "calamine"


_EXCEL_ENGINE = _resolve_excel_engine()

try:
    from rich.console import Console
    from rich.logging import RichHandler
    from rich.markup import escape as rich_escape
    from rich.progress import BarColumn, Progress, SpinnerColumn, TextColumn, TimeElapsedColumn
    from rich.table import Table
except ImportError:
    print("[ERROR] La librería 'rich' no está instalada.")
    print("Instálala con: pip install rich")
    sys.exit(1)

# =============================================================================
# Consola compartida y logging
# =============================================================================

# Con salida redirigida (Programador de tareas, '> salida.txt') rich asume 80 columnas
# y trunca las tablas (se pierde la columna Estado del Resumen Global), por lo que se
# fija un ancho constante. En terminal interactiva se utiliza el ancho real de la ventana.
_CONSOLE_WIDTH_NO_TTY = 140
console = Console(
    highlight=False,
    width=None if sys.stdout is not None and sys.stdout.isatty() else _CONSOLE_WIDTH_NO_TTY,
)


def setup_logging(log_file: Optional[Path] = None, level: str = "INFO") -> bool:
    """Configura el registro en consola y en archivo. Retorna True si el log en archivo quedó activo."""
    handlers: list[logging.Handler] = [
        RichHandler(console=console, rich_tracebacks=True, show_path=False, markup=False)
    ]
    file_error: Optional[OSError] = None
    if log_file:
        try:
            file_handler = logging.FileHandler(log_file, encoding="utf-8")
        except OSError as exc:
            file_error = exc
        else:
            file_handler.setFormatter(
                logging.Formatter("%(asctime)s %(levelname)-8s %(message)s", datefmt="%H:%M:%S")
            )
            handlers.append(file_handler)
            audit_logger.addHandler(file_handler)
            audit_logger.setLevel(getattr(logging, level.upper(), logging.INFO))
    logging.basicConfig(
        level=getattr(logging, level.upper(), logging.INFO),
        format="%(message)s",
        datefmt="[%H:%M:%S]",
        handlers=handlers,
        force=True,
    )
    if file_error is not None:
        logger.warning("No se pudo abrir el log '%s': %s. Solo log en consola.",
                       log_file, file_error)
    return bool(log_file) and file_error is None


logger = logging.getLogger("etl")
audit_logger = logging.getLogger("etl.audit")
audit_logger.addHandler(logging.NullHandler())
audit_logger.propagate = False


class LogEntry(NamedTuple):
    level: str    # Valores admitidos: "ERROR", "WARNING", "INFO", "FILTRO"
    message: str


class YearMismatch(NamedTuple):
    rows: int                 # filas con AÑO distinto al año del nombre del archivo
    total: int                # filas con AÑO válido en el archivo
    sample: dict[str, int]    # años encontrados → filas (los 3 más frecuentes)


class FileResult(NamedTuple):
    df: pd.DataFrame
    rows_filtered: int
    raw_rows: int
    logs: list[LogEntry]
    extra_cols: list[str]
    unknown_snies: set[int]   # códigos SNIES ausentes en Programas.xlsx
    year_mismatch: Optional[YearMismatch]


class GroupResult(NamedTuple):
    name: str
    files_count: int
    total_raw: int
    total_filtered: int
    final_rows: int
    final_cols: int
    years: list[int]
    file_size_mb: float
    elapsed: float
    status: str


# =============================================================================
# Configuración
# =============================================================================

BASE_DIR = Path(__file__).resolve().parent.parent
OUTPUT_DIR = BASE_DIR / "Salidas"
FUENTES_DIR = BASE_DIR / "Fuentes"
LOGS_DIR = BASE_DIR / "Logs"

MAX_LOG_FILES = 10
DEFAULT_WORKERS = 4         # Hilos de lectura Excel con el motor calamine
LOG_PATTERN = "etl_*.log"   # Nombre con marca de tiempo: etl_AAAA-MM-DD_HH-MM-SS.log


def _init_paths(base: Path) -> None:
    """Redefine las rutas globales del proyecto a partir de un directorio base alternativo (--base-dir)."""
    global BASE_DIR, OUTPUT_DIR, FUENTES_DIR, LOGS_DIR
    BASE_DIR = base.resolve()
    OUTPUT_DIR = BASE_DIR / "Salidas"
    FUENTES_DIR = BASE_DIR / "Fuentes"
    LOGS_DIR = BASE_DIR / "Logs"


def _new_log_path() -> Path:
    """Crea la carpeta de logs si no existe y retorna la ruta del log de la ejecución
    actual (etl_AAAA-MM-DD_HH-MM-SS.log)."""
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    return LOGS_DIR / f"etl_{time.strftime('%Y-%m-%d_%H-%M-%S')}.log"


def _log_timestamp(path: Path) -> str:
    """Marca de tiempo del nombre solo con dígitos: ordena cronológicamente tanto
    el formato actual (etl_2026-11-04_09-15-29) como el anterior (etl_20261104_091529)."""
    return re.sub(r"\D", "", path.stem)


def _prune_old_logs(keep: int = MAX_LOG_FILES) -> None:
    """Conserva solo los `keep` logs más recientes en LOGS_DIR."""
    logs = sorted(LOGS_DIR.glob(LOG_PATTERN), key=_log_timestamp, reverse=True)
    for old in logs[keep:]:
        try:
            old.unlink()
        except OSError as exc:
            logger.warning("No se pudo eliminar el log antiguo '%s': %s", old.name, exc)


# Archivo de bloqueo junto al script (carpeta Scripts): permite una única ejecución
# simultánea por instalación, independientemente del valor de --base-dir.
_LOCK_PATH = Path(__file__).resolve().parent / ".etl_consolidacion.lock"
_lock_handle = None   # Se mantiene abierto durante toda la ejecución


def _acquire_single_instance_lock() -> bool:
    """Impide dos ejecuciones simultáneas (p. ej. tarea programada y ejecución
    manual), que se bloquearían mutuamente al reemplazar los mismos Parquets.
    Utiliza un bloqueo del sistema operativo, liberado automáticamente al finalizar
    el proceso (incluso si termina de forma anómala), por lo que no quedan bloqueos
    huérfanos. Retorna False si otra instancia ya lo mantiene."""
    global _lock_handle
    fh = open(_LOCK_PATH, "a+")
    try:
        if os.name == "nt":
            import msvcrt
            fh.seek(0)
            msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        fh.close()
        return False
    _lock_handle = fh
    atexit.register(_release_single_instance_lock)
    return True


def _release_single_instance_lock() -> None:
    """Libera el bloqueo y elimina el archivo, que solo existe mientras hay una
    ejecución en curso. Si el proceso termina sin pasar por esta función, el archivo
    residual no bloquea nada: la siguiente ejecución lo reutiliza y lo elimina."""
    global _lock_handle
    if _lock_handle is None:
        return
    try:
        if os.name == "nt":
            import msvcrt
            _lock_handle.seek(0)
            msvcrt.locking(_lock_handle.fileno(), msvcrt.LK_UNLCK, 1)
        _lock_handle.close()
    except OSError:
        pass
    _lock_handle = None
    try:
        _LOCK_PATH.unlink(missing_ok=True)
    except OSError:
        pass   # Otra instancia lo mantiene abierto; será ella quien lo elimine


_PENDING_TMP: list[Path] = []   # Temporales que no pudieron eliminarse tras una escritura interrumpida


def _remove_pending_tmp() -> None:
    """Elimina, al finalizar el proceso, los temporales que quedaron abiertos por una
    escritura interrumpida: mientras la excepción se propaga, el escritor conserva el
    archivo abierto y Windows impide borrarlo."""
    gc.collect()
    for tmp_path in _PENDING_TMP:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass   # Se sobrescribirá en la siguiente ejecución


atexit.register(_remove_pending_tmp)


def _atomic_write(output_path: Path, write: Callable[[Path], None]) -> None:
    """Escritura atómica: escribe en '<archivo>.tmp' y lo renombra al finalizar. Si la
    escritura falla, el archivo previo permanece intacto (sin corrupción ni truncado)."""
    tmp_path = output_path.with_name(output_path.name + ".tmp")
    try:
        write(tmp_path)
        os.replace(tmp_path, output_path)
    finally:
        # Un fallo al borrar el temporal no debe enmascarar la excepción original (p. ej.
        # KeyboardInterrupt durante la escritura); su eliminación se reintenta al salir.
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            _PENDING_TMP.append(tmp_path)


@dataclass(frozen=True, slots=True)
class GroupConfig:
    name: str
    folder: str
    output: str
    conteo_col: str
    poblacion: str


GROUPS = [
    GroupConfig(
        name="Estudiantes admitidos",
        folder="Estudiantes admitidos",
        output="Estudiantes admitidos.parquet",
        conteo_col="ADMITIDOS",
        poblacion="ADMITIDOS",
    ),
    GroupConfig(
        name="Estudiantes inscritos",
        folder="Estudiantes inscritos",
        output="Estudiantes inscritos.parquet",
        conteo_col="INSCRITOS",
        poblacion="INSCRITOS",
    ),
    GroupConfig(
        name="Estudiantes matriculados en primer curso",
        folder="Estudiantes matriculados en primer curso",
        output="Estudiantes matriculados en primer curso.parquet",
        conteo_col="MATRICULADOS_PRIMER_CURSO",
        poblacion="MATRICULADOS EN PRIMER CURSO",
    ),
    GroupConfig(
        name="Estudiantes matriculados",
        folder="Estudiantes matriculados",
        output="Estudiantes matriculados.parquet",
        conteo_col="MATRICULADOS",
        poblacion="MATRICULADOS",
    ),
    GroupConfig(
        name="Estudiantes graduados",
        folder="Estudiantes graduados",
        output="Estudiantes graduados.parquet",
        conteo_col="GRADUADOS",
        poblacion="GRADUADOS",
    ),
]

# Orden canónico de columnas en el Parquet de salida
CANONICAL_ORDER = [
    "CODIGO_DE_LA_INSTITUCION",
    "IES_PADRE",
    "INSTITUCION_DE_EDUCACION_SUPERIOR_IES",
    "TIPO_IES",
    "ID_SECTOR_IES",
    "SECTOR_IES",
    "ID_CARACTER_IES",
    "CARACTER_IES",
    "CODIGO_DEL_DEPARTAMENTO_IES",
    "DEPARTAMENTO_DE_DOMICILIO_DE_LA_IES",
    "CODIGO_DEL_MUNICIPIO_IES",
    "MUNICIPIO_DE_DOMICILIO_DE_LA_IES",
    "CODIGO_SNIES_DEL_PROGRAMA",
    "PROGRAMA_ACADEMICO",
    "ID_NIVEL_ACADEMICO",
    "NIVEL_ACADEMICO",
    "ID_NIVEL_DE_FORMACION",
    "NIVEL_DE_FORMACION",
    "ID_MODALIDAD",
    "MODALIDAD",
    "ID_AREA",
    "AREA_DE_CONOCIMIENTO",
    "ID_NUCLEO",
    "NUCLEO_BASICO_DEL_CONOCIMIENTO_NBC",
    "ID_CINE_CAMPO_AMPLIO",
    "DESC_CINE_CAMPO_AMPLIO",
    "ID_CINE_CAMPO_ESPECIFICO",
    "DESC_CINE_CAMPO_ESPECIFICO",
    "ID_CINE_CAMPO_DETALLADO",
    "DESC_CINE_CAMPO_DETALLADO",
    "CODIGO_DEL_DEPARTAMENTO_PROGRAMA",
    "DEPARTAMENTO_DE_OFERTA_DEL_PROGRAMA",
    "CODIGO_DEL_MUNICIPIO_PROGRAMA",
    "MUNICIPIO_DE_OFERTA_DEL_PROGRAMA",
    "ID_SEXO",
    "SEXO",
    "AÑO",
    "SEMESTRE",
    "IES_ACREDITADA",
    "PROGRAMA_ACREDITADO",
    # La columna de conteo (conteo_col) se inserta en esta posición durante la ejecución
    "POBLACION",
]

# Columnas universales (presentes en todos los períodos de la fuente), usadas en V7 y V9
UNIVERSAL_COLS = {
    "CODIGO_DE_LA_INSTITUCION", "IES_PADRE", "INSTITUCION_DE_EDUCACION_SUPERIOR_IES",
    "TIPO_IES", "ID_SECTOR_IES", "SECTOR_IES", "ID_CARACTER_IES", "CARACTER_IES",
    "CODIGO_DEL_DEPARTAMENTO_IES", "DEPARTAMENTO_DE_DOMICILIO_DE_LA_IES",
    "CODIGO_DEL_MUNICIPIO_IES", "MUNICIPIO_DE_DOMICILIO_DE_LA_IES",
    "CODIGO_SNIES_DEL_PROGRAMA", "PROGRAMA_ACADEMICO",
    "ID_NIVEL_ACADEMICO", "NIVEL_ACADEMICO", "ID_NIVEL_DE_FORMACION", "NIVEL_DE_FORMACION",
    "ID_MODALIDAD", "MODALIDAD", "ID_AREA", "AREA_DE_CONOCIMIENTO",
    "ID_NUCLEO", "NUCLEO_BASICO_DEL_CONOCIMIENTO_NBC",
    "CODIGO_DEL_DEPARTAMENTO_PROGRAMA", "DEPARTAMENTO_DE_OFERTA_DEL_PROGRAMA",
    "CODIGO_DEL_MUNICIPIO_PROGRAMA", "MUNICIPIO_DE_OFERTA_DEL_PROGRAMA",
    "ID_SEXO", "SEXO", "AÑO", "SEMESTRE", "POBLACION",
}

# Columnas enteras (tipo Int64 con soporte de nulos)
INT64_COLS = {
    "CODIGO_DE_LA_INSTITUCION", "CODIGO_SNIES_DEL_PROGRAMA",
    "CODIGO_DEL_DEPARTAMENTO_IES", "CODIGO_DEL_MUNICIPIO_IES",
    "ID_SECTOR_IES", "ID_CARACTER_IES", "ID_MODALIDAD",
    "ID_NIVEL_ACADEMICO", "ID_NIVEL_DE_FORMACION",
    "ID_CINE_CAMPO_AMPLIO", "ID_CINE_CAMPO_ESPECIFICO", "ID_CINE_CAMPO_DETALLADO",
    "AÑO", "SEMESTRE",
    # La columna de conteo no se incluye porque depende del grupo: se agrega en cada
    # uso mediante INT64_COLS | {conteo_col}
}

# Columnas de código que en la fuente contienen marcadores de texto ('Sin clasificar',
# 'Sin información', 'Sin programa especifico'). Se almacenan como texto en todos los
# grupos: los valores fuente se conservan sin modificación y el tipo de dato es idéntico
# en los cinco Parquets y en el Consolidado. Los códigos numéricos se representan
# sin decimales (p. ej. '1101', no '1101.0').
TEXT_PRESERVED_COLS = {
    "ID_AREA", "ID_NUCLEO", "ID_SEXO",
    "CODIGO_DEL_DEPARTAMENTO_PROGRAMA", "CODIGO_DEL_MUNICIPIO_PROGRAMA",
}


def _required_numeric(conteo_col: str) -> set[str]:
    """Columnas que deben ser numéricas (año, semestre, código SNIES y conteo), usadas
    como llave o en agregaciones de Power BI. Un valor no numérico en ellas no puede
    conservarse sin invalidar su uso: la validación V6 aborta el grupo."""
    return {"AÑO", "SEMESTRE", "CODIGO_SNIES_DEL_PROGRAMA", conteo_col}

# Columnas de texto (tipo string de pandas)
STRING_COLS = {
    "IES_PADRE", "INSTITUCION_DE_EDUCACION_SUPERIOR_IES", "TIPO_IES",
    "SECTOR_IES", "CARACTER_IES", "DEPARTAMENTO_DE_DOMICILIO_DE_LA_IES",
    "MUNICIPIO_DE_DOMICILIO_DE_LA_IES", "PROGRAMA_ACADEMICO",
    "NIVEL_ACADEMICO", "NIVEL_DE_FORMACION", "MODALIDAD", "AREA_DE_CONOCIMIENTO",
    "NUCLEO_BASICO_DEL_CONOCIMIENTO_NBC", "DESC_CINE_CAMPO_AMPLIO",
    "DESC_CINE_CAMPO_ESPECIFICO", "DESC_CINE_CAMPO_DETALLADO",
    "DEPARTAMENTO_DE_OFERTA_DEL_PROGRAMA", "MUNICIPIO_DE_OFERTA_DEL_PROGRAMA",
    "SEXO", "IES_ACREDITADA", "PROGRAMA_ACREDITADO", "POBLACION",
}

# =============================================================================
# Diccionarios de mapeo
# =============================================================================

# Primera pasada: variantes históricas (2014-2015) de encabezados sin guion bajo
LEGACY_MAP = {
    "IDSECTOR":         "ID_SECTOR_IES",
    "IDCARACTER":       "ID_CARACTER_IES",
    "IDMETODOLOGIA":    "ID_METODOLOGIA",   # Se resuelve en la segunda pasada
    "IDNIVEL":          "ID_NIVEL_ACADEMICO",
    "IDNIVELFORMACION": "ID_NIVEL_DE_FORMACION",
    "IDAREA":           "ID_AREA",
    "IDNUCLEO":         "ID_NUCLEO",
}

# Segunda pasada: mapeo al esquema canónico final
CANONICAL_MAP = {
    # Variantes entre períodos de la fuente
    "ID_CARACTER":             "ID_CARACTER_IES",
    "ID_SECTOR":               "ID_SECTOR_IES",
    "ID_METODOLOGIA":          "ID_MODALIDAD",
    "METODOLOGIA":             "MODALIDAD",
    "ID_AREA_DE_CONOCIMIENTO": "ID_AREA",
    "ID_GENERO":               "ID_SEXO",
    "GENERO":                  "SEXO",
    "IESPADRE":                "IES_PADRE",
    "PRINCIPAL_O_SECCIONAL":   "TIPO_IES",
    "ID_NIVEL":                "ID_NIVEL_ACADEMICO",
    "ID_NIVEL_FORMACION":      "ID_NIVEL_DE_FORMACION",
    # Variantes de código de municipio
    "CODIGO_DEL_MUNICIPIO":         "CODIGO_DEL_MUNICIPIO_IES",
    "CDIGO_DEL_MUNICIPIO_PROGRAMA": "CODIGO_DEL_MUNICIPIO_PROGRAMA",
    # Variantes de clasificación CINE
    "ID_CINE_CAMPO_AMPLIO_DESC":  "ID_CINE_CAMPO_AMPLIO",
    "CINE_CAMPO_AMPLIO":          "DESC_CINE_CAMPO_AMPLIO",
    "ID_CINE_CODIGO_DETALLADO":   "ID_CINE_CAMPO_DETALLADO",
    "DESC_CINE_CODIGO_DETALLADO": "DESC_CINE_CAMPO_DETALLADO",
    # Conteo — Admitidos
    "ADMITIDOS_2014":  "ADMITIDOS",
    "ADMITIDOS_2015":  "ADMITIDOS",
    "ADMITDOS_2015":   "ADMITIDOS",   # Error ortográfico documentado en la fuente (variante de respaldo)
    "ADMITIDOS_2016":  "ADMITIDOS",
    "ADMITDOS_2016":   "ADMITIDOS",   # Error ortográfico documentado en la fuente (variante de respaldo)
    "ADMISIONES_2017": "ADMITIDOS",
    "ADMISIONES_2018": "ADMITIDOS",
    # Conteo — Inscritos
    "INSCRITOS_2014":     "INSCRITOS",
    "INSCRITOS_2015":     "INSCRITOS",
    "INSCRITOS_2016":     "INSCRITOS",
    "INSCRIPCIONES_2017": "INSCRITOS",
    "INSCRIPCIONES_2018": "INSCRITOS",
    # Conteo — Matriculados Primer Curso
    "PRIMER_CURSO_2014": "MATRICULADOS_PRIMER_CURSO",
    "PRIMER_CURSO_2015": "MATRICULADOS_PRIMER_CURSO",
    "PRIMERCURSO_2015":  "MATRICULADOS_PRIMER_CURSO",  # Variante de respaldo sin espacio
    "PRIMER_CURSO_2016": "MATRICULADOS_PRIMER_CURSO",
    "PRIMER_CURSO_2017": "MATRICULADOS_PRIMER_CURSO",
    "PRIMER_CURSO_2018": "MATRICULADOS_PRIMER_CURSO",
    "PRIMER_CURSO_2019": "MATRICULADOS_PRIMER_CURSO",
    "PRIMER_CURSO":      "MATRICULADOS_PRIMER_CURSO",
    # Conteo — Matriculados
    "MATRICULADOS_2014": "MATRICULADOS",
    "MATRICULADOS_2015": "MATRICULADOS",
    "MATRICULADOS_2016": "MATRICULADOS",
    "MATRICULADOS_2017": "MATRICULADOS",
    "MATRICULADOS_2018": "MATRICULADOS",
}

# Columnas no canónicas aceptadas como adiciones legítimas del esquema (nombre
# normalizado, p. ej. "SEXO_BIOLOGICO"): se conservan al final y no se reportan como
# desviación de esquema (V8) ni como posible renombre (V9). Aplicar únicamente si no
# corresponden al renombre de una columna existente; en ese caso deben agregarse a
# CANONICAL_MAP.
ACCEPTED_EXTRA_COLS: set[str] = set()

# =============================================================================
# Normalización
# =============================================================================

@functools.lru_cache(maxsize=8192)
def _remove_tildes_preserve_enie(text: str) -> str:
    """Elimina tildes y demás diacríticos de un texto, conservando la letra Ñ."""
    result = []
    for char in text:
        if char in ("Ñ", "ñ"):
            result.append(char)
        else:
            nfd = unicodedata.normalize("NFD", char)
            result.append("".join(c for c in nfd if unicodedata.category(c) != "Mn"))
    return "".join(result)


def normalize_header(name) -> str:
    """Normaliza un encabezado de columna: mayúsculas, sin tildes (se conserva la Ñ), espacios
    reemplazados por guion bajo y sin caracteres fuera del conjunto [A-Z0-9_Ñ]."""
    if not isinstance(name, str):
        name = str(name)
    name = re.sub(r"[\n\r\t]", " ", name)    # Saltos de línea y tabulaciones pasan a espacio
    name = name.strip()                        # Elimina espacios en los extremos
    name = re.sub(r" +", " ", name)            # Colapsa espacios consecutivos
    name = name.upper()                        # Convierte a mayúsculas
    name = _remove_tildes_preserve_enie(name)  # Elimina tildes y diacríticos (conserva la Ñ)
    name = name.replace(" ", "_")              # Sustituye espacios por guion bajo
    name = re.sub(r"[^A-Z0-9_Ñ]", "", name)  # Elimina cualquier carácter fuera de [A-Z0-9_Ñ]
    return name


# Artefactos de codificación que impiden convertir a número sin alterar su valor:
# secuencias literales tipo '<U+FEFF>' (BOM exportado como texto), caracteres
# invisibles (BOM, ancho cero) y espacios, incluidos los espacios duros (\xa0).
_ENCODING_ARTIFACTS_RE = re.compile(r"<U\+[0-9A-Fa-f]{4,6}>|[\s\ufeff\u200b\u200c\u200d\u2060]")


def _to_numeric_robust(values: pd.Series) -> tuple[pd.Series, pd.Series]:
    """Convierte a numérico con pd.to_numeric y reintenta tras eliminar artefactos de
    codificación. Retorna (valores numéricos, máscara de valores recuperados)."""
    numeric = pd.to_numeric(values, errors="coerce")
    recovered = pd.Series(False, index=values.index)
    failed = numeric.isna() & values.notna()
    if failed.any():
        cleaned = values[failed].astype(str).str.replace(_ENCODING_ARTIFACTS_RE, "", regex=True)
        retry = pd.to_numeric(cleaned, errors="coerce").dropna()
        if not retry.empty:
            numeric = numeric.astype("float64")
            numeric.loc[retry.index] = retry
            recovered.loc[retry.index] = True
    return numeric, recovered


def _normalize_col_vectorized(col: pd.Series) -> pd.Series:
    """Aplica la normalización de texto de forma vectorizada sobre una columna."""
    mask_null = col.isna()
    if mask_null.all():
        return col
    non_null = col[~mask_null].astype(str)
    non_null = (
        non_null
        .str.replace(r"[\n\r\t]", " ", regex=True)
        .str.strip()
        .str.replace(r" +", " ", regex=True)
        .str.upper()
    )
    # Las tildes se eliminan solo sobre los valores únicos para reducir el costo de
    # procesamiento
    tilde_map = {v: _remove_tildes_preserve_enie(v) for v in non_null.unique()}
    normalized = non_null.map(tilde_map).reindex(col.index)
    return col.where(mask_null, other=normalized)


# =============================================================================
# Validación de entrada
# =============================================================================

_STANDARD_PROGRAMAS_NAME = "Programas.xlsx"


def find_programas_file() -> Path:
    """Localiza 'Programas.xlsx' en FUENTES_DIR sin distinguir mayúsculas de minúsculas."""
    if not FUENTES_DIR.is_dir():
        raise RuntimeError(
            f"No se encontro la carpeta de fuentes: {FUENTES_DIR}. "
            "Verifique que la ruta existe y es accesible."
        )

    all_matches = [
        f for f in FUENTES_DIR.iterdir()
        if f.is_file() and f.stem.lower() == "programas"
    ]
    xlsx_matches = [f for f in all_matches if f.suffix.lower() == ".xlsx"]

    if not xlsx_matches:
        if all_matches:
            raise RuntimeError(
                f"Archivos con nombre 'Programas' pero con extension incorrecta: "
                f"{[f.name for f in all_matches]}. Solo se acepta .xlsx."
            )
        raise RuntimeError(
            f"No se encontro '{_STANDARD_PROGRAMAS_NAME}' en: {FUENTES_DIR}. "
            "Coloque el archivo en la carpeta indicada."
        )

    match = xlsx_matches[0]
    if match.name != _STANDARD_PROGRAMAS_NAME:
        logger.warning(
            "Archivo encontrado como '%s'. El nombre estandar sugerido es '%s'. "
            "Se procesara igualmente.",
            match.name,
            _STANDARD_PROGRAMAS_NAME,
        )
    return match


def load_valid_snies() -> set[int]:
    """Carga desde Programas.xlsx el conjunto de códigos SNIES de referencia. Lanza
    RuntimeError si no existe la columna de código o si no contiene valores numéricos."""
    path = find_programas_file()
    df = pd.read_excel(
        path, engine=_EXCEL_ENGINE,
        usecols=lambda c: "snies" in str(c).lower() and "programa" in str(c).lower(),
    )
    if len(df.columns) == 0:
        header_df = pd.read_excel(path, engine=_EXCEL_ENGINE, nrows=0)
        raise RuntimeError(
            f"No se encontro columna con 'SNIES' y 'PROGRAMA' en {path.name}. "
            f"Columnas disponibles: {header_df.columns.tolist()}"
        )
    snies_col = df.columns[0]
    valid = set(
        pd.to_numeric(df[snies_col], errors="coerce").dropna().astype(int).tolist()
    )
    if not valid:
        raise RuntimeError(
            f"No se encontraron codigos SNIES validos en '{path.name}' "
            f"(columna '{snies_col}'). Verifique que el archivo contenga datos numericos."
        )
    logger.info(
        "%s cargado: %s codigos SNIES validos (columna: '%s')",
        path.name, f"{len(valid):,}", snies_col,
    )
    return valid


# =============================================================================
# Procesamiento de un archivo (Etapas 1–4)
# =============================================================================

def _find_raw_snies_col(columns) -> Optional[str]:
    """Retorna el primer encabezado que contiene 'snies' (sin distinguir mayúsculas), o None."""
    for col in columns:
        if "snies" in str(col).lower():
            return col
    return None


def _drop_duplicate_cols(
    df: pd.DataFrame, fname: str, stage: str, local_logs: list[LogEntry]
) -> pd.DataFrame:
    """Conserva la primera ocurrencia de cada nombre de columna repetido.
    Las columnas repetidas provocan que df[col] devuelva un DataFrame y que pd.concat falle."""
    col_counts = pd.Series(df.columns).value_counts()
    dup_cols = col_counts[col_counts > 1]
    if dup_cols.empty:
        return df
    for dup_name, count in dup_cols.items():
        local_logs.append(LogEntry(
            "WARNING",
            f"{fname}: columna '{dup_name}' aparece {count} veces tras {stage}. "
            f"Se conserva la primera ocurrencia.",
        ))
    return df.loc[:, ~df.columns.duplicated(keep="first")]


def _describe_rows(rows: pd.DataFrame, limit: int = 5) -> str:
    """Identifica filas crudas por su fila de Excel, programa e institución."""
    by_norm = {normalize_header(c): c for c in rows.columns}
    prog_col = by_norm.get("PROGRAMA_ACADEMICO")
    ies_col = by_norm.get("INSTITUCION_DE_EDUCACION_SUPERIOR_IES")
    parts = []
    for idx, row in rows.head(limit).iterrows():
        prog = row[prog_col] if prog_col is not None else "?"
        ies = row[ies_col] if ies_col is not None else "?"
        # idx parte de 0 y la fila 1 de Excel es el encabezado: fila de datos = idx + 2
        parts.append(f"fila {idx + 2} (Excel): '{prog}' — {ies}")
    more = f" … y {len(rows) - limit} mas" if len(rows) > limit else ""
    return "; ".join(parts) + more


def process_file(
    path: Path,
    year: Optional[int],
    group_cfg: GroupConfig,
    valid_snies: set[int],
) -> FileResult:
    """Procesa un archivo Excel anual (Etapas 1–4): lectura, filtrado de códigos SNIES
    inválidos, normalización y mapeo de encabezados, normalización de valores de texto
    y verificación del AÑO. Retorna un FileResult con el DataFrame resultante y los
    datos de auditoría necesarios para las validaciones del grupo."""
    fname = path.name
    local_logs: list[LogEntry] = []
    not_in_programas: set[int] = set()

    # ── Etapa 1: Lectura ─────────────────────────────────────────────────────
    # Solo la celda vacía se considera nula: por defecto pandas convierte en NaN textos
    # como 'N/A', 'NA', 'NULL' o 'None', que en la fuente son valores válidos y se conservan
    df = pd.read_excel(
        path, engine=_EXCEL_ENGINE, dtype=object, keep_default_na=False, na_values=[""]
    )
    raw_rows = len(df)

    # ── Etapa 1.1: Columna POBLACION ───────────────────────────────────────────
    df["POBLACION"] = group_cfg.poblacion

    # ── Etapa 2: Filtrado SNIES inválidos (sobre datos crudos) ───────────────
    raw_snies_col = _find_raw_snies_col(df.columns)
    if raw_snies_col is None:
        raise ValueError(
            f"{fname}: no se encontro columna SNIES en datos crudos. "
            f"Columnas disponibles: {list(df.columns)}"
        )
    else:
        raw_snies = df[raw_snies_col]
        numeric_snies, snies_recovered = _to_numeric_robust(raw_snies)
        if snies_recovered.any():
            local_logs.append(LogEntry(
                "INFO",
                f"{fname}: {int(snies_recovered.sum())} codigo(s) SNIES recuperados tras "
                f"limpiar artefactos de codificacion: "
                f"{raw_snies[snies_recovered].map(repr).value_counts().head(3).to_dict()}",
            ))
        # Código SNIES válido = entero positivo. Se excluyen: texto ('SIN PROGRAMA
        # ESPECÍFICO', 'N/A'...), vacío/nulo, cero, negativos y decimales.
        is_zero = numeric_snies == 0
        is_negative = numeric_snies < 0
        is_decimal = numeric_snies.notna() & (numeric_snies % 1 != 0)
        mask_invalid = numeric_snies.isna() | is_zero | is_negative | is_decimal
        rows_filtered = int(mask_invalid.sum())
        # Vacío = celda nula, en blanco o solo con caracteres invisibles
        is_blank = raw_snies.isna() | raw_snies.map(
            lambda v: isinstance(v, str) and not _ENCODING_ARTIFACTS_RE.sub("", v)
        )
        n_blank = int(is_blank.sum())
        n_text = int(numeric_snies.isna().sum()) - n_blank
        # Solo es un programa si la fila trae otros datos (una fila vacía no lo es)
        blank_programs = is_blank & df.drop(columns=["POBLACION", raw_snies_col]).notna().any(axis=1)
        if blank_programs.any():
            local_logs.append(LogEntry(
                "WARNING",
                f"{fname}: {int(blank_programs.sum())} programa(s) con codigo SNIES vacio "
                f"(filas excluidas; asigne el codigo en la fuente): "
                f"{_describe_rows(df[blank_programs])}",
            ))

        if n_text > 0:
            sample_vals = raw_snies[numeric_snies.isna() & ~is_blank].value_counts().head(5).to_dict()
            local_logs.append(LogEntry(
                "INFO",
                f"{fname}: {n_text} filas filtradas por SNIES no numerico (texto): {sample_vals}",
            ))

        df = df[~mask_invalid].copy()

        try:
            valid_numeric = numeric_snies[~mask_invalid].dropna().astype(int)
            not_in_programas = set(valid_numeric.tolist()) - valid_snies
            if not_in_programas:
                # El detalle por archivo se registra solo en el log; en consola se muestra
                # agregado por grupo
                local_logs.append(LogEntry(
                    "INFO",
                    f"{fname}: {len(not_in_programas)} codigo(s) SNIES no en "
                    f"Programas.xlsx: {sorted(not_in_programas)}",
                ))
        except Exception as exc:
            local_logs.append(LogEntry(
                "WARNING",
                f"{fname}: error al validar SNIES contra Programas.xlsx: {exc}",
            ))

    local_logs.append(LogEntry(
        "FILTRO",
        f"{fname}: {rows_filtered:,} excluidos por SNIES invalido (de {raw_rows:,} filas): "
        f"texto {n_text:,}, vacio {n_blank:,}, cero {int(is_zero.sum()):,}, "
        f"negativo {int(is_negative.sum()):,}, decimal {int(is_decimal.sum()):,}",
    ))

    # ── Etapa 3.1: Normalización de encabezados ──────────────────────────────────
    df.columns = [normalize_header(c) for c in df.columns]
    df = _drop_duplicate_cols(df, fname, "normalizar headers", local_logs)

    # ── Etapa 3.2: Mapeo de columnas (dos pasadas) ───────────────────────────
    df = df.rename(columns={k: v for k, v in LEGACY_MAP.items() if k in df.columns})
    df = df.rename(columns={k: v for k, v in CANONICAL_MAP.items() if k in df.columns})
    # Dos variantes de una misma columna en un archivo (p. ej. ID_CARACTER e
    # ID_CARACTER_IES) generan nombres duplicados tras el mapeo
    df = _drop_duplicate_cols(df, fname, "mapear al esquema canonico", local_logs)

    # ── Etapa 3.3: Normalización de valores de texto ─────────────────────────
    # Se evalúa sobre nombres ya mapeados: un encabezado con error ortográfico (p. ej.
    # CDIGO_DEL_MUNICIPIO_PROGRAMA, graduados 2022) no debe provocar la normalización
    # de los valores de una columna de código.
    conteo_col = group_cfg.conteo_col
    skip_value_norm = (
        {"AÑO", "SEMESTRE", "POBLACION", conteo_col} | INT64_COLS | TEXT_PRESERVED_COLS
    )

    for col in df.columns:
        if col.startswith("CODIGO_") or col.startswith("ID") or col in skip_value_norm:
            continue
        if df[col].dtype == object:
            df[col] = _normalize_col_vectorized(df[col])

    # ── Etapa 4: Columnas no canónicas y AÑO ─────────────────────────────────

    known_cols = set(CANONICAL_ORDER) | {conteo_col} | ACCEPTED_EXTRA_COLS
    extra_cols = [c for c in df.columns if c not in known_cols]
    if extra_cols:
        canonical_names = CANONICAL_ORDER + [conteo_col]
        suggestions = []
        for col in extra_cols:
            matches = difflib.get_close_matches(col, canonical_names, n=1, cutoff=0.6)
            if matches:
                suggestions.append(f"{col} -> posible: '{matches[0]}'")
        detail = f"{extra_cols}"
        if suggestions:
            detail += f" | Sugerencias: {'; '.join(suggestions)}"
        local_logs.append(LogEntry(
            "WARNING",
            f"{fname}: columnas no canonicas (conservadas al final): {detail}",
        ))

    if "AÑO" not in df.columns or df["AÑO"].isna().all():
        df["AÑO"] = year
        local_logs.append(LogEntry(
            "INFO",
            f"{fname}: columna AÑO inyectada desde nombre de archivo ({year})",
        ))

    # Comparación del AÑO interno con el año del nombre del archivo (V10). Los valores
    # nulos o no numéricos se validan en V2.
    year_mismatch: Optional[YearMismatch] = None
    if year is not None:
        anio, _ = _to_numeric_robust(df["AÑO"])
        mismatch = anio.notna() & (anio != year)
        if mismatch.any():
            counts = anio[mismatch].value_counts().head(3)
            year_mismatch = YearMismatch(
                rows=int(mismatch.sum()),
                total=int(anio.notna().sum()),
                sample={f"{k:g}": int(v) for k, v in counts.items()},
            )

    return FileResult(
        df, rows_filtered, raw_rows, local_logs, extra_cols, not_in_programas, year_mismatch
    )


# =============================================================================
# Funciones auxiliares de grupo
# =============================================================================

def _build_col_order(conteo_col: str, df_cols: list[str]) -> list[str]:
    """Retorna el orden final de columnas: esquema canónico con la columna de conteo
    antes de POBLACION, seguido de las columnas no canónicas."""
    base = [c for c in CANONICAL_ORDER if c != "POBLACION"]
    ordered = base + [conteo_col, "POBLACION"]
    extra = [c for c in df_cols if c not in set(ordered)]
    return [c for c in ordered if c in set(df_cols)] + extra


def _year_from_filename(path: Path) -> Optional[int]:
    """Extrae el año (primer número de cuatro dígitos) del nombre del archivo, o None."""
    match = re.search(r"\d{4}", path.name)
    return int(match.group()) if match else None


def _collect_files(group_cfg: GroupConfig) -> list[Path]:
    """Retorna los archivos .xlsx del grupo ordenados por nombre, sin los temporales de Excel
    ('~$'). Lanza RuntimeError si la carpeta no existe o no contiene archivos."""
    folder = BASE_DIR / group_cfg.folder
    if not folder.is_dir():
        raise RuntimeError(
            f"No se encontro la carpeta '{folder}'. "
            "Verifique que existe y es accesible."
        )
    files = sorted(
        (f for f in folder.glob("*.xlsx") if not f.name.startswith("~$")),
        key=lambda p: p.name,
    )
    if not files:
        raise RuntimeError(
            f"No se encontraron archivos .xlsx en '{folder.name}'"
        )
    return files


def _validate_input_structure(groups: list[GroupConfig]) -> None:
    """Valida, antes de procesar, que cada grupo tenga su carpeta, al menos un archivo .xlsx
    y un único archivo por año. Lanza RuntimeError con todos los problemas detectados."""
    errors: list[str] = []
    for g in groups:
        folder = BASE_DIR / g.folder
        if not folder.is_dir():
            errors.append(f"  Carpeta no encontrada: '{folder}'")
        else:
            files = [f for f in folder.glob("*.xlsx") if not f.name.startswith("~$")]
            if not files:
                errors.append(f"  Sin archivos .xlsx en: '{folder.name}'")
            # Dos archivos del mismo año (p. ej. una descarga duplicada '... 2025 (1).xlsx')
            # duplicarían la información de ese año sin ser detectados por V2.
            by_year: dict[int, list[str]] = {}
            for f in files:
                if (year := _year_from_filename(f)) is not None:
                    by_year.setdefault(year, []).append(f.name)
            for year, names in sorted(by_year.items()):
                if len(names) > 1:
                    errors.append(
                        f"  '{folder.name}': {len(names)} archivos para el año {year} "
                        f"(se contaria dos veces): {sorted(names)}"
                    )
    if errors:
        raise RuntimeError(
            "Validacion de estructura fallida:\n" + "\n".join(errors)
        )


def _as_text_preserving(values: pd.Series, numeric: pd.Series) -> pd.Series:
    """Convierte a texto conservando los valores fuente sin modificación ('Sin clasificar'
    permanece igual). Los enteros se escriben sin decimales ('1101', no '1101.0') para que
    un mismo código tenga una única representación aunque Excel lo haya almacenado como decimal."""
    text = values.astype("string")
    integral = numeric.notna() & (numeric % 1 == 0)
    if integral.any():
        text.loc[integral] = numeric[integral].astype("int64").astype("string")
    return text


def _cast_dtypes(df: pd.DataFrame, conteo_col: str) -> pd.DataFrame:
    """Asigna los tipos de datos finales: Int64 para columnas enteras y de conteo, texto
    para las columnas de código con marcadores de texto (TEXT_PRESERVED_COLS) y string
    para el resto. Los valores no numéricos de la fuente se conservan; no se convierten
    a nulo."""
    required = _required_numeric(conteo_col)
    for col in INT64_COLS | TEXT_PRESERVED_COLS | {conteo_col}:
        if col in df.columns:
            numeric, recovered = _to_numeric_robust(df[col])
            if recovered.any():
                sample = df.loc[recovered, col].map(repr).value_counts().head(3).to_dict()
                logger.info(
                    "Columna '%s': %s valor(es) recuperados tras limpiar artefactos de "
                    "codificacion. Muestra: %s",
                    col, f"{int(recovered.sum()):,}", sample,
                )
            non_numeric = numeric.isna() & df[col].notna()
            n_non_numeric = int(non_numeric.sum())
            if col in TEXT_PRESERVED_COLS or n_non_numeric > 0:
                # Los valores no numéricos de la fuente no se anulan: la columna
                # se almacena como texto conservando todos sus valores
                if n_non_numeric > 0:
                    sample = df.loc[non_numeric, col].value_counts().head(5).to_dict()
                    if col in TEXT_PRESERVED_COLS:
                        logger.info(
                            "Columna '%s': %s valor(es) no numerico(s) de la fuente "
                            "conservados tal cual. Muestra: %s",
                            col, f"{n_non_numeric:,}", sample,
                        )
                    elif col in required:
                        logger.error(
                            "Columna '%s': %s valor(es) no numerico(s) en una columna que "
                            "debe ser numerica; se conservan y el grupo no se publica (V6). "
                            "Muestra: %s",
                            col, f"{n_non_numeric:,}", sample,
                        )
                    else:
                        logger.warning(
                            "Columna '%s': %s valor(es) no numerico(s) conservados; la "
                            "columna se guarda como texto en este grupo. Agreguela a "
                            "TEXT_PRESERVED_COLS para que tenga el mismo tipo en todos "
                            "los grupos. Muestra: %s",
                            col, f"{n_non_numeric:,}", sample,
                        )
                df[col] = _as_text_preserving(df[col], numeric)
                continue
            non_integer = numeric.notna() & (numeric % 1 != 0)
            if non_integer.any():
                sample = numeric[non_integer].value_counts().head(5).to_dict()
                logger.warning(
                    "Columna '%s': %s valor(es) con decimales; se conserva como "
                    "decimal (Float64). Muestra: %s",
                    col, f"{int(non_integer.sum()):,}", sample,
                )
                df[col] = numeric.astype("Float64")
            else:
                df[col] = numeric.astype("Int64")
    for col in STRING_COLS:
        if col in df.columns:
            df[col] = df[col].astype("string")
    # Las columnas no canónicas (V8) de tipo object pueden mezclar int y str
    # (p. ej. un ID_* nuevo con 'Sin clasificar'): se convierten a texto para evitar
    # errores de escritura en to_parquet.
    for col in df.columns:
        if df[col].dtype == object:
            df[col] = df[col].astype("string")
    return df


def _run_validations(
    df: pd.DataFrame,
    conteo_col: str,
    total_raw: int,
    total_filtered: int,
    actual_years: set[int],
    expected_years: set[int],
    schema_drift: dict[str, list[str]],
    drift_by_year: dict[int, list[str]],
    year_mismatch: dict[str, YearMismatch],
) -> tuple[dict[str, str], bool]:
    """Ejecuta las validaciones V1–V10 sobre el DataFrame de un grupo. Retorna el resultado
    de cada validación y un indicador que es True si alguna es crítica (FALLO), caso
    en el que el grupo no debe publicarse."""
    validations: dict[str, str] = {}
    abort = False

    # V1: Conteo de filas
    expected_min = total_raw - total_filtered
    v1_ok = len(df) >= expected_min
    validations["V1 Filas"] = (
        "OK" if v1_ok
        else f"FALLO — {len(df):,} filas < minimo esperado {expected_min:,}"
    )
    abort = abort or not v1_ok

    # V2: Cobertura de años (derivado de los archivos encontrados)
    if not expected_years:
        validations["V2 Años"] = (
            "WARNING — ningun archivo tiene año en el nombre; cobertura no verificable"
        )
    else:
        missing = sorted(expected_years - actual_years)
        extra = sorted(actual_years - expected_years)
        # Las filas sin AÑO quedan excluidas del análisis temporal sin advertencia visible
        n_sin_anio = int(df["AÑO"].isna().sum()) if "AÑO" in df.columns else len(df)
        problems = []
        if missing or extra:
            problems.append(f"faltantes: {missing}, extra: {extra}")
        if n_sin_anio:
            problems.append(f"{n_sin_anio:,} fila(s) sin AÑO")
        v2_ok = not problems
        validations["V2 Años"] = "OK" if v2_ok else "FALLO — " + "; ".join(problems)
        abort = abort or not v2_ok

    # Cobertura por año: requiere que la columna AÑO exista
    has_year = "AÑO" in df.columns
    # Conversión numérica de AÑO aunque haya quedado como texto por valores inválidos
    # (la inconsistencia se reporta en V6)
    year_key = pd.to_numeric(df["AÑO"], errors="coerce") if has_year else None

    # Años en los que la columna no tiene ningún valor no nulo
    def empty_years(col: str) -> list[int]:
        covered = df[col].notna().groupby(year_key).any()
        return sorted(int(y) for y in covered.index[~covered])

    # V3: Columna de conteo presente y con datos en CADA año (un encabezado de
    # conteo sin mapear deja el año completo en nulo sin afectar a los demás)
    if conteo_col not in df.columns:
        v3_ok, v3_msg = False, f"FALLO — '{conteo_col}' ausente"
    elif df[conteo_col].isna().all():
        v3_ok, v3_msg = False, f"FALLO — '{conteo_col}' 100% NaN"
    elif has_year and (years_sin_conteo := empty_years(conteo_col)):
        v3_ok = False
        v3_msg = (
            f"FALLO — '{conteo_col}' 100% NaN en año(s) {years_sin_conteo} "
            f"(posible encabezado de conteo sin mapear en CANONICAL_MAP)"
        )
    else:
        v3_ok, v3_msg = True, "OK"
    validations["V3 Conteo"] = v3_msg
    abort = abort or not v3_ok

    # V4: SNIES limpio — todos los códigos publicados deben ser enteros positivos.
    # El filtro de la Etapa 2 lo garantiza; esta validación impide publicar si algún
    # valor lo elude.
    if "CODIGO_SNIES_DEL_PROGRAMA" in df.columns:
        snies = pd.to_numeric(df["CODIGO_SNIES_DEL_PROGRAMA"], errors="coerce")
        snies_invalid = int((snies.isna() | (snies <= 0) | (snies % 1 != 0)).sum())
        validations["V4 SNIES"] = (
            "OK" if snies_invalid == 0
            else f"FALLO — {snies_invalid:,} codigo(s) SNIES invalido(s) "
                 f"(texto, vacio, cero, negativo o decimal) en la salida"
        )
        abort = abort or snies_invalid > 0
    else:
        validations["V4 SNIES"] = "FALLO — columna CODIGO_SNIES_DEL_PROGRAMA no encontrada"
        abort = True

    # V5: Sin duplicados de columna
    n_cols, n_unique = len(df.columns), len(set(df.columns))
    v5_ok = n_cols == n_unique
    validations["V5 Columnas"] = (
        "OK" if v5_ok
        else f"FALLO — {n_cols} columnas, {n_unique} unicas"
    )
    abort = abort or not v5_ok

    # V6: Tipos de datos.
    #  FALLO: columna que debe ser numérica con valores de texto en la fuente (se
    #         conservan sin modificación, pero publicarla invalidaría el año, la llave
    #         SNIES o las agregaciones).
    #  WARNING: otra columna entera guardada como texto o decimal en este grupo.
    required = _required_numeric(conteo_col)
    text_required = sorted(
        c for c in required
        if c in df.columns and not pd.api.types.is_numeric_dtype(df[c])
    )
    wrong_types = [
        f"{c}:{df[c].dtype}"
        for c in sorted((INT64_COLS | {conteo_col}) - set(text_required))
        if c in df.columns and not pd.api.types.is_integer_dtype(df[c])
    ]
    if text_required:
        validations["V6 Tipos"] = (
            f"FALLO — valores no numericos en columnas que deben ser numericas: "
            f"{text_required} (se conservan tal cual; corrija la fuente)"
            + (f" | otros tipos: {wrong_types}" if wrong_types else "")
        )
        abort = True
    else:
        validations["V6 Tipos"] = (
            "OK" if not wrong_types
            else f"WARNING — tipos incorrectos: {wrong_types}"
        )

    # V7: Columnas canónicas universales (WARNING — no aborta)
    missing_u = sorted((UNIVERSAL_COLS | {conteo_col}) - set(df.columns))
    validations["V7 Universal"] = (
        "OK" if not missing_u
        else f"WARNING — ausentes: {missing_u}"
    )

    # V8: Desviación de esquema — columnas no canónicas (WARNING — no aborta)
    if schema_drift:
        drift_detail = "; ".join(
            f"{col} ({len(fnames)})" for col, fnames in sorted(schema_drift.items())
        )
        validations["V8 Schema"] = (
            f"WARNING — {len(schema_drift)} columna(s) no canonica(s): {drift_detail}"
        )
    else:
        validations["V8 Schema"] = "OK"

    # V9: Cobertura por año.
    #  FALLO: columna canónica con datos en otros años, vacía en un año en el que
    #         aparece una columna no canónica → probable renombre sin mapear
    #         (de no abortar, se publicaría ese año con la columna vacía).
    #  WARNING: columna universal vacía en un año sin columna nueva que lo explique.
    if has_year:
        renames: dict[str, list[int]] = {}
        if drift_by_year:
            for col in CANONICAL_ORDER:
                if col in ("AÑO", "POBLACION") or col not in df.columns:
                    continue
                years = [y for y in empty_years(col) if y in drift_by_year]
                if years and df[col].notna().any():
                    renames[col] = years
        gaps = {
            col: years
            for col in sorted((UNIVERSAL_COLS - {"AÑO"}) & set(df.columns))
            if col not in renames and (years := empty_years(col))
        }
        gaps_msg = "columnas 100% NaN por año: " + "; ".join(
            f"{c} {y}" for c, y in gaps.items()
        )
        if renames:
            rename_msg = "; ".join(
                f"{col} vacia en {years} ← columnas nuevas: "
                f"{sorted({c for y in years for c in drift_by_year[y]})}"
                for col, years in renames.items()
            )
            validations["V9 Cobertura"] = (
                f"FALLO — posible renombre sin mapear (agregar a CANONICAL_MAP, o a "
                f"ACCEPTED_EXTRA_COLS si la columna nueva es legitima): {rename_msg}"
                + (f" | {gaps_msg}" if gaps else "")
            )
            abort = True
        else:
            validations["V9 Cobertura"] = "OK" if not gaps else f"WARNING — {gaps_msg}"
    else:
        validations["V9 Cobertura"] = "WARNING — columna AÑO ausente; cobertura no verificable"

    # V10: AÑO interno vs año del nombre del archivo. Mayoría de filas con otro año
    # → archivo incorrecto o mal nombrado (FALLO); filas aisladas → dato fuente
    # que se conserva sin modificación (WARNING).
    if not year_mismatch:
        validations["V10 Año-archivo"] = "OK"
    else:
        detail = "; ".join(
            f"{fname}: {m.rows:,}/{m.total:,} filas con AÑO {m.sample}"
            for fname, m in sorted(year_mismatch.items())
        )
        mislabeled = any(m.rows * 2 > m.total for m in year_mismatch.values())
        validations["V10 Año-archivo"] = (
            f"FALLO — archivo(s) cuyo AÑO no corresponde al nombre: {detail}" if mislabeled
            else f"WARNING — filas con AÑO distinto al del archivo (se conservan): {detail}"
        )
        abort = abort or mislabeled

    return validations, abort


def _print_validation_table(name: str, validations: dict[str, str]) -> None:
    """Registra todas las validaciones en el log y muestra en consola únicamente las que
    presentan observaciones (WARNING o FALLO)."""
    for k, v in validations.items():
        audit_logger.info("%s — %s: %s", name, k, v)

    non_ok = {k: v for k, v in validations.items() if v != "OK"}
    ok_count = len(validations) - len(non_ok)

    if not non_ok:
        console.print(
            f"Validaciones — {name}: "
            f"[green]✓ {ok_count}/{len(validations)} OK[/green]"
        )
    else:
        console.print(
            f"Validaciones — {name}: "
            f"[green]{ok_count} OK[/green], "
            f"[yellow]{len(non_ok)} con observaciones[/yellow]",
            style="bold",
        )
        table = Table(
            show_header=False,
            header_style="bold cyan",
            min_width=70,
        )
        table.add_column("Validación", style="bold", min_width=16)
        table.add_column("Resultado", min_width=52)
        for k, v in non_ok.items():
            if "FALLO" in v:
                icon, color = "✗", "red"
            else:
                icon, color = "⚠", "yellow"
            table.add_row(k, f"[{color}]{icon} {rich_escape(v)}[/{color}]")
        console.print(table)


# =============================================================================
# Procesamiento de un grupo (Etapas 0–8)
# =============================================================================

def process_group(
    group_cfg: GroupConfig,
    valid_snies: set[int],
    dry_run: bool = False,
    group_idx: int = 1,
    total_groups: int = 1,
    max_workers: int = DEFAULT_WORKERS,
) -> GroupResult:
    """Procesa un grupo completo (Etapas 0–8): lectura paralela de sus archivos,
    concatenación, casteo de tipos, validaciones y escritura atómica del Parquet.
    Lanza RuntimeError si una validación crítica falla o si algún archivo no pudo
    procesarse; en ese caso el Parquet existente no se modifica."""
    name = group_cfg.name
    conteo_col = group_cfg.conteo_col
    output_path = OUTPUT_DIR / group_cfg.output

    console.print()
    console.print()
    console.rule(f"[bold blue]{name}  [{group_idx}/{total_groups}][/bold blue]")
    t0 = time.perf_counter()

    # ── Etapa 0: Recopilar archivos ───────────────────────────────────────────
    files = _collect_files(group_cfg)

    all_logs: list[LogEntry] = []
    dfs: list[pd.DataFrame] = []
    per_file_info: list[str] = []
    total_raw = 0
    total_filtered = 0
    file_years: set[int] = set()

    # ── Etapas 1–4: Lectura y normalización de cada archivo (paralelo) ──────
    file_meta: list[tuple[Path, Optional[int]]] = []
    for f in files:
        year = _year_from_filename(f)
        if year is not None:
            file_years.add(year)
        file_meta.append((f, year))

    with Progress(
        SpinnerColumn(),
        TextColumn("[progress.description]{task.description}"),
        BarColumn(),
        TextColumn("[cyan]{task.completed}/{task.total}[/cyan]"),
        TimeElapsedColumn(),
        console=console,
        transient=True,
    ) as progress:
        task = progress.add_task("Procesando archivos...", total=len(files))
        file_results: dict[Path, FileResult] = {}
        failed_files: list[tuple[Path, str]] = []
        max_workers = min(max_workers, len(files))
        executor = ThreadPoolExecutor(max_workers=max_workers)
        try:
            futures = {
                executor.submit(process_file, f, year, group_cfg, valid_snies): f
                for f, year in file_meta
            }
            for future in as_completed(futures):
                fpath = futures[future]
                progress.update(task, description=f"[cyan]{fpath.stem}[/cyan]")
                try:
                    file_results[fpath] = future.result()
                except Exception as exc:
                    failed_files.append((fpath, str(exc)))
                    logger.error("Error procesando '%s': %s", fpath.name, exc)
                progress.advance(task)
        except KeyboardInterrupt:
            # Cancela los archivos en cola; de lo contrario el executor los procesaría todos
            executor.shutdown(wait=False, cancel_futures=True)
            raise
        executor.shutdown(wait=True)

    if failed_files:
        console.print(
            f"\n  [red bold]{len(failed_files)} archivo(s) con error:[/red bold]"
        )
        for fp, err in failed_files:
            console.print(f"    [red]{rich_escape(fp.name)}[/red]: {rich_escape(err)}")
        if len(failed_files) == len(files):
            raise RuntimeError(
                f"Todos los archivos del grupo '{name}' fallaron. No hay datos para continuar."
            )
        # Se continúa para mostrar las validaciones del resto, pero el grupo se aborta en
        # la Etapa 7, antes de escribir (Etapa 8), aunque V1 y V2 aprueben: un archivo
        # sin año en el nombre no figura en file_years y V2 no detectaría su pérdida.

    schema_drift: dict[str, list[str]] = {}
    drift_by_year: dict[int, list[str]] = {}   # año → columnas no canónicas (V9)
    year_mismatch: dict[str, YearMismatch] = {}
    unknown_snies: set[int] = set()
    files_with_unknown = 0
    for f, year in file_meta:
        if f not in file_results:
            continue
        res = file_results[f]
        dfs.append(res.df)
        all_logs.extend(res.logs)
        total_raw += res.raw_rows
        total_filtered += res.rows_filtered
        kept = res.raw_rows - res.rows_filtered
        per_file_info.append(
            f"  [dim]{rich_escape(f'{f.name:<55}')}[/dim]"
            f"  [white]{res.raw_rows:>8,}[/white] leídas"
            f"  [red]{res.rows_filtered:>6,}[/red] filtradas"
            f"  [green]{kept:>8,}[/green] conservadas"
        )
        for col in res.extra_cols:
            schema_drift.setdefault(col, []).append(f.name)
        if res.extra_cols and year is not None:
            drift_by_year.setdefault(year, []).extend(res.extra_cols)
        if res.year_mismatch is not None:
            year_mismatch[f.name] = res.year_mismatch
        if res.unknown_snies:
            unknown_snies |= res.unknown_snies
            files_with_unknown += 1

    if unknown_snies:
        all_logs.append(LogEntry(
            "WARNING",
            f"{len(unknown_snies)} codigo(s) SNIES no presentes en Programas.xlsx "
            f"({files_with_unknown} archivo(s)). Muestra: {sorted(unknown_snies)[:10]}. "
            f"Detalle por archivo en el log.",
        ))

    # Volcado al log de archivo antes de validar: si una validación aborta,
    # el detalle por archivo queda igualmente registrado.
    for entry in all_logs:
        if entry.level == "ERROR":
            audit_logger.error("%s", entry.message)
        elif entry.level == "WARNING":
            audit_logger.warning("%s", entry.message)
        else:
            audit_logger.info("%s", entry.message)

    for line in per_file_info:
        console.print(line)

    files_ok = len(file_results)
    del file_results

    # ── Etapa 5: Concatenación ────────────────────────────────────────────────
    console.print()
    with console.status("[bold cyan]Concatenando DataFrames...[/bold cyan]", spinner="dots"):
        df_all = pd.concat(dfs, ignore_index=True, sort=False)
        del dfs
        gc.collect()

    # ── Etapa 6: Casteo de tipos ──────────────────────────────────────────────
    with console.status("[bold cyan]Casteando tipos de datos...[/bold cyan]", spinner="dots"):
        df_all = _cast_dtypes(df_all, conteo_col)

    # ── Etapa 7: Validaciones ─────────────────────────────────────────────────
    actual_years: set[int] = (
        {int(y) for y in pd.to_numeric(df_all["AÑO"], errors="coerce").dropna().unique()}
        if "AÑO" in df_all.columns else set()
    )

    validations, abort = _run_validations(
        df_all, conteo_col, total_raw, total_filtered, actual_years, file_years,
        schema_drift, drift_by_year, year_mismatch,
    )
    console.print()
    _print_validation_table(name, validations)
    console.print()

    if abort or failed_files:
        failed = [f"  {k}: {v}" for k, v in validations.items() if "FALLO" in v]
        if failed_files:
            failed.insert(0, f"  {len(failed_files)} archivo(s) no se pudieron procesar: "
                             f"{[fp.name for fp, _ in failed_files]}")
        raise RuntimeError(
            f"Validaciones criticas fallidas en '{name}':\n" + "\n".join(failed)
        )

    # ── Etapa 8: Orden de columnas y exportación ──────────────────────────────
    col_order = _build_col_order(conteo_col, list(df_all.columns))
    df_all = df_all[col_order]

    if dry_run:
        logger.info("--dry-run activo: exportacion omitida.")
        file_size_mb = 0.0
    else:
        action = "Reemplazando" if output_path.exists() else "Creando"
        with console.status(f"[bold cyan]{action} {output_path.name}...[/bold cyan]", spinner="dots"):
            _atomic_write(
                output_path,
                functools.partial(
                    df_all.to_parquet, engine="pyarrow", compression="snappy", index=False
                ),
            )
        file_size_mb = output_path.stat().st_size / (1024 * 1024)
    elapsed = time.perf_counter() - t0

    # ── Resumen del grupo ─────────────────────────────────────────────────────
    final_rows = len(df_all)
    final_cols = len(df_all.columns)

    summary = Table(show_header=False, box=None, padding=(0, 2))
    summary.add_column("Campo", style="bold")
    summary.add_column("Valor", style="cyan")
    files_label = (
        str(files_ok) if not failed_files
        else f"{files_ok}/{len(files)} ({len(failed_files)} fallido(s))"
    )
    summary.add_row("Archivos procesados", files_label)
    summary.add_row("Filas leídas (total)", f"{total_raw:,}")
    summary.add_row("Registros filtrados", f"{total_filtered:,}")
    summary.add_row("Filas en Parquet", f"{final_rows:,}")
    summary.add_row("Columnas en Parquet", str(final_cols))
    summary.add_row("Años cubiertos", str(sorted(int(y) for y in actual_years)))
    if not dry_run:
        summary.add_row("Archivo de salida", output_path.name)
        summary.add_row("Tamaño", f"{file_size_mb:.2f} MB")
    summary.add_row("Tiempo", f"{elapsed:.1f}s")

    console.print()
    console.print(summary)
    audit_logger.info(
        "%s: %s archivos, %s leidas, %s filtradas, %s finales, %d cols, %.2f MB, %.1fs",
        name, files_label, f"{total_raw:,}", f"{total_filtered:,}",
        f"{final_rows:,}", final_cols, file_size_mb, elapsed,
    )

    if all_logs:
        important = [e for e in all_logs if e.level in ("ERROR", "WARNING")]
        if important:
            console.print(
                f"\n  [dim]{len(important)} advertencia(s) "
                f"(de {len(all_logs)} entradas en log):[/dim]"
            )
            for entry in important:
                color = "red" if entry.level == "ERROR" else "yellow"
                console.print(
                    f"    [{color}]{rich_escape(f'[{entry.level}] {entry.message}')}[/{color}]"
                )

    del df_all
    gc.collect()

    return GroupResult(
        name=name,
        files_count=files_ok,
        total_raw=total_raw,
        total_filtered=total_filtered,
        final_rows=final_rows,
        final_cols=final_cols,
        years=sorted(int(y) for y in actual_years),
        file_size_mb=file_size_mb,
        elapsed=elapsed,
        status="DRY-RUN" if dry_run else "OK",
    )


def _print_global_summary(results: list[GroupResult]) -> None:
    """Muestra la tabla de resumen por grupo con sus totales y registra ambos en el log."""
    console.print()
    console.print()
    console.rule("[bold white]Resumen Global[/bold white]")

    table = Table(show_header=True, header_style="bold cyan")
    table.add_column("Grupo", style="bold", min_width=20)
    table.add_column("Archivos", justify="right")
    table.add_column("Leídas", justify="right")
    table.add_column("Filtradas", justify="right")
    table.add_column("Finales", justify="right")
    table.add_column("Tamaño", justify="right")
    table.add_column("Tiempo", justify="right")
    table.add_column("Estado", justify="center")

    for r in results:
        if r.status == "OK":
            status_str = "[green]✓ OK[/green]"
        elif r.status == "DRY-RUN":
            status_str = "[yellow]⊘ DRY-RUN[/yellow]"
        elif r.status == "SKIPPED":
            status_str = "[dim]⏭ SKIPPED[/dim]"
        else:
            status_str = f"[red]✗ {rich_escape(r.status)}[/red]"

        table.add_row(
            r.name,
            str(r.files_count) if r.files_count > 0 else "—",
            f"{r.total_raw:,}" if r.total_raw > 0 else "—",
            f"{r.total_filtered:,}" if r.total_filtered > 0 else "—",
            f"{r.final_rows:,}" if r.final_rows > 0 else "—",
            f"{r.file_size_mb:.2f} MB" if r.file_size_mb > 0 else "—",
            f"{r.elapsed:.1f}s" if r.elapsed > 0 else "—",
            status_str,
        )

    total_raw = sum(r.total_raw for r in results)
    total_filtered = sum(r.total_filtered for r in results)
    total_final = sum(r.final_rows for r in results)
    total_size = sum(r.file_size_mb for r in results)
    total_time = sum(r.elapsed for r in results)

    table.add_section()
    table.add_row(
        "[bold]TOTAL[/bold]",
        str(sum(r.files_count for r in results)),
        f"{total_raw:,}",
        f"{total_filtered:,}",
        f"{total_final:,}",
        f"{total_size:.2f} MB",
        f"{total_time:.1f}s",
        "",
    )

    console.print()
    console.print(table)
    for r in results:
        audit_logger.info(
            "Grupo '%s': %d archivos, %s leidas, %s filtradas, %s finales, "
            "%.2f MB, %.1fs [%s]",
            r.name, r.files_count, f"{r.total_raw:,}", f"{r.total_filtered:,}",
            f"{r.final_rows:,}", r.file_size_mb, r.elapsed, r.status,
        )
    audit_logger.info(
        "TOTAL: %d archivos, %s leidas, %s filtradas, %s finales, %.2f MB, %.1fs",
        sum(r.files_count for r in results),
        f"{total_raw:,}", f"{total_filtered:,}", f"{total_final:,}",
        total_size, total_time,
    )


# =============================================================================
# Consolidación de Parquets
# =============================================================================

def _resolve_type_conflicts(tables: list) -> list:
    """Convierte a texto las columnas que son texto en un grupo y de otro tipo en otro
    (p. ej. int64 frente a string), combinación que concat_tables no puede unificar."""
    import pyarrow as pa
    import pyarrow.compute as pc

    def is_text(t) -> bool:
        return pa.types.is_string(t) or pa.types.is_large_string(t)

    col_types: dict[str, set] = {}
    for t in tables:
        for field in t.schema:
            if not pa.types.is_null(field.type):
                col_types.setdefault(field.name, set()).add(field.type)

    conflicts = sorted(
        c for c, types in col_types.items()
        if any(is_text(t) for t in types) and not all(is_text(t) for t in types)
    )
    for col in conflicts:
        logger.warning(
            "Consolidado: columna '%s' con tipos incompatibles entre grupos (%s); "
            "se convierte a texto.",
            col, ", ".join(sorted(str(t) for t in col_types[col])),
        )
        for i, t in enumerate(tables):
            if col in t.column_names and not is_text(t.schema.field(col).type):
                idx = t.column_names.index(col)
                tables[i] = t.set_column(idx, col, pc.cast(t.column(col), pa.large_string()))
    return tables


def consolidate_parquets() -> None:
    """Une los Parquets individuales de cada grupo en un único Consolidado.parquet."""
    import pyarrow as pa
    import pyarrow.parquet as pq

    console.print()
    console.print()
    console.rule("[bold blue]Consolidado[/bold blue]")
    t0 = time.perf_counter()

    output_path = OUTPUT_DIR / "Consolidado.parquet"
    tables: list[pa.Table] = []

    with Progress(
        SpinnerColumn(),
        TextColumn("[progress.description]{task.description}"),
        BarColumn(),
        TextColumn("[cyan]{task.completed}/{task.total}[/cyan]"),
        TimeElapsedColumn(),
        console=console,
        transient=True,
    ) as progress:
        task = progress.add_task("Leyendo Parquets...", total=len(GROUPS))
        for group_cfg in GROUPS:
            parquet_path = OUTPUT_DIR / group_cfg.output
            if not parquet_path.exists():
                raise RuntimeError(
                    f"No se encontro '{parquet_path.name}' en '{OUTPUT_DIR}'. "
                    "Ejecute el pipeline completo antes de consolidar."
                )
            progress.update(task, description=f"[cyan]{parquet_path.stem}[/cyan]")
            tables.append(pq.read_table(parquet_path))
            progress.advance(task)

    all_col_sets = {
        GROUPS[i].name: set(t.column_names) for i, t in enumerate(tables)
    }
    union_cols = set().union(*all_col_sets.values())
    intersection_cols = union_cols.copy()
    for s in all_col_sets.values():
        intersection_cols &= s
    # Cada grupo tiene su propia columna de conteo: ser parcial es lo esperado.
    # Solo se avisa de columnas parciales inesperadas (posible deriva de esquema).
    partial_cols = union_cols - intersection_cols - {g.conteo_col for g in GROUPS}
    if partial_cols:
        console.print(
            f"\n  [yellow]Columnas presentes solo en algunos grupos ({len(partial_cols)}):[/yellow]"
        )
        for col in sorted(partial_cols):
            present_in = [name for name, cols in all_col_sets.items() if col in cols]
            console.print(f"    [dim]{col}[/dim] → {', '.join(present_in)}")
            audit_logger.info("Columna parcial: %s → %s", col, ", ".join(present_in))
        console.print()

    tables = _resolve_type_conflicts(tables)

    expected_rows = sum(t.num_rows for t in tables)
    with console.status("[bold cyan]Concatenando tablas Arrow...[/bold cyan]", spinner="dots"):
        # La opción "permissive" unifica string/large_string y anchos numéricos;
        # "default" solo unifica nulos
        combined = pa.concat_tables(tables, promote_options="permissive")
        del tables
        gc.collect()

    total_rows = combined.num_rows
    n_cols = combined.num_columns

    # ── Validación de integridad (antes de escribir) ─────────────────────────
    validations: dict[str, str] = {}

    v_filas_ok = total_rows == expected_rows
    validations["V-Filas"] = (
        "OK" if v_filas_ok
        else f"FALLO — {total_rows:,} filas vs {expected_rows:,} esperadas"
    )

    type_issues: list[str] = []
    conteo_cols = {g.conteo_col for g in GROUPS}
    for col_name in INT64_COLS | conteo_cols:
        if col_name in combined.column_names:
            pa_type = combined.schema.field(col_name).type
            if not pa.types.is_integer(pa_type):
                type_issues.append(f"{col_name}: esperado entero, encontrado {pa_type}")
    for col_name in STRING_COLS | TEXT_PRESERVED_COLS:
        if col_name in combined.column_names:
            pa_type = combined.schema.field(col_name).type
            if not (pa.types.is_string(pa_type) or pa.types.is_large_string(pa_type)):
                type_issues.append(f"{col_name}: esperado texto, encontrado {pa_type}")
    validations["V-Tipos"] = (
        "OK" if not type_issues
        else f"WARNING — {len(type_issues)} columna(s): {'; '.join(type_issues)}"
    )

    expected_poblaciones = {g.poblacion for g in GROUPS}
    if "POBLACION" in combined.column_names:
        actual_poblaciones = {
            v for v in combined.column("POBLACION").unique().to_pylist()
            if v is not None
        }
        missing_pob = sorted(expected_poblaciones - actual_poblaciones)
        validations["V-Poblacion"] = (
            "OK" if not missing_pob
            else f"FALLO — poblaciones ausentes: {missing_pob}"
        )
    else:
        validations["V-Poblacion"] = "FALLO — columna POBLACION no encontrada"

    console.print()
    _print_validation_table("Consolidado", validations)

    failed = [f"  {k}: {v}" for k, v in validations.items() if "FALLO" in v]
    if failed:
        raise RuntimeError(
            "Validaciones criticas fallidas en Consolidado (no se escribio el archivo):\n"
            + "\n".join(failed)
        )

    action = "Reemplazando" if output_path.exists() else "Creando"
    with console.status(f"[bold cyan]{action} {output_path.name}...[/bold cyan]", spinner="dots"):
        _atomic_write(
            output_path, functools.partial(pq.write_table, combined, compression="snappy")
        )
    file_size_mb = output_path.stat().st_size / (1024 * 1024)
    elapsed = time.perf_counter() - t0

    del combined
    gc.collect()

    summary = Table(show_header=False, box=None, padding=(0, 2))
    summary.add_column("Campo", style="bold")
    summary.add_column("Valor", style="cyan")
    summary.add_row("Grupos consolidados", str(len(GROUPS)))
    summary.add_row("Filas en Consolidado", f"{total_rows:,}")
    summary.add_row("Columnas", str(n_cols))
    summary.add_row("Archivo de salida", output_path.name)
    summary.add_row("Tamaño", f"{file_size_mb:.2f} MB")
    summary.add_row("Tiempo", f"{elapsed:.1f}s")

    console.print()
    console.print(summary)
    audit_logger.info(
        "Consolidado: %s filas, %d cols, %.2f MB, %.1fs",
        f"{total_rows:,}", n_cols, file_size_mb, elapsed,
    )


# =============================================================================
# CLI y ejecución principal
# =============================================================================

def _log_stage_error(stage: str, exc: Exception) -> None:
    """Registra el error de un grupo o del consolidado sin detener el pipeline."""
    if isinstance(exc, RuntimeError):
        logger.error("%s FALLIDO: %s", stage, exc)
    elif isinstance(exc, PermissionError):
        logger.error(
            "%s FALLIDO — permiso denegado: %s. Verifique que el archivo no este "
            "abierto en otro programa (Power BI, Excel, etc.) y que tenga permisos "
            "de escritura.", stage, exc,
        )
    else:
        logger.exception("%s FALLIDO por error inesperado %s: %s",
                         stage, type(exc).__name__, exc)


def _positive_int(value: str) -> int:
    """Tipo de argumento para argparse: entero mayor o igual a 1."""
    n = int(value)
    if n < 1:
        raise argparse.ArgumentTypeError(f"{value} no es un entero positivo (debe ser >= 1)")
    return n


def parse_args() -> argparse.Namespace:
    """Define y analiza los argumentos de línea de comandos."""
    parser = argparse.ArgumentParser(
        description="ETL — Consolidación SNIES Colombia",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""

Ejemplos:
  python etl_consolidacion.py
  python etl_consolidacion.py --base-dir "D:\\Datos\\SNIES"
  python etl_consolidacion.py --group "Estudiantes graduados"
  python etl_consolidacion.py --dry-run
  python etl_consolidacion.py --resume
  python etl_consolidacion.py --workers 1
  python etl_consolidacion.py --log-level DEBUG

Cada ejecucion guarda su log en <base>\\Logs (se conservan los ultimos 10).
        """,

    )
    parser.add_argument(
        "--base-dir",
        metavar="RUTA",
        type=Path,
        help="Directorio raiz del proyecto (default: auto-detectado desde ubicacion del script)",
    )
    parser.add_argument(
        "--group",
        metavar="NOMBRE",
        help="Procesar solo este grupo (acepta nombre parcial, ej: 'graduados')",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Ejecuta todo el pipeline pero no escribe archivos Parquet",
    )
    parser.add_argument(
        "--resume",
        action="store_true",
        help="Omite grupos cuyo Parquet de salida ya existe",
    )
    parser.add_argument(
        "--workers",
        metavar="N",
        type=_positive_int,
        default=None,
        help=f"Hilos paralelos para lectura de archivos Excel "
             f"(default: {DEFAULT_WORKERS} con calamine, 1 con openpyxl)",
    )
    parser.add_argument(
        "--log-level",
        metavar="NIVEL",
        default="INFO",
        choices=["DEBUG", "INFO", "WARNING", "ERROR"],
        help="Nivel minimo de log (default: INFO)",
    )
    return parser.parse_args()


if __name__ == "__main__":
    # Con salida redirigida (Programador de tareas, '> salida.txt') Windows utiliza
    # cp1252, que no codifica los símbolos ✓/⚠/✗ y provoca errores de impresión: se
    # fuerza UTF-8. También se evalúa la codificación del flujo, ya que en Windows el
    # dispositivo NUL ('> NUL') reporta isatty() verdadero pero conserva cp1252.
    for _stream in (sys.stdout, sys.stderr):
        if _stream is None or not hasattr(_stream, "reconfigure"):
            continue
        if not _stream.isatty() or (_stream.encoding or "").lower().replace("-", "") != "utf8":
            _stream.reconfigure(encoding="utf-8", errors="replace")
    args = parse_args()
    if args.base_dir:
        # Se valida antes de crear Logs/ y Salidas/: una ruta incorrecta no debe dejar
        # carpetas vacías ni producir un traceback
        if not args.base_dir.is_dir():
            console.print(f"[red][ERROR] --base-dir no existe o no es una carpeta: "
                          f"{rich_escape(str(args.base_dir))}[/red]")
            sys.exit(1)
        _init_paths(args.base_dir)

    try:
        lock_ok = _acquire_single_instance_lock()
    except OSError as exc:   # Sin permisos de escritura en la carpeta del script
        console.print(f"[red][ERROR] No se pudo crear el archivo de bloqueo "
                      f"{rich_escape(str(_LOCK_PATH))}: {rich_escape(str(exc))}[/red]")
        sys.exit(1)
    if not lock_ok:
        console.print("[red][ERROR] Ya hay otra ejecucion del ETL en curso. Espere a que "
                      "termine y vuelva a intentarlo.[/red]")
        sys.exit(1)

    log_path: Optional[Path] = None
    log_dir_error: Optional[OSError] = None
    try:
        log_path = _new_log_path()
    except OSError as exc:
        log_dir_error = exc
    file_log_active = setup_logging(log_file=log_path, level=args.log_level)
    if log_dir_error is not None:
        logger.warning("No se pudo crear la carpeta de logs '%s': %s. Solo log en consola.",
                       LOGS_DIR, log_dir_error)
    if file_log_active:
        _prune_old_logs()
    OUTPUT_DIR.mkdir(exist_ok=True)

    t_total = time.perf_counter()
    console.print()
    console.rule("[bold white]ETL SNIES Colombia[/bold white]")

    if _EXCEL_ENGINE == "openpyxl":
        if args.workers is not None and args.workers > 1:
            logger.warning("openpyxl no es thread-safe: se ignora --workers %d y se usa 1.",
                           args.workers)
        logger.warning(
            "python-calamine no disponible: lectura con openpyxl (~4x mas lenta). "
            "Instale dependencias con: pip install -r requirements.txt"
        )
        args.workers = 1
    elif args.workers is None:
        args.workers = DEFAULT_WORKERS

    logger.info("Motor Excel: %s (%d hilo(s))", _EXCEL_ENGINE, args.workers)
    if file_log_active:
        logger.info("Log de ejecucion: %s", log_path)
    audit_logger.info("Comando: %s", " ".join(sys.argv))
    audit_logger.info(
        "Versiones: python %s, pandas %s",
        sys.version.split()[0], pd.__version__,
    )

    if args.base_dir:
        logger.info("Directorio base (override): %s", BASE_DIR)
    if args.dry_run:
        logger.warning("Modo dry-run activado — no se escribiran archivos.")
    if args.resume:
        logger.info("Modo resume activado — se omitiran grupos ya procesados.")

    try:
        valid_snies = load_valid_snies()

        if args.group is None:
            groups_to_run = list(GROUPS)
        else:
            query = args.group.strip()
            groups_to_run = [g for g in GROUPS if g.name == query]
            if not groups_to_run:
                query_lower = query.lower()
                groups_to_run = [g for g in GROUPS if g.name.lower() == query_lower]
            if not groups_to_run:
                query_lower = query.lower()
                groups_to_run = [
                    g for g in GROUPS if query_lower in g.name.lower()
                ]
            if not groups_to_run:
                logger.error(
                    "No se encontro ningun grupo con el nombre: '%s'. "
                    "Grupos disponibles: %s",
                    args.group,
                    [g.name for g in GROUPS],
                )
                sys.exit(1)
            if len(groups_to_run) > 1:
                logger.error(
                    "'%s' coincide con multiples grupos: %s. "
                    "Especifique el nombre completo.",
                    args.group,
                    [g.name for g in groups_to_run],
                )
                sys.exit(1)
            if groups_to_run[0].name != query:
                logger.info(
                    "'%s' → '%s'",
                    query, groups_to_run[0].name,
                )

        _validate_input_structure(groups_to_run)

        group_results: list[GroupResult] = []
        failed_groups: list[str] = []
        for idx, group_cfg in enumerate(groups_to_run, 1):
            output_path = OUTPUT_DIR / group_cfg.output
            if args.resume and output_path.exists():
                logger.info(
                    "Grupo '%s' omitido (--resume: '%s' ya existe).",
                    group_cfg.name, output_path.name,
                )
                group_results.append(GroupResult(
                    name=group_cfg.name,
                    files_count=0, total_raw=0, total_filtered=0,
                    final_rows=0, final_cols=0, years=[],
                    file_size_mb=output_path.stat().st_size / (1024 * 1024),
                    elapsed=0.0, status="SKIPPED",
                ))
                continue
            # Un grupo fallido no detiene los demás: su Parquet (si existe) queda
            # intacto porque la escritura es atómica y ocurre tras las validaciones.
            t_group = time.perf_counter()
            try:
                result = process_group(
                    group_cfg, valid_snies,
                    dry_run=args.dry_run,
                    group_idx=idx,
                    total_groups=len(groups_to_run),
                    max_workers=args.workers,
                )
            except Exception as exc:
                _log_stage_error(f"Grupo '{group_cfg.name}'", exc)
                failed_groups.append(group_cfg.name)
                result = GroupResult(
                    name=group_cfg.name,
                    files_count=0, total_raw=0, total_filtered=0,
                    final_rows=0, final_cols=0, years=[], file_size_mb=0.0,
                    elapsed=time.perf_counter() - t_group, status="FALLO",
                )
                gc.collect()
            group_results.append(result)

        consolidation_failed = False
        if args.dry_run:
            logger.info("Consolidacion omitida (--dry-run activo).")
        else:
            # Siempre se reconsolida desde los 5 Parquets del disco (también con
            # --group o si un grupo falló), para que Consolidado.parquet nunca
            # quede desactualizado respecto de los Parquets individuales.
            missing = [g.output for g in GROUPS if not (OUTPUT_DIR / g.output).exists()]
            if missing:
                logger.warning(
                    "Consolidacion omitida: faltan Parquets %s. %s", missing,
                    "Corrija los grupos fallidos y vuelva a ejecutar." if failed_groups
                    else "Ejecute sin --group para generarlos.",
                )
            else:
                if failed_groups:
                    logger.warning(
                        "Consolidado se genera con la version anterior de: %s.",
                        failed_groups,
                    )
                try:
                    consolidate_parquets()
                except Exception as exc:
                    _log_stage_error("Consolidado", exc)
                    consolidation_failed = True

        if len(group_results) > 1:
            _print_global_summary(group_results)

        elapsed_total = time.perf_counter() - t_total
        has_errors = bool(failed_groups) or consolidation_failed
        console.print()
        console.print()
        if has_errors:
            console.rule("[bold red]PROCESO COMPLETADO CON ERRORES[/bold red]")
        else:
            console.rule("[bold green]PROCESO COMPLETADO[/bold green]")
        console.print()
        n_ok = len(groups_to_run) - len(failed_groups)
        logger.info(
            "%d/%d grupo(s) OK en %.1fs (%.1f min).",
            n_ok, len(groups_to_run), elapsed_total, elapsed_total / 60,
        )
        if failed_groups:
            logger.error(
                "Grupo(s) fallido(s): %s. Sus Parquets no se modificaron "
                "(ver detalle arriba y en el log).", failed_groups,
            )
        if consolidation_failed:
            logger.error("Consolidado.parquet no se actualizo (ver detalle arriba).")
        sys.exit(1 if has_errors else 0)

    except RuntimeError as e:
        logger.error("ERROR FATAL: %s", e)
        sys.exit(1)
    except PermissionError as e:
        logger.error(
            "Permiso denegado: %s. "
            "Verifique que el archivo no este abierto en otro programa "
            "(Power BI, Excel, etc.) y que tenga permisos de escritura.",
            e,
        )
        sys.exit(1)
    except KeyboardInterrupt:
        console.print("\n[yellow]Ejecucion cancelada por el usuario (Ctrl+C).[/yellow]")
        audit_logger.warning("Ejecucion cancelada por el usuario (Ctrl+C).")
        sys.exit(130)
    except Exception as e:
        logger.exception("ERROR INESPERADO %s: %s", type(e).__name__, e)
        sys.exit(1)
