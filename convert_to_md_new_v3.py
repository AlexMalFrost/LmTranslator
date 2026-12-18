# -- coding: utf-8 --
"""
Конвертирует .txt, .xlsx, .xls из вложенных папок в Markdown для RAG-индекса
и графа Obsidian (Graphify).

Что нового относительно convert_to_md_last.py:
- Автоматическая обвязка ссылок для графа Obsidian ([[...]]):
    entity          -> "[[СУЩНОСТЬ]]"
    folders         -> по "[[папка]]" на каждый уровень пути
    globalfilter    -> "[[имя_фильтра]]" (без расширения .txt)
    filename фильтра (файлы filter_*.txt) -> "[[имя_фильтра]]" (без .txt)
  Больше не нужно править ссылки вручную.

- Починена проблема переноса длинных строк в YAML (relative_path):
  yaml.safe_dump(..., width=10**6) — значения не ломаются переносами строк.

- Добавлены смысловые метаданные для лучшего поиска эмбеддингами:
  title, description, keywords, parameters (извлекаются из uqo()/param()),
  empty (пометка пустых листов).
  Отключается флагом ADD_SEMANTIC_METADATA = False.

- Выходная папка по умолчанию — out/ (её читает Graphify/Obsidian).
"""

# ==================== ИМПОРТЫ ====================
# math - для проверки NaN (math.isnan)
# os - для обхода директорий (os.walk) и проверки ОС (os.name)
# re - для регулярных выражений (парсинг шаблонов, очистка текста)
import math, os, re

import logging
logger = logging.getLogger(__name__)

# lru_cache - для кэширования результатов функций (ускорение повторных вызовов)
from functools import lru_cache

# date, datetime - для работы с датами (метаданные, форматирование ячеек)
from datetime import date, datetime

# Path - для удобной работы с путями файловой системы
from pathlib import Path

# Optional - для аннотации типов (необязательные параметры)
from typing import Optional

# yaml - для генерации YAML frontmatter (метаданные в начале .md файлов)
import yaml

# pandas - для чтения и обработки Excel-файлов
import pandas as pd


# ==================== НАСТРОЙКИ ====================
# ROOT_DIR - корневая директория скрипта (отсюда начинаем обход файлов)
ROOT_DIR = Path(__file__).resolve().parent

# OUTPUT_ALONGSIDE - если True, .md файлы пишутся рядом с исходниками
# если False - в отдельную папку OUTPUT_DIR
OUTPUT_ALONGSIDE = False

# OUTPUT_DIR - папка для выходных .md файлов (её читает Graphify/Obsidian)
OUTPUT_DIR = ROOT_DIR / "md_output"

# SKIP_TEMP - пропускать временные файлы Excel (начинаются с ~$)
SKIP_TEMP = True

# RESYNC - если True, переконвертируем файлы, если исходник новее выхода
RESYNC = True

# WIDE_LIMIT - порог количества столбцов: если больше, используем список вместо таблицы
WIDE_LIMIT = 10

# MAX_CELL_LEN - максимальная длина ячейки перед обрезкой (защита от гигантских текстов)
MAX_CELL_LEN = 3000

# USE_TIMESTAMPED_OUTPUT - если True, каждая сессия создает папку с временной меткой
USE_TIMESTAMPED_OUTPUT = False   # True: каждая сессия -> out_YYYYMMDD_HHMMSS/

# AVOID_OVERWRITE - если True, не перезаписываем существующие .md, а добавляем _2, _3...
AVOID_OVERWRITE = True

# SKIP_EMPTY_SHEETS - если True, пустые листы Excel вообще не пишем в .md
SKIP_EMPTY_SHEETS = True

# ADD_SEMANTIC_METADATA - если True, добавляем title/description/keywords/parameters
# если False - только базовые метаданные (filename, entity, folders)
ADD_SEMANTIC_METADATA = True

# USE_CALAMINE - если True и установлен python-calamine, используем его для .xlsx
# calamine читает Excel в разы быстрее openpyxl, но требует отдельной установки
USE_CALAMINE = True


# ==================== КОНСТАНТЫ ====================
# Каталоги, которые не обходим вовсе (служебные, виртуальные окружения, выходные)
SKIP_DIR_NAMES = {".venv", "venv", "__pycache__", ".git", ".obsidian", "graphify-out"}

FILTER_PREFIX = "filter_"
MD_EXT = ".md"
TEMP_PREFIX = "~$"
XLSX_ENGINE_CALAMINE = "calamine"
XLSX_ENGINE_OPENPYXL = "openpyxl"
XLS_ENGINE = "xlrd"
UNSUPPORTED_LEGACY_EXTS = {".doc"}

# Префиксы каталогов, которые пропускаем (например, сама выходная папка)
SKIP_DIR_PREFIXES = ("md_output",)

# Системный мусор, который не конвертируем (скрытые файлы ОС)
SKIP_FILENAMES = {"desktop.ini", "Thumbs.db", ".DS_Store"}

# Поддерживаемые расширения файлов (было с .docx, но от него отказались)
SUPPORTED = {".txt", ".xlsx", ".xls"}

# Расширения, для которых ищем globalfilter (только Excel, без .txt и .docx)
FILTER_TARGET_EXTS = {".xlsx", ".xls"}

# XSL-директивы (управляющие конструкции в шаблонах)
XSL_LOOP_START = "%%#xsl:for-each"   # начало цикла
XSL_ONCE_START = "%%#xsl:once"       # блок выполнится только один раз
XSL_IF_START = "%%#xsl:if"           # условное отображение
XSL_END = "%%#xsl:end"               # конец блока (loop/once/if)


# ==================== ПРЕДКОМПИЛИРОВАННЫЕ REGEX ====================
# Все регулярки компилируются один раз при загрузке модуля,
# а не на каждой ячейке — это колоссальный прирост производительности

# _RE_WS2 - заменяет 2+ пробела/таба на один пробел (нормализация whitespace)
_RE_WS2 = re.compile(r"[ \t]{2,}")

# _RE_NEWLINES - заменяет переносы строк с окружающими пробелами на "; "
# (чтобы не ломать Markdown-таблицы)
_RE_NEWLINES = re.compile(r"\s*\n\s*")

# _RE_PERCENT_TAG - находит блоки %%...%% (шаблоны для LLM)
_RE_PERCENT_TAG = re.compile(r"(%%.*?%%)", re.DOTALL)

# _RE_UQO - извлекает параметры из uqo("имя_параметра")
_RE_UQO = re.compile(r'uqo\s*\(\s*"([^"]+)"')

# _RE_PARAM - извлекает параметры из param(имя_параметра)
_RE_PARAM = re.compile(r'param\s*\(\s*([A-Za-z_][A-Za-z0-9_]*)\s*[,)]')

# _RE_BAD_CHARS - запрещенные символы для имен файлов (Windows-лимит)
_RE_BAD_CHARS = re.compile(r'[\/:*?"<>|\x00-\x1f]')

# _RE_WORDS - извлекает слова длиной 3+ символа для keywords
_RE_WORDS = re.compile(r"[A-Za-zА-Яа-яЁё0-9]{3,}")

# _RE_TOKEN - плейсхолдеры для защищенных %%-блоков (используются в _protect_percent_blocks)
_RE_TOKEN = re.compile(r"\x01TPL\d+\x01")


# ==================== КЭШИРУЕМЫЕ ФУНКЦИИ ====================

@lru_cache(maxsize=1)
def _calamine_available() -> bool:
    """
    Проверяет, установлен ли пакет python-calamine.
    Результат кэшируется (maxsize=1), потому что импорт недешев,
    а функция вызывается на каждый .xlsx-файл.
    """
    try:
        import python_calamine  # noqa: F401
        return True
    except ImportError:
        return False


def xlsx_engine() -> str:
    """
    Возвращает движок для чтения .xlsx файлов.
    Если USE_CALAMINE=True и python-calamine установлен — используем calamine (быстрее).
    Иначе — openpyxl (стандартный, надежный).
    """
    return XLSX_ENGINE_CALAMINE if USE_CALAMINE and _calamine_available() else XLSX_ENGINE_OPENPYXL


@lru_cache(maxsize=None)
def _dir_listing(d: Path) -> tuple:
    """
    Кэшированный список файлов каталога.
    find_global_filter сканирует одни и те же папки для каждого файла —
    кеш убирает повторные обходы файловой системы (ускорение в разы).
    maxsize=None означает неограниченный кеш.
    """
    if not d.is_dir():
        return ()
    return tuple(sorted(p for p in d.iterdir() if p.is_file()))


def iter_files(root: Path):
    """
    Генератор: обходит все файлы в root и подпапках.
    На лету обрезает служебные папки (SKIP_DIR_NAMES, SKIP_DIR_PREFIXES)
    и выходную папку (чтобы не конвертировать свои же .md файлы).
    """
    out_dir = OUTPUT_DIR.resolve()
    
    # os.walk - рекурсивный обход директорий
    for dirpath, dirnames, filenames in os.walk(root):
        # Модифицируем dirnames на месте — это влияет на дальнейший обход
        dirnames[:] = [
            d for d in dirnames
            # Исключаем служебные папки
            if d not in SKIP_DIR_NAMES
            # Исключаем папки с заданными префиксами
            and not any(d.startswith(p) for p in SKIP_DIR_PREFIXES)
            # Исключаем выходную папку (если OUTPUT_ALONGSIDE=False)
            and (OUTPUT_ALONGSIDE or (Path(dirpath) / d).resolve() != out_dir)
        ]
        
        # Yield (генерируем) каждый файл
        for name in filenames:
            yield Path(dirpath) / name


# ==================== ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ====================

def win_long_path(p: Path) -> Path:
    r"""
    Добавляет префикс длинного пути для Windows (\\?\), если длина > 240 символов.
    Это обходит лимит Windows в 260 символов для путей.
    Без этого префикса длинный путь вызовет OSError: [Errno 22].
    """
    s = str(p.resolve())
    # Применяем только на Windows и если префикс еще не добавлен
    if os.name == "nt" and not s.startswith("\\\\?\\") and len(s) > 240:
        return Path("\\\\?\\" + s)
    return p


def find_global_filter(file_path: Path) -> str:
    """
    Ищет globalfilter (файл filter_*.txt) для текущего отчета.
    
    Порядок поиска:
    1) Точный filter_<имя_отчёта>.txt рядом с отчётом
    2) Точный filter_<имя_отчёта>.* на уровне сущности (папка сущности)
    3) Любой filter_* рядом с отчётом (по названию, без привязки к имени)
    4) Ничего не нашли — возвращаем пустую строку
    
    Возвращает имя файла без расширения (например, filter_РКОД_ПСА_...).
    """
    filter_stem = f"{FILTER_PREFIX}{file_path.stem}"
    
    # 1) Точный filter_<имя_отчёта>.txt рядом с отчётом
    exact_txt = file_path.parent / f"{filter_stem}.txt"
    if exact_txt.is_file():
        return filter_stem
    
    # Определяем папку сущности (первый уровень под ROOT_DIR)
    try:
        rel = file_path.relative_to(ROOT_DIR)
        entity_dir = ROOT_DIR / rel.parts[0] if len(rel.parts) > 1 else ROOT_DIR
    except ValueError:
        entity_dir = file_path.parent
    
    # 2) Точный фильтр на уровне сущности (расширение уже не важно)
    if entity_dir != file_path.parent and entity_dir.is_dir():
        for item in _dir_listing(entity_dir):  # Используем кэшированный список
            if item.stem.casefold() == filter_stem.casefold():
                return item.stem
    
    # 2а) На случай, если рядом с отчётом лежит точный фильтр,
    #     но с другим расширением, а отчёт лежит не в корне сущности
    for item in _dir_listing(file_path.parent):
        if item.stem.casefold() == filter_stem.casefold():
            return item.stem
    
    # 3) Любой filter_* рядом с отчётом — ищем только по названию
    for item in _dir_listing(file_path.parent):
        if item.name.lower().startswith(FILTER_PREFIX):
            return item.stem
    
    # 4) Ничего не нашли
    return ""


def strip_ext(name: str) -> str:
    """
    Убирает известное расширение файла (.xlsx, .xls, .txt, .md).
    Нужно для получения "чистого" имени файла для метаданных.
    """
    for ext in (".xlsx", ".xls", ".txt", ".md"):   # без .docx (отказались)
        if name.lower().endswith(ext):
            return name[: -len(ext)]
    return name


def humanize(name: str) -> str:
    """
    Превращает техническое имя файла в читаемый заголовок.
    Например: "report_q1_2024" -> "report q1 2024"
    Заменяет подчеркивания на пробелы и схлопывает множественные пробелы.
    """
    s = name.replace("_", " ")
    s = re.sub(r"\s{2,}", " ", s).strip()
    return s or "Без названия"


def extract_parameters(content: str) -> list:
    """
    Извлекает имена параметров из шаблонов uqo("...") и param(...).
    Используется для метаданных (parameters в frontmatter).
    Возвращает список уникальных имен параметров.
    """
    # findall возвращает список кортежей, берем вторую группу (имя параметра)
    uqo_params = _RE_UQO.findall(content)
    param_params = _RE_PARAM.findall(content)
    
    # dict.fromkeys сохраняет порядок и убирает дубликаты
    return list(dict.fromkeys(uqo_params + param_params))


def make_keywords(title: str, entity: str, sheet: Optional[str]) -> list:
    """
    Собирает короткий список поисковых слов (keywords) из:
    - слов в заголовке (title)
    - названия сущности (entity)
    - названия листа (sheet)
    
    Максимум 12 ключевых слов (чтобы не раздувать метаданные).
    """
    # Извлекаем слова длиной 3+ символа из заголовка
    kws = list(dict.fromkeys(_RE_WORDS.findall(title)))
    
    # Добавляем entity и sheet, если их еще нет
    for extra in (entity, sheet):
        if extra and extra not in kws:
            kws.append(extra)
    
    return kws[:12]


def build_frontmatter(
    file_path: Path,
    sheet: Optional[str] = None,
    content: str = "",
    empty: bool = False,
) -> str:
    """
    Строит YAML frontmatter (метаданные в начале .md файла).
    
    Параметры:
    - file_path: путь к исходному файлу
    - sheet: имя листа (для Excel), None для txt
    - content: содержимое файла (для извлечения parameters)
    - empty: True, если это пустой лист Excel
    
    Возвращает строку вида:
    ---
    filename: "[[имя]]"
    entity: "[[сущность]]"
    ...
    ---
    """
    # Относительный путь от ROOT_DIR (для определения папок и сущности)
    relative = file_path.relative_to(ROOT_DIR)
    folders = list(relative.parts[:-1])  # Все папки кроме имени файла
    entity = folders[0] if folders else ROOT_DIR.name  # Сущность = первая папка
    
    raw_name = file_path.name
    
    # Определяем, это filter_*.txt (глобальный фильтр)
    is_filter_txt = file_path.suffix.lower() == ".txt" and raw_name.startswith(FILTER_PREFIX)
    
    # filename: для filter_*.txt — ссылка [[имя без .txt]], иначе — имя как есть
    filename_value = f"[[{file_path.stem}]]"
    
    # Базовые метаданные (всегда добавляются)
    meta = {
        "filename": filename_value,
        "entity": f"[[{entity}]]",
        "folders": [f"[[{folder}]]" for folder in folders],  # Каждая папка — ссылка
        "file_type": file_path.suffix.lower().lstrip("."),   # "xlsx", "txt" и т.д.
        "converted": date.today().isoformat(),               # Дата конвертации
    }
    
    # Для Excel-файлов ищем globalfilter
    if file_path.suffix.lower() in FILTER_TARGET_EXTS:
        gf = find_global_filter(file_path)
        if gf:
            meta["globalfilter"] = f"[[{gf}]]"
    
    # Если это Excel — добавляем имя листа
    if sheet is not None:
        meta["sheet"] = sheet
    
    # Смысловые метаданные (title, description, keywords, parameters)
    if ADD_SEMANTIC_METADATA:
        # Убираем расширение и префикс "filter_" для фильтров
        stem = strip_ext(raw_name)
        if is_filter_txt:
            stem = stem[len(FILTER_PREFIX):]
        
        # Превращаем техническое имя в читаемое
        base_human = humanize(stem)
        
        # Формируем title
        if is_filter_txt:
            title = f"Фильтр: {base_human}"
        elif sheet:
            title = f"{base_human} — {sheet}"
        else:
            title = base_human
        
        # Формируем description
        if is_filter_txt:
            description = f"Глобальный фильтр отчёта «{base_human}»"
        else:
            description = f"Шаблон отчёта «{base_human}»"
            if sheet:
                description += f", лист «{sheet}»"
        
        if empty:
            description += " (пустой лист)"
        
        meta["title"] = title
        meta["description"] = description
        
        # Keywords для поиска эмбеддингами
        keywords = make_keywords(base_human, entity, sheet)
        if keywords:
            meta["keywords"] = keywords
        
        # Parameters (извлекаем из uqo()/param() в содержимом)
        params = extract_parameters(content)
        if params:
            meta["parameters"] = params
    
    # Пометка для пустых листов
    if empty:
        meta["empty"] = True
    
    # Генерируем YAML с защитой от переносов длинных строк (width=10**6)
    return "---\n" + yaml.safe_dump(
        meta, allow_unicode=True, sort_keys=False, width=10**6
    ) + "---\n\n"


def _sanitize_sheet_name(name: str) -> str:
    """
    Превращает имя листа Excel в безопасное имя для файловой системы.
    Удаляет запрещенные символы (/, :, *, ?, ", <, >, |, управляющие символы).
    """
    s = _RE_BAD_CHARS.sub(" ", str(name))
    s = s.strip(" .")
    return s or "sheet"


def _unique_sheet_bases(sheet_names: list) -> list:
    """
    Создает уникальные базовые имена листов (на случай коллизий после санитизации).
    Например, если два листа "Data" и "Data!" после санитизации оба станут "Data",
    второй получит суффикс "2" -> "Data2".
    """
    bases, seen = [], set()
    for name in sheet_names:
        base = _sanitize_sheet_name(name)
        candidate, i = base, 2
        
        # Если имя уже занято — добавляем числовой суффикс
        while candidate in seen:
            candidate = f"{base}{i}"
            i += 1
        
        seen.add(candidate)
        bases.append(candidate)
    
    return bases


def output_path_for(f: Path, sheet_suffix: Optional[str] = None) -> Path:
    """
    Вычисляет путь для выходного .md файла.
    
    Параметры:
    - f: путь к исходному файлу
    - sheet_suffix: имя листа (для Excel), None для txt
    
    Возвращает:
    - Для txt: <имя>.md
    - Для Excel: <имя>.<лист>.md
    """
    fname = f.name + (f".{sheet_suffix}" if sheet_suffix else "") + MD_EXT
    
    if OUTPUT_ALONGSIDE:
        # Пишем рядом с исходником
        return f.with_name(fname)
    
    # Пишем в OUTPUT_DIR
    return OUTPUT_DIR / fname


def unique_path(p: Path) -> Path:
    """
    Если путь p уже существует, добавляет суффикс _2, _3, ...
    Возвращает первый свободный путь.
    Используется при AVOID_OVERWRITE=True.
    """
    if not p.exists():
        return p
    
    stem, suffix = p.stem, p.suffix
    i = 2
    
    while True:
        candidate = p.with_name(f"{stem}_{i}{suffix}")
        if not candidate.exists():
            return candidate
        i += 1


def _protect_percent_blocks(s: str):
    """
    Прячет все блоки %%...%% за плейсхолдеры (токены \x01TPL0\x01, \x01TPL1\x01, ...).
    
    Зачем: при очистке ячеек от мусора (переносы строк, лишние пробелы)
    мы не должны случайно разрезать или модифицировать %%-шаблоны.
    
    Возвращает:
    - строка_с_плейсхолдерами
    - словарь {плейсхолдер: оригинал}
    
    Специально обрабатывает соседние блоки вида: ...end%%%%begin...
    (закрывающий %% первого блока и открывающий %% второго идут подряд).
    """
    protected = {}
    out = []
    i = 0
    idx = 0
    
    while True:
        # Ищем начало %%
        start = s.find("%%", i)
        if start == -1:
            out.append(s[i:])
            break
        
        # Ищем закрывающий %%
        end = s.find("%%", start + 2)
        if end == -1:
            # Одиночные %% без пары — не трогаем дальше
            out.append(s[i:])
            break
        
        # Добавляем текст до шаблона
        out.append(s[i:start])
        
        # Создаем уникальный токен (без пробелов, пайпов и %% — его чистка не испортит)
        token = f"\x01TPL{idx}\x01"
        protected[token] = s[start:end + 2]   # Сохраняем вместе с обоими %%
        out.append(token)
        
        idx += 1
        i = end + 2
    
    return "".join(out), protected


def clean_cell(v) -> str:
    """
    Очищает значение ячейки Excel для Markdown.
    
    Шаги:
    1) Обработка None, NaN, дат
    2) Защита %%-блоков (прячем за плейсхолдеры)
    3) Очистка обычного текста (экранирование |, замена переносов, схлопывание пробелов)
    4) Обрезка длинных ячеек (если нет %%-блоков)
    5) Восстановление %%-блоков
    """
    # Обработка специальных значений
    if v is None:
        return ""
    if isinstance(v, float) and math.isnan(v):
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%d.%m.%Y")
    
    s = str(v).strip()
    if s.lower() == "nan":
        return ""
    
    # 1) Прячем всё между %%...%% включительно
    s, templates = _protect_percent_blocks(s)
    
    # 2) Чистим только обычный текст, НЕ трогая плейсхолдеры
    s = s.replace("|", "\\|")           # Экранируем | для Markdown-таблиц
    s = _RE_NEWLINES.sub("; ", s)       # Переносы строк -> "; "
    s = _RE_WS2.sub(" ", s)             # Множественные пробелы -> один пробел
    
    # 3) Обрезание — до восстановления шаблонов, чтобы не разрезать %%-блок
    if len(s) > MAX_CELL_LEN and not templates:
        s = s[:MAX_CELL_LEN] + " …[обрезано]"
    
    # 4) Возвращаем шаблоны на место одним re.sub (O(n), не O(n·m))
    if templates:
        s = _RE_TOKEN.sub(lambda m: templates[m.group(0)], s)
    
    return s


def minimal_table(header: list, rows: list) -> str:
    """
    Создает простую Markdown-таблицу.
    
    Формат:
    | col1 | col2 | col3 |
    | --- | --- | --- |
    | val1 | val2 | val3 |
    """
    out = [
        "| " + " | ".join(header) + " |",
        "| " + "| ".join([" --- "] * len(header)) + "|"
    ]
    
    for r in rows:
        out.append("| " + " | ".join(r) + " |")
    
    return "\n".join(out)


def _pair_label(header_name: str, value: str) -> str:
    """
    Определяет метку для пары (заголовок, значение) в records_block.
    Если значение — это XSL-директива, возвращаем описание вместо имени заголовка.
    """
    v = value.lstrip()
    if v.startswith(XSL_LOOP_START):
        return "Цикл для перебора коллекции"
    if v.startswith(XSL_END):
        return "Конец цикла"
    return header_name


def _is_xsl(v: str) -> bool:
    """Только loop/end — для records_block.
    Не расширять до if/once: это изменит нумерацию xsl_counter
    и сломает байт-в-байт на существующем корпусе."""
    v = v.lstrip()
    return v.startswith((XSL_LOOP_START, XSL_END))


def records_block(header: list, rows: list) -> str:
    """
    Превращает широкую таблицу (> WIDE_LIMIT столбцов) в список записей.
    
    Формат:
    #### Строка 1
    - Заголовок1: значение1
    - Заголовок2: значение2
    
    #### Строка 2
    - Заголовок1: значение3
    ...
    """
    out = []
    
    for i, r in enumerate(rows, 1):
        xsl_counter = 0
        pairs = []
        
        for h, v in zip(header, r):
            if v == "":
                continue
            
            if _is_xsl(v):
                xsl_counter += 1
                pairs.append(f"- {_pair_label(h, v)} #{xsl_counter}: {v}")
            else:
                pairs.append(f"- {_pair_label(h, v)}: {v}")
        
        if pairs:
            out.append(f"#### Строка {i}\n" + "\n".join(pairs) + "\n")
    
    return "\n".join(out).strip()


def read_txt(path: Path) -> str:
    """
    Читает текстовый файл с автоматическим определением кодировки.
    Пробует: utf-8, utf-8-sig (с BOM), cp1251 (Windows), cp1252.
    Если все не подошли — читает как utf-8 с заменой ошибок.
    """
    for enc in ("utf-8", "utf-8-sig", "cp1251", "cp1252"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    
    # Fallback: читаем с заменой невалидных символов
    return path.read_text(encoding="utf-8", errors="replace")


# ==================== EXCEL ====================

def _is_xsl_directive(val: str) -> bool:
    """Все четыре директивы — для _render_xsl_template_block.
    Не объединять с _is_xsl: у них разная семантика."""
    
    v = val.lstrip()
    return (
        v.startswith(XSL_LOOP_START)
        or v.startswith(XSL_ONCE_START)
        or v.startswith(XSL_IF_START)
        or v.startswith(XSL_END)
    )


def _format_xsl_tag(tag: str, stack: list, counters: dict) -> str:
    """
    Форматирует управляющий XSL-тег с учётом стека вложенности.
    
    Параметры:
    - tag: сам тег (например, "%%#xsl:for-each%%")
    - stack: стек открытых блоков (для отслеживания вложенности)
    - counters: счетчики циклов (для нумерации)
    
    Возвращает человекочитаемое описание тега.
    """
    v = tag.strip()
    
    if v.startswith(XSL_LOOP_START):
        counters["loop"] = counters.get("loop", 0) + 1
        num = counters["loop"]
        stack.append(("loop", num))
        return f"**Цикл для перебора коллекции #{num}:** `{v}`"
    
    if v.startswith(XSL_ONCE_START):
        stack.append(("once", None))
        return f"**Открывающая команда, задающая условие, что блок внутри выполнится только один раз:** `{v}`"
    
    if v.startswith(XSL_IF_START):
        stack.append(("if", None))
        return f"**Условие отображения блока:** `{v}`"
    
    if v.startswith(XSL_END):
        block_type, num = stack.pop() if stack else ("unknown", None)
        
        if block_type == "once":
            return f"**Закрывающая команда условия однократного выполнения:** `{v}`"
        if block_type == "loop":
            return f"**Конец цикла #{num}:** `{v}`"
        if block_type == "if":
            return f"**Конец условия:** `{v}`"
        
        return f"**Конец блока:** `{v}`"
    
    return f"`{v}`"


def _format_value_with_code(val: str) -> str:
    """
    Оборачивает %%...%% в инлайн-код для LLM.
    Например: "Значение: %%param%%" -> "Значение: `%%param%%`"
    """
    if "%%" in val:
        val = val.replace("%%%%", "%%\n%%")
        return _RE_PERCENT_TAG.sub(r"`\1`", val)
    return val


def _is_template_block(rows: list) -> bool:
    """
    Определяет, содержит ли блок XSL-шаблон или %%-теги.
    Если да — используем специальный парсер _render_xsl_template_block.
    """
    total = 0
    for r in rows:
        for cell in r:
            if "%%#xsl:" in cell:
                return True
            total += cell.count("%%")
    
    # Если нашли хотя бы 2 %% — считаем это шаблоном
    if total >= 2:
        return True
    
    return False


def _render_xsl_template_block(rows: list) -> str:
    """
    Рендерит XSL/шаблонный блок в формат «Описание: `запрос`» для RAG.
    
    Логика:
    1) Строка с одной XSL-директивой -> форматируем как управляющий тег
    2) Строка с одним текстовым заголовком -> заголовок раздела (###)
    3) Строка с несколькими ячейками -> сопоставляем с шапкой (если есть)
    
    Возвращает Markdown-текст с описанием шаблона.
    """
    stack = []
    counters = {}
    out = []
    pending_headers = None  # Шапка, ожидающая сопоставления с данными
    
    for r in rows:
        # Находим непустые ячейки с их индексами
        non_empty = [(idx, val) for idx, val in enumerate(r) if val != ""]
        if not non_empty:
            continue
        
        # 1. Строка с одной управляющей директивой (%%#xsl:...)
        if len(non_empty) == 1 and _is_xsl_directive(non_empty[0][1]):
            tag_line = _format_xsl_tag(non_empty[0][1], stack, counters)
            out.append(tag_line)
            continue
        
        # 2. Строка с одним текстовым заголовком раздела без тегов
        if len(non_empty) == 1 and "%%" not in non_empty[0][1]:
            # Если была неиспользованная шапка — сбрасываем её
            if pending_headers:
                for h in pending_headers:
                    if h:
                        out.append(f"- **{h}**")
                pending_headers = None
            
            out.append(f"### {non_empty[0][1]}")
            continue
        
        # 3. Строка содержит несколько ячеек: проверяем, это шапка или значения с тегами
        has_tags = any("%%" in val for _, val in non_empty)
        
        if not has_tags:
            # Это шапка (или промежуточный текст) — сохраняем для последующего сопоставления
            if pending_headers:
                for h in pending_headers:
                    if h:
                        out.append(f"- **{h}**")
            pending_headers = r
        else:
            # Строка с тегами/запросами: сопоставляем с сохранённой шапкой по индексам столбцов
            if pending_headers:
                max_len = max(len(pending_headers), len(r))
                
                for i in range(max_len):
                    h = pending_headers[i] if i < len(pending_headers) else ""
                    v = r[i] if i < len(r) else ""
                    
                    if not h and not v:
                        continue
                    
                    if h and v:
                        out.append(f"- **{h}:** {_format_value_with_code(v)}")
                    elif v:
                        out.append(f"- **Поле {i + 1}:** {_format_value_with_code(v)}")
                    elif h:
                        out.append(f"- **{h}**")
                
                pending_headers = None
            else:
                # Теги без предшествующей текстовой шапки
                for i, val in non_empty:
                    out.append(f"- **Колонка {i + 1}:** {_format_value_with_code(val)}")
    
    # Если в конце осталась неиспользованная шапка
    if pending_headers:
        for h in pending_headers:
            if h:
                out.append(f"- **{h}**")
    
    return "\n\n".join(out).strip()


def _is_zero_template_row(row: list) -> bool:
    """
    Проверяет, что строка состоит только из текстовых подписей и нулей (0 / 0.0).
    Такие строки часто встречаются в шаблонах как "заготовки" для заполнения.
    """
    non_empty = [c for c in row if c != ""]
    if len(non_empty) < 2:
        return False
    
    zero_count = sum(1 for c in non_empty if c in ("0", "0.0", "0,0"))
    text_count = sum(1 for c in non_empty if c not in ("0", "0.0", "0,0"))
    
    # Строка считается "нулевой заготовкой", если в ней 2+ нуля и 2 или менее текста
    return zero_count >= 2 and text_count <= 2


def _collapse_zero_rows(rows: list) -> tuple[list, list]:
    """
    Схлопывает повторяющиеся нулевые строки-заготовки.
    
    Логика:
    - Если в группе подряд идет много однотипных нулевых строк,
      оставляем только первую как пример.
    - Добавляем пометку: "*(Схлопнуто N однотипных нулевых строк-заготовок МО: ...)*"
    
    Возвращает:
    - отфильтрованные строки
    - список пометок о схлопнутых строках
    """
    if len(rows) < 5:
        return rows, []
    
    kept = []
    notes = []
    current_group = "Общий список"
    group_examples_shown = set()
    skipped_items = []
    
    for r in rows:
        non_empty = [c for c in r if c != ""]
        
        # Если строка содержит только один элемент — это заголовок группы
        if len(non_empty) == 1 and r[0] != "":
            current_group = r[0]
            kept.append(r)
            continue
        
        if _is_zero_template_row(r):
            label = r[1] if len(r) > 1 and r[1] else r[0]
            
            # Строки "Итого" не схлопываем
            if label.lower().startswith("итого"):
                kept.append(r)
                continue
            
            # Для каждой группы показываем только первый пример
            if current_group not in group_examples_shown:
                group_examples_shown.add(current_group)
                kept.append(r)
            else:
                skipped_items.append(label)
        else:
            kept.append(r)
    
    # Формируем пометку о схлопнутых строках
    if skipped_items:
        preview = ", ".join(skipped_items[:5])
        more = f" и ещё {len(skipped_items) - 5}" if len(skipped_items) > 5 else ""
        notes.append(
            f"*(Схлопнуто {len(skipped_items)} однотипных нулевых строк-заготовок МО: {preview}{more})*"
        )
    
    return kept, notes


def _is_meaningful_row(row: list) -> bool:
    """
    Отсеивает пустые строки и строки, где проставлен только порядковый номер.
    Например, строка ["1", "", "", ""] считается незначимой.
    """
    non_empty = [(idx, val) for idx, val in enumerate(row) if val != ""]
    
    if not non_empty:
        return False
    
    # Если в строке только один элемент и это первая колонка с числом — пропускаем
    if len(non_empty) == 1 and non_empty[0][0] == 0 and non_empty[0][1].isdigit():
        return False
    
    return True


def _split_into_blocks(raw: pd.DataFrame) -> list:
    """
    Режет лист Excel на отдельные таблицы/блоки по полностью пустым строкам.
    
    Логика:
    - Идем по строкам DataFrame
    - Если строка полностью пустая — завершаем текущий блок
    - Иначе — добавляем строку в текущий блок
    
    Возвращает список блоков (каждый блок — список строк).
    """
    blocks = []
    current = []
    
    # itertuples быстрее, чем iterrows
    for row in raw.itertuples(index=False, name=None):
        cleaned = [clean_cell(v) for v in row]
        
        if all(c == "" for c in cleaned):
            # Пустая строка — завершаем блок
            if current:
                blocks.append(current)
                current = []
        else:
            current.append(cleaned)
    
    # Добавляем последний блок, если он не пуст
    if current:
        blocks.append(current)
    
    return blocks


def _render_table_block(rows: list, table_num: int) -> str:
    """
    Превращает один табличный блок в Markdown.
    
    Логика:
    1) Отсеиваем незначимые строки (пустые, только с номерами)
    2) Если это XSL-шаблон — используем специальный парсер
    3) Иначе — обычная таблица:
       - Извлекаем заголовок (первая строка)
       - Если есть подзаголовок (вторая строка) — объединяем с основным
       - Удаляем пустые колонки
       - Схлопываем нулевые строки-заготовки
       - Если таблица широкая (> WIDE_LIMIT) — используем records_block
       - Иначе — minimal_table
    
    Возвращает Markdown-текст таблицы.
    """
    # Отсеиваем незначимые строки
    rows = [r for r in rows if _is_meaningful_row(r)]
    if not rows:
        return ""
    
    # Если это шаблон с XSL-директивами или %%-тегами — используем специальный парсер
    if _is_template_block(rows):
        return _render_xsl_template_block(rows)
    
    # === Обычная таблица без тегов ===
    
    # Извлекаем префикс (строки с одним непустым элементом перед таблицей)
    pre = []
    while rows and sum(bool(c) for c in rows[0]) == 1 and not any("%%" in c for c in rows[0]):
        pre.append(next(c for c in rows[0] if c))
        rows.pop(0)
    
    if not rows:
        return "\n".join(pre)
    
    # Заголовок — первая строка
    top_hdr = rows[0]
    header = top_hdr
    data_start = 1
    
    # Проверяем, есть ли подзаголовок (вторая строка)
    if data_start < len(rows):
        sub_hdr = rows[data_start]
        
        # Подзаголовок: первая ячейка пуста, 3+ непустых ячеек, нет %%
        if (
            not sub_hdr[0]
            and sum(bool(x) for x in sub_hdr) >= 3
            and not any("%%" in x for x in sub_hdr)
        ):
            # Объединяем основной заголовок и подзаголовок
            merged_hdr = []
            last_top = ""
            
            for t, s in zip(top_hdr, sub_hdr):
                if t:
                    last_top = t
                if t and s and t != s:
                    merged_hdr.append(f"{t} ({s})")
                elif s:
                    merged_hdr.append(f"{last_top} ({s})" if last_top else s)
                else:
                    merged_hdr.append(t)
            
            header = merged_hdr
            data_start += 1
    
    # Тело таблицы (все строки после заголовка, кроме дубликатов заголовка)
    body = [r for r in rows[data_start:] if r != header]
    
    # Удаляем полностью пустые колонки
    keep_cols = [
        col_i for col_i in range(len(header))
        if header[col_i] != "" or any(col_i < len(r) and r[col_i] != "" for r in body)
    ]
    
    if keep_cols:
        header = [header[i] or f"Колонка {i + 1}" for i in keep_cols]
        body = [[r[i] if i < len(r) else "" for i in keep_cols] for r in body]
    
    # Схлопываем нулевые строки-заготовки
    body, collapse_notes = _collapse_zero_rows(body)
    
    # Формируем выходной Markdown
    out = []
    
    if pre:
        out.append("\n".join(pre) + "\n")
    
    if not body:
        # Если нет данных — просто выводим заголовок
        out.append(", ".join(header))
    elif len(header) > WIDE_LIMIT:
        # Широкая таблица -> список записей
        out.append(f"### Таблица {table_num} ({len(header)} столбцов, {len(body)} строк)\n")
        out.append(records_block(header, body))
    else:
        # Обычная таблица
        out.append(minimal_table(header, body))
    
    if collapse_notes:
        out.append("\n" + "\n".join(collapse_notes))
    
    return "\n".join(out).strip()


def excel_to_md_sheets(path: Path, xls: Optional[pd.ExcelFile] = None) -> list:
    """
    Конвертирует Excel-файл в список (имя_листа, markdown_контент, пустой_лист).
    
    Параметры:
    - path: путь к Excel-файлу
    - xls: уже открытый pd.ExcelFile (чтобы не открывать файл дважды)
    
    Возвращает список кортежей:
    - (sheet_name, markdown_content, is_empty)
    
    Логика:
    - Для каждого листа читаем данные
    - Если лист пустой — помечаем is_empty=True
    - Иначе — разбиваем на блоки, рендерим каждый блок в Markdown
    """
    # Если xls не передан — открываем файл
    if xls is None:
        engine = xlsx_engine() if path.suffix.lower() == ".xlsx" else XLS_ENGINE
        xls = pd.ExcelFile(path, engine=engine)
    
    result = []
    
    for sheet in xls.sheet_names:
        # Читаем лист без заголовков (header=None), все типы как object
        raw = pd.read_excel(xls, sheet_name=sheet, header=None, dtype=object)
        
        # Удаляем полностью пустые колонки
        raw = raw.dropna(how="all", axis=1)
        
        # Проверяем, пустой ли лист
        if raw.dropna(how="all", axis=0).empty:
            result.append((sheet, f"## Лист: {sheet}\n\n*(пустой лист)*\n", True))
            continue
        
        # Разбиваем на блоки по пустым строкам
        blocks = _split_into_blocks(raw)
        
        # Рендерим каждый блок
        rendered_blocks = []
        for idx, block in enumerate(blocks, 1):
            rendered = _render_table_block(block, idx)
            if rendered:
                rendered_blocks.append(rendered)
        
        # Если после рендеринга ничего не осталось — лист пустой
        if not rendered_blocks:
            result.append((sheet, f"## Лист: {sheet}\n\n*(пустой лист)*\n", True))
            continue
        
        # Собираем секцию для листа
        sec = [f"## Лист: {sheet}", ""] + rendered_blocks
        result.append((sheet, "\n\n".join(sec).strip(), False))
    
    return result


# ==================== DISPATCH ====================

def convert(path: Path, xls: Optional[pd.ExcelFile] = None) -> Optional[list]:
    """
    Диспетчер конвертации: выбирает нужный парсер по расширению файла.
    
    Возвращает:
    - list[(sheet_name | None, content, is_empty)] при успехе
    - None при ошибке
    
    Логика:
    - .txt -> read_txt (один элемент, sheet_name=None)
    - .xlsx/.xls -> excel_to_md_sheets (по элементу на лист)
    """
    try:
        suf = path.suffix.lower()
        
        if suf == ".txt":
            return [(None, read_txt(path), False)]
        
        if suf in (".xlsx", ".xls"):
            return excel_to_md_sheets(path, xls=xls)
    
    except Exception as e:
        logger.error("Ошибка конвертации %s: %s", path, e)
        return None


def _frontmatter_filename(out: Path) -> str:
    """
    Извлекает stem источника из filename в frontmatter .md файла.
    
    Нужно для проверки: если .md файл уже существует, но принадлежит другому источнику,
    не перезаписываем его (при AVOID_OVERWRITE=True).
    
    Возвращает имя файла без [[...]] и кавычек, или пустую строку при ошибке.
    """
    try:
        with out.open("r", encoding="utf-8") as fh:
            # Проверяем, что файл начинается с ---
            if fh.readline().strip() != "---":
                return ""
            
            # Ищем строку filename:
            for line in fh:
                line = line.strip()
                if line == "---":
                    break
                if line.startswith("filename:"):
                    val = line[len("filename:"):].strip().strip("'\"")
                    # Убираем [[...]]
                    if val.startswith("[[") and val.endswith("]]"):
                        val = val[2:-2]
                    return val
    except OSError:
        pass
    
    return ""


def is_stale(src: Path, out: Path) -> bool:
    """
    Проверяет, устарел ли выходной файл.
    
    Возвращает True, если:
    - Выходной файл не существует
    - RESYNC=True и исходный файл новее выходного
    """
    if not out.exists():
        return True
    
    return RESYNC and src.stat().st_mtime > out.stat().st_mtime


# ==================== MAIN ====================

def main():
    """
    Главная функция: обходит файлы, конвертирует их в Markdown, записывает результаты.
    """
    global OUTPUT_DIR, OUTPUT_ALONGSIDE

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
    )
    
    # Если включен режим временных меток — создаем уникальную папку для каждой сессии
    if USE_TIMESTAMPED_OUTPUT:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        OUTPUT_DIR = ROOT_DIR / f"md_output_{ts}"
        
        # На случай, если папка уже существует (редко, но возможно)
        i = 2
        while OUTPUT_DIR.exists():
            OUTPUT_DIR = ROOT_DIR / f"md_output_{ts}_{i}"
            i += 1
        
        OUTPUT_ALONGSIDE = False
    
    logger.info("Главная папка: %s", ROOT_DIR)
    
    if not OUTPUT_ALONGSIDE:
        logger.info("Выходная папка: %s", OUTPUT_DIR.name)
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    
    logger.info("")
    
    # Собираем все файлы для конвертации
    all_files = list(iter_files(ROOT_DIR))
    
    files = [
        f for f in all_files
        if f.suffix.lower() in SUPPORTED                    # Только поддерживаемые расширения
        and f.name not in SKIP_FILENAMES                    # Не системный мусор
        and not (SKIP_TEMP and f.name.startswith(TEMP_PREFIX))     # Не временные файлы Excel
        and (OUTPUT_ALONGSIDE or OUTPUT_DIR not in f.parents)  # Не из выходной папки
    ]
    
    doc_files = [
        f for f in all_files
        if f.suffix.lower() in UNSUPPORTED_LEGACY_EXTS
        and f.name not in SKIP_FILENAMES
    ]
    for f in doc_files:
        logger.warning(
            "Пропускаю %s: старый бинарный .doc, python-docx не читает",
            f.relative_to(ROOT_DIR),
        )
    logger.info("Найдено файлов: %d", len(files))
    
    # Счетчики статистики
    written = skipped = failed = 0
    
    # Обрабатываем каждый файл
    for f in files:
        is_excel = f.suffix.lower() in (".xlsx", ".xls")
        xls = None
        
        try:                                        # ← НАЧАЛО try
            # 1) Планируем ожидаемые выходные файлы
            if is_excel:
                try:
                    # Открываем Excel-файл один раз (чтобы не открывать дважды)
                    xls = pd.ExcelFile(
                        f, engine=xlsx_engine() if f.suffix.lower() == ".xlsx" else XLS_ENGINE
                    )
                    sheet_names = xls.sheet_names
                except Exception as e:
                    logger.error("Excel не открыт: %s: %s", f.relative_to(ROOT_DIR), e)
                    failed += 1
                    continue
                
                # Создаем уникальные имена для листов (на случай коллизий)
                bases = _unique_sheet_bases(sheet_names)
                
                # Планируем выходные пути: (путь_к_md, имя_листа)
                planned = [(output_path_for(f, b), s) for s, b in zip(sheet_names, bases)]
            else:
                # Для txt — один выходной файл
                planned = [(output_path_for(f), None)]
            
            # 2) Проверка актуальности (если все выходы актуальны — пропускаем)
            if all(not is_stale(f, out) for out, _ in planned):
                skipped += 1
                continue
            
            # 3) Конвертация
            logger.info("-> %s", f.relative_to(ROOT_DIR))
            parts = convert(f, xls)
            
            if parts is None:
                failed += 1
                continue
            
            # 4) Запись
            try:
                if is_excel:
                    # Словарь: имя_листа -> путь_к_md
                    name_to_out = {s: out for out, s in planned}
                    expected_paths = set()
                    
                    for sheet_name, content, is_empty in parts:
                        # Пропускаем пустые листы, если включен SKIP_EMPTY_SHEETS
                        if SKIP_EMPTY_SHEETS and is_empty:
                            continue
                        
                        # Получаем путь для этого листа
                        out = name_to_out.get(sheet_name) \
                            or output_path_for(f, _sanitize_sheet_name(sheet_name))
                        
                        # Если AVOID_OVERWRITE и файл уже существует с другим источником — ищем свободное имя
                        if AVOID_OVERWRITE and out.exists() and _frontmatter_filename(out) != f.stem:
                            out = unique_path(out)
                        
                        # Добавляем префикс длинного пути для Windows
                        out_safe = win_long_path(out)
                        out_safe.parent.mkdir(parents=True, exist_ok=True)
                        
                        # Строим frontmatter и записываем файл
                        fm = build_frontmatter(f, sheet=sheet_name, content=content, empty=is_empty)
                        out_safe.write_text(fm + content, encoding="utf-8")
                        
                        expected_paths.add(out.resolve())
                        written += 1
                    
                    # 5) Чистка .md от удалённых/переименованных листов
                    if not AVOID_OVERWRITE:
                        search_dir = f.parent if OUTPUT_ALONGSIDE else OUTPUT_DIR
                        prefix = f.name + "."
                        
                        if search_dir.exists():
                            for old in search_dir.iterdir():
                                if not old.is_file():
                                    continue
                                if old.name == f.name + MD_EXT:
                                    continue
                                if not (old.name.startswith(prefix) and old.name.endswith(MD_EXT)):
                                    continue
                                # Если этот .md не в списке ожидаемых — удаляем
                                if old.resolve() not in expected_paths:
                                    old.unlink()
                                    logger.info("Удалён устаревший %s", old.name)
                    
                    # Предупреждение о legacy-файлах (старый формат: один .md на весь Excel)
                    legacy = f.with_name(f.name + MD_EXT)
                    if legacy.exists():
                        logger.warning("Устаревший legacy %s — удалите вручную (теперь пишутся файлы по листам)", legacy.name)
                
                else:
                    # Для txt — один выходной файл
                    out = planned[0][0]
                    
                    if AVOID_OVERWRITE and out.exists() and _frontmatter_filename(out) != f.stem:
                        out = unique_path(out)
                    
                    out_safe = win_long_path(out)
                    out_safe.parent.mkdir(parents=True, exist_ok=True)
                    
                    content = parts[0][1]
                    fm = build_frontmatter(f, content=content)
                    out_safe.write_text(fm + content, encoding="utf-8")
                    written += 1
            
            except OSError as e:                          # ← ловим только ошибки записи
                logger.error("Ошибка записи %s: %s", f.name, e)
                failed += 1
                continue
        
        finally:                                    # ← КОНЕЦ try
            # Закрываем Excel-файл (важно для Windows, чтобы не блокировать файл)
            if xls is not None:
                xls.close()
    
    # Итоговая статистика
    logger.info(
        "Готово: записано %d .md, пропущено %d (актуальны), ошибок %d",
        written, skipped, failed,
    )


if __name__ == "__main__":
    main()