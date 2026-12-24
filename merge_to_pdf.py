# Склейка Word / Excel / PDF из папки в один PDF с закладками.
#
# Установка (один раз, в командной строке):
#     pip install pywin32 pymupdf
#
# Использование:
#     python merge_to_pdf.py "C:\\...\\2607-БН-РД-СОСП,СОТП" --dry-run   (только показать список)
#     python merge_to_pdf.py "C:\\...\\2607-БН-РД-СОСП,СОТП"             (собрать)
#     python merge_to_pdf.py "C:\\...\\папка" -o "C:\\...\\Том.pdf"
#
# Правила:
#   * Подпапки не обрабатываются.
#   * Пропускаются файлы, в имени которых есть слова из EXCLUDE_WORDS (цвет, Не для печати...).
#   * Если у раздела есть и PDF, и Word/Excel с одинаковым именем, берётся PDF.
#     Word/Excel конвертируются только когда готового PDF нет.
#   * Из Excel берутся только листы 'На печать' (см. PRINT_SHEET_KEYWORDS).
#   * DWG: публикуются все листы (layouts), кроме Model, через AutoCAD (плоттер DWG To PDF).
#   * Если исходник Word/Excel/DWG новее PDF, выводится предупреждение.
#   * Порядок: по числовому префиксу (1-1_, 1-2_, 2-1_ ... тоже поддерживаются). 00.1 < 01 < 02 ... < 06 < 061 (061 = 06.1) < 07.
#     Файлы без префикса идут в конец.
#   * DSD (список публикации AutoCAD): если в папке лежит .dsd, листы из него печатаются через AutoCAD
#     в том порядке, как они перечислены в DSD, одним блоком. Блок ставится в том на место первого
#     (по порядку имён) DWG из этого DSD. Такие DWG отдельно не печатаются.
#     DWG из DSD ищутся в папке по имени файла, пути внутри DSD не важны (DSD можно принести с другого
#     компьютера). DWG, которых в DSD нет, печатаются как обычно (все листы, кроме Model).
#     Настройки печати берутся из самих листов DWG. Отключается ключом --no-dsd.
#   * Перед сборкой можно вручную убрать файлы, не требующие печати: вводятся номера из списка
#     (3 5 7-9). Отключается ключом --no-select.
#   * Если PDF старше исходника, это отмечено прямо в списке и в итоговых замечаниях.
#   * В конце выводятся количество листов в сводном PDF и время сборки.
#   * Открытие PDF после печати из AutoCAD отключается в самом плоттере (галочка
#     «Показать результаты в программе просмотра» в свойствах DWG To PDF.pc3).
#     Скрипт эту галочку не меняет: можно сделать копию плоттера без неё и указать её
#     через --plotter "Имя копии.pc3".
#   * Окно (по умолчанию): список с галочками, порядок файлов меняется кнопками «Вверх/Вниз», у блока DSD
#     можно снять галочки с отдельных листов, у обычного DWG листы подгружаются кнопкой «Загрузить листы».
#     Замечания и ошибки (нет DWG из DSD, PDF старше исходника, пустой файл, не найден Word/Excel/AutoCAD)
#     показываются ДО начала печати. Перед печатью выводится напоминание сохранить открытые документы.
#     При запуске проверяется, нет ли новой версии на GitHub (если репозиторий доступен).
#     Оформление: тёмная и светлая плоская тема (переключатель в окне). Прежняя sv-ttk: ключ --sv-theme.
#     Инструкция для пользователя: кнопка «Инструкция» или F1 (текст в HELP_TEXT).
#     Консольный режим: ключ --cli (или --dry-run).
#   * Перетаскивание: папку проекта (или любой файл из неё) можно бросить прямо в окно. Нужен пакет:
#     pip install tkinterdnd2   (в exe собирать с ключом --collect-all tkinterdnd2). Без него работает
#     только кнопка «Обзор». Папку можно бросить и на значок exe.
#   * Замена листов (кнопка «Заменить листы...»). Исходный том не меняется, результат пишется новой
#     версией: Сводный.pdf -> Сводный_v2.pdf -> Сводный_v3.pdf.
#     Автоматически: при сборке в том записывается невидимая карта листов (какой лист из какого файла
#     и дата файла). Программа находит файлы, изменённые после сборки, пересобирает только их разделы
#     и ставит новые листы на место старых. Для томов, собранных до v7.4 (без карты), разделы берутся
#     по закладкам, а изменёнными считаются файлы новее самого тома.
#     Вручную: номера листов тома (12-14) и любой файл (Word, Excel, DWG, PDF); из нового файла можно
#     взять только часть листов. Закладки и карта листов сдвигаются сами.
# * Цветная СО (книга-шаблон СО: листы «Ввод данных», «Штампы» с кнопкой «Сформировать листы», «На печать»).
# Если в папке есть цветная СО (в имени «цвет») и нет нецветной (или PDF с тем же именем), в том берётся
# цветная, но в PDF она уходит нецветной. Файл на диске не меняется и новый в папке не создаётся:
# книга открывается только для чтения, на листе «Ввод данных» красные строки удаляются, у жёлтых и
# зелёных снимается заливка, затем запускается макрос кнопки «Сформировать листы» и выгружается «На печать».
# Имя файла в штампе при этом без слова «цвет» (книга на время печати сохраняется во временную папку).
# Пара ищется без учёта даты и версии в имени (СО_11122026, СО_цвет_14122026, 2026.12.14 и т.п.).
# Если слова «цвет» в имени нет, но на «Ввод данных» есть цветные строки, они тоже снимаются.
# Отключается галочкой «Цветную СО печатать нецветной» в окне или ключом --no-decolor.
# Проверка СО без записи: merge_to_pdf.py --probe-so "путь\к\СО цвет.xls"
# Кнопка «Сформировать листы» ActiveX нажимается программно (лист «Штампы» делается активным).
# Запасной вариант: свой макрос ключом --so-macro ИмяМакроса
# * Замена листов: если файл раздела переименован (другая дата или версия в имени, с «цвет» или без),
# он находится по имени без даты и считается изменённым. Если файла нет совсем, двойной щелчок по
# строке «нет файла» открывает выбор файла вручную.
# Нужен установленный MS Office и AutoCAD (для DWG).
# * Цветной ВОР (Word, в имени «ВОР»): пометки маркером (или заливкой ячеек) в таблицах. Правила как для СО:
# красные строки удаляются, с жёлтых и зелёных пометка снимается, п/п не перенумеровываются. Только на время
# печати, файл не меняется. Та же галочка и ключ --no-decolor.
import argparse
import base64
import json
import os
import re
import shutil
import sys
import tempfile
import time
import traceback
from pathlib import Path

import pywintypes
import win32com.client
try:
    import pymupdf as fitz  # PyMuPDF (новое имя модуля)
except ImportError:
    import fitz  # PyMuPDF (старое имя)

WORD_EXT = {".doc", ".docx", ".rtf"}
EXCEL_EXT = {".xls", ".xlsx", ".xlsm"}
DWG_EXT = {".dwg"}
PDF_EXT = {".pdf"}
ALL_EXT = WORD_EXT | EXCEL_EXT | DWG_EXT | PDF_EXT

VERSION = "7.10"

# Встроенная инструкция (кнопка «Инструкция», F1).
# ПРИ ЛЮБОМ ИЗМЕНЕНИИ, ЗАМЕТНОМ ПОЛЬЗОВАТЕЛЮ, ПРАВИТЬ ЭТОТ ТЕКСТ И РАЗДЕЛ «ЧТО НОВОГО».
HELP_TEXT = """# Что делает программа
Собирает файлы из одной папки (Word, Excel, DWG, PDF) в один PDF с закладками. Нужны установленные MS Office и AutoCAD (для DWG).

# Быстрый старт
1. Сохраните и лучше закройте документы из папки тома.
2. Нажмите «Обзор...» или перетащите папку (или файл из неё) в окно.
3. Проверьте список и блок «Замечания до печати».
4. При необходимости уберите лишние файлы и поменяйте порядок.
5. Нажмите «Собрать PDF». «Показать файл» откроет папку с результатом.

# Какие файлы берутся
- Подпапки не обрабатываются.
- Пропускаются файлы со словами «цвет», «не для печати», «сводный», «архив», «.bak» в имени (про цветные СО и ВОР см. ниже).
- Если есть и PDF, и исходник с одинаковым именем, берётся готовый PDF. Если исходник новее, будет предупреждение.
- Из Excel печатаются листы «На печать». Если такого листа нет, печатается вся книга.
- Порядок по номеру в начале имени: 00.1, 01, 02, ... 06, 061 (это 06.1), 07. Подходит и 1-1_, 1-2_, 2-1_. Файлы без номера идут в конец.

# Список файлов
- Двойной щелчок или пробел: включить или выключить файл.
- «Вверх» и «Вниз»: поменять порядок.
- «Обновить список»: перечитать папку. Ручной порядок и галочки при этом сбрасываются.
- «Имя файла»: имя итогового PDF. Существующий файл не перезаписывается, появится _v2, _v3 и т. д.
- «Отмена»: остановит сборку после текущего файла.

# Цветные СО и ВОР
Галочка «Цветные СО и ВОР печатать нецветными». Исходные файлы не меняются, цвет снимается только в PDF.
Правила: красные строки удаляются, у жёлтых остаётся новое количество, зелёные остаются, цвет снимается. Номера п/п не меняются.
- СО: книга-шаблон Excel с листами «Ввод данных», «Штампы», «На печать». Цвет берётся с листа «Ввод данных», листы формируются заново макросом, поэтому макросы должны быть разрешены. Во всех остальных файлах Word и Excel макросы при сборке отключены.
- ВОР: Word-файл со словом «ВОР» в имени, цвет маркером или заливкой ячеек таблицы.
- Цветной файл (со словом «цвет») берётся, только если рядом нет нецветного или PDF с тем же именем (дата и версия не важны).
- Готовый PDF печатается как есть: цвет из него не убирается.

# DWG и DSD
- Без DSD печатаются все листы DWG, кроме Model.
- Если в папке есть файл .dsd, листы из него печатаются одним блоком в порядке DSD. Галочка «Использовать DSD» это отключает.
- Отдельные листы можно выключить: у блока DSD раскройте строку, у обычного DWG сначала нажмите «Загрузить листы DWG».
- «Плоттер»: по умолчанию DWG To PDF.pc3. Чтобы PDF не открывались после печати, отключите это в свойствах плоттера.

# Замена листов в готовом томе
Кнопка «Заменить листы...». Старый том не меняется, результат сохраняется новой версией.
- Автоматически: «Найти изменения», отметьте разделы, «Заменить отмеченные». Если пишет «нет файла», дважды щёлкните по строке и укажите файл (для DWG и DSD так нельзя).
- Вручную: укажите листы тома (например, 12-14), новый файл и, если нужно, какие листы из него взять.
- Том можно хранить не в папке с исходниками (например, папкой выше). Программа ищет исходники в папке из главного окна, рядом с томом и в подпапках; если ошиблась или не нашла, укажите её в поле «Папка с исходниками».
- Новая версия тома сохраняется рядом со старым томом.
- Новый раздел так не добавить: соберите том заново.

# Если что-то не так
- Красные сообщения в замечаниях: ошибки, исправьте их до печати.
- Подробности хода работы смотрите в блоке «Журнал».
- Долгая пауза во время сборки: проверьте, не открыто ли окно с вопросом в Word, Excel или AutoCAD.

# Что нового
7.10: безопасность. Макросы в файлах Word и Excel при сборке отключены (кроме цветной СО, ей они нужны); в PDF больше не записывается полный путь к папке с исходниками.
7.9: проверочный выпуск для проверки сообщения об обновлении, в работе программы изменений нет.
7.8: замена листов работает, когда том лежит вне папки с исходниками.
7.7: встроенная инструкция; облегчённое оформление окна (чтобы не зависало при изменении размера).
7.6: цветной ВОР печатается нецветным.
"""


def apply_flat_theme(root, ttk, dark: bool):
    """Плоская тема без картинок: перерисовывается намного быстрее sv-ttk при растягивании окна."""
    bg, fg, field, btn, hover, off, border = (
        ("#1c1c1c", "#f0f0f0", "#232323", "#2f2f2f", "#3d3d3d", "#777777", "#444444") if dark else
        ("#f5f5f5", "#1c1c1c", "#ffffff", "#e8e8e8", "#dcdcdc", "#9a9a9a", "#c4c4c4"))
    accent, on_accent = ("#57c8ff", "#000000") if dark else ("#0b5cad", "#ffffff")
    st = ttk.Style(root)
    st.theme_use("clam")
    st.configure(".", background=bg, foreground=fg, fieldbackground=field, bordercolor=border,
                 lightcolor=bg, darkcolor=bg, troughcolor=field, insertcolor=fg, focuscolor=accent)
    st.map(".", foreground=[("disabled", off)])
    st.configure("TButton", background=btn, padding=(10, 4))
    st.map("TButton", background=[("disabled", bg), ("active", hover)])
    st.configure("Accent.TButton", background=accent, foreground=on_accent)
    st.map("Accent.TButton", background=[("disabled", btn), ("active", accent)],
           foreground=[("disabled", off)])
    st.configure("TCheckbutton", indicatorbackground=field, indicatorforeground=fg)
    st.map("TCheckbutton", background=[("active", bg)])
    st.map("TEntry", fieldbackground=[("disabled", bg)])
    st.configure("Treeview", background=field, fieldbackground=field, foreground=fg)
    st.map("Treeview", background=[("selected", accent)], foreground=[("selected", on_accent)])
    st.configure("Treeview.Heading", background=btn)
    st.map("Treeview.Heading", background=[("active", hover)])
    st.configure("TNotebook.Tab", background=btn, padding=(12, 4))
    st.map("TNotebook.Tab", background=[("selected", field)])
    st.configure("TScrollbar", background=btn, arrowcolor=fg)
    st.configure("TProgressbar", background=accent)
    root.configure(bg=bg)
    root.option_add("*Toplevel.background", bg)
# Откуда узнавать о новой версии (последний релиз). Если репозиторий приватный, без токена ответа не будет
# и проверка тихо пропускается. Токен можно задать переменной окружения MERGE_TO_PDF_TOKEN.
UPDATE_API = "https://api.github.com/repos/db441304/merge-to-pdf/releases/latest"

# Плоттер для публикации DWG в PDF
PLOTTER = "DWG To PDF.pc3"

# Файлы с этими словами в имени пропускаются (без учёта регистра)
EXCLUDE_WORDS = ["цвет", "не для печати", "сводный", "архив", ".bak"]

# Из книг Excel выгружаются только листы, в имени которых есть эти слова
# (без учёта регистра). Остальные листы (Инструкция, Ввод данных, Штампы) пропускаются.
PRINT_SHEET_KEYWORDS = ["на печать"]


def sort_key(f: Path):
    """00.1 -> (0,1); 06 -> (6,0); 061 -> (6,1); без префикса -> в конец."""
    # Префикс вида 1-1_, 1-2_, 2-10_ -> (1,1), (1,2), (2,10)
    m2 = re.match(r"(\d{1,3})-(\d{1,3})(?=[_\s.\-]|$)", f.name)
    if m2:
        return (int(m2.group(1)), int(m2.group(2)), f.name.lower())
    m = re.match(r"(\d{1,3})(?:\.(\d{1,2})(?!\d))?", f.name)
    if not m:
        return (9999, 0, f.name.lower())
    g1, g2 = m.groups()
    if len(g1) == 3:
        major, minor = int(g1[:2]), int(g1[2:])
    else:
        major, minor = int(g1), int(g2) if g2 else 0
    return (major, minor, f.name.lower())


def is_excluded(f: Path) -> bool:
    name = f.name.lower()
    return f.name.startswith("~$") or any(w in name for w in EXCLUDE_WORDS)


PROBLEMS = []  # все замечания и ошибки за запуск, выводятся в конце
LOG = print  # куда писать сообщения: консоль или окно (подменяется в GUI)


def warn(msg: str):
    """Пишет замечание сразу и запоминает для итоговой сводки."""
    LOG(msg)
    PROBLEMS.append(msg.strip())


def print_problems():
    if PROBLEMS:
        print("\n=== ЗАМЕЧАНИЯ И ОШИБКИ ===")
        for m in PROBLEMS:
            print(" - " + m)


def is_prev_output(f: Path, base: str) -> bool:
    """Прошлые версии итогового файла (Имя.pdf, Имя_v2.pdf ...) в сборку не берём."""
    if not base:
        return False
    st = f.stem.lower()
    return st == base or re.fullmatch(re.escape(base) + r"_v\d+", st) is not None


def unique_output(path: Path) -> Path:
    """Если файл уже есть, не перезаписываем, а делаем Имя_v2.pdf, Имя_v3.pdf ..."""
    if not path.exists():
        return path
    n = 2
    while True:
        cand = path.with_name(f"{path.stem}_v{n}{path.suffix}")
        if not cand.exists():
            return cand
        n += 1


def ask_output_name(folder: Path, default_base: str = "Сводный") -> Path:
    raw = input(f'Имя итогового файла (Enter = "{default_base}"): ').strip().strip('"')
    if not raw:
        raw = default_base
    raw = re.sub(r'[<>:"/\\|?*]', "_", raw)
    if not raw.lower().endswith(".pdf"):
        raw += ".pdf"
    return folder / raw


class SafeTempDir:
    """Временная папка, которая не падает при очистке, если файл занят
    (например, открыт в Acrobat). Занятые файлы просто остаются во Temp."""

    def __enter__(self):
        self.path = Path(tempfile.mkdtemp(prefix="merge_pdf_"))
        return self.path

    def __exit__(self, *exc):
        shutil.rmtree(self.path, ignore_errors=True)
        return False


def pause():
    if "--no-pause" in sys.argv:
        return
    try:
        input("\nНажмите Enter для выхода...")
    except EOFError:
        pass


# ---------------------------------------------------------------------------
# Цветная СО -> нецветная. Только на время печати: исходный файл не меняется и новый в папке не
# создаётся. Цвет стоит на листе «Ввод данных»; лист «На печать» собирает макрос кнопки
# «Сформировать листы» (лист «Штампы»), поэтому после снятия цвета макрос запускается заново.
# Правила цветов те же, что в программе синхронизации СО и ВОР.
# ---------------------------------------------------------------------------

DECOLOR = True  # галочка в окне, ключ --no-decolor
SO_CAPTION = "Наименование и техническая характеристика"
SO_FORMATS = {".xls": 56, ".xlsx": 51, ".xlsm": 52}  # xlExcel8, xlOpenXMLWorkbook, ...MacroEnabled
SO_MACRO = ""  # имя макроса вручную (ключ --so-macro); пусто = искать по кнопке «Сформировать листы»

# Даты в именах файлов меняются вручную при каждой корректировке: 11122026, 2026.12.14, 14.12.2026
DATE_PATTERNS = [
    r"(?<!\d)\d{4}[.\-_]\d{2}[.\-_]\d{2}(?!\d)",
    r"(?<!\d)\d{2}[.\-_]\d{2}[.\-_]\d{4}(?!\d)",
    r"(?<!\d)\d{8}(?!\d)",
]


def pair_key_str(s: str) -> str:
    """Имя без даты, версии (_v2) и слова «цвет»: по нему цветная СО находит свою нецветную пару,
    а том находит файл, у которого поменялась дата в имени."""
    s = s.lower().replace("ё", "е")
    for p in DATE_PATTERNS:
        s = re.sub(p, " ", s)
    s = re.sub(r"цвет[а-яё]*", " ", s)
    s = re.sub(r"[\s_.\-]+v\d+\s*$", " ", s)
    return re.sub(r"[\s_.\-]+", " ", s).strip()


def pair_key(f: Path) -> str:
    return pair_key_str(f.stem)


def title_key(title: str) -> str:
    """Название раздела тома без даты: 'СО_11122026' и 'СО_14122026' считаются одним разделом."""
    return pair_key_str(title)


def _family(ext: str):
    ext = ext.lower()
    for fam in (WORD_EXT, EXCEL_EXT, DWG_EXT, PDF_EXT):
        if ext in fam:
            return fam
    return {ext}


def find_renamed(folder: Path, name: str, taken=()):
    """Файл с тем же именем, но другой датой или версией (СО_11122026 -> СО_14122026), с «цвет» или без.
    Нужен, когда том помнит старое имя, а при корректировке дату в имени поменяли. Берётся самый новый.
    taken: имена файлов, которые уже принадлежат другим разделам."""
    old = Path(name)
    key = pair_key(old)
    if not key:
        return None
    fam = _family(old.suffix)
    others = [w for w in EXCLUDE_WORDS if w != "цвет"]
    found = []
    try:
        for f in folder.iterdir():
            low = f.name.lower()
            if (not f.is_file() or f.name.startswith("~$") or low == name.lower() or low in taken
                    or f.suffix.lower() not in fam or any(w in low for w in others)):
                continue
            if "цвет" in low and not (fam is EXCEL_EXT or (fam is WORD_EXT and is_vor(low))):
                continue  # цветные СО и ВОР нужны (печатаются нецветными), прочее цветное в том не идёт
            if pair_key(f) == key:
                found.append(f)
    except OSError:
        return None
    return max(found, key=lambda f: ("цвет" not in f.name.lower(), file_mtime(f))) if found else None


def decolor_name(f: Path) -> str:
    """'СО_11122026 цвет.xls' -> 'СО_11122026.xls' (слово «цвет» с разделителем перед ним убирается)."""
    new = re.sub(r"[\s_\-]*цвет[а-яё]*", "", f.stem, count=1, flags=re.I).strip(" _-.")
    return (new or f.stem) + f.suffix


def classify_color(rgb):
    r, g, b = rgb
    if r >= 200 and g <= 80 and b <= 80:
        return "deleted"  # красный: удалено
    if r >= 220 and g >= 220 and b <= 100:
        return "qty"  # жёлтый: изменено количество
    if g >= 140 and g - r >= 25 and g - b >= 60:
        return "new"  # зелёный: новая позиция
    # светлые и приглушённые оттенки (розовый, светло-жёлтый, светло-зелёный) определяем по тону
    if max(rgb) - min(rgb) < 25:
        return None  # белый, серый, чёрный
    import colorsys
    h, sat, val = colorsys.rgb_to_hsv(r / 255, g / 255, b / 255)
    h *= 360
    if sat < 0.12 or val < 0.5:
        return None
    if h <= 15 or h >= 345:
        return "deleted"
    if 40 <= h <= 70:
        return "qty"
    if 80 <= h <= 160:
        return "new"
    return None


def _rgb(color):
    bgr = int(color)
    return (bgr & 255, (bgr >> 8) & 255, (bgr >> 16) & 255)


def _clean(t: str) -> str:
    t = t.replace("\x0b", " ").replace("\x0c", " ").replace("\r", " ").replace("\xa0", " ")
    return re.sub(r"[\x00-\x08\x0e-\x1f]", "", t)


def _cell_state(cell):
    """'deleted' / 'qty' / 'new' / None по заливке ячейки (в том числе от условного форматирования)."""
    rgb = _rgb(cell.Interior.Color)
    st = classify_color(rgb)
    if st is None and rgb != (255, 255, 255):
        try:
            st = classify_color(_rgb(cell.DisplayFormat.Interior.Color))
        except Exception:
            pass
    return st


def decolor_sheet(ws, apply: bool = True):
    """Таблица СО на листе «Ввод данных»: красные строки удаляются, у жёлтых и зелёных снимается заливка.
    apply=False: только посчитать. Возвращает (красных, жёлтых и зелёных) или None, если таблицы нет."""
    hit = ws.UsedRange.Find(SO_CAPTION)
    if hit is None:
        return None
    col_name, col_qty, col_unit = hit.Column, None, None
    for c in range(1, 15):
        h = str(ws.Cells(hit.Row, c).Value or "").strip()
        if h.startswith("Наименование"):
            col_name = c
        elif h.startswith("Коли"):
            col_qty = c
        elif h.startswith("Единица"):
            col_unit = c
    used = ws.UsedRange
    first_col = used.Column
    last_col = first_col + used.Columns.Count - 1
    last_row = used.Row + used.Rows.Count - 1
    todel, toclear = [], []
    for r in range(hit.Row + 2, last_row + 1):
        if str(ws.Cells(r, first_col).Value or "").strip().lower() == "end":
            break  # метка конца таблицы
        # смотрим все ячейки строки: цвет может стоять только на «Количество», «Единица», «Поз.» и т.д.;
        # строки без количества (описания ОКЛ, заголовки разделов) тоже обрабатываются
        states = {_cell_state(ws.Cells(r, c)) for c in range(first_col, last_col + 1)}
        states.discard(None)
        if not states:
            continue
        has_text = bool(_clean(str(ws.Cells(r, col_name).Value or "")).strip())
        if "deleted" in states and has_text:
            todel.append(r)  # красная строка с текстом удаляется
        else:
            toclear.append(r)  # жёлтая, зелёная (и красная пустая) только теряют заливку
    if apply and (todel or toclear):
        if ws.ProtectContents:
            raise RuntimeError(f"лист '{ws.Name}' защищён, цвет снять не удаётся")
        for r in toclear:
            ws.Range(ws.Cells(r, first_col), ws.Cells(r, last_col)).Interior.ColorIndex = -4142  # xlColorIndexNone: без заливки
        for r in reversed(todel):  # снизу вверх, чтобы номера строк не съезжали
            ws.Rows(r).Delete()
    return len(todel), len(toclear)


def fill_stats(ws):
    """{(r, g, b): число ячеек} по таблице СО на листе (для проверки реальных оттенков)."""
    hit = ws.UsedRange.Find(SO_CAPTION)
    if hit is None:
        return None
    used = ws.UsedRange
    first_col = used.Column
    last_col = first_col + used.Columns.Count - 1
    last_row = used.Row + used.Rows.Count - 1
    stats = {}
    for r in range(hit.Row + 2, last_row + 1):
        for c in range(first_col, last_col + 1):
            rgb = _rgb(ws.Cells(r, c).Interior.Color)
            if rgb != (255, 255, 255):
                stats[rgb] = stats.get(rgb, 0) + 1
    return stats


def _sheets(wb):
    return [wb.Worksheets(i) for i in range(1, wb.Worksheets.Count + 1)]


def so_input_sheet(wb):
    for ws in _sheets(wb):
        if "ввод данных" in ws.Name.lower():
            return ws
    return None


def so_macro_name(wb):
    """Макрос кнопки «Сформировать листы» (лист «Штампы») без имени книги, или None.
    Находится только у обычной кнопки (форм-контроль). У кнопки ActiveX имени макроса нет, тогда нужен --so-macro."""
    if SO_MACRO:
        return SO_MACRO
    sheets = sorted(_sheets(wb), key=lambda ws: "штамп" not in ws.Name.lower())  # сначала «Штампы»
    candidates = []
    for ws in sheets:
        try:
            shapes = list(ws.Shapes)
        except Exception:
            continue
        for sh in shapes:
            try:
                macro = str(sh.OnAction or "")
            except Exception:
                continue
            if not macro:
                continue
            caption = ""
            for getter in (lambda: sh.TextFrame2.TextRange.Text, lambda: sh.DrawingObject.Caption):
                try:
                    caption = str(getter() or "")
                except Exception:
                    caption = ""
                if caption:
                    break
            name = macro.split("!")[-1].strip("'")
            if "сформировать" in caption.lower():
                return name
            if "штамп" in ws.Name.lower():
                candidates.append(name)
    return candidates[0] if len(candidates) == 1 else None


def so_find_button(wb):
    """Кнопка ActiveX «Сформировать листы» (обычно на листе «Штампы»): (лист, объект) или None.
    У такой кнопки нет имени макроса: её обработчик Click живёт внутри листа, поэтому кнопку нажимают."""
    sheets = sorted(_sheets(wb), key=lambda ws: ws.Name.strip().lower() != "штампы")
    for ws in sheets:
        try:
            objs = list(ws.OLEObjects())
        except Exception:
            continue
        for ob in objs:
            try:
                caption = str(ob.Object.Caption or "")
            except Exception:
                continue
            if "сформировать" in caption.lower():
                return ws, ob
    return None


def so_activate(wb):
    """Лист «Штампы» делаем активным: макросы СО рассчитаны на нажатие кнопки с этого листа."""
    for ws in _sheets(wb):
        if ws.Name.strip().lower() == "штампы":
            try:
                ws.Activate()
            except Exception:
                pass
            return


def so_press(button):
    ws, ob = button
    ws.Activate()
    try:
        ws.Range("A1").Select()
    except Exception:
        pass
    ob.Object.Value = True  # для CommandButton это нажатие: срабатывает его Click


MACROS_ON = 1   # msoAutomationSecurityLow
MACROS_OFF = 3  # msoAutomationSecurityForceDisable


def office_open(app, coll: str, src: Path, macros: bool = False):
    """Открывает документ Office только для чтения (coll: "Workbooks" или "Documents").
    По умолчанию Office при открытии из программы разрешает все макросы, поэтому запрет ставится явно
    перед каждым открытием. Если его не удалось поставить, файл не открывается (исключение)."""
    app.AutomationSecurity = MACROS_ON if macros else MACROS_OFF
    try:
        return getattr(app, coll).Open(str(src), ReadOnly=True)
    finally:
        if macros:
            app.AutomationSecurity = MACROS_OFF


def so_book_to_pdfs(app, src: Path, tmp: Path, mode: int):
    """СО-шаблон с цветом: нецветная версия только на время печати. Возвращает список PDF или None
    (цвета нет или перевод невозможен: тогда печатается как обычно). mode 1: цвет в имени не указан,
    mode 2: СО заведомо цветная (слово «цвет» в имени)."""

    # Сначала без макросов: та ли это книга и есть ли что переводить. Макросы разрешаются только после этого.
    wb = office_open(app, "Workbooks", src)
    try:
        ws = so_input_sheet(wb)
        res = decolor_sheet(ws, apply=False) if ws is not None else None
    finally:
        wb.Close(False)
    if not res or not (res[0] or res[1]):
        if mode == 2:
            why = "нет листа «Ввод данных»" if ws is None else "цветных строк на «Ввод данных» не найдено"
            warn(f" ВНИМАНИЕ: {src.name}: {why}, цвет не снят, печатаю как есть")
        return None
    wb = office_open(app, "Workbooks", src, macros=True)
    try:
        ws_in = so_input_sheet(wb)
        if ws_in is None:
            if mode == 2:
                warn(f" ВНИМАНИЕ: {src.name}: нет листа «Ввод данных», цвет не снят, печатаю как есть")
            return None
        macro = so_macro_name(wb)
        button = None if macro else so_find_button(wb)
        if not macro and button is None:
            warn(f" ВНИМАНИЕ: {src.name}: не нашёл кнопку «Сформировать листы» (макрос или ActiveX) на листе "
                 f"«Штампы», цвет не снят, печатаю как есть. Проверка: --probe-so")
            return None
        if "цвет" in src.name.lower():  # имя файла попадает в штамп: на время печати без слова «цвет»
            wb.SaveAs(str(tmp / decolor_name(src)), FileFormat=SO_FORMATS.get(src.suffix.lower(), 56))
        res = decolor_sheet(ws_in)
        if not res or not (res[0] or res[1]):
            if mode == 2:
                warn(f" ВНИМАНИЕ: {src.name}: цветных строк на «Ввод данных» не найдено, печатаю как есть")
            return None
        LOG(f" {src.name}: цветная СО переведена в нецветную "
            f"(удалено красных строк: {res[0]}, снята заливка: {res[1]}), "
            f"{'запускаю макрос «' + macro + '»' if macro else 'нажимаю кнопку «Сформировать листы»'}")
        try:
            if macro:
                so_activate(wb)
                app.Run(f"'{wb.Name}'!{macro}")
            else:
                so_press(button)
        except Exception as e:
            raise RuntimeError(f"не удалось выполнить формирование листов "
                               f"({'макрос «' + macro + '»' if macro else 'кнопка ActiveX'}; "
                               f"разрешены ли макросы? окно ошибки VBA?): {e}")
        targets = [ws for ws in _sheets(wb) if any(k in ws.Name.lower() for k in PRINT_SHEET_KEYWORDS)]
        if not targets:
            raise RuntimeError("после макроса нет листа «На печать»")
        result = []
        for n, ws in enumerate(targets, 1):
            dst = tmp / f"{src.stem}__{n}.pdf"
            ws.ExportAsFixedFormat(0, str(dst))
            result.append(dst)
        return result
    finally:
        try:
            wb.Close(False)  # без сохранения
        except Exception:
            pass


# --- Цветной ВОР (Word) ------------------------------------------------------

WD_RED_MARKS = {6, 13}       # wdRed, wdDarkRed
WD_MIXED = 9999999           # wdUndefined: в диапазоне разное выделение
WD_NO_COLOR = -16777216      # wdColorAutomatic


def is_vor(name: str) -> bool:
    return re.search(r"(?<![а-яё])вор(?![а-яё])", name.lower()) is not None


def _word_marks(cell):
    """(есть_пометка, есть_красная, есть_заливка) для ячейки таблицы Word."""
    rng = cell.Range
    hl = rng.HighlightColorIndex
    marked, red = hl != 0, hl in WD_RED_MARKS
    if hl == WD_MIXED:  # выделена только часть текста: ищем красное по словам
        red = any(w.HighlightColorIndex in WD_RED_MARKS for w in rng.Words)
    shaded = False
    color = int(cell.Shading.BackgroundPatternColor)
    if 0 <= color <= 0xFFFFFF:
        state = classify_color(_rgb(color))  # серые и белые заливки не трогаем
        if state:
            marked = shaded = True
            red = red or state == "deleted"
    return marked, red, shaded


def decolor_doc(doc):
    """Красные строки таблиц удаляются, с остальных помеченных снимается цвет.
    Возвращает (удалено строк, очищено строк)."""
    deleted = cleared = 0
    doc.TrackRevisions = False  # иначе удаление строк останется в PDF как исправление
    for t in range(doc.Tables.Count, 0, -1):
        table = doc.Tables(t)
        rows = {}  # через Range.Cells: Rows(i) не работает при объединённых ячейках
        for cell in table.Range.Cells:
            rows.setdefault(cell.RowIndex, []).append(cell)
        todel = []
        for r, cells in rows.items():
            marks = [_word_marks(c) for c in cells]
            if not any(m[0] for m in marks):
                continue
            has_text = any(_clean(c.Range.Text).strip() for c in cells)
            if has_text and any(m[1] for m in marks):
                todel.append(cells[0])
                continue
            cleared += 1
            for c, m in zip(cells, marks):
                if m[2]:
                    c.Shading.BackgroundPatternColor = WD_NO_COLOR
        table.Range.HighlightColorIndex = 0  # вся таблица без маркера (и знаки конца строк)
        for cell in reversed(todel):  # снизу вверх
            cell.Delete(2)  # wdDeleteCellsEntireRow
            deleted += 1
    return deleted, cleared


def excel_to_pdfs(app, src: Path, tmp: Path, decolor: int = 0):
    """Excel -> PDF. decolor: 0 как есть; 1 перевести, если на «Ввод данных» есть цвет; 2 СО заведомо цветная."""
    if decolor:
        res = so_book_to_pdfs(app, src, tmp, decolor)
        if res is not None:
            return res
    return excel_to_pdfs_plain(app, src, tmp)


def probe_so(path_str):
    """Проверка СО без записи: листы, цветные строки на «Ввод данных», макрос кнопки."""
    import win32com.client
    src = Path(str(path_str).strip('"')).resolve()
    co = com_init()
    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    try:
        try:
            app.AutomationSecurity = 1
        except Exception:
            pass
        wb = app.Workbooks.Open(str(src), ReadOnly=True)
        try:
            print("Листы: " + "; ".join(ws.Name for ws in _sheets(wb)))
            ws = so_input_sheet(wb)
            if ws is None:
                print("Лист «Ввод данных»: не найден")
            else:
                res = decolor_sheet(ws, apply=False)
                if res is None:
                    print(f"Лист «{ws.Name}»: таблица СО не найдена")
                else:
                    print(f"Лист «{ws.Name}»: красных строк {res[0]}, жёлтых и зелёных {res[1]}")
                    names = {"deleted": "красный", "qty": "жёлтый", "new": "зелёный", None: "не распознан"}
                    for rgb, n in sorted((fill_stats(ws) or {}).items(), key=lambda kv: -kv[1]):
                        print(f"  заливка #{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}: ячеек {n}, класс: {names[classify_color(rgb)]}")
            for sheet in _sheets(wb):
                try:
                    shapes = list(sheet.Shapes)
                except Exception:
                    shapes = []
                for sh in shapes:
                    info = []
                    for label, getter in (("тип", lambda: sh.Type), ("OnAction", lambda: sh.OnAction),
                                          ("текст", lambda: sh.TextFrame2.TextRange.Text),
                                          ("подпись", lambda: sh.DrawingObject.Caption),
                                          ("ActiveX", lambda: sh.OLEFormat.ProgID)):
                        try:
                            v = getter()
                            if v not in (None, ""):
                                info.append(f"{label}={v}")
                        except Exception:
                            pass
                    print(f"  [{sheet.Name}] {sh.Name}: " + ", ".join(info))
            for sheet in _sheets(wb):
                try:
                    for ob in sheet.OLEObjects():
                        try:
                            cap = ob.Object.Caption
                        except Exception:
                            cap = ""
                        if cap:
                            print(f"  [{sheet.Name}] ActiveX {ob.Name} (код листа {sheet.CodeName}): подпись «{cap}»")
                except Exception:
                    pass
            print("Макрос кнопки (обычная кнопка): " + (so_macro_name(wb) or "нет"))
            btn = so_find_button(wb)
            print("Кнопка ActiveX «Сформировать листы»: " +
                  (f"{btn[1].Name} на листе «{btn[0].Name}»" if btn else "НЕ НАЙДЕНА"))
            print("Имя в штампе без «цвет»: " + decolor_name(src))
        finally:
            wb.Close(False)
    finally:
        app.Quit()
        com_uninit(co)


def colored_so_items(files, result, out, base):
    """Цветные СО (Excel) и ВОР (Word) с «цвет» в имени, у которых нет нецветной пары в папке (того же типа
    или PDF с тем же именем, дата и версия не важны). Они идут в том, а цвет снимается при печати."""
    others = [w for w in EXCLUDE_WORDS if w != "цвет"]
    items = []
    for label, family in (("СО", EXCEL_EXT), ("ВОР", WORD_EXT)):
        have = {pair_key(it.path) for it in result
                if it.sheets is None and not it.is_dsd and it.path.suffix.lower() in (family | PDF_EXT)}
        groups = {}
        for f in files:
            name = f.name.lower()
            if (f.suffix.lower() not in family or f.name.startswith("~$") or "цвет" not in name
                    or (family is WORD_EXT and not is_vor(name))
                    or any(w in name for w in others) or f.resolve() == out or is_prev_output(f, base)):
                continue
            k = pair_key(f)
            if k not in have:
                groups.setdefault(k, []).append(f)
        for fs in groups.values():
            fs.sort(key=file_mtime, reverse=True)
            items.append(Item(fs[0], True, decolor=True))
            for old in fs[1:]:
                warn(f"ВНИМАНИЕ: цветных {label} с одним именем несколько: взята самая новая {fs[0].name}, "
                     f"{old.name} пропущена")
    return items


class Item:
    """Элемент сборки: обычный файл или блок листов по DSD (sheets = [(Path DWG, имя листа), ...])."""
    __slots__ = ("path", "conv", "stale", "sheets", "key", "enabled", "skip", "decolor")

    def __init__(self, path, conv, stale=None, sheets=None, key=None, decolor=False):
        self.path = path
        self.conv = conv
        self.stale = stale
        self.sheets = sheets
        self.key = key if key is not None else sort_key(path)
        self.enabled = True  # False = не печатать
        self.skip = set()    # номера листов в sheets, которые не печатать
        self.decolor = decolor  # цветная СО: в PDF уходит нецветной

    @property
    def is_dsd(self):
        return self.path.suffix.lower() == ".dsd"

    def active_sheets(self):
        if self.sheets is None:
            return None
        return [sh for i, sh in enumerate(self.sheets) if i not in self.skip]


def read_dsd(path: Path):
    """Читает DSD. Возвращает ([(имя_DWG_без_пути, лист), ...] в порядке DSD, есть_ли_Setup)."""
    raw = path.read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = raw.decode("utf-16")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp1251", errors="replace")
    sheets, cur = [], None
    for line in text.splitlines():
        if line.startswith("["):
            cur = {} if line.startswith("[DWF6Sheet:") else None
            if cur is not None:
                sheets.append(cur)
        elif cur is not None and "=" in line:
            k, v = line.split("=", 1)
            cur[k.strip()] = v
    result, has_setup = [], False
    for sh in sheets:
        if "DWG" in sh and "Layout" in sh:
            result.append((re.split(r"[\\/]", sh["DWG"])[-1], sh["Layout"]))
            if sh.get("Setup", "").strip():
                has_setup = True
    return result, has_setup


def collect(folder: Path, out: Path, base: str = "", use_dsd: bool = True):
    """Возвращает список Item в нужном порядке."""
    files = [f for f in folder.iterdir() if f.is_file()]

    # --- блоки по DSD ---
    dsd_items, covered_stems = [], set()
    if use_dsd:
        dwg_by_name = {f.name.lower(): f for f in files if f.suffix.lower() in DWG_EXT}
        dsd_files = [f for f in files if f.suffix.lower() == ".dsd" and not f.name.startswith("~$")]
        for dsd in sorted(dsd_files, key=lambda f: f.name.lower()):
            try:
                raw_sheets, has_setup = read_dsd(dsd)
            except Exception as e:
                warn(f"ОШИБКА: не удалось прочитать {dsd.name}: {e}")
                continue
            sheets, missing = [], {}
            for dwg_name, layout in raw_sheets:
                dwg = dwg_by_name.get(dwg_name.lower())
                if dwg is None:
                    missing[dwg_name] = missing.get(dwg_name, 0) + 1
                else:
                    sheets.append((dwg, layout))
            for name, n in missing.items():
                warn(f"ОШИБКА: {dsd.name} ссылается на {name} (листов: {n}), такого файла в папке нет, эти листы не будут напечатаны")
            if has_setup:
                warn(f"ВНИМАНИЕ: в {dsd.name} заданы настройки листов (Setup), они не применяются: печать по настройкам листа в самом DWG")
            if not sheets:
                warn(f"ОШИБКА: {dsd.name}: ни один DWG из списка не найден в папке, DSD не используется")
                continue
            key = min(sort_key(p) for p in {p for p, _ in sheets})
            dsd_items.append(Item(dsd, False, sheets=sheets, key=key))
            covered_stems.update(p.stem.lower() for p, _ in sheets)

    # --- обычные файлы ---
    groups = {}
    for f in files:
        ext = f.suffix.lower()
        if ext not in ALL_EXT:
            continue
        if is_excluded(f) or f.resolve() == out or is_prev_output(f, base):
            continue
        if f.stem.lower() in covered_stems and ext in (DWG_EXT | PDF_EXT):
            if ext in PDF_EXT:
                warn(f"ВНИМАНИЕ: PDF {f.name} не используется: листы этого DWG берутся из DSD")
            continue
        groups.setdefault(f.stem.lower(), []).append(f)

    result = list(dsd_items)
    for fs in groups.values():
        pdfs = [f for f in fs if f.suffix.lower() in PDF_EXT]
        sources = [f for f in fs if f.suffix.lower() not in PDF_EXT]
        if pdfs:
            pdf = pdfs[0]
            pdf_mtime = pdf.stat().st_mtime
            newer = [s for s in sources if s.stat().st_mtime > pdf_mtime]
            stale = max(newer, key=lambda s: s.stat().st_mtime) if newer else None
            result.append(Item(pdf, False, stale))
        else:
            # на случай, если у одного имени и docx, и xlsx - берём все
            for s in sources:
                result.append(Item(s, True))
    if DECOLOR:
        result.extend(colored_so_items(files, result, out, base))
    result.sort(key=lambda it: it.key)
    return result


def fmt_dt(f: Path) -> str:
    return time.strftime("%d.%m.%Y %H:%M", time.localtime(f.stat().st_mtime))


def fmt_time(sec: float) -> str:
    sec = int(round(sec))
    h, rest = divmod(sec, 3600)
    m, s = divmod(rest, 60)
    if h:
        return f"{h} ч {m} мин {s} с"
    if m:
        return f"{m} мин {s} с"
    return f"{s} с"


def print_items(items):
    print("Порядок сборки:")
    for i, it in enumerate(items, 1):
        if it.sheets is not None:
            per = {}
            for p, _ in it.sheets:
                per[p.name] = per.get(p.name, 0) + 1
            detail = "; ".join(f"{name}: {n}" for name, n in per.items())
            print(f"{i:2}. [DSD] {it.path.name}: листов {len(it.sheets)} ({detail})")
            continue
        mark = "   [конвертация]" if it.conv else ""
        if it.stale is not None:
            mark += f"   [!] PDF старше исходника ({it.stale.name})"
        print(f"{i:2}. {it.path.name}{mark}")


def parse_numbers(text: str, n: int):
    """'3 5, 7-9' -> ({3, 5, 7, 8, 9}, [непонятные или выходящие за список части])."""
    text = re.sub(r"\s*[-–]\s*", "-", text.strip())
    nums, bad = set(), []
    for part in re.split(r"[,;\s]+", text):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
        if not m:
            bad.append(part)
            continue
        a = int(m.group(1))
        b = int(m.group(2)) if m.group(2) else a
        if a > b:
            a, b = b, a
        if a < 1 or b > n:
            bad.append(part)
            continue
        nums.update(range(a, b + 1))
    return nums, bad


def ask_exclusions(items):
    """Даёт вручную убрать из сборки файлы, которые не нужно печатать."""
    prompt = "Что НЕ нужно печатать? Номера через пробел/запятую, можно диапазон 3-5 (Enter = оставить всё): "
    while True:
        try:
            raw = input(prompt).strip()
        except EOFError:
            return items
        if not raw:
            return items
        nums, bad = parse_numbers(raw, len(items))
        if bad:
            print("Не понял или нет такого номера: " + ", ".join(bad))
        if nums:
            print("Убрано: " + ", ".join(items[i - 1].path.name for i in sorted(nums)))
            items = [it for i, it in enumerate(items, 1) if i not in nums]
            if not items:
                return items
            print()
            print_items(items)
        prompt = "Убрать ещё что-то? (Enter = продолжить): "


def word_to_pdf(app, src: Path, dst: Path, decolor: int = 0):
    """decolor: 0 как есть; 1 снять цвет, если есть; 2 файл заведомо цветной (предупредить, если пометок нет)."""
    doc = office_open(app, "Documents", src)
    try:
        if decolor:
            if doc.ProtectionType != -1:  # wdNoProtection
                warn(f"   ВНИМАНИЕ: {src.name}: документ защищён, цвет не снят, печатаю как есть")
            else:
                deleted, cleared = decolor_doc(doc)
                if deleted or cleared:
                    LOG(f"   {src.name}: цвет снят только в PDF (удалено красных строк: {deleted}, "
                        f"очищено строк: {cleared})")
                elif decolor == 2:
                    warn(f"   ВНИМАНИЕ: {src.name}: цветных строк в таблицах не найдено, печатаю как есть")
        doc.ExportAsFixedFormat(str(dst), 17)  # 17 = wdExportFormatPDF
    finally:
        doc.Close(False)


def excel_to_pdfs_plain(app, src: Path, tmp: Path):
    """Выгружает из книги только листы «На печать». Возвращает список PDF."""
    wb = office_open(app, "Workbooks", src)
    try:
        targets = []
        for i in range(1, wb.Worksheets.Count + 1):
            ws = wb.Worksheets(i)
            if any(k in ws.Name.lower() for k in PRINT_SHEET_KEYWORDS):
                targets.append(ws)
        if not targets:
            warn(f"   ВНИМАНИЕ: в {src.name} нет листа 'На печать', выгружаю всю книгу")
            dst = tmp / (src.stem + ".pdf")
            wb.ExportAsFixedFormat(0, str(dst))  # 0 = xlTypePDF
            return [dst]
        result = []
        for n, ws in enumerate(targets, 1):
            dst = tmp / f"{src.stem}__{n}.pdf"
            ws.ExportAsFixedFormat(0, str(dst))
            result.append(dst)
        return result
    finally:
        wb.Close(False)


def com_retry(fn, tries=60, delay=1.0):
    """Повторяет COM-вызов, пока AutoCAD занят (запускается, загружает чертёж и т.п.)."""
    last = None
    for _ in range(tries):
        try:
            return fn()
        except (pywintypes.com_error, AttributeError) as e:
            last = e
            time.sleep(delay)
    raise last


def get_autocad():
    """Возвращает (app, запущен_нами). Если AutoCAD уже открыт, подключаемся к нему."""
    try:
        return win32com.client.GetActiveObject("AutoCAD.Application"), False
    except Exception:
        LOG("Запускаю AutoCAD, жду готовности (до минуты)...")
        app = win32com.client.Dispatch("AutoCAD.Application")
        com_retry(lambda: setattr(app, "Visible", True))
        com_retry(lambda: app.Documents.Count)  # ждём, пока AutoCAD ответит
        return app, True


def dwg_plot(app, src: Path, tmp: Path, plotter: str = PLOTTER, wanted=None, tag: str = ""):
    """Печатает листы DWG в отдельные PDF.
    wanted=None: все листы, кроме Model, в порядке вкладок; возвращает [(имя листа, PDF)].
    wanted=[имена]: именно эти листы в этом порядке; список той же длины, PDF=None если не вышло."""
    doc = com_retry(lambda: app.Documents.Open(str(src), True))  # True = только чтение
    result = []
    try:
        old_bg = com_retry(lambda: doc.GetVariable("BACKGROUNDPLOT"))
        com_retry(lambda: doc.SetVariable("BACKGROUNDPLOT", 0))  # печать синхронно
        try:
            count = com_retry(lambda: doc.Layouts.Count)
            by_name, tabs = {}, []
            for i in range(count):
                lo = com_retry(lambda i=i: doc.Layouts.Item(i))
                name = com_retry(lambda lo=lo: lo.Name)
                by_name[name] = lo
                if not com_retry(lambda lo=lo: lo.ModelType):
                    tabs.append((com_retry(lambda lo=lo: lo.TabOrder), name, lo))
            tabs.sort(key=lambda t: t[0])
            if wanted is None:
                todo = [(name, lo) for _, name, lo in tabs]
                if not todo:
                    warn(f"   ВНИМАНИЕ: в {src.name} нет листов (только Model), пропускаю")
                    return []
            else:
                lower = {k.lower(): v for k, v in by_name.items()}
                todo = []
                for w in wanted:
                    lo = by_name.get(w) or lower.get(w.lower())
                    if lo is None:
                        warn(f"   ОШИБКА: в {src.name} нет листа '{w}' (он указан в DSD)")
                    todo.append((w, lo))
            com_retry(lambda: setattr(doc.Plot, "QuietErrorMode", True))
            for n, (name, lo) in enumerate(todo, 1):
                if lo is None:
                    result.append((name, None))
                    continue
                com_retry(lambda lo=lo: setattr(doc, "ActiveLayout", lo))
                dst = tmp / f"{src.stem}__{tag}{n:03}.pdf"
                ok = com_retry(lambda: doc.Plot.PlotToFile(str(dst), plotter))
                if ok and dst.exists():
                    result.append((name, dst))
                else:
                    warn(f"   ОШИБКА: не удалось напечатать лист '{name}' из {src.name}")
                    result.append((name, None))
        finally:
            try:
                com_retry(lambda: doc.SetVariable("BACKGROUNDPLOT", old_bg), tries=5)
            except Exception:
                pass
    finally:
        try:
            com_retry(lambda: doc.Close(False), tries=10)
        except Exception:
            pass
    return result


def dwg_to_pdfs(app, src: Path, tmp: Path, plotter: str = PLOTTER):
    """Все листы DWG, кроме Model. Возвращает список PDF."""
    return [pdf for _, pdf in dwg_plot(app, src, tmp, plotter) if pdf]


def dsd_to_pdfs(app, sheets, tmp: Path, plotter: str, tag: str):
    """Листы из DSD в порядке DSD. Каждый DWG открывается один раз, даже если его листы
    в DSD идут вперемешку с листами других DWG."""
    by_dwg = {}
    for idx, (dwg, layout) in enumerate(sheets):
        by_dwg.setdefault(dwg, []).append((idx, layout))
    got = {}
    for dwg, lst in by_dwg.items():
        LOG(f"   {dwg.name}: листов {len(lst)}")
        res = dwg_plot(app, dwg, tmp, plotter, wanted=[l for _, l in lst], tag=tag)
        for (idx, _), (_, pdf) in zip(lst, res):
            if pdf:
                got[idx] = pdf
    return [got[i] for i in sorted(got)]


# ---------------------------------------------------------------------------
# Проверки до печати, напоминание о сохранении, сборка
# ---------------------------------------------------------------------------

def app_installed(progid: str) -> bool:
    """Зарегистрирован ли COM-сервер (Word.Application и т.п.). Не на Windows считаем, что да."""
    try:
        import winreg
    except ImportError:
        return True
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid))
        return True
    except OSError:
        return False


def has_lock_file(f: Path) -> bool:
    """Рядом лежит временный файл Office (~$...): файл, скорее всего, сейчас открыт."""
    return (f.with_name("~$" + f.name[2:]).exists()
            or f.with_name("~$" + f.name).exists())


def preflight(items, out: Path):
    """Проверки до начала печати. Возвращает [(уровень, текст)], уровень 'error' или 'warn'."""
    res = []
    if not items:
        return [("error", "ОШИБКА: нечего собирать, в списке нет включённых файлов")]
    need = {"Word": False, "Excel": False, "AutoCAD": False}
    for it in items:
        ext = it.path.suffix.lower()
        try:
            if it.path.stat().st_size == 0:
                res.append(("error", f"ОШИБКА: пустой файл (0 байт): {it.path.name}"))
        except OSError as e:
            res.append(("error", f"ОШИБКА: файл недоступен: {it.path.name} ({e})"))
        if it.sheets is not None or ext in DWG_EXT:
            need["AutoCAD"] = True
        elif it.conv and ext in WORD_EXT:
            need["Word"] = True
        elif it.conv and ext in EXCEL_EXT:
            need["Excel"] = True
        if it.stale is not None:
            res.append(("warn", f"ВНИМАНИЕ: {it.stale.name} ({fmt_dt(it.stale)}) новее, чем PDF "
                                f"{it.path.name} ({fmt_dt(it.path)}). PDF мог устареть!"))
        if it.conv and ext in (WORD_EXT | EXCEL_EXT) and has_lock_file(it.path):
            res.append(("warn", f"ВНИМАНИЕ: {it.path.name}: рядом есть временный файл ~$, возможно, "
                                f"документ открыт. Сохраните его перед печатью"))
        sh = it.active_sheets()
        if sh is not None:
            for d in sorted({d for d, _ in it.sheets}, key=lambda x: x.name.lower()):
                try:
                    if d.stat().st_size == 0:
                        res.append(("error", f"ОШИБКА: пустой файл (0 байт): {d.name}"))
                except OSError as e:
                    res.append(("error", f"ОШИБКА: файл недоступен: {d.name} ({e})"))
            if not sh:
                res.append(("warn", f"ВНИМАНИЕ: в {it.path.name} не осталось листов, он ничего не добавит"))
            seen, dups = set(), set()
            for d, l in sh:
                if (d, l) in seen:
                    dups.add((d.name, l))
                seen.add((d, l))
            for dn, l in sorted(dups):
                res.append(("warn", f"ВНИМАНИЕ: лист '{l}' из {dn} указан в {it.path.name} несколько раз, "
                                    f"он напечатается несколько раз"))
    progids = {"Word": "Word.Application", "Excel": "Excel.Application", "AutoCAD": "AutoCAD.Application"}
    for name, needed in need.items():
        if needed and not app_installed(progids[name]):
            res.append(("error", f"ОШИБКА: не найден {name}, а он нужен для файлов из списка"))
    if not out.parent.is_dir() or not os.access(out.parent, os.W_OK):
        res.append(("error", f"ОШИБКА: нет доступа на запись в папку {out.parent}"))
    return res


def find_unsaved(items):
    """Ищет в уже запущенных Word/Excel/AutoCAD несохранённые документы из сборки.
    Лучшее усилие: если что-то не удалось проверить, тихо пропускаем."""
    wanted = set()
    for it in items:
        if it.sheets is not None:
            wanted.update(str(p).lower() for p, _ in it.sheets)
        else:
            wanted.add(str(it.path).lower())
    found = []
    for progid, label, coll in (("Word.Application", "Word", "Documents"),
                                ("Excel.Application", "Excel", "Workbooks"),
                                ("AutoCAD.Application", "AutoCAD", "Documents")):
        try:
            app = win32com.client.GetActiveObject(progid)
            for d in getattr(app, coll):
                try:
                    full = str(d.FullName)
                    if full.lower() in wanted and not d.Saved:
                        found.append(f"{label}: {full}")
                except Exception:
                    pass
        except Exception:
            continue
    return found


def list_layouts(app, src: Path):
    """Имена листов DWG (без Model) в порядке вкладок."""
    doc = com_retry(lambda: app.Documents.Open(str(src), True))
    try:
        count = com_retry(lambda: doc.Layouts.Count)
        tabs = []
        for i in range(count):
            lo = com_retry(lambda i=i: doc.Layouts.Item(i))
            if not com_retry(lambda lo=lo: lo.ModelType):
                tabs.append((com_retry(lambda lo=lo: lo.TabOrder), com_retry(lambda lo=lo: lo.Name)))
        tabs.sort()
        return [n for _, n in tabs]
    finally:
        try:
            com_retry(lambda: doc.Close(False), tries=10)
        except Exception:
            pass


def com_init():
    """CoInitialize для работы с COM не в главном потоке. Возвращает True, если нужно CoUninitialize."""
    try:
        import pythoncom
        pythoncom.CoInitialize()
        return True
    except Exception:
        return False


def com_uninit(flag):
    if flag:
        try:
            import pythoncom
            pythoncom.CoUninitialize()
        except Exception:
            pass


class Converter:
    """Запускает Word / Excel / AutoCAD по мере надобности и превращает файлы в списки PDF."""

    def __init__(self, tmp: Path, plotter: str = PLOTTER):
        self.tmp = tmp
        self.plotter = plotter
        self.word = self.excel = self.autocad = None
        self.acad_started = False

    def acad(self):
        if self.autocad is None:
            self.autocad, self.acad_started = get_autocad()
        return self.autocad

    def item_pdfs(self, it, tag: str = ""):
        """PDF для элемента сборки (с учётом DSD и снятых листов)."""
        if it.sheets is not None:
            active = it.active_sheets()
            if not active:
                return []
            LOG(f"{'DSD' if it.is_dsd else 'DWG'} {it.path.name}:")
            return dsd_to_pdfs(self.acad(), active, self.tmp, self.plotter, tag)
        if not it.conv:
            return [it.path]
        return self.file_pdfs(it.path, 2 if it.decolor else None)

    def file_pdfs(self, f: Path, decolor_mode=None):
        """Любой поддерживаемый файл -> список PDF. DWG: все листы, кроме Model."""
        ext = f.suffix.lower()
        if ext in PDF_EXT:
            return [f]
        if ext in WORD_EXT:
            if self.word is None:
                self.word = win32com.client.DispatchEx("Word.Application")
                self.word.Visible = False
                self.word.DisplayAlerts = 0
            pdf = self.tmp / (f.stem + ".pdf")
            mode = decolor_mode if decolor_mode is not None else (1 if DECOLOR and is_vor(f.name) else 0)
            word_to_pdf(self.word, f, pdf, mode)
            return [pdf]
        if ext in DWG_EXT:
            return dwg_to_pdfs(self.acad(), f, self.tmp, self.plotter)
        if ext in EXCEL_EXT:
            if self.excel is None:
                self.excel = win32com.client.DispatchEx("Excel.Application")
                self.excel.Visible = False
                self.excel.DisplayAlerts = False
            mode = decolor_mode if decolor_mode is not None else (1 if DECOLOR else 0)
            return excel_to_pdfs(self.excel, f, self.tmp, mode)
        raise ValueError(f"неподдерживаемый тип файла: {f.name}")

    def close(self):
        for app_, started in ((self.word, True), (self.excel, True), (self.autocad, self.acad_started)):
            if app_ is not None and started:
                try:
                    app_.Quit()
                except Exception:
                    pass
        self.word = self.excel = self.autocad = None


def append_pdfs(dst, pdfs):
    for pdf in pdfs:
        src = fitz.open(str(pdf))
        dst.insert_pdf(src)
        src.close()


# ---------------------------------------------------------------------------
# Карта листов тома: какие листы из какого файла. Хранится внутри PDF (ключ в каталоге,
# в просмотрщиках не видна) и нужна для автоматической замены листов.
# ---------------------------------------------------------------------------

MAP_KEY = "MergeToPdfMap"


def item_title(it) -> str:
    """Название раздела (закладка в томе)."""
    if it.is_dsd and it.sheets:
        return min((p for p, _ in it.sheets), key=sort_key).stem
    return it.path.stem


def file_mtime(p: Path) -> float:
    try:
        return p.stat().st_mtime
    except OSError:
        return 0.0


def entry_fields(it) -> dict:
    """Что нужно запомнить о разделе, чтобы потом пересобрать только его."""
    if it.sheets is not None:
        active = it.active_sheets() or []
        deps = sorted({p for p, _ in active}, key=lambda p: p.name.lower())
        if it.is_dsd:
            deps.append(it.path)
        sheets = [[p.name, l] for p, l in active]
    else:
        deps, sheets = [it.path], None
    return {"file": it.path.name, "dsd": it.is_dsd, "conv": bool(it.conv), "sheets": sheets, "decolor": bool(it.decolor),
            "deps": {p.name: file_mtime(p) for p in deps}}


def write_map(doc, data: dict):
    """Том уходит заказчику, поэтому из пути к исходникам пишется только имя папки."""
    data = dict(data, folder=Path(data.get("folder") or "").name)
    raw = base64.b64encode(json.dumps(data, ensure_ascii=False).encode("utf-8")).decode("ascii")
    doc.xref_set_key(doc.pdf_catalog(), MAP_KEY, f"({raw})")


def read_map(doc):
    try:
        kind, val = doc.xref_get_key(doc.pdf_catalog(), MAP_KEY)
        if kind != "string" or not val:
            return None
        data = json.loads(base64.b64decode(val).decode("utf-8"))
        return data if isinstance(data.get("entries"), list) else None
    except Exception:
        return None


def new_map(folder: Path, entries) -> dict:
    return {"map_version": 1, "tool": VERSION, "folder": str(folder),
            "built": time.strftime("%d.%m.%Y %H:%M"), "entries": entries}


def build(items, out: Path, plotter: str = PLOTTER, progress=None, cancel=None):
    """Собирает сводный PDF из items (уже отобранных и упорядоченных).
    progress(сделано, всего, имя), cancel() -> True для отмены.
    Возвращает {'pages', 'ok', 'total', 'seconds'} или None при отмене."""
    t0 = time.perf_counter()
    co = com_init()
    merged = fitz.open()
    toc, entries, ok_count, cancelled = [], [], 0, False
    try:
        with SafeTempDir() as tmp:
            conv = Converter(Path(tmp), plotter)
            try:
                for n_item, it in enumerate(items, 1):
                    if cancel and cancel():
                        cancelled = True
                        break
                    if progress:
                        progress(n_item - 1, len(items), it.path.name)
                    f = it.path
                    try:
                        if it.sheets is not None and not it.active_sheets():
                            warn(f"ВНИМАНИЕ: {f.name}: все листы сняты, пропущен")
                            continue
                        pdfs = conv.item_pdfs(it, f"d{n_item}_")
                        start = merged.page_count
                        append_pdfs(merged, pdfs)
                        if merged.page_count > start:
                            title = item_title(it)
                            toc.append([1, title, start + 1])
                            e = {"title": title, "start": start, "count": merged.page_count - start}
                            e.update(entry_fields(it))
                            entries.append(e)
                            ok_count += 1
                            LOG(f"OK: {f.name}")
                        else:
                            warn(f"ОШИБКА: {f.name}: страниц не получено, файл пропущен")
                    except Exception as e:
                        warn(f"ОШИБКА: {f.name}: {e}")
                if progress and not cancelled:
                    progress(len(items), len(items), "")
            finally:
                conv.close()
        if cancelled:
            merged.close()
            return None
        if merged.page_count == 0:
            merged.close()
            raise RuntimeError("Не получилось собрать ни одной страницы, PDF не создан.")
        merged.set_toc(toc)
        write_map(merged, new_map(out.parent, entries))
        merged.save(str(out), deflate=True)
        pages = merged.page_count
        merged.close()
        return {"pages": pages, "ok": ok_count, "total": len(items),
                "seconds": time.perf_counter() - t0}
    finally:
        com_uninit(co)


# ---------------------------------------------------------------------------
# Замена листов в готовом томе
# ---------------------------------------------------------------------------

def volume_base(path: Path) -> str:
    """Сводный_v3.pdf -> 'сводный'."""
    return re.sub(r"_v\d+$", "", path.stem, flags=re.I).lower()


def next_version(path: Path) -> Path:
    """Следующая свободная версия тома: Сводный.pdf / Сводный_v2.pdf -> Сводный_v3.pdf."""
    base = re.sub(r"_v\d+$", "", path.stem, flags=re.I)
    top = 1
    try:
        for f in path.parent.iterdir():
            if f.suffix.lower() != path.suffix.lower():
                continue
            m = re.fullmatch(re.escape(base.lower()) + r"(?:_v(\d+))?", f.stem.lower())
            if m:
                top = max(top, int(m.group(1)) if m.group(1) else 1)
    except OSError:
        pass
    return unique_output(path.with_name(f"{base}_v{top + 1}{path.suffix}"))


def find_volume(folder: Path, base: str):
    """Самая свежая версия тома с этим именем в папке (или None)."""
    base = base.lower()
    found = []
    try:
        for f in folder.iterdir():
            if f.is_file() and f.suffix.lower() == ".pdf" and volume_base(f) == base:
                found.append(f)
    except OSError:
        return None
    return max(found, key=file_mtime) if found else None


def quiet_collect(folder: Path, out: Path, base: str, use_dsd: bool):
    """collect() без вывода в журнал и без следа в списке замечаний."""
    global LOG
    old_log, old_problems = LOG, list(PROBLEMS)
    LOG = lambda m: None
    try:
        return collect(folder, out, base, use_dsd=use_dsd)
    finally:
        LOG = old_log
        PROBLEMS[:] = old_problems


def map_from_toc(doc, current, vol_mtime: float):
    """Для томов из старых версий (без карты): разделы по закладкам первого уровня.
    Изменёнными будут считаться файлы новее самого тома."""
    marks = sorted((p - 1, t) for lvl, t, p in doc.get_toc(simple=True) if lvl == 1 and p >= 1)
    if not marks:
        return None
    by_title = {item_title(it).lower(): it for it in current}
    entries = []
    for k, (start, title) in enumerate(marks):
        end = marks[k + 1][0] if k + 1 < len(marks) else doc.page_count
        e = {"title": title, "start": start, "count": max(end - start, 0),
             "file": None, "dsd": False, "conv": False, "sheets": None, "deps": {}}
        it = by_title.get(title.lower())
        if it is not None:
            e.update(entry_fields(it))
            e["deps"] = {name: vol_mtime for name in e["deps"]}
        entries.append(e)
    return new_map(doc.name and Path(doc.name).parent or "", entries)


def find_source_folder(vol: Path, data, titles, main_folder=None) -> Path:
    """Папка с исходниками тома, если том лежит не в ней. Кандидаты: папка из карты тома (полный путь есть
    только в томах до v7.9 включительно), папка из главного окна, папка тома и её подпапки. Побеждает та, где нашлось больше файлов разделов
    (без учёта даты и версии в имени); при равенстве первая по списку."""
    if data:
        wanted = {pair_key(Path(n)) for e in data["entries"] for n in e.get("deps", {})}
    else:
        wanted = {title_key(t) for t in titles}
    known = (data or {}).get("folder") or ""  # в новых томах здесь только имя папки, искать по нему нельзя
    candidates = [Path(x) for x in (known if Path(known).is_absolute() else None, main_folder) if x and str(x) != "."]
    candidates.append(vol.parent)
    try:
        candidates += sorted(d for d in vol.parent.iterdir() if d.is_dir())
    except OSError:
        pass

    def score(folder):
        try:
            return len(wanted & {pair_key(f) for f in folder.iterdir()
                                 if f.is_file() and f.suffix.lower() in ALL_EXT | {".dsd"} and f.resolve() != vol})
        except OSError:
            return -1

    best = max(candidates, key=score)
    return best.resolve() if score(best) > 0 else vol.parent


def detect_changes(vol: Path, use_dsd: bool = True, folder=None, main_folder=None):
    """Что изменилось в папке с момента сборки тома. Файл с другой датой в имени (СО_11122026 -> СО_14122026)
    находится сам и считается изменённым.
    Возвращает (карта, строки, замечания, карта_восстановлена_по_закладкам)."""
    vol = vol.resolve()
    doc = fitz.open(str(vol))
    try:
        data, inferred = read_map(doc), False
        titles = [t[1] for t in doc.get_toc()] if data is None else []
        folder = Path(folder).resolve() if folder else find_source_folder(vol, data, titles, main_folder)
        current = quiet_collect(folder, vol, volume_base(vol), use_dsd)
        if data is None:
            data, inferred = map_from_toc(doc, current, file_mtime(vol)), True
        pages = doc.page_count
    finally:
        doc.close()
    if data is None:
        raise RuntimeError("В томе нет закладок по разделам, поэтому непонятно, где чьи листы. "
                           "Используйте ручную замену.")
    data["folder"] = str(folder)  # запоминается и в новой версии тома
    notes = []
    if inferred:
        notes.append(("warn", f"ВНИМАНИЕ: том собран старой версией программы (без карты листов). Разделы "
                              f"определены по закладкам, изменёнными считаются файлы новее тома "
                              f"({fmt_dt(vol)}). Проверьте список перед заменой."))
    taken = {n.lower() for ent in data["entries"] for n in ent.get("deps", {})}
    rows = []
    for e in data["entries"]:
        changed, missing, renamed = [], [], {}
        for name, mt in e.get("deps", {}).items():
            p = folder / name
            alt = find_renamed(folder, name, taken)
            if not p.exists():
                if alt is not None:
                    renamed[name] = alt.name
                    notes.append(("warn", f"ВНИМАНИЕ: {name} не найден, вместо него взят {alt.name} "
                                          f"(другая дата в имени). Проверьте, тот ли это файл."))
                else:
                    missing.append(name)
            elif alt is not None and file_mtime(alt) > max(file_mtime(p), mt) + 1:
                renamed[name] = alt.name  # рядом лежит более свежий файл с новой датой в имени
                notes.append(("warn", f"ВНИМАНИЕ: рядом с {name} есть более новый {alt.name} "
                                      f"(другая дата в имени), взят он. Проверьте, тот ли это файл."))
            elif file_mtime(p) > mt + 1:
                changed.append(name)
        if not e.get("file"):
            status = "nosrc"
        elif missing:
            status = "missing"
        elif changed or renamed:
            status = "changed"
        else:
            status = "same"
        if e.get("start", 0) + e.get("count", 0) > pages:
            status = "nosrc"
        rows.append({"entry": e, "status": status, "changed": changed, "missing": missing, "renamed": renamed})
    titles = {title_key(e["title"]) for e in data["entries"]}
    for it in current:
        t = title_key(item_title(it))
        if t not in titles:
            notes.append(("warn", f"ВНИМАНИЕ: в папке есть {it.path.name}, его нет в томе. "
                                  f"Новый раздел так не добавить, нужна полная сборка."))
        elif it.stale is not None:
            notes.append(("warn", f"ВНИМАНИЕ: {it.stale.name} новее, чем {it.path.name}. В томе будет "
                                  f"этот PDF, а не исходник. Если нужен исходник, обновите PDF."))
    return data, rows, notes, inferred


def item_from_row(row, folder: Path, current_by_title):
    """Элемент сборки для пересборки раздела из строки detect_changes.
    row['renamed']: файл найден под другой датой в имени; row['picked']: файл указан вручную."""
    e = row["entry"]
    picked = row.get("picked")
    if picked is not None and e.get("sheets") is None:
        p = Path(picked)
        return Item(p, p.suffix.lower() not in PDF_EXT,
                    decolor=("цвет" in p.name.lower() and p.suffix.lower() in (EXCEL_EXT | WORD_EXT)))
    if not e.get("file"):
        return None
    renamed = row.get("renamed") or {}
    cur = current_by_title.get(title_key(e["title"]))
    if e.get("dsd") and e["file"] in row["changed"] and cur is not None and cur.is_dsd:
        return cur  # сам DSD поменялся: читаем его заново
    if e.get("sheets") is not None:
        return Item(folder / renamed.get(e["file"], e["file"]), e.get("conv", False),
                    sheets=[(folder / renamed.get(d, d), l) for d, l in e["sheets"]])
    name = renamed.get(e["file"], e["file"])
    path = folder / name
    conv = e.get("conv", False)
    if name != e["file"]:  # файл другой: конвертация нужна, если это не PDF
        conv = path.suffix.lower() not in PDF_EXT
    return Item(path, conv, decolor=("цвет" in name.lower() and path.suffix.lower() in (EXCEL_EXT | WORD_EXT)))


def owners_from_map(data, pages: int):
    owners = [None] * pages
    for i, e in enumerate(data["entries"]):
        for p in range(e.get("start", 0), e.get("start", 0) + e.get("count", 0)):
            if 0 <= p < pages:
                owners[p] = i
    return owners


def splice(old, repl, owners=None):
    """Новый документ из old, где диапазоны repl = [(a, b, doc, владелец)] (с 0, включительно)
    заменены страницами doc. Возвращает (новый документ, старая страница -> новая, владельцы страниц)."""
    new, pmap, new_owners = fitz.open(), {}, []

    def copy(a, b):
        if a > b:
            return
        start = new.page_count
        new.insert_pdf(old, from_page=a, to_page=b)
        for p in range(a, b + 1):
            pmap[p] = start + p - a
            new_owners.append(owners[p] if owners else None)

    cur = 0
    for a, b, doc, owner in sorted(repl, key=lambda r: r[0]):
        copy(cur, a - 1)
        start = new.page_count
        new.insert_pdf(doc)
        new_owners.extend([owner] * doc.page_count)
        for p in range(a, b + 1):
            pmap[p] = start
        cur = b + 1
    copy(cur, old.page_count - 1)
    last = max(new.page_count - 1, 0)
    for p in pmap:
        pmap[p] = min(pmap[p], last)
    return new, pmap, new_owners


def shifted_toc(old, pmap):
    """Закладки старого тома с новыми номерами страниц."""
    res = []
    for lvl, title, page in old.get_toc(simple=True):
        if page >= 1 and (page - 1) in pmap:
            page = pmap[page - 1] + 1
        res.append([lvl, title, page])
    return res


def recount(data, new_owners):
    for i, e in enumerate(data["entries"]):
        idx = [k for k, o in enumerate(new_owners) if o == i]
        e["start"] = idx[0] if idx else 0
        e["count"] = len(idx)


def save_volume(old, new, toc, data, out: Path):
    try:
        new.set_metadata(old.metadata)
    except Exception:
        pass
    new.set_toc(toc)
    if data is not None:
        data["tool"] = VERSION
        data["updated"] = time.strftime("%d.%m.%Y %H:%M")
        write_map(new, data)
    new.save(str(out), deflate=True, garbage=1)


def replace_auto(vol: Path, data, plan, out: Path, plotter: str = PLOTTER, progress=None, cancel=None):
    """Пересобирает разделы из plan = [(номер записи в карте, Item)] и меняет их листы в томе.
    Результат пишется в out. Возвращает итог или None при отмене."""
    t0 = time.perf_counter()
    co = com_init()
    try:
        old = fitz.open(str(vol))
        try:
            owners = owners_from_map(data, old.page_count)
            repl, refreshed, ok, changes = [], {}, 0, []
            with SafeTempDir() as tmp:
                conv = Converter(Path(tmp), plotter)
                try:
                    for n, (i, it) in enumerate(plan, 1):
                        if cancel and cancel():
                            return None
                        e = data["entries"][i]
                        if progress:
                            progress(n - 1, len(plan), it.path.name)
                        try:
                            pdfs = conv.item_pdfs(it, f"r{n}_")
                            d = fitz.open()
                            append_pdfs(d, pdfs)
                            if d.page_count == 0:
                                warn(f"ОШИБКА: {e['title']}: листов не получено, раздел оставлен как был")
                                continue
                            a, b = e["start"], e["start"] + e["count"] - 1
                            if e["count"] != d.page_count:
                                warn(f"ВНИМАНИЕ: {e['title']}: было листов {e['count']}, стало {d.page_count}, "
                                     f"листы дальше по тому сдвинутся")
                            repl.append((a, b, d, i))
                            refreshed[i] = entry_fields(it)
                            changes.append(f"{e['title']}: листы {a + 1}-{b + 1} -> {d.page_count} шт.")
                            ok += 1
                            LOG(f"OK: {e['title']}")
                        except Exception as ex:
                            warn(f"ОШИБКА: {e['title']}: {ex}")
                finally:
                    conv.close()
                if cancel and cancel():
                    return None
                if progress:
                    progress(len(plan), len(plan), "")
                if not repl:
                    raise RuntimeError("Ни один раздел не удалось пересобрать, том не изменён.")
                new, pmap, new_owners = splice(old, repl, owners)
                for d in (r[2] for r in repl):
                    d.close()
                for i, f in refreshed.items():
                    data["entries"][i].update(f)
                recount(data, new_owners)
                save_volume(old, new, shifted_toc(old, pmap), data, out)
                pages = new.page_count
                new.close()
        finally:
            old.close()
        return {"mode": "auto", "pages": pages, "ok": ok, "total": len(plan), "changes": changes,
                "seconds": time.perf_counter() - t0}
    finally:
        com_uninit(co)


def replace_manual(vol: Path, first: int, last: int, new_file: Path, take: str, out: Path,
                   plotter: str = PLOTTER, cancel=None):
    """Листы тома first..last (с 1) заменяются листами из new_file (любой тип).
    take: какие листы взять из нового файла ('2 4-5', пусто = все). Возвращает итог или None при отмене."""
    t0 = time.perf_counter()
    co = com_init()
    try:
        with SafeTempDir() as tmp:
            conv = Converter(Path(tmp), plotter)
            try:
                LOG(f"Конвертирую {new_file.name}...")
                pdfs = conv.file_pdfs(new_file)
            finally:
                conv.close()
            if cancel and cancel():
                return None
            src = fitz.open()
            append_pdfs(src, pdfs)
            n_new = src.page_count
            if n_new == 0:
                raise RuntimeError(f"Из {new_file.name} не получено ни одного листа.")
            if take.strip():
                nums, bad = parse_numbers(take, n_new)
                if bad or not nums:
                    raise RuntimeError(f"В новом файле листов: {n_new}. Не понял или нет таких листов: "
                                       f"{', '.join(bad) or take}")
                src.select(sorted(k - 1 for k in nums))
            old = fitz.open(str(vol))
            try:
                if not 1 <= first <= last <= old.page_count:
                    raise RuntimeError(f"В томе {old.page_count} листов, диапазон {first}-{last} не подходит.")
                data = read_map(old)
                owners = owners_from_map(data, old.page_count) if data else None
                owner = owners[first - 1] if owners else None
                new, pmap, new_owners = splice(old, [(first - 1, last - 1, src, owner)], owners)
                if data:
                    recount(data, new_owners)
                save_volume(old, new, shifted_toc(old, pmap), data, out)
                pages = new.page_count
                new.close()
            finally:
                old.close()
            inserted = src.page_count
            src.close()
        return {"mode": "manual", "pages": pages, "first": first, "last": last, "inserted": inserted,
                "source": new_file.name, "seconds": time.perf_counter() - t0}
    finally:
        com_uninit(co)


# ---------------------------------------------------------------------------
# Консольный режим
# ---------------------------------------------------------------------------

def main_cli(args):
    t_start = time.perf_counter()
    folder = Path(args.folder.strip('"')).resolve()
    if not folder.is_dir():
        sys.exit(f"Папка не найдена: {folder}")

    # Имя итогового файла: -o, либо вопрос, либо Сводный.pdf
    if args.output:
        out = Path(args.output.strip('"')).resolve()
    elif not args.dry_run and not args.no_prompt and sys.stdin.isatty():
        out = ask_output_name(folder)
    else:
        out = folder / "Сводный.pdf"
    base = out.stem.lower()

    if not args.dry_run:
        final = unique_output(out)
        if final != out:
            print(f"Файл {out.name} уже существует, сохраню как {final.name}")
        out = final

    items = collect(folder, out, base, use_dsd=not args.no_dsd)
    if not items:
        sys.exit("В папке нет подходящих файлов.")

    print_items(items)

    if not args.dry_run and not args.no_select and sys.stdin.isatty():
        print()
        items = ask_exclusions(items)
        if not items:
            sys.exit("Все файлы убраны, собирать нечего.")

    pre = preflight(items, out)
    for _, msg in pre:
        warn(msg)
    if args.dry_run:
        print_problems()
        return

    interactive = sys.stdin.isatty() and not args.no_prompt
    if interactive:
        if any(lvl == "error" for lvl, _ in pre):
            if input("\nЕсть ошибки (см. выше). Продолжить всё равно? (y/N): ").strip().lower() not in ("y", "д", "да"):
                sys.exit("Отменено.")
        unsaved = find_unsaved(items)
        print("\nНАПОМИНАНИЕ: сохраните открытые документы Word, Excel и AutoCAD из этой сборки.")
        print("В PDF попадёт только сохранённая версия файлов.")
        for u in unsaved:
            print("   НЕ СОХРАНЕНО: " + u)
        input("Нажмите Enter, чтобы начать печать (Ctrl+C - отмена)...")

    t_work = time.perf_counter()
    res = build(items, out, args.plotter)
    t_end = time.perf_counter()
    print(f"\nГотово: {out}")
    print(f"Добавлено файлов: {res['ok']} из {res['total']}")
    print(f"Листов в сводном PDF: {res['pages']}")
    print(f"Время сборки: {fmt_time(t_end - t_work)} (с момента запуска, вместе с вопросами: {fmt_time(t_end - t_start)})")
    print_problems()


# ---------------------------------------------------------------------------
# Окно
# ---------------------------------------------------------------------------

def settings_path() -> Path:
    base = os.environ.get("APPDATA") or str(Path.home())
    return Path(base) / "merge_to_pdf" / "settings.json"


def load_settings() -> dict:
    try:
        import json
        return json.loads(settings_path().read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_settings(data: dict):
    try:
        import json
        sp = settings_path()
        sp.parent.mkdir(parents=True, exist_ok=True)
        sp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    except Exception:
        pass


def version_tuple(v: str):
    return tuple(int(x) for x in re.findall(r"\d+", v)) or (0,)


def fetch_latest_release():
    """(версия, ссылка) последнего релиза или None, если узнать не удалось."""
    import json
    import urllib.request
    req = urllib.request.Request(UPDATE_API, headers={"User-Agent": "merge_to_pdf",
                                                       "Accept": "application/vnd.github+json"})
    token = os.environ.get("MERGE_TO_PDF_TOKEN")
    if token:
        req.add_header("Authorization", f"Bearer {token}")
    with urllib.request.urlopen(req, timeout=4) as r:
        data = json.loads(r.read().decode("utf-8"))
    return data.get("tag_name", ""), data.get("html_url", ""), data.get("body") or ""


def run_gui(args):
    import queue
    import subprocess
    import threading
    import tkinter as tk
    import webbrowser
    from tkinter import filedialog, messagebox, ttk
    from tkinter import font as tkfont
    theme = {"sv": None, "error": ""}  # sv-ttk только по ключу --sv-theme (медленнее при растягивании)
    if args.sv_theme:
        try:
            import sv_ttk
            theme["sv"] = sv_ttk
        except Exception as e:
            theme["error"] = f"{type(e).__name__}: {e}"

    def set_theme(name):
        if theme["sv"] is not None:
            try:
                theme["sv"].set_theme(name)
                return
            except Exception as e:
                theme["sv"], theme["error"] = None, f"{type(e).__name__}: {e}"
        apply_flat_theme(root, ttk, name == "dark")

    try:  # чёткий текст на экранах с масштабированием
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    dnd = {"ok": False, "error": "", "files": None}  # удалось ли подключить перетаскивание (tkinterdnd2)
    if args.folder:  # на значок exe бросили файл, а не папку: берём его папку
        p_arg = Path(args.folder.strip('"'))
        if p_arg.is_file():
            args.folder = str(p_arg.parent)

    global LOG

    class ReplaceDialog:
        """Окно «Замена листов»: автоматически (по изменённым файлам) и вручную (номера листов + файл)."""

        def __init__(self, app):
            self.app = app
            self.data = None
            self.rows = []
            self.checked = set()
            self.current_by_title = {}
            c = app.palette()
            win = self.win = tk.Toplevel(app.root)
            win.title("Замена листов в томе")
            win.geometry("960x600")
            win.minsize(760, 480)
            win.transient(app.root)
            frm = ttk.Frame(win, padding=10)
            frm.pack(fill="both", expand=True)
            frm.columnconfigure(1, weight=1)
            frm.rowconfigure(3, weight=1)

            ttk.Label(frm, text="Том (PDF):").grid(row=0, column=0, sticky="w")
            vol = app.default_volume()
            self.vol_var = tk.StringVar(value=str(vol) if vol else "")
            self.vol_entry = ttk.Entry(frm, textvariable=self.vol_var)
            self.vol_entry.grid(row=0, column=1, sticky="ew", padx=6)
            self.btn_vol = ttk.Button(frm, text="Обзор...", command=self.browse_vol)
            self.btn_vol.grid(row=0, column=2)
            ttk.Label(frm, text="Исходный том не меняется: результат сохраняется новой версией "
                                "(Сводный_v2.pdf, _v3 ...). Файлы можно перетаскивать в поля.",
                      foreground=c["off"]).grid(row=2, column=0, columnspan=3, sticky="w", pady=(4, 0))

            ttk.Label(frm, text="Папка с исходниками:").grid(row=1, column=0, sticky="w", pady=(4, 0))
            self.src_var = tk.StringVar(value="")  # пусто = найти автоматически
            self.src_auto = True
            self.src_entry = ttk.Entry(frm, textvariable=self.src_var)
            self.src_entry.grid(row=1, column=1, sticky="ew", padx=6, pady=(4, 0))
            self.src_entry.bind("<KeyRelease>", lambda e: self.src_changed())
            self.btn_src = ttk.Button(frm, text="Обзор...", command=self.browse_src)
            self.btn_src.grid(row=1, column=2, pady=(4, 0))

            nb = self.nb = ttk.Notebook(frm)
            nb.grid(row=3, column=0, columnspan=3, sticky="nsew", pady=(8, 0))

            # --- автоматически ---
            auto = ttk.Frame(nb, padding=8)
            nb.add(auto, text="Автоматически")
            auto.columnconfigure(0, weight=1)
            auto.rowconfigure(1, weight=1)
            bar = ttk.Frame(auto)
            bar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
            self.btn_detect = ttk.Button(bar, text="Найти изменения", command=self.detect)
            self.btn_detect.pack(side="left")
            ttk.Label(bar, text="Отмеченные разделы пересоберутся, их листы встанут на место старых. "
                                "Двойной щелчок или пробел: отметить / снять.").pack(side="left", padx=10)
            self.tree = ttk.Treeview(auto, columns=("pages", "status"), show="tree headings", selectmode="extended")
            self.tree.heading("#0", text="Раздел")
            self.tree.heading("pages", text="Листы тома")
            self.tree.heading("status", text="Что изменилось")
            self.tree.column("#0", width=380)
            self.tree.column("pages", width=110, anchor="center", stretch=False)
            self.tree.column("status", width=360)
            sb = ttk.Scrollbar(auto, orient="vertical", command=self.tree.yview)
            self.tree.configure(yscrollcommand=sb.set)
            self.tree.grid(row=1, column=0, sticky="nsew")
            sb.grid(row=1, column=1, sticky="ns")
            self.tree.tag_configure("changed", foreground=c["warn"])
            self.tree.tag_configure("bad", foreground=c["error"])
            self.tree.tag_configure("same", foreground=c["off"])
            self.tree.bind("<Double-1>", self.on_double)
            self.tree.bind("<space>", lambda e: self.toggle(self.tree.selection()))
            self.info_var = tk.StringVar(value="")
            ttk.Label(auto, textvariable=self.info_var, wraplength=880, justify="left").grid(
                row=2, column=0, columnspan=2, sticky="w", pady=(6, 0))
            self.btn_auto = ttk.Button(auto, text="Заменить отмеченные", command=self.run_auto,
                                       style="Accent.TButton")
            self.btn_auto.grid(row=3, column=0, columnspan=2, sticky="w", pady=(8, 0))

            # --- вручную ---
            man = self.man = ttk.Frame(nb, padding=10)
            nb.add(man, text="Вручную")
            man.columnconfigure(1, weight=1)
            ttk.Label(man, text="Какие листы тома заменить:").grid(row=0, column=0, sticky="w", pady=4)
            self.range_var = tk.StringVar()
            self.range_entry = ttk.Entry(man, textvariable=self.range_var, width=16)
            self.range_entry.grid(row=0, column=1, sticky="w", padx=6)
            self.pages_var = tk.StringVar(value="например: 12-14 или 7")
            ttk.Label(man, textvariable=self.pages_var, foreground=c["off"]).grid(row=0, column=2, sticky="w")
            ttk.Label(man, text="Новый файл:").grid(row=1, column=0, sticky="w", pady=4)
            self.new_var = tk.StringVar()
            self.new_entry = ttk.Entry(man, textvariable=self.new_var)
            self.new_entry.grid(row=1, column=1, sticky="ew", padx=6)
            self.btn_new = ttk.Button(man, text="Обзор...", command=self.browse_new)
            self.btn_new.grid(row=1, column=2, sticky="w")
            ttk.Label(man, text="Взять из нового файла листы:").grid(row=2, column=0, sticky="w", pady=4)
            self.take_var = tk.StringVar()
            self.take_entry = ttk.Entry(man, textvariable=self.take_var, width=16)
            self.take_entry.grid(row=2, column=1, sticky="w", padx=6)
            ttk.Label(man, text="пусто = все; например: 2 4-5", foreground=c["off"]).grid(row=2, column=2, sticky="w")
            ttk.Label(man, wraplength=820, justify="left", foreground=c["off"],
                      text="Подходит любой файл: Word, Excel (листы «На печать»), DWG (все листы, кроме Model), PDF. "
                           "Количество листов может отличаться: листы дальше по тому и закладки сдвинутся сами."
                      ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 0))
            self.btn_manual = ttk.Button(man, text="Заменить", command=self.run_manual,
                                         style="Accent.TButton")
            self.btn_manual.grid(row=4, column=0, sticky="w", pady=(12, 0))

            self.locked = [self.src_entry, self.btn_src, self.vol_entry, self.btn_vol, self.btn_detect, self.btn_auto, self.range_entry,
                           self.new_entry, self.btn_new, self.take_entry, self.btn_manual]
            app.enable_drop(self.vol_entry, self.on_drop_vol)
            app.enable_drop(self.src_entry, self.on_drop_src)
            for w in (man, self.new_entry):
                app.enable_drop(w, self.on_drop_new)
            self.vol_var.trace_add("write", lambda *a: self.vol_changed())
            win.protocol("WM_DELETE_WINDOW", self.close)
            win.bind("<Escape>", lambda e: self.close())
            self.set_busy(app.busy)
            if vol:
                win.after(150, self.detect)
            else:
                self.info_var.set("Укажите том: PDF с именем из поля «Имя файла» не найден.")

        # ---------- общее ----------
        def close(self):
            self.app.replace_win = None
            self.win.destroy()

        def set_busy(self, busy):
            for w in self.locked:
                try:
                    w.configure(state="disabled" if busy else "normal")
                except Exception:
                    pass

        def volume(self):
            return Path(self.vol_var.get().strip().strip('"'))

        def src_changed(self):
            """Папку указал пользователь: прежний разбор тома больше не действует."""
            self.src_auto = not self.src_var.get().strip()
            self.data, self.rows = None, []
            self.tree.delete(*self.tree.get_children())

        def browse_src(self):
            start = Path(self.src_var.get().strip().strip('"') or self.volume().parent)
            d = filedialog.askdirectory(parent=self.win, title="Папка с исходными файлами тома",
                                        initialdir=str(start) if start.is_dir() else None)
            if d:
                self.set_src(Path(d))

        def on_drop_src(self, paths):
            p = paths[0]
            self.set_src(p if p.is_dir() else p.parent)

        def set_src(self, folder):
            self.src_var.set(str(folder))
            self.src_changed()
            self.detect()

        def vol_changed(self):
            self.src_auto = True
            self.src_var.set("")
            self.data, self.rows = None, []
            self.tree.delete(*self.tree.get_children())
            self.update_pages_hint()

        def update_pages_hint(self):
            v = self.volume()
            try:
                d = fitz.open(str(v))
                n = d.page_count
                d.close()
                self.pages_var.set(f"в томе листов: {n}; например: 12-14 или 7")
            except Exception:
                self.pages_var.set("например: 12-14 или 7")

        def browse_vol(self):
            v = self.volume()
            f = filedialog.askopenfilename(parent=self.win, title="Том (сводный PDF)",
                                           initialdir=str(v.parent) if v.parent.is_dir() else None,
                                           filetypes=[("PDF", "*.pdf")])
            if f:
                self.vol_var.set(str(Path(f)))
                self.detect()

        def browse_new(self):
            v = self.volume()
            f = filedialog.askopenfilename(
                parent=self.win, title="Файл с новыми листами",
                initialdir=str(v.parent) if v.parent.is_dir() else None,
                filetypes=[("Word, Excel, DWG, PDF", "*.doc *.docx *.rtf *.xls *.xlsx *.xlsm *.dwg *.pdf"),
                           ("Все файлы", "*.*")])
            if f:
                self.new_var.set(str(Path(f)))

        def on_drop_vol(self, paths):
            pdfs = [p for p in paths if p.is_file() and p.suffix.lower() == ".pdf"]
            if not pdfs:
                messagebox.showwarning("Том", "Сюда нужно перетащить PDF тома.", parent=self.win)
                return
            self.vol_var.set(str(pdfs[0]))
            self.detect()

        def on_drop_new(self, paths):
            files = [p for p in paths if p.is_file()]
            if files:
                self.new_var.set(str(files[0]))
                self.nb.select(self.man)

        def check_volume(self):
            v = self.volume()
            if not v.is_file() or v.suffix.lower() != ".pdf":
                messagebox.showwarning("Том", "Укажите существующий PDF тома.", parent=self.win)
                return None
            return v

        def confirm_saved(self, items):
            unsaved = find_unsaved(items) if items else []
            text = ("Сохраните открытые документы Word, Excel и AutoCAD, листы которых будут заменены.\n"
                    "В PDF попадёт только сохранённая версия.")
            if unsaved:
                text += "\n\nСейчас НЕ СОХРАНЕНЫ:\n" + "\n".join(unsaved[:10])
            return messagebox.askokcancel("Сохранено ли всё?", text + "\n\nНачать?", parent=self.win,
                                          icon="warning" if unsaved else "question")

        # ---------- автоматически ----------
        def detect(self):
            if self.app.busy:
                return
            v = self.check_volume()
            if v is None:
                return
            self.update_pages_hint()
            src = None if self.src_auto else Path(self.src_var.get().strip().strip('"'))
            if src is not None and not src.is_dir():
                messagebox.showwarning("Папка с исходниками", "Такой папки нет.", parent=self.win)
                return
            try:
                self.data, self.rows, notes, inferred = detect_changes(
                    v, use_dsd=self.app.dsd_var.get(), folder=src, main_folder=self.app.folder_var.get().strip().strip('"'))
                folder = Path(self.data["folder"])
                self.src_var.set(str(folder))
                current = quiet_collect(folder, v.resolve(), volume_base(v), self.app.dsd_var.get())
                self.current_by_title = {title_key(item_title(it)): it for it in current}
            except Exception as e:
                self.data, self.rows = None, []
                self.tree.delete(*self.tree.get_children())
                self.info_var.set(f"Не получилось разобрать том: {e}")
                return
            self.checked = {i for i, r in enumerate(self.rows) if r["status"] == "changed"}
            self.fill()
            for lvl, m in notes:
                self.app.write(self.app.log, m, lvl)
            n = len(self.checked)
            info = (f"Изменённых разделов: {n} из {len(self.rows)}." if n else
                    "Изменений не найдено: все файлы не новее, чем при сборке тома.")
            if notes:
                info += f"  Замечаний: {len(notes)} (см. журнал в главном окне)."
            if inferred:
                info += "  Том собран старой версией, изменения определены по дате тома."
            self.info_var.set(info)

        def fill(self):
            self.tree.delete(*self.tree.get_children())
            for i, r in enumerate(self.rows):
                e = r["entry"]
                cnt = e.get("count", 0)
                pages = (f"{e['start'] + 1}" if cnt == 1 else f"{e['start'] + 1}-{e['start'] + cnt}") if cnt else "-"
                st = r["status"]
                if st == "changed":
                    parts = list(r["changed"]) + [f"{o} -> {n}" for o, n in (r.get("renamed") or {}).items()]
                    if r.get("picked") is not None:
                        parts = [f"выбран вручную: {Path(r['picked']).name}"]
                    status, tag = "изменён: " + ", ".join(parts), "changed"
                elif st == "missing":
                    hint = "" if r["entry"].get("sheets") is not None else " (двойной щелчок: указать файл)"
                    status, tag = "нет файла: " + ", ".join(r["missing"]) + hint, "bad"
                elif st == "nosrc":
                    hint = "" if r["entry"].get("sheets") is not None else " (двойной щелчок: указать файл)"
                    status, tag = "исходный файл не найден в папке" + hint, "bad"
                else:
                    status, tag = "без изменений", "same"
                box = "☑" if i in self.checked else "☐"
                self.tree.insert("", "end", iid=str(i), text=f"{box}  {e['title']}", values=(pages, status), tags=(tag,))

        def on_double(self, event):
            iid = self.tree.identify_row(event.y)
            if iid:
                self.on_row_activate(iid)
            return "break"

        def on_row_activate(self, iid):
            i = int(iid)
            r = self.rows[i]
            if r["status"] in ("missing", "nosrc") or r.get("picked") is not None:
                self.pick_file(i)
            else:
                self.toggle([iid])

        def pick_file(self, i):
            """Вместо «нет файла»: указать файл для раздела вручную (дата в имени может быть любой)."""
            r = self.rows[i]
            e = r["entry"]
            if e.get("sheets") is not None:
                messagebox.showinfo("Файл", "Для блока листов DWG/DSD файл вручную не подставить: "
                                            "положите файлы в папку с прежними именами.", parent=self.win)
                return
            v = self.volume()
            f = filedialog.askopenfilename(
                parent=self.win, title=f"Файл для раздела «{e['title']}»",
                initialdir=str(v.parent) if v.parent.is_dir() else None,
                filetypes=[("Word, Excel, DWG, PDF", "*.doc *.docx *.rtf *.xls *.xlsx *.xlsm *.dwg *.pdf"),
                           ("Все файлы", "*.*")])
            if not f:
                return
            p = Path(f)
            if p.suffix.lower() not in ALL_EXT:
                messagebox.showwarning("Файл", "Поддерживаются Word, Excel, DWG и PDF.", parent=self.win)
                return
            r["picked"] = p
            r["status"] = "changed"
            self.checked.add(i)
            self.fill()
        def toggle(self, iids):
            for iid in iids:
                i = int(iid)
                if self.rows[i]["status"] in ("missing", "nosrc"):
                    continue
                self.checked ^= {i}
                e = self.rows[i]["entry"]
                self.tree.item(iid, text=f"{'☑' if i in self.checked else '☐'}  {e['title']}")

        def run_auto(self):
            if self.app.busy:
                return
            v = self.check_volume()
            if v is None:
                return
            if self.data is None:
                self.detect()
                if self.data is None:
                    return
            plan = []
            for i in sorted(self.checked):
                it = item_from_row(self.rows[i], Path(self.data["folder"]), self.current_by_title)
                if it is not None:
                    plan.append((i, it))
            if not plan:
                messagebox.showinfo("Замена", "Нечего заменять: отметьте хотя бы один раздел.", parent=self.win)
                return
            pre = [m for l, m in preflight([it for _, it in plan], next_version(v)) if l == "error"]
            if pre and not messagebox.askyesno("Есть ошибки", "\n".join(pre[:8]) + "\n\nПродолжить всё равно?",
                                               icon="warning", default="no", parent=self.win):
                return
            if not self.confirm_saved([it for _, it in plan]):
                return
            import copy
            self.app.start_replace(lambda out, plotter, prog, cancel: replace_auto(
                v, copy.deepcopy(self.data), plan, out, plotter, progress=prog, cancel=cancel), v, len(plan))

        # ---------- вручную ----------
        def run_manual(self):
            if self.app.busy:
                return
            v = self.check_volume()
            if v is None:
                return
            m = re.fullmatch(r"\s*(\d+)\s*(?:[-–]\s*(\d+))?\s*", self.range_var.get())
            if not m:
                messagebox.showwarning("Листы тома", "Укажите один лист (7) или диапазон подряд (12-14).",
                                       parent=self.win)
                return
            first = int(m.group(1))
            last = int(m.group(2)) if m.group(2) else first
            first, last = min(first, last), max(first, last)
            try:
                d = fitz.open(str(v))
                n = d.page_count
                d.close()
            except Exception as e:
                messagebox.showerror("Том", f"Не открывается PDF: {e}", parent=self.win)
                return
            if first < 1 or last > n:
                messagebox.showwarning("Листы тома", f"В томе {n} листов, диапазон {first}-{last} не подходит.",
                                       parent=self.win)
                return
            new_file = Path(self.new_var.get().strip().strip('"'))
            if not new_file.is_file():
                messagebox.showwarning("Новый файл", "Укажите существующий файл с новыми листами.", parent=self.win)
                return
            if new_file.suffix.lower() not in ALL_EXT:
                messagebox.showwarning("Новый файл", "Поддерживаются Word, Excel, DWG и PDF.", parent=self.win)
                return
            take = self.take_var.get().strip()
            if take:
                _, bad = parse_numbers(take, 10 ** 6)
                if bad:
                    messagebox.showwarning("Листы нового файла", "Не понял: " + ", ".join(bad), parent=self.win)
                    return
            if new_file.suffix.lower() not in PDF_EXT and not self.confirm_saved([Item(new_file, True)]):
                return
            self.app.start_replace(lambda out, plotter, prog, cancel: replace_manual(
                v, first, last, new_file, take, out, plotter, cancel=cancel), v, 1)

        def after_replace(self, out):
            self.vol_var.set(str(out))
            self.detect()

    class App:
        def __init__(self, root):
            self.root = root
            self.q = queue.Queue()
            self.items = {}       # iid строки -> Item
            self.children = {}    # iid дочерней строки -> (Item, номер листа)
            self.collect_notes = []
            self.busy = False
            self.cancel_flag = False
            self.t_build = 0.0
            self.last_out = None
            self.replace_win = None
            self.settings = load_settings()

            root.title(f"Сводный PDF {VERSION}")
            root.geometry("1100x760")
            root.minsize(900, 600)
            self.theme = self.settings.get("theme", "dark")
            self.setup_fonts()
            set_theme(self.theme)
            root.columnconfigure(0, weight=1)
            root.rowconfigure(2, weight=3)
            root.rowconfigure(3, weight=1)
            root.rowconfigure(5, weight=1)

            # --- верхняя панель ---
            top = ttk.Frame(root, padding=(8, 8, 8, 2))
            top.grid(row=0, column=0, sticky="ew")
            top.columnconfigure(1, weight=1)
            ttk.Label(top, text="Папка:").grid(row=0, column=0, sticky="w")
            self.folder_var = tk.StringVar(value=args.folder or self.settings.get("folder", ""))
            self.folder_entry = ttk.Entry(top, textvariable=self.folder_var)
            self.folder_entry.grid(row=0, column=1, sticky="ew", padx=6)
            self.btn_browse = ttk.Button(top, text="Обзор...", command=self.browse)
            self.btn_browse.grid(row=0, column=2)
            self.btn_refresh = ttk.Button(top, text="Обновить список", command=self.refresh)
            self.btn_refresh.grid(row=0, column=3, padx=(6, 0))
            self.help_win = None
            ttk.Button(top, text="Инструкция (F1)", command=self.show_help).grid(row=0, column=4, padx=(6, 0))
            root.bind_all("<F1>", lambda e: self.show_help())

            opt = ttk.Frame(root, padding=(8, 2, 8, 2))
            opt.grid(row=1, column=0, sticky="ew")
            ttk.Label(opt, text="Имя файла:").grid(row=0, column=0, sticky="w")
            self.name_var = tk.StringVar(value="Сводный")
            ttk.Entry(opt, textvariable=self.name_var, width=28).grid(row=0, column=1, padx=6)
            ttk.Label(opt, text="Плоттер:").grid(row=0, column=2, sticky="w", padx=(12, 0))
            self.plotter_var = tk.StringVar(value=args.plotter or self.settings.get("plotter", PLOTTER))
            ttk.Entry(opt, textvariable=self.plotter_var, width=26).grid(row=0, column=3, padx=6)
            self.dsd_var = tk.BooleanVar(value=not args.no_dsd)
            ttk.Checkbutton(opt, text="Использовать DSD", variable=self.dsd_var,
                            command=self.refresh).grid(row=0, column=4, padx=(12, 0))
            global DECOLOR
            DECOLOR = bool(self.settings.get("decolor", True)) and not args.no_decolor
            self.decolor_var = tk.BooleanVar(value=DECOLOR)
            self.chk_decolor = ttk.Checkbutton(
                opt, text="Цветные СО и ВОР печатать нецветными", variable=self.decolor_var, command=self.on_decolor)
            self.chk_decolor.grid(row=1, column=0, columnspan=4, sticky="w", pady=(4, 0))
            self.btn_theme = ttk.Button(opt, text="Тема", width=9, command=self.toggle_theme)
            self.btn_theme.grid(row=1, column=4, padx=(12, 0), pady=(4, 0), sticky="w")
            opt.columnconfigure(4, weight=1)

            # --- список ---
            mid = ttk.Frame(root, padding=(8, 4, 8, 4))
            mid.grid(row=2, column=0, sticky="nsew")
            mid.columnconfigure(0, weight=1)
            mid.rowconfigure(0, weight=1)
            cols = ("kind", "count", "note")
            self.tree = ttk.Treeview(mid, columns=cols, selectmode="extended", show="tree headings")
            self.tree.heading("#0", text="Файл (двойной щелчок или пробел: вкл/выкл)")
            self.tree.heading("kind", text="Тип")
            self.tree.heading("count", text="Листов")
            self.tree.heading("note", text="Примечание")
            self.tree.column("#0", width=520, stretch=True)
            self.tree.column("kind", width=70, stretch=False)
            self.tree.column("count", width=70, stretch=False, anchor="e")
            self.tree.column("note", width=300, stretch=True)
            sb = ttk.Scrollbar(mid, orient="vertical", command=self.tree.yview)
            self.tree.configure(yscrollcommand=sb.set)
            self.tree.grid(row=0, column=0, sticky="nsew")
            sb.grid(row=0, column=1, sticky="ns")
            self.tree.bind("<Double-1>", self.on_double)
            self.tree.bind("<space>", self.on_space)

            side = ttk.Frame(mid, padding=(8, 0, 0, 0))
            side.grid(row=0, column=2, sticky="n")
            self.btn_up = ttk.Button(side, text="Вверх", width=18, command=lambda: self.move(-1))
            self.btn_down = ttk.Button(side, text="Вниз", width=18, command=lambda: self.move(1))
            self.btn_toggle = ttk.Button(side, text="Вкл / выкл", width=18, command=self.toggle_selected)
            self.btn_sheets = ttk.Button(side, text="Загрузить листы DWG", width=18, command=self.load_sheets)
            for b in (self.btn_up, self.btn_down, self.btn_toggle, self.btn_sheets):
                b.pack(pady=2)

            # --- замечания ---
            self.notes_frame = ttk.LabelFrame(root, text="Замечания до печати", padding=4)
            self.notes_frame.grid(row=3, column=0, sticky="nsew", padx=8, pady=4)
            self.notes_frame.columnconfigure(0, weight=1)
            self.notes_frame.rowconfigure(0, weight=1)
            self.notes = tk.Text(self.notes_frame, height=6, wrap="word", state="disabled")
            nsb = ttk.Scrollbar(self.notes_frame, orient="vertical", command=self.notes.yview)
            self.notes.configure(yscrollcommand=nsb.set)
            self.notes.grid(row=0, column=0, sticky="nsew")
            nsb.grid(row=0, column=1, sticky="ns")

            # --- запуск ---
            run = ttk.Frame(root, padding=(8, 2, 8, 2))
            run.grid(row=4, column=0, sticky="ew")
            run.columnconfigure(4, weight=1)
            self.btn_build = ttk.Button(run, text="Собрать PDF", command=self.start_build,
                                        style="Accent.TButton")
            self.btn_build.grid(row=0, column=0)
            self.btn_cancel = ttk.Button(run, text="Отмена", command=self.cancel, state="disabled")
            self.btn_cancel.grid(row=0, column=1, padx=6)
            self.btn_show = ttk.Button(run, text="Показать файл", command=self.show_file, state="disabled")
            self.btn_show.grid(row=0, column=2)
            self.btn_replace = ttk.Button(run, text="Заменить листы...", command=self.open_replace)
            self.btn_replace.grid(row=0, column=3, padx=6)
            self.status_var = tk.StringVar(value="")
            ttk.Label(run, textvariable=self.status_var).grid(row=0, column=4, sticky="e")
            self.upd_label = ttk.Label(run, text="", cursor="hand2")
            self.upd_label.grid(row=0, column=5, padx=(16, 0), sticky="e")
            self.progress = ttk.Progressbar(run, mode="determinate")
            self.progress.grid(row=1, column=0, columnspan=6, sticky="ew", pady=(4, 0))

            # --- журнал ---
            logf = ttk.LabelFrame(root, text="Журнал", padding=4)
            logf.grid(row=5, column=0, sticky="nsew", padx=8, pady=(4, 8))
            logf.columnconfigure(0, weight=1)
            logf.rowconfigure(0, weight=1)
            self.log = tk.Text(logf, height=7, wrap="word", state="disabled")
            lsb = ttk.Scrollbar(logf, orient="vertical", command=self.log.yview)
            self.log.configure(yscrollcommand=lsb.set)
            self.log.grid(row=0, column=0, sticky="nsew")
            lsb.grid(row=0, column=1, sticky="ns")

            self.locked = [self.folder_entry, self.btn_browse, self.btn_refresh, self.btn_up, self.btn_down,
                           self.btn_toggle, self.btn_sheets, self.btn_build, self.chk_decolor]

            self.apply_theme()
            if args.sv_theme and theme["sv"] is None:
                self.write(self.log, f"ВНИМАНИЕ: тема sv-ttk недоступна ({theme['error']})", "warn")
            if dnd["ok"]:
                for w in self.all_widgets(root):
                    self.enable_drop(w, self.on_drop_main)
            else:
                how = ("пересоберите exe с ключом --collect-all tkinterdnd2"
                       if getattr(sys, "frozen", False) else "установите пакет: python -m pip install tkinterdnd2")
                self.write(self.log, f"ВНИМАНИЕ: перетаскивание папки в окно недоступно ({dnd['error']}). {how}. "
                                     f"Кнопка «Обзор» работает как обычно.", "warn")
            root.protocol("WM_DELETE_WINDOW", self.on_close)
            root.after(120, self.poll)
            threading.Thread(target=self.check_update, daemon=True).start()
            if self.folder_var.get() and Path(self.folder_var.get().strip('"')).is_dir():
                root.after(200, self.refresh)
            else:
                self.show_notes([])

        # ---------------- оформление ----------------
        def setup_fonts(self):
            for name in ("TkDefaultFont", "TkTextFont", "TkHeadingFont", "TkMenuFont"):
                try:
                    tkfont.nametofont(name).configure(family="Segoe UI", size=10)
                except Exception:
                    pass

        def palette(self):
            if self.theme == "dark":
                return {"text_bg": "#232323", "fg": "#f0f0f0", "error": "#ff6b6b", "warn": "#ffb454",
                        "ok": "#6fcf97", "off": "#777777", "link": "#57c8ff"}
            return {"text_bg": "#ffffff", "fg": "#1c1c1c", "error": "#b00020", "warn": "#a15c00",
                    "ok": "#2e7d32", "off": "#9a9a9a", "link": "#0b5cad"}

        def apply_theme(self):
            set_theme(self.theme)
            c = self.palette()
            ttk.Style().configure("Treeview", rowheight=28)
            for w in (self.notes, self.log):
                w.configure(bg=c["text_bg"], fg=c["fg"], insertbackground=c["fg"], relief="flat",
                            padx=8, pady=6, highlightthickness=0, borderwidth=0)
                w.tag_configure("error", foreground=c["error"])
                w.tag_configure("warn", foreground=c["warn"])
                w.tag_configure("ok", foreground=c["ok"])
            self.tree.tag_configure("off", foreground=c["off"])
            self.tree.tag_configure("stale", foreground=c["warn"])
            self.upd_label.configure(foreground=c["link"])
            self.btn_theme.configure(text="Светлая" if self.theme == "dark" else "Тёмная")
            for child in self.root.winfo_children():  # уже открытые окна
                if isinstance(child, tk.Toplevel):
                    child.configure(bg=ttk.Style().lookup(".", "background"))
            self.dark_titlebar()

        def toggle_theme(self):
            self.theme = "light" if self.theme == "dark" else "dark"
            self.settings["theme"] = self.theme
            save_settings(self.settings)
            self.apply_theme()

        def dark_titlebar(self):
            """Тёмная заголовочная полоса окна в Windows 10/11 (если система это умеет)."""
            try:
                import ctypes
                self.root.update_idletasks()
                hwnd = ctypes.windll.user32.GetParent(self.root.winfo_id())
                val = ctypes.c_int(1 if self.theme == "dark" else 0)
                for attr in (20, 19):
                    ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(val), ctypes.sizeof(val))
            except Exception:
                pass

        # ---------------- инструкция ----------------
        def show_help(self):
            if self.help_win is not None and self.help_win.winfo_exists():
                self.help_win.deiconify()
                self.help_win.lift()
                return
            c = self.palette()
            win = self.help_win = tk.Toplevel(self.root)
            win.title(f"Инструкция, версия {VERSION}")
            win.geometry("820x640")
            win.minsize(480, 360)
            box = tk.Text(win, wrap="word", bg=c["text_bg"], fg=c["fg"], relief="flat", padx=16, pady=12,
                          highlightthickness=0, font=("Segoe UI", 10))
            sb = ttk.Scrollbar(win, orient="vertical", command=box.yview)
            box.configure(yscrollcommand=sb.set)
            sb.pack(side="right", fill="y")
            box.pack(side="left", fill="both", expand=True)
            box.tag_configure("h", font=("Segoe UI", 12, "bold"), spacing1=12, spacing3=4)
            for line in HELP_TEXT.strip().split("\n"):
                if line.startswith("# "):
                    box.insert("end", line[2:] + "\n", "h")
                elif line:
                    box.insert("end", line + "\n")
            box.configure(state="disabled")
            win.bind("<Escape>", lambda e: win.destroy())

        # ---------------- служебное ----------------
        def write(self, widget, text, tag=None):
            widget.configure(state="normal")
            widget.insert("end", text + "\n", tag or ())
            widget.see("end")
            widget.configure(state="disabled")

        def gui_log(self, msg):
            self.q.put(("log", str(msg)))

        def folder(self):
            return Path(self.folder_var.get().strip().strip('"'))

        def out_path(self):
            raw = re.sub(r'[<>:"/\\|?*]', "_", self.name_var.get().strip() or "Сводный")
            if not raw.lower().endswith(".pdf"):
                raw += ".pdf"
            return self.folder() / raw

        def set_busy(self, busy):
            self.busy = busy
            for w in self.locked:
                w.configure(state="disabled" if busy else "normal")
            self.btn_cancel.configure(state="normal" if busy else "disabled")
            if self.replace_win is not None:
                try:
                    self.replace_win.set_busy(busy)
                except Exception:
                    self.replace_win = None

        # ---------------- перетаскивание ----------------
        def all_widgets(self, w):
            yield w
            for ch in w.winfo_children():
                yield from self.all_widgets(ch)

        def enable_drop(self, widget, handler):
            """Разрешает бросать на виджет файлы/папки. handler получает список Path."""
            if not dnd["ok"]:
                return

            def on_drop(e):
                try:
                    paths = [Path(x) for x in self.root.tk.splitlist(e.data)]
                except Exception:
                    paths = []
                if paths:  # обработка после выхода из события, иначе диалоги подвешивают Проводник
                    self.root.after(10, lambda: handler(paths))
                return e.action

            try:
                widget.drop_target_register(dnd["files"])
                widget.dnd_bind("<<Drop>>", on_drop)
            except Exception:
                pass

        def on_drop_main(self, paths):
            if self.busy:
                self.status_var.set("Идёт работа, дождитесь окончания")
                return
            p = paths[0]
            folder = p if p.is_dir() else p.parent
            if not folder.is_dir():
                return
            self.folder_var.set(str(folder))
            self.write(self.log, f"Папка: {folder}")
            self.refresh()

        # ---------------- замена листов ----------------
        def default_volume(self):
            folder = self.folder()
            if not str(folder) or not folder.is_dir():
                return None
            base = volume_base(self.out_path())
            found = find_volume(folder, base)
            if found:
                return found
            above = find_volume(folder.resolve().parent, base)  # том вынесли папкой выше
            if above:
                try:
                    doc = fitz.open(str(above))
                    try:
                        data = read_map(doc)
                    finally:
                        doc.close()
                    if data and Path(data.get("folder", "")).name == folder.name:  # том именно этой папки
                        return above
                except Exception:
                    pass
            return None

        def open_replace(self):
            if self.replace_win is not None:
                try:
                    self.replace_win.win.deiconify()
                    self.replace_win.win.lift()
                    return
                except Exception:
                    self.replace_win = None
            self.replace_win = ReplaceDialog(self)

        def start_replace(self, func, vol, total):
            out = next_version(vol)
            self.settings["plotter"] = self.plotter_var.get()
            save_settings(self.settings)
            plotter = self.plotter_var.get().strip() or PLOTTER
            self.last_out = out
            self.cancel_flag = False
            self.set_busy(True)
            self.btn_show.configure(state="disabled")
            self.progress.configure(maximum=total, value=0)
            self.t_build = time.perf_counter()
            del PROBLEMS[:]
            self.write(self.log, f"Замена листов: {vol.name} -> {out.name}")
            threading.Thread(target=self.replace_worker, args=(func, out, plotter), daemon=True).start()
            self.tick()

        def replace_worker(self, func, out, plotter):
            def prog(done, total, name):
                self.q.put(("progress", done, total, name))
            try:
                self.q.put(("replace_done", func(out, plotter, prog, lambda: self.cancel_flag), None))
            except Exception as e:
                self.q.put(("replace_done", None, e))

        def finish_replace(self, res, err):
            elapsed = fmt_time(time.perf_counter() - self.t_build)
            self.set_busy(False)
            self.t_build = 0.0
            self.progress.configure(value=0)
            problems = list(PROBLEMS)
            parent = self.replace_win.win if self.replace_win is not None else self.root
            if err is not None:
                self.status_var.set("Ошибка")
                self.write(self.log, f"ОШИБКА: {err}", "error")
                messagebox.showerror("Замена не удалась", str(err), parent=parent)
                return
            if res is None:
                self.status_var.set("Отменено")
                self.write(self.log, "Замена отменена, том не изменён.", "warn")
                return
            self.status_var.set(f"Готово за {elapsed}")
            self.btn_show.configure(state="normal")
            if res["mode"] == "auto":
                summary = (f"Готово: {self.last_out}\n"
                           f"Заменено разделов: {res['ok']} из {res['total']}\n" +
                           "".join(f"   {c}\n" for c in res["changes"][:12]) +
                           f"Листов в томе: {res['pages']}\nВремя: {fmt_time(res['seconds'])}")
            else:
                rng = str(res["first"]) if res["first"] == res["last"] else f"{res['first']}-{res['last']}"
                summary = (f"Готово: {self.last_out}\n"
                           f"Листы {rng} заменены листами из {res['source']} ({res['inserted']} шт.)\n"
                           f"Листов в томе: {res['pages']}\nВремя: {fmt_time(res['seconds'])}")
            self.write(self.log, "\n" + summary, "ok")
            if problems:
                self.write(self.log, "Замечания:", "warn")
                for m in problems:
                    self.write(self.log, " - " + m, "error" if m.startswith("ОШИБКА") else "warn")
                summary += f"\n\nЗамечаний: {len(problems)} (см. журнал)"
            messagebox.showinfo("Готово", summary, parent=parent)
            if self.replace_win is not None:
                try:
                    self.replace_win.after_replace(self.last_out)
                except Exception:
                    pass

        # ---------------- список ----------------
        def browse(self):
            d = filedialog.askdirectory(initialdir=self.folder_var.get() or None, title="Папка с файлами тома")
            if d:
                self.folder_var.set(str(Path(d)))
                self.refresh()

        def on_decolor(self):
            global DECOLOR
            DECOLOR = self.decolor_var.get()
            self.settings["decolor"] = DECOLOR
            save_settings(self.settings)
            self.refresh()
        def refresh(self):
            if self.busy:
                return
            folder = self.folder()
            if not folder.is_dir():
                messagebox.showwarning("Папка", "Укажите существующую папку.")
                return
            global LOG
            old_log = LOG
            LOG = lambda m: None
            del PROBLEMS[:]
            try:
                out = self.out_path()
                items = collect(folder, out, out.stem.lower(), use_dsd=self.dsd_var.get())
                self.collect_notes = [("error" if m.startswith("ОШИБКА") else "warn", m) for m in PROBLEMS]
            except Exception as e:
                items = []
                self.collect_notes = [("error", f"ОШИБКА: не удалось прочитать папку: {e}")]
            finally:
                LOG = old_log
            self.settings["folder"] = str(folder)
            self.fill_tree(items)
            self.update_notes()
            self.status_var.set(f"Файлов в списке: {len(items)}")

        def fill_tree(self, items):
            self.tree.delete(*self.tree.get_children())
            self.items.clear()
            self.children.clear()
            for n, it in enumerate(items):
                iid = f"i{n}"
                self.items[iid] = it
                self.tree.insert("", "end", iid=iid, text="", values=("", "", ""))
                self.paint_item(iid)
                if it.sheets is not None:
                    self.fill_sheets(iid, it)

        def fill_sheets(self, iid, it):
            for ch in self.tree.get_children(iid):
                self.tree.delete(ch)
                self.children.pop(ch, None)
            for k, (dwg, layout) in enumerate(it.sheets):
                cid = f"{iid}s{k}"
                self.children[cid] = (it, k)
                self.tree.insert(iid, "end", iid=cid, text="", values=("лист", "", ""))
                self.paint_sheet(cid)
            self.tree.item(iid, open=False)

        def kind_of(self, it):
            if it.is_dsd:
                return "DSD"
            ext = it.path.suffix.lower()
            if ext in WORD_EXT:
                return "Word"
            if ext in EXCEL_EXT:
                return "Excel"
            if ext in DWG_EXT:
                return "DWG"
            return "PDF"

        def paint_item(self, iid):
            it = self.items[iid]
            box = "\u2611" if it.enabled else "\u2610"
            note = []
            if it.conv and not it.is_dsd and it.sheets is None:
                note.append("конвертация")
                if it.decolor:
                    note.append("цветной файл: в PDF нецветный")
            if it.stale is not None:
                note.append(f"PDF старше исходника ({it.stale.name})")
            count = ""
            if it.sheets is not None:
                count = f"{len(it.active_sheets())}/{len(it.sheets)}"
                if it.is_dsd:
                    note.append("печать по DSD")
            tags = []
            if not it.enabled:
                tags.append("off")
            elif it.stale is not None:
                tags.append("stale")
            self.tree.item(iid, text=f"{box} {it.path.name}",
                           values=(self.kind_of(it), count, "; ".join(note)), tags=tags)

        def paint_sheet(self, cid):
            it, k = self.children[cid]
            dwg, layout = it.sheets[k]
            box = "\u2610" if k in it.skip else "\u2611"
            text = f"{box} {layout}" + (f"   ({dwg.name})" if it.is_dsd else "")
            off = (k in it.skip) or not it.enabled
            self.tree.item(cid, text=text, tags=["off"] if off else [])

        def on_double(self, event):
            iid = self.tree.identify_row(event.y)
            if iid:
                self.tree.selection_set(iid)
                self.toggle_selected()
            return "break"

        def on_space(self, event):
            self.toggle_selected()
            return "break"

        def toggle_selected(self):
            if self.busy:
                return
            for iid in self.tree.selection():
                if iid in self.items:
                    it = self.items[iid]
                    it.enabled = not it.enabled
                    self.paint_item(iid)
                    for ch in self.tree.get_children(iid):
                        self.paint_sheet(ch)
                elif iid in self.children:
                    it, k = self.children[iid]
                    if k in it.skip:
                        it.skip.discard(k)
                    else:
                        it.skip.add(k)
                    self.paint_sheet(iid)
                    parent = self.tree.parent(iid)
                    if parent:
                        self.paint_item(parent)
            self.update_notes()

        def move(self, delta):
            if self.busy:
                return
            sel = [i for i in self.tree.selection() if i in self.items]
            if not sel:
                return
            sel.sort(key=self.tree.index, reverse=delta > 0)
            for iid in sel:
                idx = self.tree.index(iid) + delta
                if 0 <= idx < len(self.tree.get_children("")):
                    self.tree.move(iid, "", idx)
            self.tree.see(sel[0])

        def ordered_items(self):
            return [self.items[i] for i in self.tree.get_children("") if self.items[i].enabled]

        # ---------------- замечания ----------------
        def all_notes(self):
            res = list(self.collect_notes)
            res.extend(preflight(self.ordered_items(), self.out_path()))
            seen, uniq = set(), []
            for lvl, msg in res:  # одно и то же из двух источников показываем один раз
                if msg not in seen:
                    seen.add(msg)
                    uniq.append((lvl, msg))
            return uniq

        def update_notes(self):
            self.show_notes(self.all_notes() if self.items else [])

        def show_notes(self, notes):
            self.notes.configure(state="normal")
            self.notes.delete("1.0", "end")
            self.notes.configure(state="disabled")
            errs = sum(1 for l, _ in notes if l == "error")
            warns = len(notes) - errs
            self.notes_frame.configure(text=f"Замечания до печати: ошибок {errs}, предупреждений {warns}")
            if not notes:
                self.write(self.notes, "Замечаний нет." if self.items else "Выберите папку.", "ok")
                return
            for lvl, msg in sorted(notes, key=lambda t: t[0] != "error"):
                self.write(self.notes, msg, lvl)

        # ---------------- листы DWG ----------------
        def load_sheets(self):
            if self.busy:
                return
            sel = [i for i in self.tree.selection() if i in self.items]
            targets = [i for i in sel if self.items[i].sheets is None
                       and self.items[i].path.suffix.lower() in DWG_EXT]
            if not targets:
                messagebox.showinfo("Листы DWG", "Выберите в списке один или несколько обычных DWG-файлов "
                                                  "(не блок DSD) и нажмите кнопку ещё раз.")
                return
            self.set_busy(True)
            self.status_var.set("Читаю листы из AutoCAD...")
            threading.Thread(target=self.load_sheets_worker, args=(targets,), daemon=True).start()

        def load_sheets_worker(self, iids):
            co = False
            try:
                import pythoncom
                pythoncom.CoInitialize()
                co = True
            except Exception:
                pass
            app, started = None, False
            try:
                app, started = get_autocad()
                for iid in iids:
                    try:
                        names = list_layouts(app, self.items[iid].path)
                        self.q.put(("layouts", iid, names))
                    except Exception as e:
                        self.q.put(("log", f"ОШИБКА: не удалось прочитать листы {self.items[iid].path.name}: {e}"))
            except Exception as e:
                self.q.put(("log", f"ОШИБКА: AutoCAD недоступен: {e}"))
            finally:
                if app is not None and started:
                    try:
                        app.Quit()
                    except Exception:
                        pass
                if co:
                    try:
                        pythoncom.CoUninitialize()
                    except Exception:
                        pass
                self.q.put(("layouts_done",))

        # ---------------- сборка ----------------
        def start_build(self):
            if self.busy:
                return
            items = self.ordered_items()
            out = self.out_path()
            notes = self.all_notes()
            errors = [m for l, m in notes if l == "error"]
            if not items:
                messagebox.showinfo("Сборка", "Нечего собирать: включите хотя бы один файл.")
                return
            if errors:
                shown = "\n".join(errors[:8]) + ("\n..." if len(errors) > 8 else "")
                if not messagebox.askyesno("Есть ошибки",
                                           f"До печати найдены ошибки:\n\n{shown}\n\nПродолжить всё равно?",
                                           icon="warning", default="no"):
                    return
            unsaved = find_unsaved(items)
            text = ("Перед печатью сохраните открытые документы Word, Excel и AutoCAD из этой сборки.\n"
                    "В PDF попадёт только сохранённая версия файлов.")
            if unsaved:
                text += "\n\nСейчас НЕ СОХРАНЕНЫ:\n" + "\n".join(unsaved[:10])
            if not messagebox.askokcancel("Сохранено ли всё?", text + "\n\nНачать печать?",
                                          icon="warning" if unsaved else "question"):
                return
            final = unique_output(out)
            if final != out:
                self.write(self.log, f"Файл {out.name} уже есть, сохраню как {final.name}")
            self.settings["plotter"] = self.plotter_var.get()
            save_settings(self.settings)
            self.last_out = final
            self.cancel_flag = False
            self.set_busy(True)
            self.btn_show.configure(state="disabled")
            self.progress.configure(maximum=len(items), value=0)
            self.t_build = time.perf_counter()
            del PROBLEMS[:]
            plotter = self.plotter_var.get().strip() or PLOTTER
            threading.Thread(target=self.build_worker, args=(items, final, plotter), daemon=True).start()
            self.tick()

        def build_worker(self, items, out, plotter):
            def prog(done, total, name):
                self.q.put(("progress", done, total, name))
            try:
                res = build(items, out, plotter, progress=prog, cancel=lambda: self.cancel_flag)
                self.q.put(("done", res, None))
            except Exception as e:
                self.q.put(("done", None, e))

        def cancel(self):
            self.cancel_flag = True
            self.status_var.set("Отмена после текущего файла...")

        def tick(self):
            if self.busy and self.t_build:
                self.root.after(1000, self.tick)
                cur = self.status_var.get().split(" | ")[0]
                if not cur.startswith("Отмена"):
                    self.status_var.set(f"{cur} | {fmt_time(time.perf_counter() - self.t_build)}")

        def show_file(self):
            if self.last_out and Path(self.last_out).exists():
                try:
                    subprocess.Popen(["explorer", "/select,", str(self.last_out)])
                except Exception:
                    os.startfile(str(Path(self.last_out).parent))

        # ---------------- очередь сообщений ----------------
        def poll(self):
            try:
                while True:
                    msg = self.q.get_nowait()
                    kind = msg[0]
                    if kind == "log":
                        tag = "error" if msg[1].startswith("ОШИБКА") else ("warn" if msg[1].startswith("ВНИМАНИЕ") else None)
                        self.write(self.log, msg[1], tag)
                    elif kind == "progress":
                        _, done, total, name = msg
                        self.progress.configure(value=done)
                        self.status_var.set(f"Файл {min(done + 1, total)} из {total}: {name}" if name else "Сохраняю PDF...")
                    elif kind == "layouts":
                        _, iid, names = msg
                        it = self.items[iid]
                        it.sheets = [(it.path, n) for n in names]
                        it.skip = set()
                        self.fill_sheets(iid, it)
                        self.paint_item(iid)
                        self.tree.item(iid, open=True)
                        self.write(self.log, f"{it.path.name}: загружено листов {len(names)}")
                    elif kind == "layouts_done":
                        self.set_busy(False)
                        self.status_var.set("")
                        self.update_notes()
                    elif kind == "update":
                        _, ver, url, body = msg
                        self.upd_label.configure(text=f"Доступна версия {ver}, скачать")
                        self.upd_label.bind("<Button-1>", lambda e, u=url: webbrowser.open(u))
                        if self.settings.get("skip_version") != ver:
                            self.show_update_dialog(ver, url, body)
                    elif kind == "done":
                        self.finish(msg[1], msg[2])
                    elif kind == "replace_done":
                        self.finish_replace(msg[1], msg[2])
            except queue.Empty:
                pass
            self.root.after(120, self.poll)

        def finish(self, res, err):
            elapsed = fmt_time(time.perf_counter() - self.t_build)
            self.set_busy(False)
            self.t_build = 0.0
            self.progress.configure(value=0)
            problems = [m for m in PROBLEMS]
            if err is not None:
                self.status_var.set("Ошибка")
                self.write(self.log, f"ОШИБКА: {err}", "error")
                messagebox.showerror("Сборка не удалась", str(err))
                return
            if res is None:
                self.status_var.set("Отменено")
                self.write(self.log, "Сборка отменена.", "warn")
                return
            self.status_var.set(f"Готово за {elapsed}")
            self.btn_show.configure(state="normal")
            summary = (f"Готово: {self.last_out}\n"
                       f"Добавлено файлов: {res['ok']} из {res['total']}\n"
                       f"Листов в сводном PDF: {res['pages']}\n"
                       f"Время сборки: {fmt_time(res['seconds'])}")
            self.write(self.log, "\n" + summary, "ok")
            if problems:
                self.write(self.log, "Замечания по ходу сборки:", "warn")
                for m in problems:
                    self.write(self.log, " - " + m, "error" if m.startswith("ОШИБКА") else "warn")
                summary += f"\n\nЗамечаний по ходу сборки: {len(problems)} (см. журнал)"
            messagebox.showinfo("Готово", summary)

        # ---------------- прочее ----------------
        def show_update_dialog(self, ver, url, body):
            """Окно «Доступна новая версия»: скачать, напомнить позже или пропустить эту версию."""
            win = tk.Toplevel(self.root)
            self.update_win = win
            win.title("Доступно обновление")
            win.transient(self.root)
            win.resizable(False, False)
            frm = ttk.Frame(win, padding=14)
            frm.pack(fill="both", expand=True)
            ttk.Label(frm, text=f"Вышла новая версия {ver}", font=("", 11, "bold")).pack(anchor="w")
            ttk.Label(frm, text=f"У вас установлена версия {VERSION}.").pack(anchor="w", pady=(2, 8))
            notes = (body or "").strip()
            if notes:
                ttk.Label(frm, text="Что нового:").pack(anchor="w")
                c = self.palette()
                box = tk.Text(frm, width=60, height=8, wrap="word", bg=c["text_bg"], fg=c["fg"],
                              relief="flat", padx=8, pady=6, highlightthickness=0)
                box.insert("1.0", notes[:1500] + ("..." if len(notes) > 1500 else ""))
                box.configure(state="disabled")
                box.pack(pady=(2, 8))

            def download():
                webbrowser.open(url)
                win.destroy()

            def skip():
                self.settings["skip_version"] = ver
                save_settings(self.settings)
                win.destroy()

            row = ttk.Frame(frm)
            row.pack(anchor="e")
            ttk.Button(row, text="Скачать", command=download).pack(side="left", padx=2)
            ttk.Button(row, text="Напомнить позже", command=win.destroy).pack(side="left", padx=2)
            ttk.Button(row, text="Пропустить эту версию", command=skip).pack(side="left", padx=2)
            win.bind("<Escape>", lambda e: win.destroy())

        def check_update(self):
            try:
                ver, url, body = fetch_latest_release()
                if ver and version_tuple(ver) > version_tuple(VERSION):
                    self.q.put(("update", ver.lstrip("vV"), url, body))
            except Exception:
                pass  # нет сети, приватный репозиторий и т.п.: молча пропускаем

        def on_close(self):
            if self.busy and not messagebox.askyesno("Закрыть", "Идёт работа. Закрыть окно всё равно?"):
                return
            save_settings(self.settings)
            self.root.destroy()

    try:
        from tkinterdnd2 import TkinterDnD, DND_FILES
        root = TkinterDnD.Tk()
        dnd["ok"], dnd["files"] = True, DND_FILES
    except Exception as e:  # пакета нет, или он не попал в exe
        dnd["error"] = f"{type(e).__name__}: {e}"
        root = tk.Tk()
    app = App(root)
    LOG = app.gui_log
    root.mainloop()

# ---------------------------------------------------------------------------
# Точка входа
# ---------------------------------------------------------------------------

def parse_args():
    p = argparse.ArgumentParser(description="Сборка сводного PDF тома РД")
    p.add_argument("folder", nargs="?", help="Папка с файлами (в окне подставится сама)")
    p.add_argument("-o", "--output", help="Итоговый PDF (только для --cli)")
    p.add_argument("--cli", action="store_true", help="Работать в консоли, без окна")
    p.add_argument("--dry-run", action="store_true", help="Только показать список и порядок (консоль)")
    p.add_argument("--no-prompt", action="store_true", help="Консоль: не задавать вопросов")
    p.add_argument("--no-pause", action="store_true", help="Консоль: не ждать Enter в конце")
    p.add_argument("--no-dsd", action="store_true", help="Не использовать DSD, печатать все листы каждого DWG")
    p.add_argument("--no-select", action="store_true", help="Консоль: не предлагать убрать файлы из списка")
    p.add_argument("--no-decolor", action="store_true", help="Не переводить цветные СО и ВОР в нецветные при печати")
    p.add_argument("--probe-so", default=None, metavar="СО.xls", help="Проверить цветную СО без записи: листы, цветные строки, макрос кнопки")
    p.add_argument("--so-macro", default="", metavar="ИмяМакроса", help="Макрос формирования листов СО вручную (если не находится по кнопке)")
    p.add_argument("--sv-theme", action="store_true", help="Прежнее оформление sv-ttk")
    p.add_argument("--plotter", default=None, help=f'Плоттер AutoCAD для DWG (по умолчанию "{PLOTTER}")')
    return p.parse_args()


if __name__ == "__main__":
    args = parse_args()
    DECOLOR = not args.no_decolor
    SO_MACRO = args.so_macro or ""
    if args.probe_so:
        probe_so(args.probe_so)
        sys.exit(0)
    cli = args.cli or args.dry_run
    code = 0
    try:
        if cli:
            if not args.folder:
                sys.exit("Укажите папку после ключа --cli, например: merge_to_pdf.py D:\\Том\\Папка --cli")
            if args.plotter is None:
                args.plotter = PLOTTER
            main_cli(args)
        else:
            run_gui(args)
    except SystemExit as e:
        if isinstance(e.code, str):
            print(e.code)
            code = 1
        else:
            code = e.code or 0
    except Exception:
        err = traceback.format_exc()
        print(err, file=sys.stderr)
        code = 1
        if not cli:
            try:
                from tkinter import messagebox
                messagebox.showerror("Ошибка программы", err[-1500:])
            except Exception:
                pass
    if cli:
        pause()
    sys.exit(code)
