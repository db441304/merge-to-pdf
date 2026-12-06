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
# Нужен установленный MS Office и AutoCAD (для DWG).
import argparse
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


def warn(msg: str):
    """Печатает замечание сразу и запоминает для итоговой сводки."""
    print(msg)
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


class Item:
    """Элемент сборки: обычный файл или блок листов по DSD (sheets = [(Path DWG, имя листа), ...])."""
    __slots__ = ("path", "conv", "stale", "sheets", "key")

    def __init__(self, path, conv, stale=None, sheets=None, key=None):
        self.path = path
        self.conv = conv
        self.stale = stale
        self.sheets = sheets
        self.key = key if key is not None else sort_key(path)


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
                warn(f"ВНИМАНИЕ: {dsd.name} ссылается на {name} (листов: {n}), такого файла в папке нет, эти листы пропущены")
            if has_setup:
                warn(f"ВНИМАНИЕ: в {dsd.name} заданы настройки листов (Setup), они не применяются: печать по настройкам листа в самом DWG")
            if not sheets:
                warn(f"ВНИМАНИЕ: {dsd.name}: ни один DWG из списка не найден в папке, DSD не используется")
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


def word_to_pdf(app, src: Path, dst: Path):
    doc = app.Documents.Open(str(src), ReadOnly=True)
    try:
        doc.ExportAsFixedFormat(str(dst), 17)  # 17 = wdExportFormatPDF
    finally:
        doc.Close(False)


def excel_to_pdfs(app, src: Path, tmp: Path):
    """Выгружает из книги только листы «На печать». Возвращает список PDF."""
    wb = app.Workbooks.Open(str(src), ReadOnly=True)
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
        print("Запускаю AutoCAD, жду готовности (до минуты)...")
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
        print(f"   {dwg.name}: листов {len(lst)}")
        res = dwg_plot(app, dwg, tmp, plotter, wanted=[l for _, l in lst], tag=tag)
        for (idx, _), (_, pdf) in zip(lst, res):
            if pdf:
                got[idx] = pdf
    return [got[i] for i in sorted(got)]


def main():
    p = argparse.ArgumentParser()
    p.add_argument("folder", help="Папка с файлами")
    p.add_argument("-o", "--output", help="Итоговый PDF (по умолчанию спрашивается имя, Enter = <папка>\\Сводный.pdf)")
    p.add_argument("--dry-run", action="store_true", help="Только показать список и порядок")
    p.add_argument("--no-prompt", action="store_true", help="Не спрашивать имя файла")
    p.add_argument("--no-pause", action="store_true", help="Не ждать Enter в конце")
    p.add_argument("--no-dsd", action="store_true", help="Не использовать DSD, печатать все листы каждого DWG")
    p.add_argument("--no-select", action="store_true", help="Не предлагать убрать файлы из списка")
    p.add_argument("--plotter", default=PLOTTER, help=f'Плоттер AutoCAD для DWG (по умолчанию "{PLOTTER}")')
    args = p.parse_args()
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

    # Предупреждения о старых PDF - только по файлам, которые остались в сборке
    for it in items:
        if it.stale is not None:
            warn(f"ВНИМАНИЕ: {it.stale.name} ({fmt_dt(it.stale)}) новее, чем PDF {it.path.name} ({fmt_dt(it.path)}). PDF мог устареть!")

    if args.dry_run:
        print_problems()
        return

    t_work = time.perf_counter()

    word = excel = autocad = None
    acad_started = False
    merged = fitz.open()
    toc = []
    ok_count = 0
    with SafeTempDir() as tmp:
        tmp = Path(tmp)
        try:
            for n_item, it in enumerate(items, 1):
                f, conv = it.path, it.conv
                try:
                    if it.sheets is not None:
                        if autocad is None:
                            autocad, acad_started = get_autocad()
                        print(f"DSD {f.name}:")
                        pdfs = dsd_to_pdfs(autocad, it.sheets, tmp, args.plotter, f"d{n_item}_")
                    elif not conv:
                        pdfs = [f]
                    elif f.suffix.lower() in WORD_EXT:
                        if word is None:
                            word = win32com.client.DispatchEx("Word.Application")
                            word.Visible = False
                            word.DisplayAlerts = 0
                        pdf = tmp / (f.stem + ".pdf")
                        word_to_pdf(word, f, pdf)
                        pdfs = [pdf]
                    elif f.suffix.lower() in DWG_EXT:
                        if autocad is None:
                            autocad, acad_started = get_autocad()
                        pdfs = dwg_to_pdfs(autocad, f, tmp, args.plotter)
                    else:
                        if excel is None:
                            excel = win32com.client.DispatchEx("Excel.Application")
                            excel.Visible = False
                            excel.DisplayAlerts = False
                        pdfs = excel_to_pdfs(excel, f, tmp)

                    start = merged.page_count
                    for pdf in pdfs:
                        src = fitz.open(str(pdf))
                        merged.insert_pdf(src)
                        src.close()
                    if merged.page_count > start:
                        title = f.stem
                        if it.sheets is not None:
                            title = min((p for p, _ in it.sheets), key=sort_key).stem
                        toc.append([1, title, start + 1])
                        ok_count += 1
                        print(f"OK: {f.name}")
                    else:
                        warn(f"ОШИБКА: {f.name}: страниц не получено, файл пропущен")
                except Exception as e:
                    warn(f"ОШИБКА: {f.name}: {e}")
        finally:
            for app_, started in ((word, True), (excel, True), (autocad, acad_started)):
                if app_ is not None and started:
                    try:
                        app_.Quit()
                    except Exception:
                        pass

    if merged.page_count == 0:
        merged.close()
        print_problems()
        sys.exit("Не получилось собрать ни одной страницы, PDF не создан.")

    merged.set_toc(toc)
    merged.save(str(out), deflate=True)
    total_pages = merged.page_count
    merged.close()
    t_end = time.perf_counter()

    print(f"\nГотово: {out}")
    print(f"Добавлено файлов: {ok_count} из {len(items)}")
    print(f"Листов в сводном PDF: {total_pages}")
    print(f"Время сборки: {fmt_time(t_end - t_work)} (с момента запуска, вместе с вопросами: {fmt_time(t_end - t_start)})")
    print_problems()


if __name__ == "__main__":
    code = 0
    try:
        main()
    except SystemExit as e:
        if isinstance(e.code, str):
            print(e.code)
            code = 1
        else:
            code = e.code or 0
    except Exception:
        traceback.print_exc()
        code = 1
    pause()
    sys.exit(code)
