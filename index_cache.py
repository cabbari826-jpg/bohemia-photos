"""Быстрое чтение PDF-каталогов: параллельно на всех ядрах и с кешем на диске.

Каталог читается постранично функцией page_items(page) (своей у каждого бренда). Результат по каждому
PDF сохраняется в %LOCALAPPDATA%\\Inventa\\cache; пока файл каталога не менялся (путь, размер, дата),
повторный запуск берёт готовый результат и не открывает PDF вовсе. Первое чтение идёт кусками
по несколько десятков страниц в отдельных процессах — на 4–8 ядрах в разы быстрее, а окно программы
не подтормаживает, потому что тяжёлая работа идёт не в его процессе.
"""
import os
import sys
import glob
import pickle
import hashlib
import importlib
import concurrent.futures as cf

CHUNK = 40           # страниц в одном задании
CACHE_FORMAT = 1


def _app_version():
    try:
        import updater
        return updater.current_version()
    except Exception:
        return '0'


def cache_dir():
    base = os.environ.get('LOCALAPPDATA') or os.path.join(os.path.expanduser('~'), '.cache')
    return os.path.join(base, 'Inventa', 'cache')


def _key(path, kind):
    st = os.stat(path)
    raw = f'{CACHE_FORMAT}|{_app_version()}|{kind}|{os.path.abspath(path)}|{st.st_size}|{st.st_mtime_ns}'
    return hashlib.sha1(raw.encode('utf-8')).hexdigest()


def _load(path, kind):
    try:
        with open(os.path.join(cache_dir(), _key(path, kind) + '.pkl'), 'rb') as f:
            return pickle.load(f)
    except Exception:
        return None


def _store(path, kind, pages):
    try:
        os.makedirs(cache_dir(), exist_ok=True)
        dest = os.path.join(cache_dir(), _key(path, kind) + '.pkl')
        tmp = dest + '.tmp'
        with open(tmp, 'wb') as f:
            pickle.dump(pages, f, protocol=pickle.HIGHEST_PROTOCOL)
        os.replace(tmp, dest)
    except Exception:
        pass


def _page_count(path):
    import pymupdf
    with pymupdf.open(path) as doc:
        return len(doc)


def _work(module, func, path, start, stop):
    """В отдельном процессе: страницы [start, stop) одного PDF -> [(номер страницы, items)]."""
    import pymupdf
    fn = getattr(importlib.import_module(module), func)
    out = []
    with pymupdf.open(path) as doc:
        for pn in range(start, min(stop, len(doc))):
            try:
                items = fn(doc[pn])
            except Exception:
                items = []
            out.append((pn, items))
    return out


def _workers():
    if os.environ.get('INVENTA_NO_PARALLEL'):
        return 1
    return max(1, min(8, (os.cpu_count() or 2) - 1))


def list_pdfs(folder):
    return sorted(set(glob.glob(os.path.join(folder, '*.pdf')) + glob.glob(os.path.join(folder, '*.PDF'))))


def read_catalogs(pdfs, module, func, kind, log=print, progress=None, span=0.5):
    """-> {путь PDF: [(номер страницы с 0, items), ...]} для всех pdfs.
    module/func — где лежит page_items (по имени, чтобы его можно было вызвать в другом процессе)."""
    result, todo = {}, []
    for f in pdfs:
        cached = _load(f, kind)
        if cached is not None:
            result[f] = cached
            log(f'  {os.path.basename(f)} (из кеша)')
        else:
            todo.append(f)
    if not todo:
        if progress:
            progress(span)
        return result
    jobs = []
    for f in todo:
        try:
            n = _page_count(f)
        except Exception as e:
            log(f'  {os.path.basename(f)}: не открывается ({e})')
            result[f] = []
            continue
        log(f'  {os.path.basename(f)}: страниц {n}')
        jobs += [(f, s, s + CHUNK) for s in range(0, max(n, 1), CHUNK)]
    parts = {f: [] for f in todo if f not in result}
    done = 0

    def tick():
        if progress:
            progress(span * done / max(len(jobs), 1))

    workers = _workers()
    if workers > 1 and len(jobs) > 1:
        try:
            with cf.ProcessPoolExecutor(max_workers=min(workers, len(jobs))) as ex:
                futs = {ex.submit(_work, module, func, *j): j for j in jobs}
                for fut in cf.as_completed(futs):
                    parts[futs[fut][0]] += fut.result()
                    done += 1
                    tick()
        except Exception as e:          # нет процессов (ограничения системы) — читаем по очереди
            log(f'  (параллельное чтение недоступно: {e}; читаю по очереди)')
            parts = {f: [] for f in parts}
            done = 0
            workers = 1
    if workers <= 1 or len(jobs) <= 1:
        for j in jobs:
            parts[j[0]] += _work(module, func, *j)
            done += 1
            tick()
    for f, pages in parts.items():
        pages.sort(key=lambda p: p[0])
        result[f] = pages
        _store(f, kind, pages)
    return result


def clear():
    """Удалить кеш каталогов (например, если каталог заменили файлом с той же датой)."""
    d = cache_dir()
    if os.path.isdir(d):
        for f in os.listdir(d):
            try:
                os.remove(os.path.join(d, f))
            except OSError:
                pass


if __name__ == '__main__' and len(sys.argv) > 1 and sys.argv[1] == 'clear':
    clear()
