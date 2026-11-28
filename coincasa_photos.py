#!/usr/bin/env python3
"""
Coincasa: фото товаров и проверка заказа по прайсу-каталогу Cat_XXXX_dbformat.xlsx
и PDF «ORDER PROPOSAL» (JKOLB_64_20260629_1.pdf и т. п.).

Запуск:
    python coincasa_photos.py Cat_3067_dbformat.xlsx ПАПКА_С_PDF [ПАПКА_РЕЗУЛЬТАТА] [ПАПКА_ИМЕЮЩИХСЯ_ФОТО]

Как устроены коды:
  В PDF у каждой строки Style Code (S2620155-0115), фото слева и цена / кол-во / сумма.
  В прайсе тот же Style Code и числовой Article Code (6814388), Retail Price, Kit Q.ty.
  Фото сохраняется под Article Code: photos/6814388.jpg (если его нет — под Style Code).

Что делает:
  1. В каждом PDF папки находит строки со Style Code, их цену, кол-во, сумму и фото
     (оригинальное изображение из PDF, без пересъёмки страницы).
  2. Для каждой строки прайса берёт фото из PDF (если нет — миниатюру из самого прайса)
     и сверяет: цена в PDF = Retail Price, кол-во × цена = сумма, кол-во кратно Kit Q.ty.
  3. Сохраняет <результат>/photos/<Article Code>.jpg и отчёт <результат>/report.xlsx.
     Коды, которые есть в PDF, но нет в прайсе, тоже попадают в отчёт.
"""
import io
import os
import re
import sys
import glob
import collections
from decimal import Decimal, InvalidOperation

import pymupdf
import openpyxl
from PIL import Image

import bohemia_photos as core

STYLE_RE = re.compile(r'^S\d{7}-\d{4}$')
NUM_RE = re.compile(r'^-?\d{1,3}(?:[.,]\d{3})*(?:[.,]\d{1,2})?$|^-?\d+(?:[.,]\d{1,2})?$')
TAIL_NUM = re.compile(r'\d[\d.,]*$')
TOTAL_RE = re.compile(r'Document\s+Total\s+Quantity\s+Value\s+([\d.,]+)\s+([\d.,]+)', re.I)
MAX_DY = 25          # фото начинается на уровне строки (на ~5 pt выше кода)


def to_dec(v):
    """'1,690.00' / '49,90' / 49.9 -> Decimal; None, если не число."""
    if v is None or v == '':
        return None
    if isinstance(v, (int, float, Decimal)):
        return Decimal(str(v))
    t = str(v).strip().replace(' ', '').replace(' ', '')
    if not t:
        return None
    if ',' in t and '.' in t:
        t = t.replace(',', '') if t.rfind('.') > t.rfind(',') else t.replace('.', '').replace(',', '.')
    elif ',' in t:
        head, _, tail = t.rpartition(',')
        t = t.replace(',', '') if len(tail) == 3 and head else t.replace(',', '.')
    try:
        return Decimal(t)
    except InvalidOperation:
        return None


def is_coincasa_code(text):
    return bool(STYLE_RE.match(str(text).strip())) if text is not None else False


# ---------------------------------------------------------------- PDF заказа
def _columns(words):
    """левый край заголовков Price и Colour на странице (если есть)."""
    cols = {}
    for w in words:
        t = w[4].lower()
        for key in ('price', 'colour'):
            if t == key and key not in cols:
                cols[key] = w[0]
    return cols


def _chars(page):
    """Символы страницы: (x-центр, y-центр, x1, символ)."""
    out = []
    for b in page.get_text('rawdict').get('blocks', []):
        for ln in b.get('lines', []):
            for sp in ln.get('spans', []):
                for ch in sp.get('chars', []):
                    x0, y0, x1, y1 = ch['bbox']
                    out.append(((x0 + x1) / 2, (y0 + y1) / 2, x0, x1, ch['c']))
    return out


def _tokens(chars, yc, x_from, x_to):
    """Слова строки из символов с центром в [x_from, x_to): пробел или разрыв > 2 pt делит слова."""
    row = sorted((c for c in chars if abs(c[1] - yc) < 4 and x_from <= c[0] < x_to), key=lambda c: c[0])
    words, cur, last = [], '', None
    for _, _, x0, x1, c in row:
        if c.isspace() or (last is not None and x0 - last > 2):
            if cur:
                words.append(cur)
            cur = '' if c.isspace() else c
        else:
            cur += c
        last = x1
    if cur:
        words.append(cur)
    return words


def _image_rects(page):
    rects = []
    for it in page.get_images(full=True):
        xref = it[0]
        try:
            for r in page.get_image_rects(xref):
                if r.width >= 30 and r.height >= 30:
                    rects.append((xref, r))
        except Exception:
            continue
    return rects


def _image(doc, xref):
    pix = pymupdf.Pixmap(doc, xref)
    if pix.alpha or pix.n > 3:
        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
    return Image.open(io.BytesIO(pix.tobytes('png'))).convert('RGB')


def read_order_pdf(path, log=print):
    """Строки PDF: {style: {...}}. Повтор кода в одном PDF — кол-во и сумма складываются."""
    doc = pymupdf.open(path)
    rows = {}
    cols = {}
    name = os.path.basename(path)
    try:
        m = TOTAL_RE.search(doc[0].get_text()) if len(doc) else None
        total = (to_dec(m.group(1)), to_dec(m.group(2))) if m else None
        for pno, page in enumerate(doc):
            words = page.get_text('words')
            cols = _columns(words) or cols
            codes = [w for w in words if STYLE_RE.match(w[4]) and w[0] < 200]
            if not codes:
                continue
            rects = _image_rects(page)
            chars = _chars(page)
            for cw in codes:
                yc = (cw[1] + cw[3]) / 2
                line = sorted((w for w in words if abs((w[1] + w[3]) / 2 - yc) < 4 and w is not cw),
                              key=lambda w: w[0])
                # цена, кол-во и сумма — первые три числа между описанием и цветом (Price / Quantity / Value).
                # Длинное описание иногда налезает на цену («ARANCIO2» + «8.90» = слово «218.90»),
                # поэтому числа собираются из отдельных символов правее начала заголовка Price.
                price_x = cols.get('price', 346)
                colour_x = cols.get('colour', 479) - 10
                vals = []
                for t in _tokens(chars, yc, price_x - 1, colour_x):
                    m = TAIL_NUM.search(t)       # «N4.90» (буква описания прилипла к цене) -> 4.90
                    if m and (NUM_RE.match(t) or not t[:m.start()].isdigit()):
                        vals.append(to_dec(m.group()))
                vals += [None] * 3
                nums = dict(price=vals[0], quantity=vals[1], value=vals[2])
                price_x -= 15
                desc_end = price_x
                desc = ' '.join(w[4] for w in line if cw[2] < w[0] < desc_end)
                colour = ' '.join(w[4] for w in line if w[0] >= colour_x)
                img = None
                near = [(abs(r.y0 - cw[1]), xref, r) for xref, r in rects if r.x0 < cw[0]]
                if near:
                    dy, xref, r = min(near, key=lambda t: t[0])
                    if dy <= MAX_DY:
                        try:
                            img = _image(doc, xref)
                        except Exception:
                            img = None
                code = cw[4]
                rec = rows.get(code)
                if rec is None:
                    rows[code] = dict(code=code, desc=desc, colour=colour, price=nums.get('price'),
                                      qty=nums.get('quantity'), value=nums.get('value'), pdf=name,
                                      page=pno + 1, img=img, lines=1)
                else:
                    rec['lines'] += 1
                    for k in ('qty', 'value'):
                        if nums.get(k) is not None:
                            rec[k] = (rec[k] or 0) + nums[k]
                    if img and (rec['img'] is None or img.size[0] > rec['img'].size[0]):
                        rec['img'] = img
    finally:
        doc.close()
    qty = sum((r['qty'] or 0) for r in rows.values())
    value = sum((r['value'] or 0) for r in rows.values())
    if total:
        ok = total[0] == qty and total[1] is not None and abs(total[1] - value) <= Decimal('0.05')
        log(f'  {name}: итог документа {total[0]} шт / {total[1]}, по строкам {qty} шт / {value}'
            + (' — совпадает' if ok else ' — НЕ СОВПАДАЕТ, проверьте'))
    return rows


def _looks_like_order(path):
    try:
        doc = pymupdf.open(path)
        try:
            for i in range(min(len(doc), 3)):
                if any(STYLE_RE.match(w[4]) for w in doc[i].get_text('words')):
                    return True
        finally:
            doc.close()
    except Exception:
        pass
    return False


def read_orders(folder, log=print, progress=None):
    """Все PDF папки со Style Code (каталоги других брендов в той же папке пропускаются)."""
    files = sorted(glob.glob(os.path.join(folder, '*.[pP][dD][fF]')))
    found, used = {}, []
    for n, f in enumerate(files):
        if progress:
            progress(0.45 * n / max(len(files), 1))
        if not _looks_like_order(f):
            continue
        rows = read_order_pdf(f, log)
        used.append(os.path.basename(f))
        log(f'  {os.path.basename(f)}: строк {len(rows)}')
        for code, rec in rows.items():
            old = found.get(code)
            if old is None:
                found[code] = rec
            else:
                old.setdefault('others', []).append(rec['pdf'])
                if rec['img'] and (old['img'] is None or rec['img'].size[0] > old['img'].size[0]):
                    old['img'] = rec['img']
    return found, used


# ---------------------------------------------------------------- прайс Cat_XXXX_dbformat.xlsx
HEAD = {
    'style': re.compile(r'^style\s*code$', re.I),
    'article': re.compile(r'^article\s*code$', re.I),
    'desc': re.compile(r'^style\s*desc', re.I),
    'desc2': re.compile(r'^additional\s*desc', re.I),
    'function': re.compile(r'^function$', re.I),
    'kit': re.compile(r'^kit\s*q', re.I),
    'retail': re.compile(r'^retail\s*price$', re.I),
    'qty': re.compile(r'^quantity$', re.I),
    'picture': re.compile(r'^picture$', re.I),
}


def read_price(path, log=print):
    """Строки прайса: список словарей + миниатюры из прайса {номер строки: картинка}."""
    if os.path.basename(path).startswith('~$'):
        raise core.PriceError('Это временный файл Excel. Выберите сам прайс (без ~$ в начале имени).')
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as e:
        raise core.PriceError('Не удалось открыть прайс Coincasa как .xlsx.') from e
    items = []
    for ws in wb.worksheets:
        head_row, cols = None, {}
        for r in range(1, min(ws.max_row, 15) + 1):
            vals = [str(c.value).strip() if c.value is not None else '' for c in ws[r]]
            got = {k: i for k, rx in HEAD.items() for i, v in enumerate(vals) if rx.match(v)}
            if 'style' in got:
                head_row, cols = r, got
                break
        if head_row is None:
            continue
        pics = {}
        for im in getattr(ws, '_images', []):
            try:
                pics[im.anchor._from.row + 1] = Image.open(io.BytesIO(im._data())).convert('RGB')
            except Exception:
                pass
        for r, row in enumerate(ws.iter_rows(min_row=head_row + 1, values_only=True), start=head_row + 1):
            def g(k):
                i = cols.get(k)
                return row[i] if i is not None and i < len(row) else None
            style = str(g('style') or '').strip()
            if not style:
                continue
            art = g('article')
            if isinstance(art, float) and art.is_integer():
                art = int(art)
            items.append(dict(sheet=ws.title, row=r, style=style, article=str(art).strip() if art else '',
                              desc=g('desc') or '', desc2=g('desc2') or '', function=g('function') or '',
                              kit=to_dec(g('kit')), retail=to_dec(g('retail')), qty=to_dec(g('qty')),
                              pic=pics.get(r)))
    if not items:
        raise core.PriceError('В прайсе не найден столбец «Style Code». Нужен прайс Coincasa '
                              '(Cat_XXXX_dbformat.xlsx).')
    return items


# ---------------------------------------------------------------- проверки
def checks(item, rec):
    """Список замечаний по строке: цена, арифметика, кратность упаковке."""
    out = []
    if rec is None:
        return out
    price, qty, value = rec['price'], rec['qty'], rec['value']
    if item is not None and item['retail'] is not None and price is not None and price != item['retail']:
        out.append(f'цена в PDF {price} ≠ прайс {item["retail"]}')
    if price is not None and qty is not None and value is not None and rec['lines'] == 1 \
            and abs(price * qty - value) > Decimal('0.01'):
        out.append(f'{qty} × {price} = {price * qty} ≠ сумма {value}')
    if item is not None and item['kit'] and qty and item['kit'] > 1 and qty % item['kit']:
        out.append(f'кол-во {qty} не кратно упаковке {item["kit"]}')
    if price is None or qty is None:
        out.append('в PDF не прочитаны цена или кол-во')
    return out


def _num(v):
    return float(v) if v is not None else None


def _save(img, path):
    if not os.path.exists(path):
        img.save(path, quality=92)
    th = img.copy()
    th.thumbnail((200, 200))
    return th


# ---------------------------------------------------------------- main
_CACHE = {}   # несколько прайсов за один запуск: PDF из той же папки читаются один раз


def run(price, folder, out, log=print, progress=None, existing_dir=None):
    """Как у Bohemia / Guzzini: возвращает (статистика, сколько фото сохранено)."""
    photos = os.path.join(out, 'photos')
    os.makedirs(photos, exist_ok=True)
    log('Читаю прайс...')
    items = read_price(price, log)
    log(f'  строк в прайсе: {len(items)}')
    log('Читаю PDF заказов...')
    sig = (os.path.abspath(folder), tuple(sorted((f, os.path.getmtime(f)) for f in
                                                 glob.glob(os.path.join(folder, '*.[pP][dD][fF]')))))
    if sig in _CACHE:
        orders, used = _CACHE[sig]
        log('  (PDF уже прочитаны)')
    else:
        orders, used = read_orders(folder, log, progress)
        _CACHE.clear()
        _CACHE[sig] = (orders, used)
    if not used:
        log('  в папке нет PDF со Style Code (S2620155-0115) — фото возьмём из самого прайса')

    existing, keys_sorted = {}, []
    if existing_dir:
        log('Читаю папку с имеющимися фото...')
        existing = core.index_existing(existing_dir, log)
        keys_sorted = sorted(existing)

    cols = ['Лист', 'Строка прайса', 'Article Code', 'Style Code', 'Описание', 'Доп. описание', 'Функция',
            'Kit Q.ty', 'Retail Price', 'Цена в PDF', 'Кол-во в PDF', 'Сумма в PDF', 'Сумма по прайсу',
            'Статус', 'Проверка', 'PDF', 'Стр.', 'Файл фото', 'Фото']
    widths = [10, 8, 11, 15, 30, 36, 20, 7, 9, 9, 8, 10, 10, 16, 30, 26, 5, 16, 18]
    status_col = cols.index('Статус')
    fills = {'есть в папке': '#DDEBF7', 'фото из PDF': '#C6EFCE', 'проверить: фото из прайса': '#FFEB9C',
             'нет в каталогах': '#FFC7CE', 'нет в прайсе': '#FCE4D6'}
    report, thumbs, stats, saved = [], {}, collections.Counter(), set()
    problems = 0
    seen = set()
    log('Сохраняю фото...')
    for n, it in enumerate(items):
        if progress and n % 25 == 0:
            progress(0.5 + 0.45 * n / max(len(items), 1))
        rec = orders.get(it['style'])
        seen.add(it['style'])
        name = it['article'] or it['style']
        note = checks(it, rec)
        problems += bool(note)
        qty = rec['qty'] if rec else None
        line = [it['sheet'], it['row'], it['article'], it['style'], it['desc'], it['desc2'], it['function'],
                _num(it['kit']), _num(it['retail']), _num(rec['price']) if rec else None, _num(qty),
                _num(rec['value']) if rec else None,
                _num(it['retail'] * qty) if it['retail'] is not None and qty is not None else None]
        src = [rec['pdf'] if rec else '', rec['page'] if rec else '']
        if rec and rec.get('others'):
            src[0] += ' (+ ' + ', '.join(rec['others']) + ')'
        have = None
        if existing:
            have = core.find_existing(name, existing, keys_sorted) or \
                core.find_existing(it['style'], existing, keys_sorted)
        if have:
            key = 'existing:' + have
            try:
                thumbs.setdefault(key, core.thumb_of(have))
                stats['есть в папке'] += 1
                report.append((line + ['есть в папке', '; '.join(note)] + src +
                               [os.path.relpath(have, existing_dir), ''], status_col, fills['есть в папке'], key))
                continue
            except Exception:
                pass
        fname = core.safe_name(name) + '.jpg'
        if rec and rec['img'] is not None:
            status, img = 'фото из PDF', rec['img']
        elif it['pic'] is not None:
            status, img = 'проверить: фото из прайса', it['pic']
            note.append('в PDF фото нет, взята миниатюра из прайса (мелкая)')
        else:
            status, img = 'нет в каталогах', None
        stats[status] += 1
        if img is None:
            report.append((line + [status, '; '.join(note)] + src + ['', ''], status_col, fills[status], None))
            continue
        if fname not in saved:
            thumbs[fname] = _save(img, os.path.join(photos, fname))
            saved.add(fname)
        report.append((line + [status, '; '.join(note)] + src + [fname, ''], status_col, fills[status], fname))

    # коды из тех PDF, что относятся к этому прайсу (другие заказы в той же папке не трогаем)
    mine = {orders[c]['pdf'] for c in seen if c in orders}
    extra = [rec for code, rec in sorted(orders.items()) if code not in seen and rec['pdf'] in mine]
    for rec in extra:
        note = checks(None, rec)
        fname = core.safe_name(rec['code']) + '.jpg'
        line = ['', '', '', rec['code'], rec['desc'], '', '', None, None, _num(rec['price']), _num(rec['qty']),
                _num(rec['value']), None]
        if rec['img'] is not None:
            if fname not in saved:
                thumbs[fname] = _save(rec['img'], os.path.join(photos, fname))
                saved.add(fname)
        else:
            fname = ''
        report.append((line + ['нет в прайсе', '; '.join(note), rec['pdf'], rec['page'], fname, ''],
                       status_col, fills['нет в прайсе'], fname or None))

    log('Сохраняю отчёт...')
    core.write_report(os.path.join(out, 'report.xlsx'), cols, widths, report, thumbs)
    if progress:
        progress(1.0)
    log(f'\nСтрок в прайсе: {sum(stats.values())}')
    for k, v in stats.most_common():
        log(f'  {k}: {v}')
    if extra:
        log(f'  в PDF, но нет в прайсе: {len(extra)}')
    log(f'Строк с замечаниями по цене / кол-ву: {problems}')
    log(f'Фото сохранено: {len(saved)} -> {photos}')
    log(f'Отчёт: {os.path.join(out, "report.xlsx")}')
    return stats, len(saved)


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    price, folder = sys.argv[1], sys.argv[2]
    out = sys.argv[3] if len(sys.argv) > 3 else 'coincasa_result'
    existing = sys.argv[4] if len(sys.argv) > 4 else None
    run(price, folder, out, existing_dir=existing)


if __name__ == '__main__':
    main()
