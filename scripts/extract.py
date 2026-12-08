#!/usr/bin/env python3
"""Извлекает текст из проверяемого файла. Только стандартная библиотека.

Запуск: python3 -I extract.py ФАЙЛ ПАПКА [--render 1,5-7]
Результат: ПАПКА/text.txt, сводка в консоли, при --render картинки страниц PDF.
"""
import argparse
import datetime
import os
import posixpath
import re
import shutil
import subprocess
import sys
import zipfile
import xml.etree.ElementTree as ET

HERE = os.path.dirname(os.path.abspath(__file__))
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
S = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
IMAGES = ('.png', '.jpg', '.jpeg', '.gif', '.webp')
CONVERT_IMAGES = ('.heic', '.tif', '.tiff', '.bmp')


def fail(msg):
    print('ОШИБКА: ' + msg)
    sys.exit(1)


def parse_pages(spec):
    pages = []
    for part in spec.split(','):
        m = re.match(r'^\s*(\d+)\s*(?:-\s*(\d+))?\s*$', part)
        if not m:
            fail('неверный список страниц: ' + spec)
        a = int(m.group(1))
        b = int(m.group(2) or a)
        pages.extend(range(a, b + 1))
    if len(pages) > 60:
        fail('за один раз отрисовывается не больше 60 страниц')
    return pages


# ---------- PDF ----------

def read_pdf(path, outdir, render):
    warnings = []
    txt = os.path.join(outdir, 'pdf_raw.txt')
    pages = None
    if shutil.which('osascript'):
        res = subprocess.run(['osascript', '-l', 'JavaScript', os.path.join(HERE, 'pdf.js'), 'text', path, txt],
                             capture_output=True, text=True)
        if res.returncode != 0:
            fail(res.stderr.strip() or 'не удалось прочитать PDF')
        pages = int(res.stdout.strip())
        with open(txt, encoding='utf-8') as f:
            text = f.read()
        os.remove(txt)
    elif shutil.which('pdftotext'):
        res = subprocess.run(['pdftotext', '-layout', path, '-'], capture_output=True, text=True)
        if res.returncode != 0:
            fail(res.stderr.strip())
        chunks = res.stdout.split('\f')
        if chunks and not chunks[-1].strip():
            chunks.pop()
        pages = len(chunks)
        text = '\n\n'.join('===== СТРАНИЦА PDF %d =====\n%s' % (i + 1, c) for i, c in enumerate(chunks))
    else:
        fail('нет средства чтения PDF (нужен macOS или pdftotext). Прочитайте файл инструментом чтения.')

    body = re.sub(r'===== СТРАНИЦА PDF \d+ =====', '', text)
    if pages and len(body.strip()) / pages < 50:
        warnings.append('Почти нет текста: похоже на скан. Отрисуйте страницы (--render) и прочитайте картинки.')
    else:
        warnings.append('Колонки таблиц в тексте могут быть перепутаны: таблицы сверяйте по картинкам (--render).')

    if render:
        if not shutil.which('osascript'):
            fail('отрисовка страниц доступна только на macOS')
        res = subprocess.run(['osascript', '-l', 'JavaScript', os.path.join(HERE, 'pdf.js'), 'png', path, outdir,
                              ','.join(map(str, parse_pages(render)))], capture_output=True, text=True)
        if res.returncode != 0:
            fail(res.stderr.strip())
        print('Картинки страниц:\n' + res.stdout.strip())
    return text, {'Страниц': pages}, warnings


# ---------- DOCX ----------

def zip_xml(z, name):
    try:
        data = z.read(name)
    except KeyError:
        return None
    return ET.fromstring(data)


def strip_fallback(el):
    for child in list(el):
        if child.tag == MC + 'Fallback':
            el.remove(child)
        else:
            strip_fallback(child)


def para_text(p):
    out = []
    for el in p.iter():
        if el.tag == W + 't':
            out.append(el.text or '')
        elif el.tag == W + 'tab':
            out.append('\t')
        elif el.tag in (W + 'br', W + 'cr'):
            out.append('\n')
    return ''.join(out)


def walk_blocks(el, headings, lines):
    for child in el:
        if child.tag == W + 'p':
            t = para_text(child)
            style = child.find(W + 'pPr/' + W + 'pStyle')
            level = headings.get(style.get(W + 'val')) if style is not None else None
            if level and t.strip():
                t = '#' * level + ' ' + t
            lines.append(t)
        elif child.tag == W + 'tbl':
            lines.append('[таблица]')
            for tr in child.iter(W + 'tr'):
                cells = []
                for tc in tr.findall('.//' + W + 'tc'):
                    cells.append(' '.join(para_text(p) for p in tc.findall('.//' + W + 'p')).strip())
                lines.append(' | '.join(cells))
            lines.append('[конец таблицы]')
        else:
            walk_blocks(child, headings, lines)


def read_docx(path):
    warnings = []
    with zipfile.ZipFile(path) as z:
        doc = zip_xml(z, 'word/document.xml')
        if doc is None:
            fail('в файле нет текста документа Word')
        headings = {}
        styles = zip_xml(z, 'word/styles.xml')
        if styles is not None:
            for st in styles.findall(W + 'style'):
                name = st.find(W + 'name')
                m = re.match(r'(?:heading|заголовок) (\d)', (name.get(W + 'val') if name is not None else '').lower())
                if m:
                    headings[st.get(W + 'styleId')] = int(m.group(1))
        if next(doc.iter(W + 'ins'), None) is not None or next(doc.iter(W + 'del'), None) is not None:
            warnings.append('В файле есть непринятые исправления: взят текст со вставками и без удалений.')
        strip_fallback(doc)
        lines = []
        walk_blocks(doc.find(W + 'body'), headings, lines)
        extra = sorted(n for n in z.namelist()
                       if re.match(r'word/(header\d*|footer\d*|footnotes|endnotes|comments)\.xml$', n))
        for name in extra:
            root = zip_xml(z, name)
            strip_fallback(root)
            part = [para_text(p) for p in root.iter(W + 'p')]
            part = [t for t in part if t.strip()]
            if part:
                lines.append('\n===== %s =====' % posixpath.basename(name))
                lines.extend(part)
        if any(n.startswith('word/media/') for n in z.namelist()):
            warnings.append('В файле есть картинки: текст на них не извлечен.')
    return '\n'.join(lines), {}, warnings


# ---------- XLSX ----------

def date_styles(z):
    root = zip_xml(z, 'xl/styles.xml')
    if root is None:
        return set()
    custom = {}
    for nf in root.iter(S + 'numFmt'):
        code = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', '', nf.get('formatCode', '')).lower()
        custom[int(nf.get('numFmtId'))] = ('y' in code) or ('d' in code)
    result = set()
    xfs = root.find(S + 'cellXfs')
    if xfs is not None:
        for i, xf in enumerate(xfs.findall(S + 'xf')):
            fmt = int(xf.get('numFmtId', 0))
            if 14 <= fmt <= 17 or fmt == 22 or custom.get(fmt):
                result.add(i)
    return result


def read_xlsx(path):
    warnings = []
    lines = []
    with zipfile.ZipFile(path) as z:
        shared = []
        sst = zip_xml(z, 'xl/sharedStrings.xml')
        if sst is not None:
            for si in sst.findall(S + 'si'):
                texts = [t.text or '' for t in si.findall(S + 't')]
                texts += [t.text or '' for t in si.findall(S + 'r/' + S + 't')]
                shared.append(''.join(texts))
        dates = date_styles(z)
        book = zip_xml(z, 'xl/workbook.xml')
        rels = zip_xml(z, 'xl/_rels/workbook.xml.rels')
        if book is None or rels is None:
            fail('это не книга Excel в формате .xlsx')
        targets = {r.get('Id'): r.get('Target') for r in rels}
        prop = book.find(S + 'workbookPr')
        is1904 = prop is not None and prop.get('date1904') in ('1', 'true')
        base = datetime.datetime(1904, 1, 1) if is1904 else datetime.datetime(1899, 12, 30)
        count = 0
        for sheet in book.iter(S + 'sheet'):
            count += 1
            target = targets.get(sheet.get(R + 'id'), '')
            name = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
            root = zip_xml(z, name)
            hidden = ' (скрытый)' if sheet.get('state') in ('hidden', 'veryHidden') else ''
            lines.append('===== ЛИСТ: %s%s =====' % (sheet.get('name'), hidden))
            if root is None:
                continue
            if any(x.get('hidden') in ('1', 'true') for x in list(root.iter(S + 'row')) + list(root.iter(S + 'col'))):
                warnings.append('На листе «%s» есть скрытые строки или столбцы.' % sheet.get('name'))
            for row in root.iter(S + 'row'):
                cells = []
                for c in row.findall(S + 'c'):
                    kind = c.get('t')
                    v = c.find(S + 'v')
                    f = c.find(S + 'f')
                    value = v.text if v is not None else None
                    if kind == 's' and value is not None:
                        value = shared[int(value)]
                    elif kind == 'inlineStr':
                        value = ''.join(t.text or '' for t in c.iter(S + 't'))
                    elif kind == 'b' and value is not None:
                        value = 'ИСТИНА' if value == '1' else 'ЛОЖЬ'
                    elif kind in (None, 'n') and value is not None and int(c.get('s', 0)) in dates:
                        try:
                            d = base + datetime.timedelta(days=float(value))
                            value = d.strftime('%d.%m.%Y %H:%M' if d.hour or d.minute else '%d.%m.%Y')
                        except (ValueError, OverflowError):
                            pass
                    formula = ''
                    if f is not None:
                        formula = ' [=%s]' % f.text if f.text else ' [формула как в соседней ячейке]'
                        if value is None:
                            value = '(значение не сохранено)'
                    if value is None or (value == '' and not formula):
                        continue
                    cells.append('%s: %s%s' % (c.get('r'), value, formula))
                if cells:
                    lines.append(' | '.join(cells))
    return '\n'.join(lines), {'Листов': count}, warnings


# ---------- прочее ----------

def read_plain(path):
    with open(path, 'rb') as f:
        data = f.read()
    if data.startswith((b'\xff\xfe', b'\xfe\xff')):
        return data.decode('utf-16'), {}, []
    for enc in ('utf-8-sig', 'cp1251'):
        try:
            return data.decode(enc), {}, ([] if enc == 'utf-8-sig' else ['Кодировка определена как Windows-1251.'])
        except UnicodeDecodeError:
            pass
    return data.decode('utf-8', 'replace'), {}, ['Часть символов не распознана.']


def read_textutil(path):
    if not shutil.which('textutil'):
        fail('этот формат читается только на macOS: сохраните файл как .docx или .pdf')
    res = subprocess.run(['textutil', '-convert', 'txt', '-stdout', path], capture_output=True, text=True)
    if res.returncode != 0:
        fail(res.stderr.strip())
    return res.stdout, {}, ['Старый формат: оформление и таблицы могли потеряться.']


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('file')
    ap.add_argument('outdir')
    ap.add_argument('--render', help='страницы PDF в картинки, например 1,5-7')
    args = ap.parse_args()
    path = os.path.abspath(args.file)
    outdir = os.path.abspath(args.outdir)
    if not os.path.isfile(path):
        fail('файл не найден: ' + path)
    os.makedirs(outdir, exist_ok=True)
    ext = os.path.splitext(path)[1].lower()

    if ext in IMAGES:
        print('Это изображение. Откройте его инструментом чтения файлов: ' + path)
        print('Распознанный текст запишите в ' + os.path.join(outdir, 'text.txt'))
        return
    if ext in CONVERT_IMAGES:
        out = os.path.join(outdir, 'image.png')
        res = subprocess.run(['sips', '-s', 'format', 'png', path, '--out', out], capture_output=True, text=True)
        if res.returncode != 0:
            fail(res.stderr.strip())
        print('Изображение сконвертировано, откройте: ' + out)
        print('Распознанный текст запишите в ' + os.path.join(outdir, 'text.txt'))
        return

    try:
        if ext == '.pdf':
            text, info, warnings = read_pdf(path, outdir, args.render)
        elif ext in ('.docx', '.docm', '.dotx'):
            text, info, warnings = read_docx(path)
        elif ext in ('.xlsx', '.xlsm', '.xltx'):
            text, info, warnings = read_xlsx(path)
        elif ext in ('.txt', '.md', '.csv', '.tsv', '.json'):
            text, info, warnings = read_plain(path)
        elif ext in ('.doc', '.rtf', '.odt', '.html', '.htm'):
            text, info, warnings = read_textutil(path)
        else:
            fail('формат %s не поддерживается. Попросите PDF, DOCX или XLSX.' % (ext or 'без расширения'))
    except (zipfile.BadZipFile, ET.ParseError):
        fail('файл поврежден, зашифрован или расширение не соответствует содержимому')

    out = os.path.join(outdir, 'text.txt')
    with open(out, 'w', encoding='utf-8') as f:
        f.write(text)
    print('Текст: ' + out)
    for k, v in info.items():
        print('%s: %s' % (k, v))
    print('Знаков: %d, строк: %d' % (len(text), text.count('\n') + 1))
    for w in dict.fromkeys(warnings):
        print('ВНИМАНИЕ: ' + w)
    pattern = re.compile(r'^\s*(#{1,4} |===== ЛИСТ|(?:ЧАСТЬ|Часть|ГЛАВА|Глава|РАЗДЕЛ|Раздел|Приложение)\s+[\dIVXА-Я])')
    found = [(i + 1, line.strip()[:90]) for i, line in enumerate(text.split('\n')) if pattern.match(line)]
    if found:
        print('Заголовки (строка в text.txt):')
        for n, line in found[:80]:
            print('  %d: %s' % (n, line))
        if len(found) > 80:
            print('  … еще %d' % (len(found) - 80))


if __name__ == '__main__':
    main()
