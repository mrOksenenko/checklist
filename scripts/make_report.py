#!/usr/bin/env python3
"""Строит отчет о проверке в формате Word из report.json. Только стандартная библиотека.

Запуск: python3 -I make_report.py report.json --text text.txt --out отчет.docx
Формат report.json описан в SKILL.md.
"""
import argparse
import json
import os
import re
import sys
import zipfile
from xml.sax.saxutils import escape

VERDICTS = {
    '✅': ('✅ верно', 'E2F0D9'),
    '❌': ('❌ ошибка', 'FCE4E4'),
    '❓': ('❓ не проверено', 'FFF2CC'),
}
MISSING = 'нет в документе'
WIDTH = 9638  # ширина текста A4 при полях 2 см
BAD_XML = re.compile('[^\t\n\r\x20-퟿-�\U00010000-\U0010ffff]')


# ---------- проверка входных данных ----------

def norm(s):
    return re.sub('[\\s\\-­‐‑]', '', s)


def quotes_of(f):
    q = f.get('quote')
    if q is None:
        return []
    return [q] if isinstance(q, str) else list(q)


def validate(data, text):
    errors = []
    for key in ('title', 'checklist', 'findings'):
        if not data.get(key):
            errors.append('нет обязательного поля «%s»' % key)
    if errors:
        return errors
    total = len(data['checklist'])
    covered = set()
    ids = set()
    haystack = norm(text) if text is not None else None
    for n, f in enumerate(data['findings'], 1):
        tag = 'запись %s' % f.get('id', n)
        for key in ('point', 'id', 'title', 'verdict', 'check'):
            if f.get(key) in (None, ''):
                errors.append('%s: нет поля «%s»' % (tag, key))
        if 'quote' not in f:
            errors.append('%s: нет поля «quote» (для отсутствующего в документе укажите null)' % tag)
        if f.get('id') in ids:
            errors.append('%s: повторяющийся id' % tag)
        ids.add(f.get('id'))
        point = f.get('point')
        if not isinstance(point, int) or not 1 <= point <= total:
            errors.append('%s: point должен быть числом от 1 до %d' % (tag, total))
        else:
            covered.add(point)
        verdict = f.get('verdict')
        if verdict not in VERDICTS:
            errors.append('%s: verdict должен быть ✅, ❌ или ❓' % tag)
        if verdict in ('❌', '❓') and not f.get('fix'):
            errors.append('%s: для %s заполните «fix»' % (tag, verdict))
        for s in f.get('sources', []):
            if not s.get('name') or not re.match(r'https?://', s.get('url', '')):
                errors.append('%s: у источника нужны name и url (http/https)' % tag)
        table = f.get('table')
        if table:
            width = len(table.get('headers', []))
            if not width or any(len(r) != width for r in table.get('rows', [])):
                errors.append('%s: в table число ячеек не совпадает с заголовками' % tag)
        if haystack is not None and not f.get('quote_checked_visually'):
            for q in quotes_of(f):
                pos = 0
                for piece in re.split('…|\\.\\.\\.', q):
                    piece = norm(piece)
                    if not piece:
                        continue
                    found = haystack.find(piece, pos)
                    if found < 0:
                        errors.append('%s: цитаты нет в тексте дословно: «%s»' % (tag, q))
                        break
                    pos = found + len(piece)
    for p in range(1, total + 1):
        if p not in covered:
            errors.append('пункт %d чек-листа не покрыт ни одной записью' % p)
    return errors


def point_verdict(findings):
    vs = {f['verdict'] for f in findings}
    return '❌' if '❌' in vs else '❓' if '❓' in vs else '✅'


# ---------- сборка Word ----------

class Docx:
    def __init__(self):
        self.body = []
        self.links = []

    @staticmethod
    def run(text, bold=False, extra=''):
        text = BAD_XML.sub('', str(text))
        props = ('<w:b/>' if bold else '') + extra
        parts = []
        for i, line in enumerate(text.split('\n')):
            if i:
                parts.append('<w:br/>')
            parts.append('<w:t xml:space="preserve">%s</w:t>' % escape(line))
        return '<w:r>%s%s</w:r>' % ('<w:rPr>%s</w:rPr>' % props if props else '', ''.join(parts))

    @staticmethod
    def para(runs, style=None):
        ppr = '<w:pPr><w:pStyle w:val="%s"/></w:pPr>' % style if style else ''
        return '<w:p>%s%s</w:p>' % (ppr, runs)

    def p(self, text, style=None, bold=False):
        self.body.append(self.para(self.run(text, bold), style))

    def labeled(self, label, text):
        self.body.append(self.para(self.run(label + ' ', True) + self.run(text)))

    def text_block(self, text):
        for line in str(text).split('\n'):
            line = line.strip()
            if not line:
                continue
            if line.startswith(('- ', '• ')):
                self.p('•  ' + line[2:], 'Bullet')
            else:
                self.p(line)

    def link(self, name, url):
        rid = 'rLink%d' % (len(self.links) + 1)
        self.links.append((rid, url))
        run = self.run(name, extra='<w:color w:val="0563C1"/><w:u w:val="single"/>')
        self.body.append(self.para('<w:hyperlink r:id="%s">%s</w:hyperlink>' % (rid, run), 'Bullet'))

    def table(self, rows, widths, header=True, fills=None, bold_rows=()):
        fills = fills or {}
        grid = ''.join('<w:gridCol w:w="%d"/>' % w for w in widths)
        borders = ''.join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' % s
                          for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
        out = ['<w:tbl><w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblBorders>%s</w:tblBorders>'
               '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="90" w:type="dxa"/>'
               '<w:right w:w="90" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>%s</w:tblGrid>'
               % (sum(widths), borders, grid)]
        for i, row in enumerate(rows):
            head = header and i == 0
            out.append('<w:tr>%s' % ('<w:trPr><w:tblHeader/></w:trPr>' if head else ''))
            for j, cell in enumerate(row):
                fill = 'D9E2F3' if head else fills.get((i, j))
                shade = '<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % fill if fill else ''
                content = self.para(self.run(cell, head or i in bold_rows), 'TableText')
                out.append('<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s</w:tcPr>%s</w:tc>'
                           % (widths[j], shade, content))
            out.append('</w:tr>')
        out.append('</w:tbl>')
        self.body.append(''.join(out))
        self.body.append(self.para('', 'TableText'))

    def save(self, path, title):
        ns = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
        head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        document = ('%s<w:document %s><w:body>%s<w:sectPr><w:footerReference w:type="default" r:id="rFooter"/>'
                    '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" '
                    'w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>'
                    % (head, ns, ''.join(self.body)))

        def style(sid, name, size, extra_p='', extra_r='', next_style='Normal'):
            return ('<w:style w:type="paragraph" w:styleId="%s"><w:name w:val="%s"/>%s<w:next w:val="%s"/><w:qFormat/>'
                    '<w:pPr>%s</w:pPr><w:rPr>%s<w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr></w:style>'
                    % (sid, name, '' if sid == 'Normal' else '<w:basedOn w:val="Normal"/>', next_style,
                       extra_p, extra_r, size, size))

        blue = '<w:b/><w:color w:val="1F3864"/>'
        styles = ('%s<w:styles %s><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" '
                  'w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:lang w:val="ru-RU"/></w:rPr>'
                  '</w:rPrDefault></w:docDefaults>' % (head, ns)
                  + style('Normal', 'Normal', 21, '<w:spacing w:after="100" w:line="259" w:lineRule="auto"/>')
                  + style('Title', 'Title', 36, '<w:spacing w:after="200"/>', blue)
                  + style('Heading1', 'heading 1', 30,
                          '<w:keepNext/><w:spacing w:before="320" w:after="140"/><w:outlineLvl w:val="0"/>', blue)
                  + style('Heading2', 'heading 2', 25,
                          '<w:keepNext/><w:spacing w:before="240" w:after="100"/><w:outlineLvl w:val="1"/>', blue)
                  + style('Heading3', 'heading 3', 22,
                          '<w:keepNext/><w:spacing w:before="160" w:after="60"/><w:outlineLvl w:val="2"/>', '<w:b/>')
                  + style('Quote', 'Quote', 20,
                          '<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="8EAADB"/></w:pBdr>'
                          '<w:ind w:left="340"/>', '<w:i/>')
                  + style('Bullet', 'Bullet', 21, '<w:spacing w:after="40"/><w:ind w:left="567" w:hanging="283"/>')
                  + style('TableText', 'Table Text', 18, '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>')
                  + '</w:styles>')
        footer = ('%s<w:ftr %s><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:fldSimple w:instr=" PAGE ">'
                  '<w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>' % (head, ns))
        rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
        doc_rels = ['<Relationship Id="rStyles" Type="%sstyles" Target="styles.xml"/>' % rel,
                    '<Relationship Id="rFooter" Type="%sfooter" Target="footer1.xml"/>' % rel]
        doc_rels += ['<Relationship Id="%s" Type="%shyperlink" Target="%s" TargetMode="External"/>'
                     % (rid, rel, escape(url, {'"': '&quot;'})) for rid, url in self.links]
        pkg = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        wml = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
        types = ('%s<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                 '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                 '<Default Extension="xml" ContentType="application/xml"/>'
                 '<Override PartName="/word/document.xml" ContentType="%sdocument.main+xml"/>'
                 '<Override PartName="/word/styles.xml" ContentType="%sstyles+xml"/>'
                 '<Override PartName="/word/footer1.xml" ContentType="%sfooter+xml"/>'
                 '<Override PartName="/docProps/core.xml" '
                 'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'
                 % (head, wml, wml, wml))
        core = ('%s<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>%s</dc:title></cp:coreProperties>'
                % (head, escape(BAD_XML.sub('', title))))
        root_rels = (head + pkg
                     + '<Relationship Id="rId1" Type="%sofficeDocument" Target="word/document.xml"/>' % rel
                     + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/'
                       'metadata/core-properties" Target="docProps/core.xml"/></Relationships>')
        with zipfile.ZipFile(path, 'x', zipfile.ZIP_DEFLATED) as z:
            z.writestr('[Content_Types].xml', types)
            z.writestr('_rels/.rels', root_rels)
            z.writestr('docProps/core.xml', core)
            z.writestr('word/document.xml', document)
            z.writestr('word/styles.xml', styles)
            z.writestr('word/footer1.xml', footer)
            z.writestr('word/_rels/document.xml.rels', head + pkg + ''.join(doc_rels) + '</Relationships>')


def build(data):
    d = Docx()
    d.p(data['title'], 'Title')
    if data.get('meta'):
        d.table([[k, v] for k, v in data['meta'].items()], [2700, WIDTH - 2700], header=False)
    if data.get('headline'):
        d.labeled('Главное:', data['headline'])

    groups = [(i, name, [f for f in data['findings'] if f['point'] == i])
              for i, name in enumerate(data['checklist'], 1)]
    rows = [['Пункт чек-листа', 'Оценка']]
    fills = {}
    for i, name, found in groups:
        v = point_verdict(found)
        fills[(len(rows), 1)] = VERDICTS[v][1]
        rows.append(['%d. %s' % (i, name), VERDICTS[v][0]])
    d.table(rows, [WIDTH - 2200, 2200], fills=fills)

    d.p('Разбор', 'Heading1')
    for i, name, found in groups:
        d.p('Пункт %d. %s — %s' % (i, name, VERDICTS[point_verdict(found)][0]), 'Heading2')
        for f in found:
            d.p('%s %s' % (f['id'], f['title']), 'Heading3')
            d.p('Цитата из документа:', bold=True)
            quotes = quotes_of(f)
            if quotes:
                for q in quotes:
                    d.p('«%s»' % q, 'Quote')
            else:
                d.p(MISSING, 'Quote')
            d.p('Сверка с пунктом:', bold=True)
            d.text_block(f['check'])
            table = f.get('table')
            if table:
                n = len(table['headers'])
                widths = [WIDTH // n] * n
                d.table([table['headers']] + table['rows'], widths)
            if f.get('fix') and f['verdict'] != '✅':
                d.labeled('Что нужно для проверки:' if f['verdict'] == '❓' else 'Что исправить:', f['fix'])
            if f.get('sources'):
                d.p('Источники:', bold=True)
                for s in f['sources']:
                    d.link(s['name'], s['url'])
            d.labeled('Вердикт:', VERDICTS[f['verdict']][0])

    d.p('Итог', 'Heading1')
    rows = [['Пункт', 'Оценка', 'Цитата из документа', 'Что исправить']]
    fills, bold = {}, []
    for i, name, found in groups:
        v = point_verdict(found)
        fills[(len(rows), 1)] = VERDICTS[v][1]
        bold.append(len(rows))
        ids = ', '.join(f['id'] for f in found)
        rows.append(['%d. %s' % (i, name), VERDICTS[v][0], 'см. ' + ids, '—' if v == '✅' else 'см. строки ниже'])
        for f in found:
            fills[(len(rows), 1)] = VERDICTS[f['verdict']][1]
            q = '\n'.join('«%s»' % x for x in quotes_of(f)) or MISSING
            fix = '—' if f['verdict'] == '✅' else f['fix']
            rows.append(['%s %s' % (f['id'], f['title']), VERDICTS[f['verdict']][0], q, fix])
    d.table(rows, [2100, 1300, 3119, 3119], fills=fills, bold_rows=bold)

    unchecked = [f for f in data['findings'] if f['verdict'] == '❓']
    limits = data.get('limitations', [])
    if unchecked or limits:
        d.p('Что не проверено', 'Heading1')
        for f in unchecked:
            d.p('•  %s %s. Нужно: %s' % (f['id'], f['title'].rstrip('.'), f['fix']), 'Bullet')
        for item in limits:
            d.p('•  ' + item, 'Bullet')

    sources = {}
    for f in data['findings']:
        for s in f.get('sources', []):
            sources.setdefault(s['url'], s['name'])
    if sources:
        d.p('Источники', 'Heading1')
        for url, name in sources.items():
            d.link(name, url)
    return d


def free_path(path):
    base, ext = os.path.splitext(path)
    n = 2
    while os.path.exists(path):
        path = '%s_%d%s' % (base, n, ext)
        n += 1
    return path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('json')
    ap.add_argument('--text', help='извлеченный текст документа для проверки цитат')
    ap.add_argument('--out', required=True)
    args = ap.parse_args()
    with open(args.json, encoding='utf-8') as f:
        data = json.load(f)
    text = None
    if args.text:
        with open(args.text, encoding='utf-8') as f:
            text = f.read()
        # колонтитулы-разделители страниц не должны разрывать цитату
        text = re.sub(r'\n*===== СТРАНИЦА PDF \d+ =====\n', '\n', text)
    errors = validate(data, text)
    if errors:
        print('Отчет не создан. Исправьте:')
        for e in errors:
            print(' - ' + e)
        sys.exit(1)
    out = free_path(os.path.abspath(args.out if args.out.lower().endswith('.docx') else args.out + '.docx'))
    build(data).save(out, data['title'])
    print('Отчет: ' + out)
    for i, name in enumerate(data['checklist'], 1):
        print('  %d. %s — %s' % (i, name, VERDICTS[point_verdict([f for f in data['findings'] if f['point'] == i])][0]))
    if text is None:
        print('ВНИМАНИЕ: цитаты не проверены, потому что не передан --text')


if __name__ == '__main__':
    main()
