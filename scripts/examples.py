"""Build deterministic, synthetic ExcelMedic demonstrations with the Python standard library."""
import argparse
import csv
import datetime
import pathlib
import zipfile
from xml.sax.saxutils import escape, quoteattr

ROOT = pathlib.Path(__file__).resolve().parents[1]
MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
CONTENT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
REGIONS = ['Алматы', 'Астана', 'Түркістан', 'Өскемен', 'Қарағанды', 'Ақтау', 'Шымкент', 'Павлодар']
GOODS = ['Каталог', 'Календарь', 'Буклет', 'Плакат', 'Наклейки', 'Блокнот', 'Открытка']
HEADER = ['Код заказа', 'Город', 'Продукт', 'Количество', 'Сумма, ₸', 'Дата заказа', 'Статус']
STYLES = f"""<styleSheet xmlns="{MAIN}">
<fonts count="2">
 <font><sz val="11"/><name val="Calibri"/></font>
 <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
</fonts>
<fills count="3">
 <fill><patternFill patternType="none"/></fill>
 <fill><patternFill patternType="gray125"/></fill>
 <fill><patternFill patternType="solid"><fgColor rgb="FF11655B"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2">
 <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
 <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFill="1" applyFont="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""


def cell(value, col, row):
    address = f'{chr(65 + col)}{row}'
    attr = f'r="{address}" s="{1 if row == 1 else 0}"'
    if isinstance(value, tuple):
        expression, cached = value
        kind = 'e' if str(cached).startswith('#') else 'n'
        return f'<c {attr} t="{kind}"><f>{escape(expression)}</f><v>{cached}</v></c>'
    if isinstance(value, int):
        return f'<c {attr}><v>{value}</v></c>'
    return f'<c {attr} t="inlineStr"><is><t xml:space="preserve">{escape(value)}</t></is></c>'


def worksheet(data, hidden=False):
    rows = []
    for index, row in enumerate(data, 1):
        attr = ' hidden="1"' if hidden and index == 3 else ''
        cells = ''.join(cell(v, j, index) for j, v in enumerate(row) if v is not None)
        rows.append(f'<row r="{index}"{attr}>{cells}</row>')
    widths = ''.join(f'<col min="{c}" max="{c}" width="21" customWidth="1"/>'
                     for c in range(1, len(data[0]) + 1))
    return (f'<worksheet xmlns="{MAIN}"><sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            f'</sheetView></sheetViews><cols>{widths}</cols><sheetData>{"".join(rows)}</sheetData></worksheet>')


def relation(index, kind, target):
    return f'<Relationship Id="rId{index}" Type="{REL}/{kind}" Target="{target}"/>'


def workbook(target, sheets, hidden=False, damage=False):
    types = [('workbook.xml', 'sheet.main'), ('styles.xml', 'styles')]
    tabs = []
    links = [relation(100, 'styles', 'styles.xml')]
    with zipfile.ZipFile(target, 'w') as archive:
        def part(name, text):
            info = zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0))
            info.create_system = 0
            archive.writestr(info, text.encode('utf-8'), compress_type=zipfile.ZIP_DEFLATED)

        for i, (name, data) in enumerate(sheets.items(), 1):
            filename = f'worksheets/sheet{i}.xml'
            state = ' state="hidden"' if hidden and i == 2 else ''
            tabs.append(f'<sheet name={quoteattr(name)} sheetId="{i}" r:id="rId{i}"{state}/>')
            links.append(relation(i, 'worksheet', filename))
            types.append((filename, 'worksheet'))
            xml = worksheet(data, hidden and i == 1)
            if damage and i == 2:
                xml = xml[:xml.index('<row r="3"')] + '<row r="3"><c r="A3"><v>'
            part('xl/' + filename, xml)

        part('xl/styles.xml', STYLES)
        part('xl/workbook.xml', f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><bookViews><workbookView/>'
             f'</bookViews><sheets>{"".join(tabs)}</sheets><calcPr calcId="191029"/></workbook>')
        part('xl/_rels/workbook.xml.rels', f'<Relationships xmlns="{PKG}">{"".join(links)}</Relationships>')
        part('_rels/.rels', f'<Relationships xmlns="{PKG}">{relation(1, "officeDocument", "xl/workbook.xml")}</Relationships>')
        overrides = ''.join(f'<Override PartName="/xl/{path}" ContentType="{CONTENT}{kind}+xml"/>' for path, kind in types)
        part('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
             '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
             f'<Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>')


def orders():
    rows = [HEADER]
    for i in range(1, 37):
        date = datetime.date(2026, 4, 1) + datetime.timedelta(days=i - 1)
        rows.append([f'{i:06}', REGIONS[(i-1) % 8], GOODS[(i-1) % 7], (i*3) % 40 + 1,
                     ((i * 373) % 85 + 10) * 250, date.isoformat(), ['Принят', 'Оплачен', 'Отправлен'][i % 3]])
    rows[1][1] = '  Алматы  '
    rows[2][4] = '12 500,50'
    rows[3][5] = '31.04.2026'
    rows[4][3] = None
    rows[5][2] = 'Наклейки\u00a0 '
    rows[6][5] = '03/04/2026'
    rows[7][4] = ('D8/0', '#DIV/0!')
    rows[8] = rows[2].copy()
    rows[9][6] = ' На   складе '
    rows[10][1] = 'Аста\u200bна'
    rows[12][4] = '3 400,75'
    rows[13][2] = ' Блокнот'
    rows[14][1] = None
    rows[19][2] = 'Блокнот  '
    rows[20][4] = '14900'
    rows[22][5] = '29.02.2025'
    rows[25] = rows[18].copy()
    rows[30][6] = None
    rows[34][3] = '14'
    return rows


def large(target, count):
    with target.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.writer(f)
        writer.writerow(['ID', 'City', 'Product', 'Quantity', 'Total'])
        for i in range(count):
            city = REGIONS[i % 8]
            writer.writerow([f'{i:09}', city if i % 29 else ' ' + city + ' ', GOODS[i % 7], i % 37 + 1, i % 9999 + 100])


def build(folder):
    folder.mkdir(parents=True, exist_ok=True)
    rows = orders()
    with (folder / 'demo-dirty-data.csv').open('w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f, delimiter=';').writerows([[v[1] if isinstance(v, tuple) else v for v in row] for row in rows])
    workbook(folder / 'demo-dirty-data.xlsx', {'Заказы': rows, 'Тарифы': [
        ['Продукт', 'Цена, ₸'], *[[good, 250 + i * 50] for i, good in enumerate(GOODS)]]})
    workbook(folder / 'demo-duplicates.xlsx', {'Группы': [
        ['ID', 'Организация'], ['01', 'ТОО «Альфа»'], ['02', 'альфа ТОО'], ['03', 'ТОО Альфа'],
        ['04', 'Альфа  ТОО'], ['01', 'ТОО «Альфа»'], ['05', 'Компания Бета']]})
    workbook(folder / 'demo-invalid-dates.xlsx', {'Календарь': [
        ['Event', 'Date'], ['A', '29.02.2025'], ['B', '29.02.2024'], ['C', '03/04/2026'], ['D', '2026-15-01']]})
    workbook(folder / 'demo-formula-errors.xlsx', {'Проверка': [
        ['A', 'B', 'Total'], [2, 3, ('A2+B2', 5)], [1, 3, ('A3+B3', 4)], [2, 1, 999],
        [3, 6, ('A5+B5', 9)], [5, 0, ('A6/B6', '#DIV/0!')], [1, 4, ('#REF!+B7', '#REF!')]]})
    workbook(folder / 'demo-missing-values.xlsx', {'Поля': [
        ['ID', 'City', 'Amount', 'Note'], ['01', '', 0, None], ['02', '  ', None, None],
        [], ['03', 'NULL', 'N/A', None], ['04', 'Астана', 45, None]]})
    group = [['ID', 'Тауар'], ['01', 'Кітап'], ['02', 'Қалам']]
    workbook(folder / 'demo-multiple-sheets.xlsx', {'Данные': group, 'Архив': group, 'Сводка': rows[:4]}, hidden=True)
    workbook(folder / 'demo-kazakhstan.xlsx', {'Қазақстан': [
        ['ID', 'ЖСН', 'БИН', 'IBAN', 'Телефон', 'Мәтін'],
        ['K-01', '000000000001', '0123', 'KZ00TEST', '000', 'Ә Ғ Қ Ң Ө Ұ Ү Һ І'],
        ['K-02', '99999', '000000000001', 'KZ000000000000000000', '123', 'Қазақша']]})
    workbook(folder / 'demo-old-version.xlsx', {'Orders': [
        ['ID', 'City', 'Amount'], ['01', 'Алматы', 15], ['02', 'Астана', 12], ['03', 'Ақтау', 34]]})
    workbook(folder / 'demo-new-version.xlsx', {'Orders': [
        ['ID', 'City', 'Amount'], ['01', 'Алматы', 15], ['02', 'Астана', 21], ['04', 'Өскемен', 54]]})
    workbook(folder / 'demo-recovery.xlsx', {'Целый': group, 'Повреждён': group}, damage=True)
    large(folder / 'demo-large-data.csv', 1000)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--large', type=int, metavar='ROWS')
    parser.add_argument('--out', type=pathlib.Path, help='New CSV destination for --large')
    args = parser.parse_args()
    if args.large is None:
        build(ROOT / 'examples')
    else:
        if not args.out or args.out.exists() or args.large < 0:
            parser.error('Specify a nonnegative count and a new --out path.')
        args.out.parent.mkdir(parents=True, exist_ok=True)
        large(args.out, args.large)
