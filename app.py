import json
import math
import os
from decimal import Decimal, ROUND_HALF_UP
from email import policy
from email.parser import BytesParser
from html import escape
from io import BytesIO
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from statistics import mean
from string import Template
from urllib.parse import parse_qs, urlencode, urlsplit
from webbrowser import open as open_browser
from zipfile import ZipFile

APP_DIR = Path(__file__).resolve().parent
DATA_FILE = APP_DIR / 'products.json'
PAGE = Template((APP_DIR / 'screen.html').read_text(encoding='utf-8'))
EXCEL_TEMPLATE = APP_DIR / 'ROP_Template.xlsx'
MAX_UPLOAD_SIZE = 5 * 1024 * 1024
MAX_EXCEL_ROWS = 1000

DEFAULT_TARGET_DAYS = '7'

EXAMPLE = {
    'name': '원두',
    'stock': '7',
    'average_lead_time': '2',
    'max_lead_time': '2',
    'daily_sales': '3, 3, 6',
    'average_sales': '4',
    'target_days': DEFAULT_TARGET_DAYS,
}


def calculate_rop(values):
    stock = float(values['stock'])
    average_lead_time = float(values['average_lead_time'])
    max_lead_time = float(values['max_lead_time'])
    average_sales = float(values['average_sales'])
    daily_sales = []
    for item in values['daily_sales'].replace(',', ' ').split():
        daily_sales.append(float(item))

    numbers = [stock, average_lead_time, max_lead_time, average_sales] + daily_sales
    if any(not math.isfinite(number) or number < 0 for number in numbers):
        raise ValueError('수량과 리드타임은 0 이상의 숫자로 입력하세요.')
    if not 1 <= len(daily_sales) <= 10:
        raise ValueError('일일 판매량은 최근 기록을 1~10개 입력하세요.')
    if average_lead_time > max_lead_time:
        raise ValueError('최대 리드타임은 평균 리드타임 이상이어야 합니다.')

    max_sales = max(daily_sales)
    if average_sales > max_sales:
        raise ValueError('평균 판매량은 입력한 일일 판매량의 최댓값 이하여야 합니다.')

    lead_time_demand = average_sales * average_lead_time
    safety_stock = max_sales * max_lead_time - lead_time_demand
    rop = lead_time_demand + safety_stock
    try:
        target_days = int(values.get('target_days', DEFAULT_TARGET_DAYS))
        target_stock = average_sales * target_days
    except (ValueError, OverflowError):
        raise ValueError('목표 재고 기간을 1일 이상의 정수로 입력하세요.')
    if target_days < 1:
        raise ValueError('목표 재고 기간을 1일 이상의 정수로 입력하세요.')
    if not all(math.isfinite(number) for number in [safety_stock, rop, target_stock]):
        raise ValueError('입력값이 너무 큽니다. 수량과 리드타임을 확인하세요.')

    if stock <= lead_time_demand and rop > 0:
        status, style = '즉시 발주', 'urgent'
    elif stock <= rop and rop > 0:
        status, style = '발주 준비', 'watch'
    else:
        status, style = '재고 충분', 'normal'

    order = Decimal(0)
    if style != 'normal':
        target_quantity = Decimal(values['average_sales']) * target_days
        order = max(Decimal(0), target_quantity - Decimal(values['stock']))
    rounded_order = int(order.to_integral_value(rounding=ROUND_HALF_UP))
    return {
        'rop': rop, 'safety_stock': safety_stock, 'order': rounded_order,
        'target_met': order == 0,
        'target_days': target_days, 'max_sales': max_sales, 'status': status, 'style': style,
    }


def read_products():
    if DATA_FILE.exists():
        return json.loads(DATA_FILE.read_text(encoding='utf-8'))
    return {}


def save_products(products):
    temporary = DATA_FILE.with_suffix('.tmp')
    temporary.write_text(json.dumps(products, ensure_ascii=False, indent=2), encoding='utf-8')
    temporary.replace(DATA_FILE)


INITIAL_ROWS = 5
MAX_MANUAL_ROWS = 50
COLUMNS = {
    'name': '상품명',
    'stock': '현재 재고',
    'average_lead_time': '평균 리드타임',
    'max_lead_time': '최대 리드타임',
    'daily_sales': '일일 판매량',
    'average_sales': '일평균 판매량',
    'target_days': '목표 재고 기간',
}


SALES_DAYS = {f'sales_day{day}': f'{day}일차 판매량' for day in range(1, 4)}
MANUAL_COLUMNS = {}
for key, label in COLUMNS.items():
    if key == 'daily_sales':
        MANUAL_COLUMNS.update(SALES_DAYS)
    else:
        MANUAL_COLUMNS[key] = label


def with_sales_average(values, daily_cells):
    recorded = [cell for cell in daily_cells if cell]
    quantities = [float(cell) for cell in recorded]
    if any(not math.isfinite(value) or value < 0 for value in quantities):
        raise ValueError('일차별 판매량은 0 이상의 숫자로 입력하세요.')
    return dict(values, daily_sales=', '.join(recorded),
                average_sales=str(mean(quantities)) if quantities else '')


def evaluate_rows(rows):
    results = []
    valid_entries = {}
    errors = []
    for row_number, values in rows:
        try:
            if 'sales_day1' in values:
                values = with_sales_average(values, [values[key] for key in SALES_DAYS])
            missing = [label for key, label in COLUMNS.items() if not values[key]]
            if not values['daily_sales'] and 'sales_day1' in values:
                raise ValueError('1~3일차 판매량을 한 칸 이상 입력하세요.')
            if missing:
                raise ValueError('다음 항목을 입력하세요. ' + ', '.join(missing))
            name = values['name']
            if len(name) > 80:
                raise ValueError('상품명은 80자까지 입력할 수 있습니다.')
            if name in valid_entries:
                raise ValueError('같은 상품명이 이미 입력되어 있습니다.')
            result = calculate_rop(values)
        except ValueError as error:
            message = str(error)
            if message.startswith('could not convert'):
                message = '수량과 리드타임을 숫자로 입력하세요.'
            errors.append(f'{row_number}행 · {message}')
            continue
        valid_entries[name] = values
        results.append((name, result))
    if not results and not errors:
        errors.append('상품 정보를 한 행 이상 입력하세요.')
    return results, valid_entries, errors


def read_excel(data):
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise ValueError('엑셀 업로드에 필요한 패키지를 설치하세요. 터미널 명령어는 README.txt에 있습니다.')

    try:
        with ZipFile(BytesIO(data)) as archive:
            if sum(item.file_size for item in archive.infolist()) > 25 * 1024 * 1024:
                raise ValueError()
        workbook = load_workbook(BytesIO(data), read_only=True, data_only=True, keep_links=False)
        try:
            sheet = workbook.worksheets[0]
            if sheet.max_row and sheet.max_row > MAX_EXCEL_ROWS + 1:
                raise OverflowError()
            rows = sheet.iter_rows(max_col=9, values_only=True)
            header = next(rows, ())
            labels = tuple(''.join(str(cell).split()) if cell is not None else '' for cell in header)
            expected = tuple(label.replace(' ', '') for label in COLUMNS.values())
            daily_headers = [('1일차판매량', '2일차판매량', '3일차판매량'), ('일일판매량', '', '')]
            separate_days = labels[:4] == expected[:4] and labels[4:7] in daily_headers and labels[7:] == expected[5:]
            if not separate_days and labels != expected + ('', ''):
                raise ValueError('headers')
            products = []
            errors = []
            for row_number, cells in enumerate(rows, start=2):
                if row_number > MAX_EXCEL_ROWS + 1:
                    raise OverflowError()
                cells = tuple('' if cell is None else str(cell).strip() for cell in cells)
                if separate_days:
                    daily_cells = [cell for cell in cells[4:7] if cell]
                    if not any(cells[:7] + cells[8:]):
                        continue
                    try:
                        quantities = [float(cell) for cell in daily_cells]
                        if any(not math.isfinite(value) or value < 0 for value in quantities):
                            raise ValueError()
                    except ValueError:
                        errors.append(f'{row_number}행 · 일차별 판매량 칸에는 0 이상의 숫자 하나씩 입력하세요.')
                        continue
                    average = str(mean(quantities)) if quantities else ''
                    cells = cells[:4] + (', '.join(daily_cells), average, cells[8])
                if any(cells[:len(COLUMNS)]):
                    products.append((row_number, dict(zip(COLUMNS, cells))))
            return products, errors
        finally:
            workbook.close()
    except OverflowError:
        raise ValueError(f'엑셀 양식에는 상품을 최대 {MAX_EXCEL_ROWS:,}개까지 입력할 수 있습니다.')
    except Exception as error:
        if isinstance(error, ValueError) and str(error) == 'headers':
            raise ValueError('첫 행의 열 이름과 순서를 확인하세요. 화면에서 내려받은 엑셀 양식을 사용하세요.') from error
        raise ValueError('엑셀 파일을 읽을 수 없습니다. .xlsx 형식으로 저장한 파일을 선택하세요.') from error


def render_inputs(entries):
    rows = []
    for index in range(max(INITIAL_ROWS, len(entries))):
        values = entries[index] if index < len(entries) else {}
        if 'sales_day1' not in values:
            recorded = values.get('daily_sales', '').replace(',', ' ').split()[-3:]
            values = dict(values, **dict(zip(SALES_DAYS, recorded)))
        cells = [f'<th scope="row">{index + 1}</th>']
        for key, label in MANUAL_COLUMNS.items():
            default = DEFAULT_TARGET_DAYS if key == 'target_days' else ''
            value = escape(values.get(key, default))
            name = f'{key}_{index}'
            accessible_name = f'aria-label="{index + 1}행 {label}"'
            attributes = 'type="number" min="0" step="any"'
            if key == 'name':
                attributes = 'maxlength="80"'
            elif key == 'target_days':
                attributes = 'type="number" min="1" step="1"'
            elif key == 'average_sales':
                attributes = 'readonly data-sales-average'
            elif key in SALES_DAYS:
                attributes += ' data-daily-sales'
            cells.append(f'<td><input name="{name}" {accessible_name} {attributes} value="{value}"></td>')
        rows.append('<tr>' + ''.join(cells) + '</tr>')
    return ''.join(rows)


def render_page(entries=(), products=None, results=(), message='', errors=(), mode='home'):
    saved_rows = []
    for name, product in (products or {}).items():
        summary = calculate_rop(product)
        url = '/?' + urlencode({'mode': 'manual', 'product': name})
        saved_rows.append(
            f'<tr><th scope="row"><a href="{escape(url)}">{escape(name)}</a></th>'
            f'<td>{float(product["stock"]):.2f}</td><td>{summary["rop"]:.2f}</td>'
            f'<td><span class="badge {summary["style"]}">{summary["status"]}</span></td></tr>'
        )

    result_rows = []
    for name, summary in results:
        note = ''
        if summary['style'] != 'normal' and summary['target_met']:
            note = '<small class="order-note">설정한 목표 재고 충족</small>'
        result_rows.append(
            f'<tr data-status="{summary["style"]}"><th scope="row">{escape(name)}</th>'
            f'<td>{summary["max_sales"]:.2f}</td><td>{summary["safety_stock"]:.2f}</td>'
            f'<td>{summary["rop"]:.2f}</td>'
            f'<td><span class="badge {summary["style"]}">{summary["status"]}</span></td>'
            f'<td>{summary["target_days"]}일</td><td>{summary["order"]}{note}</td></tr>'
        )

    return PAGE.substitute(
        back_visibility='hidden' if mode == 'home' else '',
        home_visibility='' if mode == 'home' else 'hidden',
        manual_visibility='' if mode == 'manual' else 'hidden',
        excel_visibility='' if mode == 'excel' else 'hidden',
        results_visibility='' if mode != 'home' else 'hidden',
        input_rows=render_inputs(entries),
        row_count=max(INITIAL_ROWS, len(entries)),
        max_manual_rows=MAX_MANUAL_ROWS,
        default_target_days=DEFAULT_TARGET_DAYS,
        sort_visibility='' if result_rows else 'hidden',
        result_rows=''.join(result_rows) or '<tr><td colspan="7">상품을 입력하면 계산 결과가 여기에 표시됩니다.</td></tr>',
        rows=''.join(saved_rows) or '<tr><td colspan="4">저장한 상품이 없습니다.</td></tr>',
        message=f'<p class="notice" role="status">{escape(message)}</p>' if message else '',
        error=''.join(f'<p class="error" role="alert">{escape(error)}</p>' for error in errors),
    )


class InventoryHandler(BaseHTTPRequestHandler):
    def send_page(self, html, status=200):
        body = html.encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        url = urlsplit(self.path)
        if url.path == '/app-icon.png':
            body = (APP_DIR / 'app-icon.png').read_bytes()
            self.send_response(200)
            self.send_header('Content-Type', 'image/png')
            self.send_header('Content-Length', str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        if url.path == '/template.xlsx':
            body = EXCEL_TEMPLATE.read_bytes()
            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            self.send_header('Content-Disposition', 'attachment; filename="ROP_Template.xlsx"')
            self.send_header('Content-Length', str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        if url.path != '/':
            self.send_error(404)
            return

        query = parse_qs(url.query)
        mode = query.get('mode', ['home'])[0]
        if mode == 'excel':
            self.send_page(render_page(mode='excel'))
            return
        if mode != 'manual' and not any(key in query for key in ['example', 'product']):
            self.send_page(render_page())
            return

        products = read_products()
        if 'example' in query:
            entries = [EXAMPLE]
        else:
            entries = [products[name] for name in query.get('product', [])[:MAX_MANUAL_ROWS] if name in products]
        results = [(values['name'], calculate_rop(values)) for values in entries]
        message = f'상품 {len(entries)}개를 저장했습니다.' if entries and 'saved' in query else ''
        if entries and 'product' in query and any('sales_day1' not in values for values in entries):
            message = '이전 상품을 불러왔습니다. 다시 계산하면 입력 표에 표시된 최근 최대 3일의 기록을 사용합니다.'
        self.send_page(render_page(entries, products, results, message, mode='manual'))

    def upload_excel(self):
        try:
            size = int(self.headers.get('Content-Length', '0'))
            if not 0 < size <= MAX_UPLOAD_SIZE:
                raise ValueError('5MB 이하의 엑셀 파일을 선택하세요.')
            content_type = self.headers.get('Content-Type', '')
            if not content_type.startswith('multipart/form-data;'):
                raise ValueError('엑셀 파일을 선택하세요.')
            header = f'Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n'
            form = BytesParser(policy=policy.default).parsebytes(header.encode('ascii') + self.rfile.read(size))
            file = next((part for part in form.iter_parts()
                         if part.get_param('name', header='content-disposition') == 'workbook'), None)
            if file is None or not (file.get_filename() or '').lower().endswith('.xlsx'):
                raise ValueError('.xlsx 파일을 선택하세요.')
            rows, errors = read_excel(file.get_payload(decode=True))
            results, _, row_errors = evaluate_rows(rows) if rows or not errors else ([], {}, [])
            errors.extend(row_errors)
        except ValueError as error:
            self.send_page(render_page(errors=[str(error)], mode='excel'), 400)
            return

        message = f'상품 {len(results)}개의 발주 결과를 계산했습니다.' if results else ''
        self.send_page(render_page(results=results, message=message, errors=errors, mode='excel'),
                       400 if errors else 200)

    def do_POST(self):
        if self.path == '/upload':
            self.upload_excel()
            return
        if self.path != '/':
            self.send_error(404)
            return
        size = int(self.headers.get('Content-Length', '0'))
        if not 0 < size <= 512 * 1024:
            self.send_error(400)
            return

        fields = parse_qs(self.rfile.read(size).decode('utf-8'), keep_blank_values=True)
        try:
            row_count = int(fields.get('row_count', [INITIAL_ROWS])[0])
            if not INITIAL_ROWS <= row_count <= MAX_MANUAL_ROWS:
                raise ValueError()
        except ValueError:
            self.send_error(400)
            return

        entries = []
        rows = []
        for index in range(row_count):
            values = {key: fields.get(f'{key}_{index}', [''])[0].strip() for key in MANUAL_COLUMNS if key != 'average_sales'}
            entries.append(values)
            if any(value for key, value in values.items() if key != 'target_days'):
                rows.append((index + 1, values))
        products = read_products()
        results, valid_entries, errors = evaluate_rows(rows)

        if errors:
            self.send_page(render_page(entries, products, results, errors=errors, mode='manual'), 400)
            return

        if fields.get('action') == ['save']:
            updated = products.copy()
            updated.update(valid_entries)
            try:
                save_products(updated)
            except OSError:
                self.send_page(render_page(
                    entries, products, results, errors=['상품을 저장할 수 없습니다. 폴더의 쓰기 권한을 확인하세요.']
                ), 500)
                return
            self.send_response(303)
            query = urlencode({'mode': 'manual', 'product': list(valid_entries), 'saved': '1'}, doseq=True)
            self.send_header('Location', '/?' + query)
            self.end_headers()
        else:
            self.send_page(render_page(entries, products, results, mode='manual'))


if __name__ == '__main__':
    hosted_port = os.environ.get('PORT')
    host = '0.0.0.0' if hosted_port else '127.0.0.1'
    port = int(hosted_port) if hosted_port else 0
    with HTTPServer((host, port), InventoryHandler) as server:
        url = f'http://{host}:{server.server_port}/'
        print(f'서버 주소 {url}', flush=True)
        if not hosted_port:
            print('프로그램을 종료하려면 터미널에서 Control+C를 누르세요.', flush=True)
            open_browser(url)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
