"""Tara Feed - Coupon server. Saves every coupon directly into Copun.xlsx"""
import json, os, socket, threading
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs
from openpyxl import Workbook, load_workbook

BASE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(BASE, 'Copun.xlsx')
HTML = os.path.join(BASE, 'index.html')
HEAD = ['Coupon No', 'Added On', 'Status', 'Used On']
PORT = 8000
lock = threading.Lock()


def now():
    return datetime.now().strftime('%d/%m/%Y %H:%M')


def norm(v):
    return str(v if v is not None else '').strip().upper()


def open_book():
    if not os.path.exists(XLSX):
        wb = Workbook()
        wb.active.title = 'Coupons'
        wb.save(XLSX)
    wb = load_workbook(XLSX)
    ws = wb['Coupons'] if 'Coupons' in wb.sheetnames else wb.active
    if ws['A1'].value is None:
        for i, h in enumerate(HEAD, 1):
            ws.cell(row=1, column=i, value=h)
        for col, w in zip('ABCD', (18, 18, 10, 18)):
            ws.column_dimensions[col].width = w
    return wb, ws


def find_row(ws, no):
    n = norm(no)
    for r in range(2, ws.max_row + 1):
        if norm(ws.cell(row=r, column=1).value) == n:
            return r
    return None


def total(ws):
    return sum(1 for r in range(2, ws.max_row + 1) if norm(ws.cell(row=r, column=1).value))


def coupon(ws, r):
    g = lambda c: ws.cell(row=r, column=c).value
    return {'no': str(g(1)), 'added': g(2) or '', 'status': g(3) or 'Active', 'used': g(4) or ''}


def handle(path, query, body):
    try:
        with lock:
            wb, ws = open_book()
            if path == '/api/count':
                return {'ok': True, 'total': total(ws)}
            if path == '/api/check':
                r = find_row(ws, query.get('no', [''])[0])
                return {'ok': True, 'found': bool(r), 'coupon': coupon(ws, r) if r else None, 'total': total(ws)}
            no = str(body.get('no', '')).strip()
            if path == '/api/add':
                if not no:
                    return {'ok': False, 'error': 'Coupon number is required'}
                if find_row(ws, no):
                    return {'ok': False, 'dup': True, 'error': 'Coupon "%s" already exists.' % no}
                r = ws.max_row + 1
                ws.cell(row=r, column=1, value=no).number_format = '@'
                ws.cell(row=r, column=2, value=now())
                ws.cell(row=r, column=3, value='Active')
                wb.save(XLSX)
                return {'ok': True, 'total': total(ws)}
            if path == '/api/use':
                r = find_row(ws, no)
                if not r:
                    return {'ok': False, 'error': 'Coupon not found'}
                ws.cell(row=r, column=3, value='Used')
                ws.cell(row=r, column=4, value=now())
                wb.save(XLSX)
                return {'ok': True}
    except PermissionError:
        return {'ok': False, 'error': 'Copun.xlsx is open in Excel. Close it and try again.'}
    except Exception as e:
        return {'ok': False, 'error': str(e)}
    return {'ok': False, 'error': 'Unknown request'}


class H(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def send(self, code, data, ctype):
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(data)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        u = urlparse(self.path)
        if u.path in ('/', '/index.html'):
            with open(HTML, 'rb') as f:
                return self.send(200, f.read(), 'text/html; charset=utf-8')
        if u.path.startswith('/api/'):
            return self.send(200, json.dumps(handle(u.path, parse_qs(u.query), {})).encode(), 'application/json')
        self.send(404, b'Not found', 'text/plain')

    def do_POST(self):
        n = int(self.headers.get('Content-Length', 0))
        try:
            body = json.loads(self.rfile.read(n) or b'{}')
        except Exception:
            body = {}
        self.send(200, json.dumps(handle(urlparse(self.path).path, {}, body)).encode(), 'application/json')


def lan_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(('8.8.8.8', 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return 'localhost'


if __name__ == '__main__':
    print('=' * 50)
    print(' Tara Feed - Coupon system is running')
    print(' This PC :  http://localhost:%d' % PORT)
    print(' Phone   :  http://%s:%d  (same Wi-Fi)' % (lan_ip(), PORT))
    print(' Data is saved in: ' + XLSX)
    print(' Close this window to stop.')
    print('=' * 50)
    ThreadingHTTPServer(('0.0.0.0', PORT), H).serve_forever()
