import json
import sys
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from unittest.mock import patch

import browser_scraper as scraper
from openpyxl import load_workbook


class Site(BaseHTTPRequestHandler):
    api_error = None
    api_calls = 0
    def log_message(self, *args): pass
    def do_GET(self):
        path = self.path.split('?', 1)[0]
        content_type = 'text/html; charset=utf-8'
        if path == '/robots.txt':
            content = b'User-agent: *\nAllow: /\n'
        elif path == '/collections/test':
            content = b'<html><body><div class="product-item"><a href="/products/first">First</a></div><div class="product-item"><a href="/products/second">Second</a></div></body></html>'
        elif path.endswith('.js'):
            Site.api_calls += 1
            if self.api_error:
                self.send_error(self.api_error); return
            handle = path.rsplit('/', 1)[-1][:-3]
            content_type = 'application/json'
            content = json.dumps({'handle':handle,'id':123,'title':handle,'price_min':None,'price_max':1000,'description':'<p>Product description</p>','variants':[{'id':1,'price':1000}], 'images':['/file.gif'], 'media':[]}).encode()
        elif path.startswith('/products/'):
            content = b'<html><body><main><h1>Product</h1><div class="product-customInformation">Shipping terms</div><div id="tab-additional-information">Delivery</div><div id="tab-refund-return-amp-exchange">Returns</div></main></body></html>'
        elif path == '/file.gif':
            content_type = 'image/gif'; content = b'GIF89a'
        else:
            self.send_error(404); return
        self.send_response(200); self.send_header('Content-Type', content_type); self.send_header('Content-Length', str(len(content))); self.end_headers(); self.wfile.write(content)


class BrowserFlowTests(unittest.TestCase):
    def test_start_visits_two_products_and_exports(self):
        server = ThreadingHTTPServer(('127.0.0.1', 0), Site)
        thread = threading.Thread(target=server.serve_forever, daemon=True); thread.start()
        base = f'http://127.0.0.1:{server.server_port}'
        try:
            with tempfile.TemporaryDirectory() as temp:
                out = Path(temp)
                with patch.object(scraper, 'BASE', base), patch.object(scraper, 'OUT', out), patch.object(scraper, 'QUEUE_FILE', out/'queue.json'), patch.object(sys, 'argv', ['browser_scraper.py','--start-page',base+'/collections/test','--verify','--verify-count','2']):
                    scraper.main()
                queue = json.loads((out/'queue.json').read_text(encoding='utf-8'))
                self.assertEqual([q['status'] for q in queue], ['done','done'])
                self.assertEqual((out/'products'/'first'/'media'/'001.gif').read_bytes(), b'GIF89a')
                self.assertIsNone(json.loads((out/'products'/'first'/'product.json').read_text(encoding='utf-8'))['price_min'])
                wb = load_workbook(out/'products.xlsx', read_only=True)
                self.assertEqual(wb['Products'].max_row, 3)
                wb.close()
        finally:
            server.shutdown(); server.server_close(); thread.join()

    def test_rate_limit_records_failure_and_stops_requests(self):
        Site.api_error = 429
        Site.api_calls = 0
        server = ThreadingHTTPServer(('127.0.0.1', 0), Site)
        thread = threading.Thread(target=server.serve_forever, daemon=True); thread.start()
        base = f'http://127.0.0.1:{server.server_port}'
        try:
            with tempfile.TemporaryDirectory() as temp:
                out = Path(temp)
                with patch.object(scraper, 'BASE', base), patch.object(scraper, 'OUT', out), patch.object(scraper, 'QUEUE_FILE', out/'queue.json'), patch.object(sys, 'argv', ['browser_scraper.py','--start-page',base+'/collections/test','--verify']):
                    with self.assertRaisesRegex(RuntimeError, 'HTTP 429'):
                        scraper.main()
                queue = json.loads((out/'queue.json').read_text(encoding='utf-8'))
                self.assertEqual(queue[0]['status'], 'failed')
                self.assertIn('HTTP 429', queue[0]['error'])
                self.assertEqual(queue[1]['status'], 'pending')
                self.assertEqual(Site.api_calls, 1)
                wb = load_workbook(out/'products.xlsx', read_only=True)
                self.assertIn('HTTP 429', wb['Errors']['C2'].value)
                wb.close()
        finally:
            Site.api_error = None
            server.shutdown(); server.server_close(); thread.join()


if __name__ == '__main__': unittest.main()
