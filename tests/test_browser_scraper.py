import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from bs4 import BeautifulSoup
from openpyxl import load_workbook
import browser_scraper as scraper


class ScraperTests(unittest.TestCase):
    def test_product_url_is_canonical_and_rejects_other_sites(self):
        self.assertEqual(scraper.normal_url('/collections/study/products/table?variant=123'), 'https://bongofurniture.com/products/table')
        self.assertIsNone(scraper.normal_url('https://other.example/products/table'))
        self.assertIsNone(scraper.normal_url('/collections/study'))

    def test_media_keeps_original_gif_and_highest_resolution_video(self):
        image = 'https://cdn.shopify.com/files/animation.gif?v=1&width=300'
        data = {'images': [image], 'variants': [], 'description': '<img src="https://cdn.shopify.com/files/animation.gif?width=500&amp;v=1">', 'media': [
            {'media_type': 'image', 'src': image},
            {'media_type': 'video', 'sources': [
                {'format': 'mp4', 'width': 480, 'height': 480, 'url': 'https://cdn.shopify.com/low.mp4'},
                {'format': 'mp4', 'width': 1080, 'height': 1080, 'url': 'https://cdn.shopify.com/high.mp4'}]},
            {'media_type': 'external_video', 'external_id': 'abc'}]}
        media = scraper.media_candidates(data, BeautifulSoup('', 'html.parser'))
        self.assertEqual([m['url'] for m in media[:2]], ['https://cdn.shopify.com/files/animation.gif?v=1', 'https://cdn.shopify.com/high.mp4'])
        self.assertEqual(media[2]['status'], 'EXTERNAL_OR_UNSUPPORTED')
        self.assertEqual(len(media), 3)

    def test_workbook_records_variants_media_and_product_errors(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp); folder = out / 'products' / 'test'; folder.mkdir(parents=True)
            (folder/'product.json').write_text(json.dumps({'url':'https://bongofurniture.com/products/test', 'title':'=not-a-formula', 'variants':[{'id':123,'price':9.5}], 'media_downloads':[{'url':'https://cdn.example/a.gif','kind':'image','status':'FAILED','error':'HTTP 403'}]}), encoding='utf-8')
            queue = out/'queue.json'; queue.write_text(json.dumps([{'url':'https://bongofurniture.com/products/failed','status':'failed','error':'timeout'}]),encoding='utf-8')
            with patch.object(scraper, 'OUT', out), patch.object(scraper, 'QUEUE_FILE', queue): scraper.spreadsheet()
            workbook = load_workbook(out/'products.xlsx', read_only=False)
            self.assertEqual(workbook['Products']['B2'].value, '=not-a-formula')
            self.assertEqual(workbook['Products']['B2'].data_type, 's')
            self.assertEqual(workbook['Variants'].max_row, 2)
            self.assertEqual(workbook['Media']['F2'].value, 'HTTP 403')
            self.assertEqual(workbook['Errors']['C2'].value, 'timeout')
            workbook.close()


if __name__ == '__main__': unittest.main()
