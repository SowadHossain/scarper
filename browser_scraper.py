import argparse
import json
import logging
import mimetypes
import os
import re
from pathlib import Path
from urllib.parse import urljoin, urlsplit, urlunsplit, parse_qsl, urlencode
from urllib.robotparser import RobotFileParser

from bs4 import BeautifulSoup
from openpyxl import Workbook
from playwright.sync_api import Error as PlaywrightError, sync_playwright

BASE = 'https://bongofurniture.com'
OUT = Path(__file__).resolve().parent / 'bongo_browser_export'
QUEUE_FILE = OUT / 'queue.json'
UA = 'BongoCatalogExporter/1.0'
CARD_LINKS = '.product-item a[href*="/products/"]:visible'

PANEL = r'''(() => {
  if (window.top !== window) return;
  if (location.origin !== __STORE_ORIGIN__) return;
  function mount() {
    if (document.getElementById('bongo-scraper-controls')) return;
    const host = document.createElement('div'); host.id = 'bongo-scraper-controls';
    host.style.cssText = 'display:block!important;visibility:visible!important;position:fixed!important;right:20px!important;top:90px!important;bottom:auto!important;z-index:2147483647!important';
    const root = host.attachShadow({mode:'open'});
    root.innerHTML = `<style>
      *{box-sizing:border-box} .panel{width:320px;background:#172333;color:#fff;font:13px/1.4 Arial,sans-serif;border-radius:10px;box-shadow:0 6px 28px #0007;overflow:hidden}
      header{display:flex;align-items:center;justify-content:space-between;padding:10px 12px;background:#263a51;font-weight:bold;font-size:14px} .body{padding:12px} button{cursor:pointer;border:0;border-radius:5px;padding:8px;color:#152238;background:#edf2f7;font-weight:bold} button.primary{background:#74e2b5} button:disabled{opacity:.5;cursor:wait} .actions{display:grid;grid-template-columns:1fr 1fr;gap:7px;margin:10px 0} .wide{grid-column:span 2} input{width:63px;padding:4px;color:#111} #status{margin:8px 0;white-space:pre-wrap;max-height:100px;overflow:auto;color:#d4e4f1} small{color:#bdcbda} #toggle{padding:4px 8px}
    </style><div class="panel"><header>Product scraper <button id="toggle">−</button></header><div class="body">
      <small>Open a collection page, then press Start. Products on this page are scraped one at a time.</small>
      <div class="actions"><button id="start" class="primary wide">▶ Start scraping this page</button><button id="pause" class="wide">Pause after current product</button><button id="current" class="wide">Scrape this product only</button></div>
      <label>Delay between downloads: <input id="delay" type="number" min="0.5" max="60" step="0.5" value="1.5"> sec</label>
      <div id="status">Ready.</div><small>Use the site's pagination to open another page, then press Start again. You can navigate back if the scraper gets lost.</small>
    </div></div>`;
    document.body.appendChild(host);
    root.querySelector('#toggle').onclick=()=>{const body=root.querySelector('.body'); body.hidden=!body.hidden;root.querySelector('#toggle').textContent=body.hidden?'+':'−'};
    const delayInput = root.querySelector('#delay');
    const send = (action, event) => {
      if (event.isTrusted && delayInput.reportValidity()) window.bongoAction({action, delay:delayInput.value});
    };
    for (const action of ['start','pause','current']) root.querySelector('#'+action).onclick=event=>send(action, event);
    delayInput.onchange=event=>send('speed', event);
    window.bongoStatus = (s, busy, delay, storePage) => {
      root.querySelector('#status').textContent=s;
      root.querySelector('#start').disabled=busy || storePage !== 'collection';
      root.querySelector('#current').disabled=busy || storePage !== 'product';
      root.querySelector('#pause').disabled=!busy;
      if(root.activeElement!==delayInput) delayInput.value=delay;
    };
  }
  if(document.readyState==='loading') document.addEventListener('DOMContentLoaded',mount,{once:true}); else mount();
})();'''

LAUNCHER = '''<!doctype html><html><head><meta charset="utf-8"><title>Bongo Scraper</title>
<style>
body{margin:0;background:#f3f6f8;color:#172333;font:16px/1.55 system-ui,sans-serif}
main{max-width:620px;margin:12vh auto 0;padding:24px}h1{font-size:38px;margin:0 0 12px}
a{display:inline-block;border-radius:6px;margin:8px 10px 8px 0;padding:10px 16px;background:#176349;color:white;font-weight:650}
</style></head><body><main><h1>Bongo Scraper</h1>
<p>Open Bongo Furniture and choose a category from its menu. On the collection page, click <strong>Start scraping this page</strong> in the upper-right panel.</p>
<a href="https://bongofurniture.com/">Open Bongo Furniture</a></main></body></html>'''


def collection_url(url):
    parsed = urlsplit(url)
    store = urlsplit(BASE)
    if (parsed.scheme, parsed.netloc) == (store.scheme, store.netloc) and re.fullmatch(r'/collections/[^/]+/?', parsed.path):
        return parsed._replace(fragment='').geturl()


class StoreAccessError(RuntimeError):
    def __init__(self, status, url):
        reason = 'sent too many requests' if status == 429 else 'was denied access'
        super().__init__(f'HTTP {status}: The scraper {reason} at {url}. Pause and reopen the store when it is available.')


def save_json(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(path.suffix + '.tmp')
    temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    temp.replace(path)


def normal_url(url):
    p = urlsplit(urljoin(BASE, url))
    if p.scheme != urlsplit(BASE).scheme or p.netloc != urlsplit(BASE).netloc:
        return None
    match = re.search(r'/products/([^/]+)', p.path)
    return BASE + '/products/' + match.group(1) if match else None


def original_image(url):
    p = urlsplit(urljoin(BASE, url))
    # Shopify serves the original when the resizing parameters are absent.
    query = urlencode([(k, v) for k, v in parse_qsl(p.query, keep_blank_values=True) if k.lower() not in ('width', 'height', 'crop')])
    return urlunsplit((p.scheme, p.netloc, p.path, query, ''))


def media_candidates(data, soup):
    result, seen = [], set()
    def add(url, kind, meta=None):
        if not isinstance(url, str) or not url: return
        url = original_image(url) if kind == 'image' else urljoin(BASE, url)
        if not url.startswith(('https://', 'http://')) or url in seen: return
        seen.add(url); result.append({'url': url, 'kind': kind, 'metadata': meta or {}})
    for item in data.get('media', []):
        kind = item.get('media_type')
        if kind == 'image': add(item.get('src'), 'image', item)
        elif kind == 'video':
            videos = [x for x in item.get('sources', []) if x.get('format') == 'mp4' or x.get('mime_type') == 'video/mp4']
            if videos:
                best = max(videos, key=lambda x: ((x.get('width') or 0) * (x.get('height') or 0), x.get('height') or 0))
                add(best.get('url'), 'video', item)
            else: result.append({'url': '', 'kind': 'video', 'metadata': item, 'status': 'NO_DOWNLOADABLE_SOURCE'})
        else:
            result.append({'url': item.get('external_id', ''), 'kind': kind or 'unknown', 'metadata': item, 'status': 'EXTERNAL_OR_UNSUPPORTED'})
    for image in data.get('images', []): add(image, 'image')
    for variant in data.get('variants', []):
        if isinstance(variant.get('featured_image'), dict): add(variant['featured_image'].get('src'), 'image')
    # Description media can be separate from the product gallery.
    desc = BeautifulSoup(data.get('description') or '', 'html.parser')
    for tag in desc.select('img[src], video[src], video source[src], iframe[src]'):
        if tag.name == 'iframe':
            result.append({'url': urljoin(BASE, tag.get('src')), 'kind': 'external_video', 'status': 'EXTERNAL_OR_UNSUPPORTED', 'metadata': {}})
        else: add(tag.get('src'), 'image' if tag.name == 'img' else 'video')
    return result


def spreadsheet():
    wb = Workbook(); products = wb.active; products.title = 'Products'
    fields = ['url', 'title', 'id', 'vendor', 'type', 'currency', 'price_min', 'price_max', 'available', 'description', 'shipping', 'additional_information', 'returns', 'product_page_text', 'status', 'folder']
    products.append(fields)
    variants = wb.create_sheet('Variants'); vf = ['product_url','id','title','sku','price','compare_at_price','available','barcode','option1','option2','option3','weight','requires_shipping','taxable','inventory_management','featured_image']; variants.append(vf)
    media = wb.create_sheet('Media'); mf = ['product_url','kind','url','path','status','error']; media.append(mf)
    errors = wb.create_sheet('Errors'); errors.append(['product_url', 'status', 'error'])
    def clean(v):
        if isinstance(v, (dict, list)): v = json.dumps(v, ensure_ascii=False)
        if isinstance(v, str): return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', v)[:32767]
        return v
    def append(sheet, values):
        sheet.append([clean(v) for v in values])
        for c in sheet[sheet.max_row]:
            if c.data_type == 'f': c.data_type = 's'
    for file in sorted((OUT/'products').glob('*/product.json')):
        record = json.loads(file.read_text(encoding='utf-8'))
        append(products, [record.get(k, '') for k in fields])
        for v in record.get('variants', []): append(variants, [record['url']] + [v.get(k, '') for k in vf[1:]])
        for m in record.get('media_downloads', []): append(media, [record['url']] + [m.get(k, '') for k in mf[1:]])
    if QUEUE_FILE.exists():
        for item in json.loads(QUEUE_FILE.read_text(encoding='utf-8')):
            if item.get('error'): append(errors, [item['url'], item.get('status', ''), item['error']])
    for sheet in wb:
        sheet.freeze_panes = 'A2'; sheet.auto_filter.ref = sheet.dimensions
        for column in sheet.columns: sheet.column_dimensions[column[0].column_letter].width = min(55, max(18, len(str(column[0].value)) + 4))
    temp = OUT / 'products.tmp.xlsx'; wb.save(temp); temp.replace(OUT/'products.xlsx')


def main():
    parser = argparse.ArgumentParser(description='Open the interactive in-browser product scraper')
    parser.add_argument('--start-page', help='Open a collection when the scraper starts')
    parser.add_argument('--browser', choices=('chrome', 'chromium'), default='chrome')
    parser.add_argument('--verify', action='store_true', help=argparse.SUPPRESS)
    parser.add_argument('--verify-count', type=int, default=1, help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args.verify and not args.start_page:
        args.start_page = BASE + '/collections/study-table'
    if args.start_page and not collection_url(args.start_page) and args.start_page.rstrip('/') != BASE:
        parser.error('--start-page must be on the Bongo Furniture storefront')
    OUT.mkdir(exist_ok=True); (OUT/'products').mkdir(exist_ok=True)
    queue = json.loads(QUEUE_FILE.read_text(encoding='utf-8')) if QUEUE_FILE.exists() else []
    actions = []; delay = 1.5; status = 'Open a collection and press Start.'; busy = False; pause_requested = False; verified = 0
    active_collection = None
    workbook_pending = False
    with sync_playwright() as p:
        profile = Path(os.environ.get('LOCALAPPDATA', Path.home())) / 'BongoScraper' / args.browser
        # Verification gets its own profile and can run alongside the interactive window.
        if args.verify:
            profile = ''
        launch_options = {'headless': False}
        if args.browser == 'chrome':
            launch_options['channel'] = 'chrome'
        context = p.chromium.launch_persistent_context(profile, **launch_options)
        page = context.pages[0] if context.pages else context.new_page()
        robots = {}
        navigation_notice = ''
        def action(source, payload):
            nonlocal pause_requested, delay
            if source['page'] != page or source['frame'] != page.main_frame or not isinstance(payload, dict):
                return
            frame_url = source['frame'].url
            on_collection = collection_url(frame_url)
            on_product = normal_url(frame_url)
            if not (on_collection or on_product):
                return
            command = payload.get('action')
            try:
                delay = max(0.5, min(60, float(payload['delay'])))
            except (TypeError, ValueError, KeyError):
                return
            if command == 'pause' and busy:
                pause_requested = True
            elif not busy and not actions and ((command == 'start' and on_collection) or (command == 'current' and on_product)):
                actions.append({'action': command, 'page_url': frame_url})
        context.expose_binding('bongoAction', action)
        context.add_init_script(PANEL.replace('__STORE_ORIGIN__', json.dumps(BASE)))
        page.on('framenavigated', lambda frame: logging.info('Browser page: %s', frame.url.partition('?')[0]) if frame == page.main_frame else None)
        page.on('requestfailed', lambda req: logging.warning('Navigation failed: %s', req.failure) if req.is_navigation_request() else None)
        def watch_navigation(response):
            nonlocal navigation_notice
            if not response.request.is_navigation_request() or response.frame != page.main_frame:
                return
            if urlsplit(response.url).netloc != urlsplit(BASE).netloc:
                return
            if response.status in (401, 403, 429):
                navigation_notice = str(StoreAccessError(response.status, response.url))
                logging.warning('%s', navigation_notice)
            else:
                navigation_notice = ''
        page.on('response', watch_navigation)
        def update(message=None, working=False):
            nonlocal status, busy
            if message is not None:
                status = message
                logging.info('%s', message)
            busy = working
            remaining = sum(1 for item in queue if item.get('status') != 'done')
            store_page = 'collection' if collection_url(page.url) else 'product' if normal_url(page.url) else None
            try:
                page.evaluate('args => window.bongoStatus?.(...args)', [
                    f'{navigation_notice or status}\nQueue: {remaining} remaining / {len(queue)} total',
                    busy, delay, None if navigation_notice else store_page,
                ])
            except PlaywrightError:
                pass  # A navigation can replace the document before the update arrives.
        def allowed(url):
            parsed = urlsplit(url); origin = f'{parsed.scheme}://{parsed.netloc}'
            if origin not in robots:
                r = request(origin+'/robots.txt')
                rp = RobotFileParser()
                try:
                    if r.status == 404: rp.parse([])
                    elif r.ok: rp.parse(r.text().splitlines())
                    else: raise RuntimeError(f'Cannot check robots.txt: {origin} HTTP {r.status}')
                finally:
                    r.dispose()
                robots[origin] = rp
            if not robots[origin].can_fetch(UA, url): raise RuntimeError('robots.txt disallows ' + url)
        def request(url):
            for attempt in range(3):
                try:
                    response = context.request.get(url, timeout=20000, max_redirects=0)
                except PlaywrightError as exc:
                    message = str(exc).splitlines()[0]
                    if attempt == 2:
                        raise RuntimeError(f'{message} for {url}') from None
                    logging.warning('Request interrupted (%s). Retrying %s', message, url)
                    page.wait_for_timeout(1000 * 2 ** attempt)
                    continue
                if response.status in (401, 403, 429):
                    status = response.status
                    response.dispose()
                    raise StoreAccessError(status, url)
                return response
        def fetch(url):
            allowed(url)
            page.wait_for_timeout(delay * 1000)
            response = request(url)
            if not response.ok:
                status = response.status
                response.dispose()
                raise RuntimeError(f'HTTP {status}: {url}')
            return response
        def scrape():
            url = normal_url(page.url)
            if not url: raise RuntimeError('Open a product page first.')
            allowed(page.url)
            # Capture the product page before any downloads, while the user can still navigate.
            html = page.content(); soup = BeautifulSoup(html, 'html.parser')
            if normal_url(page.url) != url:
                raise RuntimeError('The page changed while it was being read. Return to the product and try again.')
            panel = soup.select_one('#bongo-scraper-controls')
            if panel: panel.decompose()
            response = fetch(url+'.js')
            try:
                data = response.json()
            except ValueError:
                raise RuntimeError('The product endpoint returned a web page instead of product data. Check the storefront and retry.') from None
            finally:
                response.dispose()
            handle = data.get('handle') or url.rsplit('/',1)[-1]
            if not re.fullmatch(r'[A-Za-z0-9_-]+', handle): raise ValueError('Unexpected product handle')
            folder = OUT/'products'/handle; folder.mkdir(parents=True, exist_ok=True)
            (folder/'media').mkdir(exist_ok=True)
            save_json(folder/'api.json', data)
            (folder/'page.html').write_text(str(soup), encoding='utf-8')
            for tag in soup.select('script, style, noscript, header, footer, nav'): tag.decompose()
            (folder/'page_text.txt').write_text(soup.get_text('\n', strip=True), encoding='utf-8')
            def text_for(selector):
                node=soup.select_one(selector)
                return node.get_text('\n', strip=True) if node else ''
            description = BeautifulSoup(data.get('description') or '', 'html.parser').get_text('\n', strip=True)
            sections = [description, text_for('.product-customInformation'), text_for('#tab-additional-information'), text_for('#tab-refund-return-amp-exchange')]
            (folder/'details.txt').write_text('\n\n'.join(s for s in sections if s),encoding='utf-8')
            mlist = media_candidates(data,soup)
            access_error = None
            for i,m in enumerate(mlist,1):
                if m.get('status'): continue
                if access_error:
                    m.update(status='FAILED', error='Deferred after the store denied a media request.')
                    continue
                update(f"Downloading {i}/{len(mlist)}: {data.get('title','')}", True)
                try:
                    res=fetch(m['url'])
                    try:
                        content_type=res.headers.get('content-type','').split(';')[0].lower()
                        if not content_type.startswith(m['kind']+'/'):
                            raise ValueError('Unexpected media type: '+content_type)
                        content = res.body()
                    finally:
                        res.dispose()
                    if not content:
                        raise ValueError('The media response was empty.')
                    ext = { 'image/jpeg':'.jpg','image/png':'.png','image/webp':'.webp','image/gif':'.gif','image/avif':'.avif','image/svg+xml':'.svg','video/mp4':'.mp4' }.get(content_type) or mimetypes.guess_extension(content_type) or '.bin'
                    path=folder/'media'/f'{i:03d}{ext}'
                    temp = path.with_suffix(path.suffix + '.tmp')
                    temp.write_bytes(content)
                    temp.replace(path)
                    m.update(path=str(path.relative_to(OUT)),status='OK',content_type=content_type,bytes=path.stat().st_size)
                except StoreAccessError as exc:
                    access_error = str(exc)
                    m.update(status='FAILED', error=access_error)
                except Exception as e: m.update(status='FAILED',error=str(e))
            variants=[]
            for variant in data.get('variants', []):
                v=dict(variant)
                for key in ('price','compare_at_price'):
                    if isinstance(v.get(key),int): v[key] /= 100
                variants.append(v)
            failures = [m for m in mlist if m.get('status') in ('FAILED', 'NO_DOWNLOADABLE_SOURCE')]
            def amount(value):
                return value / 100 if isinstance(value, (int, float)) and not isinstance(value, bool) else None
            record={'url':url,'title':data.get('title'),'id':data.get('id'),'vendor':data.get('vendor'),'type':data.get('type'), 'currency': (soup.select_one('meta[property="og:price:currency"]') or {}).get('content','BDT'), 'price_min':amount(data.get('price_min')),'price_max':amount(data.get('price_max')),'available':data.get('available'), 'description':description, 'shipping':sections[1], 'additional_information':sections[2], 'returns':sections[3], 'product_page_text': text_for('main'), 'variants':variants, 'media_downloads':mlist, 'folder':str(folder.relative_to(OUT)), 'status':'PARTIAL' if failures else 'OK'}
            save_json(folder/'product.json',record)
            if access_error:
                raise RuntimeError(access_error)
            return record
        def export_workbook():
            nonlocal workbook_pending
            try:
                spreadsheet()
                workbook_pending = False
            except PermissionError:
                workbook_pending = True
                logging.warning('Products are saved as JSON. Close products.xlsx to refresh the workbook on the next run.')

        def visible_links():
            cards = page.locator(CARD_LINKS)
            try:
                cards.first.wait_for(state='visible', timeout=8000)
            except PlaywrightError:
                raise RuntimeError('No product cards loaded. Complete any storefront verification or reload the collection, then press Start.') from None
            links = cards.evaluate_all("elements => elements.map(a => ({href: a.href, attribute: a.getAttribute('href'), title: a.closest('.product-item')?.querySelector('.card-title')?.textContent.trim() || a.textContent.trim()}))")
            products = {}
            for link in links:
                url = normal_url(link['href'])
                if url:
                    products.setdefault(url, link)
            return products

        logging.info('Starting scraper in %s', args.browser)
        page.set_content(LAUNCHER)
        if args.start_page:
            try:
                page.goto(args.start_page, wait_until='commit', timeout=20000)
            except PlaywrightError as exc:
                if args.verify:
                    raise
                update('The collection could not be opened. Use Back or reopen the collection. ' + str(exc).splitlines()[0])
        else:
            try:
                page.get_by_role('link', name='Open Bongo Furniture').click(no_wait_after=True)
            except PlaywrightError as exc:
                logging.warning('Could not open the homepage: %s', str(exc).splitlines()[0])
        if args.verify:
            visible_links()
            panel = page.locator('#bongo-scraper-controls')
            panel.locator('#delay').fill('0.5')
            panel.locator('#start').click()

        while not page.is_closed():
            try:
                page.wait_for_timeout(200)
            except PlaywrightError:
                if not page.is_closed():
                    raise
                break
            if pause_requested:
                active_collection = None
                pause_requested = False
                update('Paused. Return to the collection and press Start to continue.')
            item = None
            try:
                if actions:
                    command = actions.pop(0)
                    if command['action'] == 'start':
                        active_collection = collection_url(command['page_url'])
                        if active_collection != collection_url(page.url):
                            raise RuntimeError('The collection changed. Press Start on the page you want to scrape.')
                        update('Reading product cards...', True)
                        links = visible_links()
                        if active_collection != collection_url(page.url):
                            raise RuntimeError('The collection changed. Press Start again on the current page.')
                        existing = {entry['url'] for entry in queue}
                        for url, link in links.items():
                            if url not in existing:
                                queue.append({'url': url, 'title': link['title'], 'collection_url': active_collection, 'status': 'pending'})
                        save_json(QUEUE_FILE, queue)
                        update(f'Found {len(links)} products on this page.', True)
                        continue
                    url = normal_url(command['page_url'])
                    if normal_url(page.url) != url:
                        raise RuntimeError('The page changed. Open the product and try again.')
                    item = next((entry for entry in queue if entry['url'] == url), None)
                    if item is None:
                        item = {'url': url, 'status': 'pending'}
                        queue.append(item)
                elif active_collection:
                    if collection_url(page.url) != active_collection:
                        raise RuntimeError('Navigation paused scraping. Return to the collection and press Start.')
                    links = visible_links()
                    by_url = {entry['url']: entry for entry in queue}
                    item = next((by_url[url] for url in links if url in by_url and by_url[url]['status'] != 'done'), None)
                    if item is None:
                        if workbook_pending or (OUT/'products.tmp.xlsx').exists():
                            export_workbook()
                        active_collection = None
                        update('This collection page is complete.' + (' Close products.xlsx and press Start to update the workbook.' if workbook_pending else ' Choose another page when ready.'))
                        continue
                    url = item['url']
                    update('Opening ' + (item.get('title') or url.rsplit('/', 1)[-1]) + '...', True)
                    allowed(url)
                    if pause_requested or collection_url(page.url) != active_collection:
                        active_collection = None
                        update('Paused before opening the next product. Press Start on your collection to continue.')
                        continue
                    selector = f'.product-item a[href={json.dumps(links[url]["attribute"])}]:visible'
                    page.locator(selector).first.click(timeout=10000, no_wait_after=True)
                    page.wait_for_url(lambda current: normal_url(current) == url, wait_until='commit', timeout=18000)
                    page.locator('main h1, #MainContent h1').first.wait_for(state='attached', timeout=12000)
                else:
                    update()
                    continue

                update('Reading product details...', True)
                record = scrape()
                item['status'] = 'done' if record['status'] == 'OK' else 'partial'
                item.pop('error', None)
                save_json(QUEUE_FILE, queue)
                export_workbook()
                message = f"{record['status']}: {record['title']} ({len(record['media_downloads'])} media items)."
                if workbook_pending:
                    message += ' Product files are saved. Close products.xlsx to refresh it.'
                update(message, bool(active_collection))
                if args.verify:
                    verified += 1
                    print(json.dumps({'url': record['url'], 'status': record['status'], 'media': len(record['media_downloads']), 'variants': len(record['variants'])}), flush=True)
                    if verified >= args.verify_count:
                        break
                if active_collection and not pause_requested:
                    if record['status'] != 'OK':
                        active_collection = None
                        update('Paused on a media download failure. See the Media sheet, then retry this product.')
                    elif collection_url(page.url) == active_collection:
                        continue  # The user already returned to the collection.
                    elif normal_url(page.url) == url:
                        update('Returning to the collection...', True)
                        page.go_back(wait_until='commit', timeout=18000)
                    else:
                        active_collection = None
                        update('Navigation paused scraping. Return to the collection and press Start.')
            except Exception as exc:
                active_collection = None
                error = str(exc).splitlines()[0]
                if item is not None and item.get('status') != 'done':
                    item.update(status='failed', error=error)
                    save_json(QUEUE_FILE, queue)
                    export_workbook()
                update('Paused: ' + error)
                if args.verify:
                    raise
        context.close()


if __name__ == '__main__':
    OUT.mkdir(exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s', handlers=[
        logging.StreamHandler(), logging.FileHandler(OUT/'scraper.log', encoding='utf-8'),
    ])
    main()
