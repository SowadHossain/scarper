import argparse, json, logging, re, time, hashlib
from pathlib import Path
from urllib.parse import urljoin, urlsplit
from urllib.robotparser import RobotFileParser
from html import unescape
from bs4 import BeautifulSoup
from openpyxl import Workbook
from playwright.sync_api import sync_playwright
import xml.etree.ElementTree as ET

BASE = 'https://bongofurniture.com'
OUT = Path('bongo_export')
UA = 'BongoCatalogExporter/1.0'

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--headless', action='store_true')
    ap.add_argument('--limit', type=int, default=0)
    ap.add_argument('--delay', type=float, default=1.5)
    ap.add_argument('--start', type=int, default=1, help='Start at this 1-based position in the sitemap')
    ap.add_argument('--url', action='append', default=[], help='Visit a specific product URL (repeatable)')
    ap.add_argument('--no-images', action='store_true', help='Record image URLs without downloading them')
    ap.add_argument('--no-variants', action='store_true', help='Omit variants from the spreadsheet')
    ap.add_argument('--no-description', action='store_true', help='Omit descriptions from the spreadsheet')
    ap.add_argument('--stop-file', help='Stop after the current product when this file exists')
    args = ap.parse_args()
    OUT.mkdir(exist_ok=True)
    (OUT/'images').mkdir(exist_ok=True)
    (OUT/'debug').mkdir(exist_ok=True)
    (OUT/'raw').mkdir(exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s', handlers=[logging.StreamHandler(), logging.FileHandler(OUT/'scraper.log', encoding='utf-8')])
    state = OUT/'checkpoint.json'
    rows = json.loads(state.read_text(encoding='utf-8')) if state.exists() else {}
    errors = []
    def save():
        tmp = state.with_suffix('.tmp'); tmp.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding='utf-8'); tmp.replace(state)
        wb = Workbook(); ws = wb.active; ws.title = 'Products'
        fields = ['url','id','title','handle','vendor','type','tags','description','description_html','currency','published_at','created_at','available','price','price_min','price_max','compare_at_price','options','media','featured_image','requires_selling_plan','selling_plan_groups','image_count','image_urls','local_images','raw_json','status']
        if args.no_description: fields = [f for f in fields if f not in ('description', 'description_html')]
        def add(sheet, vals):
            sheet.append([json.dumps(v, ensure_ascii=False)[:32767] if isinstance(v,(list,dict)) else v[:32767] if isinstance(v,str) else v for v in vals])
            for c in sheet[sheet.max_row]:
                if c.data_type == 'f': c.data_type = 's'
        ws.append(fields)
        vs = wb.create_sheet('Variants'); vf = ['product_url','id','title','name','public_title','sku','price','compare_at_price','available','barcode','option1','option2','option3','options','weight','requires_shipping','taxable','inventory_management','featured_image','quantity_rule','quantity_price_breaks','requires_selling_plan','selling_plan_allocations']; vs.append(vf)
        ims = wb.create_sheet('Images'); ims.append(['product_url','image_url','local_path','status'])
        es = wb.create_sheet('Errors'); es.append(['url','error'])
        for r in rows.values():
            add(ws,[r.get(k,'') for k in fields])
            if not args.no_variants:
                for v in r.get('variants',[]): add(vs,[r['url']]+[v.get(k,'') for k in vf[1:]])
            for i in r.get('images',[]): add(ims,[r['url'],i['url'],i.get('path',''),i['status']])
        for r in rows.values():
            if r.get('error'): add(es,[r['url'],r['error']])
            for i in r.get('images', []):
                if i.get('error'): add(es,[i['url'],i['error']])
        for s in wb:
            s.freeze_panes='A2'; s.auto_filter.ref=s.dimensions
            for col in s.columns:
                s.column_dimensions[col[0].column_letter].width=min(65,max(15,len(str(col[0].value))+4))
        tmpx=OUT/'products.tmp.xlsx'; wb.save(tmpx); tmpx.replace(OUT/'products.xlsx')
    with sync_playwright() as p:
        browser=p.chromium.launch(headless=args.headless)
        ctx=browser.new_context(user_agent=UA)
        page=ctx.new_page()
        robots={}
        def allowed(url):
            u=urlsplit(url); origin=f'{u.scheme}://{u.netloc}'
            if origin not in robots:
                r=ctx.request.get(origin+'/robots.txt',timeout=20000)
                rp=RobotFileParser(); rp.set_url(origin+'/robots.txt')
                if r.status==404: rp.parse([])
                elif r.ok: rp.parse(r.text().splitlines())
                else: raise RuntimeError(f'Cannot verify robots.txt: {origin} HTTP {r.status}')
                robots[origin]=rp
            if not robots[origin].can_fetch(UA,url): raise RuntimeError('robots.txt disallows '+url)
        def get(url):
            allowed(url)
            for attempt in range(3):
                time.sleep(max(args.delay,0.5))
                try:
                    r=ctx.request.get(url,timeout=45000,max_redirects=0)
                    if r.ok: return r
                    if r.status in (401,403,429): raise PermissionError(f'HTTP {r.status}: {url}')
                    if r.status<500: raise ValueError(f'HTTP {r.status}: {url}')
                except (PermissionError,ValueError): raise
                except Exception:
                    if attempt==2: raise
                time.sleep(2**attempt)
            raise RuntimeError('Request failed: '+url)
        def discover():
            seen=set(); products=set(); queue=[BASE+'/sitemap.xml']
            while queue:
                url=queue.pop(0)
                if url in seen: continue
                seen.add(url)
                root=ET.fromstring(get(url).body())
                for loc in root.findall('./{*}sitemap/{*}loc'): queue.append(loc.text.strip())
                for loc in root.findall('./{*}url/{*}loc'):
                    u=urlsplit(loc.text.strip())
                    if u.netloc==urlsplit(BASE).netloc and '/products/' in u.path:
                        products.add(BASE+'/products/'+u.path.split('/products/')[-1].strip('/'))
            return sorted(products)
        try:
            urls = args.url or discover(); logging.info('Discovered %d products',len(urls))
            for url in urls:
                parsed = urlsplit(url)
                if parsed.scheme != 'https' or parsed.netloc != urlsplit(BASE).netloc or not parsed.path.startswith('/products/') or parsed.query or parsed.fragment:
                    raise ValueError('Expected a product URL on ' + BASE + ': ' + url)
            if not urls: raise RuntimeError('No products found in sitemap')
            start = max(1, args.start)
            selected = urls[start-1:][:args.limit or None]
            for n,url in enumerate(selected,start):
                if args.stop_file and Path(args.stop_file).exists():
                    logging.info('Stop requested; completed products have been saved')
                    break
                existing = rows.get(url,{})
                if existing.get('status')=='OK' and existing.get('raw_json') and (OUT / existing['raw_json']).exists() and (args.no_images or all(i.get('status') == 'OK' for i in existing.get('images', []))): continue
                handle=url.rsplit('/',1)[-1]; folder=OUT/'images'/handle; folder.mkdir(exist_ok=True)
                logging.info('%d/%d %s',n,len(urls),url)
                try:
                    allowed(url); time.sleep(args.delay)
                    response=page.goto(url,wait_until='domcontentloaded',timeout=60000)
                    if not response or not response.ok: raise RuntimeError('Product page failed: '+str(response.status if response else None))
                    data=get(url+'.js').json()
                    raw_path = OUT/'raw'/f'{handle}.json'
                    raw_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
                    html=data.get('description') or ''
                    currency=page.locator('meta[property="og:price:currency"]').get_attribute('content') if page.locator('meta[property="og:price:currency"]').count() else 'BDT'
                    variants=[]
                    for v in data.get('variants',[]):
                        v=dict(v)
                        for k in ('price','compare_at_price'):
                            if isinstance(v.get(k),int): v[k]=v[k]/100
                        variants.append(v)
                    sources=list(data.get('images') or [])
                    for v in variants:
                        if isinstance(v.get('featured_image'),dict): sources.append(v['featured_image'].get('src'))
                    sources=[urljoin(url,s) for s in sources if isinstance(s,str) and s]
                    sources=list(dict.fromkeys(sources)); images=[]
                    for i,src in enumerate(sources,1):
                        if args.no_images:
                            images.append({'url':src, 'status':'NOT_DOWNLOADED'})
                            continue
                        entry={'url':src,'status':'FAILED'}
                        try:
                            r=get(src); ct=r.headers.get('content-type','').split(';')[0]
                            if not ct.startswith('image/'): raise ValueError('Not an image: '+ct)
                            ext={'image/jpeg':'.jpg','image/png':'.png','image/webp':'.webp','image/avif':'.avif','image/gif':'.gif','image/svg+xml':'.svg'}.get(ct,'.img')
                            path=folder/f'{i:03d}{ext}'; path.write_bytes(r.body()); entry.update(path=str(path.relative_to(OUT)),status='OK')
                        except Exception as e: entry['error'] = str(e); errors.append([src,str(e)]); logging.error('%s: %s',src,e)
                        images.append(entry)
                    rows[url]={**data,'url':url,'handle':handle,'description':BeautifulSoup(html,'html.parser').get_text('\n',strip=True),'description_html':html,'currency':currency,'variants':variants,'images':images,'image_count':len(images),'image_urls':'\n'.join(sources),'local_images':'\n'.join(i.get('path','') for i in images),'raw_json':str(raw_path.relative_to(OUT)),'status':'OK' if all(i['status'] in ('OK','NOT_DOWNLOADED') for i in images) else 'PARTIAL'}
                    for key in ('price','price_min','price_max','compare_at_price'):
                        if isinstance(rows[url].get(key), int): rows[url][key] /= 100
                except Exception as e:
                    logging.exception('Product failed'); errors.append([url,str(e)]); rows[url]={'url':url,'handle':handle,'status':'FAILED','error':str(e)}
                    try:
                        page.screenshot(path=str(OUT/'debug'/f'{handle}.png')); (OUT/'debug'/f'{handle}.html').write_text(page.content(),encoding='utf-8')
                    except Exception: pass
                save()
        finally:
            save(); browser.close()
    logging.info('Export finished: %s',OUT.resolve())

if __name__=='__main__': main()
