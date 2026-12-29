# Screen test for bookswap.html with the feed mocked: python3 bookswap-page.py <site dir>
import json, sys, threading, http.server, functools
from playwright.sync_api import sync_playwright
site = sys.argv[1] if len(sys.argv) > 1 else '../..'
class Q(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a): pass
srv = http.server.ThreadingHTTPServer(('127.0.0.1', 8867), functools.partial(Q, directory=site)); threading.Thread(target=srv.serve_forever, daemon=True).start()
FEED = {"ok": True, "books": [
  {"title": "Purple Hibiscus", "author": "Chimamanda Ngozi Adichie", "condition": "Good", "city": "Abuja", "cover": "8231856"},
  {"title": "<img src=x onerror=alert(1)>", "author": "X", "condition": "Like new", "city": "Lagos", "cover": "javascript:1"},
  {"title": "Stay With Me", "author": "Ayobami Adebayo", "condition": "Well loved", "city": "Lagos", "cover": ""}],
  "counts": {"Abuja": 1, "Lagos": 2}, "name": "SHOULD NOT SHOW"}
res = []
def ok(c, m, x=''): res.append(c); print('PASS' if c else 'FAIL', m, str(x)[:160])
def route(r, body):
    if 'covers.openlibrary.org' in r.request.url: return r.fulfill(status=200, content_type='image/jpeg', body=b'')
    r.fulfill(status=200, content_type='application/json', headers={'Access-Control-Allow-Origin': '*'}, body=json.dumps(body))
with sync_playwright() as p:
    b = p.chromium.launch()
    for w in (390, 1280):
        pg = b.new_page(viewport={'width': w, 'height': 900}); errs = []; dialogs = []
        pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: (dialogs.append(1), d.dismiss()))
        pg.route('**/macros/**', lambda r: route(r, FEED)); pg.route('**/covers.openlibrary.org/**', lambda r: route(r, {}))
        pg.goto('http://127.0.0.1:8867/bookswap.html'); pg.wait_for_selector('.book')
        ok(pg.locator('.book').count() == 3, f'{w}: three books')
        ok(pg.locator('.book h2').nth(1).inner_text().startswith('<img'), f'{w}: titles are text, not HTML') ; ok(not dialogs, f'{w}: no script injection')
        ok(pg.locator('.book img').count() == 1, f'{w}: only numeric cover ids load an image')
        ok('SHOULD NOT SHOW' not in pg.inner_text('body'), f'{w}: nothing beyond the book fields')
        pg.click('text=Lagos (2)'); ok(pg.locator('.book').count() == 2 and '2 books in Lagos' in pg.inner_text('#status'), f'{w}: city filter')
        ok(all(pg.locator('.chip').nth(i).bounding_box()['height'] >= 44 for i in range(pg.locator('.chip').count())), f'{w}: chips 44px+')
        ok(pg.evaluate('document.documentElement.scrollWidth <= innerWidth'), f'{w}: no sideways scroll')
        ok('Open Library' in pg.inner_text('footer'), f'{w}: cover credit in the footer')
        pg.screenshot(path=f'/tmp/bookswap-{w}.png', full_page=True)
        ok(not errs, f'{w}: no script errors', errs)
    pg = b.new_page(); pg.route('**/macros/**', lambda r: route(r, {"ok": True, "books": [], "counts": {}})); pg.goto('http://127.0.0.1:8867/bookswap.html'); pg.wait_for_timeout(600)
    ok('shelf is empty' in pg.inner_text('#status'), 'empty shelf message')
    pg = b.new_page(); pg.route('**/macros/**', lambda r: r.abort()); pg.goto('http://127.0.0.1:8867/bookswap.html'); pg.wait_for_timeout(600)
    ok("couldn't load" in pg.inner_text('#status'), 'offline message')
    b.close()
print(f'{sum(res)}/{len(res)} passed')
