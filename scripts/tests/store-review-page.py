# Screen test for store-review.html with the script mocked: python3 store-review-page.py <site dir>
import json, sys, threading, http.server, functools
from playwright.sync_api import sync_playwright
site = sys.argv[1] if len(sys.argv) > 1 else '../..'
class Q(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a): pass
srv = http.server.ThreadingHTTPServer(('127.0.0.1', 8866), functools.partial(Q, directory=site)); threading.Thread(target=srv.serve_forever, daemon=True).start()
T = 'a' * 40
claim = {"kind": "claim", "name": "Glendora <b>Books</b>", "area": "Ikeja", "city": "Lagos", "country": "Nigeria", "address": "Shop 12", "phone": "+234 803 000 0000",
         "hours": "9 to 7", "sells": "", "bookswap": True, "offer": "", "owner": "Ada Obi", "email": "ada@example.com", "type": "shop", "delivers": "", "order": "", "sent": "29 Dec 2026, 2:10 pm"}
state = {"status": "new"}; posts = []; res = []
def ok(c, m, x=''): res.append(c); print('PASS' if c else 'FAIL', m, str(x)[:160])
def gas(r):
    if r.request.method == 'POST':
        d = json.loads(r.request.post_data); posts.append(d)
        if state['status'] == 'new': state['status'] = 'verified' if d['d'] == 'verify' else 'rejected'
    body = {"ok": True, "status": state['status'], "claim": claim, "photo": "", "listing": {"name": "Glendora", "area": "", "address": "Ikeja City Mall", "phone": "", "hours": "", "status": "pending"}}
    if 't=bad' in r.request.url: body = {"ok": False}
    r.fulfill(status=200, content_type='application/json', headers={'Access-Control-Allow-Origin': '*'}, body=json.dumps(body))
with sync_playwright() as p:
    b = p.chromium.launch()
    for w in (390, 1280):
        state['status'] = 'new'; posts.clear()
        pg = b.new_page(viewport={'width': w, 'height': 900}); errs = []
        pg.on('pageerror', lambda e: errs.append(str(e)))
        pg.route('**/macros/**', gas)
        pg.goto(f'http://127.0.0.1:8866/store-review.html#t={T}'); pg.wait_for_selector('#verify')
        ok(pg.locator('h1').inner_text() == 'Glendora <b>Books</b>', f'{w}: name shown as text, not HTML')
        ok(pg.locator('text=The listing now').count() == 1, f'{w}: listing now section')
        ok(pg.evaluate('document.documentElement.scrollWidth <= innerWidth'), f'{w}: no sideways scroll')
        bb = pg.locator('#verify').bounding_box(); ok(bb['height'] >= 44, f'{w}: button 44px+', bb['height'])
        pg.screenshot(path=f'/tmp/store-review-{w}.png', full_page=True)
        if w == 390:
            pg.click('#reject'); ok(pg.locator('#reject').inner_text() == 'Tap again to reject' and not posts, '390: reject needs a second tap')
            pg.click('#reject'); pg.wait_for_selector('.done'); ok(posts and posts[-1]['d'] == 'reject', '390: second tap rejects', posts)
        else:
            pg.click('#verify'); pg.wait_for_selector('.done'); ok(posts == [{"type": "storedecide", "t": T, "d": "verify"}], '1280: one tap verifies', posts)
            ok('is verified' in pg.locator('.done').inner_text(), '1280: says verified')
        ok(not errs, f'{w}: no script errors', errs)
    pg = b.new_page(); pg.route('**/macros/**', gas); pg.goto('http://127.0.0.1:8866/store-review.html#t=bad'); pg.wait_for_timeout(500)
    ok('Link incomplete' in pg.inner_text('body') or 'not found' in pg.inner_text('body'), 'bad link explained')
    b.close()
print(f'{sum(res)}/{len(res)} passed')
