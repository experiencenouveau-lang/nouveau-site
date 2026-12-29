import json, threading, http.server, functools, sys
from playwright.sync_api import sync_playwright
H=functools.partial(http.server.SimpleHTTPRequestHandler, directory='/home/claude/site-ref')
class Q(http.server.SimpleHTTPRequestHandler):
    def log_message(self,*a): pass
srv=http.server.ThreadingHTTPServer(('127.0.0.1',8855), functools.partial(Q, directory='/home/claude/site-ref'))
threading.Thread(target=srv.serve_forever,daemon=True).start()
content={"ok":True,"sessions":[{"date":"Sun 13 Dec","label":"Silent reading","time":"8:15 PM WAT"},{"date":"Sun 20 Dec","label":"Read-aloud","time":"8:45 PM WAT"},{"date":"Sat 26 Dec","label":"Discussion","time":"8:15 PM WAT"}]}
res={}
def run(when, reload_=False):
    ticks=[]
    with sync_playwright() as p:
        b=p.chromium.launch(); c=b.new_context(); pg=c.new_page()
        pg.clock.install(time=when)
        def route(r):
            u=r.request.url
            if 'action=late' in u: ticks.append(u); return r.fulfill(body='{"ok":true}',content_type='application/json')
            if 'action=content' in u: return r.fulfill(body=json.dumps(content),content_type='application/json')
            return r.fulfill(body='{}',content_type='application/json')
        pg.route('**/macros/**', route)
        pg.goto('http://127.0.0.1:8855/index.html'); pg.wait_for_timeout(1500)
        if reload_: pg.reload(); pg.wait_for_timeout(1500)
        b.close()
    return ticks
ok=lambda n,c,x='': print('PASS' if c else 'FAIL', n, x)
t=run('2026-12-27T10:00:00+01:00'); ok('within 48h: one tick', len(t)==1, t)
t=run('2026-12-27T10:00:00+01:00', True); ok('reload: still one tick', len(t)==1, t)
t=run('2026-12-29T23:00:00+01:00'); ok('after 48h: no tick', len(t)==0, t)
t=run('2026-12-26T19:00:00+01:00'); ok('before discussion: tick for read-aloud? (20 Dec ended >48h) none', len(t)==0, t)
