import os, sys, threading, functools, http.server, socketserver
PROMO = os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))

def rel(p):
    return p if os.path.isabs(p) else os.path.join(PROMO, p)

def start_server():
    class H(http.server.SimpleHTTPRequestHandler):
        def log_message(self, *a): pass
    handler = functools.partial(H, directory=PROMO)
    class S(socketserver.ThreadingMixIn, http.server.HTTPServer):
        daemon_threads = True
        request_queue_size = 512      # many browser workers connect at once
    srv = S(("127.0.0.1", 0), handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv, srv.server_address[1]

def open_page(p, port, html):
    page = p.new_page(viewport={"width": 1920, "height": 1080}, device_scale_factor=1)
    name = os.path.relpath(rel(html), PROMO).replace(os.sep, "/")
    import time
    for attempt in range(5):
        try:
            page.goto("http://127.0.0.1:%d/%s?render=1" % (port, name), wait_until="load"); break
        except Exception:
            if attempt == 4: raise
            time.sleep(1.5)
    page.evaluate("window.ready")
    return page

def sheet(files_labels, out, cols):
    from PIL import Image, ImageDraw
    ims = []
    for f, lab in files_labels:
        im = Image.open(f).convert("RGB")
        im = im.resize((960, round(im.height * 960 / im.width)))
        d = ImageDraw.Draw(im)
        d.rectangle([0, 0, 150, 30], fill=(0, 0, 0))
        d.text((6, 8), lab, fill=(255, 255, 0))
        ims.append(im)
    if not ims: return
    w, h = ims[0].size
    rows = (len(ims) + cols - 1) // cols
    S = Image.new("RGB", (w * cols, h * rows), (30, 30, 30))
    for i, im in enumerate(ims):
        S.paste(im, ((i % cols) * w, (i // cols) * h))
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    S.save(out, quality=88)
