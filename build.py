"""Z index.html vytvoří osobní stránky /liza/ a /amelka/ s vlastní ikonou a názvem.
Spusť po každé změně index.html: python3 build.py"""
import json, pathlib
HLASKY = {"liza": "Křeček už se nudí, dáme pět minut učení?", "amelka": "Myška už se nudí, dáme pět minut učení?"}
src = pathlib.Path("index.html").read_text(encoding="utf-8")
HEAD = '<title>Učení hrou</title>\n<link rel="icon" type="image/png" href="/ikony/hlavni-192.png">\n<link rel="apple-touch-icon" href="/ikony/hlavni-180.png">'
assert src.count(HEAD) == 1 and src.count('<html lang="cs">') == 1
for kdo, jmeno, barva in (("liza", "Líza", "#ffb347"), ("amelka", "Amélka", "#7fd1de")):
    head = f"""<title>{jmeno}</title>
<link rel="icon" type="image/png" href="/ikony/{kdo}-192.png">
<link rel="apple-touch-icon" href="/ikony/{kdo}-180.png">
<link rel="manifest" href="/{kdo}/manifest.webmanifest">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-title" content="{jmeno}">
<meta name="theme-color" content="{barva}">
<script>window.DITE="{kdo}"</script>"""
    d = pathlib.Path(kdo)
    d.mkdir(exist_ok=True)
    (d / "index.html").write_text(src.replace(HEAD, head).replace('<html lang="cs">', f'<html lang="cs" data-dite="{kdo}">'), encoding="utf-8")
    (d / "manifest.webmanifest").write_text(json.dumps({
        "name": jmeno, "short_name": jmeno, "lang": "cs", "id": f"/{kdo}/", "start_url": f"/{kdo}/", "scope": f"/{kdo}/",
        "display": "standalone", "background_color": barva, "theme_color": barva,
        "icons": [{"src": f"/ikony/{kdo}-{n}.png", "sizes": f"{n}x{n}", "type": "image/png"} for n in (192, 512)],
    }, ensure_ascii=False, indent=1), encoding="utf-8")
    # upozornění na iPad: signál přijde bez obsahu, text je tady
    (d / "sw.js").write_text(f"""// vytváří build.py
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('push', e => e.waitUntil(self.registration.showNotification('Učení hrou', {{ body: {json.dumps(HLASKY[kdo], ensure_ascii=False)}, icon: '/ikony/{kdo}-192.png', tag: 'pripominka', lang: 'cs' }})));
self.addEventListener('notificationclick', e => {{
  e.notification.close();
  e.waitUntil(self.clients.matchAll({{ type: 'window' }}).then(l => l.length ? l[0].focus() : self.clients.openWindow('/{kdo}/')));
}});
""", encoding="utf-8")
