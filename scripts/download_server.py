"""Simple download server for the VDP documents.

Serves a small Sinhala/English index page + /download/<file> endpoints
with Content-Disposition: attachment so the browser saves the .docx file.
Binds 0.0.0.0 so the Arena live-preview proxy can reach it.
"""
import json
import os
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

PORT = int(os.environ.get('PORT', 8000))
BASE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.join(os.path.dirname(BASE), 'downloads')

FILES = [
    ('VDP-Ginikarawa-771-filled.docx', 'පුරවන ලද සැලැස්ම (VDP) — Word',
     'ගිනිකරව 771 | වගු 36 | කහ පාටින් සලකුණු කළ ඇස්තමේන්තු', 'highlight'),
    ('VDP-ගිනිකරව-771-පුරවන-ලද.docx', 'පුරවන ලද සැලැස්ම — සිංහල ගොනු නම',
     'එකම අන්තර්ගතය, සිංහල නමින් (Word එකේ මෙන්)', ''),
    ('VDP-filling-guide-Sinhala.docx', 'පිරවීමේ මාර්ගෝපදේශය',
     'සෑම කොටසකටම කුමක් ලියන්නද + පරීක්ෂණ ලැයිස්තුව', ''),
    ('VDP-data-sheet-Sinhala.docx', 'දත්ත පත්‍රිකාව',
     'හිස් තැන් පුරවා එවීමට (A4 තිරස්)', ''),
    ('VDP-original-template.docx', 'මුල් හිස් ආකෘතිය',
     'VDP Format SINHALA - Final', ''),
]

PAGE = """<!doctype html>
<html lang="si"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>VDP බාගත කිරීම් — ගිනිකරව 771</title>
<style>
  :root {{ color-scheme: light; }}
  * {{ box-sizing: border-box; }}
  body {{ margin:0; font-family:'Iskoola Pota','Noto Sans Sinhala',system-ui,-apple-system,Segoe UI,sans-serif;
         background:linear-gradient(160deg,#f4f7fb 0%,#e9eff7 100%); color:#16283d; }}
  .wrap {{ max-width:760px; margin:0 auto; padding:40px 20px 64px; }}
  header {{ text-align:center; margin-bottom:28px; }}
  .badge {{ display:inline-block; font-size:12px; letter-spacing:.08em; text-transform:uppercase;
            background:#1f3a5f; color:#fff; padding:6px 12px; border-radius:999px; margin-bottom:14px; }}
  h1 {{ font-size:26px; margin:0 0 8px; }}
  .sub {{ color:#5b6b7c; font-size:14px; margin:0; }}
  .card {{ display:flex; align-items:center; gap:16px; background:#fff; border:1px solid #dbe4ee;
           border-radius:14px; padding:16px 18px; margin-bottom:12px;
           box-shadow:0 1px 2px rgba(22,40,61,.04); transition:transform .12s, box-shadow .12s; }}
  .card:hover {{ transform:translateY(-1px); box-shadow:0 6px 18px rgba(31,58,95,.10); }}
  .ico {{ width:44px; height:44px; flex:0 0 44px; border-radius:11px; background:#eaf1fa;
          display:grid; place-items:center; font-size:20px; }}
  .meta {{ flex:1; min-width:0; }}
  .name {{ font-weight:600; font-size:15.5px; margin:0 0 3px; }}
  .desc {{ font-size:12.5px; color:#6b7c8e; margin:0; }}
  .pill {{ display:inline-block; font-size:11px; background:#fff4cc; border:1px solid #f0d982;
           color:#7a5b00; padding:2px 7px; border-radius:6px; margin-left:6px; }}
  a.btn {{ flex:0 0 auto; text-decoration:none; background:#1f3a5f; color:#fff; font-size:13.5px;
           padding:10px 16px; border-radius:9px; font-weight:600; white-space:nowrap; }}
  a.btn:hover {{ background:#2b507f; }}
  .note {{ margin-top:24px; background:#fffdf5; border:1px solid #f0e3b8; border-radius:12px;
           padding:14px 16px; font-size:13px; color:#6b5a20; line-height:1.65; }}
  footer {{ text-align:center; color:#8b9aab; font-size:12px; margin-top:28px; }}
</style></head>
<body><div class="wrap">
  <header>
    <div class="badge">ප්‍රජාශක්ති · ග්‍රාම සංවර්ධන සැලැස්ම</div>
    <h1>ගිනිකරව (771) — බාගත කිරීම්</h1>
    <p class="sub">කුරුණෑගල · වයඹ පළාත · 2026</p>
  </header>
  {cards}
  <div class="note">
    <strong>බාගත කරන ආකාරය:</strong> “බාගන්න” ක්ලික් කළ විට <code>.docx</code> ගොනුව බාගත වේ.
    එය Word, Google Docs හෝ WPS Office හි ඇරගන්න. මුල් පිටපත වෙනස් නොකර <em>Save As</em> කරගන්න.
  </div>
  <footer>සම්පාදනය: ප්‍රජා සංවර්ධන සභාව — ගිනිකරව</footer>
</div></body></html>"""


class Handler(BaseHTTPRequestHandler):
    server_version = 'VDPDownloads/1.0'

    def log_message(self, fmt, *args):
        msg = fmt % args
        if 'favicon' in msg:
            return
        print('%s - %s' % (self.address_string(), msg), flush=True)

    def _send(self, code, body, ctype='text/html; charset=utf-8', extra=None):
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Access-Control-Allow-Origin', '*')
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != 'HEAD':
            try:
                self.wfile.write(body)
            except (BrokenPipeError, ConnectionResetError):
                pass

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path

        if path in ('/', '/index.html'):
            cards = []
            for fname, title, desc, tag in FILES:
                if not os.path.exists(os.path.join(DIR, fname)):
                    continue
                size = os.path.getsize(os.path.join(DIR, fname)) / 1024
                pill = f'<span class="pill">{tag}</span>' if tag == 'highlight' else ''
                cards.append(
                    f'<div class="card"><div class="ico">📄</div>'
                    f'<div class="meta"><p class="name">{title}{pill}</p>'
                    f'<p class="desc">{desc} · {size:.0f} KB</p></div>'
                    f'<a class="btn" href="/download/{urllib.parse.quote(fname)}" download>බාගන්න ↓</a></div>'
                )
            html = PAGE.format(cards='\n'.join(cards)).encode('utf-8')
            self._send(200, html, extra={'Cache-Control': 'no-store'})
            return

        if path.startswith('/download/'):
            fname = urllib.parse.unquote(path[len('/download/'):])
            fname = os.path.basename(fname)
            full = os.path.join(DIR, fname)
            if os.path.isfile(full) and fname.lower().endswith('.docx'):
                with open(full, 'rb') as fh:
                    data = fh.read()
                ascii_name = fname.encode('ascii', 'ignore').decode() or 'VDP-document.docx'
                utf8_name = urllib.parse.quote(fname)
                self._send(200, data,
                           'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                           {'Content-Disposition':
                                f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{utf8_name}",
                            'Cache-Control': 'public, max-age=3600'})
                return

        if path == '/health':
            payload = json.dumps({
                'status': 'ok',
                'files': [f for f, *_ in FILES if os.path.exists(os.path.join(DIR, f))],
            }).encode()
            self._send(200, payload, 'application/json')
            return

        if path == '/favicon.ico':
            self._send(204, b'')
            return

        self._send(404, b'<h1>404</h1><p>File not found.</p>')

    def do_HEAD(self):
        self.do_GET()

    def do_OPTIONS(self):
        self._send(204, b'', extra={'Allow': 'GET, HEAD, OPTIONS'})


SYNC = [
    ('VDP-Ginikarawa-771-filled.docx', 'VDP-Ginikarawa-771-filled.docx'),
    ('VDP Format SINHALA - GINIKARAWA 771 - පුරවන ලද.docx', 'VDP-ගිනිකරව-771-පුරවන-ලද.docx'),
    ('VDP-පිරවීමේ-මාර්ගෝපදේශය.docx', 'VDP-filling-guide-Sinhala.docx'),
    ('VDP-දත්ත-පත්‍රිකාව.docx', 'VDP-data-sheet-Sinhala.docx'),
    ('VDP Format SINHALA - Final (1) (1) (1).docx', 'VDP-original-template.docx'),
]


def sync_downloads():
    """Copy the current source documents into downloads/ when they differ."""
    root = os.path.dirname(DIR)
    for src, dst in SYNC:
        src_path, dst_path = os.path.join(root, src), os.path.join(DIR, dst)
        if not os.path.exists(src_path):
            continue
        try:
            if (not os.path.exists(dst_path)
                    or os.path.getsize(src_path) != os.path.getsize(dst_path)
                    or open(src_path, 'rb').read() != open(dst_path, 'rb').read()):
                import shutil
                shutil.copy2(src_path, dst_path)
                print(f'synced {dst}', flush=True)
        except OSError as exc:
            print(f'sync failed for {dst}: {exc}', flush=True)


if __name__ == '__main__':
    os.makedirs(DIR, exist_ok=True)
    sync_downloads()
    print(f'Serving {DIR} on 0.0.0.0:{PORT}', flush=True)
    print(f'Files: {sorted(os.listdir(DIR))}', flush=True)
    ThreadingHTTPServer(('0.0.0.0', PORT), Handler).serve_forever()
