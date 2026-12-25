"""Self-contained visual identity for the HTML templates and workspace."""

from base64 import b64encode
from pathlib import Path

PRODUCT_NAME = "\u042d\u0412-\u0440\u0438\u043a\u0430!"
_mark = (Path(__file__).parent / "templates" / "evrika.svg").read_bytes()
ICON_URL = "data:image/svg+xml;base64," + b64encode(_mark).decode("ascii")
BRAND_HEAD = f'<link rel="icon" type="image/svg+xml" href="{ICON_URL}">' + """
<style>
.evrika-mark {
  display:inline-flex; align-items:center; gap:.3em; vertical-align:middle;
  white-space:nowrap; color:#10234a; letter-spacing:-.048em;
  font:800 21px/1.1 "Segoe UI Variable Display","Segoe UI",Arial,sans-serif;
}
.evrika-mark img { width:1.55em; height:1.55em; display:block; margin:0; flex:none }
.evrika-home { display:inline-flex; margin:0 0 16px; text-decoration:none }
.evrika-home:hover { text-decoration:none; filter:brightness(1.13) }
.evrika-home:focus-visible { outline:3px solid #154ae4; outline-offset:5px }
.evrika-title .evrika-mark,.auth-card .evrika-mark { font-size:30px }
.auth-card .evrika-mark { margin-bottom:22px }
</style>"""
MARK = (
    '<span class="evrika-mark">'
    f'<img src="{ICON_URL}" alt="" width="34" height="34">'
    f'{PRODUCT_NAME}</span>'
)
HOME_LINK = f'<a class="evrika-home" href="/">{MARK}</a>'
