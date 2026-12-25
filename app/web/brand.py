"""Self-contained visual identity for the HTML templates and workspace."""

from base64 import b64encode
from pathlib import Path

PRODUCT_NAME = "\u042d\u0412-\u0440\u0438\u043a\u0430!"
PRODUCT_CAPTION = (
    "\u042d\u0412 \u2014 \u0440\u0430\u0441\u0446\u0435\u043d\u043a\u0438 "
    "\u0438 \u043a\u043e\u043c\u043c\u0435\u0440\u0447\u0435\u0441\u043a\u0438\u0435 "
    "\u0430\u043d\u0430\u043b\u043e\u0433\u0438"
)
_mark = (Path(__file__).parent / "templates" / "evrika.svg").read_bytes()
ICON_URL = "data:image/svg+xml;base64," + b64encode(_mark).decode("ascii")
BRAND_HEAD = f'<link rel="icon" type="image/svg+xml" href="{ICON_URL}">' + """
<style>
.evrika-mark {
  display:inline-grid; grid-template-columns:auto 1fr; align-items:center;
  column-gap:.38em; row-gap:.06em; vertical-align:middle; text-align:left;
  white-space:nowrap; color:#10234a; letter-spacing:-.048em;
  font:800 21px/1.1 "Segoe UI Variable Display","Segoe UI",Arial,sans-serif;
}
.evrika-mark img { grid-row:1/3; width:3.05em; height:auto; display:block; margin:0 }
.evrika-caption {
  color:#465977; font-size:max(11px,.44em); line-height:1.3;
  font-weight:500; letter-spacing:0; text-transform:none;
}
.top-nav .evrika-mark { font-size:19px }
.evrika-home { display:inline-flex; margin:0 0 16px; text-decoration:none }
.evrika-home:hover { text-decoration:none; filter:brightness(1.13) }
.evrika-home:focus-visible { outline:3px solid #154ae4; outline-offset:5px }
.evrika-title .evrika-mark,.auth-card .evrika-mark { font-size:30px }
.auth-card .evrika-mark { margin-bottom:22px }
@media(max-width:550px) {
  .evrika-mark { grid-template-columns:auto auto; justify-content:start; row-gap:5px }
  .evrika-mark img { grid-row:1; width:2.55em }
  .evrika-caption { grid-column:1/3; white-space:normal; font-size:11px }
  .top-nav .evrika-caption { white-space:nowrap; font-size:10px }
  .evrika-title .evrika-mark,.auth-card .evrika-mark { font-size:26px }
}
</style>"""
MARK = (
    '<span class="evrika-mark">'
    f'<img src="{ICON_URL}" alt="" width="61" height="32">'
    f'<span>{PRODUCT_NAME}</span>'
    f'<span class="evrika-caption">{PRODUCT_CAPTION}</span></span>'
)
HOME_LINK = f'<a class="evrika-home" href="/">{MARK}</a>'
