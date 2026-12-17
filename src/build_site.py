#!/usr/bin/env python3
"""Build docs/index.html (the GitHub Pages start page) from README.md and site.json.

README.md is the single source of the text. Two HTML comments steer the page:
  <!-- site:forms -->                        the cards for the forms listed in site.json are inserted here
  <!-- site:skip-start --> ... <!-- site:skip-end -->   GitHub-only content (e.g. a link list) that the page leaves out
No third-party packages: a small Markdown converter for the subset used in the README (headings, paragraphs, lists,
images, links, bold/italic, inline and fenced code). All text is HTML-escaped; link targets are restricted to
http(s), mailto and relative paths.

Usage: python src/build_site.py
"""
import html
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DOCS = ROOT / "docs"
site = json.loads((ROOT / "site.json").read_text(encoding="utf-8"))
import shutil
FONT_DIR = DOCS / "assets" / "fonts"; FONT_DIR.mkdir(parents=True, exist_ok=True)
FONTS = [("Barlow", 400, "barlow-400"), ("Barlow", 500, "barlow-500"), ("Barlow", 600, "barlow-600"), ("Barlow", 700, "barlow-700"), ("Barlow Condensed", 600, "barlow-condensed-600")]
for _f in {f for _, _, f in FONTS}:
    shutil.copyfile(ROOT / "src" / "webapp" / "vendor" / "fonts" / f"{_f}.woff2", FONT_DIR / f"{_f}.woff2")
font_css = "".join(f'@font-face {{ font-family:"{fam}"; font-style:normal; font-weight:{w}; font-display:swap; src:url(assets/fonts/{f}.woff2) format("woff2"); }}\n' for fam, w, f in FONTS)
readme = (ROOT / "README.md").read_text(encoding="utf-8")

# ---------------------------------------------------------------- Markdown subset
def safe_url(u):
    u = u.strip()
    if re.match(r"^(https?://|mailto:|#|[A-Za-z0-9_./-])", u) and not re.match(r"^\s*(javascript|data|vbscript):", u, re.I):
        return u
    return "#"

def inline(text):
    codes = []
    def keep(m):
        codes.append("<code>" + html.escape(m.group(1)) + "</code>"); return f"\0{len(codes) - 1}\0"
    text = re.sub(r"`([^`]+)`", keep, text)
    text = html.escape(text, quote=False)
    text = re.sub(r"!\[([^\]]*)\]\(([^)\s]+)\)", lambda m: f'<img src="{html.escape(asset(safe_url(html.unescape(m.group(2)))), quote=True)}" alt="{html.escape(html.unescape(m.group(1)), quote=True)}">', text)
    text = re.sub(r"\[([^\]]+)\]\(([^)\s]+)\)", lambda m: f'<a href="{html.escape(safe_url(html.unescape(m.group(2))), quote=True)}"' + (' target="_blank" rel="noopener"' if m.group(2).startswith("http") else "") + f">{m.group(1)}</a>", text)
    text = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", text)
    text = re.sub(r"(?<![\w*])\*([^*]+)\*(?![\w*])", r"<em>\1</em>", text)
    return re.sub(r"\0(\d+)\0", lambda m: codes[int(m.group(1))], text)

def asset(u):                       # README paths are relative to the repository root, the page lives in docs/
    return u[5:] if u.startswith("docs/") else u

def render(md):
    out, para, lst = [], [], []
    lines = md.split("\n"); i = 0
    def flush_p():
        if para: out.append("<p>" + inline(" ".join(para)) + "</p>"); para.clear()
    def flush_l():
        if lst: out.append("<ul>" + "".join(f"<li>{inline(x)}</li>" for x in lst) + "</ul>"); lst.clear()
    while i < len(lines):
        ln = lines[i]
        if ln.startswith("```"):
            flush_p(); flush_l(); code = []; i += 1
            while i < len(lines) and not lines[i].startswith("```"): code.append(lines[i]); i += 1
            out.append("<pre><code>" + html.escape("\n".join(code)) + "</code></pre>")
        elif re.match(r"^#{1,6}\s", ln):
            flush_p(); flush_l(); n = len(ln) - len(ln.lstrip("#")); out.append(f"<h{n + 1}>{inline(ln[n:].strip())}</h{n + 1}>")   # page h1 is the site title
        elif re.match(r"^\s*[-*]\s+", ln):
            flush_p(); lst.append(re.sub(r"^\s*[-*]\s+", "", ln))
        elif ln.strip() == "": flush_p(); flush_l()
        elif ln.strip().startswith("<!--"): flush_p(); flush_l(); out.append(ln.strip())
        else: flush_l(); para.append(ln.strip())
        i += 1
    flush_p(); flush_l()
    return "\n".join(out)

# ---------------------------------------------------------------- README -> page parts
readme = re.sub(r"<!-- site:skip-start -->.*?<!-- site:skip-end -->", "", readme, flags=re.S)
m = re.match(r"\s*#+\s*(.+)", readme); heading = m.group(1).strip(); body = readme[m.end():]
body_html = render(body)

cards = []
for f in site["forms"]:
    cards.append(f'''<article class="card">
  <h3>{html.escape(f["title"])}</h3>
  <p>{html.escape(f["description"])}</p>
  <p class="actions"><a class="btn" href="{html.escape(f["file"], quote=True)}">Open the form</a></p>
</article>''')
forms_html = ('<section class="forms" id="forms"><h2>Forms</h2><div class="cards">' + "\n".join(cards) + "</div>"
              + (f'<p class="more">{html.escape(site["more"])}</p>' if site.get("more") else "") + "</section>")
if "<!-- site:forms -->" in body_html: body_html = body_html.replace("<!-- site:forms -->", forms_html, 1)
else: body_html = forms_html + body_html

page = f'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(site["title"])}</title>
<link rel="icon" href="data:,">
<meta name="description" content="Offline browser tool for describing datasets with the HealthDCAT-AP (EHDS) metadata model.">
<style>
{font_css}:root {{ --navy:#1E3446; --blue:#354859; --ink:#1E3446; --muted:#4B5D6B; --line:#D2D6DA; --sky:#AFDEF6; --sky-bg:#E7F5FC; --display:"Barlow Condensed", "Arial Narrow", Arial, sans-serif; }}
* {{ box-sizing:border-box; }}
body {{ margin:0; font-family:"Barlow", system-ui, -apple-system, "Segoe UI", Roboto, Arial, sans-serif; font-size:1.0625rem; color:var(--ink); background:#fff; line-height:1.65; }}
header {{ background:var(--navy); color:#fff; padding:1.1rem 2rem; }}
header h1 {{ margin:0; font-family:var(--display); font-size:1.7rem; font-weight:600; line-height:1.2; }}
main {{ max-width:60rem; margin:0; padding:2rem; }}
h2, h3 {{ font-family:var(--display); font-weight:600; color:var(--navy); line-height:1.25; }}
h2 {{ font-size:1.9rem; margin:2.4rem 0 .8rem; padding-bottom:.35rem; border-bottom:1px solid var(--line); }}
h3 {{ font-size:1.4rem; margin:0 0 .3rem; }}
p {{ margin:0 0 1rem; }}
a {{ color:var(--navy); text-decoration:underline; text-underline-offset:2px; }}
img {{ max-width:100%; height:auto; border:1px solid var(--line); border-radius:6px; margin:.5rem 0 1rem; }}
code {{ background:#E9EBED; padding:.05rem .3rem; border-radius:4px; font-size:.9em; }}
pre {{ background:#E9EBED; border-radius:6px; padding:.8rem 1rem; overflow:auto; }}
pre code {{ padding:0; background:none; }}
.cards {{ display:grid; grid-template-columns:repeat(auto-fill, minmax(25rem, 1fr)); gap:1rem; }}
.card {{ background:var(--sky-bg); border-left:5px solid var(--sky); border-radius:6px; padding:1rem 1.2rem; }}
.card p {{ margin:0 0 .8rem; color:var(--muted); }}
.card .actions {{ margin:0; display:flex; gap:.6rem; flex-wrap:wrap; }}
.btn {{ display:inline-block; padding:.45rem 1rem; background:var(--navy); color:#fff; border:1px solid var(--navy); border-radius:.4rem; text-decoration:none; font-weight:500; }}
.btn:hover {{ background:#354859; }}
.more {{ color:var(--muted); font-style:italic; margin-top:.8rem; }}
.forms h2 {{ margin-top:0; }}
footer {{ background:var(--navy); color:#fff; padding:1.2rem 2rem 1.5rem; font-size:.95rem; }}
footer a {{ color:#AFDEF6; }}
</style>
</head>
<body>
<header><h1>{inline(heading)}</h1></header>
<main>
{body_html}
</main>
<footer>
<div><a href="{html.escape(site["repo"], quote=True)}">Source code on GitHub</a> · <a href="{html.escape(site["repo"], quote=True)}/blob/main/LICENSE">MIT licence</a> · <a href="{html.escape(site["repo"], quote=True)}/blob/main/THIRD-PARTY-NOTICES.md">Third-party notices</a> · <a href="{html.escape(site["doi"], quote=True)}">DOI</a></div>
</footer>
</body>
</html>
'''
(DOCS / "index.html").write_text(page, encoding="utf-8")
print(f"saved {DOCS / 'index.html'}  ({len(page) / 1024:.0f} kB, {len(site['forms'])} forms)")
