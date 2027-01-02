#!/usr/bin/env python3
"""
Side-by-side page of the VB6 and web UI tours: one self-contained HTML file (images embedded).

Pairs shots by name from each tour's tour.json (ui_tour.py and web/tests/tour/web-tour.test.tsx
take the same steps and name shots alike), grouped by the VB6 tour's steps. A shot only one tour
took shows "Not captured" on the other side. NOTES annotates known differences.

Run with `make ui-compare` (it downloads the latest VB6 tour and runs the web tour).

Usage:
    python ui_compare.py --vb6 <vb6-ui-tour artifact dir> --web <web tour dir> --out page.html
"""

import argparse
import base64
import html
import json
import os
import sys
from datetime import date

# Known differences, by shot name.
NOTES = {
    "main-startup": "VB6's Exit button is dropped: close the tab instead. The web drop box also "
                    "names the current file.",
    "main-viewer": "The web adds buttons to download the file or the whole FilesFor folder.",
    "hasse": "VB6 needs GraphViz installed (absent on the test machine); the web draws the "
             "diagram itself.",
    "ft-running": "The web run is too quick to catch.",
    "msgbox-i-m-sorry-but-for-computational": "Only in the shipped exe: this MsgBox is commented "
                                              "out in the VB6 source, which the port follows.",
    "msgbox-otsoft-did-not-generate-a-graphics": "VB6 needs GraphViz for Hasse diagrams (absent on the "
                                                 "test machine).",
    "msgbox-trying-to-print-mhtmfile-is-3": "A leftover debug MsgBox in VB6; not reproduced.",
    "msgbox-maximum-entropy-ot-is-a-stochastic": "Yes opens the article in a new tab.",
    "nhg-window": "VB6's top-level Exit menu is dropped: close the tab instead.",
}

STYLE = """
:root{color-scheme:light dark;--bg:light-dark(#fff,#0a0d18);--ink:light-dark(#111,#e8ebf5);
--zone:light-dark(#eef2ff,#141a2e);--strip:#1240e0;--muted:light-dark(#4a5170,#9aa3c0)}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.55 system-ui,sans-serif}
header{background:var(--strip);color:#fff;padding:24px max(16px,calc((100% - 1240px)/2))}
header h1{font-size:36px;line-height:1.1;margin:0 0 8px}
header p{margin:0;max-width:75ch}
nav{display:flex;flex-wrap:wrap;gap:6px 16px;padding:12px max(16px,calc((100% - 1240px)/2));
background:var(--zone)}
nav a{color:inherit}
main{padding:0 max(16px,calc((100% - 1240px)/2)) 48px}
h2{font-size:26px;margin:40px 0 8px;padding-top:8px;border-top:3px solid var(--strip)}
h3{font-size:17px;margin:24px 0 4px}
.note{margin:0 0 8px;color:var(--muted);max-width:80ch}
.cols{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:16px;
background:var(--zone);padding:12px}
@media(max-width:760px){.cols{grid-template-columns:minmax(0,1fr)}}
figure{margin:0}figcaption{font-weight:600;font-size:14px;margin-bottom:4px}
img{width:100%;height:auto;display:block;border:1px solid #0002;cursor:zoom-in}
img.big{position:fixed;inset:0;margin:auto;width:auto;max-width:96vw;max-height:96vh;z-index:9;
cursor:zoom-out;box-shadow:0 0 0 100vmax #000b}
.none{color:var(--muted);font-style:italic}
"""

SCRIPT = """
document.addEventListener('click', (e) => {
  if (e.target.tagName === 'IMG') e.target.classList.toggle('big')
})
document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') document.querySelector('img.big')?.classList.remove('big')
})
"""


def load_tour(directory: str) -> list[dict[str, str]]:
    with open(os.path.join(directory, "tour.json"), encoding="utf-8") as f:
        return json.load(f)


def title_of(name: str) -> str:
    """A readable heading from a shot name (`gla-sot-menu-options` → `Gla sot menu options`)."""
    text = name.replace("~", " #").replace("-", " ")
    return text[:1].upper() + text[1:]


def image(directory: str, shot: dict[str, str] | None, side: str, title: str) -> str:
    if shot is None:
        return '<p class="none">Not captured</p>'
    with open(os.path.join(directory, shot["file"]), "rb") as f:
        data = base64.b64encode(f.read()).decode("ascii")
    alt = html.escape(f"{side}: {title}")
    return f'<img src="data:image/png;base64,{data}" alt="{alt}" loading="lazy">'


def sections(vb6: list[dict], web: list[dict]) -> list[tuple[str, list[str]]]:
    """(step, shot names) in VB6 order; web-only shots join their web step (or a new one)."""
    order: dict[str, list[str]] = {}
    for shot in vb6:
        order.setdefault(shot["step"], []).append(shot["name"])
    vb6_names = {s["name"] for s in vb6}
    for shot in web:
        if shot["name"] not in vb6_names:
            order.setdefault(shot["step"], []).append(shot["name"])
    return list(order.items())


def page(vb6_dir: str, web_dir: str) -> str:
    vb6, web = load_tour(vb6_dir), load_tour(web_dir)
    vb6_by_name = {s["name"]: s for s in vb6}
    web_by_name = {s["name"]: s for s in web}
    for name in NOTES.keys() - vb6_by_name.keys() - web_by_name.keys():
        print(f"warning: note for a shot neither tour took: {name}", file=sys.stderr)

    nav, body = [], []
    for index, (step, names) in enumerate(sections(vb6, web)):
        anchor = f"s{index}"
        nav.append(f'<a href="#{anchor}">{html.escape(step)}</a>')
        body.append(f'<h2 id="{anchor}">{html.escape(step)}</h2>')
        for name in names:
            known = vb6_by_name.get(name) or web_by_name.get(name) or {}
            title = known.get("caption") or title_of(name)
            note = NOTES.get(name)
            body.append(
                '<section class="pair">'
                f"<h3>{html.escape(title)}</h3>"
                + (f'<p class="note">{html.escape(note)}</p>' if note else "")
                + '<div class="cols">'
                f"<figure><figcaption>VB6</figcaption>"
                f"{image(vb6_dir, vb6_by_name.get(name), 'VB6', title)}</figure>"
                f"<figure><figcaption>Web</figcaption>"
                f"{image(web_dir, web_by_name.get(name), 'Web', title)}</figure>"
                "</div></section>"
            )
    paired = len(vb6_by_name.keys() & web_by_name.keys())
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>OTSoft: VB6 vs web UI</title>
<style>{STYLE}</style></head><body>
<header><h1>OTSoft: VB6 vs web, step by step</h1>
<p>Screenshots of the original OTSoft 2.7 (VB6 UI tour) and the web port (web tour) at the same
steps on TinyIllustrativeFile.txt: {paired} pairs. Click a picture to enlarge it.
Generated {date.today().isoformat()}.</p></header>
<nav>{"".join(nav)}</nav>
<main>{"".join(body)}</main>
<script>{SCRIPT}</script>
</body></html>
"""


def main() -> int:
    parser = argparse.ArgumentParser(description="Side-by-side page of the VB6 and web UI tours.")
    parser.add_argument("--vb6", required=True, help="VB6 tour output (the vb6-ui-tour artifact)")
    parser.add_argument("--web", required=True, help="Web tour output (make web-tour)")
    parser.add_argument("--out", required=True, help="HTML file to write")
    args = parser.parse_args()
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        f.write(page(args.vb6, args.web))
    print(f"Wrote {args.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
