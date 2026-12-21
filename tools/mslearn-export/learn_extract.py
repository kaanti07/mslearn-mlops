"""Extract a Microsoft Learn learning path (or selected modules) into structured JSON + images.

Usage:
  python3 -I learn_extract.py <learning-path-url> <out_dir> [--modules 1,3]

Writes <out_dir>/path.json and, per module, <out_dir>/NN-<slug>/module.json + media/.
"""
import argparse
import hashlib
import json
import os
import re
import sys
import time
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup, NavigableString, Tag
from PIL import Image

CATALOG = "https://learn.microsoft.com/api/catalog/"
UA = {"User-Agent": "Mozilla/5.0 (personal study export)"}
SESSION = requests.Session()
SESSION.headers.update(UA)

INLINE = {"a", "strong", "b", "em", "i", "code", "span", "sup", "sub", "kbd", "u", "br", "img"}
ALERTS = {"NOTE", "TIP", "IMPORTANT", "WARNING", "CAUTION"}


def get(url, **kw):
    for attempt in range(4):
        try:
            r = SESSION.get(url, timeout=60, **kw)
            r.raise_for_status()
            # Learn serves UTF-8 without a charset header; requests would otherwise assume ISO-8859-1
            r.encoding = "utf-8"
            return r
        except requests.RequestException as e:
            if attempt == 3:
                raise
            print(f"  retry {url}: {e}", file=sys.stderr)
            time.sleep(2 ** (attempt + 1))


def clean_url(u):
    return u.split("?")[0] if "WT.mc_id" in u else u


# ---------------------------------------------------------------- HTML -> blocks

class Converter:
    def __init__(self, page_url, media_dir, media_rel):
        self.page_url = page_url
        self.media_dir = media_dir
        self.media_rel = media_rel
        self.warnings = []

    # -- images
    def image(self, img):
        src = img.get("src")
        if not src:
            return None
        url = urljoin(self.page_url, src)
        ext = os.path.splitext(urlparse(url).path)[1].lower() or ".png"
        name = hashlib.sha1(url.encode()).hexdigest()[:10] + "-" + os.path.basename(urlparse(url).path)
        path = os.path.join(self.media_dir, name)
        if not os.path.exists(path):
            data = get(url).content
            with open(path, "wb") as f:
                f.write(data)
        block = {"type": "image", "src": url, "alt": img.get("alt", "").strip(), "path": os.path.join(self.media_rel, name)}
        if ext == ".svg":
            png = path[:-4] + ".png"
            if not os.path.exists(png) and not svg_to_png(path, png):
                self.warnings.append(f"SVG not converted: {url}")
                return {"type": "paragraph", "runs": [{"text": f"[Image: {block['alt'] or url}]", "link": url}]}
            block["path"] = block["path"][:-4] + ".png"
            path = png
        try:
            with Image.open(path) as im:
                block["w"], block["h"] = im.size
                block["format"] = (im.format or "PNG").lower().replace("jpeg", "jpg")
                if block["format"] not in ("png", "jpg", "gif", "bmp"):
                    conv = os.path.splitext(path)[0] + ".conv.png"
                    im.convert("RGBA").save(conv)
                    block["path"] = os.path.splitext(block["path"])[0] + ".conv.png"
                    block["format"] = "png"
        except Exception as e:
            self.warnings.append(f"Unreadable image {url}: {e}")
            return {"type": "paragraph", "runs": [{"text": f"[Image: {block['alt'] or url}]", "link": url}]}
        return block

    # -- inline runs
    def runs(self, node, fmt=None):
        fmt = dict(fmt or {})
        out = []
        if isinstance(node, NavigableString):
            t = re.sub(r"\s+", " ", str(node))
            if t:
                out.append({"text": t, **fmt})
            return out
        name = node.name
        if name in ("strong", "b"):
            fmt["bold"] = True
        elif name in ("em", "i"):
            fmt["italic"] = True
        elif name in ("code", "kbd"):
            fmt["code"] = True
        elif name == "a" and node.get("href"):
            fmt["link"] = clean_url(urljoin(self.page_url, node["href"]))
        elif name == "br":
            return [{"br": True}]
        for c in node.children:
            out.extend(self.runs(c, fmt))
        return out

    @staticmethod
    def tidy(runs):
        # merge adjacent runs with identical formatting; trim ends
        merged = []
        for r in runs:
            if merged and not r.get("br") and not merged[-1].get("br") and \
                    {k: v for k, v in r.items() if k != "text"} == {k: v for k, v in merged[-1].items() if k != "text"}:
                merged[-1]["text"] += r["text"]
            else:
                merged.append(dict(r))
        while merged and not merged[0].get("br") and not merged[0]["text"].strip():
            merged.pop(0)
        while merged and not merged[-1].get("br") and not merged[-1]["text"].strip():
            merged.pop()
        if merged and "text" in merged[0]:
            merged[0]["text"] = merged[0]["text"].lstrip()
        if merged and "text" in merged[-1]:
            merged[-1]["text"] = merged[-1]["text"].rstrip()
        return merged

    def inline_para(self, nodes):
        """Turn a sequence of inline nodes into paragraph/image blocks (images become their own blocks)."""
        blocks, cur = [], []

        def flush():
            r = self.tidy(cur)
            # split on <br>
            seg = []
            for x in r + [{"br": True}]:
                if x.get("br"):
                    seg = self.tidy(seg)
                    if seg:
                        blocks.append({"type": "paragraph", "runs": seg})
                    seg = []
                else:
                    seg.append(x)
            cur.clear()

        for n in nodes:
            imgs = [n] if isinstance(n, Tag) and n.name == "img" else (n.find_all("img") if isinstance(n, Tag) else [])
            if imgs:
                # a link wrapping an image (e.g. "Launch exercise" button) -> keep image, remember link
                flush()
                href = n.get("href") if isinstance(n, Tag) and n.name == "a" else None
                for im in imgs:
                    b = self.image(im)
                    if b:
                        if href:
                            b["link"] = clean_url(urljoin(self.page_url, href))
                        blocks.append(b)
                rest = n.get_text(" ", strip=True) if isinstance(n, Tag) and n.name != "img" else ""
                if rest:
                    cur.extend(self.runs(n))
            else:
                cur.extend(self.runs(n))
        flush()
        return blocks

    # -- block level
    def blocks(self, node):
        out, pending = [], []

        def flush():
            if pending:
                out.extend(self.inline_para(pending))
                pending.clear()

        for c in node.children:
            if isinstance(c, NavigableString):
                if str(c).strip():
                    pending.append(c)
                continue
            if not isinstance(c, Tag):
                continue
            if c.name in INLINE:
                pending.append(c)
                continue
            flush()
            out.extend(self.block(c))
        flush()
        return out

    def block(self, c):
        name, cls = c.name, set(c.get("class") or [])
        if name in ("h1", "h2", "h3", "h4", "h5", "h6"):
            return [{"type": "heading", "level": int(name[1]), "text": c.get_text(" ", strip=True)}]
        if name == "p":
            return self.inline_para(list(c.children))
        if name == "pre":
            code = c.find("code") or c
            lang = next((k[5:] for k in (code.get("class") or []) if k.startswith("lang-")), "")
            return [{"type": "code", "lang": lang, "text": code.get_text().rstrip("\n")}]
        if name in ("ul", "ol"):
            items = []
            for li in c.find_all("li", recursive=False):
                items.append(self.blocks(li))
            return [{"type": "list", "ordered": name == "ol", "start": int(c.get("start", 1)), "items": items}]
        if name == "table":
            rows = []
            for tr in c.find_all("tr"):
                cells = [{"header": td.name == "th", "blocks": self.blocks(td)} for td in tr.find_all(["td", "th"], recursive=False)]
                rows.append(cells)
            return [{"type": "table", "rows": rows}]
        if name == "div" and cls & ALERTS:
            kind = next(iter(cls & ALERTS))
            inner = self.blocks(c)
            # first paragraph is the alert title ("Note", "Tip", ...)
            if inner and inner[0]["type"] == "paragraph" and len(inner[0]["runs"]) == 1 and \
                    inner[0]["runs"][0]["text"].strip().lower() == kind.lower():
                inner = inner[1:]
            return [{"type": "alert", "kind": kind.title(), "blocks": inner}]
        if name == "div" and "embeddedvideo" in cls:
            fr = c.find("iframe")
            return [{"type": "video", "url": fr.get("src") if fr else ""}] if fr else []
        if name == "iframe":
            return [{"type": "video", "url": c.get("src", "")}]
        if name == "div" and "zone" in cls and c.get("data-pivot") == "video":
            # video tab: keep only the video link, drop "see the Text tab" tips
            return [b for b in self.blocks(c) if b["type"] == "video"]
        if name == "blockquote":
            return [{"type": "alert", "kind": "Quote", "blocks": self.blocks(c)}]
        if name in ("img",):
            b = self.image(c)
            return [b] if b else []
        if name in ("hr", "script", "style", "noscript"):
            return []
        if name in ("dl",):
            out = []
            for el in c.children:
                if isinstance(el, Tag) and el.name == "dt":
                    out.append({"type": "paragraph", "runs": [{"text": el.get_text(" ", strip=True), "bold": True}]})
                elif isinstance(el, Tag) and el.name == "dd":
                    out.extend(self.blocks(el))
            return out
        # generic container (div, section, details, figure, ...)
        if name not in ("div", "section", "figure", "figcaption", "details", "summary", "span", "center", "article"):
            self.warnings.append(f"Unhandled tag <{name}> treated as container on {self.page_url}")
        return self.blocks(c)


def svg_to_png(svg, png):
    """Render SVG with cairosvg (2x for sharpness), falling back to headless Chromium."""
    try:
        import cairosvg
        cairosvg.svg2png(url=svg, write_to=png, scale=2, background_color="white")
        return True
    except Exception as e:
        print(f"  cairosvg failed {svg}: {e}", file=sys.stderr)
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        return False
    try:
        with sync_playwright() as p:
            b = p.chromium.launch()
            pg = b.new_page(device_scale_factor=2)
            pg.goto("file://" + os.path.abspath(svg))
            el = pg.query_selector("svg")
            el.screenshot(path=png, omit_background=False)
            b.close()
        return True
    except Exception as e:
        print(f"  svg render failed {svg}: {e}", file=sys.stderr)
        return False


# ---------------------------------------------------------------- quiz

def parse_quiz(soup, conv):
    qs = []
    for q in soup.select("div.quiz-question"):
        label = q.select_one(".field-label")
        num = label.select_one("span.font-weight-semibold")
        if num:
            num.extract()
        stem = conv.blocks(label)
        choices = []
        for lab in q.select("label.quiz-choice"):
            txt = lab.select_one(".radio-label-text, .checkbox-label-text") or lab
            runs = conv.tidy(conv.runs(txt))
            # A bare-number answer like "3." is rendered by Learn as an empty <ol start="3"><li></li></ol>,
            # so the visible text is only the list marker
            ol = txt.find("ol")
            if not runs and ol is not None and not ol.get_text(strip=True):
                runs = [{"text": ol.get("start", "1")}]
            choices.append(runs)
        multi = bool(q.select("input[type=checkbox]"))
        qs.append({"stem": stem, "choices": choices, "multi": multi})
    return qs


# ---------------------------------------------------------------- module

def resolve_redirect(url):
    # go.microsoft.com/fwlink -> the lab page; retry, then fall back to GET, before giving up
    for attempt in range(3):
        for method in (SESSION.head, SESSION.get):
            try:
                r = method(url, allow_redirects=True, timeout=30)
                if r.ok and "go.microsoft.com" not in r.url:
                    return clean_url(r.url)
            except requests.RequestException:
                pass
        time.sleep(2 ** (attempt + 1))
    print(f"  warning: couldn't resolve {url}", file=sys.stderr)
    return url


def extract_module(mod, index, out_dir):
    base = mod["url"].split("?")[0]
    if not base.endswith("/"):
        base += "/"
    slug = base.rstrip("/").rsplit("/", 1)[-1]
    mdir = os.path.join(out_dir, f"{index:02d}-{slug}")
    os.makedirs(os.path.join(mdir, "media"), exist_ok=True)
    print(f"Module {index}: {mod['title']}")

    idx = BeautifulSoup(get(base).text, "html.parser")
    unit_slugs = []
    for a in idx.find_all("a", href=True):
        m = re.fullmatch(r"(\d+)-[a-z0-9-]+/?", a["href"])
        if m and a["href"].rstrip("/") not in unit_slugs:
            unit_slugs.append(a["href"].rstrip("/"))
    # Learn's URL numbers don't always follow the teaching order (e.g. 4-... can come before 3-...),
    # so order by the catalog's unit list; fall back to the order links appear on the module page.
    by_name = {s.split("-", 1)[1]: s for s in unit_slugs}
    cat_names = [u.rsplit(".", 1)[-1] for u in mod.get("units", [])]
    if cat_names and sorted(cat_names) == sorted(by_name):
        unit_slugs = [by_name[n] for n in cat_names]
    else:
        print(f"  warning: unit links on page don't match the catalog; using page order", file=sys.stderr)

    units, warnings = [], []
    for us in unit_slugs:
        url = base + us
        print(f"  unit {us}")
        soup = BeautifulSoup(get(url).text, "html.parser")
        sec = soup.select_one("#unit-inner-section")
        title = sec.select_one("#module-unit-title").get_text(" ", strip=True)
        dur = sec.select_one("#module-unit-total-time")
        conv = Converter(url, os.path.join(mdir, "media"), "media")
        unit = {"slug": us, "url": url, "title": title, "duration": dur.get_text(strip=True) if dur else ""}
        uid = us.split("-", 1)[1]
        if soup.select_one("form.quiz-form"):
            unit["kind"] = "quiz"
            unit["questions"] = parse_quiz(soup, conv)
            unit["blocks"] = []
        else:
            content = sec.select_one("#module-unit-content")
            unit["blocks"] = conv.blocks(content) if content else []
            unit["kind"] = "exercise" if uid.startswith("exercise") or "exercise" in title.lower() else (
                "summary" if uid == "summary" else "content")
            if unit["kind"] == "exercise":
                # every "Launch exercise" button (a linked image) is a lab; some units have an optional second one
                labs = [b for b in walk(unit["blocks"]) if b["type"] == "image" and b.get("link")]
                for b in labs:
                    b["lab_url"] = resolve_redirect(b["link"])
                unit["exercise_urls"] = [b["lab_url"] for b in labs]
                if not labs:
                    links = [b["link"] for b in walk(unit["blocks"]) if b.get("link")]
                    unit["exercise_urls"] = [resolve_redirect(links[-1])] if links else []
                unit["exercise_url"] = unit["exercise_urls"][0] if unit["exercise_urls"] else ""
        warnings += conv.warnings
        units.append(unit)
        time.sleep(0.3)

    data = {
        "uid": mod["uid"], "title": mod["title"], "url": base, "summary": mod.get("summary", ""),
        "duration_min": mod.get("duration_in_minutes"), "levels": mod.get("levels", []),
        "index": index, "units": units, "warnings": warnings, "extracted": time.strftime("%Y-%m-%d"),
    }
    with open(os.path.join(mdir, "module.json"), "w") as f:
        json.dump(data, f, indent=1)
    for w in warnings:
        print("  WARN", w, file=sys.stderr)
    return mdir


def walk(blocks):
    for b in blocks:
        yield b
        for k in ("blocks",):
            if k in b:
                yield from walk(b[k])
        for it in b.get("items", []):
            yield from walk(it)
        for row in b.get("rows", []):
            for cell in row:
                yield from walk(cell["blocks"])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("path_url")
    ap.add_argument("out_dir")
    ap.add_argument("--modules", help="comma-separated 1-based module numbers (default: all)")
    a = ap.parse_args()

    path_slug = a.path_url.split("?")[0].rstrip("/").rsplit("/", 1)[-1]
    cat = get(CATALOG, params={"type": "learningPaths,modules", "locale": "en-us"}).json()
    lp = next((p for p in cat["learningPaths"] if p["url"].split("?")[0].rstrip("/").endswith("/paths/" + path_slug)), None)
    if not lp:
        sys.exit(f"Learning path '{path_slug}' not found in the catalog")
    mods = {m["uid"]: m for m in cat["modules"]}
    os.makedirs(a.out_dir, exist_ok=True)
    pick = {int(x) for x in a.modules.split(",")} if a.modules else None
    path_info = {"uid": lp["uid"], "title": lp["title"], "url": lp["url"].split("?")[0], "summary": lp.get("summary", ""),
                 "modules": [{"index": i, "uid": u, "title": mods[u]["title"] if u in mods else u}
                             for i, u in enumerate(lp["modules"], 1)]}
    with open(os.path.join(a.out_dir, "path.json"), "w") as f:
        json.dump(path_info, f, indent=1)
    for i, uid in enumerate(lp["modules"], 1):
        if pick and i not in pick:
            continue
        if uid not in mods:
            print(f"Module {uid} missing from catalog; skipped", file=sys.stderr)
            continue
        extract_module(mods[uid], i, a.out_dir)


if __name__ == "__main__":
    main()
