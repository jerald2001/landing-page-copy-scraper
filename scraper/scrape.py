#!/usr/bin/env python3
"""
Landing page copy scraper.
Renders a URL with headless Chromium, strips header/footer chrome,
extracts body copy, and writes a .docx mirroring the reference template.

Usage:
    python scraper/scrape.py \
        --url https://example.com/landing-page \
        --out output/my-folder/my-doc \
        --reference reference/template.docx
"""

import argparse
import os
import re
import sys
import warnings
from pathlib import Path
from urllib.parse import urlparse

from bs4 import BeautifulSoup, NavigableString, Tag
from playwright.sync_api import sync_playwright
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt
import copy


# ---------------------------------------------------------------------------
# Playwright: render + get HTML
# ---------------------------------------------------------------------------

def render_page(url: str) -> tuple[str, str, str]:
    """Return (page_html, title, meta_description)."""
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page(viewport={"width": 1280, "height": 900})
        page.goto(url, wait_until="networkidle", timeout=60_000)
        # scroll to bottom to trigger lazy-load
        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        page.wait_for_timeout(1500)
        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        page.wait_for_timeout(800)

        html = page.content()
        title = page.title()
        meta_desc = page.evaluate(
            "document.querySelector('meta[name=\"description\"]')?.getAttribute('content') ?? ''"
        )
        browser.close()
    return html, title, meta_desc


# ---------------------------------------------------------------------------
# HTML cleaning: strip header/footer chrome
# ---------------------------------------------------------------------------

STRIP_SELECTORS = [
    # Elementor header/footer
    "[data-elementor-type='header']",
    "[data-elementor-type='footer']",
    # Breakdance header/footer blocks
    "bde-header",
    "bde-footer",
    # Semantic HTML
    "header",
    "footer",
    "nav",
    "[role='banner']",
    "[role='contentinfo']",
    "[role='navigation']",
    # Popups / cookies / modals
    "[class*='cookie']",
    "[id*='cookie']",
    "[class*='popup']",
    "[id*='popup']",
    "[class*='modal']",
    "[id*='modal']",
    "[data-elementor-type='popup']",
    # Scripts / styles
    "script",
    "style",
    "noscript",
]

CONTENT_SELECTORS = [
    "[data-elementor-type='wp-page']",
    "[data-elementor-type='landing-page']",
    "[data-elementor-type='single-post']",
    "main",
    "article",
    "[role='main']",
]


def clean_html(html: str) -> Tag:
    soup = BeautifulSoup(html, "lxml")

    for sel in STRIP_SELECTORS:
        for el in soup.select(sel):
            el.decompose()

    # Try preferred content containers first
    for sel in CONTENT_SELECTORS:
        container = soup.select_one(sel)
        if container:
            return container

    # Fallback: largest <div> by text length
    divs = soup.find_all("div")
    if divs:
        return max(divs, key=lambda d: len(d.get_text()))

    return soup.body or soup


# ---------------------------------------------------------------------------
# Visibility helper: skip hidden duplicate blocks (desktop/mobile twins)
# ---------------------------------------------------------------------------

HIDDEN_CLASSES = re.compile(
    r"elementor-hidden|hidden-desktop|hidden-tablet|hidden-phone|"
    r"e-con--row.*hidden|wp-hide",
    re.I,
)


def is_probably_hidden(tag: Tag) -> bool:
    classes = " ".join(tag.get("class", []))
    return bool(HIDDEN_CLASSES.search(classes))


# ---------------------------------------------------------------------------
# Content node walker → structured content items
# ---------------------------------------------------------------------------

# Each item: dict with keys 'type' and type-specific fields
# Types: heading, paragraph, bullet_list, button, map_placeholder, blank

BUTTON_CLASSES = re.compile(
    r"elementor-button|btn|button|cta|e-btn", re.I
)

MAP_PATTERN = re.compile(r"google\.com/maps|maps\.google", re.I)


def tag_text_with_bold(tag: Tag) -> list[tuple[str, bool]]:
    """Return list of (text, is_bold) runs for a tag."""
    runs: list[tuple[str, bool]] = []

    def walk(node, bold_ctx: bool):
        if isinstance(node, NavigableString):
            text = str(node)
            if text:
                runs.append((text, bold_ctx))
            return
        if not isinstance(node, Tag):
            return
        is_bold = bold_ctx or node.name in ("strong", "b")
        # check font-weight inline style
        style = node.get("style", "")
        if "font-weight" in style and re.search(r"font-weight\s*:\s*(bold|[6-9]\d\d)", style, re.I):
            is_bold = True
        for child in node.children:
            walk(child, is_bold)

    walk(tag, False)
    # Merge consecutive same-bold runs
    merged: list[tuple[str, bool]] = []
    for text, bold in runs:
        if merged and merged[-1][1] == bold:
            merged[-1] = (merged[-1][0] + text, bold)
        else:
            merged.append((text, bold))
    return [(t, b) for t, b in merged if t.strip() or t]


def is_button(tag: Tag) -> bool:
    classes = " ".join(tag.get("class", []))
    role = tag.get("role", "")
    return bool(BUTTON_CLASSES.search(classes)) or role == "button"


def extract_links(tag: Tag) -> list[dict]:
    """
    Return list of link dicts: {text, url, is_button}.
    External plain <a> → real link; button-class <a> → bracketed.
    """
    links = []
    for a in tag.find_all("a", href=True):
        href = a["href"]
        text = a.get_text(strip=True)
        if not text:
            continue
        btn = is_button(a)
        if not btn:
            # Determine if external
            parsed = urlparse(href)
            btn = parsed.scheme not in ("http", "https") or not parsed.netloc
        links.append({"text": text, "url": href, "is_button": btn})
    return links


def walk_content(container: Tag) -> list[dict]:
    """
    Walk direct block-level children and produce structured content items.
    Recursively descends into wrapper divs/sections.
    """
    items: list[dict] = []
    warnings_list: list[str] = []

    BLOCK_TAGS = {
        "h1", "h2", "h3", "h4", "h5", "h6",
        "p", "ul", "ol", "li",
        "blockquote", "div", "section", "article",
        "figure", "iframe",
    }

    def process(tag: Tag, depth: int = 0):
        if not isinstance(tag, Tag):
            return
        if is_probably_hidden(tag):
            return

        name = tag.name.lower() if tag.name else ""

        # iframes: check for maps
        if name == "iframe":
            src = tag.get("src", "")
            if MAP_PATTERN.search(src):
                items.append({"type": "map_placeholder"})
            return

        # headings
        if name in ("h1", "h2", "h3", "h4", "h5", "h6"):
            level = int(name[1])
            runs = tag_text_with_bold(tag)
            text = "".join(t for t, _ in runs).strip()
            if text:
                items.append({"type": "heading", "level": level, "text": text, "runs": runs})
            return

        # lists
        if name in ("ul", "ol"):
            list_items = []
            for li in tag.find_all("li", recursive=False):
                runs = tag_text_with_bold(li)
                # also capture nested links in li
                links_in_li = []
                for a in li.find_all("a", href=True):
                    href = a["href"]
                    a_text = a.get_text(strip=True)
                    if a_text and not is_button(a):
                        parsed = urlparse(href)
                        if parsed.scheme in ("http", "https") and parsed.netloc:
                            links_in_li.append({"text": a_text, "url": href})
                list_items.append({"runs": runs, "links": links_in_li})
            if list_items:
                items.append({"type": "bullet_list", "items": list_items})
            return

        # paragraphs and inline-only divs
        if name == "p":
            # check for map inside p
            iframe = tag.find("iframe")
            if iframe:
                src = iframe.get("src", "")
                if MAP_PATTERN.search(src):
                    items.append({"type": "map_placeholder"})
                    return

            # check if entire <p> is a button link
            anchors = tag.find_all("a", href=True)
            direct_text = tag.get_text(strip=True)
            if len(anchors) == 1 and is_button(anchors[0]):
                btn_text = anchors[0].get_text(strip=True)
                items.append({"type": "button", "text": btn_text})
                return

            runs = tag_text_with_bold(tag)
            text = "".join(t for t, _ in runs).strip()

            # extract real external links
            links = []
            for a in tag.find_all("a", href=True):
                if not is_button(a):
                    parsed = urlparse(a["href"])
                    if parsed.scheme in ("http", "https") and parsed.netloc:
                        links.append({"text": a.get_text(strip=True), "url": a["href"]})

            if text:
                items.append({"type": "paragraph", "runs": runs, "links": links})
            return

        # wrapper containers: recurse
        if name in ("div", "section", "article", "figure", "blockquote"):
            # check for map iframe inside
            iframes = tag.find_all("iframe")
            for iframe in iframes:
                src = iframe.get("src", "")
                if MAP_PATTERN.search(src):
                    items.append({"type": "map_placeholder"})
                    return

            children = [c for c in tag.children if isinstance(c, Tag)]
            has_block = any(c.name in BLOCK_TAGS for c in children)

            if has_block or depth < 5:
                for child in children:
                    process(child, depth + 1)
            else:
                # treat as paragraph
                runs = tag_text_with_bold(tag)
                text = "".join(t for t, _ in runs).strip()
                if text:
                    items.append({"type": "paragraph", "runs": runs, "links": []})

    for child in container.children:
        process(child)

    return items, warnings_list


# ---------------------------------------------------------------------------
# .docx writer
# ---------------------------------------------------------------------------

def clone_reference_doc(reference_path: Path) -> Document:
    """Open reference doc as a style template (keep styles, clear body)."""
    doc = Document(str(reference_path))
    # Remove all body paragraphs/tables to get a clean slate
    body = doc.element.body
    for child in list(body):
        tag_name = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag_name in ("p", "tbl", "sdt"):
            body.remove(child)
    return doc


def add_hyperlink(paragraph, text: str, url: str):
    """Add a real hyperlink run to a paragraph."""
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rStyle = OxmlElement("w:rStyle")
    rStyle.set(qn("w:val"), "Hyperlink")
    rPr.append(rStyle)
    new_run.append(rPr)

    t = OxmlElement("w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def make_bold_run(paragraph, text: str):
    run = paragraph.add_run(text)
    run.bold = True
    return run


def write_paragraph_runs(paragraph, runs: list[tuple[str, bool]], links: list[dict]):
    """
    Write runs (text, bold) into paragraph.
    For known link texts, insert real hyperlink instead.
    """
    link_map = {lnk["text"]: lnk["url"] for lnk in links}

    for text, bold in runs:
        stripped = text.strip()
        if stripped in link_map:
            add_hyperlink(paragraph, stripped, link_map[stripped])
        else:
            run = paragraph.add_run(text)
            run.bold = bold


def write_docx(items: list[dict], seo: dict, doc: Document) -> Document:
    """Write structured content items into doc."""

    def add_heading(level: int, text: str):
        prefix = f"H{level}: "
        if not text.startswith(prefix):
            text = prefix + text
        p = doc.add_heading(text, level=level)
        # ensure bold
        for run in p.runs:
            run.bold = True

    for item in items:
        t = item["type"]

        if t == "heading":
            add_heading(item["level"], item["text"])

        elif t == "paragraph":
            p = doc.add_paragraph()
            write_paragraph_runs(p, item["runs"], item.get("links", []))

        elif t == "bullet_list":
            for li in item["items"]:
                p = doc.add_paragraph(style="List Bullet")
                write_paragraph_runs(p, li["runs"], li.get("links", []))

        elif t == "button":
            p = doc.add_paragraph()
            p.add_run(f"[{item['text']}]")

        elif t == "map_placeholder":
            p = doc.add_paragraph()
            make_bold_run(p, "[INSERT GOOGLE MAPS HERE]")

        elif t == "blank":
            doc.add_paragraph()

    # SEO footer
    doc.add_paragraph()  # blank separator
    p = doc.add_paragraph()
    make_bold_run(p, "Title Tag")
    p.add_run(f"  {seo['title']}")

    p = doc.add_paragraph()
    make_bold_run(p, "Meta Description")
    p.add_run(f"  {seo['description']}")

    return doc


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def parse_args():
    ap = argparse.ArgumentParser(description="Scrape landing page copy to .docx")
    ap.add_argument("--url", required=True, help="Landing page URL")
    ap.add_argument("--out", required=True, help="Output path (without .docx extension)")
    ap.add_argument("--reference", required=True, help="Reference .docx path")
    return ap.parse_args()


def main():
    args = parse_args()

    out_path = Path(args.out)
    if out_path.suffix.lower() != ".docx":
        out_path = out_path.with_suffix(".docx")

    out_path.parent.mkdir(parents=True, exist_ok=True)

    reference_path = Path(args.reference)
    if not reference_path.exists():
        print(f"ERROR: reference file not found: {reference_path}", file=sys.stderr)
        sys.exit(1)

    print(f"Rendering {args.url} ...")
    html, title, meta_desc = render_page(args.url)

    print("Cleaning HTML ...")
    container = clean_html(html)

    print("Extracting content ...")
    items, extraction_warnings = walk_content(container)

    if not items:
        print("WARNING: no content extracted — check URL and selectors", file=sys.stderr)

    seo = {"title": title, "description": meta_desc}

    print("Building .docx ...")
    doc = clone_reference_doc(reference_path)
    write_docx(items, seo, doc)
    doc.save(str(out_path))

    print(f"\nSaved: {out_path}")
    print(f"  Items extracted : {len(items)}")
    print(f"  Title           : {title}")
    print(f"  Meta description: {meta_desc[:80]}{'...' if len(meta_desc) > 80 else ''}")

    if extraction_warnings:
        print("\nWarnings:")
        for w in extraction_warnings:
            print(f"  - {w}")

    # Machine-readable summary for the slash command
    import json
    summary = {
        "saved_path": str(out_path),
        "item_count": len(items),
        "title": title,
        "meta_description": meta_desc,
        "warnings": extraction_warnings,
    }
    print("\n---JSON-SUMMARY---")
    print(json.dumps(summary))


if __name__ == "__main__":
    main()
