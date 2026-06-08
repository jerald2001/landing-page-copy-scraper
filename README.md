# Landing Page Copy Scraper

Scrapes body copy from WordPress landing pages (Elementor / Breakdance), strips header/footer, and outputs a `.docx` that mirrors a reference template's format (headings, bold, links, bullets, SEO footer).

## Setup (one time)

```bash
uv venv --python 3.12 .venv
uv pip install --python .venv/bin/python -r scraper/requirements.txt
.venv/bin/python -m playwright install chromium
```

> `uv` is used instead of pip because the system Python is 3.14 and some packages
> require pre-built wheels only available for 3.12. `uv` downloads Python 3.12 automatically.

## Usage

Run the slash command inside Claude Code:

```
/scrape-landingpage
```

It will ask for:
1. **URL** — the landing page to scrape
2. **Document file name** — e.g. `Primer Seal Brisbane`
3. **Output sub-folder** — e.g. `brisbane-q1`

Output is saved to `output/<sub-folder>/<file-name>.docx`.

## Project structure

```
landing-page-copy-scraper/
├── reference/          # Drop your format-template .docx files here
├── output/             # Generated docs (created per run)
├── scraper/
│   ├── scrape.py       # Main scraper script
│   └── requirements.txt
├── .claude/commands/
│   └── scrape-landingpage.md
└── README.md
```

## Reference docs

The `reference/` folder holds `.docx` format templates. The scraper opens one as a style template so the output inherits the same fonts (Lexend Deca), heading styles, and theme.

- One reference = one structural layout.
- If you have multiple distinct page layouts, add one reference per layout.
- If only one `.docx` is in `reference/`, it's used automatically.

## Format conventions (mirrored from reference)

| Element | Output |
|---|---|
| H1 | Word Heading 1, bold, prefixed `H1: ` |
| H2 | Word Heading 2, bold, prefixed `H2: ` |
| H3 | Word Heading 3, bold, prefixed `H3: ` |
| Bold text | Bold runs preserved |
| CTA buttons | `[Button Label]` (no link) |
| External info links | Real Word hyperlinks |
| Google Maps iframe | `[INSERT GOOGLE MAPS HERE]` |
| SEO footer | Title Tag + Meta Description from `<head>` |

## Running the scraper directly

```bash
.venv/bin/python scraper/scrape.py \
  --url "https://example.com/landing-page" \
  --out "output/my-folder/My Document" \
  --reference "reference/template.docx"
```
