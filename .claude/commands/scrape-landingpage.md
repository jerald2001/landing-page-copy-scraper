# /scrape-landingpage

Scrape body copy from a WordPress landing page (Elementor / Breakdance) and save it as a `.docx` that mirrors the reference template's format.

## Steps

1. **Ask the user** for these three things (all required):
   - **URL** — the landing page to scrape
   - **Document file name** — what to name the output file (`.docx` will be appended if omitted)
   - **Output sub-folder name** — a sub-folder to create inside `output/`

2. **Pick the reference template**:
   - List `.docx` files in `reference/` with: `ls reference/*.docx 2>/dev/null`
   - If exactly one file → use it automatically; tell the user which file was chosen.
   - If more than one → ask the user which reference to mirror, showing the list.
   - If none → tell the user to add a `.docx` to the `reference/` folder first and stop.

3. **Run the scraper**:
   ```
   .venv/bin/python scraper/scrape.py \
     --url "<URL>" \
     --out "output/<sub-folder>/<file-name>" \
     --reference "reference/<ref-file>"
   ```

4. **Report the result**:
   - Path where the file was saved.
   - Short content summary: number of items extracted, page title, meta description snippet.
   - Any extraction warnings (e.g. possible hidden content, unrecognised heading divs).

## Notes
- The Python script does all heavy lifting (rendering, parsing, writing). Keep this command token-light — just orchestrate and summarise.
- If the scraper exits with an error, show the stderr output and suggest checking the URL and whether dependencies are installed (`pip install -r scraper/requirements.txt` + `playwright install chromium`).
- Output path: `output/<sub-folder>/<file-name>.docx`
