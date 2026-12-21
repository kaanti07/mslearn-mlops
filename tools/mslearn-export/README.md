# Microsoft Learn → Word study notes

Turns a Microsoft Learn learning path into one `.docx` per module: unit text, images, code,
notes/tips, video links, lab links, and the knowledge check with suggested answers.

Used for AI-103, AI-200, AZ-400, DP-750 and DP-800.

## Requirements

- Python 3 with `requests`, `beautifulsoup4`, `Pillow` (and `cairosvg` for modules with SVG diagrams)
- Node.js with the `docx` npm package (set `NODE_PATH` if it isn't on the default path)
- `pandoc` (used by `render_all.sh` to scan the output)

## Steps

1. **Find the learning paths for an exam.** The course's study guide lists them in order:
   `https://learn.microsoft.com/api/catalog/?type=courses,learningPaths,modules&locale=en-us`,
   then look up the course (e.g. `AZ-400T00`) and its `study_guide` entries.

2. **Extract each path** (one folder per path under a data root):

   ```bash
   python3 -I learn_extract.py https://learn.microsoft.com/en-us/training/paths/<path-slug>/ data/<exam>/<path-slug>
   ```

   Writes `path.json` and, per module, `NN-<slug>/module.json` plus `media/`.
   It orders units by the catalog (Learn's URL numbers don't always match the teaching order),
   reads pages as UTF-8, resolves `go.microsoft.com/fwlink` lab links, and handles quiz choices
   that Learn renders as bare numbers.

3. **Check the extraction:** unit counts vs the catalog, a lab link per exercise
   (open each and compare titles), no empty quiz choices, no warnings.

4. **Write suggested quiz answers** in `<module folder>/answers.json`, based only on the module text:

   ```json
   {"<quiz unit slug>": [{"answer": [0], "why": "The “Unit title” unit says ..."}]}
   ```

   `grep_mod.py <module-number> <path folder> '<regex>'` searches a module's text.
   The documents label these as Claude's suggestions, not confirmed by Microsoft.

5. **Shrink oversized images** (some courses ship 4000+ px PNGs): cap width at 2000 px
   (about 265 dpi at full page width) and update `w`/`h` in `module.json`.

6. **Render and check:**

   ```bash
   DOCX_VALIDATOR=/path/to/validate.py ./render_all.sh data/<exam> out/<exam>
   ```

   Every line should read `PASSED bad:0 answers:N`.

7. **Number and zip:** prefix each file with its learning path's position in the course,
   `NN-<Learning path>-MM-<Module>.docx`, then zip the folder.

## Document format

US Letter, 0.5" margins, Calibri. Each unit starts on a new page as Heading 1, so Word's
navigation pane lists the units. Code is in shaded boxes, notes and tips are in coloured
callouts, videos become links, and each lab gets a "Hands-on lab" box with its URL.
