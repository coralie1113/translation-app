# Job Description Translator (EN → FR)

## What this project does
Translates job descriptions from English to French (and occasionally French to English). Translations must preserve the exact formatting, structure, and tone of the original.

## Folder structure
- `examples/` — Past EN/FR translation pairs for reference (`.docx` originals + `.txt` converted copies). Used to learn style, terminology, and tone.
- `inbox/` — Drop a `.docx` job description here. This is what needs to be translated.
- `done/` — Completed translations go here as both `.txt` and `.docx`.

## How to translate
When the user says **"translate"** (or similar), do the following:

### Step 1 — Read examples
Read all `.txt` files in `examples/` to learn the style, terminology, and tone from past translations.

### Step 2 — Read source
Read the file(s) in `inbox/`. If `.docx`, convert to `.txt` first with:
```
pandoc input.docx -t plain -o output.txt
```

### Step 3 — Translate
Translate the content, keeping the **exact same structure** (sections, bullet points, headers). Do not reformat, summarize, or editorialize. Default direction is English → French. If the source is clearly French, translate to English instead.

### Step 4 — Write `.txt` output
Write the French (or English) translation to `done/` as a `.txt` file, using the same filename with `_fr` or `_en` appended before the extension.

### Step 5 — Build `.docx` output with python-docx
**Do NOT use pandoc `--reference-doc`** — it causes Word "unreadable content" errors with these documents. Instead, build the `.docx` programmatically using `python-docx`.

#### Inspect the English `.docx` first
Run a python script to inspect the source document's paragraph styles, font names, sizes, bold/italic, and colors. This reveals the exact formatting to replicate.

#### Formatting rules (based on Current AI JD style)
- **Font**: Arial throughout
- **Title** (job title line): 18pt Arial
- **Location / contract type / salary**: 12pt Arial
- **Main section titles** ("À propos de Current AI", "Aperçu du Poste", "Vos missions", "Ce que nous recherchons", "L'offre", "Engagement en faveur de l'égalité des opportunités"): **18pt Arial Bold**
- **Subsection titles** ("Construire la fonction People", "Qualifications essentielles", "Qualités personnelles", etc.): **14pt Arial Bold**
- **Body text**: 11pt Arial
- **Bullet points**: use `List Bullet` style, 11pt Arial
- **Spacing**: add empty paragraphs between sections (matching the English doc's spacing pattern)
- **Logo image**: extract from the source `.docx` using `python-docx` and insert at the top
- **Italic disclaimer** at the end (unsolicited applications paragraph)
- **No `&nbsp;` or `\` hacks** — use proper empty paragraphs for spacing

#### Build script pattern
Write a temporary Python script that:
1. Opens the source `.docx` to extract the logo image
2. Creates a new `Document()` with Arial 11pt as default
3. Adds each paragraph with the correct style (using helper functions for section titles, subsection titles, body, bullets, spacers)
4. Saves to `done/`
5. Clean up the temp script after generation

### Step 6 — Automatic review
Immediately after writing the translation, launch a **subagent** (Agent tool) to act as an independent professional translator/reviewer. The reviewer must:
- Read both the English source `.txt` and the French translation `.txt`
- Read the example pairs in `examples/` for terminology consistency
- Check for: missing or added sections, mistranslations, awkward phrasing, grammar/syntax errors, inconsistent terminology, and tone mismatches
- If issues are found, fix them in the `.txt` file **and regenerate the `.docx`** (re-run the build script)
- Return a short review report

### Step 7 — Confirm
Show the user:
- Output file paths
- Summary of the review (issues fixed, or "no issues found")

## Dependencies
- **pandoc** (`brew install pandoc`) — for `.docx` → `.txt` conversion
- **python-docx** (`pip3 install python-docx`) — for building formatted `.docx` output
