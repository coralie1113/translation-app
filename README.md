# Job Description Translator (EN → FR)

Translates Current AI job descriptions from English to French, preserving formatting, terminology, and inclusive writing style.

## Setup (one time)

1. **Install dependencies:**
   ```
   brew install pandoc
   pip3 install anthropic python-docx
   ```

2. **Set your API key:**
   ```
   export ANTHROPIC_API_KEY=your_key_here
   ```
   Ask Coralie for the team API key if you don't have one.

## How to use

1. Drop your English `.docx` job description into the `inbox/` folder
2. Run:
   ```
   python3 translate.py
   ```
3. Pick up your translated files in `done/` (both `.txt` and `.docx`)

That's it. The script will:
- Learn the style from past translations in `examples/`
- Translate the job description
- Auto-review for quality (grammar, consistency, terminology)
- Generate a formatted `.docx` matching Current AI's style

## Folder structure

| Folder | Purpose |
|--------|---------|
| `inbox/` | Drop English `.docx` files here |
| `done/` | Translated files appear here |
| `examples/` | Past EN/FR translation pairs (do not delete) |

## Adding new examples

After a translation is validated, copy both the English and French `.txt` versions into `examples/` to improve future translations.
