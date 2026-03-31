#!/usr/bin/env python3
"""
Job Description Translator (EN → FR)
Translates .docx job descriptions from English to French using Claude.

Usage:
    python3 translate.py

Prerequisites:
    pip3 install anthropic python-docx
    export ANTHROPIC_API_KEY=your_key_here

Drop a .docx file in the inbox/ folder, then run this script.
"""

import os
import sys
import glob
import subprocess
import io
from pathlib import Path
from anthropic import Anthropic
from docx import Document
from docx.shared import Pt, Emu

BASE_DIR = Path(__file__).parent
INBOX = BASE_DIR / "inbox"
DONE = BASE_DIR / "done"
EXAMPLES = BASE_DIR / "examples"


def convert_docx_to_txt(docx_path):
    """Convert a .docx file to plain text using pandoc."""
    txt_path = docx_path.with_suffix(".txt")
    subprocess.run(
        ["pandoc", str(docx_path), "-t", "plain", "-o", str(txt_path)],
        check=True,
    )
    return txt_path


def load_examples():
    """Load all .txt example files from the examples/ folder."""
    examples = ""
    txt_files = sorted(EXAMPLES.glob("*.txt"))
    for f in txt_files:
        examples += f"\n--- {f.name} ---\n{f.read_text()}\n"
    return examples


def translate_with_claude(source_text, examples_text):
    """Send the source text to Claude for translation, with examples for style."""
    client = Anthropic()

    system_prompt = """You are a professional translator specializing in job descriptions for Current AI,
a global public-private partnership for public interest AI based in Paris.

RULES:
- Translate from English to French (or French to English if the source is French)
- Preserve the EXACT same formatting: line breaks, bullet points, headers, spacing
- Use inclusive writing with middot notation (e.g., Directeur·rice, collaborateur·rices)
- Use consistent terminology from the provided examples
- Do not add, remove, or reformat any content
- Output ONLY the translated text, nothing else (no preamble, no explanation)"""

    user_prompt = f"""Here are past translation examples to match the style and terminology:

{examples_text}

---

Now translate the following job description:

{source_text}"""

    message = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=8000,
        messages=[{"role": "user", "content": user_prompt}],
        system=system_prompt,
    )
    return message.content[0].text


def review_with_claude(source_text, translated_text, examples_text):
    """Have Claude review the translation for quality."""
    client = Anthropic()

    system_prompt = """You are a professional French-English translator reviewing a job description translation.
Check for: missing/added sections, mistranslations, awkward phrasing, grammar errors,
inconsistent terminology (compared to provided examples), and tone mismatches.

If you find issues, output the CORRECTED full translation.
If the translation is clean, output it unchanged.

In both cases, start your response with a review summary on a single line prefixed with "REVIEW: "
(e.g., "REVIEW: Fixed 3 issues - grammar, terminology, phrasing" or "REVIEW: No issues found").
Then output the full (corrected or unchanged) translation after a blank line."""

    user_prompt = f"""Reference examples:

{examples_text}

---

English source:

{source_text}

---

French translation to review:

{translated_text}"""

    message = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=8000,
        messages=[{"role": "user", "content": user_prompt}],
        system=system_prompt,
    )
    return message.content[0].text


def inspect_docx_structure(docx_path):
    """Inspect the source .docx to understand its formatting."""
    doc = Document(str(docx_path))
    structure = []
    for para in doc.paragraphs:
        info = {"text": para.text, "style": para.style.name, "runs": []}
        for run in para.runs:
            info["runs"].append({
                "bold": run.font.bold,
                "italic": run.font.italic,
                "size": run.font.size,
                "name": run.font.name,
            })
        structure.append(info)
    return structure, doc


def extract_logo(doc):
    """Try to extract logo image from document."""
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            return rel.target_part.blob
    return None


def build_docx(translated_text, source_docx_path, output_path):
    """Build a formatted .docx from the translated text, matching the source style."""
    structure, src_doc = inspect_docx_structure(source_docx_path)
    logo_data = extract_logo(src_doc)

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(11)

    # Add logo if found
    if logo_data:
        try:
            stream = io.BytesIO(logo_data)
            doc.add_picture(stream, width=Emu(2152777), height=Emu(430555))
            doc.add_paragraph("")
        except Exception:
            pass

    lines = translated_text.strip().split("\n")
    i = 0

    # Detect section structure from source
    # Main sections are bold 18pt, subsections are bold 14pt
    source_sections_18pt = set()
    source_sections_14pt = set()
    source_sections_12pt = set()
    for info in structure:
        for run in info["runs"]:
            if run["bold"] and run["size"] and run["size"] == Pt(18).emu:
                source_sections_18pt.add(info["text"].strip().lower())
            elif run["bold"] and run["size"] and run["size"] == Pt(14).emu:
                source_sections_14pt.add(info["text"].strip().lower())
            elif run["size"] and run["size"] == Pt(12).emu:
                source_sections_12pt.add(info["text"].strip().lower())

    # Known French section patterns
    main_sections = {
        "à propos de current ai", "aperçu du poste", "vos missions",
        "ce que nous recherchons", "l'offre",
        "engagement en faveur de l'égalité des opportunités",
    }

    subsection_keywords = {
        "construire", "accompagner", "collaborer", "qualifications",
        "qualités", "critères", "traits",
    }

    # Track position for header lines (first few non-empty lines)
    header_count = 0
    found_first_section = False

    while i < len(lines):
        line = lines[i].strip()

        if not line:
            i += 1
            continue

        # Skip image alt text lines
        if line.startswith("[") and line.endswith("]"):
            i += 1
            continue

        line_lower = line.lower()

        # First non-empty, non-bracket line = title
        if not found_first_section and header_count == 0:
            p = doc.add_paragraph()
            run = p.add_run(line)
            run.font.name = "Arial"
            run.font.size = Pt(18)
            header_count += 1
            i += 1
            continue

        # Next few lines before first main section = location/type/salary
        if not found_first_section and header_count > 0 and line_lower not in main_sections:
            # Check if this looks like a header line (short, no bullet)
            if not line.startswith("- ") and not line.startswith("Current A") and len(line) < 100:
                if any(kw in line_lower for kw in ["siège", "temps plein", "cdi", "salaire", "fourchette", "paris"]):
                    p = doc.add_paragraph()
                    run = p.add_run(line)
                    run.font.name = "Arial"
                    run.font.size = Pt(12)
                    header_count += 1
                    i += 1
                    continue

        # Main section title
        if line_lower in main_sections:
            found_first_section = True
            doc.add_paragraph("")
            p = doc.add_paragraph()
            run = p.add_run(line)
            run.font.name = "Arial"
            run.bold = True
            run.font.size = Pt(18)
            doc.add_paragraph("")
            i += 1
            continue

        # Subsection title (bold 14pt)
        if (not line.startswith("- ") and len(line) < 80
                and any(kw in line_lower for kw in subsection_keywords)
                and found_first_section):
            doc.add_paragraph("")
            p = doc.add_paragraph()
            run = p.add_run(line)
            run.font.name = "Arial"
            run.bold = True
            run.font.size = Pt(14)
            i += 1
            continue

        # Bullet point
        if line.startswith("- "):
            bullet_text = line[2:]
            # Collect continuation lines
            while i + 1 < len(lines) and lines[i + 1].startswith("  "):
                i += 1
                bullet_text += " " + lines[i].strip()
            p = doc.add_paragraph(style="List Bullet")
            p.clear()
            run = p.add_run(bullet_text)
            run.font.name = "Arial"
            i += 1
            continue

        # Regular body paragraph
        p = doc.add_paragraph()
        run = p.add_run(line)
        run.font.name = "Arial"
        # Check if it should be italic (disclaimer)
        if "candidatures non sollicitées" in line_lower or "n'accepte pas" in line_lower:
            run.italic = True
        i += 1

    doc.save(str(output_path))


def main():
    # Check for API key
    if not os.environ.get("ANTHROPIC_API_KEY"):
        print("Error: ANTHROPIC_API_KEY environment variable not set.")
        print("Run: export ANTHROPIC_API_KEY=your_key_here")
        sys.exit(1)

    # Check for pandoc
    try:
        subprocess.run(["pandoc", "--version"], capture_output=True, check=True)
    except FileNotFoundError:
        print("Error: pandoc not found. Install with: brew install pandoc")
        sys.exit(1)

    # Find .docx files in inbox
    docx_files = list(INBOX.glob("*.docx"))
    if not docx_files:
        print("No .docx files found in inbox/. Drop a file there and try again.")
        sys.exit(0)

    # Load examples
    print("Loading examples...")
    examples_text = load_examples()
    if not examples_text.strip():
        print("Warning: No example .txt files found in examples/. Translating without style reference.")

    for docx_file in docx_files:
        print(f"\n{'='*60}")
        print(f"Translating: {docx_file.name}")
        print(f"{'='*60}")

        # Convert to txt
        print("  Converting .docx to .txt...")
        txt_file = convert_docx_to_txt(docx_file)
        source_text = txt_file.read_text()

        # Translate
        print("  Translating with Claude...")
        translated_text = translate_with_claude(source_text, examples_text)

        # Review
        print("  Reviewing translation...")
        review_result = review_with_claude(source_text, translated_text, examples_text)

        # Parse review result
        review_lines = review_result.split("\n")
        review_summary = review_lines[0] if review_lines[0].startswith("REVIEW:") else "REVIEW: Done"
        final_text = "\n".join(review_lines[1:]).strip() if len(review_lines) > 1 else translated_text

        # Write .txt
        stem = docx_file.stem
        txt_output = DONE / f"{stem}_fr.txt"
        txt_output.write_text(final_text)
        print(f"  Saved: {txt_output.name}")

        # Build .docx
        docx_output = DONE / f"{stem}_fr.docx"
        print("  Building formatted .docx...")
        build_docx(final_text, docx_file, docx_output)
        print(f"  Saved: {docx_output.name}")

        # Show review
        print(f"\n  {review_summary}")

    print(f"\nAll done! Check the done/ folder.")


if __name__ == "__main__":
    main()
