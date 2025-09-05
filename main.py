#!/usr/bin/env python3
"""
docx_to_blog.py

Convert a .docx file to your blog's monthly HTML fragment:

- Wraps content in: <div class="post"> ... </div>
- Generates paired English/Polish blocks:
    <p lang="en">...</p>
    <p lang="pl">...</p>
- Detects headings:
    - Heading 2 -> <strong lang="en/pl">Title</strong>
    - Heading 3+ -> <h3 lang="en/pl">Subheading</h3>
- Places images in the correct order. Consecutive images are grouped into:
    <div class="image-grid">
      <div class="item"><img src="./FILENAME" alt="" /></div>
      ...
    </div>
  The <img> uses the image filename already in the .docx (extracted basename).
  Alts are left blank for you to fill in later.
- Uses Google Translate API to translate EN->PL. If credentials are missing,
  it gracefully falls back to copying English into Polish (and prints a warning).

USAGE:
    python docx_to_blog.py "/path/to/Your Post.docx" "/path/to/output/index.html"

REQUIREMENTS:
    pip install python-docx google-cloud-translate

ENV:
    export GOOGLE_APPLICATION_CREDENTIALS="path/to/service-account.json"
"""

import sys
import os
import html
from typing import List, Optional

from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table

# Optional Google Translate client
try:
    from google.cloud import translate_v2 as translate
    _HAS_TRANSLATE = True
except Exception:
    translate = None
    _HAS_TRANSLATE = False


# ------------------------- Translation Helpers -------------------------

def _get_translate_client():
    if not _HAS_TRANSLATE:
        return None
    try:
        return translate.Client()
    except Exception as e:
        print(f"[warn] Google Translate client unavailable: {e}")
        return None


def translate_texts(texts: List[str], target: str = "pl") -> List[str]:
    """
    Batch-translate a list of strings EN->target using Google Translate.
    Falls back to returning the original strings if the client is unavailable.
    """
    client = _get_translate_client()
    if not client:
        # Fallback: copy English to Polish
        return list(texts)
    # Filter empty items to save calls
    results = []
    batch = []
    indices = []
    for i, t in enumerate(texts):
        if t and t.strip():
            batch.append(t)
            indices.append(i)
        else:
            results.append((i, t))

    translations = []
    if batch:
        try:
            translations = client.translate(batch, target_language=target)
        except Exception as e:
            print(f"[warn] Translate API failed, falling back: {e}")
            # Fallback: identity
            translations = [{"translatedText": s} for s in batch]

    # Build full list in original order
    out = [None] * len(texts)
    # Fill translated ones
    ti = 0
    for idx in indices:
        out[idx] = translations[ti]["translatedText"]
        ti += 1
    # Fill others
    for (idx, val) in results:
        out[idx] = val
    return out


# ------------------------- DOCX Parsing Helpers -------------------------

def is_heading(paragraph: Paragraph) -> int:
    """
    Returns heading level if paragraph is a heading style, otherwise 0.
    E.g., 'Heading 2' -> 2, 'Heading 3' -> 3, else 0.
    """
    try:
        style_name = (paragraph.style.name or "").lower()
    except Exception:
        style_name = ""
    if "heading" in style_name:
        # Try to extract a level digit
        for ch in style_name:
            if ch.isdigit():
                return int(ch)
        return 2  # default to H2 if unspecified
    return 0


def extract_runs_text(paragraph: Paragraph) -> str:
    """
    Extract full text from a paragraph (preserving run order).
    """
    return paragraph.text or ""


def iter_doc_blocks(doc: Document):
    """
    Iterate over document blocks in order, yielding Paragraph or Table.
    (Images typically live inside Paragraph runs as drawings.)
    """
    parent_elm = doc.element.body
    for child in parent_elm.iterchildren():
        if child.tag.endswith('p'):
            yield Paragraph(child, doc)
        elif child.tag.endswith('tbl'):
            yield Table(child, doc)


from docx.oxml.ns import qn

def find_images_in_paragraph(paragraph: Paragraph) -> List[tuple]:
    """
    Return list of (relationshipId, basename) for images in the paragraph
    in the order they appear. relationshipId may be None for some VML cases.
    """
    out = []
    A_BLIP = qn('a:blip')
    V_IMGD = '{urn:schemas-microsoft-com:vml}imagedata'
    R_EMBED = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'
    R_ID    = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    try:
        for run in paragraph.runs:
            r = run._element
            for el in r.iter():
                tag = getattr(el, 'tag', '')
                if tag == A_BLIP:
                    rid = el.get(R_EMBED)
                    if rid:
                        part = paragraph.part.related_parts.get(rid)
                        if part is not None:
                            out.append((rid, os.path.basename(part.partname)))
                elif tag == V_IMGD:
                    rid = el.get(R_ID)
                    part = paragraph.part.related_parts.get(rid) if rid else None
                    if part is not None:
                        out.append((rid, os.path.basename(part.partname)))
    except Exception as e:
        print(f"[warn] Failed to parse images in paragraph: {e}")
    return out


# ------------------------- HTML Builders -------------------------

def _esc(s: str) -> str:
    # Escape &, <, > only; keep quotes as-is
    return html.escape(s)


def emit_strong(en_text: str, pl_text: str) -> str:
    return f'<strong lang="en">{_esc(en_text)}</strong>\n<strong lang="pl">{_esc(pl_text)}</strong>'


def emit_h3(en_text: str, pl_text: str) -> str:
    return f'<h3 lang="en">{_esc(en_text)}</h3>\n<h3 lang="pl">{_esc(pl_text)}</h3>'


def emit_paragraph(en_text: str, pl_text: str) -> str:
    return f'<p lang="en">{_esc(en_text)}</p>\n<p lang="pl">{_esc(pl_text)}</p>'


def emit_image_grid(filenames: List[str]) -> str:
    if not filenames:
        return ""
    parts = ['<div class="image-grid">']
    for fn in filenames:
        # Use ./FILENAME as requested, alt intentionally blank
        parts.append(f'  <div class="item"><img src="./{html.escape(fn)}" alt="" /></div>')
    parts.append('</div>')
    return "\n".join(parts)



# ------------------------- Conversion Core -------------------------

def _safe_write_bytes(path, data):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "wb") as f:
        f.write(data)

def _extract_part_to_file(part, out_dir):
    """
    Save an OXML image part's binary blob to out_dir using its basename.
    Returns the absolute filepath written.
    """
    basename = os.path.basename(part.partname)  # e.g. 'image1.jpeg'
    out_path = os.path.join(out_dir, basename)
    # If file exists, keep the same name (idempotent deploys)
    if not os.path.exists(out_path):
        _safe_write_bytes(out_path, part.blob)
    return out_path

def convert_docx_to_blog_html(docx_path: str, output_html_path: str) -> None:
    doc = Document(docx_path)

    # Output directory for HTML and extracted images
    out_dir = os.path.dirname(os.path.abspath(output_html_path)) or "."

    # Collect English texts (for batch translation) and an ordered list of blocks:
    # blocks: [{'type': 'strong'|'h3'|'p'|'images', ...}]
    en_texts: List[str] = []
    blocks: List[dict] = []

    for block in iter_doc_blocks(doc):
        if isinstance(block, Paragraph):
            # Extract images from paragraph (and write them to disk)
            imgs = []
            raw = find_images_in_paragraph(block)
            if raw:
                imgs = []
                for rid, basename in raw:
                    # rid may be None for VML; try to resolve via paragraph.part.related_parts when possible
                    part = block.part.related_parts.get(rid) if rid else None
                    if part is not None and hasattr(part, "blob"):
                        _extract_part_to_file(part, out_dir)
                        imgs.append(basename)
                    else:
                        # If we can't reach the blob (unlikely), still emit filename
                        imgs.append(basename)

            # Text handling
            text = extract_runs_text(block).strip()
            if text:
                level = is_heading(block)
                en_texts.append(text)
                idx = len(en_texts) - 1
                if level == 2:
                    blocks.append({'type': 'strong', 'index': idx})
                elif level >= 3:
                    blocks.append({'type': 'h3', 'index': idx})
                else:
                    blocks.append({'type': 'p', 'index': idx})

            # Image grouping: if current paragraph has images, merge into the last images block if present
            if imgs:
                if blocks and blocks[-1]['type'] == 'images':
                    blocks[-1]['files'].extend(imgs)
                else:
                    blocks.append({'type': 'images', 'files': imgs})

        elif isinstance(block, Table):
            # Skip for now
            continue

    # Translate in one batch
    pl_texts = translate_texts(en_texts, target="pl")

    # Build HTML
    out = ['<div class="post">',
           '  <div data-bar="activities"></div>',
           '  <div data-bar="mood"></div>']

    for b in blocks:
        t = b['type']
        if t in ('strong', 'h3', 'p'):
            idx = b['index']
            en = en_texts[idx]
            pl = pl_texts[idx]
            if t == 'strong':
                out.append(emit_strong(en, pl))
            elif t == 'h3':
                out.append(emit_h3(en, pl))
            else:
                out.append(emit_paragraph(en, pl))
        elif t == 'images' and b.get('files'):
            out.append(emit_image_grid(b['files']))

    out.append('</div>')

    os.makedirs(out_dir, exist_ok=True)
    with open(output_html_path, "w", encoding="utf-8") as f:
        f.write("\n".join(out))

    print(f"[ok] Wrote {output_html_path} and extracted images to {out_dir}")


def main(argv=None):
    import sys
    argv = argv or sys.argv[1:]
    if len(argv) != 2:
        print("Usage: python main.py INPUT.docx OUTPUT.html")
        sys.exit(2)
    convert_docx_to_blog_html(argv[0], argv[1])


if __name__ == "__main__":
    main()