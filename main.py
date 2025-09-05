#!/usr/bin/env python3
"""
docx_to_blog.py

Convert a .docx file to your blog's monthly HTML fragment with image optimization and GCP upload.

Features:
- Wraps content in: <div class="post"> ... </div>
- Adds placeholders:
    <div data-bar="activities"></div>
    <div data-bar="mood"></div>
- Generates paired EN/PL blocks using Google Cloud Translation:
    <p lang="en">...</p>
    <p lang="pl">...</p>
  Headings become:
    Heading 2  -> <strong lang="en/pl">...</strong>
    Heading 3+ -> <h3 lang="en/pl">...</h3>
- Places images in correct order; consecutive images grouped into:
    <div class="image-grid"><div class="item"><img src="PUBLIC_URL" alt="" /></div>...</div>
- Extracts embedded images from the .docx, optimizes them, uploads to GCP bucket, and uses public URLs.
- Image optimization: resizes large images, compresses quality, converts to WebP when beneficial.
- Normalizes "curly quotes" to straight quotes:
    " " -> ",  ' ' -> '  (applied to both EN and PL strings)
- Escapes &, <, > only (keeps quotes as characters).

USAGE:
    python main_optimized.py "/path/to/input.docx" "/path/to/output/index.html"

REQUIREMENTS:
    pip install python-docx google-cloud-translate google-cloud-storage Pillow

ENV (for Translation & Storage):
    export GOOGLE_APPLICATION_CREDENTIALS="path/to/service-account.json"
    export GCP_BUCKET_NAME="your-bucket-name"
    # Ensure the service account has Cloud Translation API and Storage enabled & billing.

"""

import sys
import os
import html
from typing import List, Optional, Tuple, Dict
import tempfile
import uuid
from io import BytesIO
import mimetypes

from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.ns import qn
import json
from PIL import Image, ImageOps

# Default credentials path if env var not set
if not os.environ.get("GOOGLE_APPLICATION_CREDENTIALS"):
    default_creds = os.path.join(os.getcwd(), "service_account.json")
    if os.path.exists(default_creds):
        os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = default_creds

# Default project if env var not set: parse from service_account.json
if not (os.environ.get("GOOGLE_CLOUD_PROJECT") or os.environ.get("GCLOUD_PROJECT")):
    creds_path = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS")
    if creds_path and os.path.exists(creds_path):
        try:
            with open(creds_path, "r", encoding="utf-8") as f:
                creds_json = json.load(f)
            project_id = creds_json.get("project_id")
            if project_id:
                os.environ["GOOGLE_CLOUD_PROJECT"] = project_id
        except Exception as e:
            print(f"[warn] Could not read project_id from {creds_path}: {e}")

# Default bucket name
DEFAULT_BUCKET_NAME = "filipkin-blog-images"
BUCKET_NAME = os.environ.get("GCP_BUCKET_NAME", DEFAULT_BUCKET_NAME)

# Try Cloud Storage
_HAS_STORAGE = False
try:
    from google.cloud import storage
    _HAS_STORAGE = True
except Exception:
    print("[warn] google-cloud-storage not available. Images will be saved locally only.")

# Try Translation v3 first, then v2; if both unavailable, fall back to identity
_HAS_V3 = False
_HAS_V2 = False
try:
    from google.cloud import translate
    from google.api_core.client_options import ClientOptions  # type: ignore
    _HAS_V3 = True
except Exception:
    pass

try:
    from google.cloud import translate_v2 as translate_v2
    _HAS_V2 = True
except Exception:
    pass


# ------------------------- Image Optimization Helpers -------------------------

def optimize_image(image_data: bytes, filename: str, max_width: int = 1200, max_height: int = 1200, 
                  quality: int = 85) -> Tuple[bytes, str]:
    """
    Optimize an image by resizing and compressing it.
    Returns: (optimized_bytes, new_filename)
    """
    try:
        # Open image
        img = Image.open(BytesIO(image_data))
        
        # Convert to RGB if necessary (for JPEG)
        if img.mode in ('RGBA', 'P'):
            # Create white background for transparency
            background = Image.new('RGB', img.size, (255, 255, 255))
            if img.mode == 'P':
                img = img.convert('RGBA')
            background.paste(img, mask=img.split()[-1] if img.mode == 'RGBA' else None)
            img = background
        elif img.mode != 'RGB':
            img = img.convert('RGB')
        
        # Auto-orient based on EXIF data
        img = ImageOps.exif_transpose(img)
        
        # Calculate new dimensions while maintaining aspect ratio
        width, height = img.size
        if width > max_width or height > max_height:
            ratio = min(max_width / width, max_height / height)
            new_width = int(width * ratio)
            new_height = int(height * ratio)
            img = img.resize((new_width, new_height), Image.Resampling.LANCZOS)
            print(f"[info] Resized {filename} from {width}x{height} to {new_width}x{new_height}")
        
        # Save optimized image
        output = BytesIO()
        
        # Determine format - prefer WebP for better compression, fallback to JPEG
        original_ext = os.path.splitext(filename)[1].lower()
        if original_ext in ['.png', '.jpg', '.jpeg'] and img.size[0] * img.size[1] > 50000:  # Use WebP for larger images
            new_filename = os.path.splitext(filename)[0] + '.webp'
            img.save(output, format='WEBP', quality=quality, optimize=True)
            print(f"[info] Converted {filename} to WebP format")
        else:
            # Keep original format but optimize
            if original_ext in ['.jpg', '.jpeg']:
                new_filename = filename
                img.save(output, format='JPEG', quality=quality, optimize=True)
            else:
                new_filename = os.path.splitext(filename)[0] + '.jpg'
                img.save(output, format='JPEG', quality=quality, optimize=True)
                print(f"[info] Converted {filename} to JPEG format")
        
        optimized_data = output.getvalue()
        original_size = len(image_data)
        optimized_size = len(optimized_data)
        compression_ratio = (1 - optimized_size / original_size) * 100
        
        print(f"[info] Optimized {filename}: {original_size} bytes -> {optimized_size} bytes "
              f"({compression_ratio:.1f}% reduction)")
        
        return optimized_data, new_filename
        
    except Exception as e:
        print(f"[warn] Failed to optimize {filename}: {e}")
        return image_data, filename


def upload_to_gcp_bucket(image_data: bytes, filename: str, folder_path: str = "") -> Optional[str]:
    """
    Upload image to GCP bucket and return public URL.
    """
    if not _HAS_STORAGE:
        print(f"[warn] Cloud Storage not available. Cannot upload {filename}")
        return None
    
    try:
        client = storage.Client()
        bucket = client.bucket(BUCKET_NAME)
        
        # Create blob path
        blob_path = f"{folder_path}/{filename}" if folder_path else filename
        blob = bucket.blob(blob_path)
        
        # Set content type
        content_type, _ = mimetypes.guess_type(filename)
        if content_type:
            blob.content_type = content_type
        
        # Upload with BytesIO to ensure proper content type handling
        from io import BytesIO
        image_stream = BytesIO(image_data)
        
        # Upload
        blob.upload_from_file(image_stream, content_type=content_type or "image/webp")
        
        # For buckets with uniform bucket-level access, we can't use make_public()
        # Instead, we construct the public URL directly
        public_url = f"https://storage.googleapis.com/{BUCKET_NAME}/{blob_path}"
        print(f"[info] Uploaded {filename} to GCP bucket: {public_url}")
        
        return public_url
        
    except Exception as e:
        print(f"[warn] Failed to upload {filename} to GCP bucket: {e}")
        return None


# ------------------------- Text Helpers -------------------------

def normalize_smart_quotes(s: str) -> str:
    """Replace curly quotes with straight quotes in a string."""
    if not s:
        return s
    # Double quotes
    s = s.replace(""", '"').replace(""", '"')
    # Single quotes/apostrophes
    s = s.replace("'", "'").replace("'", "'")
    return s


def _esc(s: str) -> str:
    """Escape &, <, > but keep quotes as-is."""
    return html.escape(s, quote=False)


# ------------------------- Translation Helpers -------------------------

def translate_batch_v3(texts: List[str], target_lang: str = "pl") -> Optional[List[str]]:
    """Translate using Cloud Translation v3 (if available). Returns list or None on error."""
    if not _HAS_V3:
        return None
    try:
        # autodetect location; global works for public projects
        client = translate.TranslationServiceClient()  # type: ignore
        project_id = client.project_path  # v3 no longer supports this; get from env
        # Derive project/parent from env if set; otherwise use a common default
        project = os.environ.get("GOOGLE_CLOUD_PROJECT") or os.environ.get("GCLOUD_PROJECT")
        if not project:
            # Try to infer from credentials JSON path name (best-effort)
            # If none, let API error out to trigger fallback.
            pass
        parent = f"projects/{project}/locations/global" if project else "projects/invalid/locations/global"
        resp = client.translate_text(  # type: ignore
            contents=texts,
            target_language_code=target_lang,
            parent=parent,
            mime_type="text/plain"
        )
        out = [normalize_smart_quotes(t.translated_text) for t in resp.translations]  # type: ignore
        return out
    except Exception as e:
        print(f"[warn] Translate v3 failed: {e}")
        return None


def translate_batch_v2(texts: List[str], target_lang: str = "pl") -> Optional[List[str]]:
    """Translate using Cloud Translation v2 (if available). Returns list or None on error."""
    if not _HAS_V2:
        return None
    try:
        client = translate_v2.Client()  # type: ignore
        # v2 can take a list of strings
        res = client.translate(texts, target_language=target_lang)
        out = [normalize_smart_quotes(item["translatedText"]) for item in res]
        return out
    except Exception as e:
        print(f"[warn] Translate v2 failed: {e}")
        return None


def translate_texts(texts: List[str], target: str = "pl") -> List[str]:
    """Translate a batch of texts EN->target; v3 -> v2 -> identity fallback."""
    if not texts:
        return []
    # v3 first
    out = translate_batch_v3(texts, target_lang=target)
    if out is not None:
        return out
    # v2 next
    out = translate_batch_v2(texts, target_lang=target)
    if out is not None:
        return out
    # fallback: identity
    print("[warn] No translation client available or both failed; using English as Polish.")
    return list(texts)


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
        for ch in style_name:
            if ch.isdigit():
                return int(ch)
        return 2
    return 0


def extract_runs_text(paragraph: Paragraph) -> str:
    """Extract full text from a paragraph and normalize smart quotes."""
    return normalize_smart_quotes(paragraph.text or "")


def iter_doc_blocks(doc: Document):
    """
    Iterate over document blocks in order, yielding Paragraph or Table.
    """
    parent_elm = doc.element.body
    for child in parent_elm.iterchildren():
        if child.tag.endswith('p'):
            yield Paragraph(child, doc)
        elif child.tag.endswith('tbl'):
            yield Table(child, doc)


def find_images_in_paragraph(paragraph: Paragraph) -> List[Tuple[Optional[str], str]]:
    """
    Return list of (relationshipId, basename) for images in the paragraph
    in the order they appear. relationshipId may be None for some VML cases.
    """
    out: List[Tuple[Optional[str], str]] = []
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

def emit_strong(en_text: str, pl_text: str) -> str:
    return f'<strong lang="en">{_esc(en_text)}</strong>\n<strong lang="pl">{_esc(pl_text)}</strong>'


def emit_h3(en_text: str, pl_text: str) -> str:
    return f'<h3 lang="en">{_esc(en_text)}</h3>\n<h3 lang="pl">{_esc(pl_text)}</h3>'


def emit_paragraph(en_text: str, pl_text: str) -> str:
    return f'<p lang="en">{_esc(en_text)}</p>\n<p lang="pl">{_esc(pl_text)}</p>'


def emit_image_grid(image_urls: List[str]) -> str:
    """Generate image grid HTML using URLs (local paths or public URLs)"""
    if not image_urls:
        return ""
    parts = ['<div class="image-grid">']
    for url in image_urls:
        # For URLs that start with http, use as-is; otherwise add ./ prefix for local files
        src = url if url.startswith('http') else f'./{_esc(url)}'
        parts.append(f'  <div class="item"><img src="{src}" alt="" /></div>')
    parts.append('</div>')
    return "\n".join(parts)


# ------------------------- Conversion Core -------------------------

def _safe_write_bytes(path, data):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "wb") as f:
        f.write(data)


def _extract_and_process_image(part, out_dir: str, folder_name: str) -> Tuple[str, str]:
    """
    Extract an image part, optimize it, upload to GCP, and return (local_filename, url_or_local_path).
    """
    basename = os.path.basename(part.partname)  # e.g. 'image1.jpeg'
    
    # Optimize the image
    optimized_data, optimized_filename = optimize_image(part.blob, basename)
    
    # Save optimized image locally as backup
    local_path = os.path.join(out_dir, optimized_filename)
    if not os.path.exists(local_path):
        _safe_write_bytes(local_path, optimized_data)
    
    # Try to upload to GCP bucket
    public_url = upload_to_gcp_bucket(optimized_data, optimized_filename, folder_name)
    
    # Return the URL to use in HTML (public URL if successful, local filename otherwise)
    url_to_use = public_url if public_url else optimized_filename
    
    return optimized_filename, url_to_use


def convert_docx_to_blog_html(docx_path: str, output_html_path: str) -> None:
    doc = Document(docx_path)
    out_dir = os.path.dirname(os.path.abspath(output_html_path)) or "."
    
    # Determine folder name for GCP bucket organization (e.g., "06" from path)
    folder_name = os.path.basename(out_dir)

    en_texts: List[str] = []
    blocks: List[dict] = []  # [{'type': 'strong'|'h3'|'p'|'images', ...}]

    print(f"[info] Processing images will be uploaded to bucket '{BUCKET_NAME}' in folder '{folder_name}'")

    for block in iter_doc_blocks(doc):
        if isinstance(block, Paragraph):
            # gather images in this paragraph
            img_urls = []
            for rid, basename in find_images_in_paragraph(block):
                part = block.part.related_parts.get(rid) if rid else None
                if part is not None and hasattr(part, "blob"):
                    local_filename, url_to_use = _extract_and_process_image(part, out_dir, folder_name)
                    img_urls.append(url_to_use)

            # gather text (normalize quotes)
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

            # group consecutive images: merge into last 'images' block if adjacent
            if img_urls:
                if blocks and blocks[-1]['type'] == 'images':
                    blocks[-1]['urls'].extend(img_urls)
                else:
                    blocks.append({'type': 'images', 'urls': img_urls})

        elif isinstance(block, Table):
            # skip tables for now
            continue

    # Translate in one batch (normalize quotes on outputs too)
    print(f"[info] Translating {len(en_texts)} text segments...")
    pl_texts = [normalize_smart_quotes(t) for t in translate_texts(en_texts, target="pl")]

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
        elif t == 'images' and b.get('urls'):
            out.append(emit_image_grid(b['urls']))

    out.append('</div>')

    os.makedirs(out_dir, exist_ok=True)
    with open(output_html_path, "w", encoding="utf-8") as f:
        f.write("\n".join(out))

    print(f"[ok] Wrote {output_html_path} with optimized images")


def main(argv=None):
    argv = argv or sys.argv[1:]
    if len(argv) != 2:
        print("Usage: python main_optimized.py INPUT.docx OUTPUT.html")
        print(f"Bucket: {BUCKET_NAME}")
        print("Set GCP_BUCKET_NAME environment variable to override bucket name.")
        sys.exit(2)
    convert_docx_to_blog_html(argv[0], argv[1])


if __name__ == "__main__":
    main()
