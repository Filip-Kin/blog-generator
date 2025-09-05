#!/usr/bin/env python3
"""
html_optimizer.py

Process an existing HTML file to optimize and upload images to GCP bucket.

Features:
- Scans HTML file for image references (./filename.jpg, etc.)
- Optimizes images (resize, convert to WebP, compress)
- Uploads optimized images to GCP bucket
- Updates HTML file with public URLs from bucket
- Preserves all other HTML content exactly as-is

USAGE:
    python html_optimizer.py "/path/to/folder/"

The script will:
1. Look for index.html in the specified folder
2. Find all local image references (src="./filename.jpg")
3. Optimize and upload those images
4. Update the HTML with public URLs
5. Create a backup of the original HTML as index_original.html

REQUIREMENTS:
    pip install Pillow google-cloud-storage

ENV (for Storage):
    export GOOGLE_APPLICATION_CREDENTIALS="path/to/service-account.json"
    export GCP_BUCKET_NAME="your-bucket-name"
"""

import sys
import os
import re
from typing import List, Optional, Dict, Tuple
from io import BytesIO
import mimetypes

from PIL import Image, ImageOps

# Set up credentials
if not os.environ.get("GOOGLE_APPLICATION_CREDENTIALS"):
    default_creds = os.path.join(os.getcwd(), "service_account.json")
    if os.path.exists(default_creds):
        os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = default_creds

# Default bucket name
DEFAULT_BUCKET_NAME = "filipkin-blog-images"
BUCKET_NAME = os.environ.get("GCP_BUCKET_NAME", DEFAULT_BUCKET_NAME)

# Try Cloud Storage
_HAS_STORAGE = False
try:
    from google.cloud import storage
    _HAS_STORAGE = True
except Exception:
    print("[warn] google-cloud-storage not available. Images will be optimized locally only.")


def optimize_image(image_path: str, max_width: int = 1200, max_height: int = 1200, 
                  quality: int = 85) -> Tuple[bytes, str]:
    """
    Optimize an image by resizing and compressing it.
    Returns: (optimized_bytes, new_filename)
    """
    try:
        with open(image_path, 'rb') as f:
            image_data = f.read()
        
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
            print(f"[info] Resized {os.path.basename(image_path)} from {width}x{height} to {new_width}x{new_height}")
        
        # Save optimized image
        output = BytesIO()
        
        # Determine format - prefer WebP for better compression, fallback to JPEG
        original_ext = os.path.splitext(image_path)[1].lower()
        filename = os.path.basename(image_path)
        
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
        print(f"[warn] Failed to optimize {image_path}: {e}")
        with open(image_path, 'rb') as f:
            return f.read(), os.path.basename(image_path)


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
        image_stream = BytesIO(image_data)
        blob.upload_from_file(image_stream, content_type=content_type or "image/webp")
        
        # For buckets with uniform bucket-level access, construct the public URL directly
        public_url = f"https://storage.googleapis.com/{BUCKET_NAME}/{blob_path}"
        print(f"[info] Uploaded {filename} to GCP bucket: {public_url}")
        
        return public_url
        
    except Exception as e:
        print(f"[warn] Failed to upload {filename} to GCP bucket: {e}")
        return None


def find_local_images_in_html(html_content: str) -> List[str]:
    """
    Find all local image references in HTML content.
    Returns list of image filenames (without ./ prefix).
    """
    # Pattern to match src="./filename.ext" or src="filename.ext"
    pattern = r'src=["\']\.?/?([^"\']+\.(jpg|jpeg|png|gif|webp))["\']'
    matches = re.findall(pattern, html_content, re.IGNORECASE)
    
    # Return just the filenames
    filenames = [match[0] for match in matches]
    return filenames


def process_html_images(folder_path: str) -> None:
    """
    Process an existing HTML file to optimize and upload its images.
    """
    folder_path = os.path.abspath(folder_path)
    html_file = os.path.join(folder_path, "index.html")
    
    if not os.path.exists(html_file):
        print(f"[error] No index.html found in {folder_path}")
        return
    
    # Read HTML content
    with open(html_file, 'r', encoding='utf-8') as f:
        html_content = f.read()
    
    # Find all local image references
    image_filenames = find_local_images_in_html(html_content)
    
    if not image_filenames:
        print(f"[info] No local image references found in {html_file}")
        return
    
    print(f"[info] Found {len(image_filenames)} image references")
    
    # Determine folder name for GCP bucket organization
    folder_name = os.path.basename(folder_path)
    
    # Create backup of original HTML
    backup_file = os.path.join(folder_path, "index_original.html")
    if not os.path.exists(backup_file):
        with open(backup_file, 'w', encoding='utf-8') as f:
            f.write(html_content)
        print(f"[info] Created backup: {backup_file}")
    
    # Process each image
    url_mapping = {}  # original_filename -> new_url
    
    for img_filename in image_filenames:
        img_path = os.path.join(folder_path, img_filename)
        
        if not os.path.exists(img_path):
            print(f"[warn] Image file not found: {img_path}")
            continue
        
        # Optimize the image
        optimized_data, optimized_filename = optimize_image(img_path)
        
        # Save optimized image locally as backup
        local_optimized_path = os.path.join(folder_path, optimized_filename)
        with open(local_optimized_path, 'wb') as f:
            f.write(optimized_data)
        
        # Try to upload to GCP bucket
        public_url = upload_to_gcp_bucket(optimized_data, optimized_filename, folder_name)
        
        # Map original filename to new URL (or optimized local filename if upload failed)
        if public_url:
            url_mapping[img_filename] = public_url
        else:
            url_mapping[img_filename] = f"./{optimized_filename}"
    
    # Update HTML content with new URLs
    updated_html = html_content
    for original_filename, new_url in url_mapping.items():
        # Replace both "./filename" and "filename" patterns
        pattern1 = f'src="\./{re.escape(original_filename)}"'
        pattern2 = f'src="{re.escape(original_filename)}"'
        
        updated_html = re.sub(pattern1, f'src="{new_url}"', updated_html)
        updated_html = re.sub(pattern2, f'src="{new_url}"', updated_html)
    
    # Write updated HTML
    with open(html_file, 'w', encoding='utf-8') as f:
        f.write(updated_html)
    
    print(f"[ok] Updated {html_file} with optimized images")
    print(f"[info] Processed {len(url_mapping)} images")


def main(argv=None):
    argv = argv or sys.argv[1:]
    if len(argv) != 1:
        print("Usage: python html_optimizer.py FOLDER_PATH")
        print("Example: python html_optimizer.py files/07/")
        print(f"Bucket: {BUCKET_NAME}")
        print("Set GCP_BUCKET_NAME environment variable to override bucket name.")
        sys.exit(2)
    
    process_html_images(argv[0])


if __name__ == "__main__":
    main()
