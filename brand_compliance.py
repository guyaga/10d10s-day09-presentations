"""
Brand Compliance — Color Remapping Script
Remaps every pixel in images to the nearest brand color.

Usage:
  python brand_compliance.py --input-dir ./assets --colors "#111111,#E63B2E,#E8E4DD,#F5F3EE"
  python brand_compliance.py --input-dir ./assets --pattern "icon_*.png"
  python brand_compliance.py --file ./single_image.png --colors "#111111,#E63B2E,#E8E4DD,#F5F3EE"
"""

from PIL import Image
import numpy as np
import glob
import os
import argparse
import sys


def hex_to_rgb(hex_str):
    h = hex_str.lstrip('#')
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def remap_to_brand(img_path, brand_colors):
    """Remap every pixel to nearest brand color using Euclidean distance."""
    brand_arr = np.array(brand_colors, dtype=np.float32)
    img = Image.open(img_path).convert('RGBA')
    data = np.array(img, dtype=np.float32)
    rgb, alpha = data[:, :, :3], data[:, :, 3:]

    flat = rgb.reshape(-1, 3)
    dists = np.sqrt(((flat[:, None, :] - brand_arr[None, :, :]) ** 2).sum(axis=2))
    nearest = np.argmin(dists, axis=1)
    remapped = brand_arr[nearest].reshape(rgb.shape)

    result = np.concatenate([remapped, alpha], axis=2).astype(np.uint8)
    Image.fromarray(result, 'RGBA').save(img_path, 'PNG')

    # Report distribution
    unique, counts = np.unique(nearest, return_counts=True)
    total = counts.sum()
    names = [f"#{r:02X}{g:02X}{b:02X}" for r, g, b in brand_colors]
    dist = ', '.join(f'{names[u]}: {c/total*100:.0f}%' for u, c in zip(unique, counts))
    print(f"  {os.path.basename(img_path)}: {dist}")


def fix_png(img_path):
    """Convert any image to proper RGBA PNG format."""
    img = Image.open(img_path).convert('RGBA')
    img.save(img_path, 'PNG')


def process_directory(input_dir, pattern, brand_colors, fix_only=False):
    """Process all matching images in a directory."""
    search = os.path.join(input_dir, pattern)
    files = sorted(glob.glob(search))

    if not files:
        print(f"No files matching '{search}'")
        return

    print(f"Processing {len(files)} files...")
    for f in files:
        fix_png(f)
        if not fix_only:
            remap_to_brand(f, brand_colors)
        else:
            print(f"  Fixed PNG: {os.path.basename(f)}")

    print("Done!")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Brand color compliance for images")
    parser.add_argument("--input-dir", help="Directory containing images")
    parser.add_argument("--file", help="Single file to process")
    parser.add_argument("--pattern", default="*.png", help="Glob pattern (default: *.png)")
    parser.add_argument("--colors", default="#111111,#E63B2E,#E8E4DD,#F5F3EE",
                        help="Comma-separated hex colors")
    parser.add_argument("--fix-only", action="store_true",
                        help="Only convert to proper PNG, skip color remap")

    args = parser.parse_args()
    brand = [hex_to_rgb(c.strip()) for c in args.colors.split(",")]

    if args.file:
        fix_png(args.file)
        remap_to_brand(args.file, brand)
    elif args.input_dir:
        process_directory(args.input_dir, args.pattern, brand, args.fix_only)
    else:
        print("Provide --input-dir or --file")
        sys.exit(1)
