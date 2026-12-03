"""
PowerPoint to HTML & SCORM (2004 / 1.2) CLI Tool
Converts any PowerPoint (.pptx) deck into an interactive HTML presentation
and an LMS-ready SCORM 2004 (default) or SCORM 1.2 ZIP package.

Usage:
    python cli.py <presentation.pptx> [output.zip] [--scorm 2004|1.2]
"""

import argparse
import os
import sys

APP_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, APP_DIR)

from engine import convert_b2b_pptx, build_b2b_scorm_zip_package


def process_file(input_file_path, output_zip_path=None, scorm_version="2004"):
    if not os.path.exists(input_file_path):
        print(f"[ERROR] File not found: {input_file_path}")
        return False

    ext = os.path.splitext(input_file_path)[1].lower()
    base_name = os.path.splitext(os.path.basename(input_file_path))[0]
    suffix = "SCORM12" if scorm_version == "1.2" else "SCORM2004"

    if not output_zip_path:
        output_zip_path = os.path.join(
            os.path.dirname(input_file_path),
            f"{base_name}_{suffix}.zip",
        )

    if ext == ".pptx":
        print(f"[INFO] Processing PPTX through Conversion Engine: {input_file_path}...")
        html_path, slide_meta, media = convert_b2b_pptx(input_file_path, status_callback=print)
        with open(html_path, "r", encoding="utf-8") as f:
            html_content = f.read()
        print(f"[INFO] Building SCORM {scorm_version} package: {output_zip_path}...")
        build_b2b_scorm_zip_package(
            base_name,
            html_content,
            output_zip_path,
            slide_meta_list=slide_meta,
            video_data_obj=media,
            scorm_version=scorm_version,
        )
    elif ext == ".html":
        print("[ERROR] Please provide the original .pptx file so PowerPoint COM can render the progressive animation steps.")
        return False
    else:
        print(f"[ERROR] Unsupported file extension: {ext}. Expected .pptx")
        return False

    size_mb = os.path.getsize(output_zip_path) / (1024 * 1024)
    print(f"[SUCCESS] SCORM {scorm_version} Package created successfully!")
    print(f"          Output: {output_zip_path}")
    print(f"          Size:   {size_mb:.2f} MB")
    return True


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="PowerPoint to HTML & SCORM (2004 / 1.2) CLI Packaging Tool")
    parser.add_argument("input_file", nargs="?", help="Path to .pptx presentation")
    parser.add_argument("output_zip", nargs="?", help="Optional output .zip path")
    parser.add_argument("--scorm", choices=["2004", "1.2"], default="2004", help="SCORM version (default: 2004)")
    args = parser.parse_args()

    target = args.input_file
    if not target:
        default_file = os.path.join(APP_DIR, "samples", "Day3_Opening_Module_1_CASA 1.pptx")
        if os.path.exists(default_file):
            print(f"[INFO] No file specified, processing default presentation: {default_file}")
            target = default_file
        else:
            parser.print_help()
            sys.exit(1)

    ok = process_file(target, args.output_zip, scorm_version=args.scorm)
    sys.exit(0 if ok else 1)
