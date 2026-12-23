#!/usr/bin/env python3
"""Export a .docx report to PDF and PNG pages on macOS (Pages / LibreOffice).

Allows visual spot-checking of actual rendered pages for font fallbacks,
table cell clipping, orphan captions, and page-break defects.
"""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys


def export_pdf_macos_pages(docx_path: str, pdf_path: str) -> None:
    script = f'''
    set inFile to POSIX file "{docx_path}"
    set outFile to POSIX file "{pdf_path}"
    tell application "Pages"
        set doc to open inFile
        delay 1.5
        export doc to outFile as PDF
        close doc saving no
    end tell
    '''
    subprocess.run(["osascript", "-e", script], check=True)


def export_pdf_soffice(docx_path: str, out_dir: str) -> str:
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path], check=True)
    stem = os.path.splitext(os.path.basename(docx_path))[0]
    return os.path.join(out_dir, f"{stem}.pdf")


def render_pdf_to_pngs(pdf_path: str, out_dir: str, dpi: int) -> list[str]:
    if shutil.which("pdftoppm"):
        prefix = os.path.join(out_dir, "page")
        subprocess.run(["pdftoppm", "-png", "-r", str(dpi), pdf_path, prefix], check=True)
        return sorted(os.path.join(out_dir, f) for f in os.listdir(out_dir) if f.endswith(".png"))
    # Fallback via macOS Quartz (Swift)
    swift_code = f'''
    import Foundation
    import PDFKit
    import AppKit
    let url = URL(fileURLWithPath: "{pdf_path}")
    guard let doc = PDFDocument(url: url) else {{ exit(1) }}
    let scale = CGFloat({dpi}) / 72.0
    for i in 0..<doc.pageCount {{
        guard let page = doc.page(at: i) else {{ continue }}
        let rect = page.bounds(for: .mediaBox)
        let size = NSSize(width: rect.width * scale, height: rect.height * scale)
        let img = NSImage(size: size)
        img.lockFocus()
        NSColor.white.setFill()
        NSRect(origin: .zero, size: size).fill()
        if let ctx = NSGraphicsContext.current?.cgContext {{
            ctx.scaleBy(x: scale, y: scale)
            page.draw(with: .mediaBox, to: ctx)
        }}
        img.unlockFocus()
        if let tiff = img.tiffRepresentation,
           let rep = NSBitmapImageRep(data: tiff),
           let png = rep.representation(using: .png, properties: [:]) {{
            let out = String(format: "{out_dir}/page-%03d.png", i + 1)
            try? png.write(to: URL(fileURLWithPath: out))
        }}
    }}
    '''
    subprocess.run(["swift", "-e", swift_code], check=True)
    return sorted(os.path.join(out_dir, f) for f in os.listdir(out_dir) if f.endswith(".png"))


def main() -> int:
    ap = argparse.ArgumentParser(description="Export .docx to rendered PNG pages for visual inspection.")
    ap.add_argument("docx", help="Path to .docx file")
    ap.add_argument("out_dir", help="Output directory for PDF and PNGs")
    ap.add_argument("--dpi", type=int, default=144, help="Render DPI (default: 144)")
    args = ap.parse_args()

    docx_abs = os.path.abspath(args.docx)
    out_abs = os.path.abspath(args.out_dir)
    os.makedirs(out_abs, exist_ok=True)

    pdf_path = os.path.join(out_abs, "preview.pdf")
    if shutil.which("soffice"):
        pdf_path = export_pdf_soffice(docx_abs, out_abs)
    elif sys.platform == "darwin":
        export_pdf_macos_pages(docx_abs, pdf_path)
    else:
        print("Requires LibreOffice (soffice) or macOS Pages.", file=sys.stderr)
        return 2

    pngs = render_pdf_to_pngs(pdf_path, out_abs, args.dpi)
    print(f"Rendered {len(pngs)} pages to {out_abs}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
