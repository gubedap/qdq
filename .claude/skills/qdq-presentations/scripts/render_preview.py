#!/usr/bin/env python3
"""Renderiza un .pptx a PNG (una imagen por diapositiva + hoja de contactos) para revisarlo.

    python3 render_preview.py deck.pptx [carpeta_salida] [--dpi 80]

Requisitos: LibreOffice (soffice) y poppler (pdftoppm). Instala DM Sans en ~/.fonts
si el sistema no la tiene, para que el render use la tipografía correcta.
"""
import shutil
import subprocess
import sys
from pathlib import Path

from PIL import Image

FONTS = Path(__file__).resolve().parent.parent / "assets" / "fonts"


def ensure_font():
    have = subprocess.run(["fc-list", ":family=DM Sans"], capture_output=True, text=True).stdout.strip()
    if have:
        return
    dst = Path.home() / ".fonts" / "qdq-dmsans"
    dst.mkdir(parents=True, exist_ok=True)
    for f in FONTS.glob("*.ttf"):
        shutil.copy(f, dst / f.name)
    subprocess.run(["fc-cache", "-f"], capture_output=True)
    print("• DM Sans instalada en", dst)


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    dpi = 80
    if "--dpi" in sys.argv:
        dpi = int(sys.argv[sys.argv.index("--dpi") + 1])
        args = [a for a in args if a != str(dpi)]
    if not args:
        print(__doc__)
        return 2
    pptx = Path(args[0]).resolve()
    out = Path(args[1]).resolve() if len(args) > 1 else pptx.with_suffix("").parent / (pptx.stem + "_preview")
    out.mkdir(parents=True, exist_ok=True)
    for old in out.glob("*.png"):
        old.unlink()
    ensure_font()
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("✖ No hay LibreOffice (soffice) para renderizar.", file=sys.stderr)
        return 1
    subprocess.run([soffice, "--headless", "-env:UserInstallation=file:///tmp/qdq_lo_profile",
                    "--convert-to", "pdf", "--outdir", str(out), str(pptx)],
                   check=True, capture_output=True, timeout=240)
    pdf = out / (pptx.stem + ".pdf")
    subprocess.run(["pdftoppm", "-r", str(dpi), "-png", str(pdf), str(out / "slide")], check=True)
    pngs = sorted(out.glob("slide-*.png"))
    # hoja de contactos (3 columnas)
    thumbs = [Image.open(p).convert("RGB") for p in pngs]
    if thumbs:
        tw = 560
        th = int(thumbs[0].height * tw / thumbs[0].width)
        cols = 3
        rows = (len(thumbs) + cols - 1) // cols
        sheet = Image.new("RGB", (cols * (tw + 12) + 12, rows * (th + 12) + 12), (120, 120, 120))
        for i, t in enumerate(thumbs):
            sheet.paste(t.resize((tw, th)), (12 + (i % cols) * (tw + 12), 12 + (i // cols) * (th + 12)))
        sheet.save(out / "contact_sheet.png")
    print(f"✔ {len(pngs)} diapositivas → {out}")
    print(f"  PDF: {pdf}\n  Hoja de contactos: {out / 'contact_sheet.png'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
