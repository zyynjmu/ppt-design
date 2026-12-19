"""Render a .pptx to PNGs for visual checking:  python render.py deck.pptx out_dir [dpi]
Prints the PNG paths. Uses LibreOffice with CJK fonts seeded (see ppt_kit.render)."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ppt_kit import render
if __name__ == "__main__":
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    for p in render(sys.argv[1], sys.argv[2], int(sys.argv[3]) if len(sys.argv) > 3 else 80):
        print(p)
