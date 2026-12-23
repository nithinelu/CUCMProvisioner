"""Developer tool: draw app.ico from ui_widgets.draw_logo().

    py tools/make_icon.py [output.ico]
"""

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, ".."))

from ui_widgets import draw_logo      # noqa: E402

SIZES = (16, 20, 24, 32, 40, 48, 64, 128, 256)

if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "..", "app.ico")
    images = [draw_logo(s) for s in SIZES]
    images[-1].save(out, format="ICO", sizes=[(s, s) for s in SIZES], append_images=images[:-1])
    print("wrote", out)
