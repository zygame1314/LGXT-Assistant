#!/usr/bin/env python3
"""Regression checks for static asset and critical-path optimizations in index.html."""

from pathlib import Path
import re
import sys
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parent.parent
INDEX_HTML = REPO_ROOT / "index.html"
COVER_JPG = REPO_ROOT / "理工学堂通关视频封面.jpg"
COVER_WEBP = REPO_ROOT / "理工学堂通关视频封面.webp"


def main() -> int:
    html = INDEX_HTML.read_text(encoding="utf-8")

    # 1. No FontAwesome CDN stylesheet or legacy <i> icon tags
    assert "fontawesome" not in html.lower(), "FontAwesome CDN reference must be removed"
    assert not re.search(r'<i\s+class="[^"]*\bfa[sb]?\b', html), "Legacy FontAwesome <i> tags must be replaced"

    # 2. Inline SVG sprite defines 18 symbols and all 26 <use> references resolve
    symbols = set(re.findall(r'<symbol\s+id="([^"]+)"\s+viewBox="[^"]+">', html))
    uses = re.findall(r'<svg\s+class="icon"[^>]*><use\s+href="#([^"]+)"></use></svg>', html)
    assert len(symbols) == 18, f"Expected 18 inline SVG symbols, found {len(symbols)}"
    assert len(uses) == 26, f"Expected 26 inline SVG icon uses, found {len(uses)}"
    missing = set(uses) - symbols
    assert not missing, f"Undefined SVG symbol references: {missing}"

    # 3. #tutorial-video defers video loading with preload="none" and data-src
    video_match = re.search(r'<video\s+id="tutorial-video"([^>]*)>', html, re.DOTALL)
    assert video_match, "#tutorial-video element not found"
    video_attrs = video_match.group(1)
    assert 'preload="none"' in video_attrs, '#tutorial-video must have preload="none"'
    assert 'data-src="' in video_attrs, '#tutorial-video must use data-src'
    assert not re.search(r'(?<!data-)src="', video_attrs), "#tutorial-video must not set src initially"
    assert "video.src = video.dataset.src" in html, "Click handler must copy data-src to src"

    # 4. AOS stylesheet is non-blocking with <noscript> fallback, aos.js is deferred, AOS.init is guarded
    assert re.search(
        r'<link\s+rel="stylesheet"\s+href="[^"]*aos\.css"\s+media="print"\s+onload="this\.media=\'all\'"\s*/?>',
        html,
    ), "aos.css must use non-blocking media swap pattern"
    assert re.search(
        r'<noscript>\s*<link\s+rel="stylesheet"\s+href="[^"]*aos\.css"\s*/?>\s*</noscript>',
        html,
    ), "aos.css must have a <noscript> fallback"
    assert re.search(
        r'<script\s+src="[^"]*aos\.js"\s+defer></script>',
        html,
    ), "aos.js must have defer attribute"
    assert re.search(
        r"DOMContentLoaded[\s\S]*?if\s*\(\s*window\.AOS\s*\)\s*\{[\s\S]*?AOS\.init\(",
        html,
    ), "AOS.init must run inside DOMContentLoaded guarded by if (window.AOS)"

    # 5. Cover image is 800x533 with lazy-loading attributes and dimensions
    img_match = re.search(r'<img\s+src="理工学堂通关视频封面\.jpg"([^>]*)>', html)
    assert img_match, "Cover image <img> tag not found"
    img_attrs = img_match.group(1)
    for required in ('loading="lazy"', 'decoding="async"', 'width="800"', 'height="533"'):
        assert required in img_attrs, f"Cover image <img> missing {required}"

    assert COVER_JPG.exists(), f"Missing {COVER_JPG}"
    with Image.open(COVER_JPG) as jpg:
        assert jpg.size == (800, 533), f"Expected cover JPG 800x533, got {jpg.size}"

    if COVER_WEBP.exists():
        with Image.open(COVER_WEBP) as webp:
            assert webp.size == (800, 533), f"Expected cover WebP 800x533, got {webp.size}"

    print("All asset and critical-path regression checks passed!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
