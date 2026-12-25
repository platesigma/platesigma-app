"""
PlateSigma™ v1.0.2 — Boot-Time PWA Manifest & Full-Bleed Home-Screen Icon Injector.
Runs right before `streamlit run app.py` on Railway to inject the Web App Manifest
(with `crossorigin="use-credentials"` for Cloudflare Access compatibility) and
full-bleed Obsidian + Seared Copper icons into Streamlit's `index.html`.
"""

import os
import re
import shutil
import sys

PWA_START = "<!-- PLATESIGMA_PWA_START -->"
PWA_END = "<!-- PLATESIGMA_PWA_END -->"

PWA_HEAD_BLOCK = f"""{PWA_START}
    <link rel="manifest" href="/app/static/manifest.json" crossorigin="use-credentials" />
    <meta name="theme-color" content="#0F1115" />
    <meta name="mobile-web-app-capable" content="yes" />
    <meta name="apple-mobile-web-app-capable" content="yes" />
    <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent" />
    <meta name="apple-mobile-web-app-title" content="PlateSigma" />
    <link rel="apple-touch-icon" sizes="180x180" href="/app/static/apple-touch-icon.png" />
    <link rel="icon" type="image/png" sizes="192x192" href="/app/static/pwa-icon-192.png" />
    <link rel="icon" type="image/png" sizes="512x512" href="/app/static/pwa-icon-512.png" />
    {PWA_END}"""


def patch_index_html_content(html_text: str) -> str:
    """Idempotently injects PlateSigma™ PWA tags and app title into Streamlit's index.html."""
    cleaned = re.sub(
        rf"\s*{re.escape(PWA_START)}[\s\S]*?{re.escape(PWA_END)}\s*",
        "",
        html_text,
        flags=re.MULTILINE,
    )
    cleaned = re.sub(
        r"<title>\s*Streamlit\s*</title>",
        "<title>PlateSigma™</title>",
        cleaned,
        count=1,
        flags=re.IGNORECASE,
    )
    if "</head>" in cleaned:
        return cleaned.replace("</head>", f"{PWA_HEAD_BLOCK}\n  </head>", 1)
    return cleaned + "\n" + PWA_HEAD_BLOCK


def apply_streamlit_pwa_patch(st_static_dir: str = "", app_static_dir: str = "") -> bool:
    """Patches Streamlit's installed index.html & fallback favicon cleanly."""
    if not st_static_dir:
        try:
            import streamlit
            st_static_dir = os.path.join(os.path.dirname(streamlit.__file__), "static")
        except Exception as exc:
            print(f"[PlateSigma PWA] Skipping patch (streamlit not importable): {exc}")
            return False

    index_path = os.path.join(st_static_dir, "index.html")
    if not os.path.exists(index_path):
        print(f"[PlateSigma PWA] index.html not found at {index_path}; skipping.")
        return False

    try:
        with open(index_path, "r", encoding="utf-8") as f:
            orig = f.read()
        updated = patch_index_html_content(orig)
        if updated != orig:
            with open(index_path, "w", encoding="utf-8") as f:
                f.write(updated)
            print(f"[PlateSigma PWA] Injected PWA manifest & icons into {index_path}")
        else:
            print(f"[PlateSigma PWA] PWA tags already present in {index_path}")

        src_dir = app_static_dir or os.path.join(os.path.dirname(os.path.abspath(__file__)), "static")
        src_fav = os.path.join(src_dir, "pwa-icon-192.png")
        dst_fav = os.path.join(st_static_dir, "favicon.png")
        if os.path.exists(src_fav):
            shutil.copyfile(src_fav, dst_fav)
            print(f"[PlateSigma PWA] Updated fallback favicon at {dst_fav}")
        return True
    except Exception as exc:
        print(f"[PlateSigma PWA] Non-fatal patch warning: {exc}", file=sys.stderr)
        return False


if __name__ == "__main__":
    apply_streamlit_pwa_patch()
