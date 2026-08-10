"""
Example config for Lab Builder Architect.

Uses only synthetic demo assets under examples/.
Copy this file and point paths at your own template and images.
"""

from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"

CONFIG = {
    "template_path": EXAMPLES / "templates" / "demo_template.docx",
    "output_path": ROOT / "output" / "demo_filled.docx",
    "title": "Demo Lab Report — Synthetic Data",
    "screenshot_dir": EXAMPLES / "screenshots",
    "screenshot_glob": "Screenshot_demo_*.png",
    "image_width_inches": 4.35,
    "comments": [
        "Synthetic comment for screenshot slot 1: shows the first result.",
        "Synthetic comment for screenshot slot 2: shows the follow-up check.",
    ],
    "sql_blocks": [
        "SELECT id, status FROM demo_orders LIMIT 5;",
        "SELECT COUNT(*) AS open_count FROM demo_orders WHERE status = 'OPEN';",
    ],
    "text_responses": [
        "This is a synthetic written response for a text placeholder.",
    ],
}
