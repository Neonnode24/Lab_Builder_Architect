# Lab Builder Architect

A Python CLI that fills bracket placeholders in Word (`.docx`) templates with images, optional code/SQL blocks, comments, and text responses driven by a config file.

This repository is a **portfolio-safe** edition: synthetic demo assets only. It does not include private academic materials, assignment prompts, institutional branding, or personal submission files.

> This project was developed as a reusable technical tool for structured document workflows. The repository contains synthetic examples and generalized documentation only.

## What it does

1. Finds every `[...]` placeholder in a template.
2. Classifies screenshot slots vs text slots.
3. Auto-matches numbered image files via a glob (natural sort).
4. Inserts images, optional SQL/code above shots, and italic **Comment:** lines.
5. Supports `--preview` (placement plan, no write) and `--inspect` (list placeholders).

## Setup

Python 3.10+ and `python-docx` (`pip install -r requirements.txt`).

```bash
cd Lab_Builder_Architect
python -m venv .venv
```

Activate the venv, then install:

```bash
# macOS / Linux
source .venv/bin/activate
# Windows
.venv\Scripts\activate

pip install -r requirements.txt
```

## Generate synthetic demo assets

```bash
python examples/make_demo_assets.py
```

## Preview and build

```bash
python build_lab.py configs/example_config.py --preview
python build_lab.py configs/example_config.py
```

Output lands in `output/demo_filled.docx`.

## Inspect any template

```bash
python build_lab.py --inspect examples/templates/demo_template.docx
```

## Config shape

Copy `configs/example_config.py` and set a `CONFIG` dict:

| Key | Purpose |
| --- | --- |
| `template_path` / `output_path` | Input and output `.docx` |
| `title` | Optional title rewrite (first Heading-style paragraph, or one containing `Template`) |
| `screenshot_dir` + `screenshot_glob` | Auto image matching (natural sort) |
| `image_width_inches` | Inserted image width. Default `4.35` |
| `comments` | One comment per screenshot placeholder, in document order |
| `sql_blocks` | Optional SQL/code inserted **above** each screenshot |
| `text_responses` | Fills non-screenshot `[...]` slots in document order |
| `replacements` | Optional explicit list; see below |

`--inspect` does not load a config. `--preview` and a real build both require a config path.

## How placeholders are classified

`build_lab.py` walks **body paragraphs only** (not tables, headers, or footers). A paragraph is a slot if it contains `[...]`. Classification uses the first bracketed span:

- **screenshot** if the span matches (case-insensitive): `insert … screenshot(s)`, `screenshot and brief/your response`, `response and screenshot`, or `screenshot of`
- **text** otherwise

Matched image files are `.png`, `.jpg`, `.jpeg`, and `.webp` under `screenshot_dir` that match `screenshot_glob`, sorted with a natural numeric key (`Screenshot_2` before `Screenshot_10`).

Leftover images after 1:1 assignment go to the **last** screenshot slot, or to a slot whose placeholder text contains `screenshots` (plural). `--preview` warns about unused files and missing images; a real build **exits 1** if a screenshot slot has no readable file. Empty text/code slots warn and are left blank; the `.docx` is still written.

## Explicit `replacements`

Use this when order-based `comments` / `sql_blocks` / `text_responses` is not enough. Each item may include:

| Field | Meaning |
| --- | --- |
| `type` | `screenshot`, `text`, or `code` (`code` is monospace Courier New) |
| `match` | Placeholder **index** (`0`-based among `[...]` slots) or a **substring** of the placeholder text (case-insensitive) |
| `comment` / `sql` | Screenshot extras |
| `text` | Text or code body |
| `image` / `image_path` | Explicit file. Omit or set `"auto"` to consume the glob |
| `image_paths` | Several images for one slot |
| `width_inches` | Override `image_width_inches` for this slot |

Matched replacements are taken first. Remaining slots fall back to glob order plus `comments` / `sql_blocks` / `text_responses`.

```python
"replacements": [
    {"type": "screenshot", "match": "first query", "comment": "First result."},
    {"type": "code", "match": 2, "text": "SELECT 1;"},
]
```

## Troubleshooting

| Symptom | Likely cause |
| --- | --- |
| `Cannot load config` / `must define a CONFIG dict` | Config path is wrong, or the module has no `CONFIG` dict |
| `Template not found` | `template_path` (or `--inspect` argument) does not exist |
| `[WARN] Could not find a title paragraph` | First non-empty paragraph is neither a Heading style nor text containing `Template` |
| Screenshot slot `[ERROR] … needs image` | Glob missed the file (pattern, suffix, or directory). Preview first |
| Placeholder in a table/header ignored | Only `document.paragraphs` are scanned |
| Images stacked on the last shot | Extra glob matches; the last (or plural `screenshots`) slot absorbs leftovers |
| `--inspect` asks for a config | Pass `--inspect TEMPLATE`; the positional config argument is not used |

Exit codes: `--preview` and `--inspect` return `0` unless the template is missing. A build returns `1` when any screenshot slot is missing an image.

## Stack

- Python 3.10+
- `python-docx`

## Privacy

- No credentials, personal data, or private creative content.
- Demo images are solid-color placeholders.
- Keep private working copies (real templates, screenshots, submissions) outside this repository.

## License

Add a license of your choice before publishing (MIT recommended for small tooling).
