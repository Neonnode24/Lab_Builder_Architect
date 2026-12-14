# Lab Builder Architect

A Python CLI that fills bracket placeholders in Word (`.docx`) templates with images, optional code/SQL blocks, comments, and text responses driven by a config file.

This repository is a **portfolio-safe** edition: synthetic demo assets only. It does not include private academic materials, assignment prompts, institutional branding, or personal submission files.

> This project was developed as a reusable technical tool for structured document workflows. The repository contains synthetic examples and generalized documentation only.

## What it does

1. Finds every `[...]` placeholder in **body paragraphs** of a template.
2. Classifies screenshot slots vs text slots from the placeholder wording.
3. Auto-matches numbered image files via a glob (natural sort).
4. Inserts images, optional SQL/code above shots, and italic **Comment:** lines.
5. Supports `--preview` (placement plan, no write) and `--inspect` (list placeholders).

Matching rules, leftover-image behavior, and pitfalls: [`docs/placeholder-matching.md`](docs/placeholder-matching.md).

## Setup

Python **3.10+** (the CLI uses `list[…]` / `str | None` annotations). Dependency: `python-docx>=1.1.0`.

```bash
cd Lab_Builder_Architect
python3 -m venv .venv
# macOS / Linux:
source .venv/bin/activate
# Windows:
# .venv\Scripts\activate
pip install -r requirements.txt
```

## Generate synthetic demo assets

```bash
python examples/make_demo_assets.py
```

Rewrites `examples/templates/demo_template.docx` and two solid-color PNGs under `examples/screenshots/`. Safe to re-run; files are synthetic.

## Preview and build

```bash
python build_lab.py configs/example_config.py --preview
python build_lab.py configs/example_config.py
```

Output lands in `output/demo_filled.docx` (`output/` is gitignored except `.gitkeep`).

## CLI

| Invocation | Effect |
| --- | --- |
| `build_lab.py CONFIG.py` | Fill the template and write `output_path` |
| `build_lab.py CONFIG.py --preview` | Print placement plan; **do not** write |
| `build_lab.py --inspect TEMPLATE.docx` | List placeholders and nearby step text; no config |

Config path is required unless you use `--inspect`.

## Inspect any template

```bash
python build_lab.py --inspect examples/templates/demo_template.docx
```

Demo template (after `make_demo_assets.py`): two screenshot slots, one text slot.

## Config shape

Copy `configs/example_config.py` and set a `CONFIG` **dict** (the loader rejects anything else):

| Key | Purpose |
| --- | --- |
| `template_path` / `output_path` | Input and output `.docx` |
| `title` | Optional title rewrite (first Heading, or a paragraph containing `Template`) |
| `screenshot_dir` + `screenshot_glob` | Auto image matching (`.png` `.jpg` `.jpeg` `.webp`) |
| `image_width_inches` | Default width (example: `4.35`) |
| `comments` | One per screenshot placeholder (document order) |
| `sql_blocks` | Optional SQL/code paragraph above each shot |
| `text_responses` | Non-screenshot `[...]` slots in order |
| `replacements` | Optional explicit list (see below) |

### Explicit `replacements`

Each item may include:

| Field | Notes |
| --- | --- |
| `type` | `screenshot` (default), `text`, or `code` (monospace) |
| `match` | Placeholder **index** (`0` = first slot) or a **substring** of the placeholder text |
| `image` / `image_path` | File path, or `"auto"` to take the next globbed image |
| `image_paths` | Several files on one slot |
| `width_inches` | Override default width |
| `comment` / `sql` / `text` | Slot content; empty comment/sql fall back to the convenience lists |

If `match` is omitted, items are consumed in list order, but only when `type` matches the slot kind.

## Constraints

- Placeholders in tables, headers, footers, and text boxes are **not** filled.
- `--preview` never writes; missing images are warnings, exit `0` if the template exists.
- Build still saves `output_path` if some screenshots are missing, then exits `1`.
- Empty `text` / `code` slots log `[WARN]` and leave the original `[...]` in place.
- Keep real coursework, credentials, and personal screenshots **out** of this repository (`private/` is gitignored).

## Troubleshooting

| Problem | What to do |
| --- | --- |
| Template not found | Check `template_path` (or the `--inspect` argument) |
| No placeholders listed | Put `[brackets]` in a **body paragraph**, not a table cell |
| Images assigned to the wrong slot | `python build_lab.py CONFIG.py --preview`, then set `match` or fix wording |
| Last screenshot ate leftover files | Expected when the last (or plural `screenshots`) slot still has unused glob matches |
| `ModuleNotFoundError: docx` | Activate the venv and `pip install -r requirements.txt` |

More detail: [`docs/placeholder-matching.md`](docs/placeholder-matching.md).

## Stack

- Python 3.10+
- `python-docx`

## Privacy

- No credentials, personal data, or private creative content.
- Demo images are solid-color placeholders.
- Keep private working copies (real templates, screenshots, submissions) outside this repository.

## License

Add a license of your choice before publishing (MIT recommended for small tooling).
