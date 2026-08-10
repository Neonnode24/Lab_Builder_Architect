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

```bash
cd Lab_Builder_Architect
python -m venv .venv
# Windows:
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

Copy `configs/example_config.py` and set:

| Key | Purpose |
| --- | --- |
| `template_path` / `output_path` | Input and output `.docx` |
| `title` | Optional title rewrite |
| `screenshot_dir` + `screenshot_glob` | Auto image matching |
| `comments` | One per screenshot placeholder (order) |
| `sql_blocks` | Optional SQL/code above each shot |
| `text_responses` | Non-screenshot `[...]` slots |

## Stack

- Python 3.10+
- `python-docx`

## Privacy

- No credentials, personal data, or private creative content.
- Demo images are solid-color placeholders.
- Keep private working copies (real templates, screenshots, submissions) outside this repository.

## License

Add a license of your choice before publishing (MIT recommended for small tooling).
