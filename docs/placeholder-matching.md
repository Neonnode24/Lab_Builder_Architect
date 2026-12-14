# Placeholder matching

How `build_lab.py` finds `[...]` slots, decides screenshot vs text, and pairs them with images and config values. Verified against the current CLI; do not assume table cells, headers, or text boxes are scanned.

## Pipeline

```
load CONFIG dict from a .py file
  → open template.docx
  → walk document paragraphs
  → keep paragraphs that contain `[...]`
  → classify each as screenshot | text
  → glob + natural-sort images (optional)
  → assign replacements (match keys, then order)
  → --preview prints the plan and exits
  → build fills paragraphs in reverse order, then saves
```

`--inspect TEMPLATE` stops after classification. It does not load a config.

## What counts as a placeholder

A paragraph is a slot when `PLACEHOLDER_RE` (`\[[^\]]+\]`) matches its stripped text. Classification uses the **first** bracketed span in that paragraph, not the surrounding sentence.

Only `Document.paragraphs` are scanned. Placeholders in tables, headers, footers, text boxes, and comments are ignored.

## Screenshot vs text

A slot is a **screenshot** if its first `[...]` matches (case-insensitive):

- `insert` + optional `a` / `an` / `your` + `screenshot(s)`
- `screenshot and brief` or `screenshot and your response`
- `response and screenshot`
- `screenshot of`

Everything else is **text**. Example: `[Write a brief explanation…]` is text. `[Insert screenshot showing the first query result]` is a screenshot.

## Image discovery

When both `screenshot_dir` and `screenshot_glob` are set, files matching the glob are kept if they exist and the suffix is `.png`, `.jpg`, `.jpeg`, or `.webp`. Sort is natural: `Screenshot_demo_2.png` comes before `Screenshot_demo_10.png`.

`image_path: "auto"` in an explicit replacement is treated as missing; glob fill-in still applies.

## Assignment order

For each placeholder, `assign_replacements` picks one `Replacement`:

1. **Keyed match.** An explicit `replacements` item whose `match` is:
   - an `int` equal to the placeholder index (`0` is the first slot in document order), or
   - a string contained in the placeholder paragraph (case-insensitive).
2. **Type-compatible leftover.** Next explicit item with `match` unset whose `type` is compatible (`screenshot` only for screenshot slots; `text` / `code` only for text slots).
3. **Convenience lists.** If nothing explicit remains:
   - screenshot slots take the next globbed image(s), then `comments[i]` and `sql_blocks[i]`
   - text slots take the next `text_responses[i]` (empty string if the list is short)

Explicit items are consumed when chosen. A keyed match on a later slot will not reuse an earlier consumed item.

## Extra images on one slot

A screenshot slot takes **one** image unless:

- the placeholder text contains `screenshots` (plural), or
- it is the **last** screenshot slot in the document

and images remain after taking the first. Then the slot receives every remaining globbed file.

`--preview` warns if globbed files are still unused after assignment.

## How fills are written

Build processes pairs in **reverse paragraph order** so inserted SQL / extra images / comments do not shift earlier paragraph indexes.

| Type | Behavior |
| --- | --- |
| `screenshot` | Optional SQL paragraph *before* the slot (`SQL commands:` + Courier New). First image replaces the slot (centered). Extra images after it. Optional italic `Comment:` after the last image. Missing files: `[ERROR]`, slot left unfilled. |
| `text` | Replaces the paragraph. Empty: `[WARN]`, original placeholder kept. |
| `code` | Same as text, Courier New. Empty: `[WARN]`, original kept. |

Default image width is `image_width_inches` (4.35) unless the replacement sets `width_inches`.

## Title rewrite

If `title` is set, the first non-empty paragraph that is a Heading style **or** whose text contains `Template` is replaced. Heading 1 (or the first paragraph) is bold 16pt. If no such paragraph exists, build prints `[WARN] Could not find a title paragraph to update` and continues.

## Constraints

- Config path must be a Python file that defines a `CONFIG` **dict**. Any other object exits with `must define a CONFIG dict`.
- A config path is required unless you pass `--inspect`.
- `--preview` never writes `output_path`. Missing images are `[WARN]` only; exit status is 0 if the template exists.
- Build still **saves** `output_path` after screenshot errors; exit status is 1 if any screenshot slot lacked a file.
- SQL / comments / extra images are new paragraphs; they are not written into the original placeholder run.

## Pitfalls

| Symptom | Likely cause |
| --- | --- |
| `--inspect` shows fewer slots than you see in Word | Slot is in a table, header, footer, or text box |
| Image lands on a written-answer slot | Placeholder text matches the screenshot hint regex |
| Screenshot slot stays a `[Insert…]` line | Glob found nothing, or `type` / `match` pointed at the wrong slot. Run `--preview` |
| Two shots stacked on the last screenshot slot | Last (or plural) screenshot slot absorbs leftovers |
| Title did not change | No Heading / `Template` paragraph at the start of the body |
| `python: command not found` | Use `python3` (3.10+) and a venv |
| Import error for `docx` | `pip install -r requirements.txt` (`python-docx>=1.1.0`) |

Private templates and screenshots belong outside this repo (`private/` is gitignored). Point `template_path` and `screenshot_dir` at those local paths in a copied config.
