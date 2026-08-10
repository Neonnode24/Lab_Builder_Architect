#!/usr/bin/env python3
"""
Lab Builder Architect

Assembles a finished .docx from a Word template, screenshots, and a config
file. Screenshots can be listed explicitly or auto-matched by filename glob
(e.g. Screenshot_demo_1.png) to [Insert screenshot...] placeholders in
document order.
"""

from __future__ import annotations

import argparse
import importlib.util
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Inches, Pt
from docx.text.paragraph import Paragraph

PLACEHOLDER_RE = re.compile(r"\[[^\]]+\]")
SCREENSHOT_HINT_RE = re.compile(
    r"insert\s+(?:a\s+|an\s+|your\s+)?screenshots?"
    r"|screenshot\s+and\s+(?:brief|your\s+response)"
    r"|response\s+and\s+screenshot"
    r"|screenshot\s+of",
    re.IGNORECASE,
)
NATURAL_NUM_RE = re.compile(r"(\d+)")


@dataclass
class Replacement:
    type: str  # screenshot | text | code
    comment: str = ""
    text: str = ""
    sql: str = ""
    image_path: Path | None = None
    image_paths: list[Path] = field(default_factory=list)
    width_inches: float | None = None
    match: str | int | None = None  # placeholder substring, index, or None (order)

    def all_images(self) -> list[Path]:
        if self.image_paths:
            return list(self.image_paths)
        if self.image_path is not None:
            return [self.image_path]
        return []


@dataclass
class BuildConfig:
    template_path: Path
    output_path: Path
    title: str | None = None
    screenshot_dir: Path | None = None
    screenshot_glob: str | None = None
    image_width_inches: float = 4.35
    replacements: list[Replacement] = field(default_factory=list)
    # Convenience: comments/sql aligned to screenshot placeholders in order
    comments: list[str] = field(default_factory=list)
    sql_blocks: list[str | None] = field(default_factory=list)
    text_responses: list[str] = field(default_factory=list)


@dataclass
class Placeholder:
    index: int  # position among placeholders
    paragraph_index: int
    paragraph: Paragraph
    text: str
    kind: str  # screenshot | text


def clear_paragraph(paragraph: Paragraph) -> None:
    for run in list(paragraph.runs):
        paragraph._p.remove(run._r)


def insert_paragraph_after(paragraph: Paragraph, text: str = "") -> Paragraph:
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        new_para.add_run(text)
    return new_para


def insert_paragraph_before(paragraph: Paragraph, text: str = "") -> Paragraph:
    new_p = OxmlElement("w:p")
    paragraph._p.addprevious(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        new_para.add_run(text)
    return new_para


def natural_sort_key(path: Path) -> list[Any]:
    parts = NATURAL_NUM_RE.split(path.name)
    key: list[Any] = []
    for part in parts:
        if part.isdigit():
            key.append(int(part))
        else:
            key.append(part.lower())
    return key


def classify_placeholder(text: str) -> str:
    if SCREENSHOT_HINT_RE.search(text):
        return "screenshot"
    return "text"


def find_placeholders(doc: Document) -> list[Placeholder]:
    found: list[Placeholder] = []
    for para_i, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        if not PLACEHOLDER_RE.search(text):
            continue
        # Prefer the bracketed span itself when classifying
        brackets = PLACEHOLDER_RE.findall(text)
        kind_source = brackets[0] if brackets else text
        found.append(
            Placeholder(
                index=len(found),
                paragraph_index=para_i,
                paragraph=paragraph,
                text=text,
                kind=classify_placeholder(kind_source),
            )
        )
    return found


def discover_screenshots(directory: Path, pattern: str) -> list[Path]:
    matches = sorted(directory.glob(pattern), key=natural_sort_key)
    return [p for p in matches if p.is_file() and p.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp"}]


def load_config(path: Path) -> BuildConfig:
    spec = importlib.util.spec_from_file_location("week_config", path)
    if spec is None or spec.loader is None:
        raise SystemExit(f"Cannot load config: {path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    raw = getattr(module, "CONFIG", None)
    if not isinstance(raw, dict):
        raise SystemExit(f"{path} must define a CONFIG dict")

    replacements: list[Replacement] = []
    for item in raw.get("replacements", []):
        image = item.get("image_path") or item.get("image")
        raw_paths = item.get("image_paths") or []
        image_paths = [Path(p) for p in raw_paths]
        replacements.append(
            Replacement(
                type=item.get("type", "screenshot"),
                comment=item.get("comment", ""),
                text=item.get("text", ""),
                sql=item.get("sql", ""),
                image_path=Path(image) if image and image != "auto" else None,
                image_paths=image_paths,
                width_inches=item.get("width_inches"),
                match=item.get("match"),
            )
        )

    screenshot_dir = raw.get("screenshot_dir")
    return BuildConfig(
        template_path=Path(raw["template_path"]),
        output_path=Path(raw["output_path"]),
        title=raw.get("title"),
        screenshot_dir=Path(screenshot_dir) if screenshot_dir else None,
        screenshot_glob=raw.get("screenshot_glob"),
        image_width_inches=float(raw.get("image_width_inches", 4.35)),
        replacements=replacements,
        comments=list(raw.get("comments", [])),
        sql_blocks=list(raw.get("sql_blocks", [])),
        text_responses=list(raw.get("text_responses", [])),
    )


def update_title(doc: Document, title: str) -> bool:
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue
        # First non-empty heading-like paragraph, or anything containing "Template"
        style_name = paragraph.style.name if paragraph.style else ""
        if "Template" in text or style_name.startswith("Heading"):
            clear_paragraph(paragraph)
            run = paragraph.add_run(title)
            run.bold = True
            if "Heading 1" in style_name or paragraph == doc.paragraphs[0]:
                run.font.size = Pt(16)
            return True
    return False


def add_comment(paragraph: Paragraph, text: str) -> None:
    clear_paragraph(paragraph)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(8)
    prefix = paragraph.add_run("Comment: ")
    prefix.bold = True
    prefix.font.size = Pt(9)
    body = paragraph.add_run(text)
    body.italic = True
    body.font.size = Pt(9)


def add_sql_block(paragraph: Paragraph, sql: str) -> None:
    clear_paragraph(paragraph)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(4)
    label = paragraph.add_run("SQL commands:\n")
    label.bold = True
    label.font.size = Pt(11)
    code = paragraph.add_run(sql.strip())
    code.font.name = "Courier New"
    code.font.size = Pt(10)


def add_text_response(paragraph: Paragraph, text: str, monospace: bool = False) -> None:
    clear_paragraph(paragraph)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(8)
    run = paragraph.add_run(text.strip())
    run.font.size = Pt(11)
    if monospace:
        run.font.name = "Courier New"


def fill_screenshot(
    placeholder: Placeholder,
    image_paths: list[Path],
    comment: str,
    sql: str,
    width_inches: float,
) -> None:
    paragraph = placeholder.paragraph

    if sql.strip():
        sql_para = insert_paragraph_before(paragraph)
        add_sql_block(sql_para, sql)

    if not image_paths:
        return

    # First image replaces the placeholder paragraph; extras go after it.
    clear_paragraph(paragraph)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(6)
    paragraph.paragraph_format.space_after = Pt(2)
    run = paragraph.add_run()
    run.add_picture(str(image_paths[0]), width=Inches(width_inches))

    last_para = paragraph
    for extra in image_paths[1:]:
        extra_para = insert_paragraph_after(last_para)
        extra_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        extra_para.paragraph_format.space_before = Pt(6)
        extra_para.paragraph_format.space_after = Pt(2)
        extra_run = extra_para.add_run()
        extra_run.add_picture(str(extra), width=Inches(width_inches))
        last_para = extra_para

    if comment.strip():
        comment_para = insert_paragraph_after(last_para)
        add_comment(comment_para, comment)
        spacer = insert_paragraph_after(comment_para)
        spacer.paragraph_format.space_after = Pt(4)


def assign_replacements(
    placeholders: list[Placeholder],
    config: BuildConfig,
    screenshots: list[Path],
) -> list[tuple[Placeholder, Replacement]]:
    """Pair each placeholder with a replacement using order + optional match keys."""
    pairs: list[tuple[Placeholder, Replacement]] = []

    explicit = list(config.replacements)
    shot_i = 0
    comment_i = 0
    sql_i = 0
    response_i = 0
    screenshot_ph_count = sum(1 for p in placeholders if p.kind == "screenshot")
    screenshot_ph_seen = 0

    for ph in placeholders:
        chosen: Replacement | None = None

        for idx, rep in enumerate(explicit):
            if rep.match is None:
                continue
            if isinstance(rep.match, int) and rep.match == ph.index:
                chosen = explicit.pop(idx)
                break
            if isinstance(rep.match, str) and rep.match.lower() in ph.text.lower():
                chosen = explicit.pop(idx)
                break

        if chosen is None:
            for idx, rep in enumerate(explicit):
                if rep.match is not None:
                    continue
                if rep.type == "screenshot" and ph.kind != "screenshot":
                    continue
                if rep.type in {"text", "code"} and ph.kind == "screenshot":
                    continue
                chosen = explicit.pop(idx)
                break

        if chosen is None:
            if ph.kind == "screenshot":
                screenshot_ph_seen += 1
                is_last_shot = screenshot_ph_seen == screenshot_ph_count
                plural = "screenshots" in ph.text.lower()
                remaining_after_one = len(screenshots) - shot_i - 1
                take = 1
                if shot_i < len(screenshots):
                    if (plural or is_last_shot) and remaining_after_one > 0:
                        # Give leftover images to the last / plural screenshot slot
                        take = len(screenshots) - shot_i
                images = screenshots[shot_i : shot_i + take]
                shot_i += take

                comment = (
                    config.comments[comment_i]
                    if comment_i < len(config.comments)
                    else ""
                )
                sql = ""
                if sql_i < len(config.sql_blocks) and config.sql_blocks[sql_i]:
                    sql = str(config.sql_blocks[sql_i])
                chosen = Replacement(
                    type="screenshot",
                    image_paths=images,
                    comment=comment,
                    sql=sql,
                )
                comment_i += 1
                sql_i += 1
            else:
                text = (
                    config.text_responses[response_i]
                    if response_i < len(config.text_responses)
                    else ""
                )
                chosen = Replacement(type="text", text=text)
                response_i += 1
        else:
            if chosen.type == "screenshot":
                screenshot_ph_seen += 1
                if not chosen.all_images() and shot_i < len(screenshots):
                    is_last_shot = screenshot_ph_seen == screenshot_ph_count
                    plural = "screenshots" in ph.text.lower()
                    remaining_after_one = len(screenshots) - shot_i - 1
                    take = 1
                    if (plural or is_last_shot) and remaining_after_one > 0:
                        take = len(screenshots) - shot_i
                    chosen.image_paths = screenshots[shot_i : shot_i + take]
                    shot_i += take
                if not chosen.comment and comment_i < len(config.comments):
                    chosen.comment = config.comments[comment_i]
                    comment_i += 1
                if not chosen.sql and sql_i < len(config.sql_blocks) and config.sql_blocks[sql_i]:
                    chosen.sql = str(config.sql_blocks[sql_i])
                    sql_i += 1
                elif chosen.sql:
                    sql_i += 1
            elif chosen.type in {"text", "code"}:
                if not chosen.text and response_i < len(config.text_responses):
                    chosen.text = config.text_responses[response_i]
                    response_i += 1

        pairs.append((ph, chosen))

    return pairs


def preview(config: BuildConfig) -> int:
    if not config.template_path.exists():
        print(f"[ERROR] Template not found: {config.template_path}")
        return 1

    doc = Document(config.template_path)
    placeholders = find_placeholders(doc)
    screenshots: list[Path] = []
    if config.screenshot_dir and config.screenshot_glob:
        screenshots = discover_screenshots(config.screenshot_dir, config.screenshot_glob)

    print(f"Template: {config.template_path}")
    print(f"Found {len(placeholders)} placeholder(s)\n")

    shot_placeholders = [p for p in placeholders if p.kind == "screenshot"]
    text_placeholders = [p for p in placeholders if p.kind == "text"]

    print(f"Screenshot placeholders: {len(shot_placeholders)}")
    print(f"Text placeholders:       {len(text_placeholders)}")
    if screenshots:
        print(f"Matched PNG/JPG files:   {len(screenshots)} via '{config.screenshot_glob}'")
        for s in screenshots:
            print(f"  - {s.name}")
    else:
        print("Matched PNG/JPG files:   0 (set screenshot_dir + screenshot_glob)")

    print("\nPlacement plan:")
    pairs = assign_replacements(placeholders, config, screenshots)
    for ph, rep in pairs:
        if rep.type == "screenshot":
            images = rep.all_images()
            img = ", ".join(p.name for p in images) if images else "(missing image)"
            comment_preview = (rep.comment[:60] + "…") if len(rep.comment) > 60 else rep.comment
            sql_flag = " +SQL" if rep.sql.strip() else ""
            print(
                f"  [{ph.index}] para {ph.paragraph_index} SCREENSHOT -> {img}{sql_flag}"
            )
            if comment_preview:
                print(f"       comment: {comment_preview}")
            print(f"       placeholder: {ph.text[:90]}")
        else:
            text_preview = (rep.text[:60] + "…") if len(rep.text) > 60 else rep.text or "(empty)"
            print(f"  [{ph.index}] para {ph.paragraph_index} TEXT -> {text_preview}")
            print(f"       placeholder: {ph.text[:90]}")

    used_names = {
        img.resolve()
        for _, r in pairs
        for img in r.all_images()
    }
    unused_files = [s for s in screenshots if s.resolve() not in used_names]
    if unused_files:
        print(f"\n[WARN] {len(unused_files)} screenshot(s) not used:")
        for s in unused_files:
            print(f"  - {s.name}")

    missing = [
        (ph, rep)
        for ph, rep in pairs
        if rep.type == "screenshot"
        and (not rep.all_images() or any(not p.exists() for p in rep.all_images()))
    ]
    if missing:
        print(f"\n[WARN] {len(missing)} screenshot placeholder(s) missing an image file")

    return 0


def build(config: BuildConfig) -> int:
    if not config.template_path.exists():
        print(f"[ERROR] Template not found: {config.template_path}")
        return 1

    doc = Document(config.template_path)
    placeholders = find_placeholders(doc)

    screenshots: list[Path] = []
    if config.screenshot_dir and config.screenshot_glob:
        screenshots = discover_screenshots(config.screenshot_dir, config.screenshot_glob)
        print(f"[INFO] Auto-matched {len(screenshots)} image(s) with '{config.screenshot_glob}'")

    print(f"[INFO] Found {len(placeholders)} placeholder(s) in template")

    if config.title:
        if update_title(doc, config.title):
            print(f"[INFO] Title set to: {config.title}")
        else:
            print("[WARN] Could not find a title paragraph to update")

    pairs = assign_replacements(placeholders, config, screenshots)

    # Process in reverse paragraph order so insertions don't invalidate earlier refs
    pairs_sorted = sorted(pairs, key=lambda pr: pr[0].paragraph_index, reverse=True)

    errors = 0
    for ph, rep in pairs_sorted:
        if rep.type == "screenshot":
            images = rep.all_images()
            if not images or any(not p.exists() for p in images):
                print(
                    f"[ERROR] Placeholder [{ph.index}] needs image but none found "
                    f"(placeholder: {ph.text[:70]})"
                )
                errors += 1
                continue
            width = rep.width_inches or config.image_width_inches
            fill_screenshot(ph, images, rep.comment, rep.sql, width)
            names = ", ".join(p.name for p in images)
            print(f"[OK] [{ph.index}] screenshot <- {names}")
        elif rep.type == "code":
            if not rep.text.strip():
                print(f"[WARN] [{ph.index}] code placeholder left empty")
                continue
            add_text_response(ph.paragraph, rep.text, monospace=True)
            print(f"[OK] [{ph.index}] code filled")
        else:
            if not rep.text.strip():
                print(f"[WARN] [{ph.index}] text placeholder left empty: {ph.text[:70]}")
                continue
            add_text_response(ph.paragraph, rep.text, monospace=False)
            print(f"[OK] [{ph.index}] text filled")

    config.output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(config.output_path)
    print(f"\n[DONE] Wrote {config.output_path}")
    return 1 if errors else 0


def inspect_template(template_path: Path) -> int:
    if not template_path.exists():
        print(f"[ERROR] Template not found: {template_path}")
        return 1
    doc = Document(template_path)
    placeholders = find_placeholders(doc)
    print(f"Template: {template_path}")
    print(f"Paragraphs: {len(doc.paragraphs)}")
    print(f"Placeholders: {len(placeholders)}\n")
    for ph in placeholders:
        print(f"[{ph.index}] para {ph.paragraph_index} ({ph.kind})")
        print(f"    {ph.text}")
        # Show nearby step context
        for back in range(ph.paragraph_index - 1, max(-1, ph.paragraph_index - 6), -1):
            nearby = doc.paragraphs[back].text.strip()
            if nearby and not PLACEHOLDER_RE.search(nearby):
                print(f"    context: {nearby[:100]}")
                break
        print()
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Build a Word document from a template + screenshots + config."
    )
    parser.add_argument(
        "config",
        nargs="?",
        help="Path to a week config .py file that defines CONFIG",
    )
    parser.add_argument(
        "--preview",
        action="store_true",
        help="Show placeholder/image placement plan without writing a document",
    )
    parser.add_argument(
        "--inspect",
        metavar="TEMPLATE",
        help="List placeholders in a template and exit",
    )
    args = parser.parse_args(argv)

    if args.inspect:
        return inspect_template(Path(args.inspect))

    if not args.config:
        parser.error("config path is required unless using --inspect")

    config = load_config(Path(args.config))
    if args.preview:
        return preview(config)
    return build(config)


if __name__ == "__main__":
    sys.exit(main())
