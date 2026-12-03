from __future__ import annotations

import argparse
import sys
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from pptx import Presentation

EMU_PER_POINT = 12700
MIN_FONT_PT = 14.0


@dataclass
class Issue:
    severity: str
    slide: int
    shape: str
    kind: str
    message: str

    def format(self) -> str:
        return f"{self.severity.upper():7} slide={self.slide:02d} shape={self.shape!r} {self.kind}: {self.message}"


def _selected_slides(value: str | None, count: int) -> set[int]:
    if not value:
        return set(range(1, count + 1))
    selected: set[int] = set()
    for part in value.split(","):
        part = part.strip()
        if not part:
            continue
        try:
            if "-" in part:
                start_text, end_text = part.split("-", 1)
                start, end = int(start_text), int(end_text)
            else:
                start = end = int(part)
        except ValueError as error:
            raise ValueError(f"Invalid --slides value: {value!r}") from error
        if start < 1 or end < start or end > count:
            raise ValueError(f"Slide range {part!r} is outside 1–{count}")
        selected.update(range(start, end + 1))
    if not selected:
        raise ValueError("--slides did not select any slides")
    return selected


def _font_size(paragraph) -> float:
    sizes = [run.font.size.pt for run in paragraph.runs if run.font.size is not None]
    return max(sizes) if sizes else 18.0


def _character_width(character: str, size: float) -> float:
    if character == "\t":
        return size * 2.0
    if character.isspace():
        return size * 0.32
    if unicodedata.east_asian_width(character) in {"W", "F"}:
        return size
    if character.isdigit():
        return size * 0.56
    if character.isupper():
        return size * 0.64
    if character.islower():
        return size * 0.53
    return size * 0.38


def _wrapped_lines(text: str, size: float, available_width: float) -> int:
    lines = 0
    for explicit_line in text.splitlines() or [""]:
        if not explicit_line:
            lines += 1
            continue
        current_width = 0.0
        lines += 1
        for character in explicit_line:
            width = _character_width(character, size)
            if current_width > 0 and current_width + width > available_width:
                lines += 1
                current_width = width
            else:
                current_width += width
    return max(1, lines)


def _check_text_frame(
    frame,
    width: int,
    height: int,
    slide_number: int,
    shape_name: str,
) -> list[Issue]:
    issues: list[Issue] = []
    if not frame.text.strip():
        return issues
    for paragraph in frame.paragraphs:
        for run in paragraph.runs:
            if run.text.strip() and run.font.size is not None and run.font.size.pt < MIN_FONT_PT - 0.01:
                issues.append(Issue(
                    "error", slide_number, shape_name, "font_size",
                    f"explicit font size {run.font.size.pt:.1f}pt is below {MIN_FONT_PT:.0f}pt",
                ))
    available_width = (width - frame.margin_left - frame.margin_right) / EMU_PER_POINT
    available_height = (height - frame.margin_top - frame.margin_bottom) / EMU_PER_POINT
    if available_width <= 0 or available_height <= 0:
        issues.append(Issue("error", slide_number, shape_name, "text_box", "non-positive text area"))
        return issues
    required_height = 0.0
    for paragraph in frame.paragraphs:
        text = "".join(run.text for run in paragraph.runs)
        if not text and not paragraph.runs:
            continue
        size = _font_size(paragraph)
        spacing = paragraph.line_spacing if isinstance(paragraph.line_spacing, float) else 1.0
        line_count = _wrapped_lines(text, size, available_width)
        required_height += line_count * size * 1.20 * spacing
        if paragraph.space_before is not None:
            required_height += paragraph.space_before.pt
        if paragraph.space_after is not None:
            required_height += paragraph.space_after.pt
    if required_height > available_height * 1.03 + 0.5:
        issues.append(Issue(
            "warning", slide_number, shape_name, "possible_text_overflow",
            f"estimated {required_height:.1f}pt content in {available_height:.1f}pt text area",
        ))
    return issues


def _overlap_issues(shapes: list[dict], slide_number: int) -> Iterable[Issue]:
    for first_index, first in enumerate(shapes):
        for second in shapes[first_index + 1 :]:
            left = max(first["left"], second["left"])
            top = max(first["top"], second["top"])
            right = min(first["left"] + first["width"], second["left"] + second["width"])
            bottom = min(first["top"] + first["height"], second["top"] + second["height"])
            if right <= left or bottom <= top:
                continue
            intersection = (right - left) * (bottom - top)
            smaller = min(first["width"] * first["height"], second["width"] * second["height"])
            if smaller and intersection / smaller > 0.20:
                yield Issue(
                    "warning", slide_number, f"{first['name']} / {second['name']}", "text_overlap",
                    f"text boxes overlap by {intersection / smaller:.0%} of the smaller box",
                )


def check_deck(path: Path, selected: set[int]) -> list[Issue]:
    presentation = Presentation(path)
    slide_width = presentation.slide_width
    slide_height = presentation.slide_height
    tolerance = int(0.02 * 914400)
    issues: list[Issue] = []
    for slide_number, slide in enumerate(presentation.slides, start=1):
        if slide_number not in selected:
            continue
        text_shapes: list[dict] = []
        for shape in slide.shapes:
            if (
                shape.left < -tolerance or shape.top < -tolerance
                or shape.left + shape.width > slide_width + tolerance
                or shape.top + shape.height > slide_height + tolerance
            ):
                issues.append(Issue(
                    "error", slide_number, shape.name, "out_of_bounds",
                    "shape extends beyond the slide by more than 0.02in",
                ))
            if shape.has_text_frame and shape.text_frame.text.strip():
                issues.extend(_check_text_frame(
                    shape.text_frame, shape.width, shape.height, slide_number, shape.name
                ))
                text_shapes.append({
                    "name": shape.name, "left": shape.left, "top": shape.top,
                    "width": shape.width, "height": shape.height,
                })
            if shape.has_table:
                table = shape.table
                for row_index, row in enumerate(table.rows):
                    for column_index, cell in enumerate(row.cells):
                        cell_name = f"{shape.name}[{row_index},{column_index}]"
                        issues.extend(_check_text_frame(
                            cell.text_frame, table.columns[column_index].width, row.height,
                            slide_number, cell_name,
                        ))
        issues.extend(_overlap_issues(text_shapes, slide_number))
    return issues


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Static preflight for PPTX bounds, fonts and possible text collisions.")
    parser.add_argument("pptx", type=Path, help="Presentation to inspect")
    parser.add_argument("--slides", help="One-based pages/ranges, for example 1,3,5-8")
    parser.add_argument("--strict", action="store_true", help="Fail on warnings as well as errors")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        if not args.pptx.is_file() or args.pptx.suffix.lower() != ".pptx":
            raise ValueError(f"Valid .pptx file required: {args.pptx}")
        presentation = Presentation(args.pptx)
        selected = _selected_slides(args.slides, len(presentation.slides))
        issues = check_deck(args.pptx, selected)
        for issue in issues:
            print(issue.format())
        errors = sum(issue.severity == "error" for issue in issues)
        warnings = sum(issue.severity == "warning" for issue in issues)
        print(f"Checked {len(selected)} slide(s): {errors} error(s), {warnings} warning(s)")
        if errors or (args.strict and warnings):
            return 1
        return 0
    except (ValueError, OSError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
