from __future__ import annotations

import argparse
import json
import math
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation

if __package__:
    from .ppt_components import DeckBuilder
else:
    from ppt_components import DeckBuilder

SLIDE_TYPES = {
    "cover", "agenda", "two_column", "kpi", "chart", "table", "timeline", "closing"
}
CHART_TYPES = {"column", "bar", "line", "pie", "doughnut"}


def _require_text(value: Any, field: str) -> None:
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{field} must be a non-empty string")


def _require_list(value: Any, field: str, minimum: int, maximum: int) -> list[Any]:
    if not isinstance(value, list) or not minimum <= len(value) <= maximum:
        raise ValueError(f"{field} must contain {minimum}–{maximum} items")
    return value


def _validate_position(spec: dict[str, Any], index: int, has_template: bool) -> None:
    replace = spec.get("replace_slide")
    insert = spec.get("insert_at")
    if replace is not None and insert is not None:
        raise ValueError(f"slides[{index}] cannot use replace_slide and insert_at together")
    for field, value in (("replace_slide", replace), ("insert_at", insert)):
        if value is not None and (isinstance(value, bool) or not isinstance(value, int) or value < 1):
            raise ValueError(f"slides[{index}].{field} must be a positive integer")
    if replace is not None and not has_template:
        raise ValueError(f"slides[{index}].replace_slide requires --template")


def _validate_chart(spec: dict[str, Any], index: int) -> None:
    chart_type = spec.get("chart_type", "column")
    if chart_type not in CHART_TYPES:
        raise ValueError(f"slides[{index}].chart_type must be one of {sorted(CHART_TYPES)}")
    categories = _require_list(spec.get("categories"), f"slides[{index}].categories", 2, 12)
    for category in categories:
        _require_text(str(category), f"slides[{index}].categories item")
    series = _require_list(spec.get("series"), f"slides[{index}].series", 1, 4)
    if chart_type in {"pie", "doughnut"} and (len(series) != 1 or len(categories) > 6):
        raise ValueError(f"slides[{index}]: pie/doughnut requires one series and at most 6 categories")
    for series_index, item in enumerate(series):
        if not isinstance(item, dict):
            raise ValueError(f"slides[{index}].series[{series_index}] must be an object")
        _require_text(item.get("name"), f"slides[{index}].series[{series_index}].name")
        values = item.get("values")
        if not isinstance(values, list) or len(values) != len(categories):
            raise ValueError(f"slides[{index}].series[{series_index}].values must match categories")
        for value in values:
            if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
                raise ValueError(f"slides[{index}].series values must be finite numbers")


def validate_plan(plan: dict[str, Any], has_template: bool) -> None:
    if not isinstance(plan, dict):
        raise ValueError("Plan must be a JSON object")
    _require_text(plan.get("title"), "title")
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValueError("slides must be a non-empty array")
    replaced: set[int] = set()
    for index, spec in enumerate(slides):
        if not isinstance(spec, dict):
            raise ValueError(f"slides[{index}] must be an object")
        slide_type = spec.get("type")
        if slide_type not in SLIDE_TYPES:
            raise ValueError(f"slides[{index}].type must be one of {sorted(SLIDE_TYPES)}")
        _validate_position(spec, index, has_template)
        if spec.get("replace_slide") in replaced:
            raise ValueError(f"Slide {spec['replace_slide']} is replaced more than once")
        if spec.get("replace_slide") is not None:
            replaced.add(spec["replace_slide"])
        if slide_type != "cover":
            _require_text(spec.get("title"), f"slides[{index}].title")
        elif not spec.get("title") and not plan.get("title"):
            raise ValueError("Cover requires a title")
        if slide_type == "agenda":
            _require_list(spec.get("items"), f"slides[{index}].items", 2, 6)
        elif slide_type == "two_column":
            for side in ("left", "right"):
                block = spec.get(side)
                if not isinstance(block, dict):
                    raise ValueError(f"slides[{index}].{side} must be an object")
                _require_text(block.get("heading"), f"slides[{index}].{side}.heading")
                _require_list(block.get("bullets"), f"slides[{index}].{side}.bullets", 1, 5)
        elif slide_type == "kpi":
            _require_list(spec.get("items"), f"slides[{index}].items", 3, 4)
        elif slide_type == "chart":
            _validate_chart(spec, index)
        elif slide_type == "table":
            columns = _require_list(spec.get("columns"), f"slides[{index}].columns", 1, 6)
            rows = _require_list(spec.get("rows"), f"slides[{index}].rows", 1, 7)
            for row in rows:
                if not isinstance(row, list) or len(row) != len(columns):
                    raise ValueError(f"slides[{index}].rows must match the column count")
            widths = spec.get("column_widths")
            if widths is not None:
                if not isinstance(widths, list) or len(widths) != len(columns):
                    raise ValueError(f"slides[{index}].column_widths must match columns")
                if any(isinstance(value, bool) or not isinstance(value, (int, float)) or value <= 0 for value in widths):
                    raise ValueError(f"slides[{index}].column_widths must contain positive numbers")
        elif slide_type == "timeline":
            _require_list(spec.get("items"), f"slides[{index}].items", 3, 6)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Build or update a native PowerPoint deck from a JSON plan.")
    parser.add_argument("--plan", required=True, type=Path, help="UTF-8 JSON content plan")
    parser.add_argument("--output", required=True, type=Path, help="Output .pptx; never the input template")
    parser.add_argument("--template", type=Path, help="Existing .pptx whose masters and layouts are preserved")
    parser.add_argument("--theme", type=Path, help="Optional theme JSON overriding the default/template theme")
    parser.add_argument("--layout", help="Optional exact layout name for newly added slides")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        if args.output.suffix.lower() != ".pptx":
            raise ValueError("--output must end in .pptx")
        if not args.plan.is_file():
            raise ValueError(f"Plan not found: {args.plan}")
        if args.template is not None:
            if not args.template.is_file():
                raise ValueError(f"Template not found: {args.template}")
            if args.template.suffix.lower() != ".pptx":
                raise ValueError("--template must end in .pptx")
            if args.template.resolve() == args.output.resolve():
                raise ValueError("Refusing to overwrite the input template; choose a different output path")
        with args.plan.open("r", encoding="utf-8-sig") as handle:
            plan = json.load(handle)
        validate_plan(plan, args.template is not None)
        builder = DeckBuilder(
            template_path=args.template,
            theme_path=args.theme,
            layout_name=args.layout,
            deck_label=plan.get("deck_label", ""),
        )
        builder.build(plan)
        builder.save(args.output)
        presentation = Presentation(args.output)
        print(
            f"Created {args.output.resolve()} | slides={len(presentation.slides)} | "
            f"size={presentation.slide_width / 914400:.3f}x{presentation.slide_height / 914400:.3f}in"
        )
        return 0
    except (ValueError, TypeError, KeyError, json.JSONDecodeError, OSError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
