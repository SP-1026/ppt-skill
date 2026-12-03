from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any, Iterable, Sequence

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (
    XL_CHART_TYPE,
    XL_LABEL_POSITION,
    XL_LEGEND_POSITION,
    XL_MARKER_STYLE,
)
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

if __package__:
    from .theme import Theme, apply_theme_to_pptx, load_theme
else:
    from theme import Theme, apply_theme_to_pptx, load_theme

EMU_PER_INCH = 914400
DESIGN_WIDTH = 13.333
DESIGN_HEIGHT = 7.5
PAGE_NUMBER_SHAPE = "PPT_SKILL_PAGE_NUMBER"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _luminance(color: RGBColor) -> float:
    channels = [int(str(color)[index : index + 2], 16) / 255 for index in (0, 2, 4)]
    linear = [value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4 for value in channels]
    return 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]


def _contrast_ratio(first: RGBColor, second: RGBColor) -> float:
    lighter, darker = sorted((_luminance(first), _luminance(second)), reverse=True)
    return (lighter + 0.05) / (darker + 0.05)


class DeckBuilder:
    def __init__(
        self,
        template_path: str | Path | None = None,
        theme_path: str | Path | None = None,
        layout_name: str | None = None,
        deck_label: str = "",
    ) -> None:
        self.template_path = Path(template_path) if template_path else None
        self.prs = Presentation(str(self.template_path)) if self.template_path else Presentation()
        if self.template_path is None:
            self.prs.slide_width = Inches(DESIGN_WIDTH)
            self.prs.slide_height = Inches(DESIGN_HEIGHT)
        self.theme: Theme = load_theme(theme_path, self.template_path)
        self.layout_name = layout_name
        self.deck_label = deck_label
        self.scale_x = self.prs.slide_width / EMU_PER_INCH / DESIGN_WIDTH
        self.scale_y = self.prs.slide_height / EMU_PER_INCH / DESIGN_HEIGHT

    def _x(self, value: float) -> int:
        return int(Inches(value * self.scale_x))

    def _y(self, value: float) -> int:
        return int(Inches(value * self.scale_y))

    @property
    def margin(self) -> float:
        return self.theme.layout["margin_x"]

    @property
    def content_width(self) -> float:
        return DESIGN_WIDTH - 2 * self.margin

    def _select_layout(self):
        layouts = list(self.prs.slide_layouts)
        if self.layout_name:
            for layout in layouts:
                if layout.name == self.layout_name:
                    return layout
            available = ", ".join(layout.name for layout in layouts)
            raise ValueError(f"Layout {self.layout_name!r} not found. Available: {available}")
        for layout in layouts:
            if layout.name.casefold() in {"blank", "空白", "空白版式"}:
                return layout
        return min(layouts, key=lambda layout: len(layout.placeholders))

    @staticmethod
    def _clear_slide(slide) -> None:
        relationship_ids: set[str] = set()
        for shape in list(slide.shapes):
            for element in shape._element.iter():
                for attribute, value in element.attrib.items():
                    if attribute.startswith(f"{{{REL_NS}}}") and attribute.rsplit("}", 1)[-1] in {
                        "id", "embed", "link"
                    }:
                        relationship_ids.add(value)
            slide.shapes._spTree.remove(shape._element)
        for relationship_id in relationship_ids:
            if relationship_id in slide.part.rels:
                slide.part.drop_rel(relationship_id)

    def _obtain_slide(self, replace_slide: int | None, insert_at: int | None):
        if replace_slide is not None:
            if self.template_path is None:
                raise ValueError("replace_slide requires a template")
            if replace_slide > len(self.prs.slides):
                raise ValueError(
                    f"replace_slide={replace_slide} exceeds the {len(self.prs.slides)} available slides"
                )
            slide = self.prs.slides[replace_slide - 1]
            page_number = replace_slide
        else:
            slide = self.prs.slides.add_slide(self._select_layout())
            if insert_at is not None:
                if insert_at > len(self.prs.slides):
                    raise ValueError(
                        f"insert_at={insert_at} exceeds the next valid position {len(self.prs.slides)}"
                    )
                slide_ids = self.prs.slides._sldIdLst
                slide_id = slide_ids[-1]
                slide_ids.remove(slide_id)
                slide_ids.insert(insert_at - 1, slide_id)
                page_number = insert_at
            else:
                page_number = len(self.prs.slides)
        self._clear_slide(slide)
        return slide, page_number

    def _background(self, slide, color: str = "background") -> None:
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = self.theme.rgb(color)

    def _rect(
        self,
        slide,
        x: float,
        y: float,
        width: float,
        height: float,
        fill: str,
        line: str | None = None,
        rounded: bool = False,
        name: str | None = None,
    ):
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
        shape = slide.shapes.add_shape(shape_type, self._x(x), self._y(y), self._x(width), self._y(height))
        if rounded:
            shape.adjustments[0] = 0.08
        shape.fill.solid()
        shape.fill.fore_color.rgb = self.theme.rgb(fill)
        if line:
            shape.line.color.rgb = self.theme.rgb(line)
            shape.line.width = Pt(0.8)
        else:
            shape.line.fill.background()
        if name:
            shape.name = name
        return shape

    def _oval(self, slide, x: float, y: float, diameter: float, fill: str):
        shape = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, self._x(x), self._y(y), self._x(diameter), self._y(diameter)
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = self.theme.rgb(fill)
        shape.line.fill.background()
        return shape

    def _style_run(self, run, size: float, color: str, bold: bool, font_role: str) -> None:
        run.font.name = self.theme.fonts["latin"]
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = self.theme.rgb(color)
        properties = run._r.get_or_add_rPr()
        properties.set("lang", "zh-CN")
        for tag, typeface in (
            ("a:ea", self.theme.fonts[font_role]),
            ("a:cs", self.theme.fonts["latin"]),
        ):
            element = properties.find(qn(tag))
            if element is None:
                element = OxmlElement(tag)
                properties.append(element)
            element.set("typeface", typeface)

    def _text(
        self,
        slide,
        x: float,
        y: float,
        width: float,
        height: float,
        text: Any,
        size: float = 16,
        color: str = "text",
        bold: bool = False,
        align=PP_ALIGN.LEFT,
        valign=MSO_ANCHOR.TOP,
        font_role: str = "body",
        margin: float = 0,
        line_spacing: float = 1.12,
        name: str | None = None,
    ):
        shape = slide.shapes.add_textbox(self._x(x), self._y(y), self._x(width), self._y(height))
        if name:
            shape.name = name
        frame = shape.text_frame
        frame.clear()
        frame.word_wrap = True
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.margin_left = self._x(margin)
        frame.margin_right = self._x(margin)
        frame.margin_top = self._y(margin)
        frame.margin_bottom = self._y(margin)
        frame.vertical_anchor = valign
        lines = str(text).split("\n")
        for index, line in enumerate(lines):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.alignment = align
            paragraph.line_spacing = line_spacing
            paragraph.space_before = Pt(0)
            paragraph.space_after = Pt(0)
            run = paragraph.add_run()
            run.text = line
            self._style_run(run, size, color, bold, font_role)
        return shape

    def _bullets(
        self,
        slide,
        x: float,
        y: float,
        width: float,
        height: float,
        items: Iterable[Any],
    ):
        items = list(items)
        shape = slide.shapes.add_textbox(self._x(x), self._y(y), self._x(width), self._y(height))
        frame = shape.text_frame
        frame.clear()
        frame.word_wrap = True
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.margin_left = frame.margin_right = 0
        frame.margin_top = frame.margin_bottom = 0
        for index, item in enumerate(items):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.alignment = PP_ALIGN.LEFT
            paragraph.line_spacing = 1.16
            paragraph.space_before = Pt(0)
            paragraph.space_after = Pt(12 if index < len(items) - 1 else 0)
            bullet = paragraph.add_run()
            bullet.text = "•  "
            self._style_run(bullet, self.theme.sizes["body"], "secondary", True, "body")
            run = paragraph.add_run()
            run.text = str(item)
            self._style_run(run, self.theme.sizes["body"], "text", False, "body")
        return shape

    def _chrome(self, slide, title: str, page_number: int) -> None:
        if self.deck_label:
            self._text(
                slide, self.margin, 0.19, self.content_width - 0.8, 0.28,
                self.deck_label, self.theme.sizes["small"], "muted", name="PPT_SKILL_DECK_LABEL",
            )
        self._text(
            slide, self.margin, 0.61, self.content_width, 0.60, title,
            self.theme.sizes["title"], "primary", True, font_role="heading",
            valign=MSO_ANCHOR.MIDDLE, name="PPT_SKILL_TITLE",
        )
        self._rect(slide, self.margin, 1.32, 0.58, 0.035, "secondary")
        self._rect(slide, self.margin + 0.58, 1.32, self.content_width - 0.58, 0.012, "line")
        self._text(
            slide, 12.00, 7.06, 0.65, 0.28, str(page_number), self.theme.sizes["small"],
            "muted", align=PP_ALIGN.RIGHT, name=PAGE_NUMBER_SHAPE,
        )

    def _takeaway(self, slide, text: str) -> None:
        self._rect(slide, self.margin, 6.02, self.content_width, 0.66, "soft_blue", rounded=True)
        self._rect(slide, self.margin, 6.02, 0.065, 0.66, "secondary")
        self._text(
            slide, self.margin + 0.24, 6.13, self.content_width - 0.48, 0.42,
            text, self.theme.sizes["body"], "primary", True, valign=MSO_ANCHOR.MIDDLE,
        )

    def add_cover(
        self,
        title: str,
        subtitle: str = "",
        author: str = "",
        date: str = "",
        replace_slide: int | None = None,
        insert_at: int | None = None,
    ):
        slide, _ = self._obtain_slide(replace_slide, insert_at)
        self._background(slide, "primary")
        if self.deck_label:
            self._text(slide, 0.82, 0.52, 8.7, 0.34, self.deck_label, 14, "white")
        self._rect(slide, 0.80, 1.24, 0.075, 1.70, "accent")
        self._text(
            slide, 1.08, 1.18, 8.55, 1.86, title, self.theme.sizes["cover_title"],
            "white", True, valign=MSO_ANCHOR.MIDDLE, font_role="heading", line_spacing=1.16,
            name="PPT_SKILL_TITLE",
        )
        if subtitle:
            self._text(slide, 1.08, 3.34, 8.35, 0.62, subtitle, self.theme.sizes["subtitle"], "white")
        details = "  ·  ".join(value for value in (author, date) if value)
        if details:
            self._text(slide, 1.08, 6.24, 8.3, 0.36, details, 14, "white")
        self._oval(slide, 10.34, 1.33, 2.10, "secondary")
        self._oval(slide, 11.86, 3.00, 0.72, "accent")
        self._oval(slide, 9.83, 4.55, 0.40, "soft_blue")
        self._rect(slide, 10.15, 5.37, 2.20, 0.055, "white")
        self._text(slide, 10.15, 5.61, 2.20, 0.60, "IDEAS\nINTO ACTION", 14, "white", True)
        return slide

    def add_agenda(
        self,
        title: str,
        items: Sequence[Any],
        replace_slide: int | None = None,
        insert_at: int | None = None,
    ):
        slide, page_number = self._obtain_slide(replace_slide, insert_at)
        self._background(slide)
        self._chrome(slide, title, page_number)
        columns = 2 if len(items) > 2 else len(items)
        rows = math.ceil(len(items) / columns)
        gap = 0.26
        card_width = (self.content_width - gap * (columns - 1)) / columns
        card_height = min(2.02, (4.95 - gap * (rows - 1)) / rows)
        for index, raw_item in enumerate(items):
            item = {"title": raw_item} if isinstance(raw_item, str) else raw_item
            row, column = divmod(index, columns)
            x = self.margin + column * (card_width + gap)
            y = 1.66 + row * (card_height + gap)
            self._rect(slide, x, y, card_width, card_height, "surface", "line", rounded=True)
            self._rect(slide, x + 0.28, y + 0.29, 0.58, 0.58, "soft_blue", rounded=True)
            self._text(
                slide, x + 0.28, y + 0.29, 0.58, 0.58, f"{index + 1:02d}",
                self.theme.sizes["number"], "secondary", True, align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
            )
            self._text(
                slide, x + 1.06, y + 0.28, card_width - 1.34, 0.42,
                item.get("title", ""), self.theme.sizes["heading"], "primary", True,
                font_role="heading",
            )
            if item.get("description"):
                self._text(
                    slide, x + 1.06, y + 0.87, card_width - 1.38,
                    max(0.42, card_height - 1.10), item["description"],
                    self.theme.sizes["body"], "muted", line_spacing=1.18,
                )
        return slide

    def add_two_column(
        self,
        title: str,
        left: dict[str, Any],
        right: dict[str, Any],
        takeaway: str = "",
        replace_slide: int | None = None,
        insert_at: int | None = None,
    ):
        slide, page_number = self._obtain_slide(replace_slide, insert_at)
        self._background(slide)
        self._chrome(slide, title, page_number)
        gap = 0.28
        width = (self.content_width - gap) / 2
        height = 4.10 if takeaway else 4.95
        for index, block in enumerate((left, right)):
            x = self.margin + index * (width + gap)
            y = 1.62
            self._rect(slide, x, y, width, height, "surface", "line", rounded=True)
            self._rect(slide, x, y, width, 0.12, "secondary" if index == 0 else "accent")
            self._text(
                slide, x + 0.30, y + 0.40, width - 0.60, 0.42,
                block["heading"], self.theme.sizes["heading"],
                "secondary" if index == 0 else "accent", True, font_role="heading",
            )
            self._rect(slide, x + 0.30, y + 1.00, width - 0.60, 0.012, "line")
            self._bullets(
                slide, x + 0.30, y + 1.30, width - 0.60, height - 1.60, block["bullets"]
            )
        if takeaway:
            self._takeaway(slide, takeaway)
        return slide

    def add_kpi(
        self,
        title: str,
        items: Sequence[dict[str, Any]],
        takeaway: str = "",
        replace_slide: int | None = None,
        insert_at: int | None = None,
    ):
        slide, page_number = self._obtain_slide(replace_slide, insert_at)
        self._background(slide)
        self._chrome(slide, title, page_number)
        gap = 0.22
        width = (self.content_width - gap * (len(items) - 1)) / len(items)
        height = 3.94 if takeaway else 4.50
        for index, item in enumerate(items):
            x = self.margin + index * (width + gap)
            y = 1.70
            self._rect(slide, x, y, width, height, "surface", "line", rounded=True)
            self._rect(slide, x, y, width, 0.075, "secondary" if index % 2 == 0 else "accent")
            self._text(
                slide, x + 0.24, y + 0.35, width - 0.48, 0.36,
                item["label"], self.theme.sizes["small"], "muted", True,
            )
            self._text(
                slide, x + 0.24, y + 1.03, width - 0.48, 0.66,
                item["value"], self.theme.sizes["kpi_value"], "primary", True,
                valign=MSO_ANCHOR.MIDDLE, font_role="heading",
            )
            if item.get("delta"):
                delta = str(item["delta"])
                color = "negative" if delta.strip().startswith("-") or "下降" in delta else "positive"
                self._text(
                    slide, x + 0.24, y + 1.98, width - 0.48, 0.38,
                    delta, self.theme.sizes["small"], color, True,
                )
            if item.get("note"):
                self._rect(slide, x + 0.24, y + 2.67, width - 0.48, 0.012, "line")
                self._text(
                    slide, x + 0.24, y + 2.91, width - 0.48, 0.74,
                    item["note"], self.theme.sizes["small"], "muted", line_spacing=1.18,
                )
        if takeaway:
            self._takeaway(slide, takeaway)
        return slide

    def add_chart(
        self,
        title: str,
        categories: Sequence[Any],
        series: Sequence[dict[str, Any]],
        chart_type: str = "column",
        unit: str = "",
        show_values: bool = False,
        number_format: str = "#,##0",
        insight: dict[str, Any] | None = None,
        replace_slide: int | None = None,
        insert_at: int | None = None,
    ):
        slide, page_number = self._obtain_slide(replace_slide, insert_at)
        self._background(slide)
        self._chrome(slide, title, page_number)
        chart_width = 8.06 if insight else self.content_width
        if unit:
            self._text(slide, self.margin, 1.47, chart_width, 0.26, f"单位：{unit}", 14, "muted")
        chart_data = CategoryChartData(number_format=number_format)
        ordered_categories = list(reversed(categories)) if chart_type == "bar" else list(categories)
        chart_data.categories = [str(category) for category in ordered_categories]
        for item in series:
            values = list(reversed(item["values"])) if chart_type == "bar" else item["values"]
            chart_data.add_series(item["name"], values, number_format)
        chart_types = {
            "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "bar": XL_CHART_TYPE.BAR_CLUSTERED,
            "line": XL_CHART_TYPE.LINE_MARKERS,
            "pie": XL_CHART_TYPE.PIE,
            "doughnut": XL_CHART_TYPE.DOUGHNUT,
        }
        graphic_frame = slide.shapes.add_chart(
            chart_types[chart_type], self._x(self.margin), self._y(1.80),
            self._x(chart_width), self._y(4.82), chart_data,
        )
        graphic_frame.name = "PPT_SKILL_NATIVE_CHART"
        chart = graphic_frame.chart
        chart.has_title = False
        chart.font.name = self.theme.fonts["latin"]
        chart.font.size = Pt(14)
        chart.font.color.rgb = self.theme.rgb("muted")
        is_pie = chart_type in {"pie", "doughnut"}
        chart.has_legend = len(series) > 1 or is_pie
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.name = self.theme.fonts["latin"]
            chart.legend.font.size = Pt(14)
            chart.legend.font.color.rgb = self.theme.rgb("muted")
        plot = chart.plots[0]
        if not is_pie:
            plot.gap_width = 65
            plot.vary_by_categories = False
            category_axis = chart.category_axis
            category_axis.tick_labels.font.name = self.theme.fonts["latin"]
            category_axis.tick_labels.font.size = Pt(14)
            category_axis.tick_labels.font.color.rgb = self.theme.rgb("text")
            category_axis.format.line.color.rgb = self.theme.rgb("line")
            value_axis = chart.value_axis
            value_axis.tick_labels.font.name = self.theme.fonts["latin"]
            value_axis.tick_labels.font.size = Pt(14)
            value_axis.tick_labels.font.color.rgb = self.theme.rgb("muted")
            value_axis.tick_labels.number_format = number_format
            value_axis.tick_labels.number_format_is_linked = False
            value_axis.has_major_gridlines = True
            value_axis.major_gridlines.format.line.color.rgb = self.theme.rgb("line")
            value_axis.format.line.fill.background()
        for index, chart_series in enumerate(chart.series):
            color = self.theme.chart_rgb(index)
            if chart_type == "line":
                chart_series.format.line.color.rgb = color
                chart_series.format.line.width = Pt(2.5)
                chart_series.marker.style = XL_MARKER_STYLE.CIRCLE
                chart_series.marker.size = 7
                chart_series.marker.format.fill.solid()
                chart_series.marker.format.fill.fore_color.rgb = color
                chart_series.marker.format.line.color.rgb = color
            else:
                chart_series.format.fill.solid()
                chart_series.format.fill.fore_color.rgb = color
                chart_series.format.line.fill.background()
            if is_pie:
                for point_index, point in enumerate(chart_series.points):
                    point.format.fill.solid()
                    point.format.fill.fore_color.rgb = self.theme.chart_rgb(point_index)
                    point.format.line.color.rgb = self.theme.rgb("surface")
        if show_values:
            plot.has_data_labels = True
            labels = plot.data_labels
            labels.show_value = True
            labels.number_format = number_format
            labels.number_format_is_linked = False
            labels.font.name = self.theme.fonts["latin"]
            labels.font.size = Pt(14)
            labels.font.color.rgb = self.theme.rgb("text")
            positions = {
                "column": XL_LABEL_POSITION.OUTSIDE_END,
                "bar": XL_LABEL_POSITION.OUTSIDE_END,
                "line": XL_LABEL_POSITION.ABOVE,
                "pie": XL_LABEL_POSITION.BEST_FIT,
            }
            if chart_type != "doughnut":
                labels.position = positions[chart_type]
            if is_pie:
                for point_index, point in enumerate(chart.series[0].points):
                    slice_color = self.theme.chart_rgb(point_index)
                    dark = self.theme.rgb("text")
                    white = self.theme.rgb("white")
                    label_color = white if _contrast_ratio(slice_color, white) >= _contrast_ratio(slice_color, dark) else dark
                    point.data_label.font.color.rgb = label_color
        if insight:
            panel_x = self.margin + chart_width + 0.30
            panel_width = self.content_width - chart_width - 0.30
            self._rect(slide, panel_x, 1.80, panel_width, 4.82, "surface", "line", rounded=True)
            self._rect(slide, panel_x, 1.80, panel_width, 0.075, "accent")
            self._text(slide, panel_x + 0.28, 2.08, panel_width - 0.56, 0.30, "关键解读", 14, "accent", True)
            self._text(
                slide, panel_x + 0.28, 2.56, panel_width - 0.56, 0.86,
                insight.get("heading", ""), self.theme.sizes["heading"], "primary", True,
                font_role="heading", line_spacing=1.16,
            )
            self._rect(slide, panel_x + 0.28, 3.57, panel_width - 0.56, 0.012, "line")
            self._text(
                slide, panel_x + 0.28, 3.85, panel_width - 0.56, 1.92,
                insight.get("text", ""), self.theme.sizes["body"], "text", line_spacing=1.22,
            )
        return slide

    @staticmethod
    def _is_numeric_column(values: Sequence[Any]) -> bool:
        pattern = re.compile(r"^[+\-−]?\(?[\d,]+(?:\.\d+)?\)?(?:%|pct)?$")
        return all(pattern.fullmatch(str(value).strip()) is not None for value in values)

    def _cell_border(self, cell, color: RGBColor) -> None:
        properties = cell._tc.get_or_add_tcPr()
        for edge in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
            line = properties.find(qn(edge))
            if line is None:
                line = OxmlElement(edge)
                properties.append(line)
            line.set("w", "6350")
            for child in list(line):
                line.remove(child)
            fill = OxmlElement("a:solidFill")
            rgb = OxmlElement("a:srgbClr")
            rgb.set("val", str(color))
            fill.append(rgb)
            line.append(fill)
            dash = OxmlElement("a:prstDash")
            dash.set("val", "solid")
            line.append(dash)

    def _style_cell(
        self,
        cell,
        text: Any,
        fill: str,
        color: str,
        bold: bool,
        align,
    ) -> None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = self.theme.rgb(fill)
        cell.margin_left = cell.margin_right = self._x(0.10)
        cell.margin_top = cell.margin_bottom = self._y(0.045)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        frame = cell.text_frame
        frame.clear()
        frame.word_wrap = True
        frame.auto_size = MSO_AUTO_SIZE.NONE
        paragraph = frame.paragraphs[0]
        paragraph.alignment = align
        paragraph.line_spacing = 1.08
        paragraph.space_before = paragraph.space_after = Pt(0)
        run = paragraph.add_run()
        run.text = str(text)
        self._style_run(run, 14, color, bold, "body")
        self._cell_border(cell, self.theme.rgb("primary" if fill == "primary" else "line"))

    def add_table(
        self,
        title: str,
        columns: Sequence[Any],
        rows: Sequence[Sequence[Any]],
        column_widths: Sequence[float] | None = None,
        takeaway: str = "",
        replace_slide: int | None = None,
        insert_at: int | None = None,
    ):
        slide, page_number = self._obtain_slide(replace_slide, insert_at)
        self._background(slide)
        self._chrome(slide, title, page_number)
        y = 1.65
        height = 4.12 if takeaway else 4.95
        table_shape = slide.shapes.add_table(
            len(rows) + 1, len(columns), self._x(self.margin), self._y(y),
            self._x(self.content_width), self._y(height),
        )
        table_shape.name = "PPT_SKILL_NATIVE_TABLE"
        table = table_shape.table
        table.first_row = True
        table.horz_banding = False
        weights = list(column_widths) if column_widths else [1.15] + [1.0] * (len(columns) - 1)
        if not column_widths and len(columns) > 2:
            weights[-1] = 1.35
        total_weight = sum(weights)
        assigned = 0
        for index, weight in enumerate(weights):
            if index == len(weights) - 1:
                width = self._x(self.content_width) - assigned
            else:
                width = int(self._x(self.content_width) * weight / total_weight)
                assigned += width
            table.columns[index].width = width
        table.rows[0].height = self._y(0.62)
        for row_index in range(1, len(rows) + 1):
            table.rows[row_index].height = self._y((height - 0.62) / len(rows))
        numeric_columns = {
            index for index in range(len(columns))
            if self._is_numeric_column([row[index] for row in rows])
        }
        for column_index, heading in enumerate(columns):
            align = PP_ALIGN.RIGHT if column_index in numeric_columns else PP_ALIGN.LEFT
            self._style_cell(table.cell(0, column_index), heading, "primary", "white", True, align)
        for row_index, row in enumerate(rows, start=1):
            fill = "surface" if row_index % 2 else "background"
            for column_index, value in enumerate(row):
                align = PP_ALIGN.RIGHT if column_index in numeric_columns else PP_ALIGN.LEFT
                self._style_cell(table.cell(row_index, column_index), value, fill, "text", False, align)
        if takeaway:
            self._takeaway(slide, takeaway)
        return slide

    def add_timeline(
        self,
        title: str,
        items: Sequence[dict[str, Any]],
        replace_slide: int | None = None,
        insert_at: int | None = None,
    ):
        slide, page_number = self._obtain_slide(replace_slide, insert_at)
        self._background(slide)
        self._chrome(slide, title, page_number)
        self._rect(slide, self.margin + 0.25, 3.84, self.content_width - 0.50, 0.045, "line")
        slot = self.content_width / len(items)
        label_width = min(2.45, slot - 0.10)
        for index, item in enumerate(items):
            center = self.margin + slot * (index + 0.5)
            color = "accent" if index == len(items) - 1 else "secondary"
            above = index % 2 == 0
            self._oval(slide, center - 0.16, 3.70, 0.32, color)
            self._rect(slide, center - 0.015, 3.48 if above else 4.02, 0.03, 0.22, color)
            date_y = 1.88 if above else 4.36
            title_y = 2.34 if above else 4.82
            description_y = 2.85 if above else 5.34
            self._text(
                slide, center - label_width / 2, date_y, label_width, 0.32,
                item.get("date", ""), 14, color, True, align=PP_ALIGN.CENTER,
            )
            self._text(
                slide, center - label_width / 2, title_y, label_width, 0.40,
                item.get("title", ""), self.theme.sizes["heading"], "primary", True,
                align=PP_ALIGN.CENTER, font_role="heading",
            )
            self._text(
                slide, center - label_width / 2, description_y, label_width, 0.68,
                item.get("description", ""), 14, "muted", align=PP_ALIGN.CENTER,
                line_spacing=1.16,
            )
        return slide

    def add_closing(
        self,
        title: str,
        subtitle: str = "",
        contact: str = "",
        replace_slide: int | None = None,
        insert_at: int | None = None,
    ):
        slide, _ = self._obtain_slide(replace_slide, insert_at)
        self._background(slide, "primary")
        self._rect(slide, 1.08, 1.52, 0.72, 0.06, "accent")
        self._text(
            slide, 1.08, 1.92, 11.10, 1.40, title, self.theme.sizes["cover_title"],
            "white", True, font_role="heading", valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.16, name="PPT_SKILL_TITLE",
        )
        if subtitle:
            self._text(slide, 1.08, 3.64, 10.60, 0.48, subtitle, self.theme.sizes["subtitle"], "white")
        if contact:
            self._text(slide, 1.08, 6.20, 10.60, 0.38, contact, 14, "white")
        self._oval(slide, 11.56, 0.72, 0.72, "secondary")
        self._oval(slide, 12.18, 1.36, 0.34, "accent")
        return slide

    def add(self, spec: dict[str, Any]):
        kwargs = dict(spec)
        slide_type = kwargs.pop("type")
        if slide_type == "cover":
            kwargs.setdefault("title", self.prs.core_properties.title)
        method = getattr(self, f"add_{slide_type}", None)
        if method is None:
            raise ValueError(f"Unsupported slide type: {slide_type}")
        return method(**kwargs)

    def _refresh_page_numbers(self) -> None:
        for page_number, slide in enumerate(self.prs.slides, start=1):
            for shape in slide.shapes:
                if shape.name == PAGE_NUMBER_SHAPE and shape.has_text_frame:
                    paragraph = shape.text_frame.paragraphs[0]
                    if paragraph.runs:
                        paragraph.runs[0].text = str(page_number)
                        for run in paragraph.runs[1:]:
                            run.text = ""
                    else:
                        shape.text_frame.text = str(page_number)

    def build(self, plan: dict[str, Any]) -> "DeckBuilder":
        self.deck_label = plan.get("deck_label", self.deck_label)
        self.prs.core_properties.title = plan["title"]
        for field in ("author", "subject", "keywords"):
            if field in plan:
                setattr(self.prs.core_properties, field, plan[field])
        replacements = [spec for spec in plan["slides"] if spec.get("replace_slide") is not None]
        additions = [spec for spec in plan["slides"] if spec.get("replace_slide") is None]
        for spec in replacements + additions:
            if spec["type"] == "cover" and not spec.get("title"):
                spec = {**spec, "title": plan["title"]}
            self.add(spec)
        self._refresh_page_numbers()
        return self

    def save(self, output_path: str | Path) -> None:
        output = Path(output_path)
        if self.template_path is not None and output.resolve() == self.template_path.resolve():
            raise ValueError("Refusing to overwrite the input template")
        output.parent.mkdir(parents=True, exist_ok=True)
        self._refresh_page_numbers()
        self.prs.save(output)
        if self.template_path is None:
            apply_theme_to_pptx(output, self.theme)
