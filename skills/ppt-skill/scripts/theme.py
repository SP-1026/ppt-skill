from __future__ import annotations

import json
import re
import tempfile
import zipfile
from copy import deepcopy
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from pptx.dml.color import RGBColor

SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_THEME_PATH = SKILL_ROOT / "references" / "themes" / "default.json"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"a": A_NS}


def _read_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8-sig") as handle:
        data = json.load(handle)
    if not isinstance(data, dict):
        raise ValueError(f"Theme must be a JSON object: {path}")
    return data


def _merge(base: dict[str, Any], overlay: dict[str, Any]) -> None:
    for key, value in overlay.items():
        if isinstance(value, dict) and isinstance(base.get(key), dict):
            _merge(base[key], value)
        else:
            base[key] = value


def _hex_rgb(value: str) -> tuple[int, int, int]:
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", value):
        raise ValueError(f"Invalid six-digit RGB color: {value!r}")
    return tuple(int(value[index : index + 2], 16) for index in (0, 2, 4))


def _mix(foreground: str, background: str, foreground_weight: float) -> str:
    fg = _hex_rgb(foreground)
    bg = _hex_rgb(background)
    values = [
        round(fg[index] * foreground_weight + bg[index] * (1 - foreground_weight))
        for index in range(3)
    ]
    return "".join(f"{value:02X}" for value in values)


def _scheme_color(element: ET.Element) -> str | None:
    srgb = element.find("a:srgbClr", NS)
    if srgb is not None:
        return srgb.get("val", "").upper()
    system = element.find("a:sysClr", NS)
    if system is not None:
        return system.get("lastClr", "").upper()
    return None


def _theme_typeface(font_element: ET.Element | None) -> str | None:
    if font_element is None:
        return None
    for script in font_element.findall("a:font", NS):
        if script.get("script") in {"Hans", "Hant"} and script.get("typeface"):
            return script.get("typeface")
    east_asian = font_element.find("a:ea", NS)
    if east_asian is not None and east_asian.get("typeface"):
        return east_asian.get("typeface")
    return None


def _apply_template_theme(data: dict[str, Any], template_path: Path) -> None:
    with zipfile.ZipFile(template_path) as archive:
        theme_names = sorted(
            name
            for name in archive.namelist()
            if re.fullmatch(r"ppt/theme/theme\d+\.xml", name)
        )
        if not theme_names:
            return
        root = ET.fromstring(archive.read(theme_names[0]))

    scheme = root.find(".//a:clrScheme", NS)
    if scheme is not None:
        extracted = {
            child.tag.rsplit("}", 1)[-1]: _scheme_color(child)
            for child in scheme
        }
        extracted = {key: value for key, value in extracted.items() if value}
        colors = data["colors"]
        dark = extracted.get("dk1", colors["text"])
        light = extracted.get("lt1", colors["surface"])
        accents = [extracted.get(f"accent{index}") for index in range(1, 7)]
        accents = [color for color in accents if color]
        if dark:
            colors["text"] = dark
        if light:
            colors["surface"] = light
        if extracted.get("lt2"):
            colors["background"] = extracted["lt2"]
        elif light:
            colors["background"] = light
        if extracted.get("dk2"):
            colors["primary"] = extracted["dk2"]
        elif dark:
            colors["primary"] = dark
        if accents:
            colors["secondary"] = accents[0]
            colors["accent"] = accents[1] if len(accents) > 1 else accents[0]
            colors["chart"] = accents
        colors["muted"] = _mix(dark, light, 0.64)
        colors["line"] = _mix(dark, light, 0.16)
        colors["soft_blue"] = _mix(colors["secondary"], light, 0.11)
        colors["soft_teal"] = _mix(colors["accent"], light, 0.11)

    major = root.find(".//a:fontScheme/a:majorFont", NS)
    minor = root.find(".//a:fontScheme/a:minorFont", NS)
    major_latin = major.find("a:latin", NS) if major is not None else None
    minor_latin = minor.find("a:latin", NS) if minor is not None else None
    heading = _theme_typeface(major)
    body = _theme_typeface(minor)
    if heading:
        data["fonts"]["heading"] = heading
    if body:
        data["fonts"]["body"] = body
    if major_latin is not None and major_latin.get("typeface"):
        data["fonts"]["latin"] = major_latin.get("typeface")
    if minor_latin is not None and minor_latin.get("typeface") and not body:
        data["fonts"]["latin"] = minor_latin.get("typeface")


def _validate(data: dict[str, Any]) -> None:
    for section in ("colors", "fonts", "font_sizes", "layout"):
        if not isinstance(data.get(section), dict):
            raise ValueError(f"Theme section {section!r} must be an object")
    required_colors = {
        "primary", "secondary", "accent", "background", "surface", "text",
        "muted", "line", "soft_blue", "soft_teal", "positive", "negative",
        "white", "chart",
    }
    missing = required_colors - set(data["colors"])
    if missing:
        raise ValueError(f"Theme is missing colors: {', '.join(sorted(missing))}")
    for name, value in data["colors"].items():
        if name == "chart":
            if not isinstance(value, list) or not value:
                raise ValueError("Theme chart colors must be a non-empty array")
            for color in value:
                _hex_rgb(color)
        else:
            _hex_rgb(value)
    for name, value in data["font_sizes"].items():
        if not isinstance(value, (int, float)) or value < 14:
            raise ValueError(f"Theme font size {name!r} must be at least 14pt")
    for name, value in data["layout"].items():
        if not isinstance(value, (int, float)) or value <= 0:
            raise ValueError(f"Theme layout value {name!r} must be positive")


def _set_font_typeface(font_element: ET.Element | None, tag: str, typeface: str) -> None:
    if font_element is None:
        return
    qualified = f"{{{A_NS}}}{tag}"
    element = font_element.find(qualified)
    if element is None:
        element = ET.SubElement(font_element, qualified)
    element.set("typeface", typeface)


def _update_theme_xml(content: bytes, theme: "Theme") -> bytes:
    ET.register_namespace("a", A_NS)
    root = ET.fromstring(content)
    colors = theme.colors
    mapping = {
        "dk1": colors["text"],
        "lt1": colors["surface"],
        "dk2": colors["primary"],
        "lt2": colors["background"],
        "hlink": colors["secondary"],
        "folHlink": colors["accent"],
    }
    for index, color in enumerate(colors["chart"][:6], start=1):
        mapping[f"accent{index}"] = color
    scheme = root.find(".//a:clrScheme", NS)
    if scheme is not None:
        scheme.set("name", theme.data.get("name", "PPT Skill Theme"))
        for child in scheme:
            key = child.tag.rsplit("}", 1)[-1]
            if key not in mapping:
                continue
            for element in list(child):
                child.remove(element)
            color = ET.SubElement(child, f"{{{A_NS}}}srgbClr")
            color.set("val", mapping[key])
    major = root.find(".//a:fontScheme/a:majorFont", NS)
    minor = root.find(".//a:fontScheme/a:minorFont", NS)
    for font_element, role in ((major, "heading"), (minor, "body")):
        _set_font_typeface(font_element, "latin", theme.fonts["latin"])
        _set_font_typeface(font_element, "ea", theme.fonts[role])
        _set_font_typeface(font_element, "cs", theme.fonts["latin"])
        if font_element is not None:
            hans = None
            for element in font_element.findall("a:font", NS):
                if element.get("script") == "Hans":
                    hans = element
                    break
            if hans is None:
                hans = ET.SubElement(font_element, f"{{{A_NS}}}font")
                hans.set("script", "Hans")
            hans.set("typeface", theme.fonts[role])
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True)


def apply_theme_to_pptx(path: str | Path, theme: "Theme") -> None:
    pptx_path = Path(path)
    with tempfile.TemporaryDirectory(prefix=".ppt-theme-", dir=pptx_path.parent) as directory:
        temporary_path = Path(directory) / pptx_path.name
        with zipfile.ZipFile(pptx_path, "r") as source, zipfile.ZipFile(temporary_path, "w") as target:
            for item in source.infolist():
                content = source.read(item.filename)
                if re.fullmatch(r"ppt/theme/theme\d+\.xml", item.filename):
                    content = _update_theme_xml(content, theme)
                target.writestr(item, content)
        temporary_path.replace(pptx_path)


@dataclass(frozen=True)
class Theme:
    data: dict[str, Any]

    @property
    def colors(self) -> dict[str, Any]:
        return self.data["colors"]

    @property
    def fonts(self) -> dict[str, str]:
        return self.data["fonts"]

    @property
    def sizes(self) -> dict[str, float]:
        return self.data["font_sizes"]

    @property
    def layout(self) -> dict[str, float]:
        return self.data["layout"]

    def rgb(self, name: str) -> RGBColor:
        return RGBColor.from_string(self.colors[name])

    def chart_rgb(self, index: int) -> RGBColor:
        palette = self.colors["chart"]
        return RGBColor.from_string(palette[index % len(palette)])


def load_theme(theme_path: str | Path | None = None, template_path: str | Path | None = None) -> Theme:
    data = deepcopy(_read_json(DEFAULT_THEME_PATH))
    if template_path is not None and theme_path is None:
        _apply_template_theme(data, Path(template_path))
    if theme_path is not None:
        _merge(data, _read_json(Path(theme_path)))
    _validate(data)
    return Theme(data)
