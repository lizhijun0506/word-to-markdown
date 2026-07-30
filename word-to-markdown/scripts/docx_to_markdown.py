#!/usr/bin/env python3
from __future__ import annotations

import argparse
import html
import posixpath
import re
import shutil
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET


NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "v": "urn:schemas-microsoft-com:vml",
}

IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
HYPERLINK_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
BODY_SIZE_HALF_POINTS = 21


def qn(prefix: str, tag: str) -> str:
    return f"{{{NS[prefix]}}}{tag}"


def attr(el: ET.Element | None, name: str, prefix: str = "w") -> str | None:
    if el is None:
        return None
    return el.get(qn(prefix, name))


def int_attr(el: ET.Element | None, name: str, prefix: str = "w") -> int | None:
    value = attr(el, name, prefix)
    if value is None:
        return None
    try:
        return int(value)
    except ValueError:
        return None


def parse_xml(zf: zipfile.ZipFile, name: str) -> ET.Element | None:
    try:
        return ET.fromstring(zf.read(name))
    except KeyError:
        return None


@dataclass
class Relationship:
    rel_type: str
    target: str
    external: bool


@dataclass
class StyleInfo:
    style_id: str
    name: str = ""
    based_on: str | None = None
    heading_level: int | None = None
    size_half_points: int | None = None
    num_id: str | None = None
    ilvl: int | None = None
    is_list_style: bool = False


@dataclass
class NumberingInfo:
    num_to_abstract: dict[str, str]
    abstract_levels: dict[str, dict[int, str]]
    abstract_level_texts: dict[str, dict[int, str | None]]
    style_links: dict[str, tuple[str, int]]


@dataclass
class ParagraphProps:
    style_id: str | None = None
    num_id: str | None = None
    ilvl: int | None = None
    left_indent: int | None = None
    hanging_indent: int | None = None
    first_line_indent: int | None = None
    has_tab_stop: bool = False


class ImageStore:
    def __init__(
        self,
        zf: zipfile.ZipFile,
        relationships: dict[str, Relationship],
        attachments_dir: Path,
    ) -> None:
        self.zf = zf
        self.relationships = relationships
        self.attachments_dir = attachments_dir
        self.rid_to_name: dict[str, str] = {}
        self.counter = 0
        self.attachments_dir.mkdir(parents=True, exist_ok=True)

    def materialize(self, rel_id: str) -> str | None:
        if rel_id in self.rid_to_name:
            return self.rid_to_name[rel_id]
        rel = self.relationships.get(rel_id)
        if rel is None or rel.external or rel.rel_type != IMAGE_REL_TYPE:
            return None
        try:
            data = self.zf.read(rel.target)
        except KeyError:
            return None
        self.counter += 1
        ext = normalized_image_ext(rel.target, data)
        name = f"img_{self.counter:04d}{ext}"
        (self.attachments_dir / name).write_bytes(data)
        self.rid_to_name[rel_id] = name
        return name


def normalized_image_ext(target: str, data: bytes) -> str:
    ext = Path(target).suffix.lower()
    if ext in {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}:
        return ".jpg" if ext == ".jpeg" else ext
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return ".png"
    if data.startswith(b"\xff\xd8\xff"):
        return ".jpg"
    if data.startswith(b"GIF87a") or data.startswith(b"GIF89a"):
        return ".gif"
    if data.startswith(b"RIFF") and data[8:12] == b"WEBP":
        return ".webp"
    return ".bin"


def load_relationships(zf: zipfile.ZipFile, rels_path: str, source_part: str) -> dict[str, Relationship]:
    root = parse_xml(zf, rels_path)
    if root is None:
        return {}
    source_dir = posixpath.dirname(source_part)
    relationships: dict[str, Relationship] = {}
    for rel in root.findall("rel:Relationship", NS):
        rel_id = rel.get("Id")
        rel_type = rel.get("Type", "")
        target = rel.get("Target", "")
        external = rel.get("TargetMode") == "External"
        if not rel_id:
            continue
        if target.startswith("/"):
            normalized = target.lstrip("/")
        elif external:
            normalized = target
        else:
            normalized = posixpath.normpath(posixpath.join(source_dir, target))
        relationships[rel_id] = Relationship(rel_type=rel_type, target=normalized, external=external)
    return relationships


def load_styles(zf: zipfile.ZipFile) -> dict[str, StyleInfo]:
    root = parse_xml(zf, "word/styles.xml")
    if root is None:
        return {}
    styles: dict[str, StyleInfo] = {}
    for style in root.findall("w:style", NS):
        style_id = attr(style, "styleId")
        if not style_id:
            continue
        name_el = style.find("w:name", NS)
        name = attr(name_el, "val") or ""
        based_on = attr(style.find("w:basedOn", NS), "val")
        ppr = style.find("w:pPr", NS)
        rpr = style.find("w:rPr", NS)
        heading_level = heading_level_from_style(style_id, name)
        outline = int_attr(ppr.find("w:outlineLvl", NS) if ppr is not None else None, "val")
        if heading_level is None and outline is not None and 0 <= outline <= 8:
            heading_level = outline + 1
        size = int_attr(rpr.find("w:sz", NS) if rpr is not None else None, "val")
        num_id, ilvl = num_pr_values(ppr.find("w:numPr", NS) if ppr is not None else None)
        listish_name = name.lower() == "list paragraph" or style_id.lower() == "listparagraph"
        styles[style_id] = StyleInfo(
            style_id=style_id,
            name=name,
            based_on=based_on,
            heading_level=heading_level,
            size_half_points=size,
            num_id=num_id,
            ilvl=ilvl,
            is_list_style=listish_name or num_id is not None,
        )
    return styles


def heading_level_from_style(style_id: str, name: str) -> int | None:
    for value in (style_id, name):
        match = re.fullmatch(r"heading\s*([1-9])", value.strip().lower())
        if match:
            return int(match.group(1))
    match = re.fullmatch(r"heading([1-9])", style_id.strip().lower())
    if match:
        return int(match.group(1))
    return None


def style_heading_level(style_id: str | None, styles: dict[str, StyleInfo]) -> int | None:
    seen: set[str] = set()
    current = style_id
    while current and current not in seen:
        seen.add(current)
        info = styles.get(current)
        if info is None:
            return None
        if info.heading_level is not None:
            return min(info.heading_level, 6)
        current = info.based_on
    return None


def style_size(style_id: str | None, styles: dict[str, StyleInfo]) -> int | None:
    seen: set[str] = set()
    current = style_id
    while current and current not in seen:
        seen.add(current)
        info = styles.get(current)
        if info is None:
            return None
        if info.size_half_points is not None:
            return info.size_half_points
        current = info.based_on
    return None


def style_num_pr(style_id: str | None, styles: dict[str, StyleInfo]) -> tuple[str | None, int | None]:
    seen: set[str] = set()
    current = style_id
    while current and current not in seen:
        seen.add(current)
        info = styles.get(current)
        if info is None:
            return None, None
        if info.num_id is not None or info.ilvl is not None:
            return info.num_id, info.ilvl
        current = info.based_on
    return None, None


def style_is_list(style_id: str | None, styles: dict[str, StyleInfo]) -> bool:
    seen: set[str] = set()
    current = style_id
    while current and current not in seen:
        seen.add(current)
        info = styles.get(current)
        if info is None:
            return False
        if info.is_list_style:
            return True
        current = info.based_on
    return False


def load_numbering(zf: zipfile.ZipFile) -> NumberingInfo:
    root = parse_xml(zf, "word/numbering.xml")
    if root is None:
        return NumberingInfo({}, {}, {}, {})
    num_to_abstract: dict[str, str] = {}
    abstract_levels: dict[str, dict[int, str]] = {}
    abstract_level_texts: dict[str, dict[int, str | None]] = {}
    style_links: dict[str, tuple[str, int]] = {}
    for abstract in root.findall(".//w:abstractNum", NS):
        abstract_id = attr(abstract, "abstractNumId")
        if abstract_id is None:
            continue
        levels: dict[int, str] = {}
        level_texts: dict[int, str | None] = {}
        for lvl in abstract.findall("w:lvl", NS):
            ilvl = int_attr(lvl, "ilvl")
            if ilvl is None:
                continue
            num_fmt = attr(lvl.find("w:numFmt", NS), "val") or "decimal"
            levels[ilvl] = num_fmt
            level_texts[ilvl] = attr(lvl.find("w:lvlText", NS), "val")
            p_style = attr(lvl.find("w:pStyle", NS), "val")
            if p_style:
                style_links[p_style] = (abstract_id, ilvl)
        abstract_levels[abstract_id] = levels
        abstract_level_texts[abstract_id] = level_texts
    for num in root.findall(".//w:num", NS):
        num_id = attr(num, "numId")
        abstract_id = attr(num.find("w:abstractNumId", NS), "val")
        if num_id and abstract_id:
            num_to_abstract[num_id] = abstract_id
    return NumberingInfo(num_to_abstract, abstract_levels, abstract_level_texts, style_links)


def num_pr_values(num_pr: ET.Element | None) -> tuple[str | None, int | None]:
    if num_pr is None:
        return None, None
    num_id = attr(num_pr.find("w:numId", NS), "val")
    ilvl = int_attr(num_pr.find("w:ilvl", NS), "val")
    return num_id, ilvl


def paragraph_props(p: ET.Element, styles: dict[str, StyleInfo], numbering: NumberingInfo) -> ParagraphProps:
    ppr = p.find("w:pPr", NS)
    props = ParagraphProps()
    if ppr is None:
        return props
    props.style_id = attr(ppr.find("w:pStyle", NS), "val")
    props.num_id, props.ilvl = num_pr_values(ppr.find("w:numPr", NS))
    style_num_id, style_ilvl = style_num_pr(props.style_id, styles)
    props.num_id = props.num_id or style_num_id
    props.ilvl = props.ilvl if props.ilvl is not None else style_ilvl
    if props.num_id is None and props.style_id in numbering.style_links:
        abstract_id, linked_ilvl = numbering.style_links[props.style_id]
        props.ilvl = props.ilvl if props.ilvl is not None else linked_ilvl
        for num_id, candidate_abstract_id in numbering.num_to_abstract.items():
            if candidate_abstract_id == abstract_id:
                props.num_id = num_id
                break
    ind = ppr.find("w:ind", NS)
    props.left_indent = int_attr(ind, "left") or int_attr(ind, "start")
    props.hanging_indent = int_attr(ind, "hanging")
    props.first_line_indent = int_attr(ind, "firstLine")
    props.has_tab_stop = ppr.find("w:tabs", NS) is not None
    return props


def iter_body_blocks(body: ET.Element) -> Iterable[ET.Element]:
    for child in body:
        if child.tag in {qn("w", "p"), qn("w", "tbl")}:
            yield child


def iter_paragraphs(el: ET.Element) -> Iterable[ET.Element]:
    if el.tag == qn("w", "p"):
        yield el
    for child in el:
        yield from iter_paragraphs(child)


def run_size(r: ET.Element) -> int | None:
    rpr = r.find("w:rPr", NS)
    if rpr is None:
        return None
    return int_attr(rpr.find("w:sz", NS), "val")


def run_text(r: ET.Element) -> str:
    pieces: list[str] = []
    for child in r:
        if child.tag == qn("w", "t"):
            pieces.append(child.text or "")
        elif child.tag == qn("w", "tab"):
            pieces.append("\t")
        elif child.tag in {qn("w", "br"), qn("w", "cr")}:
            pieces.append("\n")
    return "".join(pieces)


def paragraph_text_for_analysis(p: ET.Element) -> str:
    return "".join(run_text(r) for r in p.findall(".//w:r", NS)).strip()


def paragraph_size(p: ET.Element, props: ParagraphProps, styles: dict[str, StyleInfo]) -> int | None:
    weighted: dict[int, int] = {}
    for r in p.findall(".//w:r", NS):
        text = run_text(r)
        if not text.strip():
            continue
        size = run_size(r)
        if size is not None:
            weighted[size] = weighted.get(size, 0) + max(len(text.strip()), 1)
    if weighted:
        return max(weighted.items(), key=lambda item: (item[1], item[0]))[0]
    return style_size(props.style_id, styles)


def build_size_heading_map(
    body: ET.Element,
    styles: dict[str, StyleInfo],
    numbering: NumberingInfo,
    body_size: int,
) -> dict[int, int]:
    sizes: set[int] = set()
    for p in iter_paragraphs(body):
        props = paragraph_props(p, styles, numbering)
        if style_heading_level(props.style_id, styles) is not None:
            continue
        if list_info(props, styles, numbering, paragraph_text_for_analysis(p)) is not None:
            continue
        if not paragraph_text_for_analysis(p):
            continue
        size = paragraph_size(p, props, styles)
        if size is not None and size > body_size:
            sizes.add(size)
    return {size: min(index + 1, 6) for index, size in enumerate(sorted(sizes, reverse=True))}


def image_rel_ids(el: ET.Element) -> list[str]:
    rel_ids: list[str] = []
    for blip in el.findall(".//a:blip", NS):
        rel_id = blip.get(qn("r", "embed")) or blip.get(qn("r", "link"))
        if rel_id:
            rel_ids.append(rel_id)
    for image_data in el.findall(".//v:imagedata", NS):
        rel_id = image_data.get(qn("r", "id"))
        if rel_id:
            rel_ids.append(rel_id)
    return rel_ids


def first_run_prop(rpr: ET.Element, *names: str) -> ET.Element | None:
    for name in names:
        child = rpr.find(name, NS)
        if child is not None:
            return child
    return None


def is_bold_run(r: ET.Element) -> bool:
    rpr = r.find("w:rPr", NS)
    if rpr is None:
        return False
    bold = first_run_prop(rpr, "w:b", "w:bCs")
    if bold is None:
        return False
    return (attr(bold, "val") or "true").lower() not in {"0", "false", "off"}


def is_italic_run(r: ET.Element) -> bool:
    rpr = r.find("w:rPr", NS)
    if rpr is None:
        return False
    italic = first_run_prop(rpr, "w:i", "w:iCs")
    if italic is None:
        return False
    return (attr(italic, "val") or "true").lower() not in {"0", "false", "off"}


def is_underline_run(r: ET.Element) -> bool:
    rpr = r.find("w:rPr", NS)
    if rpr is None:
        return False
    underline = rpr.find("w:u", NS)
    if underline is None:
        return False
    return (attr(underline, "val") or "single").lower() not in {"0", "false", "off", "none"}


def is_strike_run(r: ET.Element) -> bool:
    rpr = r.find("w:rPr", NS)
    if rpr is None:
        return False
    strike = rpr.find("w:strike", NS)
    double_strike = rpr.find("w:dstrike", NS)
    marker = strike if strike is not None else double_strike
    if marker is None:
        return False
    return (attr(marker, "val") or "true").lower() not in {"0", "false", "off"}


def run_color(r: ET.Element) -> str | None:
    rpr = r.find("w:rPr", NS)
    if rpr is None:
        return None
    color = attr(rpr.find("w:color", NS), "val")
    if color is None:
        return None
    color = color.strip()
    if color.lower() in {"auto", "000000", "ffffff"}:
        return None
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", color):
        return None
    return f"#{color.lower()}"


def has_run_highlight(r: ET.Element) -> bool:
    rpr = r.find("w:rPr", NS)
    if rpr is None:
        return False
    highlight = rpr.find("w:highlight", NS)
    if highlight is not None:
        value = (attr(highlight, "val") or "").lower()
        if value not in {"", "none"}:
            return True
    shading = rpr.find("w:shd", NS)
    fill = (attr(shading, "fill") or "").lower()
    return fill not in {"", "auto", "ffffff"}


def escape_markdown_link_text(text: str) -> str:
    return text.replace("[", r"\[").replace("]", r"\]")


def escape_markdown_url(url: str) -> str:
    return url.replace(")", "%29")


def run_field_char_type(r: ET.Element) -> str | None:
    fld_char = r.find("w:fldChar", NS)
    if fld_char is None:
        return None
    return attr(fld_char, "fldCharType")


def run_instruction_text(r: ET.Element) -> str:
    return "".join(child.text or "" for child in r if child.tag == qn("w", "instrText"))


def parse_hyperlink_instruction(instruction: str) -> str | None:
    normalized = " ".join(instruction.split())
    if not re.search(r"\bHYPERLINK\b", normalized, flags=re.IGNORECASE):
        return None
    match = re.search(
        r'\bHYPERLINK\b\s+(?:(\\l)\s+)?(?:"([^"]+)"|“([^”]+)”|(\S+))',
        normalized,
        flags=re.IGNORECASE,
    )
    if match is None:
        return None
    target = next((group for group in match.groups()[1:] if group), "")
    if not target:
        return None
    if match.group(1):
        return f"#{target}"
    return target


def render_field_hyperlink(
    children: list[ET.Element],
    start_index: int,
    image_store: ImageStore,
    relationships: dict[str, Relationship],
) -> tuple[str | None, int]:
    instruction_parts: list[str] = []
    index = start_index + 1
    while index < len(children):
        child = children[index]
        if child.tag == qn("w", "r"):
            instruction_parts.append(run_instruction_text(child))
            field_type = run_field_char_type(child)
            if field_type == "separate":
                index += 1
                break
            if field_type == "end":
                return None, start_index + 1
        index += 1

    target = parse_hyperlink_instruction("".join(instruction_parts))
    if target is None:
        return None, start_index + 1

    display_nodes: list[ET.Element] = []
    while index < len(children):
        child = children[index]
        if child.tag == qn("w", "r") and run_field_char_type(child) == "end":
            index += 1
            break
        display_nodes.append(child)
        index += 1

    text = render_inline_nodes(display_nodes, image_store, relationships)
    if not text.strip():
        return "", index
    return f"[{escape_markdown_link_text(text)}]({escape_markdown_url(target)})", index


def render_inline(
    el: ET.Element,
    image_store: ImageStore,
    relationships: dict[str, Relationship],
) -> str:
    return render_inline_nodes(list(el), image_store, relationships)


def render_inline_nodes(
    children: list[ET.Element],
    image_store: ImageStore,
    relationships: dict[str, Relationship],
) -> str:
    rendered = ""
    index = 0
    while index < len(children):
        child = children[index]
        if child.tag == qn("w", "r"):
            if run_field_char_type(child) == "begin":
                fragment, next_index = render_field_hyperlink(children, index, image_store, relationships)
                if fragment is not None:
                    index = next_index
                else:
                    fragment = render_run(child, image_store)
                    index += 1
            else:
                fragment = render_run(child, image_store)
                index += 1
        elif child.tag == qn("w", "hyperlink"):
            fragment = render_hyperlink(child, image_store, relationships)
            index += 1
        else:
            index += 1
            continue
        if fragment.startswith("![](") and rendered and not rendered.endswith("\n"):
            rendered += "\n"
        rendered += fragment
    return merge_adjacent_markdown_wrappers(rendered)


def render_run(r: ET.Element, image_store: ImageStore) -> str:
    pieces: list[str] = []
    for child in r:
        if child.tag == qn("w", "t"):
            pieces.append(child.text or "")
        elif child.tag == qn("w", "tab"):
            pieces.append("\t")
        elif child.tag in {qn("w", "br"), qn("w", "cr")}:
            pieces.append("\n")
        elif child.tag in {qn("w", "drawing"), qn("w", "pict")}:
            for rel_id in image_rel_ids(child):
                name = image_store.materialize(rel_id)
                if name:
                    if pieces and not pieces[-1].endswith("\n"):
                        pieces.append("\n")
                    pieces.append(f"![](attachments/{name})")
                    pieces.append("\n")
    text = "".join(pieces)
    if text.strip() and not text.startswith("![]("):
        color = run_color(r)
        if color:
            text = wrap_color(text, color)
        if has_run_highlight(r):
            text = wrap_highlight(text)
        if is_italic_run(r):
            text = wrap_italic(text)
        if is_strike_run(r):
            text = wrap_strike(text)
        if is_bold_run(r) or is_underline_run(r):
            text = wrap_bold(text)
    return text


def render_hyperlink(
    hyperlink: ET.Element,
    image_store: ImageStore,
    relationships: dict[str, Relationship],
) -> str:
    text = render_inline(hyperlink, image_store, relationships)
    rel_id = hyperlink.get(qn("r", "id"))
    anchor = attr(hyperlink, "anchor")
    target = None
    if rel_id:
        rel = relationships.get(rel_id)
        if rel is not None and rel.rel_type == HYPERLINK_REL_TYPE:
            target = rel.target
    elif anchor:
        target = f"#{anchor}"
    if target and text.strip():
        return f"[{escape_markdown_link_text(text)}]({escape_markdown_url(target)})"
    return text


def wrap_bold(text: str) -> str:
    if is_wrapped_by_markdown(text, "**", "**"):
        return text
    leading = text[: len(text) - len(text.lstrip())]
    trailing = text[len(text.rstrip()) :]
    core = text.strip()
    if not core:
        return text
    return f"{leading}**{core}**{trailing}"


def wrap_italic(text: str) -> str:
    return wrap_markdown(text, "*", "*")


def wrap_strike(text: str) -> str:
    return wrap_markdown(text, "~~", "~~")


def wrap_highlight(text: str) -> str:
    return wrap_markdown(text, "==", "==")


def wrap_markdown(text: str, opener: str, closer: str) -> str:
    if is_wrapped_by_markdown(text, opener, closer):
        return text
    leading = text[: len(text) - len(text.lstrip())]
    trailing = text[len(text.rstrip()) :]
    core = text.strip()
    if not core:
        return text
    return f"{leading}{opener}{core}{closer}{trailing}"


def is_wrapped_by_markdown(text: str, opener: str, closer: str) -> bool:
    stripped = text.strip()
    return stripped.startswith(opener) and stripped.endswith(closer) and len(stripped) > len(opener) + len(closer)


def wrap_color(text: str, color: str) -> str:
    leading = text[: len(text) - len(text.lstrip())]
    trailing = text[len(text.rstrip()) :]
    core = text.strip()
    if not core:
        return text
    return f'{leading}<span style="color:{color}">{html.escape(core)}</span>{trailing}'


def strip_markdown_bold(text: str) -> str:
    return re.sub(r"\*\*([^*\n]+)\*\*", r"\1", text)


def merge_adjacent_markdown_wrappers(text: str) -> str:
    for marker in ("**", "==", "~~"):
        text = merge_adjacent_wrapper(text, marker)
    return text


def merge_adjacent_wrapper(text: str, marker: str) -> str:
    escaped = re.escape(marker)
    content = rf"((?:(?!{escaped}|\n).)*?)"
    pattern = re.compile(escaped + content + escaped + escaped + content + escaped)
    previous = None
    while previous != text:
        previous = text
        text = pattern.sub(lambda match: f"{marker}{match.group(1)}{match.group(2)}{marker}", text)
    return text


def list_info(
    props: ParagraphProps,
    styles: dict[str, StyleInfo],
    numbering: NumberingInfo,
    text: str,
) -> tuple[int, bool] | None:
    if props.num_id is not None:
        ilvl = props.ilvl if props.ilvl is not None else 0
        num_fmt = number_format(props.num_id, ilvl, numbering)
        lvl_text = number_level_text(props.num_id, ilvl, numbering)
        return ilvl, is_ordered_numbering(num_fmt, lvl_text)
    if style_is_list(props.style_id, styles):
        ilvl = props.ilvl if props.ilvl is not None else indentation_level(props)
        return ilvl, False
    if has_structural_indent(props, text):
        return indentation_level(props, text), False
    return None


def number_format(num_id: str, ilvl: int, numbering: NumberingInfo) -> str:
    abstract_id = numbering.num_to_abstract.get(num_id)
    if abstract_id is None:
        return "decimal"
    levels = numbering.abstract_levels.get(abstract_id, {})
    return levels.get(ilvl) or levels.get(0) or "decimal"


def number_level_text(num_id: str, ilvl: int, numbering: NumberingInfo) -> str | None:
    abstract_id = numbering.num_to_abstract.get(num_id)
    if abstract_id is None:
        return None
    levels = numbering.abstract_level_texts.get(abstract_id, {})
    if ilvl in levels:
        return levels[ilvl]
    return levels.get(0)


def is_ordered_numbering(
    num_fmt: str,
    lvl_text: str | None,
) -> bool:
    if num_fmt == "bullet":
        return False
    ordered_formats = {
        "decimal",
        "decimalZero",
        "upperRoman",
        "lowerRoman",
        "upperLetter",
        "lowerLetter",
        "ordinal",
        "cardinalText",
        "ordinalText",
        "hex",
        "chicago",
        "ideographDigital",
        "japaneseCounting",
        "aiueo",
        "iroha",
        "decimalFullWidth",
        "decimalHalfWidth",
        "japaneseLegal",
        "japaneseDigitalTenThousand",
        "decimalEnclosedCircle",
        "decimalFullWidth2",
        "aiueoFullWidth",
        "irohaFullWidth",
        "decimalZero",
    }
    if num_fmt not in ordered_formats:
        return False
    return bool(lvl_text and re.search(r"%\d+", lvl_text))


def has_structural_indent(props: ParagraphProps, text: str) -> bool:
    if text.startswith("\t"):
        return True
    if props.left_indent is None:
        return False
    has_hanging_or_first = props.hanging_indent is not None or props.first_line_indent is not None
    return props.left_indent >= 360 and (has_hanging_or_first or props.has_tab_stop)


def indentation_level(props: ParagraphProps, text: str = "") -> int:
    if text.startswith("\t"):
        return max(0, len(text) - len(text.lstrip("\t")))
    if props.left_indent is None:
        return 0
    return max(0, round(props.left_indent / 720) - 1)


def normalize_special_markers(text: str) -> str:
    lines = text.splitlines() or [text]
    normalized: list[str] = []
    for line in lines:
        stripped = line.strip()
        if re.fullmatch(r"~{4,}", stripped):
            normalized.append("---")
        elif stripped.startswith(">>"):
            normalized.append("> " + stripped[2:].lstrip())
        else:
            normalized.append(line)
    return "\n".join(normalized)


def format_list_item(text: str, level: int, ordered: bool) -> str:
    text = text.lstrip("\t").strip()
    marker = "1." if ordered else "-"
    indent = ("   " if ordered else "  ") * max(level, 0)
    continuation = indent + " " * (len(marker) + 1)
    lines = text.splitlines() or [""]
    first = f"{indent}{marker} {lines[0].lstrip()}"
    if len(lines) == 1:
        return first
    return "\n".join([first] + [continuation + line for line in lines[1:]])


def render_paragraph(
    p: ET.Element,
    styles: dict[str, StyleInfo],
    numbering: NumberingInfo,
    image_store: ImageStore,
    size_heading_map: dict[int, int],
) -> str:
    props = paragraph_props(p, styles, numbering)
    raw = render_inline(p, image_store, image_store.relationships).strip("\n")
    if not raw.strip():
        return ""
    text = merge_adjacent_markdown_wrappers(normalize_special_markers(raw))
    native_heading = style_heading_level(props.style_id, styles)
    if native_heading is not None:
        heading_text = strip_markdown_bold(" ".join(text.strip().splitlines()))
        return f"{'#' * native_heading} {heading_text}"
    info = list_info(props, styles, numbering, raw)
    if info is not None:
        level, ordered = info
        return format_list_item(text, level, ordered)
    size = paragraph_size(p, props, styles)
    if size is not None and size in size_heading_map:
        heading_text = strip_markdown_bold(" ".join(text.strip().splitlines()))
        return f"{'#' * size_heading_map[size]} {heading_text}"
    return text.rstrip()


def render_table(
    tbl: ET.Element,
    styles: dict[str, StyleInfo],
    numbering: NumberingInfo,
    image_store: ImageStore,
    size_heading_map: dict[int, int],
) -> str:
    rows: list[list[str]] = []
    for tr in tbl.findall("w:tr", NS):
        cells: list[str] = []
        for tc in tr.findall("w:tc", NS):
            parts: list[str] = []
            for child in tc:
                if child.tag == qn("w", "p"):
                    rendered = render_paragraph(child, styles, numbering, image_store, size_heading_map)
                    if rendered.strip():
                        parts.append(rendered.strip())
                elif child.tag == qn("w", "tbl"):
                    nested = render_table(child, styles, numbering, image_store, size_heading_map)
                    if nested.strip():
                        parts.append(nested.strip())
            cells.append(escape_table_cell(" / ".join(parts)))
        if cells:
            rows.append(cells)
    if not rows:
        return ""
    width = max(len(row) for row in rows)
    padded = [row + [""] * (width - len(row)) for row in rows]
    separator = ["---"] * width
    rendered_rows = [markdown_table_row(padded[0]), markdown_table_row(separator)]
    rendered_rows.extend(markdown_table_row(row) for row in padded[1:])
    return "\n".join(rendered_rows)


def escape_table_cell(value: str) -> str:
    return value.replace("\\", "\\\\").replace("|", "\\|").replace("\n", " ")


def markdown_table_row(cells: list[str]) -> str:
    return "| " + " | ".join(cells) + " |"


def choose_output_dir(docx_path: Path, output_dir: Path | None, overwrite: bool) -> Path:
    if output_dir is not None:
        if output_dir.exists() and any(output_dir.iterdir()) and not overwrite:
            raise SystemExit(f"Output directory already exists and is not empty: {output_dir}")
        return output_dir
    base = docx_path.with_name(f"{docx_path.stem}_markdown")
    candidate = base
    index = 2
    while candidate.exists():
        candidate = base.with_name(f"{base.name}_{index}")
        index += 1
    return candidate


def convert_docx(
    docx_path: Path,
    output_dir: Path | None = None,
    make_zip: bool = False,
    overwrite: bool = False,
    body_size_pt: float = 10.5,
) -> tuple[Path, Path, Path | None]:
    if not docx_path.exists():
        raise SystemExit(f"Input file not found: {docx_path}")
    if docx_path.suffix.lower() != ".docx":
        raise SystemExit("Input must be a .docx file.")
    output = choose_output_dir(docx_path, output_dir, overwrite)
    if overwrite and output.exists():
        shutil.rmtree(output)
    stale_zip = output.with_suffix(".zip")
    if overwrite and not make_zip and stale_zip.exists():
        stale_zip.unlink()
    attachments_dir = output / "attachments"
    output.mkdir(parents=True, exist_ok=True)
    attachments_dir.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(docx_path) as zf:
        document = parse_xml(zf, "word/document.xml")
        if document is None:
            raise SystemExit("Could not find word/document.xml in the DOCX.")
        body = document.find("w:body", NS)
        if body is None:
            raise SystemExit("Could not find the Word document body.")
        relationships = load_relationships(zf, "word/_rels/document.xml.rels", "word/document.xml")
        styles = load_styles(zf)
        numbering = load_numbering(zf)
        body_size_half_points = round(body_size_pt * 2)
        size_heading_map = build_size_heading_map(body, styles, numbering, body_size_half_points)
        image_store = ImageStore(zf, relationships, attachments_dir)
        blocks: list[str] = []
        for block in iter_body_blocks(body):
            if block.tag == qn("w", "p"):
                blocks.append(render_paragraph(block, styles, numbering, image_store, size_heading_map))
            elif block.tag == qn("w", "tbl"):
                blocks.append(render_table(block, styles, numbering, image_store, size_heading_map))

    markdown = normalize_special_markers(merge_adjacent_markdown_wrappers("\n\n".join(blocks))).rstrip() + "\n"
    markdown_path = output / f"{docx_path.stem}.md"
    markdown_path.write_text(markdown, encoding="utf-8")
    zip_path: Path | None = None
    if make_zip:
        zip_path = output.with_suffix(".zip")
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for path in sorted(output.rglob("*")):
                if path.is_file():
                    archive.write(path, path.relative_to(output))
    return output, markdown_path, zip_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert a Word .docx file to Markdown with extracted images.")
    parser.add_argument("docx", type=Path, help="Input .docx file")
    parser.add_argument("--output-dir", type=Path, help="Output package directory")
    parser.add_argument("--zip", action="store_true", help="Also create a zip archive")
    parser.add_argument("--no-zip", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--overwrite", action="store_true", help="Overwrite an existing explicit output directory")
    parser.add_argument("--body-size-pt", type=float, default=10.5, help="Body font size baseline in points")
    args = parser.parse_args()

    folder_path, markdown_path, zip_path = convert_docx(
        args.docx,
        output_dir=args.output_dir,
        make_zip=args.zip and not args.no_zip,
        overwrite=args.overwrite,
        body_size_pt=args.body_size_pt,
    )
    print(f"Folder: {folder_path}")
    print(f"Markdown: {markdown_path}")
    if zip_path:
        print(f"Zip: {zip_path}")


if __name__ == "__main__":
    main()
