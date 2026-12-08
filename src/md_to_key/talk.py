"""Compile a talk script written in Markdown into a Keynote deck.

    md-to-key build TALK.md        TALK.md -> TALK.key beside it, with the .pptx, .pdf and
                                   PNG previews in .md-to-key/TALK/
    md-to-key pptx TALK.md         stop after writing the .pptx
    md-to-key pull TALK.md         copy the edits made in TALK.key into TALK.md
    md-to-key lint TALK.md         report slides that break the house rules
    md-to-key time TALK.md [WPM]   spoken time per slide, against <!-- 1m 15s --> checkpoints
    md-to-key notes-export DOC     print the presenter notes of an open Keynote document as Markdown
    md-to-key notes-import DOC MD  write notes edited in that Markdown back into the document

Source format, one file for the whole talk:

    ---
    title: "Name: rest of title"  front matter; a title adds a cover slide, and the content
    style: talk.style.toml        before the first heading belongs to the cover; a style
    ---                           names a stylesheet read on top of style.toml
    ## Section                    footer label for the slides that follow
    ## Section {.divider}         the same, with a slide that shows the section's name and holds
                                  the content up to the next heading
    ## Section {.unnumbered}      footer label for slides after the talk that have no page number
                                  and stay out of the slide count
    ### **Keyword** rest of title one slide; **bold** marks the keyword
    > - body text                 Markdown paragraphs and lists in the body placeholder; on the
                                  cover and on a divider, lines below the title
    | A | B |                     table below the body text
    ```scene ... ```              shapes and arrows, see SCENE below
    ```python {#id KIND @x,y caption="PySpec" numbers}   code panel, highlighted, at the size of KIND if given
    anything else                 presenter notes, i.e. the spoken script

SCENE lines:

    ...                                   first line only: inherit the previous slide's
                                          scene and join the two slides with a dissolve
    ID[,ID] [KIND] ["TEXT"] [@X,Y] [WxH] [FLAGS] [key=value]
                                          create the object, or update it if ID exists
    -ID[,ID]                              remove objects and their arrows
    A[,A] -> B[,B] [STYLE...] [key=value] arrow; several ends share one bend
    A -- B                                same without a head
    -A -> B                               remove that arrow

KINDS and arrow STYLES come from the stylesheet, style.toml beside this file.
FLAGS: mono square top left bold
KEYS:  right-of= left-of= below= above= gap=  in=FRAME  cx= cy=  on=ID match="substring" line=N[-M]
       label="NAME" (infer)  out=SIDE[:pos] in=SIDE[:pos] bend=N  (arrows)
TEXT:  **bold** *italic* `code` _{sub} $math$ $$display math$$ [text]{.color-or-kind} [text](url) \\n

Box sizes default to the text they hold, so text never shrinks to fit.
"""
from __future__ import annotations

import argparse
import copy
import dataclasses
import functools
import hashlib
import os
import pathlib
import plistlib
import re
import subprocess
import sys
import types

from lxml import etree
from PIL import ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.parts.slide import SlideLayoutPart
from pptx.shapes.shapetree import SlideShapes
from pptx.util import Emu, Pt

from . import keyfile, latex
from .style import Kind, Style, StyleError
from .style import load as load_style

HERE = pathlib.Path(__file__).resolve().parent
TEMPLATE = HERE / "assets" / "basic-white.pptx"
KEYNOTE_IDS = ("com.apple.Keynote", "com.apple.iWork.Keynote")  # Keynote Creator Studio, then the App Store Keynote
APP_FOLDERS = (pathlib.Path("/Applications"), pathlib.Path.home() / "Applications")

FLAGS = {"mono", "square", "top", "left", "bold"}
RELATIONS = ("right-of", "left-of", "below", "above", "in")  # keys that place an object relative to another
CELL_SLACK = 4  # Keynote wraps cell text that fills its column exactly

# ---------------------------------------------------------------- text runs

_font_cache: dict = {}


def font(style: Style, face: str, pt: float) -> ImageFont.FreeTypeFont:
    f = style.fonts[face]
    key = (f.file, f.index, pt)
    if key not in _font_cache:
        _font_cache[key] = ImageFont.truetype(f.file, pt, index=f.index)
    return _font_cache[key]


@dataclasses.dataclass
class Run:
    text: str  # LaTeX source when math is set
    face: str
    color: str
    sub: bool = False
    math: str | None = None  # "inline" for $...$, "display" for $$...$$
    sup: bool = False
    link: str | None = None  # the web address that a click on the text opens


SUB_SHIFT = 0.25  # how far a subscript sits below the baseline, as a fraction of the text size
SUP_SHIFT = 0.30  # how far a superscript sits above the baseline

KEYWORDS = {
    "if", "else", "elif", "def", "return", "for", "in", "not", "and", "or", "assert",
    "while", "rule", "relation", "def", "var", "syntax", "otherwise", "let", "None", "True", "False",
}
TOKEN = re.compile(r"(?P<ws>\s+)|(?P<cmt>#.*)|(?P<dash>--)|(?P<word>[A-Za-z_][A-Za-z0-9_]*)|(?P<num>\d+)|(?P<br>[\[\](){}])|(?P<op>.)")


def highlight(code: str, style: Style, face: str = "mono", base: str | None = None) -> list[Run]:
    """Color code with the colors of the stylesheet's [code] table: keywords, names, brackets, plain."""
    colors = style.code
    base = base or style.colors["ink"]
    runs: list[Run] = []
    prev = ""
    for m in TOKEN.finditer(code):
        kind, tok = m.lastgroup, m.group()
        if kind == "cmt" or kind == "br":
            color = colors.punctuation
        elif kind == "dash" or (kind == "word" and tok in KEYWORDS):
            color = colors.keyword
        elif kind == "word" and (prev in {".", "rule", "def", "relation"} or (tok.isupper() and len(tok) > 1)):
            color = colors.name
        elif kind == "op" and tok == ".":
            color = colors.name
        else:
            color = base
        if kind != "ws":
            prev = tok
        if runs and runs[-1].color == color and runs[-1].face == face:
            runs[-1].text += tok
        else:
            runs.append(Run(tok, face, color))
    return runs


INLINE_MATH = r"(?<![\\$])\$(?P<x>[^\s$](?:[^$\\]|\\.)*?)(?<!\s)\$(?!\d)"  # $inline math$
INLINE = re.compile(
    INLINE_MATH
    + r"|\*\*\*(?P<bi>.+?)\*\*\*"                                # ***bold italic***
    r"|\*\*(?P<b>.+?)\*\*"                                     # **bold**
    r"|`(?P<m>[^`]+)`"                                         # `code`
    r"|_\{(?P<s>[^}]+)\}"                                      # _{subscript}
    r"|\[(?P<label>(?:[^\[\]]|\[[^\]]*\])+)\]\((?P<url>[^)\s]+)\)"  # [text](url), whose text may hold [text]{.name}
    r"|\[(?P<span>[^\]]+)\]\{\.(?P<cls>[\w-]+)\}"              # [text]{.name}, in a color or a kind's text color
    r"|(?<![\w*\\])\*(?=[^\s*])(?P<i>.+?)(?<=[^\s*])\*(?!\*)"     # *italic*, which may end inside a word
    r"|(?<![\w\\])_(?=[^\s_{])(?P<u>[^_]+?)(?<=\S)_(?!\w)")       # _italic_


def emphasized(face: str, bold: bool, italic: bool) -> str:
    """The face for FACE set in bold, in italic, or both. Code text has no italic face."""
    if face.startswith("mono"):
        return "monobold" if bold or face == "monobold" else face
    bold = bold or face in ("bold", "bolditalic")
    italic = italic or face.endswith("italic")
    if bold:
        return "bolditalic" if italic else "bold"
    if italic:
        return "mediumitalic" if face.startswith("medium") else "italic"
    return face


def parse_inline(text: str, face: str, color: str, style: Style, mono: bool = False) -> list[Run]:
    """**bold**, *italic* or _italic_, ***both***, `code`, _{subscript}, $math$, [text]{.name} in a color of the
    stylesheet or in the text color of a kind, and [text](url), a link to a web address. A whole text written as
    $$math$$ is a display equation. Plain spans in a mono object are highlighted, and `*` in a mono object is not
    italic."""
    if m := DISPLAY_MATH.fullmatch(text.strip()):
        return [Run(m.group(1).strip(), face, color, math="display")]
    runs: list[Run] = []
    pos = 0

    def plain(s: str):
        if not s:
            return
        runs.extend(highlight(s, style, face, color) if mono else [Run(s, face, color)])

    for m in INLINE.finditer(text):
        italic = m.group("i") or m.group("u")
        if mono and (italic or m.group("bi")):
            continue
        plain(text[pos:m.start()])
        if m.group("x") is not None:
            runs.append(Run(m.group("x"), face, color, math="inline"))
        elif m.group("bi") is not None:
            runs.extend(parse_inline(m.group("bi"), emphasized(face, True, True), color, style))
        elif m.group("b") is not None and mono:
            runs.append(Run(m.group("b"), "monobold", color))
        elif m.group("b") is not None:
            runs.extend(parse_inline(m.group("b"), emphasized(face, True, False), color, style))
        elif m.group("m") is not None:
            runs.extend(highlight(m.group("m"), style, "mono", color))
        elif m.group("s") is not None:
            runs.append(Run(m.group("s"), face, color, sub=True))
        elif m.group("url") is not None:
            runs.extend(dataclasses.replace(r, link=m.group("url"))
                        for r in parse_inline(m.group("label"), face, color, style, mono))
        elif m.group("span") is not None:
            cls = m.group("cls")
            span_color = style.colors.get(cls) or (style.kinds[cls].color if cls in style.kinds else None)
            if span_color is None:
                plain(m.group())
            else:
                runs.extend(parse_inline(m.group("span"), face, span_color, style, mono))
        else:
            runs.extend(parse_inline(italic, emphasized(face, False, True), color, style, mono))
        pos = m.end()
    plain(text[pos:])
    return runs


DISPLAY_MATH = re.compile(r"\$\$((?:(?!\$\$).)+)\$\$", re.S)


def split_lines(text: str) -> list[str]:
    """The lines of a scene text, which `\\n` separates outside math."""
    math = [m.span() for m in DISPLAY_MATH.finditer(text)]
    math += [m.span() for m in re.finditer(INLINE_MATH, text) if not any(a <= m.start() < b for a, b in math)]
    lines, start = [], 0
    for m in re.finditer(r"\\n", text):
        if not any(a <= m.start() < b for a, b in math):
            lines.append(text[start:m.start()])
            start = m.end()
    return lines + [text[start:]]


def math_spans(text: str) -> list[str]:
    """The LaTeX source of each $math$ and $$math$$ in TEXT."""
    if m := DISPLAY_MATH.fullmatch(text.strip()):
        return [m.group(1)]
    return [m.group("x") for m in INLINE.finditer(text) if m.group("x")]


def span_classes(text: str) -> list[str]:
    """The kind or color names of the [text]{.name} spans in TEXT."""
    return [m.group("cls") for m in INLINE.finditer(text) if m.group("cls")]


def run_width(r: Run, pt: float, style: Style) -> float:
    if r.math:
        return latex.measure(r.text, pt)[0]
    return font(style, r.face, pt * (0.67 if r.sub or r.sup else 1)).getlength(r.text)


def without_math(runs: list[Run]) -> list[Run]:
    """RUNS with each equation written as text, for places where Keynote drops equations."""
    out = []
    for r in runs:
        if not r.math:
            out.append(r)
            continue
        for text, script, italic in latex.plain(r.text):
            face = emphasized(r.face, False, True) if italic else r.face
            out.append(Run(text, face, r.color, sub=script == "sub", sup=script == "sup", link=r.link))
    return out


def runs_width(runs: list[Run], pt: float, style: Style) -> float:
    return sum(run_width(r, pt, style) for r in runs)


def line_height(runs: list[Run], pt: float, pitch: float) -> float:
    """Height of a line of RUNS: the pitch, or the height of a taller equation in the line."""
    return max([pitch] + [latex.measure(r.text, pt)[1] * 1.15 for r in runs if r.math])


def vertical_metrics(style: Style, face: str, pt: float) -> tuple[float, float, float]:
    """The ascent, the descent, and the line gap of FACE at size PT."""
    f = font(style, face, 1000).font
    return f.ascent * pt / 1000, f.descent * pt / 1000, (f.height - f.ascent - f.descent) * pt / 1000


def overhang(runs: list[Run], pt: float, pitch: float, style: Style) -> float:
    """How far the lowest glyph of a line of RUNS reaches below the line, when the line is PITCH tall. Keynote puts the
    baseline of such a line below its top by the ascent and half the line gap of the regular face, so code text or a
    subscript can reach below the line."""
    ascent, _, gap = vertical_metrics(style, "regular", pt)
    depth = max((vertical_metrics(style, r.face, pt)[1] + (SUB_SHIFT * pt if r.sub else 0) for r in runs), default=0)
    return max(0.0, ascent + gap / 2 + depth - pitch)


# ---------------------------------------------------------------- model


@dataclasses.dataclass
class Obj:
    id: str
    kind: str = "box"
    text: str = ""
    x: float | None = None
    y: float | None = None
    w: float | None = None
    h: float | None = None
    flags: set = dataclasses.field(default_factory=set)
    keys: dict = dataclasses.field(default_factory=dict)
    # talk line that last set each kind of placement token: new, @, size, rel, gap, cx, cy
    token_lines: dict = dataclasses.field(default_factory=dict)

    def look(self, style: Style) -> Kind:
        return style.kinds[self.kind]

    def is_mono(self, style: Style) -> bool:
        return "mono" in self.flags or self.look(style).mono

    def pt(self, style: Style) -> float:
        return self.look(style).size or (style.code.size if self.is_mono(style) else style.text.size)

    def pitch(self, style: Style) -> float:
        """Line height: the pitch of [code] or [text], scaled to the object's text size."""
        base = style.code if self.is_mono(style) else style.text
        return base.pitch * self.pt(style) / base.size

    def lines(self, style: Style) -> list[list[Run]]:
        look = self.look(style)
        face = "mono" if self.is_mono(style) else "bold" if "bold" in self.flags else look.face
        if look.math and self.text:
            return [[Run(self.text, face, look.color, math="display")]]
        return [parse_inline(t, face, look.color, style, self.is_mono(style))
                for t in split_lines(self.text)] if self.text else []

    @property
    def cx(self):
        return self.x + self.w / 2

    @property
    def cy(self):
        return self.y + self.h / 2

    def row_top(self, row: int, style: Style) -> float:
        """Top of text line ROW. The lines are centered vertically, and an inference bar sits above the last."""
        n = len(split_lines(self.text)) if self.text else 0
        gap = style.objects.infer_gap if self.look(style).rule else 0
        pitch = self.pitch(style)
        return self.cy - (n * pitch + gap) / 2 + row * pitch + (gap if row == n - 1 else 0)


@dataclasses.dataclass
class Code:
    id: str
    lang: str
    source: str
    x: float | None = None  # the slide margin when None
    y: float = 400
    caption: str = ""
    numbers: bool | None = None  # line numbers in a gutter; None for the stylesheet's [code] numbers
    kind: str | None = None  # the kind whose size the panel is drawn at
    w: float | None = None
    h: float | None = None
    line: int = 0  # talk line of the opening fence
    end: int = 0  # talk line of the closing fence

    def look(self, style: Style) -> types.SimpleNamespace:
        """The [code] settings that draw the panel. A kind with a size draws the whole panel at that size: each length
        in CODE_LENGTHS is scaled by the kind's size over the size of [code]."""
        size = style.kinds[self.kind].size if self.kind else 0
        if not size:
            return style.code
        scale = size / style.code.size
        return types.SimpleNamespace(**{**vars(style.code),
                                        **{k: getattr(style.code, k) * scale for k in CODE_LENGTHS}})


CODE_LENGTHS = ("size", "pitch", "radius", "pad", "caption_size", "caption_top", "caption_height", "mark_pad_x",
                "mark_pad_y", "gutter_gap", "gutter_rule_width")


@dataclasses.dataclass
class Table:
    header: list[str] | None  # None when every header cell is empty
    aligns: list[str]  # "l", "ctr" or "r" per column
    rows: list[list[str]]
    x: float = 0
    y: float = 0
    lines: tuple[int, int] = (0, 0)  # first and last talk line of the table
    cells: list = dataclasses.field(default_factory=list)  # runs per line per cell of each row in shown_rows
    highlights: set = dataclasses.field(default_factory=set)  # (row, column) of cells written as ==text==
    total: bool = False  # whether the last row is a total row, one whose cells with text are wholly bold
    widths: list[float] = dataclasses.field(default_factory=list)
    heights: list[float] = dataclasses.field(default_factory=list)

    @property
    def shown_rows(self) -> list[list[str]]:
        """The rows of cells that the slide shows, the header first when the table has one."""
        return ([self.header] if self.header else []) + self.rows

    @property
    def w(self):
        return sum(self.widths)

    @property
    def h(self):
        return sum(self.heights)


@dataclasses.dataclass
class Paragraph:
    """One paragraph of the body: lines of markup that line breaks separate, at a list level, with a bullet, a
    number, or neither. Keynote starts a new paragraph on Return and a new line on Shift-Return."""

    lines: list[str]
    level: int = 0  # list nesting, 0 for the outermost list
    marker: str | None = None  # "bullet", "number", or None
    start: int = 1  # first number of a numbered list
    number_style: str = "arabicPeriod"  # "arabicPeriod" for 1. and "arabicParenR" for 1)
    in_item: bool = False  # a paragraph without a marker inside a list item, indented to the item's text
    after_blank: bool = False  # a list item that a blank line separates from the paragraph above it


@dataclasses.dataclass
class Edge:
    src: str
    dst: str
    head: bool = True
    style: str = ""
    keys: dict = dataclasses.field(default_factory=dict)
    line: int = 0  # talk line that declared the arrow


@dataclasses.dataclass
class Slide:
    title: str
    section: str
    line: int
    body: list = dataclasses.field(default_factory=list)
    notes: list = dataclasses.field(default_factory=list)
    body_lines: list = dataclasses.field(default_factory=list)  # talk line of each body line
    note_lines: list = dataclasses.field(default_factory=list)  # talk line of each line of notes
    scene: list = dataclasses.field(default_factory=list)  # (talk line, text) of each scene line
    codes: list = dataclasses.field(default_factory=list)
    tables: list = dataclasses.field(default_factory=list)
    objs: dict = dataclasses.field(default_factory=dict)
    edges: list = dataclasses.field(default_factory=list)
    continues: bool = False
    checkpoint: int | None = None  # planned elapsed seconds at the end of this slide
    cover: bool = False  # the title slide made from the front matter
    divider: bool = False  # the slide of a section heading marked {.divider}
    unnumbered: bool = False  # a slide of a {.unnumbered} section, without a page number and out of the slide count

    @property
    def centered(self) -> bool:
        """Whether the slide sets its title and its `>` lines as one block in the middle, as the cover does."""
        return self.cover or self.divider


# ---------------------------------------------------------------- parsing

FENCE = re.compile(r"^```\s*(\w+)?\s*(\{.*\})?\s*$")
CHECKPOINT = re.compile(r"<!--\s*(?:(\d+)m)?\s*(?:(\d+)s)?\s*-->")
TOK = re.compile(r'(?:[^\s"]*"(?:[^"\\]|\\.)*")+[^\s"]*|\S+')
PROPERTY = re.compile(r"^([\w-]+):\s*(.*)$")
HIGHLIGHT = re.compile(r"==(.+)==")
TABLE_DELIMITER = re.compile(r"^\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?\s*$")
SECTION_ATTRIBUTES = re.compile(r"\s\{([^{}]*)\}\s*$")  # after a space, so that a [text]{.color} span stays text


def parse_front_matter(lines: list[str]) -> tuple[dict[str, str], int]:
    """The `key: value` properties between the opening `---` lines, and the index of the line after them."""
    if not lines or lines[0].strip() != "---":
        return {}, 0
    end = next((k for k in range(1, len(lines)) if lines[k].strip() == "---"), None)
    if end is None:
        return {}, 0
    props = {}
    for ln in lines[1:end]:
        if m := PROPERTY.match(ln):
            value = m.group(2).strip()
            if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
                value = value[1:-1]
            props[m.group(1)] = value
    return props, end + 1


@dataclasses.dataclass(frozen=True)
class SectionHeading:
    """A `## ` line of the talk."""

    name: str
    line: int
    divider: bool  # marked {.divider}, so the section starts with a slide that shows the section's name
    unnumbered: bool  # marked {.unnumbered}, so the section's slides have no page number


def parse_section(text: str, line: int, errors: list[str]) -> SectionHeading:
    """The section heading whose text after `## ` is TEXT, on talk line LINE. ERRORS gets the attributes that sections
    do not have, and attributes written in more than one pair of braces."""
    name, attributes, groups = text, [], 0
    while m := SECTION_ATTRIBUTES.search(name):
        name, attributes, groups = name[:m.start()], m.group(1).split() + attributes, groups + 1
    if groups > 1:
        errors.append(f"line {line}: write the attributes of a section heading in one pair of braces, such as "
                      "{.divider .unnumbered}")
    errors += [f"line {line}: a section heading takes only {{.divider}} and {{.unnumbered}}, so {a!r} is unknown"
               for a in attributes if a not in (".divider", ".unnumbered")]
    return SectionHeading(name.strip(), line, divider=".divider" in attributes,
                          unnumbered=".unnumbered" in attributes)


def section_line(name: str, *, divider: bool, unnumbered: bool) -> str:
    """The `## ` line of a section named NAME, in the form that parse_section reads."""
    attributes = [a for a, on in ((".divider", divider), (".unnumbered", unnumbered)) if on]
    return f"## {name} {{{' '.join(attributes)}}}" if attributes else f"## {name}"


def parse(src: str, errors: list[str]) -> list[Slide]:
    """The slides of the talk SRC. ERRORS gets each level-1 heading, each unknown section attribute, each numbered
    section after an unnumbered one, the first line of text under each section heading that has no slide of its
    own, and each table with no cells to show."""
    slides: list[Slide] = []
    heading = SectionHeading("", 0, divider=False, unnumbered=False)  # the section of the slides read next
    first_unnumbered: SectionHeading | None = None
    lines = src.split("\n")  # pull numbers lines the same way, and splitlines also breaks at characters such as \x1d
    props, i = parse_front_matter(lines)
    current = None  # the slide that the text read next belongs to
    if props.get("title"):
        current = Slide(props["title"], "", 1, cover=True)
        slides.append(current)
    homeless = False  # whether the text read next sits under a section heading without a divider slide
    while i < len(lines):
        ln = lines[i]
        if ln.startswith("### "):
            current = Slide(ln[4:].strip(), heading.name, i + 1, unnumbered=heading.unnumbered)
            slides.append(current)
            homeless = False
        elif ln.startswith("## "):
            heading = parse_section(ln[3:], i + 1, errors)
            if heading.unnumbered and first_unnumbered is None:
                first_unnumbered = heading
            elif first_unnumbered is not None and not heading.unnumbered:
                errors.append(f"line {i + 1}: section {heading.name!r} follows the unnumbered section "
                              f"{first_unnumbered.name!r}. Keynote numbers slides by position, so mark it "
                              f"{{.unnumbered}} or move it above line {first_unnumbered.line}.")
            current = (Slide(heading.name, heading.name, i + 1, divider=True, unnumbered=heading.unnumbered)
                       if heading.divider else None)
            slides += [current] if current else []
            homeless = not heading.divider
        elif ln.startswith("# "):
            errors.append(f"line {i + 1}: {ln.strip()!r} is a level-1 heading. A section takes '## ' and a slide "
                          "takes '### '.")
        elif ln.strip().startswith("<!--"):
            if current and (t := CHECKPOINT.search(ln)):
                current.checkpoint = int(t.group(1) or 0) * 60 + int(t.group(2) or 0)
            while "-->" not in lines[i]:
                i += 1
        elif current is None:
            if homeless and ln.strip():
                errors.append(f"line {i + 1}: the text under section {heading.name!r} belongs to no slide. Put it "
                              "under a '### ' slide heading, or end the section heading with {.divider} to give "
                              "the section a slide.")
                homeless = False
        elif ln.startswith(">"):
            current.body.append(re.sub(r"^ ", "", ln[1:]).rstrip())
            current.body_lines.append(i + 1)
        elif ln.startswith("|") and i + 1 < len(lines) and TABLE_DELIMITER.match(lines[i + 1]):
            j = i + 2
            while j < len(lines) and lines[j].startswith("|"):
                j += 1
            table = dataclasses.replace(parse_table(lines[i:j]), lines=(i + 1, j))
            if table.shown_rows:
                current.tables.append(table)
            else:
                errors.append(f"line {i + 1}: the table has an empty header and no rows. Write text in a header cell "
                              "or add a row below the '| --- |' line.")
            i = j - 1
        elif m := FENCE.match(ln):
            j = i + 1
            while j < len(lines) and not lines[j].startswith("```"):
                j += 1
            block = lines[i + 1:j]
            if m.group(1) == "scene":
                current.scene += [(i + 2 + k, text) for k, text in enumerate(block)]
            else:
                code = parse_code(m.group(1) or "text", m.group(2) or "{}", block, i + 1)
                code.end = j + 1
                current.codes.append(code)
            i = j
        else:
            current.notes.append(ln)
            current.note_lines.append(i + 1)
        i += 1
    return slides


def split_row(line: str) -> list[str]:
    """Cells of a Markdown table row, where `\\|` is a literal bar."""
    row = line.strip().removeprefix("|")
    if row.endswith("|") and not row.endswith("\\|"):
        row = row[:-1]
    return [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", row)]


def parse_table(block: list[str]) -> Table:
    """A GitHub Markdown table. Like GitHub, pad short rows with empty cells and drop extra cells. A header whose
    cells are all empty gives a table without a header row."""
    header = split_row(block[0])
    n = len(header)

    def align(spec: str) -> str:
        if spec.startswith(":") and spec.endswith(":"):
            return "ctr"
        return "r" if spec.endswith(":") else "l"

    aligns = ([align(d) for d in split_row(block[1])] + ["l"] * n)[:n]
    rows = [(split_row(r) + [""] * n)[:n] for r in block[2:]]
    return Table(header if any(header) else None, aligns, rows)


def parse_code(lang: str, attrs: str, block: list[str], line: int) -> Code:
    c = Code(id="", lang=lang, source="\n".join(block), line=line)
    for tok in TOK.findall(attrs.strip("{}")):
        if tok.startswith("#"):
            c.id = tok[1:]
        elif tok.startswith("@"):
            c.x, c.y = map(float, tok[1:].split(","))
        elif tok in ("numbers", "!numbers"):
            c.numbers = tok == "numbers"
        elif "=" in tok:
            k, v = tok.split("=", 1)
            setattr(c, k, v.strip('"'))
        else:
            c.kind = tok
    return c


LIST_ITEM = re.compile(r"(?P<indent>[ \t]*)(?P<marker>[-*+]|(?P<number>\d{1,9})(?P<delim>[.)]))"
                       r"(?:[ \t]+(?P<text>.*))?\Z")


def columns(space: str) -> int:
    return len(space.expandtabs(4))


def parse_body(lines: list[str]) -> list[Paragraph]:
    """The paragraphs of the body written as LINES, the `>` lines of a slide. A blank line ends a paragraph, and
    each other line break stays a line break. `-`, `*`, `+`, `1.`, and `1)` start list items, which nest by
    indentation. An indented paragraph after a blank line belongs to the list item above it. A list item after a
    blank line takes the paragraph gap in place of the item gap. A line that holds only `<br>` is one empty line."""
    paragraphs: list[Paragraph] = []
    open_items: list[int] = []  # indentation of the list item open at each level
    current: Paragraph | None = None
    starts: dict[int, int] = {}  # first number of the numbered list open at each level
    blank = False
    for raw in lines:
        text = raw.strip()
        if not text:
            current = None
            blank = bool(paragraphs)
            continue
        after_blank, blank = blank, False
        parts = [""] if re.fullmatch(r"<br\s*/?>", text) else \
            [re.sub(r"(\\| {2,})$", "", part.strip()) for part in re.split(r"<br\s*/?>", text)]
        indent = columns(re.match(r"[ \t]*", raw).group())
        m = LIST_ITEM.match(raw)
        if m and current is not None and current.marker is None and not current.in_item and (
                not (m.group("text") or "").strip() or (m.group("number") and int(m.group("number")) != 1)):
            m = None  # as in CommonMark, only a list starting at 1 or a bullet with text interrupts a paragraph
        if m:
            while open_items and open_items[-1] > indent:
                open_items.pop()
            if not open_items or indent > open_items[-1]:
                open_items.append(indent)
            level = len(open_items) - 1
            item_parts = [re.sub(r"(\\| {2,})$", "", part.strip())
                          for part in re.split(r"<br\s*/?>", (m.group("text") or "").strip())]
            previous = paragraphs[-1] if paragraphs else None
            if m.group("number"):
                style = "arabicPeriod" if m.group("delim") == "." else "arabicParenR"
                same_list = previous is not None and (previous.marker, previous.number_style) == ("number", style)
                continues = previous is not None and (previous.level > level or (previous.level == level and same_list))
                if not continues or level not in starts:
                    starts[level] = int(m.group("number"))
                current = Paragraph(item_parts, level, "number", starts[level], style, after_blank=after_blank)
            else:
                starts.pop(level, None)
                current = Paragraph(item_parts, level, "bullet", after_blank=after_blank)
            paragraphs.append(current)
        elif current is not None:
            current.lines += parts
        else:
            while open_items and open_items[-1] >= indent:
                open_items.pop()
            level = len(open_items) - 1
            current = Paragraph(parts, max(level, 0), in_item=level >= 0)
            paragraphs.append(current)
    return paragraphs


def split_ids(tok: str) -> list[str]:
    return [t for t in tok.split(",") if t]


SIZE = re.compile(r"\d+(\.\d+)?x\d+(\.\d+)?")


def placement_kind(tok: str, kinds=()) -> str | None:
    """The kind of token TOK is, as Obj.token_lines records it, or None for a token of another kind. KINDS names the
    kinds of the stylesheet."""
    if tok.startswith('"'):
        return "text"
    if tok in kinds:
        return "kind"
    if tok in ("bold", "!bold"):
        return "bold"
    if tok.startswith("@"):
        return "@"
    if SIZE.fullmatch(tok):
        return "size"
    key = tok.split("=", 1)[0] if "=" in tok else None
    if key in RELATIONS:
        return "rel"
    return key if key in ("gap", "cx", "cy") else None


def apply_scene(slide: Slide, prev: Slide | None, style: Style, errors: list[str]):
    lines = [(no, l.strip()) for no, l in slide.scene if l.strip() and not l.strip().startswith("//")]
    if lines and lines[0][1] == "...":
        if prev is None:
            errors.append(f"line {slide.line}: '...' on the first slide")
        else:
            slide.objs = copy.deepcopy(prev.objs)
            slide.edges = copy.deepcopy(prev.edges)
            slide.continues = True
        lines = lines[1:]
    for no, ln in lines:
        toks = TOK.findall(ln)
        arrow = next((t for t in toks if t in ("->", "--")), None)
        if arrow:
            k = toks.index(arrow)
            remove = toks[0].startswith("-")
            srcs = split_ids(" ".join(toks[:k]).lstrip("-").replace(" ", ""))
            dsts = split_ids("".join(t for t in toks[k + 1:] if "=" not in t and t not in style.arrows))
            words = " ".join(t for t in toks[k + 1:] if t in style.arrows)
            keys = dict(t.split("=", 1) for t in toks[k + 1:] if "=" in t)
            for s in srcs:
                for d in dsts:
                    slide.edges = [e for e in slide.edges if (e.src, e.dst) != (s, d)]
                    if not remove:
                        slide.edges.append(Edge(s, d, arrow == "->", words,
                                                dict(keys, group=f"{','.join(srcs)}>{','.join(dsts)}"), no))
            continue
        if toks[0].startswith("-"):
            for oid in split_ids(toks[0][1:]):
                slide.objs.pop(oid, None)
                slide.edges = [e for e in slide.edges if oid not in (e.src, e.dst)]
            continue
        for oid in split_ids(toks[0]):
            if oid not in slide.objs:
                slide.objs[oid] = Obj(oid, token_lines={"new": no})
            o = slide.objs[oid]
            for t in toks[1:]:
                if t in style.kinds:
                    if t != o.kind and o.keys.get("_auto"):  # size was derived from the old kind's text metrics
                        o.w = o.h = None
                    o.kind = t
                elif t.startswith('"'):
                    o.text = t[1:-1].replace('\\"', '"')
                    if o.keys.get("_auto"):  # size was derived from the old text
                        o.w = o.h = None
                elif t.startswith("@"):
                    o.x, o.y = map(float, t[1:].split(","))
                elif SIZE.fullmatch(t):
                    o.w, o.h = map(float, t.split("x"))
                    o.keys.pop("_auto", None)
                elif t in FLAGS:
                    o.flags.add(t)
                elif t.startswith("!") and t[1:] in FLAGS:
                    o.flags.discard(t[1:])
                elif "=" in t:
                    k, v = t.split("=", 1)
                    o.keys[k] = v.strip('"')
                    if k in RELATIONS:
                        o.x = o.y = None  # relative placement replaces absolute
                else:
                    errors.append(f"line {slide.line}: unknown token {t!r} in: {ln}")
                if kind := placement_kind(t, style.kinds):
                    o.token_lines[kind] = no


# ---------------------------------------------------------------- layout


def code_geometry(c: Code, style: Style):
    """The layout of code panel C: the panel's padding and size, the top of the first line below the panel's top,
    the width of a character, the width of the line numbers, the width of the gutter, which holds the line numbers
    and the gap after them, and the rows of code."""
    cs = c.look(style)
    rows = c.source.split("\n")
    cw = font(style, "mono", cs.size).getlength("x")
    digits = len(str(len(rows))) * cw if c.numbers else 0
    gutter = digits + cs.gutter_gap if c.numbers else 0
    text_w = max(len(r) for r in rows) * cw + gutter
    cap_w = font(style, "regular", cs.caption_size).getlength(c.caption) if c.caption else 0
    pad = cs.pad
    top = (cs.caption_top + cs.caption_height) if c.caption else pad
    w = float(c.w) if c.w else max(text_w, cap_w) + 2 * pad
    h = float(c.h) if c.h else top + len(rows) * cs.pitch + pad
    return dict(pad=pad, top=top, cw=cw, digits=digits, gutter=gutter, w=w, h=h, rows=rows)


def layout(slide: Slide, style: Style, errors: list[str]):
    objects = style.objects
    codes = {c.id: c for c in slide.codes if c.id}
    for c in slide.codes:
        if c.kind and c.kind not in style.kinds:
            errors.append(f"line {c.line}: code {c.id or c.lang} names {c.kind!r}, which is neither a kind of the "
                          "stylesheet nor numbers or !numbers")
            c.kind = None
        if c.x is None:
            c.x = style.slide.margin
        if c.numbers is None:
            c.numbers = bool(style.code.numbers)
        g = code_geometry(c, style)
        c.w, c.h = g["w"], g["h"]
    done: set = set()

    def size(o: Obj):
        lines = o.lines(style)
        if o.w is None or o.h is None:
            o.keys["_auto"] = "1"
        if o.w is None:
            pad = o.look(style).inset
            o.w = (max((runs_width(r, o.pt(style), style) for r in lines), default=0) + 2 * pad) if lines else 200
        if o.h is None:
            o.h = sum(line_height(r, o.pt(style), o.pitch(style)) for r in lines) + 2 * objects.pad_y if lines else 70
            if o.look(style).rule:
                o.h += objects.infer_gap

    def place(o: Obj, stack=()):
        if o.id in done:
            return
        if o.id in stack:
            errors.append(f"line {slide.line}: placement cycle at {o.id}")
            return
        size(o)
        gap = float(o.keys.get("gap", objects.gap))
        ref_id = next((o.keys[k] for k in RELATIONS + ("on",) if k in o.keys), None)
        ref = slide.objs.get(ref_id) if ref_id else None
        if ref is not None:
            place(ref, stack + (o.id,))
        if "on" in o.keys:
            mark_on(o, ref or codes.get(o.keys["on"]), style, errors, slide)
        elif ref is None and ref_id:
            errors.append(f"line {slide.line}: {o.id} refers to unknown {ref_id}")
        elif "right-of" in o.keys:
            o.x, o.y = ref.x + ref.w + gap, ref.cy - o.h / 2
        elif "left-of" in o.keys:
            o.x, o.y = ref.x - gap - o.w, ref.cy - o.h / 2
        elif "below" in o.keys:
            o.x, o.y = ref.cx - o.w / 2, ref.y + ref.h + gap
        elif "above" in o.keys:
            o.x, o.y = ref.cx - o.w / 2, ref.y - gap - o.h
        elif "in" in o.keys:  # below the frame's label, inset on each side
            if o.keys.get("_auto"):
                o.w = ref.w - 2 * objects.frame_inset
            o.x, o.y = ref.x + objects.frame_inset, ref.y + objects.frame_top
        if "cx" in o.keys:
            o.x = float(o.keys["cx"]) - o.w / 2
        if "cy" in o.keys:
            o.y = float(o.keys["cy"]) - o.h / 2
        if o.x is None or o.y is None:
            errors.append(f"line {slide.line}: {o.id} has no position")
            o.x, o.y = 0, 0
        done.add(o.id)

    for o in list(slide.objs.values()):
        place(o)

    body = style.body
    y = body_top(slide, style) + (body_height(parse_body(slide.body), style) + body.block_gap if slide.body else 0)
    for t in slide.tables:
        layout_table(t, y, style)
        y += t.h + body.block_gap


def body_width(style: Style) -> float:
    return style.slide.width - 2 * style.slide.margin


def wrapped_lines(runs: list[Run], pt: float, width: float, style: Style, track: float = 0) -> list[list[Run]]:
    """The words of each line that RUNS take in a text box WIDTH wide that breaks lines between words. An equation is
    one word. TRACK is the character spacing, which widens each word by TRACK per character."""
    words = [w for r in runs
             for w in ([r] if r.math else [dataclasses.replace(r, text=t) for t in re.findall(r"\S+\s*|\s+", r.text)])]

    def width_of(word: Run) -> float:
        return run_width(word, pt, style) + (0 if word.math else track * len(word.text))

    lines: list[list[Run]] = [[]]
    used = 0.0
    for word in words:
        w = width_of(word)
        trimmed = w if word.math else width_of(dataclasses.replace(word, text=word.text.rstrip()))
        if used and used + trimmed > width:
            lines.append([])
            used = 0.0
        lines[-1].append(word)
        used += w
    return lines


def paragraph_margin(para: Paragraph, style: Style) -> float:
    """Left margin of the text of PARA. A marker sits one indent to the left of the text."""
    indent = style.body.indent
    return (para.level + 1) * indent if para.marker or para.in_item else 0


def paragraph_gap(para: Paragraph, previous: Paragraph | None, style: Style) -> float:
    if previous is None:
        return 0
    item_after_item = para.marker and not para.after_blank and (previous.marker or previous.in_item)
    return style.body.item_gap if item_after_item else style.body.paragraph_gap


def body_runs(para: Paragraph, style: Style) -> list[list[Run]]:
    return [parse_inline(line, "regular", style.body.color, style) for line in para.lines]


def body_text_width(paragraphs: list[Paragraph], style: Style) -> float:
    """Width of the widest line of the body text, from the left side of the body."""
    body = style.body
    widest = 0.0
    for para in paragraphs:
        margin = paragraph_margin(para, style)
        for runs in body_runs(para, style):
            for line in wrapped_lines(runs, body.size, body_width(style) - margin, style):
                widest = max(widest, margin + runs_width(line, body.size, style))
    return widest


def body_height(paragraphs: list[Paragraph], style: Style) -> float:
    """Height of the body text, down to the lowest glyph of its last line."""
    body = style.body
    height = 0.0
    last: list[Run] = []  # the last line, when its paragraph has the fixed line height of set_line_spacing
    for k, para in enumerate(paragraphs):
        width = body_width(style) - paragraph_margin(para, style)
        para_runs = body_runs(para, style)
        fixed = not any(r.math for runs in para_runs for r in runs)
        for runs in para_runs:
            lines = wrapped_lines(runs, body.size, width, style)
            height += len(lines) * line_height(runs, body.size, body.pitch)
            last = lines[-1] if fixed else []
        height += paragraph_gap(para, paragraphs[k - 1] if k else None, style)
    return height + overhang(last, body.size, body.pitch, style)


def set_line_spacing(p, lines: list[list[Run]], pitch: float):
    """Give the paragraph P the line height PITCH, or Keynote's own line height when one of its LINES holds an
    equation, so that only the lines with equations grow."""
    p.line_spacing = 1.0 if any(r.math for runs in lines for r in runs) else Pt(pitch)


def layout_table(t: Table, y: float, style: Style):
    """Size each column to its widest cell and each row to its tallest, with the table's top at Y."""
    ts, text = style.table, style.text
    rows = t.shown_rows
    t.highlights = {(r, c) for r, row in enumerate(rows) for c, cell in enumerate(row) if HIGHLIGHT.fullmatch(cell)}

    def split(cell: str, face: str) -> list[list[Run]]:
        if m := HIGHLIGHT.fullmatch(cell):
            cell = m.group(1)
        # Keynote drops equations in table cells, so a cell shows its math as text.
        return [without_math(parse_inline(part, face, style.colors["ink"], style))
                for part in re.split(r"<br\s*/?>", cell)]

    t.cells = [[split(c, "bold" if r == 0 and t.header else "regular") for c in row] for r, row in enumerate(rows)]
    last_runs = [run for cell in t.cells[-1] for line in cell for run in line if run.text.strip()]
    t.total = len(t.cells) > 1 and bool(last_runs) and all(style.fonts[run.face].bold for run in last_runs)
    t.widths = [max(runs_width(line, text.size, style) for cell in column for line in cell) + 2 * ts.cell_pad_x
                + CELL_SLACK for column in zip(*t.cells)]
    t.heights = [max(len(cell) for cell in row) * text.pitch + 2 * ts.cell_pad_y for row in t.cells]
    t.x, t.y = style.slide.margin, y


LINE_RANGE = re.compile(r"(\d+)(?:-(\d+))?")


def marked_rows(o: Obj, rows: list[str], sub: str) -> tuple[int, int] | str:
    """The first and last row, counted from 0, that the mark O covers in a code panel with ROWS: the lines that
    line=N or line=N-M names, or else the first line that holds SUB. A string says why there is no such row."""
    if "line" not in o.keys:
        row = next((i for i, r in enumerate(rows) if sub in r), -1)
        return (row, row) if row >= 0 else f"{sub!r} not found"
    m = LINE_RANGE.fullmatch(o.keys["line"])
    first, last = (int(m.group(1)) - 1, int(m.group(2) or m.group(1)) - 1) if m else (-1, -1)
    if not 0 <= first <= last < len(rows):
        return f"line={o.keys['line']} names no lines between 1 and {len(rows)}"
    if sub and first != last:
        return "match= needs line= to name one line"
    if sub and sub not in rows[first]:
        return f"{sub!r} not found in line {first + 1}"
    return first, last


def mark_on(o: Obj, target, style: Style, errors, slide):
    """Place a highlight rectangle over a substring of a code panel or a text object, or over whole lines of a code
    panel."""
    sub = o.keys.get("match", "")
    if isinstance(target, Code):
        g, cs = code_geometry(target, style), target.look(style)
        rows, cw, pitch = g["rows"], g["cw"], cs.pitch
        span = marked_rows(o, rows, sub)
        if isinstance(span, str):
            errors.append(f"line {slide.line}: {o.id}: {span} in code {target.id}")
            o.x, o.y, o.w, o.h = 0, 0, 10, 10
            return
        first, last = span
        if sub:
            col, n = rows[first].find(sub), len(sub)
        else:  # the lines from their leftmost character to the end of the longest
            marked = [r.rstrip() for r in rows[first:last + 1]]
            col = min((len(r) - len(r.lstrip()) for r in marked if r), default=0)
            n = max(len(r) for r in marked) - col
        px, py = cs.mark_pad_x, cs.mark_pad_y
        o.x = target.x + g["pad"] + g["gutter"] + col * cw - px
        o.y = target.y + g["top"] + first * pitch - py
        o.w, o.h = n * cw + 2 * px, (last - first + 1) * pitch + 2 * py
    elif isinstance(target, Obj):
        lines = split_lines(target.text)
        row = next((i for i, l in enumerate(lines) if sub in l), -1)
        if row < 0:
            errors.append(f"line {slide.line}: {o.id}: {sub!r} not found in {target.id}")
            return
        look, mono, pt = target.look(style), target.is_mono(style), target.pt(style)
        face = "mono" if mono else "medium"
        ink = style.colors["ink"]
        full = target.lines(style)[row]
        prefix = parse_inline(lines[row][:lines[row].find(sub)], face, ink, style, mono)
        part = parse_inline(sub, face, ink, style, mono)
        line_w = runs_width(full, pt, style)
        if look.align == "ctr" and "left" not in target.flags:
            start = target.cx - line_w / 2
        else:
            start = target.x + look.inset
        px, py = style.objects.mark_pad_x, style.objects.mark_pad_y
        o.x = start + runs_width(prefix, pt, style) - px
        o.w = runs_width(part, pt, style) + 2 * px
        o.y, o.h = target.row_top(row, style) - py, target.pitch(style) + 2 * py
    o.flags.add("square")


# ---------------------------------------------------------------- arrows


def port(o: Obj, side: str, gap: float):
    side, _, pos = side.partition(":")
    f = float(pos) if pos else None
    along = lambda lo, span: lo + span / 2 if f is None else (f if f > 1 else lo + span * f)
    return {
        "right": (o.x + o.w + gap, along(o.y, o.h)),
        "left": (o.x - gap, along(o.y, o.h)),
        "bottom": (along(o.x, o.w), o.y + o.h + gap),
        "top": (along(o.x, o.w), o.y - gap),
    }[side], side


def default_sides(a: Obj, b: Obj):
    if b.x >= a.x + a.w - 1:
        return "right", "left"
    if b.x + b.w <= a.x + 1:
        return "left", "right"
    return ("bottom", "top") if b.y >= a.y + a.h else ("top", "bottom")


def edge_ends(slide: Slide, e: Edge, gap: float):
    """The start and end points of arrow E, each with the side of its object it leaves or enters."""
    a, b = slide.objs[e.src], slide.objs[e.dst]
    s_out, s_in = default_sides(a, b)
    return port(a, e.keys.get("out", s_out), gap), port(b, e.keys.get("in", s_in), gap)


def route(slide: Slide, e: Edge, style: Style):
    gap = style.arrow(e.style.split()).gap
    ((x1, y1), so), ((x2, y2), si) = edge_ends(slide, e, gap)
    horiz = lambda s: s in ("left", "right")
    if horiz(so) and horiz(si):
        if abs(y1 - y2) < 1:
            return [(x1, y1), (x2, y2)]
        xm = float(e.keys["bend"]) if "bend" in e.keys else shared_bend(slide, e, "x", style)
        return [(x1, y1), (xm, y1), (xm, y2), (x2, y2)]
    if not horiz(so) and not horiz(si):
        if abs(x1 - x2) < 1:
            return [(x1, y1), (x2, y2)]
        ym = float(e.keys["bend"]) if "bend" in e.keys else shared_bend(slide, e, "y", style)
        return [(x1, y1), (x1, ym), (x2, ym), (x2, y2)]
    if horiz(so):
        return [(x1, y1), (x2, y1), (x2, y2)]
    return [(x1, y1), (x1, y2), (x2, y2)]


def shared_bend(slide: Slide, e: Edge, axis: str, style: Style):
    """Arrows declared on one line bend at one coordinate, so fan-outs and merges share a trunk."""
    group = [g for g in slide.edges if g.keys.get("group") == e.keys.get("group")]
    pts = []
    for g in group:
        (p1, _), (p2, _) = edge_ends(slide, g, style.arrow(g.style.split()).gap)
        pts.append((p1, p2))
    i = 0 if axis == "x" else 1
    if len({p1 for p1, _ in pts}) == 1:  # fan-out from one port: bend near the source
        return pts[0][0][i] + (min(abs(p2[i] - p1[i]) for p1, p2 in pts) / 2) * (1 if pts[0][1][i] > pts[0][0][i] else -1)
    near = min((p2[i] for _, p2 in pts), key=lambda v: abs(v - pts[0][0][i]))
    return (max(p1[i] for p1, _ in pts) + near) / 2 if near > pts[0][0][i] else (min(p1[i] for p1, _ in pts) + near) / 2


# ---------------------------------------------------------------- pptx output

P = lambda v: Emu(int(round(v * 12700)))
NO_TABLE_STYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # PowerPoint's "No Style, No Grid"
ALIGNMENT = {"ctr": PP_ALIGN.CENTER, "l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT}


def set_alpha(spPr, alpha):
    clr = spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(alpha * 100000)))


def style_line(shape, color, width, head=False, dash=None):
    ln = shape.line._get_or_add_ln()
    for child in list(ln):
        ln.remove(child)
    ln.set("w", str(int(width * 12700)))
    fill = etree.SubElement(ln, qn("a:solidFill"))
    etree.SubElement(fill, qn("a:srgbClr")).set("val", color)
    if dash:
        etree.SubElement(ln, qn("a:prstDash")).set("val", dash)
    if head:
        t = etree.SubElement(ln, qn("a:tailEnd"))
        t.set("type", "triangle")
        t.set("w", "lg")
        t.set("len", "lg")


def add_math(p, r: Run, pt: float, style: Style):
    """Append the equation of the math run R to the paragraph P."""
    make = latex.display if r.math == "display" else latex.omml
    element, _ = make(r.text, pt, r.color, lambda name: style.colors.get(name), style.objects.label_color)
    holder = latex.wrap_a14(element)
    end = p._p.find(qn("a:endParaRPr"))
    if end is None:
        p._p.append(holder)
    else:
        end.addprevious(holder)


def add_runs(p, runs: list[Run], pt: float, style: Style, track: float = 0):
    """Append RUNS to the paragraph P."""
    for r in runs:
        if r.math:
            add_math(p, r, pt, style)
            continue
        face = style.fonts[r.face]
        run = p.add_run()
        run.text = r.text
        run.font.name, run.font.bold, run.font.size = face.family, face.bold, Pt(pt)
        if face.italic:
            run.font.italic = True
        run.font.color.rgb = RGBColor.from_string(r.color)
        if r.sub or r.sup:
            shift = -SUB_SHIFT if r.sub else SUP_SHIFT
            run._r.get_or_add_rPr().set("baseline", str(round(shift * 100000)))
        if track:
            run._r.get_or_add_rPr().set("spc", str(int(track * 100)))
        if r.link:
            run.hyperlink.address = r.link


def write_runs(tf, lines: list[list[Run]], pt: float, pitch: float, align: str, style: Style, track: float = 0):
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    for k, runs in enumerate(lines or [[]]):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = ALIGNMENT[align]
        set_line_spacing(p, [runs], pitch)
        p.space_before = p.space_after = Pt(0)  # the template adds paragraph spacing
        add_runs(p, runs, pt, style, track)


BULLET_SUCCESSORS = ("tabLst", "defRPr", "extLst")  # elements that follow the bullet settings in a paragraph's pPr
BULLET_SETTINGS = ("buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont", "buNone", "buAutoNum",
                   "buChar", "buBlip")


def set_bullet(pPr, para: Paragraph | None, style: Style):
    """Replace the bullet settings of the paragraph properties pPr with the marker of PARA, or with no marker when
    PARA is None or has none."""
    for child in list(pPr):
        if etree.QName(child).localname in BULLET_SETTINGS:
            pPr.remove(child)
    body = style.body
    settings = []
    if para is not None and para.marker:
        clr = etree.Element(qn("a:buClr"))
        etree.SubElement(clr, qn("a:srgbClr")).set("val", body.bullet_color)
        size = etree.Element(qn("a:buSzPct"))
        size.set("val", str(int(body.bullet_size * 100000)))
        settings += [clr, size, etree.Element(qn("a:buFontTx"))]
        if para.marker == "number":
            number = etree.Element(qn("a:buAutoNum"))
            number.set("type", para.number_style)
            number.set("startAt", str(para.start))
            settings.append(number)
        else:
            char = etree.Element(qn("a:buChar"))
            char.set("char", body.bullets[para.level % len(body.bullets)])
            settings.append(char)
    else:
        settings.append(etree.Element(qn("a:buNone")))
    successor = next((c for c in pPr if etree.QName(c).localname in BULLET_SUCCESSORS), None)
    for el in settings:
        if successor is None:
            pPr.append(el)
        else:
            successor.addprevious(el)


def write_body(tf, paragraphs: list[Paragraph], style: Style):
    """The body paragraphs, each line after the first following a line break."""
    body = style.body
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    for k, para in enumerate(paragraphs):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.level = para.level
        p.alignment = PP_ALIGN.LEFT
        set_line_spacing(p, body_runs(para, style), body.pitch)
        p.space_before = Pt(paragraph_gap(para, paragraphs[k - 1] if k else None, style))
        p.space_after = Pt(0)
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(P(paragraph_margin(para, style))))
        pPr.set("indent", str(P(-body.indent if para.marker else 0)))
        set_bullet(pPr, para, style)
        for i, runs in enumerate(body_runs(para, style)):
            if i:
                p._p.add_br().get_or_add_rPr().set("sz", str(int(body.size * 100)))
            add_runs(p, runs, body.size, style)


def add_text(slide, x, y, w, h, lines, pt, pitch, style: Style, align="l", anchor=MSO_ANCHOR.TOP, track=0):
    tb = slide.shapes.add_textbox(P(x), P(y), P(w), P(h))
    tf = tb.text_frame
    for m in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{m}", 0)
    tf.vertical_anchor = anchor
    write_runs(tf, lines, pt, pitch, align, style, track)
    return tb


def add_path(s, pts, color, width, head=False, dash=None):
    """An open path through PTS, drawn as a freeform shape."""
    fb = s.shapes.build_freeform(P(pts[0][0]), P(pts[0][1]), scale=1.0)
    fb.add_line_segments([(P(x), P(y)) for x, y in pts[1:]], close=False)
    sh = fb.convert_to_shape()
    sh.fill.background()
    sh.shadow.inherit = False
    style_line(sh, color, width, head=head, dash=dash)


def add_infer(s, o: Obj, style: Style):
    """An inference rule: premise lines, a bar as wide as the object, the conclusion, and the label right of the bar."""
    objects = style.objects
    pt, pitch = o.pt(style), o.pitch(style)
    *premises, conclusion = o.lines(style) or [[]]
    if premises:
        add_text(s, o.x, o.row_top(0, style), o.w, len(premises) * pitch, premises, pt, pitch, style, "ctr")
    last = o.row_top(len(premises), style)
    bar_y = last - objects.infer_gap / 2
    add_path(s, [(o.x, bar_y), (o.x + o.w, bar_y)], o.look(style).color, objects.infer_rule)
    add_text(s, o.x, last, o.w, pitch, [conclusion], pt, pitch, style, "ctr")
    if label := o.keys.get("label"):
        runs = [Run(label, "regular", objects.label_color)]
        height = style.code.pitch
        add_text(s, o.x + o.w + objects.label_gap, bar_y - height / 2,
                 runs_width(runs, objects.label_size, style) + 10, height, [runs], objects.label_size, height, style,
                 anchor=MSO_ANCHOR.MIDDLE)


def add_obj(s, o: Obj, style: Style):
    look = o.look(style)
    if look.rule:
        add_infer(s, o, style)
        return
    align = "l" if "left" in o.flags else look.align
    pt, pitch = o.pt(style), o.pitch(style)
    if not look.has_shape:
        x = o.x + (look.inset if align == "l" else 0)
        pad_y = style.objects.pad_y
        lines = o.lines(style)
        if look.math:  # Keynote keeps the top of an equation and shrinks its box to the equation
            h = sum(line_height(r, pt, pitch) for r in lines) / 1.15
            add_text(s, x, o.cy - h / 2, o.w, h, lines, pt, pitch, style, align)
            return
        add_text(s, x, o.y + pad_y, o.w, o.h - 2 * pad_y, lines, pt, pitch, style, align)
        return
    rounded = look.radius > 0 and "square" not in o.flags
    sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE, P(o.x), P(o.y), P(o.w), P(o.h))
    if rounded:
        sh.adjustments[0] = look.radius / min(o.w, o.h)
    if look.fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = RGBColor.from_string(look.fill)
        if look.fill_alpha < 1:
            set_alpha(sh.fill._xPr, look.fill_alpha)
    else:
        sh.fill.background()
    if look.line:
        style_line(sh, look.line, look.line_width, dash=look.line_dash)
    else:
        sh.line.fill.background()
    sh.shadow.inherit = False
    tf = sh.text_frame
    for m in ("left", "right"):
        setattr(tf, f"margin_{m}", P(look.inset if align == "l" else 4))
    top = "top" in o.flags or look.anchor == "top"
    tf.margin_top = P(style.objects.top_inset if top else 0)
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP if top else MSO_ANCHOR.MIDDLE
    write_runs(tf, o.lines(style), pt, pitch, align, style)


def add_edge(s, slide: Slide, e: Edge, style: Style):
    look = style.arrow(e.style.split())
    add_path(s, route(slide, e, style), look.color, look.width, head=e.head and look.head, dash=look.dash)


SITES = {"top": 0, "left": 1, "bottom": 2, "right": 3}  # connection sites of a rectangle in PowerPoint


def overlap(lo1: float, span1: float, lo2: float, span2: float) -> bool:
    return lo1 < lo2 + span2 and lo2 < lo1 + span1


def connector_plan(slide: Slide, e: Edge, style: Style) -> tuple[str, str, str, float | None] | None:
    """The start side, end side, preset geometry, and bend of a Keynote connection line that draws arrow E along
    the route md-to-key gives it, or None when Keynote would route the line another way.

    Keynote routes a connection line itself. A straight line runs between the centers of its boxes. A line with
    corners leaves and enters through the middles of the sides, and Keynote keeps a vertical route only between boxes
    whose horizontal extents overlap, and a horizontal route only between boxes whose horizontal extents do not. A
    connection line cannot start at a point given as a fraction of a side, and it cannot join an inference rule,
    which is several shapes."""
    a, b = slide.objs[e.src], slide.objs[e.dst]
    if a.look(style).rule or b.look(style).rule or ":" in e.keys.get("out", "") + e.keys.get("in", ""):
        return None
    ((_, _), so), ((_, _), si) = edge_ends(slide, e, 0)
    points = route(slide, e, style)
    horiz = so in ("left", "right")
    if len(points) == 2:
        aligned = abs(a.cy - b.cy) <= 1 if horiz else abs(a.cx - b.cx) <= 1
        return (so, si, "straightConnector1", None) if aligned else None
    if len(points) == 3:
        return so, si, "bentConnector2", None
    (x1, y1), _ = port(a, so, 0)
    (x2, y2), _ = port(b, si, 0)
    xs_overlap = overlap(a.x, a.w, b.x, b.w)
    if so != si and (xs_overlap if horiz else not xs_overlap):
        return None
    start, end, bend = (x1, x2, points[1][0]) if horiz else (y1, y2, points[1][1])
    if abs(end - start) < 1:
        return None
    return so, si, "bentConnector3", (bend - start) / (end - start)


def add_connector(s, slide: Slide, e: Edge, plan, ids: dict[str, int], style: Style):
    """A connection line for arrow E that joins the shapes IDS gives for its objects, along PLAN from
    connector_plan. Keynote keeps the line attached to its shapes when they move."""
    side_out, side_in, preset, bend = plan
    (x1, y1), _ = port(slide.objs[e.src], side_out, 0)
    (x2, y2), _ = port(slide.objs[e.dst], side_in, 0)
    shape = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 0, 0)
    el = shape._element
    names = el.find(qn("p:nvCxnSpPr")).find(qn("p:cNvCxnSpPr"))
    for tag, oid, side in (("a:stCxn", e.src, side_out), ("a:endCxn", e.dst, side_in)):
        end = etree.SubElement(names, qn(tag))
        end.set("id", str(ids[oid]))
        end.set("idx", str(SITES[side]))
    # A route that starts vertically is a horizontal connector turned a quarter turn about its center, so its frame
    # swaps width and height, and its flips turn with it.
    x, y, w, h = min(x1, x2), min(y1, y2), abs(x2 - x1), abs(y2 - y1)
    vertical = side_out in ("top", "bottom") and preset != "straightConnector1"
    xfrm = el.spPr.find(qn("a:xfrm"))
    xfrm.attrib.clear()
    if vertical:
        xfrm.set("rot", "5400000")
        flips = {"flipH": y2 < y1, "flipV": x1 < x2}
        off, ext = (x + w / 2 - h / 2, y + h / 2 - w / 2), (h, w)
    else:
        flips = {"flipH": x2 < x1, "flipV": y2 < y1}
        off, ext = (x, y), (w, h)
    for flip, on in flips.items():
        if on:
            xfrm.set(flip, "1")
    xfrm.find(qn("a:off")).set("x", str(P(off[0])))
    xfrm.find(qn("a:off")).set("y", str(P(off[1])))
    xfrm.find(qn("a:ext")).set("cx", str(P(ext[0])))
    xfrm.find(qn("a:ext")).set("cy", str(P(ext[1])))
    geometry = el.spPr.find(qn("a:prstGeom"))
    geometry.set("prst", preset)
    if bend is not None:
        adj = etree.SubElement(geometry.find(qn("a:avLst")), qn("a:gd"))
        adj.set("name", "adj1")
        adj.set("fmla", f"val {int(round(bend * 100000))}")
    look = style.arrow(e.style.split())
    style_line(shape, look.color, look.width, head=e.head and look.head, dash=look.dash)
    shape.name = f"md-to-key arrow {e.src} {e.dst}"
    return shape


def add_cell_border(tcPr, side: str, color: str | None, width: float = 0):
    """Border SIDE of a table cell, one of L, R, T and B, or no border when COLOR is None."""
    ln = etree.SubElement(tcPr, qn(f"a:ln{side}"))
    if color is None:
        etree.SubElement(ln, qn("a:noFill"))
        return
    ln.set("w", str(int(width * 12700)))
    etree.SubElement(etree.SubElement(ln, qn("a:solidFill")), qn("a:srgbClr")).set("val", color)


def add_table(s, t: Table, style: Style):
    """A table with a rule under the header and above the total row, when the table has them, a lighter rule under
    every other row, and no other borders."""
    ts = style.table
    table = s.shapes.add_table(len(t.cells), len(t.widths), P(t.x), P(t.y), P(t.w), P(t.h)).table
    table._tbl.tblPr.set("bandRow", "0")
    table._tbl.tblPr.find(qn("a:tableStyleId")).text = NO_TABLE_STYLE
    for column, w in zip(table.columns, t.widths):
        column.width = P(w)
    for row, h in zip(table.rows, t.heights):
        row.height = P(h)
    above_total = len(t.cells) - 2 if t.total else None
    rule_below = lambda r: ts.header_rule if (r == 0 and t.header) or r == above_total else ts.row_rule
    highlight = style.kinds[ts.highlight]
    for r, row in enumerate(t.cells):
        for c, (lines, align) in enumerate(zip(row, t.aligns)):
            cell = table.cell(r, c)
            write_runs(cell.text_frame, lines, style.text.size, style.text.pitch, align, style)
            # Keynote insets cell text by the smallest of the four cell margins on every side.
            # The wider side padding is therefore a first-line indent and a right indent, which Keynote keeps
            # while it drops a left indent. Each line of a cell is its own paragraph.
            for p in cell.text_frame.paragraphs:
                pPr = p._p.get_or_add_pPr()
                pPr.set("indent", str(P(ts.cell_pad_x - ts.cell_pad_y)))
                pPr.set("marR", str(P(ts.cell_pad_x - ts.cell_pad_y)))
            cell.margin_left = cell.margin_right = cell.margin_top = cell.margin_bottom = P(ts.cell_pad_y)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tcPr = cell._tc.get_or_add_tcPr()
            add_cell_border(tcPr, "L", None)
            add_cell_border(tcPr, "R", None)
            add_cell_border(tcPr, "T", rule_below(r - 1) if r > 0 else None, ts.rule_width)
            add_cell_border(tcPr, "B", rule_below(r), ts.rule_width)
            if (r, c) in t.highlights and highlight.fill:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(highlight.fill)
                if highlight.fill_alpha < 1:
                    set_alpha(tcPr, highlight.fill_alpha)
            else:
                cell.fill.background()


def title_tracking(style: Style) -> float:
    return style.title.tracking * style.title.size


def cover_lines(title: str, style: Style) -> list[list[Run]]:
    """The cover title in bold, wrapped to the slide width. A part up to the first colon gets its own line."""
    ink, size, track = style.title.color, style.title.size, title_tracking(style)
    name, colon, rest = title.partition(": ")
    lines = [[Run(name + ":", "bold", style.cover.name_color)]] if colon else []
    width = lambda text: runs_width([Run(text, "bold", ink)], size, style) + track * len(text)
    line = ""
    for word in (rest if colon else title).split():
        if line and width(f"{line} {word}") > style.slide.width - 2 * style.slide.margin:
            lines.append(parse_inline(line, "bold", ink, style))
            line = word
        else:
            line = f"{line} {word}".strip()
    return lines + [parse_inline(line, "bold", ink, style)]


def add_cover(s, sl: Slide, style: Style):
    """The title and the byline as one block, centered vertically."""
    margin, width = style.slide.margin, style.slide.width - 2 * style.slide.margin
    title = cover_lines(sl.title, style)
    pitch = style.title.size * style.title.pitch
    title_h = len(title) * pitch
    byline = [b.strip() for b in sl.body if b.strip()]
    byline_h = len(byline) * style.body.pitch
    y = (style.slide.height - title_h - (style.cover.gap + byline_h if byline else 0)) / 2
    add_text(s, margin, y, width, title_h, title, style.title.size, pitch, style, track=title_tracking(style))
    if byline:
        add_text(s, margin, y + title_h + style.cover.gap, width, byline_h,
                 [parse_inline(b, "regular", style.body.color, style) for b in byline], style.body.size,
                 style.body.pitch, style)


def add_code(s, c: Code, style: Style):
    cs = c.look(style)
    g = code_geometry(c, style)
    panel = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, P(c.x), P(c.y), P(c.w), P(c.h))
    panel.adjustments[0] = cs.radius / min(c.w, c.h)
    panel.fill.solid()
    panel.fill.fore_color.rgb = RGBColor.from_string(cs.background)
    set_alpha(panel.fill._xPr, cs.background_alpha)
    panel.line.fill.background()
    panel.shadow.inherit = False
    if c.caption:
        add_text(s, c.x + g["pad"] + 5, c.y + cs.caption_top, c.w - 2 * g["pad"], cs.pitch,
                 [[Run(c.caption, "regular", cs.caption_color)]], cs.caption_size, cs.pitch, style)
    x, y, h = c.x + g["pad"], c.y + g["top"], len(g["rows"]) * cs.pitch
    if c.numbers:
        numbers = [[Run(str(i + 1), "mono", cs.line_numbers)] for i in range(len(g["rows"]))]
        add_text(s, x, y, g["digits"], h, numbers, cs.size, cs.pitch, style, "r")
        if cs.gutter_rule:
            rule_x = x + g["digits"] + cs.gutter_gap / 2
            add_path(s, [(rule_x, y), (rule_x, y + h)], cs.gutter_rule, cs.gutter_rule_width)
    # pull reads the code from the panel's last shape.
    add_text(s, x + g["gutter"], y, c.w - g["pad"] - g["gutter"], h, [highlight(row, style) for row in g["rows"]],
             cs.size, cs.pitch, style)


def named(s, name: str, add, *args, **kwargs):
    """Call ADD(s, ...) and name every shape it adds after NAME. Keynote keeps these names through edits and export."""
    before = len(s.shapes)
    add(s, *args, **kwargs)
    for shape in list(s.shapes)[before:]:
        shape.name = f"md-to-key {name}"


def fill_placeholder(ph, x: float, y: float, w: float, h: float):
    """Place the placeholder PH at X, Y with size W x H, with its text at the top and no inset."""
    ph.left, ph.top, ph.width, ph.height = P(x), P(y), P(w), P(h)
    tf = ph.text_frame
    for m in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{m}", 0)
    tf.vertical_anchor = MSO_ANCHOR.TOP
    return tf


def title_lines(sl: Slide, style: Style) -> list[list[Run]]:
    """The words of each line of the title of SL, which wraps at the width of the body."""
    ts = style.title
    return wrapped_lines(parse_inline(sl.title, "regular", ts.color, style), ts.size, body_width(style), style,
                         track=title_tracking(style))


def body_top(sl: Slide, style: Style) -> float:
    """The top of the body of SL, which moves down by one title line for each line of the title after the first."""
    ts = style.title
    return style.body.y + (len(title_lines(sl, style)) - 1) * ts.size * ts.pitch


def add_title(s, sl: Slide, style: Style):
    # A text box rather than the title placeholder, because Keynote rounds the character spacing of placeholder
    # text to whole points.
    ts = style.title
    pitch = ts.size * ts.pitch
    tb = add_text(s, style.slide.margin, ts.y, body_width(style), len(title_lines(sl, style)) * pitch,
                  [parse_inline(sl.title, "regular", ts.color, style)], ts.size, pitch, style,
                  track=title_tracking(style))
    tb.text_frame.word_wrap = True


def set_body(ph, sl: Slide, style: Style):
    """Write the body of SL into the body placeholder PH."""
    paragraphs = parse_body(sl.body)
    # Keynote shrinks text that runs past a body placeholder, whatever the slide or the master asks for.
    tf = fill_placeholder(ph, style.slide.margin, body_top(sl, style), body_width(style),
                          body_height(paragraphs, style))
    write_body(tf, paragraphs, style)


def style_master(prs, style: Style):
    """Give the slide master the title and body of the stylesheet, so that text typed into a new slide in Keynote
    matches the slides md-to-key makes. A body paragraph has no bullet unless it is a list item, which carries its
    own, because Keynote's PowerPoint export leaves out a paragraph's missing bullet."""
    master = prs.slide_master.element
    body, ts = style.body, style.title
    styles = master.find(qn("p:txStyles"))

    def set_level(pPr, pitch: float, before: float, size: float, color: str, bold: str, spacing: float = 0):
        for child in list(pPr):
            if etree.QName(child).localname in ("lnSpc", "spcBef"):
                pPr.remove(child)
        for tag, val in (("a:spcBef", before), ("a:lnSpc", pitch)):
            el = etree.Element(qn(tag))
            etree.SubElement(el, qn("a:spcPts")).set("val", str(int(val * 100)))
            pPr.insert(0, el)
        set_bullet(pPr, None, style)
        rpr = pPr.find(qn("a:defRPr"))
        rpr.set("sz", str(int(size * 100)))
        rpr.set("b", bold)
        rpr.set("spc", str(int(spacing * 100)))
        rpr.find(qn("a:solidFill")).find(qn("a:srgbClr")).set("val", color)

    for k in range(1, 10):
        pPr = styles.find(qn("p:bodyStyle")).find(qn(f"a:lvl{k}pPr"))
        pPr.set("marL", str(P((k - 1) * body.indent)))
        pPr.set("indent", "0")
        set_level(pPr, body.pitch, body.paragraph_gap, body.size, body.color, "0")
        title = styles.find(qn("p:titleStyle")).find(qn(f"a:lvl{k}pPr"))
        set_level(title, ts.size * ts.pitch, 0, ts.size, ts.color, "0", title_tracking(style))
    for sp in master.iter(qn("p:sp")):
        ph = sp.find(".//" + qn("p:ph"))
        kind = ph.get("type") if ph is not None else None
        if kind not in ("title", "body"):
            continue
        y = ts.y if kind == "title" else body.y
        h = 100 if kind == "title" else style.slide.content_bottom - body.y
        xfrm = sp.find(qn("p:spPr")).find(qn("a:xfrm"))
        xfrm.find(qn("a:off")).set("x", str(P(style.slide.margin)))
        xfrm.find(qn("a:off")).set("y", str(P(y)))
        xfrm.find(qn("a:ext")).set("cx", str(P(body_width(style))))
        xfrm.find(qn("a:ext")).set("cy", str(P(h)))
        body_pr = sp.find(qn("p:txBody")).find(qn("a:bodyPr"))
        for side in ("lIns", "tIns", "rIns", "bIns"):
            body_pr.set(side, "0")


def on_layout(layout) -> types.SimpleNamespace:
    """A stand-in slide whose shapes go onto LAYOUT, a slide layout or the slide master, so that add_text and named
    work on it as on a slide."""
    return types.SimpleNamespace(shapes=SlideShapes(layout.shapes._spTree, layout))


def slide_number(tree):
    """The slide number placeholder in TREE, the XML of a slide, a slide layout, or the slide master."""
    return next((sp for sp in tree.iter(qn("p:sp"))
                 if (ph := sp.find(".//" + qn("p:ph"))) is not None and ph.get("type") == "sldNum"), None)


def set_text_color(sp, color: str, alpha: float = 1):
    """Give the first list level of the placeholder SP the text color COLOR at opacity ALPHA."""
    lst = sp.find(qn("p:txBody")).find(qn("a:lstStyle"))
    level = lst.find(qn("a:lvl1pPr"))
    level = etree.SubElement(lst, qn("a:lvl1pPr")) if level is None else level
    rpr = level.find(qn("a:defRPr"))
    rpr = etree.SubElement(level, qn("a:defRPr")) if rpr is None else rpr
    for old in rpr.findall(qn("a:solidFill")):
        rpr.remove(old)
    fill = etree.Element(qn("a:solidFill"))
    clr = etree.SubElement(fill, qn("a:srgbClr"), val=color)
    if alpha < 1:
        etree.SubElement(clr, qn("a:alpha"), val=str(int(alpha * 100000)))
    rpr.insert(0, fill)


def add_page_number(prs, total: int, style: Style):
    """Put Keynote's slide number and the slide count TOTAL at the right of the footer of the slide master, which
    every layout shows. Keynote has no field for the slide count, so the count is text that each build rewrites."""
    fs = style.footer
    runs = [Run(" / ", "bold", fs.page_separator_color), Run(str(total), "bold", fs.page_color)]
    count_w = runs_width(runs, fs.page_size, style)
    right = style.slide.width - fs.page_margin
    master = prs.slide_master
    named(on_layout(master), "page count", add_text, right - count_w, fs.y + 4, count_w, 50, [runs], fs.page_size,
          fs.page_pitch, style, "r")
    sp = slide_number(master.element)
    xfrm = sp.find(qn("p:spPr")).find(qn("a:xfrm"))
    xfrm.find(qn("a:off")).set("x", str(P(right - count_w - 400)))
    xfrm.find(qn("a:off")).set("y", str(P(fs.y + 4)))
    xfrm.find(qn("a:ext")).set("cx", str(P(400)))
    xfrm.find(qn("a:ext")).set("cy", str(P(50)))
    body_pr = sp.find(qn("p:txBody")).find(qn("a:bodyPr"))
    for child in list(body_pr):
        body_pr.remove(child)
    body_pr.attrib.update({"wrap": "square", "anchor": "t", "lIns": "0", "tIns": "0", "rIns": "0", "bIns": "0"})
    level = sp.find(qn("p:txBody")).find(qn("a:lstStyle")).find(qn("a:lvl1pPr"))
    level.set("algn", "r")
    spacing = level.find(qn("a:lnSpc"))
    for child in list(spacing):
        spacing.remove(child)
    etree.SubElement(spacing, qn("a:spcPts"), val=str(int(fs.page_pitch * 100)))
    face = style.fonts["bold"]
    rpr = level.find(qn("a:defRPr"))
    rpr.attrib.update({"sz": str(int(fs.page_size * 100)), "b": "1" if face.bold else "0"})
    etree.SubElement(rpr, qn("a:latin"), typeface=face.family)
    set_text_color(sp, fs.page_color)


def add_layout(prs, source, name: str):
    """A copy of the slide layout SOURCE, named NAME, among the layouts of the slide master."""
    master, package = prs.slide_master, prs.part.package
    part = SlideLayoutPart(package.next_partname("/ppt/slideLayouts/slideLayout%d.xml"), source.part.content_type,
                           package, copy.deepcopy(source._element))
    part.relate_to(master.part, RT.SLIDE_MASTER)
    ids = master.element.get_or_add_sldLayoutIdLst()
    taken = [int(e.get("id")) for e in ids] + [int(e.get("id")) for e in prs.part._element.sldMasterIdLst]
    entry = etree.SubElement(ids, qn("p:sldLayoutId"), id=str(max(taken) + 1))
    entry.set(qn("r:id"), master.part.relate_to(part, RT.SLIDE_LAYOUT))
    layout = part.slide_layout
    layout.name = name
    return layout


def footer_sections(slides: list[Slide]) -> list[tuple[str, bool]]:
    """The name of each section whose slides among SLIDES show a footer label, with whether the section is
    unnumbered."""
    return list(dict.fromkeys((sl.section, sl.unnumbered) for sl in slides if sl.section and not sl.centered))


def footer_label_width(style: Style, *, unnumbered: bool) -> float:
    """The width of a section's footer label. An unnumbered slide has no page number, so its label may run to the
    right margin."""
    return body_width(style) if unnumbered else 900


def hide_page_number(layout):
    """Hide the slide count of the slide master and Keynote's slide number on the slides of LAYOUT."""
    layout._element.set("showMasterSp", "0")
    # Keynote shows the slide number on every slide once a document shows slide numbers.
    set_text_color(slide_number(layout._element), "FFFFFF", alpha=0)


def add_layouts(prs, slides: list[Slide], style: Style) -> dict:
    """The layout of each slide of SLIDES, keyed by "cover", "divider", "unnumbered divider", or the name of a section
    with whether the section is unnumbered. A section's layout carries the section's label, so a slide added in
    Keynote after a slide of the section shows the label too."""
    blank = prs.slide_layouts.get_by_name("Blank")
    bullets = prs.slide_layouts.get_by_name("Title & Bullets")
    # The template's layout also has a bold body placeholder above the one at idx 1. Keynote makes that placeholder
    # the body of a slide added by hand, so the layout keeps only the placeholder that the master styles.
    for ph in list(bullets.placeholders):
        if ph.placeholder_format.type == PP_PLACEHOLDER.BODY and ph.placeholder_format.idx != 1:
            ph._element.getparent().remove(ph._element)
    layouts = {("", False): bullets, "cover": add_layout(prs, blank, "Cover"),
               "divider": add_layout(prs, blank, "Divider"),
               "unnumbered divider": add_layout(prs, blank, "Unnumbered Divider")}
    hide_page_number(layouts["cover"])
    hide_page_number(layouts["unnumbered divider"])
    fs = style.footer
    for section, unnumbered in footer_sections(slides):
        layout = add_layout(prs, bullets, "".join(r.text for r in parse_inline(section, "regular", "000000", style)))
        named(on_layout(layout), "section", add_text, style.slide.margin, fs.y,
              footer_label_width(style, unnumbered=unnumbered), 60,
              [parse_inline(section, "bold", fs.section_color, style)], fs.section_size, fs.section_pitch, style)
        if unnumbered:
            hide_page_number(layout)
        layouts[section, unnumbered] = layout
    return layouts


def add_slide_number(s, n: int):
    """Keynote's slide number on S, which shows N, the number Keynote gives the slide, until Keynote numbers it."""
    sp = copy.deepcopy(slide_number(s.slide_layout._element))
    sp.find(qn("p:nvSpPr")).find(qn("p:cNvPr")).set("id", str(s.shapes._next_shape_id))
    props = sp.find(qn("p:spPr"))
    for xfrm in props.findall(qn("a:xfrm")):
        props.remove(xfrm)
    etree.SubElement(sp.find(".//" + qn("a:fld")), qn("a:t")).text = str(n)
    s.shapes._spTree.append(sp)


def set_link_color(prs, color: str):
    """Make COLOR the theme's color for links, before and after a click. Keynote draws a link in that color whatever
    color its text has."""
    theme = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(theme.blob)
    for name in ("a:hlink", "a:folHlink"):
        slot = root.find(f".//{qn(name)}")
        for child in list(slot):
            slot.remove(child)
        etree.SubElement(slot, qn("a:srgbClr")).set("val", color)
    theme._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def make_deck(slides: list[Slide], style: Style) -> Presentation:
    """The deck of SLIDES. The cover and section dividers set their title in the middle of the slide. Every other
    slide takes the layout of its section, with its body, when it has one, in the body placeholder. The slides of
    unnumbered sections show no page number, and the slide count leaves them out."""
    prs = Presentation(str(TEMPLATE))
    for sid in list(prs.slides._sldIdLst):
        prs.part.drop_rel(sid.rId)
        prs.slides._sldIdLst.remove(sid)
    style_master(prs, style)
    set_link_color(prs, style.slide.link_color)
    add_page_number(prs, sum(not sl.unnumbered for sl in slides), style)
    layouts = add_layouts(prs, slides, style)
    for n, sl in enumerate(slides, 1):
        if sl.divider:
            layout = layouts["unnumbered divider" if sl.unnumbered else "divider"]
        else:
            layout = layouts["cover"] if sl.cover else layouts[sl.section, sl.unnumbered]
        s = prs.slides.add_slide(layout)
        for ph in list(s.placeholders):
            fmt = ph.placeholder_format
            if not sl.centered and sl.body and fmt.type == PP_PLACEHOLDER.BODY and fmt.idx == 1:
                set_body(ph, sl, style)
                ph.name = "md-to-key body"
            else:
                ph._element.getparent().remove(ph._element)
        named(s, f"slide {n}", add_cover if sl.centered else add_title, sl, style)
        for k, t in enumerate(sl.tables):
            named(s, f"table {k}", add_table, t, style)
        for k, c in enumerate(sl.codes):
            named(s, f"code {k}", add_code, c, style)
        # Arrows sit below the objects. A connection line needs the ids of its objects' shapes, so it is added after
        # them and moved down to its place.
        tree = s.shapes._spTree
        connectors = []
        for e in sl.edges:
            if e.src not in sl.objs or e.dst not in sl.objs:
                continue
            plan = connector_plan(sl, e, style)
            if plan is None:
                named(s, f"arrow {e.src} {e.dst}", add_edge, sl, e, style)
            else:
                connectors.append((e, plan, len(tree)))
        ids = {}
        marks = [o for o in sl.objs.values() if "on" in o.keys]
        for o in [o for o in sl.objs.values() if "on" not in o.keys] + marks:
            before = len(s.shapes)
            named(s, f"object {o.id}", add_obj, o, style)
            if len(s.shapes) == before + 1:
                ids[o.id] = s.shapes[before].shape_id
        for e, plan, place in reversed(connectors):
            if e.src in ids and e.dst in ids:
                element = add_connector(s, sl, e, plan, ids, style)._element
                tree.remove(element)
                tree.insert(place, element)
            else:
                named(s, f"arrow {e.src} {e.dst}", add_edge, sl, e, style)
        if not (sl.cover or sl.unnumbered):
            named(s, "page", add_slide_number, n)
        paragraphs = re.split(r"\n\s*\n", "\n".join(sl.notes).strip())
        notes = "\n".join(" ".join(p.split()) for p in paragraphs if p.strip())
        if notes:
            s.notes_slide.notes_text_frame.text = notes
    return prs


# ---------------------------------------------------------------- lint


def lint(slides: list[Slide], style: Style) -> list[str]:
    """House rules that keep slides readable from the back of a room."""
    out = []
    width, margin, bottom = style.slide.width, style.slide.margin, style.slide.content_bottom
    ink = style.colors["ink"]
    for n, sl in enumerate(slides, 1):
        paragraphs = [] if sl.centered else parse_body(sl.body)
        words = sum(len(re.sub(r"[*`]", "", line).split()) for para in paragraphs for line in para.lines)
        rows = sum(len(wrapped_lines(runs, style.body.size, body_width(style) - paragraph_margin(para, style), style))
                   for para in paragraphs for line, runs in zip(para.lines, body_runs(para, style)) if line)
        if rows > style.lint.body_lines:
            out.append(f"slide {n} ({sl.title[:30]}): {rows} body lines; the limit is {style.lint.body_lines}")
        if words > style.lint.body_words:
            out.append(f"slide {n}: {words} body words; the limit is {style.lint.body_words}")
        title_rows = len(title_lines(sl, style))
        if title_rows > style.lint.title_lines and not sl.centered:
            out.append(f"slide {n}: {title_rows} title lines; the limit is {style.lint.title_lines}")
        if paragraphs:
            top, text_w, text_h = body_top(sl, style), body_text_width(paragraphs, style), body_height(paragraphs, style)
            shapes = ([(o.id, o) for o in sl.objs.values() if "on" not in o.keys and o.x is not None]
                      + [(f"code {c.id or k + 1}", c) for k, c in enumerate(sl.codes)])
            for name, item in shapes:
                if overlap(margin, text_w, item.x, item.w) and overlap(top, text_h, item.y, item.h):
                    out.append(f"slide {n}: {name} overlaps the body text")
        texts = slide_texts(sl, style)
        for cls in sorted({c for t in texts for c in span_classes(t)} - set(style.colors) - set(style.kinds)):
            out.append(f"slide {n}: [text]{{.{cls}}} names neither a color nor a kind of the stylesheet")
        out += [f"slide {n}: {w}" for w in dict.fromkeys(math_problems(sl, style)[1])]
        for o in sl.objs.values():
            label_w = (runs_width([Run(o.keys["label"], "regular", ink)], style.objects.label_size, style)
                       + style.objects.label_gap if "label" in o.keys else 0)
            if o.x is not None and (o.x < 0 or o.y < 0 or o.x + o.w + label_w > width or o.y + o.h > bottom):
                out.append(f"slide {n}: {o.id} leaves the content area ({o.x:.0f},{o.y:.0f} {o.w:.0f}x{o.h:.0f})")
        for e in sl.edges:
            ends = [sl.objs.get(e.src), sl.objs.get(e.dst)]
            if not (e.head and style.arrow(e.style.split()).head) or any(o is None or o.x is None for o in ends):
                continue
            (x1, y1), (x2, y2) = route(sl, e, style)[-2:]
            length = abs(x2 - x1) + abs(y2 - y1)  # the parts of a route are horizontal or vertical
            if length < style.lint.arrow_length:
                out.append(f"slide {n}: the last straight part of arrow {e.src} -> {e.dst} is {length:.0f} pt; "
                           f"the minimum is {style.lint.arrow_length}")
        for c in sl.codes:
            if c.x + c.w > width or c.y + c.h > bottom:
                out.append(f"slide {n}: code {c.id} leaves the content area")
        for t in sl.tables:
            if t.x + t.w > width - margin or t.y + t.h > bottom:
                name = t.shown_rows[0][0][:20]
                out.append(f"slide {n}: table '{name}' leaves the content area ({t.w:.0f}x{t.h:.0f})")
        if not "\n".join(sl.notes).strip():
            out.append(f"slide {n}: no script")
    fs = style.footer
    for section, unnumbered in footer_sections(slides):
        label_w = runs_width(parse_inline(section, "bold", fs.section_color, style), fs.section_size, style)
        limit = footer_label_width(style, unnumbered=unnumbered)
        if label_w > limit:
            out.append(f"section {section!r}: footer label is {label_w:.0f} pt wide and runs past its box; "
                       f"the limit is {limit}")
    return out


# ---------------------------------------------------------------- build


@dataclasses.dataclass(frozen=True)
class Outputs:
    """The files one build of a talk writes."""

    key: pathlib.Path
    pptx: pathlib.Path
    pdf: pathlib.Path
    png: pathlib.Path
    record: pathlib.Path  # digest of the .key as the last build saved it
    source_record: pathlib.Path  # digest of the talk as the last build read it
    baseline: pathlib.Path  # Keynote's PowerPoint export of the .key as the last build saved it
    edited: pathlib.Path  # Keynote's PowerPoint export of the .key that pull compares with the baseline


def outputs(src: pathlib.Path) -> Outputs:
    # Obsidian does not list dot-folders, so a vault shows only the talk and its deck.
    src = src.resolve()  # Keynote resolves relative paths against its own working directory
    work = src.parent / ".md-to-key" / src.stem
    return Outputs(key=src.with_suffix(".key"), pptx=work / f"{src.stem}.pptx", pdf=work / f"{src.stem}.pdf",
                   png=work / "png", record=work / "key.sha256", source_record=work / "md.sha256",
                   baseline=work / "keynote.pptx", edited=work / "edited.pptx")


def digest(path: pathlib.Path) -> str:
    """SHA-256 of a file, or of every file under a directory, since a .key can be either."""
    if path.is_file():
        return hashlib.sha256(path.read_bytes()).hexdigest()
    h = hashlib.sha256()
    for f in sorted(p for p in path.rglob("*") if p.is_file()):
        h.update(str(f.relative_to(path)).encode())
        h.update(f.read_bytes())
    return h.hexdigest()


KEYNOTE_STALLED = ("Keynote did not answer within {seconds} seconds. Keynote stops rendering while the screen is "
                   "locked or the display sleeps, so unlock the screen and run md-to-key again.")


@dataclasses.dataclass(frozen=True)
class Keynote:
    path: pathlib.Path
    id: str  # the bundle id, by which AppleScript names the app


def find_keynote(folders=APP_FOLDERS) -> Keynote:
    """The Keynote app in FOLDERS whose bundle id comes first in KEYNOTE_IDS. Exit when FOLDERS hold neither."""
    found = {}
    for folder in folders:
        for app in sorted(folder.glob("Keynote*.app")):
            try:
                with open(app / "Contents" / "Info.plist", "rb") as f:
                    found.setdefault(plistlib.load(f).get("CFBundleIdentifier"), app)
            except (OSError, plistlib.InvalidFileException):
                continue
    for bundle in KEYNOTE_IDS:
        if bundle in found:
            return Keynote(found[bundle], bundle)
    sys.exit(f"Keynote is not installed in {' or '.join(map(str, folders))}. Install Keynote from the App Store.")


@functools.cache
def keynote() -> Keynote:
    """The Keynote app that md-to-key runs."""
    return find_keynote()


def run_keynote(args: list[str], seconds: int, script: str) -> subprocess.CompletedProcess:
    """Run the AppleScript SCRIPT with ARGS, and exit with advice when Keynote does not answer within SECONDS. SCRIPT
    names Keynote by the bundle id com.apple.Keynote, which this function replaces with the id of keynote()."""
    script = script.replace('application id "com.apple.Keynote"', f'application id "{keynote().id}"')
    try:
        return subprocess.run(["osascript", "-", *args], input=script, capture_output=True, text=True,
                              timeout=seconds)
    except subprocess.TimeoutExpired:
        sys.exit(KEYNOTE_STALLED.format(seconds=seconds))


def keynote_script(name: str, *args: str, seconds: int = 180) -> subprocess.CompletedProcess:
    """Run the script NAME from the keynote folder with ARGS."""
    return run_keynote(list(args), seconds, (HERE / "keynote" / name).read_text())


def keynote_documents() -> list[str]:
    """Names of the documents open in Keynote, without launching it."""
    script = ('if application id "com.apple.Keynote" is not running then return ""\n'
              'tell application id "com.apple.Keynote"\n'
              "set AppleScript's text item delimiters to linefeed\n"
              "return (name of every document) as text\n"
              "end tell")
    return [n for n in run_keynote([], 30, script).stdout.splitlines() if n]


def run_deck_script(key: pathlib.Path, operation: str, *args: str, command: str) -> str:
    """Run OPERATION of open-deck.applescript on the document that Keynote has open from KEY, and return what the
    script prints: "saved", "closed", "exported", or "" when Keynote has no document open from KEY. Exit if Keynote
    has unsaved changes to that document or reports an error. COMMAND names the md-to-key command to run again."""
    result = keynote_script("open-deck.applescript", str(key), operation, *args)
    if result.returncode != 0:
        sys.exit(f"Keynote failed on {key.name}: {result.stderr.strip()}")
    if result.stdout.strip() == "unsaved":
        sys.exit(f"Keynote has unsaved changes to {key.name}. Save them, then {command} again.")
    return result.stdout.strip()


def is_deck_open(key: pathlib.Path, *, command: str) -> bool:
    """Whether Keynote has the document saved at KEY open. Exit if Keynote has unsaved changes to that document, or
    another document open under the name of KEY or of KEY without its suffix. COMMAND names the md-to-key command to
    run again."""
    # md-to-key finds the documents it opens by name, so another document with the same name must not be open.
    names = [n for n in keynote_documents() if n in (key.stem, key.name)]
    if not names:
        return False
    if not key.exists() or run_deck_script(key, "state", command=command) != "saved" or len(names) > 1:
        sys.exit(f"Keynote has {names[0]} open. Save and close it, then {command} again.")
    return True


def close_deck(key: pathlib.Path, *, command: str) -> bool:
    """Close the document that Keynote has open from KEY, and return whether Keynote had it open. Exit if Keynote has
    unsaved changes to it."""
    return run_deck_script(key, "close", command=command) == "closed"


def export_deck(key: pathlib.Path, *, to: pathlib.Path, command: str):
    """Export the document that Keynote has open from KEY as PowerPoint to TO, and leave it open. Exit if Keynote has
    unsaved changes to it."""
    run_deck_script(key, "export", str(to), command=command)


def is_key_unchanged(out: Outputs) -> bool:
    """Whether out.key exists and has the digest that the last build recorded."""
    return out.key.exists() and out.record.exists() and out.record.read_text().strip() == digest(out.key)


def check_unedited(out: Outputs):
    """Exit if out.key exists and either md-to-key did not save it or it changed after the last build."""
    if not out.key.exists():
        return
    if not out.record.exists():
        sys.exit(f"{out.key} was not saved by md-to-key. Pass --force to overwrite it.")
    if not is_key_unchanged(out):
        talk = out.key.with_suffix(".md").name
        sys.exit(f"{out.key} changed after the last build. Run md-to-key pull {talk} to copy the edits into {talk}, "
                 "or pass --force to overwrite them.")


def prepare_overwrite(out: Outputs, *, force: bool):
    """Exit if saving out.key would lose edits made after the last build, unless FORCE is set, or would lose a document
    open in Keynote. Close out.key in Keynote when Keynote has it open with no unsaved changes."""
    if not force:
        check_unedited(out)
    if is_deck_open(out.key, command="build") and close_deck(out.key, command="build"):
        print(f"closed {out.key.name} in Keynote, which had no unsaved changes")
        if not force:
            check_unedited(out)  # closing saves an edit made after the first check


def open_in_keynote(path: pathlib.Path) -> str:
    """Open PATH in Keynote, which stays behind the other apps, and return the name of the document it opens once
    Keynote lists that document."""
    result = keynote_script("open.applescript", str(keynote().path), str(path), path.stem)
    if result.returncode != 0:
        sys.exit(f"Keynote could not open {path}: {result.stderr.strip()}")
    document = result.stdout.strip()
    if not document:
        sys.exit(f"Keynote did not open {path}. Check Keynote for an error message.")
    return document


def connector_gaps(slides: list[Slide], style: Style) -> dict[tuple[int, str], float]:
    """The gap of each arrow that make_deck draws as a connection line, keyed by slide number and shape name."""
    return {(n, f"md-to-key arrow {e.src} {e.dst}"): style.arrow(e.style.split()).gap
            for n, sl in enumerate(slides, 1) for e in sl.edges
            if e.src in sl.objs and e.dst in sl.objs and connector_plan(sl, e, style) is not None}


def write_previews(pdf: pathlib.Path, folder: pathlib.Path):
    """Replace the PNG files in FOLDER with one preview per page of PDF, rendered by one pdftoppm process per core."""
    folder.mkdir(exist_ok=True)
    for old in folder.glob("*.png"):
        old.unlink()
    info = subprocess.run(["pdfinfo", str(pdf)], capture_output=True, text=True, check=True).stdout
    pages = int(re.search(r"^Pages:\s+(\d+)", info, re.M).group(1))
    share = -(-pages // (os.cpu_count() or 1))
    # pdftoppm pads each page number in a file name to the digits of the PDF's page count, so a process that renders
    # only some pages names its files as one process rendering all of them would.
    renders = []
    for first in range(1, pages + 1, share):
        last = min(first + share - 1, pages)
        renders.append(subprocess.Popen(["pdftoppm", "-r", "36", "-png", "-f", str(first), "-l", str(last), str(pdf),
                                         str(folder / "slide")]))
    for render in renders:
        if render.wait() != 0:
            raise subprocess.CalledProcessError(render.returncode, render.args)


def save_with_keynote(out: Outputs, slides: list[Slide], style: Style, *, keep_open: bool):
    """Import out.pptx into Keynote, set the dissolves into step slides, save the deck, give its connection lines their
    gaps, and save the PDF, the baseline export, and the PNG previews. Keynote keeps the deck open when KEEP_OPEN is
    set."""
    document = open_in_keynote(out.pptx)
    steps = ",".join(str(n) for n, sl in enumerate(slides, 0) if sl.continues and n > 0)
    finish = keynote_script("finish.applescript", document, str(out.key), steps)
    if finish.returncode != 0:
        sys.exit(f"Keynote could not save {out.key}: {finish.stderr.strip()}")
    # Keynote's PowerPoint import joins a connection line to the edges of its objects, and only the saved document
    # can hold the gap between them.
    gaps = {key: gap for key, gap in connector_gaps(slides, style).items() if gap}
    if gaps:
        try:
            keyfile.set_connection_outsets(out.key, gaps)
        except (ValueError, IndexError, KeyError) as e:
            print(f"warning: connection lines in {out.key.name} keep no gap, because the file was not as expected: {e}")
    document = open_in_keynote(out.key)
    publish = keynote_script("publish.applescript", document, str(out.pdf), str(out.baseline),
                             "keep" if keep_open else "close")
    if publish.returncode != 0:
        sys.exit(f"Keynote could not export {out.key}: {publish.stderr.strip()}")
    out.record.write_text(digest(out.key) + "\n")
    write_previews(out.pdf, out.png)


@dataclasses.dataclass
class Talk:
    """A talk with its scenes applied and its objects placed."""

    slides: list[Slide]
    style: Style
    errors: list[str]


def load(text: str, folder: pathlib.Path) -> Talk:
    """The talk in TEXT, which sits in FOLDER. A `style:` property names a stylesheet relative to FOLDER, which is
    read on top of the house style. Raises StyleError when a stylesheet cannot be read."""
    props, _ = parse_front_matter(text.splitlines())
    style = load_style(folder / props["style"] if props.get("style") else None)
    errs: list[str] = []
    slides = parse(text, errs)
    prev = None
    for s in slides:
        apply_scene(s, prev, style, errs)
        errs += [f"line {s.line}: {e}" for e in math_problems(s, style)[0]]
        layout(s, style, errs)
        prev = s
    return Talk(slides, style, errs)


def slide_texts(sl: Slide, style: Style) -> list[str]:
    """Every text of SL that inline markup applies to, with the LaTeX of a math object written as $$math$$."""
    texts = [sl.title] + sl.body
    texts += [f"$${o.text}$$" if o.look(style).math else o.text for o in sl.objs.values() if o.kind in style.kinds]
    texts += [cell for t in sl.tables for row in t.shown_rows for cell in row]
    return texts


def math_problems(sl: Slide, style: Style) -> tuple[list[str], list[str]]:
    """The LaTeX errors and warnings of the math on SL."""
    errors, warnings = [], []
    for text in slide_texts(sl, style):
        for src in math_spans(text):
            try:
                warnings += latex.parse(src, lambda name: style.colors.get(name))[1]
            except latex.LatexError as e:
                errors.append(str(e))
    return errors, warnings


def write_pptx(src: pathlib.Path, out: Outputs) -> Talk:
    talk = load(src.read_text(), src.parent)
    for e in talk.errors:
        print("error:", e, file=sys.stderr)
    if talk.errors:
        sys.exit(1)
    for w in lint(talk.slides, talk.style):
        print("lint:", w)
    out.pptx.parent.mkdir(parents=True, exist_ok=True)
    make_deck(talk.slides, talk.style).save(out.pptx)
    print("wrote", out.pptx)
    return talk


def build(src: pathlib.Path, *, force: bool, open_deck: bool):
    out = outputs(src)
    source = digest(src)
    # write_pptx exits on errors in the talk before prepare_overwrite closes the deck, so errors in the talk leave the
    # deck open.
    talk = write_pptx(src, out)
    prepare_overwrite(out, force=force)
    save_with_keynote(out, talk.slides, talk.style, keep_open=open_deck)
    out.source_record.write_text(source + "\n")
    print("wrote", out.key)
    print("wrote", out.pdf)
    print("previews in", out.png)
    if open_deck:
        # Keynote shows the deck it already has open instead of opening a second copy.
        subprocess.run(["open", "-a", str(keynote().path), str(out.key)], check=True)
        print(f"opened {out.key.name} in Keynote")


def timing(slides: list[Slide], wpm: float):
    """Spoken time per slide from the script's word count, against <!-- 1m 15s --> checkpoints. Unnumbered slides
    stay out of the running total."""
    elapsed = 0.0
    fmt = lambda s: f"{int(s // 60)}:{int(s % 60):02d}"
    for n, sl in enumerate(slides, 1):
        words = len(" ".join(sl.notes).split())
        title = re.sub(r"[*`]", "", sl.title)
        if sl.unnumbered:
            print(f"{n:>3}  {words:>4} words  {fmt(words / wpm * 60):>5}  {'unnumbered':<11}  {title[:48]}")
            continue
        elapsed += words / wpm * 60
        plan = f"   planned {fmt(sl.checkpoint)}  ({elapsed - sl.checkpoint:+.0f} s)" if sl.checkpoint is not None else ""
        print(f"{n:>3}  {words:>4} words  {fmt(words / wpm * 60):>5}  total {fmt(elapsed):>5}  {title[:48]}{plan}")


def notes_export(doc: str):
    result = keynote_script("notes-export.applescript", doc, seconds=120)
    if result.returncode != 0:
        sys.exit(f"Keynote could not read the notes of {doc}: {result.stderr.strip()}")
    print(result.stdout.replace("\r", "\n").replace("\u2028", "\n").rstrip() + "\n")


def notes_import(doc: str, path: pathlib.Path):
    """Write back the notes of every '## N. title' section in a file made by notes-export."""
    sections = re.split(r"^## (\d+)\. .*$", path.read_text(), flags=re.M)
    for n, body in zip(sections[1::2], sections[2::2]):
        result = keynote_script("notes-set.applescript", doc, n, body.strip(), seconds=60)
        if result.returncode != 0:
            sys.exit(f"Keynote could not set the notes of slide {n} of {doc}: {result.stderr.strip()}")
    print(f"updated notes of {len(sections) // 2} slides in {doc}")


# ---------------------------------------------------------------- command line


def main(argv: list[str] | None = None):
    parser = argparse.ArgumentParser(prog="md-to-key", description="Compile a talk written in Markdown into a Keynote deck.")
    commands = parser.add_subparsers(dest="command", required=True, metavar="COMMAND")
    build_cmd = commands.add_parser("build", help="write TALK.key beside TALK.md, and the .pptx, .pdf and PNG previews "
                                                  "in .md-to-key/TALK/, then open TALK.key in Keynote")
    build_cmd.add_argument("--force", action="store_true", help="overwrite TALK.key even if it changed after the last build")
    build_cmd.add_argument("--no-open", dest="open_deck", action="store_false", help="leave TALK.key closed in Keynote")
    pptx_cmd = commands.add_parser("pptx", help="write only .md-to-key/TALK/TALK.pptx, without Keynote")
    pull_cmd = commands.add_parser("pull", help="copy the moves and resizes made in TALK.key into the scene lines")
    pull_cmd.add_argument("--dry-run", action="store_true", help="list the edits without writing TALK.md")
    lint_cmd = commands.add_parser("lint", help="report slides that break the house rules")
    time_cmd = commands.add_parser("time", help="spoken time per slide, against <!-- 1m 15s --> checkpoints")
    for cmd in (build_cmd, pptx_cmd, pull_cmd, lint_cmd, time_cmd):
        cmd.add_argument("talk", type=pathlib.Path, metavar="TALK.md")
    time_cmd.add_argument("wpm", type=float, nargs="?", default=130, metavar="WPM", help="words per minute, 130 by default")
    export_cmd = commands.add_parser("notes-export", help="print the presenter notes of an open Keynote document as Markdown")
    import_cmd = commands.add_parser("notes-import", help="write notes edited in a notes-export file back into the document")
    for cmd in (export_cmd, import_cmd):
        cmd.add_argument("doc", metavar="DOC", help='document name as Keynote shows it, such as "Deck.key"')
    import_cmd.add_argument("notes", type=pathlib.Path, metavar="NOTES.md")
    args = parser.parse_args(argv)

    talk = getattr(args, "talk", None)
    if talk is not None and talk.suffix != ".md":
        parser.error(f"{talk} is not a .md file. Pass the talk's Markdown source.")
    if talk is not None and not talk.is_file():
        parser.error(f"{talk} does not exist.")
    try:
        run(args, talk)
    except StyleError as e:
        sys.exit(f"error: {e}")


def run(args, talk: pathlib.Path | None):
    if args.command == "build":
        build(talk, force=args.force, open_deck=args.open_deck)
    elif args.command == "pptx":
        write_pptx(talk, outputs(talk))
    elif args.command == "pull":
        from .pull import pull  # pull builds on this module
        pull(talk, dry_run=args.dry_run)
    elif args.command == "lint":
        loaded = load(talk.read_text(), talk.parent)
        for m in loaded.errors + lint(loaded.slides, loaded.style):
            print(m)
    elif args.command == "time":
        errors: list[str] = []
        slides = parse(talk.read_text(), errors)
        if errors:
            sys.exit("\n".join(f"error: {e}" for e in errors))
        timing(slides, args.wpm)
    elif args.command == "notes-export":
        notes_export(args.doc)
    elif args.command == "notes-import":
        notes_import(args.doc, args.notes)


if __name__ == "__main__":
    main()
