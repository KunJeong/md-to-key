"""Compile a talk script written in Markdown into a Keynote deck.

    md-to-key build TALK.md        TALK.md -> TALK.key beside it, with the .pptx, .pdf and
                                   PNG previews in .md-to-key/TALK/
    md-to-key pptx TALK.md         stop after writing the .pptx
    md-to-key pull TALK.md         copy the moves and resizes made in TALK.key into the scene lines
    md-to-key lint TALK.md         report slides that break the house rules
    md-to-key time TALK.md [WPM]   spoken time per slide, against <!-- 1m 15s --> checkpoints
    md-to-key notes-export DOC     print the presenter notes of an open Keynote document as Markdown
    md-to-key notes-import DOC MD  write notes edited in that Markdown back into the document

Source format, one file for the whole talk:

    ---
    title: "Name: rest of title"  front matter; a title adds a cover slide, and the content
    ---                           before the first slide heading belongs to the cover
    # Section                     footer label for the slides that follow
    ## **Keyword** rest of title  one slide; **bold** marks the keyword
    > on-slide body line          body text box, 48 pt; on the cover, the byline
    | A | B |                     table below the body text
    ```scene ... ```              shapes and arrows, see SCENE below
    ```python {#id @x,y caption="PySpec" numbers}   code panel, highlighted
    anything else                 presenter notes, i.e. the spoken script

SCENE lines:

    ...                                   first line only: inherit the previous slide's
                                          scene and join the two slides with Magic Move
    ID[,ID] [KIND] ["TEXT"] [@X,Y] [WxH] [FLAGS] [key=value]
                                          create the object, or update it if ID exists
    -ID[,ID]                              remove objects and their arrows
    A[,A] -> B[,B] [hi|dots] [key=value]  arrow; several ends share one bend
    A -- B                                same without a head
    -A -> B                               remove that arrow

KINDS: box hi solid blue azure frame text note label dim red mark infer
FLAGS: mono square top left bold
KEYS:  right-of= left-of= below= above= gap=  in=FRAME  cx= cy=  on=ID match="substring"
       label="NAME" (infer)  out=SIDE[:pos] in=SIDE[:pos] bend=N  (arrows)

Sizes are not configurable: titles 78 pt, text 48 pt, code 45 pt, footer 42/36 pt.
Box sizes default to the text they hold, so text never shrinks to fit.
"""
from __future__ import annotations

import argparse
import collections
import copy
import dataclasses
import hashlib
import pathlib
import re
import subprocess
import sys
import time

from lxml import etree
from PIL import ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

HERE = pathlib.Path(__file__).resolve().parent
TEMPLATE = HERE / "assets" / "basic-white.pptx"
KEYNOTE_APP = "/Applications/Keynote Creator Studio.app"

# ---------------------------------------------------------------- style tokens
# Measured from the 2026-10 ASE deck: Keynote's standard palette on white, 1920x1080.

W, H = 1920, 1080
MARGIN_X = 99

INK, GRAY, DIM, RULE = "000000", "5E5E5E", "929292", "D5D5D5"
BOX_FILL, CORAL, CORAL_LINE = "EAEAEA", "FF644E", "FF634D"
SALMON, SALMON_ALPHA = "FF968C", 0.40
SKY, AZURE = "55C1FF", "00A1FF"
CODE_BG_ALPHA = 0.135
KEYWORD, NAME = "0076BA", "004D7F"

TITLE_PT, TEXT_PT, CODE_PT, SECTION_PT, PAGE_PT, CAPTION_PT = 78, 48, 45, 42, 36, 45
TITLE_TRACK = -0.03 * TITLE_PT  # titles are set 3% tighter than body text
TEXT_PITCH, CODE_PITCH = 58, 60
STROKE, ARROW_STROKE, GAP, RADIUS = 4, 6, 12, 16
RULE_STROKE = 3  # inference bars and table rules
PAD_X, PAD_Y = 30, 6
CELL_PAD_X, CELL_PAD_Y = 30, 13
CELL_SLACK = 4  # Keynote wraps cell text that fills its column exactly
INFER_GAP = 24  # extra space around an inference bar
TITLE_Y, BODY_Y, FOOTER_Y = 79, 246, 999
BLOCK_GAP = 40  # between the body text and the tables below it
COVER_GAP = 60  # between the cover title and the byline

FONTS = {  # face -> (family name Keynote resolves, bold flag, file, ttc index)
    "regular": ("Helvetica Neue", False, "/System/Library/Fonts/HelveticaNeue.ttc", 0),
    "bold": ("Helvetica Neue", True, "/System/Library/Fonts/HelveticaNeue.ttc", 1),
    "medium": ("Helvetica Neue Medium", False, "/System/Library/Fonts/HelveticaNeue.ttc", 10),
    "mono": ("JetBrainsMonoNL Nerd Font", False, str(pathlib.Path.home() / "Library/Fonts/JetBrainsMonoNLNerdFont-Regular.ttf"), 0),
    "monobold": ("JetBrainsMonoNL Nerd Font", True, str(pathlib.Path.home() / "Library/Fonts/JetBrainsMonoNLNerdFont-Bold.ttf"), 0),
}

# kind -> fill, fill alpha, outline, text color, face, horizontal align
KINDS = {
    "box": (BOX_FILL, None, RULE, INK, "medium", "ctr"),
    "hi": (SALMON, SALMON_ALPHA, CORAL_LINE, INK, "medium", "ctr"),
    "solid": (CORAL_LINE, None, None, "FFFFFF", "medium", "ctr"),
    "blue": (SKY, None, None, INK, "medium", "ctr"),
    "azure": (AZURE, None, None, INK, "medium", "ctr"),
    "frame": (None, None, RULE, DIM, "medium", "ctr"),
    "text": (None, None, None, INK, "regular", "l"),
    "note": (None, None, None, GRAY, "regular", "l"),
    "label": (None, None, None, INK, "medium", "ctr"),
    "dim": (None, None, None, DIM, "medium", "ctr"),
    "red": (None, None, None, CORAL, "medium", "ctr"),
    "mark": (SALMON, SALMON_ALPHA, CORAL_LINE, INK, "medium", "ctr"),
    "infer": (None, None, None, INK, "mono", "ctr"),
}
FLAGS = {"mono", "square", "top", "left", "bold"}
RELATIONS = ("right-of", "left-of", "below", "above", "in")  # keys that place an object relative to another

# ---------------------------------------------------------------- text runs

_font_cache: dict = {}


def font(face: str, pt: float) -> ImageFont.FreeTypeFont:
    key = (face, pt)
    if key not in _font_cache:
        _, _, path, index = FONTS[face]
        _font_cache[key] = ImageFont.truetype(path, pt, index=index)
    return _font_cache[key]


@dataclasses.dataclass
class Run:
    text: str
    face: str
    color: str
    sub: bool = False


KEYWORDS = {
    "if", "else", "elif", "def", "return", "for", "in", "not", "and", "or", "assert",
    "while", "rule", "relation", "def", "var", "syntax", "otherwise", "let", "None", "True", "False",
}
TOKEN = re.compile(r"(?P<ws>\s+)|(?P<cmt>#.*)|(?P<dash>--)|(?P<word>[A-Za-z_][A-Za-z0-9_]*)|(?P<num>\d+)|(?P<br>[\[\](){}])|(?P<op>.)")


def highlight(code: str, face: str = "mono", base: str = INK) -> list[Run]:
    """Color code with the deck's palette: keywords, names, brackets, plain."""
    runs: list[Run] = []
    prev = ""
    for m in TOKEN.finditer(code):
        kind, tok = m.lastgroup, m.group()
        if kind == "cmt" or kind == "br":
            color = DIM
        elif kind == "dash" or (kind == "word" and tok in KEYWORDS):
            color = KEYWORD
        elif kind == "word" and (prev in {".", "rule", "def", "relation"} or (tok.isupper() and len(tok) > 1)):
            color = NAME
        elif kind == "op" and tok == ".":
            color = NAME
        else:
            color = base
        if kind != "ws":
            prev = tok
        if runs and runs[-1].color == color and runs[-1].face == face:
            runs[-1].text += tok
        else:
            runs.append(Run(tok, face, color))
    return runs


INLINE = re.compile(r"\*\*(?P<b>.+?)\*\*|`(?P<m>[^`]+)`|_\{(?P<s>[^}]+)\}")


def parse_inline(text: str, face: str, color: str, mono: bool = False) -> list[Run]:
    """**bold**, `code`, _{subscript}. Plain spans in a mono object are highlighted."""
    runs: list[Run] = []
    pos = 0

    def plain(s: str):
        if not s:
            return
        runs.extend(highlight(s, face, color) if mono else [Run(s, face, color)])

    for m in INLINE.finditer(text):
        plain(text[pos:m.start()])
        if m.group("b") is not None:
            runs.append(Run(m.group("b"), "monobold" if mono else "bold", color))
        elif m.group("m") is not None:
            runs.extend(highlight(m.group("m"), "mono", color))
        else:
            runs.append(Run(m.group("s"), face, color, sub=True))
        pos = m.end()
    plain(text[pos:])
    return runs


def runs_width(runs: list[Run], pt: float) -> float:
    return sum(font(r.face, pt * (0.67 if r.sub else 1)).getlength(r.text) for r in runs)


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

    @property
    def mono(self):
        return "mono" in self.flags or self.kind == "infer"

    @property
    def pt(self):
        return CODE_PT if self.mono else TEXT_PT

    @property
    def pitch(self):
        return CODE_PITCH if self.mono else TEXT_PITCH

    def lines(self):
        fill, alpha, line, color, face, align = KINDS[self.kind]
        if "bold" in self.flags:
            face = "bold"
        if self.mono:
            face = "mono"
        return [parse_inline(t, face, color, self.mono) for t in self.text.split("\\n")] if self.text else []

    @property
    def cx(self):
        return self.x + self.w / 2

    @property
    def cy(self):
        return self.y + self.h / 2

    def row_top(self, row: int) -> float:
        """Top of text line ROW. The lines are centered vertically, and an inference bar sits above the last."""
        n = len(self.text.split("\\n")) if self.text else 0
        gap = INFER_GAP if self.kind == "infer" else 0
        return self.cy - (n * self.pitch + gap) / 2 + row * self.pitch + (gap if row == n - 1 else 0)


@dataclasses.dataclass
class Code:
    id: str
    lang: str
    source: str
    x: float = MARGIN_X
    y: float = 400
    caption: str = ""
    numbers: bool = False
    w: float | None = None
    h: float | None = None
    line: int = 0  # talk line of the opening fence


@dataclasses.dataclass
class Table:
    header: list[str]
    aligns: list[str]  # "l", "ctr" or "r" per column
    rows: list[list[str]]
    x: float = MARGIN_X
    y: float = BODY_Y
    cells: list = dataclasses.field(default_factory=list)  # runs per line per cell, header row first
    highlights: set = dataclasses.field(default_factory=set)  # (row, column) of cells written as ==text==
    widths: list[float] = dataclasses.field(default_factory=list)
    heights: list[float] = dataclasses.field(default_factory=list)

    @property
    def w(self):
        return sum(self.widths)

    @property
    def h(self):
        return sum(self.heights)


@dataclasses.dataclass
class Edge:
    src: str
    dst: str
    head: bool = True
    style: str = ""
    keys: dict = dataclasses.field(default_factory=dict)


@dataclasses.dataclass
class Slide:
    title: str
    section: str
    line: int
    body: list = dataclasses.field(default_factory=list)
    notes: list = dataclasses.field(default_factory=list)
    scene: list = dataclasses.field(default_factory=list)  # (talk line, text) of each scene line
    codes: list = dataclasses.field(default_factory=list)
    tables: list = dataclasses.field(default_factory=list)
    objs: dict = dataclasses.field(default_factory=dict)
    edges: list = dataclasses.field(default_factory=list)
    continues: bool = False
    checkpoint: int | None = None  # planned elapsed seconds at the end of this slide
    cover: bool = False  # the title slide made from the front matter


# ---------------------------------------------------------------- parsing

FENCE = re.compile(r"^```\s*(\w+)?\s*(\{.*\})?\s*$")
CHECKPOINT = re.compile(r"<!--\s*(?:(\d+)m)?\s*(?:(\d+)s)?\s*-->")
TOK = re.compile(r'(?:[^\s"]*"(?:[^"\\]|\\.)*")+[^\s"]*|\S+')
PROPERTY = re.compile(r"^([\w-]+):\s*(.*)$")
HIGHLIGHT = re.compile(r"==(.+)==")
TABLE_DELIMITER = re.compile(r"^\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?\s*$")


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


def parse(src: str) -> list[Slide]:
    slides: list[Slide] = []
    section = ""
    lines = src.splitlines()
    props, i = parse_front_matter(lines)
    if props.get("title"):
        slides.append(Slide(props["title"], "", 1, cover=True))
    while i < len(lines):
        ln = lines[i]
        if ln.startswith("## "):
            slides.append(Slide(ln[3:].strip(), section, i + 1))
        elif ln.startswith("# "):
            section = ln[2:].strip()
        elif not slides:
            pass
        elif ln.startswith(">"):
            slides[-1].body.append(ln[1:].strip())
        elif ln.startswith("|") and i + 1 < len(lines) and TABLE_DELIMITER.match(lines[i + 1]):
            j = i + 2
            while j < len(lines) and lines[j].startswith("|"):
                j += 1
            slides[-1].tables.append(parse_table(lines[i:j]))
            i = j - 1
        elif m := FENCE.match(ln):
            j = i + 1
            while j < len(lines) and not lines[j].startswith("```"):
                j += 1
            block = lines[i + 1:j]
            if m.group(1) == "scene":
                slides[-1].scene += [(i + 2 + k, text) for k, text in enumerate(block)]
            else:
                slides[-1].codes.append(parse_code(m.group(1) or "text", m.group(2) or "{}", block, i + 1))
            i = j
        elif ln.strip().startswith("<!--"):
            if t := CHECKPOINT.search(ln):
                slides[-1].checkpoint = int(t.group(1) or 0) * 60 + int(t.group(2) or 0)
            while "-->" not in lines[i]:
                i += 1
        else:
            slides[-1].notes.append(ln)
        i += 1
    return slides


def split_row(line: str) -> list[str]:
    """Cells of a Markdown table row, where `\\|` is a literal bar."""
    row = line.strip().removeprefix("|")
    if row.endswith("|") and not row.endswith("\\|"):
        row = row[:-1]
    return [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", row)]


def parse_table(block: list[str]) -> Table:
    """A GitHub Markdown table. Like GitHub, pad short rows with empty cells and drop extra cells."""
    header = split_row(block[0])
    n = len(header)

    def align(spec: str) -> str:
        if spec.startswith(":") and spec.endswith(":"):
            return "ctr"
        return "r" if spec.endswith(":") else "l"

    aligns = ([align(d) for d in split_row(block[1])] + ["l"] * n)[:n]
    rows = [(split_row(r) + [""] * n)[:n] for r in block[2:]]
    return Table(header, aligns, rows)


def parse_code(lang: str, attrs: str, block: list[str], line: int) -> Code:
    c = Code(id="", lang=lang, source="\n".join(block), line=line)
    for tok in TOK.findall(attrs.strip("{}")):
        if tok.startswith("#"):
            c.id = tok[1:]
        elif tok.startswith("@"):
            c.x, c.y = map(float, tok[1:].split(","))
        elif tok == "numbers":
            c.numbers = True
        elif "=" in tok:
            k, v = tok.split("=", 1)
            setattr(c, k, v.strip('"'))
    return c


def split_ids(tok: str) -> list[str]:
    return [t for t in tok.split(",") if t]


SIZE = re.compile(r"\d+(\.\d+)?x\d+(\.\d+)?")


def placement_kind(tok: str) -> str | None:
    """The kind of placement token TOK is, as Obj.token_lines records it, or None for any other token."""
    if tok.startswith("@"):
        return "@"
    if SIZE.fullmatch(tok):
        return "size"
    key = tok.split("=", 1)[0] if "=" in tok else None
    if key in RELATIONS:
        return "rel"
    return key if key in ("gap", "cx", "cy") else None


def apply_scene(slide: Slide, prev: Slide | None, errors: list[str]):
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
            dsts = split_ids("".join(t for t in toks[k + 1:] if "=" not in t and t not in ("hi", "dots")))
            style = " ".join(t for t in toks[k + 1:] if t in ("hi", "dots"))
            keys = dict(t.split("=", 1) for t in toks[k + 1:] if "=" in t)
            for s in srcs:
                for d in dsts:
                    slide.edges = [e for e in slide.edges if (e.src, e.dst) != (s, d)]
                    if not remove:
                        slide.edges.append(Edge(s, d, arrow == "->", style, dict(keys, group=f"{','.join(srcs)}>{','.join(dsts)}")))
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
                if t in KINDS:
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
                if kind := placement_kind(t):
                    o.token_lines[kind] = no


# ---------------------------------------------------------------- layout


def code_geometry(c: Code):
    rows = c.source.split("\n")
    cw = font("mono", CODE_PT).getlength("x")
    num_w = (len(str(len(rows))) + 1) * cw if c.numbers else 0
    text_w = max(len(r) for r in rows) * cw + num_w
    cap_w = font("regular", CAPTION_PT).getlength(c.caption) if c.caption else 0
    pad = 36
    top = (31 + 77) if c.caption else pad
    w = float(c.w) if c.w else max(text_w, cap_w) + 2 * pad
    h = float(c.h) if c.h else top + len(rows) * CODE_PITCH + pad
    return dict(pad=pad, top=top, cw=cw, num_w=num_w, w=w, h=h, rows=rows)


def layout(slide: Slide, errors: list[str]):
    codes = {c.id: c for c in slide.codes if c.id}
    for c in slide.codes:
        g = code_geometry(c)
        c.w, c.h = g["w"], g["h"]
    done: set = set()

    def size(o: Obj):
        lines = o.lines()
        if o.w is None or o.h is None:
            o.keys["_auto"] = "1"
        if o.w is None:
            o.w = (max((runs_width(r, o.pt) for r in lines), default=0) + 2 * PAD_X) if lines else 200
        if o.h is None:
            o.h = len(lines) * o.pitch + 2 * PAD_Y if lines else 70
            if o.kind == "infer":
                o.h += INFER_GAP

    def place(o: Obj, stack=()):
        if o.id in done:
            return
        if o.id in stack:
            errors.append(f"line {slide.line}: placement cycle at {o.id}")
            return
        size(o)
        gap = float(o.keys.get("gap", 40))
        ref_id = next((o.keys[k] for k in RELATIONS + ("on",) if k in o.keys), None)
        ref = slide.objs.get(ref_id) if ref_id else None
        if ref is not None:
            place(ref, stack + (o.id,))
        if "on" in o.keys:
            mark_on(o, ref or codes.get(o.keys["on"]), errors, slide)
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
        elif "in" in o.keys:  # below the frame's label, inset 19 on each side
            if o.keys.get("_auto"):
                o.w = ref.w - 38
            o.x, o.y = ref.x + 19, ref.y + 93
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

    y = BODY_Y + (len(slide.body) * TEXT_PITCH + BLOCK_GAP if slide.body else 0)
    for t in slide.tables:
        layout_table(t, y)
        y += t.h + BLOCK_GAP


def layout_table(t: Table, y: float):
    """Size each column to its widest cell and each row to its tallest, with the table's top at Y."""
    rows = [t.header] + t.rows
    t.highlights = {(r, c) for r, row in enumerate(rows) for c, text in enumerate(row) if HIGHLIGHT.fullmatch(text)}

    def split(text: str, face: str) -> list[list[Run]]:
        if m := HIGHLIGHT.fullmatch(text):
            text = m.group(1)
        return [parse_inline(part, face, INK) for part in re.split(r"<br\s*/?>", text)]

    t.cells = [[split(c, "bold" if r == 0 else "regular") for c in row] for r, row in enumerate(rows)]
    t.widths = [max(runs_width(line, TEXT_PT) for cell in column for line in cell) + 2 * CELL_PAD_X + CELL_SLACK
                for column in zip(*t.cells)]
    t.heights = [max(len(cell) for cell in row) * TEXT_PITCH + 2 * CELL_PAD_Y for row in t.cells]
    t.x, t.y = MARGIN_X, y


def mark_on(o: Obj, target, errors, slide):
    """Place a highlight rectangle over a substring of a code panel or a text object."""
    sub = o.keys.get("match", "")
    if isinstance(target, Code):
        g = code_geometry(target)
        row = int(o.keys.get("line", 0)) - 1 if "line" in o.keys else next(
            (i for i, r in enumerate(g["rows"]) if sub in r), -1)
        if row < 0:
            errors.append(f"line {slide.line}: {o.id}: {sub!r} not found in code {target.id}")
            o.x, o.y, o.w, o.h = 0, 0, 10, 10
            return
        col = g["rows"][row].find(sub) if sub else 0
        n = len(sub) if sub else len(g["rows"][row])
        o.x = target.x + g["pad"] + g["num_w"] + col * g["cw"] - 13
        o.y = target.y + g["top"] + row * CODE_PITCH - 13
        o.w, o.h = n * g["cw"] + 26, CODE_PITCH + 26
    elif isinstance(target, Obj):
        lines = [l for l in target.text.split("\\n")]
        row = next((i for i, l in enumerate(lines) if sub in l), -1)
        if row < 0:
            errors.append(f"line {slide.line}: {o.id}: {sub!r} not found in {target.id}")
            return
        full = target.lines()[row]
        prefix = parse_inline(lines[row][:lines[row].find(sub)], "mono" if target.mono else "medium", INK, target.mono)
        part = parse_inline(sub, "mono" if target.mono else "medium", INK, target.mono)
        line_w = runs_width(full, target.pt)
        if KINDS[target.kind][5] == "ctr" and "left" not in target.flags:
            start = target.cx - line_w / 2
        else:
            start = target.x + (0 if target.kind in ("text", "note") else PAD_X)
        o.x = start + runs_width(prefix, target.pt) - 6
        o.w = runs_width(part, target.pt) + 12
        o.y, o.h = target.row_top(row) - 4, target.pitch + 8
    o.flags.add("square")


# ---------------------------------------------------------------- arrows


def port(o: Obj, side: str):
    side, _, pos = side.partition(":")
    f = float(pos) if pos else None
    along = lambda lo, span: lo + span / 2 if f is None else (f if f > 1 else lo + span * f)
    return {
        "right": (o.x + o.w + GAP, along(o.y, o.h)),
        "left": (o.x - GAP, along(o.y, o.h)),
        "bottom": (along(o.x, o.w), o.y + o.h + GAP),
        "top": (along(o.x, o.w), o.y - GAP),
    }[side], side


def default_sides(a: Obj, b: Obj):
    if b.x >= a.x + a.w - 1:
        return "right", "left"
    if b.x + b.w <= a.x + 1:
        return "left", "right"
    return ("bottom", "top") if b.y >= a.y + a.h else ("top", "bottom")


def route(slide: Slide, e: Edge):
    a, b = slide.objs[e.src], slide.objs[e.dst]
    s_out, s_in = default_sides(a, b)
    (x1, y1), so = port(a, e.keys.get("out", s_out))
    (x2, y2), si = port(b, e.keys.get("in", s_in))
    horiz = lambda s: s in ("left", "right")
    if horiz(so) and horiz(si):
        if abs(y1 - y2) < 1:
            return [(x1, y1), (x2, y2)]
        xm = float(e.keys["bend"]) if "bend" in e.keys else shared_bend(slide, e, "x")
        return [(x1, y1), (xm, y1), (xm, y2), (x2, y2)]
    if not horiz(so) and not horiz(si):
        if abs(x1 - x2) < 1:
            return [(x1, y1), (x2, y2)]
        ym = float(e.keys["bend"]) if "bend" in e.keys else shared_bend(slide, e, "y")
        return [(x1, y1), (x1, ym), (x2, ym), (x2, y2)]
    if horiz(so):
        return [(x1, y1), (x2, y1), (x2, y2)]
    return [(x1, y1), (x1, y2), (x2, y2)]


def shared_bend(slide: Slide, e: Edge, axis: str):
    """Arrows declared on one line bend at one coordinate, so fan-outs and merges share a trunk."""
    group = [g for g in slide.edges if g.keys.get("group") == e.keys.get("group")]
    pts = []
    for g in group:
        a, b = slide.objs[g.src], slide.objs[g.dst]
        s_out, s_in = default_sides(a, b)
        p1, _ = port(a, g.keys.get("out", s_out))
        p2, _ = port(b, g.keys.get("in", s_in))
        pts.append((p1, p2))
    i = 0 if axis == "x" else 1
    if len({p1 for p1, _ in pts}) == 1:  # fan-out from one port: bend near the source
        return pts[0][0][i] + (min(abs(p2[i] - p1[i]) for p1, p2 in pts) / 2) * (1 if pts[0][1][i] > pts[0][0][i] else -1)
    near = min((p2[i] for _, p2 in pts), key=lambda v: abs(v - pts[0][0][i]))
    return (max(p1[i] for p1, _ in pts) + near) / 2 if near > pts[0][0][i] else (min(p1[i] for p1, _ in pts) + near) / 2


# ---------------------------------------------------------------- pptx output

P = lambda v: Emu(int(round(v * 12700)))
NO_TABLE_STYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # PowerPoint's "No Style, No Grid"


def set_alpha(spPr, alpha):
    clr = spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(alpha * 100000)))


def style_line(shape, color, width, head=False, dots=False):
    ln = shape.line._get_or_add_ln()
    for child in list(ln):
        ln.remove(child)
    ln.set("w", str(int(width * 12700)))
    fill = etree.SubElement(ln, qn("a:solidFill"))
    etree.SubElement(fill, qn("a:srgbClr")).set("val", color)
    if dots:
        etree.SubElement(ln, qn("a:prstDash")).set("val", "sysDot")
    if head:
        t = etree.SubElement(ln, qn("a:tailEnd"))
        t.set("type", "triangle")
        t.set("w", "lg")
        t.set("len", "lg")


def write_runs(tf, lines: list[list[Run]], pt: float, pitch: float, align: str, track: float = 0):
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    for k, runs in enumerate(lines or [[]]):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = {"ctr": PP_ALIGN.CENTER, "l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT}[align]
        p.line_spacing = Pt(pitch)
        p.space_before = p.space_after = Pt(0)  # the template adds paragraph spacing
        for r in runs:
            fam, bold, _, _ = FONTS[r.face]
            run = p.add_run()
            run.text = r.text
            run.font.name, run.font.bold, run.font.size = fam, bold, Pt(pt)
            run.font.color.rgb = RGBColor.from_string(r.color)
            if r.sub:
                run._r.get_or_add_rPr().set("baseline", "-25000")
            if track:
                run._r.get_or_add_rPr().set("spc", str(int(track * 100)))


def add_text(slide, x, y, w, h, lines, pt, pitch, align="l", anchor=MSO_ANCHOR.TOP, track=0):
    tb = slide.shapes.add_textbox(P(x), P(y), P(w), P(h))
    tf = tb.text_frame
    for m in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{m}", 0)
    tf.vertical_anchor = anchor
    write_runs(tf, lines, pt, pitch, align, track)
    return tb


def add_path(s, pts, color, width, head=False, dots=False):
    """An open path through PTS, drawn as a freeform shape."""
    fb = s.shapes.build_freeform(P(pts[0][0]), P(pts[0][1]), scale=1.0)
    fb.add_line_segments([(P(x), P(y)) for x, y in pts[1:]], close=False)
    sh = fb.convert_to_shape()
    sh.fill.background()
    sh.shadow.inherit = False
    style_line(sh, color, width, head=head, dots=dots)


def add_infer(s, o: Obj):
    """An inference rule: premise lines, a bar as wide as the object, the conclusion, and the label right of the bar."""
    *premises, conclusion = o.lines() or [[]]
    if premises:
        add_text(s, o.x, o.row_top(0), o.w, len(premises) * o.pitch, premises, o.pt, o.pitch, "ctr")
    last = o.row_top(len(premises))
    bar_y = last - INFER_GAP / 2
    add_path(s, [(o.x, bar_y), (o.x + o.w, bar_y)], INK, RULE_STROKE)
    add_text(s, o.x, last, o.w, o.pitch, [conclusion], o.pt, o.pitch, "ctr")
    if label := o.keys.get("label"):
        runs = [Run(label, "regular", GRAY)]
        add_text(s, o.x + o.w + GAP, bar_y - CODE_PITCH / 2, runs_width(runs, CAPTION_PT) + 10, CODE_PITCH, [runs],
                 CAPTION_PT, CODE_PITCH, anchor=MSO_ANCHOR.MIDDLE)


def add_obj(s, o: Obj):
    if o.kind == "infer":
        add_infer(s, o)
        return
    fill, alpha, line, color, face, align = KINDS[o.kind]
    if "left" in o.flags:
        align = "l"
    has_shape = fill or line
    if not has_shape:
        x = o.x + (PAD_X if align == "l" and o.kind not in ("text", "note") else 0)
        add_text(s, x, o.y + PAD_Y, o.w, o.h - 2 * PAD_Y, o.lines(), o.pt, o.pitch, align)
        return
    rounded = "square" not in o.flags
    sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE, P(o.x), P(o.y), P(o.w), P(o.h))
    if rounded:
        sh.adjustments[0] = RADIUS / min(o.w, o.h)
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = RGBColor.from_string(fill)
        if alpha:
            set_alpha(sh.fill._xPr, alpha)
    else:
        sh.fill.background()
    if line:
        style_line(sh, line, STROKE)
    else:
        sh.line.fill.background()
    sh.shadow.inherit = False
    tf = sh.text_frame
    for m in ("left", "right"):
        setattr(tf, f"margin_{m}", P(PAD_X if align == "l" else 4))
    tf.margin_top = P(16 if "top" in o.flags or o.kind == "frame" else 0)
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP if ("top" in o.flags or o.kind == "frame") else MSO_ANCHOR.MIDDLE
    write_runs(tf, o.lines(), o.pt, o.pitch, align)


def add_edge(s, slide: Slide, e: Edge):
    color = CORAL_LINE if ("hi" in e.style or "dots" in e.style) else RULE
    add_path(s, route(slide, e), color, ARROW_STROKE, head=e.head, dots="dots" in e.style)


def add_cell_border(tcPr, side: str, color: str | None):
    """Border SIDE of a table cell, one of L, R, T and B, or no border when COLOR is None."""
    ln = etree.SubElement(tcPr, qn(f"a:ln{side}"))
    if color is None:
        etree.SubElement(ln, qn("a:noFill"))
        return
    ln.set("w", str(int(RULE_STROKE * 12700)))
    etree.SubElement(etree.SubElement(ln, qn("a:solidFill")), qn("a:srgbClr")).set("val", color)


def add_table(s, t: Table):
    """A table with a black rule under the header, a gray rule under every other row, and no other borders."""
    table = s.shapes.add_table(len(t.cells), len(t.widths), P(t.x), P(t.y), P(t.w), P(t.h)).table
    table._tbl.tblPr.set("bandRow", "0")
    table._tbl.tblPr.find(qn("a:tableStyleId")).text = NO_TABLE_STYLE
    for column, w in zip(table.columns, t.widths):
        column.width = P(w)
    for row, h in zip(table.rows, t.heights):
        row.height = P(h)
    rule_below = lambda r: INK if r == 0 else RULE
    for r, row in enumerate(t.cells):
        for c, (lines, align) in enumerate(zip(row, t.aligns)):
            cell = table.cell(r, c)
            write_runs(cell.text_frame, lines, TEXT_PT, TEXT_PITCH, align)
            # Keynote insets cell text by the smallest of the four cell margins on every side.
            # The wider side padding is therefore a first-line indent and a right indent, which Keynote keeps
            # while it drops a left indent. Each line of a cell is its own paragraph.
            for p in cell.text_frame.paragraphs:
                pPr = p._p.get_or_add_pPr()
                pPr.set("indent", str(P(CELL_PAD_X - CELL_PAD_Y)))
                pPr.set("marR", str(P(CELL_PAD_X - CELL_PAD_Y)))
            cell.margin_left = cell.margin_right = cell.margin_top = cell.margin_bottom = P(CELL_PAD_Y)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tcPr = cell._tc.get_or_add_tcPr()
            add_cell_border(tcPr, "L", None)
            add_cell_border(tcPr, "R", None)
            add_cell_border(tcPr, "T", rule_below(r - 1) if r > 0 else None)
            add_cell_border(tcPr, "B", rule_below(r))
            if (r, c) in t.highlights:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(SALMON)
                set_alpha(tcPr, SALMON_ALPHA)
            else:
                cell.fill.background()


def cover_lines(title: str) -> list[list[Run]]:
    """The cover title in bold, wrapped to the slide width. A part up to the first colon gets its own gray line."""
    name, colon, rest = title.partition(": ")
    lines = [[Run(name + ":", "bold", GRAY)]] if colon else []
    width = lambda text: runs_width([Run(text, "bold", INK)], TITLE_PT) + TITLE_TRACK * len(text)
    line = ""
    for word in (rest if colon else title).split():
        if line and width(f"{line} {word}") > W - 2 * MARGIN_X:
            lines.append(parse_inline(line, "bold", INK))
            line = word
        else:
            line = f"{line} {word}".strip()
    return lines + [parse_inline(line, "bold", INK)]


def add_cover(s, sl: Slide):
    """The title and the byline as one block, centered vertically."""
    title = cover_lines(sl.title)
    title_h = len(title) * TITLE_PT * 1.2
    byline_h = len(sl.body) * TEXT_PITCH
    y = (H - title_h - (COVER_GAP + byline_h if sl.body else 0)) / 2
    add_text(s, MARGIN_X, y, W - 2 * MARGIN_X, title_h, title, TITLE_PT, TITLE_PT * 1.2, track=TITLE_TRACK)
    if sl.body:
        add_text(s, MARGIN_X, y + title_h + COVER_GAP, W - 2 * MARGIN_X, byline_h,
                 [parse_inline(b, "regular", INK) for b in sl.body], TEXT_PT, TEXT_PITCH)


def add_code(s, c: Code):
    g = code_geometry(c)
    panel = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, P(c.x), P(c.y), P(c.w), P(c.h))
    panel.adjustments[0] = 24 / min(c.w, c.h)
    panel.fill.solid()
    panel.fill.fore_color.rgb = RGBColor.from_string(RULE)
    set_alpha(panel.fill._xPr, CODE_BG_ALPHA)
    panel.line.fill.background()
    panel.shadow.inherit = False
    if c.caption:
        add_text(s, c.x + g["pad"] + 5, c.y + 31, c.w - 2 * g["pad"], 60, [[Run(c.caption, "regular", GRAY)]], CAPTION_PT, CODE_PITCH)
    width = len(str(len(g["rows"])))
    lines = []
    for i, row in enumerate(g["rows"]):
        runs = [Run(f"{i + 1:>{width}} ", "mono", RULE)] if c.numbers else []
        lines.append(runs + highlight(row))
    add_text(s, c.x + g["pad"], c.y + g["top"], c.w - g["pad"], len(g["rows"]) * CODE_PITCH, lines, CODE_PT, CODE_PITCH)


def named(s, name: str, add, *args, **kwargs):
    """Call ADD(s, ...) and name every shape it adds after NAME. Keynote keeps these names through edits and export."""
    before = len(s.shapes)
    add(s, *args, **kwargs)
    for shape in list(s.shapes)[before:]:
        shape.name = f"md-to-key {name}"


def make_deck(slides: list[Slide]) -> Presentation:
    prs = Presentation(str(TEMPLATE))
    for sid in list(prs.slides._sldIdLst):
        prs.part.drop_rel(sid.rId)
        prs.slides._sldIdLst.remove(sid)
    blank = prs.slide_layouts.get_by_name("Blank")
    total = len(slides)
    for n, sl in enumerate(slides, 1):
        s = prs.slides.add_slide(blank)
        for ph in list(s.placeholders):
            ph._element.getparent().remove(ph._element)
        if sl.cover:
            named(s, f"slide {n}", add_cover, sl)
        else:
            named(s, f"slide {n}", add_text, MARGIN_X, TITLE_Y, W - 2 * MARGIN_X, 100,
                  [parse_inline(sl.title, "regular", INK)], TITLE_PT, TITLE_PT * 1.2, track=TITLE_TRACK)
        if sl.body and not sl.cover:
            named(s, "body", add_text, MARGIN_X, BODY_Y, W - 2 * MARGIN_X, len(sl.body) * TEXT_PITCH,
                  [parse_inline(b, "regular", INK) for b in sl.body], TEXT_PT, TEXT_PITCH)
        for k, t in enumerate(sl.tables):
            named(s, f"table {k}", add_table, t)
        for k, c in enumerate(sl.codes):
            named(s, f"code {k}", add_code, c)
        marks = [o for o in sl.objs.values() if o.kind == "mark"]
        for e in sl.edges:
            if e.src in sl.objs and e.dst in sl.objs:
                named(s, f"arrow {e.src} {e.dst}", add_edge, sl, e)
        for o in [o for o in sl.objs.values() if o.kind != "mark"] + marks:
            named(s, f"object {o.id}", add_obj, o)
        if sl.section:
            named(s, "section", add_text, MARGIN_X, FOOTER_Y, 900, 60, [[Run(sl.section, "bold", GRAY)]], SECTION_PT, 50)
        if not sl.cover:
            named(s, "page", add_text, W - 30 - 400, FOOTER_Y + 4, 400, 50,
                  [[Run(str(n), "bold", GRAY), Run(" / ", "bold", DIM), Run(str(total), "bold", GRAY)]], PAGE_PT, 44, "r")
        paragraphs = re.split(r"\n\s*\n", "\n".join(sl.notes).strip())
        notes = "\n".join(" ".join(p.split()) for p in paragraphs if p.strip())
        if notes:
            s.notes_slide.notes_text_frame.text = notes
    return prs


# ---------------------------------------------------------------- lint


def lint(slides: list[Slide]) -> list[str]:
    """House rules that keep slides readable from the back of a room."""
    out = []
    for n, sl in enumerate(slides, 1):
        words = sum(len(re.sub(r"[*`]", "", b).split()) for b in sl.body)
        if len(sl.body) > 3:
            out.append(f"slide {n} ({sl.title[:30]}): {len(sl.body)} body lines; the limit is 3")
        if words > 25:
            out.append(f"slide {n}: {words} body words; the limit is 25")
        title_runs = parse_inline(sl.title, "regular", INK)
        title_w = runs_width(title_runs, TITLE_PT) + TITLE_TRACK * sum(len(r.text) for r in title_runs)
        if title_w > W - 2 * MARGIN_X and not sl.cover:
            out.append(f"slide {n}: title is {title_w:.0f} pt wide and wraps; the limit is {W - 2 * MARGIN_X}")
        for b in sl.body:
            bw = runs_width(parse_inline(b, "regular", INK), TEXT_PT)
            if bw > W - 2 * MARGIN_X:
                out.append(f"slide {n}: body line runs off the slide: {b[:40]}")
        for o in sl.objs.values():
            label_w = runs_width([Run(o.keys["label"], "regular", GRAY)], CAPTION_PT) + GAP if "label" in o.keys else 0
            if o.x is not None and (o.x < 0 or o.y < 0 or o.x + o.w + label_w > W or o.y + o.h > H - 90):
                out.append(f"slide {n}: {o.id} leaves the content area ({o.x:.0f},{o.y:.0f} {o.w:.0f}x{o.h:.0f})")
        for c in sl.codes:
            if c.x + c.w > W or c.y + c.h > H - 90:
                out.append(f"slide {n}: code {c.id} leaves the content area")
        for t in sl.tables:
            if t.x + t.w > W - MARGIN_X or t.y + t.h > H - 90:
                out.append(f"slide {n}: table '{t.header[0][:20]}' leaves the content area ({t.w:.0f}x{t.h:.0f})")
        if not "\n".join(sl.notes).strip():
            out.append(f"slide {n}: no script")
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


def keynote_documents() -> list[str]:
    """Names of the documents open in Keynote, without launching it."""
    script = ('if application id "com.apple.Keynote" is not running then return ""\n'
              'tell application id "com.apple.Keynote"\n'
              "set AppleScript's text item delimiters to linefeed\n"
              "return (name of every document) as text\n"
              "end tell")
    out = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=20).stdout
    return [n for n in out.splitlines() if n]


def check_closed(key: pathlib.Path, command: str):
    """Exit if Keynote has a document open under the name of KEY or of KEY without its suffix."""
    # md-to-key finds the documents it opens by name, so another document with the same name must not be open.
    clash = sorted(set(keynote_documents()) & {key.stem, key.name})
    if clash:
        sys.exit(f"Keynote has {clash[0]} open. Save and close it, then {command} again.")


def check_overwrite(out: Outputs, *, force: bool):
    """Exit if saving out.key would lose a document open in Keynote or edits made after the last build."""
    check_closed(out.key, "build")
    if force or not out.key.exists():
        return
    if not out.record.exists():
        sys.exit(f"{out.key} was not saved by md-to-key. Pass --force to overwrite it.")
    if out.record.read_text().strip() != digest(out.key):
        talk = out.key.with_suffix(".md").name
        sys.exit(f"{out.key} changed after the last build. Run md-to-key pull {talk} to copy the edits into {talk}, "
                 "or pass --force to overwrite them.")


def open_in_keynote(path: pathlib.Path, name: str):
    """Open PATH in Keynote without bringing Keynote to the front, and wait until the document NAME is open."""
    subprocess.run(["open", "-g", "-a", KEYNOTE_APP, str(path)], check=True)
    for _ in range(60):
        if name in keynote_documents():
            return
        time.sleep(1)
    sys.exit(f"Keynote did not open {path}. Check Keynote for an error message.")


def save_with_keynote(out: Outputs, slides: list[Slide]):
    """Import out.pptx into Keynote, set Magic Move, and save the deck, the PDF, the baseline export, and the PNG
    previews."""
    stem = out.pptx.stem
    open_in_keynote(out.pptx, stem)
    magic = ",".join(str(n) for n, sl in enumerate(slides, 0) if sl.continues and n > 0)
    finish = subprocess.run(["osascript", str(HERE / "keynote" / "finish.applescript"), stem, str(out.key), str(out.pdf),
                             magic, str(out.baseline)], timeout=180, capture_output=True, text=True)
    if finish.returncode != 0:
        sys.exit(f"Keynote could not save {out.key}: {finish.stderr.strip()}")
    out.record.write_text(digest(out.key) + "\n")
    out.png.mkdir(exist_ok=True)
    for old in out.png.glob("*.png"):
        old.unlink()
    subprocess.run(["pdftoppm", "-r", "36", "-png", str(out.pdf), str(out.png / "slide")], check=True)


def load(text: str) -> tuple[list[Slide], list[str]]:
    slides = parse(text)
    errs: list[str] = []
    prev = None
    for s in slides:
        apply_scene(s, prev, errs)
        layout(s, errs)
        prev = s
    return slides, errs


def write_pptx(src: pathlib.Path, out: Outputs) -> list[Slide]:
    slides, errors = load(src.read_text())
    for e in errors:
        print("error:", e, file=sys.stderr)
    if errors:
        sys.exit(1)
    for w in lint(slides):
        print("lint:", w)
    out.pptx.parent.mkdir(parents=True, exist_ok=True)
    make_deck(slides).save(out.pptx)
    print("wrote", out.pptx)
    return slides


def build(src: pathlib.Path, *, force: bool):
    out = outputs(src)
    check_overwrite(out, force=force)
    source = digest(src)
    slides = write_pptx(src, out)
    save_with_keynote(out, slides)
    out.source_record.write_text(source + "\n")
    print("wrote", out.key)
    print("wrote", out.pdf)
    print("previews in", out.png)


def timing(slides: list[Slide], wpm: float):
    """Spoken time per slide from the script's word count, against <!-- 1m 15s --> checkpoints."""
    elapsed = 0.0
    fmt = lambda s: f"{int(s // 60)}:{int(s % 60):02d}"
    for n, sl in enumerate(slides, 1):
        words = len(" ".join(sl.notes).split())
        elapsed += words / wpm * 60
        plan = f"   planned {fmt(sl.checkpoint)}  ({elapsed - sl.checkpoint:+.0f} s)" if sl.checkpoint is not None else ""
        title = re.sub(r"[*`]", "", sl.title)
        print(f"{n:>3}  {words:>4} words  {fmt(words / wpm * 60):>5}  total {fmt(elapsed):>5}  {title[:48]}{plan}")


def notes_export(doc: str):
    out = subprocess.run(["osascript", str(HERE / "keynote" / "notes-export.applescript"), doc],
                         capture_output=True, text=True, check=True, timeout=120).stdout
    print(out.replace("\r", "\n").replace(" ", "\n").rstrip() + "\n")


def notes_import(doc: str, path: pathlib.Path):
    """Write back the notes of every '## N. title' section in a file made by notes-export."""
    sections = re.split(r"^## (\d+)\. .*$", path.read_text(), flags=re.M)
    for n, body in zip(sections[1::2], sections[2::2]):
        subprocess.run(["osascript", str(HERE / "keynote" / "notes-set.applescript"), doc, n, body.strip()],
                       check=True, timeout=60)
    print(f"updated notes of {len(sections) // 2} slides in {doc}")


# ---------------------------------------------------------------- pull
# pull compares two PowerPoint exports that Keynote writes: the baseline, which the last build saved, and an export
# of the deck as the speaker left it. Both come from Keynote, so the changes Keynote makes on import cancel out.
# make_deck names every shape, and a shape's name identifies its source in both exports.

TOLERANCE = 1  # points. Scene tokens are whole numbers, and Keynote stores positions with rounding noise.
SLIDE_NAME = re.compile(r"md-to-key slide (\d+)$")
RESIZE_SETTINGS = {"xfrm", "spAutoFit", "noAutofit", "normAutofit"}  # Keynote rewrites these when it resizes a shape

Box = tuple[float, float, float, float]  # x, y, width, height in points


@dataclasses.dataclass
class Pulled:
    """The talk with the moves and resizes from Keynote written into it, and what pull reports."""

    text: str
    edits: list[str]  # one line per scene line pull changed or added
    leftovers: list[str]  # one line per change pull cannot copy into the talk


def shape_box(shape) -> Box:
    return tuple((v or 0) / 12700 for v in (shape.left, shape.top, shape.width, shape.height))


def shapes_by_name(slide) -> dict[tuple[str, int], object]:
    """Shapes of SLIDE keyed by name and by their position among the shapes with that name."""
    count: collections.Counter = collections.Counter()
    shapes = {}
    for shape in slide.shapes:
        shapes[shape.name, count[shape.name]] = shape
        count[shape.name] += 1
    return shapes


def without_geometry(element) -> str:
    """The XML of ELEMENT without positions, sizes, and the text settings Keynote rewrites when it resizes a shape."""
    el = etree.fromstring(etree.tostring(element))
    for child in [c for c in el.iter() if isinstance(c.tag, str) and etree.QName(c).localname in RESIZE_SETTINGS]:
        child.getparent().remove(child)
    for child in el.iter():
        name = etree.QName(child).localname if isinstance(child.tag, str) else ""
        if name == "bodyPr":
            child.attrib.pop("wrap", None)
        elif name == "cNvPr":
            child.attrib.pop("id", None)  # Keynote numbers shapes again on every export
    return etree.tostring(el).decode()


def slide_settings(slide) -> str:
    """The XML of SLIDE without its shapes, which holds its background, transition, builds, and skipping."""
    el = etree.fromstring(etree.tostring(slide._element))
    for tree in list(el.iter(qn("p:spTree"))):
        tree.getparent().remove(tree)
    return etree.tostring(el).decode()


def notes_text(slide) -> str:
    frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return frame.text if frame is not None else ""


def match_slides(edited, count: int, leftovers: list[str]) -> dict[int, object]:
    """Slides of EDITED by the index of the talk slide whose title they hold. Slides that match none, copies of a
    slide, and slides missing from EDITED go to LEFTOVERS."""
    matched = {}
    for k, s in enumerate(edited.slides, 1):
        n = next((int(m.group(1)) for shape in s.shapes if (m := SLIDE_NAME.match(shape.name))), 0)
        if not 1 <= n <= count:
            leftovers.append(f"Keynote slide {k}  added, which the talk does not have")
        elif n - 1 in matched:
            leftovers.append(f"Keynote slide {k}  copy of slide {n}, which the talk does not have")
        else:
            matched[n - 1] = s
    leftovers += [f"slide {n + 1}  deleted" for n in range(count) if n not in matched]
    if list(matched) != sorted(matched):
        leftovers.append("slides  reordered")
    return matched


def placement_order(sl: Slide) -> list[Obj]:
    """Objects of SL, each after the object it is placed relative to."""
    order: dict[str, Obj] = {}

    def visit(o: Obj):
        if o.id in order:
            return
        ref = sl.objs.get(next((o.keys[k] for k in RELATIONS + ("on",) if k in o.keys), ""))
        if ref is not None and ref is not o:
            visit(ref)
        order[o.id] = o

    for o in sl.objs.values():
        visit(o)
    return list(order.values())


fmt_pt = lambda v: str(round(v))


def current_token(o: Obj, kind: str) -> str:
    """The placement token of KIND that describes where layout put O."""
    return {"@": f"@{fmt_pt(o.x)},{fmt_pt(o.y)}", "size": f"{fmt_pt(o.w)}x{fmt_pt(o.h)}",
            "gap": f"gap={fmt_pt(float(o.keys.get('gap', 40)))}", "cx": f"cx={fmt_pt(o.cx)}",
            "cy": f"cy={fmt_pt(o.cy)}"}[kind]


def placement_tokens(o: Obj, ref: Obj | None, box: Box, *, size: bool) -> dict[str, str]:
    """Scene tokens by kind that place O at BOX and keep its relation to REF. SIZE says whether to write the size."""
    x, y, w, h = box
    rel = next((k for k in RELATIONS if k in o.keys), None)
    tokens = {}
    if abs(x - o.x) > TOLERANCE:
        if "cx" in o.keys or rel in ("below", "above", "in"):
            tokens["cx"] = f"cx={fmt_pt(x + w / 2)}"
        elif rel == "right-of":
            tokens["gap"] = f"gap={fmt_pt(x - ref.x - ref.w)}"
        elif rel == "left-of":
            tokens["gap"] = f"gap={fmt_pt(ref.x - x - w)}"
        else:
            tokens["@"] = f"@{fmt_pt(x)},{fmt_pt(y)}"
    if abs(y - o.y) > TOLERANCE:
        if "cy" in o.keys or rel in ("right-of", "left-of", "in"):
            tokens["cy"] = f"cy={fmt_pt(y + h / 2)}"
        elif rel == "below":
            tokens["gap"] = f"gap={fmt_pt(y - ref.y - ref.h)}"
        elif rel == "above":
            tokens["gap"] = f"gap={fmt_pt(ref.y - y - h)}"
        else:
            tokens["@"] = f"@{fmt_pt(x)},{fmt_pt(y)}"
    if size:
        tokens["size"] = f"{fmt_pt(w)}x{fmt_pt(h)}"
    return tokens


def set_tokens(line: str, tokens: dict[str, str], start: int = 0) -> str:
    """LINE with its placement token of each kind in TOKENS replaced, or added at the end when LINE has none.
    Tokens before the START-th are left alone."""
    for kind, tok in tokens.items():
        found = next((m for k, m in enumerate(TOK.finditer(line)) if k >= start and placement_kind(m.group()) == kind),
                     None)
        line = line[:found.start()] + tok + line[found.end():] if found else f"{line.rstrip()} {tok}"
    return line


def declares_only(line: str, oid: str) -> bool:
    """Whether LINE is a scene line that creates or updates the object OID and no other object."""
    toks = TOK.findall(line)
    return bool(toks) and split_ids(toks[0]) == [oid] and not any(t in ("->", "--") for t in toks)


def write_tokens(lines: list[str], sl: Slide, o: Obj, tokens: dict[str, str]) -> list[tuple[int, bool, list[str]]]:
    """Write TOKENS for O into LINES, the lines of the talk, and return (talk line, whether it is new, token kinds)
    for each line written.

    A token goes into the line that last set its kind of token, or else into the line that placed O, when that line
    is in the scene of SL and declares only O. Otherwise it goes into a later line of the scene of SL that declares
    only O, or into a new line at the end of that scene. The change therefore starts on SL, and slides before SL keep
    their layout."""
    own = [no for no, _ in sl.scene if declares_only(lines[no - 1], o.id)]
    placed = max(o.token_lines.get("@", 0), o.token_lines.get("rel", 0)) or o.token_lines["new"]
    in_place: dict[int, dict[str, str]] = collections.defaultdict(dict)
    added = {}
    for kind, tok in tokens.items():
        home = o.token_lines.get(kind, placed)
        target = home if home in own else own[-1] if own and own[-1] > home else None
        if target:
            in_place[target][kind] = tok
        else:
            added[kind] = tok
    written = []
    for no, toks in in_place.items():
        lines[no - 1] = set_tokens(lines[no - 1], toks, start=1)
        written.append((no, False, list(toks)))
    if added:
        last = max(no for no, text in sl.scene if text.strip())
        lines.insert(last, f"{o.id} {' '.join(added.values())}")
        written.append((last + 1, True, list(added)))
    return written


def set_fence_position(line: str, x: float, y: float) -> str:
    """The opening fence LINE of a code panel with the panel placed at X, Y."""
    m = FENCE.match(line)
    position = f"@{fmt_pt(x)},{fmt_pt(y)}"
    if not m.group(2):
        return f"{line.rstrip()} {{{position}}}"
    start, end = m.span(2)
    return line[:start] + "{" + set_tokens(m.group(2)[1:-1], {"@": position}).strip() + "}" + line[end:]


def describe(key: tuple[str, int], sl: Slide) -> str:
    """The shape named by KEY on SL, in the words pull reports."""
    name = key[0]
    if not name.startswith("md-to-key "):
        return f"shape {name!r}"
    role, _, arg = name.removeprefix("md-to-key ").partition(" ")
    if role == "slide":
        return "title"
    if role == "arrow":
        return "arrow " + " -> ".join(arg.split())
    if role == "code":
        return f"code panel {sl.codes[int(arg)].id or int(arg) + 1}"
    if role == "table":
        return f"table {int(arg) + 1}"
    return {"object": arg, "body": "body text", "section": "section label", "page": "page number"}[role]


def unmatched_reason(key: tuple[str, int], sl: Slide) -> str:
    """Why a shape whose position or size differs from the build of the edited talk stays different."""
    role, _, arg = key[0].removeprefix("md-to-key ").partition(" ")
    if role == "arrow":
        return "was edited. Arrows follow their boxes."
    if role == "object" and "on" in sl.objs[arg].keys:
        return "was edited. Marks follow the text they mark."
    if role == "object" and sl.objs[arg].kind == "infer":
        return "changed size. An inference rule takes its size from its text and its WxH."
    if role == "code":
        return "changed size. A code panel takes its size from its code."
    if role == "object":
        return "moved, and pull could not write the move into a scene line."
    return "moved. The house style places it."


def boxes(prs) -> list[dict[tuple[str, int], Box]]:
    """The box of every shape of every slide of PRS, keyed as shapes_by_name keys them."""
    return [{k: shape_box(v) for k, v in shapes_by_name(s).items()} for s in prs.slides]


def moved(offset: Box, dims: int = 4) -> bool:
    return any(abs(v) > TOLERANCE for v in offset[:dims])


@dataclasses.dataclass
class SlidePair:
    """One talk slide in Keynote's export of the deck as the last build saved it and as the speaker left it."""

    built: object
    found: object
    emitted0: dict  # box of each shape that make_deck gives the slide of the talk as the last build read it

    def __post_init__(self):
        self.built_shapes = shapes_by_name(self.built)
        self.found_shapes = shapes_by_name(self.found)

    def offset(self, key, emitted: dict) -> Box | None:
        """How far the speaker's shape KEY is from where Keynote would show it after a build in which make_deck gives
        the slide's shapes the boxes in EMITTED, or None when one of the decks lacks the shape."""
        if not all(key in d for d in (self.built_shapes, self.found_shapes, emitted, self.emitted0)):
            return None
        built, found = shape_box(self.built_shapes[key]), shape_box(self.found_shapes[key])
        return tuple(f - (b + e - e0) for f, b, e, e0 in zip(found, built, emitted[key], self.emitted0[key]))

    def restyled(self, key) -> bool:
        """Whether the speaker changed shape KEY beyond its position and size."""
        return without_geometry(self.found_shapes[key]._element) != without_geometry(self.built_shapes[key]._element)


def writable_dims(item: Code | Obj) -> int:
    """How many of x, y, width, and height pull writes for ITEM. Code panels and inference rules take their size from
    their text."""
    return 2 if isinstance(item, Code) or item.kind == "infer" else 4


def next_move(slides: list[Slide], pairs: dict[int, SlidePair], emitted: list[dict], attempts) -> tuple | None:
    """The first code panel or scene object, in slide order and then placement order, whose Keynote box differs from
    where a build of SLIDES would put it, with its slide index, shape name, and offset. The offset of a size that
    pull does not write is zero. ATTEMPTS counts the earlier edits of each shape, and pull gives up on a shape after
    three."""
    for n, pair in sorted(pairs.items()):
        sl = slides[n]
        items = [(f"code {k}", c) for k, c in enumerate(sl.codes)]
        items += [(f"object {o.id}", o) for o in placement_order(sl) if "on" not in o.keys]
        for name, item in items:
            key = (f"md-to-key {name}", 0)
            d = pair.offset(key, emitted[n])
            if d is None or attempts[n, name] >= 3:
                continue
            # Keynote resizes a text box to fit edited text, and the talk still has the old text.
            dims = 2 if pair.restyled(key) else writable_dims(item)
            d = d[:dims] + (0, 0)[:4 - dims]
            if moved(d):
                return n, name, item, d
    return None


def write_move(lines: list[str], sl: Slide, n: int, item: Code | Obj, offset: Box) -> list[str]:
    """Write into LINES the scene tokens that move ITEM of SL, slide index N, by OFFSET, and return the report lines."""
    dx, dy, dw, dh = offset
    if isinstance(item, Code):
        x, y = item.x + dx, item.y + dy
        lines[item.line - 1] = set_fence_position(lines[item.line - 1], x, y)
        label = item.id or f"code {sl.codes.index(item) + 1}"
        return [f"slide {n + 1:<3} {label:<6} @{fmt_pt(item.x)},{fmt_pt(item.y)} -> @{fmt_pt(x)},{fmt_pt(y)}"
                f"   line {item.line}"]
    o = item
    ref = sl.objs.get(next((o.keys[k] for k in RELATIONS if k in o.keys), ""))
    resized = moved((0, 0, dw, dh))
    tokens = placement_tokens(o, ref, (o.x + dx, o.y + dy, o.w + dw, o.h + dh), size=resized)
    report = []
    for no, new, kinds in write_tokens(lines, sl, o, tokens):
        before = " ".join(current_token(o, k) for k in kinds)
        after = " ".join(tokens[k] for k in kinds)
        report.append(f"slide {n + 1:<3} {o.id:<6} {before} -> {after}   line {no}{' (new)' if new else ''}")
    return report


def follows_its_box(key: tuple[str, int], sl: Slide) -> bool:
    """Whether the next build places shape KEY of SL from the boxes it connects or marks."""
    role, _, arg = key[0].removeprefix("md-to-key ").partition(" ")
    return role == "arrow" or (role == "object" and "on" in sl.objs[arg].keys)


def slide_leftovers(n: int, sl: Slide, pair: SlidePair, emitted: dict) -> list[str]:
    """Changes to slide index N in Keynote that a build of SL would not make, where make_deck gives the slide's shapes
    the boxes in EMITTED."""
    built, found = pair.built_shapes, pair.found_shapes
    out = []
    for key in list(built) + [k for k in found if k not in built]:
        what = describe(key, sl)
        if key not in found:
            out.append(f"{what} deleted")
        elif key not in built:
            out.append(f"{what} added, which the talk does not have")
        elif without_geometry(found[key]._element) != without_geometry(built[key]._element):
            out.append(f"{what} changed beyond its position and size")
        elif (d := pair.offset(key, emitted)) and moved(d):
            untouched = not moved(tuple(f - b for f, b in zip(shape_box(found[key]), shape_box(built[key]))))
            if not (untouched and follows_its_box(key, sl)):
                out.append(f"{what} {unmatched_reason(key, sl)}")
    if slide_settings(pair.found) != slide_settings(pair.built):
        out.append("transition, builds, background, or skipping changed")
    if notes_text(pair.found) != notes_text(pair.built):
        out.append("presenter notes changed")
    return [f"slide {n + 1}  {m}" for m in dict.fromkeys(out)]  # the pieces of one object report the same change


def pull_edits(text: str, baseline, edited) -> Pulled:
    """Write the moves and resizes that EDITED shows against BASELINE into TEXT, the talk that BASELINE was built
    from. BASELINE and EDITED are Keynote's PowerPoint exports of the deck before and after the speaker's edits."""
    slides, _ = load(text)
    leftovers: list[str] = []
    emitted0 = boxes(make_deck(slides))
    pairs = {n: SlidePair(baseline.slides[n], s, emitted0[n])
             for n, s in match_slides(edited, len(slides), leftovers).items()}
    lines = text.split("\n")
    edits = []
    attempts: collections.Counter = collections.Counter()
    while True:
        emitted = boxes(make_deck(slides))
        move = next_move(slides, pairs, emitted, attempts)
        if move is None:
            break
        n, name, item, offset = move
        attempts[n, name] += 1
        edits += write_move(lines, slides[n], n, item, offset)
        slides, errors = load("\n".join(lines))
        if errors:
            raise RuntimeError(f"pull wrote a talk that does not build: {errors[0]}")
    for n, pair in sorted(pairs.items()):
        leftovers += slide_leftovers(n, slides[n], pair, emitted[n])
    return Pulled("\n".join(lines), edits, leftovers)


def pull(src: pathlib.Path, *, dry_run: bool):
    """Copy the moves and resizes made in the deck after the last build into the scene lines of the talk."""
    out = outputs(src)
    talk, deck = src.name, out.key.name
    if not out.key.exists():
        sys.exit(f"{out.key} does not exist. Build it with md-to-key build {talk}.")
    if not (out.record.exists() and out.source_record.exists() and out.baseline.exists()):
        sys.exit(f"The last build of {talk} kept no export of {deck}, so pull cannot tell what changed. "
                 f"md-to-key build --force {talk} keeps one, but it discards the edits in {deck}.")
    if out.source_record.read_text().strip() != digest(src):
        sys.exit(f"{talk} changed after the last build. Undo those changes and pull again, because pull writes into "
                 f"{talk} as that build read it.")
    if out.record.read_text().strip() == digest(out.key):
        print(f"{deck} has no edits after the last build.")
        return
    check_closed(out.key, "pull")
    open_in_keynote(out.key, deck)
    export = subprocess.run(["osascript", str(HERE / "keynote" / "export.applescript"), deck, str(out.edited)],
                            timeout=180, capture_output=True, text=True)
    if export.returncode != 0:
        sys.exit(f"Keynote could not export {out.key}: {export.stderr.strip()}")
    result = pull_edits(src.read_text(), Presentation(str(out.baseline)), Presentation(str(out.edited)))
    for line in result.edits:
        print(line)
    if result.leftovers:
        print("not carried over:")
        for line in result.leftovers:
            print("  " + line)
    if dry_run:
        print(f"dry run: {talk} unchanged")
        return
    if result.edits:
        src.write_text(result.text)
        print(f"updated {talk}")
    if result.leftovers:
        print(f"Copy the changes above into {talk} by hand, or build with --force to discard them.")
    else:
        out.record.write_text(digest(out.key) + "\n")  # lets the next build replace the deck without --force
        print(f"Build the deck again with md-to-key build {talk}.")


# ---------------------------------------------------------------- command line


def main(argv: list[str] | None = None):
    parser = argparse.ArgumentParser(prog="md-to-key", description="Compile a talk written in Markdown into a Keynote deck.")
    commands = parser.add_subparsers(dest="command", required=True, metavar="COMMAND")
    build_cmd = commands.add_parser("build", help="write TALK.key beside TALK.md, and the .pptx, .pdf and PNG previews "
                                                  "in .md-to-key/TALK/")
    build_cmd.add_argument("--force", action="store_true", help="overwrite TALK.key even if it changed after the last build")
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
    if args.command == "build":
        build(talk, force=args.force)
    elif args.command == "pptx":
        write_pptx(talk, outputs(talk))
    elif args.command == "pull":
        pull(talk, dry_run=args.dry_run)
    elif args.command == "lint":
        slides, errors = load(talk.read_text())
        for m in errors + lint(slides):
            print(m)
    elif args.command == "time":
        timing(parse(talk.read_text()), args.wpm)
    elif args.command == "notes-export":
        notes_export(args.doc)
    elif args.command == "notes-import":
        notes_import(args.doc, args.notes)


if __name__ == "__main__":
    main()
