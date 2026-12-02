"""Copy the edits made to a deck in Keynote back into its talk.

pull compares two PowerPoint exports that Keynote writes: the baseline, which the last build saved, and an export of
the deck as the speaker left it. Both come from Keynote, so the changes Keynote makes on import cancel out. make_deck
names every shape, and a shape's name identifies its source in both exports.

pull writes edits in phases, each on the talk the phase before it wrote:

1. text that has its own lines in the talk: titles, bodies, code panels, tables, and presenter notes
2. the text, kind, and bold flag of scene objects
3. the style words of arrows
4. moves and resizes of scene objects and code panels

A phase compares what Keynote shows on each slide with what a build of the talk would show there. A value the speaker
changed on a slide takes the speaker's value, and a value the speaker left alone keeps the value the last build gave
it, so a slide that shares its scene through `...` keeps what Keynote shows there.
"""
from __future__ import annotations

import collections
import dataclasses
import difflib
import itertools
import pathlib
import re
import subprocess
import sys
import typing

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

from . import latex
from .style import HOUSE, NAME as KIND_NAME, Kind, Style
from .style import load as load_style
from .talk import (FENCE, RELATIONS, TOK, Code, Edge, Obj, Slide, Table, connector_plan, digest, export_deck,
                   is_deck_open, is_key_unchanged, keynote_script, load, make_deck, math_spans, open_in_keynote,
                   outputs, parse_front_matter, placement_kind, route, section_line, split_ids)

TOLERANCE = 1  # points. Scene tokens are whole numbers, and Keynote stores positions with rounding noise.
SLIDE_NAME = re.compile(r"md-to-key slide (\d+)$")
RESIZE_SETTINGS = {"xfrm", "spAutoFit", "noAutofit", "normAutofit"}  # Keynote rewrites these when it resizes a shape
A14_M = f"{{{latex.A14}}}m"
LINK_ADDRESS = "md-to-key-address"  # attribute of a:hlinkClick where pull writes the link's web address

Box = tuple[float, float, float, float]  # x, y, width, height in points
Ask = typing.Callable[[str], str]  # shows a question to the speaker and returns the answer


@dataclasses.dataclass
class Pulled:
    """The talk with the edits from Keynote written into it, and what pull reports."""

    text: str
    edits: list[str]  # one line per change pull wrote
    leftovers: list[str]  # one line per change pull cannot copy into the talk
    stylesheets: dict[pathlib.Path, str] = dataclasses.field(default_factory=dict)  # stylesheets pull added to


# ---------------------------------------------------------------- shapes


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


def localname(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def without_geometry(element) -> str:
    """The XML of ELEMENT without positions, sizes, and the text settings Keynote rewrites when it resizes a shape."""
    el = etree.fromstring(etree.tostring(element))
    for child in [c for c in el.iter() if localname(c) in RESIZE_SETTINGS]:
        child.getparent().remove(child)
    for child in el.iter():
        name = localname(child)
        if name == "bodyPr":
            child.attrib.pop("wrap", None)
        elif name == "cNvPr":
            child.attrib.pop("id", None)  # Keynote numbers shapes again on every export
    return etree.tostring(el).decode()


def residue(element, *, text: bool = True, look: bool = True, textless: bool = False) -> str:
    """The XML of ELEMENT without positions and sizes, and without what pull copies into the talk for it: its TEXT,
    with the fills of table cells, and its LOOK, the fills, outlines, and geometry presets. Two shapes with the same
    residue differ only in what pull copies. TEXTLESS drops the text body too, for a shape such as an arrow whose text
    settings Keynote rewrites with its geometry."""
    el = etree.fromstring(without_geometry(element))
    if textless:
        for body in list(el.iter(qn("p:txBody"))):
            body.getparent().remove(body)
    for child in list(el.iter()):
        name = localname(child)
        parent = child.getparent()
        if parent is None:
            continue
        if text and name in ("p", "lstStyle") and localname(parent) == "txBody":
            parent.remove(child)
        elif look and name in ("solidFill", "noFill", "gradFill", "ln", "prstGeom", "custGeom") and \
                localname(parent) == "spPr":
            parent.remove(child)
        elif text and name in ("solidFill", "noFill") and localname(parent) == "tcPr":
            parent.remove(child)
        elif text and name in ("gridCol", "tr"):  # a table's columns and rows take their sizes from its text
            child.attrib.pop("w", None)
            child.attrib.pop("h", None)
        elif name == "cNvPr" and localname(parent.getparent()) != localname(el):
            child.attrib.pop("name", None)  # Keynote names the text box of a group after its text
        elif name in ("stCxn", "endCxn"):
            child.attrib.pop("idx", None)
            child.attrib.pop("id", None)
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


def parts(shape) -> tuple[object | None, object | None]:
    """The XML elements of SHAPE that hold its outline and its text. Keynote exports a shape with text as a group of
    the shape and a text box."""
    el = shape._element
    if localname(el) == "grpSp":
        children = [c for c in el if localname(c) == "sp"]
        text = next((c for c in children if is_text_box(c)), None)
        frame = next((c for c in children if not is_text_box(c)), None)
        return frame, text
    if localname(el) == "sp":
        return el, el
    return el, None


def is_text_box(sp) -> bool:
    nv = sp.find(qn("p:nvSpPr"))
    pr = nv.find(qn("p:cNvSpPr")) if nv is not None else None
    return pr is not None and pr.get("txBox") == "1"


# ---------------------------------------------------------------- text in Keynote's export


@dataclasses.dataclass(frozen=True)
class TextRun:
    """A run of text with the properties pull reads: the typeface Keynote names, weight, slant, script, color, size,
    and link. An equation has its Office Math in `math`, without the character properties that Keynote rewrites."""

    text: str
    face: str | None = None
    bold: bool = False
    italic: bool = False
    script: str | None = None  # "sub" or "sup"
    color: str | None = None
    size: float | None = None
    link: str | None = None  # the web address that a click on the text opens
    math: str | None = None
    element: object = dataclasses.field(default=None, compare=False)  # the m:oMath or m:oMathPara element

    def same_style(self, other: TextRun) -> bool:
        return dataclasses.replace(self, text="", element=None) == dataclasses.replace(other, text="", element=None)


@dataclasses.dataclass
class TextPara:
    """A paragraph in Keynote's export: its lines, which line breaks separate, and its list level and marker."""

    lines: list[list[TextRun]]
    level: int = 0
    marker: str | None = None  # "bullet" or "number"
    number_style: str = "arabicPeriod"
    start: int = 1
    margin: float = 0  # left margin of the text in points
    align: str | None = None
    space_before: float | None = None  # space above the paragraph in points, None when the slide master sets it


def rpr_values(rpr) -> dict:
    """The run properties that pull reads from the rPr or defRPr element RPR."""
    out: dict = {}
    if rpr is None:
        return out
    for key in ("b", "i", "sz", "baseline"):
        if rpr.get(key) is not None:
            out[key] = rpr.get(key)
    fill = rpr.find(qn("a:solidFill"))
    if fill is not None and fill.find(qn("a:srgbClr")) is not None:
        out["color"] = fill.find(qn("a:srgbClr")).get("val").upper()
    latin = rpr.find(qn("a:latin"))
    if latin is not None and latin.get("typeface") and not latin.get("typeface").startswith("+"):
        out["face"] = latin.get("typeface")
    return out


def canonical_math(el) -> str:
    """The Office Math EL without character properties, so that the same equation compares equal however Keynote
    wrote its fonts."""
    copy_ = etree.fromstring(etree.tostring(el))
    for child in list(copy_.iter()):
        if localname(child) in ("rPr", "ctrlPr") and child.getparent() is not None:
            child.getparent().remove(child)
    return etree.tostring(copy_).decode()


def write_link_addresses(prs) -> None:
    """Write the web address of each text link in PRS onto its a:hlinkClick element, where text_paras reads it. The
    element names its address only by the ID of a relationship of its slide, and text_paras reads a text body without
    its slide."""
    for slide in prs.slides:
        rels = slide.part.rels
        for link in slide._element.iter(qn("a:hlinkClick")):
            rel = rels.get(link.get(qn("r:id")))
            if rel is not None and rel.is_external:
                link.set(LINK_ADDRESS, rel.target_ref)


def text_paras(tx_body) -> list[TextPara]:
    """The paragraphs of the txBody element TX_BODY, with the run properties each paragraph and the body's list
    style give its runs."""
    if tx_body is None:
        return []
    lst = tx_body.find(qn("a:lstStyle"))
    paras = []
    for p in tx_body.findall(qn("a:p")):
        ppr = p.find(qn("a:pPr"))
        level = int(ppr.get("lvl", "0")) if ppr is not None else 0
        inherited = {}
        level_style = lst.find(qn(f"a:lvl{level + 1}pPr")) if lst is not None else None
        inherited.update(rpr_values(level_style.find(qn("a:defRPr")) if level_style is not None else None))
        inherited.update(rpr_values(ppr.find(qn("a:defRPr")) if ppr is not None else None))
        align = (ppr.get("algn") if ppr is not None else None) or (level_style.get("algn") if level_style is not None
                                                                   else None)
        para = TextPara([[]], level, align=align)
        for source in (ppr, level_style):
            space = source.find(qn("a:spcBef")) if source is not None else None
            if space is not None and (points := space.find(qn("a:spcPts"))) is not None:
                para.space_before = int(points.get("val", "0")) / 100
                break
        if ppr is not None:
            para.margin = int(ppr.get("marL", "0")) / 12700
            if (char := ppr.find(qn("a:buChar"))) is not None and char.get("char"):
                para.marker = "bullet"
            elif (number := ppr.find(qn("a:buAutoNum"))) is not None:
                para.marker = "number"
                para.number_style = number.get("type", "arabicPeriod")
                para.start = int(number.get("startAt", "1"))
        for child in p:
            name = localname(child)
            if name == "br":
                para.lines.append([])
            elif name == "r":
                rpr = child.find(qn("a:rPr"))
                props = dict(inherited, **rpr_values(rpr))
                text = child.findtext(qn("a:t")) or ""
                baseline = int(props.get("baseline", "0"))
                link = rpr.find(qn("a:hlinkClick")) if rpr is not None else None
                run = TextRun(text, props.get("face"), props.get("b") == "1", props.get("i") == "1",
                              "sub" if baseline < 0 else "sup" if baseline > 0 else None, props.get("color"),
                              int(props["sz"]) / 100 if "sz" in props else None,
                              link.get(LINK_ADDRESS) if link is not None else None)
                para.lines[-1].append(run)
            elif child.tag == A14_M:
                math = child[0] if len(child) else child
                para.lines[-1].append(TextRun("", math=canonical_math(math), element=math))
        para.lines = [merge_runs(line) for line in para.lines]
        paras.append(para)
    return paras


def merge_runs(runs: list[TextRun]) -> list[TextRun]:
    out: list[TextRun] = []
    for r in runs:
        if not r.text and not r.math:
            continue
        if out and not r.math and not out[-1].math and out[-1].same_style(r):
            out[-1] = dataclasses.replace(out[-1], text=out[-1].text + r.text)
        else:
            out.append(r)
    return out


def text_lines(paras: list[TextPara]) -> list[list[TextRun]]:
    """The lines of PARAS: each paragraph and each line break starts a line."""
    return [line for p in paras for line in p.lines]


def plain_text(lines: list[list[TextRun]]) -> str:
    return "\n".join("".join(r.text for r in line) for line in lines)


def majority(runs: list[TextRun], attr: str):
    """The value of ATTR that covers the most text among RUNS."""
    weight: collections.Counter = collections.Counter()
    for r in runs:
        weight[getattr(r, attr)] += max(len(r.text), 1)
    return weight.most_common(1)[0][0] if weight else None


# ---------------------------------------------------------------- faces and colors


def normalized(name: str | None) -> str:
    return re.sub(r"[^a-z0-9]", "", (name or "").lower())


def face_names(style: Style) -> dict[str, set[str]]:
    """Names that Keynote may write for each face of the stylesheet: the family md-to-key gives Keynote and the names
    in the font file."""
    from PIL import ImageFont
    names = {}
    for key, face in style.fonts.items():
        found = {normalized(face.family)}
        try:
            family, sub = ImageFont.truetype(face.file, 12, index=face.index).getname()
            found |= {normalized(family), normalized(f"{family} {sub}")}
        except OSError:
            pass
        names[key] = found
    return names


def face_of(run: TextRun, style: Style, names: dict[str, set[str]]) -> str | None:
    """The face of the stylesheet that RUN is set in, or None when the stylesheet has none with its typeface. A run
    without a typeface is set in the theme's font, Helvetica Neue. A face whose family is the typeface comes before a
    face whose font file merely has that name, since one font file holds several faces."""
    typeface = normalized(run.face or "Helvetica Neue")
    weight = lambda k: (style.fonts[k].bold, style.fonts[k].italic) == (run.bold, run.italic)
    by_family = [k for k, face in style.fonts.items() if normalized(face.family) == typeface]
    by_file = [k for k, n in names.items() if typeface in n]
    for pool in (by_family, by_file):
        if pool:
            return next((k for k in pool if weight(k)), min(pool, key=len))
    return None


def is_mono(run: TextRun, style: Style) -> bool:
    family = normalized(style.fonts["mono"].family)
    return bool(run.face) and normalized(run.face)[:12] == family[:12]


def color_distance(a: str | None, b: str | None) -> int:
    if a is None or b is None:
        return 0 if a == b else 999
    return max(abs(int(a[k:k + 2], 16) - int(b[k:k + 2], 16)) for k in (0, 2, 4))


def color_name(hex_: str, style: Style) -> str | None:
    """The name of the stylesheet color closest to HEX_, when one is within rounding of it."""
    best = min(style.colors, key=lambda n: color_distance(style.colors[n], hex_), default=None)
    return best if best is not None and color_distance(style.colors[best], hex_) <= 2 else None


# ---------------------------------------------------------------- markup


def math_source(run: TextRun, sources: dict[str, list[str]]) -> str:
    """The LaTeX for the equation of RUN: the talk's own source for an equation the last build wrote, else LaTeX
    read from Keynote's Office Math."""
    pending = sources.get(run.math)
    if pending:
        return pending.pop(0)
    return latex.from_omml(run.element)


def markup(lines: list[list[TextRun]], *, base_face: str, base_color: str | None, mono: bool, style: Style,
           sources: dict[str, list[str]], names, separator: str = "\\n") -> str:
    """Text for LINES with inline markup for runs that differ from BASE_FACE and BASE_COLOR, and SEPARATOR between
    lines. A mono object keeps only bold, since md-to-key highlights its code itself."""
    return separator.join(line_markup(line, base_face=base_face, base_color=base_color, mono=mono, style=style,
                                      sources=sources) for line in lines)


def line_markup(line: list[TextRun], *, base_face: str, base_color: str | None, mono: bool, style: Style,
                sources: dict[str, list[str]]) -> str:
    """Inline markup for one line of runs. Neighboring runs with the same link share one link, and an equation that is
    the whole line is a display equation."""
    if len(line) == 1 and line[0].math and localname(line[0].element) == "oMathPara":
        return f"$${math_source(line[0], sources)}$$"
    out: list[str] = []
    for link, runs in itertools.groupby(line, key=lambda r: r.link):
        inner = styled_markup(list(runs), base_face=base_face, base_color=base_color, mono=mono, style=style,
                              sources=sources)
        core = inner.strip()
        if link and core:
            lead, trail = inner[:len(inner) - len(inner.lstrip())], inner[len(inner.rstrip()):]
            out.append(f"{lead}[{core}]({link}){trail}")
        else:
            out.append(inner)
    return "".join(out)


def styled_markup(line: list[TextRun], *, base_face: str, base_color: str | None, mono: bool, style: Style,
                  sources: dict[str, list[str]]) -> str:
    """Inline markup for neighboring runs of one line. Runs with the same weight, slant, and color share one pair of
    markers, and inline code is one span however md-to-key colored it."""
    base = style.fonts[base_face]
    out: list[str] = []
    k = 0
    while k < len(line):
        r = line[k]
        if r.math:
            out.append(f"${math_source(r, sources)}$")
            k += 1
            continue
        code = not mono and not base_face.startswith("mono") and is_mono(r, style)
        if code:  # inline code: one span for the highlighted runs that follow
            j = k
            while j < len(line) and not line[j].math and is_mono(line[j], style):
                j += 1
            out.append(f"`{''.join(x.text for x in line[k:j])}`")
            k = j
            continue
        span_color = None
        if not mono and r.color and base_color and color_distance(r.color, base_color) > 2:
            span_color = color_name(r.color, style)
        group = (r.bold and not base.bold, r.italic and not base.italic and not mono, span_color)
        j, inner = k, ""
        while j < len(line):
            x = line[j]
            x_color = color_name(x.color, style) if not mono and x.color and base_color and \
                color_distance(x.color, base_color) > 2 else None
            blank = not x.text.strip() and j > k  # a space between two runs keeps the markers around it
            if x.math or is_mono(x, style) and not mono or (not blank and (
                    x.bold and not base.bold, x.italic and not base.italic and not mono, x_color) != group):
                break
            inner += f"_{{{x.text}}}" if x.script == "sub" and not mono and x.text.strip() else x.text
            j += 1
        k = j
        core = inner.strip()
        if not core:
            out.append(inner)
            continue
        lead, trail = inner[:len(inner) - len(inner.lstrip())], inner[len(inner.rstrip()):]
        bold, italic, color = group
        core = f"***{core}***" if bold and italic else f"**{core}**" if bold else f"*{core}*" if italic else core
        if color:
            core = f"[{core}]{{.{color}}}"
        out.append(lead + core + trail)
    return "".join(out)


def math_sources(text: str) -> dict[str, list[str]]:
    """The LaTeX of each equation in TEXT, keyed by the canonical Office Math a build writes for it, in order."""
    sources: dict[str, list[str]] = collections.defaultdict(list)
    for src in math_spans(text):
        try:
            element, _ = latex.omml(src, 48, "000000")
        except latex.LatexError:
            continue
        sources[canonical_math(element)].append(src)
    return sources


def same_text(a: list[list[TextRun]], b: list[list[TextRun]]) -> bool:
    return [[dataclasses.replace(r, element=None) for r in line] for line in a] == \
        [[dataclasses.replace(r, element=None) for r in line] for line in b]


# ---------------------------------------------------------------- looks


@dataclasses.dataclass(frozen=True)
class Look:
    """What a scene object looks like, in the terms of a kind."""

    fill: str | None
    fill_alpha: float
    line: str | None
    line_width: float
    line_dash: str | None
    radius: float
    color: str | None
    face: str | None
    size: float | None
    align: str | None


LOOK_TOLERANCE = {"fill_alpha": 0.02, "line_width": 0.6, "radius": 1.5, "size": 0.6}


def looks_equal(a: Look, b: Look, fields=None) -> bool:
    for f in fields or [f.name for f in dataclasses.fields(Look)]:
        x, y = getattr(a, f), getattr(b, f)
        if f in ("fill", "line", "color"):
            if color_distance(x, y) > 2:
                return False
        elif f in LOOK_TOLERANCE:
            if x is None or y is None:
                if x != y:
                    return False
            elif abs(x - y) > LOOK_TOLERANCE[f]:
                return False
        elif x != y:
            return False
    return True


def fill_of(sp) -> tuple[str | None, float]:
    pr = sp.find(qn("p:spPr")) if sp is not None else None
    fill = pr.find(qn("a:solidFill")) if pr is not None else None
    if fill is None or fill.find(qn("a:srgbClr")) is None:
        return None, 1.0
    clr = fill.find(qn("a:srgbClr"))
    alpha = clr.find(qn("a:alpha"))
    return clr.get("val").upper(), int(alpha.get("val")) / 100000 if alpha is not None else 1.0


DASHES = {"solid": None, "sysDot": "sysDot", "dot": "sysDot", "sysDash": "dash", "dash": "dash", "lgDash": "dash",
          "dashDot": "dash", "sysDashDot": "dash", "lgDashDot": "dash"}


def line_of(sp) -> tuple[str | None, float, str | None, bool]:
    """Color, width, dash, and arrowhead of the outline of SP, with no color for no outline."""
    pr = sp.find(qn("p:spPr")) if sp is not None else None
    ln = pr.find(qn("a:ln")) if pr is not None else None
    if ln is None or ln.find(qn("a:solidFill")) is None or ln.find(qn("a:solidFill")).find(qn("a:srgbClr")) is None:
        return None, 0.0, None, False
    color = ln.find(qn("a:solidFill")).find(qn("a:srgbClr")).get("val").upper()
    dash = ln.find(qn("a:prstDash"))
    tail = ln.find(qn("a:tailEnd"))
    head = tail is not None and tail.get("type", "none") != "none"
    return color, int(ln.get("w", "12700")) / 12700, DASHES.get(dash.get("val")) if dash is not None else None, head


def radius_of(sp) -> float:
    pr = sp.find(qn("p:spPr")) if sp is not None else None
    geom = pr.find(qn("a:prstGeom")) if pr is not None else None
    if geom is None or geom.get("prst") != "roundRect":
        return 0.0
    gd = geom.find(qn("a:avLst")).find(qn("a:gd")) if geom.find(qn("a:avLst")) is not None else None
    adj = int(gd.get("fmla").split()[-1]) if gd is not None else 16667
    ext = pr.find(qn("a:xfrm")).find(qn("a:ext"))
    return adj / 100000 * min(int(ext.get("cx")), int(ext.get("cy"))) / 12700


def shape_look(shape, style: Style, names) -> Look:
    frame, text = parts(shape)
    fill, alpha = fill_of(frame)
    line, width, dash, _ = line_of(frame)
    if line is None:
        width, dash = 0.0, None
    paras = text_paras(text.find(qn("p:txBody")) if text is not None else None)
    runs = [r for p in paras for line_ in p.lines for r in line_ if not r.math]
    face = majority(runs, "face") if runs else None
    sample = next((r for r in runs if r.face == face), None)
    known = face_of(sample, style, names) if sample else None
    return Look(fill, alpha if fill else 1.0, line, width, dash, radius_of(frame), majority(runs, "color"),
                known or (UnknownFace(sample.face or "Helvetica Neue", sample.bold, sample.italic) if sample else None),
                majority(runs, "size"), paras[0].align if paras else None)


@dataclasses.dataclass(frozen=True)
class UnknownFace:
    """A typeface Keynote names that no face of the stylesheet has."""

    typeface: str
    bold: bool
    italic: bool

    @property
    def key(self) -> str:
        """A name for the face in [fonts]: the typeface in lowercase words joined by '-'."""
        words = re.findall(r"[a-z0-9]+", re.sub(r"([a-z])([A-Z])", r"\1 \2", self.typeface).lower())
        suffix = [w for w, on in (("bold", self.bold), ("italic", self.italic)) if on and w not in words]
        return "-".join(words + suffix)


def font_file(typeface: str) -> tuple[str, int] | None:
    """The file and collection index of the font that Keynote names TYPEFACE, which fontconfig's fc-match finds, or
    None when fc-match is missing or finds only a fallback font."""
    for pattern in (typeface, f":postscriptname={typeface}"):  # a family and style, or a PostScript name
        try:
            out = subprocess.run(["fc-match", "-f", "%{family}|%{style}|%{file}|%{index}|%{postscriptname}", pattern],
                                 capture_output=True, text=True, timeout=20).stdout
        except (FileNotFoundError, subprocess.TimeoutExpired):
            return None
        fields_ = out.split("|")
        if len(fields_) != 5:
            continue
        families, styles, file, index, postscript = fields_
        names = {normalized(postscript)} | {normalized(f) for f in families.split(",")}
        names |= {normalized(f"{f} {st}") for f in families.split(",") for st in styles.split(",")}
        if normalized(typeface) in names:
            return file, int(index or 0)
    return None


def kind_look(kind: Kind, flags: set, style: Style) -> Look:
    mono = "mono" in flags or kind.mono
    face = "mono" if mono else "bold" if "bold" in flags else kind.face
    size = kind.size or (style.code.size if mono else style.text.size)
    return Look(kind.fill, kind.fill_alpha if kind.fill else 1.0, kind.line, kind.line_width if kind.line else 0.0,
                kind.line_dash if kind.line else None, 0.0 if "square" in flags else kind.radius, kind.color, face,
                size, "l" if "left" in flags else kind.align)


def without_dead_outline(look: Look) -> Look:
    """LOOK with no outline width or dash when it has no outline."""
    return look if look.line else dataclasses.replace(look, line_width=0.0, line_dash=None)


def changed_fields(built: Look, found: Look) -> list[str]:
    """Fields of Look that differ between BUILT and FOUND. The width and dash of an outline count only when FOUND has
    an outline."""
    fields = [f.name for f in dataclasses.fields(Look) if not looks_equal(built, found, [f.name])]
    return [f for f in fields if found.line is not None or f not in ("line_width", "line_dash")]


STYLE_KEYS = {"fill": "fill", "fill_alpha": "fill-alpha", "line": "line", "line_width": "line-width",
              "line_dash": "line-dash", "radius": "radius", "color": "color", "face": "face", "size": "size",
              "align": "align"}


def stylesheet_value(field: str, value, style: Style):
    """VALUE of the Look field FIELD as a stylesheet writes it."""
    if field in ("fill", "line", "color"):
        return "none" if value is None else (color_name(value, style) or f"#{value}")
    if field == "line_dash":
        return {None: "none", "sysDot": "dot", "dash": "dash"}[value]
    if field == "align":
        return {"l": "left", "ctr": "center", "r": "right", None: "left"}[value]
    if isinstance(value, float):
        return round(value, 2) if field == "fill_alpha" else round(value)
    return value


def toml_value(value) -> str:
    return f'"{value}"' if isinstance(value, str) else str(value).lower() if isinstance(value, bool) else str(value)


# ---------------------------------------------------------------- writing scene lines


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
    """The token of KIND that describes O as the talk has it."""
    return {"@": f"@{fmt_pt(o.x)},{fmt_pt(o.y)}", "size": f"{fmt_pt(o.w)}x{fmt_pt(o.h)}",
            "gap": f"gap={fmt_pt(float(o.keys.get('gap', 40)))}", "cx": f"cx={fmt_pt(o.cx)}",
            "cy": f"cy={fmt_pt(o.cy)}", "text": quote(o.text), "kind": o.kind,
            "bold": "bold" if "bold" in o.flags else "!bold"}[kind]


def quote(text: str) -> str:
    # A scene text reads no escape but \" for a quote, so a text that ends in a backslash ends in a space too.
    text = text + " " if text.endswith("\\") else text
    return '"' + text.replace('"', '\\"') + '"'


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


def set_tokens(line: str, tokens: dict[str, str], kinds=(), start: int = 0) -> str:
    """LINE with its token of each kind in TOKENS replaced, or added at the end when LINE has none. Tokens before the
    START-th are left alone. KINDS names the kinds of the stylesheet."""
    for kind, tok in tokens.items():
        found = next((m for k, m in enumerate(TOK.finditer(line))
                      if k >= start and placement_kind(m.group(), kinds) == kind), None)
        if found and tok == "!bold" and found.group() == "bold":  # remove the flag where it was set
            line = (line[:found.start()].rstrip() + line[found.end():]).rstrip()
        else:
            line = line[:found.start()] + tok + line[found.end():] if found else f"{line.rstrip()} {tok}"
    return line


def declares_only(line: str, oid: str) -> bool:
    """Whether LINE is a scene line that creates or updates the object OID and no other object."""
    toks = TOK.findall(line)
    return bool(toks) and split_ids(toks[0]) == [oid] and not any(t in ("->", "--") for t in toks)


def write_tokens(lines: list[str], sl: Slide, o: Obj, tokens: dict[str, str],
                 kinds=()) -> list[tuple[int, bool, list[str]]]:
    """Write TOKENS for O into LINES, the lines of the talk, and return (talk line, whether it is new, token kinds)
    for each line written.

    A token goes into the line that last set its kind of token, or else into the line that placed O, when that line
    is in the scene of SL and declares only O. Otherwise it goes into a later line of the scene of SL that declares
    only O, or into a new line at the end of that scene. The change therefore starts on SL, and slides before SL keep
    their look."""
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
        lines[no - 1] = set_tokens(lines[no - 1], toks, kinds, start=1)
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
        return "cover" if sl.cover else "title"
    if role == "arrow":
        return "arrow " + " -> ".join(arg.split())
    if role == "code":
        return f"code panel {sl.codes[int(arg)].id or int(arg) + 1}"
    if role == "table":
        return f"table {int(arg) + 1}"
    return {"object": arg, "body": "body text", "page": "slide number"}.get(role, f"shape {name!r}")


# ---------------------------------------------------------------- phase 1: text with its own lines


@dataclasses.dataclass
class Replacement:
    """Lines FIRST to LAST of the talk, 1-based and inclusive, replaced by NEW. The other LINES are deleted."""

    first: int
    last: int
    new: list[str]
    report: str
    extra: list[int] = dataclasses.field(default_factory=list)  # more lines to delete


def apply_replacements(lines: list[str], replacements: list[Replacement]) -> None:
    """Apply REPLACEMENTS to LINES from the bottom of the talk up, so that each keeps its line numbers. At one line, a
    change of that line goes before an insertion above it, so that the insertion does not shift the line."""
    changes = [(r.first, r.last, r.new) for r in replacements] + [(no, no, []) for r in replacements for no in r.extra]
    for first, last, new in sorted(changes, key=lambda c: (c[0], c[1] >= c[0]), reverse=True):
        lines[first - 1:last] = new


def read_text(deck: dict, key) -> list | None:
    """The text lines of shape KEY in DECK, the shapes of one slide by name, or None when DECK lacks the shape."""
    return text_lines(text_paras(deck[key]._element.find(qn("p:txBody")))) if key in deck else None


def centered_title(lines: list) -> str:
    """The title of a cover or a divider whose text lines are LINES, which the build sets on several lines and in
    bold throughout."""
    return " ".join(plain_text([line]).strip() for line in lines)


def title_replacement(n: int, sl: Slide, pair, style: Style, names) -> Replacement | None:
    """The heading of SL with the title edited in Keynote. The cover's title is in the front matter instead."""
    key = (f"md-to-key slide {n + 1}", 0)
    found, built = read_text(pair.found_shapes, key), read_text(pair.built_shapes, key)
    if sl.cover or found is None or built is None or same_text(found, built):
        return None
    if sl.divider:
        title = centered_title(found)
        heading = section_line(title, divider=True, unnumbered=sl.unnumbered)
    else:
        title = markup(found, base_face="regular", base_color=style.title.color, mono=False, style=style,
                       sources=math_sources(sl.title), names=names, separator=" ")
        heading = f"### {title}"
    return Replacement(sl.line, sl.line, [heading], f"slide {n + 1:<3} title   -> {title}   line {sl.line}")


def cover_replacement(sl: Slide, pair, lines: list[str]) -> Replacement | None:
    """The `title` property in the front matter of LINES with the cover title edited in Keynote."""
    key = ("md-to-key slide 1", 0)
    found, built = read_text(pair.found_shapes, key), read_text(pair.built_shapes, key)
    end = next((k for k in range(1, len(lines)) if lines[k].strip() == "---"), 0)
    at = next((k + 1 for k in range(1, end) if re.match(r"title:", lines[k])), None)
    if found is None or built is None or same_text(found, built) or not at:
        return None
    title = centered_title(found)
    mark = "'" if '"' in title else '"'  # the front matter strips matching quotes and reads no escapes
    return Replacement(at, at, [f"title: {mark}{title}{mark}"], f"slide 1   cover   -> {title}   line {at}")


def byline_replacement(n: int, sl: Slide, pair, style: Style, names) -> Replacement | None:
    """The `>` lines of SL, the cover or a divider, with the lines below its title edited in Keynote."""
    key = (f"md-to-key slide {n + 1}", 1)
    found, built = read_text(pair.found_shapes, key), read_text(pair.built_shapes, key)
    if not sl.centered or not sl.body_lines or found is None or built is None or same_text(found, built):
        return None
    byline = [markup([line], base_face="regular", base_color=style.body.color, mono=False, style=style,
                     sources=math_sources("\n".join(sl.body)), names=names) for line in found]
    first, *rest = sl.body_lines
    return Replacement(first, first, [f"> {b}" for b in byline],
                       f"slide {n + 1:<3} byline  {len(sl.body_lines)} lines -> {len(byline)} lines   line {first}",
                       extra=rest)


def has_paragraph_gap(para: TextPara, style: Style) -> bool:
    """Whether the body paragraph PARA has the paragraph gap above it rather than the item gap. The slide master
    gives every body paragraph the paragraph gap, so Keynote's export leaves it out."""
    space = style.body.paragraph_gap if para.space_before is None else para.space_before
    return space > (style.body.item_gap + style.body.paragraph_gap) / 2


def body_markdown(paras: list[TextPara], style: Style, sources, names) -> list[str]:
    """`>` lines that md-to-key reads as PARAS."""
    out: list[str] = []
    widths: dict[int, int] = {}  # width of the marker of the list item open at each level
    numbers: dict[int, int] = {}
    previous: TextPara | None = None
    for para in paras:
        texts = [markup([line], base_face="regular", base_color=style.body.color, mono=False, style=style,
                        sources=sources, names=names) or "<br>" for line in para.lines]
        indent = sum(widths.get(k, 2) for k in range(para.level))
        if para.marker:
            if para.marker == "number":
                same_list = previous is not None and previous.level == para.level and \
                    (previous.marker, previous.number_style) == ("number", para.number_style)
                numbers[para.level] = numbers[para.level] + 1 if same_list and para.level in numbers else para.start
                marker = f"{numbers[para.level]}{'.' if para.number_style == 'arabicPeriod' else ')'} "
            else:
                marker = "- "
            widths[para.level] = len(marker)
            for k in [k for k in widths if k > para.level]:
                del widths[k]
            lead = " " * indent
            if previous is not None and has_paragraph_gap(para, style):
                out.append("")
            out.append(lead + marker + texts[0])
            out += [lead + " " * len(marker) + t for t in texts[1:]]
        else:
            in_item = para.margin > 1
            if previous is not None:
                out.append("")
            lead = " " * (indent + widths.get(para.level, 2)) if in_item else ""
            if not in_item:
                widths.clear()
            out += [lead + t for t in texts]
        previous = para
    return [f"> {line}" if line else ">" for line in out]


def body_replacement(n: int, sl: Slide, pair, style: Style, names) -> Replacement | None:
    key = ("md-to-key body", 0)
    if key not in pair.found_shapes or key not in pair.built_shapes or not sl.body_lines:
        return None
    found = text_paras(pair.found_shapes[key]._element.find(qn("p:txBody")))
    built = text_paras(pair.built_shapes[key]._element.find(qn("p:txBody")))
    signature = lambda paras: [(
        p.level, p.marker, p.number_style, round(p.margin), k > 0 and has_paragraph_gap(p, style),
        [[dataclasses.replace(r, element=None) for r in line] for line in p.lines]) for k, p in enumerate(paras)]
    if signature(found) == signature(built):
        return None
    sources = math_sources("\n".join(sl.body))
    new = body_markdown(found, style, sources, names)
    first, *rest = sl.body_lines
    last = first
    while rest and rest[0] == last + 1:
        last = rest.pop(0)
    return Replacement(first, last, new, f"slide {n + 1:<3} body    {len(sl.body)} lines -> {len(new)} lines   "
                                         f"line {first}", extra=rest)


def code_replacement(n: int, sl: Slide, k: int, c: Code, pair) -> Replacement | None:
    name = f"md-to-key code {k}"
    keys = sorted(key for key in pair.built_shapes if key[0] == name)
    if not keys or keys[-1] not in pair.found_shapes:
        return None
    text_key = keys[-1]  # the code is the last shape of the panel, after the panel and the caption
    found = plain_text(text_lines(text_paras(pair.found_shapes[text_key]._element.find(qn("p:txBody")))))
    built = plain_text(text_lines(text_paras(pair.built_shapes[text_key]._element.find(qn("p:txBody")))))
    if found == built:
        return None
    rows = found.split("\n")
    label = c.id or f"code {k + 1}"
    return Replacement(c.line + 1, c.end - 1, rows,
                       f"slide {n + 1:<3} {label:<6} {c.end - c.line - 1} lines -> {len(rows)} lines   "
                       f"line {c.line + 1}")


def table_cells(frame, style: Style, names, sources, header: bool) -> list[list[str]]:
    """The cells of the table in the graphicFrame FRAME as Markdown table cells. The first row is bold when HEADER is
    true."""
    rows = []
    for k, tr in enumerate(frame.iter(qn("a:tr"))):
        row = []
        for tc in tr.findall(qn("a:tc")):
            paras = text_paras(tc.find(qn("a:txBody")))
            text = markup(text_lines(paras), base_face="bold" if k == 0 and header else "regular",
                          base_color=style.colors["ink"], mono=False,
                          style=style, sources=sources, names=names, separator="<br>")
            pr = tc.find(qn("a:tcPr"))
            filled = pr is not None and pr.find(qn("a:solidFill")) is not None
            text = text.replace("|", "\\|")
            row.append(f"=={text}==" if filled and text else text)
        rows.append(row)
    return rows


def table_replacement(n: int, sl: Slide, k: int, t: Table, pair, style: Style, names) -> Replacement | None:
    key = (f"md-to-key table {k}", 0)
    if key not in pair.found_shapes or key not in pair.built_shapes:
        return None
    header = t.header is not None
    found = table_cells(pair.found_shapes[key]._element, style, names, collections.defaultdict(list), header)
    built = table_cells(pair.built_shapes[key]._element, style, names, collections.defaultdict(list), header)
    if found == built:
        return None
    # A cell that the speaker left alone keeps its source, since Keynote shows the math of a cell as text.
    source = t.shown_rows
    found = [[source[r][c].replace("|", "\\|") if r < len(built) and c < len(built[r]) and cell == built[r][c]
              and r < len(source) and c < len(source[r]) else cell for c, cell in enumerate(row)]
             for r, row in enumerate(found)]
    width = max(len(r) for r in found)
    aligns = (t.aligns + ["l"] * width)[:width]
    delimiter = {"l": "---", "ctr": ":---:", "r": "---:"}
    rows = found if header else [[""] * width] + found
    new = ["| " + " | ".join(r + [""] * (width - len(r))) + " |" for r in rows[:1]]
    new.append("| " + " | ".join(delimiter[a] for a in aligns) + " |")
    new += ["| " + " | ".join(r + [""] * (width - len(r))) + " |" for r in rows[1:]]
    return Replacement(t.lines[0], t.lines[1], new, f"slide {n + 1:<3} table {k + 1} {t.lines[1] - t.lines[0] + 1} "
                                                    f"lines -> {len(new)} lines   line {t.lines[0]}")


def note_paragraphs(sl: Slide) -> list[tuple[str, list[int]]]:
    """The paragraphs of the script of SL, each with the talk lines it spans, as make_deck joins them."""
    paras: list[tuple[str, list[int]]] = []
    current: list[tuple[str, int]] = []
    for text, no in zip(sl.notes, sl.note_lines):
        if text.strip():
            current.append((text, no))
        elif current:
            paras.append((" ".join(" ".join(t for t, _ in current).split()), [n for _, n in current]))
            current = []
    if current:
        paras.append((" ".join(" ".join(t for t, _ in current).split()), [n for _, n in current]))
    return paras


def notes_replacements(n: int, sl: Slide, pair, start: int) -> list[Replacement]:
    """Replacements that change the script of SL to the presenter notes in Keynote, paragraph by paragraph. A slide
    without a script gets one after the talk line START."""
    found, built = notes_text(pair.found), notes_text(pair.built)
    if found == built:
        return []
    old = note_paragraphs(sl)
    new = [p for p in found.split("\n") if p.strip()]
    out = []
    matcher = difflib.SequenceMatcher(a=[p for p, _ in old], b=new, autojunk=False)
    for op, i1, i2, j1, j2 in matcher.get_opcodes():
        if op == "equal":
            continue
        texts = [line for p in new[j1:j2] for line in ("", p)][1:]
        if i1 < i2:
            spans = [no for _, nos in old[i1:i2] for no in nos]
            first = spans[0]
            out.append(Replacement(first, first, texts, f"slide {n + 1:<3} script  {i2 - i1} paragraphs -> "
                                                       f"{j2 - j1} paragraphs   line {first}", extra=spans[1:]))
        else:  # paragraphs added after paragraph i1 - 1, or at the start of the script
            if i1 > 0:
                after = old[i1 - 1][1][-1]
                report = f"slide {n + 1:<3} script  {j2 - j1} paragraphs added   line {after + 1}"
                out.append(Replacement(after + 1, after, [""] + texts, report))
            elif sl.note_lines:
                first = next((no for text, no in zip(sl.notes, sl.note_lines) if text.strip()), sl.note_lines[0])
                out.append(Replacement(first, first - 1, texts + [""],
                                       f"slide {n + 1:<3} script  {j2 - j1} paragraphs added   line {first}"))
            else:
                out.append(Replacement(start + 1, start, ["", *texts],
                                       f"slide {n + 1:<3} script  {j2 - j1} paragraphs added   line {start + 1}"))
    return out


# ---------------------------------------------------------------- phase 2: scene objects


class Stylesheet:
    """The stylesheet that pull adds new kinds and arrow styles to, and the speaker's answers about them."""

    def __init__(self, path: pathlib.Path, ask: Ask | None, dry_run: bool):
        self.path, self.ask, self.dry_run = path, ask, dry_run
        self.added: dict[pathlib.Path, str] = {}
        self.added_names: list[str] = []
        self.skipped: set = set()

    def add(self, table: str, base: str | None, values: dict, question: str, existing, prelude: str = "") -> str | None:
        """Ask for the name of a new entry of TABLE, kinds or arrows, that extends BASE with VALUES, and write it to
        the stylesheet after PRELUDE, the tables it needs, such as a new face. Returns the name, or None when the
        speaker skips it or nobody can answer."""
        key = (table, base, tuple(sorted(values.items())))
        if key in self.skipped or self.ask is None or self.dry_run:
            return None
        for _ in range(3):
            name = self.ask(f"{question}\n  Name a new {table[:-1]} for {self.path}, or press Return to skip: ").strip()
            if not name:
                self.skipped.add(key)
                return None
            if KIND_NAME.match(name) and name not in existing:
                break
            print(f"  {name!r} is taken or is not a name of lowercase letters, digits, and '-'.")
        else:
            self.skipped.add(key)
            return None
        entry = prelude + f"\n[{table}.{name}]\n" + (f'extends = "{base}"\n' if base else "")
        entry += "".join(f"{k} = {toml_value(v)}\n" for k, v in values.items())
        text = self.path.read_text() if self.path.exists() else ""
        self.path.write_text(text.rstrip("\n") + "\n" + entry)
        self.added[self.path] = self.added.get(self.path, "") + entry
        self.added_names.append(name)
        print(f"  added [{table}.{name}] to {self.path}")
        return name


@dataclasses.dataclass
class ObjectWish:
    """What the speaker left an object as on one slide: its text, its kind, and its bold flag."""

    text: str
    kind: str
    bold: bool
    note: str | None = None  # why pull cannot write what Keynote shows


def object_wish(o0: Obj, shape_found, shape_built, style: Style, names, sheet: Stylesheet, where: str) -> ObjectWish:
    """What the scene object O0, as the talk the last build read has it, should be to look as Keynote shows it, where
    SHAPE_FOUND is the object in the speaker's deck and SHAPE_BUILT in the deck as built. The kind and the bold flag
    come first, so that the text's markup describes only what differs from them."""
    look0 = o0.look(style)
    wish = ObjectWish(o0.text, o0.kind, "bold" in o0.flags)
    _, text_found = parts(shape_found)
    _, text_built = parts(shape_built)
    found_lines = text_lines(text_paras(text_found.find(qn("p:txBody")) if text_found is not None else None))
    built_lines = text_lines(text_paras(text_built.find(qn("p:txBody")) if text_built is not None else None))
    retexted = not same_text(found_lines, built_lines)
    found, built = shape_look(shape_found, style, names), shape_look(shape_built, style, names)
    changed = changed_fields(built, found)
    if look0.rule:
        if retexted or changed:
            wish.note = "text or style changed. pull does not copy an inference rule's text or style."
        return wish
    if changed:
        choose_kind(wish, o0, found, changed, style, sheet, where)
    if retexted and look0.math:
        math = next((r for line in found_lines for r in line if r.math), None)
        wish.text = latex.from_omml(math.element) if math is not None else o0.text
    elif retexted:
        if wish.kind not in style.kinds:  # a kind that choose_kind added to the stylesheet
            style = load_style(style.files[-1] if len(style.files) > 1 else None)
        flags = (set(o0.flags) - {"bold"}) | ({"bold"} if wish.bold else set())
        look = style.kinds[wish.kind]
        mono = "mono" in flags or look.mono
        face = "mono" if mono else "bold" if "bold" in flags else look.face
        wish.text = markup(found_lines, base_face=face, base_color=look.color, mono=mono, style=style,
                           sources=math_sources(o0.text), names=names)
    return wish


def choose_kind(wish: ObjectWish, o0: Obj, found: Look, changed: list[str], style: Style, sheet: Stylesheet,
                where: str):
    """Set the kind and bold flag of WISH to give the object O0 the fields CHANGED of the look FOUND. A kind of the
    stylesheet with that look comes first, with the object's bold flag or with it switched. Otherwise the speaker
    names a new kind, which pull adds to the stylesheet."""
    look0 = o0.look(style)
    flags = set(o0.flags)
    desired = without_dead_outline(dataclasses.replace(kind_look(look0, flags, style),
                                                       **{f: getattr(found, f) for f in changed}))
    family = lambda k: (k.mono, k.rule, k.math)
    kinds = [o0.kind] + [k for k, v in style.kinds.items() if k != o0.kind and family(v) == family(look0)]
    bold_choices = [flags, flags ^ {"bold"}]
    for name in kinds:
        for fl in bold_choices:
            if looks_equal(kind_look(style.kinds[name], fl, style), desired):
                wish.kind, wish.bold = name, "bold" in fl
                return
    fonts = ""
    if "face" in changed and isinstance(found.face, UnknownFace):
        unknown = found.face
        located = font_file(unknown.typeface)
        if unknown.key not in style.fonts and located is None:
            wish.note = (f"font changed to {unknown.typeface}, which the stylesheet's [fonts] does not have. Add it "
                         "to [fonts] and a kind that uses it.")
            return
        if unknown.key not in style.fonts:
            fonts = (f'\n[fonts.{unknown.key}]\nfamily = "{unknown.typeface}"\nfile = "{located[0]}"\n'
                     + (f"index = {located[1]}\n" if located[1] else "") + ("bold = true\n" if unknown.bold else "")
                     + ("italic = true\n" if unknown.italic else ""))
        found = dataclasses.replace(found, face=unknown.key)
    values = {STYLE_KEYS[f]: stylesheet_value(f, getattr(found, f), style) for f in changed}
    description = ", ".join(f"{k} {v}" for k, v in values.items())
    name = sheet.add("kinds", o0.kind, values, f"{where}  no kind looks like {o0.kind} with {description}.",
                     style.kinds, prelude=fonts)
    if name is None:
        wish.note = (f"style changed to {description}, which no kind has. Add a kind with that look to the "
                     "stylesheet, or run md-to-key pull in a terminal to name one.")
        return
    wish.kind = name
    if "face" in changed:  # the bold flag would hide the new kind's face
        wish.bold = False


def same_line(a, b) -> bool:
    """Whether the outlines A and B, as line_of reads them, have the same color, width, dash, and arrowhead."""
    return color_distance(a[0], b[0]) <= 2 and abs(a[1] - b[1]) <= 0.6 and a[2] == b[2] and a[3] == b[3]


def edge_style(look, style: Style, words_now: list[str]) -> list[str] | None:
    """Style words whose arrow style is LOOK, preferring WORDS_NOW, or None when no words give it."""
    candidates = [words_now, []] + [[w] for w in style.arrows if w != "default"]
    candidates += [[a, b] for a in style.arrows for b in style.arrows if a < b and "default" not in (a, b)]
    for words in candidates:
        arrow = style.arrow(words)
        if (color_distance(arrow.color, look[0]) <= 2 and abs(arrow.width - look[1]) <= 0.6 and arrow.dash == look[2]):
            return words
    return None


# ---------------------------------------------------------------- phase 4: geometry


def unmatched_reason(key: tuple[str, int], sl: Slide, style: Style) -> str:
    """Why a shape whose position or size differs from the build of the edited talk stays different."""
    role, _, arg = key[0].removeprefix("md-to-key ").partition(" ")
    if role == "arrow":
        return "was edited. Arrows follow their boxes."
    if role == "object" and "on" in sl.objs[arg].keys:
        return "was edited. Marks follow the text they mark."
    if role == "object" and sl.objs[arg].look(style).rule:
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

    def offset(self, key, emitted: dict, anchors=((0, 0), (0, 0))) -> Box | None:
        """How far the speaker's shape KEY is from where Keynote would show it after a build in which make_deck gives
        the slide's shapes the boxes in EMITTED, or None when one of the decks lacks the shape. ANCHORS are the points
        of a box, as fractions of its width and height, that the comparison of positions uses: the first for the
        boxes in Keynote and the second for the boxes make_deck gives."""
        if not all(key in d for d in (self.built_shapes, self.found_shapes, emitted, self.emitted0)):
            return None
        point = lambda b, a: (b[0] + a[0] * b[2], b[1] + a[1] * b[3], b[2], b[3])
        built = point(shape_box(self.built_shapes[key]), anchors[0])
        found = point(shape_box(self.found_shapes[key]), anchors[0])
        e, e0 = point(emitted[key], anchors[1]), point(self.emitted0[key], anchors[1])
        return tuple(f - (b + x - x0) for f, b, x, x0 in zip(found, built, e, e0))

    def retexted(self, key) -> bool:
        """Whether the speaker changed the text of shape KEY, which makes Keynote fit a text box to the new text."""
        _, found = parts(self.found_shapes[key])
        _, built = parts(self.built_shapes[key])
        get = lambda el: text_lines(text_paras(el.find(qn("p:txBody")) if el is not None else None))
        return not same_text(get(found), get(built))


def anchors(item: Code | Obj, retexted: bool, style: Style) -> tuple[tuple[float, float], tuple[float, float]]:
    """The points of ITEM, as fractions of its width and height, whose positions pull compares: the first in Keynote
    and the second in the boxes make_deck gives.

    When the text of an object changed, Keynote fits a text box to the new text around the point its alignment holds
    still, and the next build sizes the object to the new text around the point its placement holds still: the
    center for below=, above=, and cx=, the near side for right-of= and left-of=, and the point its alignment holds
    for @X,Y. Keynote centers an equation in the box a build gives it and keeps the box's top."""
    if isinstance(item, Code):
        return (0, 0), (0, 0)
    look = item.look(style)
    if look.math:
        return (0.5, 0), (0.5, 0)
    if not retexted:
        return (0, 0), (0, 0)
    align = {"l": 0, "ctr": 0.5, "r": 1}["l" if "left" in item.flags else look.align]
    rel = next((k for k in RELATIONS if k in item.keys), None)
    if "cx" in item.keys or rel in ("below", "above"):
        x = 0.5
    elif rel in ("right-of", "in"):
        x = 0
    elif rel == "left-of":
        x = 1
    else:
        x = align
    if "cy" in item.keys or rel in ("right-of", "left-of"):
        y = 0.5
    elif rel in ("below", "in"):
        y = 0
    elif rel == "above":
        y = 1
    else:
        y = 0.5 if look.has_shape else 0
    return (align, 0.5 if look.has_shape else 0), (x, y)


def writable_dims(item: Code | Obj, style: Style) -> int:
    """How many of x, y, width, and height pull writes for ITEM. Code panels, inference rules, and equations take
    their size from their text."""
    return 2 if isinstance(item, Code) or item.look(style).rule or item.look(style).math else 4


def next_move(slides: list[Slide], pairs: dict[int, SlidePair], emitted: list[dict], attempts,
              style: Style) -> tuple | None:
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
            if key not in pair.found_shapes or key not in pair.built_shapes:
                continue
            retexted = pair.retexted(key)
            d = least_offset(pair, key, emitted[n], anchors(item, retexted, style))
            if d is None or attempts[n, name] >= 3:
                continue
            # Keynote fits a text box to edited text, and the size of the object follows its text in the talk.
            dims = 2 if retexted else writable_dims(item, style)
            d = d[:dims] + (0, 0)[:4 - dims]
            if moved(d):
                return n, name, item, d
    return None


def write_move(lines: list[str], sl: Slide, n: int, item: Code | Obj, offset: Box, kinds) -> list[str]:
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
    return report_tokens(lines, sl, n, o, tokens, kinds)


def report_tokens(lines: list[str], sl: Slide, n: int, o: Obj, tokens: dict[str, str], kinds) -> list[str]:
    report = []
    for no, new, written in write_tokens(lines, sl, o, tokens, kinds):
        before = " ".join(shorten(current_token(o, k)) for k in written)
        after = " ".join(shorten(tokens[k]) for k in written)
        report.append(f"slide {n + 1:<3} {o.id:<6} {before} -> {after}   line {no}{' (new)' if new else ''}")
    return report


def shorten(token: str, limit: int = 40) -> str:
    return token if len(token) <= limit else token[:limit - 3] + "..."


# ---------------------------------------------------------------- leftovers


def least_offset(pair: SlidePair, key, emitted: dict, points) -> Box | None:
    """The offset of shape KEY that POINTS, a pair of anchors, give, or the offset that the second anchor alone gives
    when that one is shorter. Text typed in Keynote grows from the point its alignment holds, and text a build sets
    grows from the point its placement holds, so a shape whose text changed counts as moved only when neither
    explains its box."""
    first = pair.offset(key, emitted, points)
    second = pair.offset(key, emitted, (points[1], points[1]))
    if first is None or second is None:
        return first
    return min((first, second), key=lambda d: abs(d[0]) + abs(d[1]))


def item_anchors(key: tuple[str, int], sl: Slide, pair: SlidePair, style: Style):
    role, _, arg = key[0].removeprefix("md-to-key ").partition(" ")
    if role == "object" and arg in sl.objs:
        return anchors(sl.objs[arg], pair.retexted(key), style)
    return (0, 0), (0, 0)


def is_connector(key: tuple[str, int], sl: Slide, style: Style) -> bool:
    """Whether shape KEY of SL is an arrow that a build draws as a connection line, which Keynote routes again
    whenever one of its objects moves. Keynote exports a connection line with a gap as a plain shape, so the talk
    tells which arrows are connection lines."""
    role, _, arg = key[0].removeprefix("md-to-key ").partition(" ")
    if role != "arrow":
        return False
    src, _, dst = arg.partition(" ")
    edge = next((e for e in sl.edges if (e.src, e.dst) == (src, dst)), None)
    return edge is not None and src in sl.objs and dst in sl.objs and connector_plan(sl, edge, style) is not None


def follows_its_box(key: tuple[str, int], sl: Slide) -> bool:
    """Whether the next build places shape KEY of SL from the boxes it connects or marks."""
    role, _, arg = key[0].removeprefix("md-to-key ").partition(" ")
    return role == "arrow" or (role == "object" and arg in sl.objs and "on" in sl.objs[arg].keys)


def copied_parts(key: tuple[str, int], sl: Slide, style: Style, pair: SlidePair) -> dict[str, bool]:
    """Which parts of shape KEY of SL pull copies into the talk, as residue takes them: its text, its look, and
    whether it is an arrow, whose text pull ignores."""
    role, _, arg = key[0].removeprefix("md-to-key ").partition(" ")
    if role == "arrow":
        return dict(text=True, look=True, textless=True)
    if role == "object" and arg in sl.objs:
        o = sl.objs[arg]
        rule = o.look(style).rule
        return dict(text=not rule, look=not rule and "on" not in o.keys, textless=False)
    if role == "code":
        last = max(k for k in pair.built_shapes if k[0] == key[0])
        return dict(text=key == last, look=False, textless=False)
    text = role in ("slide", "body", "table")
    return dict(text=text, look=False, textless=False)


def slide_leftovers(n: int, sl: Slide, pair: SlidePair, emitted: dict, style: Style, notes: list[str]) -> list[str]:
    """Changes to slide index N in Keynote that a build of SL would not make, where make_deck gives the slide's shapes
    the boxes in EMITTED. NOTES holds what the phases could not write for this slide."""
    built, found = pair.built_shapes, pair.found_shapes
    out = list(notes)
    for key in list(built) + [k for k in found if k not in built]:
        what = describe(key, sl)
        if key[0] == "md-to-key page" and key in found and key in built:
            continue  # Keynote fits the slide number to its digits, which change when slides are added or removed
        if key not in found:
            out.append(f"{what} deleted")
        elif key not in built:
            out.append(f"{what} added, which the talk does not have")
        elif residue(found[key]._element, **(copied := copied_parts(key, sl, style, pair))) != \
                residue(built[key]._element, **copied):
            same = residue(found[key]._element, textless=copied["textless"]) == \
                residue(built[key]._element, textless=copied["textless"])
            reason = "text or style changed, which pull does not copy for it" if same else \
                "changed beyond its position, size, text, and style"
            out.append(f"{what} {reason}")
        elif (d := least_offset(pair, key, emitted, item_anchors(key, sl, pair, style))) and moved(d):
            untouched = not moved(tuple(f - b for f, b in zip(shape_box(found[key]), shape_box(built[key]))))
            sized_by_text = pair.retexted(key) or (key[0].startswith("md-to-key object ") and
                                                   writable_dims(sl.objs[key[0].split(" ", 2)[2]], style) == 2)
            attached = is_connector(key, sl, style)
            if not ((untouched or attached) and follows_its_box(key, sl)) and not (sized_by_text and not moved(d, 2)):
                out.append(f"{what} {unmatched_reason(key, sl, style)}")
    if slide_settings(pair.found) != slide_settings(pair.built):
        out.append("transition, builds, background, or skipping changed")
    return [f"slide {n + 1}  {m}" for m in dict.fromkeys(out)]  # the pieces of one object report the same change


# ---------------------------------------------------------------- pull


def pull_edits(text: str, folder: pathlib.Path, baseline, edited, *, ask: Ask | None = None,
               stylesheet: pathlib.Path | None = None, dry_run: bool = False) -> Pulled:
    """Write the edits that EDITED shows against BASELINE into TEXT, the talk in FOLDER that BASELINE was built from.
    BASELINE and EDITED are Keynote's PowerPoint exports of the deck before and after the speaker's edits. ASK puts
    a question to the speaker when an edit needs a new kind or arrow style, which pull adds to STYLESHEET."""
    talk0 = load(text, folder)
    style = talk0.style
    for deck in (baseline, edited):
        write_link_addresses(deck)
    leftovers: list[str] = []
    names = face_names(style)
    emitted0 = boxes(make_deck(talk0.slides, style))
    pairs = {n: SlidePair(baseline.slides[n], s, emitted0[n])
             for n, s in match_slides(edited, len(talk0.slides), leftovers).items()}
    notes: dict[int, list[str]] = collections.defaultdict(list)
    sheet = Stylesheet(stylesheet or HOUSE, ask, dry_run)
    lines = text.split("\n")
    edits: list[str] = []

    # Phase 1: titles, bodies, code, tables, and scripts, written from the bottom of the talk up.
    replacements: list[Replacement] = []
    for n, pair in sorted(pairs.items()):
        sl = talk0.slides[n]
        replacements += [r for r in (cover_replacement(sl, pair, lines) if sl.cover else None,
                                     title_replacement(n, sl, pair, style, names),
                                     byline_replacement(n, sl, pair, style, names),
                                     body_replacement(n, sl, pair, style, names)) if r]
        replacements += [r for k, c in enumerate(sl.codes) if (r := code_replacement(n, sl, k, c, pair))]
        replacements += [r for k, t in enumerate(sl.tables)
                         if (r := table_replacement(n, sl, k, t, pair, style, names))]
        # A slide without a script gets one after its heading and body, and the cover after the front matter.
        front = next((k + 1 for k in range(1, len(lines)) if lines[k].strip() == "---"), 1) if sl.cover else sl.line
        replacements += notes_replacements(n, sl, pair, max([front] + sl.body_lines))
    apply_replacements(lines, replacements)
    edits += [r.report for r in sorted(replacements, key=lambda r: r.first)]
    talk0 = load("\n".join(lines), folder)  # the talk as built, with its own lines brought up to date
    talk = talk0

    def reload():
        nonlocal talk
        talk = load("\n".join(lines), folder)
        if talk.errors:
            raise RuntimeError(f"pull wrote a talk that does not build: {talk.errors[0]}")

    # Phase 2: the text, kind, and bold flag of scene objects.
    wishes: dict[tuple[int, str], ObjectWish] = {}
    for n, pair in sorted(pairs.items()):
        for o0 in talk0.slides[n].objs.values():
            key = (f"md-to-key object {o0.id}", 0)
            if key not in pair.found_shapes or key not in pair.built_shapes or "on" in o0.keys:
                continue
            added = len(sheet.added_names)
            wish = object_wish(o0, pair.found_shapes[key], pair.built_shapes[key], style, names, sheet,
                               f"slide {n + 1:<3} {o0.id}")
            if len(sheet.added_names) > added:  # the new kind joins the stylesheet the next objects match
                reload()
                style = talk.style
                names = face_names(style)
            if wish.note:
                notes[n].append(f"{o0.id} {wish.note}")
            wishes[n, o0.id] = wish
    for _ in range(4 * len(wishes) + 1):
        edit = next(((n, oid, w) for (n, oid), w in sorted(wishes.items()) if oid in talk.slides[n].objs and (
            talk.slides[n].objs[oid].text, talk.slides[n].objs[oid].kind,
            "bold" in talk.slides[n].objs[oid].flags) != (w.text, w.kind, w.bold)), None)
        if edit is None:
            break
        n, oid, wish = edit
        o = talk.slides[n].objs[oid]
        tokens = {}
        if o.text != wish.text:
            tokens["text"] = quote(wish.text)
        if o.kind != wish.kind:
            tokens["kind"] = wish.kind
        if ("bold" in o.flags) != wish.bold:
            tokens["bold"] = "bold" if wish.bold else "!bold"
        edits += report_tokens(lines, talk.slides[n], n, o, tokens, style.kinds)
        reload()

    # Phase 3: the style words and arrowheads of arrows.
    arrow_wishes: dict[tuple[int, str, str], tuple[list[str], bool]] = {}
    for n, pair in sorted(pairs.items()):
        for e0 in talk0.slides[n].edges:
            key = (f"md-to-key arrow {e0.src} {e0.dst}", 0)
            if key not in pair.found_shapes or key not in pair.built_shapes:
                continue
            wish = (e0.style.split(), e0.head)
            found, built = line_of(pair.found_shapes[key]._element), line_of(pair.built_shapes[key]._element)
            if not same_line(found, built):
                words = edge_style(found, style, e0.style.split())
                if words is None:
                    values = {"color": stylesheet_value("line", found[0], style), "width": round(found[1]),
                              "dash": stylesheet_value("line_dash", found[2], style)}
                    question = (f"slide {n + 1:<3} arrow {e0.src} -> {e0.dst}  no arrow style draws "
                                f"{', '.join(f'{k} {v}' for k, v in values.items())}.")
                    name = sheet.add("arrows", None, values, question, style.arrows)
                    if name is not None:
                        reload()
                        style = talk.style
                        words = [name]
                if words is None:
                    notes[n].append(f"arrow {e0.src} -> {e0.dst} style changed, which no arrow style has. Add an "
                                    "arrow style with that look, or run md-to-key pull in a terminal to name one.")
                else:
                    wish = (words, found[3])
            arrow_wishes[n, e0.src, e0.dst] = wish
    for _ in range(4 * len(arrow_wishes) + 1):
        edit = next(((n, e, w) for (n, src, dst), w in sorted(arrow_wishes.items())
                     for e in talk.slides[n].edges if (e.src, e.dst) == (src, dst)
                     and (e.style.split(), e.head) != w), None)
        if edit is None:
            break
        n, e, (words, head) = edit
        edits += write_edge_style(lines, talk.slides[n], n, e, words, head, style)
        reload()

    # Phase 4: moves and resizes.
    attempts: collections.Counter = collections.Counter()
    while True:
        emitted = boxes(make_deck(talk.slides, style))
        move = next_move(talk.slides, pairs, emitted, attempts, style)
        if move is None:
            break
        n, name, item, offset = move
        attempts[n, name] += 1
        edits += write_move(lines, talk.slides[n], n, item, offset, style.kinds)
        reload()
    for n, pair in sorted(pairs.items()):
        leftovers += slide_leftovers(n, talk.slides[n], pair, emitted[n], style, notes[n])
    return Pulled("\n".join(lines), edits, leftovers, sheet.added)


def edge_line(e: Edge, words: list[str], head: bool, keys: dict[str, str]) -> str:
    return " ".join([e.src, "->" if head else "--", e.dst] + words + [f"{k}={v}" for k, v in keys.items()])


def current_bend(sl: Slide, e: Edge, style: Style) -> str | None:
    """The coordinate where arrow E of SL bends, or None for an arrow that does not bend at one coordinate."""
    points = route(sl, e, style)
    if len(points) != 4:
        return None
    return fmt_pt(points[1][0] if points[0][1] == points[1][1] else points[1][1])


def write_edge_style(lines: list[str], sl: Slide, n: int, e: Edge, words: list[str], head: bool,
                     style: Style) -> list[str]:
    """Give the arrow E of SL the style WORDS and an arrowhead when HEAD is true. A line that declares only E on SL
    changes in place. Otherwise a new line at the end of the scene of SL declares E again with the bend it has now,
    and the arrows that shared a line with E get their bends too, so that every arrow keeps its route."""
    arrow = "->" if e.head else "--"
    declared = lines[e.line - 1] if e.line else ""
    toks = TOK.findall(declared)
    own = e.line in [no for no, _ in sl.scene] and toks and arrow in toks and \
        split_ids(" ".join(toks[:toks.index(arrow)]).lstrip("-").replace(" ", "")) == [e.src] and \
        split_ids("".join(t for t in toks[toks.index(arrow) + 1:] if "=" not in t and t not in style.arrows)) == [e.dst]
    before = f"{e.style or 'default'}{'' if e.head else ' without head'}"
    after = f"{' '.join(words) or 'default'}{'' if head else ' without head'}"
    keys = {k: v for k, v in e.keys.items() if k != "group"}
    if own:
        rest = [t for t in toks[toks.index(arrow) + 1:] if t not in style.arrows]
        lines[e.line - 1] = " ".join(toks[:toks.index(arrow)] + ["->" if head else "--"] + rest[:1] + words + rest[1:])
        return [f"slide {n + 1:<3} arrow {e.src} -> {e.dst}  {before} -> {after}   line {e.line}"]
    new = []
    siblings = [x for x in sl.edges if x is not e and x.keys.get("group") == e.keys.get("group")]
    for x in [e] + siblings:
        bend = current_bend(sl, x, style)
        x_keys = {k: v for k, v in x.keys.items() if k != "group"}
        if "bend" not in x_keys and bend is not None:
            x_keys["bend"] = bend
        if x is e:
            new.append(edge_line(x, words, head, x_keys))
        elif x_keys != {k: v for k, v in x.keys.items() if k != "group"}:
            new.append(edge_line(x, x.style.split(), x.head, x_keys))
    last = max(no for no, text in sl.scene if text.strip())
    lines[last:last] = new
    return [f"slide {n + 1:<3} arrow {e.src} -> {e.dst}  {before} -> {after}   line {last + 1} (new)"]


def talk_stylesheet(src: pathlib.Path) -> pathlib.Path:
    """The stylesheet that pull adds to: the talk's own when its front matter names one, else the house style."""
    props, _ = parse_front_matter(src.read_text().splitlines())
    return src.parent / props["style"] if props.get("style") else HOUSE


def pull(src: pathlib.Path, *, dry_run: bool):
    """Copy the edits made in the deck after the last build into the talk."""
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
    deck_open = is_deck_open(out.key, command="pull")
    if is_key_unchanged(out):
        print(f"{deck} has no edits after the last build.")
        return
    if deck_open:
        export_deck(out.key, to=out.edited, command="pull")
    else:
        document = open_in_keynote(out.key)
        export = keynote_script("export.applescript", document, str(out.edited))
        if export.returncode != 0:
            sys.exit(f"Keynote could not export {out.key}: {export.stderr.strip()}")
    ask = input if sys.stdin.isatty() and not dry_run else None
    result = pull_edits(src.read_text(), src.parent, Presentation(str(out.baseline)), Presentation(str(out.edited)),
                        ask=ask, stylesheet=talk_stylesheet(src), dry_run=dry_run)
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
