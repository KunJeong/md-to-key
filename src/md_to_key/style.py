"""The stylesheet of a deck: colors, fonts, sizes, and the look of each scene kind and arrow style.

style.toml beside this file holds the house style. A talk can name a second stylesheet in its front matter, and
load reads that file on top of the house style.
"""
from __future__ import annotations

import copy
import dataclasses
import pathlib
import re
import tomllib
import types

HOUSE = pathlib.Path(__file__).resolve().parent / "style.toml"

# Tables whose entries a stylesheet may add to. The other tables hold fixed settings, which a stylesheet may change
# but not add to.
OPEN_TABLES = ("colors", "fonts", "kinds", "arrows")
ALIGNS = {"left": "l", "center": "ctr", "right": "r"}
DASHES = {"none": None, "dot": "sysDot", "dash": "dash"}
NAME = re.compile(r"[a-z][a-z0-9-]*\Z")
FLAGS = {"mono", "square", "top", "left", "bold"}  # scene flags, which no kind may be named after

# The look of a kind that sets no value and extends no kind.
KIND_DEFAULTS = {"fill": "none", "fill-alpha": 1.0, "line": "none", "line-width": 4, "line-dash": "none",
                 "radius": 0, "color": "ink", "face": "regular", "size": 0, "align": "center", "anchor": "middle",
                 "inset": 0, "mono": False, "rule": False, "math": False}
ARROW_DEFAULTS = {"color": "rule", "width": 6, "dash": "none", "head": True, "gap": 12}


class StyleError(Exception):
    """A stylesheet that md-to-key cannot read. The message names the file and the value to fix."""


@dataclasses.dataclass(frozen=True)
class Face:
    """One font file, with the family name and weight Keynote receives."""

    family: str
    bold: bool
    italic: bool
    file: str
    index: int


@dataclasses.dataclass(frozen=True)
class Kind:
    """The look of a scene object. Colors are hex values without '#', and None means no fill or no outline."""

    name: str
    fill: str | None
    fill_alpha: float
    line: str | None
    line_width: float
    line_dash: str | None  # a DrawingML preset dash, such as "sysDot"
    radius: float
    color: str
    face: str
    size: float  # 0 for the size of [text], or of [code] for mono text
    align: str  # "l", "ctr", or "r"
    anchor: str  # "top" or "middle"
    inset: float
    mono: bool
    rule: bool
    math: bool

    @property
    def has_shape(self) -> bool:
        return self.fill is not None or self.line is not None


@dataclasses.dataclass(frozen=True)
class ArrowStyle:
    color: str
    width: float
    dash: str | None
    head: bool
    gap: float


@dataclasses.dataclass(frozen=True)
class Style:
    """A loaded stylesheet. Each fixed table, such as `title`, is a namespace whose attribute names are the table's
    keys with '-' replaced by '_'. Every color is a hex value without '#'."""

    colors: dict[str, str]
    fonts: dict[str, Face]
    kinds: dict[str, Kind]
    arrows: dict[str, dict]  # the values each arrow style sets, with colors resolved
    slide: types.SimpleNamespace
    title: types.SimpleNamespace
    body: types.SimpleNamespace
    cover: types.SimpleNamespace
    footer: types.SimpleNamespace
    text: types.SimpleNamespace
    code: types.SimpleNamespace
    objects: types.SimpleNamespace
    lint: types.SimpleNamespace
    table: types.SimpleNamespace
    files: tuple[pathlib.Path, ...]  # the stylesheets read, the house style first

    def arrow(self, words: list[str]) -> ArrowStyle:
        """The look of an arrow with the style WORDS, each applied in order on top of the default style."""
        values = dict(self.arrows["default"])
        for w in words:
            values.update(self.arrows[w])
        return ArrowStyle(values["color"], float(values["width"]), DASHES[values["dash"]], bool(values["head"]),
                          float(values["gap"]))


def read(path: pathlib.Path) -> dict:
    try:
        return tomllib.loads(path.read_text())
    except FileNotFoundError:
        raise StyleError(f"stylesheet {path} does not exist") from None
    except tomllib.TOMLDecodeError as e:
        raise StyleError(f"{path}: {e}") from None


def merge(base: dict, extra: dict, path: pathlib.Path) -> dict:
    """BASE with the values of EXTRA, a stylesheet read from PATH, written over it."""
    merged = copy.deepcopy(base)
    for table, values in extra.items():
        if not isinstance(values, dict):
            raise StyleError(f"{path}: {table} = ... is outside a table. Put it under a [table] heading.")
        if table not in merged:
            raise StyleError(f"{path}: [{table}] is not a table of the stylesheet. "
                             f"The tables are {', '.join(sorted(merged))}.")
        for key, value in values.items():
            if table not in OPEN_TABLES and key not in merged[table]:
                raise StyleError(f"{path}: [{table}] has no setting {key!r}. "
                                 f"The settings are {', '.join(merged[table])}.")
            if table in OPEN_TABLES and isinstance(value, dict) and isinstance(merged[table].get(key), dict):
                merged[table][key] = {**merged[table][key], **value}
            else:
                merged[table][key] = value
    return merged


def is_color_key(key: str) -> bool:
    return key in {"color", "fill", "line", "background", "keyword", "name", "punctuation", "line-numbers",
                   "gutter-rule", "header-rule", "row-rule"} or key.endswith("-color")


def color_resolver(colors: dict[str, str], files: tuple[pathlib.Path, ...]):
    """A function from a color name or a hex value to a hex value without '#', or to None for "none"."""
    def resolve(value, where: str) -> str | None:
        if value == "none":
            return None
        if isinstance(value, str) and re.fullmatch(r"#[0-9A-Fa-f]{6}", value):
            return value[1:].upper()
        if isinstance(value, str) and value in colors:
            return resolve(colors[value], where)
        raise StyleError(f"{files[-1]}: {where} = {value!r} is neither a color in [colors] nor a value such as "
                         "\"#FF644E\".")
    return resolve


def resolve_kinds(raw: dict[str, dict], resolve, fonts: dict, path: pathlib.Path) -> dict[str, Kind]:
    """Kinds from the [kinds] table, each with the values of the kind it extends below its own."""
    done: dict[str, dict] = {}

    def values(name: str, stack: tuple = ()) -> dict:
        if name in done:
            return done[name]
        if name in stack:
            raise StyleError(f"{path}: kinds {' -> '.join(stack + (name,))} extend each other in a cycle.")
        own = raw[name]
        parent = own.get("extends")
        if parent is not None and parent not in raw:
            raise StyleError(f"{path}: [kinds.{name}] extends {parent!r}, which is not a kind.")
        base = values(parent, stack + (name,)) if parent else KIND_DEFAULTS
        unknown = set(own) - set(KIND_DEFAULTS) - {"extends"}
        if unknown:
            raise StyleError(f"{path}: [kinds.{name}] has no setting {sorted(unknown)[0]!r}. "
                             f"The settings are extends, {', '.join(KIND_DEFAULTS)}.")
        done[name] = {**base, **{k: v for k, v in own.items() if k != "extends"}}
        return done[name]

    kinds = {}
    for name in raw:
        if not NAME.match(name) or name in FLAGS:
            raise StyleError(f"{path}: [kinds.{name}] needs a lowercase name, of letters, digits, and '-', that is "
                             f"not a flag ({', '.join(sorted(FLAGS))}).")
        v = values(name)
        where = f"[kinds.{name}]"
        if v["face"] not in fonts:
            raise StyleError(f"{path}: {where} face = {v['face']!r} is not a face in [fonts].")
        if v["align"] not in ALIGNS or v["anchor"] not in ("top", "middle") or v["line-dash"] not in DASHES:
            raise StyleError(f"{path}: {where} needs align = left, center, or right, anchor = top or middle, and "
                             "line-dash = none, dot, or dash.")
        kinds[name] = Kind(name, resolve(v["fill"], f"{where} fill"), float(v["fill-alpha"]),
                           resolve(v["line"], f"{where} line"), float(v["line-width"]), DASHES[v["line-dash"]],
                           float(v["radius"]), resolve(v["color"], f"{where} color"), v["face"], float(v["size"]),
                           ALIGNS[v["align"]], v["anchor"], float(v["inset"]), bool(v["mono"]), bool(v["rule"]),
                           bool(v["math"]))
    return kinds


def load(extra: pathlib.Path | None = None) -> Style:
    """The house style, with the stylesheet at EXTRA read on top of it when EXTRA is given."""
    data = read(HOUSE)
    files = (HOUSE,)
    if extra is not None:
        data = merge(data, read(extra), extra)
        files += (extra,)
    resolve = color_resolver(data["colors"], files)
    for name in data["colors"]:
        resolve(name, f"[colors] {name}")
    fonts = {}
    for name, f in data["fonts"].items():
        if "family" not in f or "file" not in f:
            raise StyleError(f"{files[-1]}: [fonts.{name}] needs family and file.")
        fonts[name] = Face(f["family"], bool(f.get("bold")), bool(f.get("italic")),
                           str(pathlib.Path(f["file"]).expanduser()), int(f.get("index", 0)))
    kinds = resolve_kinds(data["kinds"], resolve, fonts, files[-1])
    arrows = {}
    for name, values in data["arrows"].items():
        unknown = set(values) - set(ARROW_DEFAULTS)
        if unknown:
            raise StyleError(f"{files[-1]}: [arrows.{name}] has no setting {sorted(unknown)[0]!r}. "
                             f"The settings are {', '.join(ARROW_DEFAULTS)}.")
        arrows[name] = {k: resolve(v, f"[arrows.{name}] {k}") if k == "color" else v for k, v in values.items()}
    arrows["default"] = {**ARROW_DEFAULTS, "color": resolve(ARROW_DEFAULTS["color"], "[arrows.default] color"),
                         **arrows.get("default", {})}

    def table(name: str) -> types.SimpleNamespace:
        values = {k: resolve(v, f"[{name}] {k}") if is_color_key(k) else v for k, v in data[name].items()}
        return types.SimpleNamespace(**{k.replace("-", "_"): v for k, v in values.items()})

    style = Style(colors={n: resolve(n, n) for n in data["colors"]}, fonts=fonts, kinds=kinds, arrows=arrows,
                  slide=table("slide"), title=table("title"), body=table("body"), cover=table("cover"),
                  footer=table("footer"), text=table("text"), code=table("code"),
                  objects=table("objects"), lint=table("lint"), table=table("table"), files=files)
    if style.table.highlight not in kinds:
        raise StyleError(f"{files[-1]}: [table] highlight = {style.table.highlight!r} is not a kind.")
    return style
