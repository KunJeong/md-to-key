"""LaTeX math to Office Math, the equation format that Keynote reads from a PowerPoint file as a native equation.

`omml` returns the equation as an `m:oMath` element, and `measure` estimates its size for layout. The parser covers
the math of slides: symbols, scripts, fractions, roots, big operators, delimiters, accents, fonts, text, matrices,
cases, aligned rows, and inference rules written with mathpartir's \\inferrule.
"""
from __future__ import annotations

import dataclasses
import re

from lxml import etree
from PIL import ImageFont

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"


class LatexError(Exception):
    """LaTeX that the parser cannot read. The message names the problem."""


GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε", "zeta": "ζ",
    "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν",
    "xi": "ξ", "pi": "π", "varpi": "ϖ", "rho": "ρ", "varrho": "ϱ", "sigma": "σ", "varsigma": "ς", "tau": "τ",
    "upsilon": "υ", "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
}
UPRIGHT_GREEK = {
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ", "Upsilon": "Υ",
    "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
}
RELATIONS = {
    "leq": "≤", "le": "≤", "geq": "≥", "ge": "≥", "neq": "≠", "ne": "≠", "equiv": "≡", "approx": "≈", "sim": "∼",
    "simeq": "≃", "cong": "≅", "propto": "∝", "ll": "≪", "gg": "≫", "prec": "≺", "succ": "≻", "preceq": "⪯",
    "succeq": "⪰", "in": "∈", "notin": "∉", "ni": "∋", "subset": "⊂", "supset": "⊃", "subseteq": "⊆",
    "supseteq": "⊇", "subsetneq": "⊊", "supsetneq": "⊋", "sqsubseteq": "⊑", "sqsupseteq": "⊒", "sqsubset": "⊏",
    "sqsupset": "⊐", "vdash": "⊢", "dashv": "⊣", "models": "⊨", "Vdash": "⊩", "vDash": "⊨", "nvdash": "⊬",
    "mid": "∣", "nmid": "∤", "parallel": "∥", "perp": "⊥", "to": "→", "rightarrow": "→", "leftarrow": "←",
    "gets": "←", "leftrightarrow": "↔", "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔",
    "implies": "⟹", "impliedby": "⟸", "iff": "⟺", "mapsto": "↦", "longmapsto": "⟼", "longrightarrow": "⟶",
    "longleftarrow": "⟵", "longleftrightarrow": "⟷", "Longrightarrow": "⟹", "Longleftarrow": "⟸",
    "Longleftrightarrow": "⟺", "hookrightarrow": "↪", "hookleftarrow": "↩", "rightharpoonup": "⇀",
    "leftharpoonup": "↼", "uparrow": "↑", "downarrow": "↓", "Uparrow": "⇑", "Downarrow": "⇓", "updownarrow": "↕",
    "Updownarrow": "⇕", "nearrow": "↗", "searrow": "↘", "swarrow": "↙", "nwarrow": "↖", "rightsquigarrow": "⇝",
    "leadsto": "⇝", "twoheadrightarrow": "↠", "rightrightarrows": "⇉", "coloneqq": "≔", "triangleq": "≜",
    "doteq": "≐", "asymp": "≍", "bowtie": "⋈", "lessdot": "⋖", "lesssim": "≲", "gtrsim": "≳", "colon": ":",
}
OPERATORS = {
    "pm": "±", "mp": "∓", "times": "×", "div": "÷", "cdot": "⋅", "ast": "∗", "star": "⋆", "circ": "∘",
    "bullet": "∙", "oplus": "⊕", "ominus": "⊖", "otimes": "⊗", "odot": "⊙", "oslash": "⊘", "cup": "∪",
    "cap": "∩", "sqcup": "⊔", "sqcap": "⊓", "uplus": "⊎", "wedge": "∧", "land": "∧", "vee": "∨", "lor": "∨",
    "setminus": "∖", "wr": "≀", "diamond": "⋄", "triangleleft": "◁", "triangleright": "▷", "lhd": "⊲",
    "rhd": "⊳", "amalg": "⨿", "dagger": "†", "ddagger": "‡", "cdotp": "⋅", "ltimes": "⋉", "rtimes": "⋊",
}
SYMBOLS = {
    "infty": "∞", "partial": "∂", "nabla": "∇", "forall": "∀", "exists": "∃", "nexists": "∄", "neg": "¬",
    "lnot": "¬", "emptyset": "∅", "varnothing": "∅", "aleph": "ℵ", "ell": "ℓ", "hbar": "ℏ", "Re": "ℜ",
    "Im": "ℑ", "wp": "℘", "top": "⊤", "bot": "⊥", "angle": "∠", "triangle": "△", "square": "□", "Box": "□",
    "Diamond": "◇", "checkmark": "✓", "prime": "′", "backslash": "\\", "ldots": "…", "cdots": "⋯",
    "vdots": "⋮", "ddots": "⋱", "dots": "…", "dotsc": "…", "dotsb": "⋯", "langle": "⟨", "rangle": "⟩",
    "lceil": "⌈", "rceil": "⌉", "lfloor": "⌊", "rfloor": "⌋", "llbracket": "⟦", "rrbracket": "⟧",
    "lbrace": "{", "rbrace": "}", "vert": "|", "Vert": "‖", "lvert": "|", "rvert": "|", "lVert": "‖",
    "rVert": "‖", "|": "‖", "{": "{", "}": "}", "#": "#", "%": "%", "&": "&", "$": "$", "_": "_",
    "sharp": "♯", "flat": "♭", "natural": "♮", "clubsuit": "♣", "diamondsuit": "♢", "heartsuit": "♡",
    "spadesuit": "♠", "imath": "ı", "jmath": "ȷ", "degree": "°", "lightning": "↯", "blacksquare": "■",
    "qed": "∎", "therefore": "∴", "because": "∵", "S": "§", "P": "¶", "copyright": "©",
}
NARY = {
    "sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫", "iint": "∬", "iiint": "∭", "oint": "∮", "bigcup": "⋃",
    "bigcap": "⋂", "bigvee": "⋁", "bigwedge": "⋀", "bigoplus": "⨁", "bigotimes": "⨂", "bigodot": "⨀",
    "bigsqcup": "⨆", "biguplus": "⨄",
}
INTEGRALS = {"int", "iint", "iiint", "oint"}
FUNCTIONS = {
    "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "coth", "log",
    "ln", "lg", "exp", "det", "dim", "ker", "hom", "deg", "arg", "gcd", "lcm", "Pr", "mod",
}
LIMIT_FUNCTIONS = {"lim", "limsup", "liminf", "max", "min", "sup", "inf", "argmax", "argmin"}
ACCENTS = {
    "hat": "\u0302", "widehat": "\u0302", "tilde": "\u0303", "widetilde": "\u0303", "bar": "\u0305",
    "vec": "\u20d7", "dot": "\u0307", "ddot": "\u0308", "check": "\u030c", "breve": "\u0306", "acute": "\u0301",
    "grave": "\u0300", "mathring": "\u030a", "overrightarrow": "\u20d7", "overleftarrow": "\u20d6",
}
FONT_COMMANDS = {  # command -> (m:sty, m:scr)
    "mathbf": ("b", None), "mathrm": ("p", None), "mathit": ("i", None), "mathsf": ("p", "sans-serif"),
    "mathtt": ("p", "monospace"), "mathcal": ("p", "script"), "mathscr": ("p", "script"),
    "mathfrak": ("p", "fraktur"), "mathbb": ("p", "double-struck"), "boldsymbol": ("bi", None), "bm": ("bi", None),
    "operatorname": ("p", None), "mathop": ("p", None), "mathrel": (None, None), "mathbin": (None, None),
    "mathord": (None, None),
}
TEXT_COMMANDS = {"text": "p", "textrm": "p", "mbox": "p", "textnormal": "p", "textsf": "p", "texttt": "p",
                 "textbf": "b", "textit": "i", "emph": "i", "textup": "p"}
SPACES = {",": "\u2009", ":": "\u205f", ">": "\u205f", ";": "\u2004", " ": " ", "quad": "\u2003",
          "qquad": "\u2003\u2003", "enspace": "\u2002", "thinspace": "\u2009", "!": "", "negthinspace": "",
          "medspace": "\u205f", "thickspace": "\u2004", "space": " ", "nobreakspace": "\u00a0"}
IGNORED = {"displaystyle", "textstyle", "scriptstyle", "scriptscriptstyle", "big", "Big", "bigg", "Bigg", "bigl",
           "bigr", "Bigl", "Bigr", "biggl", "biggr", "Biggl", "Biggr", "bigm", "Bigm", "left", "right", "nonumber",
           "notag", "limits", "nolimits", "middle", "allowbreak", "relax", "strut", "mathstrut", "label", "tag"}
DELIMITERS = {"(": "(", ")": ")", "[": "[", "]": "]", "\\{": "{", "\\}": "}", "|": "|", "\\|": "‖", ".": "",
              "\\langle": "⟨", "\\rangle": "⟩", "\\lfloor": "⌊", "\\rfloor": "⌋", "\\lceil": "⌈", "\\rceil": "⌉",
              "\\vert": "|", "\\Vert": "‖", "\\lvert": "|", "\\rvert": "|", "\\lVert": "‖", "\\rVert": "‖",
              "\\llbracket": "⟦", "\\rrbracket": "⟧", "/": "/", "\\backslash": "\\", "<": "⟨", ">": "⟩",
              "\\lbrace": "{", "\\rbrace": "}", "\\uparrow": "↑", "\\downarrow": "↓", "\\Downarrow": "⇓"}
MATRICES = {"matrix": ("", ""), "pmatrix": ("(", ")"), "bmatrix": ("[", "]"), "Bmatrix": ("{", "}"),
            "vmatrix": ("|", "|"), "Vmatrix": ("‖", "‖"), "smallmatrix": ("", ""), "array": ("", ""),
            "cases": ("{", ""), "rcases": ("", "}"), "dcases": ("{", "")}
ROW_ENVIRONMENTS = {"aligned", "align", "align*", "gathered", "gather", "gather*", "split", "eqnarray",
                    "eqnarray*", "alignat", "alignat*", "multline", "multline*", "equation", "equation*"}
NEGATED = {"=": "≠", "∈": "∉", "⊂": "⊄", "⊃": "⊅", "⊆": "⊈", "⊇": "⊉", "≡": "≢", "∼": "≁", "<": "≮", ">": "≯",
           "≤": "≰", "≥": "≱", "⊢": "⊬", "⊨": "⊭", "∃": "∄", "∣": "∤", "≈": "≉", "≅": "≇"}
RELATION_CHARS = set("=<>") | set(RELATIONS.values()) | set(NEGATED.values())

# ---------------------------------------------------------------- syntax tree


@dataclasses.dataclass
class Sym:
    text: str
    sty: str | None = None  # "p" upright, "b" bold, "i" italic, "bi" bold italic, None for math's default
    scr: str | None = None  # script, double-struck, and the other letter styles of OMML
    color: str | None = None
    prose: bool = False  # text, such as \text{...}, that keeps its hyphens and spaces as written


@dataclasses.dataclass
class Row:
    items: list


@dataclasses.dataclass
class Frac:
    num: Row
    den: Row
    bar: bool = True


@dataclasses.dataclass
class Script:
    base: Row
    sub: Row | None = None
    sup: Row | None = None


@dataclasses.dataclass
class Rad:
    body: Row
    degree: Row | None = None


@dataclasses.dataclass
class Nary:
    char: str
    sub: Row | None = None
    sup: Row | None = None
    body: Row = dataclasses.field(default_factory=lambda: Row([]))
    under: bool = True  # limits under and over the symbol, rather than beside it


@dataclasses.dataclass
class Delim:
    open: str
    close: str
    body: Row


@dataclasses.dataclass
class Accent:
    char: str
    body: Row


@dataclasses.dataclass
class Bar:
    body: Row
    top: bool = True


@dataclasses.dataclass
class Brace:
    body: Row
    label: Row | None
    top: bool


@dataclasses.dataclass
class Limit:
    body: Row
    limit: Row
    upper: bool = False


@dataclasses.dataclass
class Boxed:
    body: Row


@dataclasses.dataclass
class Matrix:
    rows: list[list[Row]]
    align: str = "center"  # alignment of the cells in each column


@dataclasses.dataclass
class Lines:
    """Rows stacked one above another, as in an aligned environment."""

    rows: list[Row]


@dataclasses.dataclass
class Rule:
    """An inference rule: the premises above a line, the conclusion below it, and the rule's name right of the line."""

    premises: Row
    conclusion: Row
    label: str | None = None


# ---------------------------------------------------------------- parsing

TOKEN = re.compile(r"\\([A-Za-z]+)\*?|\\(.)|([{}^_&'])|(\s+)|(.)", re.S)


def tokenize(src: str) -> list[tuple[str, str, int]]:
    """Tokens of SRC as (kind, value, offset): ("cmd", name), ("sym", char), or ("{", "{") and the like for the
    characters { } ^ _ & '. Whitespace is dropped, and a line break `\\` is ("cmd", "\\")."""
    out = []
    for t in TOKEN.finditer(src):
        name, escaped, special, space, char = t.groups()
        if name:
            out.append(("cmd", name, t.start()))
        elif escaped is not None:
            out.append(("cmd", escaped, t.start()))
        elif special:
            out.append((special, special, t.start()))
        elif char:
            out.append(("sym", char, t.start()))
    return out


LINE_BREAK = ("cmd", "\\")


class Parser:
    def __init__(self, src: str, colors=None):
        self.src = src
        self.tokens = tokenize(src)
        self.pos = 0
        self.colors = colors or (lambda name: None)
        self.warnings: list[str] = []

    def peek(self) -> tuple[str | None, str | None]:
        return self.tokens[self.pos][:2] if self.pos < len(self.tokens) else (None, None)

    def take(self) -> tuple[str | None, str | None]:
        tok = self.peek()
        self.pos += 1
        return tok

    def expect(self, kind: str):
        tok = self.take()
        if tok[0] != kind:
            raise LatexError(f"expected {kind!r} in ${self.src}$")
        return tok

    def group(self) -> Row:
        """A braced group, or else the next single token, as an argument of a command."""
        if self.peek()[0] == "{":
            self.take()
            row = self.row(stop={"}"})
            self.expect("}")
            return row
        if self.peek()[0] is None:
            raise LatexError(f"a command needs an argument in ${self.src}$")
        return Row(self.atom(scripts=False))

    def source_group(self) -> str:
        """The source text of the next braced group, as written, for arguments such as \\text{...} and color names.
        A single token stands for a group of its own."""
        if self.peek()[0] != "{":
            return self.take()[1] or ""
        begin = self.tokens[self.pos][2] + 1
        depth = 0
        while True:
            kind, _ = self.take()
            if kind is None:
                raise LatexError(f"unclosed {{ in ${self.src}$")
            depth += {"{": 1, "}": -1}.get(kind, 0)
            if depth == 0:
                return self.src[begin:self.tokens[self.pos - 1][2]]

    def optional(self) -> Row | None:
        """An optional argument in brackets, as in \\sqrt[3]{x}."""
        if self.peek() != ("sym", "["):
            return None
        self.take()
        row = self.row(stop={("sym", "]")})
        self.take()
        return row

    def row(self, stop=frozenset()) -> Row:
        """Items up to a token in STOP, the end of the source, or a \\right or \\end. Outside an environment, a cell
        separator & is dropped."""
        items: list = []
        while True:
            tok = self.peek()
            if tok[0] is None or tok[0] in stop or tok in stop or tok in (("cmd", "right"), ("cmd", "end")):
                break
            if tok[0] == "&":
                self.take()
                continue
            items += self.atom()
        return Row(attach_operands(items))

    def scripts(self, base: list) -> list:
        """BASE with the subscript, superscript, and primes that follow it."""
        sub = sup = None
        primes = ""
        while self.peek()[0] in ("^", "_", "'"):
            kind, _ = self.take()
            if kind == "'":
                primes += "′"
            elif kind == "^":
                sup = self.group()
            else:
                sub = self.group()
        suffix = [Sym(primes)] if primes else []
        if sub is None and sup is None:
            return base + suffix
        if len(base) == 1 and isinstance(base[0], Nary):
            base[0].sub, base[0].sup = sub, sup
            return base + suffix
        if len(base) == 1 and isinstance(base[0], Limit) and sub is not None and sup is None:
            base[0].limit = sub
            return base + suffix
        if len(base) == 1 and isinstance(base[0], Brace) and base[0].label is None:
            base[0].label = sup if base[0].top else sub
            return base + suffix
        return [Script(Row(base + suffix), sub, sup)]

    def atom(self, scripts: bool = True) -> list:
        kind, value = self.take()
        if kind == "{":
            row = self.row(stop={"}"})
            self.expect("}")
            base = [Row(row.items)] if len(row.items) != 1 else row.items
        elif kind == "sym":
            base = [Sym(value)]
        elif kind == "'":
            base = [Sym("′")]
        elif kind in ("^", "_"):
            self.pos -= 1
            base = [Sym("")]
        elif kind == "}":
            raise LatexError(f"unmatched }} in ${self.src}$")
        else:
            base = self.command(value)
        return self.scripts(base) if scripts else base

    def command(self, name: str) -> list:
        if name in GREEK:
            return [Sym(GREEK[name])]
        if name in UPRIGHT_GREEK:
            return [Sym(UPRIGHT_GREEK[name], "p")]
        for table in (RELATIONS, OPERATORS, SYMBOLS):
            if name in table:
                return [Sym(table[name])]
        if name in SPACES:
            return [Sym(SPACES[name], "p")] if SPACES[name] else []
        if name == "and":  # separates the premises of \inferrule
            return [Sym("\u2003\u2003", "p")]
        if name in NARY:
            node = Nary(NARY[name], under=name not in INTEGRALS)
            if self.peek() in (("cmd", "limits"), ("cmd", "nolimits")):
                node.under = self.take()[1] == "limits"
            return [node]
        if name in FUNCTIONS:
            return [Sym(name, "p")]
        if name in LIMIT_FUNCTIONS:
            label = {"limsup": "lim sup", "liminf": "lim inf", "argmax": "arg max", "argmin": "arg min"}.get(name, name)
            return [Limit(Row([Sym(label, "p")]), Row([]))]
        if name in ("frac", "dfrac", "tfrac", "cfrac"):
            return [Frac(self.group(), self.group())]
        if name in ("binom", "dbinom", "tbinom"):
            return [Delim("(", ")", Row([Frac(self.group(), self.group(), bar=False)]))]
        if name == "sqrt":
            degree = self.optional()
            return [Rad(self.group(), degree)]
        if name in ACCENTS:
            return [Accent(ACCENTS[name], self.group())]
        if name in ("overline", "underline"):
            return [Bar(self.group(), top=name == "overline")]
        if name in ("overbrace", "underbrace"):
            return [Brace(self.group(), None, top=name == "overbrace")]
        if name in ("overset", "stackrel"):
            above = self.group()
            return [Limit(self.group(), above, upper=True)]
        if name == "underset":
            below = self.group()
            return [Limit(self.group(), below)]
        if name in FONT_COMMANDS:
            sty, scr = FONT_COMMANDS[name]
            styled = restyle(self.group().items, sty, scr)
            if name in ("operatorname", "mathop") and self.peek()[0] == "_":
                return [Limit(Row(styled), Row([]))]
            return styled
        if name in TEXT_COMMANDS:
            text = re.sub(r"\\([{}$%&#_ ])", r"\1", self.source_group())
            return [Sym(text, TEXT_COMMANDS[name], prose=True)]
        if name in ("textcolor", "color"):
            name_ = self.source_group().strip()
            color = self.colors(name_)
            if color is None:
                self.warnings.append(f"\\{name}{{{name_}}} names an unknown color")
            if name == "color":  # colors the rest of the group
                return recolor(self.row(stop={"}"}).items, color)
            return recolor(self.group().items, color)
        if name == "left":
            return [self.delimited()]
        if name == "begin":
            return [self.environment(self.source_group().strip())]
        if name in ("inferrule", "infer"):
            return [self.inference(name)]
        if name == "not":
            nxt = self.atom(scripts=False)
            if len(nxt) == 1 and isinstance(nxt[0], Sym) and nxt[0].text in NEGATED:
                return [Sym(NEGATED[nxt[0].text])]
            return [Sym((nxt[0].text if nxt and isinstance(nxt[0], Sym) else "") + "\u0338")]
        if name in ("hspace", "hspace*", "kern", "mkern", "hskip"):
            self.source_group()
            return [Sym("\u2003", "p")]
        if name in ("vspace", "vspace*"):
            self.source_group()
            return []
        if name in ("phantom", "hphantom"):
            return [Sym("\u2003" * max(1, len(self.source_group()) // 2), "p")]
        if name in ("boxed", "fbox"):
            return [Boxed(self.group())]
        if name == "pmod":
            return [Delim("(", ")", Row([Sym("mod", "p"), Sym("\u2009", "p")] + self.group().items))]
        if name == "bmod":
            return [Sym("mod", "p")]
        if name in IGNORED:
            if name in ("label", "tag"):
                self.source_group()
            return []
        if name == "\\":
            return []
        self.warnings.append(f"unknown LaTeX command \\{name}")
        return [Sym("\\" + name, "p")]

    def delimiter(self) -> str:
        kind, value = self.take()
        key = ("\\" + value) if kind == "cmd" else value
        if key not in DELIMITERS:
            raise LatexError(f"\\left or \\right needs a delimiter, not {key!r}, in ${self.src}$")
        return DELIMITERS[key]

    def delimited(self) -> Delim:
        """\\left( ... \\right) after \\left."""
        opening = self.delimiter()
        body = self.row(stop={("cmd", "right")})
        if self.take() != ("cmd", "right"):
            raise LatexError(f"\\left without \\right in ${self.src}$")
        return Delim(opening, self.delimiter(), body)

    def cells(self, end: str) -> list[list[Row]]:
        """Rows of cells up to \\end{END}."""
        rows: list[list[Row]] = [[]]
        while True:
            row = self.row(stop={"&", LINE_BREAK})
            rows[-1].append(row)
            kind, value = self.take()
            if kind == "&":
                continue
            if (kind, value) == LINE_BREAK:
                rows.append([])
                continue
            if (kind, value) == ("cmd", "end"):
                self.source_group()
                break
            raise LatexError(f"\\begin{{{end}}} without \\end{{{end}}} in ${self.src}$")
        return [r for r in rows if any(c.items for c in r)]

    def environment(self, name: str):
        if name in ("array", "alignat", "alignat*"):
            self.source_group()  # column specification
        rows = self.cells(name)
        if name in MATRICES:
            opening, closing = MATRICES[name]
            matrix = Matrix(rows, "left" if "cases" in name else "center")
            return Delim(opening, closing, Row([matrix])) if opening or closing else matrix
        if name in ROW_ENVIRONMENTS:
            return Lines([Row([item for cell in r for item in cell.items]) for r in rows])
        self.warnings.append(f"unknown LaTeX environment {name}")
        return Matrix(rows)

    def inference(self, name: str) -> Rule:
        """mathpartir's \\inferrule[label]{premises}{conclusion}, and proof.sty's \\infer[label]{conclusion}{premises}.
        A label written as an option, as in \\inferrule*[right=label], names the rule too."""
        label = None
        if self.peek() == ("sym", "["):
            begin = self.tokens[self.pos][2] + 1
            while self.peek()[0] is not None and self.peek() != ("sym", "]"):
                self.take()
            label = self.src[begin:self.tokens[self.pos][2]] if self.pos < len(self.tokens) else None
            self.take()
        first, second = self.group(), self.group()
        premises, conclusion = (second, first) if name == "infer" else (first, second)
        if label:
            label = re.sub(r"^\s*(right|left|lab)\s*=", "", label, flags=re.I).strip()
        return Rule(premises, conclusion, label or None)


def restyle(items: list, sty: str | None, scr: str | None) -> list:
    out = []
    for item in items:
        if isinstance(item, Sym):
            out.append(dataclasses.replace(item, sty=sty or item.sty, scr=scr or item.scr))
        elif isinstance(item, Row):
            out.append(Row(restyle(item.items, sty, scr)))
        elif isinstance(item, Script):
            out.append(dataclasses.replace(item, base=Row(restyle(item.base.items, sty, scr))))
        else:
            out.append(item)
    return out


def recolor(items: list, color: str | None) -> list:
    if color is None:
        return items
    out = []
    for item in items:
        if isinstance(item, Sym):
            out.append(dataclasses.replace(item, color=item.color or color))
        else:
            for f in dataclasses.fields(item):
                value = getattr(item, f.name)
                if isinstance(value, Row):
                    setattr(item, f.name, Row(recolor(value.items, color)))
            out.append(item)
    return out


def is_relation(item) -> bool:
    return isinstance(item, Sym) and item.text in RELATION_CHARS


def attach_operands(items: list) -> list:
    """ITEMS with each big operator, such as \\sum, taking the items after it up to the next relation as its
    operand, and each limit, such as \\lim, taking the next item."""
    out: list = []
    k = 0
    while k < len(items):
        item = items[k]
        if isinstance(item, Nary) and not item.body.items:
            j = k + 1
            while j < len(items) and not is_relation(items[j]):
                j += 1
            item.body = Row(attach_operands(items[k + 1:j]))
            out.append(item)
            k = j
            continue
        out.append(item)
        k += 1
    return out


def parse(src: str, colors=None) -> tuple[Row, list[str]]:
    """The syntax tree of the LaTeX math SRC and the warnings about commands the parser does not know. A line break
    \\\\ outside an environment stacks the lines. COLORS maps a color name of \\textcolor to a hex value, or to None
    for an unknown name."""
    parser = Parser(src, colors)
    lines = [parser.row(stop={LINE_BREAK})]
    while parser.peek() == LINE_BREAK:
        parser.take()
        lines.append(parser.row(stop={LINE_BREAK}))
    if parser.pos < len(parser.tokens):
        raise LatexError(f"unexpected {parser.peek()[1]!r} in ${src}$")
    lines = [line for line in lines if line.items]
    return (Row([Lines(lines)]) if len(lines) > 1 else lines[0] if lines else Row([])), parser.warnings


# ---------------------------------------------------------------- Office Math


def m(tag: str, parent=None, **attrs):
    el = etree.Element(f"{{{M}}}{tag}", nsmap={"m": M}) if parent is None else etree.SubElement(parent, f"{{{M}}}{tag}")
    for k, v in attrs.items():
        el.set(f"{{{M}}}{k}", v)
    return el


XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
# Keynote stretches these symbols to the height of their row, as MathML does with an operator that it may stretch.
# A symbol that is the only content of a table cell keeps its size, as it does in LaTeX. A bar such as | is left
# alone, because a bar alone in a cell gets the space of an infix operator around it.
STRETCHY = set("()[]{}⟨⟩⟦⟧⌈⌉⌊⌋↑↓↕⇑⇓⇕")
LABEL_GAP = "\u2002"  # between an inference rule's line and its name


class Writer:
    """Writes a syntax tree as Office Math with every character at SIZE points in COLOR, and the names of inference
    rules in LABEL_COLOR."""

    def __init__(self, size: float, color: str, label_color: str | None = None):
        self.size, self.color, self.label_color = size, color, label_color or color

    def run_props(self, parent, color: str | None = None):
        rpr = etree.SubElement(parent, f"{{{A}}}rPr", nsmap={"a": A})
        rpr.set("sz", str(int(self.size * 100)))
        fill = etree.SubElement(rpr, f"{{{A}}}solidFill")
        etree.SubElement(fill, f"{{{A}}}srgbClr").set("val", color or self.color)
        return rpr

    def props(self, parent, tag: str, **children):
        """The properties element TAG of a structure, with its child settings and the size and color of the
        characters the structure draws, such as a fraction bar."""
        pr = m(tag, parent)
        for name, value in children.items():
            if value is not None:
                m(name.replace("_", ""), pr, val=value)
        self.run_props(m("ctrlPr", pr))
        return pr

    def row(self, row: Row, parent):
        for item in merge_styled(row.items):
            self.item(item, parent)

    def arg(self, tag: str, row: Row | None, parent):
        self.row(row or Row([]), m(tag, parent))

    def table(self, parent, rows: int) -> list:
        """A table of one column of ROWS centered cells, and the element of each cell."""
        mat = m("m", parent)
        pr = m("mPr", mat)
        mc = m("mcPr", m("mc", m("mcs", pr)))
        m("count", mc, val="1")
        m("mcJc", mc, val="center")
        self.run_props(m("ctrlPr", pr))
        return [m("e", m("mr", mat)) for _ in range(rows)]

    def rule(self, item: Rule, parent):
        # Keynote sets a fraction inside another in a smaller size, so a rule is a table rather than a fraction: the
        # premises above the conclusion with a line over it. A copy of the premises with no height makes the line as
        # wide as the wider of the two. Keynote centers a table on the row around it, so a rule among the premises
        # of another rule is centered on the other premises.
        above, below = self.table(parent, 2)
        self.row(item.premises, above)
        line = m("bar", below)
        self.props(line, "barPr", pos="top")
        hidden, conclusion = self.table(m("e", line), 2)
        phantom = m("phant", hidden)
        self.props(phantom, "phantPr", zeroAsc="1", zeroDesc="1")
        self.row(item.premises, m("e", phantom))
        self.row(item.conclusion, conclusion)
        if item.label:
            r = m("r", parent)
            m("nor", m("rPr", r))  # normal text, which Keynote sets in its sans-serif face
            self.run_props(r, self.label_color)
            t = m("t", r)
            t.text = LABEL_GAP + item.label.replace("-", "\u2010")
            t.set(XML_SPACE, "preserve")

    def item(self, item, parent):
        if isinstance(item, Sym):
            if not item.text:
                return
            if item.text in STRETCHY and not item.prose:
                cells = m("eqArr", parent)
                self.props(cells, "eqArrPr")
                parent = m("e", cells)
            r = m("r", parent)
            if item.sty or item.scr:
                rpr = m("rPr", r)
                if item.scr:
                    m("scr", rpr, val=item.scr)
                if item.sty:
                    m("sty", rpr, val=item.sty)
            self.run_props(r, item.color)
            t = m("t", r)
            # Keynote sets an ASCII hyphen in an equation as a minus sign with space around it.
            t.text = item.text.replace("-", "\u2010") if item.prose else item.text
            if item.text != item.text.strip():
                t.set(XML_SPACE, "preserve")
        elif isinstance(item, Row):
            self.row(item, parent)
        elif isinstance(item, Frac):
            f = m("f", parent)
            self.props(f, "fPr", type=None if item.bar else "noBar")
            self.arg("num", item.num, f)
            self.arg("den", item.den, f)
        elif isinstance(item, Script):
            tag = "sSubSup" if item.sub and item.sup else "sSub" if item.sub else "sSup"
            s = m(tag, parent)
            self.props(s, tag + "Pr")
            self.arg("e", item.base, s)
            if item.sub:
                self.arg("sub", item.sub, s)
            if item.sup:
                self.arg("sup", item.sup, s)
        elif isinstance(item, Rad):
            r = m("rad", parent)
            self.props(r, "radPr", degHide=None if item.degree else "1")
            self.arg("deg", item.degree, r)
            self.arg("e", item.body, r)
        elif isinstance(item, Nary):
            n = m("nary", parent)
            self.props(n, "naryPr", chr=item.char, limLoc="undOvr" if item.under else "subSup",
                       subHide=None if item.sub else "1", supHide=None if item.sup else "1")
            self.arg("sub", item.sub, n)
            self.arg("sup", item.sup, n)
            self.arg("e", item.body, n)
        elif isinstance(item, Delim):
            d = m("d", parent)
            self.props(d, "dPr", begChr=item.open, endChr=item.close)
            self.arg("e", item.body, d)
        elif isinstance(item, Accent):
            a = m("acc", parent)
            self.props(a, "accPr", chr=item.char)
            self.arg("e", item.body, a)
        elif isinstance(item, Bar):
            b = m("bar", parent)
            self.props(b, "barPr", pos="top" if item.top else "bot")
            self.arg("e", item.body, b)
        elif isinstance(item, Brace):
            g = m("groupChr")
            self.props(g, "groupChrPr", chr="⏞" if item.top else "⏟", pos="top" if item.top else "bot",
                       vertJc="bot" if item.top else "top")
            self.arg("e", item.body, g)
            if item.label is None:
                parent.append(g)
            else:
                tag = "limUpp" if item.top else "limLow"
                lim = m(tag, parent)
                self.props(lim, tag + "Pr")
                m("e", lim).append(g)
                self.arg("lim", item.label, lim)
        elif isinstance(item, Limit):
            if not item.limit.items:
                self.row(item.body, parent)
                return
            tag = "limUpp" if item.upper else "limLow"
            lim = m(tag, parent)
            self.props(lim, tag + "Pr")
            self.arg("e", item.body, lim)
            self.arg("lim", item.limit, lim)
        elif isinstance(item, Matrix):
            mat = m("m", parent)
            pr = m("mPr", mat)
            mcs = m("mcs", pr)
            mc = m("mcPr", m("mc", mcs))
            m("count", mc, val=str(max((len(r) for r in item.rows), default=1)))
            m("mcJc", mc, val=item.align)
            self.run_props(m("ctrlPr", pr))
            width = max((len(r) for r in item.rows), default=1)
            for cells in item.rows:
                mr = m("mr", mat)
                for k in range(width):
                    self.arg("e", cells[k] if k < len(cells) else Row([]), mr)
        elif isinstance(item, Boxed):
            box = m("borderBox", parent)
            self.props(box, "borderBoxPr")
            self.arg("e", item.body, box)
        elif isinstance(item, Lines):
            arr = m("eqArr", parent)
            self.props(arr, "eqArrPr")
            for row in item.rows:
                self.arg("e", row, arr)
        elif isinstance(item, Rule):
            self.rule(item, parent)
        else:
            raise TypeError(item)


def merge_styled(items: list) -> list:
    """ITEMS with consecutive styled characters, such as the letters of \\mathrm{dom}, joined into one symbol, so that
    Office Math sets them as one word."""
    out: list = []
    for item in items:
        prev = out[-1] if out else None
        if (isinstance(item, Sym) and isinstance(prev, Sym) and (item.sty or item.scr) and not item.prose
                and not prev.prose and (item.sty, item.scr, item.color) == (prev.sty, prev.scr, prev.color)):
            out[-1] = dataclasses.replace(prev, text=prev.text + item.text)
        else:
            out.append(item)
    return out


def omml(src: str, size: float, color: str, colors=None, label_color: str | None = None
         ) -> tuple[etree._Element, list[str]]:
    """The LaTeX math SRC as an m:oMath element, with every character at SIZE points in COLOR, a hex value without
    '#', and the parser's warnings. COLORS maps a \\textcolor name to a hex value or None. The names of inference
    rules take LABEL_COLOR, or COLOR when it is None."""
    row, warnings = parse(src, colors)
    root = m("oMath")
    Writer(size, color, label_color).row(row, root)
    return root, warnings


def display(src: str, size: float, color: str, colors=None, label_color: str | None = None
            ) -> tuple[etree._Element, list[str]]:
    """The LaTeX math SRC as an m:oMathPara element, a display equation centered in its paragraph."""
    math, warnings = omml(src, size, color, colors, label_color)
    para = m("oMathPara")
    pr = m("oMathParaPr", para)
    m("jc", pr, val="centerGroup")
    para.append(math)
    return para, warnings


def wrap_a14(element) -> etree._Element:
    """ELEMENT inside the a14:m element that holds math in a PowerPoint paragraph."""
    holder = etree.Element(f"{{{A14}}}m", nsmap={"a14": A14})
    holder.append(element)
    return holder


# ---------------------------------------------------------------- plain text


def plain(src: str) -> list[tuple[str, str | None, bool]]:
    """The LaTeX math SRC as text for places that cannot hold an equation, such as a Keynote table cell: a list of
    (text, script, italic), where script is "sub", "sup", or None, and italic marks a one-letter variable."""
    row, _ = parse(src)
    out: list[tuple[str, str | None, bool]] = []

    def emit(text: str, script: str | None, italic: bool = False):
        if text:
            out.append((text, script, italic))

    def walk_row(r: Row | None, script: str | None):
        for item in (r.items if r else []):
            walk(item, script)

    def walk(item, script):
        if isinstance(item, Sym):
            italic = item.sty in (None, "i", "bi") and len(item.text) == 1 and item.text.isalpha()
            spaced = f" {item.text} " if item.text in RELATION_CHARS or item.text in OPERATORS.values() else item.text
            emit(spaced, script, italic)
        elif isinstance(item, Row):
            walk_row(item, script)
        elif isinstance(item, Frac):
            walk_row(item.num, script)
            emit("/", script)
            walk_row(item.den, script)
        elif isinstance(item, Script):
            walk_row(item.base, script)
            walk_row(item.sub, script or "sub")
            walk_row(item.sup, script or "sup")
        elif isinstance(item, Rad):
            emit("√(", script)
            walk_row(item.body, script)
            emit(")", script)
        elif isinstance(item, Nary):
            emit(item.char, script)
            walk_row(item.sub, script or "sub")
            walk_row(item.sup, script or "sup")
            emit(" ", script)
            walk_row(item.body, script)
        elif isinstance(item, Delim):
            emit(item.open, script)
            walk_row(item.body, script)
            emit(item.close, script)
        elif isinstance(item, Accent):
            walk_row(item.body, script)
            emit(item.char, script)
        elif isinstance(item, Boxed):
            walk_row(item.body, script)
        elif isinstance(item, (Bar, Brace, Limit)):
            walk_row(item.body, script)
            if isinstance(item, Limit):
                walk_row(item.limit, script or ("sup" if item.upper else "sub"))
        elif isinstance(item, Matrix):
            for k, cells in enumerate(item.rows):
                if k:
                    emit("; ", script)
                for j, cell in enumerate(cells):
                    if j:
                        emit(", ", script)
                    walk_row(cell, script)
        elif isinstance(item, Lines):
            for k, r in enumerate(item.rows):
                if k:
                    emit("; ", script)
                walk_row(r, script)
        elif isinstance(item, Rule):
            walk_row(item.premises, script)
            emit(" / ", script)
            walk_row(item.conclusion, script)
            if item.label:
                emit(f" ({item.label})", script)

    walk_row(row, None)
    return out


# ---------------------------------------------------------------- size


MATH_FONT = "/System/Library/Fonts/Supplemental/STIXTwoMath.otf"
ITALIC_FONT = "/System/Library/Fonts/Supplemental/STIXTwoText-Italic.ttf"
_fonts: dict = {}


def text_width(text: str, size: float, italic: bool) -> float:
    key = (italic, size)
    if key not in _fonts:
        try:
            _fonts[key] = ImageFont.truetype(ITALIC_FONT if italic else MATH_FONT, size)
        except OSError:
            _fonts[key] = None
    f = _fonts[key]
    return f.getlength(text) if f else 0.5 * size * len(text)


@dataclasses.dataclass
class Box:
    w: float
    up: float  # height above the baseline
    down: float  # depth below the baseline

    @property
    def h(self):
        return self.up + self.down


def hbox(boxes: list[Box]) -> Box:
    if not boxes:
        return Box(0, 0, 0)
    return Box(sum(b.w for b in boxes), max(b.up for b in boxes), max(b.down for b in boxes))


def measure_row(row: Row | None, size: float) -> Box:
    return hbox([measure_item(i, size) for i in (row.items if row else [])])


def measure_item(item, size: float) -> Box:
    script = 0.7 * size
    axis = 0.25 * size  # height of the fraction bar above the baseline
    if isinstance(item, Sym):
        italic = item.sty in (None, "i", "bi") and item.text.isalpha() and len(item.text) == 1
        w = text_width(item.text, size, italic)
        if item.text in RELATION_CHARS or item.text in OPERATORS.values():
            w += 0.5 * size  # math spacing around relations and operators
        return Box(w, 0.72 * size, 0.24 * size)
    if isinstance(item, Row):
        return measure_row(item, size)
    if isinstance(item, Frac):
        num, den = measure_row(item.num, size), measure_row(item.den, size)
        return Box(max(num.w, den.w) + 0.25 * size, num.h + axis + 0.08 * size, den.h - axis + 0.08 * size)
    if isinstance(item, Script):
        base = measure_row(item.base, size)
        sub, sup = measure_row(item.sub, script), measure_row(item.sup, script)
        return Box(base.w + max(sub.w, sup.w) + 0.05 * size, max(base.up, 0.4 * size + sup.h - 0.2 * size),
                   max(base.down, sub.h - 0.25 * size if item.sub else 0))
    if isinstance(item, Rad):
        body = measure_row(item.body, size)
        degree = measure_row(item.degree, script)
        return Box(body.w + 0.8 * size + degree.w * 0.5, body.up + 0.15 * size, body.down)
    if isinstance(item, Nary):
        body = measure_row(item.body, size)
        sub, sup = measure_row(item.sub, script), measure_row(item.sup, script)
        symbol = Box(0.9 * size, 0.85 * size, 0.35 * size)
        if item.under:
            return Box(max(symbol.w, sub.w, sup.w) + body.w + 0.15 * size, max(symbol.up + sup.h, body.up),
                       max(symbol.down + sub.h, body.down))
        return Box(symbol.w + max(sub.w, sup.w) + body.w, max(symbol.up, body.up), max(symbol.down, body.down))
    if isinstance(item, Delim):
        body = measure_row(item.body, size)
        chars = (0.35 * size if item.open else 0) + (0.35 * size if item.close else 0)
        return Box(body.w + chars, max(body.up, 0.75 * size), max(body.down, 0.25 * size))
    if isinstance(item, (Accent, Bar)):
        body = measure_row(item.body, size)
        return Box(body.w, body.up + 0.2 * size, body.down + (0 if getattr(item, "top", True) else 0.2 * size))
    if isinstance(item, Brace):
        body = measure_row(item.body, size)
        label = measure_row(item.label, script)
        extra = 0.35 * size + label.h
        return Box(max(body.w, label.w), body.up + (extra if item.top else 0), body.down + (0 if item.top else extra))
    if isinstance(item, Limit):
        body, limit = measure_row(item.body, size), measure_row(item.limit, script)
        return Box(max(body.w, limit.w), body.up + (limit.h if item.upper else 0),
                   body.down + (0 if item.upper else limit.h))
    if isinstance(item, Matrix):
        cols = max(len(r) for r in item.rows)
        widths = [max(measure_row(r[k], size).w if k < len(r) else 0 for r in item.rows) for k in range(cols)]
        heights = [max(measure_row(c, size).h for c in r) + 0.2 * size for r in item.rows]
        total = sum(heights)
        return Box(sum(widths) + 0.6 * size * (cols - 1), total / 2 + axis, total / 2 - axis)
    if isinstance(item, Boxed):
        body = measure_row(item.body, size)
        return Box(body.w + 0.4 * size, body.up + 0.2 * size, body.down + 0.2 * size)
    if isinstance(item, Lines):
        boxes = [measure_row(r, size) for r in item.rows]
        total = sum(b.h + 0.15 * size for b in boxes)
        return Box(max((b.w for b in boxes), default=0), total / 2 + axis, total / 2 - axis)
    if isinstance(item, Rule):
        premises, conclusion = measure_row(item.premises, size), measure_row(item.conclusion, size)
        label = text_width(LABEL_GAP + item.label, size, False) if item.label else 0
        total = premises.h + conclusion.h + 0.3 * size  # the spacing of the table's rows, around the line
        return Box(max(premises.w, conclusion.w) + label, total / 2 + axis, total / 2 - axis)
    raise TypeError(item)


def measure(src: str, size: float) -> tuple[float, float]:
    """An estimate of the width and height in points that Keynote gives the LaTeX math SRC at SIZE points. LaTeX
    that does not parse gets the size of its source text, since the build reports it as an error."""
    try:
        row, _ = parse(src)
    except LatexError:
        return text_width(src, size, False), size
    box = measure_row(row, size)
    return box.w, box.h


# ---------------------------------------------------------------- Office Math to LaTeX


def reverse_symbols() -> dict[str, str]:
    """Each symbol character with the first command that writes it."""
    out: dict[str, str] = {}
    for table in (GREEK, UPRIGHT_GREEK, RELATIONS, OPERATORS, SYMBOLS, NARY):
        for name, char in table.items():
            if len(name) > 1 and not char.isascii() and char not in out:
                out[char] = name
    return out


REVERSE = reverse_symbols()
REVERSE_ACCENTS = {char: name for name, char in reversed(list(ACCENTS.items()))}
REVERSE_DELIMITERS = {"": ".", "{": "\\{", "}": "\\}", "‖": "\\|", "⟨": "\\langle", "⟩": "\\rangle",
                      "⌊": "\\lfloor", "⌋": "\\rfloor", "⌈": "\\lceil", "⌉": "\\rceil", "⟦": "\\llbracket",
                      "⟧": "\\rrbracket"}
REVERSE_SPACES = {"\u2003": "\\quad ", "\u2009": "\\,", "\u205f": "\\:", "\u2004": "\\;", "\u2002": "\\enspace "}
REVERSE_SCRIPTS = {"double-struck": "mathbb", "script": "mathcal", "fraktur": "mathfrak", "sans-serif": "mathsf",
                   "monospace": "mathtt"}


def from_omml(element) -> str:
    """LaTeX for the Office Math ELEMENT, an m:oMath or m:oMathPara element, as Keynote exports an equation."""
    tag = lambda name: f"{{{M}}}{name}"

    def val(el, *path, default=None):
        for name in path:
            if el is None:
                return default
            el = el.find(tag(name))
        return el.get(tag("val"), default) if el is not None else default

    def arg(el, name: str) -> str:
        child = el.find(tag(name))
        return row(child) if child is not None else ""

    def braced(text: str) -> str:
        return text if len(text) == 1 else f"{{{text}}}"

    def text_of(el) -> str:
        return "".join(t.text or "" for t in el.iter(tag("t")))

    def blank(el) -> bool:
        return el.tag == tag("r") and not text_of(el)

    def significant(el) -> list:
        """The children of EL other than its properties and the runs without text that Keynote adds."""
        return [c for c in el if isinstance(c.tag, str) and not etree.QName(c).localname.endswith("Pr")
                and not blank(c)]

    def cells(el) -> list | None:
        """The cells of EL when it is a table of one column: an m:eqArr, as Keynote exports one, or an m:m."""
        name = etree.QName(el).localname if isinstance(el.tag, str) else ""
        if name == "eqArr":
            return el.findall(tag("e"))
        rows = el.findall(tag("mr")) if name == "m" else []
        if rows and all(len(r.findall(tag("e"))) == 1 for r in rows):
            return [r.find(tag("e")) for r in rows]
        return None

    def rule_parts(el) -> tuple | None:
        """The premises and the conclusion of EL when it is an inference rule as Writer.rule writes it."""
        rows = cells(el)
        if not rows or len(rows) != 2:
            return None
        below = significant(rows[1])
        if len(below) != 1 or etree.QName(below[0]).localname != "bar":
            return None
        inside = significant(below[0].find(tag("e")))
        stack = cells(inside[0]) if len(inside) == 1 else None
        if not stack or len(stack) != 2 or [etree.QName(c).localname for c in significant(stack[0])] != ["phant"]:
            return None
        return rows[0], stack[1]

    def premises(el) -> str:
        """The premises of a rule. Keynote exports each space as a run without text, so \\and, two em spaces,
        becomes two such runs in a row."""
        groups: list[list] = [[]]
        children = list(el)
        for k, child in enumerate(children):
            if blank(child) and k + 1 < len(children) and blank(children[k + 1]) and groups[-1]:
                groups.append([])
            groups[-1].append(child)
        return " \\and ".join(filter(None, (row(group) for group in groups)))

    def row(el) -> str:
        out = ""
        children = list(el)
        k = 0
        while k < len(children):
            parts = rule_parts(children[k])
            k += 1
            if parts is None:
                piece = node(children[k - 1])
            else:
                while k < len(children) and blank(children[k]):
                    k += 1
                label = ""
                if k < len(children) and children[k].find(f"{tag('rPr')}/{tag('nor')}") is not None:
                    label = f"[{text_of(children[k]).strip().replace(chr(0x2010), '-')}]"
                    k += 1
                piece = f"\\inferrule{label}{{{premises(parts[0])}}}{{{row(parts[1])}}}"
            if re.search(r"\\[A-Za-z]+$", out) and piece[:1].isalpha():
                out += " "
            out += piece
        return out

    def run(el) -> str:
        text = "".join(t.text or "" for t in el.iter(tag("t")))
        props = el.find(tag("rPr"))
        sty, scr = val(props, "sty"), val(props, "scr")
        normal = props is not None and props.find(tag("nor")) is not None
        if sty == "p" and text in FUNCTIONS | LIMIT_FUNCTIONS:
            return f"\\{text}"
        if normal or (sty == "p" and len(text.strip("".join(REVERSE_SPACES))) > 1):
            core = text.strip("".join(REVERSE_SPACES))
            lead, trail = text[:text.index(core)] if core else text, text[text.index(core) + len(core):] if core else ""
            words = core.replace("\u2010", "-")
            return "".join(map(symbol, lead)) + (f"\\text{{{words}}}" if core else "") + "".join(map(symbol, trail))
        body = "".join(symbol(c) for c in text)
        if scr in REVERSE_SCRIPTS:
            return f"\\{REVERSE_SCRIPTS[scr]}{{{body}}}"
        if sty == "b":
            return f"\\mathbf{{{body}}}"
        return body

    def symbol(c: str) -> str:
        if c in REVERSE_SPACES:
            return REVERSE_SPACES[c]
        if c in REVERSE:
            return f"\\{REVERSE[c]} "
        if c in "{}#%&$_":
            return "\\" + c
        return c

    def delimiter(c: str) -> str:
        return REVERSE_DELIMITERS.get(c, c)

    def node(el) -> str:
        if not isinstance(el.tag, str):
            return ""
        name = etree.QName(el).localname
        if name.endswith("Pr"):
            return ""
        if name == "r":
            return run(el)
        if name == "f":
            num, den = arg(el, "num"), arg(el, "den")
            return f"\\binom{{{num}}}{{{den}}}" if val(el, "fPr", "type") == "noBar" else f"\\frac{{{num}}}{{{den}}}"
        if name in ("sSub", "sSup", "sSubSup"):
            out = braced(arg(el, "e"))
            if el.find(tag("sub")) is not None:
                out += f"_{braced(arg(el, 'sub'))}"
            if el.find(tag("sup")) is not None:
                out += f"^{braced(arg(el, 'sup'))}"
            return out
        if name == "sPre":
            return f"{{}}_{braced(arg(el, 'sub'))}^{braced(arg(el, 'sup'))}{arg(el, 'e')}"
        if name == "rad":
            degree = arg(el, "deg")
            return f"\\sqrt[{degree}]{{{arg(el, 'e')}}}" if degree else f"\\sqrt{{{arg(el, 'e')}}}"
        if name == "nary":
            char = val(el, "naryPr", "chr", default="∫")
            out = f"\\{REVERSE.get(char, 'int')}"
            if val(el, "naryPr", "subHide") not in ("1", "on") and arg(el, "sub"):
                out += f"_{braced(arg(el, 'sub'))}"
            if val(el, "naryPr", "supHide") not in ("1", "on") and arg(el, "sup"):
                out += f"^{braced(arg(el, 'sup'))}"
            return f"{out} {arg(el, 'e')}"
        if name == "d":
            opening, closing = val(el, "dPr", "begChr", default="("), val(el, "dPr", "endChr", default=")")
            inside = [c for c in el.findall(tag("e"))]
            matrix = inside[0].find(tag("m")) if len(inside) == 1 and len(inside[0]) == 1 else None
            if matrix is not None and (opening, closing) in (("{", ""), ("(", ")"), ("[", "]")):
                env = {"{": "cases", "(": "pmatrix", "[": "bmatrix"}[opening]
                rows = [" & ".join(row(e) for e in mr.findall(tag("e"))) for mr in matrix.findall(tag("mr"))]
                return f"\\begin{{{env}}} " + " \\\\ ".join(rows) + f" \\end{{{env}}}"
            separator = val(el, "dPr", "sepChr", default="|")
            inner = f" {delimiter(separator)} ".join(row(e) for e in el.findall(tag("e")))
            if (opening, closing) in (("(", ")"), ("[", "]")):
                return f"\\left{opening} {inner} \\right{closing}"
            return f"\\left{delimiter(opening)} {inner} \\right{delimiter(closing)}"
        if name == "acc":
            char = val(el, "accPr", "chr", default="̂")
            return f"\\{REVERSE_ACCENTS.get(char, 'hat')}{{{arg(el, 'e')}}}"
        if name == "bar":
            return f"\\{'underline' if val(el, 'barPr', 'pos') == 'bot' else 'overline'}{{{arg(el, 'e')}}}"
        if name == "groupChr":
            top = val(el, "groupChrPr", "pos") == "top"
            return f"\\{'overbrace' if top else 'underbrace'}{{{arg(el, 'e')}}}"
        if name in ("limLow", "limUpp"):
            body, limit = arg(el, "e"), arg(el, "lim")
            if name == "limLow" and re.fullmatch(r"\\[A-Za-z]+", body):
                return f"{body}_{braced(limit)}"
            if body.startswith(("\\underbrace", "\\overbrace")):
                return f"{body}{'^' if name == 'limUpp' else '_'}{braced(limit)}"
            return f"\\{'overset' if name == 'limUpp' else 'underset'}{{{limit}}}{{{body}}}"
        if name == "func":
            return f"{arg(el, 'fName')} {arg(el, 'e')}"
        if name == "borderBox":
            return f"\\boxed{{{arg(el, 'e')}}}"
        if name == "m":
            rows = [" & ".join(row(e) for e in mr.findall(tag("e"))) for mr in el.findall(tag("mr"))]
            return "\\begin{matrix} " + " \\\\ ".join(rows) + " \\end{matrix}"
        if name == "eqArr":
            rows = el.findall(tag("e"))
            if len(rows) == 1:  # a symbol that Writer keeps from stretching, or an aligned environment of one row
                return row(rows[0])
            return "\\begin{aligned} " + " \\\\ ".join(row(e) for e in rows) + " \\end{aligned}"
        return row(el)

    return re.sub(r" +", " ", row(element)).strip()
