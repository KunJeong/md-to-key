"""Tests that run without Keynote: the .pptx a build hands Keynote, lint, time, pull on two saved Keynote exports, and
build and pull with Keynote's answers about an open deck stubbed.

Run them with the interpreter md-to-key is installed with:

    ~/.local/share/uv/tools/md-to-key/bin/python -m unittest discover tests
"""
import contextlib
import io
import pathlib
import plistlib
import shutil
import subprocess
import tempfile
import textwrap
import unittest
from unittest import mock

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn

from md_to_key import pull, talk

FIXTURES = pathlib.Path(__file__).parent / "fixtures"
A14_M = "{http://schemas.microsoft.com/office/drawing/2010/main}m"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


class Build(unittest.TestCase):
    """Writes talks to a temporary folder and reads the .pptx that `md-to-key pptx` makes from them."""

    def setUp(self):
        self.folder = pathlib.Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, self.folder)

    def write(self, name: str, text: str) -> pathlib.Path:
        path = self.folder / name
        path.write_text(textwrap.dedent(text).lstrip())
        return path

    def pptx(self, source: str, *, files: dict[str, str] | None = None) -> Presentation:
        for name, text in (files or {}).items():
            self.write(name, text)
        path = self.write("talk.md", source)
        with contextlib.redirect_stdout(io.StringIO()):
            talk.main(["pptx", str(path)])
        return Presentation(str(self.folder / ".md-to-key" / "talk" / "talk.pptx"))

    def run_command(self, *args: str) -> str:
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            talk.main(list(args))
        return out.getvalue()

    def stopping_error(self, source: str) -> str:
        """The message with which `md-to-key time` stops on the talk SOURCE."""
        path = self.write("talk.md", source)
        with self.assertRaises(SystemExit) as stop:
            self.run_command("time", str(path))
        return stop.exception.code


def shape(prs, slide: int, name: str):
    return next(s for s in prs.slides[slide].shapes if s.name == f"md-to-key {name}")


def box(s) -> tuple[float, float, float, float]:
    return tuple(v / 12700 for v in (s.left, s.top, s.width, s.height))


SCENE = """
    ## S

    ### A **slide**

    ```scene
    {scene}
    ```

    Script.
    """


class LayoutTest(Build):
    def test_note_below_a_box_is_centered_under_it(self):
        scene = 'd box "Document" @720,250 480x110\n    n note "190 pages of P4 prose" below=d gap=12'
        prs = self.pptx(SCENE.format(scene=scene))
        x, _, w, _ = box(shape(prs, 0, "object n"))
        self.assertAlmostEqual(x + w / 2, 960, delta=1)


CODE = """
    ## S

    ### A **slide**

    ```spectec {{#r @99,240{attrs}}}
    relation Eval: exp ==> nat
    rule Eval/if0-f:
      -- Eval: e_1 ==> n_1
      -- if n_1 =/= 0
    ```

    ```scene
    {scene}
    ```

    Script.
    """


class CodeTest(Build):
    def shapes(self, prs, name: str) -> list:
        return [s for s in prs.slides[0].shapes if s.name == f"md-to-key {name}"]

    def test_line_numbers_sit_in_a_gutter_left_of_the_code(self):
        prs = self.pptx(CODE.format(attrs=" numbers", scene="m mark on=r line=3-4"))
        panel, numbers, rule, code = self.shapes(prs, "code 0")
        self.assertEqual([p.text for p in numbers.text_frame.paragraphs], ["1", "2", "3", "4"])
        self.assertEqual(numbers.text_frame.paragraphs[0].alignment, talk.PP_ALIGN.RIGHT)
        self.assertEqual(code.text_frame.paragraphs[0].text, "relation Eval: exp ==> nat")
        style = talk.load_style(None)
        number_x, _, number_w, _ = box(numbers)
        code_x = box(code)[0]
        self.assertAlmostEqual(code_x, number_x + number_w + style.code.gutter_gap, delta=0.1)
        self.assertAlmostEqual(box(rule)[0], number_x + number_w + style.code.gutter_gap / 2, delta=0.1)
        # A mark over lines 3 and 4 starts at their indentation and spans both lines.
        x, y, w, h = box(shape(prs, 0, "object m"))
        cw = talk.font(style, "mono", style.code.size).getlength("x")
        self.assertAlmostEqual(x, code_x + 2 * cw - style.code.mark_pad_x, delta=0.1)
        self.assertAlmostEqual(h, 2 * style.code.pitch + 2 * style.code.mark_pad_y, delta=0.1)

    def test_the_stylesheet_turns_numbers_on_and_a_panel_turns_them_off(self):
        files = {"talk.style.toml": "[code]\nnumbers = true\n"}
        source = "---\nstyle: talk.style.toml\n---\n" + textwrap.dedent(CODE.format(attrs="", scene="m mark on=r"))
        self.assertEqual(len(self.shapes(self.pptx(source, files=files), "code 0")), 4)
        source = source.replace("@99,240}", "@99,240 !numbers}")
        self.assertEqual(len(self.shapes(self.pptx(source, files=files), "code 0")), 2)

    def test_a_mark_names_lines_that_the_panel_has(self):
        path = self.write("talk.md", CODE.format(attrs="", scene="m mark on=r line=4-5"))
        with self.assertRaises(SystemExit), contextlib.redirect_stderr(io.StringIO()) as err:
            talk.main(["pptx", str(path)])
        self.assertIn("line=4-5 names no lines between 1 and 4", err.getvalue())

    def test_a_kind_draws_the_whole_panel_at_its_size(self):
        files = {"talk.style.toml": '[kinds.small-code]\nextends = "text"\nmono = true\nsize = 36\n'}
        source = "---\nstyle: talk.style.toml\n---\n" + textwrap.dedent(
            CODE.format(attrs=" small-code", scene="m mark on=r line=3-4"))
        prs = self.pptx(source, files=files)
        panel, code = self.shapes(prs, "code 0")
        self.assertEqual(code.text_frame.paragraphs[0].runs[0].font.size.pt, 36)
        cs = talk.load_style(None).code
        scale = 36 / cs.size
        self.assertAlmostEqual(box(panel)[3], (2 * cs.pad + 4 * cs.pitch) * scale, delta=0.1)
        self.assertAlmostEqual(box(shape(prs, 0, "object m"))[3], 2 * (cs.pitch + cs.mark_pad_y) * scale, delta=0.1)

    def test_a_panel_names_a_kind_of_the_stylesheet(self):
        path = self.write("talk.md", CODE.format(attrs=" smal-code", scene="m mark on=r"))
        with self.assertRaises(SystemExit), contextlib.redirect_stderr(io.StringIO()) as err:
            talk.main(["pptx", str(path)])
        self.assertIn("names 'smal-code', which is neither a kind", err.getvalue())


class StylesheetTest(Build):
    def test_a_talk_stylesheet_adds_colors_kinds_and_arrow_styles(self):
        prs = self.pptx("---\nstyle: talk.style.toml\n---\n" + textwrap.dedent(SCENE.format(
            scene='a teal "A" @200,300\n    b box "B" @1000,300\n    a -> b blue')), files={"talk.style.toml": """
            [colors]
            mint = "#00C8A0"

            [kinds.teal]
            extends = "box"
            fill = "mint"
            line = "none"

            [arrows.blue]
            color = "azure"
            """})
        a = shape(prs, 0, "object a")._element
        self.assertEqual(a.find(".//" + qn("a:solidFill")).find(qn("a:srgbClr")).get("val"), "00C8A0")
        arrow = shape(prs, 0, "arrow a b")._element
        self.assertEqual(arrow.find(".//" + qn("a:ln")).find(".//" + qn("a:srgbClr")).get("val"), "00A1FF")

    def test_a_misspelled_setting_stops_the_build_and_names_it(self):
        self.write("talk.style.toml", "[title]\nsiz = 3\n")
        source = "---\nstyle: talk.style.toml\n---\n" + textwrap.dedent(SCENE.format(scene="a box"))
        path = self.write("talk.md", source)
        with self.assertRaises(SystemExit) as stop:
            talk.main(["pptx", str(path)])
        self.assertIn("'siz'", str(stop.exception.code))


class BodyTest(Build):
    def test_lists_paragraphs_and_line_breaks_go_into_the_body_placeholder(self):
        prs = self.pptx("""
            ## S

            ### A **slide**

            > Plain line one
            > plain line two
            >
            > - First *bullet*
            >   - Nested bullet
            > 1. Numbered

            Script.
            """)
        body = shape(prs, 0, "body")
        self.assertTrue(body.is_placeholder)
        paragraphs = body._element.findall(".//" + qn("a:p"))
        self.assertEqual(len(paragraphs), 4)
        self.assertEqual(len(paragraphs[0].findall(qn("a:br"))), 1)
        markers = [next((localname for c in p.find(qn("a:pPr")) if (localname := etree.QName(c).localname)
                         in ("buNone", "buChar", "buAutoNum")), None) for p in paragraphs]
        self.assertEqual(markers, ["buNone", "buChar", "buChar", "buAutoNum"])
        self.assertEqual(paragraphs[2].find(qn("a:pPr")).get("lvl"), "1")
        italic = [r for r in paragraphs[1].iter(qn("a:rPr")) if r.get("i") == "1"]
        self.assertEqual(len(italic), 1)

    def test_a_blank_line_before_a_list_item_gives_it_the_paragraph_gap(self):
        prs = self.pptx("""
            ## S

            ### A **slide**

            > - One
            > - Two
            >
            > - Three

            Script.
            """)
        paragraphs = shape(prs, 0, "body")._element.findall(".//" + qn("a:p"))
        gaps = [p.find(qn("a:pPr")).find(qn("a:spcBef")).find(qn("a:spcPts")).get("val") for p in paragraphs]
        self.assertEqual(gaps, ["0", "1200", "2400"])

    def test_a_line_that_holds_only_br_is_one_empty_line(self):
        source = """
            ## S

            ### A **slide**

            > - One
            > <br>
            > - Two
            > <br>
            > - Three

            Script.
            """
        paragraphs = shape(self.pptx(source), 0, "body")._element.findall(".//" + qn("a:p"))
        self.assertEqual([len(p.findall(qn("a:br"))) for p in paragraphs], [1, 1, 0])
        self.assertNotIn("body lines", self.run_command("lint", str(self.folder / "talk.md")))

    def test_a_slide_added_in_keynote_gets_only_the_styled_body_placeholder(self):
        prs = self.pptx(SCENE.format(scene='d box "Document" @200,300'))
        layout = prs.slide_layouts.get_by_name("Title & Bullets")
        bodies = [ph.placeholder_format.idx for ph in layout.placeholders
                  if ph.placeholder_format.type == PP_PLACEHOLDER.BODY]
        self.assertEqual(bodies, [1])

    def test_the_body_reaches_below_its_lines_only_for_code_or_a_subscript_on_the_last_line(self):
        prs = self.pptx("""
            ## S

            ### Plain

            > One
            > two

            Script.

            ### Code first

            > One `code`
            > two

            Script.

            ### Code last

            > One
            > two `code`

            Script.

            ### Subscript last

            > One
            > two P4_{16}

            Script.
            """)
        plain, code_first, code_last, subscript_last = (box(shape(prs, k, "body"))[3] for k in range(4))
        self.assertEqual(code_first, plain)
        self.assertGreater(code_last, plain)
        self.assertGreater(subscript_last, plain)

    def test_lint_reports_an_object_that_the_body_text_overlaps(self):
        path = self.write("talk.md", """
            ## S

            ### A static check must follow calls and know which premises choose a rule

            > Short body

            ```scene
            under box "Under" @99,300
            beside box "Beside" @1200,340
            ```

            Script.
            """)
        overlaps = [m for m in self.run_command("lint", str(path)).splitlines() if "overlaps" in m]
        self.assertEqual(overlaps, ["slide 1: under overlaps the body text"])


class TitleTest(Build):
    def test_a_title_that_wraps_moves_the_body_and_the_table_down_by_one_title_line(self):
        prs = self.pptx("""
            ## S

            ### A static check must follow calls and know which premises choose a rule

            > Body

            | A |
            | --- |
            | 1 |

            Script.

            ### Short

            > Body

            | A |
            | --- |
            | 1 |

            Script.
            """)
        pitch = 78 * 1.2
        wrapped = shape(prs, 0, "slide 1")
        self.assertTrue(wrapped.text_frame.word_wrap)
        self.assertAlmostEqual(box(wrapped)[3], 2 * pitch, places=1)
        for name in ("body", "table 0"):
            self.assertAlmostEqual(box(shape(prs, 0, name))[1] - box(shape(prs, 1, name))[1], pitch, places=1)

    def test_lint_reports_a_title_longer_than_two_lines(self):
        three = ("A title long enough to need three lines on the slide, because it keeps going well past the end of "
                 "the second line of the title")
        path = self.write("talk.md", f"## S\n\n### {three}\n\nScript.\n\n"
                                     "### A static check must follow calls and know which premises choose a rule\n\n"
                                     "Script.\n")
        titles = [m for m in self.run_command("lint", str(path)).splitlines() if "title lines" in m]
        self.assertEqual(titles, ["slide 1: 3 title lines; the limit is 2"])


class TableTest(Build):
    def test_an_empty_header_gives_a_table_without_a_header_row(self):
        prs = self.pptx("""
            ## S

            ### Header

            | A | B |
            | --- | --- |
            | a | 1 |

            Script.

            ### No header

            |  |  |
            | --- | --- |
            | a | 1 |

            Script.
            """)
        for slide, rows, bold, rule in ((0, 2, "1", "000000"), (1, 1, "0", "D5D5D5")):
            table = shape(prs, slide, "table 0")._element
            self.assertEqual(len(table.findall(".//" + qn("a:tr"))), rows)
            first = table.find(".//" + qn("a:tc"))
            self.assertEqual(first.find(".//" + qn("a:rPr")).get("b"), bold)
            self.assertEqual(first.find(f".//{qn('a:lnB')}//{qn('a:srgbClr')}").get("val"), rule)

    def test_a_wholly_bold_last_row_is_a_total_row_below_the_header_rule(self):
        prs = self.pptx("""
            ## S

            ### Total

            | File | Branches | Note |
            | --- | ---: | --- |
            | grep.c | 272 | |
            | dfa.c | 924 | |
            | **Total** | **1,196** | |

            Script.

            ### No total

            | File | Branches | Note |
            | --- | ---: | --- |
            | grep.c | 272 | |
            | dfa.c | 924 | |
            | **Total** | 1,196 | |

            Script.
            """)
        for slide, above_last in ((0, "000000"), (1, "D5D5D5")):
            rows = shape(prs, slide, "table 0")._element.iter(qn("a:tr"))
            rules = [tr.find(f"{qn('a:tc')}//{qn('a:lnB')}//{qn('a:srgbClr')}").get("val") for tr in rows]
            self.assertEqual(rules, ["000000", "D5D5D5", above_last, "D5D5D5"])

    def test_a_table_with_an_empty_header_and_no_rows_stops_a_command(self):
        message = self.stopping_error("## S\n\n### One\n\n|  |  |\n| --- | --- |\n\nScript.\n")
        self.assertEqual(message, "error: line 5: the table has an empty header and no rows. Write text in a header "
                                  "cell or add a row below the '| --- |' line.")


class MathTest(Build):
    def test_inline_math_becomes_office_math_and_table_math_becomes_text(self):
        prs = self.pptx("""
            ## S

            ### The fraction $\\frac{a}{b}$

            | Rule | Premise |
            | --- | --- |
            | if0-t | $e_1 \\Downarrow 0$ |

            Script.
            """)
        title = shape(prs, 0, "slide 1")._element
        self.assertIsNotNone(title.find(f".//{A14_M}//{M}f"))
        table = shape(prs, 0, "table 0")._element
        self.assertIsNone(table.find(f".//{A14_M}"))
        self.assertIn("⇓", "".join(table.itertext()))

    def test_an_inference_rule_is_a_table_whose_nested_rules_keep_full_size(self):
        rule = "\\inferrule[if0-t]{\\inferrule[num]{ }{0 \\Downarrow 0}}{e \\Downarrow 1}"
        prs = self.pptx(SCENE.format(scene=f'r math "{rule}" @200,300'))
        equation = shape(prs, 0, "object r")._element.find(f".//{A14_M}")
        # Keynote sets a fraction inside a fraction smaller, so a rule holds none.
        self.assertIsNone(equation.find(f".//{M}f"))
        visible = lambda tag: [e for e in equation.iter(f"{M}{tag}")
                               if all(a.tag != f"{M}phant" for a in e.iterancestors())]
        self.assertEqual(len(visible("bar")), 2)
        labels = [r for r in visible("r") if r.find(f"{M}rPr/{M}nor") is not None]
        self.assertEqual(["".join(r.itertext()).strip() for r in labels], ["num", "if0‐t"])
        gray = talk.load_style(None).objects.label_color
        self.assertTrue(all(r.find(".//" + qn("a:srgbClr")).get("val") == gray for r in labels))
        # Keynote stretches an arrow to the height of its row unless the arrow is alone in a table cell.
        arrows = [r for r in equation.iter(f"{M}r") if "".join(r.itertext()) == "⇓"]
        self.assertTrue(arrows and all(etree.QName(r.getparent().getparent()).localname == "eqArr" for r in arrows))
        self.assertEqual(talk.latex.from_omml(equation.find(f"{M}oMathPara/{M}oMath")),
                         "\\inferrule[if0-t]{\\inferrule[num]{}{0\\Downarrow 0}}{e\\Downarrow 1}")

    def test_a_rule_in_keynotes_export_comes_back_as_inferrule(self):
        # Keynote exports a table as m:eqArr and each space as a run without text.
        exported = etree.fromstring(f"""
            <m:oMath xmlns:m="{M[1:-1]}">
              <m:eqArr>
                <m:e><m:r><m:t>a</m:t></m:r><m:r><m:t/></m:r><m:r><m:t/></m:r><m:r><m:t>b</m:t></m:r></m:e>
                <m:e><m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e><m:eqArr>
                  <m:e><m:phant><m:phantPr><m:zeroAsc m:val="on"/></m:phantPr><m:e/></m:phant></m:e>
                  <m:e><m:r><m:t>c</m:t></m:r><m:r><m:t/></m:r>
                    <m:eqArr><m:e><m:r><m:t>⇓</m:t></m:r></m:e></m:eqArr><m:r><m:t>d</m:t></m:r></m:e>
                </m:eqArr></m:e></m:bar></m:e>
              </m:eqArr>
              <m:r><m:rPr><m:nor/></m:rPr><m:t> if0‐t</m:t></m:r>
            </m:oMath>""")
        self.assertEqual(talk.latex.from_omml(exported), "\\inferrule[if0-t]{a \\and b}{c\\Downarrow d}")

    def test_lint_names_an_unknown_command(self):
        path = self.write("talk.md", SCENE.format(scene='e math "\\foo x" @200,300'))
        self.assertIn("unknown LaTeX command \\foo", self.run_command("lint", str(path)))

    def test_bad_latex_stops_the_build(self):
        path = self.write("talk.md", SCENE.format(scene='e math "\\frac{a}" @200,300'))
        with self.assertRaises(SystemExit), contextlib.redirect_stderr(io.StringIO()) as err:
            talk.main(["pptx", str(path)])
        self.assertIn("needs an argument", err.getvalue())


class LinkTest(Build):
    def test_each_run_of_a_link_opens_its_address(self):
        prs = self.pptx(SCENE.format(scene='fn text "¹ [Kowalski, **Logic**](https://example.org/k)" @200,300'))
        texts: dict[str | None, str] = {}
        for p in shape(prs, 0, "object fn").text_frame.paragraphs:
            for run in p.runs:
                texts[run.hyperlink.address] = texts.get(run.hyperlink.address, "") + run.text
        self.assertEqual(texts, {None: "¹ ", "https://example.org/k": "Kowalski, Logic"})

    def test_a_link_may_hold_a_colored_span(self):
        prs = self.pptx(SCENE.format(scene='fn text "[[Wasm]{.red} 3.0](https://example.org/w)" @200,300'))
        runs = [r for p in shape(prs, 0, "object fn").text_frame.paragraphs for r in p.runs]
        self.assertEqual("".join(r.text for r in runs), "Wasm 3.0")
        self.assertEqual({r.hyperlink.address for r in runs}, {"https://example.org/w"})

    def test_the_theme_gives_links_the_stylesheet_link_color(self):
        scene = SCENE.format(scene='fn text "[Kowalski](https://example.org/k)" @200,300')
        prs = self.pptx("---\nstyle: talk.style.toml\n---\n" + textwrap.dedent(scene),
                        files={"talk.style.toml": '[slide]\nlink-color = "coral"\n'})
        theme = etree.fromstring(prs.slide_master.part.part_related_by(talk.RT.THEME).blob)
        colors = [theme.find(f".//{qn(slot)}/{qn('a:srgbClr')}").get("val") for slot in ("a:hlink", "a:folHlink")]
        self.assertEqual(colors, ["FF644E", "FF644E"])


class ArrowTest(Build):
    def test_arrows_that_keynote_routes_alike_become_connection_lines(self):
        prs = self.pptx(SCENE.format(scene='a box "A" @200,300 300x100\n    b box "B" @1000,300 300x100\n'
                                           '    r infer "x\\ny" @1000,700\n    a -> b\n    a -> r'))
        line = shape(prs, 0, "arrow a b")._element
        self.assertEqual(etree.QName(line).localname, "cxnSp")
        self.assertIsNotNone(line.find(".//" + qn("a:stCxn")))
        self.assertEqual(etree.QName(shape(prs, 0, "arrow a r")._element).localname, "sp")

    def test_lint_reports_an_arrow_whose_last_straight_part_is_short(self):
        path = self.write("talk.md", SCENE.format(scene=(
            'a box "A" @200,300 200x100\n    b box "B" right-of=a gap=60\n    c box "C" right-of=b gap=84\n'
            '    d box "D" right-of=c gap=60\n    s box "S" @800,600 200x100\n    t box "T" @700,800 200x100\n'
            '    a -> b\n    b -> c\n    c -- d\n    s -> t')))
        short = [m for m in self.run_command("lint", str(path)).splitlines() if "arrow" in m]
        self.assertEqual(short, ["slide 1: the last straight part of arrow a -> b is 36 pt; the minimum is 60",
                                 "slide 1: the last straight part of arrow s -> t is 38 pt; the minimum is 60"])


class PullTest(unittest.TestCase):
    """pull on Keynote's exports of a deck as built and as edited: new title, body, script, code, table cell, object
    text, equation, kind, arrow style, and position."""

    def test_pull_writes_every_edit_and_adds_the_kind_it_is_given(self):
        folder = pathlib.Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, folder)
        source = FIXTURES / "pull"
        (folder / "talk.style.toml").write_text("# The stylesheet of the pull test.\n")
        text = (source / "talk.md").read_text()
        answers = ["teal-box"]
        with contextlib.redirect_stdout(io.StringIO()):
            result = pull.pull_edits(text, folder, Presentation(str(source / "built.pptx")),
                                     Presentation(str(source / "edited.pptx")), ask=lambda q: answers.pop(0),
                                     stylesheet=folder / "talk.style.toml")
        self.assertEqual(result.leftovers, [])
        for line in ['### Pull copies **every** edit', '> - Third bullet', 'doc box "Spec **document**"',
                     'impl teal-box "Implementation" @1150,500', 'doc -> impl hi', 'x=\\frac{a+1}{b}',
                     'The second paragraph, rewritten in Keynote.', '    return x * 2', '| ==Random== | 13 |']:
            self.assertIn(line, result.text)
        self.assertIn("[kinds.teal-box]", (folder / "talk.style.toml").read_text())

    @unittest.skipUnless(shutil.which("fc-match") and pull.font_file("Avenir Next Demi Bold"),
                         "needs fontconfig's fc-match and the Avenir Next font")
    def test_pull_adds_a_face_for_a_font_the_stylesheet_lacks(self):
        folder = pathlib.Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, folder)
        source = FIXTURES / "pull"
        (folder / "talk.style.toml").write_text("# The stylesheet of the pull test.\n")
        edited = Presentation(str(source / "edited.pptx"))
        note = next(s for s in edited.slides[0].shapes if s.name == "md-to-key object docn")._element
        for run in note.iter(qn("a:r")):
            props = run.find(qn("a:rPr"))
            if props is None:
                props = etree.SubElement(run, qn("a:rPr"))
                run.insert(0, props)
            etree.SubElement(props, qn("a:latin")).set("typeface", "Avenir Next Demi Bold")
        answers = ["demi-note", "teal-box"]
        with contextlib.redirect_stdout(io.StringIO()):
            result = pull.pull_edits((source / "talk.md").read_text(), folder, Presentation(str(source / "built.pptx")),
                                     edited, ask=lambda q: answers.pop(0), stylesheet=folder / "talk.style.toml")
        sheet = (folder / "talk.style.toml").read_text()
        self.assertIn('[fonts.avenir-next-demi-bold]\nfamily = "Avenir Next Demi Bold"', sheet)
        self.assertIn('[kinds.demi-note]\nextends = "note"\nface = "avenir-next-demi-bold"', sheet)
        self.assertIn('docn demi-note "190 pages of prose"', result.text)


class PullStyleTest(unittest.TestCase):
    """pull on an export whose box has an outline, dash, and corner radius that no kind has."""

    def test_outline_width_dash_and_radius_become_a_new_kind(self):
        folder = pathlib.Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, folder)
        source = FIXTURES / "pull"
        (folder / "talk.style.toml").write_text("# The stylesheet of the pull test.\n")
        built = Presentation(str(source / "built.pptx"))
        edited = Presentation(str(source / "built.pptx"))
        group = next(s for s in edited.slides[0].shapes if s.name == "md-to-key object doc")._element
        frame = next(sp for sp in group.iter(qn("p:sp")) if sp.find(".//" + qn("a:prstGeom")).get("prst") == "roundRect")
        props = frame.find(qn("p:spPr"))
        props.find(qn("a:ln")).set("w", str(6 * 12700))
        props.find(qn("a:ln")).find(qn("a:prstDash")).set("val", "sysDot")
        ext = props.find(qn("a:xfrm")).find(qn("a:ext"))
        props.find(".//" + qn("a:gd")).set("fmla", f"val {round(30 / (int(ext.get('cy')) / 12700) * 100000)}")
        answers = ["dotted-box"]
        with contextlib.redirect_stdout(io.StringIO()):
            result = pull.pull_edits((source / "talk.md").read_text(), folder, built, edited,
                                     ask=lambda q: answers.pop(0), stylesheet=folder / "talk.style.toml")
        sheet = (folder / "talk.style.toml").read_text()
        self.assertIn('[kinds.dotted-box]\nextends = "box"\nline-width = 6\nline-dash = "dot"\nradius = 30\n', sheet)
        self.assertIn('doc dotted-box "Document"', result.text)


class PullEditsTest(unittest.TestCase):
    """pull on decks that make_deck builds from a talk and from an edited copy of it, which stand in for Keynote's
    exports of a deck as built and as edited."""

    def pull(self, original: str, edited: str, mutate=None, answers=()):
        folder = pathlib.Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, folder)

        def deck(text):
            loaded = talk.load(textwrap.dedent(text).lstrip(), folder)
            self.assertEqual(loaded.errors, [])
            return talk.make_deck(loaded.slides, loaded.style)

        found = deck(edited)
        if mutate:
            mutate(found)
        queue = list(answers)
        with contextlib.redirect_stdout(io.StringIO()):
            return pull.pull_edits(textwrap.dedent(original).lstrip(), folder, deck(original), found,
                                   ask=(lambda q: queue.pop(0)) if answers else None)

    def test_an_arrow_restyled_on_one_slide_keeps_its_style_on_the_next(self):
        original = """
            ## S

            ### One

            ```scene
            a box "A" @200,300 300x100
            b box "B" @1000,300 300x100
            a -> b
            ```

            Script.

            ### Two

            ```scene
            ...
            ```

            Script.
            """
        edited = original.replace("a -> b\n", "a -> b hi\n").replace("...\n", "...\n            a -> b\n")
        result = self.pull(original, edited)
        slides = talk.load(result.text, pathlib.Path(".")).slides
        self.assertEqual([e.style for e in slides[0].edges], ["hi"])
        self.assertEqual([e.style for e in slides[1].edges], [""])

    def test_restyling_one_arrow_of_a_fan_out_keeps_the_others_route(self):
        original = """
            ## S

            ### One

            ```scene
            a box "A" @100,400 200x100
            b box "B" @700,100 200x100
            c box "C" @1200,700 200x100
            a -> b,c
            ```

            Script.
            """
        result = self.pull(original, original.replace("a -> b,c\n", "a -> b,c\n            a -> b hi bend=500\n"))
        loaded = talk.load(result.text, pathlib.Path("."))
        sl = loaded.slides[0]
        routes = {(e.src, e.dst): talk.route(sl, e, loaded.style) for e in sl.edges}
        self.assertEqual(routes["a", "c"][1][0], 500)

    def test_a_removed_arrowhead_becomes_a_line(self):
        original = SCENE.format(scene='a box "A" @200,300 300x100\n    b box "B" @1000,300 300x100\n    a -> b')

        def drop_head(prs):
            arrow = shape(prs, 0, "arrow a b")._element
            for tail in list(arrow.iter(qn("a:tailEnd"))):
                tail.getparent().remove(tail)

        self.assertIn("a -- b", self.pull(original, original, mutate=drop_head).text)

    def test_a_list_item_that_inherits_the_paragraph_gap_gets_a_blank_line(self):
        original = """
            ## S

            ### A **slide**

            > - One
            > - Two

            Script.
            """

        def inherit_master_gap(prs):
            second = shape(prs, 0, "body")._element.findall(".//" + qn("a:p"))[1]
            ppr = second.find(qn("a:pPr"))
            ppr.remove(ppr.find(qn("a:spcBef")))

        self.assertIn("> - One\n>\n> - Two\n", self.pull(original, original, mutate=inherit_master_gap).text)

    def test_an_edited_list_item_keeps_the_blank_line_above_it(self):
        original = """
            ## S

            ### A **slide**

            > - One
            >
            > - Two

            Script.
            """
        result = self.pull(original, original.replace("- Two", "- Second"))
        self.assertIn("> - One\n>\n> - Second\n", result.text)

    def test_the_titles_and_bylines_of_the_cover_and_a_divider_come_back(self):
        original = """
            ---
            title: "Name: A talk"
            ---

            > Author One

            Cover script.

            ## Section {.divider}

            > Part one

            Divider script.

            ### One

            Script.
            """
        edited = (original.replace("A talk", "A better talk").replace("Author One", "Author Two")
                  .replace("## Section", "## Renamed").replace("Part one", "Part 1"))
        result = self.pull(original, edited)
        for line in ['title: "Name: A better talk"', "> Author Two", "## Renamed {.divider}", "> Part 1"]:
            self.assertIn(line, result.text)
        self.assertNotIn("## Section", result.text)
        self.assertEqual(result.leftovers, [])

    def test_a_renamed_unnumbered_divider_stays_unnumbered(self):
        original = """
            ## Backups {.divider .unnumbered}

            > Slides for questions

            Divider script.

            ## Why not compare clients against each other? {.unnumbered}

            ### One

            Script.
            """
        result = self.pull(original, original.replace("## Backups", "## Extra slides"))
        self.assertIn("## Extra slides {.divider .unnumbered}", result.text)

    def test_an_edit_lands_on_its_line_after_a_character_that_splitlines_breaks_at(self):
        original = "## S\n\n### One\n\nScript with a \x1d in it.\n\n### Two\n\nScript two.\n"
        result = self.pull(original, original.replace("### Two", "### Two renamed"))
        self.assertEqual(result.text, original.replace("### Two", "### Two renamed"))

    def test_cells_the_speaker_left_alone_keep_their_source(self):
        original = """
            ## S

            ### One

            | Rule | Premise |
            | --- | --- |
            | if0-t | $e_1 \\Downarrow 0$ |
            | sq | ==a\\|b== |

            Script.
            """
        result = self.pull(original, original.replace("| sq |", "| square |"))
        self.assertIn("| if0-t | $e_1 \\Downarrow 0$ |", result.text)
        self.assertIn("| square | ==a\\|b== |", result.text)
        self.assertEqual(result.leftovers, [])

    def test_an_edited_table_without_a_header_keeps_its_empty_header(self):
        original = """
            ## S

            ### One

            |  |  |
            | --- | ---: |
            | sq | 1 |
            | if0-t | 2 |

            Script.
            """
        result = self.pull(original, original.replace("| sq |", "| **square** |"))
        self.assertIn("|  |  |\n| --- | ---: |\n| **square** | 1 |\n| if0-t | 2 |\n", result.text)
        self.assertEqual(result.leftovers, [])

    def test_an_edited_total_row_stays_bold(self):
        original = """
            ## S

            ### One

            | File | Branches |
            | --- | ---: |
            | grep.c | 272 |
            | dfa.c | 924 |
            | **Total** | **1,196** |

            Script.
            """
        result = self.pull(original, original.replace("**1,196**", "**1,197**"))
        self.assertIn("| dfa.c | 924 |\n| **Total** | **1,197** |\n", result.text)
        self.assertEqual(result.leftovers, [])

    def test_edited_text_keeps_display_math_and_inline_code(self):
        original = SCENE.format(scene='a text "$$\\sum_i x_i$$\\nThe `if x` rule" @200,500')
        result = self.pull(original, original.replace("rule", "rules"))
        self.assertIn('a text "$$\\sum_i x_i$$\\nThe `if x` rules"', result.text)

    def test_edited_text_keeps_its_links(self):
        original = SCENE.format(scene='a text "¹ [Kowalski, **Logic**](https://example.org/k)" @200,500')
        self.assertEqual(self.pull(original, original).edits, [])
        result = self.pull(original, original.replace("Kowalski", "R. Kowalski"))
        self.assertIn('a text "¹ [R. Kowalski, **Logic**](https://example.org/k)"', result.text)

    def test_a_changed_address_is_an_edit(self):
        original = SCENE.format(scene='a text "[Kowalski](https://example.org/k)" @200,500')
        result = self.pull(original, original.replace("/k)", "/j)"))
        self.assertIn('a text "[Kowalski](https://example.org/j)"', result.text)

    def test_bolding_or_unbolding_a_whole_text_sets_the_bold_flag(self):
        plain = SCENE.format(scene='a box "Alpha" @200,300')
        bold = SCENE.format(scene='a box "Alpha" @200,300 bold')
        self.assertIn('a box "Alpha" @200,300 bold', self.pull(plain, bold).text)
        self.assertIn('a box "Alpha" @200,300\n', self.pull(bold, plain).text)

    def test_a_paragraph_added_at_the_end_of_a_script_stays_on_its_slide(self):
        original = "## S\n\n### One\n\nScript one.\n### Two\n\nScript two.\n"
        edited = original.replace("Script one.\n", "Script one.\n\nAdded.\n").replace("### Two", "### Two renamed")
        slides = talk.load(self.pull(original, edited).text, pathlib.Path(".")).slides
        self.assertEqual([(sl.title, [n for n in sl.notes if n.strip()]) for sl in slides],
                         [("One", ["Script one.", "Added."]), ("Two renamed", ["Script two."])])


class SectionTest(Build):
    TALK = """
        ---
        title: "A talk"
        ---

        ## Motivation [now]{.coral}

        ### One

        Script one.

        ## Backups {.divider}

        > Extra slides

        Divider script.

        ### Two

        Script two.
        """

    def test_a_section_labels_its_slides_and_a_divider_section_gets_a_slide(self):
        errors = []
        slides = talk.parse(textwrap.dedent(self.TALK).lstrip(), errors)
        self.assertEqual(errors, [])
        self.assertEqual([(sl.title, sl.section, sl.cover, sl.divider) for sl in slides],
                         [("A talk", "", True, False), ("One", "Motivation [now]{.coral}", False, False),
                          ("Backups", "Backups", False, True), ("Two", "Backups", False, False)])
        self.assertEqual(slides[2].body, ["Extra slides"])
        self.assertEqual([n for n in slides[2].notes if n.strip()], ["Divider script."])

    def test_text_outside_every_slide_and_unknown_headings_are_errors(self):
        errors = []
        talk.parse("# Talk\n\n## Motivation {.hidden}\n\nLost script.\n\n<!-- 1m -->\n\n### One\n", errors)
        self.assertEqual([e.split(":")[0] for e in errors], ["line 1", "line 3", "line 5"])
        self.assertIn("'.hidden'", errors[1])

    def test_each_section_has_a_layout_with_its_label(self):
        prs = self.pptx(self.TALK)
        layouts = [s.slide_layout.name for s in prs.slides]
        self.assertEqual(layouts, ["Cover", "Motivation now", "Divider", "Backups"])
        label = next(s for s in prs.slides[1].slide_layout.shapes if s.name == "md-to-key section")
        self.assertEqual(label.text_frame.text, "Motivation now")

    def test_every_slide_but_the_cover_has_keynotes_slide_number(self):
        prs = self.pptx(self.TALK)
        numbers = [[f.get("type") for f in s._element.iter(qn("a:fld"))] for s in prs.slides]
        self.assertEqual(numbers, [[], ["slidenum"], ["slidenum"], ["slidenum"]])
        count = next(s for s in prs.slide_master.shapes if s.name == "md-to-key page count")
        self.assertEqual(count.text_frame.text, " / 4")
        cover = prs.slides[0].slide_layout
        self.assertEqual(cover._element.get("showMasterSp"), "0")
        self.assertEqual(talk.slide_number(cover._element).find(".//" + qn("a:alpha")).get("val"), "0")

    BACKUPS = """
        ## Results

        ### One

        Script one.

        ## Backups {.divider .unnumbered}

        > Slides for questions

        Divider script.

        ## Why not compare clients against each other? {.unnumbered}

        ### Two

        Script two.
        """

    def test_unnumbered_slides_have_no_page_number_and_stay_out_of_the_count(self):
        prs = self.pptx(self.BACKUPS)
        numbers = [[f.get("type") for f in s._element.iter(qn("a:fld"))] for s in prs.slides]
        self.assertEqual(numbers, [["slidenum"], [], []])
        count = next(s for s in prs.slide_master.shapes if s.name == "md-to-key page count")
        self.assertEqual(count.text_frame.text, " / 1")
        self.assertEqual([s.slide_layout.name for s in prs.slides],
                         ["Results", "Unnumbered Divider", "Why not compare clients against each other?"])
        for s in list(prs.slides)[1:]:
            layout = s.slide_layout._element
            self.assertEqual(layout.get("showMasterSp"), "0")
            self.assertEqual(talk.slide_number(layout).find(".//" + qn("a:alpha")).get("val"), "0")
        label = next(s for s in prs.slides[2].slide_layout.shapes if s.name == "md-to-key section")
        self.assertEqual(label.width / 12700, 1920 - 2 * 99)

    def test_a_section_name_used_numbered_and_unnumbered_keeps_the_numbered_page_number(self):
        prs = self.pptx("## Results\n\n### One\n\nScript.\n\n## Results {.unnumbered}\n\n### Two\n\nScript.\n")
        self.assertEqual([s.slide_layout._element.get("showMasterSp") for s in prs.slides], ["1", "0"])

    def test_a_numbered_section_after_an_unnumbered_one_stops_a_command(self):
        message = self.stopping_error("## Q {.unnumbered}\n\n### One\n\nScript.\n\n## Results\n\n### Two\n\nScript.\n")
        self.assertEqual(message, "error: line 7: section 'Results' follows the unnumbered section 'Q'. Keynote "
                                  "numbers slides by position, so mark it {.unnumbered} or move it above line 1.")

    def test_attributes_in_two_pairs_of_braces_stop_a_command(self):
        message = self.stopping_error("## Backups {.divider} {.unnumbered}\n\nDivider script.\n")
        self.assertEqual(message, "error: line 1: write the attributes of a section heading in one pair of braces, "
                                  "such as {.divider .unnumbered}")

    def test_lint_reports_a_footer_label_only_where_it_runs_past_its_box(self):
        question = "Why does fuzzing need the specification at all?"
        path = self.write("talk.md", f"## {question}\n\n### One\n\nScript.\n\n"
                                     f"## Also {question} {{.unnumbered}}\n\n### Two\n\nScript.\n")
        footer = [m for m in self.run_command("lint", str(path)).splitlines() if "footer label" in m]
        self.assertEqual(len(footer), 1)
        self.assertTrue(footer[0].startswith(f"section '{question}': footer label is "))
        self.assertTrue(footer[0].endswith("runs past its box; the limit is 900"))

    def test_time_leaves_unnumbered_slides_out_of_the_total(self):
        path = self.write("talk.md", "## A\n\n### One\n\none two three\n\n## Q {.unnumbered}\n\n### Two\n\nfour five six\n")
        self.assertEqual(self.run_command("time", str(path), "60").splitlines(),
                         ["  1     3 words   0:03  total  0:03  One",
                          "  2     3 words   0:03  unnumbered   Two"])


class ParserTest(Build):
    def test_a_numbered_line_inside_a_paragraph_stays_text(self):
        prs = self.pptx("## S\n\n### A **slide**\n\n> Released in\n> 2024. Then more\n\nScript.\n")
        body = shape(prs, 0, "body")._element
        self.assertEqual(len(body.findall(".//" + qn("a:p"))), 1)
        self.assertIsNone(body.find(".//" + qn("a:buAutoNum")))

    def test_dollar_amounts_do_not_hide_a_line_break(self):
        prs = self.pptx(SCENE.format(scene='a text "Costs $5\\nGains $6" @200,300'))
        self.assertEqual(len(shape(prs, 0, "object a")._element.findall(".//" + qn("a:p"))), 2)


class OpenDeckTest(Build):
    """build and pull while Keynote may have the deck open, with Keynote's answers stubbed."""

    def setUp(self):
        super().setUp()
        self.talk = self.write("talk.md", "## S\n\n### One\n\nScript.\n")
        self.out = talk.outputs(self.talk)
        self.out.pptx.parent.mkdir(parents=True)
        self.out.key.write_bytes(b"deck as built")
        self.out.record.write_text(talk.digest(self.out.key) + "\n")
        self.out.source_record.write_text(talk.digest(self.talk) + "\n")
        self.out.baseline.write_bytes(b"")
        self.operations = []

    def run_with(self, documents: list[str], answers: dict[str, str], *args: str) -> str:
        """The output of md-to-key ARGS on the talk, or the message it exits with, while Keynote has DOCUMENTS open and
        open-deck.applescript answers each operation as ANSWERS says. A build stops before it hands Keynote the .pptx."""
        def script(name, key, operation, *rest, seconds=180):
            self.operations.append(operation)
            return subprocess.CompletedProcess([], 0, stdout=answers.get(operation, "") + "\n", stderr="")

        with (mock.patch.object(talk, "keynote_documents", return_value=documents),
              mock.patch.object(talk, "keynote_script", side_effect=script),
              mock.patch.object(talk, "save_with_keynote")):
            try:
                return self.run_command(*args, str(self.talk))
            except SystemExit as stop:
                return str(stop.code)

    def test_a_build_closes_an_open_deck_without_unsaved_changes(self):
        output = self.run_with(["talk.key"], {"state": "saved", "close": "closed"}, "build", "--no-open")
        self.assertIn("closed talk.key in Keynote, which had no unsaved changes", output)
        self.assertEqual(self.operations, ["state", "close"])

    def test_unsaved_changes_stop_a_build_and_a_pull(self):
        for command in ("build", "pull"):
            self.assertEqual(self.run_with(["talk.key"], {"state": "unsaved"}, command),
                             f"Keynote has unsaved changes to talk.key. Save them, then {command} again.")

    def test_saved_edits_stop_a_build_before_it_asks_keynote(self):
        self.out.key.write_bytes(b"deck as edited")
        self.assertIn("changed after the last build", self.run_with(["talk.key"], {"state": "saved"}, "build"))
        self.assertEqual(self.operations, [])

    def test_another_document_with_the_deck_name_stops_a_forced_build(self):
        stop = "Keynote has talk.key open. Save and close it, then build again."
        self.assertEqual(self.run_with(["talk.key", "talk.key"], {"state": "saved"}, "build", "--force"), stop)
        self.out.key.unlink()
        self.assertEqual(self.run_with(["talk.key"], {}, "build", "--force"), stop)
        self.assertNotIn("close", self.operations)

    def test_pull_asks_only_for_the_state_of_an_open_deck_without_edits(self):
        self.assertEqual(self.run_with(["talk.key"], {"state": "saved"}, "pull"),
                         "talk.key has no edits after the last build.\n")
        self.assertEqual(self.operations, ["state"])


class KeynoteTest(Build):
    """The Keynote app that md-to-key finds among apps in a temporary folder."""

    def app(self, name: str, bundle: str):
        contents = self.folder / name / "Contents"
        contents.mkdir(parents=True)
        (contents / "Info.plist").write_bytes(plistlib.dumps({"CFBundleIdentifier": bundle}))

    def test_the_app_store_keynote_is_used_alone(self):
        self.app("Keynote.app", "com.apple.iWork.Keynote")
        self.assertEqual(talk.find_keynote([self.folder]),
                         talk.Keynote(self.folder / "Keynote.app", "com.apple.iWork.Keynote"))

    def test_keynote_creator_studio_comes_before_the_app_store_keynote(self):
        self.app("Keynote.app", "com.apple.iWork.Keynote")
        self.app("Keynote Creator Studio.app", "com.apple.Keynote")
        self.assertEqual(talk.find_keynote([self.folder]),
                         talk.Keynote(self.folder / "Keynote Creator Studio.app", "com.apple.Keynote"))

    def test_a_folder_without_keynote_stops_a_command(self):
        self.app("Keynote Viewer.app", "org.example.viewer")
        with self.assertRaises(SystemExit) as stop:
            talk.find_keynote([self.folder])
        self.assertEqual(stop.exception.code,
                         f"Keynote is not installed in {self.folder}. Install Keynote from the App Store.")


if __name__ == "__main__":
    unittest.main()
