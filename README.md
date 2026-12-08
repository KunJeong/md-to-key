# md-to-key

`md-to-key` turns one Markdown file into a Keynote deck in the style of the 2026-10 ASE talk. The file holds the whole talk: section names, slide titles, on-slide text, diagrams, equations, and the spoken script. Keynote does the final rendering, so the output is an ordinary `.key` file that can be edited by hand, and `md-to-key pull` copies those edits back into the Markdown file.

## Setup

md-to-key runs on macOS. Homebrew installs the tools it needs:

- uv installs md-to-key and Python 3.11 or later.
- poppler's `pdftoppm` and `pdfinfo` render the previews.
- JetBrainsMonoNL Nerd Font is the code font.

```bash
brew install uv poppler
brew install --cask font-jetbrains-mono-nerd-font
```

Clone the repository and install md-to-key from the clone:

```bash
git clone git@github.com:KunJeong/md-to-key.git
cd md-to-key
uv tool install --editable .
```

The install puts `md-to-key` in `~/.local/bin`, and `uv tool update-shell` adds that folder to the shell's search path. An editable install runs the code in the clone, so `git pull` updates md-to-key without reinstalling.

The build needs Keynote. md-to-key uses Keynote Creator Studio when it is installed, and the App Store Keynote otherwise. It looks for both in `/Applications` and `~/Applications`. macOS asks once for permission to let the terminal control Keynote. Keynote stops rendering while the screen is locked, so a build needs an unlocked screen. The slides also use Helvetica Neue and STIX Two, which come with macOS.

[skill/SKILL.md](skill/SKILL.md) holds the slide style and the rules for agents that write talks. Run these commands in the clone to link the skill into Claude Code's skills folder, which loads it in every project:

```bash
mkdir -p ~/.claude/skills
ln -s "$PWD/skill" ~/.claude/skills/md-to-key
```

## Commands

```bash
md-to-key build talk.md
```

`build` has Keynote import the talk, sets a 0.2-second dissolve into each step slide, and writes these files beside `talk.md`:

```
talk.md
talk.key                    the deck
.md-to-key/talk/
  talk.pptx                 the file Keynote imports
  talk.pdf
  png/slide-1.png ...       one preview per slide
  key.sha256                digest of talk.key as the build saved it
  keynote.pptx              Keynote's PowerPoint export of talk.key as the build saved it
  md.sha256                 digest of talk.md as the build read it
```

Obsidian does not list folders whose names start with a dot, so a vault shows only the talk and its deck.

When the files are written, the build opens `talk.key` in Keynote. `--no-open` leaves the deck closed.

The build refuses to overwrite `talk.key` if it changed after the last build, which means someone edited the deck by hand. [`md-to-key pull talk.md`](#editing-the-deck-in-keynote) copies those edits into `talk.md`, and `--force` discards them. The speaker may keep the deck open in Keynote while Keynote has no unsaved changes to it. The build then closes the deck before overwriting `talk.key`. While Keynote has unsaved changes to `talk.key`, the build asks for them to be saved first. The build also refuses while Keynote has another document named `talk` or `talk.key` open, because the build finds its own document by that name.

| Command | Result |
| --- | --- |
| `md-to-key pptx talk.md` | only `.md-to-key/talk/talk.pptx`, without Keynote |
| `md-to-key pull talk.md [--dry-run]` | the edits made in `talk.key`, written into `talk.md` |
| `md-to-key lint talk.md` | slides with more body lines, body words, or title lines than the stylesheet's `[lint]` table allows, footer labels that wrap, shapes off the slide or over the body text, arrows too short to show a line behind the arrowhead, slides without a script, and LaTeX commands or colors the build does not know |
| `md-to-key time talk.md [WPM]` | spoken time per slide at 130 words per minute, compared with `<!-- 1m 15s -->` checkpoints, with unnumbered slides and their checkpoints left out of the total |
| `md-to-key notes-export "Deck.key"` | the presenter notes of an open Keynote document as one Markdown file |
| `md-to-key notes-import "Deck.key" notes.md` | notes edited in that file, written back slide by slide |

## Source format

````markdown
## Motivation                                  footer label for the slides below

### **Client diversity** limits impact of single failure
> Independent implementations of the same rules

```scene
...                                            same shapes as the previous slide, joined by a dissolve
k1,k2,k3 hi                                    restyle three boxes
h1 -> n1                                       redeclare an arrow to change its style
```

Everything that is not a heading, a `>` line, or a fenced block is the script.
````

Folding the fenced blocks in the editor leaves the titles and the script, which reads as the talk from start to end. [examples/spectrum.md](examples/spectrum.md) is a complete talk.

### Sections and slide numbers

A `## ` heading starts a section, and a `### ` heading starts a slide. A level-1 heading stops the build, and so does text under a section heading that has no slide of its own.

The name of a section is the footer label of its slides. The build gives each section a slide layout named after it, and the layout carries the label. A slide added in Keynote takes the layout of the selected slide, so it shows the label of its section too.

A section heading that ends with `{.divider}` also adds a divider slide, which shows the section's name in bold in the middle of the slide:

```markdown
## Evaluation {.divider}

> Six clients over three months

The script of the divider.

### **Coverage** grows with each fork
```

The `>` lines and the script between the section heading and the first slide belong to the divider, and the `>` lines go below the name. A divider has no footer label.

The page number is Keynote's own slide number, so Keynote renumbers the slides when one is added, moved, or deleted. Keynote has no field for the number of slides, so the count after the slash is text on the slide master that each build rewrites. A slide added in Keynote shows the old count until the next build. The cover has no page number.

A section heading that ends with `{.unnumbered}` gives the section's slides no page number, and the count after the slash leaves them out. A heading with both attributes writes them in one pair of braces, as in `{.divider .unnumbered}`. Keynote numbers each slide by its position in the deck, so unnumbered sections go after every numbered slide. A numbered section after an unnumbered one stops the build. An unnumbered slide has no page number at the right of its footer, so its footer label may run to the right margin. A slide added in Keynote after an unnumbered slide takes its layout and has no page number either.

Backup slides, for example, can take one unnumbered section per question, named for the question that the section's slides answer:

```markdown
## Backups {.divider .unnumbered}

> Slides for questions

## Why not compare clients against each other? {.unnumbered}

### **Differential** testing finds disagreements, not bugs
```

### Body text

The `>` lines of a slide are its body, which goes into the body placeholder of Keynote's Title & Bullets layout. Their text is Markdown, so the slide reads in Obsidian as it does in Keynote:

```markdown
> The judgment $\Gamma \vdash e : \tau$ holds
> when $e$ has type $\tau$.
>
> - First bullet with **bold** and *italic*
> - Second bullet
>   - Nested bullet with `code`
> 1. Numbered item
> 2. Numbered item
```

| Markdown | Keynote |
| --- | --- |
| a line break inside a paragraph | a line break, Shift-Return |
| a line that holds only `<br>` | one empty line, which lint leaves out of its count of body lines |
| a blank `>` line | a new paragraph, Return |
| a blank `>` line before a list item | the paragraph gap above the item, in place of the smaller gap between items |
| `-`, `*`, or `+` and a space | a bullet |
| `1.` or `1)` and a space | a number, counting on from the first item of the list |
| an item indented under another item | the next list level |
| an indented paragraph after a blank line in a list | a paragraph inside the item above it, without a marker |

Long lines wrap at the slide margin, and tables go below the body. The slide master carries the body style of the stylesheet, so text typed into a new slide in Keynote matches.

A title wraps at the slide margin too. Each title line after the first moves the body and the tables down by one title line. Scene objects and code panels keep their coordinates. Lint reports each one that the body text overlaps.

### Inline markup

Titles, body text, scene text, and table cells take this markup:

| Markup | Result |
| --- | --- |
| `**bold**`, `*italic*` or `_italic_`, `***both***` | weight and slant |
| `` `code` `` | the code font with highlighting |
| `_{sub}` | subscript |
| `[text]{.coral}` | text in a color of the stylesheet, or in the text color of a kind, such as `{.red}` |
| `[text](https://example.org)` | text that opens the web address when clicked. Keynote underlines the link and draws it in the stylesheet's `[slide] link-color`, whatever color its text has. The text may hold any other markup except an equation. |
| `$\frac{a}{b}$` | an equation inside the line |
| `$$\sum_i x_i$$` | a display equation, when it is the whole line |
| `\n` | a line break in scene text |

### Equations

LaTeX between `$` signs becomes a Keynote equation, which Keynote renders and lets the speaker edit. A `math` object in a scene holds one display equation, written without dollar signs:

```scene
eq math "\inferrule[T-App]{\Gamma \vdash e_1 : \tau_1 \to \tau_2 \and \Gamma \vdash e_2 : \tau_1}{\Gamma \vdash e_1\ e_2 : \tau_2}" cx=960 cy=500
```

The converter reads symbols and Greek letters, scripts, `\frac`, `\sqrt`, `\sum` and the other big operators, `\left(` `\right)`, accents, `\mathbf` and the other fonts, `\text`, `\textcolor` with stylesheet colors, `\boxed`, `\hspace`, `matrix` and its bracketed forms, `cases`, `aligned`, and mathpartir's `\inferrule`. `lint` names each command it does not know, and the build writes that command as text. Keynote drops equations in table cells, so a table cell shows its LaTeX as text with sub- and superscripts.

`\inferrule[name]{premises}{conclusion}` sets the premises, separated by `\and`, above a line and the conclusion below it. The name goes right of the line in the `label-color` of the stylesheet's `[objects]` table. A rule among the premises of another rule keeps the full size, so one `math` object holds a whole derivation:

```scene
d math "\inferrule[if0-t]{\inferrule[num]{ }{0 \Downarrow 0} \and \inferrule[num]{ }{1 \Downarrow 1}}{\mathsf{if0}\ 0\ 1\ 2 \Downarrow 1}" cx=960 cy=500
```

proof.sty's `\infer[name]{conclusion}{premises}` gives the same rule.

### Scene lines

Each line creates an object or updates the one with the same ID.

```
ID[,ID] [KIND] ["TEXT"] [@X,Y] [WxH] [FLAGS] [key=value ...]
-ID[,ID]                                 remove objects and their arrows
A[,A] -> B[,B] [STYLE ...] [key=value]   arrow; arrows on one line share one bend
A -- B                                   line without a head
```

Coordinates are Keynote points on a 1920 x 1080 slide, measured from the top left. A box without `WxH` takes the size of its text, so text never shrinks to fit.

The kinds and the arrow styles come from the [stylesheet](#stylesheet). The house style has these kinds:

| Kinds | Look |
| --- | --- |
| `box` | gray rounded box, the default |
| `hi` | coral outline on salmon, for the part being discussed |
| `solid`, `blue`, `azure` | filled boxes such as Reject and Next state |
| `frame` | outline only, gray label at the top |
| `text`, `note`, `label`, `dim`, `red` | text without a box: black, gray, black medium, light gray, coral |
| `mark` | square highlight laid over text, placed with `on=ID match="substring"`, or over lines of a code panel with `on=ID line=N-M` |
| `infer` | inference rule in the code font: premise lines, a bar, the conclusion, and `label="name"` right of the bar |
| `math` | a display equation in LaTeX, such as an inference rule written with `\inferrule` |

The arrow styles are `hi`, coral, and `dots`, coral and dotted. An arrow without a style word is gray.

Flags: `mono` (code font with highlighting), `square`, `top`, `left`, `bold`.

The last line of an `infer` object is its conclusion, and the lines above it are its premises. An object with one line is an axiom, with the bar above the line. The bar is as wide as the object, so a rule whose premises are other `infer` objects sets `WxH` to span them.

Placement keys: `right-of=`, `left-of=`, `below=`, `above=` with `gap=`, `in=FRAME`, `cx=`, `cy=`. Any kind placed with `on=ID match="substring"` becomes a highlight over that text, so `m hi-blue on=code match="x"` marks in another color. On a code panel, `line=N` looks for the substring in line N only, and `line=N` or `line=N-M` without `match=` covers whole lines, from their leftmost character to the end of the longest one.

Arrow keys: `out=SIDE[:pos]`, `in=SIDE[:pos]`, `bend=N`. A side is `left`, `right`, `top`, or `bottom`, and `pos` is a fraction of the side or an absolute coordinate.

### Arrows

An arrow becomes a Keynote connection line when Keynote routes the line the way md-to-key draws it. A connection line stays attached to its objects when the speaker drags them in Keynote, and Keynote routes it again. The build gives each connection line the `gap` of its arrow style between its ends and its objects.

Keynote decides the route of a connection line itself. It runs a straight line between the centers of two objects, and it leaves and enters an object through the middle of a side. It keeps a vertical route only between objects whose horizontal extents overlap. An arrow that Keynote would route differently is drawn as a fixed path instead:

- a straight arrow between objects whose centers do not line up
- a vertical arrow between objects side by side, such as a fan-out to boxes beyond the ends of its source
- an arrow that leaves or enters at `pos`, a point along a side
- an arrow to or from an `infer` object, which is several shapes

A fixed path stays where it is when a box is dragged in Keynote, and the next build routes it again.

An arrowhead is 30 pt long on the default 6 pt line. Lint reports an arrow whose last straight part, from its last corner or its start to its head, is shorter than the stylesheet's `[lint] arrow-length`, 60 pt by default. Two objects that a straight arrow joins therefore need 84 pt between them: 60 pt of arrow and the 12 pt gap at each end. Arrows that leave one point bend halfway to the nearest object they enter, so a `bend=N` near their source gives each branch more length. Keynote routes a connection line out of the sides of its source when the part before the bend is shorter than 22 pt, so keep that part longer.

### Code panels

````markdown
```python {#pyspec @93,414 caption="PySpec" numbers}
if prev_bal * 3 >= total_bal * 2:
```
````

The panel is highlighted with the colors of the stylesheet's `[code]` table. `numbers` puts line numbers in a gutter left of the code, with a thin line between the numbers and the code. A stylesheet with `numbers = true` in its `[code]` table gives every panel line numbers, and `!numbers` leaves them off one panel. A scene line `m mark on=pyspec match="total_bal * 2:"` draws the highlight box over that substring, and `m mark on=pyspec line=1` over the whole line.

A kind named in the braces sets the size of the panel's code. With `[kinds.small-code]` and `size = 39` in a talk stylesheet, `{#pyspec small-code @93,414}` is a smaller panel. The caption, the padding, the line spacing, the corners, the gutter, and the marks scale with the code, so the panel keeps its proportions. A panel takes only the `size` of its kind, and a kind without a size leaves the panel at the size of `[code]`.

### Cover

```markdown
---
title: "SpecTrum: Specification-Guided Differential Fuzzing for Ethereum Consensus Clients"
---

> Seokhun Jeong, Sukyoung Ryu

The script for the cover.
```

A `title` property in the front matter adds a cover slide before the first slide. The part of the title up to the first colon gets its own gray line, and the rest wraps in black. The `>` lines and the script before the first heading belong to the cover, and the `>` lines form the byline. The cover has no footer and no page number. Other properties, such as Obsidian's `tags`, are ignored.

### Tables

```markdown
| Method | Cases |
| --- | ---: |
| Random | 12 |
| ==SpecTrum (this work)== | ==27== |
```

A Markdown table becomes a Keynote table, so its cells, rows, and columns can be edited in Keynote. The table goes below the body text at the left margin, and each column is as wide as its widest cell. The header is bold above a black rule, and a gray rule follows every row. The delimiter row sets the alignment of each column. A cell written as `==text==` gets the fill of the kind that the stylesheet's `[table] highlight` names, and `<br>` breaks a line inside a cell.

A table whose header cells are all empty, such as `|  |  |`, has no header row. Every row of that table is regular text above a gray rule.

A last row in which every cell with text is wholly bold, such as `| **Total** | **39** | |`, is a total row. A black rule like the one under the header goes above it. A last row with a regular cell, such as `| **Total** | 39 | |`, stays an ordinary row.

## Stylesheet

[src/md_to_key/style.toml](src/md_to_key/style.toml) holds every color, font, size, and spacing of the deck, and the look of each kind and arrow style. Its comments describe each setting. A talk can name a second stylesheet in its front matter:

```markdown
---
style: talk.style.toml
---
```

md-to-key reads that file, relative to the talk, on top of the house style, so the file holds only what it adds or changes. A new kind starts from the look of the kind it `extends`, and a new color gets a name that kinds and `[text]{.name}` spans can use:

```toml
[colors]
mint = "#00C8A0"

[kinds.hi-blue]
extends = "hi"
fill = "sky"
line = "azure"

[kinds.small-note]
extends = "note"
size = 36

[arrows.blue]
color = "azure"
```

```scene
a hi-blue "Blue highlight" @200,300
n small-note "a smaller note" below=a
a -> b blue
```

A kind sets `fill`, `fill-alpha`, `line`, `line-width`, `line-dash`, `radius`, `color`, `face`, `size`, `align`, `anchor`, `inset`, and the switches `mono`, `rule`, and `math`. An arrow style sets `color`, `width`, `dash`, `head`, and `gap`. A misspelled setting, an unknown color, or a kind that extends a missing kind stops the build with an error that names the stylesheet and the setting.

## Editing the deck in Keynote

`md-to-key pull talk.md` copies the edits made in `talk.key` into `talk.md`. It prints each change it writes:

```
slide 1   title   -> Pull copies **every** edit   line 7
slide 1   body    2 lines -> 3 lines   line 9
slide 1   doc    "Document" -> "Spec **document**"   line 14
slide 1   impl   box -> teal-box   line 16
slide 1   arrow doc -> impl  default -> hi   line 18
slide 3   split  @1552,907 -> @1511,894   line 70
updated talk.md
```

The build names every shape after its source, such as `md-to-key object k1`, and Keynote keeps these names through editing. pull compares the deck with `keynote.pptx` from the last build and writes each difference in the form the talk already uses:

| Edit in Keynote | Change in the talk |
| --- | --- |
| title text | the `### ` heading, with `**bold**` and the other markup |
| divider title and the lines below it | the `## ` heading of its section and the divider's `>` lines |
| cover title and byline | the `title` property and the cover's `>` lines |
| body text, bullets, numbers, list levels, line breaks, and the gaps above list items | the `>` lines |
| presenter notes | the paragraphs of the script that changed |
| code in a code panel | the lines of the code block |
| table cells, rows, and highlighted cells | the Markdown table |
| text of a scene object | its `"TEXT"`, with markup and LaTeX |
| fill, outline color, width, and dash, corner radius, text color, font, size, and alignment of a scene object | its kind |
| color, width, dash, and arrowhead of an arrow | its style words, and `--` for an arrow without a head |
| a moved or resized scene object or code panel | its position and size tokens |

A style edit matches a kind of the stylesheet when one has that look, and a whole text set in bold becomes the `bold` flag. When no kind has the new look, pull asks for a name and adds a kind that extends the object's kind with the changed settings. It adds the kind to the talk's own stylesheet, or to the house style when the talk names none:

```
slide 1   impl  no kind looks like box with fill #00C8A0, line none.
  Name a new kind for talk.style.toml, or press Return to skip: teal-box
  added [kinds.teal-box] to talk.style.toml
```

A font that the stylesheet lacks gets a face in `[fonts]` beside the new kind, with the font file that fontconfig's `fc-match` finds. pull asks only when it runs in a terminal. Elsewhere it lists the edit under `not carried over`, and a new arrow style works the same way.

Positions keep the form of their scene line:

- An object placed with `@X,Y` gets new coordinates. A resized object gets `WxH`, so its size no longer follows its text.
- An object placed with `right-of=`, `left-of=`, `below=`, or `above=` keeps its relation. A move along the relation changes `gap=`, and a move across it sets `cx=` or `cy=`. A move of an object placed with `in=` sets `cx=` or `cy=`.
- Code panels, inference rules, and equations keep the size their text gives them, so pull copies only their position. An object whose text changed takes its size from the new text in the next build.
- A change goes into the line that set the value when that line is on the same slide and names only that object. Otherwise it goes into the slide's last line for that object, or into a new line at the end of the slide's scene. Earlier slides keep their look. A later slide that shares the scene through `...` gets a line too when Keynote still shows the old value there.

pull lists the edits it cannot copy under `not carried over`. These include added or deleted shapes and slides, the text and style of inference rules, code captions, moved titles and body text, hand-edited arrows and marks, transitions, and styles that no kind has. pull reads the slides and not their layouts, so it neither copies nor lists an edit to a layout, such as a section label. An arrow or mark that nobody edited follows its boxes in the next build. When the list is empty, pull records `talk.key` as matching `talk.md`, so the next `md-to-key build talk.md` runs without `--force`. Otherwise, copy the listed edits by hand and build with `--force`.

pull refuses when `talk.md` changed after the last build, because it writes into the talk as that build read it. pull reads a deck that Keynote has open with no unsaved changes, and leaves the deck open. It refuses while Keynote has unsaved changes to `talk.key`, or another document named `talk` or `talk.key` open. `--dry-run` prints the edits without writing `talk.md` or a stylesheet.

## Tests

The tests check the `.pptx` that a build hands Keynote, lint, and pull on two saved Keynote exports, so they run without Keynote. Run them with the interpreter that md-to-key is installed with:

```bash
~/.local/share/uv/tools/md-to-key/bin/python -m unittest discover tests
```

## Known limits

- Keynote imports a box with text as a group of the box and a text box, so editing the text in Keynote takes a double click into the group.
- The build gives Keynote each equation as Office Math, the form a PowerPoint file holds, and Keynote converts it into its own equation. Keynote's equation editor may therefore show a source other than the LaTeX in the talk. pull writes an edited equation back as LaTeX that it reads from Keynote's export.
- Keynote draws no box for `\boxed` and shows only its content.
- Keynote centers a rule among the premises of another `\inferrule` on the other premises. A premise beside a rule that has premises of its own therefore sits higher than the rule's conclusion, where mathpartir would set the two on one line.
- Images are not supported.
- Keynote rejects the default template of python-pptx as an invalid file. `src/md_to_key/assets/basic-white.pptx` is a blank deck exported by Keynote, and the build starts from it.
