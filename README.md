# md-to-key

`md-to-key` turns one Markdown file into a Keynote deck in the style of the 2026-10 ASE talk. The file holds the whole talk: section names, slide titles, on-slide text, diagrams, and the spoken script. Keynote does the final rendering, so the output is an ordinary `.key` file that can be edited by hand.

## Setup

```bash
uv tool install --editable ~/Code/1_resources/md-to-key
```

The install puts `md-to-key` in `~/.local/bin`. An editable install runs the code in this folder, so changes here apply without reinstalling.

The build needs Keynote (the path is `KEYNOTE_APP` in `src/md_to_key/talk.py`), Helvetica Neue, JetBrainsMonoNL Nerd Font in `~/Library/Fonts`, and `pdftoppm` from poppler. macOS asks once for permission to let the terminal control Keynote.

[skill/SKILL.md](skill/SKILL.md) holds the rules for agents that write talks. Link it into Claude Code's skills folder to load it in every project:

```bash
ln -s ~/Code/1_resources/md-to-key/skill ~/.claude/skills/md-to-key
```

## Commands

```bash
md-to-key build talk.md
```

`build` has Keynote import the talk, sets Magic Move between step slides, and writes these files beside `talk.md`:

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

The build refuses to overwrite `talk.key` if it changed after the last build, which means someone edited the deck by hand. [`md-to-key pull talk.md`](#editing-the-deck-in-keynote) copies moved and resized shapes into `talk.md`, and `--force` discards the edits. The build also refuses while Keynote has a document named `talk` or `talk.key` open, because the build finds its own document by that name.

| Command | Result |
| --- | --- |
| `md-to-key pptx talk.md` | only `.md-to-key/talk/talk.pptx`, without Keynote |
| `md-to-key pull talk.md [--dry-run]` | shapes moved or resized in `talk.key`, written into the scene lines of `talk.md` |
| `md-to-key lint talk.md` | slides with more than 3 body lines or 25 words, titles that wrap, shapes off the slide, slides without a script |
| `md-to-key time talk.md [WPM]` | spoken time per slide at 130 words per minute, compared with `<!-- 1m 15s -->` checkpoints |
| `md-to-key notes-export "Deck.key"` | the presenter notes of an open Keynote document as one Markdown file |
| `md-to-key notes-import "Deck.key" notes.md` | notes edited in that file, written back slide by slide |

## Source format

````markdown
# Motivation                                   footer label for the slides below

## **Client diversity** limits impact of single failure
> Independent implementations of the same rules

```scene
...                                            same shapes as the previous slide, joined by Magic Move
k1,k2,k3 hi                                    restyle three boxes
h1 -> n1                                       redeclare an arrow to change its style
```

Everything that is not a heading, a `>` line, or a fenced block is the script.
````

Folding the fenced blocks in the editor leaves the titles and the script, which reads as the talk from start to end. [examples/spectrum.md](examples/spectrum.md) is a complete talk.

### Scene lines

Each line creates an object or updates the one with the same ID.

```
ID[,ID] [KIND] ["TEXT"] [@X,Y] [WxH] [FLAGS] [key=value ...]
-ID[,ID]                                 remove objects and their arrows
A[,A] -> B[,B] [hi|dots] [key=value]     arrow; arrows on one line share one bend
A -- B                                   line without a head
```

Coordinates are Keynote points on a 1920 x 1080 slide, measured from the top left. A box without `WxH` takes the size of its text, so text never shrinks to fit.

| Kinds | Look |
| --- | --- |
| `box` | gray rounded box, the default |
| `hi` | coral outline on salmon, for the part being discussed |
| `solid`, `blue`, `azure` | filled boxes such as Reject and Next state |
| `frame` | outline only, gray label at the top |
| `text`, `note`, `label`, `dim`, `red` | text without a box: black, gray, black medium, light gray, coral |
| `mark` | square highlight laid over text, placed with `on=ID match="substring"` |
| `infer` | inference rule in the code font: premise lines, a bar, the conclusion, and `label="name"` right of the bar |

Flags: `mono` (code font with highlighting), `square`, `top`, `left`, `bold`.

The last line of an `infer` object is its conclusion, and the lines above it are its premises. An object with one line is an axiom, with the bar above the line. The bar is as wide as the object, so a rule whose premises are other `infer` objects sets `WxH` to span them.

Placement keys: `right-of=`, `left-of=`, `below=`, `above=` with `gap=`, `in=FRAME`, `cx=`, `cy=`.

Arrow keys: `out=SIDE[:pos]`, `in=SIDE[:pos]`, `bend=N`. A side is `left`, `right`, `top`, or `bottom`, and `pos` is a fraction of the side or an absolute coordinate.

Inline markup in any text: `**bold**`, `` `code` ``, `_{subscript}`, and `\n` for a line break.

### Code panels

````markdown
```python {#pyspec @93,414 caption="PySpec" numbers}
if prev_bal * 3 >= total_bal * 2:
```
````

The panel is highlighted with the deck's colors: keywords `#0076BA`, names and constants `#004D7F`, brackets `#929292`, line numbers `#D5D5D5`. A scene line `m mark on=pyspec match="total_bal * 2:"` draws the highlight box over that substring.

### Cover

```markdown
---
title: "SpecTrum: Specification-Guided Differential Fuzzing for Ethereum Consensus Clients"
---

> Seokhun Jeong, Sukyoung Ryu

The script for the cover.
```

A `title` property in the front matter adds a cover slide before the first slide. The part of the title up to the first colon gets its own gray line, and the rest wraps in black. The `>` lines and the script before the first slide heading belong to the cover, and the `>` lines form the byline. The cover has no footer and no page number. Other properties, such as Obsidian's `tags`, are ignored.

### Tables

```markdown
| Method | Cases |
| --- | ---: |
| Random | 12 |
| ==SpecTrum (this work)== | ==27== |
```

A Markdown table becomes a Keynote table with one header row, so its cells, rows, and columns can be edited in Keynote. The table goes below the body text at the left margin, and each column is as wide as its widest cell. The header is bold above a black rule, and a gray rule follows every row. The delimiter row sets the alignment of each column. A cell written as `==text==` gets the salmon fill that marks the part being discussed, and `<br>` breaks a line inside a cell.

## Editing the deck in Keynote

`md-to-key pull talk.md` copies the scene objects and code panels moved or resized in `talk.key` into the scene lines of `talk.md`. It prints each line it changes:

```
slide 3   a1     gap=6 -> gap=26   line 64
slide 3   split  @1552,907 -> @1511,894   line 70
slide 7   tb     @87,626 -> @107,626   line 165 (new)
slide 8   tb     @107,626 -> @87,626   line 179 (new)
updated talk.md
```

The build names every shape after its source, such as `md-to-key object k1`, and Keynote keeps these names through editing. pull compares the deck with `keynote.pptx` from the last build and writes each difference in the form the scene line already uses:

- An object placed with `@X,Y` gets new coordinates. A resized object gets `WxH`, so its size no longer follows its text.
- An object placed with `right-of=`, `left-of=`, `below=`, or `above=` keeps its relation. A move along the relation changes `gap=`, and a move across it sets `cx=` or `cy=`. A move of an object placed with `in=` sets `cx=` or `cy=`.
- Code panels and inference rules keep the size their text gives them, so pull copies only their position.
- A change goes into the line that set the value when that line is on the same slide and names only that object. Otherwise it goes into the slide's last line for that object, or into a new line at the end of the slide's scene. Earlier slides keep their layout. A later slide that shares the scene through `...` gets a line too when Keynote still shows the old layout there.

pull lists the edits it cannot copy under `not carried over`. These include edited text and styles, added or deleted shapes and slides, moved titles and body text, hand-edited arrows and marks, transitions, and presenter notes. An arrow or mark that nobody edited follows its boxes in the next build. When the list is empty, pull records `talk.key` as matching `talk.md`, so the next `md-to-key build talk.md` runs without `--force`. Otherwise, copy the listed edits by hand and build with `--force`.

pull refuses when `talk.md` changed after the last build, because it writes into the talk as that build read it. It also refuses while Keynote has `talk.key` open. `--dry-run` prints the edits without writing `talk.md`.

## Fixed style

Font sizes are constants, not options: titles 78 pt with -3% character spacing, text 48 pt, code 45 pt, section label 42 pt, page number 36 pt. Colors come from Keynote's standard palette as used in the ASE deck. Changing the style means editing the constants at the top of `src/md_to_key/talk.py`.

## Known limits

- Arrows are open paths, not Keynote connection lines. They stay where they are when a box is dragged in Keynote, and an arrow whose route changes between two steps bends oddly during Magic Move.
- Images are not supported.
- Keynote rejects the default template of python-pptx as an invalid file. `src/md_to_key/assets/basic-white.pptx` is a blank deck exported by Keynote, and the build starts from it.
