---
name: md-to-key
description: Write, revise, and build talks with md-to-key, which compiles one Markdown file (slide titles, on-slide text, scene diagrams, equations, code panels, and the spoken script as presenter notes) into a Keynote deck in the house style. Use when asked to write or edit a talk or slide deck in md-to-key Markdown, to build, lint, or time one, or to turn an existing deck into one.
---

# md-to-key

A talk is one Markdown file. [README.md](/Users/kunjeong/Code/1_resources/md-to-key/README.md) documents the source format, the commands, and the files a build writes. Read it before writing scene lines.

The deck is built from the talk file, so edit the talk file and never the generated `.pptx` or `.key`.

## Division of work

The speaker owns the script, the order of ideas, and the style. The agent owns scene lines, coordinates, and checking the rendered slides. Every color, font, and size comes from the stylesheet, `src/md_to_key/style.toml`, and from the talk's own stylesheet when its front matter names one. Use the kinds and arrow styles the stylesheets define. To get a look they do not give, ask the speaker for the kind or color to add, and never edit a stylesheet unasked.

## Slide rules

- A section is a `## ` heading and a slide is a `### ` heading. End a section heading with `{.divider}` only for a section that the speaker wants announced by its own slide, such as Backups.
- Put backup slides after the last slide of the talk, in one section per question they answer. Name each such section for its question, and end its heading with `{.unnumbered}`. A divider that introduces the backup slides ends with `{.divider .unnumbered}`.
- One idea per slide, stated as a sentence in the title, with the key phrase in `**bold**`.
- At most 3 body lines and 25 body words. The script carries the detail.
- Prefer one diagram over several text boxes. Place shapes freely on the canvas where the explanation needs them, not on a grid or in a vertical stack.
- To present a diagram in stages, write the next slide with `...` as the first scene line and change only what the speaker talks about next. Mark the current part with `hi` and return earlier parts to `box`.
- Highlight code with `mark on=ID match="..."`, or whole lines with `mark on=ID line=N-M`, never with a hand-placed rectangle.
- Write math as LaTeX: `$...$` inside text, and a `math` object for a display equation in a diagram. Write an inference rule or a derivation as a `math` object with mathpartir's `\inferrule[name]{premises}{conclusion}`, with `\and` between premises.

## After every change

1. Run `md-to-key build TALK.md` and fix every `error:` line.
2. Read each changed slide in `.md-to-key/TALK/png/` beside the talk file and check overlaps, crossing arrows, and text that runs off a box.
3. Treat each `lint:` line as a defect unless the speaker accepted it.
4. Run `md-to-key time TALK.md` when the script changes and report slides that move a checkpoint by more than 15 seconds.

The build refuses to overwrite `TALK.key` when the speaker edited it after the last build. Tell the speaker, and ask whether to copy those edits into the talk file or to discard them. To copy them, run `md-to-key pull TALK.md`, which writes edited text, styles, moves, and resizes into the talk. pull asks for the name of a new kind only in a terminal, so from an agent it lists a style that no kind has under `not carried over`. Show the speaker each edit listed there, and ask whether to add a kind for a new style. Copy the edits the speaker keeps into the talk file by hand. Pass `--force` only after every listed edit is copied or the speaker chose to discard it.

A build opens `TALK.key` in Keynote as its last step. The next build closes the deck again if the speaker has not edited the deck. The build refuses while Keynote has `TALK.key` open with edits, or another document named `TALK` or `TALK.key`. pull refuses while Keynote has any document with those names open. Ask the speaker to close the document. Never close or save `TALK.key` yourself. Never close or save another Keynote document that the build did not open.

Keynote stops rendering while the screen is locked, and a build then stops with a message that says so. Ask the speaker to unlock the screen.
