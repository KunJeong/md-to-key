---
name: md-to-key
description: Write, revise, and build talks with md-to-key, which compiles one Markdown file (slide titles, on-slide text, scene diagrams, equations, code panels, and the spoken script as presenter notes) into a Keynote deck in the house style. Use when asked to write or edit a talk or slide deck in md-to-key Markdown, to build, lint, or time one, or to turn an existing deck into one.
---

# md-to-key

A talk is one Markdown file. This skill's folder is a link to the folder `skill/` in the md-to-key repository, and `realpath` on the skill's folder prints where the repository is. The repository's `README.md` documents the source format, the commands, and the files a build writes. Read it before writing scene lines.

The deck is built from the talk file, so edit the talk file and never the generated `.pptx` or `.key`.

## Division of work

The speaker owns the script, the order of ideas, and the style. The agent owns scene lines, coordinates, and checking the rendered slides. Every color, font, and size comes from the repository's stylesheet, `src/md_to_key/style.toml`, and from the talk's own stylesheet when its front matter names one. Use the kinds and arrow styles the stylesheets define. To get a look they do not give, ask the speaker for the kind or color to add, and never edit a stylesheet unasked.

The talk holds slides, the script, and visible footnotes, with no comments. The source or evidence of each claim, number, and excerpt on a slide goes in a separate file beside the talk, under the slide's title. Update the entry when you change the claim, and delete the slide's entries when you drop the slide.

Before you drop or replace a slide, save a copy of the talk in a folder `archive/` beside it. Then delete the slide's script and every comment that the change made outdated.

## Slide rules

- A section is a `## ` heading and a slide is a `### ` heading. End a section heading with `{.divider}` only for a section that the speaker wants announced by its own slide, such as Backups.
- Put backup slides after the last slide of the talk, in one section per question they answer. Name each such section for its question, and end its heading with `{.unnumbered}`. A divider that introduces the backup slides ends with `{.divider .unnumbered}`.
- One idea per slide, stated as a sentence in the title, with the key phrase in `**bold**`.
- A title takes at most 2 lines. A second line moves the body and the tables down by one title line. The scene keeps its coordinates.
- At most 3 body lines and 25 body words. The script carries the detail.
- To add space under a body line, write a `>` line that holds only `<br>` below it. It adds one empty line, which the limit does not count.
- Prefer one diagram over several text boxes. Place shapes freely on the canvas where the explanation needs them, not on a grid or in a vertical stack.
- To present a diagram in stages, write the next slide with `...` as the first scene line and change only what the speaker talks about next. Mark the current part with `hi` and return earlier parts to `box`.
- Shapes keep their positions across the slides of a build. A slide that continues the figure of the slide before it keeps that slide's title and adds one point, highlighted when the point is new.
- A highlight shows the one place to look, mostly on a slide that builds a large figure in stages. The highlights are the kinds `hi`, `mark`, `red`, and `solid`, the arrow style `hi`, and `\textcolor{coral}` in LaTeX. A slide that shows several things at the same level uses `box`, `text`, `note`, and `label` throughout, and a closing statement at the bottom of a slide is plain `text`.
- Put text that a box or a table holds only as sentences in `>` body lines. Keep a box where an arrow or a later slide of the build relates it to other shapes.
- Put code in code panels. A slide that sets several excerpts side by side gives each panel a smaller kind from the talk's stylesheet, as in `{#r small-code @99,240}`, and keeps the code out of frames.
- When several slides discuss the same code, show it in one panel with line numbers, in the same place on each slide. Notes then name parts of the code by line number.
- Highlight code with `mark on=ID match="..."`, or whole lines with `mark on=ID line=N-M`, never with a hand-placed rectangle.
- md-to-key leaves out an arrow that starts or ends at a code panel, without an error. Draw such an arrow from or to a `mark` on the code.
- Give each quote, and each excerpt from a real document or source file, its source in a footnote. Mark the quote with a superscript number such as `¹`, and write the footnote in a footnote kind of the talk's stylesheet. Link the footnote's text to the source with `[text](url)`, and keep the superscript number outside the link. Link a GitHub file at a fixed commit and the cited lines.
- Mark unfinished content on a slide with `[TODO]{.red}`, and a question that the talk leaves open with `[OPEN]{.red}`.
- Write math as LaTeX: `$...$` inside text, and a `math` object for a display equation in a diagram. Write an inference rule or a derivation as a `math` object with mathpartir's `\inferrule[name]{premises}{conclusion}`, with `\and` between premises.

## Editing while the speaker types

The speaker may keep typing in `TALK.md` in Obsidian while you work. Obsidian saves the speaker's typing every few seconds, so an edit written straight into `TALK.md` can be overwritten, or can fail because the file changed after you read it. Never edit `TALK.md` directly, and never ask the speaker to stop typing. Edit a copy, and merge the copy into the speaker's text at the end.

Keep the copies, and every other temporary file such as a preview of one slide, in the folder `.md-to-key/` beside the talk. md-to-key writes its builds there, so a vault that tracks the talk in git ignores that folder, and Obsidian does not list it. A copy written next to the talk would be committed with the vault.

1. Before the first edit, copy the talk twice into `.md-to-key/`. If the talk's front matter names a stylesheet with `style:`, link that file into `.md-to-key/` under the same name, because a copy reads its stylesheet from its own folder. `STYLE.toml` below stands for that name.

   ```bash
   mkdir -p .md-to-key
   cp TALK.md .md-to-key/TALK.base.md
   cp TALK.md .md-to-key/TALK.agent.md
   ln -sf ../STYLE.toml .md-to-key/STYLE.toml
   ```

   In a folder that git tracks, check that git ignores the copies with `git check-ignore -q .md-to-key/TALK.agent.md`. If the check fails, tell the speaker before you go on, because git would record every copy.

2. Make every edit in `.md-to-key/TALK.agent.md`. Check it with the steps under [After every change](#after-every-change), run on that copy, and build it with `md-to-key build --no-open .md-to-key/TALK.agent.md` so that its deck stays closed. Its previews are in `.md-to-key/.md-to-key/TALK.agent/png/`.
3. Merge your edits into a snapshot of the speaker's current text:

   ```bash
   cp TALK.md .md-to-key/TALK.speaker.md
   git merge-file -p .md-to-key/TALK.speaker.md .md-to-key/TALK.base.md .md-to-key/TALK.agent.md > .md-to-key/TALK.merged.md
   ```

   - Exit code 0 means the merge is clean. Replace the talk only if the speaker saved nothing since the snapshot, and otherwise run step 3 again:

     ```bash
     cmp -s TALK.md .md-to-key/TALK.speaker.md && cp .md-to-key/TALK.merged.md TALK.md
     ```

   - A positive exit code is the number of places where the speaker and you changed the same lines, which `TALK.merged.md` marks with `<<<<<<<` and `>>>>>>>`. Leave `TALK.md` alone. Show the speaker each conflict, and ask which text to keep. Write the chosen text in place of each marked conflict in `.md-to-key/TALK.merged.md`, then run `mv .md-to-key/TALK.merged.md .md-to-key/TALK.agent.md` and `mv .md-to-key/TALK.speaker.md .md-to-key/TALK.base.md`, and run step 3 again.

4. Build `TALK.md`, and check it as under [After every change](#after-every-change).
5. Delete the copies, the stylesheet link and the build of your copy:

   ```bash
   rm -f .md-to-key/TALK.base.md .md-to-key/TALK.agent.md .md-to-key/TALK.speaker.md .md-to-key/TALK.merged.md .md-to-key/TALK.agent.key .md-to-key/STYLE.toml
   rm -rf .md-to-key/.md-to-key/TALK.agent
   ```

## After every change

1. Run `md-to-key build TALK.md` and fix every `error:` line.
2. Read each changed slide in `.md-to-key/TALK/png/` beside the talk file and check overlaps, crossing arrows, and text that runs off a box.
3. Treat each `lint:` line as a defect unless the speaker accepted it.
4. Run `md-to-key time TALK.md` when the script changes and report slides that move a checkpoint by more than 15 seconds.

The build refuses to overwrite `TALK.key` when the speaker edited it after the last build. Tell the speaker, and ask whether to copy those edits into the talk file or to discard them. To copy them, run `md-to-key pull TALK.md`, which writes edited text, styles, moves, and resizes into the talk. pull asks for the name of a new kind only in a terminal, so from an agent it lists a style that no kind has under `not carried over`. Show the speaker each edit listed there, and ask whether to add a kind for a new style. Copy the edits the speaker keeps into the talk file by hand. Pass `--force` only after every listed edit is copied or the speaker chose to discard it.

A build opens `TALK.key` in Keynote as its last step. The build and pull work while the deck is open, as long as Keynote has no unsaved changes to the deck. Both refuse while Keynote has unsaved changes to `TALK.key`, or another document named `TALK` or `TALK.key` open. Ask the speaker to save the changes or to close the other document. Never close or save `TALK.key` yourself. Never close or save another Keynote document that the build did not open.

Keynote stops rendering while the screen is locked, and a build then stops with a message that says so. Ask the speaker to unlock the screen.
