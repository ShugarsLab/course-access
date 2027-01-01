# Tools

This page collects Python scripts that support the guide's accessibility work. The scripts can be run by a person or handed to an [AI assistant](../ai-assistant/assistant-instructions.md) along with the guide.

These tools save time on the parts of remediation that are tedious to check manually, and the converter builds a Word companion that would take hours to make by hand. They report what is present and flag what looks wrong by following fixed rules, so the same deck always gives the same result.

## Install

To run the scripts yourself, or with an AI assistant that works on your computer, you need Python 3.9 or later (a Mac's built-in `python3` is 3.9). In a terminal, from this folder:

```
python3 -m pip install -r requirements.txt
```

On Windows, Python's command is usually `python` or `py` rather than `python3` (`py -m pip install -r requirements.txt`), wherever this README says `python3`. Keep the scripts together in this folder, since they use each other: run them from here, or as `python3 tools/name.py` from the repository's top folder. Python's isolated mode (`-I`) works too, but it can't see packages installed with `--user`.

An assistant that runs code in its own environment, in the cloud, needs these packages there instead; whether it has them, or can install them, depends on the tool. An assistant that can run code can run these scripts, read their output, and flag follow-up items for the instructor to review.

## Available scripts
The scripts are grouped into categories by use: (1) a converter to create the Word companion, (2) checks, (3) fixes, (4) tools for readings, and (5) helper scripts. Most scripts have a longer description below.


### Word companion

| Script | When | What it does |
|---|---|---|
| `pptx2word.py` | After the deck is remediated ([Word companion](../guide/word-companion.md)) | Turns a remediated .pptx into a text-only Word document with live equations. Calls the modules in `word_companion/` |
| `companion_check.py` | After any hand edits ([Checking it](../guide/word-companion.md#checking-it)) | Flags what a listener would trip over in a finished companion: headings, tables, empty paragraphs, signs as typed |

### Check the accessibility of a file

Report only: nothing they read is changed.

| Script | When | What it does |
|---|---|---|
| `check_deck.py` | Before the pass, and again on the finished deck | Runs `alt_audit.py`, `triage.py`, `order.py check`, `contrast.py`, `equations.py` and `file_check.py`, one after another |
| `reuse.py` | [Before you start](../guide/slides.md#before-you-start) | Finds the slides and pictures in a new deck already remediated in an earlier one |
| `alt_audit.py` | Before you start; stages 2 and 3 | Flags pictures with missing or placeholder alt text (a file name, "Image", a draft of PowerPoint's own), possible decoration, review labels left in descriptions, lines and arrows described as drawings, highlight boxes marked decorative, real tables with alt text or no header row, descriptions that lead into the next words, animated GIFs, videos, and bullets that are pictures |
| `picture_sheet.py` | [Stage 3](../guide/slides.md#3-draft-and-review), before drafting and at review | Shows every picture as it looks on its slide and on its own, beside its description and decorative flag, in one page, which `--one-file` makes a single file to share |
| `triage.py` | [Stage 1](../guide/slides.md#1-structure) | Lists slides needing a structural fix: a build that covers its own content, loose figure pieces, no title or one marked decorative |
| `contrast.py` | [Stage 2](../guide/slides.md#2-plan) | Measures each piece of text's contrast against what is behind it (4.5:1 for all text, by default), and lists the failures by slide |
| `order.py` | [Stage 4](../guide/slides.md#4-reading-order-and-decorative) | Checks reading order (title first, side-by-side panels left to right, text above before text below), records it to show what changed, and lists text that a change left covered |
| `equations.py` | [Stage 2](../guide/slides.md#2-plan), and [Ship](../guide/slides.md#ship) before and after the export ([E19](../guide/equations.md#e19)) | Counts a deck's equations, which most checkers can't see; flags a lone symbol in a sentence stored as an equation ([E15](../guide/equations.md#e15)); compares their readings in the exported PDF with drafted ones |
| `file_check.py` | After any script or assistant edits a deck | Looks for damage that makes PowerPoint repair a deck, or stops it from saving one, and that a render doesn't show |
| `compare_deck_text.py` | Before each hand-back, and once the companion is built | Lists the words left out, changed or added between two copies of a deck, or between a deck and its Word companion |
| `pdf_audit.py` | [Ship](../guide/slides.md#ship) | Lists what is tagged in a PDF (language, title, headings, figures and formulas, and their alt text), lists equation readings in full, and flags mechanical problems; for readings, `--route` proposes [which route to take](../guide/readings.md#1-choose-a-route) |

### Fix the accessibility of a file

Change a deck or PDF, or write a corrected copy. These scripts take shape ids, cell positions or a file of approved texts, which come from the checks' output, so they are easiest to run with an AI assistant.

| Script | When | What it does |
|---|---|---|
| `group.py` | [Stage 1](../guide/slides.md#1-structure) | Groups a figure's pieces under one description, or dissolves a group without losing its pieces' fill |
| `make_title.py` | [Stage 1](../guide/slides.md#1-structure) | Turns a heading typed in a text box into the slide's title placeholder, keeping its look |
| `live_equation.py` | [Stage 2](../guide/slides.md#2-plan) ([E2](../guide/equations.md#e2)) | Puts a live equation, written in LaTeX, in place of a typed or pictured one |
| `cells.py` | [Stage 2](../guide/slides.md#2-plan) | Finds table cells hidden under a shape during a build, which a screen reader still reads, and empties them |
| `decorate.py` | [Stage 4](../guide/slides.md#4-reading-order-and-decorative) | Marks shapes decorative without deleting their alt text (PowerPoint's checkbox deletes it) |
| `title_first.py` | [Stage 4](../guide/slides.md#4-reading-order-and-decorative) | Puts each slide's title first in reading order, cropping the strip of a picture hidden behind the title bar so the title stays visible; leaves a slide it can't keep visible as it is |
| `apply_edits.py` | Any stage, with an AI assistant | Makes a list of edits to a deck in one pass (descriptions, decorative flags, groups, titles, names, wording the instructor approved, colors, positions, reading order), or none if any can't be made |
| `review_notes.py` | Reviewing any stage, in the [review loop](../ai-assistant/review-loop.md) | Writes, reads and clears the review blocks in a deck's speaker notes |
| `post_copy.py` | [Ship](../guide/slides.md#ship) step 7, only when the PowerPoint file itself is posted | Makes a copy to post, once hidden slides are kept or removed as the instructor chooses: removes animations, transitions and comments, dissolves groups of text with no description, gives objects short names, and lists speaker notes, animated GIFs and videos |
| `pdf_alt.py` | [Ship](../guide/slides.md#ship) (`strip`); [readings](../guide/readings.md#3-describe-the-figures) (`write`) | Removes PowerPoint's " (Grouped Object)" and other shape types from a PDF's alt text, or writes approved alt text into a reading's figures |
| `rmd_pdf.py` | [R Markdown](../guide/rmarkdown.md#4-remediate-the-knitted-pdf), stage 4 | Corrects an Autotagged R Markdown PDF's tags from a file of approved texts, and checks the result |

### Readings

**Experimental:** tried on 36 readings, and still under review. They go with the two routes in the [readings chapter](../guide/readings.md): repair the PDF, or replace it. `pdf_audit.py` and `pdf_alt.py`, above, are used there too. [More below](#reading-tools).

| Script | When | What it does |
|---|---|---|
| `fix_tags.py` | [Repair a reading](../guide/readings.md#repair-the-pdf), or [a PDF of slides](../guide/slide-pdf.md) | Corrects a tagged PDF from a list of fixes, which it drafts: heading levels, running heads, descriptions, tables. Compares its letters and numbers with the original's, and mends letters that Autotag broke |
| `tagged_to_transcript.py` | [A Word version of a repaired PDF](../guide/readings.md#4-make-a-word-version-if-a-student-needs-one) | Reads a PDF's tags back out as a transcript, and lists any text it left out |
| `draft_transcript.py` | [Replace](../guide/readings.md#replace-the-pdf), for a web article | Copies the article out of a saved web page by its fonts, leaving menus and ads, as a transcript (a plain text file) |
| `read_scan.py` | Replace, for a scan | Turns sideways pages upright, straightens tilted ones, reads each page twice with Tesseract, once more for lines that both readings skipped, and a tilted page once more at its other angle, drafts a transcript, and lists the doubtful words and punctuation beside their pictures. Leaves out the marks a dark gutter makes, lists any that may be a word or a number, and names lines that may be in the wrong order. `--show` finds phrases that looked wrong when you read the draft, and shows them as printed |
| `build_transcript.py` | Replace, and a Word version on either route | Makes a Word file and an accessible PDF from a transcript |
| `compare_reading_text.py` | Once there is a copy | Lists the words left out of the copy or added to it, signs and raised numbers included |
| `review_sheet.py` | [Review](../guide/readings.md#5-check-and-review) | Writes a review sheet in Word, and matches each reply to its item |

### Helper scripts

Used by the other scripts.

| Script | When | What it does |
|---|---|---|
| `guard.py` | Whenever a script edits a deck | Keeps a script from writing over a deck that is open in PowerPoint, and copies the deck before each write |
| `ooxml.py` | Every deck script | Answers the questions every deck script asks (is a shape decorative, is a slide hidden, where is a shape, does it hide what is under it), so the scripts agree, and stops a report from being written over a file a script reads; not run on its own |
| `read_guide.py` | [Working on a deck](../ai-assistant/deck-workflow.md#1-what-to-read-first), with an AI assistant | Prints a chapter of the guide without the parts an assistant doesn't use: introductions, steps by hand, evidence |
| `mathspeech.py` | The converter and `equations.py` | Writes a piece of math as words; not run on its own |


## Dependencies
Keep the scripts, and the `word_companion/` directory, together in one folder, since several rely on others:

| Script | Needs |
|---|---|
| `alt_audit.py`, `cells.py`, `compare_deck_text.py`, `contrast.py`, `decorate.py`, `equations.py`, `group.py`, `make_title.py`, `order.py`, `pptx2word.py`, `reuse.py`, `title_first.py`, `triage.py` | `ooxml.py` |
| `pptx2word.py` | `word_companion/` (the converter's code), `mathspeech.py`, `alt_audit.py` |
| `companion_check.py` | `word_companion/` |
| `check_deck.py` | the six checks it runs |
| `file_check.py` | `make_title.py`, `ooxml.py` |
| `live_equation.py` | `contrast.py`, `mathspeech.py`, `ooxml.py` |
| `apply_edits.py` | `contrast.py`, `decorate.py`, `group.py`, `make_title.py`, `order.py`, `ooxml.py` |
| `equations.py` | `mathspeech.py`; `pdf_audit.py` for `--pdf` |
| `cells.py`, `group.py`, `decorate.py` | `guard.py` |
| `post_copy.py` | `group.py`, `ooxml.py`, `alt_audit.py` |
| `triage.py`, `order.py` | `contrast.py` |
| `reuse.py` | `alt_audit.py` |
| `picture_sheet.py` | `ooxml.py`, `alt_audit.py`; LibreOffice, if no render is given; `pdfplumber` to read a PDF render |
| `pdf_audit.py --check` | `alt_audit.py`, `pdf_alt.py`; `pdfplumber` to tell whether pages have text |
| `fix_tags.py` | `ooxml.py`, `pdf_audit.py`; `pdfplumber` and poppler's `pdftoppm` |
| `tagged_to_transcript.py` | `fix_tags.py`, `pdf_audit.py`; poppler's `pdftoppm` for its pictures |
| `draft_transcript.py` | `ooxml.py`; `pdfplumber` |
| `build_transcript.py` | `picture_sheet.py`; LibreOffice, for the PDF |
| `read_scan.py` | [Tesseract](https://tesseract-ocr.github.io) and poppler's `pdftoppm` |
| `pdf_alt.py` | `pdf_audit.py`; poppler's `pdftoppm` for its page check |
| `rmd_pdf.py` | `remediate_rmd_pdf.py`, `rmd_pdf_postfix.py`, `rmd_pdf_inline_math.py`; poppler's `pdftoppm` |

`qpdf` is optional: a separate program for a second look at a PDF's structure, which pikepdf already checks for `pdf_alt.py`. Slides are numbered from 1 everywhere, as in PowerPoint; a number outside the deck stops a script before it changes anything. Hidden slides are left out of the exported PDF but stay in a posted PowerPoint, so the checks look at them too and mark them hidden. The Word companion leaves them out, along with any object turned off in the Selection Pane, and numbers its slides as the PDF does; its review list gives PowerPoint's numbers, with the companion's beside them where the two differ.

## Outputs

The checks change nothing they read; `--csv` writes their findings to a file, replacing one already there, and `order.py snapshot` won't replace its CSV without `--force`, since it may be the "before" record. None of them writes over a file it reads: a report given the deck's own name, or another name for the same file, stops the script before anything is written.

`cells.py blank`, `group.py` and `decorate.py` edit the deck in place unless given `-o`, never while it is open in PowerPoint and always after saving a dated copy in `_snapshots/` (`guard.py`, which also keeps a small record of its writes in `_working/.a11y_state.json` beside the deck).

`review_notes.py`, `make_title.py`, `title_first.py`, `live_equation.py`, `apply_edits.py`, `post_copy.py`, `pdf_alt.py`, `rmd_pdf.py` and the reading tools write a new file, and stop rather than replace one; `picture_sheet.py` writes a new folder, or one page with `--one-file`, and stops if it exists. The converter writes `<deck>.docx` beside the deck, but never over one already there, which it treats as the instructor's edited copy, unless `-o` names it (a dated copy is saved in `_snapshots/` first), and it stops if its change list is given that file's name ([its section](#word-companion) says more).

<a id="alt-text-audit"></a>

## alt_audit.py: is the alt text any good?

Some tools populate alt-text fields with uninformative content (for example, the picture's file name, or the word `Image`). Checkers that only ask whether alt text *exists*, such as PowerPoint's built-in tool, count those as done. We found a deck that reported alt text on 112 of 112 images and had no real descriptions at all.

This script sorts every picture's alt text into real descriptions, file names, generic labels (PowerPoint's own drafts, "Description automatically generated", among them, until that sentence is taken out), text too short to describe a figure, and empty. It counts the pictures already marked decorative or covered by a described group, and prints a worklist by slide: pictures that need a description, and pictures that are possibly decorative, each with its reason (a repeat within a build, a small picture, or the same image in many places, such as a logo).

```
python3 alt_audit.py lecture.pptx
python3 alt_audit.py --csv findings.csv lecture.pptx
```

Each item is a lead to check on the slide: a small picture can carry meaning, and a repeated plot may have something new on it. The script can't tell whether a description is accurate or teaches what it should. `--csv` saves the worklist, replacing a file already there.

It also lists any description, on a picture, shape or group, that still starts with a review label (`[a] `), which a screen reader would read aloud as part of the description. The labels belong in object names and the review notes; remove each one it lists. It lists rather than removes them, since a description could start with a bracketed letter on purpose.

It lists descriptions of lines, arrows and circles that name the drawing ("an arrow to the next label") rather than what it means ("v sub i means") ([F16](../guide/figures.md#f16)). Some it lists are right, such as an arrow in a path diagram: check each.

It lists boxes and circles with no fill, marked decorative, that are drawn over part of a table or of code. One that singles out a row is usually the point of the slide, so describe it.

It lists real tables that have alt text, too. When we gave a table a description, PowerPoint exported it to PDF as a picture, with no rows or cells ([F12](../guide/figures.md#f12)), so empty the alt text, unless the table only illustrates an idea and is described as a figure. And it lists tables with no header row marked, which Check Accessibility lists too. Mark the row, unless the first row is data, as in a vector or a matrix ([stage 2](../guide/slides.md#2-plan)).

It prints each description that leads into the words after it as one sentence ("x sub i means / Mean of x"), in reading order. Two swapped descriptions pass every other check, and show here.

It lists animated GIFs. A picture sheet or a PDF shows only one frame of each, so open the GIF itself and check whether that frame shows its point ([stage 2](../guide/slides.md#2-plan)).

It lists videos, with the web address of each that is online, and says which are links to a file outside the deck. The PDF shows a still picture in place of a video, so its description should say what the video is and why it is in the lecture ([stage 2](../guide/slides.md#2-plan)).

It lists lines whose bullet is a picture, by slide and picture, in table cells too. A bullet can't hold a description, so if the picture says something, such as a check mark beside the right answer, it has to be said in words.

It ends with the number of items Check Accessibility should list as missing alt text, and the objects other than pictures behind that number: those directly on a slide with no description and no decorative flag, sorted by what to do. A shape or line with no text is usually decoration to mark (or a pointer to describe); a group of text kept for a build is expected; a group of text with no build is a callout box to ungroup, or a figure whose labels are text, to describe; a group with no text is a figure that needs a description or a decorative flag; a drawing or handwriting made with PowerPoint's pen needs a description. A text box filled with a picture or texture counts too; that is expected, and marking it decorative would hide its words. Other text boxes, tables and pieces inside a group aren't counted, since Check Accessibility doesn't list them. The shapes with no description inside a group kept for a build are listed on their own: the PDF has each as a figure with no description, so mark a background decorative, and describe an arrow that points at something. On the decks it was compared with, the number matched Check Accessibility's; charts, diagrams and hidden slides haven't been compared yet.

<a id="covered-cells"></a>

## check_deck.py: every check at once

Runs the six checks on a deck in turn and prints what each one says: `alt_audit.py`, `triage.py`, `order.py check`, `contrast.py`, `equations.py` and `file_check.py`. A check that stops with an error doesn't stop the others, and the last line says which ones ran. It isn't a verdict on the deck: read what each check found.

```
python3 check_deck.py lecture.pptx
```

It exits with status 1 only if a check couldn't run.

## companion_check.py: a finished Word companion

A companion is often edited by hand after the converter writes it. This looks at the finished .docx, whoever made it, and flags:

- **the document:** no title or language; comments or tracked changes left in;
- **headings:** not one top heading, a level skipped, an empty heading, a heading with nothing under it, a slide number missing or out of order, a range of slides that runs backward;
- **text:** an empty paragraph, a line break inside a paragraph, text or an equation that isn't aligned left, by its own setting or its style's, a figure with no description, a sentence that runs into text with no capital;
- **tables and equations:** no header row marked (or its mark switched off), a column with no header, an empty table, merged cells, rows that can split over two pages, an equation with nothing in it;
- **the house style:** quote marks, signs or negative numbers it writes another way. It reads the house style as the converter does.

```
python3 companion_check.py lecture.docx
python3 companion_check.py lecture.docx --house-style ../house-style.md
```

It can't tell how the companion sounds, so listen to part of it. Whether its text matches the slides is `compare_deck_text.py`'s question.

## compare_deck_text.py: is every word still there?

A check on a finished file can't see a sentence that isn't there. This reads a deck and its Word companion, or two copies of a deck, and lists by slide what was left out, changed or added. It reads the companion with a small reader of its own, apart from the converter's, so a mistake in the converter doesn't hide itself.

```
python3 compare_deck_text.py lecture.pptx lecture.docx       # the deck and its companion
python3 compare_deck_text.py untouched.pptx finished.pptx    # two copies of one deck
```

What the companion writes its own way on purpose counts as the same: "less than" for <, "mu" for μ, "18 to 44" for 18–44. Tables are compared cell by cell, and a table the companion has in another form is named, to compare by eye. Between two decks, it also lists slides now hidden or shown, and text a screen reader read before and now skips. A lost root or bracket in an equation shows only between two decks. `--all` lists the usual differences too.

Each line is a place to look, since the instructor may have asked for the change. It doesn't read text in a chart, a SmartArt diagram or a picture, and doesn't compare the order of the lines, descriptions or speaker notes. It exits with status 1 if it lists a difference.

## file_check.py: will PowerPoint open and save it?

A script that edits a deck's XML can leave something PowerPoint can't use, while every other program draws the slide without complaint. PowerPoint then offers to repair the file, which can remove content, or opens it and can't save it. This lists two fills where there can be one, parts out of order, a letter and a sign in one piece of an equation, a doubled id, a build that points to nothing, and missing parts.

```
python3 file_check.py lecture_review.pptx
python3 file_check.py lecture_review.pptx --original lecture.pptx   # only what is new since it
```

A clean result isn't proof, so someone has to open and save each deck in PowerPoint before it is relied on.

## cells.py: does a table build give away the answer?

A table revealed a piece at a time is usually built by covering the parts not yet shown. That hides them from the eye only. The text is still in the cells, so a screen-reader user hears the finished table on every slide of the build, often before the class has reached the answer. `detect` lists covered cells; `blank` empties the ones an instructor names, leaving the slide looking exactly the same.

```
python3 cells.py detect lecture.pptx
python3 cells.py blank lecture.pptx --slide 12 --cells '1,2;2,2' -o lecture_fixed.pptx
```

Run `detect` first and check each finding against the slide; the instructor decides which cells to empty. A cover is an opaque picture, table, chart or filled shape, also inside a group; a rectangle drawn as an outline around a row is not. Rows and columns count from 0, as `detect` prints them; if a slide has more than one table, give `blank` the table's id with `--table`. `blank` removes equations as well as text, and saves nothing if anything is left in a cell. Without `-o`, it changes the deck in place, after saving a dated copy in `_snapshots/`, and not while the deck is open in PowerPoint (`guard.py`).

## contrast.py: is the text readable against its background?

WCAG 1.4.3 asks for a contrast ratio of at least 4.5:1 between text and its background, or 3:1 if the text is large: 18 point, or 14 point bold. PowerPoint's Check Accessibility and learning-management checkers such as Ally flag some large text between the two (December 2026), so this script holds all text to 4.5:1 by default, and a failure that passes WCAG's 3:1 for large text is marked as such. `--wcag-large` applies WCAG's 3:1 to large text instead. It checks, for each run of text, its color and the color drawn behind it.

```
python3 contrast.py lecture.pptx
python3 contrast.py --all lecture.pptx
python3 contrast.py --wcag-large lecture.pptx
```

Each failing pair of colors is listed once, with its slides, its ratio, both colors, the text's size and the start of the text; `--all` lists passing pairs too. Where different kinds of text share a pair, such as a deck's titles and a footer its layout draws on every slide, each kind gets a line of its own, so an invisible footer can't hide a failing title. Text a layout or master draws is marked as such, and hidden slides are checked and marked "hidden". A placeholder with no fill of its own takes its layout's or master's, as PowerPoint draws it; a see-through bar over a photo passes when the text would pass whatever the photo shows. Text with no fill of its own over a separate see-through shape is measured against that shape laid over whatever is under it, a photo included. An equation's text is checked like any other text. Font sizes are scaled to a standard 13.33-inch slide first, since Keynote's larger slides use larger point sizes. Text over a picture is measured against the picture's own pixels behind it: it passes if 95% or more of them pass, fails if a quarter or more fall short (with the ratio against the picture's worst parts, and the share that falls short), and otherwise is listed as "not checked", with the range of ratios. So is text whose words, as near as the script can place them, sit on a part of the picture unlike the rest of their box. The picture's transparency (its own, and any transparency in the image itself), brightness and contrast are applied as PowerPoint draws them, over whatever shape or slide is under the picture; other effects (artistic effects, recoloring) can't be followed, and the line says when a picture has one. Text over a rotated picture, a photo fill, a gradient, or a see-through picture with another picture or a gradient under it, and text on a fill or in a color that can't be worked out, is listed as "not checked", for checking by eye, so "no contrast failures found" doesn't hide anything. Each color of text gets its own line there, so text that reads well can't stand for text that doesn't.

Check each finding on the slide: a label running partly over a colored shape is judged by its middle. It reads colors from the file, so it can't see text that spills past its box onto another color, which PowerPoint's Check Accessibility flags. See-through text fails if its color does; otherwise it is listed as not checked. When the same pair fails on many slides, the color comes from the theme or a reused shape, and can be fixed once there.

## decorate.py: mark as decorative without deleting the description

When you tick **Mark as decorative** in PowerPoint, PowerPoint deletes the shape's alt text, and unticking the box doesn't bring it back. In the file, the flag and the alt text are stored separately, so this script sets or clears the flag and never touches the alt text. A screen reader and the exported PDF skip a decorative shape either way. The difference comes later: `unmark` makes the shape non-decorative again with its description intact.

- `mark` sets the flag on the shapes named; their alt text stays in the file, unused.
- `unmark` clears the flag; the alt text, which was never removed, is read again.
- `sweep` marks the pieces of every group that has a description, other than pieces with text of their own, since the group's description already covers them.

Unmark with the script, not in PowerPoint. We haven't tested what PowerPoint does with the kept text when you untick the box on a shape the script marked. The flag counts only inside the extension PowerPoint writes (where this script puts it); a flag written directly on the shape is ignored by PowerPoint, so the audits ignore it too and report the shape as undescribed.

```
python3 decorate.py mark lecture.pptx --slide 12 --ids 5,9
python3 decorate.py unmark lecture.pptx --slide 12 --ids 5
python3 decorate.py sweep lecture.pptx
```

Without `-o`, it changes the deck in place, after saving a dated copy in `_snapshots/`, and not while the deck is open in PowerPoint (`guard.py`).

## equations.py: counting the equations

PowerPoint stores each equation inside an "alternate content" wrapper (the live equation, with a picture as a fallback) that common libraries skip without an error, so a checker can pass a deck without ever seeing its equations ([E19](../guide/equations.md#e19)). This reads the slide XML directly and counts the equations PowerPoint's PDF export will tag as Formulas (all but decorative ones, on slides that aren't hidden): the number to give `pdf_audit.py --check --expect-formulas`.

- A lone symbol inside a sentence (μ, σ, ±) stored as a one-character equation is flagged, with its slides: retype each as plain text in the same color, with the plain Greek letter rather than the italic one copied from the equation ([E15](../guide/equations.md#e15), [E16](../guide/equations.md#e16)), since PowerPoint's PDF announces it as an equation in mid-sentence. Do it in the first pass, before the review.
- `--list` adds a reading of each equation drafted by `mathspeech.py`; nested ones, ones where a letter before brackets could be a function or a product (f(x)), and ones with a sign the script has no words for, are marked "check", since the draft is only a starting point, and lone symbols are marked "E15".
- `--pdf` puts each slide's equations beside the Formula readings PowerPoint wrote on its page, so a bad reading can be fixed in the equation before exporting again. A slide whose counts differ is marked (an equation lost or exported as a picture, or a deck changed since the export).

```
python3 equations.py lecture.pptx
python3 equations.py --list lecture.pptx
python3 equations.py lecture.pptx --pdf lecture.pdf
```

## group.py: group the elements of a figure made of pieces

A figure drawn from many pieces (bars, labels, arrows) should be read as one figure, so its pieces are grouped and the group carries the description ([stage 1](../guide/slides.md#1-structure)). This script is for an assistant or another script editing the file. It groups or ungroups selected shapes and flags situations that need review, including changes to drawing or reading order and animations that could be affected.

```
python3 group.py group lecture.pptx --slide 12 --ids 5,6,9 --alt "Bar chart of ..."
python3 group.py ungroup lecture.pptx --slide 12 --ids 14
```

Shape ids are the ones the other tools print. The script stops rather than:

- group a placeholder (the slide's title or body text), which would lose its place as the title;
- dissolve a group with a description, unless given `--drop-description`; it then prints the description and names any pieces marked decorative, which would be left with nothing for a screen reader to read;
- group or dissolve shapes with a build (animation), since PowerPoint can't animate a piece inside a group, and drops every animation on a slide if one points at a shape that is gone. `--drop-builds` removes just those builds; to keep one, move it in PowerPoint's Animation Pane first.

A rotated or flipped group is dissolved in PowerPoint instead. Without `-o`, the script changes the deck in place, after saving a dated copy in `_snapshots/`; render the slide afterwards and compare it with that copy.

## guard.py: protect files from overwriting

When an instructor edits a deck in PowerPoint and a script or an assistant edits the same file, work is easily lost: the script writes while the deck is open, and the next save in PowerPoint discards its changes; or the script reads the deck before the instructor has saved. `cells.py blank`, `group.py` and `decorate.py` go through this module when they change a deck: they refuse while the deck is open (PowerPoint, Word and LibreOffice leave a lock file beside a file they have open), save a dated copy in `_snapshots/` first, never over an earlier copy, and record the file's time afterwards, so a later read can say whether it has been saved since. An assistant writing its own scripts can use it the same way.

```
python3 guard.py status lecture.pptx       # open? saved since the last script write?
python3 guard.py snapshot lecture.pptx     # a dated copy in _snapshots/
```

The lock file only exists on the computer where the deck is open, so a deck open on another computer, or one synced by a cloud service that doesn't copy lock files, isn't caught.

## make_title.py: a typed heading as the slide's title

A slide whose heading is typed in an ordinary text box has no title as far as a screen reader, the PDF or the Word companion is concerned. Marking the text box as the title isn't enough: whatever the text box doesn't set itself then comes from the layout's and master's title styles, so the heading changes size, font and spacing. This script makes the heading the slide's title placeholder and writes onto it each property it had and would otherwise lose, so the slide looks the same.

```
python3 make_title.py lecture.pptx --dry-run                # the shape each slide would use
python3 make_title.py lecture.pptx --slide 12 --ids 5       # the shape to use, by id; writes lecture_titled.pptx
python3 make_title.py lecture.pptx                          # every slide with no title
```

Without `--ids`, the heading is a guess, the text shape with the largest font, the topmost on a tie, and it can be a caption or the slide's first sentence: list the guesses with `--dry-run` and check each, or name the shape. A slide whose likeliest heading is marked decorative is skipped and listed. It lists what it wrote on each slide and anything to check, such as a layout with no title placeholder of its own. Then run `title_first.py`, since the new title keeps its place in the reading order.

## live_equation.py: a typed equation made live

An equation typed as ordinary text, or pasted as a picture, holds no math for a screen reader ([E2](../guide/equations.md#e2)). Write it in LaTeX, and this puts a live one in the same place, in the text's size and color, built the way PowerPoint builds its own.

```
python3 live_equation.py lecture.pptx --slide 5 --id 12 --latex '\bar{x} = \frac{1}{n} \sum_{i=1}^{n} x_i'
python3 live_equation.py lecture.pptx --slide 5 --id 12 --latex '...' --size 32 --color FFFFFF
```

It takes everyday LaTeX: letters and Greek letters, `^` and `_`, fractions, roots, bars and hats, sums and integrals, brackets, named functions such as `\log`, and `\text{...}`. Put a power or subscript of two digits or more in braces, `x^{12}`: in LaTeX, `x^12` raises only the 1. For anything else, a matrix for one, it stops and says so: use PowerPoint's own equation tool. It prints the text it replaced and a drafted reading of the new equation, so compare the two, and it says when the box looks too small. It writes a new file. Then open the deck in PowerPoint, look at the equation, and save.

## title_first.py: the title first, and still visible

In PowerPoint, reading order is drawing order, so putting the title first sends it to the back, and a picture that overlaps the title bar then covers it. For a plain picture whose top strip sat behind the bar, this script crops that strip off, so the slide looks the same. A frame drawn around the title or the whole slide, with nothing filled in, doesn't count as covering it. A slide where anything else would end up over the title is left as it is and listed; `order.py check` keeps flagging it, for a fix by hand.

```
python3 title_first.py lecture.pptx                         # writes lecture_titlefirst.pptx
python3 title_first.py lecture.pptx --dry-run               # what it would do
```

Compare a render of the result with the original, and check in PowerPoint: a see-through title bar is noted, since the bar now shows the slide background where the strip used to show through.

## order.py: reading order

A screen reader reads a slide's objects in their order in the file, which is also their drawing order ([stage 4](../guide/slides.md#4-reading-order-and-decorative)).

- `check` lists slides where the title isn't read first (or sits inside a group), where two pictures, groups, tables or charts side by side are read right before left, or where a text box is read before one that sits above it in the same column (answers before their question). It names one such pair for each slide, as a place to look: a build can mean it on purpose. Decorative objects are left out, as a screen reader skips them. The other rules need a person.
- `snapshot` writes every slide's order to a CSV, and `diff` compares it with the deck later, or with another snapshot, so changes made by hand in the Reading Order Pane are on record. Slides are matched by their id, so adding or moving a slide doesn't throw off the rest.
- `covered` compares two copies of a deck and lists text that a picture or a filled shape is drawn over now but wasn't before. Moving an object later in the reading order also draws it on top, which is easy to miss. A callout placed over text on purpose is in both copies, so it isn't listed. Where the words sit is an estimate: look at each slide it lists. It names the slides it can't compare (new ones) and those with text at a slant.

```
python3 order.py check lecture.pptx
python3 order.py snapshot lecture.pptx -o before.csv
python3 order.py diff before.csv lecture.pptx
python3 order.py covered untouched.pptx lecture.pptx
```

## pdf_alt.py: fixing a PDF's alt text

PowerPoint for Mac's PDF export adds the shape's type to some descriptions on every export: " (Grouped Object)" on a group, and " (Shape)", " (Rectangle)", " (Oval)", " (Straight Connector)" and others on a described shape. A screen reader reads it aloud. `strip` removes these from the end of each tag's alt text (only the shape types listed in the script, so a description ending in a parenthesis of its own is left alone) and lists each change.

`write` puts approved descriptions into a reading's figure tags, one per page, from a file mapping page numbers to text (`{"9": "Nine small line charts ..."}`), and sets the language if the PDF has none. It refuses a page with no figure tag or several, rather than guessing which is which.

```
python3 pdf_alt.py strip lecture.pdf                  # writes lecture_alt.pdf
python3 pdf_alt.py write reading.pdf alt.json -o reading_described.pdf
```

Both change only the alt text (and `write`, a missing language): no retagging, no page content. The output is a new file, never one that exists, and each run checks its own work: the alt text reads back, the tags and pages are otherwise unchanged, and every page renders the same (needs poppler's `pdftoppm` and `pdfplumber`; a check that can't run says so), and pikepdf finds no new fault in the file's structure. A failed check ends with exit status 1.

<a id="pdf-tags"></a>

## pdf_audit.py: listing PDF tags

A screen reader reads a PDF through its tags. This lists them: whether the PDF is tagged, its language, its title and whether a viewer shows the title rather than the file name, how many of each tag it has, how many figures and formulas have alt text, and the start of the alt text on each page. Use it on a PDF exported from PowerPoint, a knitted R Markdown PDF, or a publisher's PDF of a reading.

- `--route` sorts readings: whether each looks like a publisher's tagged file, a file with no tags, a saved web page or a scan, which [route](../guide/readings.md#1-choose-a-route) that suggests, and any sideways pages. It judges by how the file was made, so look at the file too.
- `--headings` lists the headings in order (it needs `pdfplumber`).
- `--formulas` gives each equation's reading in full, for checking against what the equation says.
- `--check` lists only what is mechanically wrong, and exits with status 1 if anything is: not tagged, or tagged with nothing in the tags; text on a page, or in a drawing the page embeds, that no tag holds and that isn't marked as decoration, which a screen reader skips; no text on any page (a scan); no language, or one that isn't a code ("English", not `en`); no title, or one the viewer doesn't show; a figure or formula without alt text, or with a placeholder (a file name, "Image"); alt text ending in a shape type PowerPoint added (`pdf_alt.py strip` removes these); a skipped heading level; and, with `--expect-formulas N` (from `equations.py`), a formula count that doesn't match the deck. It also notes what often goes wrong in a reading's tags: a long file with few headings, a table with uneven rows or no headers where they belong, a caption with no table or figure tagged on its page, sideways text, hidden hyphens (at which some programs stop reading a paragraph), and a scan whose text a program recognized. And it notes pages with a picture and no text, and links to the same place side by side, which may be announced twice (PowerPoint makes one for a bullet and one for its text), and text in an embedded drawing where the file doesn't say whether a tag holds it (usual in LibreOffice's PDFs); notes don't change the exit status. Its last line says what it doesn't check: contrast, clipped text and reading order.

```
python3 pdf_audit.py lecture.pdf
python3 pdf_audit.py --headings lecture.pdf
python3 pdf_audit.py --formulas lecture.pdf
python3 pdf_audit.py --check lecture.pdf --expect-formulas 15
python3 pdf_audit.py --route readings/*.pdf
```

Judgment calls stay with a person: whether a reading is right, whether an undescribed figure is an artifact, reading order.

## picture_sheet.py: every picture beside its description

A description written from a whole rendered slide can end up on the wrong picture, or describe the typed text that sits over a background photo as if it were part of the photo. The sheet puts the evidence beside the object: one row per placement of a picture (slide number and shape ID), with a crop of the rendered slide at the picture's position, the picture's image on its own, its description and its decorative flag. The image on its own shows what belongs to the picture; the crop and the whole slide show what students see and what the picture does in the lesson. A row also says when the picture is trimmed on the slide, partly off it, covered by its group's description, a repeat of an earlier picture, or carries a decorative flag PowerPoint can't read. A rotated or flipped picture, or one in a rotated or flipped group, gets no crop for now; its own image and the whole slide still show.

```
python3 picture_sheet.py lecture.pptx                      # writes lecture_pictures/
python3 picture_sheet.py lecture.pptx --render lecture.pdf # crops from a PDF exported from the deck
python3 picture_sheet.py lecture.pptx --one-file           # writes lecture_pictures.html
```

The folder holds `index.html`, one page by slide for looking through (in a browser), `pictures.json` with the same rows for an assistant, and the slides, crops and images. Without `--render`, the slides are rendered with LibreOffice if it is installed (found on the path, or in its usual place on a Mac or on Windows); a PDF exported from PowerPoint, or a folder of one PNG per slide, matches what students see more closely. Reading a PDF, whether given or made by LibreOffice, needs `pdfplumber` (in `requirements.txt`) or poppler's `pdftoppm`; PNGs exported from PowerPoint (File › Export) need neither. PNGs are matched to slides by the last number in each name (`Slide1.png` to `Slide12.png`, as PowerPoint names them), and a missing or repeated number stops the crops rather than guessing. A render that leaves out hidden slides is matched to the visible slides. Without any render, the sheet still shows each picture's own image and description. Images are read straight from the deck, so formats python-pptx won't open (TIFF from a Keynote export) still show; EMF, WMF and some TIFFs (16-bit color, for one) don't, and the row says which kind it is. The crops show each slide's final state, with every build step showing. Run it before drafting descriptions, and again on the review copy, which is the version to share with the instructor: share the whole folder, since the page uses the folders beside it, or make it with `--one-file`, a single page with the pictures inside it. It shows whole slides, so share it as you would the deck. The summary line says how many pictures have both views, and why any crops are missing.

<a id="word-companion"></a>

## pptx2word.py: the companion document

Screen readers handle a Word document far better than a slide deck, and in Word a listener can explore an equation piece by piece. This converter generates such a Word companion from a remediated slide deck.

The output file puts slide text in reading order, each figure as its description, tables as real tables, and equations as live Word equations that a math-aware screen reader (for example NVDA with MathCAT) can read and step through. Every slide gets a heading, so a listener can move from slide to slide; by default the heading carries the slide's number ("Slide 37: " and its title), so they can talk about the same slide as classmates. Bullets typed as characters in Symbol or Wingdings, which a screen reader can't name, become the character they show (•, ▪, ➢), and one it doesn't know goes on the review list.

**It converts the remediation already in the deck; it does not do the remediation.** Descriptions come from the alt text, what is skipped comes from the decorative flags, and the order comes from the deck's reading order. A deck with no remediation produces a document with `Figure. [No description]` in place of every picture, chart and SmartArt diagram, each flagged in the review list; a description that is a file name or a placeholder ("image.png", "Picture 3", or a draft of PowerPoint's own) is written as it is and flagged too.

```
python3 pptx2word.py lecture.pptx
python3 pptx2word.py lecture.pptx --changes lecture_changes.csv
python3 pptx2word.py lecture.pptx --house-style ../house-style.md
```

The script writes `lecture.docx` beside the deck, and a copy, as generated, in `_snapshots/` beside it. If `lecture.docx` already exists, it is treated as the instructor's edited version and left alone; only the copy is updated, so the two can be compared in Word (Review › Compare). `-o other.docx` writes the companion there instead, with no generated copy; if that file exists, the converter saves a dated copy of it in `_snapshots/` beside it, then replaces it. Links in the slides' text stay links in the companion; a link it can't keep (one in a table, or one to another slide) is on the review list, by slide. A deck with no Title property and no "Week N" line on a title slide gets the file name as its document title, and the review list says so. The script prints a review list of things to check by hand (figures without descriptions, equations it rebuilt, and similar) and a list of every number, sign, symbol and label it rewrote for listening, and saves both beside the file it wrote (`lecture_generated_report.txt` and `lecture_generated_changes.csv` beside the generated copy; `--changes` puts the CSV elsewhere).

**When something goes wrong.** Before writing anything, the converter checks what it was asked. If the deck or the house style isn't there or can't be read, the deck has no slides to convert, an output folder doesn't exist or can't be written to, an output is open in another program (if it isn't, a program left its lock file behind: delete that file), or an output would be written over the deck, the house style or another output, it says so in one line and stops (exit status 1); an existing Word document named with `-o` is replaced, after a dated copy is saved. If one slide can't be converted, the rest of the deck still is: the document goes back to what it was before that slide, the slide keeps its heading, the document says it couldn't be converted, the review list flags it, the saved report gives the details for fixing the converter, and the exit status is 3. A pass over the whole document (numbers, signs, code markers and the others) that fails is undone, skipped and flagged the same way.

The converter's code is in `word_companion/`, one module per part of the conversion; `pptx2word.py` runs it, and a script can import `convert` from it (it returns what it skipped: slide numbers, or the names of steps). Run one conversion at a time in a process, and compare two versions of the converter in separate processes. Its tests are in the repository's [`tests/`](../tests/) folder: from the top folder, `python3 -m unittest discover tests`.

### Settings

The converter's settings are a course's choices for the companion document. **It reads them from the course's house style:** a copy of the [house-style template](../guide/house-style-template.md) with its entries filled in, saved as `house-style.md` beside the decks or in a folder above them (the converter uses the nearest one), or named with `--house-style`. It prints what it read from each entry. A choice it can't match to the template's options, or one it can't do yet (speaker notes in the companion, for one), keeps the default and is flagged in the review list, so check those by hand. Entries written *default* take the template's default, and entries written *not applicable* (with or without a reason) keep the built-in values. Entries under *Course decisions beyond the template*, the course's own choices, aren't read and aren't flagged; an entry the converter doesn't know anywhere else is flagged, since it may be a misspelled heading. Without a house style (or with `--house-style none`), it uses the template's defaults.

The table gives each setting and its default, the template's; the house-style entry that sets it is in brackets. Our course's choices differ in six: its programming language (R), exact large numbers in words, quote marks and colons kept to a minimum, one heading for a build, code markers that name R, and a table palette ([house-style-example.md](../guide/house-style-example.md)).

| Setting | Default |
|---|---|
| `SLIDE_HEADINGS`, `BUILD_RANGES` [Slide numbers and headings] | A heading for every slide, "Slide 37: " and the title as on the slide, the title slide included, and one for each slide of a build, with only what that slide adds under it, or "Nothing new on this slide." With `BUILD_RANGES`, a build that only adds to the slide before (or fills in its table) shares one heading, "Slides 37 to 40: " |
| `BUILD_JOIN` [same] | With `BUILD_RANGES`, `'all kept'`: slides join one heading only when each keeps everything on the slide before, so every other slide keeps its own number for talking about it with classmates. `'same title'` joins every run of slides with the same title, a shorter document for listening straight through |
| `REAL_BULLETS` [Lists and bullets] | Bullets as one real Word list with levels, nested as on the slide; a level the slide skips is closed up |
| `NUMBER_RULE`, `NUMBER_WORD_HYPHENS` [Large numbers] | `'off'`: numbers stay as typed. `'digits'`: numbers of 1,000 or more outside code, "140 thousand" when round or approximate ("about 170.8 thousand dollars"), otherwise digits without the comma (2413), table cells and arithmetic included; years and page numbers left as digits. `'words'` writes exact whole numbers in words ("two thousand four hundred thirteen") |
| `OUTPUT_TABLES` [Program output that is a table] | Program output that prints as a table as a real Word table, after a line saying so ("R output as a table"). Output is recognized by its printed format; only R's formats so far: `summary()` coefficients, `aov()`, `anova()`, lavaan estimates, named vectors, and printed matrices and small data frames (`cor()`, `fa()`'s variance table; a matrix printed with a cutoff, read by column position with blank cells) |
| `CODE_LANGUAGES` [Programming language] | None: every recognized format is tried, the lead-in line is "Output as a table", and the review list asks for the language. With R named, the lead-in is "R output as a table" and a slide's own "In R:" label before code is dropped (the code marker replaces it). With only other languages named, R's formats aren't tried, so their output stays as code |
| `SHORT_MATH`, `SUPERSCRIPTS_AS_WORDS`, `SUBSCRIPTS_AS_WORDS`, `TIMES_AS_WORD` [Short math and signs in the companion's text] | A symbol or two stored as an equation written as words (`'single symbol'`: only a symbol with no sign or operator); "R-squared", "beta sub k", and "times" in prose, for a superscript typed as a character (0.68²) too, in table cells as in sentences; with a subscript, a power typed before it goes after it (sigma sub i squared), an accent is a word (theta hat sub i), and letters that are separate indices are spaced (lambda sub j 1; max and obs kept); a letter left with an accent is flagged |
| `REMOVE_QUOTES`, `COLONS_TO_COMMAS` [Quote marks and colons] | Both kept as typed. With `REMOVE_QUOTES`, quote marks are removed from text and each pair is listed, since it can carry meaning, with no space left before a question mark (many??). With `COLONS_TO_COMMAS`, colons in sentences become commas, and a common word after one loses its capital ("Note, you'll …"; a name keeps it). A title on two lines, the first ending in a colon, keeps the colon ("Stat 101: Data, Models, …") |
| `CODE_MARKERS` [Code in the companion document] | Code marked "Begin code block." and, where plain text follows, "End code block."; a house style can name the language ("Begin R code block.") |
| `FIGURE_PREFIX` [Figures in the companion document] | "Figure. " before each description, a line's or arrow's that ends with a period included, unless it follows a short label it belongs to ("Human-entered text: The person types through the letter g."). One with no period ("v sub i means") is a lead-in, and the text after it follows on the same line, with the rest of a short label, unless that text is far from both ends of the arrow |
| `SIGNS_AS_WORDS` [Short math and signs in the companion's text] | In sentences and tables, ranges with "to" (18 to 44, $35k to $75k, between 16 and 35), a number subtracted from a lone letter (n minus 1), a spaced minus or an asterisk in a worked calculation (29.5 minus 49.4 = negative 19.9), and comparison signs, plus or minus, the tilde, arrows and check marks as words ($34999 or less, 190 plus or minus 6.5, less than 5, about 13%, safety up, H1 supported; "≈ 0.64" after a number is "is about 0.64", or ", about 0.64" when the sentence already has "is"); a comparison after a variable keeps it in front (p less than 0.05, p less than or equal to 0.05, age greater than or equal to 18, 0 less than p less than 1); not in headings, code, equations, R output tables, or a sum with an equals sign, where only a spaced minus and an asterisk become words (a spaced hyphen that may be a range, 0.2 - 0.5 = small, is kept as typed and listed, and a star for significance, 0.45* (0.12), is kept as typed); a hyphen between numbers that is a subtraction, or may be one (5-2 = 3, x = 2 + 5-3, (5-3)/2, df = (10-1)), is kept as typed and listed, and so is x<-2, which may be R's arrow |
| `NEGATIVES_AS_WORD` [same] | In sentences and tables, tables made from program output included, a negative number gets its word (negative 0.32), whether typed with a hyphen, a minus sign or an en dash, in an interval too ([-2,-1]). After a number, a capital other than N or the letter a (5 -3, B -1) it may be a subtraction, so it stays as typed and is listed, and so does a time (2pm -4pm) |
| `JOIN_LABELS` [Labels and values] | A short label in its own box just above or left of a sentence or value is joined to it on one line ("H1. More frequent contact …", "Example, Black vs White …", "38.78% of adults …"); not a label laid over other text, a list item, one of a row of headings of one size, or one leading into an equation. A question's label (Q2) is joined only to a question just to its right, and one read after its question is flagged. A short first line ending in a colon is joined to the one line under it in its box ("Step 1: Extract patterns from data"). A letter tile beside the word it starts is joined to it, in a group too ("G, Generative"). A symbol beside its meaning is joined with "means" either way. A short equation alone on a described figure, or just above it ("μ = 190" over a curve), is the figure's label: left out when the description already says it, otherwise written as words; either way it is on the review list |
| `TABLE_PALETTE` [Table palette] | None: table cells set apart by a fill other than white are flagged, since the color may carry a meaning their text doesn't say; the palette's header, body and total fills aren't. Whole rows or columns in one color (banding, emphasis) and colors that match their cells' words (Higher, Lower) aren't flagged either |
| `LANGUAGE` [Spelling variety] | en-US |
| `AGENDA_RE`, `PART_RE` | Slides titled Agenda, Today's agenda, Today's plan, Outline or Roadmap mark the document's sections: each later agenda opens the section it shows in bold, and one whose list was written before becomes a line, "Today's Agenda, as on slide 2; next, Measurement." Without agendas, slides titled "Part 1: …" mark them |
| `MONO` | Code is recognized by its font: a paragraph whose text is all in a monospace font (Courier New, Consolas, Menlo, or any font with Mono or Code in its name) is code. The report names the fonts it read as code, and the review list flags lines that look like code (an assignment arrow, a pipe, `library(`) in any other font |
| `GRID_TABLES`, `GRID_FLAG` | A schedule laid out in text boxes (a column of row labels like Week 12, Week 13, and two or more boxes beside one of them) becomes a table, flagged for a header row, since the slide doesn't name its columns. So do text boxes that line up in three or more columns and rows with no gaps (a phrase, its count, its percentage), with the top row as headers when it names columns of numbers, and a column of asides in parentheses joined to the column before it (40 times (40%)); a rating scale, which repeats its rows, doesn't. Other text boxes laid out in rows and columns are flagged as possibly better as a table, to make by hand |
| `REPEATS_IN_FULL` [How close to the slides] | Off, which is *balanced*: what repeats is said once, with a line pointing back. On, for *close to the slides*: each slide is written as it stands, its repeated text, tables and figures included, a table built in steps as it is at each step, and what was marked decorative only because the slide before says it. No build then shares a heading. The entry also keeps labels on their own lines and signs, powers and subscripts as typed, unless their own entries say otherwise; negative numbers and short equations stay in words |
| `REPEATED_SENTENCES` | Off: on a slide with the title of the one before that isn't a build, a sentence of eight words or more that is on both is left out and listed. Kept: everything on a slide with a question; formulas, labels, short items, code and numbered steps; a line that introduces an abbreviation or names what it explains; a list, unless all of it goes; a line that leads into something, or that the next one points back to; a line that stops mid-sentence, that a bare value completes (42%), or that ends in a colon, unless a table that carries on from one on the slide before comes after it; and one that a drawn line touches |
| `VECTOR_WIDE_MAX` | R's named vectors up to 8 entries become one row; longer ones (and ones R wraps over several lines) one row per name |
| `BODY_FONT`, `CODE_FONT` | Arial and Consolas |

Settings without a house-style entry (the last six rows) are changed in the `Settings` class in `word_companion/settings.py`, which describes each; a script can also pass its own (`convert(deck, settings=Settings(BUILD_JOIN='same title'))`).

Not settings: a merged cell's value is repeated in each row or column it spans, empty spacer rows are left out, no row splits over two pages, and each line of a cell is a paragraph of its own. A formula that changes only in how it is built (x sub 2, then x squared) isn't a repeat, so both are written. Everything is aligned left, equations included. Spaces around symbols in an equation are removed (a space beside a word or between two digits stays, and a long gap stays and is flagged, since it may be a blank to fill in). A line that starts with a mark found in a table's cells (\* p < .05) moves to just before the table, labeled "Table notes"; one that may explain two tables on a slide stays where it is and is flagged, and so is a mark no line explains. Stars with no line to explain them aren't flagged. Where a table is filled in over several slides, each says what it adds, and the full table and its note are on the slide that completes it. A table on the slide just before, or earlier under the same title, is a line saying where, with any new label beside it. Text boxes just above a two-way table and just to its left are named before it ("Columns: Any fireplace. Rows: Central air."); one alone may be a caption, so it stays a line. A label of one or two words grouped with a table, just beside it or under it, is said with the cell it is next to ("On the table: Type II error labeled β"), and listed; one that isn't grouped with the table is written as it is and flagged. A description on the table itself is listed, not written. A space just inside parentheses is removed. A figure with the description of the slide before's but a different picture, crop or text is kept and flagged. Text marked decorative as a repeat of the slide before is left out, and the slide is on the review list unless it is a build. A superscript number that isn't a power (a charge, a mass number, a note number) stays as typed and is flagged. Color-coded cells are flagged, not worded, since what a color means is the instructor's to say (add the word in the companion, and a cue on the slide). A short tag laid over another text box (a verdict beside a bullet) is flagged too, since the deck doesn't say which line it belongs to. So is what a slide says only by its look: words crossed out, and, in a build, the same lines in another order, or with other words bold, underlined or in color, which is often how an answer is shown. A description with no period on a drawn shape runs on into the next text, as a lead-in does, and is flagged unless the shape is a line, arrow, circle or bracket.

## reuse.py: slides already done in an earlier deck

Slides which have been remediated in a past week can be copied over rather than remediated again ([before you start](../guide/slides.md#before-you-start)). This script lists reused slides, and pictures already described in an earlier deck. Give each earlier deck as both an untouched copy (as exported, before remediation) and as shipped: slides are matched against the untouched copy, which came out of the same export as the new deck, then found in the shipped deck by their words.

Slides are tagged as *reused*, *reused+edited* (with the words the shipped slide lacks: possible new edits), *related* (a rewrite or a recurring slide, such as an agenda, sharing a title), or *new*. A picture with no description that is the same image as a described or decorative picture in a shipped deck is listed with that description, which may carry over or may need rewriting for the new slide.

```
python3 reuse.py lecture5.pptx --prior lecture4_untouched.pptx lecture4.pptx --prior lecture3_untouched.pptx lecture3.pptx
python3 reuse.py lecture5.pptx --prior lecture4.pptx          # no untouched copy: less reliable
```

Two earlier decks with the same file name are told apart by their folders (2024/Week1, 2025/Week1). Check each match on the slides before copying. The shipped match is weakest on builds (several shipped slides hold the same words) and on slides that are mostly one picture.

## post_copy.py: a copy to post as a PowerPoint file

The finished deck is the teaching copy: it keeps its builds, and callout boxes stay grouped for them, which the PDF reads as text. When students get the PowerPoint file itself, they meet these differently: a build hides content until a click in Slide Show, a group with no description is listed as missing alt text, and a screen reader reads object names aloud. `post_copy.py` writes a separate copy to post. It removes every animation and transition; dissolves each group of text that has no description and isn't decorative or turned off, keeping each piece where it appears (as `group.py ungroup` does); names objects by kind, numbered on each slide ("Title", "Text 3", "Picture 1"); and removes comments, in both formats PowerPoint writes. It also removes the list of slide titles that PowerPoint stores in the file's properties, which would otherwise still name a hidden slide that was removed. A group with a description, a decorative group and a group with no text are kept, the last listed, since a figure's group needs a description; so is a rotated or flipped group, for PowerPoint to dissolve. It lists each group it dissolves, by slide, so the assistant can check that none was a figure whose description is missing. Speaker notes are listed, since only the instructor knows which are meant for students; `--drop-notes` removes the notes pages, with everything on them (a link's target too). Animated GIFs are listed too, since they would keep moving for anyone who opens the file: replace each with a still picture that shows its point. So are three things the class didn't see: an object that a build took off the slide, which now stays on it and may cover something; an object turned off in the Selection Pane, which a student can turn on; and a chart that carries the workbook it was made from. Hidden slides are left out of the exported PDF but stay in a posted PowerPoint file, where a student can open them (an answer key, say), so a deck with hidden slides needs the instructor's choice: `--hidden keep` or `--hidden drop`. Without one, the script lists the hidden slides and writes nothing. Its report uses the deck's slide numbers; where removing a hidden slide moves one, the number in the copy is beside it. Run it on the finished copy, after `review_notes.py clear`, and check the reading order again with `order.py check`.

```
python3 post_copy.py deck.pptx                  # writes deck_post.pptx
python3 post_copy.py deck.pptx --drop-notes
python3 post_copy.py deck.pptx --hidden drop     # the instructor chose to remove the hidden slides
```

## review_notes.py: the review loop in the speaker notes

The [review loop](../ai-assistant/review-loop.md) keeps the conversation about each slide in its speaker notes: an assistant's OPEN items (each with a default) and DONE items, and the instructor's replies beside them. The reply syntax is in that chapter.

- `write` puts a block on every slide from a JSON file of items (tag, text, and for OPEN items the default, and the proposed action wherever OK and no reply mean different things, as for a correction or a sentence for the Word companion), replacing any block already there and keeping the instructor's own notes below a `***` line. It stops, writing nothing, if an item names a slide the deck doesn't have, if an OPEN item has no default (naming each one), if an item's text says "If OK ... will" with no proposed action (OK would then be read as approving the default), or, at a later hand-back, if a block it would replace still has a reply to read (`--handled` once the replies are carried out). Each item is written on one line, with its "If OK" and "If no reply" lines below it.
- `read` gives each item's decision, and decides only bare replies: no reply takes the default; OK approves the proposed action, or the default if the item has none; SKIP (or SKIP #2) declines or undoes; OK or SKIP with no number covers every item on the slide; the number can come first ("1. OK"). Any reply with words ("SKIP 1 keep the screenshot", "CODEX 2: shorten this") is passed on for the assistant to read, and the default of the item it names is withheld. Replies are read from under the reply marker, from the marker line after its closing `---` or inside it (which holds the slide until someone reads it), from any line typed among the items (a reply to the item above it), and from any line typed above them (a reply for the whole slide; among the first slide's next steps, only with `--sent`); the assistant may be named as CLAUDE, CHATGPT, CODEX, GEMINI, COPILOT or ASSISTANT, as well as by the block's own name. A reply that names no item, a request the instructor wrote outside the blocks, a number the slide doesn't have, or an unfinished reply ("OK and", "OK 1, #") holds every item on its slide; OK and SKIP on the same item are listed to ask about. The reply marker's placeholders copied as they are aren't read as replies. It ends by naming the slides with replies still to read (with `--json`, each slide's `pending`). A slide with no block, in a deck whose other slides have one, is listed to ask about.
- `--sent` names the copy that went to the instructor, for `read`, `clear` and `write`. The blocks that come back are compared with the blocks sent, slide by slide, matched by the slide's ID, so a slide moved since keeps its items: text typed at the end of an item's line is a reply (a bare OK or SKIP decided as usual), a line edited in the middle is a reply to read, and a missing block, an item gone, a slide added and a slide deleted are listed to ask about. A save with no edits changes nothing.
- `clear` removes the blocks and the [a] labels written into object names, before shipping, since screen readers read speaker notes. It leaves the instructor's own notes (below the `***` line) as they are, requests included, and lists the slides that still have a request. It refuses, writing nothing, while replies are still to read; once they have been carried out, `--handled` clears anyway. `clear` and `write` refuse even then if a slide's `***` line was changed (`**`, say), since the instructor's notes below it would go with the block: put the line back first. With `--sent`, a `***` line deleted whole is caught too.

```
python3 review_notes.py write deck.pptx items.json      # writes deck_notes.pptx
python3 review_notes.py read returned.pptx --sent deck_notes.pptx [--json]
python3 review_notes.py clear returned.pptx --sent deck_notes.pptx [--handled]   # writes returned_cleared.pptx
```

`write` and `clear` write a new file, never over an existing one, so the deck with the notes is kept as the record of the review. Deciding what the items say, and carrying out the replies, stay with the assistant.

## rmd_pdf.py: the knitted PDF after Autotag

pdfTeX, which knits R Markdown to PDF, writes no tags, so the PDF's first tags come from Acrobat Pro's Autotag, which guesses wrong in consistent ways ([R Markdown, step 4](../guide/rmarkdown.md#4-remediate-the-knitted-pdf)). This corrects them from a config file of approved texts, kept beside the .Rmd, since every knit needs Autotag and the corrections again.

```
python3 rmd_pdf.py config worksheet.Rmd --not-headings "Course 101" "May 2027"   # drafts worksheet_pdf_config.json
python3 rmd_pdf.py fix worksheet_autotagged.pdf worksheet_pdf_config.json -o worksheet.pdf --rmd worksheet.Rmd
python3 rmd_pdf.py check worksheet.pdf worksheet_pdf_config.json --rmd worksheet.Rmd --against worksheet_autotagged.pdf
```

1. `config` drafts the file from the .Rmd: the headings, the first item of each list (so real lists stay lists), and the `fig.alt` texts in order.
2. **The instructor reviews the file**, and adds the display equations' readings once approved. If the worksheet has real tables, such as a regression table, add some words from each under `keep_tables`; otherwise they are read as text.
3. `fix` runs on the knitted PDF after Autotag: it sorts what Autotag called figures into plots, equations and text; corrects headings and reading order; makes page numbers artifacts; describes links, and makes text of code tagged as a link; and gives inline symbols a screen reader misreads (not-equal, mu) spoken text. `fix` runs its three passes (`remediate_rmd_pdf.py`, `rmd_pdf_postfix.py`, `rmd_pdf_inline_math.py`) in order. It stops, naming the page, if text or a picture has no tag at all, since a screen reader would skip it: tag it in Acrobat, or, if it is right to skip (a running head), list its text under `skip_text` in the file. A number counts as a page number only in the page's top or bottom margin. It lists each link it removes, and never removes one the file describes.
4. `check` (also run at the end of `fix`) exits with status 1 if anything fails: text outside the tags, text in the body of a page marked as decoration (Autotag does this to a line of code or output now and then), the approved texts, the headings against the .Rmd, title and language, links (and link tags with no link behind them, or whose link is gone from the page), reading order (it says where a block jumps, for the file's `merge_ranges`), page numbers, and every page rendering as the Autotagged file did. Then run Acrobat's accessibility checker.

Not handled: a whole page Autotag tagged as one paragraph (the headings check flags it). It needs `pdfplumber` and poppler's `pdftoppm`, and can take a few minutes on a long worksheet.

<a id="reading-tools"></a>

## The reading tools

**Experimental.** Each script's own help, at the top of the file, says how its list or transcript is written. They print what to check, and none of them decides it: a script can't tell a logo from a picture that matters, or a menu from the article.

**To repair a PDF that has tags** (a publisher's, or Autotag's):

```
python3 fix_tags.py draft reading.pdf -o fixes.json        # proposes the fixes, and lists what to check
python3 fix_tags.py table reading.pdf 8 --turned           # the lines of a table printed sideways on page 8
python3 fix_tags.py fix reading.pdf fixes.json --original downloaded.pdf -o reading_fixed.pdf
```

For [a PDF of slides](../guide/slide-pdf.md), `draft` also lists slides with no heading and equations with no reading, and `--original` is the same file again. If the slides had no tags and went through Autotag, it is the PDF from before that.

`fix` makes nothing while the list still has something to check, or if a fix fits more or fewer tags than it should. It first compares each page's letters, numbers and minus signs with the file as downloaded, since Autotag can damage them under a page that looks right. If some differ, it puts back the original's, or stops if it can't. Then it checks its own work: every page looks the same, and all the text is in one tag or skipped on purpose. If not, no file is kept. It doesn't compare the order of the words or the spaces, so run `compare_reading_text.py` on the finished copy too.

**To replace a PDF,** draft a transcript of it, finish that by hand beside the pages, and build the two files. For a Word version of a repaired PDF, `tagged_to_transcript.py` drafts the transcript:

```
python3 draft_transcript.py fonts article.pdf              # what fonts a saved web page has
python3 draft_transcript.py tables article.pdf             # its tables, as rows to paste in
python3 draft_transcript.py draft article.pdf rules.json -o article.md
python3 read_scan.py chapter.pdf -o chapter --first-page 17
python3 read_scan.py sheets.pdf -o sheets --split          # two book pages on each sheet
python3 read_scan.py chapter.pdf --show phrases.txt -o phrases --first-page 17
python3 tagged_to_transcript.py reading_fixed.pdf -o reading

python3 build_transcript.py article.md -o finished         # finished/article.docx and .pdf
python3 compare_reading_text.py article.pdf finished/article.pdf
```

`tagged_to_transcript.py` ends with what to check, such as text it left out: read it before you build. `build_transcript.py` stops at a line it can't take, such as a picture with no description, and leaves no file behind. If a printed page takes more than one page of the PDF, it writes "Page 6" where each one starts instead of numbering the pages. `compare_reading_text.py` exits with status 1 if any word differs; for a web article, expect a long list of menus and ads, and look for the article's own words in it. In a scan it compares the hidden text, which may itself be wrong, so check against the pages.

**To review a reading,** `review_sheet.py write items.json -o sheet.docx` makes the sheet ([what goes in it](../guide/readings.md#5-check-and-review)). It stops if something added or changed doesn't say what was done, or a description has no picture to check it against. It writes a line above the pictures' descriptions, such as "Added alt text to 6 figures (items 1 to 6)", and a list can give a line like that to any other group of items. `read sheet_back.docx --sent sheet.docx` lists each item with its reply, any reply that names no item, and any item that still needs an answer. It finds replies typed beside an item, Word comments and tracked changes too, by comparing the sheet with the copy that went out. It decides nothing: every reply is in words, to be read.

Not handled: equations and code in a transcript (in a repaired PDF, a fix can tag an equation as a formula and add its reading), notes in a repaired PDF moved to where they are cited, and tables or figures in a scan.

## apply_edits.py: a list of edits in one pass

An AI assistant makes the same few kinds of edits on every slide. This makes them from a list, so it doesn't need a script of its own each time, and the list says what was done.

```
python3 apply_edits.py lecture.pptx edits.json --dry-run     # what it would do
python3 apply_edits.py lecture.pptx edits.json -o lecture_review.pptx
```

The top of the script shows each kind of edit. If any can't be made, it says why for each and writes nothing. A change to a slide's words has to name the reply where the instructor agreed ("OK 2, slide 7"), and is refused if it runs across a change of formatting or a link. The script can't tell whether that reply is real, so check it against the notes. A new reading order keeps a decorative cover over what it hides, and is refused if it can't. Afterward the script lists text that is newly covered or no longer covered, and any words that changed without an edit that says so. It doesn't make equations, tables from pictures, builds or speaker notes.

## triage.py: what needs a structural fix

Stage 1 of the [slides chapter](../guide/slides.md#1-structure) fixes structure before anything is described. This lists the slides that may need a structural change:

- **SPLIT:** a build (animation) whose later steps cover earlier content. The PDF shows each slide in its final state, so the covered content is never seen; a cover that animates away is listed even when it is small, since the PDF still draws it. Split the build into slides, or, for a table revealed under covers, use `cells.py`.
- **GROUP:** four or more loose pictures, likely a figure's pieces (`group.py`).
- **TITLE:** no title, an empty one, one inside a group, or one marked decorative, so the slide has no heading in the PDF. A decorative title often comes with a slide pasted from an earlier deck; `decorate.py unmark` makes it readable.

```
python3 triage.py lecture.pptx [--csv triage.csv]
```

Each finding is a place to look, not a verdict: a callout placed over a picture on purpose is listed too. On our untouched Keynote exports, every SPLIT it found was a table revealed under covers.

## Known limits

- **English only.** The rules that rejoin sentence fragments, and the equation readings, use English word lists.
- **`mathspeech.py` is narrow.** In the companion, it writes a symbol or two inside a sentence as words (mu, beta sub 1), since Word announces the start of every equation ([E17](../guide/equations.md#e17)). Full equations stay live Word equations, read by the listener's screen reader and math reader, not by this script; it can also draft a written reading of a full equation for the instructor to review ([E11](../guide/equations.md#e11)). It follows the guide's own reading conventions, not ClearSpeak, and has some statistics habits: S followed by E or D is SE or SD, P followed by C with a number is PC (a principal component), and ~ is "is distributed as" only before a distribution, and "tilde" in a model formula.
- **Code needs a code font.** Code set in a proportional font is read as prose, without code markers or straight quotes. The review list flags lines that look like code, but only by common R and Python patterns.
- **Built around one course.** The heuristics come from one instructor's decks: decks authored in Keynote, exported to .pptx, re-saved in PowerPoint ([before you start](../guide/slides.md#before-you-start)) and remediated in PowerPoint. Decks from other sources may surface cases the scripts don't handle. The review list is there to catch them.
- **The reading tools are experimental.** They were built on 29 readings: 12 web articles, one scanned chapter, and 16 articles, chapters, and reports.
- **Tested** with Python 3.10.12, python-pptx 1.0.2, python-docx 1.2.0, lxml 6.1.3, pikepdf 10.13.0.post1, and pdfplumber 0.11.10; and with Python 3.9.25, the same versions but pikepdf 9.11.0 or 8.15.1 and pdfplumber 0.11.8, which `requirements.txt` picks on Python 3.9.

## How these were developed

See [How this was developed](../README.md#how-this-was-developed) in the main README.
