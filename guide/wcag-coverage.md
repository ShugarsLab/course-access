# WCAG coverage

Under the 2024 ADA Title II rule, public colleges and universities must make web content, including course documents posted to a learning management system, meet WCAG 2.1 Level A and AA. The compliance date for large public entities is April 26, 2027.

We treat WCAG as the floor, not the goal. For students who use screen readers, the pipeline goes well beyond it: WCAG requires a text alternative for every figure, but not one that teaches, and the guide's conventions are built around what a listening student needs in order to learn. This page is the other side of that: the WCAG success criteria that matter for course materials, and how far the pipeline covers each, so the gaps are visible and can be filled. A [final checklist](#final-checklist) for the files you are about to post follows the table.

This is a working list, not legal advice. Instructors should check their institution's own guidance. Built-in checkers (PowerPoint's and Word's Check Accessibility, Acrobat's accessibility check) are a useful first pass for several rows below, though they check presence more than quality.

**Status:** *Covered* = a stage of the pipeline handles it. *Partly* = handled for some materials or by convention without a check. *Not yet* = not addressed.

| Area | WCAG 2.1 success criteria | What it means for course materials | Status |
|---|---|---|---|
| Text alternatives | 1.1.1 Non-text content (A) | Every image, chart, and figure has a description or is marked decorative; equations are read | Covered: the core of the pipeline |
| Audio and video | 1.2.1, 1.2.2, 1.2.3 (A); 1.2.4, 1.2.5 (AA) | Captions for recorded and live video; transcripts for audio; audio description, or a text alternative, for what is only shown | Partly: a video shown in class is a still picture with a description in what is posted ([slides, stage 2](slides.md#2-plan)). Not yet: captions for lecture recordings, and for videos assigned to students |
| Structure | 1.3.1 Info and relationships (A) | Real headings, lists, and tables with header rows; tagged PDFs | Covered for slides, PDFs, and the Word companion; Partly for R Markdown |
| Reading order | 1.3.2 Meaningful sequence (A) | Slide objects and PDF tags in the order the content should be read | Covered (stage 4) |
| Instructions that rely on sight | 1.3.3 Sensory characteristics (A) | No instructions that work only by shape, color, or position: the red line, the box on the right | Partly: checked on slides by a person or an assistant, not by a script, while proofreading (stage 2) |
| Color as the only signal | 1.4.1 Use of color (A) | Chart series, highlights, and status not told apart by color alone | Partly: checked on slides by a person or an assistant, not by a script (stage 2). Descriptions carry in words what color encodes, and figures we make use a colorblind-safe palette and a second cue such as shape or line type ([F15](figures.md#f15)) |
| Text contrast | 1.4.3 Contrast, minimum (AA) | Text at least 4.5:1 against its background (3:1 for large text), including text on images | Covered for slides: theme check before starting; stage 2 measures text against the rendered slide, and [`contrast.py`](../tools/README.md#contrastpy-is-the-text-readable-against-its-background) lists failures from the deck file, holding all text to 4.5:1 by default, since PowerPoint's and learning-management checkers flag some large text below it. For R Markdown, the colors of code and links are fixed in [stage 2](rmarkdown.md#2-repair-the-source) |
| Graphics contrast | 1.4.11 Non-text contrast (AA) | Chart lines, markers, and other graphics needed to understand content at least 3:1 against adjacent colors | Partly: R Markdown worksheets ask for 3:1 contrast for plot lines and points with a colorblind-safe palette ([R Markdown, stage 1](rmarkdown.md#1-describe-figures-in-the-source)); a check on rendered figures, with color-vision simulation, is planned |
| Resize and reflow | 1.4.4 Resize text, 1.4.10 Reflow (AA) | Content readable when enlarged; for documents, mostly a matter of format | Partly: the Word companion and HTML reflow, one reason we recommend posting worksheets as HTML; a slide PDF does not |
| Images of text | 1.4.5 Images of text (AA) | Screenshots of text and code become real text | Covered (stage 2) |
| Text spacing, hover content | 1.4.12, 1.4.13 (AA) | Mostly web pages, such as knitted HTML worksheets | Not yet checked |
| Keyboard | 2.1.1, 2.1.2 (A) | Interactive content (HTML worksheets, embedded widgets, explorable plots) works without a mouse | Partly: maidr's explorable plots tried by ear from the R console; not yet in posted HTML, since in knitted documents maidr removed alt text and captions |
| Timing and motion | 2.2.1, 2.2.2 (A); 2.3.1 (A) | No auto-advancing content without control; moving content can be paused, and animated GIFs are still pictures in what is posted; nothing flashes more than three times a second | For slides: stage 2 covers animated GIFs and videos. Not yet: videos on course pages |
| Titles | 2.4.2 Page titled (A) | Every file has a document title, not a file name, as its title | Covered at ship for slides and PDFs; set by the converter for the Word companion; set in the source and checked for knitted HTML ([R Markdown, stages 2 and 3](rmarkdown.md#2-repair-the-source)) |
| Link text | 2.4.4 Link purpose (A) | Link text says where it goes; no bare URLs or click here | Partly: checked on slides (stage 2) and in R Markdown ([stage 2](rmarkdown.md#2-repair-the-source)) by a person or an assistant, not by a script |
| Headings | 2.4.6 Headings and labels (AA) | Headings describe their sections | Partly: slide titles become headings in the Word companion |
| Language | 3.1.1 Language of page (A); 3.1.2 Language of parts (AA) | Each file's language is set; passages in another language are marked | 3.1.1 Covered at ship for the PDF, by the converter for the Word companion, and in the source for knitted HTML; 3.1.2 Not yet (for example, non-English names or quotations in readings) |
| Forms | 3.3.1, 3.3.2 (A); 4.1.2 (A) | Fillable PDFs and Word forms, such as assignment templates, have labeled fields | Not yet |

## Final checklist

For the exact files you are about to post, after the last change to any of them. If an assistant did the work, its summary says what it checked; the rest is yours to check. The scripts are optional: each line can also be checked by hand.

**The deck**

- Every OPEN item is answered or has taken its default, and the review notes and labels are cleared.
- `check_deck.py` has been run on this file, and each thing it lists is fixed or explained.
- PowerPoint's Check Accessibility has been run on this file, and each flag is fixed or explained, by slide and object.
- In the copy you teach from, your own speaker notes are still there.
- In a PowerPoint you post, nothing private is left: look through its speaker notes, comments, hidden slides, and objects turned off in the Selection Pane ([a copy to post](slides.md#ship), step 7).

**The PDF**

- It was exported from PowerPoint, from this version of the deck, with the accessibility option.
- Someone has paged through it for clipped text, missing pictures, and colors that changed.
- `pdf_audit.py --check` flags nothing. Every page has a heading, every figure has a description, tables have header cells, and the title and language are set.
- Each equation has a reading, and each reading is right (`pdf_audit.py --formulas`).

**The Word companion,** if there is one

- It was built from this version of the deck, or updated to match.
- `companion_check.py` has been run after the last edit by hand.
- No equation, table, or answer on the slides is missing from it. Each fix by hand is listed, and it has no sentence the instructor hasn't approved.

**What no script checks**

- Whether a description is accurate, and whether it says what the lesson needs.
- Whether the reading order follows the lecture. The scripts find only some problems.
- Whether color is the only way to tell two things apart.
- Text that `contrast.py` lists as not checked (over a gradient, or over a picture with light and dark parts), and the contrast of lines, markers, and other graphics.
- Text that fits in PowerPoint but is clipped in the PDF.
- Captions for lecture recordings and for videos students watch on their own, audio, and forms, which this repository doesn't cover yet.
- How any of it sounds. Listen to a few slides, an equation, and a table if you can.

If something on this list wasn't checked, say so when you hand the files over. "Not checked" is more useful than "passed".

**Evidence:** our practice; what assistants left out or overstated at the finish, in test runs in December 2026.

## Outside the scope of documents

Some obligations sit with the institution or with other tools rather than with an instructor's files: course pages in the learning management system, publisher platforms and other third-party content, quizzes and their timing, and individual accommodations for a student, which remain a separate obligation.

## Where these checks sit in the pipeline

- **Before you start, once per course:** the theme's colors, for text contrast. Fixed in the theme (and the source file, for decks authored elsewhere), so the fix is made once.
- **Stage 2 (Plan), alongside proofreading:** text contrast measured on the rendered slides, color-only meaning, wording that only works by sight, link text, animated GIFs. Each is a plan item the instructor can skip.
- **Ship:** PowerPoint's Check Accessibility as a baseline before export; document title and language on every output.
- **R Markdown:** a colorblind-safe default palette in the worksheet setup, with 3:1 contrast for plot lines and points; the document title and language set in the source and checked in the HTML.

## Next steps

Planned additions are listed in the [roadmap](../ROADMAP.md).
