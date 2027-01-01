# Test results

What we found when we tested our materials, in one place: the evidence the guide's rules cite. The guide's chapters state the rules that follow from these results and link here, rather than repeating them.

Two kinds of result are recorded:

- **Heard with a screen reader:** a person listened to a file with a screen reader and noted what came through.
- **Found by inspecting the file:** the file's structure (PDF tags, HTML, the .pptx) was checked directly, without listening. Correct structure is necessary for a good listening experience, but it is not proof of one.

Each result gives the screen reader, the program, and the month, with versions where we recorded them, because results change with versions. Results added from now on should record versions. Each set of results lists the rules it supports.

Results from other setups are welcome, especially from screen-reader users and from screen readers and programs we haven't tested: see [Contributing](../CONTRIBUTING.md#share-test-kit-results). New results are added under their setup, or as a new setup, with the same details.

This folder holds this page and the [test kits](kits/README.md), ready-made files for some of these checks that anyone can run with a screen reader. More will be added here as our testing grows. Tests of the AI prompts are logged with the prompts, in the [prompt test log](../ai-assistant/prompt-test-log.md).

## At a glance

| Setup | Main result | Rules it supports |
|---|---|---|
| [NVDA with PowerPoint](#nvda-with-powerpoint) | Alt text on groups, shapes, and equations is not read; equations are not read as math | [P2](../guide/principles.md#p2), [E3](../guide/equations.md#e3), [F16](../guide/figures.md#f16) |
| [NVDA with Word](#nvda-with-word) | Live equations are read and can be explored | [E3](../guide/equations.md#e3), [the Word companion](../guide/word-companion.md) |
| [VoiceOver with Word](#voiceover-with-word) | An equation is read as math; some signs, raised numbers, and code are misread as typed | [The Word companion](../guide/word-companion.md), [E17](../guide/equations.md#e17) |
| [VoiceOver with Preview, on a PowerPoint PDF](#voiceover-with-preview-on-a-pdf-exported-from-powerpoint) | Alt text is read; an equation with alt text is heard up to four times | [E4](../guide/equations.md#e4), [E5](../guide/equations.md#e5) |
| [VoiceOver with Safari, knitted HTML](#voiceover-with-safari-on-knitted-html) | Display equations read well; inline math breaks up the sentence | [R Markdown worksheets](../guide/rmarkdown.md#3-check-the-knitted-html) |
| [VoiceOver with RStudio](#voiceover-with-rstudio) | Line-by-line reading works through long files; continuous reading doesn't | [Working in R with a screen reader](../students/working-in-r-with-a-screen-reader.md#reading-long-files) |
| [maidr from the R console](#maidr-from-the-r-console) | An explorable plot can be moved through by keyboard and heard | [Working in R with a screen reader](../students/working-in-r-with-a-screen-reader.md#explore-a-plot-by-sound-maidr) |
| [Inspections of files](#found-by-inspecting-files) | Keynote's PDF export, Autotag, maidr in knitted documents, and others | Linked below |

---

## Heard with a screen reader

### NVDA with PowerPoint

*October 2026. NVDA on Windows, reading .pptx decks in PowerPoint's Slide Show mode; NVDA and PowerPoint versions not recorded.*

- **Alt text on a group is not read.** NVDA reads the objects inside the group one by one instead, so a figure built from shapes is heard as a list of fragments.
- **Alt text on arrows and other shapes is not read.** Narration written on an arrow reaches a listener only through the Word companion.
- **Equations:** NVDA read neither PowerPoint's own equations nor alt text written on them. NVDA's documented math support covers native equations in Word and equations made with MathType, not PowerPoint's own equations.
- **Alt text on pictures is read.**
- **Inline Greek letters** typed as ordinary text (μ, σ, α inside a sentence) are read correctly.
- **A superscript 2** is not read as "squared."
- **Punctuation is voiced:** parentheses, quote marks, and colons.
- **Object names** from the Selection Pane ("Line", "Group 10") are read aloud.
- **Repeated slide titles marked decorative:** NVDA still announced the slide number. This rests on a single test.

Supports: [P2](../guide/principles.md#p2); [How to check and deliver alt text](../guide/figures.md#how-to-check-and-deliver-alt-text); [F10](../guide/figures.md#f10), [F16](../guide/figures.md#f16); [E3](../guide/equations.md#e3), [E8](../guide/equations.md#e8), [E12](../guide/equations.md#e12), [E15](../guide/equations.md#e15); the house style's quote marks and Greek letters ([worked example](../guide/house-style-example.md#punctuation-and-symbols)); naming objects in a shared .pptx ([Slides: Ship](../guide/slides.md#ship)).

### NVDA with Word

*October 2026. NVDA on Windows with its built-in MathCAT (2026.1 or later), reading Word documents; exact version not recorded.*

- **Native Word equations are read, and can be explored** piece by piece (term, numerator, subscript) instead of being heard once at speed.
- **Word announces the start of every equation,** even one holding a single symbol, which helps for a full equation and gets in the way for one letter.
- **An empty paragraph is announced as "blank."**

Supports: [E1](../guide/equations.md#e1), [E3](../guide/equations.md#e3), [E17](../guide/equations.md#e17), [E18](../guide/equations.md#e18); [The Word companion](../guide/word-companion.md).

### VoiceOver with Word

*December 2026. VoiceOver on macOS Tahoe 26.6.2 with its default settings (punctuation set to Some), Word for Mac 16.118.1, reading the [listening sheet](../students/listening-sheet.docx) from start to finish.*

- **A full equation was read as math.** VoiceOver gave no instructions for moving through its parts, and the listener didn't find a way. In tables, it did give instructions, though moving through them was still hard.
- **A minus sign was read as "minus",** sometimes hard to tell from the word before it. "Negative", written out, was easier to follow.
- **A range typed with a dash** (18–44) was read as "18 dash 44". **The sign in "<5 people"** was read as "less than". The plus or minus sign and the multiplication sign were read correctly.
- **A raised 2 was not read as "squared":** R² came out as "R two". β with a lowered 3 came out as "Greek letter beta 3".
- **Quote marks, a colon, and commas in numbers** were not said aloud, so the versions with and without them sounded the same.
- **Code lost its parentheses:** `scores <- c(4, 2, 5)` was read as "scores less than C 4 2 5".

Supports: [E17](../guide/equations.md#e17); the converter's defaults for ranges and negative numbers ([The Word companion](../guide/word-companion.md)); [Working in R with a screen reader](../students/working-in-r-with-a-screen-reader.md#set-up-rstudio) (punctuation).

### VoiceOver with Preview, on a PDF exported from PowerPoint

*October 2026. VoiceOver on macOS Tahoe 26.6.2, reading a tagged PDF exported from PowerPoint, in Preview.*

- **Alt text on figures is read.**
- **Every equation is read with PowerPoint's own spoken reading,** whether or not alt text was written. An equation that also had alt text was heard up to four times: the alt text, then PowerPoint's reading, then both again from a second tag. An equation without alt text was read once.
- **Equations inside a described figure** are read after the figure's description.
- **PowerPoint's readings have defects:** a function name spelled out letter by letter ("l o g sub e"), stray punctuation ("a. times b"), and "start equation mu" for a lone symbol in a sentence.

How NVDA and JAWS read the same PDF is untested.

Supports: [E1](../guide/equations.md#e1), [E4](../guide/equations.md#e4), [E5](../guide/equations.md#e5), [E12](../guide/equations.md#e12), [E15](../guide/equations.md#e15).

### VoiceOver with Safari, on knitted HTML

*October 2026. VoiceOver on macOS Tahoe 26.6.2, reading an R Markdown worksheet knitted to HTML (equations shown with MathJax), in Safari.*

- **Display equations** were read well as a whole and could be explored piece by piece.
- **Inline math** in a sentence was read as a separate item, breaking up the sentence; some italics did the same.
- **Every equation is a Tab stop,** MathJax's default.

NVDA has not been tested with the knitted HTML.

Supports: [R Markdown worksheets, stage 3](../guide/rmarkdown.md#3-check-the-knitted-html).

### VoiceOver with RStudio

*October 2026. VoiceOver on macOS Tahoe 26.6.2, RStudio 2026.09.0+174, with the files in the [long-file test kit](kits/rstudio-long-files/README.md).*

- **Moving line by line** with the Down arrow read every line of two 400-line files to the end, with short lines and with long ones.
- **Reading continuously** in the Source editor read the current line and then left the editor; in the Visual editor it stopped after about 30 lines, and started from the top whatever the cursor's position.

A screen reader on Windows has been observed to stop after about 200 lines when reading continuously; that has not yet been tested systematically.

Supports: [Working in R with a screen reader](../students/working-in-r-with-a-screen-reader.md#reading-long-files).

### maidr from the R console

*October 2026. maidr 0.4.0, R 4.6.0.*

- A plot opened with maidr's `show()` from the console could be explored by keyboard and heard.

What maidr does to knitted documents is under [inspections](#found-by-inspecting-files), below.

Supports: [Working in R with a screen reader](../students/working-in-r-with-a-screen-reader.md#explore-a-plot-by-sound-maidr).

---

## Found by inspecting files

Checked in the files themselves, not by ear.

| What | Result | Where it matters |
|---|---|---|
| Alt text in decks exported from Keynote (October 2026) | The alt-text field arrives filled with the picture's file name or the word *Image*. One deck reported alt text on 112 of 112 images and had no real descriptions. | [`alt_audit.py`](../tools/README.md#alt-text-audit); [figures](../guide/figures.md#how-to-check-and-deliver-alt-text) |
| Keynote's own PDF export (October and November 2026; two decks, the second exported from a remediated Keynote file) | No document language; the file name as the title; headings throughout (in the first deck, every bullet a top-level heading); text boxes, shapes, and connectors tagged as figures, many with object names (Title 1, Shape) as alt text; table headers lost. | [Slides](../guide/slides.md) (export the PDF from PowerPoint) |
| Header rows in a PDF exported from PowerPoint (October 2026) | Header flags set in PowerPoint became header cells in the PDF's tags. | [F12](../guide/figures.md#f12) |
| Tables and figure pieces marked decorative, in a PDF exported from PowerPoint for Mac (December 2026; one 56-slide deck) | The 13 repeated tables marked decorative were left out of the PDF's tags; the six kept readable were tagged as tables, with header cells. Figures drawn from animated pieces, described on one piece with the others marked decorative, came out as one figure with the whole description. | [F10](../guide/figures.md#f10); [slides, stage 1](../guide/slides.md#1-structure) |
| Acrobat's Autotag on a publisher's well-tagged article (October 2026) | Made the structure worse: sections and subsections dropped two heading levels, the author's name became a heading, and the title was tagged twice. | [Readings](../guide/readings.md#get-the-tags); [E6](../guide/equations.md#e6) |
| Acrobat's Autotag on 13 articles and chapters with no usable tags (December 2026) | In one, the letters printed as one (fi, fl) lost their second letter in the stored text, in 94 places: "define" became "defne". Every page looked the same. In two others, a copyright sign in the running foot became an unknown character. The words of the other ten were unchanged. | [Readings](../guide/readings.md#get-the-tags) |
| Acrobat's automatic equation readings (October 2026) | A long fraction was read as "numerator, 1 plus 1 plus … 14 end numerator", losing the denominator and the result; "start equation element of" for x ∈ S; "equals 1 sixth" for = 1/6 (correct). | [E6](../guide/equations.md#e6) |
| Autotag on knitted R Markdown PDFs (October and November 2026) | Plots, display equations, and lines of code all tagged as figures (27 on one worksheet: 6 plots, 10 equations, 11 lines of code or output); run-in headings and code read out of order; `\neq` and `\mu` come through as characters likely read as "equals" and "micro". Later worksheets added: a paragraph containing math, or inline math alone, tagged as a figure; a bold lead-in tagged as a heading; a model table's notes tagged as footnotes; a link made from code text that looked like a web address; a whole page tagged as one paragraph; page numbers tagged as paragraphs; superscripts in inline math with nothing marking them. | [R Markdown worksheets, stage 4](../guide/rmarkdown.md#4-remediate-the-knitted-pdf) |
| Two ways to make a PDF from Word for Mac (December 2026; one 10-page syllabus) | File › Save As › PDF kept all 33 headings, the lists, the table, the links, and both figure descriptions. The Word file had no title, and the PDF's title came out as "in". The table had no header row, so its first row was tagged as headers. Once both were added in Word, both came through. The same file made with Print had no tags at all: no headings, lists, links, or descriptions, and no language. | [What every posted file needs](../guide/pipeline.md#what-every-posted-file-needs) |
| Printing knitted HTML to PDF from Chromium (October and December 2026) | Chromium's PDF output, with tagging turned on by a script, produced a tagged file: alt text on figures, headings, title, and code as text. A file saved with Chrome's Save as PDF, which uses the same engine, not yet checked. The macOS print dialog does not tag. Three book chapters printed with Chrome (December 2026) kept headings, lists, links, tables, and figure descriptions, but none of their 138 equations had a tag or a reading. | [R Markdown worksheets, alternatives](../guide/rmarkdown.md#alternatives-we-tried-or-considered) |
| `maidr::maidr_on()` in knitted documents (R 4.6.0, maidr 0.4.0, rmarkdown 2.31, and knitr 1.51; October 2026) | ggplot2 plots in the HTML became maidr plots, but their `fig.alt` text and captions were dropped; ggplot2 plots disappeared from the knitted PDF; base R plots were unchanged; maidr's code loads from the web, unpinned, each time the page opens. | [R Markdown worksheets, alternatives](../guide/rmarkdown.md#alternatives-we-tried-or-considered) |

## Not yet tested

- JAWS and Narrator, with any of our materials.
- NVDA with the PDF exported from PowerPoint, and with knitted HTML.
- Any remediated knitted R Markdown PDF, or any remediated reading, by ear.
- Whether a screen reader skips a table marked decorative in PowerPoint itself.
- Whether alt text survives a Google Slides download to .pptx.
