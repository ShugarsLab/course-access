# The Word companion

For courses that choose to use one, a text-only Word document is built from a remediated slide deck and posted beside its PDF. It reads like lecture notes: the slides' text in reading order, each figure replaced by its description, and equations kept as live Word equations. Both the PDF and Word companion are made accessible for everyone, but the companion is designed with students who use a screen reader in mind. Students choose the format that works for them.

## Why a companion

**What is written into a deck isn't always what is heard** ([P2](principles.md#p2)). In our testing, NVDA in PowerPoint skipped the descriptions on grouped figures, shapes, and equations, while in Word, equations could be read and explored piece by piece with MathCAT, a math reader for NVDA ([test results](../observations/README.md)).

A screen reader also handles a long Word document well: a listener can jump between headings, count the items in a list, and read a table with its headers. So the companion carries everything the deck says, in a format that reaches a listener most reliably.

**The companion is in addition to an accessible PDF, not instead of one.** In line with federal regulations, every posted document is made accessible ([what every posted file needs](pipeline.md#what-every-posted-file-needs)). Posting a Word companion alongside an accessible PDF better supports students who use a screen reader.

**Evidence:** found in testing ([NVDA with PowerPoint](../observations/README.md#nvda-with-powerpoint); [NVDA with Word](../observations/README.md#nvda-with-word); October 2026).

## What goes in the Word companion

- Slide titles as Word headings, with section headings a level above them where the deck has sections, so a listener can move from slide to slide. Whether the headings carry slide numbers is a [formatting choice](#formatting-choices).
- Slide text in reading order. Decorative objects, objects turned off in the Selection Pane, slide numbers, and hidden slides are left out. In a build (the same title, with everything on the slide before still there), each slide contributes only what it adds. With a heading for every slide, any other slide that shares a title with the one before is written in full, so a formula is heard with its labels and a question with its answers, except for whole sentences that were on the slide before. Those are left out and listed, unless something on the slide seems to need them: a line that points back to them or finishes them, the rest of their list, a question. Text marked decorative is left out even then (but not where the house style asks for a companion [close to the slides](house-style-template.md#how-close-to-the-slides)), so a repeat that the new content needs has to stay readable in the deck ([F10](figures.md#f10)); the converter lists the slides to check. Where slides share one heading, or have none of their own, what repeats under it is written once. A figure or table that is on both slides gets a line saying where it was ("The same as on slide 12"). A table on the slide just before gets one even under a new title, with anything new beside it ("with "less than 0.01" beside the row for 8"). A table filled in over several slides says on each what that slide adds ("Added to the table: Reject Null, Null is false: Correct inference"), and is heard in full on the slide that completes it. In a build, a repeated line is kept when a new one finishes its sentence, when a new item goes under it in a list, or when an arrow's narration or a symbol leads into it, so nothing new is left without its start, its heading, or its label. Speaker notes are left out too; a course may choose to include them ([speaker notes](house-style-template.md#speaker-notes-in-the-companion-document)).
- Each figure as its description, in place, marked as a figure ("Figure." before it) so a listener can tell a description from slide text. The marker's wording is a house-style choice ([figures in the companion](house-style-template.md#figures-in-the-companion-document)).
- Equations as live Word equations, which a screen reader with math support can read and step through ([E3](equations.md#e3)), without the extra spaces around symbols that LaTeX can leave behind. A symbol or two inside a sentence becomes words, since Word announces the start of every equation ([E17](equations.md#e17)), and the pairing of a symbol with its name has to be in the text ([E18](equations.md#e18)).
- Code marked where it begins, and where it ends if plain text follows ("Begin code block", "End code block"; a heading, figure, equation or table marks the end by itself; the wording is a house-style choice, [code in the companion](house-style-template.md#code-in-the-companion-document)), with straight quotes within code, so it runs when pasted. Code is told from prose by its monospace font, so code on a slide needs one ([slides, stage 2](slides.md#2-plan)).
- Tables as real tables. Where the slide's table has a header row, it is marked as a header row that repeats; empty spacer rows are left out. A merged cell's value is repeated in each row or column it spans, so every row reads complete on its own. Where the headings of a two-way table's columns and rows are text boxes above it and to its left ([slides, stage 2](slides.md#2-plan)), a line before the table names them ("Columns: Any fireplace. Rows: Central air."). A short label grouped with the table, beside it or under it, is said with the cell next to it ("Type II error labeled β"). A cell whose meaning is carried by color gets the word as well (higher, lower), because color is never the only signal ([F15](figures.md#f15)), and so does one singled out by a circle, an arrow or shading; the slide itself is unchanged. No row splits over two pages. A note that explains a mark in the table (\* p < .05) goes just before the table, labeled "Table notes", so a listener knows what the mark means before meeting it; other notes stay where they are. Word has no way to mark a header column, so a table's first-column headers are not announced as headers in the companion.
- Numbered lists numbered as on the slide. A new list doesn't continue the previous list's numbering, which Word can otherwise do.
- Everything aligned left: text, tables and the numbers in them, and equations, which Word otherwise centers. The slides keep their design.
- Space between blocks made with paragraph spacing, never with empty paragraphs, which NVDA announces as "blank" ([NVDA with Word](../observations/README.md#nvda-with-word), October 2026).
- Narration on arrows, and a key's lead-in ("v sub i means"), joined to the text it leads into. A description of a line or an arrow that ends with a period follows the short label it belongs to ("Human-entered text: A person types through the letter g."), or is a line of its own, marked "Figure." ([F16](figures.md#f16)).
- A sentence added to explain a mark or an abbreviation, such as "(R)", goes before the first line that uses it.
- A document title and a language, like every other posted file, so a screen reader announces the title rather than the file name and reads in the right voice. In Word, the title is under File › Info › Properties (Windows) or File › Properties › Summary (Mac); the language is under Review › Language › Set Proofing Language, with all the text selected. `pptx2word.py` sets both.

## Formatting choices

Beyond that list, the companion's format is a matter of house style. These are our course's preferences; slide numbers and real bullets support peer communication and learning ([P7](principles.md#p7)).

- Things are said once, with a line pointing back to anything repeated. A companion can also stay closer to the slides, with everything written again on each slide that shows it, or read more like a document of its own ([how close to the slides](house-style-template.md#how-close-to-the-slides)).
- Every slide gets a numbered heading ("Slide 37:" plus its title, repeated titles included), matching the PDF's page numbers; a build shares one heading ("Slides 37 to 40").
- Lists use real bullets, and numbered steps stay numbered.
- R output that is a table becomes a real table.
- No quote marks, colons in sentences turned into commas or dropped, and large numbers written so a screen reader doesn't voice their commas.
- A label joined to the value or sentence it introduces (a percentage and what it counts, a hypothesis label and its hypothesis, a test and its result), where the slide puts them on separate lines; and a symbol joined to its meaning (n means sample size).
- Short math, signs, ranges, and negative numbers written as words in the companion's text, tables included (beta sub 3, fewer than 5, 0.89 to 1.18, negative 0.32; [short math and signs](house-style-template.md#short-math-and-signs-in-the-companions-text)).

These are offered as settings, not rules: another course, or another listener, may choose differently. Our choices and their reasons are in the worked house style, [The companion document](house-style-example.md#the-companion-document); the questions to decide are in the template, [The companion document](house-style-template.md#the-companion-document).

## Building it

**By hand.** Copy the slide text into Word in reading order, replacing each figure with its description and retyping equations with Word's equation tool (Insert › Equation). Use Word's heading styles for slide titles, so a listener can move between them.

**With the scripts.** `pptx2word.py` builds the companion from the deck, taking its formatting choices from the course's house style ([settings](../tools/README.md#settings); without one, the template's defaults). It flags table cells whose color may carry a meaning, for the word to be added by hand, and makes a table laid out in text boxes a real one, with its header row to check or add. It also flags what a listener may miss: a mark such as † in a table cell that no line explains (not stars, a convention), a label beside a table that only its place explains, a fill-in line (____), words crossed out, an answer that a build shows only in bold, in color, or by a new order, and a link to another slide, which it can't keep. It keeps a generated copy beside the instructor's edited one. It prints a review list (figures without descriptions, equations it rebuilt, anything else to check by hand) and every number, sign, symbol and label it rewrote for listening, with where it was and what it became. It converts the remediation already in the deck; it does not do the remediation. If a slide can't be converted, the companion says so in its place and the review list flags it, so check that slide by hand. See the [tools](../tools/README.md).

**With an AI assistant.**

| Assistant | Instructor |
|---|---|
| Runs the converter; fixes what the review list flags; does by hand what the converter doesn't yet, in the course's house style, and lists each hand fix; keeps the slides' content as it is, listing possible errors by slide rather than correcting them, and proposing any new sentence rather than adding it; lists every number it rewrote for listening | Reviews the companion; edits wording; approves any sentence the slides don't have |
| Without the converter, builds the companion from the list in [What goes in the Word companion](#what-goes-in-the-word-companion) and the house style | Checks headings, tables, and equations in Word |
| Removes comments and tracked changes from the copy that will be posted | Posts it |

**The default settings.** If the house style doesn't say [how close to the slides](house-style-template.md#how-close-to-the-slides) the companion should stay, use *balanced*, and say so once, when you hand back the finished files, without the name:

> The Word version was made with the default settings. Let me know if you'd like to go through the options, including a version that follows each slide more directly, with repeated content written each time.

If they'd like to, go through the entries under [the companion document](house-style-template.md#the-companion-document) a few at a time. The listener's answer comes first, if there is one. Record the choices in the house style, and the question doesn't come up again. For the version that follows each slide (*close to the slides*), run `pptx2word.py` with `--house-style` and a copy of the course's house style with only that entry changed. If there is no house style, use a file that holds only that entry.

## Checking it

- **Build it from the finished deck,** after the review, so it carries every decision. If the PDF check then changes the deck ([slides: Ship](slides.md#ship)), make the same change in the companion.
- **Run `companion_check.py`** on the finished document, after any hand edits. It flags a heading with nothing under it, a table with no header row marked, merged cells, a row that can split over two pages, an empty paragraph, a sign the house style writes as a word, a sentence that runs into the next, and similar slips.
- **Read it from start to finish without the slides.** Where a line makes sense only with the slide in view (an arrow, "these", "the next label"), fix the description in the deck and build the companion again, so the PDF gets the fix too.
- **Look at every page of the finished file.** Fix what looks wrong (an equation run together, a table cut off, a heading alone at the foot of a page), then look again.
- **Listen to part of it** with a screen reader, especially the equations and any tables.
- **To ask a student which choices suit them,** send them [the Word companion: choices you can ask for](../students/word-companion-choices.md). For a student who uses NVDA, [reading equations in Word with NVDA](../students/reading-equations-in-word-with-nvda.md) covers the setup.
- **Keep the generated copy and the edited copy apart.** Once the companion has been edited by hand, regenerating over it loses the edits; compare the two instead.
- **After posting, a fix goes into every output:** the deck, a fresh PDF, and the companion ([After posting](slides.md#after-posting)).

**Evidence:** our practice.
