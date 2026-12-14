# The Word companion

For courses that choose to use one, a text-only Word document is built from a remediated slide deck and posted beside its PDF. It reads like lecture notes: the slides' text in reading order, each figure replaced by its description, and equations kept as live Word equations. Both the PDF and Word companion are made accessible for everyone, but the companion is designed with students who use a screen reader in mind. Students choose the format that works for them.

## Why a companion

**What is written into a deck isn't always what is heard** ([P2](principles.md#p2)). In our testing, NVDA in PowerPoint skipped the descriptions on grouped figures, shapes, and equations, while in Word, equations could be read and explored piece by piece with a math add-on such as MathCAT ([test results](../testing/README.md)).

A screen reader also handles a long Word document well: a listener can jump between headings, count the items in a list, and read a table with its headers. So the companion carries everything the deck says, in a format that reaches a listener most reliably.

**The companion is in addition to an accessible PDF, not instead of one.** In line with federal regulations, every posted document is made accessible ([what every posted file needs](pipeline.md#what-every-posted-file-needs)). Posting a Word companion alongside an accessible PDF better supports students who use a screen reader.

**Evidence:** found in testing ([NVDA with PowerPoint](../testing/README.md#nvda-with-powerpoint); [NVDA with Word](../testing/README.md#nvda-with-word); October 2026).

## What goes in the Word companion

- Slide titles as Word headings, with section headings a level above them where the deck has sections, so a listener can move from slide to slide. Whether the headings carry slide numbers is a [formatting choice](#formatting-choices).
- Slide text in reading order. Decorative objects, slide numbers, and hidden slides are left out, and content repeated from the previous slide is dropped when the title is the same (a build), so a build contributes only what it adds; on a slide with a new title, everything is written again. A repeated line is kept when a new one finishes its sentence, or when an arrow's narration or a symbol leads into it, so nothing new is left without its start or its label. Speaker notes are left out too; a course may choose to include them ([speaker notes](house-style-template.md#speaker-notes-in-the-companion-document)).
- Each figure as its description, in place, marked as a figure ("Figure." before it) so a listener can tell a description from slide text. The marker's wording is a house-style choice ([figures in the companion](house-style-template.md#figures-in-the-companion-document)).
- Equations as live Word equations, which a screen reader with a math add-on can read and step through ([E3](equations.md#e3)). A symbol or two inside a sentence becomes words, since Word announces the start of every equation ([E17](equations.md#e17)), and the pairing of a symbol with its name has to be in the text ([E18](equations.md#e18)).
- Code marked where it begins and ends ("Begin code block", "End code block"; the wording is a house-style choice, [code in the companion](house-style-template.md#code-in-the-companion-document)), with straight quotes within code, so it runs when pasted. Code is told from prose by its monospace font, so code on a slide needs one ([slides, stage 2](slides.md#2-plan)).
- Tables as real tables. Where the slide's table has a header row, it is marked as a header row that repeats; empty spacer rows are left out. A merged cell's value is repeated in each row or column it spans, so every row reads complete on its own. A cell whose meaning is carried by color gets the word as well (higher, lower), because color is never the only signal ([F14](figures.md#f14)); the slide itself is unchanged. Word has no way to mark a header column, so a table's first-column headers are not announced as headers in the companion.
- Numbered lists numbered as on the slide. A new list doesn't continue the previous list's numbering, which Word can otherwise do.
- Space between blocks made with paragraph spacing, never with empty paragraphs, which NVDA announces as "blank" ([NVDA with Word](../testing/README.md#nvda-with-word), October 2026).
- Narration on arrows, joined to the sentence it leads into.
- A document title and a language, like every other posted file, so a screen reader announces the title rather than the file name and reads in the right voice. In Word, the title is under File › Info › Properties (Windows) or File › Properties › Summary (Mac); the language is under Review › Language › Set Proofing Language, with all the text selected. `pptx2word.py` sets both.

## Formatting choices

Beyond that list, the companion's format is a matter of house style. These are our course's preferences; slide numbers and real bullets support peer communication and learning ([P7](principles.md#p7)).

- Every slide gets a numbered heading ("Slide 37:" plus its title, repeated titles included), matching the PDF's page numbers.
- Lists use real bullets, and numbered steps stay numbered.
- R output that is a table becomes a real table.
- No quote marks, colons in sentences turned into commas or dropped, and large numbers written so a screen reader doesn't voice their commas.
- A label joined to the value or sentence it introduces (a percentage and what it counts, a hypothesis label and its hypothesis, a test and its result), where the slide puts them on separate lines; and a symbol joined to its meaning (n means sample size).
- Short math, signs, and ranges written as words in the companion's text, tables included (beta sub 3, fewer than 5, 0.89 to 1.18; [short math and signs](house-style-template.md#short-math-and-signs-in-the-companions-text)).

These are offered as settings, not rules: another course, or another listener, may choose differently. Our choices and their reasons are in the worked house style, [The companion document](house-style-example.md#the-companion-document); the questions to decide are in the template, [The companion document](house-style-template.md#the-companion-document).

## Building it

**By hand.** Copy the slide text into Word in reading order, replacing each figure with its description and retyping equations with Word's equation tool (Insert › Equation). Use Word's heading styles for slide titles, so a listener can move between them.

**With the scripts.** `pptx2word.py` builds the companion from the deck, taking its formatting choices from the course's house style ([settings](../tools/README.md#settings); without one, the template's defaults). It flags table cells whose color may carry a meaning, for the word to be added by hand, and makes a schedule laid out in text boxes a table, for a header row to be added. It keeps a generated copy beside the instructor's edited one. It prints a review list (figures without descriptions, equations it rebuilt, anything else to check by hand) and every number, sign, symbol and label it rewrote for listening, with where it was and what it became. It converts the remediation already in the deck; it does not do the remediation. If a slide can't be converted, the companion says so in its place and the review list flags it, so check that slide by hand. See the [tools](../tools/README.md).

**With an AI assistant.**

| Assistant | Instructor |
|---|---|
| Runs the converter; fixes what the review list flags; does by hand what the converter doesn't yet; keeps the slides' content as it is, listing possible errors by slide rather than correcting them; lists every number it rewrote for listening | Reviews the companion; edits wording |
| Without the converter, builds the companion from the list in [What goes in the Word companion](#what-goes-in-the-word-companion) and the house style | Checks headings, tables, and equations in Word |
| Removes comments and tracked changes from the copy that will be posted | Posts it |

## Checking it

- **Build it last,** from the finished deck, so it carries every fix ([slides: Ship](slides.md#ship)).
- **Listen to part of it** with a screen reader, especially the equations and any tables.
- **Keep the generated copy and the edited copy apart.** Once the companion has been edited by hand, regenerating over it loses the edits; compare the two instead.
- **After posting, a fix goes into every output:** the deck, a fresh PDF, and the companion ([After posting](slides.md#after-posting)).

**Evidence:** our practice.
