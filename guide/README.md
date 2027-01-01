# Guide for accessible teaching

This page organizes our guidance and advice for making learning materials accessible, with a focus on accessibility for students who use screen readers.

Everything here can be done by hand, though the Python [tools](../tools/) can be used to speed up parts of it. We expect most instructors to work with an [AI assistant](../ai-assistant/README.md), so every chapter is written to be handed to one, and says what the assistant does and what the instructor decides.

The same steps work for staff who prepare an instructor's files for a student. Where the guide says "the instructor", that is whoever is reviewing the work, and questions about content can be passed on to the instructor.

## Start here

Approaching accessibility for students who use screen readers.

| Chapter | What it's for |
|---|---|
| [Principles](principles.md) | The principles behind the guide |
| [How screen readers read course materials](screen-readers.md) | An orientation for anyone who has never used a screen reader *(early draft)* |
| [The remediation pipeline](pipeline.md) | The order of the work, why it matters, and each kind of material at a glance |

## By material

Step-by-step workflows for what's in front of you. Start from the course's [house style](house-style-template.md), or from the template's defaults if the course doesn't have one yet (see [P1](principles.md#p1)).

| Chapter | What it's for |
|---|---|
| [Slides](slides.md) | A PowerPoint deck, from structure to the posted PDF |
| [The Word companion](word-companion.md) | A text-only Word document built from the finished deck, designed for listening |
| [A PDF of slides](slide-pdf.md) | Repairing the PDF when there is no source file *(experimental)* |
| [Readings](readings.md) | Journal articles, book chapters, web articles and scans: repairing a PDF's tags, or replacing the PDF |
| [R Markdown worksheets](rmarkdown.md) | Documents knitted from R Markdown: describing plots in the source, checking the HTML (the format we recommend posting), and remediating a PDF if you post one |
| [Keynote and Google Slides](keynote-google-slides.md) | Decks made in Keynote or Google Slides, remediated in PowerPoint *(in progress)* |
| [Beamer](beamer.md) | Decks written in LaTeX: why they need a different route, and the routes to test *(drafted as analysis)* |

## Reference

For looking up a rule while working, or for giving to an AI assistant along with the principles and the house style.

| Chapter | What it's for |
|---|---|
| [Figures](figures.md) | Rules F1, F2, …: what needs a description, how much to say, builds and repetition, what to describe, symbols, and voice |
| [Equations](equations.md) | Rules E1, E2, …: where equations are heard, writing spoken readings, and equations in figures and sentences |
| [House style: template](house-style-template.md) and [worked example](house-style-example.md) | The course's own choices (spelling, terms, symbols, the companion's format), decided up front and refined as the course goes |
| [WCAG coverage](wcag-coverage.md) | The parts of WCAG 2.1 AA beyond screen-reader access, how far the pipeline covers them, and a [final checklist](wcag-coverage.md#final-checklist) |

## Where each rule comes from

Every rule in the reference chapters ends with an **Evidence** line using these labels, and the worked house style uses them where a choice rests on more than the instructor's preference, so a reader can tell a tested result from a habit:

- **Our practice:** how we already wrote descriptions or readings, or a decision made while remediating and kept since.
- **Our analysis:** reasoning about the problem rather than a tested result.
- **Inferred from edits, then confirmed:** a pattern we noticed in how drafts were revised (including the instructor's blind review of AI drafts), adopted as a rule once we confirmed it.
- **Found in testing:** heard with a screen reader. These give the screen reader, the program, and the month, and link to [test results](../observations/README.md), because results can change with versions.
- **Found by inspecting files:** checked in a file's structure (PDF tags, HTML, the .pptx), not by ear.
- **From a listener's feedback:** what a screen-reader user told us about materials they used.
- **Advice we received:** from accessibility specialists, adopted after review.
- **Published documentation:** what a program's or standard's own documentation says, not yet checked by us.

A line can combine labels ("our practice; found in testing"). Anything not yet tested is listed in each chapter's *Untested or open* section.

## Related

- [Working with an AI assistant](../ai-assistant/README.md): instructions for an assistant that works on your files (tested with Claude and Codex on slide decks), and a prompt for any AI chat tool.
- [Worked example](../examples/measuring-an-attitude/README.md): one short deck before and after, with the full review in between. There is also [a worksheet](../examples/correlation-worksheet/README.md), before and after.
- [Observations](../observations/README.md): what we heard with screen readers and found by inspecting files, with the software and dates; the evidence the rules cite. The [test kits](../observations/kits/README.md) are in the same folder.
- [Tools](../tools/README.md): the Python scripts.
- **For students:** [reading equations in Word with NVDA](../students/reading-equations-in-word-with-nvda.md), [choices in the Word companion](../students/word-companion-choices.md) with a [listening sheet](../students/listening-sheet.docx), and [working in R with a screen reader](../students/working-in-r-with-a-screen-reader.md).
