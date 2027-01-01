# course-access: Accessible teaching materials

**Version 1.0, January 2027.** Changes are listed in the [changelog](CHANGELOG.md).

This repository helps instructors make their content more accessible. We focus specifically on making quantitative content—including equations, figures, and code—accessible to students using a screen reader. The included guidance and tools are developed more broadly for instructors working to meet federal accessibility requirements (WCAG 2.1 Level A and AA, under the ADA Title II rule). Support for specific elements of WCAG is tracked in [WCAG coverage](guide/wcag-coverage.md). For more details on the principles underlying this repository, jump to [making learning accessible](#making-learning-accessible).

## Using this repository

While everything in the [guide](guide/README.md) can be done by hand, with no AI tool or programming, we expect most instructors will find it helpful to work with **an AI assistant that can change your files** (Claude or Codex, for example). The scripts in [tools](tools/README.md) speed up the parts that are tedious to check by hand.

Our AI-assisted pipeline intentionally centers instructor expertise. Through an interactive review, an AI assistant can help you understand and make the teaching decisions that matter for accessibility. To see what a review looks like, open the [worked example](examples/measuring-an-attitude/README.md): one short slide deck before and after, with the assistant notes and instructor replies in between.

**Before you upload anything,** use a tool your institution has approved for course materials, and check its privacy and access settings: some tools can read other files on your computer. Don't upload anything about students.

**AI assistants:** read [instructions for an AI assistant](ai-assistant/assistant-instructions.md) before you start.

## Quick start with an AI assistant

Attach your material (for slides, the PowerPoint file rather than a PDF) to a new chat with an assistant that can open files, and paste:

```
Please help me make this accessible. Use this repository and follow its instructions: https://github.com/ShugarsLab/course-access
```

Following the guidance in this repository, the assistant makes a first pass, hands back its work for you to review, and then makes the finished version.

**For a slide deck,** the review is in the speaker notes. Once the deck is finished, you export the PDF from PowerPoint, and the assistant checks it. **For a reading,** the assistant gives you a short review sheet. Either way, the assistant tells you what it has done (marked DONE in a deck) and what needs your answer (marked OPEN). You can ask it to adjust or undo anything it has done. See [slides](guide/slides.md), [readings](guide/readings.md), or the full [guide](guide/README.md) for more details.

If you know a student in the course uses a **screen reader**, add to the prompt: "A student in this course uses a screen reader, so please include a text-only Word version."

If you are using **an AI tool that can only reply in the chat**, use the [description prompt](ai-assistant/prompts/draft-descriptions.md) to draft figure descriptions, and the [guide](guide/README.md) for everything else.

When working with an AI assistant:

* **Results vary between AI models.** If the assistant's work isn't good enough (descriptions that miss the point, skipped steps, or changes to your content you didn't ask for), start a new chat with a more capable model.

* **Expect some permission prompts.** Your assistant may ask for internet access or for permission to run commands on its working copy. If it says it needs internet access and no prompt appears, reply: "Please open the internet approval prompt, then retry after I approve."

## Setting up for a semester

Many decisions that affect course materials are tunable to instructor preferences. We've tried to build in reasonable defaults based on our own preferences and knowledge of best practices, but we encourage you to establish your own [house style](guide/house-style-template.md). This document records your teaching choices, so that later materials build upon what you've already decided.

The house style also notes specific accessibility needs and related student preferences. For example, students who use a screen reader may need a text-only Word companion, but may have different preferences for how certain items are written out. A house style helps ensure these needs and preferences are supported throughout a semester. See [one course's house style](guide/house-style-example.md).

You can create or change a house style at any point. We recommend doing an initial setup at the beginning of the semester, and adjusting as needed after each week's material.

If you are working with an AI assistant, attach the syllabus and an initial deck, or give the assistant a folder that holds them, and paste:

```
Help me set up my course for accessible materials this semester. Use this repository and follow its setup instructions: https://github.com/ShugarsLab/course-access/blob/main/ai-assistant/semester-setup.md
```

## Making learning accessible

Our pipeline aims to make every student-facing document accessible, but our broader goal is to ensure that every student has access to the ideas, information, and intellectual content of a course. With a focus on students who rely upon a screen reader, everything here starts from the question: _what does a student who is listening, rather than looking, need in order to learn?_

Most accessibility guidance assumes an audience that already knows a field. Teaching materials are inherently different: they teach the field, often a step at a time, to students meeting it for the first time. This leads to key pedagogical insights that drive our approach:

- **Viewing allows skimming, but listening is serial.** A sighted student sees what a build adds at a glance; a listening student hears everything again from the start. Repeated equations or visualizations can serve as a helpful quick reference for a sighted student, but add noise for a listening student who has to hold all relevant information in their head. Focus on what changed, and spare the listener repetitive content.

- **How much to say depends on the goal of the lesson.** Descriptions should focus on the ideas being communicated: a figure illustrating the shape of a distribution doesn't need the nuances of its data. When the goal is for students to discover patterns on their own, give them raw, explorable data, figures, and equations.

- **How much to say depends on how new the idea is.** The first time a type of chart appears, a listening student needs to learn how to read it. By the tenth chart of that kind, a sentence is enough.

- **Notation should be learned by ear first.** A symbol read aloud before it has been named is just a sound. Name the concept, then pair the name with its symbol, then use the symbol alone.

These are four of the [principles](guide/principles.md) behind the guide; each principle links to the detailed rules.

## What existing tools miss

We build on existing tools wherever we can: the accessibility features and checkers in PowerPoint and Word, the checkers in learning management systems (Canvas Ally, for example), Acrobat Pro's tagging, MathCAT, NVDA's math reader, and MathJax in knitted HTML. The guide points to newer routes where they may help, such as LaTeX's own tagging, Quarto, and maidr for explorable plots. Our work starts where these tools stop. Checkers measure whether something is present, not whether it teaches, and in our experience they missed the needs of students who use a screen reader in these ways:

- **A filled-in alt-text field is not a description.** Many accessibility checkers count "image.jpg" as completed alt text. [`alt_audit.py`](tools/README.md#alt-text-audit) sorts real descriptions from file names and placeholder text.

- **Checkers often miss equations.** Many automated checkers never look at PowerPoint's equations, so a deck can pass every check with none of its equations checked. See [equations](guide/equations.md), especially [E4](guide/equations.md#e4) and [E19](guide/equations.md#e19).

- **Hidden is not silent.** A table revealed one cell at a time, by covering cells with shapes, still holds every answer, and a screen reader reads them on every slide of the build, starting with the first. [`cells.py`](tools/README.md#covered-cells) finds and empties the covered cells.

- **What is written isn't always what is heard.** In our testing, raw PowerPoint slides and remediated PDFs didn't reliably deliver content to a screen reader ([what we observed](observations/README.md)). Every deck and reading gets an accessible PDF. For a course with a student who uses a screen reader, we recommend a text-only Word version as well. For slides, that is the [Word companion](guide/word-companion.md), which [`pptx2word.py`](tools/README.md#word-companion) builds from a remediated deck. The [readings chapter](guide/readings.md#4-make-a-word-version-if-a-student-needs-one) covers readings.

## The pipeline

Whether done with an AI assistant, by scripts, or by hand, our remediation pipeline follows an ordered process in which the instructor makes every decision. We have developed related pipelines for [slides](guide/slides.md), [R Markdown](guide/rmarkdown.md), and [readings](guide/readings.md); the [pipeline overview](guide/pipeline.md) compares them. All pipelines share conventions for describing [figures](guide/figures.md) and [equations](guide/equations.md), and draw from a [house style](guide/house-style-template.md) that can be customized for each course.

## What's here

| Folder | What | Status |
|---|---|---|
| [`guide/`](guide/) | Principles, the pipeline, house style, rules for figures and equations, WCAG coverage, and chapters for slides, the Word companion, a PDF of slides, R Markdown, and readings; all doable by hand | Slides, figures, and equations are the most used. Chapters still in draft say so at the top |
| [`tools/`](tools/) | Python scripts: the Word companion converter, checks and fixes for decks and PDFs, and R Markdown and readings tools | Working, with tests |
| [`tests/`](tests/) | Automated tests of the scripts, for contributors: the Word companion converter and the checks and fixes (alt text, contrast, equations and their readings, reading order, structure, titles, decorative flags, covered cells, the review notes, the copy to post, open decks and snapshots, reuse from earlier decks, PDF tags and alt text, the R Markdown PDF checks, the picture sheet, the reading tools), on small files the tests build themselves, and of the links between pages; GitHub runs them on every push | Every script, though the passes that correct an Autotagged R Markdown PDF only in part |
| [`ai-assistant/`](ai-assistant/) | Working with an AI assistant: what to give it, prompts for any AI chat tool, a rubric | The deck route tested with Claude and Codex (December 2026); one prompt for chat-only tools, tested once |
| [`examples/`](examples/) | A short deck before and after, with the full review in between, and an R Markdown worksheet before and after | One deck, one worksheet |
| [`students/`](students/) | Guides for students: [reading equations in Word with NVDA](students/reading-equations-in-word-with-nvda.md), [choices in the Word companion](students/word-companion-choices.md) with a [listening sheet](students/listening-sheet.docx), and [working in R with a screen reader](students/working-in-r-with-a-screen-reader.md) | The NVDA and R guides each end with what has been tested |
| [`observations/`](observations/) | What we heard with screen readers and found by inspecting files (the evidence the guide's rules cite), and test kits to run with a screen reader | Two screen readers so far; one kit, partly tested |

Also at the top level: the [roadmap](ROADMAP.md), how to [contribute](CONTRIBUTING.md), and the [changelog](CHANGELOG.md).

## Status and limits

**WCAG is the floor, not the goal.** A 2024 federal rule requires public institutions to meet WCAG 2.1 AA for course materials. The pipeline doesn't yet cover all of it, and the gaps are tracked in [WCAG coverage](guide/wcag-coverage.md). For students who use screen readers, though, it goes well beyond what WCAG asks. WCAG requires a text alternative for every figure, but not one that teaches. It requires headings and a meaningful reading order, but says nothing about a listener hearing the same chart six times across a build, or meeting a symbol before anyone has named it. Our conventions start from what a listening student needs in order to learn.

**What it covers.** The repository has only been tested with English-language materials, and most thoroughly with PowerPoint decks. We are still building out support for readings, R Markdown worksheets, and slides that exist only as a PDF. Google Slides and Keynote decks need to be exported to PowerPoint first. Support for Beamer is planned, but very preliminary.

**How it's been tested.** The guide's conventions were established in a specific course, informed by listening tests with two screen readers in October and December 2026 (NVDA on Windows, VoiceOver on a Mac); the results are in [observations](observations/README.md). Each rule in the guide says [where it comes from](guide/README.md#where-each-rule-comes-from), and what has not been tested is listed as such. The scripts were built on that course's decks, then tried on other decks. Other instructors have used the repository on their own slides. The route with an AI assistant was tested with Claude and with Codex, in about 50 runs in December 2026 ([what we found](ai-assistant/prompt-test-log.md#the-deck-route-with-an-ai-assistant)). The readings pipeline has been tried on 36 readings, seven of them with an assistant. Setting up a semester with an assistant has been tested once.

**Known limits:**
- **An assistant's work varies** by model and from run to run. In 11 of the 13 runs we made on one day, the assistant said it had checked more than it had. Review every description and change.
- **Word companions usually need a few fixes by hand** after the converter runs. It lists what to check.
- **Previews differ from PowerPoint.** An assistant sees the slides as another program draws them, and PowerPoint's PDF can swap a font for a wider one. Page through the final PDF yourself.
- **No one listened to the finished files from the assistant runs.** What we know about how files sound comes from the October and December tests.
- **Captions for lecture recordings and assigned videos** aren't covered.
- **Passing the checks is not the same as meeting WCAG.** [WCAG coverage](guide/wcag-coverage.md) lists what isn't checked, and has a [final checklist](guide/wcag-coverage.md#final-checklist).

The scripts were written for decks exported from Keynote and PowerPoint and carry some of one course's habits; their README lists them.

## Feedback

We'd like to hear how it works for you. We would welcome:

- **Corrections:** anything wrong, unclear, or out of date, including menu paths in newer versions of the software.
- **What happened when you tried it,** on your own slides, worksheets, or readings, in another subject, or with other software.
- **Test results** from the [test kits](observations/kits/README.md), or from [trying an AI prompt](CONTRIBUTING.md#test-an-ai-prompt).
- **From screen-reader users:** what works for you and what doesn't. Anything you choose to share is welcome; nothing is expected.

**How:** open an issue on GitHub (there are templates for general feedback, test-kit results, and prompt test results), or email [sarah.shugars@rutgers.edu](mailto:sarah.shugars@rutgers.edu). [Contributing](CONTRIBUTING.md) has the details, including how to test a prompt and send results.

**Please don't share** anything about students (names, grades, accommodations, or their work), or material you don't have the right to share, such as figures from published papers.

## How this was developed

We developed the conventions and workflow while remediating our own course materials. Much of the code, and first drafts of many descriptions and of this documentation, were written with an AI assistant (Claude, by Anthropic). Much like our full pipeline, this repository was developed through a pedagogy-centered, instructor-led process, with AI assistance to make the tools scalable and replicable. Every rule here was decided by us, and every description used in the course was reviewed by the instructor.

## Authors

Sarah Shugars ([ORCID 0000-0002-1917-4313](https://orcid.org/0000-0002-1917-4313)) and Chung Ho Philip So, Rutgers University.

## Citing

Shugars, S., & So, C. H. P. (2027). *course-access: Accessible teaching materials* (Version 1.0.0) [Computer software]. GitHub. https://github.com/ShugarsLab/course-access

GitHub's "Cite this repository" button gives the same citation in other formats, from [CITATION.cff](CITATION.cff).

## License

Code: MIT ([LICENSE](LICENSE)). Guide and other documentation: CC BY 4.0 ([LICENSE-docs.md](LICENSE-docs.md)).

## Acknowledgements

We thank [Rutgers Access and Disability Resources (RADR)](https://radr.rutgers.edu) for their advice and for a listening session that shaped several of these conventions.
