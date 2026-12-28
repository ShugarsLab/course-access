# course-access: Accessible teaching materials

This repository aims to help instructors make their content more accessible. We focus specifically on making quantitative content—including equations, figures, and code—accessible to students using a screen reader. The included guidance and tools are developed more broadly for instructors working to meet federal accessibility requirements (WCAG 2.1 Level A and AA, under the ADA Title II rule). Support for specific elements of WCAG is tracked in [WCAG coverage](guide/wcag-coverage.md).

## Quick start with an AI assistant

Attach your slides (a .pptx) or other material to a new chat with an assistant that can open files, and paste:

```
Please help me make this accessible. Use this repository and follow its instructions: https://github.com/ShugarsLab/course-access
```

Following the guidance in this repository, the assistant will then make a first pass and hand back a review copy. In the slides' speaker notes, the assistant will detail what it changed (DONE) and what decisions need you (OPEN). The notes name objects by short labels such as [a] and [b], which you can find in the Reading Order Pane (Review › Check Accessibility › Reading Order Pane). Answer the OPEN items, or leave their defaults; a correction to your content is made only if you say yes. You can adjust or undo any DONE item. When you tell the assistant you're done, it will make the finished copy. You then export a PDF from PowerPoint and send it back, and the assistant checks it before you post it. [More on working with an assistant](ai-assistant/README.md).

If you know a student in the course uses a **screen reader**, add to the prompt: "A student in this course uses a screen reader, so please include the text-only Word companion."

**AI assistants:** read [instructions for an AI assistant](ai-assistant/assistant-instructions.md) before you start.

When working with an AI assistant:

* **Be mindful of privacy.** Use a tool your institution has approved for course materials, and check its privacy and access settings: some tools can read other files on your computer.

* **Results vary between AI models.** If the assistant's work isn't good enough (descriptions that miss the point, skipped steps, or changes to your content you didn't ask for), start a new chat and choose a more capable model, if your plan offers one.

* **Expect some permission prompts.** Your assistant may ask for internet access or for permission to run commands on its working copy. If it says it needs internet access and no prompt appears, reply: "Please open the internet approval prompt, then retry after I approve." If it moves your slides into a separate editor to make its changes, say: "Please edit a copy of the attached PowerPoint file directly and return the edited .pptx here." The assistant works on copies and never changes your original file.

### Setting up for a semester

**Being tested.** If you'd prefer to prepare a whole course at the start of the semester rather than work deck by deck, attach the syllabus, an initial deck, or give the assistant a folder that holds these, and paste:

```
Help me set up my course for accessible materials this semester. Use this repository and follow its setup instructions: https://github.com/ShugarsLab/course-access/blob/main/ai-assistant/semester-setup.md
```

The assistant drafts a house style, asks you about your teaching choices, and takes a first deck through the review. Later decks start from that house style.

## Ways to do the work

While we expect most instructors to do this work with the support of an [AI assistant](ai-assistant/README.md), using one isn't required.

Everything in the [guide](guide/README.md) can be done **by hand**, with no technical background (PowerPoint, Word, Acrobat Pro, and RStudio), and the **scripts** in [tools](tools/README.md) speed up parts that are tedious to manually check or implement.

For those choosing to work with an **AI assistant,** this repository serves as a pedagogically informed knowledge base. Our goal is to ensure that teaching decisions stay with the instructor while using instructor time effectively. With the support of the tools and pipeline in this repository, an AI assistant can help you understand and make the teaching decisions that matter for accessibility.



## Making learning accessible

Our pipeline aims to make every student-facing document accessible, but our broader goal is to ensure that every student has access to the ideas, information, and intellectual content of a course. With a focus on students who rely upon a screen reader, everything here starts from the question: _what does a student who is listening, rather than looking, need in order to learn?_

Most accessibility guidance assumes an audience that already knows a field. Teaching materials are inherently different: they teach the field, often a step at a time, to students meeting it for the first time. This leads to key pedagogical insights that drive our approach:

- **Viewing allows skimming, but listening is serial.** A sighted student sees what a build adds at a glance; a listening student hears everything again from the start. Repeated equations or visualizations can serve as a helpful quick reference for a sighted student, but add noise for a listening student who has to hold all relevant information in their head. Focus on what changed, and spare the listener repetitive content.

- **How much to say depends on the goal of the lesson.** Descriptions should focus on the ideas being communicated: a figure illustrating the shape of a distribution doesn't need the nuances of its data. When the goal is for students to discover patterns on their own, give them raw, explorable data, figures, and equations.

- **How much to say depends on how new the idea is.** The first time a type of chart appears, a listening student needs to learn how to read it. By the tenth chart of that kind, a sentence is enough.

- **Notation should be learned by ear first.** A symbol read aloud before it has been named is just a sound. Name the concept, then pair the name with its symbol, then use the symbol alone.

These are four of the [principles](guide/principles.md) behind the guide; each principle links to the detailed rules.

## What existing tools miss

We build on existing tools wherever we can: the accessibility features and checkers in PowerPoint and Word, the checkers in learning management systems (Canvas Ally, for example), Acrobat Pro's tagging, MathCAT for reading math with NVDA, and MathJax in knitted HTML. The guide points to newer routes where they may help, such as LaTeX's own tagging, Quarto, and maidr for explorable plots. Our work starts where these tools stop. Checkers measure whether something is present, not whether it teaches, and in our experience they missed the needs of students who use a screen reader in these ways:

- **A filled-in alt-text field is not a description.** Many accessibility checkers count "image.jpg" as completed alt text. [`alt_audit.py`](tools/README.md#alt-text-audit) sorts real descriptions from file names and placeholder text.

- **Checkers often miss equations.** Many automated checkers never look at PowerPoint's equations, so a deck can pass every check with none of its equations checked. See [equations](guide/equations.md), especially [E4](guide/equations.md#e4) and [E19](guide/equations.md#e19).

- **Hidden is not silent.** A table revealed one cell at a time, by covering cells with shapes, still holds every answer, and a screen reader reads them on every slide of the build, starting with the first. [`cells.py`](tools/README.md#covered-cells) finds and empties the covered cells.

- **What is written isn't always what is heard.** In our testing, raw PowerPoint slides and remediated PDFs didn't reliably deliver content to a screen reader ([test results](testing/README.md)). Every deck gets a tagged PDF. For a course with a student who uses a screen reader, we recommend a text-only Word companion built for listening as well; see [the Word companion](guide/word-companion.md). [`pptx2word.py`](tools/README.md#word-companion) builds one from a remediated deck.

## The pipeline

Whether done with an AI assistant, by scripts, or by hand, our remediation pipeline follows an ordered process in which the instructor makes every decision. We have developed related pipelines for [slides](guide/slides.md), [R Markdown](guide/rmarkdown.md), and [readings](guide/readings.md); the [pipeline overview](guide/pipeline.md) compares them. All pipelines share conventions for describing [figures](guide/figures.md) and [equations](guide/equations.md), and draw from a [house style](guide/house-style-template.md) that can be customized for each course.

## What's here

| Folder | What | Status |
|---|---|---|
| [`guide/`](guide/) | Principles, the pipeline, house style, rules for figures and equations, WCAG coverage, and chapters for slides, the Word companion, R Markdown, and readings; all doable by hand | Draft |
| [`tools/`](tools/) | Python scripts: the Word companion converter, checks and fixes for decks and PDFs, and R Markdown and readings tools | Working |
| [`tests/`](tests/) | Tests for the Word companion converter and the checks and fixes (alt text, contrast, equations and their readings, reading order, structure, titles, decorative flags, covered cells, the review notes, the copy to post, open decks and snapshots, reuse from earlier decks, PDF tags and alt text, the R Markdown PDF checks, the picture sheet, the reading tools), on small files the tests build themselves; GitHub runs them on every push | Every script, except the passes that correct an Autotagged R Markdown PDF |
| [`ai-assistant/`](ai-assistant/) | Working with an AI assistant: what to give it, prompts for any AI chat tool, a rubric | The deck route tested with Claude and Codex (December 2026) |
| [`students/`](students/) | Guides for students: working in R with a screen reader | Draft |
| [`testing/`](testing/) | What we found when we tested our materials (the evidence the guide's rules cite), and test kits to run with a screen reader | Two screen readers so far; one kit, partly tested |

Also at the top level: the [roadmap](ROADMAP.md), how to [contribute](CONTRIBUTING.md), and the [changelog](CHANGELOG.md).

**Start here:** the [principles](guide/principles.md), then the [guide](guide/README.md).

## Status and limits

**WCAG is the floor, not the goal.** A 2024 federal rule requires public institutions to meet WCAG 2.1 AA for course materials. The pipeline doesn't yet cover all of it, and the gaps are tracked in [WCAG coverage](guide/wcag-coverage.md). For students who use screen readers, though, it goes well beyond what WCAG asks. WCAG requires a text alternative for every figure, but not one that teaches. It requires headings and a meaningful reading order, but says nothing about a listener hearing the same chart six times across a build, or meeting a symbol before anyone has named it. Our conventions start from what a listening student needs in order to learn.

These materials come from one course, one semester, and testing with two screen readers (NVDA on Windows, VoiceOver on a Mac); the results are in [test results](testing/README.md). Each rule in the guide says [where it comes from](guide/README.md#where-each-rule-comes-from): our practice, a pattern confirmed from our edits, a result found in testing (with the date and software), and so on. What has not been tested is listed as such. The readings pipeline rests on only a few articles. The route with an AI assistant has been tested on PowerPoint decks with Claude and with Codex. Rule numbers (F1, E1, …) are provisional until the first formal release; from then on, changes are recorded in the [CHANGELOG](CHANGELOG.md). The scripts were written for decks exported from Keynote and PowerPoint and carry some of one course's habits; their README lists them.

## Feedback

This is a draft, shared so it can be improved. We would welcome:

- **Corrections:** anything wrong, unclear, or out of date, including menu paths in newer versions of the software.
- **What happened when you tried it,** on your own slides, worksheets, or readings, in another subject, or with other software.
- **Test results** from the [test kits](testing/kits/README.md), or from [trying an AI prompt](CONTRIBUTING.md#test-an-ai-prompt).
- **From screen-reader users:** what works for you and what doesn't. Anything you choose to share is welcome; nothing is expected.

**How:** open an issue on GitHub (there are templates for general feedback, test-kit results, and prompt test results), or email [sarah.shugars@rutgers.edu](mailto:sarah.shugars@rutgers.edu). [Contributing](CONTRIBUTING.md) has the details, including how to test a prompt and send results.

**Please don't share** anything about students (names, grades, accommodations, or their work), or material you don't have the right to share, such as figures from published papers.

## How this was developed

We developed the conventions and workflow while remediating our own course materials. Much of the code, and first drafts of many descriptions and of this documentation, were written with an AI assistant (Claude, by Anthropic). Much like our full pipeline, this repository was developed through a pedagogy-centered, instructor-led process, with AI assistance to make the tools scalable and replicable. Every rule here was decided by us, and every description used in the course was reviewed by the instructor.

## Authors

Sarah Shugars ([ORCID 0000-0002-1917-4313](https://orcid.org/0000-0002-1917-4313)) and Philip So, Rutgers University.

## Citing

Shugars, S., & So, P. (2026). *course-access: Accessible teaching materials* (Version 0.0.1) [Computer software]. GitHub. https://github.com/ShugarsLab/course-access

GitHub's "Cite this repository" button gives the same citation in other formats, from [CITATION.cff](CITATION.cff). A DOI will be added at the first formal release.

## License

Code: MIT ([LICENSE](LICENSE)). Guide and other documentation: CC BY 4.0 ([LICENSE-docs.md](LICENSE-docs.md)).

## Acknowledgements

We thank [Rutgers Access and Disability Resources (RADR)](https://radr.rutgers.edu) for their advice and for a listening session that shaped several of these conventions.
