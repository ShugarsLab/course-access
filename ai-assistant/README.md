# Working with an AI assistant

> **Preliminary.** The [instructions for an AI assistant](assistant-instructions.md) have been tested on PowerPoint decks with Claude and with Codex (December 2026), not yet on other materials. Testing with more AI tools, subjects, and raters, including screen-reader users, is in development. Expect what is here to change, and review everything an assistant writes. The prompt for drafting figure descriptions has been tested once ([prompt test log](prompt-test-log.md)).

**If you are an AI assistant,** start with [instructions for an AI assistant](assistant-instructions.md): what to ask the instructor, what to read, and which steps to hand back to them. To set up a whole course at the start of the semester, see [setting up a course](semester-setup.md) (being tested).

This area brings together what an instructor needs to do parts of the [remediation pipeline](../guide/pipeline.md) with an AI assistant: what to give it, plain-text prompts for each task, and later a plugin for Claude. The prompts work with whatever AI chat tool the instructor has (Microsoft Copilot, ChatGPT, Gemini, Claude, or another model that can read images) and need no programming.

## Before using an AI tool on course materials

- Use a tool your institution has approved, and follow its policy on what may be uploaded.
- Don't upload anything about students (names, grades, accommodations, or their work) unless you've confirmed that your institution allows it for this tool.
- Slides can contain other people's material (figures from papers, publisher images). Check whether your tool keeps or trains on what you upload.

## What to give an assistant

An assistant needs much the same material a person would. Together, it is a lot to give: a short prompt is only one piece.

| Give it | Why | Status |
|---|---|---|
| The course context: subject and level, what students have learned so far, which kinds of figures are new | How much to say depends on how new an idea is ([P5](../guide/principles.md#p5)) | Part of the prompt |
| The course's [house style](../guide/house-style-template.md) | So drafts follow the course's own choices (spelling, terms, symbols) | Part of the prompt |
| Images of the slides as students see them, a build at a time | So it describes what students see, not the files inside ([P10](../guide/principles.md#p10)) | Part of the prompt |
| A prompt for the task | Says what to do and what to send back | One written: [draft figure descriptions](prompts/draft-descriptions.md) |
| The [principles](../guide/principles.md), and the [figures](../guide/figures.md) and [equations](../guide/equations.md) chapters | The full rules; each prompt carries only a short summary of them | **Untested.** Plausibly better than the summary alone, but we haven't compared the two |

The [guide](../guide/) remains the source of the rules. Each prompt summarizes the conventions it relies on and links to the full chapter.

## Two ways an AI assistant can work

AI tools work with your materials in one of two ways. The same product can do either, depending on its features, your plan, and your institution's settings.

- **In the chat only.** You paste text or attach images of your slides, and the assistant replies with text: draft descriptions, a checklist, suggested fixes. You make every change yourself in PowerPoint, Word, or Acrobat. Almost every AI tool can work this way, so the prompts here are written for it. In practice: export the slides as one PDF and attach it, if the tool can see a PDF's pages (ask it what a figure on one slide shows); otherwise export them as images (File › Export, as PNG) and attach them, a build or 10 to 20 slides at a time; copy the [review notes](review-loop.md) between the chat and the speaker notes yourself.
- **On the files themselves.** Some tools can also open a file, change it, and give it back: a deck with the alt text written in, figures grouped, or the reading order set. A quick test: if the tool can return a changed .pptx, or change the slides inside PowerPoint, it works on files. If it can only reply in the chat, it doesn't. We worked this way in our own course; the *Assistant* and *Instructor* columns in the guide's chapters ([slides](../guide/slides.md), [Word companion](../guide/word-companion.md), [R Markdown](../guide/rmarkdown.md)) show how the work was divided. Check every change in the file itself, against an untouched copy of the deck. In practice: give it the .pptx (attached, or in a folder it can read) and it renders the slides to images itself, writes its findings into the speaker notes, makes the changes, and returns the deck; you open the deck in PowerPoint to check what it can't, such as slide titles and tables, which other programs render differently.

For an R Markdown worksheet the split is the same. In the chat, attach images of the knitted plots (screenshots, or the plot files) with the .Rmd's text; the assistant replies with `fig.alt` text for you to paste in. On the files, it reads each plot from the knitted HTML, where a self-contained file holds every plot as an embedded image, and writes the descriptions into the .Rmd's chunk headers ([R Markdown, stage 1](../guide/rmarkdown.md#1-describe-figures-in-the-source)).

Either way:

- **It can draft and check text:** figure descriptions from slide images, a plan of what each slide needs, a review of descriptions against a house style, proposed house-style rules drawn from patterns in the instructor's edits, a first house style drawn from descriptions the instructor has already written, and a colorblind-safe version of an institution's or the instructor's own colors, with its contrast checked.
- **In the chat, structure is yours to change.** Tasks that depend on a file's internal structure (grouping, reading order, PDF tags) get a checklist from a chat-only assistant, not a fix. You carry them out, and the [tools](../tools/README.md) can check some of them.
- **It decides nothing.** What a figure is for, what a prompt slide should withhold, and what stays decorative are teaching decisions. The prompts tell the assistant to ask when it can't tell, and the instructor reviews everything it writes.

## Keeping the conversation beside the slides

The [speaker-notes review loop](review-loop.md) keeps each of the assistant's findings, and the instructor's reply, in the speaker notes of the slide it concerns. The instructor can also leave requests there before the assistant starts, such as an unusual reading order for one slide ([requests before the review](review-loop.md#requests-before-the-review)).

## How to use them (planned)

These steps are for working in the chat only, drafting figure descriptions from images of the slides. With an assistant that can open and change your files, start with the [quick start](../README.md#quick-start-with-an-ai-assistant) instead.

1. **Write a house style, once per course, if you want one.** Without one, the assistant works from the template's defaults and tells you which ones shaped its drafts, and you record changes as they come up. To write one first, give the assistant the [house-style template](../guide/house-style-template.md) and ask it to go through the entries with you one at a time, explaining the options, then write your answers into the form; a setup prompt that does this is planned.
2. **Set up the tool.** Paste the setup prompt (planned; until it exists, the course context section of the [description prompt](prompts/draft-descriptions.md) does this job) and your house style into the tool's project or custom-instructions feature (most tools have one), so every later chat starts with them and drafts follow the style from the start. If the tool has no such feature, give them with every task. Where the tool accepts files, the principles and the figures and equations chapters can go there too (untested; see above).
3. **Keep it current through the semester.** The house style records only what students know at the start of the course. For what they learn as the semester goes on, give the assistant your earlier materials (a folder it can read, or files you upload), so it can see which kinds of figures and notation students have already met; or keep a short note of what has been covered and update it each week.
4. **Export the slides as images** (File › Export in PowerPoint) and work a build or 10 to 20 slides at a time. Descriptions across a build depend on each other, so a build goes in one chat.
5. **Paste the prompt for the task, attach the images, and review what comes back** before putting any of it into the deck.
6. **Close out each week.** After the week's materials are posted, give the assistant its drafts beside your final versions (or a list of what you changed) and ask it to name the patterns in your edits and propose new house-style rules, or changes to existing ones, each with the edits it rests on. Accept, change, or reject each one. Adopted rules go into the [house style](../guide/house-style-template.md), marked *inferred from edits, then confirmed*, so the next week's drafts start from them. This is how most of our own conventions were found; the step as a prompt is planned.

## Planned contents

Prompts live in the [`prompts/`](prompts/) folder, one file per task.

| File | Task | Stage |
|---|---|---|
| `prompts/setup.md` | Course context, house style, what students know so far, for chat-only tools; an assistant that works on files can use [setting up a course](semester-setup.md) (being tested) | Before you start |
| `prompts/house-style-from-examples.md` | Draft a house style from descriptions the instructor has already written | Before you start |
| `prompts/plan.md` | Per slide: pictures of text, tables, contrast, color-only meaning, wording that works only by sight, links, likely repeats | 2. Plan |
| [`prompts/draft-descriptions.md`](prompts/draft-descriptions.md) | Figure descriptions for a build, one slide at a time, saying only what changed (drafted; first test with Claude) | 3. Draft and review |
| `prompts/review-descriptions.md` | Check existing descriptions against the conventions and house style | 3. Draft and review |
| `prompts/structure-checklist.md`, `prompts/reading-order-checklist.md` | What to group, ungroup, or split; the order a slide should be read in | 1 and 4 |
| `prompts/readings.md` | Descriptions for figures in a publisher PDF, filling in what the paper's text leaves out | Readings |
| `prompts/rmarkdown.md` | Alt text for plots in an R Markdown worksheet | Worksheets |
| `prompts/weekly-review.md` | Compare the assistant's drafts with the instructor's final versions; propose house-style rules from the patterns in the edits | After each week |

Each prompt will say which models and versions it was tested with. Prompts are scored with the [rubric](rubric.md): mainly, how much editing a description needs before it can go in the deck.

## Contributing results

Tried a prompt on your own slides? Results from other courses, tools, and raters are what will improve these prompts. See [Test an AI prompt](../CONTRIBUTING.md#test-an-ai-prompt) for how to rate the drafts and what not to share, and report through the *Prompt test results* issue template or a pull request to the [prompt test log](prompt-test-log.md).

## Coming later

- The rest of the task prompts above, each tested before it is marked ready.
- A plugin for Claude that runs the stages with the [tools](../tools/)' checks and keeps a running record of decisions ([roadmap](../ROADMAP.md)).
