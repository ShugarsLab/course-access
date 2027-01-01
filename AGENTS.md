# Instructions for AI assistants

This repository is read by AI assistants doing two different jobs. Find yours below and follow only that section.

## Helping an instructor with their course materials

If someone has pointed you here to help make their own slides, worksheets, or readings accessible, read [instructions for an AI assistant](ai-assistant/assistant-instructions.md) and follow it. Don't change anything in this repository; work on the instructor's files. For a deck, your first hand-back is a review copy with your changes and the instructor's decisions in its speaker notes; make the finished copy only after they say they're done reviewing. A PDF of slides with no source file has no speaker notes: the instructions say what to hand back instead.

## Working on this repository itself

If you are editing the guide, the tools, the tests, or the AI-assistant materials:

- **Read the [contributing guide](CONTRIBUTING.md) first,** including its style section and what not to share.
- **Writing in the guide:** American English; one line per paragraph; the serial comma; every rule ends with an Evidence line using the labels in [where each rule comes from](guide/README.md#where-each-rule-comes-from). Link text in running text is lowercase ("the rules in [figures](guide/figures.md)"), even when it names a section heading, except at the start of a sentence, a table cell, or a list item, and for proper nouns. Rules (F1, E1, …) say what must be achieved; wording choices belong in the [house style](guide/house-style-template.md), and chapters link to the house-style entry rather than restating it. Write rules so a model can follow them as well as a person. *By hand* steps don't mention an AI assistant; assistant material goes in each chapter's *With an AI assistant* table.
- **Code in `tools/`:** Python 3.9 or later, with the packages in [`tools/requirements.txt`](tools/requirements.txt). Single quotes in code, double quotes for string data. American English in comments, docstrings, and printed messages. The scripts follow fixed rules, use no AI, and change no file unless asked.
- **When you change a script:** run it on real decks or PDFs before and after the change and compare the outputs, so a fix for one file doesn't silently change another. Then run the tests in [`tests/`](tests/) (`python3 -m unittest discover tests`), and add one when a small deck or PDF can show the change. Then update [the tools README](tools/README.md) and any guide text that describes the script: [E2](guide/equations.md#e2), [E5](guide/equations.md#e5), [E14](guide/equations.md#e14), [E17](guide/equations.md#e17), and [E19](guide/equations.md#e19) in the equations chapter; [the Word companion](guide/word-companion.md) (*Building it*: what is still by hand); [slides](guide/slides.md) (each stage's *With the scripts*, and *Ship*); [working on a deck](ai-assistant/deck-workflow.md); [the review loop](ai-assistant/review-loop.md); [a PDF of slides](guide/slide-pdf.md); [WCAG coverage](guide/wcag-coverage.md); [R Markdown worksheets](guide/rmarkdown.md) (stage 4); [readings](guide/readings.md); and the [roadmap](ROADMAP.md).
- **Never add** anything about students (names, grades, accommodations, or their work), or material the authors don't have the right to share, such as figures from published papers.
- **Don't commit or push** unless the maintainers ask you to.
