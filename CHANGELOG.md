# Changelog

This file records changes from the first formal release (version 1.0) onward.

Rule numbers (P1, F1, E1, …) are fixed from version 1.0: a rule that is dropped keeps its number, listed under *Retired IDs* in its chapter, and no number is reused. Each release's changes, including any retired rules, are listed below.

## 1.0.0 (January 4, 2027)

The first formal release. It covers one complete route for slides: an instructor takes an English-language PowerPoint deck through review, by hand or with an AI assistant that can edit a deck, keeps the teaching decisions, and knows which files to post and what still needs checking.

- **The guide:** the principles, the pipeline, the house-style template, the rules for figures and equations, WCAG coverage, and chapters for slides, the Word companion, PDFs of slides with no source file, R Markdown worksheets, readings, Keynote and Google Slides, and Beamer. The WCAG page has a final checklist for the files about to be posted. Chapters still in draft say so at the top.
- **The scripts** in `tools/`: checks for alt text, contrast, equations, reading order, titles, structure, and damage that would make PowerPoint repair a file; fixes for titles, decorative flags, groups, equations, and covered table cells; the review notes in the speaker notes; the copy to post; the Word companion converter; PDF checks and alt-text fixes; the R Markdown PDF passes; and, as experimental, the tools for readings: correcting tags, transcripts, scans, and review sheets. `check_deck.py` runs the six main deck checks at once, and `companion_check.py` checks a finished Word companion. They need Python 3.9 or later.
- **Tests** in `tests/`, run by GitHub on every push, on Python 3.9 and a current Python. They also check the links between pages.
- **For AI assistants:** instructions in two pages, a starting page for any material and a page for decks, tested with Claude and Codex ([what we found](ai-assistant/prompt-test-log.md#the-deck-route-with-an-ai-assistant)); setting up a course for a semester; one prompt for AI chat tools, for drafting figure descriptions.
- **Two examples** in `examples/`: a short deck before and after, with its Word companion and the review in between, and an R Markdown worksheet before and after.
- **For students:** reading equations in Word with NVDA, the choices they can ask for in a Word companion, with a listening sheet to compare them, and working in R with a screen reader.
- **Observations** in `observations/`: the listening tests behind the guide's rules, and a test kit to run with a screen reader.

What is planned next is in the [roadmap](ROADMAP.md).
