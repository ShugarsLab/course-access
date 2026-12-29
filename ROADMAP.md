# Roadmap

What we plan to add after version 1.0. The sections are directions, without dates. What each release holds is in the [changelog](CHANGELOG.md).

## Version 1.0 (January 2027)

An instructor can take one English-language PowerPoint deck through review, by hand or with an AI assistant that can return a changed deck, keep the teaching decisions, and know which files to post and what still needs checking. The chapters on R Markdown worksheets, readings, Keynote, and Beamer are included with their own labels. Repairing a PDF of slides without its source file and the scripts for readings are included as experimental.

After 1.0 we expect to spend most of our time on feedback and fixes. The plans below come after that.

## Next

Without an order, as time allows:

- A contrast check on the exported PDF itself, which would also catch text that spills out of its box.
- A Claude plugin that takes an instructor through the stages with the scripts' checks, if instructors find it hard to start from the repository's link, with an extract step: a deck's slide images, objects, and alt text, the input every prompt needs.
- One installable command-line tool (`pip install …`), with a settings file for the habits now built into the scripts (agenda slides, fonts).
- The remaining prompts for AI chat tools that can't change files: setup, planning a deck, reviewing descriptions, the structure and reading-order checklists, readings, R Markdown, and the weekly review.
- A route through ChatGPT's regular chat. Codex, ChatGPT's coding tool, already works with the [quick start](README.md#quick-start-with-an-ai-assistant).
- A listening sheet for students who use a screen reader: the same content written two or three ways, so a student can say which they prefer and the instructor can record it in the house style.
- For a disability services office that receives an instructor's posted PDF of slides: a Word companion made from the PDF, with the instructor's answers to the questions only they can settle.

## Later

- Test results from the prompts on the same figures, rated blind, including by screen-reader users and by other instructors.
- Testing with screen-reader users, and piloting with other instructors.
- Equation readings from MathCAT, with ClearSpeak as an option, beside the guide's own reading conventions.
- A graphics-contrast and color-vision check for figures, as flags for the instructor to judge.
- The guide: the chapter on how screen readers read course materials (now an early draft), and Google Slides.
- The R Markdown and readings pipelines tested on more documents, with the student guide to working in R.
- Learning a house style from an instructor's own descriptions and from what they decline.
- Writing alt text back into Google Slides and Keynote files.
- Beamer: descriptions kept in the LaTeX source, and the Word companion built from it.
- Video and forms.
