# Roadmap

What we plan to add. Version 1.0 is what we aim to release on January 8, 2027; the sections after it are directions, without dates.

## 1.0: first formal release (aim: January 8, 2027)

- A Claude plugin that takes an instructor through the stages with the scripts' checks, including a setup prompt that walks through the house style.
- An extract step: a deck's slide images and its objects and alt text, the input every prompt needs.
- The scripts tested on decks from more than one course ([tools](tools/README.md)).
- A demo deck, made for this repository, before and after remediation.
- For instructors to share with a student who uses a screen reader: the choices in the Word companion that are theirs to make.
- For students: a short guide to reading equations in Word with NVDA and MathCAT.
- Rule numbers (F1, E1, …) fixed, and a DOI for the release (Zenodo).

## After 1.0

- Test results from the plugin on the same figures, rated blind, and the scripts tested on other instructors' decks.
- One installable command-line tool (`pip install …`), with the tests in `tests/` extended to the demo decks, and a settings file for the habits now built into the scripts (agenda slides, fonts).
- Equation readings from MathCAT, with ClearSpeak as an option, beside the guide's own reading conventions.
- A graphics-contrast and color-vision check for figures, as flags for the instructor to judge.
- The guide: the chapter on how screen readers read course materials (now an early draft), and Google Slides.
- The R Markdown and readings pipelines tested on more documents, with the student guide to working in R.

## Later

- A route for ChatGPT users, once one is tested.
- Testing with screen-reader users, and piloting with other instructors.
- Learning a house style from an instructor's own descriptions and from what they decline.
- Writing alt text back into Google Slides and Keynote files.
- Beamer: descriptions kept in the LaTeX source, and the Word companion built from it.
- Guidance on captioning and description for video and audio, and on forms and interactive HTML.
