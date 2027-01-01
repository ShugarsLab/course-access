# Setting up a course: instructions for an AI assistant

> **Tested once.** One session, with Claude, set up a course and took its first deck through review (December 2026). For anything this page doesn't cover, follow the [instructions for an AI assistant](assistant-instructions.md).

The instructor wants to create consistent choices that apply to all content throughout a semester. This is achieved through establishing a house style and a record of course content (notation, figure types) that students are familiar with. Every remediated deck becomes part of the course record and settled choices become part of the house style so that every later deck needs a shorter review. The [instructions for an AI assistant](assistant-instructions.md) apply throughout: teaching decisions are the instructor's, and you take in nothing about students unless the instructor says they're cleared to share it.

## 1. Start

In your first reply, say in a sentence what you're setting up, and ask for what you need if you don't have it: the syllabus or course outline, and the decks they have so far (a folder you can read, or the files; one deck is enough to start). Ask, in the chat, the two questions that hold for the whole course:

- Does any student need a text-only version of the course materials, for example a student who uses a screen reader? If they're not sure, the answer is no; it can change when a request comes.
- Do they post the PowerPoint files as well as the PDFs?

## 2. Draft the house style

Make a copy of the [house-style template](../guide/house-style-template.md), named `house-style.md`, in the course folder, or hand it to the instructor to save there (the Word companion's converter looks for it there). Keep one copy of each course file, in the course folder; if your tool keeps project files too, point to the folder's copy rather than adding a second. Leave out the template's introduction. The links in its entries work only beside the guide, so make them full ones (https://github.com/ShugarsLab/course-access/blob/main/guide/...). Fill it in from the syllabus and the decks:

- the course and its students: level, prior knowledge, programming language, the text-only answer, and whether the PowerPoint is posted;
- every other entry: its default, unless the materials show the course already does something else (a spelling variety, a notation, a palette); write what you saw in the entry's **Evidence** field;
- the companion entries: their defaults if a student needs a text-only version, otherwise *not applicable*;
- choices the course makes that the template has no entry for: under *Course decisions beyond the template*, each with its evidence.

Check the theme's colors once, with `contrast.py` on one deck, and propose any fix in the theme ([before you start](../guide/slides.md#before-you-start)), with the passing text color for each fill under *Course decisions beyond the template*. For a course whose decks are made in Keynote, the fix is the instructor's, in Keynote's theme; the exported PowerPoint only shows whether it worked.

Then show the instructor a short list: only the entries where you departed from a default or couldn't tell, each with your recommendation. Everything else stays a default. Go through every entry only if they ask.

## 3. Start a course record

Beside the house style, write `course-notes.md`: the subject and level; the order of topics from the syllabus; and, week by week, the kinds of figures, tables and notation students meet for the first time. A later deck's descriptions say more the first time something appears ([F2](../guide/figures.md#f2)), so this is what tells you how much to say. Nothing about individual students goes in it.

## 4. A first deck

Ask which deck to start with, or suggest one with figures and equations. Take it through the [instructions for an AI assistant](assistant-instructions.md), reading `house-style.md` and `course-notes.md` first; the question at the hand-back is already answered, and the house style says whether to make a copy to post. When the instructor says they're done, propose changes to the house style from the pattern of their answers, each with the answers it rests on, and update the course record. For a deck made in Keynote, the changes are made in the exported PowerPoint, so give the instructor a checklist of what to copy back into the Keynote file: each description, by slide and object, and each wording or color change ([after posting](../guide/slides.md#after-posting)).

## 5. Each week after

Tell the instructor how to start each later deck: the [quick-start prompt](../README.md#quick-start-with-an-ai-assistant), with the course folder, so the assistant finds both files. At the end of each deck, the assistant proposes house-style changes from the instructor's edits and adds to the course record what the deck introduced.

## 6. When you finish the setup

Tell the instructor, briefly: where the two files are; which entries depart from the defaults, and why; anything still open; and how to start the next deck.
