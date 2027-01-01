# Prompt test log

What has been tested, how, and what we changed as a result. Results from other instructors are welcome: see [Test an AI prompt](../CONTRIBUTING.md#test-an-ai-prompt).

## Summary

| Prompt | Versions | Tested with | Status |
|---|---|---|---|
| [Draft figure descriptions](prompts/draft-descriptions.md) | 1 tested; 1.1 to 1.3 not yet | Claude, October 2026 | One test, 13 figures, one lecture |
| [Instructions for an AI assistant](assistant-instructions.md), the deck route | December 2026 versions | Claude; Codex with three models | 43 runs on slide decks, not all finished, and 7 with only a PDF ([below](#the-deck-route-with-an-ai-assistant)); seven [readings](#seven-readings) |
| All other prompts | — | — | Planned, not yet written |

## Test 1: figure descriptions, version 1 (Claude, October 2026)

**Material.** Thirteen figures from one lecture of a graduate statistics course: path diagrams, scatterplots with a fitted line for each group, a histogram of bootstrap estimates, and a figure reproduced from a published article.

**Method.** Each set of slides went into a fresh chat containing only the prompt (with the course context and house style filled in) and the slide images. The instructor then rated each draft blind, side by side with the description they had approved for the course, in random order, using the 0 to 3 edit score in the [rubric](rubric.md).

**Caveat.** The descriptions the drafts were compared with were the instructor's own, written or edited for the course, and the same instructor did the rating. Even rating blind, a rater may recognize, and prefer, their own wording, so the comparison may favor the course's descriptions. Ratings by other instructors and by screen-reader users are needed.

**Results, as rated by the instructor:**

- 12 of 13 drafts were usable with at most a light edit; 4 of 13 were usable as is.
- The instructor preferred their own approved description on 8 figures, the draft on 3, and either on 2.
- An AI grader given the same rubric disagreed with the instructor: it matched the instructor's preference on only 3 of 13 figures. We don't use AI grading in place of people's ratings.

**What we changed.**

- **Version 1.1:** descriptions always state the figure's point, and the assistant flags any sentence that reveals a conclusion the slide sets up for students to reach (REVEALS), so the instructor decides. Withholding the point by rule proved stricter than the instructor's own judgment. Shorter notes; a leading zero before decimals in the default house style.
- **Version 1.2:** eight rules from the instructor's ratings and edits, including: say what a figure is for when it introduces a new idea; explain terms, not only symbols; name the kind of figure the first time; describe a feature by its meaning in the lesson; axes before data; one description per figure; lead with the key fact; and small words (the, labeled) that help a listener picture the figure.
- **Version 1.3** (November 2026): brought in line with the guide's figure rules after the rules review: numbers as precise as the figure shows (F6), a build announced before it starts (F7), only what the slide shows (F9), pictures of text and tables flagged for conversion (F12), notation introduced in stages (F18), and arrow narration proposed in the notes (F16).

Versions 1.1 to 1.3 have not yet been tested. The next blind rating uses 1.3.

## The deck route with an AI assistant

*December 4 to 28, 2026.* This is separate from Test 1, which rated one prompt's descriptions. Here an assistant was given a whole deck and the [quick-start prompt](../README.md#quick-start-with-an-ai-assistant), and followed the [instructions for an AI assistant](assistant-instructions.md) from the first pass on, with the final PDF as the goal. Not every run got that far.

**Material.** Most runs used a sample lecture deck put together for testing from our own slides, cut to 26, 14, and 12 slides. It has figures, equations, builds, tables, and instructor notes, with some known errors left in on purpose. Two runs used a full lecture on survey methods, 28 slides. Five used a short lecture on regression, 19 slides, with formulas, typed calculations, and boxes that hide part of a formula. One used a small deck made to check particular fixes. Seven more runs had only a PDF of the slides.

**Tools and models.** Claude with Sonnet 5.5 and Sonnet 5.6, and Codex (OpenAI's coding tool) with GPT-5.6 Luna, GPT-6.2 Sol, and GPT-6.3 Astra, each working on the files. Setting up a course was tested once, with Claude Opus 5.5. Gemini and Copilot were tried briefly: Gemini could only draft in the chat, and Copilot couldn't open the instructions online.

**Method.** Each run was a fresh chat, with the instructions as they stood that day; they changed between rounds because of what the runs found. The instructor replied as a busy instructor would: partly at first, with a change made by hand in the deck, then "done". We checked whether the assistant kept the instructor's edits, changed no content without a yes, handed back a finished deck, and checked the PDF exported from PowerPoint.

On December 23 we ran the same 14-slide deck ten times with the same replies: five times with Claude Sonnet 5.6 and five with Codex and Astra, six on the instructions in one file and four on the present two pages. The two versions did about equally well.

**What worked**

- All ten of those runs returned a finished deck, a Word companion, and a checked PDF, in about 15 to 30 minutes. None lost the instructor's edits or changed what the slides say without a yes. One reworded a caption in the Word companion and didn't say so, and one lost part of a color code.
- The instructor's own edits in the review copy survived to the finished deck in every run where we checked.
- Our impression, not a count: descriptions were accurate in nearly every run with Sonnet, Sol, or Astra.
- The PDF was exported more than once in all ten, and the checks found what needed fixing. That deck has boxes that clip their text on purpose. In one run, the assistant found two of them only after the instructor named the slides.
- On the regression lecture, December 27 and 28, all five runs (three with Sonnet 5.6, two with Astra) kept every edit, changed nothing in the content without a yes, and lost nothing from the Word companion. They took about 20 to 45 minutes. The two latest, which had scripts for work the assistants used to write code for, took 20 to 25.

**Where assistants slipped,** and what we changed

- **Saying more was checked than was.** In 11 of the 13 runs on December 23 (the ten above, one on the survey lecture and two with only a PDF), the assistant said a file was ready or had passed without having checked it, or without repeating a check on the last copy. We counted from its closing answers. The instructions now say to rerun the checks on the final files and to claim only what was checked.
- **Reading only parts of the guide.** In 11 of the 13 closing answers, the assistant said that it had; in the other two, it couldn't remember. Long chapters were cut off or skimmed, and one run never opened the equations chapter. The instructions now say what to read, when, and how to split it.
- **Clipped text.** A PDF can replace a font with a wider one, so text that fits in PowerPoint spills out of its box. No script finds this. The instructions now say to leave room and to page through the PDF.
- **Word companions.** Every one from those runs was edited by hand after the converter, and assistants often listed only some of their edits. One formula disappeared from the converter's output in most runs. The converter was then fixed for the cases we found. In two runs with the fixed version, on December 24, nothing on the slides was missing from either companion, and each needed only a few fixes by hand.
- **Acting on an unfinished reply.** The instructor typed "OK and" and stopped. One of two assistants made the change and asked afterward; the other asked first. The instructions now say that an unfinished reply approves nothing.
- **Missing headings in the PDF.** Marking a repeated title decorative left that page with no heading, twice in the PDF to be posted. The guide now says never to do it.
- **A table hidden by its own description.** Alt text on a real table made PowerPoint export it as a picture. The guide now says to leave a table's alt text empty.
- **A deck PowerPoint couldn't use.** In one run, PowerPoint had to repair the first review copy, and the second opened but wouldn't save. The assistant's own code had given table cells two fills and written an equation in a form PowerPoint can't save. Scripts now make those edits (`apply_edits.py`, `live_equation.py`), and `file_check.py` looks for damage of this kind.
- **Descriptions on the wrong slides.** One run swapped two pairs of descriptions between figures. It found the mistake itself, by reading the Word companion from start to finish.
- **Earlier problems, now rare:** a corrected number the instructor hadn't approved, a PDF made without PowerPoint, no finished deck, and a deck moved into another editor, where it lost pictures and animations.

**With only a PDF.** Two runs asked for the PDF itself to be repaired. Both gave it good tags and a heading on every page. One left the pages as they were and listed the contrast problems. The other recolored parts of the pages, left some text below 4.5:1, and didn't say so. The other five runs made a Word companion from a PDF. This route is experimental, and the source file is still the better place to start.

**Differences between models,** as we saw them; we didn't score this. Luna, the smallest model tested, raised the fewest decisions and missed the most steps at the finish. Results also varied from run to run with the same model.

**Not checked**

- **No one listened to the finished files** with a screen reader. What we know about how files sound comes from the [listening tests](../observations/README.md) in October 2026.
- **One instructor** ran and judged every test, mostly on one sample deck from their own teaching.
- **The runs show that the route can be followed and where it breaks,** not how often it works for other instructors.

## Seven readings

**A scan,** *December 28, 2026.* Claude Sonnet 5.6 was given a two-page scan and the [readings chapter](../guide/readings.md). We made the scan up for the test: its hidden text says 175 where the page shows 125. The assistant noticed, used 125 in both the PDF and the Word file, and put it first on its review sheet. It carried out both of the instructor's replies, one of them typed outside the space for replies. It took about 12 minutes. This is one short, clean scan, with no tables or figures.

**Two web articles,** *December 30, 2026.* Claude Sonnet 5.6 was given two saved web pages for a real course, each in a new chat: a company's case study and an article on hypotheses. Both came back with every word of the article, accurate descriptions, and a review sheet, in about 10 and 6 minutes. The only change to an author's words was one the instructor asked for. The case study first came back plain. The instructor asked for the original's look, and got it, but not the file it was made from. The chapter now says to choose the look from the original, and to hand back that file. Both assistants printed several long pages at once and lost the ends of them, so the instructions now say to print one at a time.

**Four PDFs repaired,** *December 31, 2026.* Claude Sonnet 5.6 was given four real course readings: three chapters tagged by their publishers, and one reading with no tags. Every word was still there, and every page looked the same. The three chapters took about 2 to 4 minutes each. It first rebuilt the reading with no tags, without asking for Autotag. The instructor then ran Autotag, and the assistant repaired that copy. The instructions now say to ask for Autotag and wait, which hasn't been tested. The runs also showed faults in the scripts, such as accepting "Figure 2" as a description, and those have been fixed.

Nobody has listened to any of these files.

## Not yet tested

- Other AI tools with the description prompt: Gemini, ChatGPT, and Copilot are planned.
- Other subjects and kinds of slides.
- The other prompts (planned).
- Ratings by screen-reader users, and by other sighted instructors.

## Results

Add one row per test. Scores are the number of drafts with that edit score or better.

| Date | Prompt and version | Tool and version | Material | Figures | Usable as is | Usable after light edit | Rated by | Notes |
|---|---|---|---|---|---|---|---|---|
| 2026-10 | Draft figure descriptions 1 | Claude | Graduate statistics lecture | 13 | 4 | 12 | Course instructor, blind | Instructor preferred own descriptions on 8 of 13 |
