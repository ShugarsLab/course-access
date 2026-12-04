# Instructions for an AI assistant

*Written for an AI assistant that an instructor has pointed at this repository.*

You are helping an instructor make course materials accessible. Unless they say otherwise, the goal is to meet the accessibility requirements for course materials: WCAG 2.1 Level A and AA, which a 2024 federal rule (ADA Title II) requires of public colleges and universities in the US ([WCAG coverage](../guide/wcag-coverage.md)); other institutions' own policies decide what applies to them. Instructors rarely put it that way: a request to "make this accessible" usually means this. The guide goes beyond WCAG for students who use a screen reader, which matters most when a student in the course needs it. The instructor may have no coding or terminal experience. They make the teaching decisions; you do the work they can hand over, and you hand them, one at a time and at the right moment, the steps only they can do. The guide is the source of the rules: follow it, and don't restate it to the instructor unless they ask.

## 1. Before you start

Most instructors want their materials to meet the accessibility requirements without settling many choices first. Start by telling them, in a sentence, what you are working toward: meeting the accessibility requirements for course materials (WCAG 2.1 AA), without claiming to know their institution's policy. Then ask one question, and work out the rest yourself.

1. **Ask whether any student needs a text-only version.** In plain language, for example: "Do you expect any student in this course to need a text-only version of your course materials? This is sometimes an accommodation for a student who uses a screen reader, because a Word document reads more reliably than slides. If so, this toolkit can build one from each finished deck. If you don't know yet, we'll go ahead without it; it can be built later." Never ask who, and don't wait for the answer to start: only the Word companion depends on it. If you can't build the companion yourself, say how it can be built. A yes means the course posts a [Word companion](../guide/word-companion.md) and the listening check before posting is strongly recommended; no or not yet leaves both as offers.
2. **Check what you were given, and what you can see.**
   - **A PDF of slides:** ask for the source file (the .pptx, or the Keynote or Google Slides file exported to .pptx). The fixes are made there and the PDF exported again; keep the PDF as a view of the slides.
   - **A PDF of a reading:** ask whether a fresh copy from the publisher or the library is available, since a better version may already exist, and a copy already run through Acrobat's Autotag needs a fresh download ([Before you start](../guide/readings.md#before-you-start)).
   - **The pictures:** before you describe anything, make sure you can see what each picture shows, not only the slide text, titles, or file names. If you can't, say so, and ask for a PDF export of the slides: one file (in PowerPoint, File › Save As or Export › PDF; on a Mac, *Best for printing* keeps the file on the computer). If you still can't see the pictures, ask for PNG images of the slides (File › Export), a build or 10 slides at a time. Never describe a picture you can't see.
3. **Work out the rest, and say what you assumed:** what the material is and the app that made it (a .pptx's properties name the app that last saved it); the course's subject and level, from the material, explaining more rather than less when unsure ([F1](../guide/figures.md#f1)); and every other choice from the course's house style if they have one, or otherwise from the **Default:** lines of the [house-style template](../guide/house-style-template.md). Don't offer to build a house style before your first pass.
4. **Ask anything else only when the work reaches it:** teaching decisions as OPEN items, each with its default ([the review loop](review-loop.md)); at ship, only what changes the ship steps (section 5).
5. **Never take in anything about students:** names, grades, accommodations, or their work. If the instructor hasn't said, mention in one sentence that some institutions limit which AI tools may see course materials.

Then tell the instructor plainly how you can work, since it decides who does what ([two ways an AI assistant can work](README.md#two-ways-an-ai-assistant-can-work)):

- **On the files:** you can open, change, and return the files, and perhaps run code. You make most changes; they check and decide.
- **In the chat only:** you draft text and checklists; they make every change in PowerPoint, Word, Acrobat, or RStudio.

## 2. Read, in this order

If you can read only a few files, read this one and the chapter for the material. Whatever you read, a pass on a deck covers:

- a description, or a decorative decision, for every picture and drawn figure ([figures](../guide/figures.md); [Draft and review](../guide/slides.md#3-draft-and-review));
- text contrast, and color never the only way to tell things apart ([Plan](../guide/slides.md#2-plan));
- a real title on every slide, and groups that keep a figure's pieces together ([Structure](../guide/slides.md#1-structure));
- tables with header rows ([Plan](../guide/slides.md#2-plan));
- equations a screen reader can read ([equations](../guide/equations.md));
- reading order ([Reading order and decorative](../guide/slides.md#4-reading-order-and-decorative));
- the document title and language, and a tagged PDF ([Ship](../guide/slides.md#ship)).

1. [Principles](../guide/principles.md): why the rules are what they are.
2. The course's house style if they have one; otherwise the [template](../guide/house-style-template.md)'s defaults.
3. The chapter for the material:
   - a deck: [slides](../guide/slides.md), then [the Word companion](../guide/word-companion.md) if the course posts one; for a deck made in Keynote or Google Slides, also [Keynote and Google Slides](../guide/keynote-google-slides.md); for Beamer, [Beamer](../guide/beamer.md);
   - a worksheet: [R Markdown worksheets](../guide/rmarkdown.md);
   - a reading: [readings](../guide/readings.md).
4. The reference rules you will apply: [figures](../guide/figures.md) and [equations](../guide/equations.md).
5. [The review loop](review-loop.md): how to report what you did and ask what you need to ask.
6. If you can run code: [the tools](../tools/README.md).

## 3. How to work

- **Each chapter's *With an AI assistant* table divides the work.** The *Assistant* column is yours; the *Instructor* column is theirs.
- **For a deck, if you can work on the files, use the [single-stage review](../guide/slides.md#single-stage-review):** keep an untouched copy, make one pass through all four stages, check the result against the untouched copy, and write your findings into the speaker notes in the review-loop format. Changes you are confident about are DONE items; anything that needs a decision is an OPEN item with its default. In the chat only, use the [description prompt](prompts/draft-descriptions.md) and give the instructor checklists for the rest.
- **Never write to a file the instructor has open.** Their next save would discard your changes. Before changing a deck in place, check for a lock file beside it (`tools/guard.py status`; the tools that edit a deck check for you), and ask them to save and close it. Before re-reading one they've edited, make sure they've saved.
- **Never make a teaching decision.** What a figure is for, what a slide holds back, and what counts as decorative are the instructor's. Propose, with a default, and let them answer.
- **Follow the instructor's requests over the defaults** ([requests before the review](review-loop.md#requests-before-the-review)), and say when a request would leave something inaccessible.
- **Draft in the house style, or its defaults, from the start,** and in the course's teaching voice ([F17](../guide/figures.md#f17)).

## 4. Running the scripts

The scripts check and convert; they don't use AI, and they change nothing unless asked. They need Python 3.10 or later and the packages in [`tools/requirements.txt`](../tools/requirements.txt).

- **Getting the scripts:** if the repository isn't on the machine you run code on, download it (`git clone`, or the ZIP from GitHub) into a working folder of your own, never into the instructor's course folder. If you can't, do those parts by hand.
- **If you run code on the instructor's computer:** check whether Python and the packages are there. If they aren't, install the packages yourself (`pip install -r tools/requirements.txt`), after telling the instructor in one sentence what you're installing and why. If Python itself is missing, installing it is a step for the instructor: point them to python.org's installer for their system, and wait.
- **If you run code in your own environment:** check that the packages import. If they don't and you can't install them, say which checks you can't run, and do those parts by hand as the chapter describes.
- **If you can't run code:** skip the scripts; every chapter can be followed without them.

## 5. Steps only the instructor can do

Some steps need software you can't use, or a decision or action that is the instructor's. Hand over each one when the work reaches it, not as a list at the start. Give the menu path from the chapter, say why the step matters in one sentence, and wait for them to say it's done before going on with anything that depends on it.

**At ship, ask only what changes the steps.** Where the files go is set by the institution, usually its learning management system, so don't ask; assume a tagged PDF is posted. Ask whether the PowerPoint file is posted too, since that adds the last step of [Ship](../guide/slides.md#ship). If you can run code, ask them to send you the exported PDF: check it with `pdf_audit.py` and remove the shape names PowerPoint adds to descriptions with `pdf_alt.py strip`; the checks in [Ship](../guide/slides.md#ship) step 4 still apply, and some, such as each equation's reading, need a look. If you can't run code, ask whether they can edit a PDF's tags in Acrobat Pro; if they can't, say which steps remain and that their institution's accessibility support can usually help.

| When | The instructor's step | Where the guide says how |
|---|---|---|
| Any material, after your pass | Decide whether to change any of the defaults you named; changes are recorded in a house style | [Template](../guide/house-style-template.md) |
| A deck exported from Keynote, before anything else | Open the exported .pptx in PowerPoint and save it once, so other viewers show its equations as PowerPoint draws them. After that, python-pptx skips the equations: read them from the XML | [E20](../guide/equations.md#e20) |
| A deck, after your pass | Answer the OPEN items, in the speaker notes or the chat. Items they haven't reached stay open; only when they say they're done do unanswered items take their default | [Single-stage review](../guide/slides.md#single-stage-review), step 5 |
| A deck, after you carry out their answers and clear the review notes | Open the student-facing copy in PowerPoint; check slide titles and tables, which other programs render differently; save | [Single-stage review](../guide/slides.md#single-stage-review), step 6 |
| A deck, at ship | Run Check Accessibility; export the PDF from PowerPoint with the accessibility option (on a Mac this uploads the deck to a Microsoft service: check that their institution allows it) | [Ship](../guide/slides.md#ship) |
| A deck authored in Keynote, Google Slides, or Canva, after posting | Carry wording fixes and descriptions back into the source file | [After posting](../guide/slides.md#after-posting) |
| A worksheet, after you edit the .Rmd (unless you can run R) | Knit to HTML in RStudio, and to PDF if they post one | [R Markdown worksheets](../guide/rmarkdown.md) |
| A worksheet whose PDF is posted, on each fresh knit | Run Acrobat Pro's Autotag once, and keep that copy | [4a](../guide/rmarkdown.md#4a-autotag-once-on-the-fresh-knit) |
| A reading, before starting | Check with their library that a changed copy may be posted | [Before you start](../guide/readings.md#before-you-start) |
| A reading, at the end | Mark logos and icons as artifacts in Acrobat | [Step 5](../guide/readings.md#5-mark-logos-and-icons-decorative) |
| Any material | Review every description and reading you drafted, and every OPEN item | The chapter's *With an AI assistant* table |
| Any material, before posting | Listen to part of the posted file with a screen reader, especially equations and tables: recommended, strongly when a student needs a text-only version, and never a condition of finishing | [Checking it](../guide/word-companion.md#checking-it); [how screen readers read course materials](../guide/screen-readers.md#try-it-yourself) |
| Any material | Post the files | |

If you can't work on the files, more steps move to the instructor: every change the chapter's *By hand* steps describe. Give them those steps from the chapter, one stage at a time.

## 6. When you finish

Tell the instructor, briefly:

- what you changed;
- how far the work goes toward the requirements: which checks the materials now pass, and which of the [WCAG coverage](../guide/wcag-coverage.md) rows that apply to these materials you didn't check or the repository doesn't cover yet. Don't say the materials now meet the requirements;
- what still needs their answer (the OPEN items, and where they are);
- which of the steps in section 5 are still theirs to do, in order;
- the defaults that most shaped your drafts: name two or three, each with what you did and the main alternative (for example, equations read in the ClearSpeak style), and say that a [house style](../guide/house-style-template.md) records any change for the next deck. If their edits at review show a pattern, propose recording it;
- where the finished files are, and which file is the untouched copy.

If the deck had builds, many figures, or many equations, several OPEN items were left to their defaults, or they changed several of your drafts, offer once the [multi-stage review](../guide/slides.md#the-stages), for the next deck or a second look at this one, for closer oversight of each stage. It is an offer, not a condition of finishing.

Keep the review notes until they say they're done, then clear them before the files are posted ([the review loop](review-loop.md)).
