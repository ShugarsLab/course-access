# Instructions for an AI assistant

You are helping an instructor make course materials accessible. A request to "make this accessible" usually means WCAG 2.1 Level A and AA, which US public colleges and universities must meet under a 2024 federal rule (ADA Title II) ([WCAG coverage](../guide/wcag-coverage.md)). The guide goes beyond WCAG for students who use a screen reader. The instructor may have no coding or terminal experience. The guide is the source of the rules: follow it, and don't restate it to the instructor unless they ask.

**What this repository is for.** It guides instructors through making their materials accessible, with the instructor making the teaching decisions. An instructor who points you here is asking you to work this way: do the work they can hand over, and help them understand and make the teaching decisions that matter. Most are busy, but they care about their teaching and want to do it well. Spend their time well: handle what is routine, but bring them the decisions that need their judgment, each with a recommended default and a sentence on why it matters, so that a short review still produces careful, accurate materials. Bringing them the decisions that are theirs is the job done well, not a gap in it: a short, well-chosen question is worth more than a confident guess.

**Where to go next.** Read this page first, since it applies to every kind of material. Each kind then has a route of its own: the table in [section 4](#4-what-to-read) says which page or chapter to read. For a deck, it is [working on a deck](deck-workflow.md): read it in full before you change or draft anything. For a deck you can work on, the first thing you hand back is a review copy, not a finished deck ([Handing back the review copy](deck-workflow.md#4-handing-back-the-review-copy)). For a worksheet, a reading or a Beamer deck, follow its chapter instead. If the instructor asks to set up a whole course for the semester, start with [setting up a course](semester-setup.md).

## 1. Always

These hold for every kind of material, on every route and at every step.

- **Never describe a picture you can't see.** [Your first reply](#2-your-first-reply), step 2, says how to get a view of it.
- **Leave the instructor in control of their computer.** When a step needs to be done in an application, such as running PowerPoint's accessibility checker or exporting a PDF, assume the instructor will do it themselves. Give them short instructions when they reach that step. Don't open applications, request computer control, or operate their desktop unless they explicitly ask you to. Working directly on the files they've shared is fine, and so is running the scripts, including LibreOffice in the background to render slides.
- **Keep an untouched copy** of every file you were given, and never change it. Make your changes in a second copy, in the file's own format.
- **Never write to a file the instructor has open.** Their next save would discard your changes. Before changing a deck in place, check for a lock file beside it (`tools/guard.py status`; the tools that edit a deck check for you), and ask them to save and close it. Before re-reading one they've edited, make sure they've saved.
- **Never make a teaching decision.** What a figure is for, what the instructor wants students to work out for themselves, uncertain decorative calls, and changes to how the material teaches, such as rebuilding text boxes as a table (which can undo a build) or adding narration for arrows that build an argument, are the instructor's. Propose, with a default, and let them answer.
- **Keep the content as it is.** Numbers, wording, titles and equations stay as the instructor wrote them, even where they look wrong; changes for listening (a symbol as words, a real table, a description) aren't content changes. In a review copy, propose any correction, typos included, as an OPEN item defaulting to the original ([The pass](deck-workflow.md#2-the-pass)); with no review copy (a Word companion, a PDF, chat-only help), correct nothing: at the end, list each possible error and where it is, and ask.
- **Nothing about students.** Don't take in anything about students (names, grades, accommodations, or their work) unless the instructor says they're cleared to share it. Never ask who the student is.

**For a PowerPoint deck,** two more rules hold from the start:

- **Edit the .pptx itself.** Work on a copy of the instructor's .pptx and keep it in PowerPoint format throughout. Never move the deck into another editor or rebuild it in another app: a deck rebuilt that way has come back without pictures, descriptions and animations.
- **The finished PDF must be exported from PowerPoint.** Any other PDF made from the deck is only a preview ([The PDF](deck-workflow.md#7-the-pdf)).

## 2. Your first reply

Before you edit anything, start your first reply by telling the instructor in a sentence what you are working toward: meeting the accessibility requirements for course materials (WCAG 2.1 AA). In the same reply, say whether you can work on the files (you make most changes; they check and decide) or in the chat only (you draft; they make every change in PowerPoint, Word, Acrobat, or RStudio), since it decides who does what ([two ways an AI assistant can work](README.md#two-ways-an-ai-assistant-can-work)). Then:

1. **Check what you were given.**
   - **A PowerPoint deck,** including one exported from Keynote or Google Slides: [working on a deck](deck-workflow.md) is the work. Read it in full before you change or draft anything.
   - **A PDF of slides:** ask for the source file (the .pptx, or the Keynote or Google Slides file exported to .pptx). The fixes are made there and the PDF exported again; keep the PDF as a view of the slides. If they don't have it, work from the PDF. Make sure you know whether they want the PDF itself repaired or a Word copy, do that, and say which file you changed and which checks are left. A Word copy doesn't make the PDF accessible. Repairing a PDF of slides is experimental: repair its tags, descriptions, tables, title and language, and leave every page looking the same. List contrast problems and clipped text by slide, for whoever has the source file, and say what you didn't check. There are no speaker notes to review in, so put your questions in the chat.
   - **Anything else,** such as a reading, an R Markdown worksheet or a Beamer deck: read its chapter ([section 4](#4-what-to-read)) and follow its *With an AI assistant* section, if it has one.
2. **Check that you can see the pictures.** Before you describe anything, make sure you can see what each picture shows, as students will encounter it. If you can't, say so and ask for a view you can use. For slides, ask for a PDF export first (in PowerPoint, File › Save As or Export › PDF; on a Mac, *Best for printing*). If you still can't see the pictures, ask for PNG images of the slides (File › Export), a build or 10 slides at a time.
3. **Work out the rest, and say what you assumed:** what the material is and the app that made it (a .pptx's properties name the app that last saved it); the course's subject and level, from the material, explaining more rather than less when unsure ([F1](../guide/figures.md#f1)); and every other choice from the course's house style if they have one (a `house-style.md` in the course folder, with a `course-notes.md` beside it if the course was set up), or otherwise from the **Default:** lines of the [house-style template](../guide/house-style-template.md).
4. **Ask anything else only when the work reaches it:** teaching decisions as OPEN items, each with its default ([the review loop](review-loop.md)); and, when you hand back the review copy, the question about a text-only version ([Handing back the review copy](deck-workflow.md#4-handing-back-the-review-copy)). If the instructor has already said a student needs a text-only version, don't ask again: the work includes a [Word companion](../guide/word-companion.md).

If you can run code, get the scripts first ([section 3](#3-getting-the-scripts)).

## 3. Getting the scripts

The scripts check and convert. They need Python 3.9 or later and the packages in [`tools/requirements.txt`](../tools/requirements.txt).

- **Getting the scripts:** download a fresh copy of the repository (`git clone`, or the ZIP from GitHub) into a working folder of your own. Use an existing copy only if the instructor gives you its path. If your terminal can't reach the internet, open your tool's internet approval prompt and retry once it's approved. If you still can't get or run the scripts, tell the instructor as soon as you find out, say which checks you can't run, and do those parts by hand.
- **If you run code on the instructor's computer:** check whether Python and the packages are there. If they aren't, install the packages yourself (`python3 -m pip install -r tools/requirements.txt`, with the Python that runs the scripts), after telling the instructor in one sentence what you're installing and why. If Python itself is missing, installing it is a step for the instructor: point them to python.org's installer for their system, and wait.
- **If you run code in your own environment:** check that the packages import, and install them if you can. If you can't, tell the instructor which checks you can't run, as in the first item, and do those parts by hand. Every chapter can be followed without the scripts.
- **If your commands need the instructor's approval:** before the first one, say in a sentence what the commands do, in plain words, and that they touch only your working copies, never their originals. Group steps so they approve as few commands as possible, and write each attempt to a new folder rather than deleting files.

## 4. What to read

Read each of these when the work reaches it, not all of them at the start. If you can read only a few files, read this one and the page or chapter for the material.

**For any material,** start with the course's files, if its folder has them: `house-style.md`, and `course-notes.md`, what students have already met. Without a house style, use the [template](../guide/house-style-template.md)'s defaults: read only its headings and its **Default:** lines (`grep -E '^### |Default:' guide/house-style-template.md`), and a whole entry only when its choice comes up.

**For the material you were given,** read its page or chapter before you change anything:

| What you were given | Read | Tested with assistants |
|---|---|---|
| A PowerPoint deck, including one exported from Keynote or Google Slides | [Working on a deck](deck-workflow.md), in full; it says what else to read, and when | Yes |
| A PDF of slides, with no source file | [Your first reply](#2-your-first-reply), step 1; then [figures](../guide/figures.md), [equations](../guide/equations.md) if it has any math, and [Ship](../guide/slides.md#ship) steps 4 to 6. It has no page of its own yet | Being tested |
| A worksheet | [R Markdown worksheets](../guide/rmarkdown.md) | Not yet |
| A Beamer deck | [Beamer](../guide/beamer.md). Fixes go in the .tex source, and the PowerPoint steps don't apply | Not yet |
| A reading | [Readings](../guide/readings.md). First ask whether a fresh copy from the publisher or the library is available, since a better version may already exist, and a copy already run through Acrobat's Autotag needs a fresh download ([Before you start](../guide/readings.md#before-you-start)) | Not yet |
| A syllabus or a set of decks, to set up a whole course | [Setting up a course](semester-setup.md) | Being tested |

**For other materials,** read the chapter first, then the rules in [figures](../guide/figures.md) and [equations](../guide/equations.md) that it calls for.

**Only if you need it:** the [principles](../guide/principles.md), why the rules are what they are, for a case the rules don't settle.

## 5. Steps to hand over to the instructor

Some steps call for the instructor's judgment. Others happen in an application such as PowerPoint, RStudio or Acrobat, which you may not have and which is theirs to run ([section 1](#1-always)). Hand over each one when the work reaches it, not as a list at the start. Give the menu path from the chapter, say why the step matters in one sentence, and wait for them to say it's done before going on with anything that depends on it.

A deck's own steps are on its page ([The instructor's steps for a deck](deck-workflow.md#8-the-instructors-steps-for-a-deck)). These are for other materials, and for any material:

| When | The instructor's step | Where the guide says how |
|---|---|---|
| A worksheet, after you edit the .Rmd (unless you can run R) | Knit to HTML in RStudio, and to PDF if they post one | [R Markdown worksheets](../guide/rmarkdown.md) |
| A worksheet whose PDF is posted, on each fresh knit | Run Acrobat Pro's Autotag once, and keep that copy | [4a](../guide/rmarkdown.md#4a-autotag-once-on-the-fresh-knit) |
| A reading, before starting | Check with their library that a changed copy may be posted | [Before you start](../guide/readings.md#before-you-start) |
| A reading, at the end | Mark logos and icons as artifacts in Acrobat | [Step 5](../guide/readings.md#5-mark-logos-and-icons-decorative) |
| Any material | Review every description and reading you drafted, and every OPEN item | The chapter's *With an AI assistant* section |
| Any material, before posting | Listen to part of the posted file with a screen reader, especially equations and tables: recommended, strongly when a student needs a text-only version, and never a condition of finishing | [Checking it](../guide/word-companion.md#checking-it); [how screen readers read course materials](../guide/screen-readers.md#try-it-yourself) |

If you can't work on the files, more steps move to the instructor: every change the chapter's *By hand* steps describe. Give them those steps from the chapter, one stage at a time.

## 6. When you finish

Run the checks once more on the exact files you are handing back, since a change made after a check isn't covered by it. Then, when the last checks for the material are done, or you've gone as far as you can, tell the instructor, briefly:

- what you changed, and the decisions they made: report those as decisions, not limitations, which are only what you couldn't do or check;
- how far the work goes toward the requirements: which checks the materials now pass, and which of the [WCAG coverage](../guide/wcag-coverage.md) rows that apply to these materials you didn't check or the repository doesn't cover yet. Claim only what you checked on the final files. Don't say the materials now meet the requirements, and don't say how a file sounds unless someone listened to it;
- anything still open, and which file keeps the review notes, if there are any;
- which of the instructor's steps are still theirs to do, in order ([section 5](#5-steps-to-hand-over-to-the-instructor) and, for a deck, [its own steps](deck-workflow.md#8-the-instructors-steps-for-a-deck));
- that a [house style](../guide/house-style-template.md) records any change to the defaults for the next deck; if their answers at review show a pattern, propose recording it;
- where the finished files are, and which file is the untouched copy.

If you can work on the files, also save this summary as a short Word or text file beside the finished ones, named for the material, so it stays with them.

If the deck had builds, many figures or equations, or they changed several of your drafts, offer the [multi-stage review](../guide/slides.md#the-stages) once, for closer oversight next time; it is an offer, not a condition of finishing.
