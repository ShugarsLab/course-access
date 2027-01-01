# Slides

This chapter walks through the [pipeline](pipeline.md) for making a lecture deck accessible. We recommend working in PowerPoint, which has the features the work needs: alt text, a decorative flag, control of reading order, and tagged PDF export. Decks authored in Keynote, Google Slides, or Canva should be exported to .pptx and remediated there, with the PDF exported from PowerPoint; PDF exports from Keynote were unreliable in our tests ([test results](../observations/README.md#found-by-inspecting-files)). Decks authored in Beamer are a different case; see [Beamer](beamer.md).

## The stages

After some preparation ([Before you start](#before-you-start)), the work has four stages:

1. **[Structure](#1-structure).** Group the pieces of each drawn figure, ungroup callout boxes so their text is read as text, and split builds whose later steps cover earlier content.
2. **[Plan](#2-plan).** Proofread; turn pictures of text and code into real text, and pictures of equations into live equations; rebuild pictures of tables as real tables with header rows; empty table cells hidden under shapes; check text contrast, meaning carried by color alone, link text, and wording that only works by sight; decide which figures need a description and which repeats are decorative.
3. **[Draft and review](#3-draft-and-review).** Write descriptions from the slides as students see them, one build at a time, in the course's house style, and review them in place.
4. **[Reading order and decorative](#4-reading-order-and-decorative).** Title first, then the order the lecture follows; repeated content marked decorative.

The finished deck then [ships](#ship) as an accessible PDF and, if the course posts one, a text-only [Word companion](word-companion.md) built from the same .pptx. Fixes made later go into every output and back into the source file (see [after posting](#after-posting)).

The stages can be reviewed one at a time or all at once:

- **Multi-stage review.** The instructor reviews each stage before the next begins. This is best for long or complex decks, work done by hand, and instructors who want to go through the remediation process more closely: each decision is checked before later work builds on it.
- **[Single-stage review](#single-stage-review).** All four stages are done in one pass, usually by an [AI assistant](../ai-assistant/README.md), and the instructor reviews once at the end. This is the usual route with an AI assistant that works on the files, and is recommended for short decks, decks with few figures, decks made by students, and tight deadlines. The assistant makes the changes it is confident about and flags the rest. Any change can be undone.

Each stage is described further below. For those working by hand, we've included menu paths for recent versions of PowerPoint on Windows and Mac; they vary between versions.

## Before you start

**What and why.** Setting up first saves time and effort later. Some steps are done once, at the start of the semester; others before each deck.

### At the start of the semester

- **Put PowerPoint's Accessibility tab on the ribbon.** It gathers most of the tools this chapter uses (Check Accessibility, the Reading Order Pane, Alt Text), and helps however the remediation is done. By default it appears only while one of those panes is open. To keep it on the ribbon, go to PowerPoint's ribbon settings: on a Mac, PowerPoint › Settings (or Preferences) › Ribbon & Toolbar, then check Accessibility in the list of tabs; on Windows, File › Options › Customize Ribbon. Which tools it holds depends on your version of PowerPoint.
- **Start from a house style,** which records spelling, preferred terms, how symbols are spelled out, and a colorblind-safe palette. The [template](house-style-template.md)'s defaults are a complete starting point; record your own choices as they come up.
- **Find out whether any student needs a text-only version** of the slides, often an accommodation for a student who uses a screen reader. It decides whether the course posts a [Word companion](word-companion.md).
- **Check the theme's colors.** Most contrast problems come from a theme or template. Aim for a contrast ratio of at least 4.5:1 between text and its background, at every size. WCAG allows 3:1 for large text (18 pt, or 14 pt bold), but PowerPoint's Check Accessibility and learning-management checkers such as Ally flag some large text between the two, and aiming for 4.5:1 clears many of those flags. Fix the colors in the theme, and in the source file if the deck is authored elsewhere, so the fix is made once rather than slide by slide. For light text on a colored fill, try a darker shade of the fill first; under dark text, never darken the fill.
- **Set up an AI assistant, if you're using one.** See [working with an AI assistant](../ai-assistant/README.md) for details on this process.

### For each lecture deck

These steps apply however the deck is remediated.

1. **Keep an untouched copy** of the deck before anything changes. Later stages compare against it, and it is the only record of what the export looked like.
2. **Re-save an exported deck in PowerPoint.** Open a deck exported from another app (Keynote, Google Slides) in PowerPoint and save it once before any script or assistant works on it, so every later step works on the file as PowerPoint will export it. An assistant can instead ask for it with the review copy, which you open in PowerPoint anyway, and judge no equation from a render until then. We have tested this with Keynote's exports. Either way, check equations in PowerPoint ([E20](equations.md#e20)).
3. **Carry over slides already remediated** in an earlier deck rather than redoing them. Copy them from the remediated deck and paste with _Keep Source Formatting_, which keeps alt text, groups, decorative flags, and table settings. Then review them in the new deck like any other slide: a description that was right in one lecture can be wrong in the next. So can a decorative flag: content marked decorative because it repeated the slide before is never read if that slide isn't in the new deck, and a title is never decorative (`triage.py` lists any that are).
4. **Work from the slides as students see them.** PowerPoint's Normal view, with its slide thumbnails, shows each slide with everything drawn on top of its pictures, which is what students see in the posted PDF. Describe from the slide there, not from a picture file opened on its own. To see a build step by step, play it in Slide Show. An assistant works from images of the rendered slides ([two ways an assistant can work](../ai-assistant/README.md#two-ways-an-ai-assistant-can-work)).

**With the scripts.** `alt_audit.py` gives a first measure of the scope of work: how many pictures have real descriptions, how many carry a file name or a placeholder, and how many look like repeats that could be decorative. `reuse.py` lists the slides already remediated in an earlier deck, and pictures already described there.

**With an AI assistant.**

| Assistant | Instructor |
|---|---|
| Matches slides to earlier remediated decks and proposes which to carry over | Confirms the plan; pastes the slides in PowerPoint; settles conflicts between versions |
| Renders every slide to an image, or works from images the instructor exports; writes short labels ([a], [b]) into object names | Gives it the deck, or the slide images |

## 1. Structure

**What and why.** This stage decides which objects exist:

- **The pieces of a figure are grouped,** so the figure gets one description. Labels and arrows that point into the figure go in the group; sentences and slide-level text stay out. Equations are the exception: leave labels pointing at an equation's terms ungrouped ([E13](equations.md#e13)), and rebuild an equation made of pieces as one live equation ([E14](equations.md#e14)). Every copy of a repeated figure is grouped the same way, even copies that will be decorative.
- **Callout boxes are ungrouped,** so text boxes are separated from any decorative background shape. One with a build stays grouped: the PDF reads its text as text.
- **A group that holds a whole slide is dissolved,** and any figure inside it grouped again.
- **A build that covers earlier content is split** into separate slides, because the PDF shows each slide only in its final state. A cover that animates away needs this too: the PDF still draws it, so what is under it is never seen there.
- **Every slide's title is tagged as such,** so it becomes a heading in the PDF and Word companion. If needed, ungroup the title text from any additional objects. A slide with no heading text gets a short title placed just off the slide, where screen readers find it but no one sees it. It is proposed as an OPEN item; with no reply it is added, since nothing visible changes.

Note that grouping removes any animation on the pieces. This is one reason to remediate on a copy. Where a figure's animation should stay, leave its pieces ungrouped: describe the whole figure on one piece that has no text of its own, and mark the other pieces decorative. That one description then has to include every label ([F17](figures.md#f17)).

**By hand in PowerPoint.**

1. Open the **Reading Order Pane** (Accessibility › Reading Order, or the arrow beside Review › Check Accessibility › Reading Order Pane), which lists the slide's objects in reading order, each group as one item. The **Selection Pane** (Home › Arrange › Selection Pane) shows what is inside each group.
2. **Group a figure:** select its pieces, then right-click › Group › Group.
3. **Ungroup a callout box:** right-click › Group › Ungroup. Its background is marked decorative at stage 4. Only a posted PowerPoint file needs one with a build ungrouped (`post_copy.py` does this).
4. **Split a build that covers content:** duplicate the slide for each step that matters (right-click its thumbnail › Duplicate Slide) and keep only what is visible at that step.
5. **Make a typed title a real title:** choose a layout with a title (Home › Layout), move the text into the title placeholder, and match the old formatting (`make_title.py` does this, keeping the heading's look). When the PDF is checked ([Ship](#ship) step 4), make sure it became that slide's heading.
6. **Dissolve a group that holds a whole slide,** and check that no piece lost its fill.

**With the scripts.** `group.py` groups a figure's pieces under one description, keeping the drawing order, and dissolves a group, copying its fill down to the pieces that use it (*Editing the file directly*, below). `triage.py` lists the slides to look at: a build whose later steps, or a cover that animates away, hide earlier content, loose pictures that may be one figure's pieces, and a title that is missing, grouped or marked decorative.

**With an AI assistant.**

| Assistant | Instructor |
|---|---|
| Proposes groups and ungroups, outlined and lettered on the reading order pane; carries out approved actions | Approves, changes, or skips each; checks the result |
| Flags content a later build step covers | Decides whether to split the build |
| Makes typed titles real titles; dissolves groups including title text | Checks titles and boxes in PowerPoint |

**Editing the file directly.** When a script or an assistant edits the .pptx itself, render each slide afterwards and compare it with the untouched copy. Three changes need care:

- **A text box made a title placeholder** takes on the master's title style (size, font, alignment, spacing, anchor, insets). Set its current look explicitly first.
- **Pieces that use their group's fill** lose it when the group is dissolved. Copy the fill down to them first.
- **An animation on a dissolved group** has to move to its pieces first, or PowerPoint's repair drops every animation on the slide.

**Evidence:** our practice. The grouping rule came from a deck in which most proposed changes were undone because every existing group had been treated as a figure; titles and dissolved groups from decks exported from Keynote and Canva (October and November 2026). Describing an animated figure on one of its pieces found by inspecting files (one deck's exported PDF, December 2026).

## 2. Plan

**What and why.** Before anyone writes a description, settle what each object *is*. In our first full deck, a quarter of the drafted descriptions were for objects later marked decorative, deleted, or turned into text. This stage also catches problems that aren't about description:

- **Typos and errors** in slide text, titles, table cells, and code, and numbers that disagree, on one slide or between a slide and its chart. Code is checked for curly quotes, which break code students paste, and is in a monospace font, which is how the Word companion tells code from prose.
- **Pictures of text become real text,** and pictures of equations become live equations ([E2](equations.md#e2)). A screenshot kept to show a highlighted part in context stays a picture ([F12](figures.md#f12)).
- **Pictures of tables become real tables** with their header row (and header column) marked, with the exceptions in [F12](figures.md#f12). A small grid that is data throughout, such as a vector or a matrix, has no header row to mark: say in words, on the slide or before the table in the Word version, what its rows and columns are.
- **In a two-way table, a label that spans the column headers or sits beside the row headers** moves into a text box in the same place, styled like the headers, and the inner headers are marked. Left inside, it is read as a second header level mixed in with the data. The columns' label goes just above the table and the rows' just to its left, so the Word companion can name them.
- **Table cells hidden under shapes are emptied:** a screen reader reads them on every slide of the build, giving the answers away.
- **A box that covers part of a slide on purpose** ("Ignore this for a moment" over half a formula) hides nothing from a listener. Mark the box and what it half hides decorative, and describe what can still be seen ("Set aside the y terms for a moment. In the numerator we have x sub i minus x bar"). Put that at the start of the description of the first arrow or label read after it, not on the box: the PDF would read the box's own words after its description.
- **Which figures need a description, and which repeats are decorative** ([F1](figures.md#f1), [F10](figures.md#f10)).
- **Placeholder alt text is cleared:** file names, the word *Image*, non-descriptive text.
- **Contrast and color:** text below the [contrast ratios](#at-the-start-of-the-semester), including text on pictures and colored fills; meaning carried by color alone, which needs a label, pattern, or wording as well.
- **Wording that only works by sight** (the red line, on the right): name the thing instead.
- **Link text** that says where it goes, not a bare web address or click here, unless the context makes its purpose clear.
- **Animated GIFs and videos can stay in the deck you teach from, and are still pictures in anything you post.** The PDF shows one frame of each. If the first frame misses the point, export the PDF from a copy of the deck where a still picture stands in: a later frame, or a few side by side. If the PowerPoint file is posted, replace each GIF and video with a still picture; if a video is online, keep the link. Open a GIF itself to compare its frames, since a picture sheet shows only one. If the first frame carries the point, its description says so. If it doesn't, an assistant proposes a still picture in one OPEN item with the description, for the PDF only; with no reply, it is used there, and the deck you teach from keeps the GIF. A video's description should explain why it is in the lecture, not only what the frame shows; if the slides don't say why, ask. Nothing posted or shown in class may flash more than three times a second. A video students are asked to watch on their own needs captions.

**By hand in PowerPoint.**

1. Proofread every slide, including notes you will keep.
2. Replace each picture of text with a text box (monospace for code) and each picture of an equation with a live equation (Insert › Equation, which accepts LaTeX), then delete the picture.
3. Rebuild pictures of tables with Insert › Table. On every table, turn on **Table Design › Header Row** (and **First Column** where it applies). This applies the table style's header formatting, a visible change.
4. For a table revealed under covering shapes, delete the text in each covered cell on each slide of the build. The slide looks the same.
5. In the **Alt Text** pane (right-click › View Alt Text), clear placeholder text, and note which figures need a description and which will be decorative.
6. Check contrast where text sits on color or a picture. Check Accessibility flags some of it; a contrast checker with an eyedropper covers the rest.

**With the scripts.** `cells.py detect` lists table cells hidden under a covering shape, and `cells.py blank` empties the ones the instructor names. `alt_audit.py` lists placeholder alt text by slide, any real table that has alt text ([F12](figures.md#f12)), and tables with no header row. `live_equation.py` puts a live equation, written in LaTeX, in place of a typed or pictured one. `contrast.py` lists text below 4.5:1, by slide, with both colors; text on a picture or gradient is listed for checking by eye. `equations.py` lists lone symbols (μ, σ, ±) stored as equations inside a sentence, to retype as plain text ([E15](equations.md#e15)).

**With an AI assistant.**

| Assistant | Instructor |
|---|---|
| Proofreads every slide and proposes each correction as an OPEN item, defaulting to the original. Straightens curly quotes in code and sets code in a monospace font, listed so any can be skipped | Approves each correction wanted; anything unanswered stays as it was |
| Measures text contrast on the rendered slides; flags color-only meaning, sight-only wording, bare links, animated GIFs, and videos | Skips any finding; carries visible fixes back to the source file if the deck is authored elsewhere |
| Transcribes pictures of text and code; proposes real tables with header rows; finds hidden cells | Skips a swap where the picture should stay, saying what its description should cover |
| Recommends which repeated figures to mark decorative, once per figure | Skips any recommendation |
| Carries out everything not skipped, and each correction as answered | Says "done" to accept the defaults for the rest |

**Editing the file directly.**

- **Header flags** set in the .pptx let the table style restyle the flagged cells: the banding can shift, or a dark fill can land under dark text. Set each flagged cell's current fill and text format explicitly, reading them from the table's own style, then render the slide and re-measure contrast. Replace a cell's old fill rather than adding a second one: a cell with two makes PowerPoint repair the deck.
- **A new equation** goes in with `live_equation.py`. One written by hand opened in PowerPoint and looked right, and then the deck couldn't be saved.
- **`file_check.py`** looks for both, and for other damage a render doesn't show.

**Evidence:** our practice; hidden cells, placeholder alt text, and restyled header cells found by inspecting files (our own decks, October and November 2026); the repaired deck and the one that couldn't be saved found by opening an assistant's copies in PowerPoint for Mac (December 2026). Which frame of a GIF or video the PDF shows hasn't been checked in an export.

## 3. Draft and review

**What and why.** Descriptions are written from the slides as students see them, **one build at a time**: across a build, each description says only what changed, so they are written as a sequence. How much to say follows the lesson: a chart type seen for the first time needs its axes explained, the tenth needs a sentence. The rules are in [figures](figures.md) and [equations](equations.md); the house style is applied as each description is written.

The review covers **every** alt text in the deck, including descriptions carried over from an earlier deck: one that was right in one lecture can be wrong in the next.

**Equations made with PowerPoint's equation tool get no alt text** ([E4](equations.md#e4)); the PDF carries PowerPoint's own reading, checked at [Ship](#ship). Figures that contain equations are still described.

**By hand in PowerPoint.**

1. Work through each build in order in Normal view.
2. Select the figure (the group, for a grouped figure) and write the description in the **Alt Text** pane.
3. Read a build's descriptions in order: does each say what changed, and would a listener know what is being pointed at?
4. Where an arrow joins two callouts in an argument, you may give it a short phrase of narration leading into the next item. Where an arrow or a circle ties a symbol to its explanation, write the symbol's meaning as a lead-in ("v sub i means"), not a description of the arrow ([F16](figures.md#f16)).

**With the scripts.** `alt_audit.py` shows what still has no real description, the shapes hidden inside a group kept for a build included, and prints each lead-in with the words that follow it ("x sub i means / Mean of x"), so two swapped ones show. `picture_sheet.py` shows every picture as it looks on its slide and on its own, beside its description, on one page: the quickest way to check that each description fits its picture. Drafting is not scripted: it means looking at the figure.

**With an AI assistant.**

| Assistant | Instructor |
|---|---|
| Drafts descriptions from the rendered slides and each picture's own image (`picture_sheet.py`), one build at a time, house style applied, and writes them into the alt-text fields | Reviews each description in place or in the picture sheet: edits it, or leaves it to approve |
| Lists every alt text in the speaker notes, including descriptions carried over | Says what a figure is for where a draft misses it |
| Marks any draft that reveals a conclusion the slide sets up for students to reach (REVEALS) | Keeps, rewrites, or cuts it |
| Flags arrows that join callouts in an argument and proposes a short narration (default: none) | Keeps, rewrites, or cuts it |

**Evidence:** our practice. The share of drafts kept unchanged rose as the conventions were written down, from a sixth in the first full deck to most of them in the next.

## 4. Reading order and decorative

**What and why.** A screen reader reads a slide's objects in its reading order, which may differ from the layout. Reading order goes last because structural changes undo it. The rules we follow:

1. Title first.
2. Within a box or column, top to bottom: a header before its body.
3. The order the lecture tells it, over the layout: the setup before the figure; a question before the table that answers it; a table's note after the table.
4. A legend straight after its figure's title.
5. A narrated arrow between the two items it joins.
6. Rows of similar panels left to right.

Repeated **text** is marked decorative here: a callout or a bullet unchanged from the previous slide, unless something new on the slide needs it (a question its answers belong to, or a sentence that introduces a symbol or abbreviation the new content uses). A title stays readable, repeated or not, since it is the slide's heading in the PDF ([F10](figures.md#f10)).

**Two things to watch.** In PowerPoint, reading order is stacking order: moving an object earlier in the reading order moves it further back, and can hide text behind a background shape. Placing each decorative background just before the text it sits behind avoids this, and `title_first.py` puts titles first while cropping a picture's strip hidden behind the title bar, so the title stays visible. And on a title slide, the line that looks like the title (the week's topic) may sit in a body placeholder that is read before the real title; exports from Keynote do this every time, and the slide looks right on screen.

**By hand in PowerPoint.**

1. In the **Reading Order Pane**, drag objects into order, or use Move Up and Move Down.
2. Mark repeated text and pure decoration decorative: Accessibility › **Mark as Decorative** (Review › Check Accessibility opens the Accessibility tab), or the checkbox in the Alt Text pane.
3. Check each reordered slide for text that has slipped behind a shape.

**With the scripts.** `decorate.py` marks shapes decorative without clearing their alt text, as PowerPoint's checkbox does, and `decorate.py sweep` marks the pieces of every described group. `order.py check` lists slides where the title isn't read first, side-by-side panels are read right before left, or a text box is read before one above it; `order.py snapshot` and `diff` record the order before the pass and show what changed, and `order.py covered` lists text that the change left behind a picture or a filled shape.

**With an AI assistant.**

| Assistant | Instructor |
|---|---|
| Checks title first and rows left to right; proposes decorative flags for repeated text | Checks the order the lecture tells it, slide by slide, and adjusts |
| Checks for text pushed behind shapes after reordering | — |

**Evidence:** our practice (the reading-order rules came from our own reordering of one deck, then confirmed; the title slide from our own exported decks); repeated titles found by inspecting files (exported PDFs, December 2026).

## Single-stage review

All four stages are done in one pass, and the instructor reviews once. Whoever does the pass, usually an AI assistant, makes every change they are reasonably confident about, visible or not, and asks only where they need direction. Every change can be undone: the untouched copy is kept, and the instructor can skip any change already made. [Working on a deck](../ai-assistant/deck-workflow.md) has the steps, from the pass to the finished PDF. By hand, it is the four stages worked through in one sitting.

**Decks made by students** go through this process only to make them accessible, so changes are minimal:

- **No proofreading; the students' wording is kept.** A numerical typo is proposed as an OPEN item; other factual issues are left alone.
- **Contrast fixes are made, not asked about,** as DONE items listed on the first slide's notes.
- **The students' speaker notes are cleared** from the working copy; the untouched copy keeps them.
- **A slide with no title is left untitled.** Check Accessibility lists it, and a Word companion gives it a numbered heading.

**Evidence:** our practice.

## Ship

**What and why.** The posted files are checked as students will receive them: the accessible PDF and, if the course posts one, the Word companion. Just before you post them, go through the [final checklist](wcag-coverage.md#final-checklist).

**By hand.**

1. **Set the document title and language.** The title is under File › Info › Properties (Windows) or File › Properties › Summary (Mac); without it, screen readers announce the file name. Set the language with every slide's text selected: Review › Language.
2. **Run Check Accessibility** last before exporting (Review › Check Accessibility, or Tools › Check Accessibility in the Mac menu bar; turn off "Show only issues on current slide"). It checks that alt text exists, not that it is any good. A contrast flag on text a contrast checker passes can mean text spilling past its colored box (widen the box; for an equation whose box sizes itself to the text, raise the side margins instead, under Format Shape › Text Box) or a line or shape drawn across the text (move it clear, or keep it if it is part of the design). It also flags some deliberate choices, such as a title kept across a run of slides, a group kept for an animation, listed as missing alt text (step 7 says why it has none), a text box filled with a picture or texture, listed the same way, and a vector or matrix with no header row. Look at each object before accepting its offer to mark it decorative: on a text box, that hides the words. A reading-order warning can be deliberate too: keep the order if it follows the lesson and the PDF reads it that way. Treat it as a quick check, not a sign-off. If someone else is fixing the deck, tell them the slide and the object behind each flag (click the flag to select it), not only how many there are: a count leaves them guessing.
3. **Export the PDF from PowerPoint** with the accessibility option: on Windows, File › Save As › PDF › Options › **Document structure tags for accessibility**; on Mac, File › Save As › PDF › **Best for electronic distribution and accessibility**. On a Mac this uploads the deck to a Microsoft service; check that your institution allows it.
4. **Check the PDF:** page through it first, since the export can replace a font with a wider one, and text that fits its box in PowerPoint is then clipped (leave some room in colored boxes); then check that it is tagged, language set, title shown, alt text on every figure, header cells on tables, a heading for each slide (Acrobat's accessibility checker covers these). List each equation's reading and fix any bad one in the equation itself ([E5](equations.md#e5)).
5. **Remove " (Grouped Object)"** from the PDF's alt text. PowerPoint appends it to every grouped figure's description on each export, and the shape's type (" (Shape)", " (Rectangle)", " (Oval)", " (Straight Connector)") to some described shapes. In Acrobat Pro, edit the figure's alternate text in the tags.
6. **Never run Acrobat's Autotag on a PowerPoint export:** it discards PowerPoint's tags, including every equation's reading ([E6](equations.md#e6)).
7. **If the .pptx itself is shared:** keep the teaching copy, with its animations, and make a separate copy to post. In it, remove animations, comments, and speaker notes not meant for students, replace animated GIFs and stored videos with still pictures, and give objects short meaningful names, since screen readers read both. Check for hidden slides (a slide's number is crossed out in the thumbnails): they are left out of the PDF but stay in the PowerPoint file, where a student can open them, so decide whether each stays or goes (an answer key goes). Look too for what else the class didn't see: an object turned off in the Selection Pane, which a student can turn on; one that a build took away, which stays on the slide once builds are gone; and the data behind a chart, which a student can open. `post_copy.py` does all of this except the notes, the GIFs, the videos and what the class didn't see, which it lists, and the hidden slides, which it lists and keeps or removes as you choose. With the animations gone, ungroup any callout box kept grouped for its build ([stage 1](#1-structure)) and check the reading order again: PowerPoint's Check Accessibility lists a group with no description as missing alt text. Don't give a group of text boxes a description instead; in the PDF, it would hide the text behind the description.

**With the scripts.** `pdf_audit.py` lists the PDF's tags: language, headings, figures, and their alt text; `--check` flags what is mechanically wrong, an export with no tags in it included (with `--expect-formulas`, a lost equation), and says what it doesn't check, and `--formulas` lists each equation's reading in full. `pdf_alt.py strip` removes " (Grouped Object)" and the other shape types PowerPoint adds. `check_deck.py` runs all the checks on the deck once more, and `companion_check.py` looks over a finished Word companion. `compare_deck_text.py` lists words that differ between two copies of the deck, or between the deck and its Word companion.

**With an AI assistant.**

| Assistant | Instructor |
|---|---|
| Clears review notes and the labels it wrote into object names; sets the document title; lists differences from the untouched copy; builds the Word companion and its review list with the finished deck, if the course has one | Settles any differences; reviews the companion; runs Check Accessibility, says what it lists, naming the slide and object for each flag, and exports the PDF |
| Pages through the PDF for clipped text; checks its tags and alt text; removes " (Grouped Object)"; lists each equation's reading | Fixes anything flagged in the deck, including bad readings, and exports again before posting |
| Updates the companion if the deck changed after it was built; says what it didn't check | Goes through the [final checklist](wcag-coverage.md#final-checklist); posts the files |

**Evidence:** our practice; " (Grouped Object)" and equation readings found by inspecting files (every export, October and November 2026); text clipped in a PowerPoint for Mac export but not in the deck found by inspecting files (December 2026); a group of text boxes with no description listed as missing alt text by Check Accessibility, while the PDF tags its text as text, found by inspecting files (December 2026); object names read aloud found in testing ([NVDA with PowerPoint](../observations/README.md#nvda-with-powerpoint), October 2026).

## The Word companion

For a course that posts one, the companion is built from the finished deck, once the review is done: a text-only Word document designed for listening, with each figure as its description and equations as live Word equations. See [the Word companion](word-companion.md).

## After posting

- **A fix goes into every output:** the deck, a fresh PDF, and the Word companion if there is one.
- **And back into the source,** if the deck was authored in Keynote, Google Slides, or Canva. Wording and descriptions can usually be carried back by hand; groups, reading order, and decorative flags generally can't.
- **Keep the posted copies,** to compare later fixes against what students received.
