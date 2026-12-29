# A PDF of slides, with no source file

*Experimental.* This chapter is for a lecture's slides when only a PDF exists. A screen reader follows a PDF's tags, its hidden labels for headings, text, tables, and figures. The pages stay as they are, and the tags are corrected as needed. We have worked mostly with PDFs exported from PowerPoint, which come with tags. For a PDF with none, such as one made with Beamer, there is a route we have tried on one deck.

**Look for the deck first.** Ask whoever made the slides for the PowerPoint, Keynote or Google Slides file, and follow [slides](slides.md) instead. A deck is easier to fix, and some problems can only be fixed there:

| The tags can fix | Only the deck can fix |
|---|---|
| Descriptions, and decoration to skip | Text with too little contrast |
| Headings, reading order, title and language | Text clipped or spilling out of its box |
| Tables, including ones drawn with text boxes | Meaning shown by color alone |
| A reading for an equation that has none | Typos, and pictures of text |

If you find problems that can only be fixed in the deck, don't try to fix them by changing how the PDF looks. List them by slide, and send the list to whoever has the deck, if anyone does.

**Don't try to repair a PDF exported from Keynote.** Keynote tags shapes, pictures, and text boxes as separate figures, and most lines of text as top-level headings, so there is little worth keeping. Ask for the Keynote file, and [export it to PowerPoint](keynote-google-slides.md). If you can't get it, make a Word version from [what goes in the Word companion](word-companion.md#what-goes-in-the-word-companion).

We haven't tried PDFs from Google Slides or Canva.

## Ways to do this

- **By hand,** in Acrobat Pro's tags panel and reading-order tool. This is slow beyond a few slides.
- **With an [AI assistant](../ai-assistant/README.md),** which can run our scripts, draft the descriptions, and ask the instructor about anything uncertain. The instructor reviews its work and runs anything that needs Acrobat.
- **With the scripts yourself.** See [using the scripts](#using-the-scripts), below.

## The steps

1. **Keep the original, untouched,** and work on a copy.
2. **Check for tags.** In Acrobat Pro, open the tags panel: View › Show/Hide › Side panels › **Accessibility tags**. (On Windows, View is in the menu at the top left.)
   - **If there is one tag for each slide, named `<Sect>` or `<Slide>`:** the PDF came from PowerPoint with its tags. Keep them, and don't run Autotag, Acrobat's tool for adding tags automatically (*Automatically tag PDF*). It discards every equation's reading ([E6](equations.md#e6)). If only some pages have one, keep those tags too, and tag the other pages by hand.
   - **If there are no tags, or only one or two:** run Autotag once, then correct its work in step 3. We do this for [worksheets](rmarkdown.md#4-remediate-the-knitted-pdf) and [articles](readings.md#get-the-tags), and have tried it on one Beamer deck. [What Autotag gets wrong](#what-autotag-gets-wrong) says what to look for. If you have the source of [Beamer](beamer.md) slides, finish editing them first: compiling again makes a new PDF without your fixes.
3. **Go through the slides one at a time,** with the page in view:
   - **Figures:** describe each one, or mark it decorative ([figures](figures.md)). A drawing made of several shapes is tagged as several figures: put one description on the first, and skip the rest.
   - **Headings:** every slide needs one. On a slide with no title, make its main line the heading, if one fits.
   - **Tables:** text boxes lined up as a table are read as loose lines. Tag them as a table, with its headers.
   - **Equations:** PowerPoint leaves a one-symbol equation such as ± with no reading. Write one ([E8](equations.md#e8)), and check the others against the page.
   - **Reading order:** move whatever is read out of place. The title should come first.
4. **Set the document title and language.**
5. **Check the copy.**
   - Compare it with the original. Every page should look the same.
   - In Acrobat Pro, choose All tools › Prepare for accessibility › **Check for accessibility**. Don't choose *Automatically tag PDF* in the same menu, which would replace your corrections.
   - Read through the tags in order, beside the pages. Only this finds a sentence that was skipped by mistake.
6. **Keep a list** of what you changed, what couldn't be fixed without the deck, and what you didn't check. If someone else will post or use the file, give them the list too.

**Will it meet WCAG?** Correct tags cover much of what WCAG asks of a PDF, but not low contrast, meaning shown by color alone, or most pictures of text. If your slides have those problems, the repaired PDF will still fall short.

### What Autotag gets wrong

On a 39-slide Beamer deck, Autotag tagged most of the text and lists correctly. It needed these corrections:

- **Slide titles were missing.** It left 14 of 25 titles out of the tags and put one inside a figure. It takes a title repeated on several slides for a running head, which a screen reader skips. Check every slide for its title.
- **Equations had no readings.** It tagged four of the five equations on their own lines as figures, and one as a heading. Tag each as a formula, and [write its reading](equations.md#e7).
- **Figures had no descriptions.** Each diagram was one figure, so each needs one description.
- **Two lists of answer choices became tables.** Tag them as lists or paragraphs.
- **Text ran from one slide into the next.** One slide's question was tagged as part of the last answer on the slide before it.

## Using the scripts

**For an AI assistant.** First ask whether there is a deck. If not, ask which the instructor or student needs: the PDF itself repaired, or a Word version. A Word version doesn't make the PDF accessible. If the PDF has no tags, ask the instructor to run Autotag once and send you the result, since you can't run Acrobat. There are no speaker notes to review in, so put questions in the chat, with each new description beside its slide's number. Change only the tags, the title, and the language. If you can't see the pages, say so, and don't describe them.

**Before you start.** The scripts need poppler ([what the scripts need](../tools/README.md)). Run them from the `tools/` folder. The first command says what kind of PDF it is, the second drafts a list of fixes, and the third lists the equations' readings:

```
python3 pdf_audit.py --route lecture.pdf
python3 fix_tags.py draft lecture.pdf -o fixes.json
python3 pdf_audit.py --formulas lecture.pdf
```

`fixes.json` has two parts. **`to_check`** has a line for each figure, equation or slide that needs something, and says where on the page each figure is. Delete a line once you've dealt with it. **`fixes`** is where you deal with it. For a figure, fill in the empty description. To skip it instead, replace `"alt"` with `"artifact"`:

```
{"is": "Figure", "page": 10, "nth": 2, "artifact": true},
{"is": "Figure", "page": 10, "nth": 1, "alt": "A histogram of flipper length ..."}
```

Each page's figures are listed last to first, so that skipping one doesn't change the numbers of the rest. Keep them in that order.

**After Autotag,** the draft treats the file as a reading, not slides:

- It lists repeated slide titles as running heads to skip. Give each one a heading tag instead, with a `"loose"` fix.
- It doesn't list slides with no heading, or equations with no reading.
- It proposes skipping pictures on the first two pages as logos.
- `fix` lists any characters that Autotag had to guess, since some PDFs don't record which character a bullet is. Check them on the page.

**A table made of text boxes** isn't drafted. Add a fix that names its first and last boxes by their words, and gives the lines between its columns and its rows:

```
{"is": "Textbox", "page": 2, "matches": "Text", "to": {"is": "Textbox", "page": 2, "matches": "\\(5%\\)"},
 "table": {"cols": [1500, 1735], "rows": [540, 640, 750, 860], "header_rows": 1, "header_cols": 1,
           "spans": [[1, 2, 1, 2]]}}
```

`fix_tags.py marks lecture.pdf 2` prints where each piece of text on page 2 is, to choose the lines from. `spans` is for a cell that covers several: here, the header in row 1, column 2 covers two columns. The top of [`fix_tags.py`](../tools/fix_tags.py) lists the other kinds of fix, such as `"after"`, which moves something in the reading order.

Then make the fixes, and check:

```
python3 fix_tags.py fix lecture.pdf fixes.json --original lecture.pdf -o lecture_accessible.pdf
python3 pdf_audit.py --check lecture_accessible.pdf
python3 pdf_audit.py --formulas lecture_accessible.pdf
python3 fix_tags.py list lecture_accessible.pdf --full
```

For a PDF with PowerPoint's tags, give the same file twice, as shown. If you ran Autotag, give `--original` the PDF from before it. `fix` saves nothing while anything is left to check, or if a page would look different. It ends by listing the text a screen reader will now skip: read it, since a sentence there is lost to a listener. The last command prints every tag in order, with all its words, for step 5.

**Evidence:** our practice. The scripts were tried on three PDFs exported from PowerPoint for Mac (12 to 26 pages, December 2026). On one, all 14 slides were taken through every step, and the check then flagged nothing. The Autotag findings come from one Beamer deck of 39 slides. What we say about Keynote's tags comes from 22 lectures in one course. Assistants repaired two PDFs before these scripts existed ([what we found](../ai-assistant/prompt-test-log.md#the-deck-route-with-an-ai-assistant)); none has followed this page yet.

## Untested or open

- **Autotag on more than one deck of slides.** Our one trial was a Beamer deck with placeholder descriptions, not a finished repair.
- **Not heard with a screen reader.**
- **PDFs from PowerPoint for Windows,** whose tags may differ.
- **A Word version made from a slide PDF by script,** which is on the [roadmap](../ROADMAP.md).
