# Readings

This chapter walks through the [pipeline](pipeline.md) for PDFs of assigned readings: journal articles, book chapters, saved web articles and scans. A reading is someone else's document. The goal is access to it, not improving it, so changes are kept to a minimum: keep what the publisher built, and add what is missing.

**How it works.** A screen reader reads a PDF through its tags, the hidden labels for headings, paragraphs, lists, tables and figures. We *repair* an article or chapter: its pages stay as they are, and its tags are corrected, or added if it has none. We *replace* a saved web article or a scan: its text goes into a new document, which becomes a new PDF. On either route, the figures get descriptions and the copy is checked against the original. Either can also give you a Word version.

**Adobe Acrobat Pro** is needed to repair a PDF that has no tags. Its Autotag feature drafts them. Don't run it on a PDF that already has good tags, since it can make the document less accessible.

**Status:** draft. The two routes below have been tried on 36 readings, including web articles and two scans, and the script for scans on nine more. The scripts are experimental. For a PDF of slides, see [its own chapter](slide-pdf.md). Nothing here has yet been heard with a screen reader.

---

## Before you start

- **Check with your library before posting a reading.** Whether you may post a copy of an article or chapter at all, and whether you may post a copy you have changed, depends on the library's license with the publisher and on copyright law, including its provisions for accessibility. Your library (often through its course reserves or copyright staff) can tell you what is allowed. The library may also be able to link the course to its licensed copy instead of a posted file, obtain an accessible version from the publisher, or work with your institution's disability services office, which can often request accessible files for a student. This chapter covers how to make a reading accessible, not whether a remediated copy can be posted; that question is for your library.
- **Look for a better version first.** Many journals publish an HTML version of each article, which often has real tables and sometimes figure descriptions, and some publishers supply accessible files on request. If there is one, it may be worth linking beside the PDF. For a web article, the page itself may do. An open textbook may publish its source files, with a license that allows an adapted copy.
- **If you save a web page as a PDF yourself,** use Chrome's own Save as PDF, not Safari or the Mac's print dialog. Chrome adds tags for headings, lists, links, and any descriptions the page has. Five web pages we saved from Safari had no tags at all. Either way, the menus and ads are still there, so an article may still need to be [replaced](#replace-the-pdf).
- **Keep the original, untouched,** exactly as downloaded. Every later step writes a new copy. If Acrobat's Autotag has already been run on a file whose publisher had tagged it, go back to the download.

---

## 1. Choose a route

The kind of file, and the tags it already has, decide the route:

- **Repair the PDF.** Keep the publisher's pages, and correct or add tags under them. A file with no tags needs Acrobat Pro.
- **Replace the PDF.** Put the text into a new document with real headings, and export a new PDF from it.

| What you have | How to tell | Route |
|---|---|---|
| An article or chapter its publisher tagged | Acrobat Pro's tags panel shows headings and paragraphs, not a handful of tags | [Repair](#repair-the-pdf), keeping the tags |
| An article or chapter with no tags, or almost none | The tags panel is empty | [Repair](#repair-the-pdf), after Autotag |
| A web article saved as a PDF | Menus, ads and comments around the text; long pages | [Replace](#replace-the-pdf) |
| A scan | You can't select the text; or you can, and it has odd mistakes in it | [Replace](#replace-the-pdf) |

A PDF reporting itself as tagged proves nothing either way; look at the tags themselves.

**A reading with equations or code** is easier to repair than to replace. In a repaired PDF, tag each equation as a formula and [write its reading](equations.md#e7). The scripts for a replacement don't handle equations or code, so with more than a few of either, look for the source files or an HTML version first.

**With the scripts.** `tools/pdf_audit.py --route` proposes a route for each file in a folder and says why. It also lists sideways pages and the captions it found ("Table 3"), since tables and figures are most of the work. Look at each file as well: it judges by how the file was made, and a picture with no caption isn't counted.

```
python3 pdf_audit.py --route readings/*.pdf
```

**Evidence:** our practice. The script's proposal matches our own choice on 30 files, but its rules were written with those files in view, so expect it to be wrong on some others.

---

## 2. Repair or replace the PDF

Do one of these, whichever [step 1](#1-choose-a-route) points to. The figures' descriptions go in before you make the finished file, so each route sends you to [step 3](#3-describe-the-figures) partway and back.

### Repair the PDF

#### Get the tags

**If the publisher tagged it, keep the tags.** Don't run Acrobat's Autotag. On one well-tagged article, with headings, about 570 paragraphs and 9 tables with 102 header cells, Autotag made it worse: it renumbered the headings so that sections and subsections dropped two levels, tagged the author's name as a heading, and tagged the title twice.

**If it has no tags, or almost none, run Autotag once,** in Acrobat Pro, on the file as downloaded. Save the result as a new copy. A file can call itself tagged and hold only one or two; treat that as none.

**Without Acrobat Pro,** [replace the PDF](#replace-the-pdf) instead, which keeps the text but not the publisher's layout, or ask your library or disability services office for a tagged copy.

**Then compare the words with the original's.** Autotag can damage the text stored under a page that still looks right. In one chapter it broke the letters printed as one, so "define" became "defne" in the file, and a screen reader would say so. `tools/compare_reading_text.py original.pdf tagged.pdf` lists the words that differ. The script that corrects the tags mends this kind of damage. It checks only that each page has the same letters, numbers, and minus signs, in any order, so compare the words of the finished copy too ([step 5](#5-check-and-review)).

**With an AI assistant.** It checks each file first, and asks you for Autotag only for the ones that need it: once, with the whole list, since only you can run Acrobat. It waits for the tagged copies before it makes anything from those files. If you don't have Acrobat Pro, tell it: it asks before it rebuilds a reading, and keeps the look as close to the original's as it can.

#### Correct the tags

On 13 articles and chapters, Autotag was good at text and poor at tables printed sideways. Its reading order was right on every page we checked. What to look for, most common first:

- **Headings a level off:** the title at level 2, sections under one another, or an author's name as a heading. There should be one level 1, the title, and no level skipped. If a chapter has a publisher's cover page with the whole book's title, the chapter's own title is the level 1, and the cover's headings become plain text. A figure's title tagged as a heading becomes a caption.
- **Running heads and page numbers.** They should be skipped, not read in the middle of a sentence. They needed marking in all but one.
- **The title and language.** The language should be a code, such as `en`; publishers sometimes write the word English instead.
- **Tables.** Each row should have the same number of cells, and the first row, or the row names, should be headers. All 14 upright tables came through correctly. All 4 sideways ones were scrambled or missed.
- **Tables that aren't tables,** such as a set of quoted posts.
- **Boxes and charts that interrupt.** On the page, a reader can step around them. In the tags, you can move a box to the end of its section, or a chart to just after the paragraph that introduces it. The page stays the same. Say so on the review sheet.
- **Logos and icons,** which carry nothing a reader needs: skip them. Look at each one first. A small picture can matter, such as an emoticon in a title that the article cites.

**By hand.** In Acrobat Pro's tags panel, change a tag's type in its properties, and change a running head or logo to an artifact (or use the reading-order tool's background setting). For a table, use the table editor. Set the title and language in the document's properties. Rebuilding a scrambled table by hand is slow; for a reading with several, ask your disability services office first.

**With the scripts.** `tools/fix_tags.py draft` writes a list of proposed fixes and a list of what to check. Correct the list beside the pages. It asks for a description of each figure, so [write those](#3-describe-the-figures) next, then come back and make the fixes:

```
python3 fix_tags.py draft reading.pdf -o fixes.json
python3 fix_tags.py fix reading.pdf fixes.json --original downloaded.pdf -o reading_fixed.pdf
python3 pdf_audit.py --check reading_fixed.pdf
python3 compare_reading_text.py downloaded.pdf reading_fixed.pdf
```

It stops if anything is left to check, if a fix fits the wrong number of tags, or if any text is in no tag or in two, and it checks that every page looks the same and has the original's letters, numbers and minus signs. The list to check says which running heads it will skip, and the script ends by listing all the text it skipped, by page. Read both for anything that belongs to the reading: a sentence skipped by mistake is still printed on the page, so the other checks don't find it. If the publisher tagged the file, give the same file twice. It can't tell a logo from a picture that matters, or an author from a section, so the check in between is yours, or your assistant's.

Don't run Autotag again on the corrected file.

**Evidence:** our practice. Autotag's effects, the damaged letters included, were found by inspecting files ([test results](../observations/README.md#found-by-inspecting-files)).

### Replace the PDF

The text goes into a new document, with real headings, lists and tables. You get an accessible PDF for students and the file it was made from, usually a Word file. Keep that file: to change something later, you or an assistant can edit it and make the PDF again, instead of starting over. Some students may also have an accommodation that calls for a Word version.

**What goes in it:**

- **At the top,** the title as the one top heading, then the authors, their affiliations and the source, as printed.
- **Every word of the article,** in the order it is read, mistakes included. Leave out menus, ads, related stories, comments, and the running heads at the top or foot of each page.
- **Where each printed page starts,** for a reading that students will cite by page. In the Word version, put the words "Page 15" there, since a screen reader doesn't announce a new page in Word. If a printed page takes more than one page of the new PDF, put them in the PDF too, since the PDF's own page numbers no longer match.
- **Figures and tables between paragraphs.** If one splits a sentence on the printed page, move it to the end of the paragraph, within the same printed page.
- **Lists as printed.** A lettered list stays lettered, since the text may refer to "(b)".
- **Tables with a header row.** Where one row names a category for the rows under it, put the category in each of those rows ("Social media: blogs"), since a listener meets the rows one at a time. Size the table to its contents.

**Choose how it should look.** Accessible doesn't have to mean plain. Let the original decide:

- **If it is mostly text,** as most articles are, a plain layout is fine. It is what the scripts make.
- **If its design is part of it,** as in a case study or a brochure, keep the main parts, such as a title over a photo, shaded boxes, or figures set side by side. Use real headings and lists under the design, mark what is there only for looks as decorative, and check the contrast of any text over a photo or a color, which should be at least 4.5:1. An assistant can build this as a web page (HTML) and make a tagged PDF from it. A Word version, if a student needs one, can stay plain.

**Before you make the new PDF,** [describe the figures](#3-describe-the-figures), then come back: the descriptions go into the new document, and the script stops at a picture without one.

**By hand.** Copy the text into Word, use its heading, list and table styles, and add descriptions with Alt Text. Export it as a PDF with the option for electronic distribution and accessibility.

**With the scripts.** The text goes into a transcript, a plain text file in a small part of Markdown, which `tools/build_transcript.py` turns into both files. Two scripts draft it:

- **A web article:** `tools/draft_transcript.py` copies the article out by its fonts, once you say which font is the text and which the headings. It also prints tables that have lines around their cells, ready to paste in.
- **A scan:** `tools/read_scan.py` reads each page twice and lists the doubtful words, each beside a picture of it, words that only one reading has, and punctuation that can't be right. A third reading looks for lines that both of the others skipped. It turns sideways pages upright, straightens tilted ones, lists words that read differently before that, and leaves out the marks that a dark gutter makes beside the text. One that may be a word or a number is on the list to check. It also names lines that may be in the wrong order. Where a shadow or a pen's underline touches the words, check those lines against the page. If each sheet holds two book pages, add `--split`.

**Then compare.** `tools/compare_reading_text.py` lists every word that is in the original and not the copy, or the other way around. Go through the list: a menu left out on purpose, or a line lost by accident.

**Scans need the closest check.** Text recognition is good at paragraphs and poor at numbers, signs and tables. A 125 read as 175 looks as right as any other number. So check numbers against the page, above all in a reading about measurements or statistics. In our test on 26 pages, the script's list held 22 of the 25 words that were wrong; the other 3 had to be found by reading. Whole lines can be skipped too, even on a clean page, so check that the draft has every line of each page, the last ones included.

**Then read the copy through for sense.** Stop at anything that looks like an error, even where every reading agreed, and check it against the page. If the page has it, the error is the author's or publisher's: leave it, and list it on the review sheet. If the page doesn't, the scan was misread: fix it. If the page can't settle it, ask the instructor. `tools/read_scan.py --show` finds each phrase on the scan and makes a picture of it as printed. If it says that a match is only a possible one, compare the words it gives with yours, and look at the whole page before you change anything.

**Evidence:** our practice, on 14 web articles and one scanned chapter. The scan script has also been run on nine older scans, most of them sideways, with two book pages on a sheet. Keeping the original's design has been tried once. Tables and figures in a scan aren't handled: the script reads a table's words without its rows, and a chart's labels as loose letters, so check both against the page.

---

## 3. Describe the figures

Journal figures are dense and small on the page. Look at each one at full resolution: zoom well in, or extract the embedded images (Acrobat can export them, and so can command-line tools such as `pdfimages`). Then read what the paper itself says about the figure, in its caption and in the text, because the text usually already states the main finding.

The conventions in [figures](figures.md) apply, house style included. What is different for readings:

- **Add what the prose leaves out.** The paper already says what each figure shows ("Figure 1 shows…"), so the description gives what a reader of the text alone would miss: the layout, the actual values, the panels the text skips.
- **For a chart, an overview first, then the data.** Describe panels separately, unless together they show a progression.
- **Describe paired figures in parallel.** Where two figures share a layout (the same chart for two countries, say), describe them in the same order, the second referring back to the first, as for a series of figures in a lecture ([F8](figures.md#f8)).
- **Describe the figure, not the method.** A reading may use methods students haven't met yet. Teaching the method is the lecture's job; the description says what the figure shows.

Where a figure lists items (the words in a word-frequency chart, say) and the text discusses only some of them, the description lists all of them: a sighted reader can see the rest.

**Add each description to the file:**

- **In a repaired PDF,** to the figure's tag: in Acrobat, in the tag's properties, or with an `"alt"` line in the list of fixes. If descriptions and the language are all that is missing, `tools/pdf_alt.py write` adds those and changes nothing else.
- **In a replacement,** to the picture in the new document: in Word, with Alt Text, or in the transcript, on the picture's own line.

**Evidence:** our practice.

---

## 4. Make a Word version, if a student needs one

Some students may have an accommodation that calls for a Word version.

- **If you replaced the PDF,** you already have one: the Word file it was made from. If you made the PDF another way, to keep the original's design, make one from the transcript with `build_transcript.py --word-only`.
- **If you repaired it,** `tools/tagged_to_transcript.py` reads the finished tags back out as a transcript, a plain text file, and `build_transcript.py --word-only` makes the Word file. Do this once the descriptions are in. The first script lists any text it left out, such as the words printed in a figure. Read that list, and compare the Word file's words with the original's as well.

---

## 5. Check and review

**What and why.** A review of slides asks what should change. A review of a reading asks something else: can I trust this copy? The text is someone else's, so nobody needs to approve it line by line. What the instructor needs to know is whether it is all there, and what in it didn't come from the author.

**Before the review:**

- **Compare the words with the original's,** on either route and for each file students get, the Word one included ([compare](#replace-the-pdf)). In a scan, check the numbers against the page.
- **Run the checks** on the finished PDF: `tools/pdf_audit.py --check`, or Acrobat's accessibility check. The script's notes point to what often goes wrong in a reading: few headings in a long file, uneven tables, a caption with no table or figure tagged beside it, sideways text, hidden hyphens.
- **Look at every page** beside the original.
- **Then go through it once without the pages,** in the order of its tags. Read at least the sentences on each side of every figure, table, and box. Look for words that now point at the wrong thing ("those surveyed", after a chart from another survey), and for a box or long quotation with no clear end. `tools/fix_tags.py list reading.pdf --full` prints the tags in order, with their words.

**The review sheet.** When someone else does the work, an AI assistant included, a short sheet goes with each reading:

1. **Whether anything needs an answer,** and which files are the original and the copy for students.
2. **What was done,** in a sentence or two, with what was left out.
3. **Whether the text is complete,** and how we know. Anything that couldn't be read or found is an item that needs an answer: a doubtful number in a scan, a photo missing from the saved page.
4. **What was added or changed** that students will read, each description beside its picture. This includes a rebuilt table, to check against the page.
5. **Possible errors, left as printed.** The instructor may want to mention one in class, but the copy keeps it, unless they ask for a correction.
6. **Space for replies:** an item's number and what to change. With no reply, everything stays as it is, except an item that needs an answer: the reading waits for that one.
7. **Structure,** last: headings, lists, page numbers, and how many pictures kept descriptions from the original.

**Write each addition or change so that it can't be mistaken for the original:** start with what was done, in the past tense (Added, Placed, Moved, Changed, Restored, Left out), then say what the original has. "The full citation, under the title" could be either.

> 2\. Placed the link to the report on the word "release", in the second paragraph. The original has this link, but that word is cut off at the edge of the saved page.

**When the same kind of thing was added or changed several times,** say so in one line. If there is nothing to check in each, that line is an item by itself: "Added header rows to 4 tables." If each has words or numbers to check, as alt text, equation readings, and rebuilt tables do, the line goes above them, without a number of its own:

> Added alt text to the 6 figures, since the saved PDF has none (items 1 to 6).
>
> 1\. Alt text for the normal distribution: "Line graph of the normal distribution, with mean 0 and standard deviation 1…"

If the original already describes a picture well, keep that description. If it is only a file name or "Image", replace it. If it is wrong, replace it and give both on the sheet.

**The message that comes with it** says what each file is for, how the copy looks and that this can change, that the sheet is a summary, and how to reply. For example:

> Here is the accessible PDF for students, with the Word file it was made from, in case you want to change something later. They're ready to use. I kept the layout plain, since the reading is mostly text; I can bring back some of the original's look if you'd like. The review sheet is a summary of what I did, including one correction on page 18. If you'd like anything changed, send back the review sheet (Reyes_2020_review-sheet.docx) or just tell me here.

If an item needs an answer, say that first instead:

> Please hold these files until you confirm one number: on page 4, the scan is too faint to tell 125 from 175 (item 1 on the review sheet). Reply on the sheet or here. The rest of the sheet is a summary of what I did.

**After the replies,** bring the sheet up to date and hand it back with the files. It is the record of what was done, so a reading needs no other summary. If the PDF was made again, hand back the file it was made from as well, with its pictures. If that is a web page, put them in one folder, with a note on how to make the PDF from it.

**If the instructor asks for a correction** to the author's words, make it in every copy, and keep the original words on the review sheet.

**With the scripts.** `tools/review_sheet.py` writes the sheet from a list and matches each reply to its item, including one typed beside an item or added as a Word comment. Keep the sheet as you sent it: the script compares the two.

**With an AI assistant.** Give it the reading and ask it to follow this chapter. It works in a copy, never in the original, and hands back the copy with a review sheet. Unlike a [deck's review](../ai-assistant/review-loop.md), the replies are in your own words, with no OK or SKIP.

**Evidence:** our practice; the sheet's form comes from one instructor's review of its first two samples.

---

## Untested or open

- **Not heard with a screen reader.** The checks are structural.
- **Text in another language.** Passages in another language, such as names in Cyrillic in a table, carry no language marking, so an English voice mispronounces them. Marking them is structure editing; whether it is worth doing is open (WCAG 3.1.2, Language of parts; see [WCAG coverage](wcag-coverage.md)).
- **The publisher's HTML.** Whether it is a better route than a remediated PDF is untested.
- **Equations in readings.** The advice above comes from three textbook chapters, whose public source files let us remake them with tagged equations. The scripts for replacing a reading weren't used, and nothing was heard with a screen reader. Tagging the equations in a publisher's PDF, and equations saved as images, are untested.
- **Tables and figures in a scan,** and scans in two columns.
- **Notes in a repaired PDF** are read where Autotag put them, usually at the foot of the page, not where they are cited.
