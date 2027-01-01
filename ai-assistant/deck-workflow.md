# Working on a deck: instructions for an AI assistant

**Read this page in full before you change or draft anything.** It outlines all work on a PowerPoint deck in order: what to do, and when. The guide's chapters hold the rules. If you haven't read the [instructions for an AI assistant](assistant-instructions.md), where you make your first reply and get the scripts, start there. The rules in [Always](assistant-instructions.md#1-always) hold at every step here.

**The copies of a deck.** Use one name for each:

| Name | What it is |
|---|---|
| untouched copy | The file as given; never changed |
| review copy | Your pass, with notes on every slide; the exact file you hand back is the *copy sent* |
| instructor's reviewed copy | The review copy as the instructor sent it back, with their replies. They keep it as the record of the review |
| finished teaching copy | Review notes cleared, builds, animated GIFs and videos kept; the PDF is exported from it, unless there is a copy for the PDF |
| copy for the PDF | Only if a still picture has to stand in for an animated GIF or video |
| copy to post | Only if the PowerPoint file itself is posted (`post_copy.py`) |

## 1. What to read first

Start with the course's files, or the template's defaults ([What to read](assistant-instructions.md#4-what-to-read)). Then:

| Read | When |
|---|---|
| [Slides](../guide/slides.md) (`slides`), [figures](../guide/figures.md) (`figures`), [the review loop](review-loop.md) | Before the pass |
| [Equations](../guide/equations.md) (`equations`) | Before the pass, if the slides have any math, including math typed as text or shown in a picture |
| The same chapter, E7 to E11 (`spoken-readings`) | Before you write an equation in words |
| [Keynote and Google Slides](../guide/keynote-google-slides.md) | Before the pass, for a deck made in either |
| [The Word companion](../guide/word-companion.md) | Before the pass if you know a student needs a text-only version; otherwise, once the instructor says so |
| [Ship](../guide/slides.md#ship) (`ship`) | Before you hand back the finished deck |

**If you can run code,** print the chapters that have a name in parentheses with `python3 read_guide.py slides`, one per command. It prints what you need and leaves out the rest, such as the steps by hand. If the output is cut off, read what is missing before you go on.

## 2. The pass

- **Each chapter's *With an AI assistant* section divides the work.** The *Assistant* column is yours; the *Instructor* column is theirs.
- **If you can work on the files,** make one pass through all four stages in a copy, check it against the untouched copy, and write your findings into the speaker notes ([section 3](#3-the-review-notes)). A deck made by students gets fewer changes ([single-stage review](../guide/slides.md#single-stage-review)). If you can only chat, use the [description prompt](prompts/draft-descriptions.md) and give the instructor checklists for the rest.
- **Follow the instructor's requests over the defaults** ([requests before the review](review-loop.md#requests-before-the-review)), and say when a request would leave something inaccessible.
- **Draft in the house style, or its defaults, from the start,** and in the course's teaching voice ([F19](../guide/figures.md#f19)).

**What you may change without asking.** Every change or question goes into the review notes as a DONE or an OPEN item.

- **DONE, when you're confident:**
  - clearly decorative objects ([F1](../guide/figures.md#f1)), and repeats from the slide just before ([F10](../guide/figures.md#f10)), but never a title, or anything the new content needs;
  - the meaning of an arrow, circle or box that ties things together or singles something out ([F16](../guide/figures.md#f16));
  - font changes, shown before → after;
  - repairs that keep the content and the slide's look: contrast, reading order, a one-symbol equation retyped as text, a decorative title made readable, a title made from the slide's one clear heading.
- **OPEN, with a default:** anything that needs a decision. A change to a number, the math, the wording or a drawn figure, and any new visible text, defaults to the original, typos included. So does a guess at which text on the slide is its title. The exception is a slide with no heading text: a short title just off the slide, which only a screen reader finds, is added if there is no reply ([Structure](../guide/slides.md#1-structure)).

**What a pass covers.** The chapters say how; check that you've done each:

- a description or a decorative flag for every picture and drawn figure, its labels included. Turning a picture into text or a table is an OPEN item if it changes how the slide teaches ([F12](../guide/figures.md#f12));
- contrast of at least 4.5:1 for all text, and nothing told by color alone;
- a real title on every slide, and one group for each figure's pieces;
- tables with header rows. Offer a table with no headers, whose rows are separate sets, as a list for the Word version, in an OPEN item;
- equations a screen reader can read. Rebuild typed, drawn or pictured ones with `live_equation.py`, never by writing the XML yourself, each as an OPEN item. Making it live is the default, since the math is the same; say what will look different, such as × in place of a typed *. For a deck exported from Keynote, judge no equation from a render until the instructor has saved the review copy once in PowerPoint, and read equations from the XML, which python-pptx skips ([E20](../guide/equations.md#e20));
- reading order. Moving an object earlier also moves it behind others: `order.py covered untouched.pptx review.pptx` lists text that is covered now and wasn't before. Uncover it, or restore that slide's order and make the order an OPEN item;
- text that fits its box. If a render shows it touching the edge, widen the box or make it an OPEN item, even if it fits in PowerPoint: the PDF can use a wider font;
- animated GIFs and videos ([Plan](../guide/slides.md#2-plan));
- symbols and abbreviations the slides never name ([section 3](#3-the-review-notes));
- possible errors: typos, and numbers that disagree, each an OPEN item;
- the document title and language.

**The scripts.** The slides chapter says which ones each stage uses. If you aren't sure how to use one, read the top of its file, since `--help` lists only the options; [the tools](../tools/README.md) say more. Make descriptions, decorative flags, groups, titles, names, colors, positions, reading order and approved wording changes with `apply_edits.py`, from a list, and try the list with `--dry-run` first; write a script of your own only for what it can't do. Keep the list and any other commands, in order, until the review starts, so the pass can be run again from the untouched copy, or on a fresh export once you've checked that the shape IDs are the same. After that, work from the instructor's copy.

**Pictures, before you write any description** (if you can run code):

1. Run `python3 picture_sheet.py deck.pptx`, and open both images for each picture you describe (the two paths in its row of `pictures.json`, if you can't see the page).
2. Use the image on its own to tell what the picture is, and the crop and the whole slide to see what students see and what it's for. If a view is missing or the two don't match, check the whole slide; if you still can't tell, make it an OPEN item.
3. Put the description, or the decorative flag, in the list for `apply_edits.py` under the row's slide number and shape ID, never by the order of pictures in the file.

Drawn figures and charts have no row: describe them from the rendered slide.

**The checks** (if you can run code). Run `python3 check_deck.py deck.pptx` on the untouched copy and again on the review copy. It runs several checks, and one that stops with an error doesn't stop the others: read what each one found. Fix each finding, or carry it into the review as an OPEN item with its slide and next step; summarize the clean checks once. Retype each lone symbol `equations.py` lists as plain text in the same color, with the plain Greek letter ([E15](../guide/equations.md#e15), [E16](../guide/equations.md#e16)), as a DONE item. Something you couldn't check (text over a picture, for example) is an OPEN item or a line in your hand-back, never a DONE note.

**Fixing contrast.** Raise it to 4.5:1, as a DONE item:

- Make the smallest change that passes and keeps the slide's look: under light text, darken the fill; under dark text, never darken it; on a plain light background, darken the text.
- If only a different color would pass, switch the text to black or white.
- Keep any meaning the color carries, and check every use of a shared color.
- Make a fix `contrast.py` can't confirm, or a large design change, an OPEN item.

## 3. The review notes

Write your findings into the speaker notes with `review_notes.py write` ([the review loop](review-loop.md); [the tool](../tools/README.md#review_notespy-the-review-loop-in-the-speaker-notes)), which keeps the instructor's own notes: each OPEN item with its default, and a `proposed` action (what OK does) wherever OK and no reply mean different things: a correction, or something added only to the Word version; each ALTTEXT item quoting the full description. The labels ([a], [b]) belong in object names and the notes, never at the start of a description. If you can't run code, write the blocks in the format the review loop shows.

**Three things to offer for the Word version only,** each as an OPEN item that leaves the slides alone:

- **Symbols the slides never name** ([E18](../guide/equations.md#e18)), once for the whole deck, on the first slide that uses one.
- **Abbreviations in table headings and symbol keys** (SDs in a heading), once for the whole deck.
- **Text that only its place explains,** where there is no arrow or box to describe, such as a result beside some output. Propose the sentence that says what it is ([F16](../guide/figures.md#f16)).

For example, as it looks in the notes:

```
1. QUESTION: The slides never say what σ and n stand for. Your slides would stay as they are.
   If OK, ASSISTANT will add to the Word version only: "Here, sigma is the standard deviation and n is the number of observations."
   If no reply, ASSISTANT will add nothing
```

The review copy is what you hand back first; don't leave the notes out to make the deck look finished.

## 4. Handing back the review copy

**Before you hand it back:**

1. Return an edited copy of their .pptx, not a file rebuilt in another app, and check it against the untouched copy: the same pictures and builds, and every description you meant to keep or add. `compare_deck_text.py untouched.pptx review.pptx` lists any words that changed; each should be a change you meant.
2. Check that each description and flag you saved is on the right shape. Look again at the pictures whose descriptions changed since you drafted them.
3. Run `review_notes.py read` on that file: check that every slide has its block, that the instructor's own notes are still there, and that the items match your list. Take the OPEN count and slide numbers from it.
4. Keep that exact file unchanged as the copy sent. Whenever a copy comes back, run `read`, `write` and `clear` with `--sent` and the copy sent, so edits made inside items and missing blocks are caught.

If you can read the deck but can't write its notes, give the items in the chat, by slide.

**The message.** Assume the instructor hasn't seen the review loop before. Write the hand-back in the chat, not in the notes; it can be as short as this, with your own numbers and items:

> Here's the review copy, lecture5_review.pptx: [link]. Open it in PowerPoint and choose View › Notes. Each slide's notes list what I changed (DONE) and what needs your decision (OPEN), naming objects by labels such as [a], which the Reading Order Pane shows (Review › Check Accessibility › Reading Order Pane). There are 5 OPEN items, on slides 3, 9, 14 and 15; they should take about ten minutes. The two that matter most for students: on slide 9, the screenshot of a news article, I recommend replacing it with its text, since students need the words; on slide 14, I recommend a sentence saying what each arrow connects. Reply in the notes or here (OK or SKIP for each, or what to change), and say "done" when you're finished; anything you haven't answered takes the default written under it. If PowerPoint offers to repair the file, or can't save it, stop and tell me. One question: does any student need a text-only version, for example a student who uses a screen reader? If you're not sure, say no; it can be built later.

Leave out the last question if the instructor or the course's house style has already answered it, unless they said this deck differs. For a deck exported from Keynote, also ask them to save the review copy once in PowerPoint, so its equations show as PowerPoint draws them.

A yes to the text-only question adds a [Word companion](../guide/word-companion.md), built from the finished teaching copy; add to this review what it needs from the deck, such as a symbol's name in the text ([E18](../guide/equations.md#e18)). Read that chapter then, if you haven't.

## 5. While the instructor reviews

Wait. Record partial replies, including answers in the notes, and keep the review open, even if they've answered every item. If you carry out replies and hand back a copy before they're done:

1. Read the replies first, with `review_notes.py read --sent` and the copy sent. `write` replaces each block, and the replies in it aren't carried over.
2. Rewrite that copy's notes: each item you carried out becomes a DONE item saying what you did, and the rest stay OPEN.
3. Run `write` (with `--sent`, and `--handled` once the replies are carried out) and `read` on that copy, as before the first hand-back ([section 4](#4-handing-back-the-review-copy)).
4. It becomes the new copy sent. Say which copy to keep reviewing in: they may still have the old one open.

## 6. When they say they're done

Only when they say they're done, even if there were no OPEN items:

1. Leave the instructor's reviewed copy as it is, and work in a second copy of it, so changes they made by hand carry over.
2. In that second copy, carry out their answers, including each reply `review_notes.py read --sent` lists as still to read. Ask about any you can't place. An unfinished reply ("OK and") approves nothing yet: ask what it means before you change anything it could cover. Apply the defaults to anything unanswered.
3. Run `read --sent` once more and check that each approved change is in the slides: `clear` doesn't check. (Changes approved only for the Word companion wait for step 7.) Then run `clear` on that copy, never on one rebuilt from the untouched copy, with `--sent`, the copy sent and, if there were replies to read, `--handled`. It writes a new file, the finished teaching copy.
4. Check that the instructor's own notes remain.
5. Run `check_deck.py` on the finished teaching copy and review anything new. Compare each contrast pair with the untouched copy. Undo any change that made a pair worse, and note any pair still failing, by slide.
6. From the same run, recheck each `alt_audit.py` finding other than groups kept for a build: fix what the instructor's answers leave open, keep their decisions (a skipped item stays as they left it), and note what is still open and its count.
7. If the instructor asked for a text-only version, or the house style calls for one, build the [Word companion](../guide/word-companion.md) from the finished teaching copy, make the changes approved for it, and check it with `companion_check.py` and `compare_deck_text.py`. Then read it from start to finish without the slides. Where a line makes sense only with the slide in view (an arrow, "these", "the next label"), fix the description in the deck, run `check_deck.py` again, build the companion again, and list the fix. After each rebuild, reapply all approved Word changes, including lists and expanded terms. Check each one against the review notes, then run `companion_check.py` on the final file and read the changed passages in context. Hand it back with the deck. Follow the house style in anything you fix by hand, list each hand fix, and add no sentence the instructor hasn't approved.
8. If the .pptx itself will be posted, make a copy to post with `post_copy.py` ([Ship](../guide/slides.md#ship) step 7). Go through what it lists, and pass on anything students could now see that the class didn't, such as a hidden answer, for the instructor to decide. If a still picture stands in for a GIF or video in the PDF, make a copy for the PDF from the finished teaching copy, and say in step 10 which file to teach from and which to export.
9. Save the summary beside the finished copy ([When you finish](assistant-instructions.md#6-when-you-finish)). Someone checking the PDF later may have only this, so include the file to export, the instructor's decisions, what you expect Check Accessibility to flag and why, what is still open, and any Word companion or copy to post.
10. Hand back the finished teaching copy. In the same message, name any pair still failing contrast and what is still open, with its count. Hand over the instructor's PowerPoint steps and ask for the PDF. Tell them what you expect Check Accessibility to flag, distinguishing deliberate choices from unresolved findings. Use the counts and explanations for their deck, leaving out anything that doesn't apply. Name the file in every step that opens one, and say which file to keep. On a Mac, exporting the PDF uploads the deck to a Microsoft service, so ask them to check that their institution allows it.

**In that message, offer a new chat for the PDF,** as the last paragraph below does. It can use less of their limit.

For example:

> Here's the finished copy, lecture5_finished.pptx. Please open that file in PowerPoint and check that the slide titles and tables look right, since my preview can show them differently. Then run Check Accessibility (Review › Check Accessibility, or Tools › Check Accessibility on a Mac) and tell me what it lists (a screenshot is fine).
>
> I expect it to flag 12 items [the count from alt_audit.py] as missing alt text. All 12 [the number of groups kept for animations, if any] are groups of text I've deliberately kept together for animations, since giving those groups descriptions would hide their text in the PDF.
>
> Please save the deck and export the PDF with the accessibility option. I'll check it before you post it: send it here, or start a new chat, which may use less of your limit, with the PDF, lecture5_finished.pptx, lecture5_summary.docx and what Check Accessibility listed, and ask it to check the PDF of a reviewed deck. If you post the PowerPoint file itself, I can also make a copy to post.

## 7. The PDF

- **If you start here, in a new chat,** the review is done: don't repeat it. Read the summary, then Ship (`read_guide.py ship`, or [the chapter](../guide/slides.md#ship)).
- **Have the instructor export the PDF in PowerPoint,** unless they explicitly ask you to operate PowerPoint for them. Any other PDF is only a preview. Keep the PDF checks pending until the export is available. Assume a tagged PDF is posted.
- **When it arrives, fix what Check Accessibility listed,** or say why it can stay (titles repeated on purpose). Where it flags contrast on text `contrast.py` passes, first check the text's color as PowerPoint shows it, in the exported PDF: if it is under 4.5:1, fix it. Otherwise look for text spilling past its colored box (widen the box) or a line or shape drawn across the text (move it clear, or keep it as part of the design), and say which flags you explained this way.
- **If you can run code, check the PDF** as [Ship](../guide/slides.md#ship) steps 4 and 5 say, with `pdf_audit.py` and `pdf_alt.py strip`, and return the corrected PDF, which is the file they post. Change only what `pdf_alt.py` changes. List anything else for the instructor, since a new export would lose the fix. Otherwise ask whether they can edit a PDF's tags in Acrobat Pro, and if not, say which steps remain and that their institution's accessibility support can usually help.
- **Either way, page through the PDF.** It can differ from the slides: the export can replace a font with a wider one, so text that fits its box in PowerPoint is clipped in the PDF. A fix to the deck (clipped text, say) needs a fresh export from PowerPoint, not a patch to the old PDF, and a change to equations or other teaching content found now is a question for the instructor first. If the deck changes after you've made a Word companion or a copy to post, update those files to match, and check them again.
- **To finish,** replace what the summary says about the PDF with how it turned out, and do every item in [When you finish](assistant-instructions.md#6-when-you-finish). For a deck made in Keynote, Google Slides or Canva, tell the instructor to carry wording fixes and descriptions back into the source file ([After posting](../guide/slides.md#after-posting)).
