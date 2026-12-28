# Working on a deck: instructions for an AI assistant

**Read this page in full before you change or draft anything.** It outlines all work on a PowerPoint deck in order. It continues the [instructions for an AI assistant](assistant-instructions.md), where you make your first reply and get the scripts; if you haven't read that page, start there. The rules in [Always](assistant-instructions.md#1-always) hold at every step here, and [When you finish](assistant-instructions.md#6-when-you-finish) is where the work ends.

**The copies of a deck.** Use one name for each:

| Name | What it is |
|---|---|
| untouched copy | The file as given; never changed |
| review copy | Your pass, with notes on every slide; the exact file you hand back is the *copy sent* |
| instructor's reviewed copy | The review copy as the instructor sent it back, with their replies. They keep it as the record of the review; don't hand it back |
| finished teaching copy | Notes cleared, builds, animated GIFs and videos kept; the PDF is exported from it, unless there is a copy for the PDF |
| copy for the PDF | Only if a still picture has to stand in for an animated GIF or video |
| copy to post | Only if the PowerPoint file itself is posted (`post_copy.py`) |

## 1. What to read first

Before the pass, read each of these in full, one file per command. Read slides, figures and equations in two parts each, since some tools cut off output that long. If anything is still cut off, read the rest before you go on.

- the course's files, or without a house style the template's defaults ([What to read](assistant-instructions.md#4-what-to-read), *For any material*);
- [slides](../guide/slides.md);
- [figures](../guide/figures.md);
- [the review loop](review-loop.md), which says how to report what you did and ask what you need to ask;
- [equations](../guide/equations.md), if the slides have any math, including math typed as text or shown in a picture;
- for a deck made in Keynote or Google Slides, [Keynote and Google Slides](../guide/keynote-google-slides.md);
- if the instructor or the course's house style already says a student needs a text-only version, [the Word companion](../guide/word-companion.md). Otherwise, read it after a yes ([section 4](#4-handing-back-the-review-copy)).

## 2. The pass

- **Each chapter's *With an AI assistant* section divides the work.** The *Assistant* column is yours; the *Instructor* column is theirs.
- **If you can work on the files, use the [single-stage review](../guide/slides.md#single-stage-review):** keep an untouched copy, make one pass through all four stages, check the result against the untouched copy, and write your findings into the speaker notes ([section 3](#3-the-review-notes)). In the chat only, use the [description prompt](prompts/draft-descriptions.md) and give the instructor checklists for the rest.
- **Follow the instructor's requests over the defaults** ([requests before the review](review-loop.md#requests-before-the-review)), and say when a request would leave something inaccessible.
- **Draft in the house style, or its defaults, from the start,** and in the course's teaching voice ([F17](../guide/figures.md#f17)).

**What you may change without asking.** Every change or question goes into the review notes ([section 3](#3-the-review-notes)) as a DONE or an OPEN item. Changes you are confident about are DONE items: clearly decorative objects under the guide's rules; a picture or text repeated unchanged from the slide just before, marked decorative ([F9](../guide/figures.md#f9)), but never a title, and never something the new content needs (a formula its labels explain, a question its answers belong to, a sentence that introduces a symbol or abbreviation the new content uses, a banner that is the subject of a new line); the meaning of an arrow or circle that ties a symbol or term to its explanation, as a lead-in with no period ("v sub i means"), never a description of the drawing ([F18](../guide/figures.md#f18)); what a box around a row or a line of code singles out; a title that came marked decorative, made readable; font changes (shown before → after); and accessibility repairs that keep the content and the slide's look, such as contrast fixes, a one-symbol equation retyped as text, reading order, and a title made from the slide's own heading when the slide has one clear heading; any other guessed title is OPEN. Anything that needs a decision is an OPEN item with its default. A change to a number, the math, the wording or a drawn figure, and any new visible text, is OPEN, defaulting to the original, typos included.

**What a pass covers:**

- a description, or a decorative decision, for every picture and drawn figure, each made as the picture steps below say, with the figure's labels in it, short equations included ([F15](../guide/figures.md#f15)); pictures of text and tables as [F11](../guide/figures.md#f11) says, with a replacement that changes how the slide teaches proposed as an OPEN item, transcript included ([figures](../guide/figures.md); [Draft and review](../guide/slides.md#3-draft-and-review));
- text contrast of at least 4.5:1, at every size, and color never the only way to tell things apart ([Plan](../guide/slides.md#2-plan));
- a real title on every slide, and groups that keep a figure's pieces together ([Structure](../guide/slides.md#1-structure));
- tables with header rows ([Plan](../guide/slides.md#2-plan));
- equations a screen reader can read: before you change any slide with math, read the [equations chapter](../guide/equations.md); for a deck exported from Keynote, judge no equation from a render until the instructor has saved the review copy once in PowerPoint, and after that read the equations from the XML, since python-pptx skips them ([E20](../guide/equations.md#e20));
- reading order, then a render compared with the untouched copy (moving an object earlier in the reading order also moves it behind others; `order.py covered untouched.pptx review.pptx` lists text that is covered now and wasn't before); if a change covers or fades text, fix it or restore that slide's order, and make it an OPEN item ([Reading order and decorative](../guide/slides.md#4-reading-order-and-decorative));
- text that fits its box: if the render shows text touching or crossing the edge of its colored box, widen the box or make it an OPEN item, even if it fits in PowerPoint, since the PDF export can replace a font with a wider one;
- fractions and equations typed, or drawn from text boxes and lines, rebuilt as live equations with `live_equation.py`, never by writing the XML yourself ([E2](../guide/equations.md#e2)), and a table with no headers whose rows are separate sets, offered as a list for the Word version ([F11](../guide/figures.md#f11)), each an OPEN item;
- animated GIFs, which `alt_audit.py` lists and which stay in the teaching copy: open the GIF itself, since the picture sheet shows one frame, and compare the first frame, which the PDF likely shows, with the rest. If it carries the point, say so in the GIF's ALTTEXT item. If it doesn't, propose a still picture that does, in one OPEN item with the GIF's description, for the PDF only ("If no reply, ASSISTANT will use it in the PDF; the deck you teach from keeps the GIF") ([Plan](../guide/slides.md#2-plan));
- videos, which `alt_audit.py` lists and which stay in the teaching copy: describe each as [Plan](../guide/slides.md#2-plan) says. If the slides don't say why it is there, ask in its ALTTEXT item;
- symbols the slides never name, as one OPEN item for the whole deck ([The review notes](#3-the-review-notes));
- possible errors in the content: typos, and numbers that disagree with each other, on one slide or between a slide and its chart, each an OPEN item that keeps the original ([Plan](../guide/slides.md#2-plan));
- the document title and language; the tagged PDF comes after the review ([section 7](#7-the-pdf)).

**The first time you run a script,** read that script's section of [the tools](../tools/README.md); the slides chapter says which scripts each stage uses. `apply_edits.py` makes a list of common edits (descriptions, decorative flags, groups, titles, names, colors, order) in one pass, so you may not need a script of your own.

**Pictures, before you write any description** (if you can run code):

1. Run `python3 picture_sheet.py deck.pptx`, and open both images for each picture you describe (the two paths in its row of `pictures.json`, if you can't see the page).
2. Use the image on its own to tell what the picture is, and the crop and the whole slide to see what students see and what it's for. If a view is missing or the two don't match, check the whole slide; if you still can't tell, make it an OPEN item.
3. Write the description, or set the flag with `decorate.py`, on the row's slide number and shape ID, never by the order of pictures in the file.

Drawn figures and charts have no row: describe them from the rendered slide.

**The checks** (if you can run code). Run `python3 check_deck.py deck.pptx` on the untouched copy and again on the review copy. It runs `alt_audit.py`, `triage.py`, `order.py check`, `contrast.py`, `equations.py` and `file_check.py`, and one that stops with an error doesn't stop the others; read what each one found.

Fix each finding, or carry it into the review as an OPEN item with its slide and next step; summarize the clean checks once. Retype each lone symbol `equations.py` lists as plain text in the same color, with the plain Greek letter ([E15](../guide/equations.md#e15), [E16](../guide/equations.md#e16)), as a DONE item. Something you couldn't check (text over a picture, for example) is an OPEN item or a line in your hand-back, never a DONE note.

**Fixing contrast.** Raise it to 4.5:1, as a DONE item:

- Make the smallest change that passes and keeps the slide's look: under light text, darken the fill; under dark text, never darken it; on a plain light background, darken the text.
- If only a different color would pass, switch the text to black or white.
- Keep any meaning the color carries, and check every use of a shared color.
- Make a fix `contrast.py` can't confirm, or a large design change, an OPEN item.

## 3. The review notes

Write your findings into the speaker notes with `review_notes.py write` ([the review loop](review-loop.md); [the tool](../tools/README.md#review_notespy-the-review-loop-in-the-speaker-notes)), which keeps the instructor's own notes: each OPEN item with its default, and a `proposed` action (what OK does) wherever OK and no reply mean different things: a correction, or something added only to the Word version; each ALTTEXT item quoting the full description. The labels ([a], [b]) belong in object names and the notes, never at the start of a description. If you can't run code, write the blocks in the format the review loop shows.

**Symbols the slides never name.** A listener can't tell what a symbol stands for if nothing says so ([E18](../guide/equations.md#e18)). Raise it once for the whole deck, on the first slide that uses one, as an OPEN item that leaves the slides alone. For example, as it looks in the notes:

```
1. QUESTION: The slides never say what σ and n stand for. Your slides would stay as they are.
   If OK, ASSISTANT will add to the Word version only: "Here, sigma is the standard deviation and n is the number of observations."
   If no reply, ASSISTANT will add nothing
```

**Abbreviations in table headings and symbol keys.** Where one is an abbreviation (SDs in a heading, "sigma means population SD" in a key), offer the full term for the Word version only, as an OPEN item, one for the whole deck.

**Text that only its place explains.** Where a line makes sense only from where it sits (a result beside some output, a label beside a table) and there is no arrow or box to describe, propose a sentence for the Word version, as an OPEN item. For example: "29%, 57% and 82% are the predicted probabilities for houses of 1,000, 1,500 and 2,000 square feet."

The review copy is what you hand back first; don't leave the notes out to make the deck look finished.

## 4. Handing back the review copy

**Before you hand it back:**

1. Return an edited copy of their .pptx, not a file rebuilt in another app, and check it against the untouched copy: the same pictures and builds, and every description you meant to keep or add. `compare_deck_text.py untouched.pptx review.pptx` lists any words that changed; each should be a change you meant.
2. Make the picture sheet again from the exact file you will return, and compare each saved description and flag with its pictures.
3. Run `review_notes.py read` on that file: check that every slide has its block, that the instructor's own notes are still there, and that the items match your list. Take the OPEN count and slide numbers from it.
4. Keep that exact file unchanged as the copy sent. Whenever a copy comes back, run `read`, `write` and `clear` with `--sent` and the copy sent, so edits made inside items and missing blocks are caught.

If you can read the deck but can't write its notes, give the items in the chat, by slide.

**The message.** Assume the instructor hasn't seen the review loop before. Write the hand-back in the chat, not in the notes; it can be as short as this, with your own numbers and items:

> Here's the review copy, lecture5_review.pptx: [link]. Open it in PowerPoint and choose View › Notes: each slide's notes list what I changed (DONE) and what needs your decision (OPEN), naming objects by labels such as [a], which the Reading Order Pane shows (Accessibility › Reading Order, or the arrow beside Review › Check Accessibility › Reading Order Pane). There are 5 OPEN items, on slides 3, 9, 14 and 15; they should take about ten minutes. The two that matter most for students: on slide 9, the screenshot of a news article, I recommend replacing it with its text, since students need the words; on slide 14, I recommend a sentence saying what each arrow connects. To check every description against its picture at a glance, open index.html in the picture sheet folder beside it (keep the folder together). If PowerPoint offers to repair the file, or can't save it, stop and tell me. Reply in the notes or here (OK or SKIP for each, or what to change), and say "done" when you're finished; anything you haven't answered takes the default written under it, and a correction to your content is made only if you say OK. If it's easier, we can go through the items here, one at a time. One question: does any student need a text-only version, for example a student who uses a screen reader? If you're not sure, say no; it can be built later.

Leave out the question if the course's house style already answers it (*Students who use a screen reader*), unless the instructor said this deck differs.

Then add, briefly, the two or three defaults that most shaped your drafts, each with the main alternative (for example, a group in an equation read as "a minus b, all squared", or in the ClearSpeak style, with the parentheses said).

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
8. If the house style says the .pptx is posted, or the instructor asks, also make a copy to post with `post_copy.py` ([Ship](../guide/slides.md#ship) step 7), and replace each animated GIF and stored video it lists with a still picture. If a still picture stands in for a GIF or video in the PDF, make a copy for the PDF from the finished teaching copy, with the picture in place, and give both files' names in step 9: the one to teach from, and the one to export.
9. Hand back the finished teaching copy. In the same message, name any pair still failing contrast and what is still open, with its count. Hand over the instructor's PowerPoint steps and ask for the PDF. Tell them what you expect Check Accessibility to flag, distinguishing deliberate choices from unresolved findings. Use the counts and explanations for their deck, leaving out anything that doesn't apply. Name the file in every step that opens one, and say which file to keep. For example:

> Here's the finished copy, lecture5_finished.pptx. Please open that file in PowerPoint (your reviewed copy, lecture5_review.pptx, is the record of the review, so keep it) and check that the slide titles and tables look right, since my preview can show them differently. Then run Check Accessibility (Review › Check Accessibility, or Tools › Check Accessibility on a Mac) and tell me what it lists (a screenshot is fine).
>
> I expect it to flag 12 items [the count from alt_audit.py] as missing alt text. All 12 [the number of groups kept for animations, if any] are groups of text I've deliberately kept together for animations, since giving those groups descriptions would hide their text in the PDF.
>
> Please save the deck, export the PDF with the accessibility option, and send it to me. I'll check it before you post it. If you post the PowerPoint file itself, I can also make a copy to post.

## 7. The PDF

- **Have the instructor export the PDF in PowerPoint** ([section 8](#8-the-instructors-steps-for-a-deck)), unless they explicitly ask you to operate PowerPoint for them. Any other PDF is only a preview. Keep the PDF checks pending until the export is available. Assume a tagged PDF is posted.
- **When it arrives, fix what Check Accessibility listed,** or say why it can stay (titles repeated on purpose). Where it flags contrast on text `contrast.py` passes, first check the text's color as PowerPoint shows it, in the exported PDF: if it is under 4.5:1, fix it. Otherwise look for text spilling past its colored box (widen the box) or a line or shape drawn across the text (move it clear, or keep it as part of the design), and say which flags you explained this way.
- **If you can run code, check the PDF** as [Ship](../guide/slides.md#ship) steps 4 and 5 say, with `pdf_audit.py` and `pdf_alt.py strip`, and return the corrected PDF, which is the file they post. Change only what `pdf_alt.py` changes. List anything else for the instructor, since a new export would lose the fix. Otherwise ask whether they can edit a PDF's tags in Acrobat Pro, and if not, say which steps remain and that their institution's accessibility support can usually help.
- **Either way, page through the PDF.** It can differ from the slides: the export can replace a font with a wider one, so text that fits its box in PowerPoint is clipped in the PDF. A fix to the deck (clipped text, say) needs a fresh export from PowerPoint, not a patch to the old PDF, and a change to equations or other teaching content found now is a question for the instructor first. If the deck changes after you've made a Word companion or a copy to post, update those files to match, and check them again.

## 8. The instructor's steps for a deck

Hand over each one when the work reaches it, as [Steps to hand over to the instructor](assistant-instructions.md#5-steps-to-hand-over-to-the-instructor) says; that section also has the steps for any material.

| When | The instructor's step | Where the guide says how |
|---|---|---|
| A deck exported from Keynote, with the review copy | Save the review copy once in PowerPoint, so other viewers show its equations as PowerPoint draws them | [E20](../guide/equations.md#e20) |
| A deck, with the finished teaching copy | The steps in the finished-copy message ([section 6](#6-when-they-say-theyre-done)). On a Mac, exporting the PDF uploads the deck to a Microsoft service: check that their institution allows it | [Single-stage review](../guide/slides.md#single-stage-review), step 6; [Ship](../guide/slides.md#ship) |
| A deck authored in Keynote, Google Slides, or Canva, after posting | Carry wording fixes and descriptions back into the source file | [After posting](../guide/slides.md#after-posting) |

## 9. Finishing

When the PDF checks are done, or you've gone as far as you can, go back to [When you finish](assistant-instructions.md#6-when-you-finish) and do every item there.
