# A worked example: measuring an attitude

An 11-slide deck, taken through one full [single-stage review](../../guide/slides.md#single-stage-review). It shows how the instructor and the assistant talk to each other in the speaker notes, so the final output is both accessible and instructor-driven. The slides are taken from our real course materials. 

**The review is an illustration.** We wrote the instructor's replies to show different ways of answering. The files were made with the repository's scripts.

| File | What it is |
|---|---|
| [Before](measuring-an-attitude-before.pptx) | The starting deck |
| [Review copy](measuring-an-attitude-review.pptx) | What the assistant hands back first, with notes on every slide |
| [Reviewed copy](measuring-an-attitude-reviewed.pptx) | The same deck as the instructor sent it back, with their replies in the notes. They keep it as a record of the review |
| [After](measuring-an-attitude-after.pptx) | The finished teaching copy |
| [PDF](measuring-an-attitude-after.pdf) | The file to post for everyone, exported from the finished deck |
| [Word companion](measuring-an-attitude-after.docx) | The text-only version, for listening |

To read the notes, open a deck in PowerPoint and choose View › Notes.

## 1. The first pass

The assistant made every change it was confident about and listed it as DONE. It asked about five things, as OPEN items on slides 2, 4, 6, and 8. This is slide 2:

```
OPEN
1. TABLE: [a] is a picture of a table, so a listener can't move through it cell by cell. For now it has this description: …
   If no reply, ASSISTANT will replace the picture with a real table that looks the same, with its first column marked as headers. Its rows are five separate sets, so the Word version gives them as a list

2. CONTENT: [b] says "Disguisting".
   If OK, ASSISTANT will change it to "Disgusting"
   If no reply, ASSISTANT will keep "Disguisting"
```

The two defaults differ. Turning the picture into a table keeps the content, so it happens unless the instructor says no. Fixing the typo changes the content, so it happens only if they say yes.

## 2. The instructor's review

The instructor replied in the notes, saved the deck, and sent it back.

| Slide | What they typed | What the assistant did |
|---|---|---|
| 2 | `OK 2. For 1, yes, but keep the gray stripes` | Fixed the typo. Made the table, with its stripes |
| 3 | Added a sentence inside the description, in a DONE item: "The arrows point from the construct to the items, not back." | Put the edited description on the figure. An edit inside an item is a reply, even with nothing on the reply line |
| 4 | `OK 1` | Added a sentence to the Word companion only: "(R) means the question is reverse-coded." |
| 6 | `OK 1, slide 4 already gives it away` | Added "These scores run in reverse." to two descriptions. The assistant had asked because the sentence tells a listener something other students might be meant to notice for themselves |
| 8 | Nothing | Took the default: the average keeps its separate boxes and its clicks, with a description for each part |
| 10 | `SKIP 3, I'd like it read here too` | Undid a change that was already made. The small copy of the equation is read again, not skipped |

Then, in the chat: "Done."

**The review stays open until the instructor says they're done.** They can stop partway and come back, or send replies a few slides at a time. Only after "done" does an unanswered item, like the one on slide 8, take its default.

## 3. The finished files

The assistant cleared the notes in a new copy, ran the checks again, and handed back one PowerPoint, the finished deck.

| Check | Before | After |
|---|---|---|
| Pictures and shapes with no description, and not marked decorative | 150 | 2, both groups of text kept for their animations |
| Color pairs below 4.5:1 | 3 | 0 |
| Slides to look at for reading order | 6 | 1, which is right as it is: slide 5 reads its questions down each column |
| Tables with their headers marked | 0 of 4 | 5 of 5 |

**The instructor ran Check Accessibility in PowerPoint** and said what it listed. Each flag was expected:

- **Missing alt text, 2:** the groups on slides 4 and 8 that are kept for their clicks.
- **Duplicate slide titles, 5:** "Question Battery" and "Reliability" repeat on purpose, so every slide has a heading.
- **Check reading order, 1:** slide 8, which reads the scores first and then the average made from them, in the order of the clicks. On the slide, the average is above the scores.

**The PDF took two exports.** The first showed two things that no check on the deck had found. The blue box on slide 8 wasn't marked decorative, so the PDF had a figure with no description. The title on slide 1 was tagged as two headings, because its two lines were two paragraphs. Both were fixed in the deck, and it was exported again. (The review copies here already have the two fixes.) Then `pdf_alt.py strip` removed the shape names PowerPoint adds to descriptions, such as "(Grouped Object)", and `pdf_audit.py --check` flagged nothing.

**The Word companion needed three changes by hand** after the converter:

1. Slide 2: the five response sets written as a list, as the review said.
2. Slide 4: the approved sentence about (R) added, before the questions that use it.
3. Slide 8: the average written as one equation.

**Not checked.** How the PDF or the Word companion sounds with a screen reader.

## Credit

The six questions on slides 4 to 8 are from Lins de Holanda Coelho, G., Hanel, P. H. P., & Wolf, L. J. (2018), The very efficient assessment of need for cognition: Developing a six-item version, *Assessment*, [doi.org/10.1177/1073191118793208](https://doi.org/10.1177/1073191118793208), reproduced under the Creative Commons Attribution 4.0 license.
