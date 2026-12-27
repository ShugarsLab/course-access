# The speaker-notes review loop

When an AI assistant, or a collaborator, does part of the work on a deck, the slide's own speaker notes are a good place for the conversation between it and the instructor: each item sits beside the slide it concerns, and replies go in the same place. This works best with an assistant that can read and write the deck file itself; with a chat tool, the instructor copies the blocks in and out.

## The notes block

Every slide gets a block, even one with nothing to review, so there is always a place to write. A slide with nothing to review:

```
=== A11Y NOTES (assistant) ===
NO ACTION NEEDED

--- reply below with any request for this slide ---

---
```

A slide with items to review:

```
=== A11Y NOTES (assistant) ===
review · 2026-11-05
OPEN: your decision; no reply means the default. DONE: already made; SKIP # undoes it.

OPEN
1. COLOR: the colored cells in [b] mark the significant differences by color alone.
   If no reply, ASSISTANT will add higher or lower to those cells in the Word companion. The slide is unchanged.

2. CONTENT: the bullet says 50 respondents; the table says 51.
   If OK, ASSISTANT will change the bullet to 51
   If no reply, ASSISTANT will keep 50

--- reply below: OK / SKIP # / #: your comment or request ---

---

DONE
3. ALTTEXT: [a] The paper's Figure 1, a stacked horizontal bar chart. …
4. TABLE: [b] header row and first column flagged.
5. DECORATIVE: [c], the box behind the bottom line.
```

- **OPEN items need the instructor's direction.** Each gives its default on its own line, "If no reply, ASSISTANT will …", with the assistant's name in capitals (CLAUDE, CHATGPT, CODEX) so the proposal is easy to find. An item with no reply takes its default, so the default is an action, never a question; a question goes in the item. A change to a number, the math, the wording or a drawn figure, and any new visible text, is OPEN even when it looks like a correction, typos included, and its default keeps the original, so only a yes makes the change. Such an item also says what OK does, on a line of its own above the default ("If OK, ASSISTANT will change the bullet to 51"), so a yes and silence each have a stated result. An item that would add something only to the Word companion does the same, since no reply adds nothing. For REVEALS, the default is the description that doesn't give the conclusion away.
- **DONE items are already made:** changes with a clear right answer, including font changes and accessibility repairs that keep the content and the slide's look (contrast fixes, a one-symbol equation retyped as text, a title made from the slide's own heading when the slide has one clear heading, reading order). A visible change is shown as before → after, and SKIP undoes it. With nothing open, the line under the date says NO ACTION NEEDED (except on the first slide, where the next steps follow); with nothing done, the block ends with DONE: NO ACTION TAKEN.
- **One reply area on every slide, right after the OPEN items,** so the open question stays in view while the instructor types in the small notes pane. The marker line shows how to reply, and the instructor types on the blank line under it, up to the `---` line. Replies to DONE items go there too, or on the line under the item itself: a line typed among the items is read as a reply to the item above it.
- **Replies:** # stands for an item's number. OK approves (OK 2 approves item 2): it carries out the "If OK" line where an item has one, and the default otherwise; SKIP 2 (or SKIP #2) declines or undoes item 2; "2. OK" means the same as OK 2; OK or SKIP with no number applies to every item on the slide. Any other reply that names the item is fine too (SKIP 2: not needed; 2: keep the screenshot; CODEX 1: shorten this), under any name the instructor knows the assistant by: the assistant reads it and carries it out, or asks, and that item's default waits. A comment that doesn't say which item it means, or a request written elsewhere in the notes, holds the slide's items until the assistant has worked out which item it concerns: items it clearly doesn't concern take their defaults, and if it's unclear, the assistant asks. The next hand-back says which item it took the comment to mean. When the instructor says they're done, each unanswered item takes the default written under it; a correction still needs an explicit yes.
- **Items are numbered across both sections,** OPEN first, so a number points at one item wherever the reply is typed. **Every item has a capitalized tag:** QUESTION, ALTTEXT, REVEALS, NARRATION, CONTENT, CONTRAST, COLOR, TABLE, GROUP, DECORATIVE, ORDER, TITLE, EQUATION, DELETE, WORD. REVEALS marks a description that gives away a conclusion the slide sets up for students to reach ([F4](../guide/figures.md#f4)). NARRATION proposes a short phrase for an arrow that joins two callouts in an argument, with no narration as the default ([F18](../guide/figures.md#f18)); an arrow or circle that ties a symbol or term to its explanation is an ALTTEXT item, already DONE, giving its meaning ("v sub i means").
- **ALTTEXT items quote the full description,** so it can be reviewed in the notes and recovered if it is cleared by accident.
- **A picture appears in one item only.** If it's undecided whether to describe a picture or mark it decorative, that is one OPEN item with the draft description in it. When an item's default leaves things as they are, say what SKIP does ("SKIP 1 marks it decorative").
- **WORD items say how the slide will come out in the Word companion,** naming the house-style choice already agreed (a label joined to its value, program output as a table), so the instructor doesn't have to remember what is settled. A new kind of handling is an OPEN item.
- **The first slide's block** adds the instructor's next steps (what to check, how many OPEN items and on which slides, what happens after they say they are done) and the changes made across the whole deck, so each slide's DONE list doesn't repeat them.
- **The instructor's own notes are kept apart.** The block opens with a fixed header, so the assistant can find and remove its own text, and text below a `***` line is the instructor's and never changed.
- **Objects are named by labels both sides can see.** Short labels such as [a] and [b] are written into the objects' names, which the Reading Order Pane shows, so a finding and the pane point at the same object. Never refer to an object by an internal id: PowerPoint shows it nowhere.
- **A copy handed back during the review shows where things stand:** replies already carried out become DONE items saying what was done, the rest stay OPEN, and the hand-back says which copy to keep reviewing in.
- **Clear the review blocks before shipping, in a second copy of the instructor's reviewed copy** (screen readers read speaker notes), along with the labels in the object names. The instructor keeps the reviewed copy as the record of the review; decisions they gave in the chat go in the summary. Speaker notes kept for teaching stay.

In a multi-stage review ([slides](../guide/slides.md)), each stage's block lists that stage's proposals as OPEN items whose default is to carry them out, except a correction, whose default is the original; saying "done" accepts every default not skipped. In a [single-stage review](../guide/slides.md#single-stage-review), most items are already DONE, and only what needs direction is OPEN.

## Requests before the review

The rules and the house style settle most things, but an instructor sometimes knows in advance that a slide should depart from them: a reading order that follows the lecture rather than the layout (on a regression slide, discussing the independent variable on the right read before the dependent variable on the left), a repeat kept readable rather than marked decorative, a screenshot kept as a picture. Saying so before the pass saves a round of OPEN items and SKIPs.

- **For one slide:** a line in that slide's notes that starts with the assistant's name in capitals (CLAUDE, CHATGPT, CODEX), outside the review block: `CLAUDE: read the IV box (right) before the DV box (left).`
- **For the whole deck:** in the first slide's notes, or in the chat when starting the pass.
- **For every deck:** in the house style. When the same request comes up in deck after deck, the assistant suggests adding it there.
- **The assistant follows the request and reports it** as a DONE item that says so (ORDER: IV before DV, as asked), so the review shows the request was read. A request it can't carry out, or one that seems to contradict the slide, becomes an OPEN item.
- **A request that would leave something inaccessible** (a figure that carries content marked decorative, a table's header row removed) is still the instructor's call. The assistant makes it an OPEN item that says what a listener would lose, with the request as the default.
- **Requests last.** When the pass is a script rerun from the untouched copy, each request goes into the script, so a rerun doesn't undo it.
- **Requests stay in the instructor's notes** when the review blocks are cleared, so nothing the instructor wrote there is lost. If the PowerPoint file itself is posted, the instructor deletes them; the assistant says which slides still have one.

**Evidence:** our practice; the format revised after two weeks of single-stage reviews (October and November 2026).

**With the scripts.** `tools/review_notes.py` writes the blocks in this format from a list of items (`write`, which refuses an OPEN item without a default), reads back each item's decision, the instructions and any requests (`read`), and removes the blocks and [a] labels before shipping (`clear`), leaving the instructor's own notes as they are and listing the slides that still have a request. Given the copy that went to the instructor (`--sent`), it compares what comes back with what was sent, so a reply typed at the end of an item's line, an edit inside a description, a missing block, or a slide added, moved or deleted is caught rather than read as no reply. Deciding what the items say, and carrying out the replies, stay with the assistant.
