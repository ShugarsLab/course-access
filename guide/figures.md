# Figures in teaching materials

This chapter provides guidance on how to write the alt text that conveys a figure's information to people experiencing that content through a screen reader. We derived most of these conventions from the descriptions one of us wrote while teaching a graduate-level quantitative methods course. We then refined them each week from edits to draft descriptions and from listening with a screen reader.

We've aimed to keep this guidance general and appropriate for a range of pedagogical contexts. Choices that are more subjective, such as spelling and preferred terms, are kept in a separate house style. See the template, [house-style-template.md](house-style-template.md), and the worked example: [house-style-example.md](house-style-example.md).

This chapter serves as a detailed reference for an [AI assistant](../ai-assistant/README.md) to follow or for an instructor to look things up. The same set of guidelines is used to describe figures in [slides](slides.md), [R Markdown worksheets](rmarkdown.md), and other course artifacts. Descriptions are written into the source file and carried into the files students get: for slides, a tagged PDF and a text-only [Word companion](word-companion.md), in which each figure is replaced by its description; for R Markdown worksheets, the knitted HTML and PDF ([how to check and deliver alt text](#how-to-check-and-deliver-alt-text)). Rules are numbered F1, F2, … so they can be referenced.

## A pedagogical approach to alt text

Most guidance for describing figures assumes a reader who already knows the field and has the context to interpret reported results. Figures in educational contexts are fundamentally different: students may need to learn how to interpret a new type of figure, key features of a figure may be interpreted over multiple slides, and a figure may have levels of information that are not relevant to the lesson at hand.

These pedagogical insights drive all our rules below. The [principles](principles.md) and [how screen readers read course materials](screen-readers.md) go into more depth on why these factors matter.

## Rules for describing figures

Each rule gives the rule itself, the reason, an example from our own slides, any details or exceptions, and an **Evidence** line saying where it comes from, using the labels in [where each rule comes from](README.md#where-each-rule-comes-from). This separates our own teaching practice from what we found in testing or took from published guidance and advice.

### Rule index

| ID | Rule | Section |
|---|---|---|
| [F1](#f1) | Describe what carries meaning, and mark the rest decorative | What needs a description |
| [F2](#f2) | Match depth to how new the idea is | How much to say |
| [F3](#f3) | Let the surrounding text set the depth | How much to say |
| [F4](#f4) | Lead with the key fact | How much to say |
| [F5](#f5) | State the interpretation, and flag what it reveals | How much to say |
| [F6](#f6) | Give real numbers, as precisely as a sighted student can read them | How much to say |
| [F7](#f7) | Signal a sequence before it starts | Builds and repetition |
| [F8](#f8) | Across a build, describe only what changed, and name it | Builds and repetition |
| [F9](#f9) | Describe what is visible at this stage | Builds and repetition |
| [F10](#f10) | Mark repeats on consecutive slides decorative | Builds and repetition |
| [F11](#f11) | Describe the rendered figure, not the file behind it | What to describe |
| [F12](#f12) | Turn pictures of text and tables into real text and tables | What to describe |
| [F13](#f13) | One description, one figure | What to describe |
| [F14](#f14) | Give the axes before the marks | What to describe |
| [F15](#f15) | Don't let color carry meaning alone | What to describe |
| [F16](#f16) | Say what an arrow, circle, or box points out | What to describe |
| [F17](#f17) | Explain what a labeled symbol or new term stands for | Symbols and notation |
| [F18](#f18) | Introduce notation progressively | Symbols and notation |
| [F19](#f19) | Keep the teaching voice | Voice |


---

## What needs a description

<a id="f1"></a>

### F1. Describe what carries meaning, and mark the rest decorative

**For each picture or graphic, write a description if it conveys meaning a student would otherwise miss, and mark it decorative if not.** A chart, a diagram, or a photo that the lesson discusses needs a description. A logo, a background, a divider, or a photo there only for looks doesn't. Leave nothing with neither: a screen reader may announce it anyway, and the listener can't tell whether it mattered.

**Details:**

- **The same picture can be either, depending on its context.** A chart needs a description when it first appears. Repeated unchanged on the next slide, it is usually decorative. Brought back ten slides later, it needs a description again ([F10](#f10)).
- **Arrows, circles, and boxes often carry meaning:** they tie things together or single something out. [F16](#f16) covers how to put that into words.
- **A useful test:** would the instructor mention it, or would a student ask about it? If an assistant can't tell, it asks the instructor ([P1](principles.md#p1)).
- **The pieces of a described figure** need no description of their own ([slides, stage 1](slides.md#1-structure)).

**Evidence:** our practice; published documentation, WCAG 2.2 success criterion 1.1.1 Non-text content.

---

## How much to say

<a id="f2"></a>

### F2. Match depth to how new the idea is

**Explain how a figure encodes its information the first time students meet that kind of figure, then drop the explanation once it is established.** The same chart can need a long description in one lecture and a short one a few weeks later. Note that the depth of description on first mention should be calibrated to the level of the course ([course level and prior knowledge](house-style-template.md#the-course-and-its-students), in the house style). Figures students are not expected to be familiar with need richer description.

> First appearance: "Figure indicating the probability distribution for rolling a fair six-sided die. The horizontal axis lists the possible outcome values, 1, 2, 3, 4, 5, and 6, and the vertical axis indicates the probability of getting each outcome. For a fair die, this is a uniform distribution—each outcome is associated with a y-axis value of 1/6."
>
> Later: "Probability distribution for a fair die."

In our decks a new chart type got a description of about 280 characters; an established one, about 40. This progressive development of description is the most distinctive thing about figures for teaching, and it applies across materials: a plot students already met in an earlier worksheet or lecture is already established.

**Details:**

- **Name the kind of figure the first time it appears:** "a path diagram", "a histogram", "a scatterplot with a fitted line for each group". The name tells the listener how to picture what follows, and gives later descriptions and the lecture something to refer back to ("the same path diagram, now with estimates on each arrow").
- **When a plot type is new, explain the plot before its data:** what a Q-Q plot shows, then what this one shows.
- **Long descriptions are fine where the idea is new.** We were advised that some screen readers and formats may cut off alt text beyond about 250 characters. That applies only where a description is alt text: on a slide, in the PDF, or in a worksheet's HTML. In the Word companion, descriptions are ordinary text, so length is no problem there. We haven't seen alt text cut off in our testing, and haven't shortened descriptions because of it.

**Evidence:** our practice; naming the kind of figure and explaining the plot before its data inferred from edits, then confirmed; the length limit is advice we received, not observed in our testing.

<a id="f3"></a>

### F3. Let the surrounding text set the depth

**Read the slide, or the text around a figure in a document, before describing the figure.** If the slide already names the concept, the figure illustrates a stated idea and wants a sentence. If the figure *is* the evidence, it wants the numbers.

> Too much, on a slide titled The uniform distribution: "Bar chart titled 'Probability of Rolling x.' Values 1 to 6 along the horizontal axis, probability on the vertical axis. All six bars are exactly level with a gray dashed line at 1/6 — the uniform distribution of a fair die, where every outcome is equally likely."
>
> Better: "The uniform distribution expected for rolling a fair six-sided die. All values 1 through 6 have an equal 1/6 probability of being rolled."

This is F2 keyed to what the slide is doing rather than to where it sits in the course. The heaviest cuts to draft descriptions in our first remediated lecture were all this mistake.

**Then read the description straight after the sentence before it.** A listener hears the two together. In one article, a description of an unnamed person in a news photo followed a sentence about someone else, and seemed to describe them.

**Evidence:** inferred from edits, then confirmed.

<a id="f4"></a>

### F4. Lead with the key fact

**Open with what the figure is there to show, and cut what the lesson doesn't use.** On a histogram of bootstrap estimates used to judge whether an effect differs from zero, the key piece of information is where zero falls relative to the tails. Using a word like lopsided to describe the distribution draws attention to the wrong details. Don't mention what isn't there unless its absence matters ("the paths have no letter labels"). Accurate detail beyond what the lesson needs costs the listener time.

**In order:** what the figure is and what it is there to show, then how to read it if that is new (for a chart, its axes and then its marks, [F14](#f14)), then the values that matter.

**Details:**

- **Follow the lesson's focus.** A figure students have seen before keeps only what this lesson uses from it.
- **Name individual points only when the instructor would point them out in class.** A reference to a point in the surrounding text is one signal; otherwise, labels shown by default on a plot (row numbers, case IDs) are left out.
- **Describe a feature by what it means in the lesson,** not by its geometry. In a mediation diagram, "an arrow runs directly from x to y" carries the idea of a direct effect; "an arrow runs straight across" describes only the drawing.

**Evidence:** inferred from edits, then confirmed (the instructor's edits to worksheets and blind review of drafts).

<a id="f5"></a>

### F5. State the interpretation, and flag what it reveals

**State what the figure shows: the interpretation the instructor would give aloud.**

> "This group appears to be taller."

A sighted student gets the interpretation from the instructor's voice while looking at the chart. Leaving it out of the description doesn't remove an advantage; it creates one.

**Details:**

- **When the slide or worksheet sets the point up for students to find.** Some slides ask students what they notice, or what they predict, and worksheet questions often ask students to interpret a plot they have just made. Stating the interpretation there hands a listener the answer the class is working toward. But withholding it is hard to do well, and many questions on slides are ones the lecture asks of itself and answers a moment later. So we draft the description that states the point and **flag any that reveals a conclusion the slide sets up**; the instructor decides whether to keep it, soften it, or cut it. An AI assistant marks these as it drafts, and gives both versions in the review: a yes keeps the point, and with no reply the version that doesn't give it away is used.

**Evidence:** our practice; the flag adopted after a prompt test, where withholding the answer by rule was stricter than the instructor's own judgment.

<a id="f6"></a>

### F6. Give real numbers, as precisely as a sighted student can read them

**Give concrete values, with the precision the figure shows.** Where the figure labels a value, give it as labeled. Where students would read it off the axes, give an estimate and say so ("around 204", "about 215"), no finer than the axes allow.

> "a minimum around 204 and a maximum of 232. Values peak at a mean of about 215mm."

A sighted student can see roughly where an unlabeled peak falls, but not its exact value. An exact number gives the listener a precision their classmates don't have and the figure doesn't show. The hedge also tells the listener which values are printed on the figure and which are read off it.

**Details:**

- **Don't take exact values from the data or code when the figure doesn't show them.** An AI assistant working from an R Markdown file can compute them, and one working from an image can produce an estimate that sounds precise but is wrong. If the exact values matter, add them where every student can see them (a label on the figure, the text, or a table).
- **When students are meant to read values off the figure themselves,** a description can't carry that. Give them the data too, as a real table or a data file, or an explorable plot, and keep the description to the pattern ([P4](principles.md#p4)). For worksheets, see [tables of the plotted data](rmarkdown.md#1-describe-figures-in-the-source) and [explorable plots](rmarkdown.md#alternatives-we-tried-or-considered) in the R Markdown chapter.

**Evidence:** our practice.

---

## Builds and repetition

Builds are a feature of slides, in PowerPoint and in Beamer, where each step of an overlay is its own PDF page. The rules in this section follow from one fact: listening is serial. A sighted student sees what changed at a glance, while a listener has to hear the content again to find it ([P6](principles.md#p6)). In a document, the same reasoning applies when a later plot redraws an earlier one with something added: name the plot and what changed (F8).

<a id="f7"></a>

### F7. Signal a sequence before it starts

**Tell the listener when a build is coming.**

> "Sections of data will be highlighted in the next several slides."

Telling the listener a build is coming lets them pace themselves, rather than discovering mid-sequence that four near-identical descriptions are on the way.

**Evidence:** our practice.

<a id="f8"></a>

### F8. Across a build, describe only what changed, and name it

**Each slide in a build states only what changed from the slide before.**

> "Same histogram plot as last slide, but now with the data filled in."

The change has to be named, not gestured at. "Same plot as the previous slide" is not a description of what changed; the listener can't see the previous slide either. In our first remediated lecture, every draft that stopped there was rewritten, and those rewrites were the largest edits in the set. Where nothing changed at all, the answer is usually the decorative flag rather than a description (F10).

Descriptions written this way depend on each other: rewriting one can leave the next saying "the same result again" about something no longer described anywhere. Draft and review a build as a unit.

**Details:**

- **Purpose comes first.** Most of the time, and always across a build or a repeat of the same figure, what changed is the key thing. But a figure that introduces a new idea stands on its own: describe it as that idea, not as a change from the slide before. A slide introducing a standard diagram for a new concept, the kind students will meet again and again, is described as that diagram, even if the previous slide showed a combined diagram that happened to contain it ("a diagram of moderation: an arrow runs from x to y, and an arrow from z points at the middle of that arrow", not "the moderation half of the last diagram").

**Evidence:** our practice; naming the change, and purpose first, inferred from edits, then confirmed (the instructor's blind review of drafts).

<a id="f9"></a>

### F9. Describe what is visible at this stage

**Where a build reveals an object a piece at a time, the description covers what is visible on this slide only.** Parts still hidden are described on the slide that reveals them. Describing the whole object on the first slide would give away the ending and make the rest of the build redundant.

**Details:**

- **A later addition to an object already revealed is itself a change:** once a table is complete, a slide that adds a bracket over two of its rows describes the bracket, not the table again.
- **Cells hidden under shapes in a table build are still read,** so the listener hears the answers early. Empty the covered cells ([slides, stage 2](slides.md#2-plan)).
- **Where a sentence is shown in pieces, give it whole once,** after the last piece: "Together, this line reads: Large Language Models can predict what you are going to."

**Evidence:** our practice; the sentence in pieces inferred from edits, then confirmed.

<a id="f10"></a>

### F10. Mark repeats on consecutive slides decorative

**When a slide repeats something from the slide just before it (an unchanged chart, callout, bullet, or table), mark that copy decorative so a screen reader skips it, and keep the first copy readable.** There will be exceptions; the main one is a repeat that something new on the slide needs, such as a formula its new labels explain, a question its answers belong to, or a sentence that introduces a symbol or abbreviation the new content uses. Keep that one readable. **Identical content on slides that are not consecutive should almost always be repeated**: by then the listener can't be expected to hold it in mind.

The reasoning: many repeated elements are there mainly as visual decoration, or so sighted students can glance back at them. A listener can't glance; they have to hold the relevant information in mind, and hearing it again adds noise that makes that harder.

**Details:**

- **Group every copy of a figure first, then decide** ([slides, stage 1](slides.md#1-structure)). Making the description-or-decorative decision once per figure keeps neighboring slides consistent.
- **Before marking a repeat decorative, read what is left on the slide.** A banner that says what the slide is about ("Question order is very important") may be the subject of a new line under it ("Can impact responses"). If so, keep it readable.
- **Keep every slide's title readable, repeated or not.** It is the slide's heading in the PDF, and headings are how a listener moves through it: in our exports, a slide whose title was marked decorative had no heading. How the Word companion handles repeated titles is a house-style choice ([slide numbers and headings](house-style-template.md#slide-numbers-and-headings); see also [P7](principles.md#p7)).

**Evidence:** our practice; the missing headings found by inspecting files (exported PDFs, December 2026); repeated tables marked decorative left out of the PDF's tags, found by inspecting files (one deck, PowerPoint for Mac, December 2026).

---

## What to describe

<a id="f11"></a>

### F11. Describe the rendered figure, not the file behind it

**Describe the figure as students see it: on the rendered slide (in PowerPoint's Normal view or Slide Show, or a PDF export) or in the knitted document, not from the image file stored in the .pptx or the code that drew the plot.** On a slide, the stored image and what students see can be different images. Between them sit crops, overlays, arrows, labels, and shaded regions drawn in PowerPoint, and on a build slide most of the meaning often lives there rather than in any picture. In one of our lectures, most of the figures needing descriptions were overlays with no image file behind them at all, and one cropped picture showed only a chart's legend while the stored file held the whole chart.

Look at the stored image only when the slide is too small to read a dense plot. This matters most when an AI tool drafts descriptions from the file: it can accidentally describe the stored picture rather than the slide. Give it images of the rendered slides instead.

**Details:**

- **In R Markdown, describe from the knitted output, not from the code.** The code says what was asked for; the figure shows what came out, including values. Check any value quoted in a description against the printed output ([R Markdown, step 1](rmarkdown.md#1-describe-figures-in-the-source)).
- **Text inside a drawn control belongs in its description:** "An empty answer box with the prompt Type your answer here." Group the text with the drawing, so it isn't read twice.

**Evidence:** inferred from edits, then confirmed.

<a id="f12"></a>

### F12. Turn pictures of text and tables into real text and tables

**Replace a picture of text with real text, and a picture of a table with a real table.** A screenshot of a pull quote, an article, an encyclopedia entry, a definition, or a block of code is carrying *text*. A verbatim transcript in a real text box reflows, scales, can be selected and searched, is exported to PDF as text, and needs no alt text at all. Write the transcript plainly: no "Screenshot of…" framing, no summary.

A real table, in PowerPoint, Word, or HTML, is exposed to a screen reader as a table, read cell by cell, so describing its contents in alt text duplicates what is already there. What a table needs is its **header row (and header column, if it has one) marked as headers**. Without them, landing on a cell announces "Type II error" with no hint of which row and column it belongs to. Leave a real table's alt text empty: when we gave one a description, PowerPoint exported the table as a picture, with no rows or cells in the PDF. Check Accessibility may then list the table as missing alt text; that is expected. The exception is a table that is there to illustrate an idea rather than to be read cell by cell, such as a grid showing that five groups make ten tests. Describe it as a figure, and the PDF will hold the description in place of the cells. How to mark headers in PowerPoint, and how to handle two-way tables with a spanning label, are in [slides, stage 2](slides.md#2-plan).

**Details:**

- **Code is always text.** On slides, screenshots of code and output become monospace text boxes, and the change is made in the source deck so it doesn't have to be redone next year.
- **A screenshot can stay a picture when it highlights a snippet and shows it in context** (a highlighted region of program output). This is the instructor's call. Its alt text then says what is highlighted. A clue: the same screenshot on several consecutive slides usually means a different part is highlighted on each.
- **Two kinds of table picture stay pictures:** the same table repeated across slides with selected cells highlighted, and a table that is illustrative rather than there to convey its data. The description then says what is highlighted, or what the table is for, not its values ("a dense grid of 200 values, 20 rows by 10 columns, standing in for a typical dataset").
- **Tables revealed over a build:** keep a real table and empty the cells not yet revealed (F9). The Word companion says what each slide adds to the table, and shows the finished one as a real table.
- **A table with no headers, where each row is a set of its own** (seven sets of survey answers, say), can be hard to follow cell by cell. Offer it as a list in the Word companion, one line for each set.
- **An annotated figure** keeps its picture and is described as a figure.
- **Header flags help a listener who navigates to a particular cell.** They do nothing for one reading straight through. In our decks they survived into the exported PDF as header cells.
- **Color is never the only signal in a table** (F15): every colored header is also a marked header cell.

**Evidence:** inferred from edits, then confirmed; code as text and header flags are our practice; header cells in the PDF found by inspecting files (the exported PDF's tags), not by ear; the table exported as a picture found by inspecting files (one table, PowerPoint for Mac, December 2026), and so was the illustrative table exported as one described figure (one lecture, October 2026; its description was on the group that held it, and the Word companion used it too. A description on a table with no group reaches the PDF, but not the companion, which lists it).

<a id="f13"></a>

### F13. One description, one figure

**Where two panels on a slide are separate objects, each with its own description, each description covers its own panel.** Opening the first with "two scatterplots sit side by side" promises the listener both, then delivers one. If the panels are to be described together, group them and give the group one description.

**Details:**

- **In R Markdown, one chunk, one plot.** Where a chunk draws two plots, split it into two chunks, each with its own description ([R Markdown, step 1](rmarkdown.md#1-describe-figures-in-the-source)). A single image with several panels (facets, say) is one figure with one description.

**Evidence:** inferred from edits, then confirmed (the instructor's blind review of drafts).

<a id="f14"></a>

### F14. Give the axes before the marks

**For a chart, give the horizontal axis, then the vertical axis, then what the marks are:** "living area on the horizontal axis, log sale price on the vertical axis; each gray circle is a house." Saying what a circle is before the listener knows where it sits leaves them nowhere to put it. What the chart is there to show still comes first ([F4](#f4)).

**Details:**

- **For a diagram,** give its overall shape first, then its parts in the order the lesson follows.
- **A legend or symbol key is described as part of its figure,** rather than read one entry at a time after it.

**Evidence:** inferred from edits, then confirmed (the instructor's blind review of drafts); diagrams are our practice; legends and keys from advice we received, adopted as our practice.

<a id="f15"></a>

### F15. Don't let color carry meaning alone

**In a description: where color links two things (a colored wash behind a line of text and a matching region on a plot), name the regions in both places and describe them in the same order as the list.** Order plus shared wording does what color does visually. The washes themselves are decorative.

**In the figures you make: use a colorblind-safe palette, and give every color a second cue.** Choose colors that stay distinguishable with common color-vision deficiencies, and also tell groups apart by point shape, line type, or a direct label, so the figure still works in grayscale. The description can then name each group by both ("orange triangles", "a dashed black line"). Whatever the palette, check that lines and points stand out from the background. Which palette to use is a house-style choice ([plot colors](house-style-template.md#plot-colors)).

Neither half is only an accommodation: a link made by color alone already fails for sighted students with color-vision deficiencies, who lose it silently and rarely say so.

**Evidence:** our practice (descriptions); published documentation, WCAG 2.2 success criteria 1.4.1 Use of color and 1.4.11 Non-text contrast (figures).

<a id="f16"></a>

### F16. Say what an arrow, circle, or box points out

**When a line, arrow, circle, or box ties things together or singles something out, put what it means into words.** A sighted student sees the connection at a glance; a listener hears only the pieces. Say what it means, not how it is drawn.

**Details:**

- **An arrow or a circle that ties a symbol or a term to its explanation is a key.** Give its meaning as a lead-in, with no period, just before the explanation: "v sub i means", followed by "a single observed value". Don't describe the drawing ("The first arrow links v sub i to the next label"), since the Word companion has no arrow to look for. The slide already shows the pairing, so it needs no decision of its own.
- **A box that singles out a row of a table or a line of code carries meaning,** so it isn't decorative. Say the row and what matters in it: "The row for Northridge: standard error 0.0255."
- **Say what text is about when only its place on the slide shows it.** A label beside a table, a note next to some output, "this box": a sighted student connects them at a glance. Where an arrow, box or circle makes the connection, put it in that object's description, so the PDF gets it too ("the box where the null is false and we reject the null"). Where nothing does, propose a sentence for the Word companion.
- **End any other description of a line, arrow or circle with a period,** and say what it marks, not how it's drawn: "The lower bound is 183.5." In the Word companion, a description with a period is a line of its own, and one without runs into the text after it.
- **Narration is an option.** Where callout boxes build an argument across a slide, we sometimes give an arrow a short phrase that leads into the next item, and place the arrow between the two items in the reading order: "mu indicates the", followed by the box the arrow points to; "Power is:", followed by its definition. A description can end the same way, with a trailing ellipsis or a colon marking the break as intentional, so it doesn't sound cut off. An arrow carrying narration is a deliberate choice, not a missed decorative flag.
- **Symbols in narration are named exactly as the equation readings name them** ("beta sub 0", not "beta not", if the equations say "beta sub 0"). A listener hears both, and two names for one symbol teach two notations.
- In our testing the screen reader did **not** read alt text on arrows in PowerPoint's Slide Show mode, but narration reaches a listener reliably in the Word companion, where it is joined to the sentence it leads into.

**Evidence:** our practice; arrows not read found in testing ([NVDA with PowerPoint](../observations/README.md#nvda-with-powerpoint), October 2026).

---

## Symbols and notation

How symbols, signs, and numbers are written in descriptions ("plus or minus", "negative 3", "r equals negative 0.7"), and how much punctuation and notation slide text uses, are house-style choices: see [symbols, signs, and numbers](house-style-template.md#symbols-signs-and-numbers) and [punctuation and notation](house-style-template.md#punctuation-and-notation-in-visible-slide-text) in the template. The rules here are about when a listener needs a symbol or term explained.

<a id="f17"></a>

### F17. Explain what a labeled symbol or new term stands for

**When a figure labels something with a symbol, say what the symbol stands for, not only its name:**

> "a dotted line labeled mu, indicating the true population mean"; "mu bar (observed)"; "the mean, mu"

A sighted student connects the label to its meaning at a glance, using the slide and the lecture. A listener hears a bare "mu" in the middle of a description and has to recall it. Explain the symbol where it first matters and wherever the chart's meaning needs it; once it is established within a run of slides, the name alone is enough.

**Details:**

- **Say a figure's labels in its description, short equations included** ("the mean, where mu equals 190"). A label the description leaves out is heard as a stray line in the Word companion. Labels that a plot shows only by default are still left out ([F4](#f4)).
- **Terms need the same care as symbols.** A box labeled mediator or moderator means little to a student meeting the idea for the first time; say what each does ("a mediator, which carries part of the effect of x on y").
- **Never refer to something the listener hasn't been told:** "a diagram of the two roles" assumes they know which two.

**Evidence:** inferred from edits, then confirmed (terms: the instructor's blind review of drafts).

<a id="f18"></a>

### F18. Introduce notation progressively

**Notation is explained a few times before it is used alone.** Within the context of the expectations of the course ([course level and prior knowledge](house-style-template.md#the-course-and-its-students)), assume a listener who doesn't yet know the standard notation and needs to learn it, but doesn't need reminding every time. We found three stages work, in figure descriptions and equation readings alike:

1. **Name only** until the slides introduce the symbol: "the denominator is the standard error".
2. **Name and symbol together** at the introduction and for the next two or three *spoken* mentions: "standard error, denoted SE, equals …".
3. **Symbol alone** after that.

**Details:**

- Count what is heard. A decorative repeat doesn't count; visible slide text does (a slide title reading Standard Error (SE) is a pairing).
- Pair the name and symbol again after a long stretch with no spoken mention, and at the first mention in each new lecture or worksheet.
- A new form of the symbol (squared, a new subscript) gets one gloss on first use if it means something new.
- Where both cases of a letter appear together, say "capital N" and "lowercase n" every time.
- In a document whose equations are live math (the Word companion, or knitted HTML), the pairing has to appear in the text (a slide's words, a symbol key, a figure description) before the first equation that uses the symbol alone.
- Whether to state a letter's case on its first mentions even where the other case never appears, and whether common terms are written in lowercase, are house-style choices ([letter case](house-style-template.md#letter-case)).

**Evidence:** our practice, worked out from how we revised descriptions over several lectures; the guidance for equation readings is newer and still being refined.

---

## Voice

<a id="f19"></a>

### F19. Keep the teaching voice

**Write the way the instructor talks in class.**

> "The data follows a normal (ish) distribution"

A description written in the voice of a journal article is a different lecture from the one sighted students attend.

**Details:**

- **Keep the small words that paint the picture.** Articles and labels make a description easier to follow by ear, even when they make it longer: "an arrow labeled a runs from x up to m", not "arrow a from x to m"; "box x at the lower left"; "y on the vertical axis"; "black circles show cases where z equals 0". Clarity beats brevity, and two short sentences beat one long one.

- **Describe; don't instruct.** A description says what the figure shows, never what the student should do with it ("look at", "notice", "click"). Words the figure itself shows, such as a task's directions in a screenshot, are quoted when students need them for the task.

**Evidence:** our practice; the small words inferred from edits, then confirmed (the instructor's blind review of drafts); describing rather than instructing from a test run (December 2026).

---

## How to check and deliver alt text

Write every description into the source file where possible: the .pptx for slides, or the chunk's `fig.alt` option in an R Markdown file. From there it reaches every file made from the source, as described at the start of this chapter; PowerPoint itself is not a reliable way for a screen-reader user to hear descriptions. For a worksheet's PDF, the same text is reused when the PDF is remediated ([R Markdown worksheets](rmarkdown.md)). Every file we post is made accessible, each designed for different readers. Students choose the format that works for them.

When checking the work:

- **Accessibility checkers undercount the work.** The checkers built into PowerPoint and Acrobat, and those in learning management systems (Canvas Ally, for example), check that alt text exists, not whether it describes anything. Many count "image.jpg" as completed alt text. One of our lecture decks reported alt text on 112 of 112 images, but contained no real descriptions at all.
- **Raw counts can overstate the work.** Many objects flagged as missing alt text aren't figures. Shapes and text grouped for an animation are just text once ungrouped, and need no description. The pieces of one figure share one description, and repeats across a build are usually decorative. Count distinct figures, not objects, before estimating the job.

## Untested or open

Our rules are based in part on limited [testing](../observations/README.md). We summarize open and untested items here, so they are not mistaken for settled practice.

- **The slide PDF has been heard only with VoiceOver in Preview.** How NVDA and JAWS read it is inferred from its tags.
- **Only NVDA (with PowerPoint and Word) and VoiceOver (with Preview, Word, Safari, and RStudio) were tested.** JAWS and other combinations may behave differently.
- **A table marked decorative** is left out of the PDF's tags. Whether a screen reader skips it in PowerPoint itself is untested (F10, F12).
- **Header cells in the PDF** were confirmed in the file's tags, not by ear (F12).
- **Prompt slides:** how much to describe when the class is being asked what it notices remains a judgment call (F5).
- **LaTeX sources (.tex, Beamer):** descriptions belong in the source there too (`\includegraphics[alt={…}]`), but we haven't built or tested that route; see [Beamer](beamer.md).
- **Alt text length:** we were advised that some screen readers and formats cut off alt text beyond about 250 characters; we have not observed it (F2).

## Retired IDs

None. A dropped rule's ID is listed here and never reused.
