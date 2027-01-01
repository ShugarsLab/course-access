# Equations in teaching materials

This chapter provides guidance on how to make the equations in course materials reach a student who uses a screen reader. We derived most of these rules from one graduate-level quantitative methods course, and refined them each week from edits and from listening with a screen reader.

We've aimed to keep this guidance general. Choices that are more subjective, such as the exact words for a symbol or sign, are kept in a separate house style. See the template, [house-style-template.md](house-style-template.md), and the worked example: [house-style-example.md](house-style-example.md).

This chapter serves as a detailed reference for an [AI assistant](../ai-assistant/README.md) to follow or for an instructor to look things up. The [principles](principles.md) (P2 and P9) provide more detail, and [how screen readers read course materials](screen-readers.md#math-formats-and-where-they-are-read) explains the math formats named here and how well each is supported today. The rules apply to [slides](slides.md) and [R Markdown worksheets](rmarkdown.md), but most of them are about slides, because PowerPoint's equations are the harder case. The table below says which rules apply where. Rules are numbered E1, E2, … so they can be referenced.

## Learning from equations while using a screen reader

Equations are teaching material. Students are learning the notation as well as the result, so equations should be navigable when possible and notation should be progressively introduced (E10).

**Live math first.** Wherever a format can store an equation as math (Office Math in PowerPoint and Word, MathJax in knitted HTML, MathML in a tagged PDF), keep it that way and let the screen reader's math support read it (E1). A written reading is the fallback, for the places math can't go.

### What to do with each kind of equation

| Where the equation is | Live math or a written reading? | Rules |
|---|---|---|
| Made with PowerPoint's equation tool | Live math, with no alt text | E3 to E6 |
| A picture of an equation, in any material | Convert to live math; a written reading only if conversion isn't possible | E2; E7 to E11 |
| Part of a figure or a group on a slide | Covered by the figure's description | E12 to E14 |
| A symbol or two inside a sentence on a slide | Ordinary text on the slide; words in the Word companion | E15 to E18 |
| Quoted in a figure description, `fig.alt`, or narration | A written reading, because alt text can't hold math | E7 to E11 |
| A display equation in R Markdown | Live math in the HTML; a written reading in the knitted PDF | E7 to E11; [R Markdown, step 4b](rmarkdown.md#4b-sort-what-autotag-called-a-figure) |
| In a PDF with no source file: a reading, or slides | A written reading, as the equation's alt text; live math in a Word version, if you make one | E7 to E11; [readings](readings.md), [PDFs of slides](slide-pdf.md) |
| Inline math in R Markdown | Live math in the HTML; text in the knitted PDF, with misread symbols fixed | [R Markdown, step 4d](rmarkdown.md#4d-fix-inline-symbols-a-screen-reader-would-misread) |

Where a written reading is needed, `tools/mathspeech.py` or an AI assistant can draft it, and the instructor reviews every one (E11). `mathspeech.py` also writes the Word companion's inline symbols as words (E17).

## Rules for equations

Each rule gives the rule itself, the reason, an example where one helps, any details or exceptions, and an **Evidence** line saying where it comes from, using the labels in [where each rule comes from](README.md#where-each-rule-comes-from). Each section opens by saying which materials it applies to.

### Rule index

| ID | Rule | Section |
|---|---|---|
| [E1](#e1) | Keep equations as live math | Live math first |
| [E2](#e2) | Convert pictures of equations to live math | Live math first |
| [E3](#e3) | Post a Word companion with live equations | Getting equations to a listener |
| [E4](#e4) | Leave PowerPoint's own equations without alt text | Getting equations to a listener |
| [E5](#e5) | Check PowerPoint's readings, and fix bad ones in the equation itself | Getting equations to a listener |
| [E6](#e6) | Don't Autotag a PDF that already has usable tags | Getting equations to a listener |
| [E7](#e7) | Read it aloud before saving it | Writing a spoken reading |
| [E8](#e8) | Spell out every symbol and operation | Writing a spoken reading |
| [E9](#e9) | Make the structure clear to a listener | Writing a spoken reading |
| [E10](#e10) | Introduce notation in stages | Writing a spoken reading |
| [E11](#e11) | Check every reading against the equation | Writing a spoken reading |
| [E12](#e12) | An equation inside a group gets no reading of its own | Equations inside figures and groups |
| [E13](#e13) | Leave annotations separate from equations | Equations inside figures and groups |
| [E14](#e14) | Rebuild equations built from separate pieces | Equations inside figures and groups |
| [E15](#e15) | Leave symbols in the sentence on the slide | Symbols inside sentences |
| [E16](#e16) | Type the Greek letter, not a look-alike | Symbols inside sentences |
| [E17](#e17) | In the Word companion, a lone symbol becomes words | The Word companion |
| [E18](#e18) | Put the name-and-symbol pairing in the companion's text | The Word companion |
| [E19](#e19) | Confirm that a checker counts equations | Tools and formats |
| [E20](#e20) | Check equations as PowerPoint draws them | Tools and formats |

---

## Live math first

These rules apply to any material.

<a id="e1"></a>

### E1. Keep equations as live math

**Keep every equation as live math wherever the format can carry it, and write a spoken reading only where it can't.** Live math is an equation stored as math rather than as a picture or as words: Office Math in PowerPoint and Word, MathJax in knitted HTML, MathML in a tagged PDF. A screen reader with math support, such as NVDA with MathCAT, reads it and lets the listener move through it piece by piece. A written reading is heard once, at speed, and can be wrong. Don't add a reading on top of live math: in PowerPoint's PDF, that made a listener hear the same equation up to four times (E4).

**Details:**

- **A written reading is needed only** for an equation quoted in a figure description, `fig.alt`, or narration (alt text can't hold math), for a display equation in a knitted R Markdown PDF (it has no math markup), for an equation in a PDF that has no source file, and for a picture of an equation that can't be converted (E2).
- **A symbol or two inside a sentence is the exception in the Word companion,** where it becomes words rather than live math (E17).
- **A reading drafted by a script or an AI assistant is still a written reading:** `tools/mathspeech.py` drafts readings only for the cases above, and every one is reviewed (E11).

**Evidence:** found in testing ([NVDA with Word](../observations/README.md#nvda-with-word) and [VoiceOver with Preview](../observations/README.md#voiceover-with-preview-on-a-pdf-exported-from-powerpoint), October 2026); our practice.

<a id="e2"></a>

### E2. Convert pictures of equations to live math

**Replace a picture of an equation with a live equation rather than describing it.** This includes screenshots of equations typeset in LaTeX, a common way to get well-set math onto a slide, as well as scanned handouts and other people's slides. A picture holds no math for a screen reader to read, and its alt text can only be a reading, heard once.

**Details:**

- **In PowerPoint, type the LaTeX into the equation tool.** PowerPoint's equation editor accepts LaTeX (Equation tab, LaTeX format), so the source behind a LaTeX screenshot can usually be pasted in and converted to a live equation.
- **Leave room for it.** A live equation is often wider than the typed one it replaces, and some programs' previews can't draw it, so look at it in PowerPoint.
- **When a script or an assistant makes the change,** use `tools/live_equation.py`, which takes everyday LaTeX and builds the equation as PowerPoint does. An equation written into the file by hand opened in PowerPoint, and then the deck couldn't be saved.
- **An equation built from text boxes and a drawn line** is rebuilt too ([E14](#e14)).
- **From Keynote,** equations written in LaTeX with Keynote's equation tool came through our exports to PowerPoint as live PowerPoint equations (re-save the export first: [before you start](slides.md#before-you-start)).
- **For scans and PDFs,** math OCR tools such as MathPix can turn a page into editable math, which can then go into Word or PowerPoint.
- **If a picture can't be converted,** write a reading for its alt text (E7 to E11).

**Evidence:** our practice; PowerPoint's LaTeX input from published documentation (Microsoft); the deck that couldn't be saved, and equations that broke onto a second line, found by opening assistants' copies in PowerPoint for Mac (one lecture, December 2026).

---

## Getting equations to a listener

These rules are for slides: decks made in PowerPoint, or brought into it. For R Markdown, see the table above.

<a id="e3"></a>

### E3. Post a Word companion with live equations

**When a student uses a screen reader, post a text-only Word companion for each deck alongside the PDF, with each equation copied in as a live Word equation on its own line.** In our testing, NVDA in Slide Show read neither PowerPoint's own equations nor alt text written on them. It did read native Word equations with a math reader such as [MathCAT](https://github.com/NSoiffer/MathCAT), and the listener could move through an equation piece by piece (term, numerator, subscript) instead of hearing it once at speed. STEM accessibility specialists often provide math-heavy content in Word for this reason.

Word and PowerPoint use the same equation format, so nothing has to be retyped. The companion is built from the remediated slides (`tools/pptx2word.py` does this automatically); see [the Word companion](word-companion.md).

**Details:**

- **This goes beyond what accessibility standards require.** WCAG doesn't ask for it: the accessible PDF, which every student gets, is the baseline (E4 to E6). The companion is a format designed for listening, for a course with a student who uses a screen reader, and isn't needed in every class.

**Evidence:** found in testing ([NVDA with PowerPoint](../observations/README.md#nvda-with-powerpoint) and [NVDA with Word](../observations/README.md#nvda-with-word), October 2026); our practice.

<a id="e4"></a>

### E4. Leave PowerPoint's own equations without alt text

**Equations made with PowerPoint's equation tool get no alt text.** A PDF exported from PowerPoint with accessibility tagging on gives every equation a formula tag that carries PowerPoint's own spoken reading, and the math as MathML ([MathML in PDFs](screen-readers.md#mathml-in-pdfs)), whether or not anyone wrote alt text. Alt text on top of it repeats the equation: PowerPoint adds a second tag holding the authored reading, followed by its own reading again. Listening to such a PDF, we heard one equation up to four times. An equation with no authored alt text was read once.

**Details:**

- **Remove alt text carried over from older slides** before exporting the PDF. We used to write a reading as alt text for every standalone equation, and stopped after listening to the PDF.
- **This applies only to PowerPoint's own equations.** Equations with no native reading still need one written (E7 to E11).
- **We heard this with VoiceOver in Preview,** which reads the spoken reading, not the MathML. The LaTeX Project reports the same doubling with MathCAT in PDFs that carry both alt text and MathML, which supports the rule for other screen readers too.

**Evidence:** found in testing ([VoiceOver with Preview](../observations/README.md#voiceover-with-preview-on-a-pdf-exported-from-powerpoint), October 2026), and by inspecting the exported PDF's tags; our practice since. The doubling with MathCAT from published documentation (the LaTeX Project).

<a id="e5"></a>

### E5. Check PowerPoint's readings, and fix bad ones in the equation itself

**After exporting the PDF, read through each equation's reading, and where PowerPoint's reading is wrong, change how the equation is built, not its alt text.** With no alt text on PowerPoint's equations (E4), PowerPoint's own reading is the only one a PDF listener hears. It is written at export, so it can't be checked in PowerPoint itself, and it has defects of its own: a function name spelled out letter by letter ("l o g sub e"), and stray punctuation ("a. times b").

**Details:**

- **List the readings from the PDF.** `tools/pdf_audit.py --formulas` lists each one in full. A PDF checker that shows tag contents, or listening, also works.
- Build a function name such as log with the Equation tab's Function structure, so it is read as a word, not letter by letter.
- Set words inside an equation ("total effect") as normal text.
- Check how letters were entered where a reading inserts stray punctuation.
- **Check letters in PowerPoint's mathematical alphabet.** PowerPoint writes equation letters in a special mathematical alphabet (a mathematical italic μ, not the ordinary Greek μ), which screen readers cover less consistently.

**Evidence:** found in testing ([VoiceOver with Preview](../observations/README.md#voiceover-with-preview-on-a-pdf-exported-from-powerpoint), October 2026); our practice since.

<a id="e6"></a>

### E6. Don't Autotag a PDF that already has usable tags

**Do not run Acrobat's automatic tagging (Autotag) on a PDF that has usable tags.** Autotag discards PowerPoint's tags, including every equation's reading, and its own readings can drop part of an equation. On one deck it read a long fraction as "numerator, 1 plus 1 plus 1 plus 3 … end numerator" and stopped: the denominator, the equals sign, and the result were missing.

**Details:**

- **A knitted R Markdown PDF has no usable tags,** so it is Autotagged; check its equations afterwards ([R Markdown, step 4](rmarkdown.md#4-remediate-the-knitted-pdf)).
- **A publisher's tagged article** is another case for leaving tags alone: on one well-tagged article, Autotag dropped the sections two heading levels, made the author's name a heading, and tagged the title twice ([readings, step 2](readings.md#get-the-tags)).

**Evidence:** found by inspecting files (exported PDFs, Acrobat's readings, and a publisher's article; [test results](../observations/README.md#found-by-inspecting-files)).

---

## Writing a spoken reading

These rules apply only where live math isn't possible (E1): an equation quoted in a figure description, `fig.alt`, or narration; a display equation in a knitted R Markdown PDF; an equation in a PDF that has no source file; and a picture of an equation that can't be converted (E2). Written readings also help when judging PowerPoint's own readings.

A text version of an equation is read out exactly as written, so it has to be in spoken form already. Readings are student-facing text, so the course's [house style](house-style-template.md) applies to them too (spelling, preferred terms, quote marks).

<a id="e7"></a>

### E7. Read it aloud before saving it

**Write the equation the way the instructor would say it in class, then check it as a listener would hear it: once, in order, with no way to look back.** If it would confuse someone hearing it that way, rewrite it. Reading it aloud is the simplest check.

**Evidence:** our practice.

<a id="e8"></a>

### E8. Spell out every symbol and operation

**Never leave a glyph for the screen reader to interpret.** Whether a screen reader announces a symbol depends on the program and its punctuation settings, so words are the safe choice. For example:

| Instead of | Write |
|---|---|
| − (subtraction) | minus |
| −3 | negative 3 (a hyphen can be read as "dash," and the true minus sign is skipped at some settings) |
| ± | plus or minus |
| ≠ | not equal to |
| × or implied multiplication | times |
| x², 10⁻⁸, x⁴ | x squared, 10 to the power of negative 8, x to the power of 4 |
| = | equals |
| % | percent |
| P(A) = .31 | the probability of A is 0.31, or P of A equals 0.31 once P has been introduced ([E10](#e10)) (a leading decimal point can be dropped, and function parentheses aren't read) |

The exact words are a house-style choice ([symbols, signs, and numbers](house-style-template.md#symbols-signs-and-numbers)); what this rule requires is that every symbol becomes words. Numbers and symbols elsewhere in a figure description, outside a quoted equation, follow the house style.

**Evidence:** our practice; the punctuation problems were found in testing ([NVDA with PowerPoint](../observations/README.md#nvda-with-powerpoint), October 2026: parentheses, quote marks, and colons were voiced, and a superscript 2 was not read as "squared").

<a id="e9"></a>

### E9. Make the structure clear to a listener

**Say where each part of the equation starts and stops, so a listener hearing it once can follow it.** A sighted reader sees a fraction bar, a bracket, a subscript, or an accent at a glance; a listener only gets it if the reading says it. How to say each one is a house-style choice ([reading structure aloud](house-style-template.md#reading-structure-aloud)). Some examples, from our house style:

> Z = ((μ̄ − μ)√n) / σ
>
> "Z equals a fraction where the numerator is all of mu bar minus mu, times the square root of n, and the denominator is sigma."
>
> (vᵢ − μ)² → "v sub i minus mu, all squared," which keeps it distinct from vᵢ − μ², "v sub i minus mu squared"
>
> Σ(vᵢ − μ)² → "the sum of each v sub i minus mu, all squared," which keeps it distinct from (Σvᵢ)², "the sum of v sub i, the whole sum squared"
>
> 190 ± (1 × 6.5) → "190 plus or minus 1 times 6.5"

**Details:** whatever the style, three things are always said, because leaving them out changes the meaning.

- **Every boundary that matters:** where a fraction, root, or group starts, and where it ends if more of the equation follows ("e to the power of a plus b, end of the power, equals c"). After a short power or root, a comma is enough: "e to the power of a, plus b". The same goes for a long fraction, a log and an absolute value, except that a comma is always enough before an equals sign, which can't be part of them: "the denominator is 2, end of the fraction, minus q", but "the denominator is 2, equals 3". We avoid reading brackets aloud ("open paren … close paren") and use words instead: "all squared" after a group raised to a power, "all of" before a group that something multiplies, divides or subtracts, "a fraction where" before a fraction, and a comma where the part ends. Say nothing where the order of operations already gives the grouping, as in 190 ± (1 × 6.5). ClearSpeak, a published style for speaking math, makes other choices, such as saying the parentheses (Frankel, L., Brownstein, B., Soiffer, N., & Hansen, E. G. (2016). *Development and initial evaluation of the ClearSpeak style for automated speaking of algebra* (ETS Research Report No. RR-16-23). [doi:10.1002/ets2.12103](https://doi.org/10.1002/ets2.12103)).
- **Every subscript, power, and accent.** In a course where μ̄ is the sample mean and μ the population mean, a reading that drops the bar says the wrong thing.
- **The case, where capital and lowercase forms of the same letter appear together,** every time: "capital N samples of lowercase n observations." Whether to state a letter's case on its first few mentions when only one case appears is house style too ([letter case](house-style-template.md#letter-case)).

**Evidence:** our practice. The fraction style was adopted after reviewing a full week's readings written this way; the wording for groups ("all squared", "all of") is the instructor's preference and hasn't been tested with a listener. The accent problem was found in review, where an automatic reader had been dropping bars and hats, so the sample mean was read as the population mean.

<a id="e10"></a>

### E10. Introduce notation in stages

**Pair a symbol with its name a few times before using it alone.** A sighted student sees a symbol and its definition together on the slide. A listener needs the pairing spoken, and then needs to learn the symbol, not to be reminded of it forever.

1. **Name only,** until the slides or worksheet introduce the symbol: "the denominator is the standard error."
2. **Name and symbol together** at the introduction and for the next two or three *spoken* mentions: "the standard error, SE."
3. **Symbol alone** after that: "SE."

**Details:**

- Count what is heard: a repeated slide marked decorative doesn't count; visible slide text that pairs the two does.
- Pair them again after a long stretch with no spoken mention, and at the first mention in each new lecture or worksheet.
- Use the same name for a symbol everywhere: equation readings, figure descriptions, and any narration written for the listener.
- The figures chapter applies the same rule to descriptions ([F18](figures.md#f18)).

**Evidence:** inferred from edits, then confirmed.

<a id="e11"></a>

### E11. Check every reading against the equation

**Check every reading against the equation it reads, including readings carried over from earlier materials and readings drafted automatically.** `tools/mathspeech.py` turns short inline symbols into words for the Word companion (E17), and its readings of PowerPoint equations can serve as drafts for figure descriptions that quote an equation. The instructor reviews every one.

Look for a literal "/", a letter read as "times" inside a word or a name ("total times effect"), a digit right after ")" or a letter with no "squared" or "to the power of" before it, and any untranslated symbol. Then compare the reading against the equation itself. A reading that sounds smooth but puts the end of a root or fraction in the wrong place is worse than an awkward one that is correct.

**Evidence:** our practice.

---

## Equations inside figures and groups

These rules are for slides. In R Markdown, an equation drawn inside a plot is part of the plot, and its `fig.alt` covers it.

<a id="e12"></a>

### E12. An equation inside a group gets no reading of its own

**When an equation is part of something larger, the larger thing's description carries it.** This covers:

- symbols labeling parts of a chart (μ on one line, μ̄ on another);
- an equation built by hand from several pieces and grouped (E14);
- a group that contains math, which PowerPoint stores as a single equation object.

Describe the group like any other figure, and use the equation's spoken reading as raw material. Readings on the pieces as well would make the listener hear the same math twice.

**Details:**

- **In the PDF, the equations inside a group are still read after the description.** This can't be prevented from the slides (see *Untested or open*).

**Evidence:** our practice. In PowerPoint's Slide Show, NVDA read neither group alt text nor the pieces' equation text (found in testing, [NVDA with PowerPoint](../observations/README.md#nvda-with-powerpoint), October 2026), so in practice the description reaches the listener through the Word companion and the PDF. The repeat in the PDF was found in testing ([VoiceOver with Preview](../observations/README.md#voiceover-with-preview-on-a-pdf-exported-from-powerpoint), October 2026).

<a id="e13"></a>

### E13. Leave annotations separate from equations

**Don't group an equation with the labels and arrows that point at its terms** ("this is the intercept"). The equation stays a live equation, read by PowerPoint's own reading in the PDF and as math in the Word companion. The labels stay readable text, and the arrows can carry short narration that leads into the label they point at ([F16](figures.md#f16)).

**Evidence:** our practice.

<a id="e14"></a>

### E14. Rebuild equations built from separate pieces

**Rebuild an equation built from separate objects as one live equation.** Some equations are assembled from separate objects: a fraction bar drawn as a line with text boxes above and below it, or pieces placed side by side so that parts can be colored differently. A screen reader meets these as scattered fragments, such as a dangling "=" or a numerator with no denominator.

**Details:**

- **A rebuilt equation keeps any colors,** and reads as math in the Word companion.
- **If it can't be rebuilt,** group the pieces and describe the group as one equation (E12).
- `tools/pptx2word.py` rebuilds two common hand-built shapes automatically (a drawn fraction, and rows of equations with small pictures in the gaps) and lists each one for checking.

**Evidence:** our practice.

---

## Symbols inside sentences

These rules are for slides; for inline math in R Markdown, see the table above. A sentence such as "If μ̄ is more than 2 SE from μ, reject the null" can't carry alt text for its symbols. Alt text belongs to a whole object, and a reading on the text box would replace the whole sentence.

<a id="e15"></a>

### E15. Leave symbols in the sentence on the slide

**In the slides, leave the symbols in the sentence.** In our testing NVDA read Greek letters typed as ordinary text correctly, so "alpha (α)" on first use is not needed for the screen reader's sake. (It may still be good teaching; see E10.)

**Details:**

- **Leave Greek letters in the slides' own language.** In an English sentence they are symbols, not Greek words, and a screen reader that switches voices by language may say a letter marked as Greek the modern Greek way. Set another language only for a passage written in it.
- **Type a lone symbol as plain text, not as a one-character equation.** In PowerPoint's PDF, a one-character equation is announced as "start equation mu" in the middle of the sentence.

**Evidence:** found in testing ([NVDA with PowerPoint](../observations/README.md#nvda-with-powerpoint), October 2026: Greek letters with no language of their own were read correctly); the voice switching is inferred, not tested; the one-character equation in the PDF found in testing ([VoiceOver with Preview](../observations/README.md#voiceover-with-preview-on-a-pdf-exported-from-powerpoint), October 2026).

<a id="e16"></a>

### E16. Type the Greek letter, not a look-alike

**Use the Greek letter μ, not the micro sign that looks like it.** A mu typed on a Mac with Option-M is the micro sign, which NVDA's symbol list reads as "micro." Type the Greek letter from the Symbol menu or an equation instead. A letter copied out of an equation is a different character again, a mathematical italic one (𝜇): when retyping an equation's symbol as text (E15), use the plain Greek letter.

**Details:**

- **The same look-alike turns up in knitted PDFs,** where `\mu` comes through as the micro sign ([R Markdown, step 4d](rmarkdown.md#4d-fix-inline-symbols-a-screen-reader-would-misread)).

**Evidence:** published documentation (NVDA's symbol list); not yet checked by ear.

---

## The Word companion

These rules are for slides, in a course that posts a Word companion (E3): the companion is built from a deck. It carries the equations themselves, not their readings. Standalone equations are live Word equations on their own line, which the listener hears through the math reader and can explore. A group of pure equation pieces becomes one live equation; a group with words or drawn parts stays a figure description.

<a id="e17"></a>

### E17. In the Word companion, a lone symbol becomes words

**In the Word companion, a symbol or two inside a sentence (mu, beta sub 1, alpha = 0.05) becomes words.** Word announces the start of each equation. For a full equation that helps: it tells the listener they can step into the equation with the math reader. A symbol or two has nothing to explore, so there the announcement only interrupts the sentence. Full equations stay live math.

**Details:**

- **`tools/mathspeech.py` writes these words** for a short symbol with no structure (μ, β₁), and nothing longer. Anything with brackets after a letter, such as f(x), P(A) or N(0, 1), stays a live equation, however short: in words, a script would have to guess between "f of x" and "f times x". Full equations are left as live math for the screen reader's math support.

**Evidence:** found in testing ([NVDA with Word](../observations/README.md#nvda-with-word), October 2026).

<a id="e18"></a>

### E18. Put the name-and-symbol pairing in the companion's text

**Put the name-and-symbol pairing from E10 in the companion's text before the first equation that uses the symbol alone:** in slide text, a symbol key ("n means sample size"), or a figure description. Readings written as alt text don't reach the companion.

**Evidence:** our practice; found in testing ([NVDA with Word](../observations/README.md#nvda-with-word), October 2026).

---

## Tools and formats

These rules are for slides.

<a id="e19"></a>

### E19. Confirm that a checker counts equations

**When auditing a deck, confirm that the checker counts equations.** Many automated checkers never look at PowerPoint equations. The equation sits inside an "alternate content" wrapper that common software libraries skip, so a checker can report every object as handled while ignoring every equation. `tools/equations.py` counts them, gives the number of Formula tags the exported PDF should have, and with `--pdf` lists PowerPoint's reading of each beside a drafted one.

**Evidence:** our practice; found by inspecting files (our own decks).

<a id="e20"></a>

### E20. Check equations as PowerPoint draws them

**Check each equation in PowerPoint, not in another viewer:** the PDF is exported from PowerPoint, so its drawing is the one students see. Other viewers can draw an equation differently. A deck exported from Keynote has no picture of each equation to fall back on, so they draw the math themselves, sometimes wrongly (a hat or bar far above its letter, or a dotted circle). Once the deck is re-saved in PowerPoint ([before you start](slides.md#before-you-start)), they show PowerPoint's fallback picture instead, which can disagree with the equation itself: in one of our decks it showed i where the equation had j. After the re-save, each equation also sits in the "alternate content" wrapper that common software libraries skip ([E19](#e19)); the scripts in `tools/` read the XML and count the same equations before and after.

**Evidence:** our practice; one deck compared before and after the re-save (six equations), with the scripts, python-pptx and LibreOffice.

---

## Untested or open

- **PowerPoint's PDF with other screen readers.** Settled for VoiceOver with Preview: no alt text on PowerPoint equations (E4). NVDA with MathCAT, in Acrobat or Firefox, may read the PDF's MathML instead of PowerPoint's spoken reading, and could do better than what we heard ([MathML in PDFs](screen-readers.md#mathml-in-pdfs)); untested.
- **Equations inside described figures** are read again after the description in the PDF. Whether to accept that or work around it (for example, flattening the figure to a picture) is open.
- **Where an automatic draft can be trusted.** We treat one-symbol and flat equations (μ = 190) as safe to draft automatically and anything nested as needing a careful check. That line is a judgment, not a tested threshold.
- **PowerPoint's Normal view.** NVDA was tested in Slide Show only. Whether it reads PowerPoint's own equations, or their alt text, while a deck is open for editing is untested; NVDA's documentation suggests it doesn't read them as math.
- **Other screen readers.** Slides and Word were tested with NVDA; the PDF, the R Markdown HTML, and one equation in Word with VoiceOver. JAWS was not tested.
- **R Markdown HTML equations with NVDA,** and whether inline math stays within the sentence when read straight through; the inline-symbol fix for knitted PDFs has not been heard by a screen reader.
- **LaTeX sources (.tex, Beamer).** LaTeX's own tagging can write MathML into the PDF, which would make written readings unnecessary for knitted or LaTeX PDFs, but not yet from Beamer, and we haven't built or tested that route; see [Beamer](beamer.md).
- **Explaining what a symbol means.** A reading says "mu," not "mu, the population mean." Where meanings belong (the reading, the slide text, or a first-mention convention) is partly answered by E10 and [F17](figures.md#f17), and not settled.

## Retired IDs

None. A dropped rule's ID is listed here and never reused.
