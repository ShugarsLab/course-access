# House style: a worked example

This is the house style from our graduate quantitative methods course, filled in from [house-style-template.md](house-style-template.md). It has the template's sections and entries, in the same order and under the same headings, so each choice can be found where the template asks for it; the template has the questions and options. It is **one course's set of choices, not a set of defaults.** Some items are there because of the subject (statistics, taught in R), some because of what we learned listening with a screen reader, and some are our preference. Where a choice rests on more than our preference, its **Evidence** says why, using the labels in [where each rule comes from](README.md#where-each-rule-comes-from).

Items marked **(course preference)** are this course's preferences, often set at a listener's request. In the converter they are settings, not rules: other courses and other listeners may prefer otherwise. This style applies to all student-facing materials.

---

## The course and its students

### Course level

- **My course:** introductory graduate: a fast-paced survey of quantitative methods for social science students from several disciplines, taught in R, favoring breadth over depth.

### Prior knowledge

- **My course:** none. Students are assumed to start with no background in statistics or coding, so every kind of figure, every piece of notation, and R itself are new when students first meet them.

### Programming language

- **My course:** R.

### Students who use a screen reader

- **My course:** yes.

---

## Language

### Spelling variety

- **My choice:** American spelling: color, gray, labeled, centered, recognizable.

### Preferred terms and synonyms to avoid

- **My choice:**

  | Use | Not |
  |---|---|
  | normal distribution, normally distributed, a roughly normal distribution | bell curve, bell-shaped, or bell as a paraphrase of the shape (write not a single-peaked normal distribution, rather than not one bell) |
  | a stylized example (illustration data invented for a figure) | made-up |
  | Type I and Type II error, in the confusion matrix | Type 1 and Type 2 there (elsewhere, left as written) |

  The course teaches the term, and an informal synonym teaches a different vocabulary to the student who only hears the description. The Roman numerals support a visual mnemonic (the strokes in P and N), which the course pairs with a second, non-visual one.
- **Evidence:** a stylized example: inferred from edits, then confirmed.

### Terms for disability and assistive technology

- **My choice:** functional terms: screen-reader user, listener.

---

## Punctuation and symbols

### Quote marks and colons

- **My choice:** keep to a minimum. None in the companion Word document (removed when it is built). Write new descriptions without them where a plain phrase works: a red distribution labeled Pre, rather than the red "Pre" distribution. Apostrophes are unaffected. Where quotes remain, match the surrounding document. In the companion's sentences, colons become commas or are dropped; colons in names, code, and headings stay.
- **Evidence:** found in testing ([NVDA with PowerPoint](../observations/README.md#nvda-with-powerpoint), October 2026).

### Symbols, signs, and numbers

- **My choice:** spell out symbols in alt text, and take the safest screen-reader reading every time.
  - plus or minus, not ±
  - negative 3, not −3 or -3 (a hyphen can be read as dash, and the minus sign is skipped at some punctuation settings)
  - times or to the power of negative 8, never a bare x or ^
  - equals, percent, less than
  - r equals negative 0.7, not r = negative 0.7
  - the probability of squirrels is 0.31, not P(squirrels) = .31 (a leading decimal point can be dropped, and function parentheses are not read)

  Screen readers usually announce these glyphs, but whether they do depends on the program and its punctuation level, so words win.

### Large numbers

- **My choice:** numbers of 1,000 or more have no thousands commas in text outside code *(course preference)*. A screen reader may read 140,000 as 140 comma 000.
  - Round or approximate numbers take a word for the magnitude: 140 thousand, about 1.2 million.
  - Exact whole numbers are written out in words, without *and*: two thousand four hundred thirteen houses. Some voices read a four-digit number like a year, and *and* can sound like a decimal is coming.
  - Exact numbers with decimals, and table cells, are digits without the comma: 15784.332, 215000.
  - Applies to the companion document's prose, figure descriptions and alt text, and worksheet text outside code. Not to code, R output, tables made from R output, or equations. Visible slide text keeps its commas for sighted readers; the companion document converts it. Years and numbers under 1,000 are unaffected.

  Every number changed this way is listed for the instructor to check.
- **Evidence:** from a listener's feedback (long numbers were hard to follow).

### Punctuation and notation in visible slide text

- **My choice:** minimize, but don't avoid, in slide text and alt text. Use a plain phrase where one works, but keep notation sighted students should see: writing squared instead of a superscript 2 on a slide helps a listener and costs everyone else the notation. Alt text still spells symbols out (above).
- **Evidence:** found in testing ([NVDA with PowerPoint](../observations/README.md#nvda-with-powerpoint), October 2026: NVDA voiced parentheses, quote marks, and colons, and did not read a superscript 2 as squared).

### Greek letters and other symbols in slide text

- **My choice:** no spelled-out name in slide text: alpha (α) on first use isn't needed. In alt text, the name is still used, per *Symbols, signs, and numbers*.
- **Evidence:** that the screen reader doesn't need it was found in testing ([NVDA with PowerPoint](../observations/README.md#nvda-with-powerpoint), October 2026: NVDA read inline μ, σ, and α correctly).

---

## Notation and naming

### Reading structure aloud

- **My choice:** short fractions and roots as divisions, long or nested ones as "a fraction where the numerator is … and the denominator is …". A group raised to a power ends with "all squared" ("v sub i minus mu, all squared"). A group that something multiplies, divides or subtracts opens with "all of" and closes with a comma ("all of a plus b, times c"). Nothing is added where the order of operations already gives the grouping. "End of the square root" only where nothing else shows where the root stops; closing every fraction and root this way was too wordy. Subscripts as sub, powers as squared, cubed, or to the power of k.
- **Evidence:** our practice; the fraction style adopted after reviewing a full week's readings written this way. The wording for groups is the instructor's preference, not yet tested with a listener.

### Abbreviations and units

- **My choice:** degrees of freedom in words, not df, in prose and descriptions.

### Letter case

- **My choice:** for a letter that is standard notation, give the name first and then the case, on the first few spoken mentions even where the other case never appears (Pearson's r, where r is written in lowercase; the mean, mu, written as the lowercase Greek letter), with the name-and-symbol pairing of [F16](figures.md#f16) and again at the first mention in each new lecture or worksheet; then the letter alone. (Where both cases of a letter appear together, the case is said every time; that is F16 itself.) Common terms are written in lowercase (standard error), whatever capitals the slide title uses.

---

## Code

### Code shown on slides

- **My choice:** when a code screenshot becomes text, console prompts (`>`, `+`) and knitr's `##` are dropped, and R output keeps `[1]`. Whatever is dropped is recorded slide by slide beside the verbatim original, so it can be checked or put back.

---

## The companion document

These are the companion Word document's formatting choices. All are **(course preference)**.

### How close to the slides
- **My choice:** balanced, the template's default.

### Code in the companion document

- **My choice:** each block of R code or output starts with a paragraph, Begin R code block., in the Code style. When plain text follows, a paragraph, End R code block., closes it; no end marker is needed when a figure, an equation, a heading, or a table follows. *(course preference)*

### Program output that is a table

- **My choice:** R output that is a table becomes a real table in the companion (summary coefficients, anova tables, model estimates, named vectors), with a lead-in line, R output as a table, before it. Significance stars get their own column, and a column like Pr(>|t|) is headed p-value. The slides keep R's printed form. *(course preference)*

### Slide numbers and headings

- **My choice:** every slide gets a numbered heading: Slide 37: followed by the slide's title exactly as it appears on the slide, so the companion and the slides say the same thing. Repeated titles get a heading each. A build that adds to one slide gets one heading with a range, Slides 37 to 40. Section headings sit above them, and slide numbers are the posted PDF's page numbers. A listener can jump between headings, and can talk about point 3 on slide 37 with classmates. Keep slide titles short: each is heard once per slide.
- **Evidence:** from a listener's feedback. Replaces an earlier choice of no slide numbers.

### Figures in the companion document

- **My choice:** Figure. before each description, so it isn't heard as slide text.
- **Evidence:** our practice.

### Speaker notes in the companion document

- **My choice:** left out. The deck's notes hold the instructor's reminders and review notes, not content for students.
- **Evidence:** our practice.

### Short math and signs in the companion's text

- **My choice:** a symbol or two stored as an equation is written as words (mu, beta sub 1, alpha, y hat, alpha = 0.05); full equations stay live math. Subscripted symbols and the times sign are words in prose (beta sub 3, x sub k, a times b, not a × b), matching how equations are read. A Greek letter typed as ordinary text, with no subscript, stays a symbol. In sentences and tables alike, ranges are written with to (0.89 to 1.18, ages 18 to 44), negative numbers with the word (negative 0.32), and comparison signs, the tilde, arrows, and check marks as words ($34999 or less, fewer than 5, about 13%, safety up, H1 supported). Otherwise tables keep their symbols, and slide text and code are unchanged.
- **Evidence:** from a listener's feedback, after listening to a companion document together.

### Lists and bullets

- **My choice:** real bulleted lists, nested as on the slide, so a listener hears how many items are coming. Numbered steps stay numbered lists.
- **Evidence:** from a listener's feedback. Replaces an earlier choice of indents.

### Labels and values

- **My choice:** labels joined to what they introduce. Where a slide sets a label on its own line above its value or sentence (24% above "of respondents…", H1 above its hypothesis, a test's name above its result), the companion puts them on one line, so a listener hears them as one item rather than two. Reported statistics stay as text, not live equations. A symbol key is joined with means (n means sample size), which the converter does.

---

## Visual conventions

### Table palette

- **My choice:** on slides, all text centered (the Word companion is aligned left), with this palette:

  | Element | Fill | Text |
  |---|---|---|
  | Column headers | light blue #D6EAF8 | black |
  | Row headers | light peach #FBE3D6 | black |
  | Total row and column | light gray #F2F2F2, bold | black |
  | Body | white | black |
  | Cells already determined in a worked example | mid-gray #BFBFBF | black |

  The header row (and column, where there is one) is always marked as a header. Color is never the only signal.

### Plot colors

- **My choice:** the Okabe-Ito palette (built into R from version 4.0, `palette('Okabe-Ito')`), or black and gray, and never color alone: groups also differ by point shape or line type, named in the legend and the description. Thin lines and small points on white use only colors with at least 3:1 contrast (WCAG 1.4.11), which leaves out its orange, sky blue, and yellow.
- **Evidence:** published documentation (WCAG 2.2 success criteria 1.4.1 Use of color and 1.4.11 Non-text contrast).

### Images from popular culture

- **My choice:** name a meme's source where possible, then say what it stands for, in the teaching voice. The source is part of the reference.

---

## Open questions

- **The minus sign in the companion document's text and tables:** a true minus sign may be skipped at some punctuation settings, which would turn negative 0.307 into 0.307. Waiting on a listening test.
