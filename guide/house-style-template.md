# House style template

A **house style** captures instructor- and course-specific choices about wording, notation, and format that apply to all student-facing content: alt text, text transcribed onto slides, and a companion document if applicable. 

It can be used as instructions for an [AI assistant](../ai-assistant/README.md) or as a reference for an instructor keeping a consistent style. It supplements the general rules for describing [figures](figures.md) and [equations](equations.md). The rules cover what accessibility standards such as WCAG require and what a student learning through a screen reader needs, so they take precedence: where an entry here conflicts with a rule, the rule applies. To override a rule for your course, say so in your house style, naming the rule and the reason.

**You don't need to fill it in to start.** Every entry has a default that is a complete starting point, including whether any student needs a text-only version (*Students who use a screen reader*): no, until you know of one. Only the files you post depend on that answer, so an AI assistant asks it when it hands back its first pass, if you haven't said. It works from the defaults, then tells you which ones shaped its drafts, so you can decide what to change.

**This is a form.** Copy this file and fill in each entry's **My choice**. To accept the default, write *default*. **Evidence** is optional: fill it in when a choice comes from information beyond your preference (a test, a listener's request, a pattern in your edits), or to record changes during the semester. If you are working with an AI assistant or scripts, write *not applicable* for an entry that doesn't apply, so your house style keeps the same headings. For one course's filled-in version, see [house-style-example.md](house-style-example.md). The Word companion's converter reads the companion entries from this form when it is saved as `house-style.md` beside your decks or in a folder above them ([settings](../tools/README.md#settings)), so keep the headings and the field names as they are.

We recommend:

- **Fill in what you already know at the start of the semester.** Anything left blank takes its default. Settling the style early minimizes the small changes an instructor has to make to drafted text.
- **Update it as you go.** Deciding up front only covers what you can anticipate. Record a choice when you make it, and list anything undecided under *Open questions*. Set a regular checkpoint, such as after each week's materials are posted, to look for patterns in your edits: a word you keep replacing, a correction you make every week. Note the evidence for each update (see [where each rule comes from](README.md#where-each-rule-comes-from)), so you can review the reasoning later.

To fill in, use, and update a house style with an AI assistant, see [setting up a course](../ai-assistant/semester-setup.md), or, for one that can only chat, [working in the chat](../ai-assistant/README.md#working-in-the-chat-only).

---

## The course and its students

These entries describe the course rather than record a choice, so each has **My course** in place of a choice and evidence.

### Course level
- **Question:** what level is the course?
- **Options:** introductory undergraduate; advanced undergraduate; introductory graduate; advanced graduate; other (say what).
- **Where it matters:** with prior knowledge, it sets how much a first description explains ([F2](figures.md#f2)) and when notation needs introducing ([F18](figures.md#f18)).
- **Default:** inferred from the materials, and stated to the instructor; when unclear, introductory undergraduate, so first descriptions explain more rather than less.
- **My course:** ______

### Prior knowledge
- **Question:** beyond the general background of students at this level, what can students be assumed to know when the course starts: about its subject, its notation, the kinds of figures it uses, and any software or programming language?
- **Where it matters:** how much a first description explains ([F2](figures.md#f2)) and when notation needs introducing ([F18](figures.md#f18)) both depend on what students already know. Record only what holds at the start of the course; don't track what students learn during the semester here.
- **Default:** no prior knowledge of the course's subject, its notation, or the kinds of figures it uses, beyond the general background of students at the course's level. List what students do already know.
- **My course:** ______

### Programming language
- **Question:** what programming language, if any, do students read or write code in?
- **Options:** R; Python; Stata; another (name it); several (name each); none.
- **Where it matters:** code on slides and in worksheets is marked where it begins and ends, and the marker can name the language (*Code in the companion document*). Program output that prints as a table (regression coefficients, model estimates) can become a real table in the companion; naming the language lets the line before it say whose output it is, and keeps one language's output from being read as another's (the converter recognizes R's output so far, [tools](../tools/README.md#settings)).
- **Default:** none, unless the materials show code: then the language of that code.
- **My course:** ______

### Students who use a screen reader
- **Question:** do you expect any student to need a text-only version of the course materials? This is sometimes an accommodation for a student who uses a screen reader. If you don't know yet, answer no, and change it if a request comes.
- **Options:** yes; no.
- **Where it matters:** every posted file needs descriptions and structure either way, because an accessible PDF is the baseline for every student. If yes, the Word companion ([E3](equations.md#e3)) and *The companion document* entries apply, and defaults about how a listener hears the materials are best confirmed with that student. If no, write *not applicable* for the companion entries and keep the defaults for the rest. If a student who uses a screen reader joins the course later, change the answer and fill in the companion entries then.
- **Default:** no. If you're not sure, answer no; a text-only version can be built later, from the finished decks.
- **My course:** ______

### Posting the PowerPoint
- **Question:** besides the accessible PDF, do students get the PowerPoint file itself?
- **Options:** the PDF only; the PowerPoint too. A deck can differ from the course: say so when you start it.
- **Where it matters:** a posted PowerPoint is read as it is, so its animations, speaker notes and object names reach students; a separate copy to post is prepared as [Ship](slides.md#ship) step 7 says, and the teaching copy keeps its builds. With the PDF only, those steps are skipped.
- **Default:** the PDF only.
- **My course:** ______

---

## Language

### Spelling variety
- **Question:** which variety of English (or other language) do descriptions use?
- **Options:** American; British; Canadian; Australian; other.
- **Where it matters:** consistency across a document; a screen reader pronounces variants identically, so this is about the written record and searchability.
- **Default:** American English, unless the materials use another variety: then that one.
- **My choice:** ______
- **Evidence:** ______

### Preferred terms and synonyms to avoid
- **Question:** what technical terms does the course use, and which terms should be avoided?
- **Options:** list each term with the synonyms not to use (for example: normal distribution, not bell curve; vertical axis, not y-axis).
- **Where it matters:** a student who only hears descriptions learns the vocabulary the descriptions use. A synonym teaches a different vocabulary to listening students.
- **Default:** the terms the materials already use, with no new synonyms.
- **My choice:**

  | Use | Not |
  |---|---|
  | ______ | ______ |
- **Evidence:** ______

### Terms for disability and assistive technology
- **Question:** how do course materials refer to students who use assistive technology?
- **Options:** functional terms (screen-reader user, listener); identity-first (blind students); person-first (students with visual impairments). Preferences vary by community and by person.
- **Where it matters:** instructions and notes for students; follow an individual's own preference when writing about them.
- **Default:** functional terms (screen-reader user, listener); for a specific person, their own preference.
- **My choice:** ______
- **Evidence:** ______

---

## Punctuation and symbols

### Quote marks and colons
- **Question:** how should quote marks appear in descriptions, slide text, and the companion's prose? In the companion's sentences, are quote marks and colons kept? (Note: code keeps straight quotes so it runs when pasted, [slides, stage 2](slides.md#2-plan).)
- **Options:** for quote marks, keep them as typed; keep to a minimum (removed from the companion, and avoided in new text); curly; straight; match the surrounding document. For colons in the companion's sentences, keep them; turn them into commas or drop them (colons in names, code, and headings stay).
- **Where it matters:** screen readers may announce quote marks and colons aloud, depending on settings.
- **Default:** in the companion, quote marks and colons stay as typed, so it says what the slides say. In new descriptions, use a plain phrase where one works (a red distribution labeled Before, not the red "Before" distribution).
- **My choice:** ______
- **Evidence:** ______

### Symbols, signs, and numbers
- **Question:** in alt text, should symbols be written as glyphs (±, −3, =, %) or spelled out (plus or minus, negative 3, equals, percent)?
- **Options:** spell out everything; spell out only signs that are read unreliably; use glyphs (alt text only: a written reading of an equation always uses words).
- **Where it matters:** whether a screen reader announces a glyph depends on the program and its punctuation setting. A hyphen used as a minus sign may be read as dash, a leading decimal point may be dropped, and function parentheses (P(A)) may not be read. In a written reading of an equation, every symbol has to become words ([E8](equations.md#e8)); the choice here is which words.
- **Default:** spell out every symbol and sign (plus or minus, negative 3, equals, percent), taking the safest screen-reader reading every time.
- **My choice:** ______
- **Evidence:** ______

### Large numbers
- **Question:** how are numbers of 1,000 or more written in text meant for listening?
- **Options:** leave numbers as typed, with their commas; digits without commas; a word for the magnitude for round numbers (140 thousand); exact whole numbers in words; leave visible slide text as it is and convert only the companion document and alt text.
- **Where it matters:** depending on its punctuation setting, a screen reader may read 140,000 as 140 comma 000, and some voices read a four-digit number like a year. Code, program output, and equations should keep their digits.
- **Default:** in the companion, keep numbers as typed, commas included. In new descriptions, round or approximate numbers take a word for the magnitude (about 140 thousand), and exact numbers drop the thousands comma. If a student uses a screen reader, ask whether the commas get in the way.
- **My choice:** ______
- **Evidence:** ______

### Punctuation and notation in visible slide text
- **Question:** should slide text minimize parentheses, colons, superscripts, and similar notation for listeners?
- **Options:** minimize; avoid; leave as written.
- **Where it matters:** these are voiced or skipped by screen readers (a superscript 2 may not be read as squared), but writing everything in words costs sighted students the notation.
- **Default:** minimize punctuation and notation, but don't avoid it: keep the notation sighted students need to see.
- **My choice:** ______
- **Evidence:** ______

### Greek letters and other symbols in slide text
- **Question:** do Greek letters in ordinary slide text get their names written beside them, for students learning the notation?
- **Options:** never; on first use; always.
- **Where it matters:** not for the screen reader: in our testing NVDA read inline Greek letters correctly ([E15](equations.md#e15)). Writing the name may still help students learning the notation ([E10](equations.md#e10)); test with the screen readers your students use.
- **Default:** no name written beside the symbol; introduce the symbol with its name in the text as the notation is introduced ([E10](equations.md#e10)).
- **My choice:** ______
- **Evidence:** ______

---

## Notation and naming

### Reading structure aloud
- **Question:** in a written reading of an equation, how are fractions, roots, groups, subscripts, powers, and accents said?
- **Options:** ClearSpeak, a published style for speaking math, which MathCAT also offers and which says grouping parentheses aloud, "open paren … close paren" (Frankel, L., Brownstein, B., Soiffer, N., & Hansen, E. G. (2016). *Development and initial evaluation of the ClearSpeak style for automated speaking of algebra* (ETS Research Report No. RR-16-23). [doi:10.1002/ets2.12103](https://doi.org/10.1002/ets2.12103)); a student's own preferred style; or your own conventions, such as short fractions and roots as divisions ("sigma divided by the square root of n"), long or nested ones as "a fraction where the numerator is … and the denominator is …"; groups marked in words ("v sub i minus mu, all squared"; "all of a plus b, times c") only where the order of operations doesn't already give the grouping; "end of the square root" every time, or only where nothing else shows where the root stops; subscripts as "sub" ("beta sub 1").
- **Where it matters:** a listener hears a reading once, so it has to show where each part starts and stops ([E9](equations.md#e9)). Keeping to one style lets students learn its cues, and matching the style of the student's math add-on makes written readings sound like the live math they hear.
- **Default:** the conventions in the options' last example: short fractions as divisions, long ones as "a fraction where …", and groups marked with "all squared" and "all of". If a student uses a screen reader, their preferred style, which may be the one their math reader uses.
- **My choice:** ______
- **Evidence:** ______

### Abbreviations and units
- **Question:** which abbreviations are written in full (degrees of freedom, not df; standard deviation, not SD), and how are units written?
- **Where it matters:** abbreviations are read letter by letter or mispronounced; a listener can't see that df is an abbreviation, and may not connect a reading of SD with standard deviation even when they know the concept. Like notation, an abbreviation can be paired with its full term for its first few mentions and then used alone ([F18](figures.md#f18); [E10](equations.md#e10)).
- **Default:** write the full term at first, paired with its abbreviation for the first few mentions, then the abbreviation alone, as for notation ([F18](figures.md#f18); [E10](equations.md#e10)).
- **My choice:** ______
- **Evidence:** ______

### Letter case
- **Question:** where both cases of a letter appear together, descriptions say the case every time ([F18](figures.md#f18)). Beyond that, when do they say capital or lowercase? And are common terms written in lowercase (standard error) whatever capitals a slide title uses?
- **Options:** for letters, state the case on the first few spoken mentions of a letter that is standard notation, even where the other case never appears, and again in each new lecture or worksheet; or only where both cases appear. For terms, lowercase; or as on the slide.
- **Where it matters:** N and n, or X and x, often mean different things and sound identical, and a student learning the notation may not know which case is standard.
- **Default:** for standard notation, the name first and then the case, on the first few mentions ("Pearson's r, where r is written in lowercase"; "the mean, mu, written as the lowercase Greek letter"), dropped once the notation is established; common terms in lowercase. Where both cases of a letter appear together, the case is said every time ([F18](figures.md#f18); [E9](equations.md#e9)).
- **My choice:** ______
- **Evidence:** ______

---

## Code

### Code shown on slides
- **Question:** what happens to console prompts and output markers when a code screenshot becomes text?
- **Options:** drop input prompts (R's `>` and `+`, Python's `>>>`) and keep the output markers students will see when they run the code (R's `[1]`); keep everything exactly as shown; drop both.
- **Where it matters:** stripped characters change what is pasted and run; keeping a record of what was dropped lets someone check or restore it.
- **Default:** drop input prompts, keep the output markers students will see when they run the code, and log what was dropped.
- **My choice:** ______
- **Evidence:** ______

---

## The companion document

These entries apply only if a student uses a screen reader (see *Students who use a screen reader*); otherwise write *not applicable*.

### How close to the slides
- **Question:** does the companion follow the slides line by line, or read as a document on its own?
- **Options:** close to the slides (repeated text, tables, and figures written on every slide that shows them, in the slides' wording and signs); balanced (things said once, in the slides' order and words, with a line pointing back to anything repeated); reads on its own (balanced, with one heading for slides that share a title, and connecting sentences the instructor approves).
- **Where it matters:** every student already has the PDF, which follows the slides closely. A close companion lets a listener follow along line by line; one that says things once is shorter, and easier to listen to straight through. In a close one, signs are typed as on the slide, and a screen reader may skip some of them; negative numbers keep their word. Compare the finished document with the slides for anything missing.
- **Default:** balanced. This entry sets several of those below it (slide headings, labels and values, short math and signs); a choice written in one of them wins.
- **My choice:** ______
- **Evidence:** ______

### Code in the companion document
- **Question:** how is a listener told where code begins and ends?
- **Options:** spoken markers (Begin code block. / End code block., or with the language named: Begin R code block.); a heading.
- **Where it matters:** code has to be marked where it begins and ends ([the Word companion](word-companion.md#what-goes-in-the-word-companion)), because a monospace style is invisible to a listener; the choice is how.
- **Default:** spoken markers: Begin code block. and End code block.
- **My choice:** ______
- **Evidence:** ______

### Program output that is a table
- **Question:** in the companion document, does output that prints as a table (regression coefficients, ANOVA tables, model estimates) stay as code text, or become a real table?
- **Options:** keep it as code; make it a real table, with a lead-in line saying so; both.
- **Where it matters:** a screen reader reads printed output line by line, with the columns run together; a real table can be read cell by cell with its headers.
- **Default:** a real table, with a lead-in line saying so. Confirm with the student.
- **My choice:** ______
- **Evidence:** ______

### Slide numbers and headings
- **Question:** does each slide get a heading in the companion document, does it carry the slide number, and which slides with the same title share one heading?
- **Options:** a heading for every slide, with its number and title (Slide 37: …); headings only where the title changes; headings only at section breaks. A build (slides with the same title, each keeping everything on the slide before) can have a heading for each slide, or share one (Slides 37 to 40); slides can also share one whenever the title repeats.
- **Where it matters:** headings are how a screen-reader user moves through a long document. Slide numbers let a listener talk about the same slide as classmates ([P7](principles.md#p7)), but if the deck taught from has slides the posted files don't, the numbers drift from what is on screen. Sharing a heading whenever the title repeats makes a shorter document to listen to straight through, but a listener can no longer name each of those slides by its number. This is a question for the student.
- **Default:** every slide gets a numbered heading matching the PDF's page numbers (Slide 37: …), builds included, so a listener can find and refer to the same slide as classmates. Under each heading in a build is what that slide adds, or a line saying there is nothing new.
- **My choice:** ______
- **Evidence:** ______

### Figures in the companion document
- **Question:** how does a listener tell a figure's description from the slide text around it?
- **Options:** a lead word before each description (Figure., Image:); a heading for each figure; no marker.
- **Where it matters:** in the companion, a description sits in the flow of the slide's text. Without a marker, a listener can take a description of what is shown for something the slide says.
- **Default:** a lead word, Figure., before each description.
- **My choice:** ______
- **Evidence:** ______

### Speaker notes in the companion document
- **Question:** does the companion include the deck's speaker notes?
- **Options:** leave them out; include them after each slide's text, marked (Notes:); include only notes written for students.
- **Where it matters:** speaker notes often hold the instructor's reminders and review notes rather than content for students, but some instructors write them as a script students would benefit from. Anything included is posted, so it needs the same review as slide text.
- **Default:** leave them out.
- **My choice:** ______
- **Evidence:** ______

### Short math and signs in the companion's text
- **Question:** in the companion's sentences, which short math becomes words, and how are subscripts, superscripts, and signs such as × written? In its sentences and tables, how are negative numbers, comparison signs, plus or minus (±), the tilde, arrows, check marks, and ranges written?
- **Options:** a symbol or two stored as an equation becomes words, as [E17](equations.md#e17) recommends (mu, beta sub 1, alpha = 0.05), or only single symbols do; Greek letters typed as ordinary text stay symbols, or become words too; subscripts, superscripts, and × as words (beta sub 3, R squared, a times b), or as on the slide; in sentences and tables, comparison signs, plus or minus, the tilde, arrows, and check marks as words (fewer than 5, 190 plus or minus 6.5, about 13%, H1 supported) and ranges with to (0.89 to 1.18, ages 18 to 44), or as on the slide; negative numbers with the word (negative 0.32), or as typed.
- **Where it matters:** Word announces the start of each equation, which helps for a full equation and interrupts the sentence for a single character ([E17](equations.md#e17)). A subscript or superscript typed as text may not be announced, so beta sub 3 can be heard as beta 3, and R² as R 2. Depending on the punctuation setting, a screen reader may skip or misname a sign such as <, ~, or →, and may read the dash in a range (18–44) as dash or minus. A hyphen before a number may be read as dash, and a minus sign may be skipped, so −0.32 can be heard as 0.32. Code is unaffected.
- **Default:** in sentences, a symbol or two stored as an equation becomes words, and subscripts, superscripts, and × are written as words (beta sub 3, a times b); in sentences and tables, comparison signs, plus or minus, the tilde, arrows, and check marks are written as words, ranges with to, and negative numbers with the word (negative 0.32).
- **My choice:** ______
- **Evidence:** ______

### Lists and bullets
- **Question:** are bullets kept, or turned into plain paragraphs or indents?
- **Options:** real bulleted lists, nested as on the slide; indents; plain paragraphs. Numbered steps as numbered lists either way.
- **Where it matters:** screen readers announce bullets and list levels, which some listeners find noisy; but real lists tell a listener how many items are coming and let them refer to a point by its place. Indents carry no structure a screen reader can report.
- **Default:** real bulleted lists, nested as on the slide; numbered steps as numbered lists. Confirm with the student.
- **My choice:** ______
- **Evidence:** ______

### Labels and values
- **Question:** where a slide puts a label on its own line above its value or sentence (a percentage above what it counts, a hypothesis label above the hypothesis), does the companion join them? Where a symbol key sets a symbol beside its meaning, are they joined too?
- **Options:** join them into one line, with a linking word for a symbol and its meaning (n means sample size); keep the slide's line breaks.
- **Where it matters:** a screen reader pauses at each line, so a number on one line and its meaning on the next can sound like two separate items.
- **Default:** join them into one line; a symbol and its meaning joined with means.
- **My choice:** ______
- **Evidence:** ______

---

## Visual conventions

### Table palette
- **Question:** what colors and alignment do tables use?
- **Where it matters:** header rows and columns are always marked as headers, whatever their color ([F12](figures.md#f12)), and color must never be the only signal ([F15](figures.md#f15)).
- **Default:** none: tables keep their existing colors, with header rows marked as headers and the contrast checked.
- **My choice:**

  | Element | Fill | Text |
  |---|---|---|
  | Column headers | ______ | ______ |
  | Row headers | ______ | ______ |
  | Totals | ______ | ______ |
- **Evidence:** ______

### Plot colors
- **Question:** which colorblind-safe palette do figures use, and what second cue tells groups apart besides color? (Both are required by [F15](figures.md#f15); the choice is which.)
- **Options:** a palette designed for color-vision deficiencies (Okabe-Ito, viridis, ColorBrewer's colorblind-safe sets), black and gray, or your institution's or your own colors, checked and adjusted for color-vision deficiencies; as the second cue, point shape, line type, or direct labels.
- **Where it matters:** color must never be the only signal ([F15](figures.md#f15); WCAG 1.4.1), and a description can name a group by its shape or line as well as its color. Check that pale colors still stand out from the background for thin lines and small points.
- **Default:** Okabe-Ito, with point shape or line type as the second cue.
- **My choice:** ______
- **Evidence:** ______

### Images from popular culture
- **Question:** when a slide uses a meme or a still from a film or show, does the description name its source?
- **Options:** name the source, then what it stands for; describe only what it stands for.
- **Where it matters:** the source is often part of the joke or the reference.
- **Default:** name the source, then say what it stands for.
- **My choice:** ______
- **Evidence:** ______

---

## Course decisions beyond the template

Choices the course makes that this form has no entry for, such as how screenshots of articles are handled or which text colors pass on the slide colors. Give each a heading of its own, with **My choice** and **Evidence**. The Word companion's converter doesn't read this section.

---

## Open questions

List decisions not yet made, so no one treats them as settled:

- ______
