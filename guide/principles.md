# Principles

*Start here.* This page summarizes the pedagogical principles behind everything in this guide, for instructors making content accessible for students using a screen reader.

The detailed rules that flow from these principles are in the [guide](README.md). Rules prefixed with F relate to [describing figures](figures.md), and rules prefixed with E relate to [equations](equations.md). The course's own choices (spelling, terms, how symbols are written) go in a [house style](house-style-template.md). The principles are numbered P1, P2, … so they can be referenced.

Every principle here starts from one question: **what does a student who is listening, rather than looking, need in order to learn?**

<a id="p1"></a>

## P1. Keep the teaching decisions with the instructor

What a figure is for, what a slide should hold back, and what counts as decorative are teaching decisions: tools and AI assistants can find problems and draft text, but the instructor should make all decisions. A house style records the instructor's norms and preferences: start from the template's defaults, and record choices as they come up.

Details: [House style template](house-style-template.md) and [worked example](house-style-example.md); [Working with an AI assistant](../ai-assistant/README.md)

<a id="p2"></a>

## P2. What is written isn't always what is heard

Alt text in a file is not necessarily read aloud: in our testing, a screen reader skipped descriptions on grouped figures, shapes, and equations in PowerPoint's Slide Show. Check how materials reach a listener, and offer a format designed for listening (a text-only Word companion with live equations) beside a PDF that is accessible for everyone.

Details: [Test results](../observations/README.md); [How to check and deliver alt text](figures.md#how-to-check-and-deliver-alt-text); [Math formats and where they are read](screen-readers.md#math-formats-and-where-they-are-read), [E3](equations.md#e3), [E4](equations.md#e4); [The Word companion](word-companion.md)

<a id="p3"></a>

## P3. Figures are teaching materials

A description stands in for the figure and for what the instructor highlights while talking about it. Say what a student needs in order to learn from it, in the voice of the lecture, using articles and connecting words to make a picture clear. Clarity matters more than brevity.

Details: [F1](figures.md#f1), [F4](figures.md#f4), [F19](figures.md#f19)

<a id="p4"></a>

## P4. Focus on the lesson

State a figure's key pedagogical takeaway first, and cut detail that doesn't serve the lesson. Where stating the point gives away something the slide asks students to work out, flag it and let the instructor decide. When the point is for students to find a pattern themselves, give them the material to find it with: the data as a real table, equations they can explore, the figure described without its conclusion.

Details: [F4](figures.md#f4), [F5](figures.md#f5), [F6](figures.md#f6); [E1](equations.md#e1); tables of plotted data in [R Markdown worksheets](rmarkdown.md#1-describe-figures-in-the-source)

<a id="p5"></a>

## P5. Descriptions are developmental

The first time a type of figure appears, say what it is and how to read it: what the axes, boxes, or colors stand for. By the tenth of its kind, a sentence is enough. If the slide's own text already makes the point, the figure illustrates it; if the figure is the evidence, give the numbers.

Details: [F2](figures.md#f2), [F3](figures.md#f3)

<a id="p6"></a>

## P6. Listening is serial, so spare the listener repetition

A sighted student meeting the same table or chart for the ninth time sees what changed at a glance: the eye lands on the one row that differs. A listener has to work through it again: to reach the ninth cell, they pass through the first eight. The information is the same, but the cost of reaching it is not, and the whole difference falls on the listener. Across a build, say what changed and name it, and mark repeated content decorative. A figure that introduces a new idea still stands on its own, even when it grew out of the last one. This principle should be balanced with P7.

Details: [F7](figures.md#f7), [F8](figures.md#f8), [F9](figures.md#f9), [F10](figures.md#f10)

<a id="p7"></a>

## P7. Learning is social, so enable peer communication

While reducing repetition is generally better for a listener (P6), be thoughtful about enabling students to discuss materials with others. In the Word companion, keeping repeated titles, numbering slides to match the PDF, and using real bullets can help students cross-reference content with their peers ("point 3 on slide 37").

Details: [The Word companion](word-companion.md); [the companion document](house-style-example.md#the-companion-document) in the worked house style; [slide numbers and headings](house-style-template.md#slide-numbers-and-headings) in the template; repeated titles in the slides themselves, [F10](figures.md#f10)

<a id="p8"></a>

## P8. Text should be text, and tables should be tables

A screenshot of code, a quotation, or a definition is carrying text: make it real text, which a screen reader can read, anyone can search, and magnification can enlarge without blurring. The exception is a screenshot kept to show a highlighted part in context, such as one line of R output; its description then says what is highlighted. A picture of a table becomes a real table with its header row marked, unless it is a repeat with selected cells highlighted or is illustrative rather than there to convey data. Table cells hidden under shapes in a build are emptied, or a listener hears the answers early.

The same goes for headings and lists: made with the program's own heading and list styles, they let a listener jump between sections and know how long a list is. A picture of an equation becomes a live equation.

Details: [F12](figures.md#f12); [E1](equations.md#e1), [E2](equations.md#e2); [Slides, stage 2](slides.md#2-plan)

<a id="p9"></a>

## P9. Describe new terms, notation, and symbols

A symbol read aloud before it has been named is just a sound. The first time a symbol or new term appears, say what it means (mu, the population mean; a mediator, which carries part of the effect). Pair the name and symbol for a while, then use the symbol alone. Write symbols out in words in descriptions (mu, not μ).

Details: [F16](figures.md#f16), [F17](figures.md#f17), [F18](figures.md#f18); spelling symbols out in the [house style](house-style-template.md#symbols-signs-and-numbers); [E8](equations.md#e8), [E10](equations.md#e10)

<a id="p10"></a>

## P10. Describe what students see

The picture stored in a file isn't always what students see: crops, overlays, arrows, and labels are drawn on top of it on the slide. An AI tool reading the file can describe the stored picture rather than the slide, producing a description that doesn't match what students are meant to see. Work from the slide as it appears, not from the image file inside it. Name the axes before the marks, give each figure its own description, and say in words anything that color, line style, or marker shape shows.

Details: [F11](figures.md#f11), [F13](figures.md#f13), [F14](figures.md#f14), [F15](figures.md#f15)

## Retired IDs

None. A dropped principle's ID is listed here and never reused.
