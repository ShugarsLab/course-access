# Keynote and Google Slides

*Chapter in progress.* The [slides chapter](slides.md) is written for PowerPoint. Decks made in Keynote or Google Slides come to PowerPoint for remediation; this chapter covers what changes for each. Decks written in LaTeX need a different route: see [Beamer](beamer.md).

## Keynote

*Section in progress.* In short: export the deck to PowerPoint (.pptx), remediate there, and export the PDF from PowerPoint; Keynote's own PDF export failed our audit ([test results](../observations/README.md#found-by-inspecting-files)). Two things to do first: open the exported .pptx in PowerPoint and save it once, since until then other viewers can draw its equations wrongly ([E20](equations.md#e20)); and expect every picture's alt text to arrive as its file name or the word *Image*, which `alt_audit.py` sorts from real descriptions ([test results](../observations/README.md#found-by-inspecting-files)). Fixes that change how a slide looks (text instead of a screenshot of code, contrast) are best carried back to the Keynote file so they are not redone each year. See [slides](slides.md).

**Carry fixes back before editing in Keynote again.** The .pptx is a one-way copy. If the deck is changed in Keynote after remediation and exported again, the new export has none of the work done only in the .pptx (descriptions on drawn figures, groups, reading order, decorative flags, header cells, rebuilt equations), and none of the wording fixes not yet copied into the Keynote file. So carry wording fixes and picture descriptions back into the Keynote file as soon as the .pptx is final, before anyone edits the Keynote file again; we do it while the PDF is being exported ([After posting](slides.md#after-posting) lists what can be carried back). If a deck does have to be exported again, there are two ways to recover the work: paste the remediated slides from the earlier .pptx into the new export, which in our case kept their remediation, or keep each remediation pass as a script that can be rerun on the new export. **Evidence:** our practice; one deck exported again after remediation.

## Google Slides

*Section planned.* Google Slides can download a deck as .pptx, which then goes through the slides pipeline. We have not tested what survives the download.
