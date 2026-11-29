'''word_companion -- the Word companion converter, run by tools/pptx2word.py.

A deck goes through it in the following steps:

  convert()                      convert.py: the conversion, in ordered steps 0-7
    choose_settings()            the settings, from the house style (settings.py)
    visible_slides()             the slides to convert
    Notes()                      the Word document being written (document.py)
    SlideWriter.write_slide()    per slide converter (convert.py):
      slide_heading()            its heading (headings.py)
      walk()                     each shape in reading order (walk.py), handed to:
        emit_textbody()          paragraphs and lists (text.py; short math in mathtext.py)
        emit_table()             tables, and schedules laid out in text boxes (tables.py)
        emit_equation_group()    equations built from pieces (equation_groups.py)
        emit_figure()            figures (document.py)
        label_text()             labels and narration (labels.py)
      join_build()               a build shares the heading of the slide before
    document_passes()            over the whole document (output_tables.py, passes.py)
    save(), report()             the files written

Every module reads the conversion's state from context.py (ctx.S, ctx.notes, ctx.review), so only
one conversion runs at a time in a process, with one copy of the package.

Each module uses only the ones listed before it: settings, context, common, mathtext, document,
text, tables, equation_groups, labels, walk, headings, output_tables, passes, convert.'''
