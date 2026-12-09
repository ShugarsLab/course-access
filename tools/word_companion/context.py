'''context.py -- the state of the conversion in progress, read and set as ctx.S, ctx.notes
and ctx.review:
    S        the settings in use
    notes    the Notes being written
    review   the lines for the report's list of things to check by hand
    numbers  each converted slide's number in PowerPoint, counting hidden slides (slide_label())

convert() sets S, makes a new notes and clears review and numbers at its start. Only one
conversion runs at a time in a process: two at once would share them.'''
from .settings import Settings

S = Settings()  # the settings in use: the built-in values until convert() replaces them
notes = None    # the Notes being written; convert() makes one for each deck
review = []     # convert() clears it at the start of each deck
numbers = []    # PowerPoint's number for each slide converted, in order; set in convert()'s step 1


def slide_label(i):
    '''How the review list names converted slide i (from 0): by its number in PowerPoint, which the
    instructor sees, with its number in the companion and the PDF where hidden slides make the two
    differ ("slide 14 (slide 12 in the companion and PDF)").'''
    return slide_range_label(i, i)


def slide_range_label(i, j):
    '''The same for converted slides i to j (from 0), as a build's heading covers them.'''
    ppt = lambda k: numbers[k] if k < len(numbers) else k + 1
    one = i == j
    said = f'slide {ppt(i)}' if one else f'slide {ppt(i)} to {ppt(j)}'
    if (ppt(i), ppt(j)) == (i + 1, j + 1): return said
    here = f'slide {i + 1}' if one else f'slides {i + 1} to {j + 1}'
    return f'{said} ({here} in the companion and PDF)'
