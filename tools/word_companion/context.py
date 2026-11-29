'''context.py -- the state of the conversion in progress, read and set as ctx.S, ctx.notes
and ctx.review:
    S        the settings in use
    notes    the Notes being written
    review   the lines for the report's list of things to check by hand

convert() sets S, makes a new notes and clears review at its start. Only one conversion runs at a
time in a process: two at once would share them.'''
from .settings import Settings

S = Settings()  # the settings in use: the built-in values until convert() replaces them
notes = None    # the Notes being written; convert() makes one for each deck
review = []     # convert() clears it at the start of each deck
