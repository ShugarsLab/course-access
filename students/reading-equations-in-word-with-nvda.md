# Reading equations in Word with NVDA

This guide is for students who use NVDA or instructors looking to check how their materials read. Some courses post their lecture notes as Word documents whose equations are real Word equations, not pictures, such as the [Word companion](../guide/word-companion.md) to a slide deck. NVDA can read these equations aloud as math, and let you move through them piece by piece, with a math reader called MathCAT. Setup takes about ten minutes.

You need NVDA 2026.1 or later and the desktop version of Microsoft Word (Microsoft 365). Word in a web browser is not covered here. On a Mac, VoiceOver read an equation in Word aloud in our testing, but we didn't find how to move through its parts ([test results](../observations/README.md#voiceover-with-word)).

## Step 1: check your NVDA version

From version 2026.1, MathCAT is built into NVDA, so there is nothing separate to install.

The NVDA key is Insert, or Caps Lock if you chose that when you set NVDA up.

1. Press NVDA key plus N to open the NVDA menu.
2. Choose Help, then About. NVDA reads its version number. Press Escape to close it.
3. If the version is older than 2026.1, open the NVDA menu again, choose Help, then Check for update, and follow the prompts. NVDA restarts when the update is done.

If you can't update NVDA (on a shared or managed computer, for example), ask whoever manages it, or your institution's disability services office.

## Step 2: try an equation

1. Open a Word document from your course that has equations. If Word opens it in Protected View, the document is read-only and NVDA may not reach the equations: press F6 until you reach the message bar, then choose Enable Editing. Do this only for a file you know came from your course. If you aren't sure, or your computer doesn't allow it, ask your instructor.
2. Arrow down to the first equation. You should hear the whole equation spoken as math. If you hear single letters, or the word "graphic", go to Step 3. If you hear "numerator" and "end numerator", that is [Word reading it](#word-or-mathcat-telling-who-is-reading).
3. Press NVDA key plus Alt plus M. MathCAT reads the equation; try the arrow keys, then press Escape. If this works, skip Step 3.

## Step 3: if equations don't read as math, change one setting

NVDA reads Word equations only when it uses a Windows feature called UI Automation in Word. Without it, an equation can come out as single letters and numbers, or as the word "graphic". On Windows 11 with a current version of Word, NVDA uses it on its own ([NVDA's user guide](https://api.nvaccess.org/documentation/userGuide.html)). On Windows 10, or with an older Word, you have to turn it on. On Windows 11, do the same if equations still don't read as math:

1. Press NVDA key plus N, then choose Preferences, then Settings.
2. In the list of categories, choose Advanced.
3. Check the box "I understand that changing these settings may cause NVDA to function incorrectly". The other settings on this page are unavailable until it is checked.
4. Find "Use UI Automation to access Microsoft Word document controls" and set it to Always.
5. Press OK to save, then restart Word.

One trade-off: with this setting, equations made with the separate MathType program can read as "graphic". Word's own equations, which the Word companion uses, read correctly.

## Step 4: choose how math is spoken (optional)

The defaults work well. To change them, open NVDA's settings (NVDA key plus N, Preferences, Settings) and choose the Math category.

- **Speech style:** ClearSpeak, the default, says where groupings start and end. SimpleSpeak is shorter.
- **Verbosity:** Medium is the default. Verbose adds more words; Terse uses fewer.
- **Braille:** Nemeth code is the default; UEB technical is also available.
- **Use native math support in Word and Outlook:** leave this unchecked, so MathCAT reads Word's equations.

If math sounds wrong with the Windows OneCore voices (a letter mispronounced, for example), switch the speech synthesizer: NVDA key plus Control plus S, then choose Microsoft Speech API version 5 or eSpeak NG.

For more on MathCAT's settings, see [DAISY's recommended settings](https://daisy.github.io/math-a11y/docs/ms-math/recommended_nvda_settings.html).

## Reading an equation

As you move through a document line by line, or read continuously with say all, NVDA reads each equation in place, as part of the line it sits in.

To explore an equation one piece at a time, put the cursor on it and press NVDA key plus Alt plus M. Then:

- Left and Right arrows move to the previous or next piece of the equation.
- Down arrow moves into a part, such as the top of a fraction; Up arrow moves back out.
- Home and End go to the start and end of the equation.
- Shift plus Up or Down arrow changes how big a step each arrow press takes.
- Escape leaves the equation and returns to the document.

## Word or MathCAT: telling who is reading

Word has its own way of reading equations, and in our testing (October 2026) it often read them before MathCAT could, especially when moving onto an equation with the Left or Right arrow or reading with say all. Word's reading is accurate but harder to follow, and you can't explore the equation piece by piece with it.

**Turn on the beep first.** In NVDA's settings, Math category, check "Beep at the beginning and end of math". MathCAT beeps when it starts and stops reading an equation; Word doesn't. This is the quickest way to tell them apart.

- **Word is reading** when there is no beep; you hear phrases such as "start equation" and "end equation", "numerator … end numerator", "over", or "begin over bar"; and Left or Right arrow moves one character at a time inside the equation.
- **MathCAT is reading** when there is a beep; you hear phrases such as "the fraction with numerator … and denominator …", "mu bar", or "is equal to"; and, after NVDA key plus Alt plus M, the arrow keys move by whole pieces of the equation until you press Escape.

**To switch to MathCAT,** stop on the equation and press NVDA key plus Alt plus M. If that does nothing, the cursor is probably next to the equation rather than inside it: press Right arrow once and try again. Moving onto the equation's line with Up or Down arrow also tends to give MathCAT.

A single Greek letter inside a sentence, such as mu, may be stored as a one-symbol equation, and Word may say "start equation mu". Word companions built with this repository write a symbol or two in a sentence as words instead.

## If something doesn't work

- **Equations read as single letters, or as "graphic":** check Step 3, and restart Word after changing the setting.
- **Equations sound like "numerator … end numerator", "start equation", or "begin over bar":** Word is reading, not MathCAT. Press NVDA key plus Alt plus M on the equation.
- **NVDA key plus Alt plus M still gives Word's reading, or there is no beep:** in the Math settings, make sure "Use native math support in Word and Outlook" is not checked. If there is no Math category in the settings at all, NVDA is older than 2026.1 (Step 1).
- **NVDA key plus Alt plus M says nothing:** the cursor is beside the equation, not in it. Press Right arrow once and try again.
- **Nothing is spoken for an equation:** check that NVDA is version 2026.1 or later, and that the document isn't in Protected View.
- **Math speech is too fast or too slow:** the Math settings have their own rate, separate from your usual speech rate.

If you're stuck, tell your instructor which step you were on and what NVDA said. If an equation in a course document reads wrongly even with MathCAT, that is worth reporting too: it may be a problem in the document, not in your setup.

**Evidence:** our setup and testing with NVDA 2026.1 and Microsoft 365 Word (October 2026); NV Access's release notes for NVDA 2026.1, which built MathCAT in, checked December 2026.
