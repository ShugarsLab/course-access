# A worked example: a correlation worksheet

An R Markdown worksheet on correlation and chi-squared tests, before and after the first three stages of the [R Markdown chapter](../../guide/rmarkdown.md). It comes from our real course materials, cut to about half its length. The same sections were taken out of both versions.

This is mainly a before and after. The [review sheet](correlation-worksheet-review-sheet.docx) shows what an assistant would hand back with the worksheet: each description beside its plot, what else changed, and the typos it suggests correcting. We wrote it afterward, reply included, to show what one looks like. For a longer conversation between an instructor and an assistant, see [measuring an attitude](../measuring-an-attitude/README.md).

| | Source | Knitted page |
|---|---|---|
| Before | [Before, .Rmd](correlation-worksheet-before.Rmd) | [Open the page](https://shugarslab.github.io/course-access/examples/correlation-worksheet/correlation-worksheet-before.html) |
| After | [After, .Rmd](correlation-worksheet-after.Rmd) | [Open the page](https://shugarslab.github.io/course-access/examples/correlation-worksheet/correlation-worksheet-after.html) |

GitHub shows an HTML file as code, so the links in the last column open the pages on our website.

## What changed

| What | Before | After |
|---|---|---|
| **[Figure descriptions](../../guide/rmarkdown.md#1-describe-figures-in-the-source)** | None of the 5 plots had one | All 5 do, in each chunk's `fig.alt` |
| **Headings** | Sections used the same level as the title, and the subtitle and date were headings too | Sections sit under the title, with no level skipped |
| **Math** | `$\chi^2)`, with no closing `$`, showed as "$^2" | Closed, so it shows as math |
| **Language** | Not set, so a screen reader has to guess | `lang: en-US` |
| **Links** | Two bare web addresses | Words that say where each link goes |
| **Colors** | Comments and numbers in the code were too faint, and links weren't underlined | Darker colors, and underlined links, from one short chunk |
| **Package messages** | Printed between the code and its output | Off |

[The chapter's stage 2](../../guide/rmarkdown.md#2-repair-the-source) explains each of these. The code and its results are the same in both.

**Typos were fixed as well.** That is ordinary proofreading, not accessibility.

## One description

The third plot, a correlation matrix drawn as colored squares, had no description. Now it has this one:

> Correlation heatmap of the matrix printed above: sale price, living area, age, garage area and number of bedrooms, in that order across the top and down the left side. Only the upper triangle is drawn. Each correlation is a square, blue for positive and red for negative, darker and larger the stronger it is. A color key on the right runs from negative 1, red, to 1, blue. The diagonal is full-size dark blue, each variable perfectly correlated with itself. The largest other squares are sale price with living area, about 0.71, and with garage area, about 0.64, both blue, and sale price with age, about negative 0.56, red. Bedrooms with age and with garage area are tiny, nearly white squares, close to 0.

It gives the layout first, then how to read a square, then the values that matter for the lesson. The full matrix is printed as numbers just above the plot, so the description doesn't repeat it.

## What was checked

An automated accessibility checker, [axe](https://github.com/dequelabs/axe-core), found three kinds of WCAG failures in the first version: no language, faint code, and links that didn't stand out. It missed the plots, because R Markdown marks a plot with no description as decorative, which tells a screen reader to skip it. It found no failures in the second version. A checker can't tell whether a description is right, so each was read against its plot.

**Not checked.** How the page sounds with a screen reader. The PDF version, which takes [more work](../../guide/rmarkdown.md#4-remediate-the-knitted-pdf), isn't included.

## Credit

The housing data is from De Cock, D. (2011), Ames, Iowa: Alternative to the Boston Housing Data as an End of Semester Regression Project, *Journal of Statistics Education*, 19(3), by way of the R package `modeldata`.
