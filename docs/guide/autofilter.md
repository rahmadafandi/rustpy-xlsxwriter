# Autofilter

```python
from rustpy_xlsxwriter import FastExcel

rows = [
    {"region": "North", "amount": 1200, "note": "late"},
    {"region": "South", "amount": 800, "note": "on time"},
    {"region": "East", "amount": 1500, "note": "lost"},
]

FastExcel("filtered.xlsx").freeze(row=1).sheet("Data", rows, autofilter=True).save()
```

The examples below reuse `rows` and the imports above.

`autofilter=True` puts filter dropdowns on the header row. The range is sized
from the rows actually written, so it follows `header_row` and stops above a
[totals row](formulas.md#totals-row), so sorting never drags the total into
the data. It costs nothing.

!!! note

    An [Excel table](tables.md#excel-tables) brings its own filter buttons, so
    `autofilter=True` on a sheet with a table raises. Use one or the other.

## Filtering rows

A dict instead of `True` opens the file with the filter already applied. Keys
are column names:

```python
from rustpy_xlsxwriter import write_worksheet

write_worksheet(
    rows,
    "filtered.xlsx",
    autofilter={
        "region": ["North", "East"],  # (1)!
        "amount": {"criteria": ">", "value": 1000},  # (2)!
        "note": {"criteria": "contains", "value": "late",
                 "or": {"criteria": "contains", "value": "lost"}},  # (3)!
    },
)
```

1.  A list (or any sequence, such as a tuple) keeps the rows holding one of its values, matched the way Excel
    matches them: ignoring case and surrounding spaces. `None` (or NaN,
    `pd.NA`, `pd.NaT`) in the list keeps blank cells.
2.  A condition: `criteria` and `value`.
3.  Excel allows one more condition per column, under `and` or `or`.

Filters on several columns all apply. Criteria are `==`, `!=`, `>`, `>=`,
`<`, `<=` (or the word forms `equal_to`, `greater_than_or_equal_to` and so
on), `begins_with`, `does_not_begin_with`, `ends_with`,
`does_not_end_with`, `contains` and `does_not_contain`. Only strings and
numbers can be filter values.

Excel does not run a saved filter when it opens the file; it shows whatever
rows the file left visible. So the rows that do not match are written hidden,
and clearing the filter in Excel brings them back.

!!! warning "Filter conditions buffer the sheet"

    Deciding which rows to hide needs every row's values, so a sheet with
    filter conditions leaves
    [constant-memory mode](../performance.md#constant-memory-mode).
    `autofilter=True` on its own has no such cost.

## Rules

A filter that would open with the wrong rows hidden raises `ValueError`
rather than write a misleading file:

- A condition on a `formula_columns` column: its value is not known until
  Excel calculates it.
- A condition on a column of dates, times or booleans, which cannot be
  compared with a filter value. Blanks (`[None]`) and non-blanks
  (`{"criteria": "!=", "value": " "}`, Excel's own form) work on them.
- A text condition on a column of numbers. Pass the number itself.
- A negative condition (`!=`, the `does_not_` forms) on a column with blank
  cells. Give the blanks a value with `na_rep`, or list the values to show.

??? note "Edge cases"

    **Numbers and text.** A number cell is only ever matched against a number,
    so on a column holding numbers non-blanks, `!=`, `<`, `contains` and the
    rest with a text value raise, and so do `contains`, `begins_with`,
    `ends_with` and their `does_not_` forms with any value, a number included.
    Equal to a text value, or a list of text values, is allowed, since a number
    never equals it; one that reads as a number, such as `"1"`, raises, as
    Excel would match it against the number 1. A column counts as holding
    numbers only once a number cell is written to it: one holding only missing
    values, NaN, infinities or integers past 2^53 holds text, and takes text
    conditions. An integer past 2^53, written as text, is matched as that text.

    **Missing values.** When `na_rep` is set, `None` in a list keeps the
    `na_rep` text too, since missing values hold it. On a column holding
    numbers, an `na_rep` or `inf_value` that reads as a number (`"0"`) raises
    when the filter substitutes it.

    **Infinities.** An infinity, in a list or a condition, matches the cells
    holding the `inf_value` text (`-inf` its `-` form). With no `inf_value` an
    infinity is written blank, so a condition on it raises and `None` in a list
    picks it. A blank `inf_value` is written as no cell too, so an infinity in
    a list then picks blanks, and in a condition it raises.

    **Blanks under negative conditions.** Excel shows a blank cell under `!=`
    and the `does_not_` forms, but the rows hidden at write time never match a
    blank against a condition, so the two would disagree. Blank cells are a
    missing value with no `na_rep`, a missing key, or an empty string.

    **Wildcards and spaces.** A condition value with `*`, `?` or `~` raises:
    Excel reads them as wildcards, where the hidden rows are worked out
    matching them literally. Use `begins_with`, `ends_with` or `contains`, or a
    list of exact values. A blank or space-padded text value raises too, other
    than `" "` in non-blanks, since the hidden rows are worked out with the
    spaces trimmed.

For `write_worksheets`, `autofilter` is keyed by sheet name; see
[per-sheet options](../getting-started.md#per-sheet-options).
