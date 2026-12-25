"""Type stubs for the compiled extension module.

Covers only what ``lib.rs`` exports. ``FastExcel`` and the metadata
helpers live in ``__init__.py`` and are annotated inline there.
"""

from __future__ import annotations

from typing import (
    Any,
    Dict,
    Iterable,
    List,
    Mapping,
    Optional,
    Sequence,
    Tuple,
    Union,
)

# ---------------------------------------------------------------------------
# Type aliases
# ---------------------------------------------------------------------------

Record = Dict[str, Any]
"""A single row of data represented as ``{column_name: value}``."""

Records = Union[List[Record], Iterable[Record]]
"""A list (or any iterable, including generators) of `Record` dicts."""

DataFrame = Any
"""A *pandas* or *polars* ``DataFrame`` – kept as ``Any`` to avoid a hard dependency."""

import os as _os

from ._types import BinaryWriter as BinaryWriter

FileTarget = Union[str, _os.PathLike[str], BinaryWriter]
"""A file path (``str`` / `os.PathLike`) or a writable binary file object (e.g.
``io.BytesIO``, a file opened in ``"wb"``, ``gzip.open(..., "wb")``)."""

# Input containers are ``Mapping``/``Sequence`` so a dict or list held in a
# variable type-checks; the writers still want a real dict or list, as
# typeshed's stubs assume of their own ``Mapping`` arguments.
FreezePanesConfig = Mapping[str, Optional[Mapping[str, int]]]
"""Freeze-pane configuration. ``None`` for a sheet means no pane there.

Example:

    ```python
    {
        "general":  {"row": 1, "col": 0},   # applies to every sheet
        "Sheet1":   {"row": 1, "col": 2},   # override for Sheet1
    }
    ```
"""

ColumnWidths = Union[Mapping[str, float], Sequence[Optional[float]]]
"""Per-column width — a dict keyed by header name or a positional list of widths (``None`` skips a column)."""

ColumnFormats = Union[Mapping[str, "Format"], Sequence[Optional["Format"]]]
"""Per-column formats — a dict keyed by header name or a positional list of [`Format`][rustpy_xlsxwriter.Format] (``None`` skips a column)."""

MergeRange = Union[
    Tuple[int, int, int, int, Any],
    Tuple[int, int, int, int, Any, Optional["Format"]],
]
"""One merged cell range: ``(first_row, first_col, last_row, last_col, value)``,
optionally followed by a [`Format`][rustpy_xlsxwriter.Format]."""

# The dict-shaped options have their keys spelled out in ``_types``, so a
# checker catches a misspelled one instead of leaving it to ``save()``.
from ._types import Button as Button
from ._types import Buttons as Buttons
from ._types import Cells as Cells
from ._types import CellSpec as CellSpec
from ._types import Chart as Chart
from ._types import ChartBase as ChartBase
from ._types import ChartErrorBars as ChartErrorBars
from ._types import Charts as Charts
from ._types import ChartSeries as ChartSeries
from ._types import Chartsheet as Chartsheet
from ._types import ChartTrendline as ChartTrendline
from ._types import ConditionalFormats as ConditionalFormats
from ._types import ConditionalRule as ConditionalRule
from ._types import DataValidation as DataValidation
from ._types import DataValidations as DataValidations
from ._types import DocProperties as DocProperties
from ._types import FilterRule as FilterRule
from ._types import FilterSpec as FilterSpec
from ._types import Image as Image
from ._types import Images as Images
from ._types import Margins as Margins
from ._types import Note as Note
from ._types import Notes as Notes
from ._types import Outline as Outline
from ._types import OutlineColumnGroup as OutlineColumnGroup
from ._types import OutlineRowGroup as OutlineRowGroup
from ._types import PageSetup as PageSetup
from ._types import Protection as Protection
from ._types import SheetView as SheetView
from ._types import Sparkline as Sparkline
from ._types import Sparklines as Sparklines
from ._types import TableOptions as TableOptions
from ._types import Textbox as Textbox
from ._types import Textboxes as Textboxes

IgnoreErrors = Union[List[str], Mapping[str, str]]
"""Error indicators to suppress, by column."""

UrlColumns = Union[List[str], Mapping[str, str]]
"""Link columns — a list of column names, or ``{url column: display-text column}``."""

SheetData = Union[Records, DataFrame]
"""Data accepted per sheet – either `Records` or a `DataFrame`."""

SheetEntry = Tuple[str, SheetData]
"""A ``(sheet_name, data)`` pair as accepted by [`write_worksheets`][rustpy_xlsxwriter.write_worksheets]."""

# ---------------------------------------------------------------------------
# Cell format
# ---------------------------------------------------------------------------

class Format:
    """A reusable cell format (font, fill, border, alignment, number format).

    Setters are chainable — each returns ``self``:

        ```python
        Format().set_bold().set_font_color("#FF0000").set_num_format("0.00%")
        ```

    Colors accept ``"#RRGGBB"`` / ``"RRGGBB"`` hex or a color name
    (e.g. ``"red"``). Enum-valued setters accept lowercase string names.
    """

    def __init__(self) -> None: ...
    # Font
    def set_bold(self) -> Format: ...
    def set_italic(self) -> Format: ...
    def set_underline(self, style: str = "single", /) -> Format: ...
    def set_font_strikethrough(self) -> Format: ...
    def set_font_size(self, size: float, /) -> Format: ...
    def set_font_name(self, name: str, /) -> Format: ...
    def set_font_color(self, color: str, /) -> Format: ...
    def set_font_script(self, script: str, /) -> Format: ...
    def set_font_family(self, n: int, /) -> Format: ...
    def set_font_charset(self, n: int, /) -> Format: ...
    def set_font_scheme(self, scheme: str, /) -> Format: ...
    # Fill
    def set_background_color(self, color: str, /) -> Format: ...
    def set_foreground_color(self, color: str, /) -> Format: ...
    def set_pattern(self, pattern: str, /) -> Format: ...
    # Border
    def set_border(self, style: str, /) -> Format: ...
    def set_border_color(self, color: str, /) -> Format: ...
    def set_border_top(self, style: str, /) -> Format: ...
    def set_border_bottom(self, style: str, /) -> Format: ...
    def set_border_left(self, style: str, /) -> Format: ...
    def set_border_right(self, style: str, /) -> Format: ...
    def set_border_top_color(self, color: str, /) -> Format: ...
    def set_border_bottom_color(self, color: str, /) -> Format: ...
    def set_border_left_color(self, color: str, /) -> Format: ...
    def set_border_right_color(self, color: str, /) -> Format: ...
    def set_border_diagonal(self, style: str, /) -> Format: ...
    def set_border_diagonal_color(self, color: str, /) -> Format: ...
    def set_border_diagonal_type(self, t: str, /) -> Format: ...
    # Alignment / layout
    def set_align(self, align: str, /) -> Format: ...
    def set_text_wrap(self) -> Format: ...
    def set_rotation(self, degrees: int, /) -> Format: ...
    def set_indent(self, n: int, /) -> Format: ...
    def set_shrink(self) -> Format: ...
    def set_reading_direction(self, n: int, /) -> Format: ...
    # Number
    def set_num_format(self, fmt: str, /) -> Format: ...
    def set_num_format_index(self, i: int, /) -> Format: ...
    # Protection / misc
    def set_locked(self) -> Format: ...
    def set_unlocked(self) -> Format: ...
    def set_hidden(self) -> Format: ...
    def set_quote_prefix(self) -> Format: ...
    def set_checkbox(self) -> Format: ...
    def set_hyperlink(self) -> Format: ...

class RichText:
    """Text with more than one style in one cell, such as a bold label:

        ```python
        RichText(("Total: ", Format().set_bold()), "5 items")
        ```

    Each segment is plain text or a ``(text, Format)`` pair, and none may be
    empty. Use it as a value in records, an object column or ``cells``. The
    column format, or the band fill, still applies to the cell as a whole.
    CSV has no styles and writes the plain text, which ``str()`` also gives.
    """

    def __init__(self, *segments: Union[str, Tuple[str, Format]]) -> None: ...

# ---------------------------------------------------------------------------
# Core write functions
# ---------------------------------------------------------------------------

def write_worksheet(
    records: SheetData,
    file_name: FileTarget,
    sheet_name: Optional[str] = None,
    password: Optional[str] = None,
    freeze_row: Optional[int] = None,
    freeze_col: Optional[int] = None,
    float_format: Optional[str] = None,
    datetime_format: Optional[str] = None,
    index_columns: Optional[Sequence[str]] = None,
    autofit: bool = False,
    bold_headers: bool = False,
    column_width: Optional[float] = None,
    column_widths: Optional[ColumnWidths] = None,
    column_formats: Optional[ColumnFormats] = None,
    header_format: Optional[Format] = None,
    dedupe_strings: bool = False,
    header_row: Optional[int] = None,
    merge_ranges: Optional[Sequence[MergeRange]] = None,
    row_heights: Optional[Mapping[int, float]] = None,
    row_formats: Optional[Mapping[int, Format]] = None,
    banded_rows: Optional[str] = None,
    autofilter: Optional[Union[bool, Mapping[str, FilterSpec]]] = None,
    url_columns: Optional[UrlColumns] = None,
    totals_row: Optional[Mapping[str, str]] = None,
    totals_label: Optional[str] = None,
    totals_format: Optional[Format] = None,
    formula_columns: Optional[Mapping[str, str]] = None,
    na_rep: Optional[str] = None,
    inf_value: Optional[str] = None,
    page_setup: Optional[PageSetup] = None,
    conditional_formats: Optional[ConditionalFormats] = None,
    sheet_view: Optional[SheetView] = None,
    ignore_errors: Optional[IgnoreErrors] = None,
    data_validations: Optional[DataValidations] = None,
    outline: Optional[Outline] = None,
    notes: Optional[Notes] = None,
    note_columns: Optional[Mapping[str, str]] = None,
    cells: Optional[Cells] = None,
    images: Optional[Images] = None,
    textboxes: Optional[Textboxes] = None,
    buttons: Optional[Buttons] = None,
    sparklines: Optional[Sparklines] = None,
    charts: Optional[Charts] = None,
    columns: Optional[Sequence[str]] = None,
    compression_level: Optional[int] = None,
    properties: Optional[DocProperties] = None,
    protection: Optional[Protection] = None,
    defined_names: Optional[Mapping[str, str]] = None,
    table: Union[bool, TableOptions, None] = None,
    vba_project: Optional[Union[str, _os.PathLike[str]]] = None,
) -> None:
    """Write data to a **single** worksheet in an Excel file.

    Args:
        records: Data to write – a list of dicts, a generator of dicts,
            a *pandas* or *polars* ``DataFrame``, or an Arrow table or
            stream (``pyarrow.Table``, ``RecordBatchReader``, or any object
            with ``__arrow_c_stream__``).
        file_name: Destination file path (``*.xlsx``) **or** a writable
            binary buffer such as ``io.BytesIO``. A path is replaced by a
            rename once the workbook is complete, so a write that fails
            part-way leaves the old file untouched.
        sheet_name: Worksheet name (default ``"Sheet1"``).
            Must be ≤ 31 chars (an emoji counts as two); cannot contain
            ``[ ] : * ? / \\`` or NUL, or start or end with ``'``.
        password: Optional password for sheet protection. Not encryption:
            the data stays readable, and the protection is easily removed.
        freeze_row: Freeze panes above this row number.
        freeze_col: Freeze panes to the left of this column number.
        float_format: Excel number format for floats (e.g. ``"0.00"``).
        datetime_format: Excel number format for datetimes (default
            ``"yyyy-mm-ddThh:mm:ss"``).
        index_columns: Column names that should be rendered **bold**. A name
            no column has warns and is skipped.
        autofit: Size each column to its widest value (default ``False``).
            Every row has to be seen, so the sheet is buffered in memory
            instead of written in constant-memory mode; for a very large
            export, set ``column_widths`` instead.
        bold_headers: Render the header row in **bold** (default ``False``).
        column_width: Uniform width applied to every column. A width above
            255, Excel's maximum, is written as 255; so is one in ``column_widths``.
        column_widths: Per-column width — a dict keyed by header name
            (``{"name": 22}``) or a positional list (``[7, None, 40]``, where
            ``None`` leaves a column alone). Overrides ``column_width`` for
            the columns it names.
        column_formats: Per-column [`Format`][rustpy_xlsxwriter.Format] — a
            dict keyed by header name (``{"name": Format().set_bold()}``) or a
            positional list (``[Format().set_bold(), None]``, where ``None``
            leaves a column alone).
        header_format: [`Format`][rustpy_xlsxwriter.Format] applied to every
            header cell.
        dedupe_strings: Store repeated strings once in the shared-string table
            instead of inline. Shrinks files with heavily repeated text, at the
            cost of buffering the sheet in memory (disables constant-memory
            mode). Off by default.
        header_row: 0-based row the header is written on; data follows it.
        merge_ranges: ``(first_row, first_col, last_row, last_col, value[, format])``
            tuples. Must sit strictly above ``header_row``. ``value`` takes
            what a ``cells`` value does; ``None`` leaves the merge blank.
        row_heights: ``{row_index: height}`` in points, 0 to 409.
        row_formats: ``{row_index: Format}`` applied to the whole row. A cell
            with a format of its own (a header, a band, a number format)
            gets the row's merged in, its own properties winning.
        banded_rows: Background colour shaded onto every other data row.
        autofilter: Add filter dropdowns over the header row and its data.
            ``True`` adds the buttons alone. A dict also filters, by column:
            a list keeps the rows holding one of its values (``None`` or NaN
            for blanks, and for the ``na_rep`` text when set; an infinity
            for the ``inf_value`` text, which it then needs), ``{"region": ["North", "South"]}``; a condition dict
            keeps the rows it matches, ``{"amount": {"criteria": ">",
            "value": 100}}``, with an optional second condition under
            ``"and"`` or ``"or"``. Criteria: ``==``, ``!=``, ``>``, ``>=``,
            ``<``, ``<=``, ``begins_with``, ``does_not_begin_with``,
            ``ends_with``, ``does_not_end_with``, ``contains``,
            ``does_not_contain``. The rows that do not match are written
            hidden, since Excel does not apply a saved filter on open, and so
            a sheet with filter conditions is written buffered rather than in
            constant memory. A condition on a ``formula_columns`` column
            raises: its value is unknown until Excel calculates it. So does
            one on a column holding dates, times or booleans, whose cells
            cannot be matched, unless it picks only blanks (``[None]``) or
            non-blanks (``{"criteria": "!=", "value": " "}``). On a column
            holding numbers, which only match a number, a text condition
            raises, non-blanks included, except equal to a text that does not
            read as a number; so does ``contains``, ``begins_with``,
            ``ends_with`` or a ``does_not_`` form with any value. A column of
            only missing values, NaN or integers past 2^53, all written as
            text, does not count as holding numbers. ``[None]`` still picks
            blanks. With ``inf_value`` set, an infinity in a condition matches
            that text; a blank ``inf_value`` is written as no cell, so an
            infinity in a list then picks blanks and in a condition raises.
            On a number column, an ``na_rep`` or ``inf_value``
            that reads as a number raises when substituted, like an explicit
            ``"0"``.
        url_columns: Columns whose text cells become clickable links. A list
            names them and the cell shows the URL; a dict maps each link column
            to the column holding its display text
            (``{"url": "product_name"}``); a display value that is not text
            shows the URL. Values Excel rejects fall back to
            plain text.
        totals_row: ``{column_name: aggregate}`` written as formulas below the
            data. Valid: sum, average, count, min, max, product, stdev. A
            value starting with ``=`` is used as a formula instead, with
            ``{col}`` the column letter and ``{first}``/``{last}`` the data
            range. Skipped when there are no data rows.
        totals_label: Text for the first column of the totals row.
        totals_format: Format applied to the whole totals row.
        formula_columns: ``{header: formula}`` appended after the data, one
            formula per row. ``{row}``/``{first}`` are substituted.
        na_rep: Text written for a missing value — ``None``, an Arrow null, or
            a float ``NaN``, which are deliberately one knob: pandas turns NaN
            in a float column into an Arrow null, so a setting that caught only
            true NaN would do nothing on the most common input there is.
            Default ``None`` leaves the cell empty, as every earlier version
            did, which makes a missing value indistinguishable from a blank.
        inf_value: Text written for ``inf``; ``-inf`` gets the same text with a
            ``-`` in front, matching Excel's own ``INF``/``-INF``.
        page_setup: Page and print settings, as one mapping — Excel has about
            twenty of them and a keyword each would double this signature.
            Keys: ``landscape``, ``paper_size``, ``margins`` (a dict of
            ``left``/``right``/``top``/``bottom``/``header``/``footer``, any
            omitted one keeping Excel's default), ``print_area``
            (``(first_row, first_col, last_row, last_col)``), ``repeat_rows``
            and ``repeat_columns`` (an index or a ``(first, last)`` pair),
            ``fit_to_pages`` (``(width, height)``; ``0`` lets that dimension
            run on), ``scale``, ``center_horizontally``, ``center_vertically``,
            ``print_gridlines``, ``print_headings``, ``first_page_number``,
            ``header`` and ``footer`` (Excel's ``&``-codes, e.g.
            ``"&RPage &P of &N"``). An unknown key raises, and so does setting
            ``scale`` together with ``fit_to_pages``, which Excel cannot honour
            at once, ``scale`` outside 10 to 400, a ``header``/``footer`` over
            255 characters, a negative margin and an inverted range.
        conditional_formats: Per-column conditional formatting, as
            ``{column: rule}`` or ``{column: [rule, rule]}``. A rule is a dict
            with a ``type``:

            - ``cell`` — ``criteria`` (``==``, ``!=``, ``>``, ``>=``, ``<``,
              ``<=``, ``between``, ``not_between``) plus ``value``, or ``min``
              and ``max`` for the two range criteria, and a ``format``
            - ``data_bar`` — optional ``color``, ``bar_only``,
              ``border_color``, ``negative_color``,
              ``negative_border_color``, ``axis_color``, ``axis_position``
              (``automatic``, ``midpoint``, ``none``), ``direction``
              (``context``, ``left_to_right``, ``right_to_left``),
              ``solid``, ``border`` and ``classic``
            - ``2_color_scale`` / ``3_color_scale`` — optional ``min_color``,
              ``mid_color``, ``max_color``
            - ``icon_set`` — ``icons`` (``3_arrows``, ``3_traffic_lights``,
              ``3_flags``, ``4_arrows``, ``5_quadrants``...), optional
              ``thresholds`` (one per icon after the first),
              ``threshold_type`` (``percent``, ``number``, ``percentile``,
              ``formula``), ``reverse`` and ``icons_only``
            - ``text`` — ``criteria`` (``contains``, ``does_not_contain``,
              ``begins_with``, ``ends_with``), ``value``, ``format``
            - ``top`` — ``criteria`` (``top``, ``bottom``, ``top_percent``,
              ``bottom_percent``, default ``top``), ``value`` (default 10)
            - ``average`` — ``criteria`` (``above``, ``below``,
              ``equal_or_above``, ``equal_or_below``)
            - ``duplicate`` / ``unique``
            - ``blank`` / ``no_blanks`` / ``error`` / ``no_errors`` —
              ``format``
            - ``formula`` — ``value``, a formula written for the column's
              first data cell, which Excel shifts down the rows, and
              ``format``. ``{row}`` (or ``{first}``, the same row) becomes the
              first data row, so ``"=$C{row}>3000"`` stays right whatever
              ``header_row`` is; a literal ``"=$C2>3000"`` works too
            - ``date`` — ``criteria`` (``yesterday``, ``today``,
              ``tomorrow``, ``last_7_days``, ``last_week``, ``this_week``,
              ``next_week``, ``last_month``, ``this_month``,
              ``next_month``) and ``format``

            Rules cover the column's data rows only, never the header, and the
            range follows the rows actually written. An unknown column warns
            and is skipped; an unknown type or criteria raises, as do a key
            the rule's type does not use and a NaN or infinite value.
        sheet_view: How the sheet presents on screen, as one mapping:
            ``tab_color``, ``gridlines`` (show them on screen), ``zoom``,
            ``right_to_left``, ``hidden``, ``selected``. Kept apart from
            ``page_setup``, which is about paper. An unknown key raises, as
            does ``hidden`` together with ``selected`` — Excel rejects a
            workbook whose active sheet is hidden — a ``zoom`` outside 10 to
            400, and hiding every sheet. A hidden first sheet makes the first
            visible one active.
        ignore_errors: Suppress Excel's green error triangles on a column.
            A list of column names means ``number_stored_as_text``, which is
            the reason anyone reaches for this: an ID, SKU or postcode column
            is digits stored as text on purpose. A dict maps a column to one
            error name instead — ``formula_error``, ``formula_differs``,
            ``formula_refers_to_empty_cells``, ``formula_omits_cells``,
            ``data_validation_error``, ``two_digit_text_year``,
            ``unlocked_cells_with_formula``, ``inconsistent_column_formula``.
            One name per column, never a list: Excel allows a single ignore
            rule per cell. Covers the data rows only, and an unknown column
            warns and is skipped.
        data_validations: Per-column data validation, as ``{column: rule}``.
            A rule is a dict with a ``type``:

            - ``list`` — ``values``, a list of strings; this is the dropdown,
              and the reason most people want the feature. Excel caps the
              inline list at 255 characters including separators, and a longer
              one raises rather than producing a file Excel refuses to open,
              as does a value with a comma, which Excel would split in two
            - ``whole_number`` / ``decimal`` / ``text_length`` — ``criteria``
              (``==``, ``!=``, ``>``, ``>=``, ``<``, ``<=``, ``between``,
              ``not_between``) with ``value``, or ``min`` and ``max`` for the
              two range criteria. A fraction given to ``whole_number`` or
              ``text_length`` raises instead of being truncated, and so does a
              value past a 32-bit integer (negative for ``text_length``), NaN
              or infinity
            - ``custom`` — ``formula``, written for the first data cell like a
              conditional format ``formula`` rule, with ``{row}`` or
              ``{first}`` for that row (``"=MOD(B{row},10)=0"``)
            - ``any`` — accepts anything, useful only to carry a message

            Every type except ``any`` also takes ``input_title``,
            ``input_message``, ``error_title``, ``error_message``,
            ``error_style`` (``stop``, ``warning``, ``information``) and
            ``ignore_blank``; ``show_dropdown`` is for ``list`` only, and
            ``any`` takes just ``input_title`` and ``input_message``. Rules
            cover the data rows only, never the header. An unknown column
            warns and is skipped; an unknown type or criteria raises, as does
            a key the type does not use.
        outline: Collapsible row and column groups — the +/- brackets in
            Excel's margin — as one mapping:

            - ``rows`` — a list of ``{"from": int, "to": int}`` by 0-based
              sheet row, matching ``row_heights``, plus optional ``collapsed``
            - ``columns`` — a list of ``{"from": name, "to": name}`` by header
              name, plus optional ``collapsed``
            - ``symbols_above`` / ``symbols_to_left`` — which side the summary
              row or column sits on

            An unknown column name warns and is skipped.
        notes: Notes on header cells, as ``{column: text}`` — where you say
            what a column means without widening it or adding a legend sheet.
            The value may instead be a dict with ``text`` plus any of
            ``author``, ``width``, ``height`` (pixels, above 0), ``visible``
            and ``background_color``. An unknown column warns and is skipped.
        note_columns: Notes on data cells, one per row, as
            ``{column: note_column}``: each row's note on ``column`` is the text in
            ``note_column`` on the same row. A missing, ``None`` or empty value
            means no note. The note column is read, not written, unless
            ``columns`` names it; in a DataFrame it must be a text column. An
            unknown target column warns and is skipped. A note column no
            record and no DataFrame column holds raises ``ValueError``.
        cells: Single cells outside the data, keyed by A1 reference, for a
            title above the header or a line below the data:

                ```python
                cells={"A1": "Sales report", "A2": {"value": "Q3", "format": bold},
                       "E1": {"formula": "=SUM(B3:B100)", "note": "all regions"}}
                ```

            A value is text, ``RichText``, a number, a bool, a date, a time or ``None``; text is never
            read as a formula, so a formula goes under ``formula``. The dict form
            also takes ``format`` and ``note``. Cells on or above the header row
            keep constant-memory mode; one below it is written after the data and
            needs the sheet buffered.
        images: Images anchored to cells, as a list of dicts. Each needs
            ``path`` or ``data`` (raw bytes, for a logo already in memory),
            and takes ``row`` and ``col`` (0-based, default 0), ``scale`` or
            the per-axis ``scale_x``/``scale_y``, ``fit_to_cell`` with
            ``keep_aspect_ratio``, ``alt_text`` and ``url``. Images are placed
            by index rather than by column name, since they float above the
            grid instead of belonging to a column. Identical images are stored
            once. A scale must be finite and above 0, and is refused with
            ``fit_to_cell``, which sizes the image to its cell's final height
            and width (after ``row_heights``, ``column_widths`` and
            ``autofit``), so a hidden or 0-sized cell raises ``ValueError``.
            A drawing (image, textbox, button, chart or note)
            placed or sized past Excel's last row or column raises
            ``ValueError``.
        textboxes: Textboxes floating above the grid, as a list of dicts,
            placed by 0-based ``row`` and ``col`` like images:

                ```python
                textboxes=[{"text": "Figures are provisional", "row": 1, "col": 6,
                            "fill": "#FFF2CC", "border": "#BF9000", "bold": True}]
                ```

            Also takes ``width`` and ``height`` (pixels, at least 5), ``font_color``,
            ``font_size`` (1 to 4000 points), ``italic``, ``align`` (``left``, ``center``,
            ``right``), ``valign`` (``top``, ``middle``, ``bottom``), ``url``
            and ``alt_text``. ``border`` is a colour, or ``False`` for none.
        buttons: Buttons that run a macro, as a list of dicts placed by
            0-based ``row`` and ``col`` like images. Each needs ``macro``, the
            name of a macro in ``vba_project``, and takes ``caption``,
            ``width``, ``height`` (pixels, above 0) and ``alt_text``. Without a ``vba_project``
            they warn, having no macro to run.
        sparklines: A one-cell chart per data row, as ``{column: rule}``.
            The column is one you left empty in the records, and ``from`` and
            ``to`` name the span each row summarises, two different columns:

                ```python
                rows = [{"q1": 1, "q2": 5, "q3": 3, "q4": 8, "trend": None}]
                sparklines={"trend": {"from": "q1", "to": "q4"}}
                ```

            Also takes ``type`` (``line``, ``column``, ``win_lose``),
            ``color``, ``style`` (a ``color`` wins over the style's line
            color), and the toggles ``high_point``,
            ``low_point``, ``first_point``, ``last_point``, ``markers``,
            ``negative_points``, ``axis`` and ``right_to_left``.

            The target column has to exist already: appending one would mean
            reaching into the header assembly and column accounting that
            ``formula_columns`` uses, in both row loops, which is far more than
            the feature is worth. An unknown column warns and is skipped.
        charts: Charts anchored to a cell, as a list of dicts. Each needs a
            ``type`` and a ``series``:

                ```python
                charts=[{"type": "column", "series": ["q1", "q2"],
                         "categories": "region", "title": "Quarterly"}]
                ```

            ``series`` is a list of column names, or of dicts with ``values``
            and an optional ``name`` — left out, the series name links to that
            column's header cell, so the legend follows the header.
            ``categories`` names the column used for the axis labels.

            A series dict also takes ``color``, ``point_colors`` (one colour per
            point, for a pie or a highlighted bar), ``trendline``, ``error_bars``
            and ``secondary_axis``:

                ```python
                {"values": "sales", "color": "#1F4E78",
                 "trendline": {"type": "polynomial", "order": 2, "equation": True},
                 "error_bars": {"type": "percent", "value": 5}}
                ```

            Trendlines: ``linear``, ``exponential``, ``logarithmic``, ``power``,
            ``polynomial`` (``order``), ``moving_average`` (``period``), with
            ``name``, ``equation`` and ``r_squared``; ``order`` or ``period`` on
            another type raises. Error bars: ``fixed`` (needs ``value``),
            ``percent``, ``std_dev``, ``std_err`` (no ``value``). A series on the
            secondary axis is drawn against ``y2_axis``, which raises
            ``ValueError`` when no series is on it.

            Types: ``area``, ``bar``, ``column``, ``line`` (each also with
            ``_stacked`` and ``_percent_stacked``), ``pie``, ``doughnut``,
            ``radar``, ``radar_with_markers``, ``radar_filled``, ``scatter``,
            ``scatter_smooth``, ``stock``.

            Also takes ``row``/``col``, ``title``, ``x_axis``, ``y_axis``, ``y2_axis``,
            ``width``, ``height`` (pixels, above 0), ``style`` and ``legend``.
            A sheet with no data rows gets no chart, with a warning. Left unplaced, a
            chart lands one column clear of the data and level with the header
            rather than on top of the table; further unplaced charts stack
            below it. Two charts at one cell raise. Series cover the data rows only.
            An unknown column warns and skips that chart, since a chart missing
            a series draws a misleading picture. A scatter chart is refused
            without ``categories`` — they are its x values rather than labels,
            so there is nothing to default them to.
        columns: Select and order the data columns by name, as ``write_csv``
            does. A name that is not in the data, or one listed twice, raises
            ``ValueError``: this decides the shape of the sheet, so a silent
            drop would hand back something that looks complete. A key a record
            carries outside the list is dropped on purpose, not an error.
            Options keyed by column name refer to the selected columns, and
            ``formula_columns`` follow them, so a ``{row}`` formula's column
            letters count from the selection. Stays zero-copy on the Arrow
            path.
        compression_level: Zip deflate level, 1 to 9, default 6. Saving
            compresses every sheet's XML and that is most of the write, so
            this is the one knob that moves it: on four sheets of 200k rows,
            ``3`` cut the write from 2.28s to 1.58s for a file 9% larger, and
            ``1`` cut it to 1.25s for one 70% larger. ``9`` costs several
            times the time for a file no smaller. Outside 1..9 raises
            ``ValueError``.
        properties: Document properties shown under File > Info:
            ``title``, ``subject``, ``author``, ``manager``, ``company``,
            ``category``, ``keywords``, ``comment``, ``status``,
            ``hyperlink_base``, and ``custom``, a dict of name to ``str``,
            ``int`` (32-bit), finite ``float``, ``bool``, ``date`` or
            ``datetime`` (stored to the second in UTC, so an aware value is
            converted).
        protection: Protect every sheet, naming what a user may still do:
            ``{"sort": True, "use_autofilter": True}``. Keys left out keep
            Excel's defaults, so ``{}`` protects with those. Combines with
            ``password``. Not encryption.
        defined_names: Named ranges and formulas,
            ``{"Rates": "=Data!$A$2:$A$9"}``. A ``"Sheet!name"`` key is
            scoped to that sheet. An invalid name raises ``ValueError``.
        vba_project: Path to a ``vbaProject.bin`` extracted from an
            existing ``.xlsm``, so the workbook carries its macros. The
            ``vba_extract.py`` script that ships with XlsxWriter extracts one.
            A path target must end in ``.xlsm``, since Excel refuses macros in
            any other file; a missing file raises ``OSError``.
        table: Turn the header and data into an Excel table: ``True`` for
            Excel's defaults, or a dict of ``name``, ``style`` (``"medium9"``,
            ``"Light 1"``, ``"none"``...), ``banded_rows``, ``banded_columns``,
            ``first_column``, ``last_column`` and ``autofilter``. A
            ``totals_row`` becomes the table's own totals row, where an aggregate
            is a ``SUBTOTAL`` that skips filtered-out rows. The table brings its
            own filter buttons, so ``autofilter=True`` alongside it raises. A
            sheet with a table is written buffered rather than in constant
            memory.

    Raises:
        ValueError: Invalid sheet name, an invalid option, or a value no cell
            can hold (a duration, a complex number, binary data, a date
            outside Excel's calendar).
        TypeError: ``records`` is not a list of dicts, a DataFrame or an
            Arrow table (a str, a dict, a numpy array, a record that is not a
            dict), or is a pandas or polars object that is not a DataFrame,
            such as a ``Series`` or a ``LazyFrame``.
        RuntimeError: ``records`` is an Arrow stream that is not a table,
            such as a ``pyarrow.ChunkedArray``.
        OSError: File system error while writing.

    Examples:
        >>> write_worksheet([{"Name": "Alice", "Age": 30}], "out.xlsx")
    """
    ...

def write_worksheets(
    records_with_sheet_name: Sequence[SheetEntry],
    file_name: FileTarget,
    password: Optional[str] = None,
    freeze_panes: Optional[FreezePanesConfig] = None,
    float_format: Optional[str] = None,
    datetime_format: Optional[str] = None,
    index_columns: Optional[Sequence[str]] = None,
    autofit: bool = False,
    bold_headers: bool = False,
    column_width: Optional[Mapping[str, Optional[float]]] = None,
    column_widths: Optional[Mapping[str, Optional[ColumnWidths]]] = None,
    column_formats: Optional[Mapping[str, Optional[ColumnFormats]]] = None,
    header_format: Optional[Mapping[str, Optional[Format]]] = None,
    dedupe_strings: Optional[Mapping[str, Optional[bool]]] = None,
    header_row: Optional[Mapping[str, Optional[int]]] = None,
    merge_ranges: Optional[Mapping[str, Optional[Sequence[MergeRange]]]] = None,
    row_heights: Optional[Mapping[str, Optional[Mapping[int, float]]]] = None,
    row_formats: Optional[Mapping[str, Optional[Mapping[int, Format]]]] = None,
    banded_rows: Optional[Mapping[str, Optional[str]]] = None,
    autofilter: Optional[Mapping[str, Union[bool, Mapping[str, FilterSpec], None]]] = None,
    url_columns: Optional[Mapping[str, Optional[UrlColumns]]] = None,
    totals_row: Optional[Mapping[str, Optional[Mapping[str, str]]]] = None,
    totals_label: Optional[Mapping[str, Optional[str]]] = None,
    totals_format: Optional[Mapping[str, Optional[Format]]] = None,
    formula_columns: Optional[Mapping[str, Optional[Mapping[str, str]]]] = None,
    na_rep: Optional[str] = None,
    inf_value: Optional[str] = None,
    page_setup: Optional[Mapping[str, Optional[PageSetup]]] = None,
    conditional_formats: Optional[Mapping[str, Optional[ConditionalFormats]]] = None,
    sheet_view: Optional[Mapping[str, Optional[SheetView]]] = None,
    ignore_errors: Optional[Mapping[str, Optional[IgnoreErrors]]] = None,
    data_validations: Optional[Mapping[str, Optional[DataValidations]]] = None,
    outline: Optional[Mapping[str, Optional[Outline]]] = None,
    notes: Optional[Mapping[str, Optional[Notes]]] = None,
    note_columns: Optional[Mapping[str, Optional[Mapping[str, str]]]] = None,
    cells: Optional[Mapping[str, Optional[Cells]]] = None,
    images: Optional[Mapping[str, Optional[Images]]] = None,
    textboxes: Optional[Mapping[str, Optional[Textboxes]]] = None,
    buttons: Optional[Mapping[str, Optional[Buttons]]] = None,
    sparklines: Optional[Mapping[str, Optional[Sparklines]]] = None,
    charts: Optional[Mapping[str, Optional[Charts]]] = None,
    columns: Optional[Mapping[str, Optional[Sequence[str]]]] = None,
    compression_level: Optional[int] = None,
    properties: Optional[DocProperties] = None,
    protection: Optional[Protection] = None,
    defined_names: Optional[Mapping[str, str]] = None,
    table: Optional[Mapping[str, Union[bool, TableOptions, None]]] = None,
    chartsheets: Optional[Mapping[str, Chartsheet]] = None,
    vba_project: Optional[Union[str, _os.PathLike[str]]] = None,
) -> None:
    """Write data to **multiple** worksheets in an Excel file.

    Args:
        records_with_sheet_name: A list of ``(sheet_name, data)`` tuples.
        file_name: Destination file path or writable binary buffer. A path is
            replaced by a rename once the workbook is complete, so a write
            that fails part-way leaves the old file untouched.
        password: Optional password for sheet protection. Not encryption:
            the data stays readable, and the protection is easily removed.
        freeze_panes: Per-sheet and/or general freeze-pane config. ``None``
            for a sheet means no pane there, overriding ``"general"``.
        float_format: Excel number format for floats (e.g. ``"0.00"``).
        datetime_format: Excel number format for datetimes (default
            ``"yyyy-mm-ddThh:mm:ss"``).
        index_columns: Column names that should be rendered **bold**. A name
            that no sheet has warns and is skipped.
        autofit: Size each column to its widest value (default ``False``). Every
            sheet is then buffered in memory instead of written in
            constant-memory mode.
        bold_headers: Render every sheet's header row in **bold** (default
            ``False``).
        column_width: Uniform width per sheet — dict keyed by sheet name (``"general"`` applies to all).
        column_widths: Per-column width per sheet — dict keyed by sheet name mapping to `ColumnWidths`.
        column_formats: Per-column formats per sheet — dict keyed by sheet
            name (``"general"`` applies to all) mapping to `ColumnFormats`.
        header_format: Per-sheet header-cell [`Format`][rustpy_xlsxwriter.Format]
            — dict keyed by sheet name (``"general"`` applies to all).
        dedupe_strings: Per-sheet shared-string deduplication — dict keyed by
            sheet name (``"general"`` applies to all). See
            [`write_worksheet`][rustpy_xlsxwriter.write_worksheet] for the trade-off.
        header_row: Per-sheet header row index — dict keyed by sheet name.
        merge_ranges: Per-sheet merged cells — dict keyed by sheet name.
        row_heights: Per-sheet row heights — dict keyed by sheet name.
        row_formats: Per-sheet row formats — dict keyed by sheet name.
        banded_rows: Per-sheet alternating row colour — dict keyed by sheet name.
        autofilter: Per-sheet filter dropdowns, keyed by sheet name. Each
            value is ``True`` or a dict of conditions by column, as for
            ``write_worksheet``.
        url_columns: Per-sheet link columns — dict keyed by sheet name.
        totals_row: Per-sheet totals formulas — dict keyed by sheet name.
        totals_label: Per-sheet totals label — dict keyed by sheet name.
        totals_format: Per-sheet totals row format — dict keyed by sheet name.
        formula_columns: Per-sheet computed columns — dict keyed by sheet name.
        na_rep: Text written for a missing value — ``None``, an Arrow null, or
            a float ``NaN``, which are deliberately one knob: pandas turns NaN
            in a float column into an Arrow null, so a setting that caught only
            true NaN would do nothing on the most common input there is.
            Default ``None`` leaves the cell empty, as every earlier version
            did, which makes a missing value indistinguishable from a blank.
        inf_value: Text written for ``inf``; ``-inf`` gets the same text with a
            ``-`` in front, matching Excel's own ``INF``/``-INF``.
        page_setup: Per sheet, keyed by sheet name (``"general"`` for all).
            Each value is that sheet's page and print settings, as one
            mapping — Excel has about twenty of them and a keyword each would
            double this signature. Keys: ``landscape``, ``paper_size``, ``margins`` (a dict of
            ``left``/``right``/``top``/``bottom``/``header``/``footer``, any
            omitted one keeping Excel's default), ``print_area``
            (``(first_row, first_col, last_row, last_col)``), ``repeat_rows``
            and ``repeat_columns`` (an index or a ``(first, last)`` pair),
            ``fit_to_pages`` (``(width, height)``; ``0`` lets that dimension
            run on), ``scale``, ``center_horizontally``, ``center_vertically``,
            ``print_gridlines``, ``print_headings``, ``first_page_number``,
            ``header`` and ``footer`` (Excel's ``&``-codes, e.g.
            ``"&RPage &P of &N"``). An unknown key raises, and so does setting
            ``scale`` together with ``fit_to_pages``, which Excel cannot honour
            at once, ``scale`` outside 10 to 400, a ``header``/``footer`` over
            255 characters, a negative margin and an inverted range.
        conditional_formats: Per sheet, keyed by sheet name (``"general"``
            for all). Each value is that sheet's per-column conditional
            formatting, as ``{column: rule}`` or ``{column: [rule, rule]}``. A
            rule is a dict with a ``type``:

            - ``cell`` — ``criteria`` (``==``, ``!=``, ``>``, ``>=``, ``<``,
              ``<=``, ``between``, ``not_between``) plus ``value``, or ``min``
              and ``max`` for the two range criteria, and a ``format``
            - ``data_bar`` — optional ``color``, ``bar_only``,
              ``border_color``, ``negative_color``,
              ``negative_border_color``, ``axis_color``, ``axis_position``
              (``automatic``, ``midpoint``, ``none``), ``direction``
              (``context``, ``left_to_right``, ``right_to_left``),
              ``solid``, ``border`` and ``classic``
            - ``2_color_scale`` / ``3_color_scale`` — optional ``min_color``,
              ``mid_color``, ``max_color``
            - ``icon_set`` — ``icons`` (``3_arrows``, ``3_traffic_lights``,
              ``3_flags``, ``4_arrows``, ``5_quadrants``...), optional
              ``thresholds`` (one per icon after the first),
              ``threshold_type`` (``percent``, ``number``, ``percentile``,
              ``formula``), ``reverse`` and ``icons_only``
            - ``text`` — ``criteria`` (``contains``, ``does_not_contain``,
              ``begins_with``, ``ends_with``), ``value``, ``format``
            - ``top`` — ``criteria`` (``top``, ``bottom``, ``top_percent``,
              ``bottom_percent``, default ``top``), ``value`` (default 10)
            - ``average`` — ``criteria`` (``above``, ``below``,
              ``equal_or_above``, ``equal_or_below``)
            - ``duplicate`` / ``unique``
            - ``blank`` / ``no_blanks`` / ``error`` / ``no_errors`` —
              ``format``
            - ``formula`` — ``value``, a formula written for the column's
              first data cell, which Excel shifts down the rows, and
              ``format``. ``{row}`` (or ``{first}``, the same row) becomes the
              first data row, so ``"=$C{row}>3000"`` stays right whatever
              ``header_row`` is; a literal ``"=$C2>3000"`` works too
            - ``date`` — ``criteria`` (``yesterday``, ``today``,
              ``tomorrow``, ``last_7_days``, ``last_week``, ``this_week``,
              ``next_week``, ``last_month``, ``this_month``,
              ``next_month``) and ``format``

            Rules cover the column's data rows only, never the header, and the
            range follows the rows actually written. An unknown column warns
            and is skipped; an unknown type or criteria raises, as do a key
            the rule's type does not use and a NaN or infinite value.
        sheet_view: Per sheet, keyed by sheet name (``"general"`` for all).
            Each value is how that sheet presents on screen, as one mapping:
            ``tab_color``, ``gridlines`` (show them on screen), ``zoom``,
            ``right_to_left``, ``hidden``, ``selected``. Kept apart from
            ``page_setup``, which is about paper. An unknown key raises, as
            does ``hidden`` together with ``selected`` — Excel rejects a
            workbook whose active sheet is hidden — a ``zoom`` outside 10 to
            400, and hiding every sheet. A hidden first sheet makes the first
            visible one active.
        ignore_errors: Per sheet, keyed by sheet name (``"general"`` for
            all). Each value suppresses Excel's green error triangles on that
            sheet's columns. A list of column names means ``number_stored_as_text``, which is
            the reason anyone reaches for this: an ID, SKU or postcode column
            is digits stored as text on purpose. A dict maps a column to one
            error name instead — ``formula_error``, ``formula_differs``,
            ``formula_refers_to_empty_cells``, ``formula_omits_cells``,
            ``data_validation_error``, ``two_digit_text_year``,
            ``unlocked_cells_with_formula``, ``inconsistent_column_formula``.
            One name per column, never a list: Excel allows a single ignore
            rule per cell. Covers the data rows only, and an unknown column
            warns and is skipped.
        data_validations: Per sheet, keyed by sheet name (``"general"`` for
            all). Each value is that sheet's per-column data validation, as
            ``{column: rule}``. A rule is a dict with a ``type``:

            - ``list`` — ``values``, a list of strings; this is the dropdown,
              and the reason most people want the feature. Excel caps the
              inline list at 255 characters including separators, and a longer
              one raises rather than producing a file Excel refuses to open,
              as does a value with a comma, which Excel would split in two
            - ``whole_number`` / ``decimal`` / ``text_length`` — ``criteria``
              (``==``, ``!=``, ``>``, ``>=``, ``<``, ``<=``, ``between``,
              ``not_between``) with ``value``, or ``min`` and ``max`` for the
              two range criteria. A fraction given to ``whole_number`` or
              ``text_length`` raises instead of being truncated, and so does a
              value past a 32-bit integer (negative for ``text_length``), NaN
              or infinity
            - ``custom`` — ``formula``, written for the first data cell like a
              conditional format ``formula`` rule, with ``{row}`` or
              ``{first}`` for that row (``"=MOD(B{row},10)=0"``)
            - ``any`` — accepts anything, useful only to carry a message

            Every type except ``any`` also takes ``input_title``,
            ``input_message``, ``error_title``, ``error_message``,
            ``error_style`` (``stop``, ``warning``, ``information``) and
            ``ignore_blank``; ``show_dropdown`` is for ``list`` only, and
            ``any`` takes just ``input_title`` and ``input_message``. Rules
            cover the data rows only, never the header. An unknown column
            warns and is skipped; an unknown type or criteria raises, as does
            a key the type does not use.
        outline: Per sheet, keyed by sheet name (``"general"`` for all).
            Each value is that sheet's collapsible row and column groups — the
            +/- brackets in Excel's margin — as one mapping:

            - ``rows`` — a list of ``{"from": int, "to": int}`` by 0-based
              sheet row, matching ``row_heights``, plus optional ``collapsed``
            - ``columns`` — a list of ``{"from": name, "to": name}`` by header
              name, plus optional ``collapsed``
            - ``symbols_above`` / ``symbols_to_left`` — which side the summary
              row or column sits on

            An unknown column name warns and is skipped.
        notes: Per sheet, keyed by sheet name (``"general"`` for all). Each
            value is that sheet's notes on header cells, as ``{column: text}``
            — where you say what a column means without widening it or adding
            a legend sheet.
            The value may instead be a dict with ``text`` plus any of
            ``author``, ``width``, ``height`` (pixels, above 0), ``visible`` and
            ``background_color``. An unknown column warns and is skipped.
        note_columns: Per sheet, keyed by sheet name (``"general"`` for
            all). Each value is that sheet's notes on data cells, one per row,
            as ``{column: note_column}``: each row's note on ``column`` is the text in
            ``note_column`` on the same row. A missing, ``None`` or empty value
            means no note. The note column is read, not written, unless
            ``columns`` names it; in a DataFrame it must be a text column. An
            unknown target column warns and is skipped. A note column no
            record and no DataFrame column holds raises ``ValueError``.
        cells: Per sheet, keyed by sheet name (``"general"`` for all). Each
            value is that sheet's single cells outside the data, keyed by A1
            reference, for a title above the header or a line below the data:

                ```python
                cells={"Sales": {"A1": "Sales report", "A2": {"value": "Q3", "format": bold},
                                 "E1": {"formula": "=SUM(B3:B100)", "note": "all regions"}}}
                ```

            A value is text, ``RichText``, a number, a bool, a date, a time or ``None``; text is never
            read as a formula, so a formula goes under ``formula``. The dict form
            also takes ``format`` and ``note``. Cells on or above the header row
            keep constant-memory mode; one below it is written after the data and
            needs the sheet buffered.
        images: Per sheet, keyed by sheet name (``"general"`` for all). Each
            value is that sheet's images anchored to cells, as a list of
            dicts. Each image needs ``path`` or ``data`` (raw bytes, for a logo already in memory),
            and takes ``row`` and ``col`` (0-based, default 0), ``scale`` or
            the per-axis ``scale_x``/``scale_y``, ``fit_to_cell`` with
            ``keep_aspect_ratio``, ``alt_text`` and ``url``. Images are placed
            by index rather than by column name, since they float above the
            grid instead of belonging to a column. Identical images are stored
            once. A scale must be finite and above 0, and is refused with
            ``fit_to_cell``, which sizes the image to its cell's final height
            and width (after ``row_heights``, ``column_widths`` and
            ``autofit``), so a hidden or 0-sized cell raises ``ValueError``.
            A drawing (image, textbox, button, chart or note)
            placed or sized past Excel's last row or column raises
            ``ValueError``.
        textboxes: Per sheet, keyed by sheet name (``"general"`` for all).
            Each value is that sheet's textboxes floating above the grid, as a
            list of dicts, placed by 0-based ``row`` and ``col`` like images:

                ```python
                textboxes={"Sales": [{"text": "Figures are provisional", "row": 1, "col": 6,
                                      "fill": "#FFF2CC", "border": "#BF9000", "bold": True}]}
                ```

            Also takes ``width`` and ``height`` (pixels, at least 5), ``font_color``,
            ``font_size`` (1 to 4000 points), ``italic``, ``align`` (``left``, ``center``,
            ``right``), ``valign`` (``top``, ``middle``, ``bottom``), ``url``
            and ``alt_text``. ``border`` is a colour, or ``False`` for none.
        buttons: Per sheet, keyed by sheet name (``"general"`` for all).
            Each value is that sheet's buttons that run a macro, as a list of
            dicts placed by 0-based ``row`` and ``col`` like images. Each needs ``macro``, the
            name of a macro in ``vba_project``, and takes ``caption``,
            ``width``, ``height`` (pixels, above 0) and ``alt_text``. Without a ``vba_project``
            they warn, having no macro to run.
        sparklines: Per sheet, keyed by sheet name (``"general"`` for all).
            Each value is that sheet's one-cell charts per data row, as
            ``{column: rule}``. The column is one you left empty in the
            records, and ``from`` and ``to`` name the span each row
            summarises, two different columns:

                ```python
                rows = [{"q1": 1, "q2": 5, "q3": 3, "q4": 8, "trend": None}]
                sparklines={"Sales": {"trend": {"from": "q1", "to": "q4"}}}
                ```

            Also takes ``type`` (``line``, ``column``, ``win_lose``),
            ``color``, ``style`` (a ``color`` wins over the style's line
            color), and the toggles ``high_point``,
            ``low_point``, ``first_point``, ``last_point``, ``markers``,
            ``negative_points``, ``axis`` and ``right_to_left``.

            The target column has to exist already: appending one would mean
            reaching into the header assembly and column accounting that
            ``formula_columns`` uses, in both row loops, which is far more than
            the feature is worth. An unknown column warns and is skipped.
        charts: Per sheet, keyed by sheet name (``"general"`` for all). Each
            value is that sheet's charts anchored to a cell, as a list of
            dicts. Each chart needs a ``type`` and a ``series``:

                ```python
                charts={"Sales": [{"type": "column", "series": ["q1", "q2"],
                                   "categories": "region", "title": "Quarterly"}]}
                ```

            ``series`` is a list of column names, or of dicts with ``values``
            and an optional ``name`` — left out, the series name links to that
            column's header cell, so the legend follows the header.
            ``categories`` names the column used for the axis labels.

            A series dict also takes ``color``, ``point_colors`` (one colour per
            point, for a pie or a highlighted bar), ``trendline``, ``error_bars``
            and ``secondary_axis``:

                ```python
                {"values": "sales", "color": "#1F4E78",
                 "trendline": {"type": "polynomial", "order": 2, "equation": True},
                 "error_bars": {"type": "percent", "value": 5}}
                ```

            Trendlines: ``linear``, ``exponential``, ``logarithmic``, ``power``,
            ``polynomial`` (``order``), ``moving_average`` (``period``), with
            ``name``, ``equation`` and ``r_squared``; ``order`` or ``period`` on
            another type raises. Error bars: ``fixed`` (needs ``value``),
            ``percent``, ``std_dev``, ``std_err`` (no ``value``). A series on the
            secondary axis is drawn against ``y2_axis``, which raises
            ``ValueError`` when no series is on it.

            Types: ``area``, ``bar``, ``column``, ``line`` (each also with
            ``_stacked`` and ``_percent_stacked``), ``pie``, ``doughnut``,
            ``radar``, ``radar_with_markers``, ``radar_filled``, ``scatter``,
            ``scatter_smooth``, ``stock``.

            Also takes ``row``/``col``, ``title``, ``x_axis``, ``y_axis``, ``y2_axis``,
            ``width``, ``height`` (pixels, above 0), ``style`` and ``legend``.
            A sheet with no data rows gets no chart, with a warning. Left unplaced, a
            chart lands one column clear of the data and level with the header
            rather than on top of the table; further unplaced charts stack
            below it. Two charts at one cell raise. Series cover the data rows only.
            An unknown column warns and skips that chart, since a chart missing
            a series draws a misleading picture. A scatter chart is refused
            without ``categories`` — they are its x values rather than labels,
            so there is nothing to default them to.
        columns: Per-sheet column selection — dict keyed by sheet name (or
            ``"general"`` for every sheet) of column-name lists. Each works as
            ``columns`` does in [`write_worksheet`][rustpy_xlsxwriter.write_worksheet].
        compression_level: Zip deflate level, 1 to 9, default 6. Saving
            compresses every sheet's XML and that is most of the write, so
            this is the one knob that moves it: on four sheets of 200k rows,
            ``3`` cut the write from 2.28s to 1.58s for a file 9% larger, and
            ``1`` cut it to 1.25s for one 70% larger. ``9`` costs several
            times the time for a file no smaller. Outside 1..9 raises
            ``ValueError``.
        properties: Document properties shown under File > Info:
            ``title``, ``subject``, ``author``, ``manager``, ``company``,
            ``category``, ``keywords``, ``comment``, ``status``,
            ``hyperlink_base``, and ``custom``, a dict of name to ``str``,
            ``int`` (32-bit), finite ``float``, ``bool``, ``date`` or
            ``datetime`` (stored to the second in UTC, so an aware value is
            converted).
        protection: Protect every sheet, naming what a user may still do:
            ``{"sort": True, "use_autofilter": True}``. Keys left out keep
            Excel's defaults, so ``{}`` protects with those. Combines with
            ``password``. Not encryption.
        defined_names: Named ranges and formulas,
            ``{"Rates": "=Data!$A$2:$A$9"}``. A ``"Sheet!name"`` key is
            scoped to that sheet. An invalid name raises ``ValueError``.
        vba_project: Path to a ``vbaProject.bin`` extracted from an
            existing ``.xlsm``, so the workbook carries its macros. The
            ``vba_extract.py`` script that ships with XlsxWriter extracts one.
            A path target must end in ``.xlsm``, since Excel refuses macros in
            any other file; a missing file raises ``OSError``.
        table: Per-sheet, keyed by sheet name (``"general"`` for every
            sheet). Each value turns that sheet's header and data into an
            Excel table: ``True`` for Excel's defaults, or a dict of
            ``name``, ``style`` (``"medium9"``, ``"Light 1"``, ``"none"``...),
            ``banded_rows``, ``banded_columns``, ``first_column``,
            ``last_column`` and ``autofilter``. A ``totals_row`` becomes the
            table's own totals row, where an aggregate is a ``SUBTOTAL`` that
            skips filtered-out rows. The table brings its own filter buttons,
            so ``autofilter`` alongside it raises. A sheet with a table is
            written buffered rather than in constant memory.
        chartsheets: Sheets that are only a chart, keyed by tab name. Each
            is a ``charts`` entry without ``row``, ``col``, ``width`` and
            ``height`` (the chart fills its tab), plus
            ``source``, the data sheet it reads, and an optional
            ``position``, its 0-based place among all the sheets (left out,
            it goes after them):

                ```python
                chartsheets={"Overview": {"source": "Sales", "position": 0,
                                          "type": "column", "series": ["q1"]}}
                ```

            A column the source lacks raises ``ValueError``: a chartsheet
            without its chart would be an empty tab.

    Raises:
        ValueError: Invalid sheet name, an invalid option, or a value no cell
            can hold (a duration, a complex number, binary data, a date
            outside Excel's calendar).
        TypeError: A sheet's data is not a list of dicts, a DataFrame or an
            Arrow table (a str, a dict, a numpy array, a record that is not a
            dict), or is a pandas or polars object that is not a DataFrame,
            such as a ``Series`` or a ``LazyFrame``.
        RuntimeError: Two sheets (data or chart) share a name. Excel compares
            names ignoring case, so ``"Sales"`` and ``"sales"`` clash. Also
            a sheet's data that is an Arrow stream but not a table, such as a
            ``pyarrow.ChunkedArray``.
        OSError: File system error while writing.

    Examples:
        >>> write_worksheets(
        ...     [("Users", [{"Name": "Alice"}]), ("Items", [{"SKU": "A1"}])],
        ...     "multi.xlsx",
        ... )
    """
    ...

# ---------------------------------------------------------------------------
# CSV writer
# ---------------------------------------------------------------------------

def write_csv(
    records: SheetData,
    file_name: FileTarget,
    delimiter: Optional[str] = None,
    sanitize_formulas: bool = False,
    bom: bool = False,
    columns: Optional[Sequence[str]] = None,
    header: bool = True,
    na_rep: Optional[str] = None,
    inf_value: Optional[str] = None,
) -> None:
    """Write data to a CSV file.

    Args:
        records: Data to write – a list of dicts, a generator of dicts,
            a *pandas* or *polars* ``DataFrame``, or an Arrow table or
            stream (``pyarrow.Table``, ``RecordBatchReader``, or any object
            with ``__arrow_c_stream__``).
        file_name: Destination file path or writable binary buffer. A path is
            written as the rows are produced, so memory stays flat however
            large the file, and replaced by a rename at the end — so a failed
            write leaves whatever was there untouched, and no reader sees a
            half-written export. A symlink, hard-linked or another user's
            file, FIFO or device, and a file in a directory where no new file
            can be created, is written through directly instead; a
            failure there empties a regular file and never unlinks the name. A
            file object (opened in binary mode) receives the output in chunks
            too; bytes it has taken cannot be taken back, so a failed write may
            leave some rows in it.
        delimiter: Column delimiter (default ``","``). Use ``"\\t"`` for TSV.
            A field holding it is quoted. A quote, a line break, a letter, a
            digit, or ``. - + :`` raises ``ValueError``. In a one-column file an empty field
            is written as ``""``, since readers skip a blank line.
        sanitize_formulas: When ``True``, string fields starting with
            ``= + - @``, a tab or a carriage return are prefixed with ``'`` to
            neutralize CSV formula injection. Off by default (output stays
            byte-identical).
        bom: Prefix the UTF-8 byte order mark. Excel on Windows reads a BOM-less
            UTF-8 file as the system code page, which turns non-ASCII text into
            mojibake; this is the fix. Off by default so output stays
            byte-identical for pipelines that parse it.
        columns: Select and order the output columns by name. A name that is
            not in the data raises ``ValueError`` — unlike the styling options,
            this one decides the shape of the file, so a silent drop would hand
            back something that looks complete. Works on every input type,
            and stays zero-copy on the Arrow path.
        header: Write the header row. Set ``False`` to feed a reader that
            supplies its own names, or to append — but a path target is
            always overwritten, so appending means passing a file object
            opened in append mode (``open(path, "ab")``).
        na_rep: Text written for a missing value — ``None``, an Arrow null, or
            a float ``NaN``, which are deliberately one knob: pandas turns NaN
            in a float column into an Arrow null, so a setting that caught only
            true NaN would do nothing on the most common input there is.
            Default ``None`` leaves the cell empty, as every earlier version
            did, which makes a missing value indistinguishable from a blank.
        inf_value: Text written for ``inf``; ``-inf`` gets the same text with a
            ``-`` in front, matching Excel's own ``INF``/``-INF``.

    Raises:
        ValueError: A value CSV cannot write (a duration, a complex number,
            binary data, a year outside 0 to 9999).
        TypeError: ``records`` is not a list of dicts, a DataFrame or an
            Arrow table (a str, a dict, a numpy array, a record that is not a
            dict), or is a pandas or polars object that is not a DataFrame,
            such as a ``Series`` or a ``LazyFrame``.
        RuntimeError: ``records`` is an Arrow stream that is not a table,
            such as a ``pyarrow.ChunkedArray``.
        OSError: File system error while writing.

    Examples:
        >>> write_csv([{"Name": "Alice", "Age": 30}], "out.csv")
    """
    ...

# ---------------------------------------------------------------------------
# Sheet-name validation
# ---------------------------------------------------------------------------

def validate_sheet_name(name: str) -> bool:
    """Check whether *name* is a valid Excel sheet name.

    Rules: not empty, ≤ 31 characters counted as Excel does (an emoji counts
    as two), no ``[ ] : * ? / \\`` or NUL character, and no ``'`` at the start
    or end. The
    writers raise ``ValueError`` for a name this returns ``False`` for.

    Examples:
        >>> validate_sheet_name("Sheet1")
        True
        >>> validate_sheet_name("Sheet[1]")
        False
    """
    ...
