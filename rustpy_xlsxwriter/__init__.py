"""Fast Excel and CSV files from Python, written in Rust.

```python
from rustpy_xlsxwriter import FastExcel

rows = [{"name": "Alice", "age": 30}, {"name": "Bob", "age": 25}]
FastExcel("people.xlsx").sheet("People", rows).save()
```

Guides and the full API reference: https://rahmadafandi.github.io/rustpy-xlsxwriter/
"""

from __future__ import annotations

import contextvars as _contextvars
import os as _os
import sys as _sys
import types as _types_mod
import warnings as _warnings
from collections.abc import Iterator as _Iterator
from importlib.metadata import PackageMetadata as _PackageMetadata
from importlib.metadata import metadata as _metadata
from importlib.metadata import version as _version
from typing import (
    Any,
    Dict,
    List,
    Mapping,
    Optional,
    Sequence,
    Tuple,
    Union,
)

from ._timezones import frame_kind as _frame_kind

# Re-exported unchanged: the extension resolves str and os.PathLike targets
# itself, so wrapping these in Python would only hide their signatures from
# type checkers, which read them from ``rustpy_xlsxwriter.pyi``.
from ._types import (
    BinaryWriter,
    Button,
    Buttons,
    Cells,
    CellSpec,
    Chart,
    ChartBase,
    ChartErrorBars,
    Charts,
    ChartSeries,
    Chartsheet,
    ChartTrendline,
    ConditionalFormats,
    ConditionalRule,
    DataValidation,
    DataValidations,
    DocProperties,
    FilterRule,
    FilterSpec,
    IgnoreErrors,
    Image,
    Images,
    Margins,
    MergeRange,
    Note,
    Notes,
    Outline,
    OutlineColumnGroup,
    OutlineRowGroup,
    PageSetup,
    Protection,
    SheetView,
    Sparkline,
    Sparklines,
    TableOptions,
    Textbox,
    Textboxes,
    UrlColumns,
)
from .rustpy_xlsxwriter import (
    Format,
    RichText,
    validate_sheet_name,
    write_csv,
    write_worksheet,
    write_worksheets,
)

_PKG = "rustpy-xlsxwriter"


# Read by the extension: set while FastExcel writes an xlsx that ``output_format``
# chose over a '.csv' or '.tsv' extension, where the writer's warning about that
# extension would only repeat the request. A context variable, unlike
# ``catch_warnings``, leaves other threads' warnings alone.
_quiet_extension: _contextvars.ContextVar[bool] = _contextvars.ContextVar(
    "rustpy_xlsxwriter_quiet_extension", default=False
)

_PKG_DIR = _os.path.dirname(_os.path.abspath(__file__)) + _os.sep


def _warn(message: str, category: type[Warning] = UserWarning) -> None:
    """Warn at the first caller outside this package.

    The writers warn from inside it, and from Rust, where no fixed
    ``stacklevel`` reaches the user's line on every path. Walking the frames
    leaves the process-wide warning filters alone, so concurrent saves on
    several threads do not disturb each other, as ``catch_warnings`` would.
    """
    frame: _types_mod.FrameType | None = _sys._getframe(1)
    while frame is not None and frame.f_code.co_filename.startswith(_PKG_DIR):
        frame = frame.f_back
    if frame is None:
        _warnings.warn(message, category, stacklevel=2)
        return
    _warnings.warn_explicit(
        message,
        category,
        frame.f_code.co_filename,
        frame.f_lineno,
        module=frame.f_globals.get("__name__", "<unknown>"),
        registry=frame.f_globals.setdefault("__warningregistry__", {}),
    )


__version__ = _version(_PKG)


def get_version() -> str:
    """Return the installed version, the same string as ``__version__``."""
    return __version__


def _deprecated(name: str) -> _PackageMetadata:
    """The package metadata, after warning that ``name()`` is going away."""
    _warnings.warn(
        f"{name}() is deprecated and will be removed in 1.0; use "
        f'importlib.metadata.metadata("{_PKG}") instead.',
        DeprecationWarning,
        stacklevel=3,
    )
    return _metadata(_PKG)


def _project_url(meta: _PackageMetadata, label: str) -> str:
    prefix = f"{label}, "
    for entry in meta.get_all("Project-URL") or ():
        if entry.startswith(prefix):
            return str(entry[len(prefix) :])
    return ""


def get_name() -> str:
    """Return the package name. Deprecated, removed in 1.0."""
    _deprecated("get_name")
    return _PKG


def get_authors() -> str:
    """Return the package authors. Deprecated, removed in 1.0."""
    return _deprecated("get_authors").get("Author-email") or ""


def get_description() -> str:
    """Return the package summary. Deprecated, removed in 1.0."""
    return _deprecated("get_description").get("Summary") or ""


def get_repository() -> str:
    """Return the repository URL. Deprecated, removed in 1.0."""
    return _project_url(_deprecated("get_repository"), "Repository")


def get_homepage() -> str:
    """Return the homepage URL. Deprecated, removed in 1.0."""
    return _project_url(_deprecated("get_homepage"), "Homepage")


def get_license() -> str:
    """Return the license identifier. Deprecated, removed in 1.0."""
    meta = _deprecated("get_license")
    return meta.get("License-Expression") or meta.get("License") or ""


# ---------------------------------------------------------------------------
# Builder-style class wrapper
# ---------------------------------------------------------------------------

#: Output formats ``save()`` can produce, mapped to their CSV delimiter.
#: ``xlsx`` has none — it does not go through the CSV writer.
_FORMATS = {"xlsx": None, "csv": ",", "tsv": "\t"}


def _detect_format(target: Any) -> str:
    """Output format implied by *target*'s file extension.

    A file object's extension is that of its ``name``. A buffer has none, so
    it falls back to ``xlsx`` — pass ``output_format`` explicitly to write CSV
    or TSV into one.
    """
    # A bytes path is left to the writer, which refuses it. A file object
    # opened from a path carries it as ``name``.
    if isinstance(target, (str, _os.PathLike)):
        name = _os.fspath(target)
    else:
        name = getattr(target, "name", None)
    if isinstance(name, str):
        name = name.lower()
        if name.endswith(".csv"):
            return "csv"
        if name.endswith(".tsv"):
            return "tsv"
    return "xlsx"


def _consumable(data: Any) -> bool:
    """Whether writing ``data`` once uses it up.

    An iterator does, and so may any other Arrow stream producer; a DataFrame,
    ``pyarrow.Table`` or ``pyarrow.RecordBatch`` exports afresh each time.
    """
    if isinstance(data, _Iterator):
        return True
    if not hasattr(data, "__arrow_c_stream__") or _frame_kind(data) is not None:
        return False
    # pyarrow not loaded: ``data`` cannot be one of its types.
    pa = _sys.modules.get("pyarrow")
    return pa is None or not isinstance(data, (pa.Table, pa.RecordBatch))


class FastExcel:
    """Fluent builder for creating Excel files.

    Examples:

        ```python
        # Minimal
        FastExcel("out.xlsx").sheet("Sheet1", records).save()

        # Full options
        (
            FastExcel("report.xlsx", password="s3cret")
            .format(float_format="0.00", index_columns=["ID"])
            .freeze(row=1)
            .sheet("Users", user_records)
            .sheet("Orders", order_records)
            .save()
        )
        ```
    """

    def __init__(
        self,
        target: Union[str, _os.PathLike[str], BinaryWriter],
        *,
        output_format: Optional[str] = None,
        password: Optional[str] = None,
        autofit: bool = False,
        sanitize_formulas: bool = False,
        bom: bool = False,
        columns: Optional[Sequence[str]] = None,
        header: bool = True,
        compression_level: Optional[int] = None,
        properties: Optional[DocProperties] = None,
        protection: Optional[Protection] = None,
        defined_names: Optional[Mapping[str, str]] = None,
        vba_project: Optional[Union[str, _os.PathLike[str]]] = None,
    ) -> None:
        """Create a new writer.

        Args:
            target: File path (``str`` or `os.PathLike`, e.g.
                ``pathlib.Path``) or writable binary buffer
                (e.g. ``io.BytesIO``).
            output_format: ``"xlsx"``, ``"csv"`` or ``"tsv"``. Defaults to the
                target's file extension, and to ``"xlsx"`` for a buffer, which
                has none — so this is what writes CSV into an
                `io.BytesIO`. For a delimiter other than ``,`` or tab,
                call [`write_csv`][rustpy_xlsxwriter.write_csv] directly.
            password: Optional worksheet-protection password. NOTE: this sets
                Excel's *sheet protection* flag only — it does **not** encrypt
                the file. The cell data is stored in plaintext and the
                protection is trivially removed; do not rely on it to keep
                data confidential.
            autofit: Size each column to its widest value (default ``False``).
                Every row has to be seen, so each sheet is buffered in memory
                instead of written in constant-memory mode; for a very large
                export, set ``column_widths`` instead. Excel's own default
                widths are used when this is off.
            sanitize_formulas: CSV/TSV only. When ``True``, string fields that
                begin with ``= + - @``, a tab or a carriage return are
                prefixed with a single quote so
                spreadsheet apps open them as text instead of executing them as
                formulas (CSV-injection mitigation). Off by default to keep
                output byte-identical. Has no effect on ``.xlsx`` output, where
                values are already written as text cells.
            bom: CSV/TSV only. Prefix the UTF-8 byte order mark, which is what
                makes Excel on Windows read the file as UTF-8 rather than the
                system code page. Off by default so output stays
                byte-identical.
            columns: Select and order the output columns by name, for every
                sheet; ``sheet(..., columns=...)`` overrides it for one. An
                unknown name raises ``ValueError``. Applies to ``.xlsx`` and
                CSV/TSV output alike.
            header: CSV/TSV only. Write the header row (default ``True``).
                ``header``, ``bom`` and ``sanitize_formulas`` warn when set
                on an ``.xlsx`` save, which ignores them.
            compression_level: ``.xlsx`` only. Zip deflate level, 1 to 9,
                default 6. Saving compresses every sheet's XML and that is
                most of a multi-sheet write, so this is the one knob that
                moves it: on four sheets of 200k rows, ``3`` cut the write
                from 2.28s to 1.58s for a file 9% larger, and ``1`` cut it to
                1.25s for one 70% larger. ``9`` costs several times the time
                for a file no smaller.
            properties: ``.xlsx`` only. Document properties shown under
                File > Info: ``title``, ``subject``, ``author``, ``manager``,
                ``company``, ``category``, ``keywords``, ``comment``,
                ``status``, ``hyperlink_base``, and ``custom``, a dict of
                name to ``str``, ``int`` (32-bit), ``float``, ``bool``,
                ``date`` or ``datetime``.
            protection: ``.xlsx`` only. Protect every sheet, naming what a
                user may still do: ``{"sort": True, "use_autofilter": True}``.
                Keys left out keep Excel's defaults, so ``{}`` protects with
                those. Combines with ``password``. Like ``password``, this is
                not encryption.
            defined_names: ``.xlsx`` only. Named ranges and formulas,
                ``{"Rates": "=Data!$A$2:$A$9"}``. A ``"Sheet!name"`` key is
                scoped to that sheet.
            vba_project: ``.xlsx`` only. Path to a ``vbaProject.bin`` extracted from an
                existing ``.xlsm``, so the workbook carries its macros. The
                ``vba_extract.py`` script that ships with XlsxWriter extracts one.
                A path target must end in ``.xlsm``, since Excel refuses macros in
                any other file; a missing file raises ``OSError``.
        """
        if isinstance(output_format, str):
            output_format = output_format.lower()
        if output_format is not None and output_format not in _FORMATS:
            raise ValueError(
                f"output_format must be one of {sorted(_FORMATS)}; got {output_format!r}"
            )
        self._target = target
        self._output_format = output_format
        self._password = password
        self._autofit = autofit
        self._sanitize_formulas = sanitize_formulas
        self._bom = bom
        self._columns = columns
        self._header = header
        self._compression_level = compression_level
        self._properties = properties
        self._protection = protection
        self._defined_names = defined_names
        self._vba_project = vba_project
        self._sheets: List[Tuple[str, Any]] = []
        self._float_format: Optional[str] = None
        self._datetime_format: Optional[str] = None
        self._index_columns: Optional[Sequence[str]] = None
        self._bold_headers: bool = False
        self._na_rep: Optional[str] = None
        self._inf_value: Optional[str] = None
        # {sheet_name or None for every sheet: {"row": n, "col": n}}
        self._freeze_panes: Dict[Optional[str], Dict[str, int]] = {}
        # {option: {sheet_name: value}}, filled by sheet() as options are
        # given. Keyed lazily so the option names live in one place only.
        self._per_sheet: Dict[str, Dict[str, Any]] = {}
        # {name: chart dict with its source and position}, from chartsheet().
        self._chartsheets: Dict[str, Chartsheet] = {}
        # Set by the first save(), even one that fails: from then on the
        # with-block exit no longer saves.
        self._save_called = False
        # Set by a save() that succeeded, cleared by every chainable call, so
        # the exit can warn about a change made after the save.
        self._saved = False
        # Set by a save() that read a sheet's data from a one-shot iterator,
        # which a second save would find empty.
        self._consumed = False
        # Set by a save() into a buffer, which a second save would append to.
        self._wrote_buffer = False

    def __enter__(self) -> "FastExcel":
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        # A chartsheet alone cannot make a workbook: save() says so.
        if exc_type is not None or not (self._sheets or self._chartsheets):
            return
        if not self._save_called:
            self._save()
        elif not self._saved:
            # Saving again would append a second workbook to a buffer, and a
            # consumed iterator would come out empty.
            _warnings.warn(
                "FastExcel: the workbook changed after save(), or that save failed, and "
                "leaving the with-block does not save after an explicit save(), so the "
                "change is not in the output. Make every change before calling save().",
                stacklevel=2,
            )

    # -- configuration (chainable) ------------------------------------------

    def format(
        self,
        *,
        float_format: Optional[str] = None,
        datetime_format: Optional[str] = None,
        index_columns: Optional[Sequence[str]] = None,
        bold_headers: Optional[bool] = None,
        na_rep: Optional[str] = None,
        inf_value: Optional[str] = None,
    ) -> "FastExcel":
        """Set number formatting and column styling.

        Args:
            float_format: Excel number format for floats (e.g. ``"0.00"``).
            datetime_format: Excel number format for datetimes
                (default ``"yyyy-mm-ddThh:mm:ss"``).
            index_columns: Column names to render **bold**. A name that no
                sheet has warns and is skipped.
            bold_headers: Whether to render header row in **bold**.
            na_rep: Text written for a missing value — ``None``, an Arrow null,
                or a float ``NaN``, which are deliberately one knob: pandas
                turns NaN in a float column into an Arrow null, so a setting
                that caught only true NaN would do nothing on the most common
                input there is. Left unset, the cell is empty, as every earlier
                version did, which makes a missing value indistinguishable from
                a blank. Applies to Excel and CSV alike.
            inf_value: Text written for ``inf``; ``-inf`` gets the same text
                with a ``-`` in front, matching Excel's ``INF``/``-INF``.
        """
        if float_format is not None:
            self._float_format = float_format
        if datetime_format is not None:
            self._datetime_format = datetime_format
        if index_columns is not None:
            self._index_columns = index_columns
        if bold_headers is not None:
            self._bold_headers = bold_headers
        if na_rep is not None:
            self._na_rep = na_rep
        if inf_value is not None:
            self._inf_value = inf_value
        self._saved = False
        return self

    def freeze(
        self,
        *,
        row: Optional[int] = None,
        col: Optional[int] = None,
        sheet: Optional[str] = None,
    ) -> "FastExcel":
        """Configure freeze panes.

        Args:
            row: Freeze panes above this row number.
            col: Freeze panes to the left of this column number.
            sheet: Apply to a specific sheet only. If ``None``, applies
                to all sheets. A name that matches no sheet warns on save.

        Repeated calls for the same scope merge field by field, so
        ``.freeze(row=1).freeze(col=1)`` freezes both. A sheet's own row or
        col wins over the workbook-wide one; the field it leaves out is
        inherited.
        """
        config = {key: value for key, value in (("row", row), ("col", col)) if value is not None}
        if config:
            self._freeze_panes.setdefault(sheet, {}).update(config)
        self._saved = False
        return self

    # -- data ---------------------------------------------------------------

    def sheet(
        self,
        name: str,
        data: Any,
        *,
        column_width: Optional[float] = None,
        column_widths: Optional[Union[Mapping[str, float], Sequence[Optional[float]]]] = None,
        column_formats: Optional[Union[Mapping[str, Format], Sequence[Optional[Format]]]] = None,
        header_format: Optional["Format"] = None,
        dedupe_strings: bool = False,
        header_row: int = 0,
        merge_ranges: Optional[Sequence[MergeRange]] = None,
        row_heights: Optional[Mapping[int, float]] = None,
        row_formats: Optional[Mapping[int, Format]] = None,
        banded_rows: Optional[str] = None,
        autofilter: Union[bool, Mapping[str, FilterSpec]] = False,
        url_columns: Optional[UrlColumns] = None,
        totals_row: Optional[Mapping[str, str]] = None,
        totals_label: Optional[str] = None,
        totals_format: Optional["Format"] = None,
        formula_columns: Optional[Mapping[str, str]] = None,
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
        table: Union[bool, TableOptions, None] = None,
        columns: Optional[Sequence[str]] = None,
    ) -> "FastExcel":
        """Add a worksheet with data.

        Args:
            name: Sheet name (≤ 31 chars, no ``[ ] : * ? / \\`` or NUL, no ``'`` at
                either end); see [`validate_sheet_name`][rustpy_xlsxwriter.validate_sheet_name].
            data: A list of dicts, a generator of dicts, a *pandas* or
                *polars* ``DataFrame``, or an Arrow table or stream
                (``pyarrow.Table``, ``RecordBatchReader``, or any object with
                ``__arrow_c_stream__``).
            column_width: Uniform width applied to every column of this sheet.
                A width above 255, Excel's maximum, is written as 255; so is
                one in ``column_widths``.
            column_widths: Per-column width — a dict keyed by header name
                (``{"name": 22}``) or a positional list (``[7, None, 40]``,
                where ``None`` leaves a column alone). Overrides
                ``column_width`` for the columns it names.
            column_formats: Per-column [`Format`][rustpy_xlsxwriter.Format] — a dict keyed by header
                name (``{"name": Format().set_bold()}``) or a positional list
                (``[Format().set_bold(), None]``).
            header_format: [`Format`][rustpy_xlsxwriter.Format] applied to every header cell of this
                sheet.
            dedupe_strings: Store repeated strings once in the workbook's
                shared-string table instead of inline, which can shrink the
                ``.xlsx`` substantially when a sheet has many repeated text
                values (categories, statuses, country codes). Off by default:
                it takes this sheet out of constant-memory mode, so the whole
                sheet is buffered in RAM and every string is hashed. Turn it on
                per sheet, for sheets whose text actually repeats, and measure.
            header_row: 0-based row the header is written on; data follows it.
                Raise it to leave room for merged banner headers above.
            merge_ranges: Merged cells, as
                ``(first_row, first_col, last_row, last_col, value[, format])``
                tuples — e.g. ``[(0, 1, 0, 2, "Gender", banner_fmt)]`` for a
                banner spanning two sub-columns. ``value`` takes what a
                ``cells`` value does; ``None`` leaves the merge blank. Ranges
                must sit strictly above ``header_row``; anything overlapping
                the header or data raises, because rows already written cannot
                be merged after the fact.
            row_heights: ``{row_index: height}`` in points.
            row_formats: ``{row_index: Format}`` applied to the whole row — the
                way to put a bottom border under the header or a top border
                above a totals row. A cell carrying its own format (a number
                format, a column format, a band) gets the row's merged in, its
                own properties winning.
            banded_rows: Background colour (``"#F2F2F2"`` or a name) shaded onto
                every other data row, starting with the second. Applied per cell
                rather than per row, so columns with their own number format
                stay shaded too.
            autofilter: Add Excel's filter dropdowns over the header row and its
                data; ``True`` adds the buttons alone. The range is computed
                from the rows actually written, so it follows ``header_row``
                and needs no manual bounds. A dict also filters, by column: a
                list keeps the rows holding one of its values (``None`` or NaN
                for blanks, and for the ``na_rep`` text when set), and a
                condition dict such as
                ``{"criteria": ">", "value": 100}`` keeps the rows it matches,
                with an optional second condition under ``"and"`` or ``"or"``.
                Rows that do not match are written hidden, so a sheet with
                conditions is written buffered rather than in constant memory.
            url_columns: Columns whose text cells become clickable links.
                A list names them and each cell shows the URL —
                ``["homepage"]``. A dict maps a link column to the column
                holding its display text — ``{"url": "product_name"}`` shows
                the product name and links to the URL, which is what a report
                usually wants. Accepts what Excel accepts: ``http(s)://``,
                ``mailto:``, and ``internal:Sheet2!A1`` for a link to another
                sheet. A value Excel would reject (ordinary text, or a URL past
                its 2083-character limit) is written as plain text instead, so
                a stray non-link never aborts the export. An unknown
                display-text column warns and falls back to showing the URL,
                as does a display value that is not text (a missing value or
                a number).
            totals_row: ``{column_name: aggregate}`` written as Excel formulas
                in a row below the data — ``{"amount": "sum"}`` becomes
                ``=SUM(C2:C101)``. Valid aggregates: ``sum``, ``average``,
                ``count``, ``min``, ``max``, ``product``, ``stdev``. A value
                starting with ``=`` is used as a formula instead, with ``{col}``
                the column letter and ``{first}``/``{last}`` the data range:

                    ```python
                    totals_row={"margin": "=SUM({col}{first}:{col}{last})/2"}
                    ```

                Skipped entirely when there are no data rows, since the range
                would be empty. NOTE: the formulas carry no computed result, so
                readers that use cached values (``pandas.read_excel``,
                ``openpyxl`` with ``data_only=True``) get ``None`` until Excel
                or LibreOffice opens the file and recalculates.
            totals_label: Text for the first column of the totals row, e.g.
                ``"Total"``. Raises if the first column also has an aggregate.
            totals_format: [`Format`][rustpy_xlsxwriter.Format] for the whole totals row — the usual
                bold plus a top border. Needed because the row index is not
                known ahead of time, so ``row_formats`` cannot reach it.
            formula_columns: ``{header: formula}`` — extra columns appended after
                the data, one formula per data row. ``{row}`` is replaced with
                that row's 1-based sheet row and ``{first}`` with the first data
                row:

                    ```python
                    formula_columns={"total": "=B{row}*C{row}"}
                    ```

                The formula text is passed through to Excel unchanged, so
                anything Excel accepts works: nested calls, ``SUMIFS``,
                cross-sheet references, and modern functions like ``XLOOKUP`` or
                ``TEXTJOIN`` (which are rewritten with the ``_xlfn.`` prefix and
                dynamic-array metadata automatically). Structure is checked —
                unbalanced parentheses or quotes raise — but function names are
                not, so ``=NOTAFUNC(A1)`` reaches the file and shows ``#NAME?``.
                There is no ``{last}``: rows are still
                streaming when these are written, so the final row is unknown;
                use ``totals_row`` for whole-column formulas.
            page_setup: Page and print settings as one mapping, because Excel
                has about twenty of them and a keyword each would double this
                signature. Keys: ``landscape``, ``paper_size``, ``margins``
                (a dict of ``left``/``right``/``top``/``bottom``/``header``/
                ``footer``; anything omitted keeps Excel's default),
                ``print_area`` as ``(first_row, first_col, last_row,
                last_col)``, ``repeat_rows`` and ``repeat_columns`` (an index
                or a ``(first, last)`` pair — this is what puts the header on
                every printed page), ``fit_to_pages`` as ``(width, height)``
                with ``0`` letting that dimension run on, ``scale``,
                ``center_horizontally``, ``center_vertically``,
                ``print_gridlines``, ``print_headings``, ``first_page_number``,
                and ``header``/``footer`` using Excel's ``&``-codes such as
                ``"&RPage &P of &N"``. An unknown key raises, as does setting
                ``scale`` and ``fit_to_pages`` together, which Excel cannot
                honour at once.
            conditional_formats: Per-column conditional formatting, as
                ``{column: rule}`` or ``{column: [rule, rule]}`` when a column
                needs more than one. A rule is a dict with a ``type``:
                ``cell`` (``criteria`` ``==``/``!=``/``>``/``>=``/``<``/``<=``
                with ``value``, or ``between``/``not_between`` with ``min`` and
                ``max``, plus a ``format``), ``data_bar`` (optional ``color``,
                ``bar_only``), ``2_color_scale`` and ``3_color_scale``
                (optional ``min_color``, ``mid_color``, ``max_color``),
                ``text`` (``contains``/``does_not_contain``/``begins_with``/
                ``ends_with`` with ``value`` and ``format``), ``top``
                (``top``/``bottom``/``top_percent``/``bottom_percent`` with
                ``value``, default top 10), ``average``
                (``above``/``below``/``equal_or_above``/``equal_or_below``),
                ``duplicate``/``unique``, ``icon_set`` (``icons`` such as
                ``3_arrows``, with optional ``thresholds``,
                ``threshold_type``, ``reverse``, ``icons_only``),
                ``blank``/``no_blanks``/``error``/``no_errors`` (``format``),
                ``formula`` (``value``, a formula for the first data cell where
                ``{row}`` or ``{first}`` is that row, as in ``"=$C{row}>3000"``,
                plus ``format``) and ``date`` (``criteria`` such as
                ``last_7_days`` or ``this_month``, plus ``format``). A
                ``data_bar`` also takes ``border_color``, ``negative_color``,
                ``negative_border_color``, ``axis_color``, ``axis_position``,
                ``direction``, ``solid``, ``border`` and ``classic``.

                Rules cover the column's data rows only — never the header —
                and the range follows the rows actually written, so no manual
                bounds. An unknown column warns and is skipped; an unknown
                type or criteria raises.
            sheet_view: How the sheet presents on screen, as one mapping:
                ``tab_color``, ``gridlines`` (on screen), ``zoom``,
                ``right_to_left``, ``hidden``, ``selected``. Separate from
                ``page_setup``, which is about paper. An unknown key raises, as
                does ``hidden`` with ``selected`` — Excel rejects a workbook
                whose active sheet is hidden.
            ignore_errors: Suppress Excel's green error triangles on a column.
                A list of column names means ``number_stored_as_text`` — the
                reason anyone wants this, since an ID, SKU or postcode column
                is digits stored as text on purpose and Excel flags every cell
                of it. A dict maps a column to another error name instead —
                one per column, never a list, since Excel allows a single
                ignore rule per cell. Covers the data rows only; an unknown
                column warns and is skipped.
            data_validations: Per-column data validation, as
                ``{column: rule}``. A rule is a dict with a ``type``:
                ``list`` (``values``, a list of strings — the dropdown, and the
                reason most people want this; Excel caps the inline list at 255
                characters including separators and a longer one raises),
                ``whole_number``/``decimal``/``text_length`` (``criteria``
                ``==``/``!=``/``>``/``>=``/``<``/``<=`` with ``value``, or
                ``between``/``not_between`` with ``min`` and ``max``; a
                fraction given to the two integer kinds raises rather than
                being truncated), ``custom`` (``formula``, for the first data
                cell with ``{row}`` or ``{first}`` for that row, as in
                ``"=MOD(B{row},10)=0"``), or ``any``.

                Every type except ``any`` also takes ``input_title``,
                ``input_message``, ``error_title``, ``error_message``,
                ``error_style`` (``stop``, ``warning``, ``information``) and
                ``ignore_blank``; ``show_dropdown`` is for ``list`` only, and
                ``any`` takes just ``input_title`` and ``input_message``. Rules
                cover the data rows only, never the header; an unknown column
                warns and is skipped.
            outline: Collapsible row and column groups — the ``+``/``-``
                brackets in Excel's margin — as one mapping. ``rows`` takes a
                list of ``{"from": int, "to": int}`` by 0-based sheet row
                (matching ``row_heights``), ``columns`` a list of
                ``{"from": name, "to": name}`` by header name, both with an
                optional ``collapsed``. ``symbols_above`` and
                ``symbols_to_left`` choose which side the summary sits on.

                An unknown column name warns and is skipped.
            notes: Notes on header cells, as ``{column: text}`` — where to say
                what a column means without widening it or adding a legend
                sheet. The value may instead be a dict with ``text`` plus any
                of ``author``, ``width``, ``height`` (pixels, above 0),
                ``visible`` and ``background_color``. An unknown column warns and is skipped.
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

                A value is text, ``RichText``, a number, a bool, a date, a time or
                ``None``; text is never read as a formula, so a formula goes under
                ``formula``. The dict form
                also takes ``format`` and ``note``. Cells on or above the header row
                keep constant-memory mode; one below it is written after the data and
                needs the sheet buffered.
            images: Images anchored to cells, as a list of dicts. Each needs
                ``path`` or ``data`` (raw bytes, for a logo already in memory)
                and takes ``row``/``col`` (0-based, default 0), ``scale`` or
                the per-axis ``scale_x``/``scale_y``, ``fit_to_cell`` with
                ``keep_aspect_ratio``, ``alt_text`` and ``url``. Placed by
                index rather than by column name, since an image floats above
                the grid instead of belonging to a column. Identical images are
                stored once.
            textboxes: Textboxes floating above the grid, as a list of dicts,
                placed by 0-based ``row`` and ``col`` like images:

                    ```python
                    textboxes=[{"text": "Figures are provisional", "row": 1, "col": 6,
                                "fill": "#FFF2CC", "border": "#BF9000", "bold": True}]
                    ```

                Also takes ``width`` and ``height`` (pixels, at least 5),
                ``font_color``, ``font_size`` (1 to 4000 points), ``italic``,
                ``align`` (``left``, ``center``, ``right``), ``valign``
                (``top``, ``middle``, ``bottom``), ``url`` and ``alt_text``.
                ``border`` is a colour, or ``False`` for none.
            buttons: Buttons that run a macro, as a list of dicts placed by
                0-based ``row`` and ``col`` like images. Each needs ``macro``, the
                name of a macro in ``vba_project``, and takes ``caption``,
                ``width``, ``height`` (pixels, above 0) and ``alt_text``. Without a
                ``vba_project`` they warn, having no macro to run.
            sparklines: A one-cell chart per data row, as ``{column: rule}``.
                The column is one left empty in the records; ``from`` and
                ``to`` name the span each row summarises:

                    ```python
                    rows = [{"q1": 1, "q2": 5, "q3": 3, "q4": 8, "trend": None}]
                    sparklines={"trend": {"from": "q1", "to": "q4"}}
                    ```

                Also takes ``type`` (``line``, ``column``, ``win_lose``),
                ``color``, ``style`` and the toggles ``high_point``,
                ``low_point``, ``first_point``, ``last_point``, ``markers``,
                ``negative_points``, ``axis`` and ``right_to_left``.

                The target column must already exist: appending one would mean
                reaching into the header assembly and column accounting that
                ``formula_columns`` uses, in both row loops, for far more cost
                than the feature is worth. An unknown column warns and is
                skipped.
            charts: Charts anchored to a cell, as a list of dicts. Each needs a
                ``type`` and a ``series``:

                    ```python
                    charts=[{"type": "column", "series": ["q1", "q2"],
                             "categories": "region", "title": "Quarterly"}]
                    ```

                ``series`` is a list of column names, or of dicts with
                ``values`` and an optional ``name`` — left out, the series name
                links to that column's header cell so the legend follows the
                header. ``categories`` names the column used for axis labels.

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
                ``name``, ``equation`` and ``r_squared``. Error bars: ``fixed`` (needs
                ``value``), ``percent``, ``std_dev``, ``std_err``. A series on the
                secondary axis is drawn against ``y2_axis``.

                Types: ``area``, ``bar``, ``column``, ``line`` (each also with
                ``_stacked`` and ``_percent_stacked``), ``pie``, ``doughnut``,
                ``radar``, ``radar_with_markers``, ``radar_filled``,
                ``scatter``, ``scatter_smooth``, ``stock``.

                Also takes ``row``/``col``, ``title``, ``x_axis``, ``y_axis``, ``y2_axis``,
                ``width``, ``height``, ``style`` and ``legend``. Left unplaced,
                a chart lands one column clear of the data and level with the
                header rather than on top of the table; further unplaced
                charts stack below it. Two charts at one cell raise. Series cover the data
                rows only. An unknown column warns and skips that chart, since
                a chart missing a series draws a misleading picture. A scatter
                chart is refused without ``categories`` — they are its x values
                rather than labels, so there is nothing to default them to.
            table: Turn the header and data into an Excel table: ``True`` for
                Excel's defaults, or a dict of ``name``, ``style`` (``"medium9"``,
                ``"Light 1"``, ``"none"``...), ``banded_rows``, ``banded_columns``,
                ``first_column``, ``last_column`` and ``autofilter``. A
                ``totals_row`` becomes the table's own totals row, where an aggregate
                is a ``SUBTOTAL`` that skips filtered-out rows. The table brings its
                own filter buttons, so ``autofilter=True`` alongside it raises. A
                sheet with a table is written buffered rather than in constant
                memory.
            columns: Select and order this sheet's data columns by name. A name
                that is not in the data, or one listed twice, raises
                ``ValueError``; a key a record carries outside the list is
                dropped. Overrides the ``columns`` given to the constructor,
                for this sheet. Applies to CSV/TSV output too.

        Raises:
            ValueError: If the sheet name is invalid (validated on save), or a
                merge range overlaps the header/data rows.
        """
        # Each is iterable, so it would otherwise fail on its first item.
        if isinstance(data, dict):
            raise TypeError(
                "data: a dict is not a list of rows: wrap one row as [row], or pass "
                "pandas.DataFrame(...)"
            )
        if isinstance(data, (str, bytes)):
            raise TypeError(
                "data: a str or bytes is not a list of rows: pass a list of dicts, a DataFrame or "
                "an Arrow table"
            )
        self._sheets.append((name, data))
        self._saved = False
        # Only options actually given are recorded, so the writers keep their
        # own defaults for the rest — and a CSV target only warns about options
        # that were really set.
        for option, value in {
            "column_width": column_width,
            "column_widths": column_widths,
            "column_formats": column_formats,
            "header_format": header_format,
            "dedupe_strings": dedupe_strings,
            "header_row": header_row,
            "merge_ranges": merge_ranges,
            "row_heights": row_heights,
            "row_formats": row_formats,
            "banded_rows": banded_rows,
            # An empty dict is "on with defaults", as in write_worksheet.
            "autofilter": True if autofilter == {} else autofilter,
            "url_columns": url_columns,
            "totals_row": totals_row,
            "totals_label": totals_label,
            "totals_format": totals_format,
            "formula_columns": formula_columns,
            "page_setup": page_setup,
            "conditional_formats": conditional_formats,
            "sheet_view": sheet_view,
            "ignore_errors": ignore_errors,
            "data_validations": data_validations,
            "outline": outline,
            "notes": notes,
            "note_columns": note_columns,
            "cells": cells,
            "images": images,
            "textboxes": textboxes,
            "buttons": buttons,
            "sparklines": sparklines,
            "charts": charts,
            "table": True if table == {} else table,
            "columns": columns,
        }.items():
            # Not ``if value``: 0 is a real width, and an array-like such as
            # ``df.columns`` has no truth value. False is every bool's default.
            if value is None or value is False or (option == "header_row" and value == 0):
                continue
            self._per_sheet.setdefault(option, {})[name] = value
        return self

    def chartsheet(self, name: str, source: str, chart: ChartBase) -> "FastExcel":
        """Add a sheet that is only a chart, drawn from the data sheet ``source``.

        The tab goes where this call is, among the ``sheet()`` calls, so a
        chart can open the workbook ahead of its data:

            ```python
            (FastExcel("report.xlsx")
                .chartsheet("Overview", source="Sales",
                            chart={"type": "column", "series": ["q1", "q2"],
                                   "categories": "region"})
                .sheet("Sales", rows)
                .save())
            ```

        ``chart`` takes every key of a ``charts`` entry except ``row``,
        ``col``, ``width`` and ``height``: it fills its tab. ``source`` may
        come later in the chain. A column the data sheet lacks raises
        ``ValueError`` on save: unlike a chart beside the data, a chartsheet
        without its chart would be an empty tab.

        Args:
            name: The tab name.
            source: The data sheet the series and categories read.
            chart: The chart, as for ``charts``.

        Returns:
            Self, for chaining.
        """
        # RuntimeError, as for any reused sheet name. Overwriting would also
        # count the old entry in the position below.
        if name in self._chartsheets:
            raise RuntimeError(f"chartsheet '{name}' is already added")
        if not isinstance(chart, dict):
            raise TypeError(
                f"chartsheet {name!r}: chart must be a dict, not {type(chart).__name__}"
            )
        position = len(self._sheets) + len(self._chartsheets)
        given = [key for key in ("source", "position") if key in chart]
        if given:
            raise ValueError(
                f"chartsheet {name!r}: the chart dict cannot hold {' or '.join(given)}: source is "
                "this method's argument, and the tab goes where this call is in the chain"
            )
        self._chartsheets[name] = {**chart, "source": source, "position": position}
        self._saved = False
        return self

    # -- output -------------------------------------------------------------

    def _excel_only_options(self) -> List[str]:
        """Names of set options that only apply to ``.xlsx`` output.

        ``sanitize_formulas`` is left out because it is CSV-only.
        """
        workbook_wide = {
            "autofit": self._autofit,
            "float_format": self._float_format,
            "datetime_format": self._datetime_format,
            "index_columns": self._index_columns,
            "bold_headers": self._bold_headers,
            # ``freeze(row=0)`` freezes nothing.
            "freeze": any(v for panes in self._freeze_panes.values() for v in panes.values()),
            "compression_level": self._compression_level,
            "properties": self._properties,
            "defined_names": self._defined_names,
            "chartsheet": self._chartsheets,
            "vba_project": self._vba_project,
        }

        # An empty container does nothing in xlsx either. Not ``if value``: an
        # array-like such as ``df.columns`` has no truth value.
        def does_something(value: Any) -> bool:
            if isinstance(value, (dict, list, tuple)):
                return bool(value)
            # An array-like (a pandas Index) by its length.
            try:
                return len(value) > 0
            except TypeError:
                return True

        def is_set(value: Any) -> bool:
            if value is None or value is False or (isinstance(value, (int, str)) and not value):
                return False
            return does_something(value)

        names = [name for name, value in workbook_wide.items() if is_set(value)]
        # Empty still means something here: ``password=""`` and
        # ``protection={}`` both protect the sheet.
        if self._password is not None:
            names.append("password")
        if self._protection is not None:
            names.append("protection")

        # ``columns`` applies to CSV too, so it is never reported as dropped.
        names += [
            option
            for option, values in self._per_sheet.items()
            if option != "columns" and any(does_something(v) for v in values.values())
        ]
        return names

    def _csv_only_options(self) -> List[str]:
        """Names of set options that only apply to CSV/TSV output."""
        given = {
            "header": not self._header,
            "bom": self._bom,
            "sanitize_formulas": self._sanitize_formulas,
        }
        return [name for name, value in given.items() if value]

    def _one_shot(self) -> bool:
        """Whether a sheet's data is an iterator or stream that a save consumes."""
        return any(_consumable(data) for _, data in self._sheets)

    def save(self) -> None:
        """Write all sheets to the target file or buffer.

        Writes the format given as ``output_format``, or the one implied by the
        target's extension: ``.csv`` → CSV, ``.tsv`` → TSV, anything else
        (including a buffer) → Excel.

        Inside a ``with`` block, calling ``save()`` yourself means the block's
        exit never saves. A change made after that save, or a save that
        failed, is not written: the exit warns instead.

        Raises:
            ValueError: If no sheets have been added, a sheet name or option
                is invalid, or a value cannot be written.
            TypeError: If a sheet's data is not a list of dicts, a DataFrame
                or an Arrow table.
            RuntimeError: If an earlier save may have read a sheet's data
                from an iterator or Arrow stream, which would now write that
                sheet empty; if an earlier save wrote to a buffer, or failed
                with an ``OSError`` from the buffer's own write, which a
                second save would append to; or if two sheets share a name
                (compared ignoring case).
            OSError: If there are filesystem errors while writing.
        """
        self._save()

    def _save(self) -> None:
        if not self._sheets:
            raise ValueError("No sheets added. Call .sheet() before .save().")
        if self._consumed:
            raise RuntimeError(
                "an earlier save() may have read a sheet's data from an iterator or Arrow "
                "stream, so saving again could write that sheet empty; build a new FastExcel "
                "with fresh data."
            )
        if self._wrote_buffer:
            raise RuntimeError(
                "an earlier save() may have written to this buffer, and saving again would append "
                "a second copy; build a new FastExcel, or save to a fresh buffer."
            )
        self._save_called = True
        self._saved = False

        output_format = self._output_format or _detect_format(self._target)
        delimiter = _FORMATS[output_format]
        if delimiter is not None:
            if len(self._sheets) > 1:
                raise ValueError(
                    f"CSV/TSV output supports a single sheet; got {len(self._sheets)}."
                )
            sheet_name, data = self._sheets[0]
            ignored = self._excel_only_options()
            if ignored:
                # Macros only survive in a macro-enabled workbook.
                target = "an Excel '.xlsm'" if "vba_project" in ignored else "an Excel '.xlsx'"
                _warn(
                    "CSV/TSV output ignores Excel-only options: "
                    f"{', '.join(ignored)}. "
                    f"The file will contain unformatted values; write to "
                    f"{target} target if you need them."
                )
            # Before the write: one that fails part-way has used up some rows,
            # and has already handed some of them to a buffer.
            self._consumed = self._one_shot()
            self._wrote_buffer = not isinstance(self._target, (str, _os.PathLike))
            write_csv(
                data,
                self._target,
                delimiter=delimiter,
                sanitize_formulas=self._sanitize_formulas,
                bom=self._bom,
                columns=self._per_sheet.get("columns", {}).get(sheet_name, self._columns),
                header=self._header,
                na_rep=self._na_rep,
                inf_value=self._inf_value,
            )
            self._saved = True
            return

        # One path for one sheet and for many: ``write_worksheets`` takes the
        # same options keyed by sheet name, which is how ``_per_sheet`` already
        # stores them. Its key ``"general"`` means every sheet, so each sheet
        # gets an explicit entry (None when unset): otherwise a sheet named
        # "general" would hand its options to all the others.
        names = [name for name, _ in self._sheets]
        per_sheet: Dict[str, Any] = {
            option: {name: values.get(name) for name in names}
            for option, values in self._per_sheet.items()
            if values
        }
        if self._columns is not None:
            # The constructor's selection is the default for every sheet; a
            # ``sheet(columns=...)`` entry wins over it.
            given = self._per_sheet.get("columns", {})
            per_sheet["columns"] = {name: given.get(name, self._columns) for name in names}
        unknown = [key for key in self._freeze_panes if key is not None and key not in names]
        if unknown:
            _warn(
                f"FastExcel: freeze(sheet=...) names no sheet: {', '.join(map(repr, unknown))}; "
                "it is ignored."
            )
        freeze_panes = None
        if self._freeze_panes:
            # Both fields on every sheet, 0 meaning none, for the same reason.
            workbook_wide = self._freeze_panes.get(None, {})
            freeze_panes = {
                name: {"row": 0, "col": 0, **workbook_wide, **self._freeze_panes.get(name, {})}
                for name in names
            }
        ignored = self._csv_only_options()
        if ignored:
            _warn(
                f"Excel output ignores CSV-only options: {', '.join(ignored)}. Write to a "
                "'.csv' or '.tsv' target, or pass output_format, if you need them."
            )
        self._consumed = self._one_shot()
        # ``output_format`` overruled a '.csv' or '.tsv' extension on purpose,
        # so the writer's warning about it would only repeat the request.
        token = _quiet_extension.set(_detect_format(self._target) != "xlsx")
        try:
            write_worksheets(
                self._sheets,
                self._target,
                password=self._password,
                freeze_panes=freeze_panes,
                float_format=self._float_format,
                datetime_format=self._datetime_format,
                index_columns=self._index_columns,
                autofit=self._autofit,
                bold_headers=self._bold_headers,
                na_rep=self._na_rep,
                inf_value=self._inf_value,
                compression_level=self._compression_level,
                properties=self._properties,
                protection=self._protection,
                defined_names=self._defined_names,
                chartsheets=self._chartsheets or None,
                vba_project=self._vba_project,
                **per_sheet,
            )
        except OSError:
            # The target's own write failed, possibly after taking part of the file.
            self._wrote_buffer = not isinstance(self._target, (str, _os.PathLike))
            raise
        finally:
            _quiet_extension.reset(token)
        self._saved = True
        self._wrote_buffer = not isinstance(self._target, (str, _os.PathLike))


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

__all__ = [
    # Class API
    "FastExcel",
    # Format API
    "Format",
    "RichText",
    # Functional API
    "write_csv",
    "write_worksheet",
    "write_worksheets",
    # Utilities
    "validate_sheet_name",
    # Option shapes, for annotating the dicts you pass in
    "BinaryWriter",
    "Chart",
    "ChartBase",
    "ChartErrorBars",
    "ChartSeries",
    "ChartTrendline",
    "Charts",
    "Chartsheet",
    "ConditionalFormats",
    "ConditionalRule",
    "DataValidation",
    "DataValidations",
    "DocProperties",
    "Image",
    "Images",
    "Textbox",
    "Textboxes",
    "Button",
    "Buttons",
    "Margins",
    "Note",
    "Notes",
    "CellSpec",
    "Cells",
    "Outline",
    "OutlineColumnGroup",
    "OutlineRowGroup",
    "PageSetup",
    "Protection",
    "SheetView",
    "Sparkline",
    "Sparklines",
    "FilterRule",
    "FilterSpec",
    "TableOptions",
    # Metadata
    "get_version",
    "get_name",
    "get_authors",
    "get_description",
    "get_repository",
    "get_homepage",
    "get_license",
    # Convenience
    "__version__",
]
