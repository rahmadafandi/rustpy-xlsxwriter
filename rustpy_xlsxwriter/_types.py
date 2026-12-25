"""Shapes of the dict-valued options.

Most of this library's surface is a dict handed to ``sheet()``, and until these
existed a type checker saw ``Dict[str, Any]`` and a misspelled key only failed
at ``save()``. Each ``TypedDict`` here mirrors one ``KEYS`` array on the Rust
side, which is what actually rejects an unknown key;
``tests/test_option_types.py`` compares the two so they cannot drift apart.

Every one is ``total=False``: no key is required at the type level, because
which ones a rule needs depends on its ``type``, and Rust reports that with a
message naming the rule kind.

Containers are typed ``Mapping`` and ``Sequence`` so a dict or list built in a
variable (``{"name": 22}``, a ``dict[str, int]``) is accepted where a float is
expected. The writers still want a real ``dict`` where a mapping is taken, as
typeshed's own stubs assume of a ``Mapping`` argument.
"""

from __future__ import annotations

import datetime
import os
from typing import Any, Mapping, Optional, Protocol, Sequence, Tuple, TypedDict, Union

# At runtime too, so ``typing.get_type_hints`` resolves the rules that name them.
from .rustpy_xlsxwriter import Format, RichText

__all__ = [
    "BinaryWriter",
    "Button",
    "Buttons",
    "CellSpec",
    "Cells",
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
    "FilterRule",
    "FilterSpec",
    "Image",
    "Images",
    "Margins",
    "Note",
    "Notes",
    "Outline",
    "OutlineColumnGroup",
    "OutlineRowGroup",
    "PageSetup",
    "Protection",
    "SheetView",
    "Sparkline",
    "Sparklines",
    "TableOptions",
    "Textbox",
    "Textboxes",
]


class BinaryWriter(Protocol):
    """What a file-object target needs: a ``write`` taking bytes, such as a
    file opened in ``"wb"``, ``io.BytesIO`` or ``gzip.open(..., "wb")``."""

    def write(self, b: bytes, /) -> object: ...


class DocProperties(TypedDict, total=False):
    """Document properties, shown under File > Info in Excel."""

    title: str
    subject: str
    author: str
    manager: str
    company: str
    category: str
    keywords: str
    comment: str
    status: str
    hyperlink_base: str
    custom: Mapping[str, Union[str, int, float, bool, datetime.date, datetime.datetime]]


class Protection(TypedDict, total=False):
    """What a user may still do on a protected sheet.

    ``True`` allows the action. Anything left out keeps Excel's default:
    selecting cells and editing contents allowed, everything else locked.
    """

    select_locked_cells: bool
    select_unlocked_cells: bool
    format_cells: bool
    format_columns: bool
    format_rows: bool
    insert_columns: bool
    insert_rows: bool
    insert_links: bool
    delete_columns: bool
    delete_rows: bool
    sort: bool
    use_autofilter: bool
    use_pivot_tables: bool
    edit_scenarios: bool
    edit_objects: bool
    contents: bool


class TableOptions(TypedDict, total=False):
    """An Excel table over the header and data. ``True`` means all defaults."""

    name: str
    style: str
    banded_rows: bool
    banded_columns: bool
    first_column: bool
    last_column: bool
    autofilter: bool


class Margins(TypedDict, total=False):
    """Page margins in inches. Anything left out keeps Excel's default."""

    left: float
    right: float
    top: float
    bottom: float
    header: float
    footer: float


class PageSetup(TypedDict, total=False):
    """Page and print setup, passed as ``page_setup``."""

    landscape: bool
    paper_size: int
    margins: Margins
    print_area: Sequence[int]
    repeat_rows: Union[int, Sequence[int]]
    repeat_columns: Union[int, Sequence[int]]
    fit_to_pages: Sequence[int]
    scale: int
    center_horizontally: bool
    center_vertically: bool
    print_gridlines: bool
    print_headings: bool
    first_page_number: int
    header: str
    footer: str


class SheetView(TypedDict, total=False):
    """How Excel opens the sheet, passed as ``sheet_view``."""

    tab_color: str
    gridlines: bool
    zoom: int
    right_to_left: bool
    hidden: bool
    selected: bool


# ``from`` is a keyword, so these two need the functional form.
OutlineRowGroup = TypedDict(
    "OutlineRowGroup",
    {"from": int, "to": int, "collapsed": bool},
    total=False,
)
"""One row group: bounds are 0-based sheet row indices."""

OutlineColumnGroup = TypedDict(
    "OutlineColumnGroup",
    {"from": str, "to": str, "collapsed": bool},
    total=False,
)
"""One column group: bounds are header names."""


class Outline(TypedDict, total=False):
    """Collapsible row and column groups, passed as ``outline``."""

    rows: Sequence[OutlineRowGroup]
    columns: Sequence[OutlineColumnGroup]
    symbols_above: bool
    symbols_to_left: bool


class Note(TypedDict, total=False):
    """A cell note. A plain string is the short form for ``{"text": ...}``."""

    text: str
    author: str
    width: int
    height: int
    visible: bool
    background_color: str


class Textbox(TypedDict, total=False):
    """One textbox, placed by 0-based ``row`` and ``col``."""

    text: str
    row: int
    col: int
    width: int
    height: int
    fill: str
    border: Union[str, bool]
    font_color: str
    font_size: float
    bold: bool
    italic: bool
    align: str
    valign: str
    url: str
    alt_text: str


class Button(TypedDict, total=False):
    """A button that runs a macro, placed by 0-based ``row`` and ``col``."""

    macro: str
    caption: str
    row: int
    col: int
    width: int
    height: int
    alt_text: str


class Image(TypedDict, total=False):
    """One anchored image. Give either ``path`` or ``data``, not both."""

    path: Union[str, os.PathLike[str]]
    data: bytes
    row: int
    col: int
    scale: float
    scale_x: float
    scale_y: float
    fit_to_cell: bool
    keep_aspect_ratio: bool
    alt_text: str
    url: str


class ChartTrendline(TypedDict, total=False):
    """A trend line on a series. A plain type name is the short form."""

    type: str
    order: int
    period: int
    name: str
    equation: bool
    r_squared: bool


class ChartErrorBars(TypedDict, total=False):
    """Error bars on a series. A plain type name is the short form."""

    type: str
    value: float


class ChartSeries(TypedDict, total=False):
    """One series. A plain column name is the short form for ``{"values": ...}``."""

    values: str
    name: str
    color: str
    point_colors: Sequence[str]
    trendline: Union[str, ChartTrendline]
    error_bars: Union[str, ChartErrorBars]
    secondary_axis: bool


class ChartBase(TypedDict, total=False):
    """The keys every chart takes: a [`Chart`][rustpy_xlsxwriter.Chart] without
    its placement and size, which is what ``FastExcel.chartsheet()`` takes."""

    type: str
    series: Sequence[Union[str, ChartSeries]]
    categories: str
    title: str
    x_axis: str
    y_axis: str
    y2_axis: str
    style: int
    legend: bool


class Chart(ChartBase, total=False):
    """One chart anchored to a cell."""

    row: int
    col: int
    width: int
    height: int


class Chartsheet(ChartBase, total=False):
    """A sheet that is only a chart: a [`Chart`][rustpy_xlsxwriter.Chart] without ``row``,
    ``col``, ``width`` and ``height`` (it fills its tab), plus the data sheet
    it reads and, optionally, its position among all the sheets (0-based;
    left out, it goes after them)."""

    source: str
    position: int


# ``and`` and ``or`` are keywords, so this one has to use the functional form.
FilterRule = TypedDict(
    "FilterRule",
    {
        "criteria": str,
        "value": Union[str, float],
        "and": "FilterRule",
        "or": "FilterRule",
    },
    total=False,
)
"""One autofilter condition, with an optional second under ``and`` or ``or``."""

FilterSpec = Union[Sequence[Union[str, float, None]], FilterRule]
"""A column's filter: the values to keep (``None`` or NaN for blanks), or a condition."""


Sparkline = TypedDict(
    "Sparkline",
    {
        "from": str,
        "to": str,
        "type": str,
        "color": str,
        "style": int,
        "high_point": bool,
        "low_point": bool,
        "first_point": bool,
        "last_point": bool,
        "markers": bool,
        "negative_points": bool,
        "axis": bool,
        "right_to_left": bool,
    },
    total=False,
)
"""One sparkline. ``from`` and ``to`` are the header names it spans."""


class DataValidation(TypedDict, total=False):
    """One validation rule. Which keys apply depends on ``type``."""

    type: str
    criteria: str
    value: float
    min: float
    max: float
    values: Sequence[str]
    formula: str
    input_title: str
    input_message: str
    error_title: str
    error_message: str
    error_style: str
    show_dropdown: bool
    ignore_blank: bool


class ConditionalRule(TypedDict, total=False):
    """One conditional-format rule. Which keys apply depends on ``type``."""

    type: str
    criteria: str
    value: Union[float, str]
    min: float
    max: float
    format: Format
    color: str
    bar_only: bool
    min_color: str
    mid_color: str
    max_color: str
    border_color: str
    negative_color: str
    negative_border_color: str
    axis_color: str
    axis_position: str
    direction: str
    solid: bool
    border: bool
    classic: bool
    icons: str
    thresholds: Sequence[Union[float, str]]
    threshold_type: str
    reverse: bool
    icons_only: bool


class CellSpec(TypedDict, total=False):
    """One cell of ``cells``, for a value that needs a format, a note, or is
    a formula. A bare value is the short form for ``{"value": ...}``."""

    value: Union[
        str, RichText, float, int, bool, datetime.date, datetime.datetime, datetime.time, None
    ]
    formula: str
    format: Format
    note: str


# ---------------------------------------------------------------------------
# Collections, as the options actually arrive
# ---------------------------------------------------------------------------

Notes = Mapping[str, Union[str, Note]]
"""Notes keyed by column name."""

Images = Sequence[Image]
"""Images anchored to a cell."""

Textboxes = Sequence[Textbox]
"""Textboxes floating above the grid."""

Buttons = Sequence[Button]
"""Buttons that run a macro."""

Cells = Mapping[
    str,
    Union[
        str,
        RichText,
        float,
        int,
        bool,
        datetime.date,
        datetime.datetime,
        datetime.time,
        None,
        CellSpec,
    ],
]
"""Single cells keyed by A1 reference, such as ``{"A1": "Report"}``."""

Charts = Sequence[Chart]
"""Charts anchored to a cell."""

Sparklines = Mapping[str, Sparkline]
"""Sparklines keyed by the column they are drawn in."""

DataValidations = Mapping[str, DataValidation]
"""Validation rules keyed by column name."""

ConditionalFormats = Mapping[str, Union[ConditionalRule, Sequence[ConditionalRule]]]
"""Conditional formats keyed by column name."""

# Not in ``__all__``: the stub re-exports these with the other aliases it owns.

MergeRange = Union[
    Tuple[int, int, int, int, Any],
    Tuple[int, int, int, int, Any, Optional[Format]],
]
"""One merged cell range: ``(first_row, first_col, last_row, last_col, value)``,
optionally followed by a [`Format`][rustpy_xlsxwriter.Format]."""

UrlColumns = Union[Sequence[str], Mapping[str, str]]
"""Link columns — a list of column names, or ``{url column: display-text column}``.
A bare ``str`` is refused at runtime: wrap a single column name in a list."""

IgnoreErrors = Union[Sequence[str], Mapping[str, str]]
"""Error indicators to suppress, by column. A bare ``str`` is refused at runtime:
wrap a single column name in a list."""
