"""Timezone-aware datetime columns, turned into their local wall clock.

Excel has no timezone, so an aware datetime is written as its own local wall
clock: 12:00 UTC converted to Asia/Jakarta is written as 19:00, which is what
the frame shows when printed. A Python ``datetime`` gets that for free, since
its hour and minute fields are the local wall clock. An Arrow timestamp
column is stored as UTC instants plus a zone name, and turning the name into
an offset takes a timezone database. The DataFrame libraries already carry
one, so the conversion happens here, with their own vectorised methods,
before the frame is handed to the Arrow export:

- polars: ``dt.replace_time_zone(None)``
- pandas: ``dt.tz_localize(None)``

Only the aware columns are rewritten. A frame without any comes back as the
same object, untouched. The Rust writer calls :func:`local_wall_clock` for
xlsx output only; CSV keeps the instant and writes its offset.
"""

from __future__ import annotations

import sys
from datetime import datetime
from operator import attrgetter
from typing import Any, List, Optional, Tuple


def frame_kind(obj: Any) -> Optional[str]:
    """Return ``"pandas"`` or ``"polars"`` for a DataFrame of that library, else ``None``.

    Matched with ``isinstance``, so a subclass (``geopandas.GeoDataFrame``,
    ``class MyDF(pd.DataFrame)``) counts. A library that is not imported
    cannot have made ``obj``, so it is never imported here.
    """
    for library in ("polars", "pandas"):
        module = sys.modules.get(library)
        frame_type = getattr(module, "DataFrame", None)
        if frame_type is not None and isinstance(obj, frame_type):
            return library
    return None


def refuse_unsupported(obj: Any) -> None:
    """Raise ``TypeError`` for a pandas or polars object that is not a DataFrame.

    A ``Series`` or ``LazyFrame`` would otherwise reach a write path built
    for a DataFrame and fail there with an ``AttributeError``.
    """
    if frame_kind(obj) is not None:
        return
    for cls in type(obj).__mro__:
        library = cls.__module__.split(".")[0]
        if library in ("pandas", "polars"):
            name = type(obj).__name__
            hint = {"Series": " Call .to_frame() first.", "LazyFrame": " Call .collect() first."}
            raise TypeError(
                f"cannot write a {library} {name}: the data must be a pandas or polars "
                "DataFrame, an Arrow table or stream, or an iterable of dicts."
                + hint.get(cls.__name__, "")
            )


def local_wall_clock(frame: Any, positions: Optional[List[int]] = None) -> Any:
    """Return ``frame`` with its aware datetime columns as local wall clock.

    With ``positions`` left out, the aware columns are found from the frame's
    schema or dtypes, which reads metadata only. The writer passes the
    columns' positions when the Arrow export shows an aware column that pass
    did not see, such as a pandas object column of aware ``datetime`` values.
    Positions, not names: pyarrow names a tuple or bytes label differently
    from ``str(label)``.

    Returns ``None`` when ``positions`` is given but ``frame`` is neither a
    polars nor a pandas DataFrame, so the caller can say why it cannot write
    it. Without ``positions``, such an object is returned unchanged.
    """
    library = frame_kind(frame)
    if library == "polars":
        return _polars(frame, positions)
    if library == "pandas":
        return _pandas(frame, positions)
    return None if positions else frame


def arrow_ready(frame: Any) -> Any:
    """Return ``frame`` with any polars ``Null`` column cast to ``String``.

    A polars ``Object`` column raises ``ValueError``, which sends the frame
    to the column-by-column writer: it writes each value as it writes a
    pandas object column's, where the export would hold opaque bytes (and
    some polars versions abort the process exporting it).

    polars exports a ``Null`` column with a buffer the Arrow C interface does
    not define for that type, which the Rust reader refuses, so the writer
    used to fall back to its slow path. A ``String`` column of nulls writes
    the same cells. The Rust writer calls this before every Arrow export,
    for xlsx and CSV alike; anything else comes back untouched.
    """
    if frame_kind(frame) != "polars":
        return frame
    import polars as pl

    for name, dtype in frame.schema.items():
        if dtype == pl.Object:
            raise ValueError(
                f"column '{name}' has polars type Object, which cannot be written. "
                "Convert the column to a string or a number first."
            )
    if pl.Null not in frame.dtypes:
        return frame
    return frame.with_columns(pl.col(pl.Null).cast(pl.String))


def _polars(frame: Any, positions: Optional[List[int]]) -> Any:
    import polars as pl
    from polars.exceptions import PanicException

    if positions is None:
        positions = [
            i
            for i, dtype in enumerate(frame.dtypes)
            if isinstance(dtype, pl.Datetime) and dtype.time_zone is not None
        ]
        if not positions:
            return frame
    # ``pl.col`` (also behind ``get_column`` and ``Series.dt``) reads a name like ``^x.*$``
    # as a regex, so convert each column under a plain alias.
    columns = []
    for i in positions:
        try:
            columns.append(
                frame.to_series(i).alias("_").dt.replace_time_zone(None).alias(frame.columns[i])
            )
        except MemoryError:
            raise
        # polars aborts with a PanicException, a BaseException, on some values.
        except (Exception, PanicException) as exc:
            raise ValueError(
                f"column '{frame.columns[i]}' holds a datetime whose local time cannot be "
                f"worked out: {exc}"
            ) from None
    return frame.with_columns(columns)


def _dictionary_values(dtype: Any) -> Any:
    """The value type of a dictionary-encoded ``ArrowDtype``, else ``None``."""
    arrow_type: Any = getattr(dtype, "pyarrow_dtype", None)
    # Only a ``DictionaryType`` has ``index_type``; a list type also has ``value_type``.
    if getattr(arrow_type, "index_type", None) is None:
        return None
    return arrow_type.value_type


def _is_aware_dtype(dtype: Any) -> bool:
    # ``DatetimeTZDtype`` carries ``tz``; an ``ArrowDtype`` timestamp keeps it
    # on its pyarrow type, a dictionary-encoded one on its value type. None
    # of these checks needs pyarrow imported.
    # A ``category`` column of datetimes keeps the zone on its categories.
    if getattr(dtype, "tz", None) is not None:
        return True
    categories = getattr(dtype, "categories", None)
    if categories is not None and _is_aware_dtype(categories.dtype):
        return True
    if getattr(_dictionary_values(dtype), "tz", None) is not None:
        return True
    return getattr(getattr(dtype, "pyarrow_dtype", None), "tz", None) is not None


def _naive(value: Any) -> Any:
    if isinstance(value, datetime) and value.tzinfo is not None:
        return value.replace(tzinfo=None)
    return value


def _pandas(frame: Any, positions: Optional[List[int]]) -> Any:
    import pandas as pd  # type: ignore[import-untyped, unused-ignore]

    if positions is None:
        positions = [i for i, dtype in enumerate(frame.dtypes) if _is_aware_dtype(dtype)]
        if not positions:
            return frame
    # The writer refuses two columns whose labels print the same (``True`` and
    # ``1``, ``1`` and ``"1"``), so refuse them here with its message. Columns
    # are then read and written by position: pandas also treats ``True == 1``
    # as one label.
    labels = [str(label) for label in frame.columns]
    seen = set()
    for label in labels:
        if label in seen:
            raise ValueError(
                f"the data has two columns named '{label}'. Two columns with one header make "
                "every option keyed by column name ambiguous; rename one before writing."
            )
        seen.add(label)
    # A shallow copy: the caller's frame is left alone, and the columns not
    # rewritten are shared rather than copied.
    out = frame.copy(deep=False)
    for i in positions:
        column = frame.iloc[:, i]
        categories = getattr(column.dtype, "categories", None)
        if isinstance(categories, pd.DatetimeIndex):
            # Still a category: only the categories change, unless two of
            # them share a wall clock (the hour repeated when DST ends).
            local = categories.tz_localize(None)
            if local.is_unique:
                out.isetitem(i, column.cat.rename_categories(local))
                continue
        if categories is not None:
            # ArrowDtype or object categories, or a clash above: decode the
            # column and convert its values.
            column = column.astype(categories.dtype)
        values = _dictionary_values(column.dtype)
        if values is not None and getattr(values, "tz", None) is not None:
            # pandas has no ``.dt`` for a dictionary column; decode it first.
            column = _wall_clock(column.astype(type(column.dtype)(values)))
        elif _is_aware_dtype(column.dtype):
            column = _wall_clock(column)
        else:
            # An object column has no ``.dt``. Each value keeps its own wall
            # clock, exactly as a list of dicts would, which also covers a
            # column mixing several offsets.
            column = column.map(_naive)
        out.isetitem(i, column)
    return out


def _wall_clock(column: Any) -> Any:
    """Drop the zone of an aware column, keeping each value's wall clock."""
    import pandas as pd

    if isinstance(column.dtype, pd.ArrowDtype):
        # pandas before 3 drops an ArrowDtype zone but keeps the UTC values.
        import pyarrow as pa  # type: ignore[import-untyped, unused-ignore]
        import pyarrow.compute as pc  # type: ignore[import-untyped, unused-ignore]

        local = pc.local_timestamp(pa.array(column))
        return pd.Series(
            local, dtype=pd.ArrowDtype(local.type), index=column.index, name=column.name
        )
    return column.dt.tz_localize(None)


def misread_timestamp(frame: Any, fields: List[Tuple[int, str]]) -> Optional[Tuple[int, Any, bool]]:
    """Find a value in a pandas object column that pyarrow would export wrongly.

    pyarrow picks an object column's type from its first value and converts
    the rest to it:

    - A ``Timestamp`` outside the years 1 to 9999 is converted from its
      placeholder C-level year, so the export would hold 1971 or 1972.
    - A ``datetime64`` with a unit multiplier (``[10ms]``) is converted as if
      the multiplier were 1.
    - A ``datetime`` in a date field loses its time.
    - An aware value in a naive timestamp field is converted to UTC, and a
      naive value in an aware field is labelled UTC.
    - An aware ``time`` loses its offset.
    - A number or a text is converted to the field's type, so ``7`` after a
      datetime would be written as a moment in 1970.
    - A bool in a number field becomes 1 or 0.

    The writer passes ``(position, kind)`` for the date (``"date"``), naive
    and aware timestamp (``"naive"``, ``"aware"``), time (``"time"``) and
    number (``"number"``) fields in the export; only the object columns among them, and category
    columns with object categories, are read. Returns the first column
    position, the value, and whether to refuse it: a naive year below 0 or
    past 9999 has no output, and the column-by-column writer handles the rest
    (CSV writes year 0, and an aware value is judged there by the year it is
    written in). ``None`` when there is nothing.
    """
    if frame_kind(frame) != "pandas":
        return None
    import datetime as dt

    import numpy as np
    import pandas as pd

    # Once for the frame: only object columns and categories are read.
    readable = [d == object or isinstance(d, pd.CategoricalDtype) for d in frame.dtypes]  # noqa: E721
    for i, kind in fields:
        if not readable[i]:
            continue
        column = frame.iloc[:, i]
        categories = getattr(column.dtype, "categories", None)
        if categories is not None:
            column = categories
        if column.dtype != object:
            continue
        if kind == "number":
            # Only a bool is converted silently; an int among floats is
            # widened, which is kept. pandas tells a column with no bool
            # apart in C, so only a mixed one is walked.
            if pd.api.types.infer_dtype(column, skipna=True) not in ("mixed", "mixed-integer"):
                continue
            for value in column:
                if isinstance(value, (bool, np.bool_)):
                    return i, value, False
            continue
        # A column of plain dates, or of datetimes all naive or all aware, is
        # what a date or timestamp field holds; telling it apart in C skips
        # the walk below.
        types = set(map(type, column))
        if kind == "date" and types <= {dt.date, type(None)}:
            continue
        if kind in ("naive", "aware") and types == {dt.datetime}:
            zones = set(map(attrgetter("tzinfo"), column))
            if (zones == {None}) if kind == "naive" else (None not in zones):
                continue
        for value in column:
            if value is None or type(value).__name__ in ("NAType", "NaTType"):
                continue
            if isinstance(value, float) and value != value:  # NaN, a missing value
                continue
            if isinstance(value, dt.datetime):
                year = value.year
                aware = value.tzinfo is not None
                if not 1 <= year <= 9999:
                    return i, value, not aware and not 0 <= year <= 9999
                if kind in ("date", "time") or aware != (kind == "aware"):
                    return i, value, False
            elif isinstance(value, dt.time):
                if kind != "time" or value.tzinfo is not None:
                    return i, value, False
            elif isinstance(value, np.datetime64):
                if np.isnat(value):
                    continue
                if kind == "time" or np.datetime_data(value.dtype)[1] != 1:
                    return i, value, False
            elif isinstance(value, dt.date):
                if kind != "date":
                    return i, value, False
            else:
                # A number or a text, which pyarrow would convert to the
                # field's type: 7 in a timestamp column becomes 1970.
                return i, value, False
    return None


def refuse_polars_far_years(frame: Any, positions: List[int]) -> None:
    """Refuse a polars date outside the years 1 to 9999 on the column-by-column path.

    That path reads each column as Python values, and Python has no date
    outside those years: polars raises or aborts converting one. Only the
    columns at ``positions`` are checked; an aware column by its local year
    and its UTC year, both of which the conversion passes through.
    """
    if frame_kind(frame) == "pandas" or not hasattr(frame, "get_column"):
        return
    import polars as pl
    from polars.exceptions import PanicException

    names, dtypes = frame.columns, frame.dtypes
    for i in positions:
        if dtypes[i] != pl.Date and not isinstance(dtypes[i], pl.Datetime):
            continue
        # Renamed: a name like ``^d.*$`` would be read as a regex.
        column = frame.to_series(i).alias("_")
        try:
            years = [column.dt.year()]
            if getattr(dtypes[i], "time_zone", None) is not None:
                years.append(column.dt.convert_time_zone("UTC").dt.year())
            # A value past chrono's range has a null year, or (polars 1.19)
            # aborts the call.
            nulls = column.null_count()
            far = any(
                y.null_count() > nulls or (y.min() is not None and (y.min() < 1 or y.max() > 9999))
                for y in years
            )
        except MemoryError:
            raise
        except (Exception, PanicException):
            far = True
        if far:
            raise ValueError(
                f"column '{names[i]}' holds a date outside the years 1 to 9999. This frame "
                "is written column by column, because another column (such as a polars "
                "Object column) cannot go through Arrow, and that path cannot read such a "
                "date. Convert that other column to a string or a number first."
            )
