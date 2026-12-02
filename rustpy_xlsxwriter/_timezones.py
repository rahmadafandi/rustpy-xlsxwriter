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
from typing import Any, List, Optional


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


def local_wall_clock(frame: Any, names: Optional[List[str]] = None) -> Any:
    """Return ``frame`` with its aware datetime columns as local wall clock.

    With ``names`` left out, the aware columns are found from the frame's
    schema or dtypes, which reads metadata only. The writer passes ``names``
    when the Arrow export shows an aware column that pass did not see: a
    pandas object column of aware ``datetime`` values.

    Returns ``None`` when ``names`` is given but ``frame`` is neither a polars
    nor a pandas DataFrame, so the caller can say why it cannot write it.
    Without ``names``, such an object is returned unchanged.
    """
    library = frame_kind(frame)
    if library == "polars":
        return _polars(frame, names)
    if library == "pandas":
        return _pandas(frame, names)
    return None if names else frame


def arrow_ready(frame: Any) -> Any:
    """Return ``frame`` with any polars ``Null`` column cast to ``String``.

    polars exports a ``Null`` column with a buffer the Arrow C interface does
    not define for that type, which the Rust reader refuses, so the writer
    used to fall back to its slow path. A ``String`` column of nulls writes
    the same cells. The Rust writer calls this before every Arrow export,
    for xlsx and CSV alike; anything else comes back untouched.
    """
    if frame_kind(frame) != "polars":
        return frame
    import polars as pl

    if pl.Null not in frame.dtypes:
        return frame
    return frame.with_columns(pl.col(pl.Null).cast(pl.String))


def _polars(frame: Any, names: Optional[List[str]]) -> Any:
    import polars as pl

    if names is None:
        names = [
            name
            for name, dtype in frame.schema.items()
            if isinstance(dtype, pl.Datetime) and dtype.time_zone is not None
        ]
        if not names:
            return frame
    # ``pl.col`` (also behind ``get_column`` and ``Series.dt``) reads a name like ``^x.*$``
    # as a regex, so convert each column under a plain alias.
    return frame.with_columns(
        frame.to_series(frame.columns.index(name))
        .alias("_")
        .dt.replace_time_zone(None)
        .alias(name)
        for name in names
    )


def _is_aware_dtype(dtype: Any) -> bool:
    # ``DatetimeTZDtype`` carries ``tz``; an ``ArrowDtype`` timestamp keeps it
    # on its pyarrow type. Neither check needs pyarrow imported.
    # A ``category`` column of datetimes keeps the zone on its categories.
    if getattr(dtype, "tz", None) is not None:
        return True
    categories = getattr(dtype, "categories", None)
    if categories is not None and _is_aware_dtype(categories.dtype):
        return True
    return getattr(getattr(dtype, "pyarrow_dtype", None), "tz", None) is not None


def _naive(value: Any) -> Any:
    if isinstance(value, datetime) and value.tzinfo is not None:
        return value.replace(tzinfo=None)
    return value


def _pandas(frame: Any, names: Optional[List[str]]) -> Any:
    if names is None:
        names = [name for name, dtype in frame.dtypes.items() if _is_aware_dtype(dtype)]
        if not names:
            return frame
    else:
        # The writer passes Arrow field names, which are strings; the labels
        # may not be (``{0: ...}``).
        labels = {str(label): label for label in frame.columns}
        names = [labels[name] for name in names]
    # ``frame[name]`` of a repeated name is a DataFrame, not a column. The
    # writer refuses repeats anyway, so refuse them here with its message.
    repeated = frame.columns[frame.columns.duplicated()]
    if len(repeated):
        raise ValueError(
            f"the data has two columns named '{repeated[0]}'. Two columns with one header make "
            "every option keyed by column name ambiguous; rename one before writing."
        )
    # A shallow copy: the caller's frame is left alone, and the columns not
    # rewritten are shared rather than copied.
    out = frame.copy(deep=False)
    for name in names:
        column = frame[name]
        if getattr(column.dtype, "categories", None) is not None:
            # Still a category: only the categories change.
            out[name] = column.cat.rename_categories(column.cat.categories.tz_localize(None))
        elif _is_aware_dtype(column.dtype):
            out[name] = column.dt.tz_localize(None)
        else:
            # An object column has no ``.dt``. Each value keeps its own wall
            # clock, exactly as a list of dicts would, which also covers a
            # column mixing several offsets.
            out[name] = column.map(_naive)
    return out
