"""``bom``, ``columns`` and ``header`` on the CSV writer.

CSV has four input paths — Arrow, Polars, Pandas and Records — and an option
that only works on the one the test happens to hit is worse than no option, so
each is exercised separately. Real DataFrames take the Arrow path; the two
stubs below fail their Arrow stream the way pandas without pyarrow does, which
is the only way to reach the other two branches.
"""

import io

import pytest
from conftest import StubSeries

from rustpy_xlsxwriter import FastExcel, write_csv

ROWS = [
    {"name": "a", "score": 1.5, "count": 1},
    {"name": "b", "score": 2.5, "count": 2},
]
BOM = b"\xef\xbb\xbf"


def _csv(data, **kwargs):
    buf = io.BytesIO()
    write_csv(data, buf, **kwargs)
    return buf.getvalue()


_Series = StubSeries


class _ILoc:
    def __init__(self, data):
        self._cols = list(data.values())

    def __getitem__(self, key):
        rows, col = key
        assert rows == slice(None)
        return _Series(self._cols[col])


class _PandasLike:
    """Reaches the pandas branch: Arrow advertised, Arrow unavailable."""

    def __init__(self, data):
        self._data = data
        self.columns = list(data)
        self.dtypes = ["object"] * len(data)

    def __arrow_c_stream__(self, requested_schema=None):
        raise ImportError("`Import pyarrow` failed.")

    @property
    def iloc(self):
        return _ILoc(self._data)

    def __len__(self):
        return len(next(iter(self._data.values())))


class _PolarsLike(_PandasLike):
    """Same, but with the Polars accessor so the other branch is exercised."""

    def get_column(self, name):  # pragma: no cover - only marks it as polars
        raise AssertionError("columns are read by position")

    def to_series(self, i):
        return _Series(self._data[self.columns[i]])

    @property
    def iloc(self):  # pragma: no cover - must not be reached
        raise AssertionError("polars frames must go through to_series")


DATA = {"name": ["a", "b"], "score": [1.5, 2.5], "count": [1, 2]}


# --- BOM --------------------------------------------------------------------


def test_bom_is_off_by_default():
    assert not _csv(ROWS).startswith(BOM)


def test_bom_prefixes_the_file_once():
    out = _csv(ROWS, bom=True)
    assert out.startswith(BOM)
    assert out.count(BOM) == 1
    # Everything after the marker is the file it would have been.
    assert out[len(BOM) :] == _csv(ROWS)


def test_bom_survives_the_arrow_fallback():
    """The fallback resets the buffer; it must not drop or double the marker."""
    out = _csv(_PandasLike(DATA), bom=True)
    assert out.startswith(BOM)
    assert out.count(BOM) == 1


# --- header -----------------------------------------------------------------


def test_header_can_be_suppressed():
    assert _csv(ROWS, header=False) == b"a,1.5,1\nb,2.5,2\n"


@pytest.mark.parametrize("frame", [_PandasLike, _PolarsLike], ids=["pandas", "polars"])
def test_header_suppressed_on_fallback_paths(frame):
    assert _csv(frame(DATA), header=False) == b"a,1.5,1\nb,2.5,2\n"


# --- columns ----------------------------------------------------------------


def test_columns_selects_and_reorders():
    assert _csv(ROWS, columns=["count", "name"]) == b"count,name\n1,a\n2,b\n"


def test_columns_can_select_one():
    assert _csv(ROWS, columns=["score"]) == b"score\n1.5\n2.5\n"


def test_columns_with_header_suppressed():
    assert _csv(ROWS, columns=["count", "name"], header=False) == b"1,a\n2,b\n"


@pytest.mark.parametrize("frame", [_PandasLike, _PolarsLike], ids=["pandas", "polars"])
def test_columns_on_fallback_paths(frame):
    assert _csv(frame(DATA), columns=["count", "name"]) == b"count,name\n1,a\n2,b\n"


def test_columns_on_the_arrow_path():
    pd = pytest.importorskip("pandas")
    pytest.importorskip("pyarrow")
    df = pd.DataFrame(DATA)
    assert _csv(df, columns=["count", "name"]) == b"count,name\n1,a\n2,b\n"


def test_columns_on_polars():
    pl = pytest.importorskip("polars")
    assert _csv(pl.DataFrame(DATA), columns=["count", "name"]) == b"count,name\n1,a\n2,b\n"


def test_a_row_missing_a_selected_key_leaves_the_field_empty():
    """Shifting the remaining columns left would corrupt every later field."""
    rows = [{"a": 1, "b": 2}, {"a": 3}]
    assert _csv(rows, columns=["a", "b"]) == b"a,b\n1,2\n3,\n"


# --- columns: unknown names -------------------------------------------------


def test_unknown_column_raises():
    with pytest.raises(ValueError, match="columns: 'nope' is not in the data"):
        _csv(ROWS, columns=["nope"])


def test_unknown_column_names_what_is_available():
    with pytest.raises(ValueError, match="available: name, score, count"):
        _csv(ROWS, columns=["nope"])


@pytest.mark.parametrize("frame", [_PandasLike, _PolarsLike], ids=["pandas", "polars"])
def test_unknown_column_raises_on_fallback_paths(frame):
    with pytest.raises(ValueError, match="columns: 'nope'"):
        _csv(frame(DATA), columns=["nope"])


def test_unknown_column_raises_on_the_arrow_path():
    """Must not fall through to a slower path and fail there instead."""
    pd = pytest.importorskip("pandas")
    pytest.importorskip("pyarrow")
    with pytest.raises(ValueError, match="columns: 'nope'"):
        _csv(pd.DataFrame(DATA), columns=["nope"])


# --- builder ----------------------------------------------------------------


def test_builder_passes_the_options_through():
    buf = io.BytesIO()
    (
        FastExcel(buf, output_format="csv", bom=True, columns=["count", "name"])
        .sheet("S", ROWS)
        .save()
    )
    assert buf.getvalue() == BOM + b"count,name\n1,a\n2,b\n"


def test_builder_tsv_with_options(tmp_path):
    path = tmp_path / "out.tsv"
    FastExcel(path, columns=["name"], header=False).sheet("S", ROWS).save()
    assert path.read_bytes() == b"a\nb\n"


def test_builder_rejects_unknown_column():
    with pytest.raises(ValueError, match="columns: 'nope'"):
        FastExcel(io.BytesIO(), output_format="csv", columns=["nope"]).sheet("S", ROWS).save()


# --- delimiter --------------------------------------------------------------


class _NoArrow(_PandasLike):
    """A frame whose Arrow stream fails, so the Pandas path runs."""

    def __init__(self):
        super().__init__({"a;b": ["x;y"]})

    def __arrow_c_stream__(self, requested_schema=None):
        raise RuntimeError("no arrow")


@pytest.mark.parametrize("delimiter", [";", "\t", "|"])
def test_a_field_holding_the_delimiter_is_quoted(delimiter):
    buf = io.BytesIO()
    write_csv([{f"h{delimiter}1": f"x{delimiter}y", "b": 1}], buf, delimiter=delimiter)
    d = delimiter.encode()
    assert buf.getvalue() == b'"h' + d + b'1"' + d + b"b\n" + b'"x' + d + b'y"' + d + b"1\n"


def test_the_delimiter_is_quoted_on_the_arrow_and_pandas_paths():
    pl = pytest.importorskip("polars")
    buf = io.BytesIO()
    write_csv(pl.DataFrame({"a;b": ["x;y"]}), buf, delimiter=";")
    assert buf.getvalue() == b'"a;b"\n"x;y"\n'
    buf = io.BytesIO()
    write_csv(_NoArrow(), buf, delimiter=";")
    assert buf.getvalue() == b'"a;b"\n"x;y"\n'


def test_a_tsv_target_quotes_tabs():
    buf = io.BytesIO()
    FastExcel(buf, output_format="tsv").sheet("S", [{"a": "x\ty"}]).save()
    assert buf.getvalue() == b'a\n"x\ty"\n'


@pytest.mark.parametrize("delimiter", ['"', "\n", "\r", "a", "Z", "7"])
def test_an_unusable_delimiter_is_refused(delimiter):
    with pytest.raises(ValueError, match="delimiter"):
        write_csv([{"a": 1}], io.BytesIO(), delimiter=delimiter)


# --- formula guard ----------------------------------------------------------


@pytest.mark.parametrize("value", ["\tcmd", "\r=1"])
def test_a_leading_tab_or_carriage_return_is_guarded(value):
    buf = io.BytesIO()
    write_csv([{"a": value}], buf, sanitize_formulas=True)
    assert buf.getvalue().split(b"\n", 1)[1].lstrip(b'"').startswith(b"'")


def test_the_representations_are_not_guarded():
    pl = pytest.importorskip("polars")
    rows = [{"a": float("-inf"), "b": None}]
    buf = io.BytesIO()
    write_csv(rows, buf, sanitize_formulas=True, inf_value="INF", na_rep="-")
    assert buf.getvalue() == b"a,b\n-INF,-\n"
    buf = io.BytesIO()
    frame = pl.DataFrame(
        {"a": [float("-inf")], "b": [None]}, schema={"a": pl.Float64, "b": pl.Float64}
    )
    write_csv(frame, buf, sanitize_formulas=True, inf_value="INF", na_rep="-")
    assert buf.getvalue() == b"a,b\n-INF,-\n"


def test_a_refused_value_names_its_record_and_key():
    import datetime

    with pytest.raises(ValueError, match="record 0, key 'd'"):
        _csv([{"a": 1, "d": datetime.timedelta(days=1)}])


def test_a_guarded_field_is_quoted_when_the_quote_mark_is_the_delimiter():
    import csv

    out = _csv([{"a": "=1+1", "b": "x"}], delimiter="'", sanitize_formulas=True).decode()
    rows = list(csv.reader(io.StringIO(out), delimiter="'"))
    assert rows == [["a", "b"], ["'=1+1", "x"]]


# --- one column -------------------------------------------------------------
# An empty field alone on its line would be a blank line, which readers skip.

ONE_COL = b'a\n""\nx\n""\n'


def test_one_empty_column_is_quoted_on_records():
    assert _csv([{"a": ""}, {"a": "x"}, {"a": None}]) == ONE_COL


def test_one_empty_column_is_quoted_on_records_slow_path():
    # A record missing the key, and one with a fresh key object, miss the
    # pointer fast path.
    rows = [{"a": "x"}, {}, {"".join(["a"]): ""}]
    assert _csv(rows) == b'a\nx\n""\n""\n'


@pytest.mark.parametrize("frame", [_PandasLike, _PolarsLike], ids=["pandas", "polars"])
def test_one_empty_column_is_quoted_on_fallback_paths(frame):
    assert _csv(frame({"a": ["", "x", None]})) == ONE_COL


def test_one_empty_column_is_quoted_on_arrow():
    pd = pytest.importorskip("pandas")
    pl = pytest.importorskip("polars")
    assert _csv(pd.DataFrame({"a": ["", "x", None]})) == ONE_COL
    assert _csv(pl.DataFrame({"a": ["", "x", None]})) == ONE_COL


def test_one_empty_column_keeps_its_rows_in_pandas():
    pd = pytest.importorskip("pandas")
    back = pd.read_csv(io.BytesIO(_csv([{"a": ""}, {"a": "x"}])), keep_default_na=False)
    assert list(back["a"]) == ["", "x"]


def test_an_empty_header_name_alone_is_quoted():
    assert _csv([{"": 1}]) == b'""\n1\n'


def test_na_rep_fills_a_one_column_null():
    assert _csv([{"a": None}], na_rep="NULL") == b"a\nNULL\n"
    assert _csv([{"a": None}], na_rep="") == b'a\n""\n'


def test_two_empty_columns_are_left_bare():
    assert _csv([{"a": "", "b": None}]) == b"a,b\n,\n"


# --- column types on every path ---------------------------------------------


def test_uint64_past_i64_is_written_unsigned_on_arrow():
    pd = pytest.importorskip("pandas")
    pl = pytest.importorskip("polars")
    np = pytest.importorskip("numpy")
    big = [2**64 - 1, 2**63]
    want = b"x\n18446744073709551615\n9223372036854775808\n"
    assert _csv(pd.DataFrame({"x": np.array(big, dtype="uint64")})) == want
    assert _csv(pl.DataFrame({"x": big}, schema={"x": pl.UInt64})) == want


def _no_pyarrow(pd):
    """A real pandas frame whose Arrow export fails as it does without
    pyarrow installed, so the per-column fallback runs."""

    class NoPyarrow(pd.DataFrame):
        def __arrow_c_stream__(self, requested_schema=None):
            raise ImportError("`Import pyarrow` failed.")

    return NoPyarrow


def test_pandas_fallback_keeps_each_column_type():
    """An all-numeric frame's `.values` is one float64 array, which turned
    ints into floats and lost the precision past 2**53."""
    pd = pytest.importorskip("pandas")
    np = pytest.importorskip("numpy")
    frame = _no_pyarrow(pd)(
        {
            "i": [1, 2**53 + 1],
            "f": [0.5, 1.5],
            "u": np.array([2**64 - 1, 0], dtype="uint64"),
            "n": [-1, 2],
        }
    )
    want = b"i,f,u,n\n1,0.5,18446744073709551615,-1\n9007199254740993,1.5,0,2\n"
    assert _csv(frame) == want
    assert _csv(pd.DataFrame(frame)) == want
    assert _csv(frame, columns=["n", "i"]) == b"n,i\n-1,1\n2,9007199254740993\n"


def test_pandas_fallback_writes_aware_columns_as_utc():
    """Arrow writes an aware column as UTC; a mixed object column elsewhere
    in the frame sends it all to the fallback, which must write the same."""
    pd = pytest.importorskip("pandas")
    when = pd.to_datetime(["2024-01-01 10:00"]).tz_localize("Asia/Jakarta")
    arrow = _csv(pd.DataFrame({"t": when}))
    assert arrow == b"t\n2024-01-01T03:00:00+00:00\n"
    mixed = pd.DataFrame({"t": when.append(when), "o": [1, "x"]})
    assert _csv(mixed) == b"t,o\n2024-01-01T03:00:00+00:00,1\n2024-01-01T03:00:00+00:00,x\n"
    assert _csv(_no_pyarrow(pd)({"t": when})) == arrow


@pytest.mark.parametrize("delimiter", [".", "-", "+", ":"])
def test_a_delimiter_found_in_numbers_and_dates_is_refused(delimiter):
    import io

    from rustpy_xlsxwriter import write_csv

    with pytest.raises(ValueError, match="numbers, dates and times"):
        write_csv([{"n": -1.5}], io.BytesIO(), delimiter=delimiter)


# ---------------------------------------------------------------------------
# ``header=False`` does not make the write append.
#
# The stub used to say "Set ``False`` to append to an existing file", which is
# the one thing it must not be used for: a path target is truncated, so a caller
# following that sentence lost the rows already there. Appending works through a
# file object the caller opened in append mode, and these tests pin both halves
# so the documentation cannot drift back.
# ---------------------------------------------------------------------------


FIRST = [{"a": 1, "b": 2}]
SECOND = [{"a": 3, "b": 4}]


def test_a_path_is_overwritten_not_appended(tmp_path):
    path = tmp_path / "out.csv"
    write_csv(FIRST, str(path))
    write_csv(SECOND, str(path), header=False)
    assert path.read_text() == "3,4\n"


def test_a_file_opened_for_append_appends(tmp_path):
    path = tmp_path / "out.csv"
    write_csv(FIRST, str(path))
    with open(path, "ab") as handle:
        write_csv(SECOND, handle, header=False)
    assert path.read_text() == "a,b\n1,2\n3,4\n"


def test_the_appended_part_carries_no_header(tmp_path):
    """Without `header=False` the second write would repeat the names."""
    path = tmp_path / "out.csv"
    write_csv(FIRST, str(path))
    with open(path, "ab") as handle:
        write_csv(SECOND, handle)
    assert path.read_text() == "a,b\n1,2\na,b\n3,4\n"


@pytest.mark.parametrize("delimiter", [",,", "", "é"])
def test_the_delimiter_must_be_one_ascii_byte(delimiter):
    with pytest.raises(ValueError, match="CSV delimiter must be a single ASCII byte"):
        write_csv([{"a": 1}], io.BytesIO(), delimiter=delimiter)
