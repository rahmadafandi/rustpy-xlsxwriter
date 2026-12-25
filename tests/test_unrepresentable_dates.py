"""Dates a writer cannot store say so, and say where they came from.

CSV has no calendar floor, so 1850 is a perfectly good CSV date. What it
cannot write is a year outside 0..=9999, which a plain ISO-8601 date has no
digits for. polars can hold such a date, and so can a pandas column with a
non-nanosecond unit. The Arrow CSV path used to write an empty field for it.

The object paths had a worse version of the same hole: a pandas `Timestamp`
past 9999 keeps a placeholder year in its C-level datetime fields, which is
what the writers read, so `Timestamp("10500-03-04")` came out as 1970-03-04.
Its `year` property is right, and subclasses are now checked against it.

For xlsx the limit is Excel's calendar, 1900-01-01 to 9999-12-31. Every
writer refuses a date outside it with the same sentence, and says where the
value came from: the record and key for a list of dicts, the column for a
DataFrame. The records path and the per-column DataFrame writer used to
raise the crate's own message, which named neither.
"""

import datetime as dt
import io

import pytest
from conftest import Positional, StubSeries

from rustpy_xlsxwriter import write_csv, write_worksheet

pl = pytest.importorskip("polars")
pd = pytest.importorskip("pandas")
np = pytest.importorskip("numpy")
pytest.importorskip("pyarrow")


def _csv(data, **kwargs):
    buf = io.BytesIO()
    write_csv(data, buf, **kwargs)
    return buf.getvalue().decode().splitlines()


def _far_timestamp():
    """A pandas Timestamp in the year 10500."""
    return pd.Series(np.array(["10500-03-04T05:06:07"], dtype="datetime64[s]"))[0]


class _NoArrowFrame:
    """Pandas-shaped with no usable Arrow stream: the per-column path runs."""

    def __init__(self, df):
        self.columns = list(df.columns)
        self.iloc = df.iloc
        self.dtypes = df.dtypes
        self._n = len(df)

    def __len__(self):
        return self._n

    def __arrow_c_stream__(self, requested_schema=None):
        raise ImportError("pyarrow is not installed")


ISO_RANGE = "is outside the years 0 to 9999 that an ISO-8601 date can show"


# --- Arrow CSV ------------------------------------------------------------


def test_arrow_date_past_9999_raises_with_the_expanded_date():
    df = pl.Series("far", [10_500 * 366], dtype=pl.Int32).cast(pl.Date).to_frame()
    with pytest.raises(ValueError, match=rf"column 'far': \+12491-10-11 {ISO_RANGE}"):
        write_csv(df, io.BytesIO())


def test_arrow_timestamp_past_9999_raises():
    df = pd.DataFrame({"t": pd.Series(np.array(["10500-03-04T05:06:07"], dtype="datetime64[s]"))})
    with pytest.raises(ValueError, match=rf"column 't': \+10500-03-04T05:06:07 {ISO_RANGE}"):
        write_csv(df, io.BytesIO())


def test_arrow_date_before_year_0_raises():
    df = pl.Series("old", [-800_000], dtype=pl.Int32).cast(pl.Date).to_frame()
    with pytest.raises(ValueError, match=rf"column 'old': -\d{{4}}-\d\d-\d\d {ISO_RANGE}"):
        write_csv(df, io.BytesIO())


def test_arrow_error_says_earlier_versions_wrote_an_empty_field():
    df = pl.Series("far", [10_500 * 366], dtype=pl.Int32).cast(pl.Date).to_frame()
    with pytest.raises(ValueError, match="empty field without an error"):
        write_csv(df, io.BytesIO())


def test_arrow_far_date_left_out_by_columns():
    df = pl.DataFrame({"id": [1]}).with_columns(
        pl.Series("far", [10_500 * 366], dtype=pl.Int32).cast(pl.Date)
    )
    assert _csv(df, columns=["id"]) == ["id", "1"]


# --- object paths ---------------------------------------------------------


def test_records_far_timestamp_raises_naming_record_and_key():
    with pytest.raises(
        ValueError, match=rf"record 0, key 'born': 10500-03-04T05:06:07 {ISO_RANGE}"
    ):
        write_csv([{"id": 1, "born": _far_timestamp()}], io.BytesIO())


def test_records_far_timestamp_on_the_by_name_path():
    rows = [{"id": 1, "born": pd.Timestamp("2026-01-01")}, {"born": _far_timestamp(), "id": 2}]
    with pytest.raises(ValueError, match="record 1, key 'born'"):
        write_csv(rows, io.BytesIO())


@pytest.mark.parametrize("columns", [None, ["born"]])
def test_values_path_far_timestamp_raises_naming_the_column(columns):
    frame = _NoArrowFrame(pd.DataFrame({"x": ["a"], "born": [_far_timestamp()]}))
    with pytest.raises(ValueError, match=rf"column 'born': 10500-03-04T05:06:07 {ISO_RANGE}"):
        write_csv(frame, io.BytesIO(), columns=columns)


def test_object_error_says_earlier_versions_wrote_a_wrong_year():
    with pytest.raises(ValueError, match="wrong year without an error"):
        write_csv([{"born": _far_timestamp()}], io.BytesIO())


def test_polars_to_list_cannot_produce_a_far_year():
    """The polars non-Arrow path goes through `to_list`, which refuses such
    a date itself, so it cannot reach the writer silently."""
    far = pl.Series("far", [10_500 * 366], dtype=pl.Int32).cast(pl.Date)
    # The message is CPython's: "year 12491 is out of range" before 3.14,
    # "year must be in 1..9999, not 12491" from 3.14.
    with pytest.raises(ValueError, match=r"out of range|must be in 1\.\.9999"):
        far.to_list()


# --- what must keep working -----------------------------------------------


def test_pre_1900_is_still_fine_in_csv():
    old = dt.datetime(1850, 1, 1, 12)
    assert _csv([{"t": old}]) == ["t", "1850-01-01T12:00:00"]
    assert _csv(pl.DataFrame({"t": [old]})) == ["t", "1850-01-01T12:00:00"]
    assert _csv(pl.DataFrame({"d": [dt.date(1850, 3, 4)]})) == ["d", "1850-03-04"]


def test_year_1_is_fine_in_csv():
    assert _csv([{"d": dt.date(1, 1, 1)}]) == ["d", "0001-01-01"]
    assert _csv(pl.DataFrame({"d": [dt.date(1, 1, 1)]})) == ["d", "0001-01-01"]


def test_in_range_timestamps_are_unchanged():
    ts = pd.Timestamp("2026-01-01 12:00:00.5")
    assert _csv([{"t": ts}]) == ["t", "2026-01-01T12:00:00.500000"]
    frame = _NoArrowFrame(pd.DataFrame({"t": [ts]}))
    assert _csv(frame) == ["t", "2026-01-01T12:00:00.500000"]


# --- xlsx: one sentence, with the location of the value -------------------

CALENDAR = (
    r"is outside Excel's calendar \(1900-01-01 to 9999-12-31\), so there is no cell value "
    r"for it\. Convert the column to text to keep it\."
)


_Series = StubSeries


class _Dtype:
    def __init__(self, kind):
        self.kind = kind


class _NoArrowColumns(Positional):
    """Pandas-shaped with no Arrow stream: the per-column xlsx writer runs."""

    def __init__(self, data, kinds):
        self._data = data
        self.columns = list(data)
        self.dtypes = [_Dtype(k) for k in kinds]

    def __len__(self):
        return len(next(iter(self._data.values())))

    def __getitem__(self, key):
        return _Series(self._data[key])


@pytest.mark.parametrize(
    "value, text",
    [(dt.datetime(1850, 1, 1, 12), "1850-01-01T12:00:00"), (dt.date(1850, 3, 4), "1850-03-04")],
    ids=["datetime", "date"],
)
def test_records_name_the_record_and_key(tmp_path, value, text):
    rows = [{"id": 1, "born": dt.date(2000, 1, 1)}, {"id": 2, "born": value}]
    with pytest.raises(ValueError, match=rf"^record 1, key 'born': {text} {CALENDAR}$"):
        write_worksheet(rows, str(tmp_path / "out.xlsx"))


def test_records_by_name_path_names_the_key(tmp_path):
    rows = [{"id": 1, "born": dt.date(2000, 1, 1)}, {"born": dt.date(1850, 3, 4), "id": 2}]
    with pytest.raises(ValueError, match="record 1, key 'born': 1850-03-04"):
        write_worksheet(rows, str(tmp_path / "out.xlsx"))


def test_records_with_columns_names_the_selected_key(tmp_path):
    rows = [{"id": 1, "x": 0, "born": dt.date(1850, 3, 4)}]
    with pytest.raises(ValueError, match="record 0, key 'born'"):
        write_worksheet(rows, str(tmp_path / "out.xlsx"), columns=["born", "id"])


@pytest.mark.parametrize(
    "kind, value, text",
    [
        ("M", dt.datetime(1850, 1, 1), "1850-01-01T00:00:00"),
        ("O", dt.date(1850, 3, 4), "1850-03-04"),
    ],
    ids=["temporal-column", "object-column"],
)
def test_no_arrow_dataframe_names_the_column(tmp_path, kind, value, text):
    frame = _NoArrowColumns({"id": [1], "born": [value]}, ["i", kind])
    with pytest.raises(ValueError, match=rf"^column 'born': {text} {CALENDAR}$"):
        write_worksheet(frame, str(tmp_path / "out.xlsx"))


def test_arrow_dataframe_uses_the_same_sentence(tmp_path):
    df = pl.DataFrame({"born": [dt.datetime(1850, 1, 1)]})
    with pytest.raises(
        ValueError,
        match=rf"^column 'born': 1850-01-01T00:00:00 {CALENDAR} \(Earlier versions wrote it "
        r"as an empty cell without an error\.\)$",
    ):
        write_worksheet(df, str(tmp_path / "out.xlsx"))


def test_xlsx_far_timestamp_is_no_longer_written_as_1970(tmp_path):
    with pytest.raises(
        ValueError,
        match=rf"^record 0, key 'born': 10500-03-04T05:06:07 {CALENDAR} \(Earlier versions "
        r"wrote it with a wrong year without an error\.\)$",
    ):
        write_worksheet([{"born": _far_timestamp()}], str(tmp_path / "out.xlsx"))


def test_xlsx_calendar_bounds_still_write(tmp_path):
    import openpyxl

    path = tmp_path / "out.xlsx"
    write_worksheet([{"d": dt.datetime(1900, 1, 1)}, {"d": dt.date(9999, 12, 31)}], str(path))
    ws = openpyxl.load_workbook(path).active
    assert ws["A2"].value == dt.datetime(1900, 1, 1)
    assert ws["A3"].value == dt.datetime(9999, 12, 31)


@pytest.mark.parametrize(
    "value", [dt.date(1899, 12, 31), dt.datetime(1899, 12, 31, 12)], ids=["date", "datetime"]
)
@pytest.mark.parametrize("source", ["records", "pandas", "polars"])
def test_the_day_before_1900_is_refused(tmp_path, value, source):
    """The crate takes 1899-12-31 as serial 0, which Excel shows as 1900-01-00."""
    import pandas as pd

    data = {
        "records": lambda: [{"d": value}],
        "pandas": lambda: pd.DataFrame({"d": [value]}),
        "polars": lambda: pl.DataFrame({"d": [value]}),
    }[source]()
    with pytest.raises(ValueError, match=CALENDAR):
        write_worksheet(data, str(tmp_path / "out.xlsx"))


def test_csv_fallback_names_the_column_of_a_value_past_9999_in_utc():
    """The value is in range in its own offset and only crosses into 10000 in
    UTC, so the check on the original found nothing and said "a value"."""
    tz = dt.timezone(dt.timedelta(hours=-5))
    df = pd.DataFrame({"x": [dt.datetime(9999, 12, 31, 23, tzinfo=tz)] * 2, "m": [1, "a"]})
    with pytest.raises(ValueError, match=r"column 'x': \+10000-01-01T04:00:00"):
        write_csv(df, io.BytesIO())


@pytest.mark.parametrize("box", [lambda v: v, pd.Timestamp], ids=["datetime", "Timestamp"])
@pytest.mark.parametrize("hours, year", [(-5, 9999), (5, 1)])
def test_csv_fallback_matches_arrow_where_utc_leaves_the_datetime_range(box, hours, year):
    """A built-in datetime raised a bare OverflowError in `astimezone`. Year 0
    in UTC is written, as Arrow writes it; year 10000 is refused, as there."""
    tz = dt.timezone(dt.timedelta(hours=hours))
    edge = (
        dt.datetime(year, 12, 31, 23, tzinfo=tz)
        if year == 9999
        else dt.datetime(1, 1, 1, 1, tzinfo=tz)
    )
    column = pd.Series([box(edge), box(dt.datetime(2020, 1, 1, tzinfo=tz))], dtype=object)
    arrow, fallback = pd.DataFrame({"x": column}), pd.DataFrame({"x": column, "m": [1, "a"]})
    if year == 9999:
        for df in (arrow, fallback):
            with pytest.raises(ValueError, match=r"column 'x': \+10000-01-01T04:00:00 is"):
                write_csv(df, io.BytesIO())
    else:
        want = ["0000-12-31T20:00:00+00:00", "2019-12-31T19:00:00+00:00"]
        assert [r.split(",")[0] for r in _csv(arrow)[1:]] == want
        assert [r.split(",")[0] for r in _csv(fallback)[1:]] == want


def test_csv_fallback_shows_a_utc_year_before_0_as_iso_does():
    """A Timestamp at local year 0, +05:00, is year -1 in UTC. The message
    showed "+-1-12-31", or was rebuilt from the local value, which reads as
    inside the years it says it is outside."""
    np = pytest.importorskip("numpy")
    v = pd.Timestamp(np.datetime64("0000-01-01T01:00", "s")).tz_localize(
        dt.timezone(dt.timedelta(hours=5))
    )
    df = pd.DataFrame({"x": pd.Series([v, v], dtype=object), "m": [1, "a"]})
    with pytest.raises(ValueError, match=r"^column 'x': -0001-12-31T20:00:00 is"):
        write_csv(df, io.BytesIO())


@pytest.mark.parametrize("year", ["12000", "-0005"])
@pytest.mark.parametrize("aware", [False, True], ids=["naive", "aware"])
@pytest.mark.parametrize(
    "write, wording",
    [(write_worksheet, "outside Excel's calendar"), (write_csv, "outside the years 0 to 9999")],
    ids=["xlsx", "csv"],
)
def test_arrow_refuses_a_far_timestamp_in_an_object_column(year, aware, write, wording):
    """pyarrow exported it with its placeholder year, 1971 or 1972, and the
    Arrow path wrote that without an error; the object paths refuse it."""
    np = pytest.importorskip("numpy")
    pd = pytest.importorskip("pandas")
    pytest.importorskip("pyarrow")
    far = pd.Timestamp(np.datetime64(f"{year}-06-01", "s"))
    near = pd.Timestamp("2024-01-02")
    if aware:
        far, near = far.tz_localize("UTC"), near.tz_localize("UTC")
    df = pd.DataFrame({"x": pd.Series([near, far], dtype=object), "n": [1, 2]})
    with pytest.raises(ValueError, match=rf"^column 'x': .*{year}-06-01.*{wording}.*wrong year"):
        write(df, io.BytesIO())


def _T(text):
    return pd.Timestamp(np.datetime64(text, "s"))


def _paths(value):
    """The same object column through records, Arrow and the fallback (a
    mixed column makes the Arrow export fail)."""
    column = pd.Series([value, value], dtype=object)
    return {
        "records": [{"t": value}],
        "arrow": pd.DataFrame({"t": column}),
        "fallback": pd.DataFrame({"m": pd.Series([1, "x"], dtype=object), "t": column}),
    }


@pytest.mark.parametrize("path", ["records", "arrow", "fallback"])
@pytest.mark.parametrize("tz", [None, "UTC", "Asia/Jakarta"])
def test_csv_writes_a_year_0_timestamp_on_every_path(path, tz):
    """Arrow refused it as "outside the years 0 to 9999", which contradicts
    itself, while the fallback wrote it; a naive one was refused everywhere,
    and a zoneinfo one raised pandas' NotImplementedError."""
    value = _T("0000-06-01T01:02")
    if tz:
        try:
            value = value.tz_localize(tz)
        except Exception:  # ValueError, or pytz's NonExistentTimeError on pandas 2
            # pandas before 3.1 calls this a DST gap in a zoneinfo zone.
            pytest.skip(f"this pandas cannot localize year 0 to {tz}")
    want = {
        None: "0000-06-01T01:02:00",
        "UTC": "0000-06-01T01:02:00+00:00",
        # Jakarta's local mean time, +07:07:12; the frame paths write UTC.
        "Asia/Jakarta": "0000-06-01T01:02:00+07:07:12"
        if path == "records"
        else "0000-05-31T17:54:48+00:00",
    }[tz]
    assert _csv(_paths(value)[path])[-1].split(",")[-1] == want


@pytest.mark.parametrize("path", ["records", "arrow", "fallback"])
def test_xlsx_refuses_a_year_0_timestamp_on_every_path(path, tmp_path):
    with pytest.raises(ValueError, match=rf"'t'.*: 0000-06-01T01:02:00 {CALENDAR}"):
        write_worksheet(_paths(_T("0000-06-01T01:02"))[path], str(tmp_path / "o.xlsx"))


@pytest.mark.parametrize("path", ["records", "arrow", "fallback"])
@pytest.mark.parametrize("tz", ["UTC", "Asia/Jakarta"])
@pytest.mark.parametrize("write", [write_csv, write_worksheet], ids=["csv", "xlsx"])
def test_an_aware_far_timestamp_is_refused_naming_its_place(path, tz, write):
    """The CSV fallback raised pandas' own "year 10100 is out of range", or
    NotImplementedError for a zoneinfo zone, naming no column; a zoneinfo
    value printed as "<unprintable Timestamp object>"."""
    value = _T("10500-03-04T01:00").tz_localize(tz)
    place = "record 0, key 't'" if path == "records" else "column 't'"
    with pytest.raises(ValueError, match=rf"^{place}: 10500-03-04T01:00:00[^<]* is outside"):
        write(_paths(value)[path], io.BytesIO())


def test_a_zoneinfo_far_timestamp_is_printed_from_its_fields():
    value = _T("10500-03-04T01:00").tz_localize("Asia/Jakarta")
    with pytest.raises(ValueError, match=r"10500-03-04T01:00:00( Asia/Jakarta|\+07:00) is outside"):
        write_csv([{"t": value}], io.BytesIO())


@pytest.mark.parametrize("path", ["records", "arrow", "fallback"])
def test_a_negative_year_shows_four_digits(path):
    """pandas' isoformat gives "-005-01-01"."""
    with pytest.raises(ValueError, match=r"-0005-01-01T00:00:00 is outside"):
        write_csv(_paths(_T("-0005-01-01"))[path], io.BytesIO())


@pytest.mark.parametrize("write", [write_csv, write_worksheet], ids=["csv", "xlsx"])
@pytest.mark.parametrize("aware", [False, True], ids=["naive", "aware"])
def test_arrow_refuses_a_far_timestamp_in_object_categories(write, aware):
    """Category columns were skipped, so a far value among object categories
    was exported as 1972."""
    far, near = _T("12000-06-01"), _T("2024-01-01")
    if aware:
        far, near = far.tz_localize("UTC"), near.tz_localize("Asia/Jakarta")
    column = pd.Series(pd.Categorical([near, far], categories=pd.Index([near, far], dtype=object)))
    with pytest.raises(ValueError, match=r"^column 't': 12000-06-01T00:00:00.*wrong year"):
        write(pd.DataFrame({"t": column}), io.BytesIO())


@pytest.mark.parametrize("unit", ["10ms", "10s", "100us"])
@pytest.mark.parametrize("output", ["csv", "xlsx"])
def test_datetime64_with_a_unit_multiplier_in_an_object_column(unit, output, tmp_path):
    """pyarrow ignores the multiplier, so the Arrow path wrote 1975-05-27 for
    2024; such a column now goes to the column-by-column writer."""
    import openpyxl

    value = np.datetime64("2024-01-02T03:04:05.120", "ms").astype(f"datetime64[{unit}]")
    want = value.astype("datetime64[us]").item()
    assert want.year == 2024
    df = pd.DataFrame({"x": pd.Series([value], dtype=object)})
    if output == "csv":
        assert _csv(df)[1] == want.isoformat()
    else:
        write_worksheet(df, str(tmp_path / "o.xlsx"))
        assert openpyxl.load_workbook(tmp_path / "o.xlsx").active["A2"].value == want


def _csv(data, **kw):
    buf = io.BytesIO()
    write_csv(data, buf, **kw)
    return buf.getvalue().decode().splitlines()


def _csv_fallback(df):
    """The same frame written column by column: an object column the Arrow
    export cannot take forces the fallback, and ``columns`` drops it."""
    import pandas as pd

    forced = df.assign(_m=pd.Series([object()] * len(df), dtype=object))
    return _csv(forced, columns=list(df.columns))


@pytest.mark.parametrize(
    "vals",
    [
        [dt.date(2020, 1, 1), dt.datetime(2020, 1, 1, 5, 30)],
        [
            dt.datetime(2020, 1, 1, 1),
            dt.datetime(2020, 1, 1, 2, tzinfo=dt.timezone(dt.timedelta(hours=7))),
        ],
        [
            dt.datetime(2020, 1, 1, 2, tzinfo=dt.timezone(dt.timedelta(hours=7))),
            dt.datetime(2020, 1, 1, 1),
        ],
        [dt.time(1, 2, tzinfo=dt.timezone(dt.timedelta(hours=7))), dt.time(3, 4)],
    ],
)
def test_csv_mixed_object_column_matches_the_fallback(vals):
    pd = pytest.importorskip("pandas")
    df = pd.DataFrame({"t": pd.Series(vals, dtype=object)})
    assert _csv(df) == _csv_fallback(df)


def test_csv_aware_far_year_is_judged_by_its_utc_year():
    pd = pytest.importorskip("pandas")
    np = pytest.importorskip("numpy")
    utc = pd.Series(np.array(["9999-12-31T20:00"], "M8[s]")).dt.tz_localize("UTC")
    for zone in ("Etc/GMT-7", dt.timezone(dt.timedelta(hours=7))):
        df = pd.DataFrame({"t": utc.dt.tz_convert(zone)})
        assert _csv(df) == ["t", "9999-12-31T20:00:00+00:00"]
        assert _csv_fallback(df) == ["t", "9999-12-31T20:00:00+00:00"]


def test_csv_offset_with_microseconds_matches_isoformat():
    value = dt.datetime(2020, 1, 1, tzinfo=dt.timezone(dt.timedelta(hours=1, microseconds=5)))
    neg = dt.datetime(2020, 1, 1, tzinfo=dt.timezone(-dt.timedelta(hours=1, microseconds=5)))
    assert _csv([{"t": value}, {"t": neg}]) == ["t", value.isoformat(), neg.isoformat()]
