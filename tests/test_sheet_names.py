import io

import pytest

from rustpy_xlsxwriter import validate_sheet_name, write_worksheet, write_worksheets


class TestValidateSheetName:
    def test_valid_name(self):
        assert validate_sheet_name("Sheet1") is True

    def test_invalid_characters(self):
        for char in ["[", "]", ":", "*", "?", "/", "\\"]:
            assert validate_sheet_name(f"Test{char}") is False

    def test_empty_name(self):
        assert validate_sheet_name("") is False

    def test_max_length_31(self):
        assert validate_sheet_name("A" * 31) is True

    def test_exceeds_max_length(self):
        assert validate_sheet_name("A" * 32) is False

    def test_unicode_name(self):
        assert validate_sheet_name("シート1") is True

    def test_unicode_exceeds_length(self):
        assert validate_sheet_name("あ" * 32) is False

    def test_spaces_allowed(self):
        assert validate_sheet_name("My Sheet") is True

    def test_leading_or_trailing_apostrophe(self):
        assert validate_sheet_name("'abc") is False
        assert validate_sheet_name("abc'") is False
        assert validate_sheet_name("a'bc") is True

    def test_length_counts_utf16_units(self):
        assert validate_sheet_name("\U0001f600" * 15 + "a") is True
        assert validate_sheet_name("\U0001f600" * 16) is False


@pytest.mark.parametrize("name", ["'abc", "abc'", "\U0001f600" * 16])
def test_writers_refuse_what_validate_sheet_name_refuses(name):
    with pytest.raises(ValueError, match="Invalid sheet name"):
        write_worksheet([{"a": 1}], io.BytesIO(), sheet_name=name)
    with pytest.raises(ValueError, match="Invalid sheet name"):
        write_worksheets(
            [("S", [{"a": 1}])],
            io.BytesIO(),
            chartsheets={name: {"source": "S", "type": "line", "series": ["a"]}},
        )


def test_a_nul_in_a_sheet_name_is_named_not_echoed():
    with pytest.raises(ValueError, match="NUL character") as info:
        write_worksheet([{"a": 1}], io.BytesIO(), sheet_name="a\0b")
    assert "\0" not in str(info.value) and "a\\0b" in str(info.value)


class TestNamesCheckedUpFront:
    """Every name is checked before any sheet is written."""

    @staticmethod
    def _rows(log):
        log.append("read")
        yield {"x": 1}

    def test_bad_later_sheet_name(self):
        log = []
        with pytest.raises(ValueError, match="Invalid sheet name 'B\\[1\\]'"):
            write_worksheets([("A", self._rows(log)), ("B[1]", [{"x": 1}])], io.BytesIO())
        assert log == []

    def test_bad_chartsheet_name(self):
        log = []
        with pytest.raises(ValueError, match="Invalid sheet name 'C:1'"):
            write_worksheets(
                [("A", self._rows(log))],
                io.BytesIO(),
                chartsheets={"C:1": {"type": "column", "series": ["x"], "source": "A"}},
            )
        assert log == []

    def test_duplicate_ignoring_case(self):
        log = []
        with pytest.raises(RuntimeError, match="'a' has already been used"):
            write_worksheets([("A", self._rows(log)), ("a", [{"x": 1}])], io.BytesIO())
        assert log == []
