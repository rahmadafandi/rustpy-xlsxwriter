from importlib.metadata import version

import pytest

import rustpy_xlsxwriter
from rustpy_xlsxwriter import get_version


def test_version():
    assert get_version() == rustpy_xlsxwriter.__version__ == version("rustpy-xlsxwriter")


@pytest.mark.parametrize(
    ("name", "expected"),
    [
        ("get_name", "rustpy-xlsxwriter"),
        ("get_authors", "Rahmad Afandi <rahmadafandiii@gmail.com>"),
        ("get_repository", "https://github.com/rahmadafandi/rustpy-xlsxwriter"),
        ("get_homepage", "https://github.com/rahmadafandi/rustpy-xlsxwriter"),
        ("get_license", "MIT"),
    ],
)
def test_deprecated_getters_still_answer(name, expected):
    with pytest.warns(DeprecationWarning, match=rf"{name}\(\) is deprecated"):
        assert getattr(rustpy_xlsxwriter, name)() == expected


def test_get_description_warns():
    with pytest.warns(DeprecationWarning):
        assert rustpy_xlsxwriter.get_description()
