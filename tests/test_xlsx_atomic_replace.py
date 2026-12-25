"""A workbook written to a path replaces it atomically.

The zip goes to a sibling temporary file that is renamed onto the target once
it is complete. rust_xlsxwriter already checks the workbook before it creates
the file, so a mistake in the data never touches the target; this covers what
that check cannot, an I/O error part-way through the write, such as a full
disk, which used to leave the target truncated.

A symlink to a regular file has the temporary renamed onto the file it
points to, so the link stays. Targets a temporary cannot stand in for, a
FIFO or a dangling symlink, are written through directly, as before.
"""

import os
import stat
import subprocess
import sys
import textwrap
import threading
import zipfile

import openpyxl
import pytest

from rustpy_xlsxwriter import write_worksheet, write_worksheets

ROWS = [{"a": 1, "b": "x"}]

posix_only = pytest.mark.skipif(os.name != "posix", reason="needs POSIX resource limits")


def _old_workbook(path):
    write_worksheet([{"keep": "previous"}], str(path))
    return path.read_bytes()


@posix_only
@pytest.mark.parametrize(
    "name",
    # The temporary's name comes from the target's: a long one used to pass
    # NAME_MAX and a non-UTF-8 one was refused, and both went in place.
    [b"out.xlsx", b"a" * 245 + b".xlsx", b"caf\xe9.xlsx"],
    ids=["plain", "250-bytes", "non-utf8"],
)
def test_an_io_error_part_way_leaves_the_old_file(tmp_path, name):
    """RLIMIT_FSIZE makes a write past the limit fail with EFBIG once part of
    the zip is out, the way a full disk does. Before, the target had already
    been truncated by then.

    ``dedupe_strings`` keeps the sheet buffered: in constant-memory mode the
    sheet XML goes to a temporary file of its own first, which would hit the
    limit before the save began."""
    path = tmp_path / os.fsdecode(name)
    old = _old_workbook(path)
    script = textwrap.dedent(
        f"""
        import os, resource, signal
        from rustpy_xlsxwriter import write_worksheet
        signal.signal(signal.SIGXFSZ, signal.SIG_IGN)
        resource.setrlimit(resource.RLIMIT_FSIZE, (64 * 1024, resource.RLIM_INFINITY))
        rows = [{{"s": os.urandom(32).hex()}} for _ in range(20_000)]
        try:
            write_worksheet(rows, {str(path)!r}, dedupe_strings=True)
        except OSError as e:
            print("OSError", e)
        """
    )
    # Under coverage instrumentation the child's profile would be cut off at
    # the same limit, and a cut-off profile fails the whole coverage merge.
    env = {**os.environ, "LLVM_PROFILE_FILE": os.devnull}
    done = subprocess.run([sys.executable, "-c", script], capture_output=True, text=True, env=env)
    assert done.returncode == 0, done.stderr
    assert done.stdout.startswith("OSError"), done.stdout + done.stderr
    assert path.read_bytes() == old
    assert [p.name for p in tmp_path.iterdir()] == [path.name]


def test_a_failed_check_leaves_the_old_file(tmp_path):
    path = tmp_path / "out.xlsx"
    old = _old_workbook(path)
    with pytest.raises(ValueError):
        write_worksheets([("A", ROWS), ("B", ROWS)], str(path), table={"general": {"name": "Same"}})
    assert path.read_bytes() == old
    assert [p.name for p in tmp_path.iterdir()] == ["out.xlsx"]


def test_a_successful_write_replaces_the_file(tmp_path):
    path = tmp_path / "out.xlsx"
    _old_workbook(path)
    write_worksheet(ROWS, str(path))
    assert openpyxl.load_workbook(path).active["A2"].value == 1
    assert [p.name for p in tmp_path.iterdir()] == ["out.xlsx"]


def test_a_new_file_is_created(tmp_path):
    path = tmp_path / "fresh.xlsx"
    write_worksheet(ROWS, str(path))
    assert zipfile.ZipFile(path).testzip() is None


@posix_only
def test_the_target_keeps_its_permissions(tmp_path):
    path = tmp_path / "out.xlsx"
    _old_workbook(path)
    path.chmod(0o640)
    write_worksheet(ROWS, str(path))
    assert stat.S_IMODE(path.stat().st_mode) == 0o640


def test_a_missing_directory_is_still_an_os_error(tmp_path):
    with pytest.raises(OSError):
        write_worksheet(ROWS, str(tmp_path / "no" / "such" / "dir.xlsx"))


@posix_only
@pytest.mark.skipif(hasattr(os, "geteuid") and os.geteuid() == 0, reason="root ignores the mode")
def test_a_writable_file_in_a_read_only_directory_is_written_in_place(tmp_path):
    """No temporary fits beside it, so the file is written directly, as before:
    the case of a single file bind-mounted into a read-only filesystem."""
    folder = tmp_path / "ro"
    folder.mkdir()
    path = folder / "out.xlsx"
    _old_workbook(path)
    folder.chmod(0o500)
    try:
        write_worksheet(ROWS, str(path))
        assert openpyxl.load_workbook(path).active["A2"].value == 1
        assert [p.name for p in folder.iterdir()] == ["out.xlsx"]
    finally:
        folder.chmod(0o700)


@posix_only
def test_a_symlink_is_followed_not_replaced(tmp_path):
    real, link = tmp_path / "real.xlsx", tmp_path / "link.xlsx"
    _old_workbook(real)
    link.symlink_to(real)

    write_worksheet(ROWS, str(link))

    assert link.is_symlink()
    assert openpyxl.load_workbook(real).active["A2"].value == 1


@posix_only
def test_a_fifo_receives_the_workbook(tmp_path):
    fifo = tmp_path / "pipe.xlsx"
    os.mkfifo(fifo)
    got = []

    reader = threading.Thread(target=lambda: got.append(fifo.read_bytes()))
    reader.start()
    write_worksheet(ROWS, str(fifo))
    reader.join(timeout=10)

    assert got and got[0][:2] == b"PK"
    assert stat.S_ISFIFO(os.stat(fifo).st_mode)


@pytest.mark.skipif(os.name != "posix" or os.geteuid() == 0, reason="needs POSIX, not root")
def test_a_read_only_target_is_not_replaced(tmp_path):
    target = tmp_path / "out.xlsx"
    target.write_bytes(b"old")
    target.chmod(0o444)
    with pytest.raises(OSError):
        write_worksheet(ROWS, str(target))
    assert target.read_bytes() == b"old"


def test_a_hard_linked_target_is_written_through(tmp_path):
    target = tmp_path / "out.xlsx"
    target.write_bytes(b"old")
    other = tmp_path / "link.xlsx"
    os.link(target, other)
    write_worksheet(ROWS, str(target))
    assert other.read_bytes() == target.read_bytes() != b"old"


@pytest.mark.skipif(
    os.name != "posix" or len(set(os.getgroups()) - {os.getegid()}) == 0,
    reason="needs a second group",
)
def test_a_target_in_another_group_keeps_its_group(tmp_path):
    other = sorted(set(os.getgroups()) - {os.getegid()})[0]
    target = tmp_path / "out.xlsx"
    target.write_bytes(b"old")
    os.chown(target, -1, other)
    write_worksheet(ROWS, str(target))
    assert target.stat().st_gid == other
    assert zipfile.is_zipfile(target)
