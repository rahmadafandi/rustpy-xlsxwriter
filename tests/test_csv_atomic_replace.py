"""A CSV written to a path replaces it atomically.

The rows go to a sibling temporary file that is renamed onto the target when
the write finishes. So a failure part-way leaves whatever was already there
untouched, and a reader never sees half a file.

Some targets cannot be stood in for by a temporary — a symlink would be
replaced by a regular file instead of followed, and a FIFO or a device has no
rename to do — so those are written through directly. That fallback is what
these tests mostly guard, because it is the part that is easy to break.
"""

import errno
import os
import stat
import subprocess
import sys
import textwrap
import threading

import pytest

from rustpy_xlsxwriter import write_csv

ROWS = [{"a": 1, "b": 2}]
# Enough rows to pass the 64 KiB chunk, so the file is really open when the
# last record fails.
BIG = [{"a": "x" * 40} for _ in range(20_000)]
# The record appended to BIG that fails.
LATE = r"^record 20000: no column 'UNKNOWN'"


def test_the_old_file_survives_a_late_failure(tmp_path):
    path = tmp_path / "out.csv"
    path.write_text("IMPORTANT,DATA\n1,2\n")
    with pytest.raises(ValueError, match=LATE):
        write_csv(BIG + [{"a": 1, "UNKNOWN": 2}], str(path))
    assert path.read_text() == "IMPORTANT,DATA\n1,2\n"


def test_nothing_extra_is_left_in_the_directory(tmp_path):
    path = tmp_path / "out.csv"
    path.write_text("old\n")
    with pytest.raises(ValueError, match=LATE):
        write_csv(BIG + [{"a": 1, "UNKNOWN": 2}], str(path))
    assert [p.name for p in tmp_path.iterdir()] == ["out.csv"]


def test_a_successful_write_still_replaces_the_file(tmp_path):
    path = tmp_path / "out.csv"
    path.write_text("old\n")
    write_csv(ROWS, str(path))
    assert path.read_text() == "a,b\n1,2\n"


@pytest.mark.skipif(os.name != "posix", reason="POSIX file modes")
def test_the_target_keeps_its_permissions(tmp_path):
    """The rename brings a new inode, which would otherwise arrive with the
    default umask rather than the mode the caller had set."""
    path = tmp_path / "out.csv"
    path.write_text("old\n")
    path.chmod(0o640)
    write_csv(ROWS, str(path))
    assert stat.S_IMODE(path.stat().st_mode) == 0o640


def test_a_new_file_is_created(tmp_path):
    path = tmp_path / "fresh.csv"
    write_csv(ROWS, str(path))
    assert path.read_text() == "a,b\n1,2\n"


@pytest.mark.skipif(os.name != "posix", reason="needs the resource module")
def test_a_large_write_still_streams(tmp_path):
    """The temporary file must not bring the whole output back into memory."""
    import resource

    path = tmp_path / "big.csv"
    # Built before the baseline is read: the list itself costs tens of MB, and
    # measuring across its construction would hide whatever the writer does.
    records = [{"a": i, "s": "y" * 60} for i in range(200_000)]
    before = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    write_csv(records, str(path))
    growth_mb = (resource.getrusage(resource.RUSAGE_SELF).ru_maxrss - before) / 1024
    assert path.stat().st_size > 10 * 1024 * 1024
    assert growth_mb < 5, f"peak RSS grew {growth_mb:.1f} MB"


# --- targets that cannot be renamed into place -----------------------------


@pytest.mark.skipif(os.name != "posix", reason="symlinks need POSIX")
def test_a_symlink_is_followed_not_replaced(tmp_path):
    real, link = tmp_path / "real.csv", tmp_path / "link.csv"
    real.write_text("old\n")
    link.symlink_to(real)

    write_csv(ROWS, str(link))

    assert link.is_symlink()
    assert real.read_text() == "a,b\n1,2\n"


@pytest.mark.skipif(os.name != "posix", reason="needs FIFOs")
def test_a_fifo_receives_the_rows(tmp_path):
    fifo = tmp_path / "pipe.csv"
    os.mkfifo(fifo)
    got = []

    reader = threading.Thread(target=lambda: got.append(fifo.read_text()))
    reader.start()
    write_csv([{"a": 1}, {"a": 2}], str(fifo))
    reader.join(timeout=10)

    assert got == ["a\n1\n2\n"]
    assert stat.S_ISFIFO(os.stat(fifo).st_mode)


@pytest.mark.skipif(os.name != "posix", reason="needs /dev/stdout")
def test_dev_stdout_is_written_through(capfd):
    write_csv([{"a": 1}, {"a": 2}], "/dev/stdout")
    assert capfd.readouterr().out.endswith("a\n1\n2\n")


@pytest.mark.skipif(os.name != "posix", reason="symlinks need POSIX")
def test_a_failed_write_through_a_symlink_keeps_the_link(tmp_path):
    real, link = tmp_path / "real.csv", tmp_path / "link.csv"
    real.write_text("old\n")
    link.symlink_to(real)

    with pytest.raises(ValueError, match=LATE):
        write_csv(BIG + [{"a": 1, "UNKNOWN": 2}], str(link))

    assert link.is_symlink()
    # Emptied, not left holding a truncated export.
    assert real.read_text() == ""


@pytest.mark.skipif(os.name != "posix", reason="hard links are detected on POSIX only")
def test_a_failed_write_to_a_hard_link_keeps_both_names(tmp_path):
    first, second = tmp_path / "first.csv", tmp_path / "second.csv"
    first.write_text("old\n")
    os.link(first, second)

    with pytest.raises(ValueError, match=LATE):
        write_csv(BIG + [{"a": 1, "UNKNOWN": 2}], str(first))

    assert first.exists() and second.exists()
    assert os.stat(first).st_ino == os.stat(second).st_ino
    assert first.read_text() == ""


@pytest.mark.parametrize(
    "name",
    # The temporary's name comes from the target's: a long one used to pass
    # NAME_MAX and a non-UTF-8 one was refused, and both went in place, where
    # the failure emptied the old file.
    [b"a" * 246 + b".csv", b"caf\xe9.csv"],
    ids=["250-bytes", "non-utf8"],
)
@pytest.mark.skipif(os.name != "posix", reason="byte file names are a POSIX notion")
def test_the_old_file_survives_whatever_its_name(tmp_path, name):
    path = tmp_path / os.fsdecode(name)
    path.write_text("OLD CONTENT")
    with pytest.raises(ValueError, match=LATE):
        write_csv(BIG + [{"a": 1, "UNKNOWN": 2}], str(path))
    assert path.read_text() == "OLD CONTENT"
    assert [p.name for p in tmp_path.iterdir()] == [path.name]
    write_csv(ROWS, str(path))
    assert path.read_text() == "a,b\n1,2\n"
    assert [p.name for p in tmp_path.iterdir()] == [path.name]


@pytest.mark.skipif(os.name != "posix", reason="symlinks need POSIX")
def test_a_failed_write_whose_destination_vanished_keeps_the_link(tmp_path):
    """The destination a dangling symlink got is removed through the link's
    target. Once that cannot be resolved, the link itself must stay."""
    real, link = tmp_path / "real.csv", tmp_path / "link.csv"
    link.symlink_to(real)

    def rows():
        yield from BIG
        real.unlink()
        yield {"a": 1, "UNKNOWN": 2}

    with pytest.raises(ValueError, match=LATE):
        write_csv(rows(), str(link))
    assert link.is_symlink()


@pytest.mark.skipif(os.name != "posix", reason="symlinks need POSIX")
def test_a_failed_write_through_a_dangling_symlink_removes_what_it_made(tmp_path):
    real, link = tmp_path / "real.csv", tmp_path / "link.csv"
    link.symlink_to(real)

    with pytest.raises(ValueError, match=LATE):
        write_csv(BIG + [{"a": 1, "UNKNOWN": 2}], str(link))

    assert link.is_symlink()
    # Removed, not left as an empty file that reads as a valid export.
    assert not real.exists()


@pytest.mark.skipif(not os.path.exists("/dev/full"), reason="needs /dev/full")
@pytest.mark.parametrize("lib", ["pandas", "polars"])
def test_a_full_device_raises_enospc_on_the_arrow_path(lib):
    """A sink error is not retried on the slow path, which hid it behind EINVAL."""
    mod = pytest.importorskip(lib)
    frame = mod.DataFrame({"a": list(range(200_000)), "b": ["x" * 10] * 200_000})
    with pytest.raises(OSError) as info:
        write_csv(frame, "/dev/full")
    assert info.value.errno == errno.ENOSPC


@pytest.mark.skipif(os.name != "posix", reason="symlinks need POSIX")
def test_a_symlink_at_the_temporary_name_is_not_followed(tmp_path):
    """The temporary name is predictable, and a symlink planted there used to
    redirect the write to its destination. The xlsx save shares the code."""
    script = textwrap.dedent(
        """
        import os, sys
        from rustpy_xlsxwriter import write_csv, write_worksheet
        d = sys.argv[1]
        victim = os.path.join(d, "victim.txt")
        for name in ("out.csv", "out.xlsx"):
            for n in range(4):
                os.symlink(victim, os.path.join(d, f".{name}.{os.getpid()}.{n}.tmp"))
        write_csv([{"a": 1}], os.path.join(d, "out.csv"))
        write_worksheet([{"a": 1}], os.path.join(d, "out.xlsx"))
        """
    )
    (tmp_path / "victim.txt").write_text("KEEP")
    subprocess.run([sys.executable, "-c", script, str(tmp_path)], check=True)
    assert (tmp_path / "victim.txt").read_text() == "KEEP"
    assert (tmp_path / "out.csv").read_text() == "a\n1\n"
    assert not (tmp_path / "out.csv").is_symlink()
    assert not (tmp_path / "out.xlsx").is_symlink()
