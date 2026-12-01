import os, sys, time
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "../../scripts"))
import copy_to_desktop as c  # noqa: E402


def mk(folder, body=b"x"):
    os.makedirs(folder, exist_ok=True)
    for n in c.NAMES:
        open(os.path.join(folder, n), "wb").write(body)


def test_copy_then_archive_previous_day(tmp_path):
    src, desk = tmp_path / "src", tmp_path / "desk"
    mk(src); (desk / "Archive").mkdir(parents=True)
    (desk / "notes.txt").write_text("keep")
    assert c.run(str(src), "2026-11-30", str(desk)) == 0
    assert sorted(os.listdir(desk)) == sorted(c.NAMES + ["Archive", "notes.txt"])
    assert c.run(str(src), "2026-11-30", str(desk)) == 0          # identical: left alone
    assert os.listdir(desk / "Archive") == []
    old = time.mktime((2026, 11, 30, 10, 30, 0, 0, 0, -1))
    for n in c.NAMES:
        os.utime(desk / n, (old, old))
    mk(src, b"new")                                                # next day
    assert c.run(str(src), "2026-12-01", str(desk)) == 0
    assert sorted(os.listdir(desk)) == sorted(c.NAMES + ["Archive", "notes.txt"])
    assert (desk / c.NAMES[0]).read_bytes() == b"new"
    assert sorted(os.listdir(desk / "Archive")) == sorted(c.NAMES)
    for n in c.NAMES:                                              # a third day: names taken in Archive
        os.utime(desk / n, (old + 86400, old + 86400))
    mk(src, b"third")
    assert c.run(str(src), "2026-12-02", str(desk)) == 0
    arch = sorted(os.listdir(desk / "Archive"))
    assert "ANB Daily Market Watch - EN - 20261201.pptx" in arch and len(arch) == 8
    assert (desk / "Archive" / c.NAMES[0]).read_bytes() == b"x"   # nothing overwritten
    assert (desk / "notes.txt").read_text() == "keep"


def test_suffixed_leftovers_archived(tmp_path):
    src, desk = tmp_path / "src", tmp_path / "desk"
    mk(src, b"new"); desk.mkdir()
    (desk / "ANB Daily Market Watch - EN - 20261201.pptx").write_bytes(b"old")
    assert c.run(str(src), "2026-12-02", str(desk)) == 0
    assert (desk / "Archive" / "ANB Daily Market Watch - EN - 20261201.pptx").read_bytes() == b"old"


def test_missing_touches_nothing(tmp_path):
    (tmp_path / "s").mkdir(); desk = tmp_path / "d"; mk(desk)
    assert c.run(str(tmp_path / "s"), "2026-11-30", str(desk)) == 1
    assert sorted(os.listdir(desk)) == sorted(c.NAMES)


def test_email_copied_and_previous_archived(tmp_path):
    src, desk = tmp_path / "src", tmp_path / "desk"
    mk(src); desk.mkdir()
    (desk / "EMAIL MB 20261130.docx").write_bytes(b"old mail")
    (desk / "notes.txt").write_text("keep")
    mail = tmp_path / "EMAIL MB 20261201.docx"; mail.write_bytes(b"mail")
    assert c.run(str(src), "2026-12-01", str(desk), str(mail)) == 0
    assert (desk / "EMAIL MB 20261201.docx").read_bytes() == b"mail"
    assert (desk / "Archive" / "EMAIL MB 20261130.docx").read_bytes() == b"old mail"
    assert sorted(os.listdir(desk)) == sorted(c.NAMES + ["Archive", "EMAIL MB 20261201.docx", "notes.txt"])
    assert c.run(str(src), "2026-12-01", str(desk), str(mail)) == 0   # identical: left alone
    assert os.listdir(desk / "Archive") == ["EMAIL MB 20261130.docx"]


def test_missing_email_still_copies_decks(tmp_path):
    src, desk = tmp_path / "src", tmp_path / "desk"
    mk(src); desk.mkdir()
    assert c.run(str(src), "2026-12-01", str(desk), str(tmp_path / "EMAIL MB 20261201.docx")) == 1
    assert sorted(os.listdir(desk)) == sorted(c.NAMES)
