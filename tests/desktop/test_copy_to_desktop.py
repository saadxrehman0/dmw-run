import os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "../../scripts"))
import copy_to_desktop as c  # noqa: E402


def mk(folder, body=b"x"):
    os.makedirs(folder, exist_ok=True)
    for n in c.NAMES:
        open(os.path.join(folder, n), "wb").write(body)


def test_copy_same_and_rename(tmp_path):
    src, desk = tmp_path / "src", tmp_path / "desk"
    mk(src); (desk / "Archive").mkdir(parents=True)
    assert c.run(str(src), "2026-11-30", str(desk)) == 0
    assert sorted(os.listdir(desk)) == sorted(c.NAMES + ["Archive"])
    assert c.run(str(src), "2026-11-30", str(desk)) == 0          # identical: left alone
    assert len(os.listdir(desk)) == 5
    mk(src, b"new")                                                # next day: never overwrite
    assert c.run(str(src), "2026-12-01", str(desk)) == 0
    assert open(desk / c.NAMES[0], "rb").read() == b"x"
    assert (desk / "ANB Daily Market Watch - EN - 20261201.pptx").read_bytes() == b"new"


def test_missing(tmp_path):
    (tmp_path / "s").mkdir()
    assert c.run(str(tmp_path / "s"), "2026-11-30", str(tmp_path)) == 1
