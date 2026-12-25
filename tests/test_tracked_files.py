"""The tracked-files check works, and this repository passes it."""
import os
import shutil
import subprocess
import sys

import pytest

from fixtures import simple_docx, zip_with

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
SCRIPT = os.path.join(ROOT, "scripts", "check_tracked_files.py")
PNG = b"\x89PNG\r\n\x1a\n" + b"\x00" * 16


def _git(repo, *args):
    subprocess.run(["git", "-C", str(repo), *args], check=True, capture_output=True)


def _repo_with(tmp_path, files: dict[str, bytes]):
    if shutil.which("git") is None:
        pytest.skip("git is not installed")
    repo = tmp_path / "repo"
    repo.mkdir()
    _git(repo, "init", "-q")
    for rel, data in files.items():
        path = repo / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(data)
    _git(repo, "add", "-A")
    return repo


def _check(cwd):
    return subprocess.run([sys.executable, SCRIPT], cwd=str(cwd),
                          capture_output=True, text=True)


def test_check_refuses_a_tracked_pdf(tmp_path):
    repo = _repo_with(tmp_path, {"tests/real.pdf": b"%PDF-1.7\n", "README.md": b"hi\n"})
    result = _check(repo)
    assert result.returncode == 1
    assert "tests/real.pdf" in result.stdout + result.stderr


def test_check_refuses_a_png_renamed_to_text(tmp_path):
    repo = _repo_with(tmp_path, {"notes.txt": PNG})
    result = _check(repo)
    assert result.returncode == 1
    assert "notes.txt" in result.stdout + result.stderr


def test_check_refuses_a_jpeg_by_its_bytes_and_an_upper_case_extension(tmp_path):
    repo = _repo_with(tmp_path, {"a.bin": b"\xff\xd8\xff\xe0" + b"\x00" * 8,
                                 "Scan.HEIC": b"anything"})
    result = _check(repo)
    assert result.returncode == 1
    out = result.stdout + result.stderr
    assert "a.bin" in out and "Scan.HEIC" in out


def test_check_refuses_a_pdf_with_leading_junk(tmp_path):
    repo = _repo_with(tmp_path, {"data.bin": b"\x00junk" * 50 + b"%PDF-1.7\n1 0 obj\n<<>>\nendobj\n%%EOF\n"})
    result = _check(repo)
    assert result.returncode == 1 and "data.bin" in result.stdout + result.stderr


def test_check_refuses_a_gif_renamed_to_text(tmp_path):
    repo = _repo_with(tmp_path, {"notes.txt": b"GIF89a" + b"\x00" * 16})
    result = _check(repo)
    assert result.returncode == 1 and "notes.txt" in result.stdout + result.stderr


def test_check_refuses_a_heic_renamed_to_text(tmp_path):
    repo = _repo_with(tmp_path, {"photo.txt": b"\x00\x00\x00\x18ftypheic" + b"\x00" * 16})
    result = _check(repo)
    assert result.returncode == 1 and "photo.txt" in result.stdout + result.stderr


def test_check_refuses_a_bmp_renamed_to_text(tmp_path):
    repo = _repo_with(tmp_path, {"scan.dat": b"BM\x46\x00\x00\x00\x00\x00\x00\x00\x36\x00" + b"\x00" * 16})
    result = _check(repo)
    assert result.returncode == 1 and "scan.dat" in result.stdout + result.stderr


@pytest.mark.parametrize("ext", ["docx", "docm", "dotx", "doc", "xlsx", "pptx", "ODT"])
def test_check_refuses_an_office_file_by_its_extension(tmp_path, ext):
    repo = _repo_with(tmp_path, {f"tests/real.{ext}": b"anything"})
    result = _check(repo)
    assert result.returncode == 1 and f"tests/real.{ext}" in result.stdout + result.stderr


@pytest.mark.parametrize("data", [
    simple_docx(),
    zip_with({"mimetype": b"application/vnd.oasis.opendocument.text"}),
    b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 16,
    simple_docx()[:-40],                                  # cut short: no longer a readable ZIP
], ids=["docx", "odt", "ole", "cut"])
def test_check_refuses_an_office_file_renamed_to_text(tmp_path, data):
    repo = _repo_with(tmp_path, {"notes.txt": data})
    result = _check(repo)
    assert result.returncode == 1 and "notes.txt" in result.stdout + result.stderr


def test_check_allows_vendor_and_a_zip_that_is_no_document(tmp_path):
    repo = _repo_with(tmp_path, {"server/vendor/pkg/doc.pdf": b"%PDF-1.4\n",
                                 "server/vendor/pkg/default.docx": simple_docx(),
                                 "data.zip": zip_with({"a.txt": b"x"}),
                                 "README.md": b"hi\n"})
    assert _check(repo).returncode == 0


def test_check_runs_from_a_subdirectory(tmp_path):
    repo = _repo_with(tmp_path, {"tests/real.pdf": b"%PDF-1.7\n", "server/a.py": b"x = 1\n"})
    assert _check(repo / "server").returncode == 1


def test_this_repo_is_clean():
    if shutil.which("git") is None or not os.path.exists(os.path.join(ROOT, ".git")):
        pytest.skip("not a git checkout")
    result = _check(ROOT)
    assert result.returncode == 0, result.stdout + result.stderr
