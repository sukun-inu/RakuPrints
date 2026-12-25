"""配っているアプリに入っている部品の表（licenses/parts.toml）と、それを見る道具（app/licenses.py・tools/licenses.py）。

表が本当の中身と違うと、文を付けずに配ったり、ソースの場所を間違えて書いたりする。どちらも、部品を配ってよい条件に触れる。
"""

import contextlib
import http.client
import importlib.metadata
import io
import platform
import re
import runpy
import ssl
import sys
import tempfile
import unittest
import urllib.error
import urllib.request
from pathlib import Path
from unittest import mock

import pymupdf
from PySide6 import QtCore

from app import licenses
from app.licenses import FOLDER, PYTHON_TEXT, Part, load, read_text
from app.version import __version__
from tests.support import ROOT
from tools import licenses as tool

# 作ったアプリに、本当にあるもの（部品ごとに 1 つ）。
SAMPLES = {
    "app/main.pyc": "らーく印刷",
    "pymupdf/mupdfcpp64.dll": "MuPDF",
    "pymupdf/__init__.pyc": "PyMuPDF",
    "PySide6/plugins/platforms/qwindows.dll": "Qt",
    "PySide6/QtCore.pyd": "Qt for Python (PySide6, Shiboken6)",
    "_ssl.pyd": "Python",
    "libssl-3.dll": "OpenSSL",
    "win32/win32print.pyd": "pywin32",
    "RakuPrint.exe": "PyInstaller",
    "PySide6/MSVCP140_1.dll": "Microsoft Visual C++ Runtime",
}


class TableTest(unittest.TestCase):
    def test_every_part_comes_with_the_text_of_its_licence(self):
        """文を付けて渡すのは、どの部品でも条件。使われていない文が残っていれば、部品の消し忘れ。"""
        used = {name for part in load() for name in part.texts}
        self.assertEqual(used - {PYTHON_TEXT}, {path.name for path in FOLDER.glob("*.txt")})
        for part in load():
            self.assertTrue(part.texts and part.copyright and part.license, part.name)
        for name in used:
            self.assertGreater(len(read_text(name)), 500, name)

    def test_the_texts_are_those_of_the_parts_we_build_with(self):
        """部品を上げて、文が変わったとき。古い文を付けて配らない。"""

        def installed(package: str, name: str) -> list[str]:
            [file] = [file for file in importlib.metadata.files(package) if file.as_posix().endswith(name)]
            return file.read_text(encoding="utf-8").split()

        pywin32 = [part for name in ("win32", "com") for part in installed("pywin32", f"/licenses/{name}/License.txt")]
        self.assertEqual(re.sub(r"(?m)^-+ \w+ -+$", "", read_text("pywin32.txt")).split(), pywin32)
        self.assertEqual(read_text("PyInstaller.txt").split(), installed("pyinstaller", "/COPYING.txt"))
        self.assertEqual(read_text("AGPL-3.0.txt").split(), installed("pymupdf-lite", "/GNU_AFFERO_GPL_3.0.txt"))

    def test_the_small_parts_inside_mupdf_and_qt_are_looked_at_again(self):
        """中の小さな部品（FreeType など）は、版が上がると、増えたり減ったりする。古い一覧のまま配らない。"""
        for name, installed in (("MuPDF.txt", pymupdf.VersionFitz), ("Qt.txt", QtCore.qVersion())):
            with self.subTest(name):
                head = read_text(name).partition("-----")[0]
                self.assertEqual(
                    set(re.findall(r"(\d+\.\d+)\.\d+", head)),
                    {installed.rpartition(".")[0]},
                    "the small parts inside have to be looked at again: docs/DEVELOPMENT.ja.md",
                )
                # この 2 つは、使っていることを説明に書くのが、配ってよい条件。
                self.assertIn("software is based in part on the work of the Independent JPEG Group.\n", head)
                self.assertRegex(head, r"Portions of this software are copyright © \d{4} The FreeType Project\n")

    def test_our_own_code_stays_under_the_mit_licence(self):
        """MIT の文は、写しの全部に付ける決まり。インストーラーで受け取った人にも、読めるように。"""
        self.assertIn((ROOT / "LICENSE").read_text(encoding="utf-8").strip(), read_text("RakuPrints.txt"))

    def test_the_source_of_every_copyleft_part_is_given(self):
        """AGPL と LGPL は、**その版の** ソースの場所を書いて配る決まり。"""
        app, *parts = load()
        copyleft = {part.name for part in parts if re.search(r"\bA?L?GPL", part.license) and "WITH" not in part.license}
        self.assertEqual(copyleft, {part.name for part in parts if "{version}" in part.source})
        self.assertEqual(app.link("0.4.0"), "https://github.com/sukun-inu/RakuPrints/tree/v0.4.0")

    def test_the_versions_are_asked_of_the_parts_themselves(self):
        """数字を書き写すと、部品を上げたときに直し忘れ、違う版のソースを案内する。"""
        expected = {
            "らーく印刷": __version__,
            "MuPDF": pymupdf.VersionFitz,
            "PyMuPDF": importlib.metadata.version("pymupdf-lite"),
            "Qt": QtCore.qVersion(),
            "Qt for Python (PySide6, Shiboken6)": importlib.metadata.version("pyside6"),
            "Python": platform.python_version(),
            "OpenSSL": ssl.OPENSSL_VERSION.split()[1],
            # 入っているものには、版が書いていない。部品の一覧（tools/release.py）は、ロックで補う。
            "pywin32": "",
            "PyInstaller": "",
            "Microsoft Visual C++ Runtime": "",
        }
        self.assertEqual({part.name: part.version() for part in load()}, expected)

    def test_the_link_leads_to_the_version_that_is_inside(self):
        part = Part("a", "b", "c", [], [], source="https://x.example/{minor}/{version}/", project="https://y.example/")
        self.assertEqual(part.link("6.12.1"), "https://x.example/6.12/6.12.1/")
        self.assertEqual(Part("a", "b", "c", [], [], project="https://y.example/").link("1.0"), "https://y.example/")
        self.assertEqual(Part("a", "b", "c", [], []).link(""), "")

    def test_the_text_of_python_is_the_one_in_the_package(self):
        """配った先には、Python が入っていない。入っていても、別の版かもしれない。"""
        with tempfile.TemporaryDirectory() as name:
            packed = Path(name, PYTHON_TEXT)
            packed.parent.mkdir()
            packed.write_text("packed", encoding="utf-8")
            with mock.patch.object(licenses, "FOLDER", Path(name)):
                self.assertEqual(read_text(PYTHON_TEXT), "packed")
        self.assertIn("PYTHON SOFTWARE FOUNDATION LICENSE", read_text(PYTHON_TEXT))

    def test_the_packaged_app_carries_the_files(self):
        """RakuPrint.spec が入れ忘れると、文を付けずに配ることになる（自己診断も見る。app/selfcheck.py）。"""
        self.assertEqual(FOLDER, ROOT / "licenses")
        spec = (ROOT / "RakuPrint.spec").read_text(encoding="utf-8")
        self.assertIn("        ('licenses', 'licenses'),\n", spec)
        self.assertIn("        (str(Path(sys.base_prefix, 'LICENSE.txt')), 'licenses/Python'),\n", spec)


class CheckTest(unittest.TestCase):
    """作ったアプリの中身を、表と比べるところ。"""

    def setUp(self):
        self.folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        for name in SAMPLES:
            self.add(name)

    def add(self, name: str) -> Path:
        path = self.folder / name if name == "RakuPrint.exe" else self.folder / "app-0.4.0" / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.touch()
        return path

    def check(self) -> tuple[int, str]:
        with contextlib.redirect_stdout(io.StringIO()) as output:
            code = tool.main(["check", str(self.folder)])
        return code, output.getvalue()

    def test_an_app_that_matches_the_table_passes(self):
        self.assertEqual(self.check(), (0, "10 files, 10 parts, 0 problems\n"))
        self.assertEqual({file: tool.owner(file, load()) for file in tool.shipped(self.folder)}, SAMPLES)

    def test_something_nobody_looked_at_stops_the_build(self):
        """部品の新しい版が連れてきたもの。GPL でしか使えない Qt の部品が、v0.4.0 まで、気づかれずに入っていた。"""
        for name in (
            "PySide6/Qt6VirtualKeyboard.dll",
            "PySide6/plugins/platforminputcontexts/qtvirtualkeyboardplugin.dll",
            "mfc140u.dll",
            "new_part/__init__.pyc",
            # Python の部品に、名前が似ているだけのもの。
            "ssl.dll",
            "sslx.pyd",
        ):
            with self.subTest(name):
                path = self.add(name)
                code, output = self.check()
                self.assertEqual(code, 1)
                self.assertIn(f"::error::{name} is in the app but not in licenses/parts.toml", output)
                path.unlink()

    def test_a_part_that_is_no_longer_inside_is_noticed(self):
        """入れていない部品の、ソースの場所や著作権を、いつまでも案内しない。"""
        (self.folder / "app-0.4.0/libssl-3.dll").unlink()
        code, output = self.check()
        self.assertEqual(code, 1)
        self.assertIn("::error::OpenSSL is in licenses/parts.toml, but none of its files is in the app", output)

    def test_the_build_stops_before_the_installer_is_made(self):
        build = (ROOT / "scripts/build.ps1").read_text(encoding="utf-8-sig")
        check = build.index('{ & $Python -m tools.licenses check "dist\\RakuPrint" }')
        self.assertLess(build.index('"RakuPrint.spec" --noconfirm'), check)
        self.assertLess(check, build.index('"installer.iss"'))


class SourcesTest(unittest.TestCase):
    """ソースが、書いた場所にあるか。通信はしない。"""

    def answer(self, reply) -> list[urllib.request.Request]:
        asked = []

        def urlopen(request, timeout):
            self.assertLessEqual(timeout, 60)
            asked.append(request)
            if isinstance(reply, Exception):
                raise reply
            return contextlib.nullcontext()

        self.enterContext(mock.patch.object(urllib.request, "urlopen", urlopen))
        return asked

    def sources(self) -> tuple[int, str]:
        with contextlib.redirect_stdout(io.StringIO()) as output:
            code = tool.main(["sources"])
        return code, output.getvalue()

    def test_the_source_of_every_copyleft_part_is_asked_for(self):
        """落とさずに聞く（どれも数十 MB ある）。"""
        asked = self.answer(None)
        code, output = self.sources()
        wanted = [part.link(part.version()) for part in load() if part.source]
        self.assertEqual((code, output), (0, "".join(f"{url}: ok\n" for url in wanted)))
        self.assertEqual([(each.get_method(), each.full_url) for each in asked], [("HEAD", url) for url in wanted])

    def test_a_source_that_is_gone_stops_the_build(self):
        for code in (404, 410):
            with self.subTest(code):
                self.answer(urllib.error.HTTPError("https://x.example/", code, "Gone", None, None))
                result, output = self.sources()
                self.assertEqual(result, 1)
                self.assertRegex(output, rf"(?m)^::error::https://mupdf\.com/.+: HTTP {code}$")

    def test_a_busy_place_does_not_stop_the_build(self):
        """急いで直しを出したい日に、よその都合で出せなくならないように。"""
        for reply, words in (
            (urllib.error.HTTPError("https://x.example/", 503, "Busy", None, None), "HTTP 503"),
            (urllib.error.URLError("no route"), "no route"),
            (http.client.BadStatusLine("nonsense"), "nonsense"),
            (TimeoutError(), "TimeoutError"),
        ):
            with self.subTest(words):
                self.answer(reply)
                code, output = self.sources()
                self.assertEqual(code, 0)
                self.assertRegex(output, rf"(?m)^::warning::https://mupdf\.com/.+: .*{words}")

    def test_the_command_hands_its_answer_on(self):
        """答えを捨てて 0 で終わると、何が混ざっていても、ビルドが通る。"""
        self.answer(urllib.error.HTTPError("https://x.example/", 404, "Gone", None, None))
        with mock.patch.object(sys, "argv", ["licenses", "sources"]), contextlib.redirect_stdout(io.StringIO()):
            with self.assertRaises(SystemExit) as stopped:
                runpy.run_path(tool.__file__, run_name="__main__")
        self.assertEqual(stopped.exception.code, 1)


if __name__ == "__main__":
    unittest.main()
