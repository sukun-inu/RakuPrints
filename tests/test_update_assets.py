"""配布物の名前と、更新の情報の中身の約束（app/update_assets.py）。アプリの更新と、リリースを作る側の両方が使う。"""

import hashlib
import json
import re
import tempfile
import unittest
from pathlib import Path

from app.update_assets import (
    ManifestProblem,
    installer_name,
    is_newer,
    parse_version,
    read_manifest,
    sha256_file,
    write_manifest,
)
from tests.update_samples import OLD_PAYLOAD, OLD_UPDATE, make_update

ROOT = Path(__file__).resolve().parents[1]
UPDATE = make_update(b"installer", "0.3.4")
CONTENT = json.loads(write_manifest(UPDATE, "abc"))


class VersionTest(unittest.TestCase):
    def test_versions_are_compared_as_numbers(self):
        """文字として比べると 0.3.10 が 0.3.9 より古いことになり、10 個目の修正版が誰にも届かない。"""
        for tag, current, expected in (
            ("v0.3.10", "0.3.9", True),
            ("v0.4.0", "0.3.99", True),
            ("v1.0.0", "0.9.9", True),
            ("v0.3.3", "0.3.3", False),
            ("v0.3.2", "0.3.3", False),
            ("0.3.4", "v0.3.3", True),
        ):
            with self.subTest(tag=tag, current=current):
                self.assertIs(is_newer(tag, current), expected)

    def test_a_tag_without_numbers_is_never_newer(self):
        """版と関係のないタグ（latest など）で、更新の知らせを出さない。"""
        self.assertEqual(parse_version("latest"), (0,))
        self.assertEqual(parse_version("v0.3.10"), (0, 3, 10))
        self.assertFalse(is_newer("latest", "0.0.1"))


class InstallerNameTest(unittest.TestCase):
    def test_the_installer_name_matches_what_inno_setup_writes(self):
        """installer.iss が別の名前で書き出すと、リリースにも、チェックサムの一覧にも、載らない。"""
        self.assertEqual(installer_name("0.3.4"), "RakuPrint_Setup_0.3.4.exe")
        script = (ROOT / "installer.iss").read_text(encoding="utf-8-sig")
        (written,) = re.findall(r"^OutputBaseFilename=(\S+)", script, re.MULTILINE)
        prefix, brace, _ = written.partition("{")
        self.assertTrue(brace)
        self.assertEqual(installer_name("9.9.9"), f"{prefix}9.9.9.exe")


class ManifestTest(unittest.TestCase):
    def refused(self, content: object):
        payload = content if isinstance(content, bytes) else json.dumps(content).encode()
        with self.assertRaises(ManifestProblem):
            read_manifest(payload)

    def test_what_the_release_writes_the_app_reads(self):
        self.assertEqual(read_manifest(write_manifest(UPDATE, "abc")), UPDATE)
        self.assertEqual(CONTENT["commit"], "abc")

    def test_a_manifest_written_long_ago_is_still_read(self):
        self.assertEqual(read_manifest(OLD_PAYLOAD), OLD_UPDATE)

    def test_apps_from_long_ago_can_read_what_is_written_today(self):
        """項目の名前や書き方を変えると、もう配ってしまった版は、二度と更新できない（足すのは構わない）。"""
        old, new = json.loads(OLD_PAYLOAD), json.loads(write_manifest(OLD_UPDATE, "0" * 39 + "5"))
        for known, written in ((old.pop("installer"), new["installer"]), (old, new)):
            self.assertEqual({**written, **known}, written)

    def test_information_added_later_does_not_stop_old_apps(self):
        """項目を足しただけで、配った先のアプリが更新できなくならない。"""
        self.assertEqual(read_manifest(json.dumps({**CONTENT, "new": [1]}).encode()), UPDATE)

    def test_something_made_for_another_purpose_is_refused(self):
        self.refused({**CONTENT, "schema": 2})
        self.refused({**CONTENT, "product": "Another"})

    def test_a_version_that_is_not_plain_numbers_is_refused(self):
        """版は、落としたファイルの置き場所の名前にも使う。「..」や「\\」を通すと、別の場所に書いてしまう。"""
        for version in (
            "",
            "0.3",
            "0.3.4.5",
            "v0.3.4",
            "0.3.4-rc1",
            "..\\..\\x",
            "0.3.4\n",
            " 0.3.4",
            "0.3.4/../../x",
            "0.3.4\x00",
            "٠.٣.٤",
            "0.3.123456",
            1,
            None,
        ):
            with self.subTest(version=version):
                installer = {**CONTENT["installer"], "name": f"RakuPrint_Setup_{version}.exe"}
                self.refused({**CONTENT, "version": version, "installer": installer})

    def test_only_the_usual_installer_name_is_accepted(self):
        for name in ("setup.exe", "RakuPrint_Setup_0.3.3.exe", "..\\RakuPrint_Setup_0.3.4.exe", None):
            with self.subTest(name=name):
                self.refused({**CONTENT, "installer": {**CONTENT["installer"], "name": name}})

    def test_strange_sizes_and_checksums_are_refused(self):
        for change in (
            {"size": 0},
            {"size": -1},
            {"size": 3 * 1024**3},
            {"size": "9"},
            {"size": True},
            {"size": 9.0},
            {"sha256": ""},
            {"sha256": "AB" * 32},
            {"sha256": "ab" * 31},
            {"sha256": "ab" * 32 + "\n"},
            {"sha256": 5},
        ):
            with self.subTest(change=change):
                self.refused({**CONTENT, "installer": {**CONTENT["installer"], **change}})

    def test_the_largest_installer_still_fits(self):
        """上限は、終わりの無いファイルを断るためのもの。ふつうに大きくなっただけの版が、届かなくなってはいけない。"""
        for size in (1, 2 * 1024**3):
            content = {**CONTENT, "installer": {**CONTENT["installer"], "size": size}}
            self.assertEqual(read_manifest(json.dumps(content).encode()).size, size)

    def test_nothing_of_a_wrong_kind_gets_through(self):
        """署名はしてあっても、書く側の間違いはありうる。どこが何に変わっても、断るだけで、落ちない。"""
        strange = (None, True, 0, 1.5, "", "x", [], ["x"], {}, {"name": "x"}, [[[]]])
        broken = [{**CONTENT, name: value} for name in CONTENT for value in strange]
        inside = CONTENT["installer"]
        broken += [{**CONTENT, "installer": {**inside, name: value}} for name in inside for value in strange]
        for content in broken:
            with self.subTest(content=content):
                try:
                    update = read_manifest(json.dumps(content).encode())
                except ManifestProblem:
                    continue
                self.assertEqual([type(field) for field in update], [str, str, str, int, str])
                # 変えても困らないのは、文と、読まない項目だけ。
                self.assertEqual(update._replace(notes=UPDATE.notes), UPDATE)

    def test_the_time_of_publishing_can_be_read(self):
        """いつの情報かを、利用者に見せ、古すぎないかを調べるのに使う。"""
        for time in ("", "2027-01-08", "2027-01-08T00:00:00", "きのう", 1):
            with self.subTest(time=time):
                self.refused({**CONTENT, "published_at": time})

    def test_missing_or_unreadable_content_is_refused(self):
        for key in ("schema", "product", "version", "published_at", "notes", "installer"):
            with self.subTest(missing=key):
                self.refused({name: value for name, value in CONTENT.items() if name != key})
        for content in (
            b"",
            b"[]",
            b"null",
            b"\xff",
            b"[" * 100_000,
            {**CONTENT, "notes": 1},
            {**CONTENT, "installer": []},
        ):
            with self.subTest(content=str(content)[:40]):
                self.refused(content)


class Sha256FileTest(unittest.TestCase):
    def test_the_hash_covers_the_whole_file(self):
        """インストーラーは何十 MB もある。最初の一部だけで計算すると、途中で切れたファイルを見逃す。"""
        content = bytes(range(256)) * 1000 + b"end"
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "installer.exe"
            path.write_bytes(content)
            self.assertEqual(sha256_file(path), hashlib.sha256(content).hexdigest())
            path.write_bytes(b"")
            self.assertEqual(sha256_file(path), hashlib.sha256(b"").hexdigest())


if __name__ == "__main__":
    unittest.main()
