"""もう配ったアプリの読み方（tools/old_apps.py）。配ったものは変わらないので、ここの答えも変わらない。"""

import unittest

from tools.old_apps import accepts, pick_checksums, pick_installer

NAME = "RakuPrint_Setup_0.3.4.exe"
HASH = "ab" * 32


def assets(*names: str | None) -> list[dict]:
    return [{"name": name} for name in names]


class PickTest(unittest.TestCase):
    def test_the_installer_is_chosen_even_when_other_files_come_first(self):
        """展開版の RakuPrint.exe を先に取ると、更新ではなく、入れていない別のアプリが起動する。"""
        self.assertEqual(
            pick_installer([{}, *assets(None, "Setup手順.txt", "RakuPrint.exe", NAME.upper())]), NAME.upper()
        )
        self.assertEqual(pick_installer(assets("a.txt", "RakuPrint.exe", "b.exe")), "RakuPrint.exe")
        self.assertEqual(pick_installer(assets("a.txt")), "")

    def test_the_first_name_with_sha256_is_the_list(self):
        for name in ("SHA256SUMS.txt", "sha256sums.txt", "checksums.txt"):
            with self.subTest(name=name):
                self.assertEqual(pick_checksums([{}, *assets(None, NAME, name)]), name)
        self.assertEqual(pick_checksums(assets("my.sha256.asc", "SHA256SUMS.txt")), "my.sha256.asc")
        self.assertEqual(pick_checksums(assets(NAME, "old_checksums.txt.bak")), "")


class AcceptsTest(unittest.TestCase):
    def test_the_line_of_the_installer_decides(self):
        lines = f"{'cd' * 32}  other.zip\n\nよぶんな行\n{HASH.upper()} *{NAME.upper()}\r\n".encode()
        self.assertTrue(accepts(lines, NAME, HASH))
        self.assertFalse(accepts(lines, NAME, "cd" * 32))
        self.assertFalse(accepts(f"{HASH}  {NAME}.old\n{HASH}\n".encode(), NAME, HASH))

    def test_a_bom_makes_a_good_installer_look_tampered(self):
        """v0.3.2 のリリースで起きた。"""
        line = f"{HASH}  {NAME}\n"
        self.assertTrue(accepts(line.encode(), NAME, HASH))
        self.assertFalse(accepts(line.encode("utf-8-sig"), NAME, HASH))


if __name__ == "__main__":
    unittest.main()
