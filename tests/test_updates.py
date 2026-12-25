"""更新を探し、確かめ、手元に置くまで（app/updates.py）。

**偽物を置かないこと**が、いちばん大事。途中のどこで中身が変わっても、アプリが始めてしまう場所には、何も残さない。
"""

import errno
import io
import os
import shutil
import tempfile
import unittest
import winreg
from collections import namedtuple
from pathlib import Path
from unittest import mock
from urllib.parse import quote

from app import updates
from app.net.client import Cancelled, Client
from app.update_problem import UpdateProblem
from app.update_signature import seal, signed_bytes
from app.updates import FolderSource, GitHubSource, WebSource
from tests.company_client import ClientTestCase
from tests.company_network import GITHUB, STORAGE, Answer
from tests.update_samples import make_key, make_manifest, make_update

INSTALLER = b"MZ" + bytes(range(256)) * 2000
# 見つかる版と、そのあとに出る版。どちらも、アプリの版が追いつかない番号にする。いまの版に近いと、次の版を出す日に、
# 「もう見た版より古い」と断られて落ちる（0.4.1 で起きた）。
NEW, NEWER = "99.4.0", "99.5.0"
UPDATE = make_update(INSTALLER, NEW)
SETUP = f"RakuPrint_Setup_{NEW}.exe"


class Shelf:
    """更新の置き場。`contents` を、頼まれるたびに順に渡す（最後のものは、何度でも）。"""

    place = "棚"

    def __init__(self, *contents: bytes, manifest: bytes = b"") -> None:
        self.contents = list(contents)
        self.sealed = manifest
        self.served = 0

    def manifest(self, _client) -> bytes:
        return self.sealed

    def installer(self, _client, _update, file, progress) -> None:
        self.served += 1
        content = self.contents.pop(0) if len(self.contents) > 1 else self.contents[0]
        file.write(content)
        progress(len(content))


class Clock:
    """時計の代わり。待つと、そのぶんだけ針が進む。"""

    def __init__(self) -> None:
        self.now = 0.0

    def monotonic(self) -> float:
        return self.now

    def sleep(self, seconds: float) -> None:
        self.now += seconds
        if self.now > 60:
            raise AssertionError("nobody waits for a whole minute")


class UpdatesTestCase(unittest.TestCase):
    def setUp(self):
        holder = tempfile.TemporaryDirectory()
        self.addCleanup(holder.cleanup)
        self.folder = Path(holder.name) / "updates"
        self.client = Client()
        self.clock = Clock()
        for name, value in (
            ("PUBLIC_KEYS", (make_key("spare").public, make_key().public)),
            ("time", self.clock),
        ):
            patcher = mock.patch.object(updates, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)

    def problem(self, action) -> UpdateProblem:
        with self.assertRaises(UpdateProblem) as raised:
            action()
        return raised.exception

    def files(self) -> list[str]:
        """置き場に残っているファイル。"""
        return sorted(path.name for path in self.folder.rglob("*") if path.is_file())


class FindTest(UpdatesTestCase):
    def find(self, sealed: bytes, current: str):
        return updates.published_update(Shelf(manifest=sealed), self.client, current)

    def test_information_that_is_not_older_is_accepted(self):
        """文字の大小ではなく、版として比べる（0.10.0 は 0.9.9 より新しい）。"""
        sealed = make_manifest(make_update(INSTALLER, "0.10.0"))
        for seen in ("0.9.9", "0.10.0"):
            self.assertEqual(self.find(sealed, seen).version, "0.10.0")

    def test_old_information_is_not_no_news(self):
        """署名は本物のまま。「新しい版は無い」と思わせ続けて、直した穴が開いたままの版を、使わせ続けるもの。"""
        self.client.journal.append("windows: github.com -> HTTP 200")
        problem = self.problem(lambda: self.find(make_manifest(make_update(INSTALLER, "0.9.9")), "0.10.0"))
        self.assertEqual((problem.kind, problem.host), ("outdated", "棚"))
        self.assertIn("windows: github.com", problem.detail)
        self.assertIn("0.9.9 (2027-01-08T00:00:00+00:00), but 0.10.0", problem.detail)

    def test_the_spare_key_works_too(self):
        """いつもの鍵を失くしても、配った先を更新できること。"""
        self.assertEqual(self.find(make_manifest(UPDATE, make_key("spare")), "0.3.3"), UPDATE)

    def test_a_manifest_without_a_known_signature_stops_everything(self):
        sealed = make_manifest(UPDATE)
        for bad in (make_manifest(UPDATE, make_key("stranger")), sealed.replace(b"DSSE", b"dsse")[:-40], b"", b"{}"):
            with self.subTest(bad=bad[:30]):
                self.client.journal.append("windows: github.com -> HTTP 200")
                problem = self.problem(lambda bad=bad: self.find(bad, "0.3.3"))
                self.assertEqual(problem.kind, "untrusted")
                self.assertIn("windows: github.com -> HTTP 200\nupdate.json: ", problem.detail)

    def test_nothing_is_read_before_the_signature_is_checked(self):
        """読む部品に、どんな穴があっても、鍵を持たない人が作ったものは、そこまで届かない。"""
        stranger = make_key("stranger")
        for content in (b"{}", b"", b"\xff"):
            forged = seal(content, stranger.sign(signed_bytes(content)))
            with mock.patch.object(updates, "read_manifest") as read:
                problem = self.problem(lambda forged=forged: self.find(forged, "0.3.3"))
            self.assertEqual((problem.kind, read.called), ("untrusted", False))

    def test_an_app_without_keys_updates_nothing(self):
        with mock.patch.object(updates, "PUBLIC_KEYS", ()):
            self.assertEqual(self.problem(lambda: self.find(make_manifest(UPDATE), "0.3.3")).kind, "untrusted")

    def test_signed_nonsense_is_not_an_update(self):
        self.client.journal.append("windows: github.com -> HTTP 200")
        problem = self.problem(lambda: self.find(make_manifest(UPDATE._replace(sha256="?")), "0.3.3"))
        self.assertEqual(problem.kind, "unexpected")
        self.assertIn("windows: github.com -> HTTP 200\nupdate.json: strange checksum", problem.detail)

    def test_the_version_in_use_counts_as_seen(self):
        """何も覚えていないパソコン（会社の点検。app/update_check.py）でも、いまの版より古い情報は、使わない。"""
        for version, old in (("0.0.1", True), (updates.__version__, False)):
            shelf = Shelf(manifest=make_manifest(make_update(INSTALLER, version)))
            if old:
                problem = self.problem(lambda shelf=shelf: updates.published_update(shelf, self.client))
                self.assertEqual(problem.kind, "outdated")
            else:
                self.assertEqual(updates.published_update(shelf, self.client).version, version)


class DownloadTest(UpdatesTestCase):
    def download(self, shelf: Shelf, update=UPDATE) -> tuple[Path, list[int]]:
        progress: list[int] = []
        return updates.download(update, shelf, self.client, self.folder, progress.append), progress

    def test_the_verified_installer_gets_its_own_name(self):
        path, progress = self.download(Shelf(INSTALLER))
        self.assertEqual((path.name, path.read_bytes()), (SETUP, INSTALLER))
        self.assertEqual((self.files(), progress), ([SETUP], [len(INSTALLER)]))

    def test_what_is_already_there_is_not_fetched_again(self):
        self.download(Shelf(INSTALLER))
        shelf = Shelf(INSTALLER)
        _path, progress = self.download(shelf)
        self.assertEqual((shelf.served, progress), (0, [len(INSTALLER)]))

    def test_a_file_changed_on_the_disk_is_fetched_again(self):
        """手元のフォルダーは、利用者の権限で動くほかのプログラムからも書ける。置いてあることは、信じる理由にならない。"""
        path, _progress = self.download(Shelf(INSTALLER))
        path.write_bytes(b"MZ evil")
        path, _progress = self.download(Shelf(INSTALLER))
        self.assertEqual(path.read_bytes(), INSTALLER)

    def test_a_damaged_copy_is_fetched_once_more(self):
        """途中のプロキシが、壊れた控えを返すことがある。"""
        shelf = Shelf(INSTALLER[:-1] + b"?", INSTALLER)
        path, _progress = self.download(shelf)
        self.assertEqual((path.read_bytes(), shelf.served), (INSTALLER, 2))
        self.assertIn("does not match", self.client.journal[-1])

    def test_a_changed_installer_is_thrown_away(self):
        for changed in (INSTALLER[:-1] + b"?", INSTALLER[:-1], INSTALLER + b"?", b""):
            with self.subTest(size=len(changed)):
                shelf = Shelf(changed)
                problem = self.problem(lambda shelf=shelf: self.download(shelf))
                self.assertEqual((problem.kind, shelf.served, self.files()), ("damaged", 2, []))

    def test_the_signed_size_must_fit_as_well(self):
        """中身が合っていても、大きさが違うなら、署名された情報のほうが、どこかおかしい。"""
        for size in (len(INSTALLER) - 1, len(INSTALLER) + 1):
            with self.subTest(size=size):
                update = UPDATE._replace(size=size)
                problem = self.problem(lambda update=update: self.download(Shelf(INSTALLER), update))
                self.assertEqual((problem.kind, self.files()), ("damaged", []))

    def test_nothing_can_be_started_before_it_is_checked(self):
        """確かめる前のものに、始められる名前が付いていると、利用者やほかのプログラムが、始めてしまえる。"""
        shelf = Shelf(INSTALLER[:-1] + b"?", INSTALLER)
        names: list[str] = []
        serve, check = shelf.installer, updates.sha256_file

        def watch(action, *given):
            names.extend(self.files())
            return action(*given)

        shelf.installer = lambda *given: watch(serve, *given)
        with mock.patch.object(updates, "sha256_file", lambda path: watch(check, path)):
            path, _progress = self.download(shelf)
        self.assertEqual((path.read_bytes(), shelf.served), (INSTALLER, 2))
        self.assertTrue(names)
        self.assertEqual([name for name in names if name.endswith(".exe")], [])

    def test_older_downloads_are_cleared_away(self):
        """入れずに閉じた人の PC に、版の数だけ 50 MB ずつ溜まっていく。"""
        self.download(Shelf(INSTALLER))
        other = INSTALLER + b"2"
        self.download(Shelf(other), make_update(other, NEWER))
        self.assertEqual(self.files(), [f"RakuPrint_Setup_{NEWER}.exe"])

    def test_an_older_download_in_use_does_not_stop_the_new_one(self):
        """前のインストーラーを、まだ開いている・調べている最中。消せないだけで、更新まで止めない。"""
        old, _progress = self.download(Shelf(INSTALLER))
        other = INSTALLER + b"2"
        with old.open("rb"):
            path, _progress = self.download(Shelf(other), make_update(other, NEWER))
        self.assertEqual(path.read_bytes(), other)

    def test_a_full_disk_is_explained_before_it_is_full(self):
        usage = namedtuple("usage", "total used free")
        needed = len(INSTALLER) + updates.SPARE_BYTES
        shelf = Shelf(INSTALLER)
        with mock.patch.object(shutil, "disk_usage", return_value=usage(0, 0, needed - 1)):
            self.assertEqual(self.problem(lambda: self.download(shelf)).kind, "disk")
        self.assertEqual(shelf.served, 0)
        with mock.patch.object(shutil, "disk_usage", return_value=usage(0, 0, needed)):
            self.download(shelf)

    def test_a_disk_that_fills_up_in_the_middle_is_still_a_full_disk(self):
        for error in (OSError(errno.ENOSPC, "full"), *(OSError(0, "full", "x", code) for code in (39, 112, 1295))):
            with self.subTest(error=error):
                shelf = Shelf(INSTALLER)
                shelf.installer = mock.Mock(side_effect=error)
                self.assertEqual(self.problem(lambda shelf=shelf: self.download(shelf)).kind, "disk")

    def test_a_file_stopped_by_security_software_is_not_a_full_disk(self):
        """「空きを増やしてください」と言われても、直らない。"""
        # 225 は「ウイルスだと思われるので、開かせない」。
        for error in (OSError(0, "virus", "x", 225), FileNotFoundError(2, "quarantined")):
            with self.subTest(error=error), mock.patch.object(os, "replace", side_effect=error):
                problem = self.problem(lambda: self.download(Shelf(INSTALLER)))
                self.assertEqual((problem.kind, problem.detail), ("blocked_here", str(error)))

    def test_a_file_still_being_scanned_is_waited_for(self):
        """届いたばかりの exe は、ウイルス対策のソフトが調べ終わるまで、開けないことがある。"""
        for module, name in ((os, "replace"), (updates, "sha256_file")):
            real, waits = getattr(module, name), [True] * 5

            def busy(path, *more, real=real, waits=waits):
                if waits and path.exists():
                    waits.pop()
                    raise PermissionError(13, "in use")
                return real(path, *more)

            with self.subTest(name=name), mock.patch.object(module, name, busy):
                shelf = Shelf(INSTALLER)
                path, _progress = self.download(shelf)
                self.assertEqual((path.read_bytes(), waits, shelf.served), (INSTALLER, [], 1))
            updates.clear(self.folder)

    def test_a_file_that_never_opens_is_given_up(self):
        """待っているあいだ、画面には「ダウンロードしています」としか出ない。"""
        with mock.patch.object(os, "replace", side_effect=PermissionError(13, "in use")):
            problem = self.problem(lambda: self.download(Shelf(INSTALLER)))
        self.assertEqual((problem.kind, problem.detail), ("blocked_here", "[Errno 13] in use"))
        # 遅い PC の、ふつうの検査（数秒）より前には、あきらめない。
        self.assertTrue(10 <= self.clock.now < 15, self.clock.now)

    def test_waiting_for_the_scan_can_be_stopped(self):
        self.client = Client(lambda: replace.called)
        with mock.patch.object(os, "replace", side_effect=PermissionError(13, "in use")) as replace:
            with self.assertRaises(Cancelled):
                self.download(Shelf(INSTALLER))
        self.assertEqual(replace.call_count, 1)

    def test_stopping_in_the_middle_leaves_nothing_to_start(self):
        shelf = Shelf(INSTALLER)
        shelf.installer = mock.Mock(side_effect=Cancelled())
        with self.assertRaises(Cancelled):
            self.download(shelf)
        self.assertNotIn(SETUP, self.files())

    def test_clearing_nothing_is_fine(self):
        updates.clear(self.folder)

    def test_a_full_disk_is_not_left_full(self):
        """「空きを増やしてください」と言っておいて、使えない数十 MB を残さない。"""
        shelf = Shelf(INSTALLER)

        def fill(_client, _update, file, _progress):
            file.write(INSTALLER[:1000])
            raise OSError(errno.ENOSPC, "full")

        shelf.installer = fill
        self.assertEqual(self.problem(lambda: self.download(shelf)).kind, "disk")
        self.assertEqual(self.files(), [])

    def test_two_open_copies_of_the_app_do_not_stop_each_other(self):
        """アプリを 2 つ開いていると、同じものを同時に落とす。「会社の設定が止めました」と言われても、直せない。"""
        first, second = Shelf(INSTALLER), Shelf(INSTALLER)
        serve, paths = first.installer, []

        def meanwhile(*given):
            paths.append(updates.download(UPDATE, second, Client(), self.folder, lambda _done: None))
            serve(*given)

        first.installer = meanwhile
        path, _progress = self.download(first)
        self.assertEqual((paths, path.read_bytes()), ([path], INSTALLER))
        self.assertEqual(self.files(), [SETUP])

    def test_every_doubt_names_the_place(self):
        """社内の置き場のどれを見て言っているのかが分からないと、担当者は直しに行けない。"""
        broken = make_manifest(UPDATE._replace(sha256="?"))
        for action in (
            lambda: updates.published_update(Shelf(manifest=b""), self.client),
            lambda: updates.published_update(Shelf(manifest=broken), self.client),
            lambda: self.download(Shelf(b"?")),
        ):
            problem = self.problem(action)
            with self.subTest(kind=problem.kind):
                self.assertEqual(problem.host, Shelf.place)


class FolderSourceTest(UpdatesTestCase):
    """社内の共有フォルダーから配る会社。外へつながらないパソコンでも、更新できる。"""

    def setUp(self):
        super().setUp()
        self.share = Path(self.enterContext(tempfile.TemporaryDirectory()))
        (self.share / "update.json").write_bytes(make_manifest(UPDATE))
        (self.share / SETUP).write_bytes(INSTALLER)
        self.source = updates.source_at(str(self.share))

    def test_the_update_comes_from_the_folder(self):
        self.assertEqual((type(self.source), self.source.place), (FolderSource, str(self.share)))
        update = updates.published_update(self.source, self.client)
        progress: list[int] = []
        path = updates.download(update, self.source, self.client, self.folder, progress.append)
        self.assertEqual(path.read_bytes(), INSTALLER)
        # 少しずつ増えて、ちょうどの大きさで終わる。
        self.assertEqual((progress, progress[-1]), (sorted(set(progress)), len(INSTALLER)))
        self.assertGreater(len(progress), 1)

    def test_a_folder_that_cannot_be_read_is_named(self):
        """VPN につながっていないとき。置き場の名前が出れば、担当者には分かる。"""
        shutil.rmtree(self.share)
        self.share.mkdir()
        client, file = self.client, io.BytesIO()
        for action in (
            lambda: self.source.manifest(client),
            lambda: self.source.installer(client, UPDATE, file, lambda _done: None),
        ):
            problem = self.problem(action)
            self.assertEqual((problem.kind, problem.host), ("source", str(self.share)))

    def test_a_folder_that_disappears_in_the_middle_is_not_a_disk_problem(self):
        broken = mock.MagicMock()
        broken.read.side_effect = OSError("network name no longer available")
        with mock.patch.object(FolderSource, "_open", return_value=broken):
            problem = self.problem(
                lambda: updates.download(UPDATE, self.source, self.client, self.folder, lambda _done: None)
            )
        self.assertEqual(problem.kind, "source")

    def test_copying_can_be_stopped(self):
        with self.assertRaises(Cancelled):
            self.source.installer(Client(lambda: True), UPDATE, io.BytesIO(), lambda _done: None)

    def test_an_endless_installer_does_not_fill_the_disk(self):
        (self.share / SETUP).write_bytes(INSTALLER + bytes(2_000_000))
        copied = io.BytesIO()
        problem = self.problem(lambda: self.source.installer(self.client, UPDATE, copied, lambda _done: None))
        self.assertEqual((problem.kind, problem.host), ("damaged", str(self.share)))
        self.assertLessEqual(len(copied.getvalue()), len(INSTALLER))

    def test_an_endless_manifest_is_cut_off(self):
        (self.share / "update.json").write_bytes(b" " * (updates.MANIFEST_LIMIT + 5))
        self.assertEqual(len(self.source.manifest(self.client)), updates.MANIFEST_LIMIT + 1)


class PolicyTest(unittest.TestCase):
    """会社が、パソコンごとに決めておくこと。"""

    def with_values(self, action, **values: object):
        """レジストリに、これだけが書いてあるとき。"""

        def read(_key, name):
            if name not in values:
                raise FileNotFoundError(name)
            return values[name], winreg.REG_SZ

        with (
            mock.patch.object(winreg, "OpenKey", mock.MagicMock()) as opened,
            mock.patch.object(winreg, "QueryValueEx", side_effect=read),
        ):
            result = action()
        # 見るのは HKLM だけ。HKCU（利用者の権限で書けるところ）を見ると、悪いプログラムが更新を止められる。
        access = winreg.KEY_READ | winreg.KEY_WOW64_64KEY
        opened.assert_called_once_with(winreg.HKEY_LOCAL_MACHINE, r"Software\Policies\RakuPrint", access=access)
        return result

    def source(self, value: str):
        source = self.with_values(updates.current_source, UpdateSource=value)
        # 入れ替えを忘れられることがあるのは、会社の置き場だけ。
        self.assertEqual(source.kept_by_company, type(source) is not GitHubSource)
        return type(source), source.place

    def test_everything_can_be_decided(self):
        """数で書いても（REG_DWORD）、文字で書いても（REG_SZ）、同じ意味。"""
        nothing = updates.Policy("", True, "")
        for values, expected in (
            ({}, nothing),
            ({"UpdateCheck": 0}, nothing._replace(check=False)),
            ({"UpdateCheck": "0 "}, nothing._replace(check=False)),
            ({"UpdateCheck": 1}, nothing),
            ({"Proxy": " proxy.example:8080 "}, nothing._replace(proxy="proxy.example:8080")),
            ({"UpdateSource": r"D:\配布"}, nothing._replace(source=r"D:\配布")),
        ):
            with self.subTest(values=values):
                self.assertEqual(self.with_values(updates.policy, **values), expected)

    def test_without_a_policy_nothing_is_decided(self):
        with mock.patch.object(winreg, "OpenKey", side_effect=FileNotFoundError()):
            self.assertEqual(updates.policy(), updates.Policy("", True, ""))
            self.assertIsInstance(updates.current_source(), GitHubSource)

    def test_a_place_written_wrong_is_not_a_place_out_of_reach(self):
        """「社内のネットワークにつながっていない」と取り違えると、担当者が、ずっと回線を調べることになる。"""
        for value in ("http://intra.example/rakuprint", "intra.example", r"\server\share", "D:folder", "file:///x"):
            with self.subTest(value=value), self.assertRaises(UpdateProblem) as raised:
                self.source(value)
            self.assertEqual((raised.exception.kind, raised.exception.host), ("source", value))
            self.assertIn("UpdateSource", raised.exception.detail)

    def test_the_place_decides_how_to_read_it(self):
        for value, expected in {
            r"\\server\share\RakuPrint": (FolderSource, r"\\server\share\RakuPrint"),
            " https://intra.example/rakuprint/ ": (WebSource, "https://intra.example/rakuprint"),
            "HTTPS://intra.example": (WebSource, "HTTPS://intra.example"),
            r"d:\配布": (FolderSource, r"d:\配布"),
            # 空なら、決めていないのと同じ。
            "": (GitHubSource, "https://github.com/sukun-inu/RakuPrints"),
        }.items():
            with self.subTest(value=value):
                self.assertEqual(self.source(value), expected)

    def test_a_web_address_that_cannot_work_is_a_writing_mistake_too(self):
        """「10 分ほどしてから、もう一度」や「思わぬ理由」と言われても、担当者は、書き間違いだと気づけない。"""
        for value in (
            "https://",
            "https:///server/folder",
            "https://?server",
            "https://server:80a/x",
            "https://server:99999/x",
            "https://[::1/x",
            "https://server name/x",
            # IP アドレスで書いたサーバーには、つながない（app/net/client.py）。
            "https://192.168.1.10/rakuprint",
            "https://[fe80::1]/rakuprint",
            "https://localhost/rakuprint",
        ):
            with self.subTest(value=value), self.assertRaises(UpdateProblem) as raised:
                self.source(value)
            self.assertEqual((raised.exception.kind, raised.exception.host), ("source", value))
            self.assertIn("UpdateSource", raised.exception.detail)
        for value in ("https://files/x", "https://files_01.corp.example:8443/配布", "https://配布.example.co.jp/x"):
            with self.subTest(value=value):
                self.assertEqual(self.source(value), (WebSource, value))

    def test_a_login_in_the_address_is_never_shown(self):
        """使われないのに、画面と、人に渡す記録（app/update_check.py）に、パスワードが出てしまう。"""
        for login in ("taro:himitsu@", "taro@", "taro:hi@mitsu@"):
            with self.subTest(login=login):
                value = f"https://{login}intra.example/rakuprint/@2026"
                self.assertEqual(self.source(value), (WebSource, "https://intra.example/rakuprint/@2026"))
        # 共有フォルダーの名前の @ は、そのまま。
        share = r"\\server@SSL\配布@東京"
        self.assertEqual(self.source(share), (FolderSource, share))


class ThroughTheProxyTest(ClientTestCase):
    """本物の通信・本物の署名で、はじめから終わりまで。相手は、会社のネットワークの模型。"""

    def setUp(self):
        super().setUp()
        self.patch(updates, "PUBLIC_KEYS", (make_key().public,))
        self.files = self.github.publish(NEW, {"update.json": make_manifest(UPDATE), SETUP: INSTALLER})
        self.inspector = self.proxy(login="ntlm")
        self.use(self.inspector)
        self.folder = Path(self.enterContext(tempfile.TemporaryDirectory()))

    def update(self) -> Path:
        client, source = self.client(), GitHubSource()
        update = updates.published_update(source, client)
        return updates.download(update, source, client, self.folder / "updates", lambda _done: None)

    def test_the_update_arrives_without_the_api(self):
        """API（api.github.com）は、1 つの会社から 1 時間に 60 回しか使えない。"""
        self.assertEqual(self.update().read_bytes(), INSTALLER)
        self.assertEqual({one.host for one in self.github.requests}, {GITHUB, STORAGE})
        releases = "/sukun-inu/RakuPrints/releases"
        self.assertEqual(
            [one.path for one in self.github.requests if one.host == GITHUB],
            [
                f"{releases}/latest/download/update.json",
                # GitHub が、いちばん新しい版のものへ転送する。
                f"{releases}/download/v{NEW}/update.json",
                f"{releases}/download/v{NEW}/{SETUP}",
            ],
        )

    def test_a_release_in_the_meantime_does_not_matter(self):
        """知らせを見てから「今すぐ更新」を押すまでに、次の版が出ることがある。"""
        client, source = self.client(), GitHubSource()
        update = updates.published_update(source, client)
        self.github.publish(NEWER, {"update.json": b"", f"RakuPrint_Setup_{NEWER}.exe": b""})
        path = updates.download(update, source, client, self.folder / "updates", lambda _done: None)
        self.assertEqual(path.read_bytes(), INSTALLER)

    def test_endless_information_is_cut_off(self):
        """終わりの無い返事で、メモリーをいっぱいにさせない。"""
        self.patch(updates, "MANIFEST_LIMIT", 100)
        sealed = Answer(200, {"Content-Type": "application/json"}, make_manifest(UPDATE))
        self.github.answer(GITHUB, "/rakuprint/update.json", sealed)
        for source in (GitHubSource(), WebSource("https://github.com/rakuprint")):
            with self.subTest(place=source.place), self.assertRaises(UpdateProblem) as raised:
                updates.published_update(source, self.client())
            self.assertEqual(raised.exception.kind, "unexpected")
            self.assertIn("more than 100 bytes", raised.exception.detail)

    def test_a_proxy_that_changes_the_content_changes_nothing_here(self):
        """通信を中継して検査するプロキシは、中身を書き換えられる立場にいる。証明書は、守ってくれない。"""
        for name, kind in (("update.json", "untrusted"), (SETUP, "damaged")):
            with self.subTest(name=name):
                self.inspector.on_download(self.files[name], tamper=True)
                with self.assertRaises(UpdateProblem) as raised:
                    self.update()
                self.assertEqual(raised.exception.kind, kind)
                self.assertEqual(list((self.folder / "updates").rglob("*.exe")), [])
                self.inspector = self.proxy(login="ntlm")
                self.use(self.inspector)

    def test_a_web_server_inside_the_company_works_the_same_way(self):
        """担当者は、ブラウザーに出る番地（日本語や空白のまま）を、そのまま書く。"""
        content = {"update.json": make_manifest(UPDATE), SETUP: INSTALLER}
        for number, folder in enumerate(("/rakuprint/", "/配布/らーく 印刷")):
            for name, body in content.items():
                answer = Answer(200, {"Content-Type": "application/octet-stream"}, body)
                self.github.answer(GITHUB, f"{quote(folder.rstrip('/'))}/{name}", answer)
            with self.subTest(folder=folder):
                client, source = self.client(), updates.source_at(f"https://github.com{folder}")
                update = updates.published_update(source, client)
                path = updates.download(update, source, client, self.folder / str(number), lambda _done: None)
                self.assertEqual(path.read_bytes(), INSTALLER)


class PagesTest(unittest.TestCase):
    def test_the_pages_for_the_browser_are_the_real_ones(self):
        """利用者が、アプリを信じて開くページ。"""
        self.assertEqual(updates.DOWNLOAD_PAGE, "https://github.com/sukun-inu/RakuPrints/releases/latest")
        self.assertEqual(updates.release_page("0.4.0"), "https://github.com/sukun-inu/RakuPrints/releases/tag/v0.4.0")


if __name__ == "__main__":
    unittest.main()
