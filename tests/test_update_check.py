"""画面なしの更新の点検（app/update_check.py。`RakuPrint.exe --check-update 結果.json`）。

結果のファイルは、社内のネットワークの担当者が読む。どこに、どの道で、何が起きたかが、これだけで分かること。
"""

import json
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from app import app_context, update_check, updates
from app.net import proxy_login
from app.net.client import Client
from app.update_problem import UpdateProblem
from app.version import __version__
from tests.test_update_manager import SETUP, FakeSite
from tests.update_samples import make_key

CURRENT_SOURCE = updates.current_source


class UpdateCheckTest(unittest.TestCase):
    def setUp(self):
        holder = tempfile.TemporaryDirectory()
        self.addCleanup(holder.cleanup)
        self.folder = Path(holder.name)
        self.output = self.folder / "結果.json"
        self.site = FakeSite()
        self.policy = updates.Policy()
        for module, name, value in (
            (updates, "current_source", lambda: self.site),
            (updates, "PUBLIC_KEYS", (make_key().public,)),
            (updates, "policy", lambda: self.policy),
            # このパソコンの本物の設定には、触らない。
            (app_context, "_get_app_data_dir", lambda: self.folder / "data"),
            # 片づけ忘れがあっても、このパソコンに溜めない。
            (tempfile, "tempdir", holder.name),
        ):
            patcher = mock.patch.object(module, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)

    def run_check(self, *more: str) -> tuple[int, dict]:
        code = update_check.main([str(self.output), *more])
        return code, json.loads(self.output.read_text(encoding="utf-8"))

    def test_the_newest_version_is_reported(self):
        code, report = self.run_check()
        self.assertEqual(code, 0)
        self.assertGreaterEqual(report.pop("seconds"), 0)
        expected = {"ok": True, "version": __version__, "source": "テストの置き場", "latest": "9.9.9"}
        self.assertEqual(report.pop("published_at"), "2027-01-08T00:00:00+00:00")
        self.assertEqual(report.pop("policy"), {"source": "", "check": True, "proxy": ""})
        self.assertEqual(report, {**expected, "is_newer": True, "problem": "", "detail": "", "journal": []})
        self.assertEqual(self.site.requests, ["update.json"])
        # 担当者が、メモ帳で開いて読む。
        self.assertIn('"source": "テストの置き場"', self.output.read_text(encoding="utf-8"))

    def test_a_place_out_of_reach_is_named_too(self):
        self.site.failures = [
            UpdateProblem("proxy_refused", "したこと", host="github.com", proxy="p.example", status=403)
        ]
        code, report = self.run_check("--download")
        self.assertEqual((code, report["ok"], report["problem"]), (1, False, "proxy_refused"))
        self.assertEqual((report["source"], report["latest"]), ("テストの置き場", ""))
        self.assertIn("proxy_refused (host=github.com, proxy=p.example, status=403)\nしたこと", report["detail"])
        self.assertEqual(self.site.requests, ["update.json"])

    def test_a_place_written_wrong_is_reported_like_any_other_problem(self):
        """会社の決まりを配ったあと、最初に確かめるのは、書き間違えていないか。"""
        self.policy = updates.Policy(source="intra.example")
        with mock.patch.object(updates, "current_source", CURRENT_SOURCE):
            code, report = self.run_check()
        self.assertEqual((code, report["problem"], report["policy"]["source"]), (1, "source", "intra.example"))
        self.assertIn("UpdateSource", report["detail"])

    def test_being_up_to_date_is_fine(self):
        self.site.version = __version__
        code, report = self.run_check()
        self.assertEqual((code, report["is_newer"]), (0, False))

    def test_the_installer_is_downloaded_only_when_asked_and_not_kept(self):
        """小さなファイルは通しても、大きなものや exe は止めるプロキシがある。"""
        folders: list[Path] = []
        real = updates.download
        with mock.patch.object(
            updates,
            "download",
            lambda update, source, client, folder, *rest: folders.append(folder)
            or real(update, source, client, folder, *rest),
        ):
            code, report = self.run_check("--download")
        self.assertEqual((code, report["downloaded_bytes"]), (0, len(self.site.content)))
        self.assertEqual(self.site.requests, ["update.json", SETUP])
        self.assertFalse(folders[0].exists())

    def test_a_problem_says_what_where_and_how(self):
        self.site.content = b"changed"
        code, report = self.run_check("--download")
        self.assertEqual((code, report["ok"], report["problem"], report["latest"]), (1, False, "damaged", "9.9.9"))
        self.assertIn(f"RakuPrint {__version__}", report["detail"])
        self.assertTrue(any(SETUP in line for line in report["journal"]))

    def test_the_proxy_of_the_company_is_used_here_too(self):
        """ここで通っても、アプリの道が違えば、確かめたことにならない。"""
        self.policy = updates.Policy(proxy="proxy.example:8080", check=False)
        used: list[str] = []
        real = Client.__init__
        with mock.patch.object(
            Client,
            "__init__",
            lambda client, *given, proxy="", **rest: used.append(proxy) or real(client, *given, proxy=proxy, **rest),
        ):
            code, report = self.run_check()
        # 会社が確認を止めていても、担当者が頼んだときは確かめる。
        self.assertEqual((code, used, report["policy"]["check"]), (0, ["proxy.example:8080"], False))

    def test_a_place_to_write_is_required(self):
        """書く先が無いのに 0 で終わると、確かめたつもりになる。"""
        for arguments in ([], ["--download"], ["a.json", "b.json"]):
            with self.subTest(arguments=arguments):
                self.assertEqual(update_check.main(arguments), 2)
        self.assertEqual(self.site.requests, [])

    def test_the_password_is_never_asked_for(self):
        """画面の前に、人がいるとはかぎらない。"""
        self.site.failures = [UpdateProblem("proxy_login", "", proxy="p.example")]
        with mock.patch.object(proxy_login, "ask") as ask:
            code, report = self.run_check()
        self.assertEqual((code, report["problem"], ask.called), (1, "proxy_login", False))

    def test_the_connection_is_closed_even_after_a_problem(self):
        for failures in ([], [UpdateProblem("timeout", "")]):
            self.site.failures = failures
            with self.subTest(failures=failures), mock.patch.object(Client, "close", autospec=True) as close:
                self.run_check()
                close.assert_called_once()

    def test_the_login_for_the_proxy_is_not_in_the_report(self):
        """結果は、社内や開発元の人に渡すもの。パスワードまで渡してしまう。"""
        for proxy in ("http://taro:himitsu@proxy.example:8080", "taro:himitsu@proxy.example:8080"):
            self.policy = updates.Policy(proxy=proxy)
            _code, report = self.run_check()
            written = self.output.read_text(encoding="utf-8")
            self.assertFalse("himitsu" in written or "taro" in written, proxy)
            # どのプロキシを使うことになっているかは、調べるのに要る。
            self.assertEqual(report["policy"]["proxy"], "proxy.example:8080")

    def test_even_an_unknown_problem_leaves_a_report(self):
        """ここで落ちると、結果が残らない。exe では、エラーの窓を開いたまま、無人の PC で止まる。"""
        self.site.failures = [ValueError("Port out of range 0-65535")]
        code, report = self.run_check()
        self.assertEqual((code, report["ok"], report["problem"]), (1, False, "unexpected"))
        self.assertIn("Port out of range", report["detail"])

    def test_a_file_still_being_scanned_does_not_cost_the_report(self):
        """届いたばかりの exe を、ウイルス対策のソフトが、まだ開いていることがある。"""
        real = updates.download

        def download(*given):
            self.enterContext(real(*given).open("rb"))

        with mock.patch.object(updates, "download", download):
            code, report = self.run_check("--download")
        self.assertEqual((code, report["ok"]), (0, True))

    def test_what_the_app_would_refuse_is_refused_here_too(self):
        """ここで「届いた」と言っておいて、アプリでは「前に見たものより古い」と断ると、担当者は途方に暮れる。"""
        app_context.AppContext().update_setting(newest_update_seen="9.9.10")
        code, report = self.run_check()
        self.assertEqual((code, report["problem"]), (1, "outdated"))


if __name__ == "__main__":
    unittest.main()
