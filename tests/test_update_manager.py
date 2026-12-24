"""アプリの更新の流れ（app/controller/update_manager.py）: いつ確かめ、何を聞き、いつ入れるか。

更新の置き場は偽物（`self.site`）だが、署名と中身の確かめは本物を通す。「いいえ」と答えられたとき、印刷の途中、
うまくいかなかったときに、インストーラーを始めないことが、いちばん大事。
"""

import datetime as dt
import threading
import unittest
from pathlib import Path

from PySide6 import QtGui, QtWidgets

from app import update_setup, updates
from app.app_context import AppContext
from app.controller import update_manager
from app.controller.update_manager import UpdateManager
from app.i18n import set_language
from app.net import proxy_login
from app.net.client import Client
from app.net.proxy_login import Login
from app.ui.update_dialogs import UpdateProblemDialog, UpdateWaitDialog
from app.ui.update_prompt_dialog import UpdatePromptDialog
from app.update_problem import UpdateProblem
from app.update_setup import FOR_EVERYONE, FOR_ME
from tests.support import wait_until
from tests.test_main_window_fixtures import No, UiTestCase
from tests.update_samples import make_key, make_manifest, make_update

SETUP = "RakuPrint_Setup_9.9.9.exe"
INSTALLER = b"MZ installer" * 1000
CURRENT = updates.__version__
NOTHING_NEW = f"いまの版（{CURRENT}）が、いちばん新しい版です。\n\n確かめたところ: テストの置き場\n公開日: 2027-01-08"
READY = "更新の準備ができました。"
AVAILABLE = "新しいバージョン 9.9.9 があります"


class FakeSite:
    """更新の置き場。"""

    place = "テストの置き場"
    kept_by_company = False

    def __init__(self) -> None:
        self.version = "9.9.9"
        self.content = INSTALLER
        # 順に起こす失敗。無くなったら、うまくいく。
        self.failures: list[Exception] = []
        self.requests: list[str] = []
        # これには、`gate` が開くまで返事をしない。
        self.held = ""
        self.gate = threading.Event()

    def manifest(self, client) -> bytes:
        self.answer("update.json", client)
        return make_manifest(make_update(INSTALLER, self.version))

    def installer(self, client, update, file, progress) -> None:
        progress(len(self.content) // 2)
        self.answer(update.installer, client)
        file.write(self.content)
        progress(len(self.content))

    def answer(self, name: str, client) -> None:
        self.requests.append(name)
        while name == self.held and not self.gate.wait(0.005):
            client.stop_if_cancelled()
        if self.failures:
            raise self.failures.pop(0)


class UpdateTestCase(UiTestCase):
    def setUp(self):
        super().setUp()
        self.context.settings.update_check_enabled = True
        self.site = FakeSite()
        self.policy = updates.Policy()
        self.patch(updates, "policy", lambda: self.policy)
        self.patch(updates, "current_source", lambda: self.site)
        self.patch(updates, "PUBLIC_KEYS", (make_key().public,))
        # だれ用に入れてあるか。
        self.who = FOR_ME
        self.patch(update_setup, "installed_for", lambda: self.who)
        self.started: list[Path] = []
        # インストーラーを始めた結果。用意ができたら True、管理者の許可を断られたら False、始められなければ例外。
        self.setups: list[bool | Exception] = []
        self.patch(update_setup, "start", self.start)
        self.quits: list[str] = []
        self.patch(QtWidgets.QApplication, "quit", staticmethod(self.quit))
        # 会社のプロキシのログインを聞く、Windows の画面。
        self.prompts: list[tuple] = []
        self.logins: list[tuple[Login, bool] | None] = []
        self.patch(proxy_login, "ask", self.ask)
        self.remembered: list[tuple] = []
        self.patch(proxy_login, "remember", lambda *given: self.remembered.append(given))
        self.now = dt.datetime(2027, 1, 10, 9, 0, tzinfo=dt.timezone.utc)
        self.patch(update_manager, "_now", lambda: self.now)
        self.answer(UpdatePromptDialog, lambda dialog: dialog.update_button.click())
        self.answer(UpdateProblemDialog, lambda dialog: dialog.close_button.click())

        self.window = QtWidgets.QWidget()
        self.addCleanup(self.discard, self.window)
        self.printing = False
        self.updates = UpdateManager(self.context, self.window, lambda: self.printing)
        self.addCleanup(self.stop)
        self.notices: list[str] = []
        self.updates.notice.connect(self.notices.append)

    def ask(self, *given):
        self.prompts.append(given)
        return self.logins.pop(0)

    def start(self, update, path, log, _stop_if_cancelled) -> bool:
        self.assertEqual((update.version, log), (path.parent.name, self.context.log_path.with_name("setup.log")))
        self.started.append(path)
        result = self.setups.pop(0) if self.setups else True
        if isinstance(result, Exception):
            raise result
        return result

    def quit(self) -> None:
        """アプリが閉じる。そのとき、入るはずの版として、ファイルに書いてあったもの。"""
        self.quits.append(AppContext().settings.installing_update)

    def stop(self) -> None:
        self.site.gate.set()
        for task in self.updates.findChildren(update_manager._Task):
            task.requestInterruption()
            task.wait(10_000)
        self.process_events()

    def finish(self) -> None:
        """通信が全部終わって、その結果を画面が受け取るところまで進める。"""
        self.site.gate.set()
        wait_until(lambda: self.updates._task is None)
        self.process_events()

    def check(self) -> None:
        """メニューの「更新を確認」を選んで、最後まで進める。"""
        self.updates.check_for_updates(manual=True)
        self.finish()

    def start_up(self) -> None:
        self.updates.check_on_startup()
        self.finish()

    def problem(self, kind: str = "offline", **known) -> UpdateProblem:
        return UpdateProblem(kind, "細かい記録", **known)


class CheckingTest(UpdateTestCase):
    def test_a_newer_version_is_offered_with_its_notes(self):
        """直したものが利用者に届く入り口。"""
        self.answer(UpdatePromptDialog, lambda dialog: dialog.cancel_button.click())
        self.start_up()
        [prompt] = self.asked
        self.assertIn("直したこと", prompt.notes_view.toPlainText())
        self.assertTrue(any("9.9.9" in label.text() for label in prompt.findChildren(QtWidgets.QLabel)))
        self.assertEqual((self.started, self.quits), ([], []))

    def test_the_same_version_is_not_offered(self):
        """同じ版への更新を、毎朝すすめない。どこを見て「いちばん新しい」と言っているのかも見せる。"""
        self.site.version = CURRENT
        self.check()
        self.assertEqual((self.messages, self.asked), ([("information", NOTHING_NEW)], []))

    def test_information_older_than_before_is_not_good_news(self):
        """古い情報を返し続ける置き場の前で、「いちばん新しい版です」と言わない。"""
        self.answer(UpdatePromptDialog, lambda dialog: dialog.cancel_button.click())
        self.site.version = "0.0.1"
        self.check()
        self.assertIn("前に見たものより古い", self.asked.pop().text.text())
        self.assertEqual(self.context.settings.last_update_check, "")
        # 新しい版を一度見たら、いまの版と同じでも、もう古い。
        self.site.version = "9.9.9"
        self.start_up()
        self.asked.clear()
        self.site.version = CURRENT
        self.check()
        self.assertIn("前に見たものより古い", self.asked.pop().text.text())
        # 設定のファイルが壊れていても、いまの版より下にはならない。
        for broken in ("", "0.0.1", "?"):
            self.context.settings.newest_update_seen = broken
            self.assertEqual(self.updates._newest_seen(), CURRENT)

    def test_a_forgotten_place_of_the_company_is_told_quietly(self):
        """社内の置き場を、入れ替える人がいなくなったとき。GitHub なら、新しい版が無いだけなので、言わない。"""
        self.site.version = CURRENT
        for by_company, days, expected in (
            (True, 179, ""),
            (True, 181, "会社が用意した更新の置き場が、2027-01-08 から新しくなっていません"),
            (False, 181, ""),
        ):
            with self.subTest(by_company=by_company, days=days):
                self.site.kept_by_company = by_company
                self.now = dt.datetime(2027, 1, 8, tzinfo=dt.timezone.utc) + dt.timedelta(days=days)
                self.start_up()
                self.assertEqual(self.notices[-1], expected)

    def test_at_startup_only_a_new_version_interrupts(self):
        """ネットワークの無いパソコンで、起動のたびにエラーを出さない。"""
        self.site.version = CURRENT
        self.start_up()
        self.site.failures = [self.problem()]
        self.start_up()
        self.site.failures = [RuntimeError("思わぬ失敗")]
        with self.assertLogs(update_manager.__name__, "ERROR"):
            self.start_up()
        self.assertEqual((self.messages, self.asked, self.notices), ([], [], [""]))

    def test_a_network_that_comes_up_late_is_tried_once_more(self):
        """無線 LAN や VPN は、サインインのあとからつながる。朝に一度だめだっただけで、次の日まで待たない。"""
        minutes = lambda: self.updates._timer.interval() / 60_000  # noqa: E731
        # 直らないもの（許可されていない）は、待っても同じ。
        for kind, expected in (("proxy_refused", 24 * 60), ("offline", 10), ("offline", 24 * 60)):
            with self.subTest(kind=kind, expected=expected):
                self.site.failures = [self.problem(kind)]
                self.start_up()
                self.assertEqual(minutes(), expected)
        # 一度つながれば、次にだめだったときも、また試す。
        self.site.version = CURRENT
        self.start_up()
        self.assertEqual(minutes(), 24 * 60)
        self.site.failures = [self.problem("timeout")]
        self.start_up()
        self.assertEqual(minutes(), 10)

    def test_the_check_at_startup_can_be_turned_off(self):
        self.context.settings.update_check_enabled = False
        self.start_up()
        self.assertEqual(self.site.requests, [])
        # メニューからは、いつでも確かめられる。
        self.site.version = CURRENT
        self.check()
        self.assertEqual(self.messages, [("information", NOTHING_NEW)])

    def test_an_app_left_open_checks_again_every_day(self):
        """パソコンを切らずに使い続ける人にも、更新が届く。"""
        self.site.version = CURRENT
        self.start_up()
        for count in (2, 3):
            self.assertTrue(self.updates._timer.isActive())
            self.assertEqual(self.updates._timer.interval(), 24 * 60 * 60 * 1000)
            self.updates._timer.timeout.emit()
            self.finish()
            self.assertEqual(self.site.requests, ["update.json"] * count)

    def test_the_time_of_the_last_successful_check_is_kept(self):
        """画面を作り直させる「設定が変わった」の知らせは出さない。"""
        changed: list[bool] = []
        self.context.settings_changed.connect(lambda: changed.append(True))
        self.site.version = CURRENT
        self.start_up()
        self.assertEqual(self.context.settings.last_update_check, "2027-01-10T09:00:00+00:00")
        self.assertIn("2027-01-10T09:00:00", (self.context.data_dir / "config/user_settings.json").read_text("utf-8"))
        self.assertEqual(changed, [])
        self.now += dt.timedelta(days=3)
        self.site.failures = [self.problem()]
        self.start_up()
        self.assertEqual(self.context.settings.last_update_check, "2027-01-10T09:00:00+00:00")

    def test_an_old_download_is_thrown_away_once_the_app_is_up_to_date(self):
        old = self.context.data_dir / "updates" / "0.3.4" / "RakuPrint_Setup_0.3.4.exe"
        old.parent.mkdir(parents=True)
        old.write_bytes(b"old")
        self.site.version = CURRENT
        self.start_up()
        self.assertFalse(old.exists())


class CompanyTest(UpdateTestCase):
    """会社が、更新のしかたを決めているパソコン。"""

    def test_a_company_that_delivers_the_app_itself_is_not_disturbed(self):
        """社員が押しても入れられないものを、すすめない。"""
        self.policy = updates.Policy(check=False)
        self.start_up()
        self.check()
        self.assertEqual((self.site.requests, self.asked, self.notices), ([], [], []))
        [(kind, text)] = self.messages
        self.assertEqual(kind, "information")
        self.assertIn("会社の担当者が更新することになっています", text)
        # つけたままで使うあいだに、決まりが変わることもある。
        self.policy = updates.Policy()
        self.start_up()
        self.assertEqual(len(self.asked), 1)

    def test_only_without_an_own_place_of_the_company_the_page_of_github_is_shown(self):
        for source in ("", r"\\server\rakuprint"):
            with self.subTest(source=source):
                self.policy = updates.Policy(source=source)
                self.site.failures = [self.problem()]
                shown: list[bool] = []
                self.answer(UpdateProblemDialog, lambda dialog: shown.append(not dialog.page_button.isHidden()))
                self.check()
                self.assertEqual(shown, [not source])

    def test_the_proxy_of_the_company_is_used(self):
        self.policy = updates.Policy(proxy="proxy.example:8080")
        used: list[str] = []
        self.patch(update_manager, "Client", lambda cancelled, proxy: used.append(proxy) or Client(cancelled))
        self.start_up()
        self.assertEqual(set(used), {"proxy.example:8080"})


class LaterTest(UpdateTestCase):
    """一度聞いたあと。"""

    def setUp(self):
        super().setUp()
        self.answer(UpdatePromptDialog, lambda dialog: dialog.cancel_button.click())

    def test_the_same_question_comes_once_a_week(self):
        """知らせは毎日見える（ウィンドウの下に小さく）。"""
        self.start_up()
        answered = self.now
        for days, expected in ((0, 1), (6.9, 1), (7.1, 2)):
            with self.subTest(days=days):
                self.notices.clear()
                self.now = answered + dt.timedelta(days=days)
                self.start_up()
                self.assertEqual((len(self.asked), self.notices[-1]), (expected, AVAILABLE))
        # 「はい」と言われるまでは、何十 MB も落とさない。
        self.assertNotIn(SETUP, self.site.requests)

    def test_a_yes_that_led_nowhere_is_not_asked_again_tomorrow(self):
        """管理者のパスワードを知らない人のパソコンで、開くたびに同じ画面を出さない。"""
        self.answer(UpdatePromptDialog, lambda dialog: dialog.update_button.click())
        self.setups = [self.problem("blocked_here")]
        self.start_up()
        wait_until(lambda: len(self.asked) == 2)
        self.now += dt.timedelta(days=1)
        self.start_up()
        self.assertEqual([type(dialog) for dialog in self.asked], [UpdatePromptDialog, UpdateProblemDialog])

    def test_the_menu_asks_again_at_once(self):
        self.start_up()
        self.check()
        self.assertEqual(len(self.asked), 2)

    def test_a_still_newer_version_is_told_at_once(self):
        """「あとで」は、その版への返事。直した穴を急いで配った次の版まで、7 日も黙っていない。"""
        self.start_up()
        self.site.version = "9.9.10"
        self.start_up()
        self.start_up()
        self.assertEqual(len(self.asked), 2)

    def test_the_time_written_by_old_versions_is_understood(self):
        """v0.3.3 までは、時差の無い時刻（UTC）を書いていた。読めないものは、無いのと同じ。"""
        self.context.settings.newest_update_seen = "9.9.9"
        for text, asked in (("2027-01-10T10:00:00", 0), ("2027-01-10T08:00:00", 1), ("あした", 1)):
            with self.subTest(text=text):
                self.asked.clear()
                self.context.settings.update_snooze_until = text
                self.start_up()
                self.assertEqual(len(self.asked), asked)


class InstallingTest(UpdateTestCase):
    def test_yes_downloads_verifies_starts_the_installer_and_closes_the_app(self):
        self.check()
        [path] = self.started
        self.assertEqual(path.name, SETUP)
        self.assertEqual(path.read_bytes(), INSTALLER)
        self.assertEqual(self.quits, ["9.9.9"])
        [(kind, text)] = self.messages
        self.assertEqual(kind, "question")
        self.assertTrue(text.startswith(READY), text)

    def test_the_waiting_window_is_gone_before_the_next_question(self):
        """残っていると、質問の裏に「ダウンロード中」と「キャンセル」が見えて、どちらに答えればよいのか迷う。"""
        waiting: list[bool] = []

        def question(*_given):
            windows = QtWidgets.QApplication.topLevelWidgets()
            waiting.append(any(isinstance(window, UpdateWaitDialog) and window.isVisible() for window in windows))
            return No

        self.patch(QtWidgets.QMessageBox, "question", staticmethod(question))
        self.check()
        self.assertEqual(waiting, [False])

    def test_no_at_the_end_keeps_the_download_for_the_next_time(self):
        self.reply = No
        self.check()
        self.assertEqual((self.started, self.quits), ([], []))
        self.reply = QtWidgets.QMessageBox.Yes
        self.check()
        self.assertEqual(len(self.started), 1)
        self.assertEqual(self.site.requests.count(SETUP), 1)

    def test_a_changed_installer_is_never_started(self):
        self.site.content = INSTALLER.replace(b"MZ", b"XX", 1)
        self.check()
        self.assertEqual((self.started, self.quits), ([], []))
        self.assertTrue(self.asked[-1].text.text().startswith("ダウンロードしたファイルが配布元のものと一致しなかった"))
        self.assertEqual(list(self.context.data_dir.rglob("*.exe")), [])

    def test_printing_is_never_interrupted(self):
        """印刷の途中でアプリを閉じると、残りが出てこない。"""
        self.printing = True
        self.check()
        self.assertEqual((self.started, self.quits), ([], []))
        [(kind, text)] = self.messages
        self.assertIn("印刷中です", text)

    def test_a_start_that_fails_is_explained_and_the_app_stays_open(self):
        """ウイルス対策に止められた、会社の決まりで動かせない、など。"""
        self.setups = [self.problem("blocked_here"), True]
        self.check()
        self.assertEqual(self.quits, [])
        self.assertEqual(self.context.settings.installing_update, "")
        self.assertIsInstance(self.asked[-1], UpdateProblemDialog)
        # そのあとも、また頼める。
        self.check()
        self.assertEqual((len(self.started), len(self.quits)), (2, 1))

    def test_trying_again_starts_from_the_file_on_the_disk(self):
        """落としたものが壊れていたなら、同じものを始め直しても、うまくいかない。"""

        def break_the_file_and_retry(dialog):
            self.started[0].write_bytes(b"broken")
            dialog.retry_button.click()

        self.setups = [self.problem("damaged"), True]
        self.answer(UpdateProblemDialog, break_the_file_and_retry)
        self.check()
        wait_until(lambda: self.quits)
        self.assertEqual(self.site.requests.count(SETUP), 2)
        self.assertEqual(self.started[1].read_bytes(), INSTALLER)

    def test_a_refused_permission_changes_nothing(self):
        """Windows の画面で「いいえ」を選んだ人に、失敗したとは言わない。"""
        self.setups = [False]
        self.check()
        self.assertEqual((len(self.started), self.quits, len(self.asked)), (1, [], 1))
        self.assertEqual(self.context.settings.installing_update, "")
        self.check()
        self.assertEqual(len(self.quits), 1)

    def test_the_question_of_windows_is_announced_where_it_will_come(self):
        """いきなり「不明な発行元」と聞かれると、怪しい。聞かれない人には、言わない。"""
        for who, expected in ((FOR_ME, False), (FOR_EVERYONE, True)):
            with self.subTest(who=who):
                self.who = who
                self.messages.clear()
                self.check()
                [(_kind, text)] = self.messages
                self.assertEqual("この不明な発行元からのアプリが" in text, expected)
                self.assertEqual("管理者のパスワード" in text, expected)

    def test_a_copied_folder_is_sent_to_the_page_of_the_new_version(self):
        """フォルダーごと写して使っているもの。インストーラーを始めても、別のところに入って、こちらは古いまま残る。"""
        self.who = ""
        opened = self.patch(QtGui.QDesktopServices, "openUrl")
        for ahead in (False, True):
            with self.subTest(ahead=ahead):
                opened.reset_mock()
                self.context.settings.auto_update_enabled = ahead
                self.context.settings.update_snooze_until = ""
                self.start_up()
                [[address]] = [call.args for call in opened.call_args_list]
                self.assertTrue(address.toString().endswith("/releases/tag/v9.9.9"), address)
        self.assertNotIn(SETUP, self.site.requests)
        self.assertEqual((self.started, self.quits), ([], []))

    def test_the_progress_is_shown_and_can_be_stopped(self):
        self.site.held = SETUP
        self.updates.check_for_updates(manual=True)
        wait_until(lambda: self.updates._dialog is not None and self.updates._dialog.arrived)
        dialog = self.updates._dialog
        self.assertTrue(dialog.label.text().endswith("\n0.0 / 0.0 MB"), dialog.label.text())
        self.assertEqual(dialog.bar.value(), 500)
        dialog.cancel_button.click()
        self.assertFalse(dialog.isVisible())
        self.finish()
        self.assertEqual((self.started, self.quits, self.messages), ([], [], []))

    def test_a_slow_start_is_explained(self):
        """ウイルスを調べるプロキシは、調べ終わるまで何も渡してこない。止まったと思って、消さないように。"""
        self.patch(update_manager, "SLOW_START", 1)
        self.patch(self.site, "installer", lambda client, *_rest: self.site.answer(SETUP, client))
        self.site.held = SETUP
        self.updates.check_for_updates(manual=True)
        wait_until(lambda: self.updates._job.size)
        dialog = self.updates._dialog
        wait_until(dialog.note.isVisible)
        self.assertIn("数分かかることがあります", dialog.note.text())
        dialog.cancel_button.click()


class AfterwardsTest(UpdateTestCase):
    """インストーラーに任せて閉じたあと、次に開いたとき。"""

    def test_an_update_that_did_not_arrive_is_explained(self):
        """黙っていると、新しくなったつもりで、直した穴が開いたままの版を使い続ける。"""
        self.context.update_setting(installing_update="9.9.9")
        log = self.context.log_path.with_name("setup.log")
        log.write_text("Some applications could not be shut down.", encoding="utf-8")
        self.start_up()
        [dialog] = self.asked
        self.assertIn("更新を入れられませんでした", dialog.text.text())
        self.assertIn("could not be shut down", dialog.details.toPlainText())
        # 知らせるのは一度だけ。
        self.assertEqual(AppContext().settings.installing_update, "")
        self.answer(UpdatePromptDialog, lambda dialog: dialog.cancel_button.click())
        self.start_up()
        self.assertEqual([type(dialog) for dialog in self.asked], [UpdateProblemDialog, UpdatePromptDialog])

    def test_trying_again_leads_to_the_whole_update(self):
        self.context.settings.installing_update = "9.9.9"
        self.answer(UpdateProblemDialog, lambda dialog: dialog.retry_button.click())
        self.start_up()
        wait_until(lambda: self.quits)
        self.assertEqual(self.site.requests, ["update.json", SETUP])

    def test_an_update_that_arrived_is_told_quietly(self):
        """開いてすぐに仕事に戻れるように、画面は出さない。確かめ直しもしない。"""
        for version in (CURRENT, "0.0.1"):
            with self.subTest(version=version):
                self.notices.clear()
                self.context.settings.installing_update = version
                self.start_up()
                self.assertEqual(self.notices, [f"バージョン {CURRENT} に更新しました"])
                self.assertEqual((self.site.requests, self.asked, self.messages), ([], [], []))
                self.assertEqual(self.context.settings.installing_update, "")


class AheadTest(UpdateTestCase):
    """設定の「更新を先にダウンロードしておく」。"""

    def setUp(self):
        super().setUp()
        self.context.settings.auto_update_enabled = True

    def test_the_question_comes_when_everything_is_ready(self):
        """黙って入れはしない。"""
        self.site.held = SETUP
        self.answer(UpdatePromptDialog, lambda dialog: dialog.cancel_button.click())
        self.updates.check_on_startup()
        wait_until(lambda: self.site.requests == ["update.json", SETUP])
        self.process_events()
        self.assertEqual((self.updates._dialog, self.asked), (None, []))
        self.finish()
        self.assertEqual((len(self.asked), self.started), (1, []))

    def test_yes_does_not_download_again(self):
        self.start_up()
        wait_until(lambda: self.started)
        self.assertEqual(self.site.requests.count(SETUP), 1)

    def test_a_failed_download_still_tells_about_the_new_version(self):
        self.answer(UpdatePromptDialog, lambda dialog: dialog.cancel_button.click())
        self.site.content = b"broken"
        self.start_up()
        self.assertEqual([type(dialog) for dialog in self.asked], [UpdatePromptDialog])


class SideBySideTest(UpdateTestCase):
    """自動の確認と、利用者の操作が重なったとき。"""

    def test_asking_during_a_silent_check_shows_its_result(self):
        self.site.version = CURRENT
        self.site.held = "update.json"
        self.updates.check_on_startup()
        wait_until(lambda: self.site.requests)
        self.assertIsNone(self.updates._dialog)
        self.updates.check_for_updates(manual=True)
        self.assertEqual(self.updates._dialog.label.text(), "更新を確認中...")
        self.finish()
        self.assertEqual(self.messages, [("information", NOTHING_NEW)])
        self.assertEqual(self.site.requests, ["update.json"])

    def test_a_second_request_does_not_start_a_second_check(self):
        self.site.version = CURRENT
        self.site.held = "update.json"
        self.updates.check_for_updates(manual=True)
        dialog = self.updates._dialog
        self.updates.check_for_updates(manual=True)
        self.updates.check_on_startup()
        self.assertIs(self.updates._dialog, dialog)
        self.finish()
        self.assertEqual((self.site.requests, self.messages), (["update.json"], [("information", NOTHING_NEW)]))

    def test_a_busy_user_gets_a_quiet_line_instead_of_a_window(self):
        """印刷の途中や、ほかの画面を開いているところに、割り込まない。"""
        self.printing = True
        self.start_up()
        self.assertEqual((self.asked, self.notices[-1]), ([], AVAILABLE))
        self.printing = False
        other = QtWidgets.QDialog(self.window)
        self.addCleanup(self.discard, other)
        other.setModal(True)
        other.show()
        self.notices.clear()
        self.start_up()
        self.assertEqual((self.asked, self.notices[-1]), ([], AVAILABLE))
        other.close()
        # まだ聞いていないので、手が空けば聞く。
        self.start_up()
        wait_until(lambda: self.started)
        self.assertEqual(len(self.asked), 1)

    def test_stopping_is_quick_and_the_late_answer_is_dropped(self):
        self.site.held = "update.json"
        self.updates.check_for_updates(manual=True)
        wait_until(lambda: self.site.requests)
        task = self.updates._task
        self.updates._dialog.reject()
        # 返事が来なくても、裏で待ち続けない。
        self.assertTrue(task.wait(5000))
        self.stop()
        self.assertEqual((self.asked, self.messages), ([], []))
        # また、はじめから頼める。
        self.check()
        self.assertEqual(len(self.started), 1)


class ProblemTest(UpdateTestCase):
    def test_a_problem_is_explained_and_can_be_tried_again(self):
        self.site.failures = [self.problem(host="github.com"), self.problem("timeout")]
        shown: list[str] = []

        def action(dialog):
            shown.append(dialog.text.text())
            dialog.retry_button.click()

        self.answer(UpdateProblemDialog, action)
        with self.assertLogs(update_manager.__name__, "WARNING") as log:
            self.check()
            wait_until(lambda: self.started)
        self.assertEqual(
            [text.splitlines()[0] for text in shown],
            ["github.com につながりません。", "時間内に返事がありませんでした。"],
        )
        self.assertIn("細かい記録", log.output[0])

    def test_an_unexpected_error_is_not_silence(self):
        self.site.failures = [RuntimeError("思わぬ失敗")]
        with self.assertLogs(update_manager.__name__, "ERROR"):
            self.check()
        [dialog] = self.asked
        self.assertIn("思わぬ理由で", dialog.text.text())
        self.assertIn("思わぬ失敗", dialog.details.toPlainText())

    def test_a_long_silence_is_told_quietly(self):
        """黙ったままだと、直した穴が開いたままの古い版を、何年も使い続けることになる。"""
        for days, expected in ((0, []), (29, []), (30, ["更新を 30 日間確認できていません"])):
            with self.subTest(days=days):
                self.notices.clear()
                self.now = dt.datetime(2027, 1, 10, 9, 0, tzinfo=dt.timezone.utc) + dt.timedelta(days=days)
                self.site.failures = [self.problem()]
                self.start_up()
                self.assertEqual(self.notices, expected)
        set_language("en")
        self.updates.retranslate()
        self.assertEqual(self.notices[-1], "Updates have not been checked for 30 days")
        self.site.version = CURRENT
        self.start_up()
        self.assertEqual(self.notices[-1], "")
        self.assertEqual((self.messages, self.asked), ([], []))


class ProxyLoginTest(UpdateTestCase):
    """パスワードを求める、会社のプロキシ。"""

    def refusal(self, **known) -> UpdateProblem:
        return self.problem("proxy_login", proxy="proxy.example", **known)

    def test_a_silent_check_never_asks_for_a_password(self):
        """仕事を始めたところに、いきなりパスワードの画面が出ると、怪しい。下に小さく知らせるだけにする。"""
        self.site.failures = [self.refusal()]
        self.start_up()
        self.assertEqual((self.prompts, self.asked), ([], []))
        self.assertEqual(self.notices, ["更新の確認に、会社のプロキシのパスワードが必要です"])

    def test_the_login_is_asked_by_windows_kept_and_used(self):
        self.site.failures = [self.refusal()]
        login = Login("taro", "秘密")
        self.logins = [(login, True)]
        self.check()
        [(caption, message, refused, window)] = self.prompts
        self.assertEqual(caption, "プロキシへのログイン")
        self.assertIn("（プロキシ proxy.example）", message)
        self.assertIn("管理者のパスワードではありません", message)
        self.assertEqual(len(message.split("\n\n")), 2)
        self.assertIsNone(refused)
        self.assertEqual(window, int(self.window.winId()))
        self.assertEqual(self.remembered, [("proxy.example", login, True)])
        self.assertEqual(len(self.started), 1)

    def test_the_question_says_what_to_be_careful_about(self):
        """本物の Windows の画面で聞くので、よその網のプロキシまで「会社のもの」と請け合わない。"""
        network, plain = "いまつながっているネットワークが言ってきたもの", "暗号化されずに"
        for known in ({}, {"announced": True}, {"plain": True}, {"announced": True, "plain": True}):
            with self.subTest(known=known):
                self.prompts.clear()
                self.site.failures = [self.refusal(**known)]
                self.logins = [None]
                self.check()
                [(_caption, message, *_rest)] = self.prompts
                self.assertEqual((network in message, plain in message), ("announced" in known, "plain" in known))
                self.assertLess(len(message), 1024)

    def test_a_wrong_password_is_asked_again_with_a_word(self):
        """違うものを覚えたままにはしない（つぎの流れでは、また、まっさらから聞く）。"""
        wrong, right = Login("taro", "ちがう"), Login("taro", "秘密")
        self.site.failures = [self.refusal(), self.refusal()]
        self.logins = [(wrong, False), (right, False)]
        self.check()
        wait_until(lambda: self.started)
        self.assertEqual([given[2] for given in self.prompts], [None, wrong])
        self.site.failures = [self.refusal()]
        self.logins = [(right, False)]
        self.check()
        wait_until(lambda: len(self.started) == 2)
        self.assertIsNone(self.prompts[-1][2])

    def test_what_was_typed_before_is_forgotten(self):
        """やめたあとの次の確認で、まだ何も入れていないのに「正しくありません」と言わない。"""
        wrong = Login("taro", "ちがう")
        self.site.failures = [self.refusal(), self.refusal()]
        self.logins = [(wrong, False), None]
        self.check()
        wait_until(lambda: len(self.asked) == 1)
        self.site.failures = [self.refusal()]
        self.logins = [None]
        self.check()
        self.assertEqual([given[2] for given in self.prompts], [None, wrong, None])

    def test_a_password_that_worked_is_not_called_wrong(self):
        """確認は通ったのに、ダウンロードで、また聞かれることがある（プロキシが、しばらくすると忘れる）。"""
        installer = self.site.installer

        def refuse_once(*_given):
            self.site.installer = installer
            raise self.refusal()

        self.site.installer = refuse_once
        self.site.failures = [self.refusal()]
        login = Login("taro", "秘密")
        self.logins = [(login, False), (login, False)]
        self.check()
        wait_until(lambda: self.started)
        self.assertEqual([given[2] for given in self.prompts], [None, None])

    def test_another_proxy_on_the_way_is_not_a_wrong_password(self):
        """サーバーごとに、別のプロキシを通る会社がある。1 つ目に正しく入れたのに「正しくありません」と言わない。"""
        login = Login("taro", "秘密")
        self.site.failures = [self.refusal(), self.problem("proxy_login", proxy="other.example")]
        self.logins = [(login, False), (login, False)]
        self.check()
        wait_until(lambda: self.started)
        self.assertEqual([given[2] for given in self.prompts], [None, None])

    def test_giving_up_explains_what_else_can_be_done(self):
        for answer in (None, OSError("この Windows では聞けない")):
            with self.subTest(answer=answer):
                self.asked.clear()
                self.site.failures = [self.refusal()]
                self.patch(proxy_login, "ask", side_effect=answer if isinstance(answer, OSError) else lambda *_: None)
                self.check()
                [dialog] = self.asked
                self.assertIn("proxy.example", dialog.text.text())
                self.assertFalse(dialog.page_button.isHidden())
        self.assertEqual((self.remembered, self.started), ([], []))


if __name__ == "__main__":
    unittest.main()
