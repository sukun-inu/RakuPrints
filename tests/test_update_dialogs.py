"""更新の画面（app/ui/update_dialogs.py）と、うまくいかないときの説明の文（app/update_problem.py・app/i18n.py）。"""

import re
import unittest
from pathlib import Path

from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.i18n import TRANSLATIONS, set_language, t
from app.ui.update_dialogs import UpdateProblemDialog, UpdateWaitDialog
from app.ui.update_prompt_dialog import UpdatePromptDialog
from app.update_problem import BROWSER_MAY_HELP, KINDS, PASSING, UpdateProblem, describe
from app.version import __version__
from tests.support import wait_until
from tests.test_main_window_fixtures import UiTestCase
from tests.update_samples import make_update

# 「本物だと確かめられない」とき。ブラウザーで落とすようにすすめると、確かめていないものを入れさせることになる。
# not_found も同じ（リリースに必ずあるはずの、署名つきの情報が無い）。
UNSAFE = {"certificate", "clock", "untrusted", "damaged", "outdated", "not_found", "unexpected"}
# 止められたのが通り道だけのとき。ブラウザーだけを通す会社では、それを教えないと、更新する手が 1 つも無い。
BLOCKED_ON_THE_WAY = {"offline", "proxy_unreachable", "proxy_login", "proxy_refused", "blocked_page"}


class ProblemTextTest(unittest.TestCase):
    def test_every_reason_is_explained_in_every_language(self):
        for language, texts in TRANSLATIONS.items():
            explained = {key.removeprefix("problem_") for key in texts if key.startswith("problem_")}
            with self.subTest(language=language):
                self.assertEqual(explained, {*KINDS, "manual", "issuer_fmt"})

    def test_the_texts_only_name_what_is_known(self):
        """{名前} の書き間違いは、そのまま利用者の画面に出る。"""
        for language, texts in TRANSLATIONS.items():
            for kind in KINDS:
                names = set(re.findall(r"\{(\w+)\}", texts[f"problem_{kind}"]))
                with self.subTest(language=language, kind=kind):
                    self.assertLessEqual(names, {"host", "proxy", "status"})

    def test_the_lists_only_name_real_reasons(self):
        self.assertLessEqual({*PASSING, *BROWSER_MAY_HELP}, set(KINDS))
        self.assertFalse(UNSAFE & {*PASSING, *BROWSER_MAY_HELP})
        self.assertLessEqual(BLOCKED_ON_THE_WAY, set(BROWSER_MAY_HELP))

    def test_the_name_of_the_user_is_not_in_the_record(self):
        """開発元に送ってもらうこともある。フォルダーの場所には、Windows のユーザー名が入っている。"""
        home = Path.home()
        place = home / "AppData" / "x.part"
        detail = f"{place} / {OSError(28, 'No space left', str(place))} / {str(place).upper()}"
        text = describe(UpdateProblem("disk", detail))
        self.assertNotIn(home.name.lower(), text.lower())
        self.assertEqual(text.count("%USERPROFILE%"), 3)
        text = describe(UpdateProblem("offline", f"windows: script {(home / 'proxy.pac').as_uri()}"))
        self.assertIn("file:///%USERPROFILE%/proxy.pac", text)

    def test_the_record_for_the_network_people_has_everything(self):
        problem = UpdateProblem(
            "proxy_refused", "したこと 1\nしたこと 2", host="github.com", proxy="p.example", status=403
        )
        lines = describe(problem).splitlines()
        self.assertRegex(
            lines[0],
            rf"^RakuPrint {re.escape(__version__)} / Windows 1\d\.\S+ / \d{{4}}-\d\d-\d\dT[\d:]{{8}}[+-]\d\d:\d\d$",
        )
        self.assertEqual(lines[1], "proxy_refused (host=github.com, proxy=p.example, status=403)")
        self.assertEqual(lines[2:], ["したこと 1", "したこと 2"])
        self.assertIn("offline ()", describe(UpdateProblem("offline", "")))

    def test_the_short_form_of_the_name_is_hidden_too(self):
        """%TEMP% には、8.3 形式の短い名前（TAROYA~1、taro.yamada なら TARO~1.YAM）で入っていることがある。"""
        for name in ("TAROYA~1", "TARO~1.YAM"):
            place = Path.home().with_name(name) / "AppData" / "x.part"
            text = describe(UpdateProblem("disk", f"{place} / {OSError(28, 'No space left', str(place))}"))
            with self.subTest(name=name):
                self.assertNotRegex(text, "TARO|YAM")
                self.assertEqual(text.count("%USERPROFILE%"), 2)


class KeyTestCase(UiTestCase):
    def press_key(self, dialog: QtWidgets.QDialog, key: QtCore.Qt.Key) -> None:
        """開いた画面で、すぐにキーを押す。"""
        dialog.show()
        self.process_events()
        QtTest.QTest.keyClick(dialog.focusWidget() or dialog, key)

    def assert_plain(self, dialog: QtWidgets.QDialog) -> None:
        """プロキシの名前などに細工をして、本物らしい画面やリンクを作らせない。"""
        labels = dialog.findChildren(QtWidgets.QLabel)
        self.assertGreaterEqual(len(labels), 2)
        for label in labels:
            self.assertEqual(label.textFormat(), QtCore.Qt.PlainText, label.text())


class ProblemDialogTest(KeyTestCase):
    def open(self, kind: str = "proxy_refused", **known) -> UpdateProblemDialog:
        self.dialog = UpdateProblemDialog(UpdateProblem(kind, "したことの記録", **known))
        self.dialog.show()
        return self.dialog

    def test_the_reason_names_the_place(self):
        dialog = self.open(host="github.com", proxy="p.example", status=403)
        self.assertEqual(dialog.text.text(), t("problem_proxy_refused", host="github.com", proxy="p.example"))
        self.assertIn("p.example", dialog.text.text())

    def test_the_owner_of_a_strange_certificate_is_named(self):
        """誰が間に入っているのかが分かれば、担当者は、どの機器のことか分かる。"""
        self.assertNotIn("発行元", self.open("certificate", host="github.com").text.text())
        dialog = self.open("certificate", host="github.com", issuer="Kaisha Proxy CA")
        self.assertTrue(dialog.text.text().endswith("\n\n届いた証明書の発行元: Kaisha Proxy CA"))

    def test_the_browser_is_offered_only_when_that_is_safe(self):
        for kind in KINDS:
            with self.subTest(kind=kind):
                dialog = self.open(kind)
                offered = kind in BROWSER_MAY_HELP
                self.assertEqual((dialog.manual.isVisible(), dialog.page_button.isVisible()), (offered, offered))
        browser = self.patch(QtGui.QDesktopServices, "openUrl")
        self.open("blocked_page").page_button.click()
        self.assertEqual(
            browser.call_args.args[0].toString(), "https://github.com/sukun-inu/RakuPrints/releases/latest"
        )

    def test_a_company_with_its_own_place_is_not_bypassed(self):
        """会社がまだ配っていない版を、社員が GitHub から入れてしまう。"""
        dialog = UpdateProblemDialog(UpdateProblem("offline", "?"), None, True)
        dialog.show()
        self.assertEqual((dialog.manual.isVisible(), dialog.page_button.isVisible()), (False, False))
        self.assertTrue(dialog.retry_button.isVisible())
        dialog.close()

    def test_the_details_open_and_can_be_copied(self):
        dialog = self.open()
        self.assertFalse(dialog.details.isVisible())
        dialog.details_button.click()
        self.assertTrue(dialog.details.isVisible())
        self.assertIn("したことの記録", dialog.details.toPlainText())
        # 社内の機械の名前が入っているので、はじめに断る。
        self.assertTrue(dialog.details.toPlainText().startswith(t("details_private")))
        clipboard = self.patch(QtGui.QGuiApplication, "clipboard").return_value
        dialog.copy_button.click()
        clipboard.setText.assert_called_once_with(dialog.details.toPlainText())

    def test_retry_and_close(self):
        self.open().retry_button.click()
        self.assertEqual((self.dialog.retry, self.dialog.isVisible()), (True, False))
        self.open().close_button.click()
        self.assertEqual((self.dialog.retry, self.dialog.isVisible()), (False, False))

    def test_every_explanation_fits_on_a_small_screen(self):
        """この画面は、大きさを変えられない。右端の「閉じる」が、画面の外に出てはいけない。"""
        names = {"host": "release-assets.githubusercontent.com", "proxy": "proxy01.tokyo.corp.example.co.jp:8080"}
        for language in TRANSLATIONS:
            set_language(language)
            for kind in KINDS:
                with self.subTest(language=language, kind=kind):
                    dialog = self.open(kind, status=503, issuer="Kaisha Web Proxy Root CA 2026", **names)
                    dialog.details_button.click()
                    self.process_events()
                    # 1366 x 768 の画面を、125% に拡大しているノート PC。
                    self.assertLess(dialog.width(), 1092)
                    self.assertLess(dialog.height(), 614)
                    self.discard(dialog)

    def test_a_stray_key_never_starts_anything(self):
        """別の画面で打っていた Enter が、開いたばかりのこの画面に届くことがある。"""
        browser = self.patch(QtGui.QDesktopServices, "openUrl")
        for key in (QtCore.Qt.Key_Return, QtCore.Qt.Key_Enter, QtCore.Qt.Key_Escape):
            with self.subTest(key=key):
                self.press_key(self.open("offline"), key)
                self.assertFalse(self.dialog.retry)
        self.assertFalse(self.dialog.isVisible())
        browser.assert_not_called()

    def test_text_from_outside_is_never_drawn_as_a_page(self):
        """プロキシの名前・証明書の発行元・お知らせのページの文は、間に入っている機器が決める。"""
        link = '<a href="https://evil.example">ここ</a>'
        dialog = self.open("proxy_refused", host=link, proxy=link, status=403, issuer=link)
        self.assertEqual(dialog.text.text().count(link), 3)
        self.assert_plain(dialog)
        self.dialog = UpdateProblemDialog(UpdateProblem("offline", link))
        self.assertTrue(self.dialog.details.toPlainText().endswith(link))

    def test_enter_closes_the_explanation(self):
        """読み終わった人の Enter で、難しい記録を開かない。"""
        self.press_key(self.open(), QtCore.Qt.Key_Return)
        self.assertEqual((self.dialog.isVisible(), self.dialog.retry), (False, False))


class WaitDialogTest(KeyTestCase):
    def setUp(self):
        super().setUp()
        self.dialog = UpdateWaitDialog("お待ちください")
        self.addCleanup(self.dialog.deleteLater)
        self.cancelled: list[bool] = []
        self.dialog.rejected.connect(lambda: self.cancelled.append(True))
        self.dialog.show()

    def test_the_bar_moves_once_the_size_is_known(self):
        self.assertEqual((self.dialog.bar.minimum(), self.dialog.bar.maximum()), (0, 0))
        # 2 GB を超える大きさでも、あふれない。
        self.dialog.show_progress("半分", 3 * 1024**3, 6 * 1024**3)
        self.assertEqual(self.dialog.bar.value() / self.dialog.bar.maximum(), 0.5)
        self.assertEqual(self.dialog.label.text(), "半分")

    def test_a_long_silence_is_explained_until_it_flows(self):
        """検査しながら、切れない程度に少しずつ渡してくるプロキシもある。それは、まだ流れていない。"""
        self.assertFalse(self.dialog.note.isVisible())
        self.dialog.explain_silence("検査を待っています", 1)
        self.dialog.show_progress("0.9 / 50 MB", 900_000, 50_000_000)
        wait_until(self.dialog.note.isVisible)
        self.assertEqual((self.dialog.note.text(), self.dialog.label.text()), ("検査を待っています", "0.9 / 50 MB"))
        self.dialog.show_progress("1.0 / 50 MB", 1_000_000, 50_000_000)
        self.assertFalse(self.dialog.note.isVisible())

    def test_nothing_is_explained_when_it_already_flows(self):
        self.dialog.explain_silence("検査を待っています", 1)
        self.dialog.show_progress("1.0 / 50 MB", 1_000_000, 50_000_000)
        QtTest.QTest.qWait(50)
        self.assertFalse(self.dialog.note.isVisible())

    def test_every_way_of_closing_is_a_cancel(self):
        self.dialog.cancel_button.click()
        self.assertEqual(self.cancelled, [True])
        self.dialog.show()
        self.dialog.close()
        self.assertEqual(self.cancelled, [True, True])
        self.press_key(self.dialog, QtCore.Qt.Key_Escape)
        self.assertEqual(self.cancelled, [True, True, True])

    def test_its_texts_are_plain_too(self):
        self.assert_plain(self.dialog)

    def test_a_second_enter_does_not_cancel(self):
        """「今すぐ更新」を Enter で選んだ人の、2 度押しや押しっぱなし。黙って止まり、7 日後まで聞かれもしない。"""
        self.press_key(self.dialog, QtCore.Qt.Key_Return)
        self.assertEqual((self.cancelled, self.dialog.isVisible()), ([], True))


class PromptKeysTest(KeyTestCase):
    """「更新しますか」の画面の、キーの働き（ボタンは tests/test_dialogs.py）。"""

    def ask(self, key: QtCore.Qt.Key) -> bool:
        self.answer(UpdatePromptDialog, lambda dialog: self.press_key(dialog, key))
        return UpdatePromptDialog.get_result(make_update(b"x"))

    def test_enter_updates_and_escape_waits(self):
        """Esc は「やめる」。更新が始まると、仕事の途中でアプリが終わってしまう。"""
        self.assertIs(self.ask(QtCore.Qt.Key_Return), True)
        self.assertIs(self.ask(QtCore.Qt.Key_Escape), False)


if __name__ == "__main__":
    unittest.main()
