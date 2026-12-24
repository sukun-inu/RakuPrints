"""会社のプロキシのパスワード（app/net/proxy_login.py）。

Windows の画面は出さない（出すところだけを偽物にする）。渡すものを詰めるのと、受け取ったものを読むのは、本物の Windows。
"""

import ctypes
import unittest
from unittest import mock

import pywintypes

from app.net import proxy_login
from app.net.proxy_login import Login
from tests.company_client import FakeVault

PROXY = "proxy.example"
TARO = Login("KAISHA\\太郎", "ひみつ p@ss")
NTLM = "NTLM"
CANCELLED = 1223


class ProxyLoginTestCase(unittest.TestCase):
    def setUp(self):
        self.vault = FakeVault()
        for name in ("CredRead", "CredWrite", "CredDelete"):
            self.patch(proxy_login.win32cred, name, getattr(self.vault, name))
        self.patch(proxy_login, "_refused", set())
        self.restart()

    def patch(self, target, name, value):
        patcher = mock.patch.object(target, name, value)
        patcher.start()
        self.addCleanup(patcher.stop)

    def restart(self) -> None:
        """アプリを閉じて、開き直す。"""
        self.patch(proxy_login, "_typed", {})
        self.patch(proxy_login, "_accepted", {})

    def log_in(self, save: bool, asked: str = NTLM) -> None:
        """入力してもらい、プロキシが通したところまで。"""
        proxy_login.remember(PROXY, TARO, save)
        proxy_login.accept(PROXY, asked, TARO)


class RememberTest(ProxyLoginTestCase):
    def test_a_login_is_kept_only_when_that_was_chosen(self):
        for save in (False, True):
            with self.subTest(save=save):
                self.log_in(save)
                self.assertEqual(proxy_login.find(PROXY, NTLM), TARO)
                self.restart()
                self.assertEqual(proxy_login.find(PROXY, NTLM), TARO if save else None)

    def test_what_reads_a_saved_login_is_part_of_the_exe(self):
        """win32cred が中から読み込む部品。import と書いていないと、固めた exe にだけ入らない。"""
        self.assertIn("win32timezone", vars(proxy_login))

    def test_what_nobody_accepted_yet_is_not_saved(self):
        """打ち間違いを残さない。通るまでは「入力してもらったもの」で、通ったら「覚えたもの」になる。"""
        proxy_login.remember(PROXY, TARO, True)
        self.assertEqual((proxy_login.typed(PROXY), proxy_login.find(PROXY, NTLM)), (TARO, None))
        self.assertEqual(self.vault.saved, {})
        proxy_login.accept(PROXY, NTLM, TARO)
        self.assertEqual((proxy_login.typed(PROXY), proxy_login.find(PROXY, NTLM)), (None, TARO))

    def test_the_login_is_for_one_proxy_that_asks_in_one_way(self):
        """名前だけなら、出先の偽物も名乗れる。"""
        long_sign = "Basic " + "会社" * 300
        for asked in (NTLM, "Basic Kaisha", long_sign):
            for restarted in (False, True):
                with self.subTest(asked=asked, restarted=restarted):
                    self.log_in(True, asked)
                    if restarted:
                        self.restart()
                    self.assertEqual(proxy_login.find(PROXY, asked), TARO)
                    self.assertIsNone(proxy_login.find("other.example", asked))
                    for other in {NTLM, "Basic Kaisha", "Basic Free Wi-Fi", "Basic"} - {asked}:
                        self.assertIsNone(proxy_login.find(PROXY, other), other)

    def test_the_owner_can_find_it_in_the_control_panel(self):
        """見出しに、何のためのものかが書いてあること。"""
        self.log_in(True)
        self.assertEqual(list(self.vault.saved), ["RakuPrint:proxy:proxy.example"])
        saved = self.vault.saved["RakuPrint:proxy:proxy.example"]
        self.assertEqual((saved["UserName"], saved["Persist"], saved["Comment"]), (TARO.user, 2, NTLM))

    def test_a_company_that_forbids_saving_does_not_stop_the_update(self):
        denied = mock.Mock(side_effect=pywintypes.error(1312, "CredWrite", "No such logon session"))
        self.patch(proxy_login.win32cred, "CredWrite", denied)
        self.log_in(True)
        self.assertEqual(proxy_login.find(PROXY, NTLM), TARO)

    def test_a_refused_login_disappears_everywhere(self):
        self.log_in(True)
        proxy_login.refuse(PROXY, NTLM, TARO)
        self.assertTrue(proxy_login.was_refused(PROXY, NTLM, TARO))
        for _ in range(2):
            self.assertIsNone(proxy_login.find(PROXY, NTLM))
            self.restart()
        proxy_login.remember(PROXY, TARO, True)
        proxy_login.refuse(PROXY, NTLM, TARO)
        self.assertIsNone(proxy_login.typed(PROXY))

    def test_a_refusal_of_one_login_keeps_the_others(self):
        """環境変数のものが断られても、保存してある、別のものは消さない。"""
        for save, restarted in ((False, False), (True, False), (True, True)):
            with self.subTest(save=save, restarted=restarted):
                self.log_in(save)
                if restarted:
                    self.restart()
                proxy_login.refuse(PROXY, NTLM, Login("taro", "furui"))
                self.assertEqual(proxy_login.find(PROXY, NTLM), TARO)
        # 入れてもらったばかりで、まだ試していないものも。
        new = Login("taro", "atarashii")
        proxy_login.remember(PROXY, new, False)
        proxy_login.refuse(PROXY, NTLM, TARO)
        self.assertEqual(proxy_login.typed(PROXY), new)

    def test_the_login_of_another_proxy_is_not_touched(self):
        """2 つの会社に出入りする人。片方でパスワードを変えても、もう片方のものは残る。"""
        for proxy in (PROXY, "other.example"):
            proxy_login.remember(proxy, TARO, True)
            proxy_login.accept(proxy, NTLM, TARO)
        proxy_login.refuse(PROXY, NTLM, TARO)
        for restarted in (False, True):
            with self.subTest(restarted=restarted):
                if restarted:
                    self.restart()
                self.assertIsNone(proxy_login.find(PROXY, NTLM))
                self.assertEqual(proxy_login.find("other.example", NTLM), TARO)
        self.assertFalse(proxy_login.was_refused("other.example", NTLM, TARO))

    def test_what_was_typed_last_wins_over_what_was_saved_before(self):
        """今日だけ、別の人のものを入れた。次の通信で、保存してある前のものに戻って、断られないように。"""
        self.log_in(True)
        self.restart()
        guest = Login("guest", "kyou dake")
        proxy_login.remember(PROXY, guest, False)
        proxy_login.accept(PROXY, NTLM, guest)
        self.assertEqual(proxy_login.find(PROXY, NTLM), guest)
        self.restart()
        self.assertEqual(proxy_login.find(PROXY, NTLM), TARO)

    def test_an_entry_somebody_emptied_is_not_a_login(self):
        """コントロール パネルでは、利用者が中身を書き換えられる。"""
        self.log_in(True)
        self.restart()
        [entry] = self.vault.saved.values()
        entry |= {"UserName": None, "CredentialBlob": None, "Comment": None}
        self.assertIsNone(proxy_login.find(PROXY, NTLM))

    def test_a_login_that_works_again_is_no_longer_refused(self):
        """会社のほうで、止めてあったアカウントを戻してもらったとき。"""
        proxy_login.refuse(PROXY, NTLM, TARO)
        self.log_in(False)
        self.assertFalse(proxy_login.was_refused(PROXY, NTLM, TARO))

    def test_the_password_does_not_get_into_logs(self):
        self.assertNotIn("ひみつ", f"{TARO} {TARO!r} {[TARO]}")


class DomainTest(ProxyLoginTestCase):
    def test_only_a_company_domain_counts(self):
        """1 は「入っていない」、2 はワークグループ、3 が会社のドメイン。"""
        for status, expected in ((0, False), (1, False), (2, False), (3, True)):
            with self.subTest(status=status):
                self.patch(proxy_login.win32net, "NetGetJoinInformation", lambda: ("KAISHA", status))
                self.assertEqual(proxy_login.in_a_domain(), expected)
        broken = mock.Mock(side_effect=pywintypes.error(1722, "NetGetJoinInformation", "The RPC server is unavailable"))
        self.patch(proxy_login.win32net, "NetGetJoinInformation", broken)
        self.assertFalse(proxy_login.in_a_domain())


class AskTest(ProxyLoginTestCase):
    """「Windows セキュリティ」の画面。"""

    def setUp(self):
        super().setUp()
        self.answer: Login | None = TARO
        self.save = True
        self.error = CANCELLED
        self.shown: dict = {}
        self.returned: list[bytes] = []
        self.patch(proxy_login, "_prompt", self.prompt)
        free = proxy_login._free

        def spy(address):
            self.returned.append(ctypes.string_at(address, self.size))
            free(address)

        self.patch(proxy_login, "_free", spy)

    def prompt(self, info, error, _package, before, before_size, address, size, save, flags) -> int:
        known = proxy_login._unpacked(ctypes.addressof(before), before_size) if before else None
        self.shown = {"caption": info.caption, "message": info.message, "parent": info.parent, "error": error}
        self.shown |= {"known": known, "flags": flags}
        if self.answer is None:
            return self.error
        length = ctypes.wintypes.DWORD()
        proxy_login._pack(4, self.answer.user, self.answer.password, None, length)
        allocate = ctypes.windll.ole32.CoTaskMemAlloc
        allocate.restype = ctypes.c_void_p
        address.value = allocate(length.value)
        proxy_login._pack(4, self.answer.user, self.answer.password, address.value, length)
        size.value, save.value = length.value, self.save
        self.size = length.value
        return 0

    def test_what_was_typed_comes_back(self):
        for save in (True, False):
            with self.subTest(save=save):
                self.save = save
                self.assertEqual(proxy_login.ask("見出し", "説明", None, 1234), (TARO, save))
        # 1 = 会社のアカウントとは限らない入力欄、2 = 「記憶する」。
        expected = {"caption": "見出し", "message": "説明", "parent": 1234, "error": 0, "known": None, "flags": 3}
        self.assertEqual(self.shown, expected)

    def test_the_password_is_wiped_from_the_memory(self):
        """落ちたときの記録（メモリーの写し）が、開発元に送られることがある。"""
        copies, unpack = [], proxy_login._unpack

        def spy(*arguments):
            copies.append(arguments[7])
            return unpack(*arguments)

        self.patch(proxy_login, "_unpack", spy)
        proxy_login.ask("見出し", "説明", None, 0)
        # Windows から受け取ったものと、読むために写したもの。
        self.assertEqual(self.returned, [bytes(self.size)])
        self.assertEqual([bytes(copy) for copy in copies], [bytes(ctypes.sizeof(copies[0]))])

    def test_what_cannot_be_read_is_wiped_too(self):
        self.patch(proxy_login, "_unpack", lambda *_arguments: 0)
        with self.assertRaises(OSError):
            proxy_login.ask("見出し", "説明", None, 0)
        self.assertEqual(self.returned, [bytes(self.size)])

    def test_the_longest_names_and_passwords_are_accepted(self):
        """長いパスフレーズを決まりにしている会社がある。256 文字までは、Windows の画面に入れられる。"""
        self.answer = Login("KAISHA\\" + "た" * 100, "長" * 256)
        self.assertEqual(proxy_login.ask("見出し", "説明", None, 0), (self.answer, True))

    def test_spaces_around_a_name_are_not_a_part_of_it(self):
        """メールから貼り付けると、前後に空白が付いてくる。パスワードのほうは、空白も文字。"""
        self.answer = Login(" taro ", " himitsu ")
        self.assertEqual(proxy_login.ask("見出し", "説明", None, 0), (Login("taro", " himitsu "), True))

    def test_after_a_refusal_only_the_password_has_to_be_typed_again(self):
        """Windows は、「ユーザー名またはパスワードが正しくありません」と添えて、名前を入れておいてくれる。"""
        proxy_login.ask("見出し", "説明", Login("taro", "古い"), 0)
        self.assertEqual((self.shown["error"], self.shown["known"]), (1326, Login("taro", "")))

    def test_a_name_that_cannot_be_shown_again_is_an_error_and_not_a_crash(self):
        self.patch(proxy_login, "_pack", lambda *_arguments: 0)
        self.shown = None
        with self.assertRaises(OSError):
            proxy_login.ask("見出し", "説明", TARO, 0)
        # 名前の欄に、でたらめな文字の入った画面を出さない。
        self.assertIsNone(self.shown)

    def test_closing_the_window_is_a_no(self):
        self.answer = None
        self.assertIsNone(proxy_login.ask("見出し", "説明", None, 0))

    def test_a_window_that_cannot_be_shown_is_an_error(self):
        self.answer, self.error = None, 31
        with self.assertRaises(OSError):
            proxy_login.ask("見出し", "説明", None, 0)


if __name__ == "__main__":
    unittest.main()
