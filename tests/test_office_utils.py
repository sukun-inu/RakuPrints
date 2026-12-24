"""使い終わった Excel と Word の終わらせ方（app/backend/office_utils.py）。Office は偽物（tests/fake_office.py）。

渡し方（確認の窓を戻したか、手を放しても残るか）は、tearDown が毎回確かめる。
"""

import itertools
import unittest
from types import SimpleNamespace

from app.backend import office_utils
from app.backend.office_utils import quit_office
from tests.fake_office import Document, OfficeTestCase, Refused, SeparateApp, Sheet, Workbook


class QuitOfficeTest(OfficeTestCase):
    KINDS = {"Excel": lambda: Workbook(Sheet("売上")), "Word": Document}

    def setUp(self) -> None:
        super().setUp()
        self.office.CoInitialize()
        self.waited = 0.0
        self.patch(office_utils, "time", SimpleNamespace(monotonic=lambda: self.waited, sleep=self.wait))

    def wait(self, seconds: float) -> None:
        self.assertGreater(seconds, 0, "休まずに聞き続けると、CPU を使い切る")
        self.waited += seconds
        self.assertLess(self.waited, 100, "いつまでも待っている")

    def tearDown(self) -> None:
        self.office.CoUninitialize()
        super().tearDown()

    def used(self, name: str, opened_by_the_user: str = "") -> SeparateApp:
        """窓を出さずに起こして、書類を 1 つ開いて閉じたところ。その間に、利用者が何かを開いたかもしれない。"""
        path = f"C:/{name}/{len(self.office.apps)}"
        self.office.files[path] = self.KINDS[name]()
        if opened_by_the_user:
            self.office.opened_by_the_user[path] = opened_by_the_user
        app = self.office.DispatchEx(f"{name}.Application")
        app.Visible = app.DisplayAlerts = False
        documents = app.Workbooks if name == "Excel" else app.Documents
        documents.Open(path, ReadOnly=True).Close(False)
        return app

    def test_what_only_this_app_uses_is_ended(self):
        """残すと、見えない Excel が印刷した数だけ溜まり、書類が「使用中」のままになる。"""
        for name in self.KINDS:
            with self.subTest(name=name):
                app = self.used(name)
                self.assertTrue(quit_office(app))
                self.assertFalse(app.running)

    def test_what_the_user_opened_meanwhile_stays_open(self):
        """終わらせると、打ちかけの書類が、保存するかも聞かれずに消える。メールで届いた書類は、保護ビューで開く。"""
        for name in self.KINDS:
            for opened in ("書類", "保護ビュー"):
                with self.subTest(name=name, opened=opened):
                    app = self.used(name, opened)
                    self.assertFalse(quit_office(app))
                    self.assertTrue(app.running)
                    self.assertEqual(self.waited, 0, "断られていないのに、待たない")

    def test_a_window_without_a_document_does_not_keep_it_alive(self):
        """書類のマクロが窓を出しただけで残すと、印刷した数だけ、空の Excel が画面に並ぶ。"""
        for name in self.KINDS:
            with self.subTest(name=name):
                app = self.used(name)
                app.Visible = True
                self.assertTrue(quit_office(app))
                self.assertFalse(app.running)

    def test_a_book_that_a_macro_left_open_does_not_keep_it_alive(self):
        """開くと「単価マスタ.xlsx」も開くブックがある。窓の出ていないものまで残すと、印刷のたびに、それが画面に出てくる。"""
        app = self.used("Excel", "書類")
        app.Visible = False
        app.guests.clear()
        app.count = lambda: 1
        self.assertTrue(quit_office(app))
        self.assertFalse(app.running)

    def test_an_excel_that_is_being_typed_into_is_asked_until_it_answers(self):
        """セルに打っている途中の Excel は、何を頼んでも断る。1 度で諦めると、確認の窓を止めたままなので、利用者があとで
        × を押したときに、保存するかを聞かれずに消える。打ち始めるのは、どの頼みの前かもしれない。
        """
        for code in (-2147418111, -2147417846, -2146777998):
            for answered in range(5):
                with self.subTest(code=code, answered=answered):
                    app, self.waited = self.used("Excel", "書類"), 0.0
                    app.refusal, app.answers = Refused(code), iter([True] * answered + [False] * 3)
                    self.assertFalse(quit_office(app))
                    self.assertTrue(app.running)
                    self.assertIsNone(next(app.answers, None), "断られたまま、終わりにした")
                    self.assertLess(self.waited, 1, "次のセルへ移る短い間を、のがす")

    def test_a_refusal_may_look_like_a_missing_name(self):
        """名前を引く段で断られると、pywin32 は、番号ではなく「そんな名前は無い」と言う。"""
        app = self.used("Excel", "書類")
        app.refusal, app.answers = AttributeError("Excel.Application.Workbooks"), iter([True, False, False])
        self.assertFalse(quit_office(app))
        self.assertTrue(app.running)

    def test_an_excel_that_never_answers_is_let_go_after_a_while(self):
        """打ちかけのまま、席を立たれた。待ち続けると、残りが印刷されない。

        終わるように言って、もし通ると、打ちかけの書類ごと消える。「自分だけのもの」と答えると、プレビューが強制終了する。
        """
        app = self.used("Excel", "書類")
        app.answers = itertools.repeat(False)
        self.assertFalse(quit_office(app))
        self.assertAlmostEqual(self.waited, 30, delta=1)
        self.assertNotIn("Refused Quit", self.office.log)
        self.office.apps.clear()  # 確認の窓は止まったまま。これより先は、手が無い

    def test_an_office_that_is_gone_is_not_waited_for(self):
        """壊れた書類で Word ごと落ちるたびに 30 秒待つと、100 件の一括印刷が、いつまでも終わらない。"""
        app = self.used("Word")
        app.crash()
        self.assertFalse(quit_office(app))
        self.assertEqual(self.waited, 0)


if __name__ == "__main__":
    unittest.main()
