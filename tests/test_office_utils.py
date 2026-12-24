"""使い終わった Excel と Word の終わらせ方（app/backend/office_utils.py）。Office は偽物（tests/fake_office.py）。

渡し方（確認の窓を戻したか、手を放しても残るか）は、tearDown が毎回確かめる。
"""

import unittest

from app.backend.office_utils import quit_office
from tests.fake_office import ComError, Document, FakeApp, OfficeTestCase, Sheet, Workbook


class QuitOfficeTest(OfficeTestCase):
    KINDS = {"Excel": lambda: Workbook(Sheet("売上")), "Word": Document}

    def setUp(self) -> None:
        super().setUp()
        self.office.CoInitialize()

    def tearDown(self) -> None:
        self.office.CoUninitialize()
        super().tearDown()

    def used(self, name: str, opened_by_the_user: str = "") -> FakeApp:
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

    def test_an_excel_that_does_not_answer_is_not_said_to_be_ours(self):
        """字を打っている途中の Excel は、何を聞いても断る。「自分だけのもの」と答えると、プレビューが強制終了する。"""

        class Typing:
            def __getattr__(self, name):
                raise ComError("呼び出し先が呼び出しを拒否しました。")

        self.assertFalse(quit_office(Typing()))


if __name__ == "__main__":
    unittest.main()
