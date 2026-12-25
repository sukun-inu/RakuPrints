"""設定とプリンターのルールの保存・読み込み（app/app_context.py）。"""

import dataclasses
import json
import os
import sys
import unittest
from pathlib import Path
from unittest import mock

from app import app_context
from app.app_context import DEFAULT_RULES, AppContext, UserSettings
from app.model.print_job import DuplexMode
from tests.support import AppTestCase

# AppTestCase が差し替える前の、本物の「置き場の決め方」。
REAL_DATA_DIR = app_context._get_app_data_dir

# v0.3.3 が書いた user_settings.json。名前も値の書き方も、配ったアプリが残したものなので、変えてはいけない。
SAVED_BY_V0_3_3 = """{
  "use_default_printer": false,
  "selected_printer": "\\u5e33\\u7968\\u30d7\\u30ea\\u30f3\\u30bf\\u30fc",
  "copies": 3,
  "duplex": "\\u9577\\u8fba\\u3068\\u3058",
  "theme_mode": "dark",
  "paper_size": "A4",
  "excel_orientation_mode": "ask",
  "pdf_scale_mode": "none",
  "pdf_scale_percent": 95,
  "pdf_auto_rotate": false,
  "pdf_center": false,
  "pdf_warn_if_clip": false,
  "pdf_printer_scale": {"\\u4f1d\\u7968": 90},
  "language_mode": "en",
  "update_check_enabled": false,
  "auto_update_enabled": true,
  "update_snooze_until": "2026-01-02T03:04:05Z",
  "last_update_check": "2026-01-01T03:04:05Z",
  "file_list_column_widths": [40, 200],
  "preview_visible": true,
  "preview_zoom_mode": "custom",
  "preview_zoom_percent": 150
}"""

# v0.3.3 より後に増えた項目。v0.3.3 は、知らない項目を読み飛ばす。
ADDED_LATER = {"newest_update_seen", "installing_update"}

ALL_CHANGED = UserSettings(
    use_default_printer=False,
    selected_printer="帳票プリンター",
    copies=3,
    duplex=DuplexMode.LONG_EDGE,
    theme_mode="dark",
    paper_size="A4",
    excel_orientation_mode="ask",
    pdf_scale_mode="none",
    pdf_scale_percent=95,
    pdf_auto_rotate=False,
    pdf_center=False,
    pdf_warn_if_clip=False,
    pdf_printer_scale={"伝票": 90},
    language_mode="en",
    update_check_enabled=False,
    auto_update_enabled=True,
    update_snooze_until="2026-01-02T03:04:05Z",
    last_update_check="2026-01-01T03:04:05Z",
    newest_update_seen="0.4.0",
    installing_update="0.4.0",
    file_list_column_widths=[40, 200],
    preview_visible=True,
    preview_zoom_mode="custom",
    preview_zoom_percent=150,
)


class SettingsFileTest(AppTestCase):
    def test_the_first_launch_starts_with_safe_defaults(self):
        """入れた直後に、いつものプリンターへ 1 部・片面で出ること。違うと、最初の 1 回で紙を無駄にする。"""
        settings = AppContext().settings
        self.assertEqual((settings.use_default_printer, settings.selected_printer), (True, ""))
        self.assertEqual((settings.copies, settings.duplex, settings.paper_size), (1, DuplexMode.OFF, ""))
        self.assertEqual((settings.pdf_scale_mode, settings.pdf_scale_percent), ("auto", 100))
        self.assertTrue(settings.pdf_auto_rotate and settings.pdf_center and settings.pdf_warn_if_clip)
        self.assertEqual((settings.language_mode, settings.theme_mode), ("system", "system"))
        self.assertTrue(settings.update_check_enabled)
        self.assertFalse(settings.auto_update_enabled)

    def test_every_setting_survives_a_restart(self):
        """1 つでも保存の書き忘れがあると、その設定だけ、起動のたびに黙って元に戻る。"""
        defaults = UserSettings()
        for field in dataclasses.fields(UserSettings):
            # 項目を足したのに、この表に足し忘れると、ここで気づく。
            self.assertNotEqual(getattr(ALL_CHANGED, field.name), getattr(defaults, field.name), field.name)
        self.context.settings = dataclasses.replace(ALL_CHANGED)
        self.context.save_settings()
        self.assertEqual(AppContext().settings, ALL_CHANGED)

    def test_the_file_written_by_a_released_version_is_still_read(self):
        """アプリを更新したら、プリンターも部数も両面も消えて最初からやり直し、になってはいけない。"""
        self.context.settings_path.write_text(SAVED_BY_V0_3_3, encoding="utf-8")
        defaults = {name: getattr(UserSettings(), name) for name in ADDED_LATER}
        self.assertEqual(AppContext().settings, dataclasses.replace(ALL_CHANGED, **defaults))

    def test_the_file_is_written_in_the_shape_a_released_version_reads(self):
        """新しい版で困って前の版に戻す人もいる。戻した先でも、そのまま読める形で書く。"""
        self.context.settings = dataclasses.replace(ALL_CHANGED)
        self.context.save_settings()
        written = json.loads(self.context.settings_path.read_text(encoding="utf-8"))
        old = json.loads(SAVED_BY_V0_3_3)
        self.assertEqual({name: value for name, value in written.items() if name in old}, old)
        self.assertEqual(set(written) - set(old), ADDED_LATER)

    def test_missing_items_take_their_defaults_and_the_rest_is_kept(self):
        """古い版の設定には、あとから増えた項目が無い。無い項目のせいで、ある項目まで捨てない。"""
        self.context.settings_path.write_text('{"selected_printer": "伝票", "copies": 2}', encoding="utf-8")
        self.assertEqual(AppContext().settings, UserSettings(selected_printer="伝票", copies=2))

    def test_a_broken_file_does_not_stop_the_app_from_starting(self):
        """書いている途中で電源が落ちると、空や途中までのファイルが残る。それでも起動できること。"""
        for text in ("", '{"copies": 3, "sele', "[1, 2]", '"文字だけ"', "null"):
            with self.subTest(text=text):
                self.context.settings_path.write_text(text, encoding="utf-8")
                self.assertEqual(AppContext().settings, UserSettings())

    def test_a_file_that_is_not_utf8_does_not_stop_the_app_from_starting(self):
        """メモ帳などで Shift_JIS に保存し直されたファイルでも、起動だけはできること。"""
        self.context.settings_path.write_bytes('{"selected_printer": "帳票"}'.encode("cp932"))
        self.assertEqual(AppContext().settings, UserSettings())

    def test_a_save_that_fails_halfway_keeps_the_previous_file(self):
        """空き容量が無い・書く途中で止められた、のときに 0 バイトで残ると、次の起動で設定が全部消えている。"""
        self.context.update_setting(selected_printer="伝票", copies=3)
        self.context.update_rule(".pdf", "伝票")
        real_open = open

        def full_disk(file, mode="r", *args, **kwargs):
            handle = real_open(file, mode, *args, **kwargs)
            if "w" in mode:  # 開いた時点で、中身はもう空になっている
                handle.close()
                raise OSError(28, "No space left on device")
            return handle

        with mock.patch("builtins.open", full_disk):
            self.context.update_setting(copies=4)
            self.context.update_rule(".xlsx", "帳票")
        reopened = AppContext()
        self.assertEqual((reopened.settings.selected_printer, reopened.settings.copies), ("伝票", 3))
        self.assertEqual(reopened.rules[".pdf"], {"printer": "伝票"})


class SettingsValueTest(unittest.TestCase):
    """ファイルの中の、おかしな値の読み方。"""

    def read(self, **data) -> UserSettings:
        return UserSettings.from_dict(data)

    def test_an_item_on_its_own_leaves_all_the_others_at_their_defaults(self):
        """古い版の設定には無い項目がある。無いだけで 2 部になったり、PDF が回らなくなったりしてはいけない。"""
        self.assertEqual(self.read(), UserSettings())
        for name, value in json.loads(SAVED_BY_V0_3_3).items():
            with self.subTest(name=name):
                expected = UserSettings(**{name: getattr(ALL_CHANGED, name)})
                self.assertEqual(self.read(**{name: value}), expected)

    def test_the_number_of_copies_is_never_below_one(self):
        """0 部やマイナスのまま印刷に渡ると、何も出ないのに「完了」になる。"""
        for value, expected in ((0, 1), (-3, 1), ("たくさん", 1), (None, 1), ([], 1), ("4", 4), (1, 1), (12, 12)):
            with self.subTest(value=value):
                self.assertEqual(self.read(copies=value).copies, expected)

    def test_duplex_names_from_older_versions_are_understood(self):
        """初期の版は英語の名前で保存していた。読めないと、両面にしていた会社の書類が全部片面で出る。"""
        for value, expected in (
            ("Off", DuplexMode.OFF),
            ("Long Edge", DuplexMode.LONG_EDGE),
            ("Short Edge", DuplexMode.SHORT_EDGE),
            ("長辺とじ", DuplexMode.LONG_EDGE),
            ("短辺とじ", DuplexMode.SHORT_EDGE),
            ("知らない値", DuplexMode.OFF),
        ):
            with self.subTest(value=value):
                self.assertEqual(self.read(duplex=value).duplex, expected)

    def test_a_scale_that_makes_no_sense_becomes_100_percent(self):
        """0% のまま渡ると、紙に何も載らない。"""
        for value, expected in ((0, 100), (-5, 100), ("大きめ", 100), (None, 100), ("80", 80), (1, 1)):
            with self.subTest(value=value):
                self.assertEqual(self.read(pdf_scale_percent=value).pdf_scale_percent, expected)

    def test_only_usable_scales_per_printer_are_kept(self):
        """1 台ぶんの値が壊れていても、ほかのプリンターの合わせ込みは残す（伝票の位置合わせは手間がかかる）。"""
        saved = {"下限": 10, "上限": 200, "小さすぎ": 9, "大きすぎ": 201, "文字": "abc", "空": None, "数字の文字": "93"}
        self.assertEqual(
            self.read(pdf_printer_scale=saved).pdf_printer_scale, {"下限": 10, "上限": 200, "数字の文字": 93}
        )
        self.assertEqual(self.read(pdf_printer_scale=[90]).pdf_printer_scale, {})
        self.assertEqual(self.read(pdf_printer_scale={5: 90, "伝票": 93}).pdf_printer_scale, {"伝票": 93})

    def test_column_widths_that_cannot_be_used_are_dropped(self):
        """幅 0 の列が残ると、その列が見えなくなって、広げることもできない。"""
        self.assertEqual(
            self.read(file_list_column_widths=[40, 0, -1, "x", None, "120", 1]).file_list_column_widths, [40, 120, 1]
        )
        self.assertEqual(self.read(file_list_column_widths="40").file_list_column_widths, [])

    def test_the_preview_zoom_stays_within_what_the_screen_can_show(self):
        """極端な倍率のままだと、プレビューが真っ白になるか、メモリーを使い切る。"""
        for value, expected in ((24, 25), (25, 25), (400, 400), (401, 400), ("x", 100), (None, 100), (150, 150)):
            with self.subTest(value=value):
                self.assertEqual(self.read(preview_zoom_percent=value).preview_zoom_percent, expected)
        for value, expected in (("fit", "fit"), ("CUSTOM", "custom"), ("変な値", "fit")):
            with self.subTest(value=value):
                self.assertEqual(self.read(preview_zoom_mode=value).preview_zoom_mode, expected)

    def test_an_unknown_language_becomes_japanese_and_system_stays_system(self):
        """「OS に合わせる」が具体的な言語に化けて保存されると、Windows の言語を変えてもついてこない。"""
        for value, expected in (("system", "system"), ("ko", "ko"), ("zh", "zh"), ("en", "en"), ("fr", "ja")):
            with self.subTest(value=value):
                self.assertEqual(self.read(language_mode=value).language_mode, expected)


class UpdateSettingTest(AppTestCase):
    def setUp(self):
        super().setUp()
        self.changed: list[str] = []
        self.context.settings_changed.connect(lambda: self.changed.append("settings"))
        self.context.rules_changed.connect(lambda: self.changed.append("rules"))

    def test_a_changed_setting_is_saved_and_announced_at_once(self):
        """画面で変えたらすぐ保存する。閉じるときにまとめて、だと、強制終了で消える。"""
        self.context.update_setting(selected_printer="伝票", copies=2)
        self.assertEqual(self.changed, ["settings"])
        reopened = AppContext().settings
        self.assertEqual((reopened.selected_printer, reopened.copies), ("伝票", 2))

    def test_an_unknown_setting_is_ignored(self):
        """知らない名前を足してしまうと、次に読めない設定ファイルになる。"""
        self.context.update_setting(no_such_setting=1, copies=2)
        self.assertFalse(hasattr(self.context.settings, "no_such_setting"))
        self.assertEqual(AppContext().settings.copies, 2)

    def test_a_folder_that_cannot_be_written_does_not_crash_the_app(self):
        """書き込み禁止の PC でも、いま開いている画面では、変えた設定で印刷を続けられること。"""
        self.context.settings_path.unlink(missing_ok=True)
        self.context.settings_path.mkdir()
        self.context.rules_path.unlink()
        self.context.rules_path.mkdir()
        self.context.update_setting(copies=4)
        self.context.update_rule(".pdf", "伝票")
        self.assertEqual(self.context.settings.copies, 4)
        self.assertEqual(self.context.rules[".pdf"], {"printer": "伝票"})
        # 読む側も、開けないファイル（ここではフォルダー）で止まらない。
        reopened = AppContext()
        self.assertEqual(reopened.settings, UserSettings())
        self.assertEqual(reopened.rules, DEFAULT_RULES)

    def test_a_change_that_cannot_be_saved_still_reaches_the_screen_and_the_log(self):
        """足したルールが表に出ず、消したルールは残って見える。次の起動では元どおりで、理由はどこにも無い。"""
        self.context.rules_path.unlink()
        self.context.rules_path.mkdir()
        self.context.settings_path.mkdir()
        with mock.patch("time.sleep"), self.assertLogs("app.app_context", "ERROR") as logged:
            self.context.update_setting(copies=4)
            self.context.update_rule(".ods", "伝票")
            self.context.remove_rule(".doc")
        self.assertEqual(self.changed, ["settings", "rules", "rules"])
        self.assertIn("user_settings.json", logged.output[0])
        self.assertIn("rules.json", logged.output[1])


class TwoWindowsTest(AppTestCase):
    """窓は 2 つ開ける。前から開いたままの窓は、あとの窓で決めたことを知らない。"""

    def test_a_window_left_open_does_not_bring_the_old_settings_back(self):
        """更新を確認した日時は、だれも触らなくても、毎日保存される。翌朝、前のプリンターから、前の部数で出る。"""
        self.context.update_setting(selected_printer="前の複合機", copies=1)
        AppContext().update_setting(selected_printer="新しい複合機", copies=3)
        self.context.update_setting(last_update_check="2026-12-25T00:00:00Z")
        settings = AppContext().settings
        self.assertEqual((settings.selected_printer, settings.copies), ("新しい複合機", 3))
        self.assertEqual(settings.last_update_check, "2026-12-25T00:00:00Z")

    def test_the_printer_and_the_choice_to_use_it_stay_together(self):
        """片方だけが重なると、だれも選んでいない組になって、選んだものと違うプリンターに出る。"""
        for change in ({"selected_printer": "カラー機"}, {"use_default_printer": False}):
            with self.subTest(change=change):
                before = {"use_default_printer": "use_default_printer" in change, "selected_printer": "前の複合機"}
                self.context.update_setting(**before)
                AppContext().update_setting(use_default_printer=True, selected_printer="伝票", copies=3)
                self.context.update_setting(**change)
                saved = AppContext().settings
                wanted = self.context.settings
                self.assertEqual(
                    (saved.use_default_printer, saved.selected_printer, saved.copies),
                    (False, wanted.selected_printer, 3),
                )

    def test_a_change_that_could_not_be_saved_goes_with_the_next_one(self):
        """ウイルス対策がつかんでいて書けなかった変更を忘れると、次に開いたとき、それだけが元に戻っている。"""
        self.context.update_setting(copies=1, theme_mode="light")
        full = mock.patch.object(app_context, "_replace_file", side_effect=PermissionError("使用中です"))
        with full, self.assertLogs("app.app_context", "ERROR"):
            self.context.update_setting(copies=4)
        self.context.update_setting(theme_mode="dark")
        settings = AppContext().settings
        self.assertEqual((settings.copies, settings.theme_mode), (4, "dark"))

    def test_a_change_inside_a_setting_is_seen_as_a_change(self):
        """プリンターごとの倍率は、1 つの項目の中に並んでいる。中だけが変わっても、保存から漏れない。"""
        self.context.update_setting(pdf_printer_scale={"伝票": 90}, file_list_column_widths=[40])
        self.context.settings.pdf_printer_scale["帳票"] = 80
        self.context.settings.file_list_column_widths.append(200)
        self.context.save_settings()
        settings = AppContext().settings
        self.assertEqual(settings.pdf_printer_scale, {"伝票": 90, "帳票": 80})
        self.assertEqual(settings.file_list_column_widths, [40, 200])


class RulesFileTest(AppTestCase):
    def test_the_first_launch_has_a_row_for_every_supported_kind(self):
        """行が無い種類は、利用者がプリンターを割り当てる場所が画面に出ない。"""
        expected = {".pdf", ".doc", ".docx", ".xls", ".xlsx", ".xlsm", ".ppt", ".pptx"}
        self.assertEqual(set(self.context.rules), expected)
        self.assertEqual({rule["printer"] for rule in self.context.rules.values()}, {""})
        self.assertEqual(json.loads(self.context.rules_path.read_text(encoding="utf-8")), self.context.rules)

    def test_a_rule_survives_a_restart(self):
        """伝票用のプリンターの割り当てが、翌朝には消えている、ということが無いように。"""
        announced = []
        self.context.rules_changed.connect(lambda: announced.append(True))
        self.context.update_rule(".PDF", "伝票プリンター")
        self.assertEqual(len(announced), 1)
        for rules in (self.context.rules, AppContext().rules):
            self.assertEqual(rules[".pdf"], {"printer": "伝票プリンター"})
            # 大文字のまま残ると、画面に .PDF と .pdf の 2 行が出て、効くのは片方だけになる。
            self.assertNotIn(".PDF", rules)
            self.assertEqual(rules[".xlsx"], {"printer": ""})

    def test_a_removed_rule_stays_removed_after_a_restart(self):
        """消したはずのルールが戻ると、別のプリンターに出る。"""
        announced = []
        self.context.update_rule(".xlsx", "帳票")
        self.context.rules_changed.connect(lambda: announced.append(True))
        self.context.remove_rule(".XLSX")
        self.assertEqual(len(announced), 1)
        self.assertNotIn(".xlsx", AppContext().rules)
        self.assertIn(".pdf", AppContext().rules)

    def test_removing_a_rule_that_does_not_exist_changes_nothing(self):
        """何も変わっていないのに知らせると、画面が作り直されて、開いていた選択が閉じる。"""
        announced = []
        self.context.rules_changed.connect(lambda: announced.append(True))
        self.context.remove_rule(".txt")
        self.assertEqual(announced, [])
        self.assertEqual(self.context.rules, DEFAULT_RULES)

    def test_changing_a_rule_never_changes_the_built_in_defaults(self):
        """既定の表そのものを書き換えると、設定を消して入れ直しても、前のプリンターが残る。"""
        self.context.update_rule(".pdf", "伝票")
        self.context.remove_rule(".ppt")
        self.assertEqual(DEFAULT_RULES[".pdf"], {"printer": ""})
        self.assertIn(".ppt", DEFAULT_RULES)

    def test_a_broken_rules_file_does_not_stop_the_app_from_starting(self):
        """ルールが読めないときは、ルールなし（既定のプリンター）で起動する。"""
        for text in ("", "{", "[]"):
            with self.subTest(text=text):
                self.context.rules_path.write_text(text, encoding="utf-8")
                self.assertEqual(AppContext().rules, DEFAULT_RULES)

    def save_a_printer_for_pdf_files(self) -> dict[Path, str]:
        """設定とルールの両方に「伝票」と書いて、いまのファイルの中身を返す。"""
        self.context.update_setting(selected_printer="伝票", use_default_printer=False)
        self.context.update_rule(".pdf", "伝票")
        paths = (self.context.settings_path, self.context.rules_path)
        return {path: path.read_text(encoding="utf-8") for path in paths}

    def assert_the_next_launch_still_knows_the_printer(self) -> None:
        reopened = AppContext()
        self.assertEqual((reopened.settings.selected_printer, reopened.rules[".pdf"]), ("伝票", {"printer": "伝票"}))

    def test_files_written_by_powershell_or_notepad_are_read(self):
        """情報担当が PowerShell で全員に配った rules.json が、起動した途端に、空のルールで上書きされる。"""
        saved = self.save_a_printer_for_pdf_files()
        for encoding in ("utf-8-sig", "utf-16"):
            with self.subTest(encoding=encoding):
                for path, text in saved.items():
                    path.write_text(text, encoding=encoding)
                self.assert_the_next_launch_still_knows_the_printer()

    def test_a_file_that_is_locked_for_a_moment_is_not_taken_for_a_lost_one(self):
        """バックアップやウイルス対策が、起動の瞬間に開いていただけで、ルールも設定も白紙に戻る。"""
        locked = {str(path) for path in self.save_a_printer_for_pdf_files()}
        real_open = open

        def busy(file, *args, **kwargs):
            if str(file) in locked:
                locked.remove(str(file))
                raise PermissionError(13, "used by another process", str(file))
            return real_open(file, *args, **kwargs)

        with mock.patch("io.open", busy), mock.patch("builtins.open", busy), mock.patch("time.sleep"):
            self.assert_the_next_launch_still_knows_the_printer()
        self.assertEqual(locked, set())

    def test_a_file_with_a_typing_mistake_is_kept_beside_the_new_one(self):
        """カンマが 1 つ多いだけで捨てると、合わせ込んだ倍率もルールも、もう一度作り直しになる。"""
        broken = {path: text.rstrip()[:-1] + ",}" for path, text in self.save_a_printer_for_pdf_files().items()}
        for path, text in broken.items():
            path.write_text(text, encoding="utf-8")
        started = AppContext()
        started.save_settings()  # 起動の直後に、更新を確認した日時が保存される
        started.save_rules()
        for path, text in broken.items():
            self.assertIn(text, [file.read_text(encoding="utf-8") for file in path.parent.glob(path.name + "*")])

    def test_an_empty_file_does_not_replace_the_one_that_was_kept(self):
        """控えに残した「直せば使えるルール」を、あとから空になったファイルで上書きすると、もう戻せない。"""
        paths = tuple(self.save_a_printer_for_pdf_files())
        for text in ("{ 書きかけ", ""):
            for path in paths:
                path.write_text(text, encoding="utf-8")
            AppContext()
        for path in paths:
            self.assertEqual(path.with_name(path.name + ".broken").read_text(encoding="utf-8"), "{ 書きかけ")

    def test_a_broken_file_that_cannot_be_moved_is_not_overwritten(self):
        """ほかのソフトがつかんでいて控えに移せないのに既定のルールを書くと、直せば読めた中身が消える。"""
        self.context.rules_path.write_text("{ 書きかけ", encoding="utf-8")
        with open(self.context.rules_path, "rb"):  # Windows では、だれかが開いているファイルの名前は変えられない
            self.assertEqual(AppContext().rules, DEFAULT_RULES)
        self.assertEqual(self.context.rules_path.read_text(encoding="utf-8"), "{ 書きかけ")

    def test_a_save_waits_for_a_file_that_is_locked_for_a_moment(self):
        """ウイルス対策が一瞬つかんでいただけで保存をあきらめると、選び直したプリンターが、翌朝には元に戻っている。"""
        self.context.update_setting(selected_printer="いつもの")
        holders = [open(path, "rb") for path in (self.context.rules_path, self.context.settings_path)]
        with mock.patch("time.sleep", lambda _seconds: holders.pop().close()):  # 1 度待つと、手が離れる
            self.save_a_printer_for_pdf_files()
        self.assertEqual(holders, [])
        self.assert_the_next_launch_still_knows_the_printer()

    def test_a_save_does_not_use_the_call_that_waits_for_the_antivirus(self):
        """os.replace なら 1 行で済むが、ESET の入った PC では、部数を 1 つ変えただけで、何秒も画面が固まる。"""
        with mock.patch("os.replace", side_effect=AssertionError("os.replace can stall for seconds")):
            self.save_a_printer_for_pdf_files()
        self.assert_the_next_launch_still_knows_the_printer()

    def test_a_save_that_is_cut_off_between_its_two_steps_is_finished_at_the_next_launch(self):
        """前のファイルを消した直後に電源が落ちると、設定もルールも、初めて起動したときの状態に戻ってしまう。"""
        self.save_a_printer_for_pdf_files()
        with mock.patch("os.rename", side_effect=SystemExit):  # 強制終了の代わり。後始末は何も動かない
            with self.assertRaises(SystemExit):
                self.context.update_setting(copies=7)
            with self.assertRaises(SystemExit):
                self.context.update_rule(".xlsx", "帳票")
        self.assert_the_next_launch_still_knows_the_printer()
        reopened = AppContext()
        self.assertEqual((reopened.settings.copies, reopened.rules[".xlsx"]), (7, {"printer": "帳票"}))

    def test_rules_written_by_hand_in_another_shape_still_open_the_app(self):
        """{".pdf": "伝票"} と書いた 1 行のせいで、そのファイルを消すまで、二度と起動しなくなる。"""
        from app.ui.settings_panel import SettingsPanel

        self.context.rules_path.write_text(
            '{".pdf": "伝票", "XLSX": {"printer": "帳票"}, ".doc": null, ".ppt": {"printer": 5}, ".docx": []}',
            encoding="utf-8",
        )
        rules = AppContext().rules
        expected = {".pdf": "伝票", ".xlsx": "帳票", ".doc": "", ".ppt": "", ".docx": ""}
        self.assertEqual(rules, {extension: {"printer": printer} for extension, printer in expected.items()})
        panel = SettingsPanel()
        panel.set_rules(rules)
        self.assertEqual(panel.rules_table.rowCount(), len(expected))


class DataFolderTest(AppTestCase):
    def test_the_installed_app_keeps_its_data_in_the_users_own_folder(self):
        """Program Files の中に書こうとすると、管理者でない人は設定を保存できない。アンインストールでも消える。"""
        with (
            mock.patch.object(sys, "frozen", True, create=True),
            mock.patch.dict(os.environ, {"LOCALAPPDATA": str(self.folder)}),
        ):
            self.assertEqual(REAL_DATA_DIR(), self.folder / "RakuPrint")

    def test_the_installed_app_finds_the_folder_without_the_environment_variable(self):
        """環境変数の無い特殊な起動（一部の配布ツール）でも、同じ場所を見ること。"""
        without = {key: value for key, value in os.environ.items() if key.upper() != "LOCALAPPDATA"}
        with (
            mock.patch.object(sys, "frozen", True, create=True),
            mock.patch.dict(os.environ, without, clear=True),
        ):
            self.assertEqual(REAL_DATA_DIR(), Path.home() / "AppData" / "Local" / "RakuPrint")

    def test_running_from_source_keeps_the_data_next_to_the_source(self):
        """開発中の起動が、インストールして使っている本物の設定を書き換えないように。"""
        self.assertFalse(getattr(sys, "frozen", False))
        self.assertEqual(REAL_DATA_DIR(), Path(app_context.__file__).resolve().parent)

    def test_the_folders_are_made_and_the_log_goes_beside_the_settings(self):
        """ログの置き場が無いと、起動の途中でログを開けずに落ちる。"""
        data = self.folder / "data"
        self.assertEqual(self.context.data_dir, data)
        self.assertEqual(self.context.settings_path, data / "config" / "user_settings.json")
        self.assertEqual(self.context.rules_path, data / "config" / "rules.json")
        self.assertEqual(self.context.log_path, data / "logging" / "app.log")
        self.assertTrue(self.context.log_path.parent.is_dir())


if __name__ == "__main__":
    unittest.main()
