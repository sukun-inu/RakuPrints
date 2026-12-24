"""印刷する 1 件ぶんの情報。"""

FILE = "app/model/print_job.py"

TESTS = ["tests.test_print_job"]
MUTS = [
    ("両面の保存名が変わる", FILE, 'LONG_EDGE = "長辺とじ"', 'LONG_EDGE = "長辺綴じ"'),
    ("足した行のチェックが外れている", FILE, "enabled: bool = True", "enabled: bool = False"),
    ("足しただけで手動のプリンター扱いになる", FILE, "manual_printer: bool = False", "manual_printer: bool = True"),
    ("拡張子を大文字のまま返す", FILE, ".suffix.lower()", ".suffix"),
    ("名前の代わりに拡張子なしの名前を返す", FILE, "Path(self.file_path).name", "Path(self.file_path).stem"),
    ("プリンターが無い行を空欄にする", FILE, 'self.printer_name or "自動"', "self.printer_name"),
    ("マクロ付きの Excel を不明とする", FILE, '(".xls", ".xlsx", ".xlsm")', '(".xls", ".xlsx")'),
    ("Excel でない行に全シートと出す", FILE, "if self.file_type != FileType.EXCEL:", "if False:"),
    ("ちょうど 20 文字のシート名を切る", FILE, "len(joined) <= 20", "len(joined) < 20"),
    ("長いシート名を切らない", FILE, 'joined if len(joined) <= 20 else f"{joined[:17]}..."', "joined"),
    ("全部のジョブが同じ番号になる", FILE, "default_factory=lambda: str(uuid.uuid4())", 'default="job"'),
    (
        "結果に前もって失敗の説明が付く",
        "app/model/job_result.py",
        'error_detail: str = ""',
        'error_detail: str = "失敗"',
    ),
]
