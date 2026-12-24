from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import contextlib
import json
import logging
import os
import time

from PySide6 import QtCore

from app.model.print_job import DuplexMode
from app.i18n import resolve_language

DEFAULT_RULES = {
    ".pdf": {"printer": ""},
    ".doc": {"printer": ""},
    ".docx": {"printer": ""},
    ".xls": {"printer": ""},
    ".xlsx": {"printer": ""},
    ".xlsm": {"printer": ""},
    ".ppt": {"printer": ""},
    ".pptx": {"printer": ""},
}


@dataclass
class UserSettings:
    use_default_printer: bool = True
    selected_printer: str = ""
    copies: int = 1
    duplex: DuplexMode = DuplexMode.OFF
    theme_mode: str = "system"
    paper_size: str = ""
    excel_orientation_mode: str = "auto"
    pdf_scale_mode: str = "auto"
    pdf_scale_percent: int = 100
    pdf_auto_rotate: bool = True
    pdf_center: bool = True
    pdf_warn_if_clip: bool = True
    pdf_printer_scale: dict[str, int] = field(default_factory=dict)
    language_mode: str = "system"
    update_check_enabled: bool = True
    auto_update_enabled: bool = False
    update_snooze_until: str = ""
    last_update_check: str = ""
    newest_update_seen: str = ""
    # インストーラーに任せて閉じたときの、入るはずの版。次に開いたときに、入ったかを確かめて空に戻す。
    installing_update: str = ""
    file_list_column_widths: list[int] = field(default_factory=list)
    preview_visible: bool = False
    preview_zoom_mode: str = "fit"
    preview_zoom_percent: int = 100

    def to_dict(self) -> dict:
        return {
            "use_default_printer": self.use_default_printer,
            "selected_printer": self.selected_printer,
            "copies": self.copies,
            "duplex": self.duplex.value,
            "theme_mode": self.theme_mode,
            "paper_size": self.paper_size,
            "excel_orientation_mode": self.excel_orientation_mode,
            "pdf_scale_mode": self.pdf_scale_mode,
            "pdf_scale_percent": self.pdf_scale_percent,
            "pdf_auto_rotate": self.pdf_auto_rotate,
            "pdf_center": self.pdf_center,
            "pdf_warn_if_clip": self.pdf_warn_if_clip,
            "pdf_printer_scale": dict(self.pdf_printer_scale),
            "language_mode": self.language_mode,
            "update_check_enabled": self.update_check_enabled,
            "auto_update_enabled": self.auto_update_enabled,
            "update_snooze_until": self.update_snooze_until,
            "last_update_check": self.last_update_check,
            "newest_update_seen": self.newest_update_seen,
            "installing_update": self.installing_update,
            "file_list_column_widths": list(self.file_list_column_widths),
            "preview_visible": self.preview_visible,
            "preview_zoom_mode": self.preview_zoom_mode,
            "preview_zoom_percent": self.preview_zoom_percent,
        }

    @classmethod
    def from_dict(cls, data: dict) -> "UserSettings":
        duplex_value = data.get("duplex", DuplexMode.OFF.value)
        legacy_map = {
            "Off": DuplexMode.OFF.value,
            "Long Edge": DuplexMode.LONG_EDGE.value,
            "Short Edge": DuplexMode.SHORT_EDGE.value,
        }
        if duplex_value in legacy_map:
            duplex_value = legacy_map[duplex_value]
        try:
            duplex = DuplexMode(duplex_value)
        except ValueError:
            duplex = DuplexMode.OFF
        language_mode = str(data.get("language_mode", "system"))
        if language_mode == "system":
            language_mode = "system"
        else:
            language_mode = resolve_language(language_mode)
        widths_raw = data.get("file_list_column_widths", [])
        widths: list[int] = []
        if isinstance(widths_raw, list):
            for item in widths_raw:
                try:
                    width = int(item)
                except (TypeError, ValueError):
                    continue
                if width > 0:
                    widths.append(width)
        scale_raw = data.get("pdf_scale_percent", 100)
        try:
            scale_percent = int(scale_raw)
        except (TypeError, ValueError):
            scale_percent = 100
        if scale_percent <= 0:
            scale_percent = 100
        preview_zoom_mode = str(data.get("preview_zoom_mode", "fit")).lower()
        if preview_zoom_mode not in {"fit", "custom"}:
            preview_zoom_mode = "fit"
        preview_zoom_percent_raw = data.get("preview_zoom_percent", 100)
        try:
            preview_zoom_percent = int(preview_zoom_percent_raw)
        except (TypeError, ValueError):
            preview_zoom_percent = 100
        preview_zoom_percent = max(25, min(400, preview_zoom_percent))
        printer_scale_raw = data.get("pdf_printer_scale", {})
        printer_scale: dict[str, int] = {}
        if isinstance(printer_scale_raw, dict):
            for key, value in printer_scale_raw.items():
                if not isinstance(key, str):
                    continue
                try:
                    pct = int(value)
                except (TypeError, ValueError):
                    continue
                if 10 <= pct <= 200:
                    printer_scale[key] = pct
        try:
            copies = int(data.get("copies", 1))
        except (TypeError, ValueError):
            copies = 1
        if copies < 1:
            copies = 1
        return cls(
            use_default_printer=bool(data.get("use_default_printer", True)),
            selected_printer=str(data.get("selected_printer", "")),
            copies=copies,
            duplex=duplex,
            theme_mode=str(data.get("theme_mode", "system")),
            paper_size=str(data.get("paper_size", "")),
            excel_orientation_mode=str(data.get("excel_orientation_mode", "auto")),
            pdf_scale_mode=str(data.get("pdf_scale_mode", "auto")),
            pdf_scale_percent=scale_percent,
            pdf_auto_rotate=bool(data.get("pdf_auto_rotate", True)),
            pdf_center=bool(data.get("pdf_center", True)),
            pdf_warn_if_clip=bool(data.get("pdf_warn_if_clip", True)),
            pdf_printer_scale=printer_scale,
            language_mode=language_mode,
            update_check_enabled=bool(data.get("update_check_enabled", True)),
            auto_update_enabled=bool(data.get("auto_update_enabled", False)),
            update_snooze_until=str(data.get("update_snooze_until", "")),
            last_update_check=str(data.get("last_update_check", "")),
            newest_update_seen=str(data.get("newest_update_seen", "")),
            installing_update=str(data.get("installing_update", "")),
            file_list_column_widths=widths,
            preview_visible=bool(data.get("preview_visible", False)),
            preview_zoom_mode=preview_zoom_mode,
            preview_zoom_percent=preview_zoom_percent,
        )


def _read_json(path: Path):
    """BOM 付きの UTF-8 や UTF-16（PowerShell やメモ帳が書く形）も読む。一瞬のロックなら、外れるのを待つ。"""
    for wait in (0.05, 0.1, 0.2, 0.4):
        try:
            return json.loads(path.read_bytes())
        except PermissionError:
            time.sleep(wait)
        except FileNotFoundError:
            with contextlib.suppress(OSError):
                os.rename(_beside(path), path)  # _replace_file の途中で止められていたら、続きをする
    return json.loads(path.read_bytes())


def _keep_broken_file(path: Path) -> None:
    """読めないファイルは、既定値で上書きする前に「名前.broken」として残す（無いときと、空のときは、何もしない）。"""
    with contextlib.suppress(OSError):
        if path.stat().st_size:
            os.replace(path, path.with_name(path.name + ".broken"))


def _get_app_data_dir() -> Path:
    """Get the appropriate directory for storing app data."""
    import os
    import sys

    # Use AppData/Local for installed app, or local dir for development
    if getattr(sys, "frozen", False):
        # Running as compiled exe
        app_data = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
        return app_data / "RakuPrint"
    else:
        # Running in development
        return Path(__file__).resolve().parent


def _beside(path: Path) -> Path:
    return path.with_name(path.name + ".tmp")


def _replace_file(path: Path, text: str) -> None:
    """隣に書き終えてから入れ替える。途中で止められても、空き容量が無くても、前か後の内容が、必ず残っている。

    1 度で入れ替わる os.replace は使わない。書いたばかりのファイルが相手だと、ウイルス対策の検査が終わるまで戻らず
    （ESET の入った PC で 20 秒）、その間、画面が固まる。
    """
    with open(_beside(path), "w", encoding="utf-8") as f:
        f.write(text)
        f.flush()
        os.fsync(f.fileno())
    for wait in (0.02, 0.05, 0.1, 0.2, 0.0):
        try:
            path.unlink(missing_ok=True)
            break
        except PermissionError:  # ウイルス対策や、2 つ目に開いたこのアプリが、一瞬つかんでいる
            time.sleep(wait)
    os.rename(_beside(path), path)


def _clean_rules(data: dict) -> dict:
    """手で直した rules.json の形をそろえる。1 行の形が違うだけで、画面を作る途中で落ちて起動できなくなるため。"""
    rules = {}
    for extension, rule in data.items():
        printer = rule.get("printer") if isinstance(rule, dict) else rule
        rules["." + extension.strip().lstrip(".").lower()] = {"printer": printer if isinstance(printer, str) else ""}
    return rules


# 2 つで 1 つの答えになる項目。片方だけを、ほかの窓の答えに重ねると、だれも選んでいないプリンターに出る。
_WHERE_TO_PRINT = ("use_default_printer", "selected_printer")


class AppContext(QtCore.QObject):
    settings_changed = QtCore.Signal()
    rules_changed = QtCore.Signal()

    def __init__(self) -> None:
        super().__init__()
        base_dir = _get_app_data_dir()
        self._config_dir = base_dir / "config"
        self._log_dir = base_dir / "logging"
        self._config_dir.mkdir(parents=True, exist_ok=True)
        self._log_dir.mkdir(parents=True, exist_ok=True)

        self.settings_path = self._config_dir / "user_settings.json"
        self.rules_path = self._config_dir / "rules.json"
        self.log_path = self._log_dir / "app.log"

        self.settings = self._load_settings()
        self._saved = self.settings.to_dict()  # ファイルにあるはずの内容
        self.rules = _clean_rules(self._load_rules())

    def _load_settings(self) -> UserSettings:
        try:
            data = _read_json(self.settings_path)
            return UserSettings.from_dict(data)
        except Exception:
            _keep_broken_file(self.settings_path)
        return UserSettings()

    def save_settings(self) -> None:
        """前に保存したあとで変わった項目だけを、いまのファイルに重ねる。

        窓は 2 つ開ける。全部を書くと、前から開いたままの窓が、覚えている古い値で、あとの窓で決めたことを消してしまう
        （更新を確認した日時は、だれも触らなくても、1 日に 1 度保存する）。
        """
        now = data = self.settings.to_dict()
        with contextlib.suppress(Exception):  # まだ無いか、読めない。覚えているものを、全部書く
            changed = {key: value for key, value in now.items() if value != self._saved[key]}
            if changed.keys() & _WHERE_TO_PRINT:
                changed |= {key: now[key] for key in _WHERE_TO_PRINT}
            data = {**UserSettings.from_dict(_read_json(self.settings_path)).to_dict(), **changed}
        try:
            _replace_file(self.settings_path, json.dumps(data, indent=2))
            self._saved = now
        except Exception:
            logging.getLogger(__name__).exception("Could not save %s", self.settings_path)
        self.settings_changed.emit()

    def _load_rules(self) -> dict:
        try:
            data = _read_json(self.rules_path)
            if isinstance(data, dict):
                return data
        except Exception:
            pass
        _keep_broken_file(self.rules_path)
        rules = dict(DEFAULT_RULES)
        try:
            with open(str(self.rules_path), "x", encoding="utf-8") as f:  # いまあるファイルは、決して上書きしない
                f.write(json.dumps(rules, indent=2))
        except Exception:
            pass
        return rules

    def save_rules(self) -> None:
        try:
            _replace_file(self.rules_path, json.dumps(self.rules, indent=2))
        except Exception:
            logging.getLogger(__name__).exception("Could not save %s", self.rules_path)
        self.rules_changed.emit()

    def update_setting(self, **kwargs) -> None:
        for key, value in kwargs.items():
            if hasattr(self.settings, key):
                setattr(self.settings, key, value)
        self.save_settings()

    @property
    def data_dir(self) -> Path:
        return self._config_dir.parent

    def update_rule(self, extension: str, printer: str) -> None:
        self.rules[extension.lower()] = {"printer": printer}
        self.save_rules()

    def remove_rule(self, extension: str) -> None:
        key = extension.lower()
        if key in self.rules:
            self.rules.pop(key, None)
            self.save_rules()
