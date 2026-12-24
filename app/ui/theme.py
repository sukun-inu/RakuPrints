"""アプリの見た目: 色・字・部品の形。

色は、明るい・暗いの 2 組。強調の色だけは、Windows の設定（アクセントカラー）に合わせる。

部品の形は、Qt のスタイルシートで決める。使っている部品は、ここで全部決める。一部だけを決めると、残りを Qt が
「決めていない色」（黒）で描いたり、描くのをやめたりする。以前は、選ぶ欄に矢印が無く、チェックの枠が見えなかった。
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import NamedTuple

from PySide6 import QtCore, QtGui, QtWidgets

# 自分では使わない。先に読んでおかないと、Qt が SVG の絵（矢印とチェック）を読む部品を、環境によっては始められない。
from PySide6 import QtSvg  # noqa: F401

from app.i18n import current_language
from app.model.print_job import JobStatus

# 矢印とチェックの絵。固めた exe でも、RakuPrint.spec が同じ並びで入れる。
ICONS_FOLDER = Path(__file__).resolve().parent / "icons"
# スタイルシートの中では、フォルダーをこの名前で呼ぶ。「Program Files (x86)」のかっこは、url() の中に書けない。
_ICONS = "rakuicons"

_FONT_SIZE = 10
# 言語ごとの、Windows の画面の字。1 つに決めると、中国語の字の一部だけが日本語の形で出て、ふぞろいになる。
_FONTS = {"ja": "Yu Gothic UI", "en": "Segoe UI", "ko": "Malgun Gothic", "zh": "Microsoft YaHei UI"}
# スタイルシートを掛けると、Qt はこれらの字だけを、Windows の設定（9 ポイント）に戻す。
_OWN_FONT = ("QMenu", "QMenuBar", "QMessageBox", "QTipLabel", "QStatusBar", "QAbstractItemView")
# 強調の色を付けるボタン。自分の窓では、名前（widgets.main_button）で決める。Qt が作る窓では、名前を付けられない。
_MAIN_BUTTONS = (
    "QPushButton#mainButton",
    "QToolButton#mainButton",
    "QMessageBox QPushButton:default",
    "QInputDialog QPushButton:default",
)


class Look(NamedTuple):
    """明るさ 1 つぶんの色。"""

    window: str  # 窓の地
    card: str  # 設定のまとまりの地
    base: str  # 表と入力欄の地
    alternate: str  # 表の 1 行おきの地
    header: str  # 表の見出しの地
    text: str
    soft_text: str  # 補足の文
    line: str  # 区切りの線
    edge: str  # ボタンと入力欄の枠
    mark: str  # チェックと丸の枠。薄いと、選べることに気づけない
    button: str
    hover: str
    pressed: str
    off_text: str  # 使えないものの字
    off_base: str  # 使えないものの地
    scroll: str  # スクロールバーのつまみ
    selected: float  # 選んだ行に、強調の色をどれだけ混ぜるか


LIGHT = Look(
    window="#F3F2F1",
    card="#FFFFFF",
    base="#FFFFFF",
    alternate="#FAF9F8",
    header="#F8F8F8",
    text="#323130",
    soft_text="#605E5C",
    line="#E1DFDD",
    edge="#C8C6C4",
    mark="#797775",
    button="#FFFFFF",
    hover="#EDEBE9",
    pressed="#E1DFDD",
    off_text="#A19F9D",
    off_base="#F3F2F1",
    scroll="#C2C0BE",
    selected=0.2,
)
DARK = Look(
    window="#201F1E",
    card="#292827",
    base="#292827",
    alternate="#2F2E2D",
    header="#323130",
    text="#F3F2F1",
    soft_text="#C8C6C4",
    line="#3B3A39",
    edge="#5B5957",
    mark="#A19F9D",
    button="#343332",
    hover="#3F3E3D",
    pressed="#4A4847",
    off_text="#8A8886",
    off_base="#262524",
    scroll="#605E5C",
    selected=0.32,
)

# 印刷の状態の色。（明るい画面、暗い画面）
_STATUS_COLORS = {
    JobStatus.WAITING: ("#605E5C", "#C8C6C4"),
    JobStatus.PRINTING: ("#0F5FA8", "#7CBDF5"),
    JobStatus.SUCCESS: ("#0E6B0E", "#74D166"),
    JobStatus.FAILED: ("#B3261E", "#FF9C96"),
    JobStatus.CANCELLED: ("#8A5300", "#F2C063"),
    JobStatus.SKIPPED: ("#8A5300", "#F2C063"),
}


def detect_system_theme() -> str:
    if sys.platform != "win32":
        return "light"
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
        ) as key:
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            return "light" if value == 1 else "dark"
    except Exception:
        return "light"


def resolve_theme(mode: str) -> str:
    if mode == "system":
        return detect_system_theme()
    if mode in ("light", "dark"):
        return mode
    return "light"


def _get_windows_accent_color() -> QtGui.QColor | None:
    if sys.platform != "win32":
        return None
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\DWM",
        ) as key:
            try:
                value, _ = winreg.QueryValueEx(key, "AccentColor")
            except FileNotFoundError:
                value, _ = winreg.QueryValueEx(key, "ColorizationColor")
                # AccentColor は 0xAABBGGRR、こちらは 0xAARRGGBB。
                return QtGui.QColor.fromRgb(int(value) & 0xFFFFFF)
        value = int(value) & 0xFFFFFFFF
        r = value & 0xFF
        g = (value >> 8) & 0xFF
        b = (value >> 16) & 0xFF
        return QtGui.QColor(r, g, b)
    except Exception:
        return None


def _accent_hex() -> str:
    accent = _get_windows_accent_color()
    if accent is None:
        return "#0078D4"
    return accent.name()


def _text_on(background: str) -> str:
    """その色の上の、字の色。Windows と同じく白だが、明るいアクセントカラー（黄色や黄緑）の上では読めないので、黒。"""
    red, green, blue = (
        value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4
        for value in QtGui.QColor(background).getRgbF()[:3]
    )
    contrast_with_white = 1.05 / (0.2126 * red + 0.7152 * green + 0.0722 * blue + 0.05)  # WCAG の決めた比べ方
    return "#FFFFFF" if contrast_with_white >= 4 else "#000000"


def _mix(color: str, base: str, share: float) -> str:
    """base に color を share だけ混ぜた色。"""
    pairs = zip(QtGui.QColor(color).getRgb()[:3], QtGui.QColor(base).getRgb()[:3])
    return QtGui.QColor(*(round(one * share + other * (1 - share)) for one, other in pairs)).name()


def is_dark() -> bool:
    """いま、暗い画面か。"""
    return QtWidgets.QApplication.palette().color(QtGui.QPalette.Window).lightness() < 128


def look() -> Look:
    """いまの画面の色。スタイルシートで描けないもの（プレビューの紙など）が使う。"""
    return DARK if is_dark() else LIGHT


def status_color(status: JobStatus) -> QtGui.QColor:
    """印刷の状態を表す色。いまの明るさで読めるもの。"""
    return QtGui.QColor(_STATUS_COLORS[status][is_dark()])


def app_font() -> QtGui.QFont:
    """いまの言語の字。その字が入っていない Windows では、後ろのものを使う。"""
    return QtGui.QFont([_FONTS.get(current_language(), "Segoe UI"), "Yu Gothic UI", "Segoe UI"], _FONT_SIZE)


def _palette(colors: Look, accent: str) -> QtGui.QPalette:
    """スタイルシートの届かないところ（Qt の中で描くもの）の色。"""
    role = QtGui.QPalette
    palette = role()
    for target, color in (
        (role.Window, colors.window),
        (role.WindowText, colors.text),
        (role.Base, colors.base),
        (role.AlternateBase, colors.alternate),
        (role.Text, colors.text),
        (role.PlaceholderText, colors.off_text),
        (role.Button, colors.button),
        (role.ButtonText, colors.text),
        (role.BrightText, colors.text),
        (role.Highlight, accent),
        (role.HighlightedText, _text_on(accent)),
        (role.Accent, accent),
        (role.ToolTipBase, colors.button),
        (role.ToolTipText, colors.text),
        (role.Link, accent),
        (role.LinkVisited, accent),
        # 決めておかないと、Qt は立体の枠を黒で描く。
        (role.Light, colors.button),
        (role.Midlight, colors.line),
        (role.Mid, colors.line),
        (role.Dark, colors.edge),
        (role.Shadow, colors.edge),
    ):
        palette.setColor(target, QtGui.QColor(color))
    for target, color in (
        (role.Text, colors.off_text),
        (role.ButtonText, colors.off_text),
        (role.WindowText, colors.off_text),
        (role.Base, colors.off_base),
        (role.Button, colors.off_base),
    ):
        palette.setColor(role.Disabled, target, QtGui.QColor(color))
    return palette


def _style_sheet(colors: Look, accent: str, dark: bool) -> str:
    c = colors
    ink = "dark" if dark else "light"
    on_accent = _text_on(accent)
    check = "white" if on_accent == "#FFFFFF" else "black"
    selected = _mix(accent, c.base, c.selected)
    accent_hover = _mix(on_accent, accent, 0.12)
    accent_pressed = _mix(on_accent, accent, 0.24)

    def icon(name: str) -> str:
        return f"image: url({_ICONS}:{name}.svg)"

    def main(state: str = "") -> str:
        return ", ".join(name + state for name in _MAIN_BUTTONS)

    return f"""
        QMainWindow {{ background: {c.window}; }}
        QDialog {{ background: {c.window}; }}
        QToolTip {{
            color: {c.text};
            background: {c.button};
            border: 1px solid {c.edge};
            padding: 4px 6px;
        }}
        *:disabled {{ color: {c.off_text}; }}
        QLabel#softText {{ color: {c.soft_text}; }}
        QLabel#softText:disabled {{ color: {c.off_text}; }}
        QLabel#heading {{ font-weight: 600; }}

        /* ボタン */
        QPushButton, QToolButton {{
            min-height: 20px;
            padding: 4px 12px;
            border: 1px solid {c.edge};
            border-radius: 6px;
            background: {c.button};
            outline: 0; /* Tab で来ると、Qt は、ボタンの中にもう 1 つ箱を描く */
        }}
        QPushButton:hover, QToolButton:hover {{ background: {c.hover}; }}
        QPushButton:pressed, QToolButton:pressed, QPushButton:checked {{ background: {c.pressed}; }}
        QPushButton:focus, QToolButton:focus {{ border-color: {accent}; }}
        QPushButton:disabled, QToolButton:disabled {{ background: {c.off_base}; border-color: {c.line}; }}
        {main()} {{ color: {on_accent}; background: {accent}; border-color: {accent}; }}
        {main(":hover")} {{ background: {accent_hover}; }}
        {main(":pressed")} {{ background: {accent_pressed}; }}
        {main(":focus")} {{ border-color: {c.text}; }}
        {main(":disabled")} {{ color: {c.off_text}; background: {c.off_base}; border-color: {c.line}; }}
        QPushButton:flat {{ border-color: transparent; background: transparent; color: {c.text}; }}
        QPushButton:flat:hover {{ background: {c.hover}; }}

        /* 上のボタンの並び */
        /* いちばん長い英語でも、Full HD のノートの窓（150 % で 1264 px）に全部並ぶように、横の余白を詰める */
        QToolBar {{ spacing: 6px; background: transparent; border: none; padding: 0; }}
        QToolBar QToolButton {{ padding: 4px 7px; }}
        QToolBar::separator {{ width: 1px; margin: 5px 4px; background: {c.edge}; }}
        QToolButton:checked {{ background: {c.pressed}; border-color: {c.mark}; }}
        QToolButton#qt_toolbar_ext_button {{
            min-height: 0;
            padding: 0;
            border: none;
            qproperty-icon: url({_ICONS}:more-{ink}.svg);
        }}

        /* 設定のまとまり。見出しは枠の上に置く（枠の線と重ねない） */
        QGroupBox {{
            margin-top: 24px;
            padding: 10px;
            border: 1px solid {c.line};
            border-radius: 8px;
            background: {c.card};
            font-weight: 600;
        }}
        QGroupBox::title {{
            subcontrol-origin: margin;
            subcontrol-position: top left;
            left: 2px;
            padding: 0 4px 0 0;
            color: {c.text};
        }}

        /* 入力欄 */
        QLineEdit, QComboBox, QSpinBox {{
            min-height: 20px;
            padding: 4px 8px;
            border: 1px solid {c.edge};
            border-radius: 6px;
            background: {c.base};
            selection-background-color: {accent};
            selection-color: {on_accent};
        }}
        QLineEdit:hover, QComboBox:hover, QSpinBox:hover {{ border-color: {c.mark}; }}
        QLineEdit:focus, QComboBox:focus, QSpinBox:focus {{ border-color: {accent}; }}
        QLineEdit:disabled, QComboBox:disabled, QSpinBox:disabled {{
            background: {c.off_base};
            border-color: {c.line};
        }}
        QComboBox {{ combobox-popup: 0; }}
        QComboBox::drop-down {{
            subcontrol-origin: border;
            subcontrol-position: center right;
            width: 26px;
            border: none;
        }}
        QComboBox::down-arrow {{ width: 12px; height: 12px; {icon(f"down-{ink}")}; }}
        QComboBox::down-arrow:disabled {{ {icon("down-off")}; }}
        QComboBox QAbstractItemView {{
            padding: 4px;
            border: 1px solid {c.edge};
            border-radius: 0;
            background: {c.button};
            outline: 0;
        }}
        QComboBox QAbstractItemView::item {{
            min-height: 22px;
            padding: 2px 8px;
            color: {c.text};
        }}
        QComboBox QAbstractItemView::item:hover {{ background: {c.hover}; }}
        QComboBox QAbstractItemView::item:selected {{
            background: {_mix(accent, c.button, c.selected)};
            color: {c.text};
        }}
        QTableView QComboBox {{ border: none; border-radius: 0; background: transparent; }}
        QTableView QComboBox:focus {{ background: {selected}; }}
        /* 高さを決めておかないと、Qt は、隣の選ぶ欄より少し高くする */
        QSpinBox {{ max-height: 20px; padding-right: 28px; }}
        QSpinBox::up-button, QSpinBox::down-button {{
            subcontrol-origin: border;
            width: 26px;
            border: none;
            background: transparent;
        }}
        QSpinBox::up-button {{ subcontrol-position: top right; margin: 2px 2px 0 0; }}
        QSpinBox::down-button {{ subcontrol-position: bottom right; margin: 0 2px 2px 0; }}
        QSpinBox::up-button:hover, QSpinBox::down-button:hover {{ background: {c.hover}; }}
        QSpinBox::up-button:pressed, QSpinBox::down-button:pressed {{ background: {c.pressed}; }}
        QSpinBox::up-arrow, QSpinBox::down-arrow {{ width: 10px; height: 10px; }}
        QSpinBox::up-arrow {{ {icon(f"up-{ink}")}; }}
        QSpinBox::down-arrow {{ {icon(f"down-{ink}")}; }}
        QSpinBox::up-arrow:disabled, QSpinBox::up-arrow:off {{ {icon("up-off")}; }}
        QSpinBox::down-arrow:disabled, QSpinBox::down-arrow:off {{ {icon("down-off")}; }}

        /* チェックと丸 */
        QCheckBox, QRadioButton {{ spacing: 8px; min-height: 22px; background: transparent; outline: 0; }}
        QCheckBox::indicator, QAbstractItemView::indicator, QMenu::indicator {{
            width: 14px;
            height: 14px;
            border: 1px solid {c.mark};
            border-radius: 3px;
            background: {c.base};
        }}
        QCheckBox::indicator:hover, QAbstractItemView::indicator:hover {{ border-color: {c.text}; }}
        QCheckBox::indicator:checked, QAbstractItemView::indicator:checked, QMenu::indicator:checked {{
            border-color: {accent};
            background: {accent};
            {icon(f"check-{check}")};
        }}
        QCheckBox::indicator:disabled, QAbstractItemView::indicator:disabled {{
            border-color: {c.edge};
            background: {c.off_base};
        }}
        QCheckBox::indicator:checked:disabled, QAbstractItemView::indicator:checked:disabled {{
            {icon("check-off")};
        }}
        QRadioButton::indicator {{
            width: 14px;
            height: 14px;
            border: 1px solid {c.mark};
            border-radius: 8px;
            background: {c.base};
        }}
        QRadioButton::indicator:hover {{ border-color: {c.text}; }}
        QRadioButton::indicator:checked {{
            width: 6px;
            height: 6px;
            border: 5px solid {accent};
            background: {on_accent};
        }}
        QRadioButton::indicator:disabled {{ border-color: {c.edge}; background: {c.off_base}; }}
        QRadioButton::indicator:checked:disabled {{ border-color: {c.off_text}; }}

        /* 表と一覧 */
        QTableView, QListView, QTextEdit, QPlainTextEdit {{
            border: 1px solid {c.line};
            background: {c.base};
            alternate-background-color: {c.alternate};
            selection-background-color: {accent};
            selection-color: {on_accent};
        }}
        QTableView {{
            gridline-color: {c.line};
            background: {c.base};
            selection-background-color: {selected};
            selection-color: {c.text};
            outline: 0;
        }}
        /* 横の余白を足すと、Qt は、足す前の幅で行の数を数え、最後の行が「…」で切れる */
        QTableWidget#textTable::item {{ padding: 5px 0; }}
        QListView {{ selection-background-color: {selected}; selection-color: {c.text}; outline: 0; }}
        QListView::item {{ min-height: 22px; padding: 2px 6px; }}
        QListView::item:hover {{ background: {c.hover}; }}
        QListView::item:selected {{
            background: {selected};
            color: {c.text};
        }}
        QHeaderView {{ background: {c.header}; border: none; }}
        QHeaderView::section {{
            padding: 6px 5px;
            border: none;
            border-right: 1px solid {c.line};
            border-bottom: 1px solid {c.line};
            background: {c.header};
            font-weight: 600;
        }}
        QHeaderView::section:hover {{ background: {c.hover}; }}
        /* 並べ替えの矢印は、エクスプローラーと同じく、見出しの上。右に置くと、右にそろえた見出しの字に重なる。 */
        QHeaderView::up-arrow, QHeaderView::down-arrow {{
            subcontrol-origin: margin;
            subcontrol-position: top center;
            width: 10px;
            height: 10px;
        }}
        QHeaderView::up-arrow {{ {icon(f"up-{ink}")}; }}
        QHeaderView::down-arrow {{ {icon(f"down-{ink}")}; }}
        QTableCornerButton::section {{ background: {c.header}; border: none; }}

        /* スクロールバー */
        QScrollBar {{ border: none; background: transparent; }}
        QScrollBar:vertical {{ width: 14px; }}
        QScrollBar:horizontal {{ height: 14px; }}
        QScrollBar::handle {{ border-radius: 4px; background: {c.scroll}; }}
        QScrollBar::handle:vertical {{ min-height: 36px; margin: 2px 3px; }}
        QScrollBar::handle:horizontal {{ min-width: 36px; margin: 3px 2px; }}
        QScrollBar::handle:hover {{ background: {c.mark}; }}
        QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; border: none; background: none; }}
        QScrollBar::add-page, QScrollBar::sub-page {{ background: none; }}
        QAbstractScrollArea::corner {{ border: none; background: transparent; }}

        /* 進み具合 */
        QProgressBar {{
            min-height: 10px;
            max-height: 10px;
            border: 1px solid {c.edge};
            border-radius: 6px;
            background: {c.base};
        }}
        QProgressBar::chunk {{ border-radius: 5px; background: {accent}; }}

        /* メニュー */
        QMenuBar {{ background: {c.window}; }}
        QMenuBar::item {{ padding: 5px 10px; border-radius: 4px; background: transparent; }}
        QMenuBar::item:selected {{ background: {c.hover}; }}
        QMenu {{ padding: 4px; border: 1px solid {c.edge}; background: {c.button}; }}
        QMenu::item {{ padding: 6px 28px 6px 30px; border-radius: 4px; }}
        QMenu::item:selected {{ background: {c.hover}; }}
        QMenu::item:disabled {{ color: {c.off_text}; background: transparent; }}
        QMenu::separator {{ height: 1px; margin: 4px 8px; background: {c.edge}; }}
        QMenu::indicator {{ left: 8px; }}

        /* 「はい・いいえ」の窓。Qt の余白は、字がふちに付きそうなほど狭い */
        QMessageBox QLabel#qt_msgbox_label {{ margin: 8px 12px 0 4px; }}
        QMessageBox QLabel#qt_msgbox_informativelabel {{ margin: 4px 12px 0 4px; }}
        QMessageBox QLabel#qt_msgboxex_icon_label {{ margin: 8px 4px 8px 8px; }}
        QMessageBox QDialogButtonBox {{ margin: 8px 4px 4px 0; }}

        QStatusBar {{ color: {c.text}; background: {c.window}; }}
        QStatusBar::item {{ border: none; }}
        QSplitter::handle {{ background: transparent; }}
        """


def apply_theme(app: QtWidgets.QApplication, mode: str) -> None:
    """明るさと言語に合わせて、アプリ全体の見た目を決める。どちらかが変わったら、もう一度呼ぶ。"""
    dark = resolve_theme(mode) == "dark"
    colors = DARK if dark else LIGHT
    accent = _accent_hex()
    font = app_font()
    QtCore.QDir.setSearchPaths(_ICONS, [str(ICONS_FOLDER)])
    # 窓の上の帯は Windows が塗る。伝えないと、明るい Windows で「ダーク」にした人の窓は、帯だけ白く残る。
    scheme = QtCore.Qt.ColorScheme.Dark if dark else QtCore.Qt.ColorScheme.Light
    QtGui.QGuiApplication.styleHints().setColorScheme(scheme)
    app.setStyle("Fusion")
    app.setFont(font)
    app.setPalette(_palette(colors, accent))
    app.setStyleSheet(_style_sheet(colors, accent, dark))
    for kind in _OWN_FONT:
        app.setFont(font, kind)
