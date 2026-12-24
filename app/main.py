from __future__ import annotations

import gc
import logging
import os
import sys
from pathlib import Path

from PySide6 import QtCore, QtGui, QtWidgets
from shiboken6 import isValid

from app import update_setup
from app.app_context import AppContext
from app.controller.job_manager import JobManager
from app.ui.main_window import MainWindow
from app.ui.theme import apply_theme
from app.ui.icon_data import ICON_PNG_BASE64
from app.backend import pdf_worker
from app.i18n import resolve_language, set_language, t

# Ensure the project root is in sys.path
project_root = Path(__file__).resolve().parent.parent
if str(project_root) not in sys.path:
    sys.path.insert(0, str(project_root))


def configure_logging(log_path: str) -> None:
    logger = logging.getLogger()
    logger.setLevel(logging.INFO)
    formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s")

    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)


def _apply_window_icon(app: QtWidgets.QApplication) -> None:
    base = Path(__file__).resolve().parent.parent
    ico = base / "icon.ico"
    png = base / "icon.png"
    icon_path = ico if ico.exists() else png if png.exists() else None
    if icon_path:
        app.setWindowIcon(QtGui.QIcon(str(icon_path)))
        return
    try:
        data = QtCore.QByteArray.fromBase64(ICON_PNG_BASE64.encode("ascii"))
        image = QtGui.QImage.fromData(data, "PNG")
        if not image.isNull():
            app.setWindowIcon(QtGui.QIcon(QtGui.QPixmap.fromImage(image)))
    except Exception:
        return


# ウィンドウを閉じたあと、裏の仕事を待つ長さ（秒）。Word や Excel を開いている仕事が、それを閉じられるだけの間。
CLOSING_SECONDS = 5


def _finish(code: int) -> int:
    """裏の仕事が残っていても、必ず、静かに終わる。

    スレッドが動いているまま後片づけに入ると、Qt がアプリを異常終了させる。配布版では、画面の無いプロセスがしばらく
    残り、次の更新やアンインストールの邪魔になる（起動してすぐ、更新の確認の途中で閉じると起きていた）。
    返事の来ない通信のように、待っても終わらないものは、置いて終わる。
    """
    threads = [item for item in gc.get_objects() if issubclass(type(item), QtCore.QThread) and isValid(item)]
    for thread in threads:
        thread.requestInterruption()
    deadline = QtCore.QDeadlineTimer(CLOSING_SECONDS * 1000)
    if all([thread.wait(deadline) for thread in threads]):
        return code
    logging.shutdown()
    os._exit(code)


def main() -> int:
    if "--pdf-worker" in sys.argv:
        return pdf_worker.main()

    if "--self-check" in sys.argv:
        from app import selfcheck

        idx = sys.argv.index("--self-check")
        return selfcheck.main(sys.argv[idx + 1 :])

    if "--check-update" in sys.argv:
        from app import update_check

        idx = sys.argv.index("--check-update")
        return update_check.main(sys.argv[idx + 1 :])

    app = QtWidgets.QApplication(sys.argv)
    context = AppContext()
    set_language(resolve_language(context.settings.language_mode))
    _apply_window_icon(app)
    apply_theme(app, context.settings.theme_mode)
    configure_logging(str(context.log_path))

    updating = context.settings.installing_update and update_setup.is_running(update_setup.SETUP_MUTEX)
    if updating and update_setup.AFTER_UPDATE not in sys.argv:
        # 入れ替えの途中で開くと、前の版のまま動き続けてしまう。終われば、インストーラーが新しい版を開く。
        QtWidgets.QMessageBox.information(None, t("title_update"), t("msg_update_installing"))
        return 0
    # インストーラーは、これが消えるのを待ってから、入れ替えを始める。
    running = update_setup.hold(update_setup.APP_MUTEX)

    job_manager = JobManager(context)
    window = MainWindow(context, job_manager)
    window.show()
    code = _finish(app.exec())
    running.Close()
    return code


if __name__ == "__main__":
    raise SystemExit(main())
