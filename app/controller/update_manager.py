"""アプリの更新: いつ確かめ、利用者に何を聞き、いつ入れるか。

探す・確かめる・手元に置くのは app/updates.py、インストーラーを始めるのは app/update_setup.py（どちらも、別の
スレッドで動かす）。画面の部品は app/ui/update_dialogs.py と app/ui/update_prompt_dialog.py。

**利用者の仕事を邪魔しない。** 自分から始めた確認（起動時と 1 日ごと）では、新しい版があったときだけ画面を出し、
つながらなくても黙っている。同じ版のことを聞くのは、返事がどちらでも、7 日に 1 回まで。ただし、次のときは、ウィンドウの
下に小さく出す（`notice`）。

- 新しい版がある
- 会社のプロキシのパスワードを入れてもらえば済む
- 長いあいだ確かめられていないか、会社が用意した置き場の中身が古いまま（黙ったままだと、直した穴が開いたままの古い版を、
  何年も使い続けることになる）
"""

from __future__ import annotations

import datetime as dt
import logging
from pathlib import Path
from typing import Any, Callable, NamedTuple

from PySide6 import QtCore, QtGui, QtWidgets

from app import update_setup, updates
from app.app_context import AppContext
from app.i18n import t
from app.net import proxy_login
from app.net.client import Cancelled, Client
from app.net.proxy_login import Login
from app.ui.update_dialogs import UpdateProblemDialog, UpdateWaitDialog
from app.ui.update_prompt_dialog import UpdatePromptDialog
from app.update_assets import Update, is_newer
from app.update_problem import PASSING, UpdateProblem, describe
from app.version import __version__

_LOG = logging.getLogger(__name__)

# これだけのあいだ一度も確かめられなければ、知らせる。
SILENT_DAYS = 30
# 会社が用意した置き場の中身が、これだけ古ければ、知らせる（入れ替える人がいなくなったのかもしれない）。
OLD_SOURCE_DAYS = 180
# 開いたままで使う人のために、このくらいごとに確かめ直す。
CHECK_EVERY = dt.timedelta(days=1)
# 起動したときにつながらなければ、一度だけ、このくらいで確かめ直す（無線 LAN や VPN は、あとからつながる）。
SECOND_TRY = dt.timedelta(minutes=10)
# 同じ版のことを、次に聞くまで。
ASK_AGAIN = dt.timedelta(days=7)
# 落とし始めてから、これだけ何も届かなければ「待っています」と説明する（ミリ秒）。
SLOW_START = 10_000

Work = Callable[[Client, updates.Progress], Any]


def _now() -> dt.datetime:
    return dt.datetime.now(dt.timezone.utc)


def _write_time(value: dt.datetime) -> str:
    return value.isoformat(timespec="seconds")


def _read_time(text: str) -> dt.datetime | None:
    try:
        value = dt.datetime.fromisoformat(text)
    except ValueError:
        return None
    return value if value.tzinfo else value.replace(tzinfo=dt.timezone.utc)


class _Job(NamedTuple):
    """別のスレッドでする仕事を 1 つと、そのあとにすること。"""

    # 待っているあいだに見せる文。
    text: str
    work: Work
    then: Callable[[Any], None]
    # 落とす大きさ（バイト）。落とすのでなければ 0。
    size: int = 0
    # 「もう一度」で、これではなく、前の仕事からやり直すとき。
    again: _Job | None = None


class _Task(QtCore.QThread):
    """時間のかかる仕事を、画面を止めずにする。`requestInterruption` を呼ぶと、すぐに、何も知らせずに終わる。"""

    progressed = QtCore.Signal(object, object)
    succeeded = QtCore.Signal(object, object)
    failed = QtCore.Signal(object, object)

    def __init__(self, work: Work, parent: QtCore.QObject) -> None:
        super().__init__(parent)
        self._work = work

    def run(self) -> None:
        try:
            with Client(self.isInterruptionRequested, updates.policy().proxy) as client:
                result = self._work(client, lambda done: self.progressed.emit(self, done))
        except Cancelled:
            return
        except UpdateProblem as problem:
            self.failed.emit(self, problem)
        except Exception as error:
            # ここで落ちると、利用者には「何も起きない」としか見えない。
            _LOG.exception("the update failed unexpectedly")
            self.failed.emit(self, UpdateProblem("unexpected", repr(error)))
        else:
            self.succeeded.emit(self, result)


class UpdateManager(QtCore.QObject):
    # ウィンドウの下に出す文が変わった（空なら消す）。
    notice = QtCore.Signal(str)

    def __init__(
        self,
        context: AppContext,
        parent: QtWidgets.QWidget | None = None,
        printing: Callable[[], bool] = lambda: False,
    ) -> None:
        super().__init__(parent)
        self._context = context
        self._parent = parent
        self._printing = printing
        self._job: _Job | None = None
        self._task: _Task | None = None
        # 利用者が頼んだ仕事か。違うあいだは、画面を出さない。
        self._asked = False
        self._dialog: UpdateWaitDialog | None = None
        # この流れの中で、最後に入力してもらったもの（プロキシと、名前とパスワード）。
        self._typed: tuple[str, Login] | None = None
        self._notice: Callable[[], str] = lambda: ""
        self._timer = QtCore.QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.check_on_startup)
        self._second_try_left = True

    # ---- 始まり ----

    def check_on_startup(self) -> None:
        """起動したときと、そのあと 1 日ごと。"""
        self._check_again_in(CHECK_EVERY)
        if self._tell_outcome():
            return
        if self._context.settings.update_check_enabled and updates.policy().check:
            self.check_for_updates()

    def _tell_outcome(self) -> bool:
        """インストーラーに任せて閉じたあとなら、入ったかどうかを知らせて True。"""
        wanted = self._context.settings.installing_update
        if not wanted:
            return False
        self._save(installing_update="")
        if is_newer(wanted, __version__):
            self._asked = True
            self._job = self._search()
            self._explain(UpdateProblem("setup", update_setup.last_lines(self._setup_log())))
        else:
            self._set_notice(lambda: t("update_notice_done_fmt", version=__version__))
        return True

    def _check_again_in(self, wait: dt.timedelta) -> None:
        self._timer.start(int(wait.total_seconds() * 1000))

    def check_for_updates(self, manual: bool = False) -> None:
        """`manual` は、利用者がメニューから頼んだとき。結果を必ず画面で知らせる。"""
        if self._asked:
            # もう、その続きの画面が開いている。
            return
        if not updates.policy().check:
            QtWidgets.QMessageBox.information(self._parent, t("title_update"), t("msg_update_managed"))
            return
        self._asked = manual
        if self._task is None:
            self._run(self._search())
        elif manual:
            # 黙って動いていた仕事の、続きを見せる。
            self._show_wait()

    def retranslate(self) -> None:
        self.notice.emit(self._notice())

    # ---- 仕事を 1 つ動かす ----

    def _run(self, job: _Job) -> None:
        self._job = job
        self._task = _Task(job.work, self)
        self._task.progressed.connect(self._on_progress)
        self._task.succeeded.connect(self._on_success)
        self._task.failed.connect(self._on_failure)
        self._task.finished.connect(self._task.deleteLater)
        self._task.start()
        if self._asked:
            self._show_wait()

    def _show_wait(self) -> None:
        self._dialog = UpdateWaitDialog(self._job.text, self._parent)
        self._dialog.rejected.connect(self._cancel)
        self._dialog.show()
        if self._job.size:
            self._dialog.explain_silence(t("update_waiting_first_byte"), SLOW_START)

    def _on_progress(self, task: _Task, done: int) -> None:
        if task is self._task and self._dialog is not None:
            size = self._job.size
            self._dialog.show_progress(f"{self._job.text}\n{done / 1e6:.1f} / {size / 1e6:.1f} MB", done, size)

    def _on_success(self, task: _Task, result: Any) -> None:
        # 中止したあとに届いた知らせは、捨てる。
        if task is self._task:
            self._end_wait()
            self._job.then(result)

    def _on_failure(self, task: _Task, problem: UpdateProblem) -> None:
        if task is self._task:
            self._end_wait()
            self._explain(problem)

    def _end_wait(self) -> None:
        self._task = None
        if self._dialog is not None:
            dialog, self._dialog = self._dialog, None
            # accept なので、中止（rejected）にはならない。
            dialog.accept()
            dialog.deleteLater()

    def _cancel(self) -> None:
        self._task.requestInterruption()
        self._end_wait()
        self._finish()

    def _finish(self) -> None:
        self._asked = False
        self._typed = None

    # ---- 探す ----

    def _search(self) -> _Job:
        return _Job(t("update_checking"), self._find, self._found)

    def _find(self, client: Client, _progress: updates.Progress) -> tuple[updates.Source, Update]:
        source = updates.current_source()
        update = updates.published_update(source, client, self._newest_seen())
        if not is_newer(update.version, __version__):
            # 前に落としたインストーラーは、もう要らない。
            updates.clear(self._folder())
        return source, update

    def _newest_seen(self) -> str:
        """これまでに見た、いちばん新しい版（いま動いているものも含む）。"""
        before = self._context.settings.newest_update_seen
        return before if is_newer(before, __version__) else __version__

    def _folder(self) -> Path:
        return self._context.data_dir / "updates"

    def _found(self, found: tuple[updates.Source, Update]) -> None:
        source, update = found
        self._second_try_left = True
        settings = self._context.settings
        until = _read_time(settings.update_snooze_until)
        # 新しく見つかった版なら、前の版への「あとで」は関係ない。
        same = not is_newer(update.version, settings.newest_update_seen)
        asked_before = same and until is not None and until > _now()
        self._save(last_update_check=_write_time(_now()), newest_update_seen=update.version)
        published = dt.datetime.fromisoformat(update.published_at)
        date = published.date().isoformat()
        old = source.kept_by_company and _now() - published > dt.timedelta(days=OLD_SOURCE_DAYS)
        self._set_notice(lambda: t("update_notice_old_source_fmt", date=date) if old else "")
        self._typed = None
        if not is_newer(update.version, __version__):
            if self._asked:
                # どこを見て言っているのかも見せる（古い置き場を見ているのに「最新です」とだけ言わない）。
                text = t("msg_update_none", version=update.version, place=source.place, date=date)
                QtWidgets.QMessageBox.information(self._parent, t("title_update"), text)
            self._finish()
            return
        self._set_notice(lambda: t("update_notice_available_fmt", version=update.version))
        if self._asked:
            self._offer(source, update)
        elif not asked_before:
            if settings.auto_update_enabled and update_setup.installed_for():
                self._run(self._download_ahead(source, update))
            else:
                self._offer(source, update)

    def _offer(self, source: updates.Source, update: Update) -> None:
        if not self._asked and self._busy():
            return
        self._asked = True
        # 返事を待つ前に書く。落とせない・入れられないパソコンで、開くたびに同じ画面を出さないため。
        self._save(update_snooze_until=_write_time(_now() + ASK_AGAIN))
        if not UpdatePromptDialog.get_result(update, self._parent):
            self._finish()
        elif not update_setup.installed_for():
            # フォルダーごと写して使っているもの。インストーラーを始めても、これとは別のところに入ってしまう。
            QtGui.QDesktopServices.openUrl(QtCore.QUrl(updates.release_page(update.version)))
            self._finish()
        else:
            self._run(self._download(source, update, lambda path: self._install(source, update, path)))

    def _busy(self) -> bool:
        """利用者が、いま別のことをしているか。"""
        return self._printing() or QtWidgets.QApplication.activeModalWidget() is not None

    # ---- 落として入れる ----

    def _download(self, source: updates.Source, update: Update, then: Callable[[Path], None]) -> _Job:
        folder = self._folder()

        def work(client: Client, progress: updates.Progress) -> Path:
            return updates.download(update, source, client, folder, progress)

        return _Job(t("msg_update_downloading"), work, then, update.size)

    def _download_ahead(self, source: updates.Source, update: Update) -> _Job:
        """先に落としておき、すぐ入れられるようになってから聞く。落とせなくても、新しい版があることは知らせる。"""
        job = self._download(source, update, lambda _path: self._offer(source, update))

        def work(client: Client, progress: updates.Progress) -> Path | None:
            try:
                return job.work(client, progress)
            except UpdateProblem as problem:
                _LOG.warning("the update could not be downloaded ahead: %s", describe(problem))
                return None

        return job._replace(work=work)

    def _install(self, source: updates.Source, update: Update, path: Path) -> None:
        if self._printing():
            QtWidgets.QMessageBox.information(self._parent, t("title_update"), t("msg_update_printing"))
            self._finish()
            return
        text = t("msg_update_apply")
        if update_setup.installed_for() == update_setup.FOR_EVERYONE:
            text += "\n\n" + t("update_admin_hint")
        buttons = QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No
        if QtWidgets.QMessageBox.question(self._parent, t("title_update"), text, buttons) != QtWidgets.QMessageBox.Yes:
            self._finish()
            return

        def work(client: Client, _progress: updates.Progress) -> bool:
            return update_setup.start(update, path, self._setup_log(), client.stop_if_cancelled)

        # 始められなかったら、落としたものを確かめるところからやり直す。
        again = self._download(source, update, lambda path: self._install(source, update, path))
        self._run(_Job(t("update_starting_setup"), work, lambda ready: self._leave(update, ready), again=again))

    def _setup_log(self) -> Path:
        return self._context.log_path.with_name("setup.log")

    def _leave(self, update: Update, ready: bool) -> None:
        """インストーラーに任せて閉じる。管理者の許可を断られたとき（`ready` が False）は、何もしない。"""
        if ready:
            self._save(installing_update=update.version)
            QtWidgets.QApplication.quit()
        self._finish()

    # ---- うまくいかないとき ----

    def _explain(self, problem: UpdateProblem) -> None:
        _LOG.warning("the update failed: %s", describe(problem))
        if not self._asked:
            self._tell_quietly(problem)
            return
        if problem.kind == "proxy_login" and self._ask_login(problem):
            self._run(self._job)
            return
        dialog = UpdateProblemDialog(problem, self._parent, bool(updates.policy().source))
        dialog.exec()
        if dialog.retry:
            self._run(self._job.again or self._job)
        else:
            self._finish()

    def _ask_login(self, problem: UpdateProblem) -> bool:
        """Windows の画面で、プロキシのユーザー名とパスワードを聞く。やめたら False。"""
        window = int(self._parent.window().winId()) if self._parent else 0
        lines = [t("proxy_login_prompt_fmt", proxy=problem.proxy)]
        if problem.announced:
            lines.append(t("proxy_login_announced"))
        if problem.plain:
            lines.append(t("proxy_login_plain"))
        lines.append(t("proxy_login_hint"))
        # 「正しくありません」と添えるのは、同じプロキシに聞き返されたときだけ（サーバーごとに、別のプロキシを通る
        # 会社では、1 つ目に通ったあと、2 つ目にも聞かれる）。
        refused = self._typed[1] if self._typed and self._typed[0] == problem.proxy else None
        try:
            answer = proxy_login.ask(t("proxy_login_title"), "\n\n".join(lines), refused, window)
        except OSError:
            _LOG.exception("Windows could not ask for the proxy login")
            return False
        if answer is None:
            return False
        login, save = answer
        self._typed = problem.proxy, login
        proxy_login.remember(problem.proxy, login, save)
        return True

    def _tell_quietly(self, problem: UpdateProblem) -> None:
        if problem.kind in PASSING and self._second_try_left:
            self._second_try_left = False
            self._check_again_in(SECOND_TRY)
        last = _read_time(self._context.settings.last_update_check)
        if last is None:
            # 一度も確かめられていない。今日から数える。
            last = _now()
            self._save(last_update_check=_write_time(last))
        days = (_now() - last).days
        if problem.kind == "proxy_login":
            self._set_notice(lambda: t("update_notice_login"))
        elif days >= SILENT_DAYS:
            self._set_notice(lambda: t("update_notice_failing_fmt", days=days))

    # ---- 覚えておく・知らせる ----

    def _save(self, **values: str) -> None:
        """画面に出ている設定ではないので、変わったとは知らせない（知らせると、画面じゅうを作り直す）。"""
        with QtCore.QSignalBlocker(self._context):
            self._context.update_setting(**values)

    def _set_notice(self, text: Callable[[], str]) -> None:
        self._notice = text
        self.notice.emit(text())
