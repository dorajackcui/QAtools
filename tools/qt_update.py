"""Settings tab and background checks for the Windows installer edition."""

from __future__ import annotations

from concurrent.futures import Future
from dataclasses import asdict
from pathlib import Path
from threading import Thread
import time

from PySide6.QtCore import QObject, QSettings, QTimer, Signal
from PySide6.QtWidgets import QCheckBox, QHBoxLayout, QLabel, QPushButton, QVBoxLayout, QWidget

from qatools.windows_update import Release, UpdateError, WindowsUpdate
from tools.qt_gui_common import muted_label, primary_button


class UpdateController(QObject):
    changed = Signal()
    install_requested = Signal(object)

    def __init__(self, updater: WindowsUpdate, parent: QObject, *, settings: QSettings | None = None) -> None:
        super().__init__(parent)
        self.updater = updater
        self.settings = settings if settings is not None else QSettings("QAtools", "QAtools")
        self.auto_download = self.settings.value("updates/autoDownload", True, type=bool)
        self._release_key = f"updates/release-{updater.architecture}"
        self.release = self._restore_release()
        self.busy = False
        self.ready = False
        self.status = "尚未检查更新。"
        if self.release is not None:
            self._show_release()
        self._closed = False
        self._check_timer = QTimer(self, interval=60 * 60 * 1000)
        self._check_timer.timeout.connect(self.check_if_due)
        self._worker_timer = QTimer(self, interval=100)

    def _restore_release(self) -> Release | None:
        saved = self.settings.value(self._release_key)
        if isinstance(saved, dict):
            try:
                release = Release.from_metadata(saved.get("version"), saved.get("size"), f"sha256:{saved.get('sha256')}")
                if self.updater.is_newer(release.version):
                    return release
            except UpdateError:
                pass
            self.settings.remove(self._release_key)
        return None

    def start(self) -> None:
        QTimer.singleShot(5000, self, self._check_after_start)
        self._check_timer.start()

    def _check_after_start(self) -> None:
        self.check_if_due()
        if self.auto_download and not self.ready:
            self.download_or_install()

    def stop(self) -> None:
        self._closed = True
        self._check_timer.stop()
        self._worker_timer.stop()

    def check_if_due(self) -> None:
        key = f"updates/lastCheck-{self.updater.architecture}"
        last_check = self.settings.value(key, 0, type=float)
        if not 0 <= time.time() - last_check < 24 * 60 * 60:
            self.check()

    def check(self) -> None:
        if self.busy or self._closed:
            return
        key = f"updates/lastCheck-{self.updater.architecture}"
        self.settings.setValue(key, time.time())
        self._run(self.updater.check, self._checked, "正在检查更新…")

    def _checked(self, release: Release | None) -> None:
        self.release = release
        if release is None:
            self.settings.remove(self._release_key)
            self.ready = False
            self.status = "当前已是最新版本。"
        else:
            self.settings.setValue(self._release_key, asdict(release))
            self._show_release()
            if self.auto_download and not self.ready:
                self.download_or_install()
                return
        self.changed.emit()

    def _show_release(self) -> None:
        self.ready = self.updater.has_download(self.release)
        version = self.release.version
        self.status = f"v{version} 已下载，可以安装。" if self.ready else f"发现新版本 v{version}。"

    def set_auto_download(self, enabled: bool) -> None:
        self.auto_download = enabled
        self.settings.setValue("updates/autoDownload", enabled)
        if enabled and self.release is not None and not self.ready and not self.busy:
            self.download_or_install()

    def download_or_install(self) -> None:
        release = self.release
        if release is None or self.busy or self._closed:
            return
        if self.ready:
            self._run(self.updater.prepare_installer, self._installer_prepared, "正在校验安装包…", release)
        else:
            self._run(self.updater.download, self._downloaded, f"正在下载 v{release.version}…", release)

    def _downloaded(self, _result: None) -> None:
        self._show_release()
        self.changed.emit()

    def _installer_prepared(self, path: Path) -> None:
        self._show_release()
        self.changed.emit()
        self.install_requested.emit(path)

    def _run(self, operation, completed, status: str, *args) -> None:
        self.busy = True
        self.status = status
        self.changed.emit()
        future = Future()

        def work() -> None:
            try:
                future.set_result(operation(*args))
            except Exception as exc:
                future.set_exception(exc)

        def collect() -> None:
            if not future.done():
                return
            self._worker_timer.stop()
            self._worker_timer.timeout.disconnect(collect)
            self.busy = False
            try:
                result = future.result()
            except (UpdateError, OSError) as exc:
                if self.release is not None:
                    self.ready = self.updater.has_download(self.release)
                self.status = str(exc) if isinstance(exc, UpdateError) else "无法读写更新文件，请检查本机存储后重试。"
                self.changed.emit()
            else:
                completed(result)

        # Closing QAtools can interrupt a download. The incomplete file is never offered for installation.
        self._worker_timer.timeout.connect(collect)
        Thread(target=work, name="qatools-update", daemon=True).start()
        self._worker_timer.start()


class UpdateTab(QWidget):
    def __init__(self, controller: UpdateController) -> None:
        super().__init__()
        self.controller = controller
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)
        layout.addWidget(QLabel(f"当前版本  v{controller.updater.version}"))
        self.auto_download = QCheckBox("自动下载更新")
        self.auto_download.setChecked(controller.auto_download)
        self.auto_download.toggled.connect(controller.set_auto_download)
        layout.addWidget(self.auto_download)

        self.status = muted_label(word_wrap=True)
        layout.addWidget(self.status)
        actions = QHBoxLayout()
        self.check_button = QPushButton("检查更新")
        self.check_button.clicked.connect(controller.check)
        self.update_button = primary_button("下载更新")
        self.update_button.clicked.connect(controller.download_or_install)
        actions.addWidget(self.check_button)
        actions.addWidget(self.update_button)
        actions.addStretch(1)
        layout.addLayout(actions)
        layout.addStretch(1)
        controller.changed.connect(self.refresh)
        self.refresh()

    def refresh(self) -> None:
        controller = self.controller
        self.status.setText(controller.status)
        self.check_button.setEnabled(not controller.busy)
        self.update_button.setEnabled(not controller.busy)
        self.update_button.setVisible(controller.release is not None)
        self.update_button.setText("退出并安装" if controller.ready else "下载更新")
