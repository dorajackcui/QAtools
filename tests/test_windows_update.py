from __future__ import annotations

from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from urllib.error import HTTPError

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QTabWidget

from qatools.windows_update import UpdateError, WindowsUpdate, launch_installer
from tools.header_aliases import HeaderAliasStore
from toolshub_gui import ToolshubApp


INSTALLER = b"example installer payload"
INSTALLER_NAME = "QAtools-v0.1.10-windows-x64-setup.exe"
RELEASE = {
    "tag_name": "v0.1.10",
    "draft": False,
    "prerelease": False,
    "assets": [
        {"name": "QAtools-v0.1.10-windows-x86-setup.exe", "state": "uploaded"},
        {"name": INSTALLER_NAME, "state": "uploaded", "size": len(INSTALLER), "digest": f"sha256:{sha256(INSTALLER).hexdigest()}"},
    ],
}


class WindowsUpdateTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.updater = WindowsUpdate("0.1.9", "x64", self.root / "cache")

    def test_release_check_compares_numeric_versions_and_matches_installer_architecture(self) -> None:
        with patch("qatools.windows_update._open_github", return_value=BytesIO(json.dumps(RELEASE).encode())) as open_github:
            release = self.updater.check()
        self.assertEqual(release.filename("x64"), INSTALLER_NAME)
        self.assertEqual(release.size, len(INSTALLER))
        open_github.assert_called_once_with(
            "https://api.github.com/repos/dorajackcui/QAtools/releases/latest", "application/vnd.github+json",
        )
        for changes in ({"tag_name": "v0.1.9"}, {"tag_name": "v0.1.8"}, {"draft": True}, {"prerelease": True}):
            with self.subTest(changes=changes):
                response = BytesIO(json.dumps(dict(RELEASE, **changes)).encode())
                with patch("qatools.windows_update._open_github", return_value=response):
                    self.assertIsNone(self.updater.check())

    def test_new_release_requires_matching_uploaded_asset_and_digest(self) -> None:
        for assets, message in (
            (RELEASE["assets"][:1], "适用的 Windows 安装包"),
            ([dict(RELEASE["assets"][1], digest=None)], "校验信息无效"),
            ([dict(RELEASE["assets"][1], state="new")], "适用的 Windows 安装包"),
        ):
            with self.subTest(assets=assets):
                response = BytesIO(json.dumps(dict(RELEASE, assets=assets)).encode())
                with patch("qatools.windows_update._open_github", return_value=response):
                    with self.assertRaisesRegex(UpdateError, message):
                        self.updater.check()

    def test_rate_limited_api_can_confirm_current_version_on_public_release_page(self) -> None:
        rate_limit = HTTPError("", 403, "Rate limit exceeded", {"X-RateLimit-Remaining": "0"}, BytesIO())
        page = BytesIO()
        page.geturl = lambda: "https://github.com/dorajackcui/QAtools/releases/tag/v0.1.9"
        with patch("qatools.windows_update._open_github", side_effect=[rate_limit, page]) as opener:
            self.assertIsNone(self.updater.check())
        self.assertEqual(opener.call_args.args, ("https://github.com/dorajackcui/QAtools/releases/latest", "text/html"))

    def test_rate_limited_api_reports_newer_version_without_making_it_downloadable(self) -> None:
        rate_limit = HTTPError("", 429, "Too many requests", {}, BytesIO())
        page = BytesIO()
        page.geturl = lambda: "https://github.com/dorajackcui/QAtools/releases/tag/v0.1.10"
        with patch("qatools.windows_update._open_github", side_effect=[rate_limit, page]):
            with self.assertRaisesRegex(UpdateError, r"v0\.1\.10.*校验信息"):
                self.updater.check()
        self.assertFalse(self.updater.cache_dir.exists())

    def test_rate_limited_api_does_not_treat_an_unrelated_page_as_current(self) -> None:
        rate_limit = HTTPError("", 403, "Rate limit exceeded", {"X-RateLimit-Remaining": "0"}, BytesIO())
        page = BytesIO()
        page.geturl = lambda: "https://github.com/another/QAtools/releases/tag/v0.1.9"
        with patch("qatools.windows_update._open_github", side_effect=[rate_limit, page]):
            with self.assertRaisesRegex(UpdateError, "GitHub 暂时限制更新检查"):
                self.updater.check()

    def test_invalid_download_can_be_retried_and_is_rechecked_before_launch(self) -> None:
        with patch("qatools.windows_update._open_github", return_value=BytesIO(json.dumps(RELEASE).encode())):
            release = self.updater.check()
        for content in (INSTALLER[:-1], b"!" * len(INSTALLER), INSTALLER + b"!"):
            with self.subTest(content=content):
                with patch("qatools.windows_update._open_github", return_value=BytesIO(content)):
                    with self.assertRaises(UpdateError):
                        self.updater.download(release)
                self.assertEqual(list(self.updater.cache_dir.iterdir()), [])
        with patch("qatools.windows_update._open_github", return_value=BytesIO(INSTALLER)) as open_github:
            self.updater.download(release)
        open_github.assert_called_once_with(
            f"https://github.com/dorajackcui/QAtools/releases/download/v0.1.10/{INSTALLER_NAME}", "application/octet-stream",
        )
        path = self.updater.prepare_installer(release)
        self.assertEqual(path.read_bytes(), INSTALLER)
        self.assertIn("ZoneId=3", Path(f"{path}:Zone.Identifier").read_text(encoding="ascii"))
        path.write_bytes(b"!" * len(INSTALLER))
        with self.assertRaisesRegex(UpdateError, "校验失败"):
            self.updater.prepare_installer(release)
        self.assertFalse(path.exists())

    def test_packaged_version_uses_build_manifest_including_version_override(self) -> None:
        (self.root / "VERSION.txt").write_text("QAtools 0.2.0-preview\nWindows x64\nGUI only\n", encoding="utf-8-sig")
        with patch("qatools.windows_update.sys.platform", "win32"), \
                patch("qatools.windows_update.sys.frozen", True, create=True), \
                patch("qatools.windows_update.sys.executable", str(self.root / "QAtools.exe")), \
                patch.dict(os.environ, {"LOCALAPPDATA": str(self.root)}):
            updater = WindowsUpdate.from_bundle()
        self.assertEqual(updater.version, "0.2.0-preview")
        self.assertEqual(updater.architecture, "x64")
        self.assertTrue(updater.is_newer("0.2.0"))

    def test_download_keeps_one_verified_installer_in_the_cache(self) -> None:
        self.updater.cache_dir.mkdir()
        old_package = self.updater.cache_dir / "QAtools-v0.1.9-windows-x64-setup.exe"
        old_package.write_bytes(b"previous installer")
        unrelated = self.updater.cache_dir / "notes.txt"
        unrelated.touch()
        with patch("qatools.windows_update._open_github", return_value=BytesIO(json.dumps(RELEASE).encode())):
            release = self.updater.check()
        with patch("qatools.windows_update._open_github", return_value=BytesIO(b"incomplete")):
            with self.assertRaises(UpdateError):
                self.updater.download(release)
        self.assertTrue(old_package.is_file())
        with patch("qatools.windows_update._open_github", return_value=BytesIO(INSTALLER)):
            self.updater.download(release)
        self.assertEqual({path.name for path in self.updater.cache_dir.iterdir()}, {INSTALLER_NAME, unrelated.name})

    def test_installer_is_opened_for_the_existing_installation_directory(self) -> None:
        install_dir = self.root / "Existing QAtools"
        package = self.updater.cache_dir / INSTALLER_NAME
        with patch("ctypes.WinDLL", create=True), patch("os.startfile", create=True) as startfile, \
                patch("qatools.windows_update.sys.executable", str(install_dir / "QAtools.exe")), patch.dict(os.environ):
            launch_installer(package)
        startfile.assert_called_once_with(
            str(package), "open", arguments=f'"/DIR={install_dir}" /NOCLOSEAPPLICATIONS /NORESTART',
            cwd=str(package.parent),
        )


class WindowsUpdateGuiTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self) -> None:
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        root = Path(temporary.name)
        self.settings = QSettings(str(root / "updates.ini"), QSettings.Format.IniFormat)
        self.updater = WindowsUpdate("0.1.9", "x64", root / "cache")
        self.window = ToolshubApp(show_window=False, header_alias_store=HeaderAliasStore(root / "aliases.json"))
        self.addCleanup(self.window.deleteLater)
        self.addCleanup(self.window.close)

    def _wait_for_update(self) -> None:
        for _ in range(100):
            if not self.window._updates.busy:
                return
            QTest.qWait(20)
        self.fail("Update did not complete")

    def test_automatic_download_in_settings_and_install_respects_workbook_tasks(self) -> None:
        # Settings may already exist when the frozen entry point enables updates.
        self.window.select_tool("settings")
        with patch("tools.qt_update.QSettings", return_value=self.settings):
            self.window.enable_windows_updates(self.updater, schedule=False)
        settings = self.window.tool_frames["settings"]
        tabs = settings.findChild(QTabWidget)
        self.assertEqual([tabs.tabText(index) for index in range(tabs.count())], ["表头别名", "导航栏", "更新"])
        self.assertTrue(tabs.widget(0).isAncestorOf(settings.save_button))
        self.assertIs(tabs.widget(1), settings.sidebar_tab)
        tab = tabs.widget(2)
        tabs.setCurrentWidget(tab)
        release_response = BytesIO(json.dumps(RELEASE).encode())
        with patch("qatools.windows_update._open_github", side_effect=[release_response, BytesIO(INSTALLER)]) as open_github:
            self.window._updates.check_if_due()
            self._wait_for_update()
            self.window._updates.check_if_due()
            self.assertEqual(open_github.call_count, 2)
        self.assertIn("已下载", tab.status.text())
        self.assertEqual(tab.update_button.text(), "退出并安装")
        self.assertIsNone(self.window.pending_installer)

        workflow = self.window.tool_frames["workflow"]
        with patch.object(workflow, "has_running_tasks", return_value=True), patch("toolshub_gui.show_warning") as warning:
            tab.update_button.click()
            self._wait_for_update()
        warning.assert_called_once()
        self.assertIsNone(self.window.pending_installer)
        tab.update_button.click()
        self._wait_for_update()
        self.assertEqual(self.window.pending_installer, self.updater.cache_dir / INSTALLER_NAME)

    def test_manual_check_with_auto_download_off_persists_across_restart(self) -> None:
        with patch("tools.qt_update.QSettings", return_value=self.settings):
            self.window.enable_windows_updates(self.updater, schedule=False)
        self.window.select_tool("settings")
        from tools.qt_update import UpdateTab

        tab = self.window.tool_frames["settings"].findChild(UpdateTab)
        tab.auto_download.setChecked(False)
        with patch("qatools.windows_update._open_github", return_value=BytesIO(json.dumps(RELEASE).encode())) as open_github:
            tab.check_button.click()
            self._wait_for_update()
        open_github.assert_called_once()
        self.assertIn("发现新版本", tab.status.text())
        self.assertEqual(tab.update_button.text(), "下载更新")
        self.settings.sync()

        from tools.qt_update import UpdateController

        reopened = QSettings(self.settings.fileName(), QSettings.Format.IniFormat)
        restored = UpdateController(self.updater, self.window, settings=reopened)
        self.assertFalse(restored.auto_download)
        self.assertEqual(restored.release.version, "0.1.10")
        self.assertFalse(restored.ready)
