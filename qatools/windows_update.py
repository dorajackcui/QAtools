"""Discover and stage Windows installers from the QAtools GitHub Release."""

from __future__ import annotations

from dataclasses import dataclass
from hashlib import file_digest, sha256
from http.client import HTTPException
import json
import os
from pathlib import Path
import re
from subprocess import list2cmdline
import sys
from urllib.error import HTTPError
from urllib.parse import urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener


_REPOSITORY = "dorajackcui/QAtools"
_LATEST_RELEASE_URL = f"https://api.github.com/repos/{_REPOSITORY}/releases/latest"
_LATEST_RELEASE_PAGE = f"https://github.com/{_REPOSITORY}/releases/latest"
_VERSION = r"(?:0|[1-9][0-9]{0,8})(?:\.(?:0|[1-9][0-9]{0,8})){2}"
_ARCHITECTURES = {"x64", "x86"}
_CACHED_INSTALLER = re.compile(rf"QAtools-v{_VERSION}-windows-(?:x64|x86)-setup\.exe")
_CHUNK_SIZE = 256 * 1024
_METADATA_LIMIT = 1024 * 1024


class UpdateError(Exception):
    """An update error that can be displayed in Settings."""


def _version_key(version: str) -> tuple[int, int, int, bool]:
    match = re.fullmatch(rf"({_VERSION})(-[A-Za-z0-9][A-Za-z0-9._-]*)?", version)
    if not match:
        raise ValueError("Invalid QAtools version")
    major, minor, patch = map(int, match[1].split("."))
    return major, minor, patch, match[2] is None


@dataclass(frozen=True)
class Release:
    version: str
    size: int
    sha256: str

    @classmethod
    def from_metadata(cls, version: object, size: object, digest: object) -> Release:
        if (
            not isinstance(version, str) or not re.fullmatch(_VERSION, version)
            or type(size) is not int or size <= 0
            or not isinstance(digest, str) or not re.fullmatch(r"sha256:[a-fA-F0-9]{64}", digest)
        ):
            raise UpdateError("新版安装包的校验信息无效，请稍后重试。")
        return cls(version, size, digest.removeprefix("sha256:").lower())

    def filename(self, architecture: str) -> str:
        return f"QAtools-v{self.version}-windows-{architecture}-setup.exe"

    def url(self, architecture: str) -> str:
        return f"https://github.com/{_REPOSITORY}/releases/download/v{self.version}/{self.filename(architecture)}"


class _HttpsRedirectHandler(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        target = urlsplit(newurl)
        if target.scheme != "https" or target.hostname not in {
            "github.com", "api.github.com", "release-assets.githubusercontent.com", "objects.githubusercontent.com",
        }:
            raise UpdateError("GitHub 返回了无法验证的下载地址。")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def _open_github(url: str, accept: str):
    request = Request(url, headers={"User-Agent": "QAtools-Windows-Updater", "Accept": accept})
    return build_opener(_HttpsRedirectHandler()).open(request, timeout=15)


def _public_latest_version() -> str | None:
    """Read the version from GitHub's public Latest Release redirect."""
    try:
        with _open_github(_LATEST_RELEASE_PAGE, "text/html") as response:
            url = urlsplit(response.geturl())
    except HTTPError as exc:
        exc.close()
        return None
    except (OSError, HTTPException, UpdateError, ValueError):
        return None
    if url.scheme != "https" or url.netloc.lower() != "github.com":
        return None
    match = re.fullmatch(rf"/{re.escape(_REPOSITORY)}/releases/tag/v({_VERSION})", url.path, flags=re.IGNORECASE)
    return match[1] if match else None


class WindowsUpdate:
    def __init__(self, version: str, architecture: str, cache_dir: Path) -> None:
        self.version = version
        self.architecture = architecture
        self.cache_dir = cache_dir
        self._current_version = _version_key(version)
        if architecture not in _ARCHITECTURES:
            raise ValueError("Unsupported Windows installer architecture")

    @classmethod
    def from_bundle(cls) -> WindowsUpdate | None:
        """Use the version and architecture recorded by the Windows build."""
        if sys.platform != "win32" or not getattr(sys, "frozen", False):
            return None
        local_app_data = os.environ.get("LOCALAPPDATA")
        executable = Path(sys.executable)
        if not local_app_data or executable.name.casefold() != "qatools.exe":
            return None
        try:
            with executable.with_name("VERSION.txt").open(encoding="utf-8-sig") as manifest:
                version = manifest.readline().strip().removeprefix("QAtools ")
                architecture = manifest.readline().strip().removeprefix("Windows ")
            return cls(version, architecture, Path(local_app_data) / "QAtools" / "Updates")
        except (OSError, ValueError):
            return None

    def is_newer(self, version: str) -> bool:
        return _version_key(version) > self._current_version

    def check(self) -> Release | None:
        try:
            with _open_github(_LATEST_RELEASE_URL, "application/vnd.github+json") as response:
                payload = response.read(_METADATA_LIMIT + 1)
        except HTTPError as exc:
            exc.close()
            if exc.code == 404:
                return None
            if exc.code in (403, 429):
                public_version = _public_latest_version()
                if public_version is not None:
                    if not self.is_newer(public_version):
                        return None
                    raise UpdateError(f"发现新版本 v{public_version}，暂时无法读取安装包校验信息，请稍后重试。") from exc
                if exc.code == 429 or (exc.headers and exc.headers.get("X-RateLimit-Remaining") == "0"):
                    raise UpdateError("GitHub 暂时限制更新检查，请稍后重试。") from exc
            raise UpdateError("暂时无法检查更新，请稍后重试。") from exc
        except (OSError, HTTPException) as exc:
            raise UpdateError("无法连接 GitHub，请检查网络后重试。") from exc

        try:
            if len(payload) > _METADATA_LIMIT:
                raise ValueError("Release metadata is too large")
            data = json.loads(payload)
            if not isinstance(data, dict) or not isinstance(data.get("tag_name"), str):
                raise ValueError("Invalid release metadata")
        except ValueError as exc:
            raise UpdateError("GitHub 返回的版本信息无法读取，请稍后重试。") from exc

        tag = data["tag_name"]
        if data.get("draft") or data.get("prerelease") or not re.fullmatch(rf"v{_VERSION}", tag):
            return None
        version = tag[1:]
        if not self.is_newer(version):
            return None

        filename = f"QAtools-{tag}-windows-{self.architecture}-setup.exe"
        assets = data.get("assets")
        if isinstance(assets, list):
            for asset in assets:
                if isinstance(asset, dict) and asset.get("name") == filename and asset.get("state") == "uploaded":
                    return Release.from_metadata(version, asset.get("size"), asset.get("digest"))
        raise UpdateError(f"GitHub 上的 {tag} 尚未提供适用的 Windows 安装包。")

    def has_download(self, release: Release) -> bool:
        try:
            return (self.cache_dir / release.filename(self.architecture)).stat().st_size == release.size
        except OSError:
            return False

    def download(self, release: Release) -> None:
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        target = self.cache_dir / release.filename(self.architecture)
        partial = target.with_suffix(".part")
        digest = sha256()
        size = 0
        try:
            try:
                with _open_github(release.url(self.architecture), "application/octet-stream") as response:
                    with partial.open("wb") as output:
                        for chunk in iter(lambda: response.read(_CHUNK_SIZE), b""):
                            size += len(chunk)
                            if size > release.size:
                                raise UpdateError("下载的安装包大小不符，请重新下载。")
                            digest.update(chunk)
                            output.write(chunk)
            except (OSError, HTTPException) as exc:
                if isinstance(exc, HTTPError):
                    exc.close()
                raise UpdateError("安装包下载失败，请检查网络或本机存储后重试。") from exc
            if size != release.size or digest.hexdigest() != release.sha256:
                raise UpdateError("安装包校验失败，请重新下载。")
            # Keep the previous verified installer until the replacement is ready.
            for path in self.cache_dir.iterdir():
                if path != target and _CACHED_INSTALLER.fullmatch(path.name):
                    path.unlink(missing_ok=True)
            partial.replace(target)
        finally:
            self._remove_cached_file(partial)

    def prepare_installer(self, release: Release) -> Path:
        path = self.cache_dir / release.filename(self.architecture)
        try:
            with path.open("rb") as installer:
                valid = os.fstat(installer.fileno()).st_size == release.size
                valid = valid and file_digest(installer, "sha256").hexdigest() == release.sha256
        except FileNotFoundError as exc:
            raise UpdateError("找不到已下载的安装包，请重新下载。") from exc
        if not valid:
            self._remove_cached_file(path)
            raise UpdateError("安装包校验失败，请重新下载。")
        # Let Windows treat the unsigned installer as an Internet download.
        Path(f"{path}:Zone.Identifier").write_bytes(
            f"[ZoneTransfer]\r\nZoneId=3\r\nHostUrl={release.url(self.architecture)}\r\n".encode("ascii")
        )
        return path

    @staticmethod
    def _remove_cached_file(path: Path) -> None:
        try:
            path.unlink(missing_ok=True)
        except OSError:
            pass  # A running installer can keep a previous package locked.


def launch_installer(path: Path) -> None:
    """Open the normal Inno Setup wizard after the GUI has accepted shutdown."""
    import ctypes

    # Restore system DLL lookup for the external process started by PyInstaller.
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    if not kernel.SetDllDirectoryW(None):
        raise ctypes.WinError(ctypes.get_last_error())
    os.environ["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    installation_dir = Path(sys.executable).parent
    arguments = list2cmdline([f"/DIR={installation_dir}", "/NOCLOSEAPPLICATIONS", "/NORESTART"])
    os.startfile(str(path), "open", arguments=arguments, cwd=str(path.parent))
