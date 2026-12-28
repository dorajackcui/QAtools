"""Shared navigation catalog and per-user sidebar choices."""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path

from tools.header_aliases import default_header_aliases_path


@dataclass(frozen=True)
class ToolItem:
    key: str
    title: str
    visible_by_default: bool = True


@dataclass(frozen=True)
class ToolGroup:
    title: str
    tools: tuple[ToolItem, ...]


TOOL_GROUPS = (
    ToolGroup(
        title="常用流程",
        tools=(
            ToolItem(key="workflow", title="一键质量检查"),
            ToolItem(key="phraseloom", title="PhraseLoom", visible_by_default=False),
            ToolItem(key="content_sync", title="内容同步"),
        ),
    ),
    ToolGroup(
        title="文件与表格",
        tools=(
            ToolItem(key="compatibility", title="兼容性重存"),
            ToolItem(key="column_tools", title="列操作"),
            ToolItem(key="excel_batcher", title="Batch 拆分"),
            ToolItem(key="excel_merger", title="合并表格"),
            ToolItem(key="deep_replace", title="同名文件替换"),
            ToolItem(key="file_collector", title="文件提取"),
            ToolItem(key="file_grouping", title="文件分组"),
        ),
    ),
    ToolGroup(
        title="翻译辅助",
        tools=(
            ToolItem(key="french_nbsp", title="法语 NBSP 恢复", visible_by_default=False),
            ToolItem(key="untranslated_stats", title="未翻译统计"),
            ToolItem(key="xbench_report", title="Xbench QA 转换", visible_by_default=False),
        ),
    ),
)
SETTINGS_ITEM = ToolItem(key="settings", title="设置")
TOOLS = tuple(tool for group in TOOL_GROUPS for tool in group.tools)
DEFAULT_VISIBLE = frozenset(tool.key for tool in TOOLS if tool.visible_by_default)


class SidebarPreferences:
    def __init__(self, path: Path | None = None) -> None:
        self.path = path or default_header_aliases_path().with_name("sidebar.json")
        self.visible = DEFAULT_VISIBLE
        self.load_warning = ""
        try:
            payload = json.loads(self.path.read_text(encoding="utf-8"))
            if payload["version"] != 1 or not isinstance(payload["visible"], dict):
                raise ValueError
            # New tools inherit their own defaults, regardless of older saved choices.
            choices = {key: value for key, value in payload["visible"].items() if isinstance(value, bool)}
            self.visible = frozenset(
                tool.key for tool in TOOLS if choices.get(tool.key, tool.visible_by_default)
            )
        except FileNotFoundError:
            pass
        except (OSError, ValueError, KeyError, TypeError):
            self.load_warning = "无法读取导航栏设置，已使用默认选项。"

    def save(self, visible: frozenset[str]) -> None:
        choices = {tool.key: tool.key in visible for tool in TOOLS}
        self.path.parent.mkdir(parents=True, exist_ok=True)
        temporary = self.path.with_suffix(".json.tmp")
        try:
            temporary.write_text(json.dumps({"version": 1, "visible": choices}, indent=2) + "\n", encoding="utf-8")
            temporary.replace(self.path)
        except OSError:
            temporary.unlink(missing_ok=True)
            raise
        self.visible = visible
        self.load_warning = ""
