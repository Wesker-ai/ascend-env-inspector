#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""昇腾环境巡检工具：tkinter GUI / CLI / Excel / 单文件 HTML。

仅依赖 paramiko、openpyxl；打包使用 PyInstaller。所有生产代码保留在本文件，
新增检查项时继承 BaseCheck，并注册到 GENERAL_CHECKS、UBC_CHECKS 或参数面工厂。
"""
from __future__ import annotations

import argparse
import html
import json
import logging
import queue
import re
import socket
import sys
import threading
import time
import traceback
import unicodedata
from concurrent.futures import Future, ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field, replace
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Iterable, Optional, Sequence

import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

try:
    import paramiko
except ImportError:  # 允许仅生成模板时给出更友好的依赖提示
    paramiko = None  # type: ignore[assignment]


APP_NAME = "环境巡检工具"
APP_VERSION = "1.0.0"
DEFAULT_JOBS = 64
MIN_JOBS = 8
MAX_JOBS = 96
CONNECT_TIMEOUT = 8
COMMAND_TIMEOUT = 15
BANNER_TIMEOUT = 8
AUTH_TIMEOUT = 8
CRC_ERROR_THRESHOLD = 8
BASELINE_PORTS = frozenset({"400GUB1/17/9", "400GUB1/18/9", "MEth0/0/1"})
PARAM_1825_REQUIRED_UP = 16
PARAM_1825_NET_DEVS = frozenset(
    f"ens{port}f{lane}" for port in range(4) for lane in range(2)
)
PARAM_UBOE_REQUIRED_ITEMS = 12
EXCEL_CELL_LIMIT = 32767

STATUS_NORMAL = "正常"
STATUS_ABNORMAL = "异常"
STATUS_WARNING = "警告"
STATUS_UNCHECKED = "未检查"
STATUS_FAILED = "失败"
STATUS_ORDER = (
    STATUS_NORMAL,
    STATUS_ABNORMAL,
    STATUS_WARNING,
    STATUS_UNCHECKED,
    STATUS_FAILED,
)
STATUS_COLORS = {
    STATUS_NORMAL: "#D9EAD3",
    STATUS_ABNORMAL: "#F4CCCC",
    STATUS_WARNING: "#FFF2CC",
    STATUS_UNCHECKED: "#E7E6E6",
    STATUS_FAILED: "#F8CBAD",
}
STATUS_FOREGROUNDS = {
    STATUS_NORMAL: "#1E4620",
    STATUS_ABNORMAL: "#990000",
    STATUS_WARNING: "#7F6000",
    STATUS_UNCHECKED: "#666666",
    STATUS_FAILED: "#9C0006",
}
PLANE_GENERAL = "通用信息"
PLANE_UBC = "UBC平面"
PLANE_PARAM = "参数面"

CMD_HDK = "npu-smi info -t board -i 0"
CMD_NPU_HEALTH = "for i in $(seq 0 7); do npu-smi info -t health -i $i; done"
CMD_ROOTINFO_FILE = "cat /etc/hccl_rootinfo.json"
CMD_ROOTINFO_GENERATED = "mindcluster-tools rootinfo"
CMD_UBC_VERSION = "display startup"
CMD_RESET_COUNTERS = "reset interface counters"
CMD_INTERFACE_BRIEF = "display interface brief"
CMD_INTERFACE_INFO = "display interface info"
CMD_1825 = "hiroce5 gids"
CMD_UBOE = (
    "for i in $(seq 0 7); do "
    "hccn_tool -g -optical -i $i -optical_id 4; done"
)

LOGGER = logging.getLogger("ascend_env_inspector")
ResultCallback = Callable[["CheckResult"], None]


class InputError(ValueError):
    """输入工作簿格式或内容错误。"""


class CommandError(RuntimeError):
    """远程命令执行失败，保留已获得的回显。"""

    def __init__(self, message: str, output: str = "") -> None:
        super().__init__(message)
        self.output = output


@dataclass(frozen=True)
class Device:
    row_no: int
    seq: str
    os_ip: str
    os_username: str
    os_password: str = field(repr=False)
    front_ip: str = ""
    front_username: str = ""
    front_password: str = field(default="", repr=False)
    network: str = ""  # "", "1825", "UboE"


@dataclass
class CheckResult:
    device_id: int
    seq: str
    os_ip: str
    front_ip: str
    plane: str
    check_id: str
    item: str
    status: str
    conclusion: str
    detail: str
    command: str
    raw: str
    duration: float
    rule: str
    versions: dict[str, str] = field(default_factory=dict)

    @property
    def key(self) -> tuple[int, str]:
        return self.device_id, self.check_id


@dataclass(frozen=True)
class InterfaceBrief:
    name: str
    protocol: str
    in_errors: Optional[int]


@dataclass(frozen=True)
class LaneInfo:
    name: str
    real_lanes: int
    running_lanes: int
    online: bool


@dataclass(frozen=True)
class OverviewColumn:
    key: str
    title: str
    plane: str
    width: int


OVERVIEW_COLUMNS = (
    OverviewColumn("seq", "序号", "设备信息", 7),
    OverviewColumn("os_ip", "OS IP", "设备信息", 17),
    OverviewColumn("front_ip", "1213前台 IP", "设备信息", 17),
    OverviewColumn("hdk_version", "HDK版本", PLANE_GENERAL, 29),
    OverviewColumn("npu_health", "NPU告警", PLANE_GENERAL, 12),
    OverviewColumn("rootinfo", "rootinfo", PLANE_GENERAL, 12),
    OverviewColumn("ubc_version", "1213版本", PLANE_UBC, 26),
    OverviewColumn("crc_errors", "CRC误码率", PLANE_UBC, 12),
    OverviewColumn("lane_downgrade", "是否降lane", PLANE_UBC, 13),
    OverviewColumn("port_down", "是否端口down", PLANE_UBC, 15),
    OverviewColumn("parameter", "参数面", PLANE_PARAM, 16),
    OverviewColumn("conclusion", "结论", "结论", 12),
)
CHECK_ORDER = {column.key: index for index, column in enumerate(OVERVIEW_COLUMNS)}


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _normalise_header(value: Any) -> str:
    text = unicodedata.normalize("NFKC", _text(value)).lower()
    return re.sub(r"[\s_\-—/\\（）()\[\]【】:：]", "", text)


def _header_kind(value: Any) -> Optional[str]:
    header = _normalise_header(value)
    if not header:
        return None
    has_auth = "账号密码" in header or "帐号密码" in header or (
        "账号" in header and "密码" in header
    )
    if "序号" in header:
        return "seq"
    if "参数面" in header:
        return "network"
    if "1213" in header and "ip" in header:
        return "front_ip"
    if "1213" in header and has_auth:
        return "front_auth"
    if "os" in header and "ip" in header:
        return "os_ip"
    if "os" in header and has_auth:
        return "os_auth"
    return None


def _split_credential(value: str, row_no: int, label: str) -> tuple[str, str]:
    if "/" not in value:
        raise InputError(f"第 {row_no} 行{label}应为“用户名/密码”")
    username, password = value.split("/", 1)
    username, password = username.strip(), password.strip()
    if not username or not password:
        raise InputError(f"第 {row_no} 行{label}的用户名或密码为空")
    return username, password


def read_devices(path: str | Path) -> list[Device]:
    """按关键字读取表头，列顺序不限；密码仅在第一个斜杠处切分。"""
    source = Path(path)
    if not source.is_file():
        raise InputError(f"输入文件不存在：{source}")
    try:
        workbook = load_workbook(source, read_only=True, data_only=True)
    except Exception as exc:
        raise InputError(f"无法读取 Excel：{exc}") from exc
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        try:
            header_row = next(rows)
        except StopIteration as exc:
            raise InputError("Excel 为空，第一行必须是表头") from exc
        mapping: dict[str, int] = {}
        for index, value in enumerate(header_row):
            kind = _header_kind(value)
            if kind is None:
                continue
            if kind in mapping:
                raise InputError(f"表头重复识别为“{kind}”，请检查列名")
            mapping[kind] = index
        required = {"seq", "os_ip", "os_auth", "front_ip", "front_auth", "network"}
        missing = required - mapping.keys()
        if missing:
            names = {
                "seq": "序号",
                "os_ip": "os_ip",
                "os_auth": "os账号密码",
                "front_ip": "1213前台_ip",
                "front_auth": "1213前台账号密码",
                "network": "参数面组网",
            }
            raise InputError("缺少必需列：" + "、".join(names[item] for item in sorted(missing)))

        devices: list[Device] = []
        seen_ips: set[tuple[str, str]] = set()
        for row_no, row in enumerate(rows, start=2):
            values = [_text(row[index]) if index < len(row) else "" for index in range(len(header_row))]
            if not any(values):
                continue
            def column(kind: str) -> str:
                index = mapping[kind]
                return values[index] if index < len(values) else ""

            os_ip = column("os_ip")
            front_ip = column("front_ip")
            if not os_ip or not front_ip:
                raise InputError(f"第 {row_no} 行 os_ip 或 1213前台_ip 为空")
            os_username, os_password = _split_credential(
                column("os_auth"), row_no, "os账号密码"
            )
            front_username, front_password = _split_credential(
                column("front_auth"), row_no, "1213前台账号密码"
            )
            network_raw = column("network")
            if not network_raw:
                network = ""
            elif network_raw == "1825":
                network = "1825"
            elif network_raw.casefold() == "uboe":
                network = "UboE"
            else:
                raise InputError(
                    f"第 {row_no} 行参数面组网“{network_raw}”无效，仅支持 1825、UboE 或留空"
                )
            ip_pair = (os_ip, front_ip)
            if ip_pair in seen_ips:
                raise InputError(f"第 {row_no} 行设备 IP 组合重复：{os_ip} / {front_ip}")
            seen_ips.add(ip_pair)
            devices.append(
                Device(
                    row_no=row_no,
                    seq=column("seq") or str(row_no - 1),
                    os_ip=os_ip,
                    os_username=os_username,
                    os_password=os_password,
                    front_ip=front_ip,
                    front_username=front_username,
                    front_password=front_password,
                    network=network,
                )
            )
        if not devices:
            raise InputError("Excel 中没有待巡检设备")
        return devices
    finally:
        workbook.close()


def create_template(path: str | Path) -> Path:
    target = Path(path).expanduser().resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "待巡检环境信息"
    headers = ["序号", "os_ip", "os账号密码", "1213前台_ip", "1213前台账号密码", "参数面组网"]
    sheet.append(headers)
    examples = [
        [1, "192.0.2.10", "root/示例密码A", "192.0.2.110", "admin/示例密码B", "1825"],
        [2, "192.0.2.11", "root/示例密码A/可含斜杠", "192.0.2.111", "admin/示例密码B", "uboe"],
        [3, "192.0.2.12", "root/示例密码A", "192.0.2.112", "admin/示例密码B", ""],
    ]
    for row in examples:
        sheet.append(row)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    widths = [8, 20, 32, 20, 30, 16]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:F{sheet.max_row}"
    sheet.row_dimensions[1].height = 26
    validation = DataValidation(type="list", formula1='"1825,UboE"', allow_blank=True)
    validation.error = "仅支持 1825、UboE（不区分大小写）或留空"
    validation.errorTitle = "参数面组网无效"
    validation.prompt = "留空表示该设备不检查参数面"
    validation.promptTitle = "参数面组网"
    sheet.add_data_validation(validation)
    validation.add("F2:F1048576")
    sheet["F1"].comment = Comment("1825 或 UboE（大小写不敏感）；留空则参数面标为未检查。", APP_NAME)
    sheet["C1"].comment = Comment("按第一个 / 切分，密码自身可以包含 /。", APP_NAME)
    note = workbook.create_sheet("填写说明")
    notes = [
        "1. 第一张表第一行必须是表头，列顺序可以调整。",
        "2. 示例地址均为 TEST-NET 保留地址，请替换为实际设备信息。",
        "3. 账号密码格式为 用户名/密码；密码包含 / 时仍会完整保留。",
        "4. 参数面组网支持 1825、UboE（大小写不敏感）或留空。",
        "5. 请妥善保管包含真实密码的工作簿，不要把真实密码提交到代码仓库。",
    ]
    for line in notes:
        note.append([line])
    note.column_dimensions["A"].width = 100
    workbook.save(target)
    return target


class ParamikoSession:
    """一个设备任务独占一个连接；成功命令可缓存，reset 后清空缓存。"""

    def __init__(
        self,
        ip: str,
        username: str,
        password: str,
        connect_timeout: int = CONNECT_TIMEOUT,
        command_timeout: int = COMMAND_TIMEOUT,
    ) -> None:
        self.ip = ip
        self.username = username
        self.password = password
        self.connect_timeout = connect_timeout
        self.command_timeout = command_timeout
        self.client: Any = None
        self._cache: dict[str, str] = {}

    def connect(self) -> None:
        if paramiko is None:
            raise RuntimeError("缺少 paramiko，请先执行 pip install -r requirements.txt")
        client = paramiko.SSHClient()
        client.load_system_host_keys()
        # 巡检设备常为隔离网络中的动态设备；密码不会写入日志。
        client.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        try:
            client.connect(
                hostname=self.ip,
                username=self.username,
                password=self.password,
                timeout=self.connect_timeout,
                banner_timeout=BANNER_TIMEOUT,
                auth_timeout=AUTH_TIMEOUT,
                look_for_keys=False,
                allow_agent=False,
            )
        except Exception:
            client.close()
            raise
        self.client = client

    def run(self, command: str, use_cache: bool = True) -> str:
        if self.client is None:
            raise RuntimeError("SSH 尚未连接")
        if use_cache and command in self._cache:
            return self._cache[command]
        try:
            stdin, stdout, stderr = self.client.exec_command(
                command, timeout=self.command_timeout
            )
            if command.strip().lower() == CMD_RESET_COUNTERS:
                stdin.write("y\n")
                stdin.flush()
            output_bytes = stdout.read()
            error_bytes = stderr.read()
            exit_status = stdout.channel.recv_exit_status()
        except (socket.timeout, TimeoutError) as exc:
            raise CommandError(f"命令超时（{self.command_timeout} 秒）：{command}") from exc
        except Exception as exc:
            raise CommandError(f"命令执行失败：{command}；{exc}") from exc
        output = output_bytes.decode("utf-8", errors="replace")
        error = error_bytes.decode("utf-8", errors="replace")
        combined = output + (("\n" if output and error else "") + error if error else "")
        if exit_status != 0:
            raise CommandError(f"命令返回非零状态 {exit_status}：{command}", combined)
        if command.strip().lower() == CMD_RESET_COUNTERS:
            self._cache.clear()
        if use_cache:
            self._cache[command] = combined
        return combined

    def close(self) -> None:
        if self.client is not None:
            self.client.close()
            self.client = None
        self._cache.clear()


def _first_match(pattern: str, text: str, flags: int = re.I | re.M) -> Optional[str]:
    match = re.search(pattern, text, flags)
    return match.group(1).strip() if match else None


def _extract_json(text: str) -> Any:
    decoder = json.JSONDecoder()
    for index, char in enumerate(text):
        if char not in "[{":
            continue
        try:
            value, _ = decoder.raw_decode(text[index:])
            return value
        except json.JSONDecodeError:
            continue
    raise ValueError("回显中未找到有效 JSON")


def _json_differences(expected: Any, actual: Any, path: str = "$") -> list[str]:
    """递归逐项比较，字典键顺序不影响结果。"""
    if type(expected) is type(actual) and isinstance(expected, dict):
        differences: list[str] = []
        for key in sorted(set(expected) | set(actual), key=str):
            child = f"{path}.{key}"
            if key not in expected:
                differences.append(f"{child}：文件缺少，生成值={actual[key]!r}")
            elif key not in actual:
                differences.append(f"{child}：生成结果缺少，文件值={expected[key]!r}")
            else:
                differences.extend(_json_differences(expected[key], actual[key], child))
        return differences
    if type(expected) is type(actual) and isinstance(expected, list):
        differences = []
        if len(expected) != len(actual):
            differences.append(f"{path}：列表长度 {len(actual)} != {len(expected)}")
        for index, (left, right) in enumerate(zip(expected, actual)):
            differences.extend(_json_differences(right, left, f"{path}[{index}]"))
        return differences
    if type(expected) is not type(actual) or expected != actual:
        return [f"{path}：文件值={expected!r}，生成值={actual!r}"]
    return []


def _parse_int(value: str) -> Optional[int]:
    match = re.search(r"-?\d+", value.replace(",", ""))
    return int(match.group()) if match else None


def parse_interface_brief(output: str) -> list[InterfaceBrief]:
    """兼容标准表头与无表头回显；inErrors 优先按表头列定位。"""
    lines = [line.strip() for line in output.splitlines() if line.strip()]
    header: Optional[list[str]] = None
    protocol_index: Optional[int] = None
    error_index: Optional[int] = None
    parsed: list[InterfaceBrief] = []
    for line in lines:
        parts = line.split()
        lower = [part.lower() for part in parts]
        if "interface" in lower and "protocol" in lower and "inerrors" in lower:
            header = lower
            protocol_index = lower.index("protocol")
            error_index = lower.index("inerrors")
            continue
        if not re.match(r"^\S*(?:eth|ub|ge|meth|xgig|gig)\S*$", parts[0], re.I):
            continue
        if any(word in lower for word in ("interface", "protocol", "inerrors")):
            continue
        protocol = ""
        if protocol_index is not None and len(parts) > protocol_index:
            protocol = parts[protocol_index]
        elif len(parts) >= 3 and parts[1].lower() in {"up", "down"}:
            protocol = parts[2]
        in_errors: Optional[int] = None
        if error_index is not None and len(parts) > error_index:
            in_errors = _parse_int(parts[error_index])
        elif len(parts) >= 2:
            in_errors = _parse_int(parts[-2])
        parsed.append(InterfaceBrief(parts[0], protocol, in_errors))
    return parsed


def parse_lane_info(output: str) -> list[LaneInfo]:
    lines = [line.strip() for line in output.splitlines() if line.strip()]
    result: list[LaneInfo] = []
    header: Optional[list[str]] = None
    indices: dict[str, int] = {}
    for line in lines:
        parts = line.split()
        lower = [part.strip(":=").lower() for part in parts]
        if "interface" in lower and "running-lane-num" in lower and "real-lane-num" in lower:
            header = lower
            indices = {name: lower.index(name) for name in ("interface", "running-lane-num", "real-lane-num")}
            indices["protocol"] = lower.index("protocol") if "protocol" in lower else -1
            indices["status"] = lower.index("status") if "status" in lower else -1
            continue
        real_match = re.search(r"real-lane-num\s*[:=]?\s*(\d+)", line, re.I)
        running_match = re.search(r"running-lane-num\s*[:=]?\s*(\d+)", line, re.I)
        if real_match and running_match:
            name = parts[0]
            online = not bool(re.search(r"(?:protocol|status|link)?\s*[:=]?\s*down\b", line, re.I))
            result.append(LaneInfo(name, int(real_match.group(1)), int(running_match.group(1)), online))
            continue
        if header is None:
            continue
        try:
            name = parts[indices["interface"]]
            real = int(parts[indices["real-lane-num"]])
            running = int(parts[indices["running-lane-num"]])
        except (ValueError, IndexError):
            continue
        state_indices = [indices["protocol"], indices["status"]]
        states = [parts[index].lower() for index in state_indices if index >= 0 and len(parts) > index]
        online = "down" not in states
        result.append(LaneInfo(name, real, running, online))
    return result


def parse_1825_gids(output: str) -> list[tuple[str, str]]:
    rows: list[tuple[str, str]] = []
    header_indices: Optional[tuple[int, int]] = None
    for raw_line in output.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        parts = line.split()
        lower = [part.strip(":=").lower() for part in parts]
        if "net_dev" in lower and "link" in lower:
            header_indices = (lower.index("net_dev"), lower.index("link"))
            continue
        net = _first_match(r"\bnet_dev\s*[:=]?\s*(ens\S+)", line)
        link = _first_match(r"\blink\s*[:=]?\s*(\S+)", line)
        if net and link:
            rows.append((net.rstrip(","), link.rstrip(",")))
            continue
        if header_indices:
            net_index, link_index = header_indices
            if len(parts) > max(net_index, link_index) and parts[net_index].lower().startswith("ens"):
                rows.append((parts[net_index], parts[link_index]))
    return rows


def parse_uboe_bias(output: str) -> list[str]:
    values: list[str] = []
    for line in output.splitlines():
        if "bias lane" not in line.lower():
            continue
        parts = line.split()
        if len(parts) >= 10:
            values.append(parts[9])
    return values


class BaseCheck:
    """检查项插件基类：run 只负责判定，execute_check 统一计时和异常兜底。"""

    plane = ""
    check_id = ""
    item = ""
    rule = ""

    def command(self, device: Device) -> str:
        raise NotImplementedError

    def make_result(
        self,
        device: Device,
        status: str,
        conclusion: str,
        detail: str,
        command: str,
        raw: str,
        versions: Optional[dict[str, str]] = None,
    ) -> CheckResult:
        return CheckResult(
            device_id=device.row_no,
            seq=device.seq,
            os_ip=device.os_ip,
            front_ip=device.front_ip,
            plane=self.plane,
            check_id=self.check_id,
            item=self.item,
            status=status,
            conclusion=conclusion,
            detail=detail,
            command=command,
            raw=raw,
            duration=0.0,
            rule=self.rule,
            versions=versions or {},
        )

    def run(self, session: Any, device: Device) -> CheckResult:
        raise NotImplementedError


class HDKVersionCheck(BaseCheck):
    plane = PLANE_GENERAL
    check_id = "hdk_version"
    item = "通用信息-HDK版本"
    rule = "读取 npu-smi board 信息，提取 Software Version 与 Firmware Version；跨设备版本不一致时标黄警告。"

    def command(self, device: Device) -> str:
        return CMD_HDK

    def run(self, session: Any, device: Device) -> CheckResult:
        raw = session.run(CMD_HDK)
        software = _first_match(r"^\s*Software\s+Version\s*:\s*(\S+)\s*$", raw)
        firmware = _first_match(r"^\s*Firmware\s+Version\s*:\s*(\S+)\s*$", raw)
        if not software or not firmware:
            raise ValueError("未同时解析到 Software Version 和 Firmware Version")
        detail = f"Software Version={software}\nFirmware Version={firmware}"
        return self.make_result(
            device,
            STATUS_NORMAL,
            f"驱动 {software}，固件 {firmware}",
            detail,
            CMD_HDK,
            raw,
            {"software": software, "firmware": firmware},
        )


class NPUHealthCheck(BaseCheck):
    plane = PLANE_GENERAL
    check_id = "npu_health"
    item = "通用信息-NPU告警"
    rule = "依次检查 0~7 号 NPU；必须解析到 8 个 Health Status，且全部为 OK 才正常。"

    def command(self, device: Device) -> str:
        return CMD_NPU_HEALTH

    def run(self, session: Any, device: Device) -> CheckResult:
        raw = session.run(CMD_NPU_HEALTH)
        states = re.findall(r"Health\s+Status\s*:\s*([^\r\n]+)", raw, re.I)
        states = [state.strip() for state in states]
        if not states:
            raise ValueError("回显中没有 Health Status")
        abnormal = [f"NPU {index}={state}" for index, state in enumerate(states) if state.upper() != "OK"]
        normal = len(states) == 8 and not abnormal
        details = [f"NPU {index}={state}" for index, state in enumerate(states)]
        if len(states) != 8:
            details.append(f"仅解析到 {len(states)} 项，要求 8 项")
        return self.make_result(
            device,
            STATUS_NORMAL if normal else STATUS_ABNORMAL,
            "8 张卡 Health Status 全部 OK" if normal else f"健康项数量={len(states)}，非 OK={len(abnormal)}",
            "\n".join(details),
            CMD_NPU_HEALTH,
            raw,
        )


class RootInfoCheck(BaseCheck):
    plane = PLANE_GENERAL
    check_id = "rootinfo"
    item = "通用信息-rootinfo"
    rule = "递归比较 /etc/hccl_rootinfo.json 与 mindcluster-tools rootinfo 生成的 JSON；键顺序无关，所有键、值、数组逐项一致才正常。"

    def command(self, device: Device) -> str:
        return f"{CMD_ROOTINFO_FILE}\n{CMD_ROOTINFO_GENERATED}"

    def run(self, session: Any, device: Device) -> CheckResult:
        file_raw = session.run(CMD_ROOTINFO_FILE)
        generated_raw = session.run(CMD_ROOTINFO_GENERATED)
        file_json = _extract_json(file_raw)
        generated_json = _extract_json(generated_raw)
        differences = _json_differences(file_json, generated_json)
        raw = f"$ {CMD_ROOTINFO_FILE}\n{file_raw}\n\n$ {CMD_ROOTINFO_GENERATED}\n{generated_raw}"
        if differences:
            preview = "\n".join(differences[:100])
            if len(differences) > 100:
                preview += f"\n……另有 {len(differences) - 100} 项差异"
            return self.make_result(
                device,
                STATUS_ABNORMAL,
                f"rootinfo 存在 {len(differences)} 项差异",
                preview,
                self.command(device),
                raw,
            )
        return self.make_result(
            device, STATUS_NORMAL, "rootinfo JSON 逐项一致", "无差异", self.command(device), raw
        )


class UBCVersionCheck(BaseCheck):
    plane = PLANE_UBC
    check_id = "ubc_version"
    item = "UBC平面-1213版本"
    rule = "提取 Startup system software、Configured system software、Next startup system software；三处一致才正常，跨设备版本不一致时标黄警告。"

    def command(self, device: Device) -> str:
        return CMD_UBC_VERSION

    def run(self, session: Any, device: Device) -> CheckResult:
        raw = session.run(CMD_UBC_VERSION)
        startup = _first_match(r"^\s*Startup\s+system\s+software\s*:\s*(\S+)\s*$", raw)
        configured = _first_match(r"^\s*Configured\s+system\s+software\s*:\s*(\S+)\s*$", raw)
        next_startup = _first_match(r"^\s*Next\s+startup\s+system\s+software\s*:\s*(\S+)\s*$", raw)
        if not all((startup, configured, next_startup)):
            raise ValueError("未完整解析到 Startup / Configured / Next startup system software")
        versions = {"startup": startup or "", "configured": configured or "", "next": next_startup or ""}
        normal = startup == configured == next_startup
        detail = f"Startup={startup}\nConfigured={configured}\nNext startup={next_startup}"
        return self.make_result(
            device,
            STATUS_NORMAL if normal else STATUS_ABNORMAL,
            f"版本 {startup}" + ("，三处一致" if normal else "，三处不一致"),
            detail,
            CMD_UBC_VERSION,
            raw,
            versions,
        )


class CRCErrorsCheck(BaseCheck):
    plane = PLANE_UBC
    check_id = "crc_errors"
    item = "UBC平面-CRC误码率"
    rule = f"解析 display interface brief 的 inErrors；任何端口 inErrors > {CRC_ERROR_THRESHOLD} 判异常。启用可选 reset 时先清零计数器再采集。"

    def __init__(self, reset_counters: bool = False) -> None:
        self.reset_counters = reset_counters

    def command(self, device: Device) -> str:
        if self.reset_counters:
            return f"{CMD_RESET_COUNTERS}\n{CMD_INTERFACE_BRIEF}"
        return CMD_INTERFACE_BRIEF

    def run(self, session: Any, device: Device) -> CheckResult:
        reset_raw = ""
        if self.reset_counters:
            reset_raw = session.run(CMD_RESET_COUNTERS, use_cache=False)
        brief_raw = session.run(CMD_INTERFACE_BRIEF)
        rows = parse_interface_brief(brief_raw)
        if not rows:
            raise ValueError("未从 display interface brief 解析到端口")
        missing = [row.name for row in rows if row.in_errors is None]
        offenders = [row for row in rows if row.in_errors is not None and row.in_errors > CRC_ERROR_THRESHOLD]
        if missing:
            raise ValueError("以下端口缺少 inErrors：" + "、".join(missing))
        raw = (f"$ {CMD_RESET_COUNTERS}\n{reset_raw}\n\n" if self.reset_counters else "") + brief_raw
        detail_lines = [f"{row.name}: inErrors={row.in_errors}" for row in rows]
        return self.make_result(
            device,
            STATUS_ABNORMAL if offenders else STATUS_NORMAL,
            f"inErrors > {CRC_ERROR_THRESHOLD} 的端口 {len(offenders)} 个",
            "\n".join(detail_lines),
            self.command(device),
            raw,
        )


class LaneDowngradeCheck(BaseCheck):
    plane = PLANE_UBC
    check_id = "lane_downgrade"
    item = "UBC平面-是否有降lane"
    rule = "仅检查在线端口；running-lane-num != real-lane-num 判异常，明确为 down 的端口忽略。"

    def command(self, device: Device) -> str:
        return CMD_INTERFACE_INFO

    def run(self, session: Any, device: Device) -> CheckResult:
        raw = session.run(CMD_INTERFACE_INFO)
        rows = parse_lane_info(raw)
        online = [row for row in rows if row.online]
        if not online:
            raise ValueError("未解析到包含 running-lane-num / real-lane-num 的在线端口")
        offenders = [row for row in online if row.running_lanes != row.real_lanes]
        details = [
            f"{row.name}: running={row.running_lanes}, real={row.real_lanes}, online={row.online}"
            for row in rows
        ]
        return self.make_result(
            device,
            STATUS_ABNORMAL if offenders else STATUS_NORMAL,
            f"在线端口 {len(online)} 个，降 lane {len(offenders)} 个",
            "\n".join(details),
            CMD_INTERFACE_INFO,
            raw,
        )


class PortDownCheck(BaseCheck):
    plane = PLANE_UBC
    check_id = "port_down"
    item = "UBC平面-是否有端口down"
    rule = "除基线端口 " + "、".join(sorted(BASELINE_PORTS)) + " 外，任何 Protocol 为 down 均判异常。"

    def command(self, device: Device) -> str:
        return CMD_INTERFACE_BRIEF

    def run(self, session: Any, device: Device) -> CheckResult:
        raw = session.run(CMD_INTERFACE_BRIEF)
        rows = parse_interface_brief(raw)
        if not rows:
            raise ValueError("未从 display interface brief 解析到端口")
        offenders = [
            row for row in rows
            if row.name not in BASELINE_PORTS and row.protocol.casefold() == "down"
        ]
        ignored = [row.name for row in rows if row.name in BASELINE_PORTS and row.protocol.casefold() == "down"]
        details = [f"{row.name}: Protocol={row.protocol or '未解析'}" for row in rows]
        if ignored:
            details.append("已忽略基线 down 端口：" + "、".join(ignored))
        return self.make_result(
            device,
            STATUS_ABNORMAL if offenders else STATUS_NORMAL,
            f"非基线 down 端口 {len(offenders)} 个",
            "\n".join(details),
            CMD_INTERFACE_BRIEF,
            raw,
        )


class Parameter1825Check(BaseCheck):
    plane = PLANE_PARAM
    check_id = "parameter"
    item = "参数面-1825"
    rule = (
        "hiroce5 gids 每行 net_dev 必须属于 ens0f0~ens3f1，link 必须全部为 up，"
        f"且 up 数量等于 {PARAM_1825_REQUIRED_UP}。"
    )

    def command(self, device: Device) -> str:
        return CMD_1825

    def run(self, session: Any, device: Device) -> CheckResult:
        raw = session.run(CMD_1825)
        rows = parse_1825_gids(raw)
        if not rows:
            raise ValueError("未从 hiroce5 gids 解析到 net_dev / link")
        bad_devices = [net for net, _ in rows if net not in PARAM_1825_NET_DEVS]
        up_count = sum(1 for _, link in rows if link.casefold() == "up")
        bad_links = [f"{net}={link}" for net, link in rows if link.casefold() != "up"]
        normal = (
            len(rows) == PARAM_1825_REQUIRED_UP
            and up_count == PARAM_1825_REQUIRED_UP
            and not bad_devices
            and not bad_links
        )
        details = [f"{net}: link={link}" for net, link in rows]
        details.append(f"总行数={len(rows)}，up={up_count}，非法 net_dev={len(bad_devices)}")
        return self.make_result(
            device,
            STATUS_NORMAL if normal else STATUS_ABNORMAL,
            f"net_dev/link 共 {len(rows)} 行，up={up_count}",
            "\n".join(details),
            CMD_1825,
            raw,
            {"network": "1825"},
        )


class ParameterUboECheck(BaseCheck):
    plane = PLANE_PARAM
    check_id = "parameter"
    item = "参数面-UboE"
    rule = (
        "对 0~7 号 NPU 查询 optical_id 4；Bias Lane 行第 10 列必须全部为 Normal，"
        f"且共 {PARAM_UBOE_REQUIRED_ITEMS} 项。"
    )

    def command(self, device: Device) -> str:
        return CMD_UBOE

    def run(self, session: Any, device: Device) -> CheckResult:
        raw = session.run(CMD_UBOE)
        values = parse_uboe_bias(raw)
        if not values:
            raise ValueError("未解析到至少 10 列的 Bias Lane 行")
        abnormal = [f"第 {index} 项={value}" for index, value in enumerate(values, 1) if value.casefold() != "normal"]
        normal = len(values) == PARAM_UBOE_REQUIRED_ITEMS and not abnormal
        details = [f"Bias Lane {index}: {value}" for index, value in enumerate(values, 1)]
        return self.make_result(
            device,
            STATUS_NORMAL if normal else STATUS_ABNORMAL,
            f"Bias Lane 共 {len(values)} 项，非 Normal={len(abnormal)}",
            "\n".join(details),
            CMD_UBOE,
            raw,
            {"network": "UboE"},
        )


GENERAL_CHECKS: tuple[BaseCheck, ...] = (HDKVersionCheck(), NPUHealthCheck(), RootInfoCheck())


def ubc_checks(reset_counters: bool) -> tuple[BaseCheck, ...]:
    return (
        UBCVersionCheck(),
        CRCErrorsCheck(reset_counters),
        LaneDowngradeCheck(),
        PortDownCheck(),
    )


def parameter_check(network: str) -> Optional[BaseCheck]:
    if network == "1825":
        return Parameter1825Check()
    if network == "UboE":
        return ParameterUboECheck()
    return None


def skipped_parameter_result(device: Device) -> CheckResult:
    return CheckResult(
        device_id=device.row_no,
        seq=device.seq,
        os_ip=device.os_ip,
        front_ip=device.front_ip,
        plane=PLANE_PARAM,
        check_id="parameter",
        item="参数面-未配置组网",
        status=STATUS_UNCHECKED,
        conclusion="参数面组网留空，未检查",
        detail="在 Excel 的参数面组网列填写 1825 或 UboE 后启用对应检查。",
        command="",
        raw="",
        duration=0.0,
        rule="参数面组网留空时不执行参数面命令。",
        versions={"network": ""},
    )


def execute_check(check: BaseCheck, session: Any, device: Device) -> CheckResult:
    started = time.perf_counter()
    try:
        result = check.run(session, device)
    except CommandError as exc:
        result = check.make_result(
            device,
            STATUS_FAILED,
            "命令执行失败",
            str(exc),
            check.command(device),
            exc.output,
        )
    except Exception as exc:
        result = check.make_result(
            device,
            STATUS_FAILED,
            "检查执行或解析失败",
            f"{type(exc).__name__}: {exc}",
            check.command(device),
            "",
        )
        LOGGER.debug("检查项异常堆栈：%s %s", device.os_ip, check.item, exc_info=True)
    result.duration = round(time.perf_counter() - started, 3)
    return result


def _cancelled_result(check: BaseCheck, device: Device) -> CheckResult:
    return check.make_result(
        device,
        STATUS_UNCHECKED,
        "任务已取消",
        "用户停止巡检，本项未执行。",
        check.command(device),
        "",
    )


def apply_version_consistency(results: list[CheckResult]) -> list[CheckResult]:
    """只提升成功版本项为警告，不覆盖已有异常/失败；返回发生变化的副本。"""
    hdk = [result for result in results if result.check_id == "hdk_version" and result.versions]
    ubc = [result for result in results if result.check_id == "ubc_version" and result.versions]
    hdk_mismatch = (
        len({item.versions.get("software", "") for item in hdk}) > 1
        or len({item.versions.get("firmware", "") for item in hdk}) > 1
    )
    ubc_mismatch = len({item.versions.get("startup", "") for item in ubc}) > 1
    changed: list[CheckResult] = []
    for index, result in enumerate(results):
        mismatch = (result.check_id == "hdk_version" and hdk_mismatch) or (
            result.check_id == "ubc_version" and ubc_mismatch
        )
        if not mismatch or result.status not in {STATUS_NORMAL, STATUS_WARNING}:
            continue
        note = "多台设备驱动/固件版本不一致" if result.check_id == "hdk_version" else "多台设备 1213 Startup 版本不一致"
        updated = replace(
            result,
            status=STATUS_WARNING,
            conclusion=result.conclusion + "；" + note,
            detail=result.detail + "\n版本一致性提示：" + note,
        )
        results[index] = updated
        changed.append(updated)
    return changed


def sort_results(results: Iterable[CheckResult]) -> list[CheckResult]:
    return sorted(results, key=lambda item: (item.device_id, CHECK_ORDER.get(item.check_id, 999)))


class InspectionRunner:
    """每台设备提交 A=通用+参数、B=UBC 两个任务，线程池仅执行阻塞 SSH。"""

    def __init__(
        self,
        jobs: int = DEFAULT_JOBS,
        reset_counters: bool = False,
        session_factory: Callable[..., Any] = ParamikoSession,
    ) -> None:
        if not MIN_JOBS <= jobs <= MAX_JOBS:
            raise ValueError(f"并发数必须在 {MIN_JOBS}~{MAX_JOBS} 之间")
        self.jobs = jobs
        self.reset_counters = reset_counters
        self.session_factory = session_factory
        self.cancel_event = threading.Event()

    def cancel(self) -> None:
        self.cancel_event.set()

    def _connection_failure(self, check: BaseCheck, device: Device, exc: Exception) -> CheckResult:
        return check.make_result(
            device,
            STATUS_FAILED,
            "SSH 连接失败",
            f"{type(exc).__name__}: {exc}",
            check.command(device),
            "",
        )

    def _run_task(
        self,
        device: Device,
        task_kind: str,
        callback: Optional[ResultCallback],
    ) -> list[CheckResult]:
        started = time.perf_counter()
        if task_kind == "A":
            checks: list[BaseCheck] = list(GENERAL_CHECKS)
            selected_parameter = parameter_check(device.network)
            if selected_parameter:
                checks.append(selected_parameter)
            ip, username, password = device.os_ip, device.os_username, device.os_password
        else:
            checks = list(ubc_checks(self.reset_counters))
            ip, username, password = device.front_ip, device.front_username, device.front_password

        results: list[CheckResult] = []
        if task_kind == "A" and not device.network:
            skipped = skipped_parameter_result(device)
            results.append(skipped)
            if callback:
                callback(skipped)

        if self.cancel_event.is_set():
            for check in checks:
                cancelled = _cancelled_result(check, device)
                results.append(cancelled)
                if callback:
                    callback(cancelled)
            return results

        session = self.session_factory(ip, username, password)
        try:
            try:
                session.connect()
            except Exception as exc:
                elapsed = round(time.perf_counter() - started, 3)
                for check in checks:
                    failed = self._connection_failure(check, device, exc)
                    failed.duration = elapsed
                    results.append(failed)
                    if callback:
                        callback(failed)
                return results

            for check in checks:
                if self.cancel_event.is_set():
                    result = _cancelled_result(check, device)
                else:
                    result = execute_check(check, session, device)
                results.append(result)
                if callback:
                    callback(result)
        finally:
            session.close()
        return results

    def run(
        self,
        devices: Sequence[Device],
        callback: Optional[ResultCallback] = None,
    ) -> list[CheckResult]:
        self.cancel_event.clear()
        results: list[CheckResult] = []
        future_context: dict[Future[list[CheckResult]], tuple[Device, str]] = {}
        with ThreadPoolExecutor(max_workers=self.jobs, thread_name_prefix="inspect") as pool:
            for device in devices:
                for task_kind in ("A", "B"):
                    future = pool.submit(self._run_task, device, task_kind, callback)
                    future_context[future] = (device, task_kind)
            for future in as_completed(future_context):
                device, task_kind = future_context[future]
                try:
                    results.extend(future.result())
                except Exception as exc:  # 理论上由 execute_check 兜底，这里保证整批不中断
                    LOGGER.exception("设备任务未捕获异常：%s %s", device.os_ip, task_kind)
                    checks = list(GENERAL_CHECKS) if task_kind == "A" else list(ubc_checks(self.reset_counters))
                    if task_kind == "A":
                        selected = parameter_check(device.network)
                        if selected:
                            checks.append(selected)
                    for check in checks:
                        failed = self._connection_failure(check, device, exc)
                        failed.conclusion = "任务内部失败"
                        results.append(failed)
                        if callback:
                            callback(failed)
        for updated in apply_version_consistency(results):
            if callback:
                callback(updated)
        return sort_results(results)


def results_by_device(results: Iterable[CheckResult]) -> dict[int, dict[str, CheckResult]]:
    grouped: dict[int, dict[str, CheckResult]] = {}
    for result in results:
        grouped.setdefault(result.device_id, {})[result.check_id] = result
    return grouped


def result_display_text(result: Optional[CheckResult]) -> str:
    if result is None:
        return "待巡检"
    code = "OK" if result.status in {STATUS_NORMAL, STATUS_WARNING} else (
        "未检查" if result.status == STATUS_UNCHECKED else "NOK"
    )
    if result.check_id == "hdk_version" and result.versions:
        return f"SW {result.versions.get('software', '?')} / FW {result.versions.get('firmware', '?')}"
    if result.check_id == "ubc_version" and result.versions:
        return result.versions.get("startup", code)
    if result.check_id == "parameter":
        network = result.versions.get("network", "")
        return f"{network} {code}" if network else STATUS_UNCHECKED
    return code


def device_conclusion(device_results: dict[str, CheckResult]) -> str:
    statuses = {result.status for result in device_results.values()}
    if STATUS_ABNORMAL in statuses:
        return STATUS_ABNORMAL
    if STATUS_FAILED in statuses:
        return STATUS_FAILED
    if STATUS_WARNING in statuses:
        return STATUS_WARNING
    if STATUS_UNCHECKED in statuses or len(device_results) < 8:
        return STATUS_UNCHECKED
    return STATUS_NORMAL if statuses == {STATUS_NORMAL} else STATUS_UNCHECKED


def version_consistency_note(device_results: dict[str, CheckResult]) -> str:
    notes: list[str] = []
    for check_id in ("hdk_version", "ubc_version"):
        result = device_results.get(check_id)
        if result and result.status == STATUS_WARNING and "不一致" in result.conclusion:
            notes.append("HDK驱动/固件不一致" if check_id == "hdk_version" else "1213版本不一致")
    return "；".join(notes)


def _excel_text(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    text = ILLEGAL_CHARACTERS_RE.sub("", value)
    if text.startswith(("=", "+", "-", "@")):
        text = "'" + text
    if len(text) > EXCEL_CELL_LIMIT:
        text = text[: EXCEL_CELL_LIMIT - 30] + "\n……[超出 Excel 单元格上限，已截断]"
    return text


def _style_excel_header(sheet: Any, row: int, start: int, end: int) -> None:
    fill = PatternFill("solid", fgColor="1F4E78")
    for column in range(start, end + 1):
        cell = sheet.cell(row, column)
        cell.fill = fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _group_spans(columns: Sequence[OverviewColumn]) -> list[tuple[str, int, int]]:
    spans: list[tuple[str, int, int]] = []
    start = 0
    while start < len(columns):
        plane = columns[start].plane
        end = start
        while end + 1 < len(columns) and columns[end + 1].plane == plane:
            end += 1
        spans.append((plane, start + 1, end + 1))
        start = end + 1
    return spans


def export_excel(devices: Sequence[Device], results: Sequence[CheckResult], path: str | Path) -> Path:
    target = Path(path).expanduser().resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    overview = workbook.active
    overview.title = "巡检总览"
    grouped = results_by_device(results)
    columns = list(OVERVIEW_COLUMNS)
    spans = _group_spans(columns)
    for plane, start, end in spans:
        overview.cell(1, start, plane)
        if end > start:
            overview.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
    conclusion_column = len(columns) + 1
    note_column = len(columns) + 2
    overview.cell(1, conclusion_column, "设备结论")
    overview.cell(1, note_column, "一致性")
    for index, column in enumerate(columns, start=1):
        overview.cell(2, index, column.title)
    overview.cell(2, conclusion_column, "结论")
    overview.cell(2, note_column, "版本一致性提示")
    _style_excel_header(overview, 1, 1, note_column)
    _style_excel_header(overview, 2, 1, note_column)
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for row_index, device in enumerate(devices, start=3):
        per_device = grouped.get(device.row_no, {})
        conclusion = device_conclusion(per_device)
        for column_index, column in enumerate(columns, start=1):
            if column.key == "seq":
                value: Any = device.seq
                status = ""
            elif column.key == "os_ip":
                value = device.os_ip
                status = ""
            elif column.key == "front_ip":
                value = device.front_ip
                status = ""
            elif column.key == "conclusion":
                value = conclusion
                status = conclusion
            else:
                check_result = per_device.get(column.key)
                value = result_display_text(check_result)
                status = check_result.status if check_result else STATUS_UNCHECKED
            cell = overview.cell(row_index, column_index, _excel_text(value))
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
            if status:
                cell.fill = PatternFill("solid", fgColor=STATUS_COLORS[status].lstrip("#"))
                cell.font = Font(color=STATUS_FOREGROUNDS[status].lstrip("#"))
        note = version_consistency_note(per_device)
        note_cell = overview.cell(row_index, note_column, _excel_text(note))
        note_cell.alignment = Alignment(vertical="center", wrap_text=True)
        note_cell.border = border
        if note:
            note_cell.fill = PatternFill("solid", fgColor=STATUS_COLORS[STATUS_WARNING].lstrip("#"))
        conclusion_cell = overview.cell(row_index, conclusion_column)
        conclusion_cell.border = border
        overview.row_dimensions[row_index].height = 40

    for index, column in enumerate(columns, start=1):
        overview.column_dimensions[get_column_letter(index)].width = column.width
    overview.column_dimensions[get_column_letter(note_column)].width = 28
    overview.freeze_panes = "D3"
    overview.auto_filter.ref = f"A2:{get_column_letter(note_column)}{overview.max_row}"
    overview.sheet_view.showGridLines = False

    details = workbook.create_sheet("检查明细")
    detail_headers = ["序号", "OS IP", "1213前台 IP", "平面", "检查项", "状态", "结论", "详情", "命令", "耗时(秒)"]
    details.append(detail_headers)
    _style_excel_header(details, 1, 1, len(detail_headers))
    for result in sort_results(results):
        details.append([
            _excel_text(result.seq), _excel_text(result.os_ip), _excel_text(result.front_ip),
            result.plane, result.item, result.status, _excel_text(result.conclusion),
            _excel_text(result.detail), _excel_text(result.command), result.duration,
        ])
        row = details.max_row
        for column in range(1, len(detail_headers) + 1):
            details.cell(row, column).alignment = Alignment(vertical="top", wrap_text=True)
        details.cell(row, 6).fill = PatternFill("solid", fgColor=STATUS_COLORS[result.status].lstrip("#"))
        details.cell(row, 6).font = Font(color=STATUS_FOREGROUNDS[result.status].lstrip("#"), bold=True)
    detail_widths = [8, 18, 18, 13, 27, 10, 45, 70, 65, 12]
    for index, width in enumerate(detail_widths, start=1):
        details.column_dimensions[get_column_letter(index)].width = width
    details.freeze_panes = "A2"
    details.auto_filter.ref = f"A1:J{details.max_row}"

    raw_sheet = workbook.create_sheet("原始回显")
    raw_headers = ["序号", "OS IP", "1213前台 IP", "平面", "检查项", "状态", "命令", "原始回显", "耗时(秒)"]
    raw_sheet.append(raw_headers)
    _style_excel_header(raw_sheet, 1, 1, len(raw_headers))
    for result in sort_results(results):
        raw_sheet.append([
            _excel_text(result.seq), _excel_text(result.os_ip), _excel_text(result.front_ip),
            result.plane, result.item, result.status, _excel_text(result.command),
            _excel_text(result.raw), result.duration,
        ])
        row = raw_sheet.max_row
        for column in range(1, len(raw_headers) + 1):
            raw_sheet.cell(row, column).alignment = Alignment(vertical="top", wrap_text=True)
        raw_sheet.cell(row, 6).fill = PatternFill("solid", fgColor=STATUS_COLORS[result.status].lstrip("#"))
    raw_widths = [8, 18, 18, 13, 27, 10, 60, 100, 12]
    for index, width in enumerate(raw_widths, start=1):
        raw_sheet.column_dimensions[get_column_letter(index)].width = width
    raw_sheet.freeze_panes = "A2"
    raw_sheet.auto_filter.ref = f"A1:I{raw_sheet.max_row}"
    workbook.save(target)
    return target


def _html_cell(result: Optional[CheckResult]) -> str:
    status = result.status if result else STATUS_UNCHECKED
    css = {value: key for key, value in {
        "normal": STATUS_NORMAL, "abnormal": STATUS_ABNORMAL, "warning": STATUS_WARNING,
        "unchecked": STATUS_UNCHECKED, "failed": STATUS_FAILED,
    }.items()}[status]
    text = html.escape(result_display_text(result))
    return f'<td class="status {css}">{text}</td>'


def export_html(devices: Sequence[Device], results: Sequence[CheckResult], path: str | Path) -> Path:
    target = Path(path).expanduser().resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    grouped = results_by_device(results)
    generated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    status_counts = {status: sum(1 for result in results if result.status == status) for status in STATUS_ORDER}
    issue_devices = sum(
        1 for device in devices
        if any(result.status in {STATUS_ABNORMAL, STATUS_FAILED} for result in grouped.get(device.row_no, {}).values())
    )

    parts: list[str] = ["""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>环境巡检报告</title>
<style>
:root{--blue:#17365d;--line:#d5dce5;--muted:#607086}*{box-sizing:border-box}
body{font-family:"Microsoft YaHei","PingFang SC",Arial,sans-serif;margin:24px;color:#17202a;background:#f5f7fa}
header,section{background:#fff;border-radius:10px;padding:20px;margin-bottom:18px;box-shadow:0 2px 10px #17365d12}
h1{margin:0 0 8px;color:var(--blue)}h2{color:var(--blue);border-bottom:2px solid #e8edf3;padding-bottom:8px}.muted{color:var(--muted)}
.summary{display:flex;gap:10px;flex-wrap:wrap}.badge{padding:6px 12px;border-radius:16px;background:#edf1f5}.scroll{overflow:auto}table{border-collapse:collapse;width:100%;font-size:13px}th,td{border:1px solid var(--line);padding:7px 9px;text-align:left;vertical-align:top}th{background:var(--blue);color:white;position:sticky;top:0;z-index:1}.matrix th{text-align:center;white-space:nowrap}.matrix td{text-align:center}.status{font-weight:600}.normal{background:#d9ead3;color:#1e4620}.abnormal{background:#f4cccc;color:#900}.warning{background:#fff2cc;color:#7f6000}.unchecked{background:#e7e6e6;color:#666}.failed{background:#f8cbad;color:#9c0006}.version{white-space:pre-line}.detail-row.hidden{display:none}.controls{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:12px}input,select,button{font:inherit;padding:7px 10px;border:1px solid #b8c3cf;border-radius:5px}button{cursor:pointer;background:#edf3f8}details{border:1px solid var(--line);border-radius:6px;margin:8px 0;padding:8px 12px;background:#fff}summary{cursor:pointer;font-weight:600}pre{white-space:pre-wrap;overflow-wrap:anywhere;background:#111827;color:#e5e7eb;padding:14px;border-radius:6px;max-height:560px;overflow:auto;font:12px/1.5 Consolas,monospace}.command{background:#eef2f7;color:#17202a}.no-print{margin-left:auto}
@media print{body{background:#fff;margin:0;font-size:10px}header,section{box-shadow:none;padding:8px;margin:0 0 8px;break-inside:avoid}.no-print,.controls{display:none}pre{max-height:none;overflow:visible;white-space:pre-wrap}details{break-inside:avoid}th{position:static}.scroll{overflow:visible}a{color:inherit;text-decoration:none}}
</style></head><body>
<header><h1>环境巡检报告</h1><div class="muted">生成时间：""", html.escape(generated), """</div>
<div class="summary">"""]
    parts.append(f'<span class="badge">设备 {len(devices)} 台</span><span class="badge">异常/失败设备 {issue_devices} 台</span>')
    for status in STATUS_ORDER:
        parts.append(f'<span class="badge">{status} {status_counts[status]} 项</span>')
    parts.append("""</div></header>
<section><h2>巡检总览</h2><div class="scroll"><table class="matrix"><thead><tr>""")
    spans = _group_spans(list(OVERVIEW_COLUMNS))
    for plane, start, end in spans:
        parts.append(f'<th colspan="{end - start + 1}">{html.escape(plane)}</th>')
    parts.append('<th>一致性</th></tr><tr>')
    for column in OVERVIEW_COLUMNS:
        parts.append(f"<th>{html.escape(column.title)}</th>")
    parts.append("<th>版本一致性提示</th></tr></thead><tbody>")
    for device in devices:
        per_device = grouped.get(device.row_no, {})
        conclusion = device_conclusion(per_device)
        parts.append("<tr>")
        for column in OVERVIEW_COLUMNS:
            if column.key == "seq":
                parts.append(f"<td>{html.escape(device.seq)}</td>")
            elif column.key == "os_ip":
                parts.append(f"<td>{html.escape(device.os_ip)}</td>")
            elif column.key == "front_ip":
                parts.append(f"<td>{html.escape(device.front_ip)}</td>")
            elif column.key == "conclusion":
                css = {
                    STATUS_NORMAL: "normal", STATUS_ABNORMAL: "abnormal", STATUS_WARNING: "warning",
                    STATUS_UNCHECKED: "unchecked", STATUS_FAILED: "failed",
                }[conclusion]
                parts.append(f'<td class="status {css}">{conclusion}</td>')
            else:
                cell = _html_cell(per_device.get(column.key))
                if column.key in {"hdk_version", "ubc_version"}:
                    cell = cell.replace('class="status ', 'class="version status ')
                parts.append(cell)
        parts.append(f"<td>{html.escape(version_consistency_note(per_device))}</td></tr>")
    parts.append("""</tbody></table></div></section>
<section><h2>检查明细</h2><div class="controls no-print">
<input id="keyword" type="search" placeholder="设备 / 检查项 / 结论关键字" oninput="filterDetails()">
<select id="status" onchange="filterDetails()"><option value="">全部状态</option>
<option>正常</option><option>异常</option><option>警告</option><option>未检查</option><option>失败</option></select>
<button onclick="toggleRaw(true)">展开全部回显</button><button onclick="toggleRaw(false)">收起全部回显</button>
<button class="no-print" onclick="window.print()">打印 / 另存 PDF</button></div>
<div class="scroll"><table id="detailTable"><thead><tr><th>序号</th><th>OS IP</th><th>平面</th><th>检查项</th><th>状态</th><th>结论</th><th>详情</th><th>耗时(秒)</th></tr></thead><tbody>""")
    for result in sort_results(results):
        search = html.escape(" ".join((result.seq, result.os_ip, result.front_ip, result.item, result.conclusion, result.detail)).lower(), quote=True)
        css = {STATUS_NORMAL: "normal", STATUS_ABNORMAL: "abnormal", STATUS_WARNING: "warning", STATUS_UNCHECKED: "unchecked", STATUS_FAILED: "failed"}[result.status]
        parts.append(
            f'<tr class="detail-row" data-search="{search}" data-status="{result.status}">'
            f"<td>{html.escape(result.seq)}</td><td>{html.escape(result.os_ip)}</td>"
            f"<td>{html.escape(result.plane)}</td><td>{html.escape(result.item)}</td>"
            f'<td class="status {css}">{result.status}</td><td>{html.escape(result.conclusion)}</td>'
            f"<td>{html.escape(result.detail)}</td><td>{result.duration:.3f}</td></tr>"
        )
    parts.append("""</tbody></table></div></section><section><h2>原始回显</h2>""")
    for result in sort_results(results):
        title = f"{result.seq} | {result.os_ip} | {result.item} | {result.status}"
        parts.append(f"<details><summary>{html.escape(title)}（{result.duration:.3f}s）</summary>")
        parts.append(f"<p><b>判定规则：</b>{html.escape(result.rule)}</p><p><b>结论：</b>{html.escape(result.conclusion)}</p>")
        parts.append(f'<pre class="command">{html.escape(result.command or "（未执行命令）")}</pre>')
        parts.append(f"<pre>{html.escape(result.raw or '（无回显）')}</pre></details>")
    parts.append("""</section><script>
function filterDetails(){const k=document.getElementById('keyword').value.trim().toLowerCase();const s=document.getElementById('status').value;document.querySelectorAll('.detail-row').forEach(r=>{r.classList.toggle('hidden',!!(k&&!r.dataset.search.includes(k))||!!(s&&r.dataset.status!==s));});}
function toggleRaw(open){document.querySelectorAll('details').forEach(d=>d.open=open);}
window.addEventListener('beforeprint',()=>toggleRaw(true));
</script></body></html>""")
    target.write_text("".join(parts), encoding="utf-8")
    return target


def export_reports(
    devices: Sequence[Device], results: Sequence[CheckResult], outdir: str | Path, stem: Optional[str] = None
) -> tuple[Path, Path]:
    directory = Path(outdir).expanduser().resolve()
    directory.mkdir(parents=True, exist_ok=True)
    report_stem = stem or "巡检报告_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    excel_path = export_excel(devices, results, directory / f"{report_stem}.xlsx")
    html_path = export_html(devices, results, directory / f"{report_stem}.html")
    return excel_path, html_path


def launch_gui() -> int:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    class InspectorGUI:
        def __init__(self, root: Any) -> None:
            self.root = root
            self.root.title(f"{APP_NAME} v{APP_VERSION}")
            self.root.geometry("1480x860")
            self.root.minsize(1050, 650)
            self.events: queue.Queue[tuple[str, Any]] = queue.Queue()
            self.devices: list[Device] = []
            self.results: dict[tuple[int, str], CheckResult] = {}
            self.runner: Optional[InspectionRunner] = None
            self.running = False
            self.log_expanded = False
            self.drawer_visible = False
            self.overview_rows: dict[int, dict[str, Any]] = {}
            self.detail_order: list[str] = []

            self.input_var = tk.StringVar()
            self.jobs_var = tk.IntVar(value=DEFAULT_JOBS)
            self.reset_var = tk.BooleanVar(value=False)
            self.overview_filter_var = tk.StringVar(value="全部")
            self.detail_device_var = tk.StringVar(value="全部")
            self.detail_status_var = tk.StringVar(value="全部")
            self.detail_keyword_var = tk.StringVar()
            self.progress_var = tk.StringVar(value="请选择待巡检环境信息.xlsx")
            self.log_button_var = tk.StringVar(value="展开日志")

            self._build_controls(ttk)
            self._build_notebook(tk, ttk)
            self._build_log(tk, ttk)
            self.root.protocol("WM_DELETE_WINDOW", self._on_close)
            self.root.after(50, self._pump_events)

        def _build_controls(self, ttk: Any) -> None:
            controls = ttk.LabelFrame(self.root, text="巡检设置", padding=8)
            controls.pack(fill="x", padx=8, pady=(8, 4))
            controls.columnconfigure(1, weight=1)
            ttk.Label(controls, text="输入 Excel：").grid(row=0, column=0, sticky="w")
            ttk.Entry(controls, textvariable=self.input_var).grid(row=0, column=1, columnspan=5, sticky="ew", padx=4)
            self.browse_button = ttk.Button(controls, text="浏览…", command=self._browse)
            self.browse_button.grid(row=0, column=6, padx=3)
            self.template_button = ttk.Button(controls, text="生成示例模板", command=self._make_template)
            self.template_button.grid(row=0, column=7, padx=3)
            ttk.Label(controls, text="并发数：").grid(row=1, column=0, sticky="w", pady=(8, 0))
            self.jobs_spin = ttk.Spinbox(
                controls, from_=MIN_JOBS, to=MAX_JOBS, textvariable=self.jobs_var, width=8
            )
            self.jobs_spin.grid(row=1, column=1, sticky="w", padx=4, pady=(8, 0))
            ttk.Checkbutton(
                controls,
                text="允许 reset interface counters（默认只读）",
                variable=self.reset_var,
            ).grid(row=1, column=2, columnspan=2, sticky="w", pady=(8, 0))
            self.start_button = ttk.Button(controls, text="开始巡检", command=self._start)
            self.start_button.grid(row=1, column=4, padx=4, pady=(8, 0))
            self.stop_button = ttk.Button(controls, text="停止", command=self._stop, state="disabled")
            self.stop_button.grid(row=1, column=5, padx=4, pady=(8, 0))
            self.excel_button = ttk.Button(controls, text="导出 Excel", command=lambda: self._export("excel"), state="disabled")
            self.excel_button.grid(row=1, column=6, padx=3, pady=(8, 0))
            self.html_button = ttk.Button(controls, text="导出 HTML", command=lambda: self._export("html"), state="disabled")
            self.html_button.grid(row=1, column=7, padx=3, pady=(8, 0))
            ttk.Label(controls, textvariable=self.progress_var).grid(row=2, column=0, columnspan=6, sticky="w", pady=(8, 0))
            self.progress = ttk.Progressbar(controls, mode="determinate", maximum=100)
            self.progress.grid(row=2, column=6, columnspan=2, sticky="ew", padx=4, pady=(8, 0))

        def _build_notebook(self, tk: Any, ttk: Any) -> None:
            self.notebook = ttk.Notebook(self.root)
            self.notebook.pack(fill="both", expand=True, padx=8, pady=4)
            overview_tab = ttk.Frame(self.notebook)
            detail_tab = ttk.Frame(self.notebook)
            self.notebook.add(overview_tab, text="巡检总览")
            self.notebook.add(detail_tab, text="检查明细")
            self._build_overview(tk, ttk, overview_tab)
            self._build_details(tk, ttk, detail_tab)

        def _build_overview(self, tk: Any, ttk: Any, parent: Any) -> None:
            filter_bar = ttk.Frame(parent, padding=(4, 4))
            filter_bar.pack(fill="x")
            ttk.Label(filter_bar, text="结论筛选：").pack(side="left")
            selector = ttk.Combobox(
                filter_bar, textvariable=self.overview_filter_var, values=("全部", "仅异常", "仅正常"),
                state="readonly", width=10,
            )
            selector.pack(side="left")
            selector.bind("<<ComboboxSelected>>", lambda _event: self._apply_overview_filter())
            ttk.Label(filter_bar, text="点击检查单元格查看判定规则、命令和原始回显").pack(side="left", padx=16)

            self.overview_pane = ttk.Panedwindow(parent, orient="horizontal")
            self.overview_pane.pack(fill="both", expand=True)
            table_container = ttk.Frame(self.overview_pane)
            self.overview_pane.add(table_container, weight=1)

            self.header_canvas = tk.Canvas(table_container, height=58, highlightthickness=0, bg="#17365D")
            self.header_canvas.pack(fill="x", side="top")
            body_container = ttk.Frame(table_container)
            body_container.pack(fill="both", expand=True)
            self.body_canvas = tk.Canvas(body_container, highlightthickness=0, bg="white")
            y_scroll = ttk.Scrollbar(body_container, orient="vertical", command=self.body_canvas.yview)
            x_scroll = ttk.Scrollbar(body_container, orient="horizontal", command=self._xview_both)
            self.body_canvas.configure(yscrollcommand=y_scroll.set)
            self.body_canvas.grid(row=0, column=0, sticky="nsew")
            y_scroll.grid(row=0, column=1, sticky="ns")
            x_scroll.grid(row=1, column=0, sticky="ew")
            body_container.rowconfigure(0, weight=1)
            body_container.columnconfigure(0, weight=1)
            self.body_canvas.configure(xscrollcommand=lambda first, last: self._xscroll_changed(x_scroll, first, last))

            self.header_frame = tk.Frame(self.header_canvas, bg="#17365D")
            self.body_frame = tk.Frame(self.body_canvas, bg="white")
            self.header_canvas.create_window((0, 0), window=self.header_frame, anchor="nw")
            self.body_canvas.create_window((0, 0), window=self.body_frame, anchor="nw")
            self._make_fixed_header(tk)
            self.header_frame.bind("<Configure>", lambda _e: self.header_canvas.configure(scrollregion=self.header_canvas.bbox("all")))
            self.body_frame.bind("<Configure>", lambda _e: self.body_canvas.configure(scrollregion=self.body_canvas.bbox("all")))
            self.body_canvas.bind("<Enter>", lambda _e: self.body_canvas.bind_all("<MouseWheel>", self._mousewheel))
            self.body_canvas.bind("<Leave>", lambda _e: self.body_canvas.unbind_all("<MouseWheel>"))
            self._build_drawer(tk, ttk)

        def _make_fixed_header(self, tk: Any) -> None:
            for index, column in enumerate(OVERVIEW_COLUMNS):
                self.header_frame.grid_columnconfigure(index, minsize=column.width * 8)
                self.body_frame.grid_columnconfigure(index, minsize=column.width * 8)
            for plane, start, end in _group_spans(list(OVERVIEW_COLUMNS)):
                label = tk.Label(
                    self.header_frame, text=plane, bg="#17365D", fg="white", font=("Microsoft YaHei", 10, "bold"),
                    relief="solid", borderwidth=1,
                )
                label.grid(row=0, column=start - 1, columnspan=end - start + 1, sticky="nsew")
            for index, column in enumerate(OVERVIEW_COLUMNS):
                label = tk.Label(
                    self.header_frame, text=column.title, bg="#244A73", fg="white", width=column.width,
                    font=("Microsoft YaHei", 9, "bold"), relief="solid", borderwidth=1,
                )
                label.grid(row=1, column=index, sticky="nsew")
            self.header_frame.rowconfigure(0, minsize=28)
            self.header_frame.rowconfigure(1, minsize=30)

        def _build_drawer(self, tk: Any, ttk: Any) -> None:
            self.drawer = ttk.Frame(self.overview_pane, padding=10)
            top = ttk.Frame(self.drawer)
            top.pack(fill="x")
            self.drawer_title = ttk.Label(top, text="检查详情", font=("Microsoft YaHei", 12, "bold"))
            self.drawer_title.pack(side="left")
            ttk.Button(top, text="关闭", command=self._hide_drawer).pack(side="right")
            self.drawer_meta = ttk.Label(self.drawer, text="", wraplength=400, justify="left")
            self.drawer_meta.pack(fill="x", pady=6)
            ttk.Label(self.drawer, text="判定规则").pack(anchor="w")
            self.rule_text = tk.Text(self.drawer, height=5, wrap="word", state="disabled")
            self.rule_text.pack(fill="x", pady=(2, 8))
            ttk.Label(self.drawer, text="执行命令").pack(anchor="w")
            self.command_text = tk.Text(self.drawer, height=6, wrap="none", state="disabled", bg="#EEF2F7")
            self.command_text.pack(fill="x", pady=(2, 8))
            ttk.Label(self.drawer, text="原始回显").pack(anchor="w")
            self.raw_text = tk.Text(self.drawer, wrap="none", state="disabled", bg="#111827", fg="#E5E7EB")
            self.raw_text.pack(fill="both", expand=True, pady=(2, 0))

        def _build_details(self, tk: Any, ttk: Any, parent: Any) -> None:
            filters = ttk.Frame(parent, padding=5)
            filters.pack(fill="x")
            ttk.Label(filters, text="设备：").pack(side="left")
            self.detail_device_combo = ttk.Combobox(filters, textvariable=self.detail_device_var, width=25)
            self.detail_device_combo.pack(side="left", padx=(0, 8))
            ttk.Label(filters, text="状态：").pack(side="left")
            status_combo = ttk.Combobox(
                filters, textvariable=self.detail_status_var,
                values=("全部",) + STATUS_ORDER, state="readonly", width=9,
            )
            status_combo.pack(side="left", padx=(0, 8))
            ttk.Label(filters, text="关键字：").pack(side="left")
            keyword = ttk.Entry(filters, textvariable=self.detail_keyword_var, width=32)
            keyword.pack(side="left", fill="x", expand=True)
            self.detail_device_var.trace_add("write", lambda *_args: self._refresh_detail_visibility())
            self.detail_status_var.trace_add("write", lambda *_args: self._refresh_detail_visibility())
            self.detail_keyword_var.trace_add("write", lambda *_args: self._refresh_detail_visibility())

            tree_frame = ttk.Frame(parent)
            tree_frame.pack(fill="both", expand=True)
            columns = ("seq", "os_ip", "plane", "item", "status", "conclusion", "duration")
            self.detail_tree = ttk.Treeview(tree_frame, columns=columns, show="headings", selectmode="browse")
            headings = ("序号", "OS IP", "平面", "检查项", "状态", "结论", "耗时(秒)")
            widths = (65, 130, 90, 190, 70, 390, 80)
            for key, heading, width in zip(columns, headings, widths):
                self.detail_tree.heading(key, text=heading)
                self.detail_tree.column(key, width=width, stretch=(key == "conclusion"))
            scroll_y = ttk.Scrollbar(tree_frame, orient="vertical", command=self.detail_tree.yview)
            scroll_x = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.detail_tree.xview)
            self.detail_tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
            self.detail_tree.grid(row=0, column=0, sticky="nsew")
            scroll_y.grid(row=0, column=1, sticky="ns")
            scroll_x.grid(row=1, column=0, sticky="ew")
            tree_frame.rowconfigure(0, weight=1)
            tree_frame.columnconfigure(0, weight=1)
            for status in STATUS_ORDER:
                self.detail_tree.tag_configure(status, background=STATUS_COLORS[status], foreground=STATUS_FOREGROUNDS[status])
            self.detail_tree.bind("<<TreeviewSelect>>", self._show_detail_selection)
            self.detail_preview = tk.Text(parent, height=8, wrap="word", state="disabled", bg="#F7F8FA")
            self.detail_preview.pack(fill="x", padx=4, pady=4)

        def _build_log(self, tk: Any, ttk: Any) -> None:
            bar = ttk.Frame(self.root, padding=(8, 2))
            bar.pack(fill="x")
            ttk.Button(bar, textvariable=self.log_button_var, command=self._toggle_log).pack(side="left")
            self.log_frame = ttk.Frame(self.root, padding=(8, 0, 8, 6))
            self.log_text = tk.Text(self.log_frame, height=8, wrap="word", state="disabled", bg="#111827", fg="#D1D5DB")
            self.log_text.pack(fill="both", expand=True)

        def _browse(self) -> None:
            path = filedialog.askopenfilename(title="选择待巡检 Excel", filetypes=[("Excel 工作簿", "*.xlsx")])
            if path:
                self.input_var.set(path)

        def _make_template(self) -> None:
            path = filedialog.asksaveasfilename(
                title="保存示例模板", initialfile="待巡检环境信息.xlsx", defaultextension=".xlsx",
                filetypes=[("Excel 工作簿", "*.xlsx")],
            )
            if not path:
                return
            try:
                create_template(path)
                self.input_var.set(path)
                messagebox.showinfo(APP_NAME, f"示例模板已生成：\n{path}")
            except Exception as exc:
                messagebox.showerror(APP_NAME, str(exc))

        def _xview_both(self, *args: Any) -> None:
            self.body_canvas.xview(*args)
            self.header_canvas.xview(*args)

        def _xscroll_changed(self, scrollbar: Any, first: str, last: str) -> None:
            scrollbar.set(first, last)
            self.header_canvas.xview_moveto(first)

        def _mousewheel(self, event: Any) -> None:
            self.body_canvas.yview_scroll(int(-event.delta / 120), "units")

        @staticmethod
        def _set_text(widget: Any, text: str) -> None:
            widget.configure(state="normal")
            widget.delete("1.0", "end")
            widget.insert("1.0", text)
            widget.configure(state="disabled")

        def _toggle_log(self) -> None:
            self.log_expanded = not self.log_expanded
            if self.log_expanded:
                self.log_frame.pack(fill="both", expand=False)
                self.log_button_var.set("收起日志")
            else:
                self.log_frame.pack_forget()
                self.log_button_var.set("展开日志")

        def _log(self, message: str) -> None:
            timestamp = datetime.now().strftime("%H:%M:%S")
            self.events.put(("log", f"[{timestamp}] {message}"))

        def _append_log(self, message: str) -> None:
            self._set_text(self.log_text, self.log_text.get("1.0", "end-1c") + message + "\n")
            self.log_text.see("end")

        def _clear_run(self) -> None:
            self.results.clear()
            self.overview_rows.clear()
            self.detail_order.clear()
            for child in self.body_frame.winfo_children():
                child.destroy()
            for item in self.detail_tree.get_children():
                self.detail_tree.delete(item)
            self._hide_drawer()

        def _create_device_rows(self, tk: Any) -> None:
            normal_bg = "#FFFFFF"
            for row_index, device in enumerate(self.devices):
                widgets: dict[str, Any] = {}
                for column_index, column in enumerate(OVERVIEW_COLUMNS):
                    if column.key == "seq":
                        text = device.seq
                    elif column.key == "os_ip":
                        text = device.os_ip
                    elif column.key == "front_ip":
                        text = device.front_ip
                    else:
                        text = "待巡检"
                    label = tk.Label(
                        self.body_frame, text=text, width=column.width, height=2, bg=normal_bg,
                        relief="solid", borderwidth=1, font=("Microsoft YaHei", 9), wraplength=column.width * 8,
                    )
                    label.grid(row=row_index, column=column_index, sticky="nsew")
                    if column.key not in {"seq", "os_ip", "front_ip", "conclusion"}:
                        label.configure(cursor="hand2")
                        label.bind("<Button-1>", lambda _event, d=device.row_no, c=column.key: self._show_result(d, c))
                    widgets[column.key] = label
                self.overview_rows[device.row_no] = widgets
            values = ["全部"] + [f"{device.seq} | {device.os_ip}" for device in self.devices]
            self.detail_device_combo.configure(values=values)
            self.detail_device_var.set("全部")

        def _start(self) -> None:
            if self.running:
                return
            try:
                jobs = int(self.jobs_var.get())
                if not MIN_JOBS <= jobs <= MAX_JOBS:
                    raise ValueError(f"并发数必须为 {MIN_JOBS}~{MAX_JOBS}")
                devices = read_devices(self.input_var.get())
            except Exception as exc:
                messagebox.showerror(APP_NAME, str(exc))
                return
            import tkinter as tk
            self.devices = devices
            self._clear_run()
            self._create_device_rows(tk)
            self.running = True
            self.start_button.configure(state="disabled")
            self.stop_button.configure(state="normal")
            self.excel_button.configure(state="disabled")
            self.html_button.configure(state="disabled")
            self.progress.configure(maximum=len(devices) * 8, value=0)
            self.progress_var.set(f"0 / {len(devices) * 8} 项")
            self.runner = InspectionRunner(jobs=jobs, reset_counters=self.reset_var.get())
            self._log(f"开始巡检 {len(devices)} 台设备，并发 {jobs}，reset={'开启' if self.reset_var.get() else '关闭'}")

            def work() -> None:
                try:
                    final = self.runner.run(devices, callback=lambda result: self.events.put(("result", result))) if self.runner else []
                    self.events.put(("done", final))
                except Exception as exc:
                    self.events.put(("fatal", f"{type(exc).__name__}: {exc}\n{traceback.format_exc()}"))

            threading.Thread(target=work, name="gui-inspection", daemon=True).start()

        def _stop(self) -> None:
            if self.runner and self.running:
                self.runner.cancel()
                self.progress_var.set("正在停止；已执行的远程命令将在超时或返回后结束…")
                self.stop_button.configure(state="disabled")
                self._log("用户请求停止巡检")

        def _on_result(self, result: CheckResult) -> None:
            is_new = result.key not in self.results
            self.results[result.key] = result
            widgets = self.overview_rows.get(result.device_id, {})
            cell = widgets.get(result.check_id)
            if cell:
                cell.configure(
                    text=result_display_text(result), bg=STATUS_COLORS[result.status],
                    fg=STATUS_FOREGROUNDS[result.status],
                )
            per_device = {
                key: item for (device_id, key), item in self.results.items() if device_id == result.device_id
            }
            conclusion = device_conclusion(per_device)
            conclusion_cell = widgets.get("conclusion")
            if conclusion_cell:
                conclusion_cell.configure(text=conclusion, bg=STATUS_COLORS[conclusion], fg=STATUS_FOREGROUNDS[conclusion])
            item_id = f"{result.device_id}:{result.check_id}"
            values = (result.seq, result.os_ip, result.plane, result.item, result.status, result.conclusion, f"{result.duration:.3f}")
            if self.detail_tree.exists(item_id):
                self.detail_tree.item(item_id, values=values, tags=(result.status,))
            else:
                self.detail_tree.insert("", "end", iid=item_id, values=values, tags=(result.status,))
                self.detail_order.append(item_id)
            if is_new:
                self.progress.configure(value=len(self.results))
                self.progress_var.set(f"{len(self.results)} / {len(self.devices) * 8} 项")
            self._refresh_detail_visibility()
            self._apply_overview_filter()
            if result.status in {STATUS_ABNORMAL, STATUS_FAILED}:
                self._log(f"{result.os_ip} {result.item}：{result.status}；{result.conclusion}")

        def _device_matches(self, result: CheckResult) -> bool:
            selected_device = self.detail_device_var.get()
            selected_status = self.detail_status_var.get()
            keyword = self.detail_keyword_var.get().strip().casefold()
            if selected_status != "全部" and result.status != selected_status:
                return False
            if selected_device != "全部" and selected_device not in {result.seq, f"{result.seq} | {result.os_ip}"}:
                if selected_device.casefold() not in f"{result.seq} {result.os_ip} {result.front_ip}".casefold():
                    return False
            haystack = " ".join((result.seq, result.os_ip, result.front_ip, result.plane, result.item, result.conclusion, result.detail, result.command)).casefold()
            return not keyword or keyword in haystack

        def _refresh_detail_visibility(self) -> None:
            visible_index = 0
            for item_id in self.detail_order:
                key = self._key_from_item(item_id)
                if key not in self.results or not self.detail_tree.exists(item_id):
                    continue
                result = self.results[key]
                if not self._device_matches(result):
                    self.detail_tree.detach(item_id)
                    continue
                try:
                    self.detail_tree.index(item_id)
                    attached = True
                except tk.TclError:
                    attached = False
                if not attached:
                    self.detail_tree.reattach(item_id, "", visible_index)
                visible_index += 1

        @staticmethod
        def _key_from_item(item_id: str) -> tuple[int, str]:
            device_id, check_id = item_id.split(":", 1)
            return int(device_id), check_id

        def _apply_overview_filter(self) -> None:
            mode = self.overview_filter_var.get()
            for device_id, widgets in self.overview_rows.items():
                per_device = {key: item for (row_id, key), item in self.results.items() if row_id == device_id}
                conclusion = device_conclusion(per_device)
                visible = mode == "全部" or (
                    mode == "仅异常" and any(item.status in {STATUS_ABNORMAL, STATUS_FAILED} for item in per_device.values())
                ) or (mode == "仅正常" and conclusion == STATUS_NORMAL)
                for widget in widgets.values():
                    if visible:
                        widget.grid()
                    else:
                        widget.grid_remove()

        def _show_result(self, device_id: int, check_id: str) -> None:
            result = self.results.get((device_id, check_id))
            if result is None:
                return
            if not self.drawer_visible:
                self.overview_pane.add(self.drawer, weight=0)
                self.drawer_visible = True
            self.drawer_title.configure(text=result.item)
            self.drawer_meta.configure(
                text=f"设备：{result.seq} | {result.os_ip} | {result.front_ip}\n状态：{result.status}　耗时：{result.duration:.3f} 秒\n结论：{result.conclusion}\n详情：{result.detail}"
            )
            self._set_text(self.rule_text, result.rule)
            self._set_text(self.command_text, result.command or "（未执行命令）")
            self._set_text(self.raw_text, result.raw or "（无回显）")

        def _hide_drawer(self) -> None:
            if self.drawer_visible:
                self.overview_pane.forget(self.drawer)
                self.drawer_visible = False

        def _show_detail_selection(self, _event: Any = None) -> None:
            selected = self.detail_tree.selection()
            if not selected:
                return
            result = self.results.get(self._key_from_item(selected[0]))
            if result:
                text = (
                    f"{result.item} | {result.status}\n规则：{result.rule}\n命令：\n{result.command}\n"
                    f"原始回显：\n{result.raw or '（无回显）'}"
                )
                self._set_text(self.detail_preview, text)

        def _export(self, kind: str) -> None:
            if self.running or not self.results:
                return
            if kind == "excel":
                path = filedialog.asksaveasfilename(
                    title="导出 Excel 报告", initialfile="巡检报告.xlsx", defaultextension=".xlsx",
                    filetypes=[("Excel 工作簿", "*.xlsx")],
                )
            else:
                path = filedialog.asksaveasfilename(
                    title="导出单文件 HTML 报告", initialfile="巡检报告.html", defaultextension=".html",
                    filetypes=[("HTML 报告", "*.html")],
                )
            if not path:
                return
            devices = list(self.devices)
            results = sort_results(self.results.values())
            self._log(f"开始导出 {kind}：{path}")

            def work() -> None:
                try:
                    exported = export_excel(devices, results, path) if kind == "excel" else export_html(devices, results, path)
                    self.events.put(("exported", str(exported)))
                except Exception as exc:
                    self.events.put(("export_error", f"{type(exc).__name__}: {exc}"))

            threading.Thread(target=work, name="gui-export", daemon=True).start()

        def _pump_events(self) -> None:
            try:
                while True:
                    event, payload = self.events.get_nowait()
                    if event == "result":
                        self._on_result(payload)
                    elif event == "log":
                        self._append_log(payload)
                    elif event == "done":
                        self.running = False
                        self.start_button.configure(state="normal")
                        self.stop_button.configure(state="disabled")
                        self.excel_button.configure(state="normal")
                        self.html_button.configure(state="normal")
                        abnormal_devices = sum(
                            1 for device in self.devices
                            if any(item.status in {STATUS_ABNORMAL, STATUS_FAILED} for (device_id, _), item in self.results.items() if device_id == device.row_no)
                        )
                        self.progress_var.set(f"巡检完成：{len(self.results)} 项；异常/失败设备 {abnormal_devices} 台")
                        self._log(f"巡检完成，共 {len(self.results)} 项，异常/失败设备 {abnormal_devices} 台")
                    elif event == "fatal":
                        self.running = False
                        self.start_button.configure(state="normal")
                        self.stop_button.configure(state="disabled")
                        messagebox.showerror(APP_NAME, payload)
                        self._append_log(payload)
                    elif event == "exported":
                        self._append_log(f"报告已导出：{payload}")
                        messagebox.showinfo(APP_NAME, f"报告已导出：\n{payload}")
                    elif event == "export_error":
                        messagebox.showerror(APP_NAME, "导出失败：" + payload)
            except queue.Empty:
                pass
            self.root.after(50, self._pump_events)

        def _on_close(self) -> None:
            if self.running:
                if not messagebox.askyesno(APP_NAME, "巡检仍在运行，确定停止并退出吗？"):
                    return
                if self.runner:
                    self.runner.cancel()
            self.root.destroy()

    root = tk.Tk()
    InspectorGUI(root)
    root.mainloop()
    return 0


def build_argument_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=f"{APP_NAME} v{APP_VERSION}：无 --cli 时启动桌面界面。",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例：\n"
            "  python 环境巡检工具.py --make-template examples/待巡检环境信息.xlsx\n"
            "  python 环境巡检工具.py --cli --input 待巡检环境信息.xlsx --outdir 报告 --jobs 48 --no-reset\n"
            "退出码：0=无异常/失败，1=存在异常/失败或执行错误。"
        ),
    )
    parser.add_argument("--cli", action="store_true", help="使用命令行模式，不启动 GUI")
    parser.add_argument("--input", help="待巡检环境信息.xlsx")
    parser.add_argument("--outdir", help="报告和日志输出目录")
    parser.add_argument("--jobs", type=int, default=DEFAULT_JOBS, help=f"并发数 {MIN_JOBS}~{MAX_JOBS}，默认 {DEFAULT_JOBS}")
    reset_group = parser.add_mutually_exclusive_group()
    reset_group.add_argument("--reset", dest="reset", action="store_true", help="显式允许 reset interface counters")
    reset_group.add_argument("--no-reset", dest="reset", action="store_false", help="只读模式（默认），不执行 reset")
    parser.set_defaults(reset=False)
    parser.add_argument("--make-template", nargs="?", const="待巡检环境信息.xlsx", metavar="PATH", help="生成示例 Excel 模板后退出")
    parser.add_argument("--version", action="version", version=f"{APP_NAME} {APP_VERSION}")
    return parser


def _configure_cli_logging(outdir: Path) -> Path:
    outdir.mkdir(parents=True, exist_ok=True)
    log_path = outdir / ("巡检日志_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".log")
    LOGGER.setLevel(logging.INFO)
    LOGGER.propagate = False
    for handler in list(LOGGER.handlers):
        LOGGER.removeHandler(handler)
        handler.close()
    formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(threadName)s %(message)s")
    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    stream_handler = logging.StreamHandler()
    stream_handler.setFormatter(formatter)
    LOGGER.addHandler(file_handler)
    LOGGER.addHandler(stream_handler)
    return log_path


def run_cli(args: argparse.Namespace) -> int:
    if not args.input or not args.outdir:
        raise InputError("CLI 模式必须同时指定 --input 和 --outdir")
    outdir = Path(args.outdir).expanduser().resolve()
    log_path = _configure_cli_logging(outdir)
    started = time.perf_counter()
    try:
        devices = read_devices(args.input)
        LOGGER.info("读取设备 %s 台；并发=%s；reset=%s", len(devices), args.jobs, "开启" if args.reset else "关闭")
        LOGGER.info("日志文件：%s", log_path)
        completed: set[tuple[int, str]] = set()
        progress_lock = threading.Lock()

        def on_result(result: CheckResult) -> None:
            with progress_lock:
                is_new = result.key not in completed
                completed.add(result.key)
                if result.status in {STATUS_ABNORMAL, STATUS_FAILED, STATUS_WARNING}:
                    LOGGER.warning("%s %s [%s] %s", result.os_ip, result.item, result.status, result.conclusion)
                else:
                    LOGGER.info("%s %s [%s] %.3fs", result.os_ip, result.item, result.status, result.duration)
                if is_new and (len(completed) % 16 == 0 or len(completed) == len(devices) * 8):
                    LOGGER.info("进度：%s/%s", len(completed), len(devices) * 8)

        runner = InspectionRunner(jobs=args.jobs, reset_counters=args.reset)
        results = runner.run(devices, callback=on_result)
        excel_path, html_path = export_reports(devices, results, outdir)
        abnormal = sum(1 for result in results if result.status == STATUS_ABNORMAL)
        failed = sum(1 for result in results if result.status == STATUS_FAILED)
        warning = sum(1 for result in results if result.status == STATUS_WARNING)
        elapsed = time.perf_counter() - started
        LOGGER.info(
            "巡检完成：设备=%s，检查=%s，异常=%s，失败=%s，警告=%s，总耗时=%.2f 秒",
            len(devices), len(results), abnormal, failed, warning, elapsed,
        )
        LOGGER.info("Excel 报告：%s", excel_path)
        LOGGER.info("HTML 报告：%s", html_path)
        return 1 if abnormal or failed else 0
    except KeyboardInterrupt:
        LOGGER.error("用户中断巡检")
        return 1
    except Exception as exc:
        LOGGER.error("巡检失败：%s", exc)
        LOGGER.debug("完整堆栈：\n%s", traceback.format_exc())
        return 1


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_argument_parser()
    args = parser.parse_args(argv)
    if not MIN_JOBS <= args.jobs <= MAX_JOBS:
        parser.error(f"--jobs 必须在 {MIN_JOBS}~{MAX_JOBS} 之间")
    if args.make_template:
        try:
            target = create_template(args.make_template)
            print(f"示例模板已生成：{target}")
            return 0
        except Exception as exc:
            print(f"模板生成失败：{exc}", file=sys.stderr)
            return 1
    if args.cli:
        return run_cli(args)
    try:
        return launch_gui()
    except Exception as exc:
        # --noconsole 下没有控制台，尽量用系统对话框呈现启动错误。
        try:
            import tkinter as tk
            from tkinter import messagebox
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror(APP_NAME, f"启动失败：{type(exc).__name__}: {exc}")
            root.destroy()
        except Exception:
            print(f"启动失败：{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
