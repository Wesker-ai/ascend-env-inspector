# -*- coding: utf-8 -*-
from __future__ import annotations

import importlib.util
import json
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest import mock

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
MODULE_PATH = ROOT / "环境巡检工具.py"
SPEC = importlib.util.spec_from_file_location("ascend_env_inspector", MODULE_PATH)
assert SPEC and SPEC.loader
inspector = importlib.util.module_from_spec(SPEC)
sys.modules[SPEC.name] = inspector
SPEC.loader.exec_module(inspector)


HDK_OUTPUT = """NPU ID: 0
Software Version: 24.1.0
Firmware Version: 7.5.0
"""
HEALTH_OUTPUT = "\n".join(f"NPU ID: {i}\nHealth Status: OK" for i in range(8))
STARTUP_OUTPUT = """Startup system software: V200R021C10
Configured system software: V200R021C10
Next startup system software: V200R021C10
"""
BRIEF_OUTPUT = """Interface PHY Protocol InUti OutUti inErrors outErrors
400GUB1/1/1 up up 0% 0% 8 0
400GUB1/17/9 down down 0% 0% 0 0
400GUB1/18/9 down down 0% 0% 0 0
MEth0/0/1 up down 0% 0% 0 0
"""
LANE_OUTPUT = """400GUB1/1/1 protocol up real-lane-num 4 running-lane-num 4
400GUB1/2/1 protocol down real-lane-num 4 running-lane-num 1
"""
GIDS_OUTPUT = "net_dev link\n" + "\n".join(
    f"ens{index // 4}f{(index % 4) // 2} up" for index in range(16)
)
UBOE_OUTPUT = "\n".join(
    f"Bias Lane {index:02d} x x x x x x Normal" for index in range(12)
)
ROOTINFO = '{"npu": [0, 1], "network": {"name": "hccl"}, "enabled": true}'


class FakeSession:
    outputs = {
        inspector.CMD_HDK: HDK_OUTPUT,
        inspector.CMD_NPU_HEALTH: HEALTH_OUTPUT,
        inspector.CMD_ROOTINFO_FILE: ROOTINFO,
        inspector.CMD_ROOTINFO_GENERATED: '{"enabled":true,"network":{"name":"hccl"},"npu":[0,1]}',
        inspector.CMD_UBC_VERSION: STARTUP_OUTPUT,
        inspector.CMD_INTERFACE_BRIEF: BRIEF_OUTPUT,
        inspector.CMD_INTERFACE_INFO: LANE_OUTPUT,
        inspector.CMD_1825: GIDS_OUTPUT,
        inspector.CMD_UBOE: UBOE_OUTPUT,
    }
    instances = []

    def __init__(self, ip, username, password):
        self.ip = ip
        self.username = username
        self.password = password
        self.calls = []
        self.connected = False
        self.closed = False
        self.__class__.instances.append(self)

    def connect(self):
        self.connected = True

    def run(self, command, use_cache=True):
        self.calls.append(command)
        if command == inspector.CMD_RESET_COUNTERS:
            return "Are you sure? [Y/N] y"
        return self.outputs[command]

    def close(self):
        self.closed = True


def device(row=2, network="1825", seq="1"):
    return inspector.Device(
        row_no=row, seq=seq, os_ip=f"192.0.2.{row}", os_username="root", os_password="p/a",
        front_ip=f"198.51.100.{row}", front_username="admin", front_password="p", network=network,
    )


class InputAndTemplateTests(unittest.TestCase):
    def test_reordered_headers_and_password_with_slashes(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "input.xlsx"
            workbook = openpyxl.Workbook()
            sheet = workbook.active
            sheet.append(["参数面组网", "1213前台账号密码", "序号", "os账号密码", "1213前台_ip", "os_ip"])
            sheet.append(["uboe", "front/p/1", "A-1", "root/p/a/s/s", "198.51.100.1", "192.0.2.1"])
            workbook.save(path)
            devices = inspector.read_devices(path)
            self.assertEqual(len(devices), 1)
            self.assertEqual(devices[0].network, "UboE")
            self.assertEqual(devices[0].os_password, "p/a/s/s")
            self.assertEqual(devices[0].front_password, "p/1")
            self.assertEqual(devices[0].seq, "A-1")

    def test_blank_network_is_allowed(self):
        with tempfile.TemporaryDirectory() as directory:
            path = inspector.create_template(Path(directory) / "template.xlsx")
            devices = inspector.read_devices(path)
            self.assertEqual([item.network for item in devices], ["1825", "UboE", ""])
            self.assertEqual(devices[1].os_password, "示例密码A/可含斜杠")
            self.assertTrue(path.is_file())

    def test_invalid_network_and_missing_header_are_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "bad.xlsx"
            workbook = openpyxl.Workbook()
            sheet = workbook.active
            sheet.append(["序号", "os_ip", "os账号密码", "1213前台_ip", "1213前台账号密码", "参数面组网"])
            sheet.append([1, "192.0.2.1", "root/p", "198.51.100.1", "admin/p", "bad"])
            workbook.save(path)
            with self.assertRaises(inspector.InputError):
                inspector.read_devices(path)
            workbook = openpyxl.Workbook()
            workbook.active.append(["os_ip"])
            workbook.save(path)
            with self.assertRaises(inspector.InputError):
                inspector.read_devices(path)


class ParserTests(unittest.TestCase):
    def test_interface_brief_and_crc_boundary(self):
        rows = inspector.parse_interface_brief(BRIEF_OUTPUT)
        self.assertEqual(len(rows), 4)
        self.assertEqual(rows[0].in_errors, 8)
        session = FakeSession("192.0.2.1", "u", "p")
        normal = inspector.CRCErrorsCheck().run(session, device())
        self.assertEqual(normal.status, inspector.STATUS_NORMAL)
        FakeSession.outputs[inspector.CMD_INTERFACE_BRIEF] = BRIEF_OUTPUT.replace("0% 0% 8 0", "0% 0% 9 0", 1)
        try:
            abnormal = inspector.CRCErrorsCheck().run(session, device())
            self.assertEqual(abnormal.status, inspector.STATUS_ABNORMAL)
        finally:
            FakeSession.outputs[inspector.CMD_INTERFACE_BRIEF] = BRIEF_OUTPUT

    def test_baseline_down_ports_are_ignored(self):
        result = inspector.PortDownCheck().run(FakeSession("192.0.2.1", "u", "p"), device())
        self.assertEqual(result.status, inspector.STATUS_NORMAL)
        output = BRIEF_OUTPUT + "400GUB1/3/1 down down 0% 0% 0 0\n"
        with mock.patch.dict(FakeSession.outputs, {inspector.CMD_INTERFACE_BRIEF: output}):
            result = inspector.PortDownCheck().run(FakeSession("192.0.2.1", "u", "p"), device())
        self.assertEqual(result.status, inspector.STATUS_ABNORMAL)

    def test_only_online_lanes_are_judged(self):
        result = inspector.LaneDowngradeCheck().run(FakeSession("192.0.2.1", "u", "p"), device())
        self.assertEqual(result.status, inspector.STATUS_NORMAL)
        output = LANE_OUTPUT + "400GUB1/4/1 protocol up real-lane-num 4 running-lane-num 2\n"
        with mock.patch.dict(FakeSession.outputs, {inspector.CMD_INTERFACE_INFO: output}):
            result = inspector.LaneDowngradeCheck().run(FakeSession("192.0.2.1", "u", "p"), device())
        self.assertEqual(result.status, inspector.STATUS_ABNORMAL)

    def test_1825_requires_16_up_and_valid_net_dev(self):
        rows = inspector.parse_1825_gids(GIDS_OUTPUT)
        self.assertEqual(len(rows), 16)
        result = inspector.Parameter1825Check().run(FakeSession("192.0.2.1", "u", "p"), device())
        self.assertEqual(result.status, inspector.STATUS_NORMAL)
        with mock.patch.dict(FakeSession.outputs, {inspector.CMD_1825: GIDS_OUTPUT.replace(" up", " down", 1)}):
            result = inspector.Parameter1825Check().run(FakeSession("192.0.2.1", "u", "p"), device())
        self.assertEqual(result.status, inspector.STATUS_ABNORMAL)

    def test_uboe_tenth_column_and_twelve_items(self):
        values = inspector.parse_uboe_bias(UBOE_OUTPUT)
        self.assertEqual(values, ["Normal"] * 12)
        result = inspector.ParameterUboECheck().run(FakeSession("192.0.2.1", "u", "p"), device(network="UboE"))
        self.assertEqual(result.status, inspector.STATUS_NORMAL)
        with mock.patch.dict(FakeSession.outputs, {inspector.CMD_UBOE: "\n".join(UBOE_OUTPUT.splitlines()[:-1])}):
            result = inspector.ParameterUboECheck().run(FakeSession("192.0.2.1", "u", "p"), device(network="UboE"))
        self.assertEqual(result.status, inspector.STATUS_ABNORMAL)

    def test_rootinfo_recursive_comparison(self):
        left = json.loads(ROOTINFO)
        right = json.loads('{"enabled":true,"network":{"name":"hccl"},"npu":[0,1]}')
        self.assertEqual(inspector._json_differences(left, right), [])
        right["npu"][1] = 2
        differences = inspector._json_differences(left, right)
        self.assertEqual(len(differences), 1)
        self.assertIn("$.npu[1]", differences[0])

    def test_ubc_three_versions_must_match(self):
        output = STARTUP_OUTPUT.replace("Next startup system software: V200R021C10", "Next startup system software: V200R022C00")
        with mock.patch.dict(FakeSession.outputs, {inspector.CMD_UBC_VERSION: output}):
            result = inspector.UBCVersionCheck().run(FakeSession("192.0.2.1", "u", "p"), device())
        self.assertEqual(result.status, inspector.STATUS_ABNORMAL)


class RunnerAndExportTests(unittest.TestCase):
    def setUp(self):
        FakeSession.instances.clear()

    def test_two_tasks_per_device_and_eight_results(self):
        devices = [device(2, "1825", "1"), device(3, "UboE", "2"), device(4, "", "3")]
        runner = inspector.InspectionRunner(jobs=8, session_factory=FakeSession)
        results = runner.run(devices)
        self.assertEqual(len(results), 24)
        self.assertEqual(len(FakeSession.instances), 6)  # 每台设备 A/B 两个独立连接
        self.assertTrue(all(session.closed for session in FakeSession.instances))
        self.assertTrue(all(result.status == inspector.STATUS_NORMAL for result in results if result.device_id != 4))
        skipped = [result for result in results if result.device_id == 4 and result.check_id == "parameter"]
        self.assertEqual(skipped[0].status, inspector.STATUS_UNCHECKED)
        self.assertFalse(any(inspector.CMD_RESET_COUNTERS in session.calls for session in FakeSession.instances))

    def test_88_devices_create_176_tasks_and_704_results(self):
        devices = [device(row + 2, "1825" if row % 2 == 0 else "UboE", str(row + 1)) for row in range(88)]
        started = time.perf_counter()
        results = inspector.InspectionRunner(jobs=64, session_factory=FakeSession).run(devices)
        elapsed = time.perf_counter() - started
        self.assertEqual(len(results), 704)
        self.assertEqual(len(FakeSession.instances), 176)
        self.assertEqual(len({result.key for result in results}), 704)
        self.assertLess(elapsed, 5.0)  # 仅模拟调度回归，不代表真实设备性能

    def test_reset_is_opt_in(self):
        runner = inspector.InspectionRunner(jobs=8, reset_counters=True, session_factory=FakeSession)
        runner.run([device()])
        front_sessions = [session for session in FakeSession.instances if session.ip.startswith("198.51")]
        self.assertTrue(any(inspector.CMD_RESET_COUNTERS in session.calls for session in front_sessions))

    def test_version_mismatch_becomes_yellow_warning(self):
        first = inspector.HDKVersionCheck().run(FakeSession("192.0.2.1", "u", "p"), device(2))
        second_output = HDK_OUTPUT.replace("24.1.0", "25.1.0")
        with mock.patch.dict(FakeSession.outputs, {inspector.CMD_HDK: second_output}):
            second = inspector.HDKVersionCheck().run(FakeSession("192.0.2.2", "u", "p"), device(3))
        results = [first, second]
        changed = inspector.apply_version_consistency(results)
        self.assertEqual(len(changed), 2)
        self.assertTrue(all(result.status == inspector.STATUS_WARNING for result in results))

    def test_connection_failure_marks_each_assigned_check_failed(self):
        class ConnectFailure(FakeSession):
            def connect(self):
                raise OSError("mock connection refused")

        results = inspector.InspectionRunner(jobs=8, session_factory=ConnectFailure).run([device()])
        self.assertEqual(len(results), 8)
        self.assertEqual(sum(result.status == inspector.STATUS_FAILED for result in results), 8)

    def test_excel_and_html_reports(self):
        devices = [device(2), device(3, "", "2")]
        results = inspector.InspectionRunner(jobs=8, session_factory=FakeSession).run(devices)
        results[0].status = inspector.STATUS_ABNORMAL
        with tempfile.TemporaryDirectory() as directory:
            excel_path, html_path = inspector.export_reports(devices, results, directory, "test_report")
            workbook = openpyxl.load_workbook(excel_path)
            self.assertEqual(workbook.sheetnames, ["巡检总览", "检查明细", "原始回显"])
            self.assertEqual(workbook["巡检总览"].max_row, 4)
            self.assertEqual(workbook["检查明细"].max_row, 17)
            self.assertIn("巡检总览", html_path.read_text(encoding="utf-8"))
            self.assertIn("<details>", html_path.read_text(encoding="utf-8"))
            self.assertIn("原始回显", html_path.read_text(encoding="utf-8"))

    def test_cli_exit_codes_and_output_files(self):
        normal_results = inspector.InspectionRunner(jobs=8, session_factory=FakeSession).run([device()])

        class FakeRunner:
            results = normal_results
            def __init__(self, jobs, reset_counters):
                pass
            def run(self, devices, callback):
                for result in self.results:
                    if callback:
                        callback(result)
                return self.results

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            input_path = inspector.create_template(root / "input.xlsx")
            args = inspector.build_argument_parser().parse_args([
                "--cli", "--input", str(input_path), "--outdir", str(root / "out"), "--jobs", "48", "--no-reset",
            ])
            # FakeRunner 不读取输入行，仅验证 CLI 调度、报告和退出码。
            with mock.patch.object(inspector, "InspectionRunner", FakeRunner):
                self.assertEqual(inspector.run_cli(args), 0)
                FakeRunner.results = [inspector.replace(normal_results[0], status=inspector.STATUS_ABNORMAL)] + normal_results[1:]
                args.outdir = str(root / "out_abnormal")
                self.assertEqual(inspector.run_cli(args), 1)
            self.assertEqual(len(list((root / "out").glob("*.xlsx"))), 1)
            self.assertEqual(len(list((root / "out").glob("*.html"))), 1)
            self.assertEqual(len(list((root / "out_abnormal").glob("*.log"))), 1)
        for handler in list(inspector.LOGGER.handlers):
            inspector.LOGGER.removeHandler(handler)
            handler.close()


if __name__ == "__main__":
    unittest.main()
