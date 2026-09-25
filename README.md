# ascend-env-inspector

Windows 桌面版昇腾环境巡检工具。生产代码集中在 `环境巡检工具.py`，使用 Python 3.12、tkinter、paramiko 和 openpyxl，可由 PyInstaller 打包为单文件 exe；同一文件也提供 CLI、示例模板生成、Excel 和单文件 HTML 报告。

## 项目结构

```text
ascend-env-inspector/
├─ 环境巡检工具.py              # 全部生产代码：输入、SSH、检查项、GUI、CLI、导出
├─ requirements.txt             # 运行依赖
├─ requirements-build.txt       # 运行依赖 + PyInstaller
├─ build_exe.bat                # Windows Python 3.12 打包脚本
├─ examples/
│  └─ 待巡检环境信息.xlsx        # 已生成的示例模板（TEST-NET 示例地址）
├─ tests/
│  └─ test_inspector.py         # 标准库 unittest，无需连接真实设备
├─ .gitignore
└─ README.md
```

## 环境与依赖

- Windows 10/11 或 Windows Server，64 位 Python 3.12（安装时包含 tkinter）。
- 运行依赖：`paramiko>=3.5,<5`、`openpyxl>=3.1.5,<4`。
- 构建依赖：`pyinstaller>=6.10,<7`。
- 设备需开放 SSH，且账号具备相应只读命令权限；仅当显式启用 reset 时需要对应额外权限。

```bat
cd ascend-env-inspector
py -3.12 -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements-build.txt
```

macOS / Linux 调试可使用：

```bash
python3.12 -m venv .venv
.venv/bin/python -m pip install -r requirements-build.txt
```

## 输入 Excel

第一张工作表第一行为表头，必需列为：

```text
序号 / os_ip / os账号密码 / 1213前台_ip / 1213前台账号密码 / 参数面组网
```

- 列顺序不限；按 `os_ip`、`1213…ip`、`…账号密码`、`参数面` 等关键字识别。
- 账号密码按第一个 `/` 切分，例如 `root/p/a/ss` 的密码为 `p/a/ss`。
- 参数面组网支持 `1825`、`UboE`（大小写不敏感）或留空；其他非空值会作为输入错误报告。
- 留空时该设备仍执行通用信息和 UBC 检查，参数面显示“未检查”。
- 相同 OS IP + 1213 IP 的重复行会被拒绝，避免结果覆盖。

生成模板：

```bat
python 环境巡检工具.py --make-template examples\待巡检环境信息.xlsx
```

也可点击 GUI 顶部的“生成示例模板”。模板中的 `192.0.2.x`、`198.51.100.x` 是文档保留地址，密码均为示例，请全部替换。不要将包含真实密码的工作簿提交到 Git。

## GUI

```bat
python 环境巡检工具.py
```

或直接运行打包后的 `dist\环境巡检工具.exe`。

1. 选择输入 Excel，设置并发数（默认 64，可调 8~96）。
2. 默认只读；只有勾选“允许 reset interface counters”后才执行清零命令。
3. 点击“开始巡检”。每台设备在线程池中拆成两个任务：A=通用信息+参数面，B=UBC 平面。
4. “巡检总览”使用固定双行表头，结果按单元格增量更新；点击单元格打开右侧详情抽屉。
5. “检查明细”支持设备、状态、关键字组合筛选；底部日志可展开。
6. 完成后分别导出 Excel 或 HTML，也可在运行过程中随时请求停止；正在执行的命令会在返回或超时后停止后续检查。

状态颜色：正常=绿色，异常=红色，警告=黄色，未检查=灰色，失败=橙色。多台设备 HDK 驱动/固件或 1213 Startup 版本不一致时，已成功采集的版本项会标黄；已存在的异常/失败不会被覆盖。

## CLI

```bat
python 环境巡检工具.py --cli --input 待巡检环境信息.xlsx --outdir 报告 --jobs 48 --no-reset
```

可选参数：

- `--jobs 48`：并发数 8~96，默认 64。
- `--no-reset`：只读模式，默认即为此行为。
- `--reset`：显式允许在 CRC 检查前执行 `reset interface counters`。
- `--make-template [PATH]`：生成模板后退出。
- `--version`：显示版本。

CLI 在 `--outdir` 下生成带时间戳的 Excel、HTML 和巡检日志。退出码：

- `0`：没有“异常”或“失败”检查项；仅警告/未检查仍返回 0。
- `1`：存在异常/失败，或输入、SSH 批处理、报告导出等执行错误。
- 参数解析错误由 argparse 按标准行为返回 2。

## 检查规则与扩展点

| 平面 | 检查项 | 核心判定 |
|---|---|---|
| 通用信息 | HDK版本 | 从 `npu-smi info -t board -i 0` 提取 Software / Firmware Version |
| 通用信息 | NPU告警 | 0~7 号共 8 个 Health Status 全为 OK |
| 通用信息 | rootinfo | 文件 JSON 与 `mindcluster-tools rootinfo` JSON 递归逐项一致 |
| UBC平面 | 1213版本 | Startup / Configured / Next startup 三处一致 |
| UBC平面 | CRC误码率 | `inErrors > 8` 判异常；reset 默认关闭 |
| UBC平面 | 是否有降lane | 仅在线端口，`running-lane-num != real-lane-num` 判异常 |
| UBC平面 | 是否有端口down | 排除 `400GUB1/17/9`、`400GUB1/18/9`、`MEth0/0/1`，其余 Protocol down 判异常 |
| 参数面 | 1825 | net_dev 均属于 ens0f0~ens3f1，link 全 up，且 up 数量=16 |
| 参数面 | UboE | 0~7 号 NPU 的 Bias Lane 第 10 列全部 Normal，共 12 项 |

阈值集中在源码顶部：`CRC_ERROR_THRESHOLD`、`BASELINE_PORTS`、`PARAM_1825_REQUIRED_UP`、`PARAM_1825_NET_DEVS`、`PARAM_UBOE_REQUIRED_ITEMS`，SSH 超时也有独立常量。

新增检查项：继承 `BaseCheck`，实现 `check_id`、`item`、`rule`、`command()` 和 `run()`，再注册到 `GENERAL_CHECKS`、`ubc_checks()` 或 `parameter_check()`。通用执行器会统一补充耗时、失败兜底、回调、明细和报告字段。

## 报告

Excel 包含三个 sheet：

1. `巡检总览`：双行分组表头、状态底色、版本号、OK/NOK、设备结论、版本一致性提示。
2. `检查明细`：设备、平面、检查项、状态、结论、详情、命令、耗时。
3. `原始回显`：每项命令及回显；超过 Excel 单元格 32,767 字符限制的内容会明确标记截断，HTML 保留完整内容。

HTML 是无外部依赖的单文件，包含总览矩阵、可筛选明细、可展开原始回显和打印样式，可直接发送或用浏览器打印为 PDF。

## 打包 exe

在 Windows 的仓库目录执行：

```bat
build_exe.bat
```

脚本等价于：

```bat
py -3.12 -m PyInstaller --onefile --noconsole --name 环境巡检工具 --runtime-tmpdir . --exclude-module pandas --exclude-module numpy --exclude-module matplotlib --exclude-module PIL --exclude-module scipy 环境巡检工具.py
```

产物为 `dist\环境巡检工具.exe`。`--runtime-tmpdir .` 将单文件程序的运行库解压到 exe 所在目录，降低 `%TEMP%` 被杀毒软件或策略拦截后出现“找不到 python312.dll”的概率；因此 exe 所在目录必须可写。PyInstaller 不支持从 macOS/Linux 交叉构建 Windows exe，最终 exe 必须在 Windows Python 3.12 环境构建并做启动验收。

## 校验

```bat
python -m py_compile 环境巡检工具.py
python -m unittest discover -s tests -v
```

测试使用假 SSH 回显，覆盖输入乱序、密码斜杠、阈值边界、基线端口、在线 lane、参数面数量、版本一致性、A/B 双任务、reset 开关、连接失败、报告 sheet、HTML 和 CLI 退出码。88 台模拟设备用于验证 176 个任务的调度与 704 条结果完整性；这不是目标网络的真实性能证明。真实环境的一分钟目标受设备响应、认证、网络时延和回显大小影响，应使用实际设备压测后再调整超时和并发。

## 安全说明

- 密码只保存在当前进程内，不写入日志或报告；请勿分享输入工作簿。
- 为适配隔离运维网络中的动态设备，SSH 当前自动接受未知主机密钥。若网络存在中间人风险，应在 `ParamikoSession.connect()` 改为预置并严格校验 known_hosts。
- 默认不会执行 reset；开启前应确认清零接口计数器符合运维窗口要求。
