[Português](README.md) · [English](README.en.md) · [简体中文](README.zh-CN.md)

<img src="assets/ecan-logger.png" alt="ECAN Logger" width="88">

# ECAN Logger

ECAN Logger 是一款用 Rust 编写的 ECAN-U01 双通道 CAN 监视工具。事件发生时按 **F8** 添加标记，稍后再命名，即可对比事件前后收到的报文。

[下载发行版](https://github.com/SrMarkLau/ecan_logger/releases) · [图文手册](docs/manuals/ECAN-Logger.zh-CN.pdf) · [Linux 编译](#linux) · [发布版本](#发布版本)

![模拟采集和事件标记](docs/screenshots/zh-CN/monitor.png)

本页截图均来自模拟器，数据仅供演示。

## 安装

| 系统 | 发行文件 | 使用方法 |
| --- | --- | --- |
| Windows x64 | `ECAN-Logger-windows-x64.zip` | 解压后运行 `ecan_logger.exe`。 |
| macOS（Intel 和 Apple Silicon） | `ECAN-Logger-macos-universal.dmg` / `ECAN-Logger-macos-universal.zip` | 打开 DMG，将 `ECAN Logger.app` 拖到“应用程序”。如果使用 ZIP，请先解压。 |
| Debian 13 (amd64) | `ecan-logger_0.2.0-1_amd64.deb` | 安装命令 `sudo apt install ./ecan-logger_0.2.0-1_amd64.deb` |
| Fedora (x86_64) | `ecan-logger-0.2.0-1.x86_64.rpm` | 安装命令 `sudo dnf install ./ecan-logger-0.2.0-1.x86_64.rpm` |
| Linux | 对应版本的源代码 | [使用 Cargo 编译](#linux)。 |

运行桌面安装包无需安装 Python 或 Rust。Windows 程序未签名，macOS 应用采用临时签名，未经 Apple 公证。系统可能要求额外验证。可使用发行版中的 `SHA256SUMS.txt` 校验文件。

## 试用模拟器

在可执行文件所在目录打开终端。Windows PowerShell 下运行 `.\ecan_logger.exe --simulate`，Linux 下运行 `./ecan_logger --simulate`。macOS 安装后运行 `open -na "ECAN Logger" --args --simulate`。模拟器不会打开实际串口。

1. 在“设备”页点击“连接”，将两个通道都设为 500 kbit/s 并打开。
2. 在“监视与发送”页选择 CAN1，输入 ID `123`，将 DLC 设为 `2`，输入数据 `AABB`，点击“发送帧”。
3. 查看 CAN1 的 Tx 和 CAN2 的 Rx。只有两个通道都打开且位时序一致时，模拟器才会将帧传给另一通道。
4. 按 **F8** 添加标记，再按 **F2** 命名。点击“保存缓存”导出记录。

## 连接适配器

启动时不加参数。关闭占用串口的其他软件，未连接时，端口列表每两秒自动刷新，优先选择识别到的 ECAN-U01。手动选择的端口只要仍然可用就会保留。在下拉菜单中选择端口，点击“连接”。分别设置两个通道的速率并点击“应用并打开”。

![设备与通道设置](docs/screenshots/zh-CN/device.png)

- USB 串口（8N1）支持 9600、115200 或 460800 baud。
- CAN1 和 CAN2 可独立设置为 5、10、20、50、100、125、250、500、800 或 1000 kbit/s。
- 选择“自定义”后可查看实际速率和采样点。输入目标速率后点击“计算”，也可手动调整 PRE、TBS1 和 TBS2。

默认值为 9600 baud 和 500 kbit/s。软件会保存偏好设置。每次连接时，界面最初显示两个通道均已关闭。请在隔离的测试台上进行发送测试。

“已打开”表示已写入配置命令。Tx USB 表示已在本地写入带有固定标识 `78 46 23 01` 的数据包，不能据此确认对端已收到。适配器之后仍可能通过 `FF 05` 报错。连接实际设备时，Rx 仅来自串口返回的 `FF 04` 记录。

## 监视与标记

- 窗口处于活动状态时，在任意页面按 **F8** 即可添加标记，备注可留空。标记属于整个采集过程，因此通道栏为空。
- 双击标记或选中后按 **F2** 编辑。未选中标记时打开最新标记。只要记录仍在缓存中，断开连接后也能改名，时间和位置保持不变。
- 各列筛选条件同时生效，区分大小写。标记始终可见。按住 Ctrl 或 Cmd 多选，按住 Shift 连选，使用 Ctrl+C 或 Cmd+C 复制。
- “暂停”仅冻结显示，采集继续。环形缓存最多保存一百万条记录，包含标记。“清空”会移除内存中的记录。
- “保存缓存”包含被筛选隐藏的行。“保存所选”仅导出选中行。CSV 中标记类型为 `Marco`，编号为 M1、M2 等，备注写入数据列。TXT 标记以 `# MARCO` 开头。
- “实时保存”将数据写入 CSV 或 TXT。点击“停止保存”时，软件将标记修改写入本次文件。已结束的录制文件不受影响。

## 导出供 AI 分析

在“监视与发送”中点击“导出供 AI 分析”。可选填车辆、年份、目标和备注，然后点击“生成 ZIP”。文件只保存在本地，分享前请检查内容。

![导出供 AI 分析](docs/screenshots/zh-CN/ai.png)

- 按 **F8** 记录事件，用 **F2** 为重复动作设置相同的名称。开启和关闭应分别命名。两次动作之间预留足够时间，避免窗口重叠。
- 选择需要分析的标记，未选择时分析全部。标记前后各可设置 1 至 300 秒。没有标记也能导出采集记录和统计数据。
- **captura.csv** 包含全部缓存，包括发送记录、隐藏行和未选中的标记。**experimento.json** 记录实验信息、模拟状态和配置速率。**marcos.json** 记录时间窗口与接收数据差异。
- **estatisticas.json** 包含频率、时间间隔和可能的计数器。**alteracoes_bits.json** 记录字节、位变化和异或掩码。**candidatos.json** 仅使用已命名、窗口完整且前后均有接收数据的事件进行排序。
- 请 AI 先阅读 ZIP 内的 **INSTRUCOES.md**。如果工具不支持 ZIP，请解压后提供全部七个文件。分数仅表示复查优先级，应通过重复实验验证假设。

## 发送报文

点击监视区上方的“CAN 帧”可折叠或展开编辑器。点击“发送列表”打开可移动窗口。

![报文编辑器和发送列表](docs/screenshots/zh-CN/tx.png)

ID 和数据初始为空。填写有效帧后才能添加到列表。发送前请连接设备并打开相应通道。

- 十六进制 ID 必填，远程帧也不例外。编辑器自动补零。标准帧（11 位）最大为 `7FF`，扩展帧（29 位）最大为 `1FFFFFFF`。
- DLC 范围为 0 至 8。数据帧的 DLC 大于 0 时至少输入一个字节。发送全零数据时输入 `00`。DLC 为 0 或发送远程帧（RTR）时数据留空。
- HEX 模式每两位分组，末尾单个数字右侧补零，超过 DLC 的部分会被截断。DEC 模式输入 0 至 255 的数值，以空格分隔。字节不足时末尾补零，例如 DLC 为 4 时，`AA BB` 将变为 `AA BB 00 00`。

列表支持 JSON 导入和导出。双击一行加载内容，编辑后点击“更新所选”。可设置重复次数、间隔及 ID 或数据递增。软件会在发送前检查整个序列及通道状态。单次序列最多发送一百万帧。间隔用于控制相邻写入，无需等待确认。点击“停止”取消后续发送。

![模拟总线负载](docs/screenshots/zh-CN/usage.png)

“总线负载”显示各通道统计信息。ECAN 时间是设备的原始接收计数值，单位尚未确认。

## Linux

下载适合所用发行版的软件包，在下载目录运行对应的命令。可从应用菜单启动 **ECAN Logger**，也可运行 `ecan_logger --simulate` 进行无硬件模拟。三种语言的手册均位于 `/usr/share/doc/ecan-logger/`。

### 从源代码编译

在带图形桌面的 Debian 或 Ubuntu 上安装 [Rust 稳定版和 Cargo](https://rustup.rs/)，再执行以下命令。

~~~sh
sudo apt update
sudo apt install -y git build-essential pkg-config libxkbcommon-dev libwayland-dev libx11-dev libgl1-mesa-dev libxcb1-dev
git clone https://github.com/SrMarkLau/ecan_logger.git
cd ecan_logger
cargo test --release --locked
cargo build --release --locked
./target/release/ecan_logger --simulate
~~~

若要编译指定版本，在克隆后执行 `git checkout v0.2.0`，将标签替换为目标版本。连接硬件时运行 `./target/release/ecan_logger`。请检查串口（如 `/dev/ttyACM0`）的读写权限。使用 `dialout` 组的系统需确保用户有相应权限。文件对话框使用桌面门户。

## 开发

使用稳定版 Rust 和仓库中的 Cargo.lock。Windows 需安装 Visual Studio C++ 工具、MSVC 和 Windows SDK。macOS 需安装 Xcode 命令行工具。

~~~sh
cargo fmt --all -- --check
cargo clippy --locked --release --all-targets -- -D warnings
cargo test --release --locked
cargo build --release --locked
cargo run --release --locked -- --simulate
~~~

可执行文件位于 `target/release/`。使用 `--smoke-test` 参数可在模拟模式下遍历三个页面后退出。将 `ECAN_PREVIEW_DIR` 设为已有目录可生成五张截图。可将 `ECAN_PREVIEW_LANG` 设为 `en` 或 `zh-CN` 来切换截图语言。

## 发布版本

[发布工作流](.github/workflows/build.yml)仅由推送 `vX.Y.Z` 格式的标签触发。推送到 main 或提交拉取请求不会启动构建。请先在本地执行上述检查。更新 Cargo.toml，运行 `cargo check` 同步 Cargo.lock，再将提交推送到 main。为该提交创建与版本号一致的新标签。以下以将来的 0.2.1 版为例。

~~~sh
git tag -a v0.2.1 -m "ECAN Logger 0.2.1"
git push origin v0.2.1
~~~

所有平台构建成功后，GitHub Actions 会发布两个 ZIP 包、macOS 通用 DMG、DEB 和 RPM 软件包、三种语言的 PDF 手册和 `SHA256SUMS.txt`。GitHub 会提供源码压缩包。

## 许可证

[MIT](LICENSE) · [第三方声明](THIRD_PARTY_NOTICES.md)。本项目独立开发，与适配器制造商无官方关联。
