[Português](README.md) · [English](README.en.md) · [简体中文](README.zh-CN.md)

<img src="assets/ecan-logger.png" alt="ECAN Logger" width="88">

# ECAN Logger

ECAN Logger is a two-channel CAN monitor for the ECAN-U01, written in Rust. Press **F8** as an event happens, name it later and compare the frames received before and after it.

[Releases](https://github.com/SrMarkLau/ecan_logger/releases) · [Illustrated guide](docs/manuals/ECAN-Logger.en.pdf) · [Linux](#linux) · [Publishing](#publishing)

![Simulated capture with a marker](docs/screenshots/en/monitor.png)

All screenshots show the simulator with sample data.

## Installation

| Platform | Release file | Instructions |
| --- | --- | --- |
| Windows x64 | `ECAN-Logger-windows-x64.zip` | Extract and run `ecan_logger.exe`. |
| macOS Intel and Apple Silicon | `ECAN-Logger-macos-universal.dmg` / `ECAN-Logger-macos-universal.zip` | Open the DMG and drag `ECAN Logger.app` to Applications. If using the ZIP, extract it first. |
| Debian 13 (amd64) | `ecan-logger_0.2.0-1_amd64.deb` | Install with `sudo apt install ./ecan-logger_0.2.0-1_amd64.deb` |
| Fedora (x86_64) | `ecan-logger-0.2.0-1.x86_64.rpm` | Install with `sudo dnf install ./ecan-logger-0.2.0-1.x86_64.rpm` |
| Linux | Tagged source | [Build with Cargo](#linux). |

The desktop packages run without Python or Rust. Windows binaries are unsigned. The macOS app has an ad hoc signature and is not notarized. Your system may request additional verification. Check the files against the release’s `SHA256SUMS.txt`.

## Try the simulator

From the executable’s folder, run `.\ecan_logger.exe --simulate` in PowerShell or `./ecan_logger --simulate` on Linux. On macOS, run `open -na "ECAN Logger" --args --simulate` after installation. Simulation opens no physical ports.

1. In **Device**, click **Connect** and open both channels at 500 kbit/s.
2. In **Monitor & transmit**, choose CAN1, ID `123`, DLC `2` and data `AABB`. Click **Send frame**.
3. Look for Tx on CAN1 and Rx on CAN2. Simulated delivery requires both channels to be open with matching bit timing.
4. Press **F8**, then **F2** to name the marker. Click **Save buffer**.

## Connect the adapter

Start without arguments. Close other applications using the port. While disconnected, the port list refreshes every two seconds and prioritizes the ECAN-U01 when identified. A manual selection stays active while the port is available. Choose a port, click **Connect**, choose each channel’s bit rate and click **Apply and open**.

![Device settings](docs/screenshots/en/device.png)

- **USB (8N1)** supports 9600, 115200 and 460800 baud.
- **CAN1 and CAN2** independently support 5, 10, 20, 50, 100, 125, 250, 500, 800 and 1000 kbit/s.
- **Custom** shows the effective rate and sample point. Enter the target and click **Calculate**, or adjust PRE, TBS1 and TBS2.

Defaults are 9600 baud and 500 kbit/s. Preferences persist. Each connection starts with both channels shown as closed. Use an isolated bench for transmission tests.

**Open** indicates that the configuration command was written. **Tx USB** records a local write with fixed identifier `78 46 23 01`. The adapter may report an error later in `FF 05`. With hardware, **Rx** comes only from serial records marked `FF 04`. A local write alone does not confirm delivery.

## Monitor and markers

- **F8** adds a marker from any tab while the window is active. The note is optional. The channel stays blank because markers apply to the whole capture.
- Double-click a marker or select it and press **F2**. Without a selected marker, the latest one opens. Renaming preserves position and time, even after disconnecting if the marker is still buffered.
- Column filters are cumulative and case-sensitive. Markers stay visible. Use Ctrl or Cmd for multiple selections, Shift for a range and Ctrl+C or Cmd+C to copy.
- **Pause** freezes the display while capture continues. The circular buffer holds up to one million entries including markers. **Clear** discards buffered entries.
- **Save buffer** includes hidden rows. **Save selection** exports selected rows. CSV uses `Marco`, M1, M2 and so on, with the note in the data column. TXT markers begin with `# MARCO`.
- **Record live** writes CSV or TXT. **Stop recording** applies marker edits to that recording. Closed files stay unchanged.

## Export for AI

In **Monitor & transmit**, select **Export for AI**. Optionally enter vehicle, year, objective and notes, then click **Create ZIP**. Files stay local. Review the recording before sharing.

![Export for AI dialog](docs/screenshots/en/ai.png)

- Press **F8** to mark events. Use **F2** to give repeated actions identical names. Label opposite actions separately and leave time between events.
- Select markers or leave them unselected to include all. Choose 1–300 seconds on each side. Without markers you still get the recording and statistics.
- **captura.csv** contains the full buffer, including Tx, hidden rows and unselected markers. **experimento.json** describes the experiment, simulation mode and configured rates. **marcos.json** lists time windows and compares received data.
- **estatisticas.json** covers frequency, timing and possible counters. **alteracoes_bits.json** lists byte and bit changes and XOR masks. **candidatos.json** ranks hypotheses based on named events with complete windows and Rx on both sides.
- Ask the AI to read **INSTRUCOES.md** in the ZIP. If needed, extract all seven files. Scores prioritize review. Repeat the experiment to validate each hypothesis.

## Transmitting frames

Collapse or expand **CAN frame** above the monitor. **Transmit list** opens a movable window.

![Frame editor and transmit list](docs/screenshots/en/tx.png)

ID and data start empty. A valid frame enables **Add to list**. Connect and open the chosen channel before sending.

- Enter a hexadecimal ID, including for RTR. The editor pads with zeros and caps standard IDs at `7FF` (11 bits) and extended IDs at `1FFFFFFF` (29 bits).
- DLC ranges from 0 to 8. Enter at least one byte for data frames with a positive DLC. Use `00` for all zeros. Leave data empty for DLC 0 or remote frames.
- HEX groups pairs, appends a zero to an odd final digit and truncates excess bytes to the DLC. DEC takes space-separated values from 0 to 255. Short payloads are zero-padded, so `AA BB` with DLC 4 becomes `AA BB 00 00`.

Import or export lists as JSON. Double-click a row to edit it, then click **Update selection**. Configure repeats, intervals and ID or data increments. The app validates the whole sequence and channels before sending up to one million frames. Intervals separate writes without waiting for confirmation. **Stop** cancels remaining sends.

![Simulated bus load](docs/screenshots/en/usage.png)

**Bus load** shows per-channel statistics. ECAN time is the device’s raw receive counter. Its unit is unconfirmed.

## Linux

Download the package for your distribution and run the matching command in the download folder. Launch **ECAN Logger** from the applications menu or run `ecan_logger --simulate` without hardware. All three manuals are installed in `/usr/share/doc/ecan-logger/`.

### Build from source

On Debian or Ubuntu with a desktop environment, install [stable Rust and Cargo](https://rustup.rs/), then run the following commands.

~~~sh
sudo apt update
sudo apt install -y git build-essential pkg-config libxkbcommon-dev libwayland-dev libx11-dev libgl1-mesa-dev libxcb1-dev
git clone https://github.com/SrMarkLau/ecan_logger.git
cd ecan_logger
cargo test --release --locked
cargo build --release --locked
./target/release/ecan_logger --simulate
~~~

To build a specific release, run `git checkout v0.2.0` after cloning, substituting the desired tag. For hardware, run `./target/release/ecan_logger`. Check read/write access to the port (e.g. `/dev/ttyACM0`) and membership in `dialout` where applicable. File dialogs use the desktop portal.

## Development

Use stable Rust and the committed Cargo.lock. Windows requires Visual Studio C++ tools with MSVC and the Windows SDK. On macOS install Xcode Command Line Tools.

~~~sh
cargo fmt --all -- --check
cargo clippy --locked --release --all-targets -- -D warnings
cargo test --release --locked
cargo build --release --locked
cargo run --release --locked -- --simulate
~~~

The executable is in `target/release/`. Run it with `--smoke-test` to visit all three simulated tabs and exit. Set `ECAN_PREVIEW_DIR` to an existing directory to capture five screenshots. Set `ECAN_PREVIEW_LANG` to `en` or `zh-CN` to change the preview language.

## Publishing

The [workflow](.github/workflows/build.yml) runs only on pushed `vX.Y.Z` tags. Pushes to main and pull requests skip builds. Run the checks above locally. Update Cargo.toml, synchronize Cargo.lock with `cargo check` and push the commit to main. Tag that commit with the matching version. For example, for a future 0.2.1 release:

~~~sh
git tag -a v0.2.1 -m "ECAN Logger 0.2.1"
git push origin v0.2.1
~~~

After all builds pass, GitHub Actions publishes both ZIPs, a universal macOS DMG, DEB and RPM packages, three PDF guides and `SHA256SUMS.txt`. GitHub provides source archives.

## License

[MIT](LICENSE) · [Third-party notices](THIRD_PARTY_NOTICES.md). Independent project with no official affiliation with the adapter manufacturer.
