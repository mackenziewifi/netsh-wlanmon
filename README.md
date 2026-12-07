# WLANMon

A live Wi-Fi monitor for Windows. It shows what your adapter is doing right now (signal, channel, rates, roaming), pings the targets you choose and graphs latency next to signal strength, and maps every nearby access point by band, channel, width and utilization.

## Origin

This is an improved version of [mackenziewifi/netsh-wlanmon](https://github.com/mackenziewifi/netsh-wlanmon), which this repo was forked from. That project in turn was inspired by [Nigel Bowden's PowerShell script](http://wifinigel.blogspot.com/2016/09/getting-data-out-of-windows-netsh-wlan.html). The rewrite keeps the original idea (a live GUI over `netsh wlan show interfaces` with a roaming log and optional CSV logging) and adds the ping graph, the Spectrum page, a resizable UI and saved settings.

## Requirements

- Windows 10 or 11 with a Wi-Fi adapter (the ping graph works without one, but the Wi-Fi pages will be empty).
- Windows PowerShell 5.1 (built in). PowerShell 7 on Windows is intended to work but has had less testing.
- No admin rights and no extra modules.

## Quick start

1. Open PowerShell in the folder that contains `WLANMon.ps1`.
2. Run:

   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\WLANMon.ps1
   ```

   `-ExecutionPolicy Bypass` applies to that one process only, so you don't need to change the machine's policy.
3. The window opens and **monitoring starts automatically**. Within a few seconds you should see the status cards fill in and the ping graph start drawing.

To quit, close the window, or press **Ctrl+C in the PowerShell console**. Both save your settings and close any open log files cleanly.

## Using it

The window has a header, a row of status cards, and four pages you switch between with the buttons under the cards.

### Header
- **Wi-Fi adapter:** pick the adapter to watch if you have more than one.
- **Stop / Start:** pauses or resumes WLAN polling, pinging and logging. Data already on the graph stays until you press **Clear data**.
- **Connection indicator:** ● Connected, ● Disconnected or ● No Wi-Fi adapter.
- **Status text (top right):** progress and any problems, such as a failed ping or a log file that couldn't be opened. Errors show in red.

### Status cards
Network (SSID and BSSID), Signal (estimated dBm and %), Channel (with band and radio type), TX rate, RX rate and Security. Signal and rates turn red, with a text note, when they fall below the thresholds in Settings.

### Live graph
- One coloured line per ping target (latency, left axis). Red triangles and red vertical lines mark lost pings. A dashed amber line marks your latency limit.
- Purple dashed vertical lines mark roams. The grey line is your signal strength on the right axis; untick **Show signal (RSSI)** to hide it.
- **Time window** switches between 1, 5, 15 and 30 minutes. Hover the graph to read exact values at that moment.
- The table underneath shows Last, Min, Avg, Max, Jitter, Loss and Samples for each target over the selected window.

### Spectrum
Shows every access point your adapter can see, one chart each for 2.4, 5 and 6 GHz.
- Each AP is a trapezoid on its channel. Its width is the AP's real channel width (20/40/80/160 MHz) and its height is its signal strength. APs with the same SSID share a colour. Your connected AP is drawn thicker and marked ● in the table.
- A colour strip under each chart shows channel utilization for that part of the band: green under 30%, amber 30–60%, red over 60%, grey when unknown.
- Hover a shape for SSID, BSSID, channel, width, signal, utilization and client count.
- Click a row in the table to highlight that AP on the charts: only that BSSID gets a white outline and its SSID label, and it is drawn on top. Every other AP dims. You can also click a shape on a chart to select its row. Click empty space to clear.
- Drag the thin bar between the charts and the table to give either one more room.
- The table lists every AP; click a column header to sort. Columns: SSID, BSSID, Band, Channel, Width, Signal, Signal %, Util %, Clients, Radio, Security.
- The page refreshes every 5 seconds while it is open. **Scan now** asks the driver for a fresh scan (results appear a few seconds later).

### Roaming log
Every time your BSSID changes it records the time, the old and new BSSID, the channel, your signal before and after, and how long you were disconnected. Select rows and use **Copy selected**, or **Export CSV…** to save the list.

### Ping targets
- Two targets are set up by default: your Wi-Fi adapter's default gateway (`gateway`) and `8.8.8.8`.
- To add one, type an optional name and an IP address or host name, then press **Add** (or Enter). Use the host `gateway` for the default gateway. You can add up to 16.
- Untick a target to pause it, or select it and press **Remove selected**.
- **Interval**, **Timeout**, **Packet size** and **Latency limit** apply to all targets and take effect immediately.

### Settings
- **Minimum signal (dBm)** and **Minimum data rate (Mbps):** the thresholds that turn the cards red. They apply immediately. The minimum signal is also drawn on the live graph as a dashed red line on the right (dBm) axis.
- **Logging:** off by default. Tick the box to write CSV files while monitoring is running, choose the folder and a file name prefix, and use **Open log folder** to find them. By default logs go to `Documents\WLANMon`. A line under the buttons shows whether logging is active, how many rows have been written and the two file paths.
  - `<prefix>-<timestamp>.csv` holds one WLAN row per second.
  - `<prefix>-ping-<timestamp>.csv` holds one row per ping result.
  - Both are UTF-8 with BOM, so they open correctly in Excel.

Everything you change is saved to `%APPDATA%\WLANMon\settings.json` and restored next time, including the window size.

## Troubleshooting

| Symptom | What to check |
|---|---|
| Spectrum page is empty | Turn on **Location services** (Settings > Privacy & security > Location). Recent Windows builds hide the scan list without it. Then press **Scan now**. |
| Spectrum list looks stale | Windows only rescans about once a minute on its own. Press **Scan now**. Windows may throttle repeated scans. |
| Width and utilization columns show "–" | Utilization and client count only appear when the AP advertises them, so some APs never show them. If the info line says "width/utilization unavailable", the driver call failed and curves fall back to 20 MHz. |
| No 6 GHz networks | Your adapter needs Wi-Fi 6E or 7 support. |
| Every ping says "Timed out" | The network may block ICMP to that target. Try another target, such as an internal host. |
| A ping shows "Failed: …" or "No gateway" | The status text names the reason (for example, the host name can't be resolved, or there is no default gateway on that adapter). |
| Cards are blank and the pill says "No Wi-Fi adapter" | The WLAN AutoConfig service isn't running, or the machine has no Wi-Fi adapter. |
| Red text at the top right | It shows the error and, for code errors, a line number in `WLANMon.ps1`. Include it if you report a bug. |
| Some fields are blank | `netsh` labels are matched in English; on other languages some fields may be blank. |

## Notes and limitations

- Windows reports signal as a percentage on the status cards, so the dBm there is the usual estimate (`percent / 2 - 100`) and is labelled "est.". The Spectrum page uses the driver's real RSSI when it can read it.
- There is no noise-floor data. The utilization strip is airtime utilization as each AP reports it, not an interference measurement.
- Logs contain SSIDs, BSSIDs and MAC addresses. Treat them as **Internal** data and keep them out of source control (`.gitignore` already excludes them). Text that starts with `=`, `+`, `-` or `@` is prefixed in CSV output to prevent spreadsheet formula injection.
- Ping uses .NET's `Ping` class directly. It does not run `ping.exe`, and typed host names are validated before use.
- This is a beta. It has been run on Windows PowerShell 5.1; please report anything odd.

See [PLAN.md](PLAN.md) for the design notes.

## Version history

- **1.0.0-beta:** rewrite. Timer-based (no more frozen window), structured parsing, multi-adapter, multi-target ping graph, Spectrum page with channel width and utilization, redesigned UI, saved settings, safer CSV logging.
- **0.02:** log output changed to ASCII so the CSV opens correctly in Excel (original fork).
- **0.01:** original fork.
