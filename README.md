<h1 align="center">tradereport</h1>

<p align="center">
  Turn a closed MT5 trade into a 9:16 replay video. Real candles, sound, three styles.
</p>

<p align="center">
  <a href="#-install">Install</a> · <a href="#-how-to-use">How to use</a> · <a href="#-example">Example</a>
</p>

<p align="center">
  <img src="https://shieldcn.dev/badge/stack-Claude%20Code%20skill-0a0a0a.svg" alt="stack: Claude Code skill">
  <img src="https://shieldcn.dev/badge/python-3.9%2B-2563eb.svg" alt="Python 3.9 or newer">
  <img src="https://shieldcn.dev/badge/output-1080x1920%20MP4-d97706.svg" alt="output: 1080x1920 MP4">
  <a href="LICENSE"><img src="https://shieldcn.dev/badge/license-MIT-7c3aed.svg" alt="license: MIT"></a>
  <img src="https://shieldcn.dev/github/stars/JasonPieterK/tradereport.svg" alt="GitHub stars">
</p>

<p align="center">
  <img src="assets/demo.gif" width="32%" alt="Terminal style, animated replay">
  <img src="assets/night.png" width="32%" alt="Night Desk style">
  <img src="assets/ledger.png" width="32%" alt="Ledger style">
</p>

<p align="center"><sub>Terminal · Night Desk · Ledger. All pictures show made-up sample data.</sub></p>

## <img src="assets/icons/about.png" width="24" height="24" alt=""> What is this

A [Claude Code](https://claude.com/claude-code) skill named `trade-recap`. You give Claude your MT5 history. Claude gets the candles, asks which style you want, and renders the video.

## <img src="assets/icons/features.png" width="24" height="24" alt=""> Features

| | |
|---|---|
| <img src="assets/icons/input.png" width="16" height="16" alt=""> **Input** | MT5 report (HTML or XLSX), CSV, screenshot, or typed details |
| <img src="assets/icons/styles.png" width="16" height="16" alt=""> **Styles** | **Terminal** (phone chart recording), **Night Desk** (big profit and loss, target and stop zones), **Ledger** (paper journal) |
| <img src="assets/icons/candles.png" width="16" height="16" alt=""> **Candles** | Your MT5 bar export, a CSV, or a Twelve Data result |
| <img src="assets/icons/trades.png" width="16" height="16" alt=""> **Several trades** | One video each, or one continuous video |
| <img src="assets/icons/control.png" width="16" height="16" alt=""> **Control** | Timeframe `M1` to `H4`, replay range, chart scale, video length |
| <img src="assets/icons/sound.png" width="16" height="16" alt=""> **Sound** | Ticks, order clicks and a result chime |

## <img src="assets/icons/install.png" width="24" height="24" alt=""> Install

You need [Claude Code](https://claude.com/claude-code), `git`, Python 3.9+ and [ffmpeg](https://ffmpeg.org/) on your PATH.

```bash
pip install pillow openpyxl
git clone https://github.com/JasonPieterK/tradereport.git
cd tradereport
```

**macOS and Linux**

```bash
mkdir -p ~/.claude/skills
cp -R .claude/skills/trade-recap ~/.claude/skills/
```

**Windows (PowerShell)**

```powershell
New-Item -ItemType Directory -Force "$env:USERPROFILE\.claude\skills" | Out-Null
Copy-Item -Recurse -Force ".claude\skills\trade-recap" "$env:USERPROFILE\.claude\skills\"
```

Restart Claude Code. `openpyxl` is only for `.xlsx` reports.

## <img src="assets/icons/use.png" width="24" height="24" alt=""> How to use

1. In MT5, open **Toolbox > History**, right-click, and select **Report > HTML**.
2. Ask Claude:

```
> Make a trade recap video from C:\Users\me\Downloads\ReportHistory.html
```

3. Answer the questions about style, range and length. The video goes to `recaps/`.

<details>
<summary><b>Run the script without Claude</b></summary>

Use `python3` on macOS and Linux.

```bash
python .claude/skills/trade-recap/scripts/recap.py list ReportHistory.html
python .claude/skills/trade-recap/scripts/recap.py video --trade ReportHistory.html --pick 1 --candles candles.csv --style night
```

| Option | Values | Default |
|---|---|---|
| `--style` | `terminal`, `night`, `ledger`, `all` | `terminal` |
| `--pick` | trade numbers, for example `1,2` | the only trade |
| `--combine` | one video for all picked trades | off |
| `--tf` | `M1` `M5` `M15` `M30` `H1` `H4` | fits the trade |
| `--range` | `trade`, `trades`, `4h`, `day` | `trade` |
| `--scale` | `close`, `normal`, `wide`, `fit` | depends on range |
| `--length` | seconds | about 14 for one trade |
| `--theme` | `dark`, `light` (Terminal only) | `dark` |
| `--tz` | time zone label | `WIB` |
| `--note` | your takeaway (Ledger only) | none |

</details>

## <img src="assets/icons/example.png" width="24" height="24" alt=""> Example

A made-up gold trade ([trade.json](examples/trade.json)) and its candles ([candles.csv](examples/candles.csv)) are in `examples/`.

```bash
cd examples
python ../.claude/skills/trade-recap/scripts/recap.py video --trade trade.json --candles candles.csv --style all
```

This writes three videos to `examples/recaps/`.

## <img src="assets/icons/note.png" width="24" height="24" alt=""> Good to know

- Prices and fills come from your data. The order of ticks inside a candle is simulated.
- Every video keeps the `Replay` tag. It shows past trades. It is not advice.
- Fonts download from Google Fonts on the first run.

## <img src="assets/icons/layout.png" width="24" height="24" alt=""> Project layout

| Folder | Content |
|---|---|
| `.claude/skills/trade-recap` | The skill: [SKILL.md](.claude/skills/trade-recap/SKILL.md), script, icon font |
| `examples` | Sample trade and candles |
| `assets` | README pictures |

## <img src="assets/icons/license.png" width="24" height="24" alt=""> License

Released under the [MIT License](LICENSE). Copyright (c) 2026 JasonPieterK.

## <img src="assets/icons/credits.png" width="24" height="24" alt=""> Credits

- [Phosphor Icons](https://phosphoricons.com/) (MIT) are the icons. See the [license](.claude/skills/trade-recap/assets/Phosphor-LICENSE.txt).
- [FFmpeg](https://ffmpeg.org/) makes the video.
- [Pillow](https://python-pillow.org/) draws the frames.
