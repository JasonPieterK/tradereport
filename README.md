<h1 align="center">tradereport</h1>

<p align="center">A <a href="https://claude.com/claude-code">Claude Code</a> skill that turns a closed MT5 trade into a 9:16 replay video with real candles and sound.</p>

<p align="center">
  <img src="https://shieldcn.dev/badge/stack-Claude%20Code%20skill-0a0a0a.svg" alt="stack: Claude Code skill">
  <img src="https://shieldcn.dev/badge/python-3.9%2B-2563eb.svg" alt="Python 3.9 or newer">
  <a href="LICENSE"><img src="https://shieldcn.dev/badge/license-MIT-7c3aed.svg" alt="license: MIT"></a>
  <img src="https://shieldcn.dev/github/stars/JasonPieterK/tradereport.svg" alt="GitHub stars">
</p>

<p align="center">
  <img src="assets/demo.gif" width="300" alt="Replay of a sample trade in the Terminal style">
</p>

The skill is installed as `trade-recap`. All pictures on this page show made-up sample data, and the videos say `SAMPLE`.

## What it is

You give Claude your MT5 history (HTML or XLSX report, CSV, or a screenshot). Claude gets the candles, asks which style you want, and renders an MP4 (1080x1920, 60 fps, about 20 seconds).

| Terminal | Night Desk | Ledger |
|:---:|:---:|:---:|
| <img src="assets/terminal.png" width="240" alt="Terminal style"> | <img src="assets/night.png" width="240" alt="Night Desk style"> | <img src="assets/ledger.png" width="240" alt="Ledger style"> |
| Phone chart recording, History tab at the end | Dark, big profit and loss, target and stop zones | Paper trade journal |

## Install guide

Requires [Claude Code](https://claude.com/claude-code), `git`, Python 3.9+, [Pillow](https://pypi.org/project/pillow/) and [ffmpeg](https://ffmpeg.org/) on your PATH. For `.xlsx` reports, also install `openpyxl`.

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

Restart Claude Code.

## How to use

Ask Claude in plain words:

```
> Make a trade recap video from C:\Users\me\Downloads\ReportHistory.html
```

Or type `/trade-recap`. Claude asks for the style, replay range, timeframe and length, then renders into `recaps/`.

To run the script without Claude (use `python3` on macOS and Linux):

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

The full rules are in [SKILL.md](.claude/skills/trade-recap/SKILL.md).

## Example

The `examples/` folder has a made-up gold trade ([trade.json](examples/trade.json)) and its candles ([candles.csv](examples/candles.csv)):

```bash
cd examples
python ../.claude/skills/trade-recap/scripts/recap.py video --trade trade.json --candles candles.csv --style all
```

This writes three videos to `examples/recaps/`.

## Good to know

- Prices and fills come from your data. The order of ticks inside a candle is simulated.
- Every video keeps the `Replay` tag. It is a picture of past trades, not advice.
- Fonts download from Google Fonts on the first run.

## Repository layout

```
.claude/skills/trade-recap/   the skill (SKILL.md, scripts, icon font)
examples/                     sample trade and candles
assets/                       README pictures
LICENSE                       MIT
```

## License

[MIT](LICENSE). Copyright (c) 2026 JasonPieterK.

The bundled [Phosphor Icons](https://phosphoricons.com/) font is MIT licensed, see [Phosphor-LICENSE.txt](.claude/skills/trade-recap/assets/Phosphor-LICENSE.txt).
