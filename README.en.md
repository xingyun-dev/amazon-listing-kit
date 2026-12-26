# amazon-listing-kit

[中文](README.md) | English

![Marketplaces](https://img.shields.io/badge/marketplaces-DE%20%2B%208%20sites-008060)
![Python](https://img.shields.io/badge/python-3.10%2B-3776AB)
![License](https://img.shields.io/badge/license-MIT-green)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey)
![Doctor CI](https://github.com/xingyun-dev/amazon-listing-kit/actions/workflows/doctor.yml/badge.svg)

An **AI-driven, fully local listing pipeline for multi-marketplace Amazon sellers**. You hand the folder to an AI coding/office agent (Antigravity, Cursor, Claude Code, Codex, WorkBuddy, ...), and it turns your raw ERP product sheet into an **upload-ready Amazon flat-file (`.xlsm`)**, then runs the **5-check delivery gate** (default `standard` tier, pure Python).

- **No API key, no `.env`, no Amazon developer authorization.** Everything runs on your own machine.
- **Zero-command for end users**: the agent installs dependencies, asks a few questions, and runs the scripts for you. Agent-facing rules live in [`AGENTS.md`](AGENTS.md).
- The user-facing documentation (guide, glossary, examples) is written in **Chinese**; this page is a concise English entry point.

```text
Raw ERP sheet ──▶ audit / merge variations / number colors / price
                        │
                        ▼
   image review → localized copy → search terms → compliance audit
                        │
                        ▼  (you download the blank template from Seller Central)
   fill official template ──▶ 5-check delivery gate (all PASS) ──▶ upload
```

## Marketplace maturity (honest status)

| Marketplace | Domain | Currency | EU GPSR emails | Title range | Maturity |
|---|---|---|---|---|---|
| **DE** | `amazon.de` | EUR | Required (2) | 68–75 chars, highlights on | **Validated on multiple real production batches (most stable)** |
| US | `amazon.com` | USD | Not required | 140–200 chars | Multi-site architecture support, newly added |
| UK | `amazon.co.uk` | GBP | Not required (see note) | 68–75 chars, highlights on | Multi-site architecture support, newly added |
| FR / IT / ES | `amazon.fr/.it/.es` | EUR | Required (2) | 68–75 chars, highlights on | Multi-site architecture support, newly added |
| JP | `amazon.co.jp` | JPY | Not required | 60–120 chars, 500 B search terms | Multi-site architecture support, newly added |
| CA / AU | `amazon.ca/.com.au` | CAD / AUD | Not required | 140–200 chars | Multi-site architecture support, newly added |

> **Be aware**: only **DE** has been battle-tested with multiple real batches. The other 8 marketplaces (US / UK / FR / IT / ES / JP / CA / AU) are config-driven support added through a shared architecture (`config/sites/<SITE>.json`). On the **first run for any non-DE marketplace**, the agent must probe the legal values of the official blank `.xlsm` template you downloaded from that marketplace's Seller Central before bulk-filling. Do not skip this step.
>
> UK note: listings shipped to Northern Ireland (BT postcodes) still fall under EU GPSR via the Windsor Framework.

## Quick start (3 steps)

1. **Download and unzip.** Get the latest `amazon-listing-kit.zip` from [Releases](https://github.com/xingyun-dev/amazon-listing-kit/releases/latest) and unzip it to a fixed folder.
2. **Give the folder to your AI tool.** Open the unzipped `amazon-listing-kit` folder in Antigravity / Cursor / Claude Code / Codex, or upload it to WorkBuddy and similar tools.
3. **Tell the agent what to do.** Paste a prompt such as:

```text
Please read AGENTS.md in this kit first. Check my environment, install dependencies, then ask me which Amazon marketplace I sell on (DE/US/UK/FR/IT/ES/JP/CA/AU) and configure my brand, pricing formula and SKU prefix. After that, run this batch for marketplace <SITE>; the product sheet is at <path>.
```

Want to practice first? Use the fictional demo sheets in [`examples/`](examples/README.md); the standard product sheet template is [`templates/初始产品表_标准模板.xlsx`](templates/初始产品表_标准模板.xlsx).

## Repository layout

| Path | Purpose |
|---|---|
| `AGENTS.md` | Universal entry for AI agents (orchestration rules, 10 iron rules, 14 pipeline nodes) |
| `install.py` | Cross-platform installer and health check (`--check`, `--doctor`, `--target ...`, `--uninstall`) |
| `setup_config.py` | Interactive store configuration wizard (`--non-interactive --site ...` for agents) |
| `skills/` | 16 skills; main orchestrator `amazon-de-pipeline-flash` holds scripts, `config/口径.yaml` (single source of truth) and `config/sites/*.json` (9 marketplace profiles) |
| `examples/` | 100% fictional offline demo sheets (DE, US, third-party ERP, non-apparel) |
| `templates/` | Standard product sheet template |
| `tests/` | Standalone `unittest` regression suite |
| `.github/workflows/` | `doctor.yml` (CI on Ubuntu + Windows) and `release.yml` (tag-triggered release) |

> **Naming note**: directories named `skills/amazon-de-*` keep their historical names for backward compatibility. They already support all 9 marketplaces (DE/US/UK/FR/IT/ES/JP/CA/AU); a unified rename is planned for v2.

## Development

```text
python install.py --doctor
python -m unittest discover -s tests -v
```

`--doctor` runs the 7 health checks (syntax, config, doc links, structure, mirrored-script SHA-256, fallback regex sync, sanitization). Please make sure it passes before opening a PR.

## License and contributing

- License: [MIT](LICENSE)
- Changelog: [`CHANGELOG.md`](CHANGELOG.md)
- Contributing guide (Chinese): [`CONTRIBUTING.md`](CONTRIBUTING.md) · Agent rules: [`AGENTS.md`](AGENTS.md)
- Issues and ideas: [GitHub Issues](https://github.com/xingyun-dev/amazon-listing-kit/issues)
