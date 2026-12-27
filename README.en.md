# amazon-listing-kit

[中文](README.md) | English

![Marketplaces](https://img.shields.io/badge/marketplaces-DE%20%2B%208%20sites-008060)
![Python](https://img.shields.io/badge/python-3.10%2B-3776AB)
![License](https://img.shields.io/badge/license-MIT-green)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey)
[![Release](https://img.shields.io/github/v/release/xingyun-dev/amazon-listing-kit)](https://github.com/xingyun-dev/amazon-listing-kit/releases/latest)
![Doctor CI](https://github.com/xingyun-dev/amazon-listing-kit/actions/workflows/doctor.yml/badge.svg)

An **AI-driven, fully local listing pipeline for multi-marketplace Amazon sellers**. You hand the folder to an AI coding/office agent (Antigravity, Cursor, Claude Code, Codex, WorkBuddy, ...), and it turns your raw ERP product sheet into an **upload-ready Amazon flat-file (`.xlsm`)**, then runs the **5-check delivery gate** (default `standard` tier, pure Python).

- **No API key, no `.env`, no Amazon developer authorization.** Everything runs on your own machine.
- **Zero-command for end users**: the agent installs dependencies, asks a few questions, and runs the scripts for you. Agent-facing rules live in [`AGENTS.md`](AGENTS.md).
- The user-facing documentation (guide, glossary, examples) is written in **Chinese**; this page is a concise English entry point.

![amazon-listing-kit 4-stage automated listing workflow](docs/assets/workflow.svg)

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

## Key capabilities

- **9-marketplace config architecture**: driven by `config/sites/<SITE>.json` (DE battle-tested; US/UK/FR/IT/ES/JP/CA/AU generic support with first-run template probing).
- **Universal ERP intake & auto-renaming**: adapts third-party ERP headers, plain numeric prices, and parentless SPU sheets via `adapt_erp.py`; automatically renames raw numeric/timestamp product files to short Chinese names with a rename log and stages them under `待上架\` before Stage 1.
- **Customizable Listing generation logic**: shows a one-screen Chinese summary card before Step 4 copywriting with 3 choices (default / tweak / rewrite from your template). Uses three-layer config stacking (`copy_style.default.json` → persistent gitignored `copy_style.local.json` → per-batch `--style` override) and two-layer guardrails: house-style rules are 100% customizable, while Amazon official hard redlines stay locked (`exit 2`) unless explicitly acknowledged (`--ack-risk`, downgraded to `WARN`).
- **250-byte search-term compliance**: `pack_250_cells.py` enforces compliance filtering by default (logging filtered terms in a dedicated sheet) and packs up to 249B (500B for JP).
- **Two-mode main-image filling**: choose `probe` (auto white-background model-photo scoring) or 0-second `original` direct fill from `代理链接 1..9` (`--start-pos 1..9` with automatic non-empty fallback).
- **5-check pure-Python delivery gate**: cross-platform `standard` tier catches pricing, SKU collisions, GPSR emails, parent-child mismatch, invalid enums, and file locks before upload.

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
| `install.py` | Cross-platform installer and health check (`--check`, `--doctor`, `--target ...`, `--uninstall` keeps `口径.yaml` and `copy_style.local.json` backups by default, add `--purge` to remove) |
| `setup_config.py` | Interactive store configuration wizard (`--non-interactive --site ...` for agents) |
| `skills/` | 16 skills; main orchestrator `amazon-de-pipeline-flash` holds scripts, `config/口径.yaml` (single source of truth), `config/copy_style.default.json` and `config/sites/*.json` (9 marketplace profiles) |
| `examples/` | 100% fictional offline demo sheets (DE, US, third-party ERP, non-apparel) |
| `templates/` | Standard product sheet template |
| `tests/` | Standalone `unittest` regression suite (27 tests) |
| `.github/workflows/` | `doctor.yml` (Ubuntu + Windows + macOS), `release.yml` (tag-triggered release), and `cloud-e2e.yml` (clean release-ZIP end-to-end test) |

> **Naming note**: directories named `skills/amazon-de-*` keep their historical names for backward compatibility. They already support all 9 marketplaces (DE/US/UK/FR/IT/ES/JP/CA/AU); a unified rename is planned for v2.

## Development

```text
python install.py --doctor
python -m unittest discover -s tests -v
```

`--doctor` runs the 7 health checks (syntax, config, doc links, structure, mirrored-script SHA-256, fallback regex sync, sanitization). Please make sure it passes before opening a PR.

## Deep-dive documentation (Chinese)

A 7-article companion column covers the architecture, 14 pipeline nodes, delivery gate and real-world limits:

1. [Overview: amazon-listing-kit (9 marketplaces)](https://xingyun-dev.github.io/docs/amazon-listing-kit/)
2. [Architecture & 16-skill breakdown](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E6%9E%B6%E6%9E%84%E8%AE%BE%E8%AE%A1%E4%B8%8E16%E4%B8%AASkill%E6%8B%86%E8%A7%A3.html)
3. [Zero-command quick start & 6 demo sheets](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E9%9B%B6%E5%91%BD%E4%BB%A4%E5%B0%8F%E7%99%BD%E4%B8%8A%E6%89%8B%E4%B8%8E%E6%BC%94%E7%BB%83%E6%8C%87%E5%8D%97.html)
4. [14-node pipeline & core algorithms](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E5%85%A8%E6%B5%81%E7%A8%8B14%E8%8A%82%E7%82%B9%E4%B8%8E%E6%A0%B8%E5%BF%83%E7%AE%97%E6%B3%95%E8%A7%A3%E6%9E%90.html)
5. [5-check delivery gate & flat-file pitfalls](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E4%BA%A4%E4%BB%98%E9%97%A8%E7%A6%81%E4%B8%8E%E6%A8%A1%E6%9D%BF%E5%A1%AB%E8%A1%A8%E9%98%B2%E8%B8%A9%E5%9D%91.html)
6. [Seller glossary & Amazon error code reference](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E8%B7%A8%E5%A2%83%E7%94%B5%E5%95%86%E5%90%8D%E8%AF%8D%E4%B8%8E%E6%8A%A5%E9%94%99%E4%BB%A3%E7%A0%81%E9%80%9F%E6%9F%A5.html)
7. [Known limitations, boundaries & open-source roadmap](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E5%AE%9E%E6%88%98%E5%B1%80%E9%99%90%E8%BE%B9%E7%95%8C%E4%B8%8E%E5%BC%80%E6%BA%90%E6%BC%94%E8%BF%9B%E8%B7%AF%E7%BA%BF.html)

## License, security and contributing

- License: [MIT](LICENSE)
- Security & privacy policy (Chinese): [`SECURITY.md`](SECURITY.md)
- Changelog: [`CHANGELOG.md`](CHANGELOG.md)
- Contributing guide (Chinese): [`CONTRIBUTING.md`](CONTRIBUTING.md) · Agent rules: [`AGENTS.md`](AGENTS.md)
- Issues and ideas: [GitHub Issues](https://github.com/xingyun-dev/amazon-listing-kit/issues)
