# Curatium
Automation framework for Windows built with AutoHotkey v2 and a composable Excel/VBA execution engine.

Curatium orchestrates repeatable desktop and data workflows end-to-end — from driving Windows applications and handling files to assembling and executing modular VBA pipelines inside Excel — with SHA-256 file integrity verification, runtime parameter contract validation, structured QPC/UTC telemetry logging, and a live on-screen status overlay.

## Architecture
- **Libraries (`Shared\Libraries (...)\`)** — Versioned AutoHotkey v2 modules: application orchestration (`Application`); UI input, parameter contract validation, and system telemetry (`Base`); UTC/local timestamps and file time utilities (`Chrono`); hash-verified file/CSV handling (`File`); resolution/DPI-aware image search (`Image`); and structured logging with a live status overlay (`Logging`).
- **Spreadsheet Operations Template (`Shared\Spreadsheet Operations Template\`)** — Modular VBA `Intro` and `Outro` wrappers combined with project-specific `.vba` code at runtime to run validated, checkpointed, and logged worksheet pipelines in Excel and produce standard `.xlsx` workbooks without maintaining `.xlsm` templates.
- **Shared Data (`Shared\Constants\`, `Shared\Mappings\`, `Shared\Images\`)** — Pipe-delimited (`|`) reference constants, application/system lookup tables, and Base64-backed UI image catalogs.
- **Projects & Releases (`Projects\`, `History\`)** — Active project scripts live in `Projects\` and archived versions in `History\`. Dated library folders and templates are frozen releases; codenamed or undated ones are active pre-releases.

Licensed under [MIT](LICENSE).

## Constants
- [BIP-39](https://github.com/bitcoin/bips/blob/master/bip-0039.mediawiki) — MIT, Marek Palatinus, Pavol Rusnak, Aaron Voisine, Sean Bowe `Shared\Constants\BIP-39 (2025-09-20).csv`
- Classical Deities — Unspecified, Akroneiros `Shared\Constants\Classical Deities (2026-12-08).csv`
- Display Resolutions — Unspecified, Akroneiros `Shared\Constants\Display Resolutions (2026-12-08).csv`
- DPI Scales — Unspecified, Akroneiros `Shared\Constants\DPI Scales (2026-12-08).csv`
- [EFF Dice-Generated Passphrases](https://www.eff.org/dice) — CC BY 3.0 US, Electronic Frontier Foundation `Shared\Constants\EFF Dice-Generated Passphrases (2026-06-02).csv`
- [Excel International](https://learn.microsoft.com/en-us/office/vba/api/excel.xlapplicationinternational) — Unspecified, Microsoft `Shared\Constants\Excel International (2025-09-26).csv`
- [Heroes](https://heroes.thelazy.net/index.php/List_of_heroes) — Unspecified, The Unofficial Heroes of Might and Magic III Wiki `Shared\Constants\Heroes (2025-09-20).csv`
- [Middle-earth](https://tolkiengateway.net/wiki/Main_Page) — Unspecified, Tolkien Gateway `Shared\Constants\Middle-earth (2025-12-20).csv`
- [NATO Phonetic Alphabet](https://www.nato.int/en/about-us/nato-history/history-by-theme/symbols-of-nato/nato-phonetic-alphabet) — Unspecified, NATO `Shared\Constants\NATO Phonetic Alphabet (2026-06-02).csv`
- [Word Built-In Style Enumerations](https://learn.microsoft.com/en-us/office/vba/api/word.wdbuiltinstyle) — Unspecified, Microsoft `Shared\Constants\Word Built-In Style Enumerations (2026-09-08).csv`
- [Word International](https://learn.microsoft.com/en-us/office/vba/api/word.wdinternationalindex) — Unspecified, Microsoft `Shared\Constants\Word International (2025-09-26).csv`
- [XKCD Color Survey](https://xkcd.com/color/rgb/) — CC0 1.0 Universal, Randall Munroe `Shared\Constants\XKCD Color Survey (2026-06-02).csv`

## Mappings
- Application Executable Directory Candidates — Unspecified, Akroneiros `Shared\Mappings\Application Executable Directory Candidates.csv`
- Application Executable Versions — Unspecified, Akroneiros `Shared\Mappings\Application Executable Versions.csv`
- Applications — Unspecified, Akroneiros `Shared\Mappings\Applications.csv`
- Command Line Executables — Unspecified, Akroneiros `Shared\Mappings\Command Line Executables.csv`
- [Excel Default Cell Styles](https://support.microsoft.com/en-US/Excel/apply-create-or-remove-a-cell-style) — Unspecified, Microsoft `Shared\Mappings\Excel Default Cell Styles.csv`
- File Signatures — Unspecified, Akroneiros `Shared\Mappings\File Signatures.csv`
- Spreadsheet Operations Template Releases — Unspecified, Akroneiros `Shared\Mappings\Spreadsheet Operations Template Releases.csv`
- [System Management BIOS Type 17 Memory Device - Type](https://www.dmtf.org/sites/default/files/standards/documents/DSP0134_3.10.0.pdf) — DMTF Reproduction Permission, Distributed Management Task Force (DMTF) `Shared\Mappings\System Management BIOS Type 17 Memory Device - Type.csv`
- [Unified Extensible Firmware Interface Plug and Play ID Official Registry](https://uefi.org/PNP_ID_List) — Unspecified, UEFI Forum `Shared\Mappings\Unified Extensible Firmware Interface Plug and Play ID Official Registry.csv`
- Unified Extensible Firmware Interface Plug and Play ID Unofficial Registry — Unspecified, Akroneiros `Shared\Mappings\Unified Extensible Firmware Interface Plug and Play ID Unofficial Registry.csv`

## Third-party code
- [AHK_CNG](https://github.com/jNizM/AHK_CNG) — MIT, jNizM `Shared\AHK_CNG (2021-11-03)\`
- [Class_SQLiteDB](https://www.autohotkey.com/boards/viewtopic.php?t=95389) — Unlicense, just me `Shared\Class_SQLiteDB (2023-11-28)\`
- [jsongo_AHKv2](https://github.com/GroggyOtter/jsongo_AHKv2) — GPL-3.0, GroggyOtter `Shared\jsongo_AHKv2 (2025-02-26)\`
- [UIA-v2](https://github.com/Descolada/UIA-v2) — MIT, Descolada `Shared\UIA-v2 (2026-04-04)\`