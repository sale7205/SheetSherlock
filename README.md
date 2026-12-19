# SheetSherlock

**Audit Excel formulas and generate a cell-level review workbook.**

[Quickstart](#quickstart) · [Measured results](benchmark.json) · [Skill](plugin/skills/sheet-sherlock/SKILL.md) · [Source](plugin/engine.py) · [MIT](LICENSE)

## Quickstart

From this folder on macOS or Linux, run the bundled example.

```sh
./run benchmark
```

The workbook contained a hardcoded number, a gap, a divergent formula and a broken reference. All four were located and the source remained byte-identical. The [fixture](plugin/checks.py) uses synthetic inputs. These checks exercise deterministic logic. They do not measure live model quality.

## Use your own data

```sh
./run model.xlsx --review review.xlsx
```

XLSX only. Review formulas are inert text. This heuristic checks vertical neighbors and common error references. It does not calculate workbook values or validate accounting assumptions. Each worksheet is limited to 500,000 cells. Use trusted files.

## Codex skill and MCP server

```sh
codex plugin marketplace add "$PWD"
codex plugin add sheet-sherlock@sheet-sherlock-tools
```

Start a new session and ask the agent to use `$sheet-sherlock`. For another MCP client use the absolute path to `run` as the command and `["serve"]` as arguments. The MCP interface accepts structured data. File handling and local execution belong to the CLI. Your host model supplies the reasoning.

Use inspect_grid with rows as a rectangular list of values, starting at A1. Preserve formulas as strings beginning with =.

Inspect the original formula text, translate both vertical neighbors to the candidate coordinate and check that they agree. Review subtotals, section boundaries and intended overrides before suggesting a correction. Give sheet names, cells and evidence. Keep the source untouched and write a separate review workbook.

## Development

Use Python 3 with venv and pip or an existing uv installation. On first launch the script installs uv locally if needed. uv resolves a compatible Python runtime and installs the locked packages. Initial setup needs network access. No model key is required for the CLI.

```sh
./run test
./run benchmark
```

The tests exercise the benchmark, edge cases and a real client connected to the server over stdio. CI runs the suite on Linux and compares benchmark output with the committed report.
