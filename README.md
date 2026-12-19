![SheetSherlock — Excel formula review](docs/banner.svg)

[![Checks](https://github.com/sale7205/SheetSherlock/actions/workflows/test.yml/badge.svg)](https://github.com/sale7205/SheetSherlock/actions/workflows/test.yml)
![Python](https://img.shields.io/badge/Python-3.12--3.14-376998)
[![MCP](https://img.shields.io/badge/MCP-stdio-246b64)](#codex-and-mcp)
[![MIT](https://img.shields.io/badge/license-MIT-56647a)](LICENSE)

Find hardcoded overrides, gaps and broken references in Excel workbooks. SheetSherlock writes a separate review file with cell addresses and suggested formulas.

[Quickstart](#quickstart) · [Benchmark](#benchmark) · [CLI](#cli) · [Codex and MCP](#codex-and-mcp) · [Source](plugin/engine.py)

## Quickstart

Run the self-contained example on macOS or Linux with Git and either uv or Python 3 with pip and venv.

```sh
git clone https://github.com/sale7205/SheetSherlock.git
cd SheetSherlock
./run benchmark
```

The first run downloads locked dependencies and sets up a local environment. The launcher installs uv locally if needed. The CLI works without a model or API key.

## Benchmark

### Which cells broke the formula pattern?

If B1 contains `=A1*2` and B3 contains `=A3*2`, both formulas translate to `=A2*2` at B2. A literal 4 there looks right today but will stay fixed if A2 changes.

| Cell | Finding | Suggested formula |
| --- | --- | --- |
| B2 | Hardcoded number | `=A2*2` |
| B4 | Missing formula | `=A4*2` |
| B6 | Inconsistent formula | `=A6*2` |
| B8 | Broken reference | Manual review |

The test checks all four locations, verifies the review stores suggestions as text and compares the original workbook byte for byte. Check subtotals and intentional overrides before accepting a suggestion.

[Raw JSON](benchmark.json) · [Reproduce the fixture](plugin/checks.py)

The benchmark uses synthetic inputs to test deterministic behavior. It does not measure model accuracy.

## CLI

```sh
./run model.xlsx --review review.xlsx
```

XLSX only. Review formulas are inert text. This heuristic checks vertical neighbors and common error references. It does not calculate workbook values or validate accounting assumptions. Each worksheet is limited to 500,000 cells. Use trusted files.

## Codex and MCP

From the repository root, install the [Codex skill](plugin/skills/sheet-sherlock/SKILL.md) and its local MCP server together.

```sh
codex plugin marketplace add "$PWD"
codex plugin add sheet-sherlock@sheet-sherlock-tools
```

In a new session, try this prompt.

> Use `$sheet-sherlock` to review this workbook for broken formulas. Show the neighboring cells that support each suggestion and leave the source unchanged.

Use `inspect_grid` with rows as a rectangular list of values, starting at A1. Preserve formulas as strings beginning with =.

Other MCP clients can start the server over stdio with this configuration. Replace the path with the absolute location of your checkout.

```json
{
  "mcpServers": {
    "sheet-sherlock": {
      "command": "/absolute/path/to/SheetSherlock/run",
      "args": [
        "serve"
      ]
    }
  }
}
```

The MCP tools process structured inputs. Use the CLI for local files and the host model for interpretation.

## Development

```sh
./run test
./run benchmark > result.json
diff -u benchmark.json result.json
```

The [test suite](plugin/test_plugin.py) connects a real MCP client over stdio. [CI](.github/workflows/test.yml) also checks that the generated results match the committed benchmark on Linux.
