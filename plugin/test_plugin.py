import asyncio
from pathlib import Path
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from checks import SAMPLE, benchmark
from engine import TOOLS


def test_benchmark():
    assert benchmark()


def test_stdio():
    async def exercise():
        root = Path(__file__).resolve().parent
        config = StdioServerParameters(
            command="sh", args=["run.sh", "serve"], cwd=str(root)
        )
        async with stdio_client(config) as streams:
            async with ClientSession(*streams) as session:
                await session.initialize()
                assert {t.name for t in (await session.list_tools()).tools} == {
                    t.__name__ for t in TOOLS
                }
                for i, tool in enumerate(TOOLS):
                    args = (
                        SAMPLE
                        if not i
                        else dict(
                            source="import api\napi.call(delay=1)",
                            qualified="api.call",
                            old="delay",
                            new="timeout",
                        )
                    )
                    response = await session.call_tool(tool.__name__, args)
                    assert not response.isError and response.structuredContent == tool(
                        **args
                    )

    asyncio.run(exercise())


def test_counts_by_sheet_preserve_finding_order(tmp_path):
    from openpyxl import Workbook
    from engine import main

    path = tmp_path / "audit.xlsx"
    book = Workbook()
    book.active.title = "売上"
    book.active.append(["#DIV/0!", "#N/A"])
    book.create_sheet("Clean sheet").append([42])
    book.create_sheet("Costs").append(["#VALUE!"])
    book.save(path)

    report = main([str(path)])
    assert report["counts_by_sheet"] == {"売上": 2, "Clean sheet": 0, "Costs": 1}
    assert sum(report["counts_by_sheet"].values()) == report["count"] == 3
    assert [(f["sheet"], f["cell"]) for f in report["findings"]] == [
        ("売上", "A1"),
        ("売上", "B1"),
        ("Costs", "A1"),
    ]
