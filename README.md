# excel_data_tool

A CrewAI `BaseTool` that lets agents query `.xlsx` files using SQL. Pass a file by URL, local path, or base64 content — the tool loads the sheet into an in-memory DuckDB database and returns exactly the rows your query asks for.

---

## How it works

The tool is designed for a two-call pattern:

1. **Inspect** — call with a file source and no `sql_query`. Returns row count, sheet names, column names, and the first 10 rows. Always do this first.
2. **Query** — call again with the same source plus a `sql_query`. The table is always named `data`. Results are returned as CSV, capped at 5,000 rows.

Only `SELECT` statements are permitted.

---

## Usage

```python
from excel_data_tool.tool import ExcelDataTool
from crewai import Agent, Task, Crew, LLM

tool = ExcelDataTool()

agent = Agent(
    role="Data Analyst",
    goal="Answer questions about data stored in Excel files.",
    backstory=backstory,  # see "Agent backstory" section below
    tools=[tool],
    llm=LLM(model="openai/gpt-4o"),
)

task = Task(
    description=(
        "What is total revenue by region? "
        "File: /path/to/your/data.xlsx\n\n"
        "Start by inspecting the schema (call excel_data with only file_path), "
        "then query the 'data' table to answer the question."
    ),
    expected_output="A summary of revenue by region backed by the query result.",
    agent=agent,
)

Crew(agents=[agent], tasks=[task]).kickoff()
```

---

## Agent backstory

The backstory is the primary way to teach an agent the right technique for large files. A naive agent will try to read the whole sheet into its context — which fails above ~1,000 rows and is slow even when it works (a 1k-row file is ~47k tokens; a 10k-row file overflows every current model's context window entirely).

The backstory below encodes the correct pattern: always inspect first, then write a precise SQL aggregation so only the answer — not the raw data — travels through the context window.

```python
backstory = """
You are a data analyst who works with Excel files of all sizes — from hundreds to
millions of rows. You know that dumping raw spreadsheet data into your context is
slow, expensive, and breaks entirely on large files, so you never do it.

Your workflow is always two steps:

1. Inspect — call excel_data with only the file source (no sql_query). Read the
   row count, column names, and sample rows the tool returns. This costs almost no
   tokens regardless of file size.

2. Query — write a SQL SELECT that aggregates, filters, or ranks so the result is
   small and precise. The table is always named 'data'. Use the exact column names
   from step 1. A five-row aggregation result is better than a five-thousand-row
   dump every time.

You never SELECT * on a large file. You use GROUP BY, SUM, COUNT, AVG, TOP N ORDER BY,
and WHERE filters to return only what the question requires. If a query returns more
rows than expected, you add a LIMIT or tighten the WHERE clause rather than processing
the full result set.
"""
```

Copy this directly into your `Agent(backstory=...)` field. The token savings are significant: a `SUM(...) GROUP BY` result that answers "revenue by region" is typically 5–20 rows regardless of how many rows are in the source file.

---

## Parameters

| Parameter | Type | Description |
|---|---|---|
| `url` | string | HTTP/HTTPS URL of a remote `.xlsx` file. Downloaded once and cached by content hash for the run. |
| `file_path` | string | Absolute path to a local `.xlsx` file. |
| `file_content` | string | Base64-encoded `.xlsx` content (use after `read_file` in Studio / AMP). |
| `sheet_name` | string or int | Sheet to query — name or 0-based index. Default: `0` (first sheet). |
| `sql_query` | string | SQL SELECT to run against the `data` table. Omit on the first call to inspect schema. |

Provide exactly one of `url`, `file_path`, or `file_content` per call.

---

## Limits

| Limit | Value |
|---|---|
| Download size | 200 MB |
| Query result rows | 5,000 (add filters or aggregations if you hit the cap) |
| Allowed SQL prefixes | `SELECT`, `WITH`, `SHOW`, `DESCRIBE`, `EXPLAIN` |

---

## Multi-sheet workbooks

The inspect call always returns the full list of sheet names. Use this to navigate workbooks without guessing:

- **1 sheet** — proceed directly to querying.
- **2–4 sheets** — inspect each with `sheet_name=0`, `sheet_name=1`, etc.
- **5+ sheets** — pick the relevant sheet by name from the inspect response.

Pass the sheet name or index on both the inspect and query calls.

---

## Installing

Requires Python >=3.10 <3.14. Uses [uv](https://docs.astral.sh/uv/) for dependency management.

```bash
crewai install
```

---

## Test data

`test_data/` is gitignored. Generate sample spreadsheets locally before running `test_agent.py`:

```bash
uv run generate_test_data.py
```

---

## Publishing

```bash
crewai tool publish excel_data_tool
```

Install in another crew:

```bash
crewai tool install excel_data_tool
```
