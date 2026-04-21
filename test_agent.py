"""
Minimal test agent for ExcelDataTool.

Edit FILE_PATH and QUESTION below, then run:
    uv run test_agent.py
"""
import os
import sys

FILE_PATH = os.path.join(os.path.dirname(__file__), "test_data", "revenue_by_region_100.xlsx")
QUESTION = "What is total revenue by region?"

# ---------------------------------------------------------------------------

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "src"))

from crewai import Agent, Task, Crew, LLM
from excel_data_tool.tool import ExcelDataTool

tool = ExcelDataTool()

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

agent = Agent(
    role="Data Analyst",
    goal="Answer questions about data stored in Excel files.",
    backstory=backstory,
    tools=[tool],
    llm=LLM(model="openai/gpt-4o"),
    verbose=True,
)

task = Task(
    description=(
        f"Answer this question about the file at {FILE_PATH}: {QUESTION}\n\n"
        "First call excel_data with only file_path to inspect the schema. "
        "Then query the 'data' table with a SQL SELECT to answer the question."
    ),
    expected_output="A direct answer backed by the query result, including the key numbers.",
    agent=agent,
)

result = Crew(agents=[agent], tasks=[task], verbose=True).kickoff()
print("\n" + "=" * 60)
print(result)
