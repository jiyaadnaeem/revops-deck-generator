# RevOps Deck Generator

## Project Purpose
Generate fully editable, branded `.pptx` presentations. Claude writes a Python script using
`deck_builder.py`, executes it with `python3`, and saves the output to `outputs/`. Two input modes:

- **Mode A — Salesforce data deck**: query Salesforce via MCP tools, then build (pipeline
  review, forecast, QBR, board deck). See the rest of this file.
- **Mode B — Write-up → presentation**: build from a write-up/document/artifacts, tailored to a
  presentation type. No Salesforce queries. See *Write-up → Presentation* below.

---

## Write-up → Presentation (Mode B)

Turn a write-up or set of artifacts into a branded deck tailored to a **presentation type**.
Reuses the existing `add_*` builders — **no new engine code**. Read the source file(s) with the
Read tool, map the content onto the chosen blueprint, attach speaker notes to every slide, then
save. Add a `notes()` helper to the script (from `build_talk_deck.py`):

```python
def notes(text: str):
    prs.slides[-1].notes_slide.notes_text_frame.text = text  # call after each add_*
```

**Type blueprints** (append a new one here to add a type — no code change):
- **Build Overview** (~7–8 slides): Title → Context/Problem → What We Built (`metric`) →
  Architecture (`two_column`) → Key Features → Results/Impact (`metric`) → What's Next → opt. Q&A.
- **Enablement Session** (~9–12 slides, notes-heavy): Title → Learning Objectives → Agenda →
  per-topic `section_divider` + concept slides → Step-by-Step (`two_column` do/why) → Recap →
  Resources → Q&A.
- **Status Update** (~6–8 slides): Title → Exec Summary (`metric`) → Done → In Progress →
  Risks/Blockers → Next Milestones (`table`) → opt. Asks/Decisions.

The full Mode B workflow lives in the `generate-deck` skill (`SKILL.md`).

---

## Session Start
Run a quick connectivity check before doing anything else:
```
# Verify Salesforce MCP is reachable — call salesforce_query_records with:
# object: Account, fields: [Id, Name], limit: 1
```

---

## Salesforce MCP Tools

These tools are configured at the Claude app level (not in `.mcp.json`):

| Tool | Use For |
|------|---------|
| `mcp__salesforce-admin__salesforce_query_records` | Lists of Opportunities, Accounts, Contacts |
| `mcp__salesforce-admin__salesforce_aggregate_query` | SUM, COUNT, AVG, GROUP BY aggregates |
| `mcp__salesforce-admin__salesforce_describe_object` | Discover available fields on any object |
| `mcp__salesforce-admin__salesforce_search_all` | SOSL cross-object search |

**Common SOQL patterns:**

```sql
-- Pipeline by stage (aggregate)
SELECT StageName, COUNT(Id) OpportunityCount, SUM(Amount) TotalAmount
FROM Opportunity
WHERE IsClosed = false AND CloseDate >= THIS_QUARTER
GROUP BY StageName
ORDER BY TotalAmount DESC

-- Top open opportunities
SELECT Name, Account.Name, Amount, StageName, CloseDate, Probability, Owner.Name
FROM Opportunity
WHERE IsClosed = false
ORDER BY Amount DESC
LIMIT 15

-- Won deals by month
SELECT CALENDAR_MONTH(CloseDate) Mo, CALENDAR_YEAR(CloseDate) Yr, SUM(Amount) Revenue
FROM Opportunity
WHERE IsWon = true AND CloseDate = LAST_N_MONTHS:12
GROUP BY CALENDAR_YEAR(CloseDate), CALENDAR_MONTH(CloseDate)
ORDER BY Yr, Mo

-- Forecast by owner
SELECT Owner.Name, SUM(Amount) Total, COUNT(Id) Deals
FROM Opportunity
WHERE IsClosed = false AND CloseDate = THIS_QUARTER
GROUP BY Owner.Name
ORDER BY SUM(Amount) DESC
```

---

## Deck Building Workflow

Follow these phases for every deck request:

### Phase 1 — Parse the request
Identify: deck type, time range, segment/filter, specific metrics requested.

### Phase 2 — Query Salesforce (parallel where possible)
Run all MCP queries needed before writing any Python. Collect all data first.

### Phase 3 — Write the Python script
Write a complete, self-contained Python script that:
1. Imports from `deck_builder`
2. Embeds Salesforce results as Python list-of-dict literals (do NOT make API calls inside the script)
3. Builds slides using the `add_*` functions
4. Calls `save_deck()` and prints the output path

**Script header template:**
```python
#!/usr/bin/env python3
import sys
# Point this at wherever you cloned this repo:
sys.path.insert(0, '/path/to/revops-deck-generator')

from deck_builder import (
    new_presentation, save_deck,
    add_title_slide, add_section_divider,
    add_content_slide, add_chart_text_slide,
    add_full_chart_slide, add_table_slide,
    add_two_column_slide, add_metric_slide,
    make_bar_chart_data, make_line_chart_data, make_pie_chart_data,
    format_currency, format_number, format_percent,
    sf_records_to_table,
)
from pptx.enum.chart import XL_CHART_TYPE
import datetime

today = datetime.date.today().strftime("%B %d, %Y")
```

### Phase 4 — Execute
```bash
python3 /tmp/generate_deck_<timestamp>.py
```

### Phase 5 — Report
Tell the user:
- Full output path
- Number of slides
- How to open: `open 'path/to/deck.pptx'`

---

## Slide Types Reference

| Function | Use For |
|----------|---------|
| `add_title_slide(prs, title, subtitle, date)` | Opening slide — deep navy BG |
| `add_section_divider(prs, section_title, section_number, subtitle)` | Section breaks |
| `add_metric_slide(prs, title, metrics, footnote)` | Executive summary / KPIs (up to 4 big numbers) |
| `add_full_chart_slide(prs, title, chart_data, chart_type, ...)` | Full-width bar, line, or pie chart |
| `add_chart_text_slide(prs, title, chart_data, bullets, ...)` | Chart left + bullet insights right |
| `add_table_slide(prs, title, headers, rows, footnote)` | Opportunity tables, rep leaderboards |
| `add_content_slide(prs, title, bullets, footer)` | Text-only: next steps, summary |
| `add_two_column_slide(prs, title, left_title, left_bullets, right_title, right_bullets)` | Side-by-side comparisons |

**Metric slide format:**
```python
metrics = [
    {"label": "Total Pipeline", "value": "$14.2M", "delta": "+12% QoQ", "positive": True},
    {"label": "Commit",         "value": "$6.1M",  "delta": "+5%",       "positive": True},
    {"label": "Win Rate",       "value": "34%",    "delta": "-2pp",      "positive": False},
    {"label": "Avg Deal Size",  "value": "$82K",   "delta": "+8%",       "positive": True},
]
```

---

## Standard Deck Sequences

**Pipeline Review** (8 slides):
1. Title slide
2. Executive Summary (metric_slide — total pipeline, commit, coverage, win rate)
3. Pipeline by Stage (full_chart — column, $ value)
4. Forecast Breakdown (chart_text — pie or bar by forecast category + insights)
5. Top Opportunities (table_slide — top 10–15 by amount)
6. Rep Performance (table_slide or chart — pipeline by owner)
7. Win/Loss Summary (chart_text — won vs. lost this Q)
8. Next Steps (content_slide)

**QBR** (10–12 slides):
1. Title
2. Quarter Highlights (metric_slide)
3. Section divider: Pipeline
4. Pipeline by Stage
5. Top Opportunities
6. Section divider: Revenue
7. ARR Trend (full_chart — line, last 12 months)
8. Win/Loss Analysis
9. Section divider: Next Quarter
10. Coverage Ratio
11. Forecast
12. Action Items

---

## Chart Type Guide

| Data Shape | Chart Type |
|------------|-----------|
| Comparison across categories | `XL_CHART_TYPE.COLUMN_CLUSTERED` or `BAR_CLUSTERED` |
| Trend over time | `XL_CHART_TYPE.LINE` |
| Part-of-whole (<6 segments) | `XL_CHART_TYPE.PIE` |
| Stacked composition | `XL_CHART_TYPE.COLUMN_STACKED` |

**Never** embed matplotlib images. Always use `add_chart()` (already handled by `deck_builder.py`).

---

## Brand Colors (Claude clay/cream)

| Color | Hex | Use |
|-------|-----|-----|
| Clay  | #D97757 | Header/section bars, chart series 1, accents |
| Ink   | #1F1B16 | Title/section slide backgrounds, table headers |
| Sage  | #5E8C61 | Positive deltas, chart series 2 |
| Sand  | #DDB892 | Subtitles, chart series 3 |
| Cream | #F0E9DC | Alternating table rows, metric boxes |
| Taupe | #8C8175 | Footnotes, labels |

---

## File Paths

- Helper module: `deck_builder.py` (project root)
- Template: `templates/corporate_template.pptx` (regenerate with `python3 create_template.py`)
- Outputs: `outputs/` — filenames include a timestamp automatically

---

## Safety Rules

- Never hardcode Salesforce credentials or org IDs in generated scripts
- Use `python3`, not `python`
- If a Salesforce query fails, report the error before building any slides
- Always null-check Salesforce values: `float(rec.get("Amount") or 0)`
- Always use `open 'path'` to open the file after generation
