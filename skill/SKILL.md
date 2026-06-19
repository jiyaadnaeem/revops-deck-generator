---
name: generate-deck
description: Generate a branded PowerPoint presentation (.pptx). Two modes — (A) from live Salesforce data: pipeline review, forecast, QBR, board deck; or (B) from a write-up/document/artifacts, tailored to a presentation type: Build Overview, Enablement Session, or Status Update. Use when the user asks for a deck, presentation, slide deck, RevOps report, or wants to turn notes/docs into slides. Builds a fully editable .pptx using python-pptx.
argument-hint: "Mode A: 'pipeline review this quarter' | 'QBR for NA Enterprise'  ·  Mode B: 'build overview from notes.md' | 'enablement session from ./docs'"
---

# Generate Deck Skill

Generate fully editable, branded `.pptx` presentations.
Every chart is a native Office chart — double-click in PowerPoint/Keynote to edit data.

---

## Step 0 — Choose the Mode

Decide which input the deck is built from:

- **Mode A — Salesforce Data Deck**: the request is about pipeline, forecast, QBR, board deck,
  rep performance, win/loss — anything driven by **live Salesforce data**. Follow Steps 1–5 below.
- **Mode B — Write-up → Presentation**: the request references a **document, file, folder of
  artifacts, or pasted write-up**, or names a presentation type (Build Overview, Enablement
  Session, Status Update). Jump to the **Mode B** section near the bottom.

If it's ambiguous, infer from the prompt and any named source, then confirm the mode (and, for
Mode B, the presentation type) in one line before building.

---

# Mode A — Salesforce Data Deck

## Step 1 — Parse the Request

Identify from the user's prompt:
- **Deck type**: pipeline review / forecast / QBR / board deck / win-loss / custom
- **Time range**: this quarter / last quarter / this year / last N months / custom dates
- **Segment / filter**: region, team, account tier, stage, owner — or all
- **Specific slides requested** (if any)

If details are missing, infer reasonable defaults (current quarter, all segments) and proceed.

---

## Step 2 — Query Salesforce

Use these MCP tools. Run independent queries **in parallel** to save time.

### Tool: `mcp__salesforce-admin__salesforce_aggregate_query`
Use for totals, counts, averages grouped by a field.

```soql
-- Pipeline by stage
SELECT StageName, COUNT(Id) OpportunityCount, SUM(Amount) TotalAmount
FROM Opportunity
WHERE IsClosed = false AND CloseDate >= THIS_QUARTER
GROUP BY StageName
ORDER BY TotalAmount DESC

-- Forecast by category
SELECT ForecastCategoryName, SUM(Amount) TotalAmount, COUNT(Id) Deals
FROM Opportunity
WHERE IsClosed = false AND CloseDate = THIS_QUARTER
GROUP BY ForecastCategoryName

-- Pipeline by owner
SELECT Owner.Name, SUM(Amount) Total, COUNT(Id) Deals
FROM Opportunity
WHERE IsClosed = false AND CloseDate = THIS_QUARTER
GROUP BY Owner.Name
ORDER BY SUM(Amount) DESC

-- Won deals by month (last 12)
SELECT CALENDAR_MONTH(CloseDate) Mo, CALENDAR_YEAR(CloseDate) Yr, SUM(Amount) Revenue
FROM Opportunity
WHERE IsWon = true AND CloseDate = LAST_N_MONTHS:12
GROUP BY CALENDAR_YEAR(CloseDate), CALENDAR_MONTH(CloseDate)
ORDER BY Yr, Mo
```

### Tool: `mcp__salesforce-admin__salesforce_query_records`
Use for lists of records (opportunities, accounts, contacts).

```soql
-- Top open opportunities
SELECT Name, Account.Name, Amount, StageName, CloseDate, Probability, Owner.Name
FROM Opportunity
WHERE IsClosed = false
ORDER BY Amount DESC
LIMIT 15

-- Recently closed won
SELECT Name, Account.Name, Amount, CloseDate, Owner.Name
FROM Opportunity
WHERE IsWon = true AND CloseDate = THIS_QUARTER
ORDER BY Amount DESC
LIMIT 10

-- Recently closed lost
SELECT Name, Account.Name, Amount, CloseDate, Owner.Name
FROM Opportunity
WHERE IsClosed = true AND IsWon = false AND CloseDate = THIS_QUARTER
ORDER BY Amount DESC
LIMIT 10
```

### Tool: `mcp__salesforce-admin__salesforce_describe_object`
Use when you need to discover field names before querying.
```
object_name: Opportunity
```

---

## Step 3 — Write the Python Script

Write a **complete, self-contained** Python script. Follow this structure exactly:

```python
#!/usr/bin/env python3
"""
{Deck Title} — Generated {date}
"""
import sys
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

# ── Salesforce data (embedded from MCP query results) ─────────────────────────
# Replace these with actual data from the queries above.

pipeline_by_stage = [
    # Each dict is one row from salesforce_aggregate_query
    # {"StageName": "Prospecting", "TotalAmount": 1200000, "OpportunityCount": 8},
]

top_opportunities = [
    # Each dict is one record from salesforce_query_records
    # {"Name": "Acme Deal", "Account": {"Name": "Acme Corp"}, "Amount": 85000,
    #  "StageName": "Proposal", "CloseDate": "2026-06-30", "Probability": 60},
]

# ── Build Presentation ─────────────────────────────────────────────────────────
prs = new_presentation()

# Slide 1: Title
add_title_slide(prs,
    title="Q2 2026 Pipeline Review",
    subtitle="Revenue Operations",
    date=today
)

# Slide 2: Executive Summary
total_pipeline = sum(float(r.get("TotalAmount") or 0) for r in pipeline_by_stage)
add_metric_slide(prs,
    title="Executive Summary",
    metrics=[
        {"label": "Total Pipeline", "value": format_currency(total_pipeline, decimals=0),
         "delta": "", "positive": True},
        # Add more metrics as available
    ],
    footnote=f"Source: Salesforce | As of {today}"
)

# Slide 3: Pipeline by Stage (bar chart)
if pipeline_by_stage:
    chart_data = make_bar_chart_data(
        categories=[r.get("StageName", "") for r in pipeline_by_stage],
        series={"Pipeline ($)": [float(r.get("TotalAmount") or 0) for r in pipeline_by_stage]}
    )
    add_full_chart_slide(prs,
        title="Pipeline by Stage",
        chart_data=chart_data,
        chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
        footnote=f"Open opportunities closing this quarter | Source: Salesforce | {today}"
    )

# Slide 4: Top Opportunities (table)
if top_opportunities:
    headers, rows = sf_records_to_table(
        top_opportunities,
        fields=["Name", "Account.Name", "Amount", "StageName", "CloseDate"],
        headers=["Opportunity", "Account", "Amount ($)", "Stage", "Close Date"]
    )
    for row in rows:
        try:
            row[2] = format_currency(float(row[2]))
        except (ValueError, TypeError):
            pass
    add_table_slide(prs,
        title="Top Opportunities",
        headers=headers,
        rows=rows,
        footnote=f"Top {len(rows)} open opportunities by value | Source: Salesforce | {today}"
    )

# Add more slides as needed...

# ── Save ──────────────────────────────────────────────────────────────────────
output_path = save_deck(prs, "Pipeline_Review")
print(f"Deck saved: {output_path}")
print(f"Slides: {len(prs.slides)}")
print(f"Open with: open '{output_path}'")
```

**Critical rules when writing the script:**
- Embed real Salesforce data as Python list-of-dict literals — never make API calls inside the script
- Null-check all Salesforce values: `float(rec.get("Amount") or 0)`
- Access nested fields via `sf_records_to_table` or explicit `.get()` chains
- All monetary values: format with `format_currency()` before putting in table rows
- All percentages: format with `format_percent()` before display

---

## Step 4 — Execute

Save the script to `/tmp/` and run it:

```bash
python3 /tmp/generate_deck_YYYYMMDD_HHMMSS.py
```

If it errors:
1. Read the full traceback
2. Fix the specific line (wrong field name, type error, missing import)
3. Re-run — do NOT restart from Step 2

**Common errors and fixes:**

| Error | Fix |
|-------|-----|
| `FileNotFoundError: corporate_template.pptx` | Run `python3 /path/to/revops-deck-generator/create_template.py` first |
| `ModuleNotFoundError: pptx` | Run `pip3 install python-pptx` |
| `INVALID_FIELD` in SOQL | Use `salesforce_describe_object` to check available fields |
| `KeyError` on record | Use `.get(field, "")` instead of `rec[field]` |
| `TypeError: float() on None` | Use `float(rec.get("Amount") or 0)` |
| `AttributeError: _series_list` | Ensure ChartData has at least one series added |

---

## Step 5 — Report to User

After successful execution, tell the user:
- The full output path
- Number of slides created
- The command to open it: `open '/path/to/deck.pptx'`

Example:
> Deck created: `/path/to/revops-deck-generator/outputs/Pipeline_Review_20260410_143022.pptx`
> 6 slides — pipeline by stage, top 10 opportunities, exec summary.
> Open with: `open '/path/to/revops-deck-generator/outputs/Pipeline_Review_20260410_143022.pptx'`

---

## Standard Deck Slide Sequences

**Pipeline Review:**
1. Title slide
2. Executive Summary (metric_slide)
3. Pipeline by Stage (full_chart — COLUMN_CLUSTERED)
4. Top Opportunities (table_slide)
5. Forecast Breakdown (chart_text — pie/bar by forecast category)
6. Rep Performance (table_slide)
7. Next Steps (content_slide)

**QBR:**
1. Title
2. Quarter Highlights (metric_slide)
3. Section divider — Pipeline
4. Pipeline by Stage (full_chart)
5. Top Opportunities (table_slide)
6. Section divider — Revenue
7. ARR Trend (full_chart — LINE, last 12 months)
8. Win/Loss Analysis (chart_text)
9. Section divider — Next Quarter
10. Forecast & Coverage (chart_text)
11. Action Items (content_slide)

**Forecast:**
1. Title
2. Forecast Summary (metric_slide — commit, best case, pipeline, quota)
3. Forecast by Category (full_chart — bar)
4. Forecast by Owner (table_slide)
5. Risk & Upside (two_column_slide)
6. Actions (content_slide)

---

# Mode B — Write-up → Presentation

Turn a write-up, document, or set of artifacts into a branded deck **tailored to a
presentation type**. No Salesforce queries — the content comes from the source material.
Reuses the same `deck_builder.py` engine; **no new builder functions are needed**.

## Step B1 — Identify the Presentation Type

If the user named a type, use it. Otherwise infer from the request and confirm in one line.
Shipped types (blueprints below):

- **Build Overview** — share a completed build / what was built
- **Enablement Session** — teach others from a write-up or artifacts
- **Status Update** — report progress on a project

## Step B2 — Gather Source Content

Read the source with the **Read tool**:
- A single file (`notes.md`, a spec, a doc), **multiple files**, or a **folder of artifacts**
  (read the relevant files in it).
- Or use text the user pasted directly into chat.

Extract the key points, the natural structure (sections/headings), and any numbers or metrics
worth surfacing. Prefer the user's own wording for headlines and bullets.

## Step B3 — Map Content onto the Type Blueprint

Fill each section of the chosen blueprint (below) from the source. Where the source is thin on a
section, infer something reasonable from context; omit a section only if it's truly irrelevant.
Keep bullets tight (≤ ~12 words) — put the detail in speaker notes.

## Step B4 — Write the Python Script

Same pattern as Mode A and `build_talk_deck.py`: a **self-contained** script that imports the
`add_*` builders, builds slides from embedded content, attaches speaker notes, saves, and prints
the path.

```python
#!/usr/bin/env python3
"""{Deck Title} — {Presentation Type} — Generated {date}"""
import sys, datetime
sys.path.insert(0, '/path/to/revops-deck-generator')

from deck_builder import (
    new_presentation, save_deck,
    add_title_slide, add_section_divider, add_content_slide,
    add_two_column_slide, add_metric_slide, add_table_slide,
)

today = datetime.date.today().strftime("%B %d, %Y")
prs = new_presentation()   # branded Claude clay/cream template

def notes(text: str):
    """Attach speaker notes to the most recently added slide."""
    prs.slides[-1].notes_slide.notes_text_frame.text = text

# ── Build slides from the write-up, per the chosen blueprint ──────────────────
add_title_slide(prs, "Deck Title", "Subtitle / presenter", date=today)
notes("Opening talking points for this slide.")

# add_content_slide(prs, "Section Title", ["bullet one", "bullet two", ...])
# notes("What to say while this slide is up.")
# ... continue through the blueprint ...

output_path = save_deck(prs, "Build_Overview")   # name it after the deck/type
print(f"Deck saved: {output_path}")
print(f"Slides: {len(prs.slides)}")
print(f"Open with: open '{output_path}'")
```

**Rules:**
- Call `notes("...")` after **every** `add_*` call — talking points / facilitator guidance for
  that slide. (Notes matter most for Enablement Sessions.)
- `add_*` helpers return `None` — always reference `prs.slides[-1]` for notes, never a return value.
- Default to the **Claude clay/cream brand** (the template). Re-theming is possible by editing
  the palette constants in `deck_builder.py` / `create_template.py`, but not required.

## Step B5 — Execute & Report

Run with `python3`, fix-in-place on error (don't restart), then report the path, slide count,
and `open '<path>'` — same as Mode A Steps 4–5.

---

## Presentation Type Blueprints

Each blueprint maps to existing builders. To **add a new type later**, append another blueprint
here — no code changes required.

**Build Overview** (~7–8 slides) — *we finished a build and want to share what we built:*
1. Title (`add_title_slide`)
2. Context / Problem — why we built it (`add_content_slide`)
3. What We Built — solution at a glance (`add_metric_slide` for a few headline facts, or `add_content_slide`)
4. How It Works / Architecture — components & flow (`add_two_column_slide` or `add_content_slide`)
5. Key Features / Capabilities (`add_content_slide` or `add_two_column_slide`)
6. Results / Impact (`add_metric_slide` or `add_content_slide`)
7. What's Next (`add_content_slide`)
8. *(optional)* Thank you / Q&A (`add_section_divider`)

**Enablement Session** (~9–12 slides, notes-heavy) — *teach others from a write-up/artifacts:*
1. Title (`add_title_slide`)
2. Learning Objectives — "by the end you'll be able to…" (`add_content_slide`)
3. Agenda (`add_content_slide`)
4. For each topic: a `add_section_divider` then one or more concept `add_content_slide`s
5. Step-by-Step Walkthrough (`add_content_slide`, or `add_two_column_slide` for do / why)
6. Recap / Key Takeaways (`add_metric_slide` or `add_content_slide`)
7. Resources & Next Steps (`add_content_slide`)
8. Q&A (`add_section_divider`)
> Write **rich facilitator speaker notes on every slide** — this is the type that depends on them most.

**Status Update** (~6–8 slides) — *report progress on a project:*
1. Title (`add_title_slide`)
2. Executive Summary — % complete, milestones hit, key metrics (`add_metric_slide`)
3. What's Done (`add_content_slide`)
4. In Progress (`add_content_slide` or `add_two_column_slide`)
5. Risks / Blockers (`add_content_slide` or `add_two_column_slide`)
6. Next Milestones — dates/owners (`add_content_slide`, or `add_table_slide` for a milestone table)
7. *(optional)* Asks / Decisions Needed (`add_content_slide`)
