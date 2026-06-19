# Deck Generator

Generate fully editable, branded PowerPoint (`.pptx`) presentations from a Python
script — **every chart is a native Office chart** (double-click in PowerPoint or
Keynote to edit the data; no flat screenshots).

It ships as a [Claude Code](https://claude.com/claude-code) **skill** (`generate-deck`)
plus a small `python-pptx` engine (`deck_builder.py`). Claude writes a self-contained
script against the engine, runs it, and saves a timestamped deck to `outputs/`.

## Two modes

- **Mode A — Salesforce data deck**: query live Salesforce data via MCP tools, then
  build a pipeline review, forecast, QBR, or board deck.
- **Mode B — Write-up → presentation**: turn a write-up, doc, or folder of artifacts
  into a deck tailored to a presentation type — **Build Overview**, **Enablement
  Session**, or **Status Update** — with speaker notes on every slide.

The full workflow for both modes lives in [`skill/SKILL.md`](skill/SKILL.md).

## Quick start

```bash
pip install -r requirements.txt

# 1. Generate the branded template (run once)
python3 create_template.py

# 2. Build the example talk deck (Mode B)
python3 build_talk_deck.py
# -> writes a timestamped .pptx into outputs/
```

To build your own deck, write a script that imports the `add_*` builders from
`deck_builder.py` (see `build_talk_deck.py` and `skill/SKILL.md` for the pattern),
then run it with `python3`.

## Slide builders

| Function | Use for |
|----------|---------|
| `add_title_slide` | Opening slide — ink background, clay accent |
| `add_section_divider` | Section breaks |
| `add_metric_slide` | Executive summary / KPIs (up to 4 big numbers) |
| `add_full_chart_slide` | Full-width bar / line / pie chart |
| `add_chart_text_slide` | Chart left + bullet insights right |
| `add_table_slide` | Tables — opportunities, leaderboards |
| `add_content_slide` | Text-only: next steps, summary |
| `add_two_column_slide` | Side-by-side comparisons |

## Brand palette (Claude clay/cream)

| Color | Hex | Use |
|-------|-----|-----|
| Clay  | `#D97757` | Header/section bars, chart series 1, accents |
| Ink   | `#1F1B16` | Title/section backgrounds, table headers |
| Sage  | `#5E8C61` | Positive deltas, chart series 2 |
| Sand  | `#DDB892` | Subtitles, chart series 3 |
| Cream | `#F0E9DC` | Alternating table rows, metric boxes |
| Taupe | `#8C8175` | Footnotes, labels |

Re-theme by editing the palette constants at the top of `deck_builder.py` and
`create_template.py`, then re-running `create_template.py`.

## Layout

```
deck_builder.py      # the engine — slide builders, chart factories, formatters
create_template.py   # generates templates/corporate_template.pptx (run once)
build_talk_deck.py   # example Mode B deck
skill/SKILL.md       # the generate-deck Claude Code skill (full workflow)
CLAUDE.md            # house rules / reference for Claude Code
templates/           # generated branded template
outputs/             # generated decks (gitignored)
```

## Notes

- Salesforce data (Mode A) is read **live via MCP tools** and embedded into the
  generated script as literals at build time — no credentials are stored in this repo.
- Requires `python-pptx` and `lxml` (see `requirements.txt`).
