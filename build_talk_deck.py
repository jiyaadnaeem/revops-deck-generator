#!/usr/bin/env python3
"""
build_talk_deck.py — "From No Code to Claude Code: An Admin Story"

Example Mode B deck: a conference talk built from a write-up using the
deck_builder.py engine, on the default Claude clay/cream theme.

Speaker notes (live-demo talking points) are attached after each slide via
prs.slides[-1].notes_slide — the add_* helpers return None.
"""

import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from deck_builder import (
    new_presentation, save_deck,
    add_title_slide, add_section_divider,
    add_content_slide, add_two_column_slide, add_metric_slide,
)

# ── Build the presentation (branded Claude clay/cream template, 16:9) ─────────
prs = new_presentation()


def notes(text: str):
    """Attach speaker notes to the most recently added slide."""
    slide = prs.slides[-1]
    slide.notes_slide.notes_text_frame.text = text


# ── 1. Title ─────────────────────────────────────────────────────────────────
add_title_slide(
    prs,
    "From No Code to Claude Code",
    "An Admin Story  ·  Jiyaad Naeem, 7× Salesforce Certified",
    date="San Diego SF User Group  ·  June 17, 2026",
)
notes(
    "Welcome. I'm a Salesforce admin, not a developer. Over the last year I turned "
    "Claude into my own assistant for Salesforce work. Today I'll show you what's "
    "possible, how I keep it safe, and how you can set it up yourself in about 10 "
    "minutes — without writing any code."
)

# ── 2. Who I am ──────────────────────────────────────────────────────────────
add_metric_slide(
    prs, "Who I am",
    [
        {"value": "7×",   "label": "Salesforce certifications"},
        {"value": "Admin", "label": "My role — not a developer"},
        {"value": "4",     "label": "Claude-built tools I use weekly"},
        {"value": "0",     "label": "Lines of code I hand-write"},
    ],
    footnote="Numbers to set the stage — the point is: no dev background required.",
)
notes(
    "Quick intro. 7x certified admin — a 'super admin,' but not an engineer. "
    "Everything you'll see, I drive in plain English. I don't hand-write code, and "
    "that's exactly why the 'how I keep it safe' section later matters."
)

# ── 3. Agenda ────────────────────────────────────────────────────────────────
add_content_slide(
    prs, "What we'll cover",
    [
        "What Claude Code is — the 90-second version",
        "4 things I use it for in Salesforce (the fun part)",
        "How I think about building safely — working ≠ production-ready",
        "How to set it up yourself — without writing code",
        "Q&A — bring your hardest admin chore",
    ],
)
notes("Roadmap. Keep us roughly on the four use cases, then save 10–15 min for Q&A.")

# ── 4. What is Claude Code (light 1) ─────────────────────────────────────────
add_content_slide(
    prs, "What is Claude Code?",
    [
        "An AI assistant that lives inside your editor (I use the VS Code extension) — not a browser chat tab",
        "It can take actions: read & write files, run commands, and talk to Salesforce",
        "You describe what you want in plain English; it does the work and shows each step",
        "Think 'a junior admin who never sleeps' — fast and tireless, but needs supervision",
    ],
)
notes(
    "Biggest mental shift for this audience: it's not just a chatbot that gives you "
    "advice — it actually does the work in your tools. The 'junior admin who needs "
    "supervision' framing sets up the safety section."
)

# ── 5. Why it matters for admins (light 2) ───────────────────────────────────
add_content_slide(
    prs, "Why this matters for admins",
    [
        "'No-code' becomes 'just-ask' — describe the field, the flow, the report, and it builds it",
        "It handles the tedious metadata and clicks; you keep the judgment",
        "You stay in control — nothing touches your org without your say-so",
        "It meets you where you are: no developer background required",
    ],
)
notes("This is the thesis of the whole talk: no code → just ask. Land it and move on.")

# ── 6. Section: 4 things ─────────────────────────────────────────────────────
add_section_divider(prs, "4 things I use it for", "01", "The fun part")
notes("Transition into the demos. This is the part people came for.")

# ── 7. #1 Ask directly (DEMO) ────────────────────────────────────────────────
add_content_slide(
    prs, "#1 — Just ask Claude directly",
    [
        "No special setup, no custom agent — I just type what I need",
        "'Create a Priority picklist on Case with High / Med / Low'",
        "'What objects and flows reference the Account Industry field?'",
        "'Write me the SOQL for open opps closing this quarter, by owner'",
        "▶  Live demo",
    ],
)
notes(
    "DEMO (sandbox!): switch to VS Code. Run the 'create a Priority field on Case' "
    "prompt. Show: it describes the object first, asks permission before writing, "
    "creates the field, then confirms. Call out the permission prompt — it never "
    "changed anything without my OK. Fallback if live demo fails: walk the screenshot."
)

# ── 8. #2 Admin Agent ────────────────────────────────────────────────────────
add_content_slide(
    prs, "#2 — My Salesforce Admin Agent",
    [
        "Same Claude — but pre-loaded with admin know-how",
        "Wired to two Salesforce connections + ~36 Salesforce skills",
        "Built-in quality rubrics: 150-pt Apex, 120-pt metadata, 110-pt Flow",
        "It self-checks its work against best practices before it deploys",
        "= 'Claude, but it already knows how we do things'",
    ],
)
notes(
    "The difference vs. slide 7: the Admin Agent is a workspace I set up once, so "
    "Claude starts every session already knowing our naming rules, safety rules, and "
    "quality bar. Optional demo: ask it to create a small custom object end-to-end."
)

# ── 9. #3 Flow Factory ───────────────────────────────────────────────────────
add_two_column_slide(
    prs, "#3 — Salesforce Flow Factory",
    "What it does",
    [
        "Generates record-triggered, screen & scheduled Flows",
        "Validates against an 8-point 'gotcha' checklist",
        "Scores every Flow on a 110-point rubric — won't deploy below the gate",
        "Deploys to the org and verifies",
    ],
    "Why I trust it",
    [
        "Bulk-safe by default (no queries or DML in loops)",
        "Consistent naming and fault paths every time",
        "Catches the mistakes I'd miss at 4:55pm on a Friday",
        "A second set of eyes that never gets tired",
    ],
)
notes(
    "Flows are where admins live — and where it's easy to ship something that works "
    "for one record but melts down in a bulk update. The 110-point gate is the safety "
    "net. Optional demo: generate a before-save flow and show the score."
)

# ── 10. #4 RevOps Deck Generator ─────────────────────────────────────────────
add_content_slide(
    prs, "#4 — RevOps Deck Generator",
    [
        "Turns live Salesforce data into a branded, editable PowerPoint",
        "Pipeline reviews, QBRs, board decks — in minutes, not hours",
        "Fully editable native charts & tables, not flat screenshots",
        "Plot twist: this deck was built with that very engine \U0001f642",
    ],
)
notes(
    "Pause on the last bullet. Yes — the slides they're looking at right now came out "
    "of the same tool, just re-themed to Claude's colors. Great 'wait, what?' moment."
)

# ── 11. Recap ────────────────────────────────────────────────────────────────
add_metric_slide(
    prs, "Four tools, one connection",
    [
        {"value": "Ask",   "label": "Direct requests — fields, SOQL, answers"},
        {"value": "Agent", "label": "Best-practices admin co-pilot"},
        {"value": "Flows", "label": "Generate, score & deploy Flows"},
        {"value": "Decks", "label": "Live data → branded slides"},
    ],
    footnote="All powered by the same Salesforce connection — set up once.",
)
notes("Recap the four, then pivot to the serious part: how I keep this responsible.")

# ── 12. Section: build safely ────────────────────────────────────────────────
add_section_divider(prs, "How I build it safely", "02", "Power + humility")
notes("Tone shift here. This is the slide set that earns trust with a room of admins.")

# ── 13. Build for me & team first ────────────────────────────────────────────
add_content_slide(
    prs, "I build for me and my team first",
    [
        "These are personal & immediate-team accelerators — not org-wide releases",
        "Fast feedback loop: I'm the one using it, so I catch issues immediately",
        "Low blast radius: sandbox-first, small scope, reversible",
        "A big productivity win without betting the whole org on it",
    ],
)
notes("Scope is the first safety control. I'm not handing this to 200 users on day one.")

# ── 14. Working != production-ready ──────────────────────────────────────────
add_content_slide(
    prs, "Working ≠ production-ready",
    [
        "I'm a Salesforce admin, not a software developer — and that matters",
        "Claude's output can run perfectly while the code underneath is fragile or poorly structured",
        "'It works in the demo' is not the same as 'it's built right'",
        "So anything headed for the broader org gets an architecture / code review by an engineer — first",
        "Being honest about my limits is part of doing this responsibly",
    ],
    footer="The single most important slide in this deck.",
)
notes(
    "Slow down here. The honest message: I can't always tell good architecture from "
    "bad just because it runs. That's not a reason to avoid the tool — it's a reason "
    "to put a real engineer in the loop before anything scales org-wide. This is what "
    "separates responsible admin use from cowboy automation."
)

# ── 15. How I keep it safe ───────────────────────────────────────────────────
add_content_slide(
    prs, "How I keep it safe",
    [
        "Sandbox first — production changes need a human yes",
        "Scoring rubrics gate quality before anything deploys",
        "Human review of generated code & metadata",
        "Org-awareness guardrails: Claude announces PROD vs SANDBOX before it acts",
        "When in doubt, plan mode (read-only) — review the plan before any change",
    ],
)
notes("Concrete controls. The plan-mode point previews the setup section's punchline.")

# ── 16. Section: set it up ───────────────────────────────────────────────────
add_section_divider(prs, "Set it up yourself", "03", "~10 minutes, no terminal")
notes("Now the practical how-to. Reassure them: this is genuinely the easy part.")

# ── 17. The only thing I installed by hand ───────────────────────────────────
add_content_slide(
    prs, "The only thing I installed by hand",
    [
        "No npm. No install commands. No terminal.",
        "1) Install VS Code — the free code editor from Microsoft",
        "2) Open Extensions, search 'Claude Code' (by Anthropic), click Install",
        "3) Sign in to your Claude account — done",
        "*Windows: exactly the same three steps",
    ],
)
notes(
    "VERIFY before the talk: confirm the current extension name in the VS Code "
    "Marketplace ('Claude Code' by Anthropic as of build). Mention you need a Claude "
    "account/plan to sign in. This is the ONLY manual install — everything after is 'ask Claude.'"
)

# ── 18. Everything else, I asked Claude ──────────────────────────────────────
add_content_slide(
    prs, "Everything else? I just asked Claude",
    [
        "After that, I didn't hand-configure anything technical",
        "I literally said: 'install the official Salesforce connector, an admin Salesforce connector, and a Salesforce skills pack — and connect them to my org'",
        "Claude installed and wired it all up; I watched and approved each step",
        "That's the whole point: from no code → Claude code",
    ],
)
notes(
    "This is the emotional core of the talk title. I didn't learn MCP config syntax. "
    "I described the outcome and supervised. Anyone in this room can do the same."
)

# ── 19. Two MCP servers ──────────────────────────────────────────────────────
add_two_column_slide(
    prs, "What Claude set up: the Salesforce connections",
    "salesforce-dx  (official)",
    [
        "Salesforce's own connector",
        "Connected to my orgs",
        "Deploys & retrieves metadata",
        "Manages orgs & scratch orgs",
    ],
    "salesforce-admin  (community)",
    [
        "14 hands-on admin tools",
        "Describe objects, create fields & objects",
        "Run SOQL, insert / update data",
        "Read & write Apex, pull debug logs",
    ],
    footnote="These are 'MCP servers' — the universal adapter that lets Claude use outside tools. Think integration user, but for an AI.",
)
notes(
    "Don't over-explain MCP. One line: it's how Claude plugs into Salesforce, like a "
    "connected app / integration user. Two connectors: the official Salesforce one for "
    "deploys, and a community one with hands-on admin tools."
)

# ── 20. Supporting artifacts ─────────────────────────────────────────────────
add_content_slide(
    prs, "What Claude set up: the supporting pieces",
    [
        "A Salesforce skills pack — ~36 skills (metadata, Flow, Apex, SOQL, debug, deploy…) that auto-load best practices",
        "A CLAUDE.md 'house rules' file — naming conventions, safety rules, when to ask before touching prod",
        "Safety hooks — Claude checks and announces which org it's in before acting (PROD vs SANDBOX)",
        "Together: generic Claude → a disciplined Salesforce admin",
    ],
)
notes(
    "The skills + house-rules file are what make it trustworthy. Without them you get "
    "generic Claude; with them you get something that follows YOUR conventions and "
    "asks before doing anything risky. All installed by asking."
)

# ── 21. Stuck? plan mode ─────────────────────────────────────────────────────
add_content_slide(
    prs, "Stuck? Just ask Claude — in plan mode",
    [
        "You don't need to memorize any of this — I didn't",
        "Tell Claude what you want; let it figure out the how",
        "Use plan mode: it researches and proposes a plan, read-only, before changing anything",
        "You review the plan, then approve — nothing touches your org until you say go",
        "Meta moment: this entire setup — and this deck — was built exactly this way",
    ],
)
notes(
    "The reassurance slide. Plan mode = read-only Claude that proposes before it acts. "
    "It's the perfect on-ramp for cautious admins. And yes — this deck itself was "
    "planned in plan mode before a single slide was generated."
)

# ── 22. Takeaways ────────────────────────────────────────────────────────────
add_content_slide(
    prs, "Try this Monday",
    [
        "Install VS Code + the Claude Code extension (~15 minutes)",
        "Then ask Claude to set up the Salesforce connection for you",
        "Start read-only: 'show me all flows that touch the Lead object'",
        "Ask it one real admin chore you've been dreading",
        "Keep prod off-limits until a human reviews — and use plan mode when unsure",
    ],
)
notes("Leave them with something concrete to try tomorrow. Low-risk, read-only first step.")

# ── 23. Thank you / Q&A ──────────────────────────────────────────────────────
add_section_divider(
    prs, "Thank you!", "",
    "Q&A — bring your hardest admin chore  ·  jiyaadnaeem@gmail.com",
)
notes(
    "Open it up. Likely questions: cost/pricing, data privacy/security, does it work in "
    "production orgs, what about change management. Swap the email for your LinkedIn if "
    "you prefer. Thank the group for having you."
)


# ── Save ─────────────────────────────────────────────────────────────────────
path = save_deck(prs, "from-no-code-to-claude-code")
print(f"Deck written: {path}")
print(f"Slides: {len(prs.slides)}")
