# Word Redlining Plugin

## What This Is

A Microsoft Word add-in that rewrites selected clauses in legal agreements using AI, applying changes as word-level tracked changes (not whole-block replacements). User selects text, provides rewrite instructions in plain language, and receives precise redlines that integrate naturally into Word's Track Changes workflow.

## Core Value

Word-level tracked changes that feel native to legal review workflows — not clunky block replacements that break the revision experience.

## Requirements

### Validated

(None yet — ship to validate)

### Active

- [ ] Fork word-ai-redliner as foundation (includes office-word-diff for word-level diffs)
- [ ] Manual text selection: user highlights clause, clicks rewrite
- [ ] Free-text prompt input for rewrite instructions (e.g., "make more favorable to buyer")
- [ ] OpenAI API integration (GPT-4/GPT-4o)
- [ ] Word-level tracked changes applied via office-word-diff library
- [ ] Basic taskpane UI for prompt input and status

### Out of Scope

- Auto-detect clauses — future enhancement, start with manual selection
- Saved prompt templates — v1 is free-text only
- Web tool version — add-in first, web demo later
- Multi-user/team features — personal tool first
- Claude API — using OpenAI for this project

## Context

**Starting point:**
Forking [word-ai-redliner](https://github.com/yuch85/word-ai-redliner), which already provides:
- Working Word add-in structure (manifest, taskpane, React UI)
- Integration with office-word-diff for word-level tracked changes
- LLM proxy architecture (currently Ollama, will swap to OpenAI)
- Prompt management foundation

**The office-word-diff library** handles the hard part: applying text changes at word granularity while preserving formatting and generating native Track Changes. Uses Google's diff-match-patch with custom word-level extensions.

**Deployment path:**
1. Personal Word add-in (sideloaded)
2. Later: publish on embed.legal/tools as demo (potentially web version)

**API setup required:**
User needs OpenAI API access at platform.openai.com (separate from ChatGPT Plus subscription). Estimated cost ~$0.01-0.03 per clause rewrite with GPT-4o.

## Constraints

- **Base code**: word-ai-redliner fork — leverage existing add-in structure
- **AI provider**: OpenAI API (GPT-4/GPT-4o) — user's preference
- **Diff engine**: office-word-diff — proven word-level tracked changes
- **Tech stack**: React, TypeScript, Office.js (inherited from word-ai-redliner)
- **Deployment**: Word add-in via sideloading initially

## Key Decisions

| Decision | Rationale | Outcome |
|----------|-----------|---------|
| Fork word-ai-redliner over building from scratch | Already has add-in structure + office-word-diff integration | — Pending |
| OpenAI API over Claude API | User's preference, has ChatGPT familiarity | — Pending |
| Manual selection first, auto-detect later | Reduces complexity, ships faster, auto-detect is feature not foundation | — Pending |
| Free-text prompts only for v1 | Simplest UX, saved templates can come later | — Pending |

---
*Last updated: 2025-01-23 after initialization*
