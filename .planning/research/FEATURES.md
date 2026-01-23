# Feature Research: AI-Powered Legal Clause Rewriting Tool

**Domain:** Legal Document Editing / Contract AI
**Researched:** 2026-01-23
**Confidence:** HIGH (multiple authoritative sources, verified patterns)

## Executive Summary

The AI legal document editing space has matured significantly, with 79% of legal professionals now using AI (2025). The critical differentiator for this project is **word-level tracked changes that feel native to legal workflows** - most competitors either replace entire blocks or generate separate comparison documents rather than producing surgical inline edits.

**Key insight:** Lawyers are willing to use AI for review (58%) but remain hesitant about AI redlining (31%). The barrier is trust, not capability. Native tracked changes that lawyers can inspect word-by-word builds that trust.

## Feature Landscape

### Table Stakes (Users Expect These)

| Feature | Why Expected | Complexity | Notes |
|---------|--------------|------------|-------|
| **Microsoft Word integration** | 100% of legal drafting happens in Word; copy-paste workflows are rejected | HIGH | Word add-in architecture required; WordApi 1.6+ for tracked changes |
| **Tracked changes output** | Legal review workflows depend on visible change tracking; this is non-negotiable | HIGH | Must produce native Word tracked changes, not separate redline documents |
| **Free-text instruction input** | Users need to describe rewrites in natural language ("make this more favorable to us") | LOW | Standard prompt interface |
| **Selection-based operation** | Users select specific text to rewrite, not whole documents | LOW | Word API provides selection context |
| **Preserve legal meaning** | Rewrites must maintain substantive legal effect unless instructed otherwise | N/A (LLM) | Prompt engineering; include in system prompt |
| **Human oversight workflow** | AI suggests, human approves - mandatory for legal work | LOW | Accept/reject tracked changes is built into Word |

### Differentiators (Competitive Advantage)

| Feature | Value Proposition | Complexity | Notes |
|---------|-------------------|------------|-------|
| **Word-level diff (not block replacement)** | Surgical precision shows exactly what changed; lawyers can review individual word changes vs. entire paragraph replacements | HIGH | Core differentiator; requires sophisticated diff algorithm. Most tools replace whole blocks. |
| **Instant inline results** | Changes appear directly in document at selection point, no copy-paste or side panel | MEDIUM | Better UX than tools requiring panel navigation |
| **Minimal UI footprint** | Clean, focused interface; progressive disclosure | LOW | Avoid feature bloat; resist dashboard creep |
| **Speed** | Sub-3-second response for typical clause rewrite | MEDIUM | LLM latency + diff computation; streaming helps perceived speed |
| **Explanation of changes (optional toggle)** | Show rationale for each edit as comment or tooltip | MEDIUM | Builds trust; addresses lawyer concern about AI "black box" |

### Anti-Features (Commonly Requested, Often Problematic)

| Feature | Why Requested | Why Problematic | Alternative |
|---------|---------------|-----------------|-------------|
| **Clause library / playbook** | "Store our preferred language" | Massive scope creep; requires database, versioning, search, governance. Enterprise feature. | v2+ consideration; for MVP use prompt context only |
| **Full document review** | "Scan entire contract for issues" | Different product; requires risk scoring, categorization, multi-pass analysis. Hallucination risk multiplies. | Stay focused on selection-based rewriting |
| **Multi-party collaboration** | "Let team members see suggestions" | Requires user accounts, permissions, sync. Word already handles collaboration. | Use Word's native collaboration |
| **Risk scoring / flagging** | "Tell me which clauses are risky" | Requires legal domain training, playbook alignment, false positive management. High liability. | Out of scope; different product category |
| **Template generation** | "Generate entire agreement from scratch" | Massive liability; hallucination risk; requires extensive validation | Explicitly not supported |
| **Auto-accept suggestions** | "Just apply the AI's changes automatically" | Removes human oversight; violates legal professional responsibility | Never implement; always require explicit accept |
| **Chat interface for Q&A** | "Let me ask questions about the contract" | Scope creep; different use case; hallucination risk for legal queries | Separate product if ever |
| **Citation / legal research** | "Find cases supporting this clause" | Entirely different product; massive hallucination risk (17-82% error rates in legal AI) | Never implement |

## Feature Dependencies

```
[Selection + Instructions]
         |
         v
   [LLM Rewrite]
         |
         v
  [Diff Algorithm] <-- CRITICAL: word-level, not block-level
         |
         v
[Tracked Changes API] <-- WordApi 1.6+ required
         |
         v
  [Insert in Document]
```

**Critical path:** Word-level diff algorithm is the technical innovation. Without it, output is indistinguishable from competitors.

**Dependency notes:**
- LLM rewrite is commodity (any capable model works)
- Diff algorithm is differentiator (custom implementation required)
- Word API is constraint (must use tracked changes correctly)

## MVP Definition

### Launch With (v1)

- [x] **Word add-in shell** - Taskpane that loads in Word, connects to document
- [x] **Text selection capture** - Get user's selected text from document
- [x] **Instruction input field** - Free-text box for rewrite instructions
- [x] **LLM integration** - Send selection + instructions, receive rewritten text
- [x] **Word-level diff** - Compute granular changes between original and rewritten
- [x] **Tracked changes insertion** - Apply diff as native Word tracked changes
- [x] **Basic error handling** - Handle API failures, empty selections gracefully

**Why these are essential:**
- Together they deliver the core value proposition: select text, describe change, get word-level tracked changes
- Anything less is not a functioning product
- Anything more is scope creep

### Add After Validation (v1.x)

- [ ] **Explanation toggle** - Show rationale for changes as Word comments
  - *Trigger:* User feedback requesting "why did it change X?"

- [ ] **Streaming response** - Show changes appearing progressively
  - *Trigger:* Users complain about perceived slowness

- [ ] **Instruction history** - Remember recent instructions for reuse
  - *Trigger:* Users repeatedly type similar instructions

- [ ] **Undo/redo integration** - Ensure tracked changes work with Word undo
  - *Trigger:* Users accidentally accept/reject changes

- [ ] **Tone presets** - Quick buttons: "More favorable to us", "Soften language", "Make mutual"
  - *Trigger:* Common instruction patterns emerge from usage

### Future Consideration (v2+)

- [ ] **Clause library integration** - Pull from organizational approved language
  - *Why defer:* Requires database, versioning, governance; enterprise feature

- [ ] **Batch operations** - Rewrite multiple selections with same instruction
  - *Why defer:* Complexity; validate single-selection first

- [ ] **Custom model fine-tuning** - Train on firm's drafting style
  - *Why defer:* Major infrastructure; requires significant usage data

- [ ] **Analytics dashboard** - Track usage patterns, common rewrites
  - *Why defer:* Not core value; distraction from main feature

## Competitor Feature Analysis

| Feature | Spellbook | LegalFly | Legora | Ivo | **Our Approach** |
|---------|-----------|----------|--------|-----|------------------|
| Word integration | Yes (add-in) | Yes | Yes (add-in) | Yes | Yes (add-in) |
| Clause rewriting | Yes | Yes | Yes | Yes | Yes |
| Tracked changes | Block-level | Block-level | "Native" (unclear granularity) | Block-level | **Word-level** (differentiator) |
| Risk detection | Yes | Yes | Yes | Yes | No (out of scope) |
| Clause library | Yes | Yes | Yes | Limited | No (v2+) |
| Full doc review | Yes | Yes | Yes | Yes | No (out of scope) |
| Playbook comparison | Yes | Yes | Yes | Yes | No (out of scope) |
| Pricing model | Subscription | Subscription | Subscription | Subscription | Personal tool / TBD |

**Positioning:** We do ONE thing exceptionally well - rewrite selected clauses with surgical, word-level tracked changes. Competitors do many things adequately.

## Technical Constraints

### Word API Limitations

- **WordApi 1.6+ required** for tracked changes support (TrackedChange class)
- RMS-protected documents disable tracked changes unless user has Full Control
- Memory considerations: many tracked objects slow host application
- Change tracking mode must be enabled in document

### Diff Algorithm Requirements

For word-level tracked changes to work correctly:

1. Must identify individual word additions/deletions (not paragraph blocks)
2. Must handle punctuation and whitespace correctly
3. Must preserve formatting where unchanged
4. Must produce output compatible with Word's track changes model

**Note:** Word's built-in Compare feature only shows word-level changes. Our diff must produce similar granularity but inline, not in comparison document.

## Risk Factors

| Risk | Likelihood | Impact | Mitigation |
|------|------------|--------|------------|
| LLM hallucination changes meaning | MEDIUM | HIGH | Clear UI that this is AI-suggested; require human review |
| Word API limitations block features | LOW | HIGH | Prototype tracked changes early; verify API capabilities |
| Diff algorithm produces confusing output | MEDIUM | MEDIUM | Test extensively with legal text; tuning required |
| Users expect full contract review | MEDIUM | LOW | Clear positioning; explicit "selection-based" messaging |

## Sources

### Primary (HIGH confidence)
- [Microsoft Word TrackedChange API Documentation](https://learn.microsoft.com/en-us/javascript/api/word/word.trackedchange)
- [Microsoft Word Legal Blackline Feature](https://support.microsoft.com/en-us/office/compare-document-differences-using-the-legal-blackline-option-dbfc7351-4022-43a2-a0c4-54d1898702a0)
- [Spellbook AI Contract Redlining Guide](https://www.spellbook.legal/learn/redline-contracts)

### Secondary (MEDIUM confidence)
- [LegalFly AI Contract Review Tools](https://www.legalfly.com/post/9-best-ai-contract-review-software-tools-for-2025)
- [LeahAI Contract Redlining Software Guide](https://leahai.com/news/contract-redlining-software/)
- [Lazarev UX/UI Design Principles for Legal Tech](https://www.lazarev.agency/articles/legaltech-design)
- [SpotDraft Contract Clause Library Guide](https://www.spotdraft.com/blog/contract-clause-library-in-2026)

### Tertiary (LOW confidence - market context)
- [Briefpoint Best AI for Legal Documents](https://briefpoint.ai/best-ai-for-legal-documents/)
- [Stanford HAI Legal AI Hallucination Research](https://hai.stanford.edu/news/ai-trial-legal-models-hallucinate-1-out-6-or-more-benchmarking-queries)
- [Bloomberg Law on AI Contract Drafting](https://pro.bloomberglaw.com/insights/technology/can-ai-write-legal-contracts/)

## Metadata

**Confidence breakdown:**
- Table stakes features: HIGH - consistent across all sources
- Differentiator (word-level diff): HIGH - verified gap in competitor analysis
- Anti-features: HIGH - clear patterns of scope creep in failed products
- MVP definition: MEDIUM - based on judgment, not external validation

**Research date:** 2026-01-23
**Valid until:** 2026-04-23 (3 months - fast-moving space)
