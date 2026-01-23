# Research Summary: Word Redlining Plugin

**Domain:** Microsoft Word Add-in with AI-powered legal clause rewriting
**Researched:** 2026-01-23
**Overall Confidence:** HIGH

## Executive Summary

Building this Word add-in is highly feasible by forking word-ai-redliner. The core technical work is minimal: replace one function (`sendPromptToLLM()`) to swap Ollama for OpenAI. The hard work (word-level tracked changes via office-word-diff) is already done.

**Key insight:** Word-level tracked changes is an underserved differentiator. Competitors (Spellbook, LegalFly, Ivo) produce block-level replacements. Lawyers need surgical precision to build trust in AI suggestions.

**Critical risk:** Office.js has significant platform differences (Web vs Desktop vs Mac) and the Tracked Changes API breaks on "move" operations. Defensive error handling must be foundational.

## Key Findings by Dimension

### Stack
- **Keep existing stack:** React 18.3.1, TypeScript 5.9, Office.js (CDN), Webpack
- **OpenAI integration:** Direct fetch from browser (no proxy needed - CORS headers present)
- **office-word-diff:** Essential library for word-level tracked changes (AGPL-3.0, usage is fine)
- **Avoid:** @microsoft/office-js npm package (deprecated), client-side API keys

### Features
- **Table stakes:** Word integration, tracked changes output, free-text instructions, selection-based operation
- **Differentiator:** Word-level diff (not block replacement) - this is what competitors lack
- **Anti-features:** Clause library, full document review, risk scoring, auto-accept (scope creep traps)
- **MVP:** 7 features total - add-in shell, selection capture, instruction input, LLM call, word-level diff, tracked changes insertion, error handling

### Architecture
- **Single file to modify:** `src/taskpane/taskpane.js` - replace `sendPromptToLLM()` function
- **Data flow:** Selection → Build prompt → OpenAI API → office-word-diff → Track Changes
- **Build order:** 1) LLM function, 2) Config/UI, 3) Remove Ollama proxy, 4) Cleanup

### Pitfalls
1. **Tracked Changes API breaks on "move" operations** - wrap in try-catch
2. **Word Online behaves differently** - test on all platforms
3. **context.sync() in loops destroys performance** - batch operations
4. **office-word-diff falls back to block replace** - test with formatted legal docs
5. **AI responses can break document structure** - validate before applying

## Implications for Roadmap

Based on research, suggested phase structure:

### Phase 1: Fork & Foundation
**Goal:** Working fork with defensive infrastructure

- Fork word-ai-redliner repository
- Set up TypeScript strict mode
- Add error boundaries around all Office.js calls
- Manifest validation in build pipeline
- **Avoids:** Silent failures (Pitfall 4), Manifest issues (Pitfall 10)
- **Uses:** Existing Webpack/React stack

### Phase 2: OpenAI Integration
**Goal:** Replace Ollama with OpenAI API

- Replace `sendPromptToLLM()` function
- Update config (API key required, model selection)
- Remove Ollama proxy from webpack
- Update UI (remove Ollama URL field)
- **Avoids:** Rate limiting (Pitfall 7) - add retry logic
- **Uses:** OpenAI Chat Completions API

### Phase 3: Validation & Polish
**Goal:** Ensure quality output

- Validate AI responses before applying (structure preservation)
- Test office-word-diff with formatted legal content
- Cross-platform testing (Desktop, Web, Mac)
- Large document performance testing
- **Avoids:** AI structure breaking (Pitfall 6), Fallback to block replace (Pitfall 5)

### Phase 4: UX Refinement
**Goal:** Production-ready experience

- Loading states and progress indicators
- Error messages and recovery
- Settings persistence
- Instruction history (v1.x consideration)
- **Addresses:** User trust through clear feedback

### Phase ordering rationale:
1. **Foundation first** - Defensive error handling prevents cascading failures
2. **Core functionality second** - OpenAI integration is the minimal change
3. **Validation third** - Quality layer after basic functionality works
4. **Polish last** - UX improvements when core is solid

### Research flags for phases:
- **Phase 1:** Standard patterns, unlikely to need research
- **Phase 2:** May need deeper research on streaming vs. batch response UX
- **Phase 3:** Needs empirical testing with real legal documents
- **Phase 4:** Standard UX patterns

## Critical Decisions Validated

| Decision | Research Finding | Recommendation |
|----------|------------------|----------------|
| Fork word-ai-redliner | Architecture analysis confirms minimal changes needed | Proceed |
| OpenAI API (direct, no proxy) | CORS headers present, proxy not required | Proceed |
| Keep office-word-diff | Purpose-built, handles edge cases, would take months to replicate | Keep |
| Word-level diff as differentiator | Competitor analysis confirms gap in market | Lean into this |
| Manual selection first | Auto-detect adds complexity, not core value | Correct priority |

## Open Questions

1. **Streaming vs. batch:** Show text streaming or wait for complete response before diffing? (Recommendation: batch for cleaner tracked changes)
2. **Max selection size:** Token limits may require chunking for very long clauses
3. **Mac testing:** Need access to Mac Word for cross-platform validation

## Risk Assessment

| Risk | Likelihood | Impact | Mitigation |
|------|------------|--------|------------|
| Office.js platform differences | HIGH | MEDIUM | Test on all platforms early |
| office-word-diff fallback to block | MEDIUM | HIGH | Test with real legal docs before shipping |
| AI hallucination changes meaning | MEDIUM | HIGH | Clear "AI suggestion" UI, require human review |
| Tracked Changes API failure | LOW | HIGH | Error boundaries, graceful degradation |

## Files Created

| File | Content |
|------|---------|
| STACK.md | Tech stack with versions, OpenAI proxy pattern, code examples |
| FEATURES.md | Feature landscape, MVP definition, competitor analysis |
| ARCHITECTURE.md | word-ai-redliner structure, data flow, modification guide |
| PITFALLS.md | 12 critical pitfalls with prevention strategies |

---
*Research completed: 2026-01-23*
*Valid for: 60 days (stable domain)*
