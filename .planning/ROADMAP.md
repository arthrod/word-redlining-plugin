# Roadmap: Word Redlining Plugin

## Overview

Transform word-ai-redliner into a production-ready Word add-in that rewrites legal clauses with word-level tracked changes. Start with fork and defensive infrastructure, add OpenAI integration, wire up the diff engine, then polish the UX.

## Phases

**Phase Numbering:**
- Integer phases (1, 2, 3): Planned milestone work
- Decimal phases (2.1, 2.2): Urgent insertions (marked with INSERTED)

- [x] **Phase 1: Fork & Foundation** - Working fork with defensive infrastructure
- [x] **Phase 2: OpenAI Integration** - Replace Ollama with OpenAI API
- [x] **Phase 3: Word-Level Diff & Output** - Apply changes as native tracked changes
- [x] **Phase 4: UX Refinement** - Production-ready experience
- [ ] **Phase 5: Change Explanations** - Add Word comments explaining each change

## Phase Details

### Phase 1: Fork & Foundation
**Goal**: Working fork with defensive error handling infrastructure
**Depends on**: Nothing (first phase)
**Requirements**: CORE-01, CORE-02, CORE-06
**Success Criteria** (what must be TRUE):
  1. Add-in taskpane loads in Word without errors
  2. User can select text and see selection captured in taskpane
  3. Errors are caught and displayed gracefully (not silent failures)
**Research**: Unlikely (forking existing repo, established patterns)
**Plans**: TBD

Plans:
- [x] 01-01: Fork repository and verify build
- [x] 01-02: Add error boundaries around Office.js calls

### Phase 2: OpenAI Integration
**Goal**: Replace Ollama with OpenAI API for clause rewriting
**Depends on**: Phase 1
**Requirements**: CORE-03, CORE-04
**Success Criteria** (what must be TRUE):
  1. User can enter free-text rewrite instructions
  2. System sends selection + instructions to OpenAI API
  3. System receives rewritten text from API
**Research**: Likely (OpenAI API integration)
**Research topics**: OpenAI Chat Completions API, prompt engineering for legal clause rewrites
**Plans**: TBD

Plans:
- [x] 02-01: Replace sendPromptToLLM with OpenAI integration
- [x] 02-02: Update config and remove Ollama dependencies

### Phase 3: Word-Level Diff & Output
**Goal**: Apply AI rewrites as native Word tracked changes with word-level precision
**Depends on**: Phase 2
**Requirements**: CORE-05, OUT-01, OUT-02, OUT-03
**Success Criteria** (what must be TRUE):
  1. System computes word-level diff (not block replacement)
  2. Changes appear as native Word tracked changes
  3. Changes appear inline at selection point (no copy-paste)
  4. Typical clause rewrite completes in under 3 seconds
**Research**: Unlikely (office-word-diff already integrated in fork)
**Plans**: TBD

Plans:
- [x] 03-01: Wire diff engine to OpenAI output
- [x] 03-02: Validate tracked changes insertion

### Phase 4: UX Refinement
**Goal**: Production-ready user experience
**Depends on**: Phase 3
**Requirements**: UX-01, UX-02, UX-03
**Success Criteria** (what must be TRUE):
  1. Taskpane has minimal, focused UI (no clutter)
  2. User can select tone presets (e.g., "More favorable", "Soften language", "Market standard")
  3. System remembers recent instructions for reuse
**Research**: Unlikely (standard UX patterns)
**Plans**: TBD

Plans:
- [x] 04-01: Simplify taskpane UI
- [x] 04-02: Add tone presets and instruction history

### Phase 5: Change Explanations
**Goal**: Add Word comments explaining each change for transparency
**Depends on**: Phase 4
**Requirements**: ENH-01
**Success Criteria** (what must be TRUE):
  1. User can toggle "Explain changes" option
  2. When enabled, Word comments are added explaining rationale for each change
  3. Comments are linked to the specific changed text
**Research**: Likely (Word comment API, prompt engineering for explanations)
**Plans**: TBD

Plans:
- [ ] 05-01: Research Word comment API
- [ ] 05-02: Implement explanation toggle and comment insertion

## Progress

**Execution Order:**
Phases execute in numeric order: 1 → 2 → 3 → 4

| Phase | Plans Complete | Status | Completed |
|-------|----------------|--------|-----------|
| 1. Fork & Foundation | 2/2 | Complete | 2026-01-23 |
| 2. OpenAI Integration | 2/2 | Complete | 2026-01-23 |
| 3. Word-Level Diff & Output | 2/2 | Complete | 2026-01-23 |
| 4. UX Refinement | 2/2 | Complete | 2026-01-23 |
| 5. Change Explanations | 0/2 | Not started | - |

---
*Roadmap created: 2026-01-23*
