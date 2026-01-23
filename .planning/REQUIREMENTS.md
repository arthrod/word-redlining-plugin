# Requirements: Word Redlining Plugin

**Defined:** 2026-01-23
**Core Value:** Word-level tracked changes that feel native to legal review workflows — not clunky block replacements that break the revision experience.

## v1 Requirements

Requirements for initial release. Each maps to roadmap phases.

### Core Functionality

- [x] **CORE-01**: User can load add-in taskpane in Microsoft Word
- [x] **CORE-02**: User can select text in document for rewriting
- [x] **CORE-03**: User can enter free-text rewrite instructions
- [x] **CORE-04**: System sends selection + instructions to OpenAI API (GPT-4/GPT-4o)
- [x] **CORE-05**: System computes word-level diff (not block replacement)
- [x] **CORE-06**: System handles API failures and empty selections gracefully

### Output

- [x] **OUT-01**: System applies changes as native Word tracked changes
- [x] **OUT-02**: Changes appear inline at selection point (no copy-paste workflow)
- [x] **OUT-03**: Typical clause rewrite completes in under 3 seconds

### UX

- [x] **UX-01**: Taskpane has minimal, focused UI
- [x] **UX-02**: User can select tone presets (e.g., "More favorable", "Soften language")
- [x] **UX-03**: System remembers recent instructions for reuse

## v2 Requirements

Deferred to future release. Tracked but not in current roadmap.

### Enhancements

- **ENH-01**: User can toggle explanation of changes (rationale as Word comments)
- **ENH-02**: System shows streaming response (progressive text reveal)

## Out of Scope

Explicitly excluded. Documented to prevent scope creep.

| Feature | Reason |
|---------|--------|
| Clause library / playbook | Massive scope creep; requires database, versioning, governance |
| Full document review | Different product; requires risk scoring, multi-pass analysis |
| Risk scoring / flagging | High liability; requires legal domain training |
| Auto-accept suggestions | Removes human oversight; violates legal professional responsibility |
| Chat interface | Scope creep; different use case |
| Template generation | Massive liability; hallucination risk |

## Traceability

Which phases cover which requirements. Updated by create-roadmap.

| Requirement | Phase | Status |
|-------------|-------|--------|
| CORE-01 | Phase 1 | Complete |
| CORE-02 | Phase 1 | Complete |
| CORE-03 | Phase 2 | Complete |
| CORE-04 | Phase 2 | Complete |
| CORE-05 | Phase 3 | Complete |
| CORE-06 | Phase 1 | Complete |
| OUT-01 | Phase 3 | Complete |
| OUT-02 | Phase 3 | Complete |
| OUT-03 | Phase 3 | Complete |
| UX-01 | Phase 4 | Complete |
| UX-02 | Phase 4 | Complete |
| UX-03 | Phase 4 | Complete |

**Coverage:**
- v1 requirements: 12 total
- Mapped to phases: 12
- Unmapped: 0 ✓

---
*Requirements defined: 2026-01-23*
*Last updated: 2026-01-23 after initial definition*
