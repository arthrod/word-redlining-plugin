# Pitfalls Research

**Domain:** Word Add-in Development + AI Document Editing
**Researched:** 2026-01-23
**Confidence:** HIGH (verified with official Microsoft documentation and GitHub issues)

## Critical Pitfalls

### Pitfall 1: Tracked Changes API Breaks on "Move" Operations

**What goes wrong:**
The entire `getTrackedChanges()` API fails when a document contains "move" tracked changes (text dragged to a new location). Word creates special "moved from" and "moved to" pairs that the Office.js API doesn't recognize, causing the API call to fail completely.

**Why it happens:**
Word's native tracked changes support move operations as a special type, but Office.js `TrackedChangeType` enum doesn't include this type. When the API encounters an unrecognized type, it throws an error instead of gracefully handling it.

**How to avoid:**
- Wrap all `getTrackedChanges()` calls in try-catch
- Implement fallback logic when tracked changes API fails
- Consider using the office-word-diff library's word-level diff approach instead of relying on native tracked changes detection
- Document this limitation to users: "move" operations may cause issues

**Warning signs:**
- Sporadic `context.sync()` failures when processing tracked changes
- API works in testing but fails on "real" user documents
- Users report add-in crashes after drag-and-drop text operations

**Phase to address:** Phase 1 (Core Infrastructure) - Build defensive error handling from the start

**Source:** [GitHub Issue #5535](https://github.com/OfficeDev/office-js/issues/5535)

---

### Pitfall 2: Word Online Has Different API Behavior Than Desktop

**What goes wrong:**
- `Range.search()` returns `Range` on web (single match) vs `RangeCollection` on desktop (always)
- `insertOoxml()` fails with "ooxmlIsMalformed" errors that don't occur on desktop
- Inline content controls cannot be manipulated in Word Online
- Tracked changes on bullet lists cause RichApi errors in Word Online only
- Some features require Microsoft 365 subscription vs one-time purchase license

**Why it happens:**
Word Online runs in a browser with different runtime constraints. The Office.js API abstracts some differences but not all. Browser-based Word has more limited OOXML parsing capabilities.

**How to avoid:**
- Use `Office.context.requirements.isSetSupported('WordApi', 'X.X')` at runtime
- Test on ALL platforms during development (desktop, web, Mac)
- Have platform-specific code paths with graceful degradation
- Prefer Word JavaScript API over OOXML when possible for cross-platform compatibility

**Warning signs:**
- Add-in works perfectly in local desktop testing
- Bug reports come exclusively from web users
- "GeneralException" errors with no clear cause

**Phase to address:** Phase 1 (Core Infrastructure) - Platform detection and fallbacks must be foundational

**Source:** [GitHub Issue #5510](https://github.com/OfficeDev/office-js/issues/5510), [GitHub Issue #5901](https://github.com/officedev/office-js/issues/5901)

---

### Pitfall 3: context.sync() in Loops Destroys Performance

**What goes wrong:**
Each `context.sync()` creates a round-trip to the Office application. Inside a loop, this means N round-trips instead of 1, causing exponential performance degradation. Documents with hundreds of content controls become unusably slow.

**Why it happens:**
Developers coming from traditional sync APIs expect to read/write values immediately. Office.js uses a proxy object pattern requiring explicit batch synchronization.

**How to avoid:**
- Use the "split loop pattern": First loop queues loads, single sync, second loop processes
- Batch all operations before a single `context.sync()`
- Never place `context.sync()` inside `for`, `forEach`, or `while` loops
- Profile add-in performance with large documents (50+ pages, 100+ content controls)

**Warning signs:**
- Add-in feels snappy on small test documents
- Users with real documents report 30+ second operations
- Progressively slower performance as document size increases

**Phase to address:** Phase 1 (Core Infrastructure) - Establish correct async patterns from day one

**Source:** [Microsoft Learn - Avoid context.sync in loops](https://learn.microsoft.com/en-us/office/dev/add-ins/concepts/correlated-objects-pattern)

---

### Pitfall 4: Read-Only Property Writes Fail Silently

**What goes wrong:**
Attempting to set a read-only property (like `Chart.id` or certain Range properties) does nothing - no error is thrown, no warning appears. The write simply doesn't happen.

**Why it happens:**
TypeScript definitions mark properties as read-only, but JavaScript runtime doesn't enforce this. The Office.js API silently ignores invalid writes.

**How to avoid:**
- Use TypeScript strictly to catch at compile time
- Review API documentation for each property before writing
- Add unit tests that verify expected state changes actually occurred
- Check values after `context.sync()` to confirm writes took effect

**Warning signs:**
- Feature "doesn't work" but no errors appear
- Values reset after page refresh
- Works in some contexts but not others

**Phase to address:** Phase 1 - TypeScript configuration and API patterns

**Source:** [Microsoft Learn - Word Add-ins Troubleshooting](https://learn.microsoft.com/en-us/office/dev/add-ins/word/word-add-ins-troubleshooting)

---

### Pitfall 5: office-word-diff Falls Back to Block Replace on Complex Content

**What goes wrong:**
The office-word-diff library uses a cascading fallback strategy: Token Map -> Sentence Diff -> Block Replace. When documents contain complex formatting (nested tables, SmartArt), the token-level mapping fails, falling back to sentence or block-level replacement. This loses the granular "word by word" tracked changes that legal users expect.

**Why it happens:**
The library is experimental and "has not been thoroughly tested in production environments." Complex formatting disrupts word boundary tokenization. The library also has no validation that original text matches current document content before applying diffs.

**How to avoid:**
- Test with representative legal documents (tables, formatting, headers)
- Implement preview functionality so users see changes before applying
- Add validation step: compare expected original text with actual document text
- Have manual review workflow for complex formatting scenarios
- Consider hybrid approach: use library for simple text, native Word for complex

**Warning signs:**
- AI suggestions show granular changes but applied result is full paragraph replacement
- Formatting loss after applying changes
- Misaligned changes when document structure is complex

**Phase to address:** Phase 2 (Diff/Apply Logic) - Must validate library limitations with real legal documents

**Source:** [office-word-diff GitHub](https://github.com/yuch85/office-word-diff)

---

### Pitfall 6: AI Responses Break Document Structure

**What goes wrong:**
LLM rewrites may:
- Change paragraph structure (adding/removing line breaks)
- Alter formatting markers interpreted as plain text
- Produce output that doesn't map cleanly to original text ranges
- Hallucinate content that doesn't match the original clause semantics
- Return inconsistent formatting (different quote styles, numbering patterns)

**Why it happens:**
LLMs treat text as tokens, not document structure. They don't "see" Word formatting. Context about document structure is lost in the text extraction step.

**How to avoid:**
- Preserve and restore formatting separately from text content
- Use structured prompts that emphasize preserving paragraph structure
- Validate AI output before applying: same paragraph count, similar length
- Implement semantic validation: does rewritten clause preserve legal meaning?
- Add "preview changes" step for user approval before applying

**Warning signs:**
- Paragraph breaks appearing/disappearing after AI edit
- Numbered lists becoming unnumbered or vice versa
- Legal definitions being inadvertently modified
- Cross-references breaking

**Phase to address:** Phase 3 (AI Integration) - Build validation layer around LLM responses

---

### Pitfall 7: OpenAI Rate Limits and Cost Surprises

**What goes wrong:**
- 429 errors during peak usage or batch operations
- Unexpectedly high API costs from verbose prompts or unnecessary calls
- Different rate limit behaviors per model tier
- Streaming responses hitting TPM limits mid-response

**Why it happens:**
Rate limits apply at both RPM (requests per minute) and TPM (tokens per minute). Burst requests, shared API keys across users, and large context windows accelerate limit hits. 84% of developers use AI tools but 46% don't trust outputs, leading to retry loops that compound costs.

**How to avoid:**
- Implement exponential backoff with jitter for 429 errors
- Cache AI responses for identical inputs
- Batch similar requests where possible
- Monitor usage via OpenAI dashboard and response headers
- Set cost alerts and per-user quotas
- Stream responses incrementally to manage TPM
- Use smaller models for simpler tasks (gpt-4o-mini for basic rewrites)

**Warning signs:**
- Intermittent "Too Many Requests" errors
- Monthly OpenAI bills exceeding projections
- Users experiencing delays during peak hours

**Phase to address:** Phase 3 (AI Integration) - Implement rate limiting and caching from start

**Source:** [OpenAI Rate Limits Guide](https://platform.openai.com/docs/guides/rate-limits)

---

### Pitfall 8: Headers and Footers Mixed with Body Content

**What goes wrong:**
Using `Body.insertFileFromBase64()` excludes headers/footers from the source. Calling `insertHtml()` to set content controls in footers while cursor is in header causes footer and header to unexpectedly mix.

**Why it happens:**
Office.js has specific scoping behaviors for different document sections. Headers and footers are treated as separate document parts with their own content control collections.

**How to avoid:**
- Use `Document.insertFileFromBase64()` instead of `Body.insertFileFromBase64()` when headers/footers needed
- Clear content controls in target section before setting new content
- Never manipulate footer while cursor is in header (or vice versa)
- Explicitly manage document sections: body, headers, footers separately

**Warning signs:**
- Headers appearing in footers or body
- Content controls disappearing during updates
- Formatting mysteriously changing in document sections

**Phase to address:** Phase 2 - Document section handling patterns

**Source:** [Microsoft Learn - Word Add-ins Troubleshooting](https://learn.microsoft.com/en-us/office/dev/add-ins/word/word-add-ins-troubleshooting)

---

### Pitfall 9: Mac-Specific Tracked Changes Bug Returns Empty Text

**What goes wrong:**
On Mac Word desktop, `Word.TrackedChange.text` property returns empty string for deleted text (`TrackedChangeType.Deleted`) but works correctly for added text.

**Why it happens:**
Platform-specific implementation bug in Office for Mac.

**How to avoid:**
- Test on Mac, not just Windows
- Implement workaround: track deletions via Range comparison before/after
- Use office-word-diff approach which computes diffs independently
- Detect platform and warn users of known limitations

**Warning signs:**
- Deletion detection fails on Mac but works on Windows
- Users report "missing" tracked changes

**Phase to address:** Phase 2 - Cross-platform testing requirement

**Source:** [GitHub Issue #5188](https://github.com/OfficeDev/office-js/issues/5188)

---

### Pitfall 10: Manifest resid Limits and Mismatches

**What goes wrong:**
- resid attributes longer than 32 characters cause silent failures
- resid referenced but not defined in Resources section
- Spelling mismatches between resid usage and definition
- SSO WebApplicationInfo resource domain doesn't match add-in domain

**Why it happens:**
Manifest validation catches some errors but not all. Character limits are undocumented in obvious places. The manifest spec is complex with many cross-referencing requirements.

**How to avoid:**
- Run `npx office-addin-manifest validate` before every deployment
- Keep resid values short and consistent (< 32 chars)
- Use constants/variables in build process for resource definitions
- Test SSO configuration on fresh machines/accounts

**Warning signs:**
- "Your add-in manifest is not valid" error
- Add-in appears to load but commands don't work
- SSO silently fails

**Phase to address:** Phase 1 - Manifest setup and validation in build process

**Source:** [Microsoft Learn - Validate Manifest](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/troubleshoot-manifest)

---

### Pitfall 11: Track Revisions Mode Not Accessible via API

**What goes wrong:**
Cannot programmatically check or change the Track Revisions setting. When Track Revisions is on and you insert/replace content, everything is marked as a new revision - even when you're just updating OOXML or adding comments.

**Why it happens:**
`TrackRevision` property is intentionally not exposed in Office.js API (requested since 2017, still not implemented).

**How to avoid:**
- Design UX assuming Track Revisions may or may not be on
- Guide users to enable/disable Track Revisions manually when needed
- Use content controls as an alternative to track which sections were modified
- Accept that granular tracked changes require user's Track Revisions to be off during programmatic edits

**Warning signs:**
- All programmatic edits appear as tracked insertions
- Users confused by unexpected revision marks
- Document history becomes polluted with add-in operations

**Phase to address:** Phase 2 - Document in UX that Track Revisions has limitations

**Source:** [GitHub Issue #329](https://github.com/OfficeDev/office-js/issues/329)

---

### Pitfall 12: Large Document Performance Degradation

**What goes wrong:**
Documents with 100+ content controls or 50+ pages experience:
- Slow `context.sync()` operations
- `getTrackedChanges()` scrolling the viewport back and forth
- Memory issues with large OOXML payloads
- API calls timing out

**Why it happens:**
Office.js wasn't optimized for bulk operations. Each content control requires individual proxy objects. Large documents create proportionally larger payloads.

**How to avoid:**
- Process documents in chunks (section by section, page by page)
- Limit scope of operations (operate on selection, not entire document)
- Implement progress indicators for long operations
- Set reasonable timeouts and allow cancellation
- Profile with real legal documents (contracts can be 100+ pages)

**Warning signs:**
- Add-in works great on test documents
- "It hangs" on real user documents
- Memory consumption spikes during operations

**Phase to address:** Phase 2 - Performance testing with realistic document sizes

**Source:** [GitHub Issue #2311](https://github.com/OfficeDev/office-js/issues/2311)

---

## Technical Debt Patterns

| Shortcut | Immediate Benefit | Long-term Cost | When Acceptable |
|----------|-------------------|----------------|-----------------|
| Single context.sync() patterns | Faster initial development | Performance nightmare at scale | Prototype only |
| Hardcoded platform assumptions | Simpler code | Breaks on Web/Mac | Never |
| No TypeScript strict mode | Faster coding | Silent write failures | Never |
| Skipping manifest validation | Faster iteration | Deployment failures | Development only |
| No error boundaries around API calls | Cleaner code | Crashes on edge cases | Never |
| Assuming AI output is valid | Faster integration | Document corruption | Never |
| Testing only on desktop Word | Convenient setup | Web/Mac bugs in production | Development only |

---

## Integration Gotchas

| Integration | Common Mistake | Correct Approach |
|-------------|----------------|------------------|
| Office.js + React | Using Office API outside callback pattern | All Office calls inside `Word.run()` |
| office-word-diff | Applying diffs without validating original text matches | Compare expected vs actual text first |
| OpenAI API | Synchronous blocking calls | Async with loading states and cancellation |
| Content Controls | Creating hundreds without pagination | Limit visible controls, virtualize if needed |
| OOXML insertion | Using OOXML for everything | Prefer Word API, OOXML only for unsupported features |
| Tracked Changes | Assuming API works for all change types | Handle "move" changes gracefully |
| Manifest Resources | Dynamic resids in code | Static resids < 32 chars |

---

## Office.js Specific Issues

### API Version Fragmentation
- Different Word versions support different API requirement sets
- Word 2016 has WordApi 1.1, Word 2019 has 1.3, Microsoft 365 has latest
- Always check `Office.context.requirements.isSetSupported()` before using newer APIs

### Undo Stack Pollution
- `Range.expandTo()` edits the undo stack unexpectedly
- Programmatic edits appear in user's undo history
- Users cannot cleanly undo their own changes after add-in operations

### Selection Limitations
- Noncontiguous selections only return last contiguous range
- Table column selections return only final cell
- Cannot reliably get character offsets within ranges (wildcard search is extremely slow)

### Caching Issues
- Old manifest/code can persist after updates
- Must clear Office cache manually during development
- Users may need to clear cache for updates to take effect

### Platform Feature Gaps
- Fields are read-only in Word Online
- Admin-managed add-ins have Mac connectivity issues
- M1 Macs require Rosetta for some add-in scenarios

---

## AI/LLM Integration Mistakes

### Prompt Engineering Failures
| Mistake | Consequence | Fix |
|---------|-------------|-----|
| Vague instructions | Unpredictable output structure | Specific format requirements in system prompt |
| No length constraints | AI rewrites entire document | "Rewrite only the marked clause" |
| Missing context | AI misunderstands legal terms | Include document type and jurisdiction context |
| No output validation | Corrupt document structure | Parse and validate before applying |

### Hallucination in Legal Context
- AI may invent legal terms or precedents
- Cross-references to non-existent clauses
- Subtle meaning changes that alter legal liability
- **Critical:** Legal AI output requires human review - never auto-apply

### Cost/Performance Traps
- Sending entire document for single clause edit
- No caching of repeated prompts
- Using GPT-4 for tasks GPT-4o-mini handles
- Retry loops without backoff

### Context Window Mismanagement
- Truncating legal context mid-clause
- Not preserving surrounding clause context
- Losing defined terms from earlier in document

---

## "Looks Done But Isn't" Checklist

- [ ] **Range operations:** Often missing noncontiguous selection handling - verify with table column selections
- [ ] **Cross-platform:** Often tested only on Windows desktop - verify on Word Online and Mac
- [ ] **Large documents:** Often tested with 1-2 page samples - verify with 50+ page contracts
- [ ] **Track changes:** Often works without move operations - verify with drag-and-drop text
- [ ] **AI responses:** Often valid for simple text - verify with formatted lists and tables
- [ ] **Error handling:** Often catches expected errors - verify with network failures and API timeouts
- [ ] **Manifest:** Often validates locally - verify with production deployment validation
- [ ] **Content controls:** Often works with 10 controls - verify with 100+ controls
- [ ] **OOXML:** Often works on desktop - verify same OOXML works on Word Online
- [ ] **Undo:** Often ignored in testing - verify user can undo after add-in operations

---

## Pitfall-to-Phase Mapping

| Pitfall | Prevention Phase | Verification |
|---------|-----------------|--------------|
| Tracked Changes "move" crash | Phase 1 | Error boundary tests with move operations |
| Platform behavior differences | Phase 1 | Automated tests on desktop + web |
| context.sync() performance | Phase 1 | Performance benchmarks with large docs |
| Read-only silent failures | Phase 1 | TypeScript strict mode in CI |
| office-word-diff fallbacks | Phase 2 | Integration tests with formatted content |
| Headers/footers mixing | Phase 2 | Section-specific test cases |
| Mac tracked changes bug | Phase 2 | Mac CI/CD testing |
| Large document degradation | Phase 2 | Load testing with 100+ page documents |
| AI structure breaking | Phase 3 | AI response validation layer |
| Rate limiting | Phase 3 | Rate limit simulation tests |
| Track Revisions inaccessible | Phase 2 | UX guidance documentation |
| Manifest issues | Phase 1 | Manifest validation in build pipeline |

---

## Sources

### Primary (HIGH confidence)
- [Microsoft Learn - Word Add-ins Troubleshooting](https://learn.microsoft.com/en-us/office/dev/add-ins/word/word-add-ins-troubleshooting)
- [Microsoft Learn - Avoid context.sync in loops](https://learn.microsoft.com/en-us/office/dev/add-ins/concepts/correlated-objects-pattern)
- [Microsoft Learn - Validate Manifest](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/troubleshoot-manifest)
- [Microsoft Learn - Word JavaScript API](https://learn.microsoft.com/en-us/office/dev/add-ins/reference/overview/word-add-ins-reference-overview)
- [OpenAI Rate Limits Documentation](https://platform.openai.com/docs/guides/rate-limits)

### Secondary (MEDIUM confidence - GitHub Issues)
- [Tracked Changes Move Operations - Issue #5535](https://github.com/OfficeDev/office-js/issues/5535)
- [Word Online Tracked Changes Bullets - Issue #5901](https://github.com/officedev/office-js/issues/5901)
- [Range.search Inconsistency - Issue #5510](https://github.com/OfficeDev/office-js/issues/5510)
- [Mac Tracked Changes Empty Text - Issue #5188](https://github.com/OfficeDev/office-js/issues/5188)
- [TrackRevision API Request - Issue #329](https://github.com/OfficeDev/office-js/issues/329)
- [Context.sync Performance - Issue #2311](https://github.com/OfficeDev/office-js/issues/2311)

### Tertiary (LOW confidence - needs validation)
- [office-word-diff Library](https://github.com/yuch85/office-word-diff) - Experimental, self-documented limitations
- [Code Creators - Office Add-in Limitations](https://www.codecreators.ca/developing-office-365-add-ins-benefits-challenges-and-limitations/) - Third-party analysis
