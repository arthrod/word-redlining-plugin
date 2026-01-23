# Architecture Research: word-ai-redliner Fork

**Domain:** Microsoft Word Add-in with AI clause rewriting
**Researched:** 2026-01-23
**Confidence:** HIGH (based on direct source code analysis)

## System Overview

```
+------------------------------------------------------------------+
|                      Microsoft Word                               |
|  +------------------------------------------------------------+  |
|  |                    Office.js Runtime                        |  |
|  |  +------------------------------------------------------+  |  |
|  |  |              Taskpane (taskpane.js)                   |  |  |
|  |  |                                                        |  |  |
|  |  |  1. User selects text in Word document                 |  |  |
|  |  |  2. User chooses prompt template                       |  |  |
|  |  |  3. Clicks "Review Selection"                          |  |  |
|  |  |                                                        |  |  |
|  |  +----------------------+-------------------------------+  |  |
|  +--------------------------|-------------------------------+  |
|                             |                                    |
+------------------------------------------------------------------+
                              |
                              v
+------------------------------------------------------------------+
|                    Webpack Dev Server                             |
|  +------------------------------------------------------------+  |
|  |  CURRENT: /ollama proxy --> Ollama (localhost:11434)       |  |
|  |           POST /api/generate { model, prompt, stream }      |  |
|  |                                                             |  |
|  |  REPLACE WITH: Direct OpenAI API call from browser          |  |
|  |           POST https://api.openai.com/v1/chat/completions   |  |
|  |           { model, messages: [{role, content}] }            |  |
|  +------------------------------------------------------------+  |
+------------------------------------------------------------------+
                              |
                              v
+------------------------------------------------------------------+
|                        LLM Response                               |
|                 (rewritten clause text)                           |
+------------------------------------------------------------------+
                              |
                              v
+------------------------------------------------------------------+
|                   office-word-diff Library                        |
|  +------------------------------------------------------------+  |
|  |  applyTokenMapStrategy() --> applySentenceDiffStrategy()    |  |
|  |            --> applyBlockReplaceStrategy()                  |  |
|  |                                                             |  |
|  |  Uses diff-match-patch with word-mode tokenization          |  |
|  |  Applies changes via Word.Range API with Track Changes      |  |
|  +------------------------------------------------------------+  |
+------------------------------------------------------------------+
                              |
                              v
+------------------------------------------------------------------+
|                      Word Document                                |
|              (Tracked changes shown in review pane)               |
+------------------------------------------------------------------+
```

## word-ai-redliner Structure

The upstream repository has a minimal, focused architecture:

```
word-ai-redliner/
|-- manifest.xml              # Office add-in manifest (generated)
|-- manifest.template.xml     # Manifest template with env vars
|-- prompts.json              # Default prompt templates
|-- webpack.config.cjs        # Dev server, proxy, API routes
|-- package.json              # Dependencies (office-word-diff, diff-match-patch)
|
|-- src/
|   |-- taskpane/
|   |   |-- taskpane.js       # MAIN ENTRY: UI logic, LLM calls, diff orchestration
|   |   |-- taskpane.html     # UI markup
|   |   +-- taskpane.css      # Styling
|   |
|   |-- commands/
|   |   |-- commands.js       # Office command entry points (ribbon buttons)
|   |   +-- commands.html
|   |
|   |-- lib/
|   |   +-- structure-model.js  # Paragraph block model (minimal, for future use)
|   |
|   +-- scripts/
|       +-- verify-word-api.js  # Word API verification utility
|
+-- scripts/
    +-- generate-manifest.js  # Manifest generation from template
```

### Key Files Analysis

**`src/taskpane/taskpane.js` (515 lines)**
- Entry point for all UI interaction
- Manages configuration (Ollama URL, API key, model, settings)
- Handles prompt management (load, save, delete)
- Contains `sendPromptToLLM()` - THE FUNCTION TO MODIFY
- Contains `handleReviewSelection()` - orchestrates the full flow
- Imports `applyTokenMapStrategy` and `applySentenceDiffStrategy` from office-word-diff

**`webpack.config.cjs` (743 lines)**
- Sets up Ollama proxy at `/ollama` path
- Proxy forwards to `OLLAMA_PROXY_TARGET` (default: http://localhost:11434)
- Strips Origin/Referer headers for CORS compatibility
- Contains various dev/test API routes (logs, prompts, e2e tests)

**`office-word-diff` (external library)**
- `OfficeWordDiff` class with cascading diff strategies
- `applyTokenMapStrategy()` - word-level precision with track changes
- `applySentenceDiffStrategy()` - sentence-level fallback
- `applyBlockReplaceStrategy()` - full replacement fallback
- Uses Google's diff-match-patch extended with word-mode tokenization

## Component Responsibilities

| Component | Responsibility | Key Functions |
|-----------|----------------|---------------|
| `taskpane.js` | UI orchestration, LLM communication, settings | `handleReviewSelection()`, `sendPromptToLLM()`, `loadSettings()`, `saveSettings()` |
| `taskpane.html` | UI structure (prompt textarea, settings panel, logs) | N/A |
| `office-word-diff` | Diff computation and Word document manipulation | `applyTokenMapStrategy()`, `applySentenceDiffStrategy()`, `computeDiff()` |
| `diff-match-patch` | Core diff algorithm | `diff_main()`, `diff_wordMode()` |
| `webpack.config.cjs` | Dev server, Ollama proxy, API routes | Proxy configuration, middleware |
| `manifest.xml` | Add-in registration with Word | N/A |

## Data Flow

### Text Selection to Tracked Changes (Current Implementation)

```
1. USER ACTION
   |-- User selects text in Word document
   |-- User selects prompt template from dropdown
   |-- User clicks "Review Selection" button

2. GET SELECTION (taskpane.js:handleReviewSelection)
   |-- Word.run(async (context) => {
   |--   const selection = context.document.getSelection();
   |--   selection.load("text");
   |--   await context.sync();
   |--   selectionText = selection.text;
   |-- });

3. BUILD PROMPT (taskpane.js:sendPromptToLLM)
   |-- fullPrompt = promptTemplate.replace(/{selection}/g, selectionText)
   |-- Example: "Rewrite the following... {selection}" becomes
   |--          "Rewrite the following... [actual contract clause]"

4. CALL LLM (taskpane.js:sendPromptToLLM) <-- MODIFY THIS
   |-- CURRENT: POST to /ollama/api/generate
   |-- Request: { model, prompt: fullPrompt, stream: false }
   |-- Response: { response: "rewritten text..." }
   |
   |-- REPLACE WITH: POST to https://api.openai.com/v1/chat/completions
   |-- Request: { model, messages: [{role: "user", content: fullPrompt}] }
   |-- Response: { choices: [{message: {content: "rewritten text..."}}] }

5. APPLY DIFF (taskpane.js:handleReviewSelection)
   |-- Word.run(async (context) => {
   |--   // Enable track changes
   |--   context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
   |--
   |--   if (config.lineDiffEnabled) {
   |--     await applySentenceDiffStrategy(context, selection, original, response, log);
   |--   } else {
   |--     await applyTokenMapStrategy(context, selection, original, response, log);
   |--   }
   |-- });

6. DIFF STRATEGY CASCADE (office-word-diff)
   |-- applyTokenMapStrategy()
   |     |-- Compute word-mode diff using diff-match-patch
   |     |-- Build token map: word -> Word.Range
   |     |-- Pass 1: Identify deletions
   |     |-- Pass 2: Identify insertions
   |     |-- Execute: Delete in reverse order, then insert
   |     |-- On failure: Fall back to applySentenceDiffStrategy()
   |
   |-- applySentenceDiffStrategy()
   |     |-- Tokenize by sentence boundaries (". " or ".  ")
   |     |-- Map sentences to Word.Range objects
   |     |-- Apply deletions and insertions at sentence level
   |     |-- On failure: Fall back to applyBlockReplaceStrategy()
   |
   +-- applyBlockReplaceStrategy()
         |-- Delete entire range
         |-- Insert new text
         |-- Last resort, loses formatting precision

7. RESULT
   |-- Word document shows tracked changes
   |-- Deletions: strikethrough red
   |-- Insertions: underlined
   |-- User can Accept/Reject individual changes
```

## OpenAI Integration Architecture

### Current Ollama API Format

```javascript
// Request
POST /ollama/api/generate
{
    "model": "gpt-oss:20b",
    "prompt": "Rewrite the following...\n\n[contract clause]",
    "stream": false
}

// Response
{
    "response": "The rewritten clause text..."
}
```

### Required OpenAI API Format

```javascript
// Request
POST https://api.openai.com/v1/chat/completions
Headers: {
    "Content-Type": "application/json",
    "Authorization": "Bearer sk-..."
}
{
    "model": "gpt-4o",
    "messages": [
        {
            "role": "system",
            "content": "You are a legal contract editor. Return ONLY the revised text with no explanations."
        },
        {
            "role": "user",
            "content": "Rewrite the following...\n\n[contract clause]"
        }
    ],
    "temperature": 0.3
}

// Response
{
    "id": "chatcmpl-...",
    "choices": [
        {
            "index": 0,
            "message": {
                "role": "assistant",
                "content": "The rewritten clause text..."
            },
            "finish_reason": "stop"
        }
    ],
    "usage": {
        "prompt_tokens": 123,
        "completion_tokens": 456,
        "total_tokens": 579
    }
}
```

### Key Differences

| Aspect | Ollama | OpenAI |
|--------|--------|--------|
| Endpoint | `/ollama/api/generate` (proxied) | `https://api.openai.com/v1/chat/completions` (direct) |
| Auth | Optional Bearer token | Required `Authorization: Bearer sk-...` |
| Format | Single `prompt` string | Array of `messages` with roles |
| Response | `response` field | `choices[0].message.content` |
| Proxy needed | Yes (CORS) | No (CORS headers present) |

## Recommended Modifications

### Phase 1: Core LLM Integration Change

**File:** `src/taskpane/taskpane.js`

**Function to replace:** `sendPromptToLLM()` (lines 348-389)

```javascript
// CURRENT (Ollama)
async function sendPromptToLLM(prompt, selection) {
    const fullPrompt = prompt.replace(/{selection}/g, selection);
    let url = config.ollamaUrl + '/api/generate';
    // ... XHR to Ollama endpoint
    return data.response;
}

// REPLACE WITH (OpenAI)
async function sendPromptToLLM(prompt, selection) {
    const fullPrompt = prompt.replace(/{selection}/g, selection);

    const response = await fetch('https://api.openai.com/v1/chat/completions', {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
            'Authorization': `Bearer ${config.apiKey}`
        },
        body: JSON.stringify({
            model: config.selectedModel,
            messages: [
                {
                    role: 'system',
                    content: 'You are a legal contract editor. Return ONLY the revised text as plain text with no markdown formatting, explanations, or commentary.'
                },
                {
                    role: 'user',
                    content: fullPrompt
                }
            ],
            temperature: 0.3
        })
    });

    if (!response.ok) {
        const error = await response.json();
        throw new Error(error.error?.message || `HTTP ${response.status}`);
    }

    const data = await response.json();
    return data.choices[0].message.content;
}
```

### Phase 2: Configuration Updates

**File:** `src/taskpane/taskpane.js`

**Update config object:**

```javascript
// CURRENT
let config = {
    ollamaUrl: process.env.DEFAULT_OLLAMA_URL || '/ollama',
    apiKey: '',
    selectedModel: process.env.DEFAULT_MODEL || 'gpt-oss:20b',
    // ...
};

// REPLACE WITH
let config = {
    apiKey: '',  // Required, no default
    selectedModel: 'gpt-4o',  // Default OpenAI model
    trackChangesEnabled: true,
    lineDiffEnabled: false
};
```

### Phase 3: UI Updates

**File:** `src/taskpane/taskpane.html`

- Remove "Ollama URL" input field
- Make "API Key" required with validation
- Update model dropdown to OpenAI models
- Update help text

### Phase 4: Cleanup

**File:** `webpack.config.cjs`

- Remove Ollama proxy configuration (lines 633-735)
- Simplify env variables

**File:** `.env.example`

- Remove OLLAMA_* variables
- Add OPENAI_API_KEY placeholder

### Phase 5: Model Selection

**Replace `testConnection()` and `populateModels()`** with static list:

```javascript
const OPENAI_MODELS = [
    { name: 'gpt-4o', label: 'GPT-4o (recommended)' },
    { name: 'gpt-4o-mini', label: 'GPT-4o Mini (faster, cheaper)' },
    { name: 'gpt-4-turbo', label: 'GPT-4 Turbo' },
    { name: 'gpt-3.5-turbo', label: 'GPT-3.5 Turbo' }
];
```

## Project Structure (After Modifications)

```
word-redlining-plugin/
|-- manifest.xml
|-- manifest.template.xml
|-- prompts.json
|-- webpack.config.cjs          # Simplified (no proxy needed)
|-- package.json
|
|-- src/
|   |-- taskpane/
|   |   |-- taskpane.js         # Modified: OpenAI API integration
|   |   |-- taskpane.html       # Modified: Updated settings UI
|   |   +-- taskpane.css
|   |
|   |-- commands/
|   |   |-- commands.js
|   |   +-- commands.html
|   |
|   +-- lib/
|       +-- structure-model.js
|
+-- scripts/
    +-- generate-manifest.js
```

## Integration Points

| Service | Integration Pattern | Notes |
|---------|---------------------|-------|
| Office.js | Script include from CDN | `<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js">` |
| OpenAI API | Direct HTTPS fetch | No proxy needed, CORS headers included |
| office-word-diff | npm package from GitHub | `npm install github:yuch85/office-word-diff` |
| diff-match-patch | npm package | Transitive dependency of office-word-diff |

## Build Order Implications

Recommended modification sequence:

1. **First:** Replace `sendPromptToLLM()` function - core change, enables testing
2. **Second:** Update config defaults and UI (API key required, model list)
3. **Third:** Remove Ollama proxy from webpack config
4. **Fourth:** Update .env.example and documentation
5. **Fifth:** Test full flow with track changes

**Rationale:** Modifying `sendPromptToLLM()` first allows immediate testing of OpenAI integration while keeping the rest of the infrastructure intact. UI changes are cosmetic and can follow. Proxy removal is safe cleanup after core functionality works.

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| API key exposed in browser | Security | Use environment variable, never commit to repo |
| CORS issues | Blocking | OpenAI API has proper CORS headers, should work |
| Response format differences | Runtime errors | Parse `choices[0].message.content` correctly |
| Token limits | Truncated responses | May need to chunk large selections |
| Rate limiting | 429 errors | Add retry logic with exponential backoff |

## Open Questions

1. **Token limits:** What's the max selection size before hitting OpenAI's context window? May need chunking for very long clauses.

2. **Streaming:** Current implementation uses `stream: false`. OpenAI supports streaming for better UX on long responses. Consider adding later.

3. **Cost display:** Should we show token usage/cost estimates to users? `usage` object in response provides this.

## Sources

### Primary (HIGH confidence)
- Direct analysis of https://github.com/yuch85/word-ai-redliner source code (cloned 2026-01-23)
- Direct analysis of https://github.com/yuch85/office-word-diff source code (cloned 2026-01-23)

### Secondary (MEDIUM confidence)
- [OpenAI Chat Completions API Reference](https://platform.openai.com/docs/api-reference/chat)
- [OpenAI Help Center - Moving from Completions to Chat Completions](https://help.openai.com/en/articles/7042661-moving-from-completions-to-chat-completions-in-the-openai-api)

## Metadata

**Confidence breakdown:**
- word-ai-redliner structure: HIGH - direct source code analysis
- office-word-diff integration: HIGH - direct source code analysis
- Data flow: HIGH - traced through actual implementation
- OpenAI API format: MEDIUM - based on official documentation patterns

**Research date:** 2026-01-23
**Valid until:** 60 days (stable codebase, OpenAI API is stable)
