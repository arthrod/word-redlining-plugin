# Stack Research: Word Add-in with AI-Powered Clause Rewriting

**Domain:** Microsoft Word Add-in Development + LLM Integration
**Researched:** 2026-01-23
**Confidence:** HIGH (verified via official Microsoft documentation, npm registries, and GitHub repositories)

## Summary

Building a Word add-in that rewrites legal clauses with AI requires a React/TypeScript taskpane that communicates with OpenAI through a backend proxy. The key architectural decisions are:

1. **Use the existing word-ai-redliner stack** (React, TypeScript, Office.js, Webpack) as it's proven for this exact use case
2. **Replace Ollama with OpenAI via a backend proxy** (never expose API keys client-side)
3. **Keep office-word-diff** for word-level tracked changes (it's purpose-built for this)
4. **Use Fluent UI React v9** for consistent Microsoft design language

**Primary recommendation:** Fork word-ai-redliner, swap the LLM proxy endpoint from Ollama to OpenAI, and deploy with the existing Webpack configuration. Migration to Vite is optional but recommended for DX improvements.

---

## Recommended Stack

### Core Technologies

| Technology | Version | Purpose | Why Recommended |
|------------|---------|---------|-----------------|
| TypeScript | 5.9.x | Type-safe development | Latest stable, required by OpenAI SDK (>= 4.9), excellent Office.js typing support |
| React | 18.3.1 | UI framework | Stable, well-supported for Office Add-ins, Fluent UI v9 compatible. React 19 is available but 18.3.1 is safer for Office Add-in compatibility |
| Office.js | CDN (latest) | Word API interaction | Microsoft recommends CDN loading, not npm. Provides Word.run(), Range manipulation, tracked changes |
| @types/office-js | 1.0.568 | TypeScript definitions | Latest as of Jan 2026, provides complete Word API typings |
| office-word-diff | GitHub (latest) | Word-level tracked changes | Purpose-built for applying diffs as Word tracked changes. Uses cascading fallback: Token Map -> Sentence Diff -> Block Replace. Licensed AGPL-3.0 |
| openai | latest (npm) | OpenAI API client | Official SDK, full TypeScript support, streaming via SSE |

### Supporting Libraries

| Library | Version | Purpose | When to Use |
|---------|---------|---------|-------------|
| @fluentui/react-components | 9.72.x | UI components | All taskpane UI - buttons, inputs, dialogs. Matches Office design language |
| diff-match-patch | bundled | Diff computation | Already bundled in office-word-diff, provides Google's diff algorithm |
| express | 4.x or 5.x | Backend proxy server | Required for OpenAI API proxy (keeps API key server-side) |
| dotenv | latest | Environment config | API key management on server |

### Development Tools

| Tool | Purpose | Notes |
|------|---------|-------|
| Webpack 5 | Bundler | word-ai-redliner uses this, proven for Office Add-ins. Vite is faster but Webpack is battle-tested |
| webpack-dev-server | HTTPS dev server | Required - Office Add-ins must be served over HTTPS |
| mkcert | SSL certificates | Generate trusted local certs for localhost development |
| Yeoman generator-office | Scaffolding | Optional - word-ai-redliner already has structure |
| ESLint | Linting | With @typescript-eslint plugins |
| Jest | Testing | Unit tests, already configured in word-ai-redliner |

---

## Installation

```bash
# Core dependencies (client - taskpane)
npm install react@18.3.1 react-dom@18.3.1
npm install @fluentui/react-components@^9.72.0
npm install --save-dev @types/office-js@1.0.568 typescript@^5.9.0

# office-word-diff (from GitHub, AGPL-3.0 licensed)
npm install github:yuch85/office-word-diff

# OpenAI SDK (for backend proxy)
npm install openai

# Backend proxy dependencies
npm install express cors dotenv
npm install --save-dev @types/express @types/cors

# Office.js - loaded from CDN in HTML, not npm
# Add to taskpane.html:
# <script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>
```

---

## Alternatives Considered

| Recommended | Alternative | When to Use Alternative |
|-------------|-------------|-------------------------|
| Webpack | Vite | New projects where you control the full stack. Vite is 10x faster dev server startup, but word-ai-redliner is already Webpack. Migration optional |
| React 18.3.1 | React 19 | When WebView2 compatibility is confirmed across all target Office versions. React 19 has new features but 18.3.1 is safer |
| Express proxy | Cloudflare Workers | Serverless deployment, lower latency. Use if deploying globally |
| @fluentui/react-components v9 | @fluentui/react v8 | Only if you need IE11/Trident support (legacy Office). v9 is recommended for modern Office |
| office-word-diff | Custom diff implementation | Never - office-word-diff handles Word-specific edge cases (formatting preservation, cascading fallbacks) that would take months to replicate |

---

## What NOT to Use

| Avoid | Why | Use Instead |
|-------|-----|-------------|
| @microsoft/office-js npm package | Officially deprecated by Microsoft. No longer maintained | Office.js CDN: `https://appsforoffice.microsoft.com/lib/1/hosted/office.js` |
| Direct OpenAI API calls from taskpane | Exposes API key in client-side code. Security violation | Backend proxy (Express/Node.js) that holds the API key |
| Custom diff algorithms | Word's tracked changes have subtle requirements (formatting, range splitting). office-word-diff handles edge cases | office-word-diff library |
| @fluentui/react-northstar | End of Life as of July 2025 | @fluentui/react-components v9 |
| IE11 polyfills | IE11 WebView is deprecated. Only needed for legacy perpetual Office versions (2019 and earlier) | Target WebView2 (modern Office 365) |
| Client-side .env files | API keys would be bundled and exposed | Server-side environment variables |
| Next.js / SSR frameworks | Office Add-ins run in iframe/webview, not server-rendered. SSR adds complexity without benefit | Plain React SPA |

---

## OpenAI Integration Pattern

### Architecture: Backend Proxy (Required)

```
[Word Add-in Taskpane]  --HTTPS-->  [Proxy Server]  ---->  [OpenAI API]
     (React/TS)                      (Express/Node)

     - No API key                    - Holds API key
     - Sends text + prompt           - Rate limiting
     - Receives rewritten text       - Error handling
                                     - Streaming support
```

### Why Proxy is Required

1. **Security**: API keys must never be in client-side code. Office Add-ins run in a webview with standard browser security model
2. **Same-origin policy**: Office Add-ins follow browser CORS restrictions
3. **Rate limiting**: Centralized control over API usage
4. **Credential management**: Server environment variables, not bundled code

### Proxy Server Implementation (Express)

```typescript
// server/index.ts
import express from 'express';
import cors from 'cors';
import OpenAI from 'openai';
import 'dotenv/config';

const app = express();
const openai = new OpenAI({ apiKey: process.env.OPENAI_API_KEY });

app.use(cors({ origin: process.env.ALLOWED_ORIGINS?.split(',') }));
app.use(express.json());

// Non-streaming endpoint (simpler)
app.post('/api/rewrite', async (req, res) => {
  const { text, instructions, model = 'gpt-4o' } = req.body;

  try {
    const completion = await openai.chat.completions.create({
      model,
      messages: [
        { role: 'system', content: 'You are a legal document editor. Rewrite the following clause according to the instructions. Return ONLY the rewritten text, no explanations.' },
        { role: 'user', content: `Original clause:\n${text}\n\nInstructions:\n${instructions}` }
      ],
      temperature: 0.3, // Lower temperature for legal precision
    });

    res.json({ rewrittenText: completion.choices[0].message.content });
  } catch (error) {
    console.error('OpenAI error:', error);
    res.status(500).json({ error: 'Failed to process request' });
  }
});

// Streaming endpoint (better UX for long clauses)
app.post('/api/rewrite/stream', async (req, res) => {
  const { text, instructions, model = 'gpt-4o' } = req.body;

  res.setHeader('Content-Type', 'text/event-stream');
  res.setHeader('Cache-Control', 'no-cache');
  res.setHeader('Connection', 'keep-alive');

  try {
    const stream = await openai.chat.completions.create({
      model,
      messages: [
        { role: 'system', content: 'You are a legal document editor. Rewrite the following clause according to the instructions. Return ONLY the rewritten text.' },
        { role: 'user', content: `Original clause:\n${text}\n\nInstructions:\n${instructions}` }
      ],
      stream: true,
      temperature: 0.3,
    });

    for await (const chunk of stream) {
      const content = chunk.choices[0]?.delta?.content || '';
      if (content) {
        res.write(`data: ${JSON.stringify({ content })}\n\n`);
      }
    }
    res.write('data: [DONE]\n\n');
    res.end();
  } catch (error) {
    res.write(`data: ${JSON.stringify({ error: 'Stream failed' })}\n\n`);
    res.end();
  }
});

app.listen(process.env.PORT || 3001);
```

### Taskpane Client Call

```typescript
// src/taskpane/api/openai.ts
export async function rewriteClause(text: string, instructions: string): Promise<string> {
  const response = await fetch(`${process.env.PROXY_URL}/api/rewrite`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ text, instructions }),
  });

  if (!response.ok) throw new Error('Rewrite failed');
  const data = await response.json();
  return data.rewrittenText;
}

// Usage in Word Add-in
import { OfficeWordDiff } from 'office-word-diff';

async function handleRewrite(instructions: string) {
  await Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.load('text');
    await context.sync();

    const originalText = selection.text;
    const rewrittenText = await rewriteClause(originalText, instructions);

    const differ = new OfficeWordDiff({ enableTracking: true });
    await differ.applyDiff(context, selection, originalText, rewrittenText);
  });
}
```

### Model Selection

| Model | Use Case | Cost/Token | Notes |
|-------|----------|------------|-------|
| gpt-4o | Production - complex legal rewrites | Higher | Best quality, understands legal nuance |
| gpt-4o-mini | Development/testing | Lower | Good enough for testing flows |
| gpt-3.5-turbo | Budget option | Lowest | May miss subtle legal requirements |

**Recommendation:** Use gpt-4o for production legal document work. The higher cost is justified by accuracy requirements.

---

## Word API Tracked Changes Integration

### Key APIs (WordApi 1.4+)

```typescript
// Enable tracked changes
await Word.run(async (context) => {
  context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
  await context.sync();
});

// office-word-diff handles the rest - it will:
// 1. Split the range into word-level tokens
// 2. Compute diff using diff-match-patch
// 3. Apply insertions/deletions as tracked changes
// 4. Fall back to sentence/block level if token mapping fails
```

### Known Limitations

1. **Move tracking:** Word's "move" tracked change type (drag-and-drop text) can break `getTrackedChanges()` API. office-word-diff uses direct insertion/deletion instead
2. **Formatting:** office-word-diff preserves formatting by operating on Word.Range objects directly
3. **Large documents:** For very large clauses, use streaming to show progress

---

## Project Structure (Recommended)

```
word-redlining-plugin/
├── manifest.xml                 # Office Add-in manifest (generated from template)
├── manifest.template.xml        # Template with env var placeholders
├── package.json
├── webpack.config.js            # Or vite.config.ts if migrating
├── .env                         # Local dev (gitignored)
├── .env.example                 # Template for required vars
├── src/
│   ├── taskpane/
│   │   ├── index.tsx            # React entry point
│   │   ├── taskpane.html        # HTML with Office.js CDN script
│   │   ├── components/
│   │   │   ├── App.tsx          # Main app component
│   │   │   ├── RewriteForm.tsx  # Instructions input
│   │   │   └── StatusPanel.tsx  # Loading/error states
│   │   ├── api/
│   │   │   └── openai.ts        # Proxy API client
│   │   ├── word/
│   │   │   └── documentService.ts  # Word API helpers
│   │   └── styles/
│   │       └── taskpane.css
│   └── commands/                # Optional ribbon commands
│       └── commands.ts
├── server/                      # Backend proxy
│   ├── index.ts
│   ├── routes/
│   │   └── rewrite.ts
│   └── package.json             # Separate deps for deployment
└── scripts/
    └── generate-manifest.js     # Build-time manifest generation
```

---

## Deployment Considerations

### Development (Sideloaded)

1. Run HTTPS dev server (Webpack/Vite with SSL)
2. Generate manifest.xml pointing to localhost
3. Sideload via Insert > Get Add-ins > My Add-ins > Add custom add-in
4. Run proxy server locally

### Production

1. **Taskpane:** Deploy to any static hosting (Azure Blob, S3, Vercel)
2. **Proxy:** Deploy to Node.js hosting (Azure App Service, Railway, Heroku) or serverless (Cloudflare Workers, Vercel Functions)
3. **Manifest:** Update URLs, submit to Microsoft 365 Admin Center for org deployment

### Environment Variables

```bash
# Server (.env)
OPENAI_API_KEY=sk-...
ALLOWED_ORIGINS=https://your-addin.com,https://localhost:3000
PORT=3001

# Client (build-time)
PROXY_URL=https://your-proxy.com  # or http://localhost:3001 for dev
```

---

## Version Compatibility Matrix

| Component | Minimum | Recommended | Notes |
|-----------|---------|-------------|-------|
| Node.js | 18.x | 20.x LTS | Required for dev tooling and proxy server |
| TypeScript | 4.9 | 5.9.x | OpenAI SDK requires >= 4.9 |
| React | 18.0 | 18.3.1 | Fluent UI v9 requires React 18+ |
| Office | 2019+ | Microsoft 365 | WordApi 1.4+ for changeTrackingMode |
| WebView | WebView2 | WebView2 | Modern Office 365 uses WebView2 by default |

---

## Licensing Considerations

| Component | License | Implication |
|-----------|---------|-------------|
| word-ai-redliner (taskpane code) | MIT | Free to fork and modify |
| office-word-diff | AGPL-3.0 | If you modify this library, you must open-source your modifications. Using it as a dependency is fine for proprietary add-ins |
| Office.js | Microsoft proprietary | Standard terms for Office Add-ins |
| OpenAI API | Commercial | Pay-per-token, standard API terms |

**AGPL-3.0 Note:** Using office-word-diff as an npm dependency in a proprietary add-in is acceptable. The AGPL requirement to disclose source only applies if you modify the library itself and distribute those modifications.

---

## Sources

### Primary (HIGH confidence)

- [Microsoft Learn: Fluent UI React in Office Add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/quickstarts/fluent-react-quickstart) - Official Microsoft guidance on React + Fluent UI v9
- [Microsoft Learn: Privacy and security for Office Add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/concepts/privacy-and-security) - Security best practices, proxy pattern requirement
- [Microsoft Learn: Referencing Office.js from CDN](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/referencing-the-javascript-api-for-office-library-from-its-cdn) - Official guidance on Office.js loading
- [npm: @types/office-js 1.0.568](https://www.npmjs.com/package/@types/office-js) - Current TypeScript definitions
- [npm: @fluentui/react-components 9.72.x](https://www.npmjs.com/package/@fluentui/react-components) - Current Fluent UI version
- [npm: typescript 5.9.3](https://www.npmjs.com/package/typescript) - Current TypeScript version
- [GitHub: openai/openai-node](https://github.com/openai/openai-node) - Official OpenAI Node.js SDK
- [Microsoft Learn: Word.ChangeTrackingMode](https://learn.microsoft.com/en-us/javascript/api/word/word.changetrackingmode) - Tracked changes API

### Secondary (MEDIUM confidence)

- [GitHub: yuch85/word-ai-redliner](https://github.com/yuch85/word-ai-redliner) - Source repository we're forking
- [GitHub: yuch85/office-word-diff](https://github.com/yuch85/office-word-diff) - Word diff library documentation
- [GitHub: ExtraBB/Office-Addin-React-Vite-Template](https://github.com/ExtraBB/Office-Addin-React-Vite-Template) - Vite alternative template (for future reference)
- [Microsoft Learn: Browsers and webviews used by Office Add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/concepts/browsers-used-by-office-web-add-ins) - WebView2 compatibility info

### Tertiary (LOW confidence - needs validation)

- React 19 Office Add-in compatibility - Not yet widely tested, sticking with 18.3.1
- Vite migration benefits - Reported 10x faster dev server, but not verified with Office Add-in specific workflows

---

## Confidence Assessment

| Area | Level | Reason |
|------|-------|--------|
| Core stack (React/TS/Office.js) | HIGH | Official Microsoft documentation, npm version verified |
| office-word-diff integration | HIGH | Library documentation and word-ai-redliner usage patterns |
| OpenAI proxy pattern | HIGH | Official OpenAI SDK docs, Microsoft security guidance |
| Fluent UI v9 | HIGH | Official Microsoft recommendation, npm version verified |
| Build tooling (Webpack vs Vite) | MEDIUM | Both work, Vite faster but Webpack is what word-ai-redliner uses |
| React 19 compatibility | LOW | Not yet widely deployed in Office Add-ins |

---

## Open Questions

1. **Streaming UX:** Should the taskpane show streaming text as it arrives, or wait for complete response before applying diff? (Recommendation: Wait for complete response - easier to apply tracked changes atomically)

2. **Model selection UI:** Should users be able to choose GPT-4o vs GPT-4o-mini? (Recommendation: No - keep it simple, use GPT-4o for quality)

3. **Vite migration:** Worth migrating from Webpack for faster dev experience? (Recommendation: Optional - do after v1.0 is working)
