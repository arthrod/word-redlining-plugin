# Word Redlining Plugin

AI-powered Microsoft Word add-in that rewrites legal clauses with **word-level tracked changes** — not clunky block replacements.

Built for legal professionals who need AI assistance while maintaining the native Word revision experience.

![License](https://img.shields.io/badge/license-MIT-blue.svg)
![Platform](https://img.shields.io/badge/platform-Word%20Desktop-green.svg)
![AI](https://img.shields.io/badge/AI-OpenAI%20GPT--4-orange.svg)

## The Problem

Existing AI writing tools replace entire paragraphs, breaking the tracked changes workflow that legal professionals rely on. You end up with:
- ❌ Block deletions and insertions
- ❌ Lost context of what actually changed
- ❌ Manual comparison needed

## The Solution

This add-in applies AI rewrites as **native Word tracked changes** at the word level:
- ✅ Red strikethrough for deleted words
- ✅ Colored underline for inserted words
- ✅ Preserved document structure
- ✅ Standard Accept/Reject workflow

## Features

| Feature | Description |
|---------|-------------|
| **Word-level diff** | Changes appear as granular tracked changes, not block replacements |
| **Tone presets** | One-click rewrites: More favorable, Soften, Market standard (default), Plain English |
| **Add Comment** | Standalone button to add AI-generated review comments without changing text |
| **Custom prompts** | Write and save your own rewrite instructions |
| **OpenAI integration** | GPT-4o-mini (default, cheap), GPT-4o, and other models |

## How It Works

```
┌─────────────────┐     ┌─────────────────┐     ┌─────────────────┐
│  Select Text    │────▶│  Send to OpenAI │────▶│  Compute Diff   │
│  in Word        │     │  with Prompt    │     │  (word-level)   │
└─────────────────┘     └─────────────────┘     └────────┬────────┘
                                                         │
┌─────────────────┐     ┌─────────────────┐              │
│  Accept/Reject  │◀────│  Apply as       │◀─────────────┘
│  in Word        │     │  Tracked Changes│
└─────────────────┘     └─────────────────┘
```

### Technical Implementation

1. **Selection Capture**: Office.js API captures the selected text from Word
2. **LLM Processing**: Text + prompt sent to OpenAI Chat Completions API
3. **Diff Computation**: `office-word-diff` library computes word-level differences
4. **Track Changes**: Word's native `changeTrackingMode` API applies insertions/deletions
5. **Comment Insertion**: Optional explanation added via `insertComment()` API

## Quick Start

### Prerequisites

- Node.js 18+
- Microsoft Word (desktop app, not web)
- OpenAI API key ($5 credit lasts ~10,000 rewrites)

### Installation

```bash
git clone https://github.com/Lordlaafje/word-redlining-plugin.git
cd word-redlining-plugin
npm install
npm start
```

### Sideload in Word

**Mac:**
```bash
# Copy manifest to Word's add-in folder
cp manifest.xml ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
```
Then restart Word and trust the localhost certificate when prompted.

**Windows:**
1. Open Word → Insert → Get Add-ins → My Add-ins
2. Click "Add a custom add-in" → "Add from file"
3. Select `manifest.xml` from the project folder
4. Trust the certificate if prompted

### Configure

1. Open the add-in taskpane (it appears on the right side of Word)
2. Click **Settings** (gear icon)
3. Enter your **OpenAI API key**
4. Click **Save Settings**

## Usage

### Basic Workflow

1. **Select** text in your Word document
2. **Choose** a preset or write a custom prompt:
   - **More favorable** - Rewrite favoring your client
   - **Soften** - Reduce harsh/absolute language
   - **Market standard** - Align with common terms (default)
   - **Plain English** - Remove legal jargon
3. **Click** "Review Selection →" (or just click with no prompt for market-standard rewrite)
4. **Review** the tracked changes in Word
5. **Accept/Reject** changes as needed

**Note:** Track Changes remains ON after applying changes. The prompt field clears automatically after each successful rewrite.

### Custom Prompts

Write any instruction in the prompt box:
- "Make this indemnification clause mutual"
- "Add a 30-day cure period"
- "Remove the non-compete provision"
- "Clarify the termination triggers"

Use `{selection}` to reference the selected text explicitly in saved prompts.

### Adding Comments

Use the **"💬 Add Comment"** button to add a Word comment explaining what could be improved in the selected text — without making any changes. This is useful for:
- Flagging clauses for review by colleagues
- Adding notes about potential issues
- Getting AI analysis without modifying the document

Example comment:
> "This indemnification clause is one-sided. Consider adding mutual indemnification or capping liability."

## Architecture

```
src/
├── taskpane/
│   ├── taskpane.html      # Add-in UI (HTML)
│   ├── taskpane.js        # Main logic (640 lines)
│   │   ├── Office.js integration
│   │   ├── OpenAI API calls
│   │   ├── Settings management
│   │   └── Preset handling
│   └── taskpane.css       # Styling
├── commands/
│   └── commands.js        # Office command handlers
└── scripts/
    └── verify-word-api.js # API testing utilities
```

### Key Dependencies

| Package | Purpose |
|---------|---------|
| `office-word-diff` | Word-level diff computation with tracked changes |
| `diff-match-patch` | Underlying diff algorithm |
| Office.js | Microsoft Word API integration |

### API Flow

```javascript
// 1. Get selection from Word
await Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.load("text");
    await context.sync();
    // selection.text contains the selected text
});

// 2. Send to OpenAI
const response = await fetch('https://api.openai.com/v1/chat/completions', {
    method: 'POST',
    headers: {
        'Authorization': `Bearer ${apiKey}`,
        'Content-Type': 'application/json'
    },
    body: JSON.stringify({
        model: 'gpt-4o-mini',
        messages: [
            { role: 'system', content: 'You are a legal contract editor...' },
            { role: 'user', content: prompt + selection }
        ]
    })
});

// 3. Apply diff with tracked changes
await Word.run(async (context) => {
    context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    await applyTokenMapStrategy(context, selection, original, revised);
});
```

## Configuration

### Environment Variables

Create a `.env` file for custom settings:

```env
# Server
HOST=localhost
PORT=3000
PROTOCOL=https

# Default model (user can change in UI)
DEFAULT_MODEL=gpt-4o-mini
```

### Available Models

| Model | Cost | Speed | Quality |
|-------|------|-------|---------|
| gpt-4o-mini | ~$0.0002/rewrite | Fast | Good |
| gpt-4o | ~$0.003/rewrite | Medium | Excellent |
| gpt-4-turbo | ~$0.003/rewrite | Medium | Excellent |
| gpt-3.5-turbo | ~$0.0001/rewrite | Very fast | Adequate |

## Development

```bash
npm start       # Start dev server (https://localhost:3000)
npm run build   # Production build
npm run lint    # Run ESLint
```

### Project Structure

```
word-redlining-plugin/
├── src/                    # Source code
├── assets/                 # Icons (16, 32, 64, 80px)
├── scripts/                # Build scripts
├── manifest.xml            # Generated Office manifest
├── manifest.template.xml   # Manifest template
├── webpack.config.cjs      # Build configuration
└── .planning/              # Development planning docs
```

## Licensing

This project is **dual-licensed**:

- **MIT License** — Applies to the Word add-in codebase
- **AGPLv3 License** — Applies to the `office-word-diff` library dependency

See `LICENSE` and `LICENSE-AGPL` for full terms.

### Attribution

Based on [word-ai-redliner](https://github.com/yuch85/word-ai-redliner) by yuch85, which provided the foundation for Word add-in structure and the office-word-diff integration.

## Roadmap

- [x] Core word-level diff with tracked changes
- [x] OpenAI integration
- [x] Tone presets
- [x] Explanation comments
- [ ] Claude API support
- [ ] Batch processing (multiple clauses)
- [ ] Clause library integration

## Troubleshooting

### "Add-ins button is greyed out" (Mac)

Mac Word doesn't support the upload button. Use the manual copy method:
```bash
cp manifest.xml ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
```

### Certificate not trusted

The dev server uses a self-signed certificate. When prompted:
- **Mac**: Click "Always Trust" in the certificate dialog
- **Windows**: Import the certificate to Trusted Root Certification Authorities

### "No API Key" error

1. Open Settings in the add-in
2. Enter your OpenAI API key (get one at https://platform.openai.com)
3. Click Save Settings

### Changes not appearing as tracked changes

Ensure Track Changes is enabled in Word:
- Go to **Review** tab → **Track Changes** → Enable
- Set view to **All Markup**

## Contributing

Contributions welcome! Please open an issue or PR.

## Support

- Issues: [GitHub Issues](https://github.com/Lordlaafje/word-redlining-plugin/issues)
- Original project: [word-ai-redliner](https://github.com/yuch85/word-ai-redliner)
