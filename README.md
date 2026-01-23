# Word Redlining Plugin

AI-powered Microsoft Word add-in for legal clause rewriting with word-level tracked changes.

**Based on**: [word-ai-redliner](https://github.com/yuch85/word-ai-redliner) by yuch85

## Features

- **Word-level tracked changes** - Not block replacement, real redlining
- **OpenAI integration** - GPT-4o-mini, GPT-4o, and other models
- **Tone presets** - Quick rewrites: More favorable, Soften, Market standard, Plain English
- **Explanation comments** - Optional Word comments explaining each change
- **Prompt management** - Save and reuse custom prompts

## Quick Start

### Prerequisites

- Node.js 18+
- Microsoft Word (desktop)
- OpenAI API key

### Setup

```bash
# Clone and install
git clone https://github.com/Lordlaafje/word-redlining-plugin.git
cd word-redlining-plugin
npm install

# Start dev server
npm start
```

### Sideload in Word

**Mac:**
1. Copy `manifest.xml` to `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/`
2. Restart Word
3. Trust the localhost certificate when prompted

**Windows:**
1. Open Word → Insert → Get Add-ins → My Add-ins
2. Add from file → Select `manifest.xml`
3. Trust the certificate if prompted

### Configure

1. Open the add-in taskpane in Word
2. Go to Settings
3. Enter your OpenAI API key
4. Click Save Settings

## Usage

1. Select text in your Word document
2. Choose a preset (More favorable, Soften, etc.) or write a custom prompt
3. Click "Review Selection"
4. Changes appear as tracked changes with optional explanation comment

## Configuration

Create a `.env` file for custom settings:

```env
# Server
HOST=localhost
PORT=3000
PROTOCOL=https

# Defaults
DEFAULT_MODEL=gpt-4o-mini
```

## Licensing

This project is dual-licensed:

- **MIT License** - Applies to the Word add-in codebase
- **AGPLv3 License** - Applies to the `office-word-diff` library dependency

See `LICENSE` and `LICENSE-AGPL` for details.

### Attribution

This project is based on [word-ai-redliner](https://github.com/yuch85/word-ai-redliner) by yuch85, which provided the foundation for Word add-in structure and the office-word-diff integration.

## Development

```bash
npm start       # Start dev server
npm run build   # Production build
npm run lint    # Run linter
```

## Architecture

See `ARCHITECTURE.md` for technical details.
