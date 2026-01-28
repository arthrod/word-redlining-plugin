# Word AI Redliner

A personalized AI contract review tool for Microsoft Word. Select a clause, choose your negotiating position, review the proposed revision, refine it if needed, then apply as word-level tracked changes.

## How It Works

**Select. Position. Review. Refine. Apply.**

1. **Select a clause** in your Word document
2. **Pick your position** - Supplier, Balanced, Customer, Market, or Soften (or write custom instructions)
3. **Review the draft** - see the AI's proposed revision before anything touches your document
4. **Refine if needed** - iterate on the suggestion ("make the cap 12 months", "keep the original notice period")
5. **Apply when ready** - changes appear as word-level tracked changes

Your counterparty sees exactly what changed, word by word. Not entire paragraphs replaced.

## The Refinement Loop

This is the key workflow. When you click "Review Selection", the AI generates a revision but **doesn't apply it yet**. You see a preview:

```
┌─────────────────────────────────────────────────┐
│  PROPOSED REVISION                              │
│                                                 │
│  [Editable text area with the AI's draft]      │
│                                                 │
│  ┌─────────────────────────────────────────┐   │
│  │ Refine: "make mutual instead of one-way" │   │
│  └─────────────────────────────────────────┘   │
│                                                 │
│  [Refine]  [Apply]  [Discard]                  │
└─────────────────────────────────────────────────┘
```

- **Edit directly** in the text area
- **Ask for refinements** and the AI adjusts
- **Iterate** until you're satisfied
- **Apply** only when the revision is exactly what you want

## Position Presets

One-click negotiating positions based on standard contract playbooks:

| Preset | What It Does |
|--------|--------------|
| **Supplier** | Maximum flexibility, broad liability limits, favorable payment terms |
| **Balanced** | Fair risk allocation, market-standard provisions |
| **Customer** | Enhanced protections, higher liability exposure, performance guarantees |
| **Market** | What most counterparties would accept without pushback |
| **Soften** | Replace absolute language with qualified terms ("best efforts", "reasonable") |

Click a preset chip or write your own instructions: "add a 12-month liability cap", "make indemnification mutual", "remove the non-compete".

## Word-Level Tracked Changes

Changes appear as native Word tracked changes:
- Deletions: strikethrough
- Insertions: underlined
- Everything else: untouched

Works with Word's standard Accept/Reject workflow. No block replacements, no lost context.

## Prior Art Learning

Teach the AI your drafting style:

1. Open the **Prior Art** section
2. Add examples of how you typically revise clauses (original + your revision)
3. The AI learns your patterns and applies them to future revisions

Useful when you have consistent preferences: always use "shall" not "will", always cap liability at fees paid, always require 30-day cure periods.

## Setup

### What You Need

- Microsoft Word (desktop)
- OpenAI API key ([platform.openai.com/api-keys](https://platform.openai.com/api-keys))
- Node.js 18+

### Install

```bash
git clone https://github.com/Lordlaafje/word-redlining-plugin.git
cd word-redlining-plugin
npm install
npm start
```

### Sideload in Word

**Mac:**
```bash
cp manifest.xml ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
```
Restart Word and trust the certificate when prompted.

**Windows:**
1. Word → Insert → Get Add-ins → My Add-ins
2. "Add a custom add-in" → "Add from file"
3. Select `manifest.xml`

### Configure

1. Open the add-in taskpane
2. Click Settings
3. Enter your OpenAI API key
4. Save

Cost: ~$0.01-0.03 per revision with GPT-4o-mini.

## Additional Features

### Add New Clauses

Switch to the **Add** tab to draft new clauses:
- Describe what you need ("add a force majeure clause")
- AI drafts it and suggests where to insert
- Review and insert as tracked change

### Ask Questions

Switch to the **Ask** tab to chat about your document:
- "What are the termination triggers?"
- "Is there a liability cap?"
- "Summarize the payment terms"

The AI reads the full document for context.

### Document Context

The AI reads your full agreement to:
- Use defined terms correctly ("Services", "Agreement", party names)
- Match numbering and formatting style
- Suggest cross-references to related clauses

## License

This project is licensed under the **MIT License**. See [LICENSE](LICENSE).

### Third-Party Licenses

This project uses the following open source components:

| Component | License | Source |
|-----------|---------|--------|
| [office-word-diff](https://www.npmjs.com/package/office-word-diff) | AGPL-3.0 | Word-level diff engine for tracked changes |
| [word-ai-redliner](https://github.com/yuch85/word-ai-redliner) | MIT | Original add-in foundation |

**office-word-diff** is licensed under the GNU Affero General Public License v3.0. A copy of the AGPL-3.0 license is included in [LICENSE-AGPL](LICENSE-AGPL). The source code for this project is available at this repository.
