/* global Word, Office */

// Import CSS for webpack to bundle
import './taskpane.css';
import { applyTokenMapStrategy, applySentenceDiffStrategy } from 'office-word-diff';

// Global configuration (defaults from env, overridable via UI/localStorage)
let config = {
    apiKey: '',
    selectedModel: process.env.DEFAULT_MODEL || 'gpt-4o-mini',
    trackChangesEnabled: true,
    lineDiffEnabled: false
};

let priorArtExamples = []; // User's prior clause examples for few-shot learning
let isProcessing = false;
let chatHistory = []; // Conversation history for Ask feature
let chatDocumentContext = null; // Cached document context for chat
let chatSelectedText = null; // Selected text focus for chat (if any)

// Redraft state for iterative refinement
let redraftHistory = []; // Conversation history for redraft refinement
let redraftOriginalText = null; // Original selected text
let redraftCurrentText = null; // Current proposed revision
let redraftExplanation = null; // Current explanation
let redraftDocumentContext = null; // Full document context for redrafting

// Position-based presets (from contract negotiation playbook)
const TONE_PRESETS = {
    supplier: `Review the selected clause strictly from a Supplier-side perspective.

Prioritise limitation of risk, liability, and operational exposure for the Supplier.

Where appropriate:
- Reduce or soften Supplier obligations.
- Replace strict commitments with reasonable best-efforts standards.
- Preserve Supplier discretion over delivery methods, timelines, resources, roadmap, and technical implementation.
- Limit or narrow warranties, indemnities, audit rights, termination rights, and financial exposure.
- Avoid open-ended or outcome-based obligations.
- Ensure IP ownership remains with Supplier, with limited and conditional usage rights for the Customer.
- Introduce reasonable carve-outs, exclusions, and dependencies on third parties where market-acceptable.`,

    balanced: `Review the selected clause from a neutral and balanced contracting perspective.

Assess whether rights, obligations, and risks are proportionately allocated between the parties.

Where appropriate:
- Remove one-sided or disproportionate risk positions.
- Align obligations with actual control and influence.
- Ensure remedies and liabilities are reasonable for both parties.
- Adjust the clause to reflect commonly accepted balanced B2B technology contracting practice.`,

    customer: `Review the selected clause strictly from a Customer-side perspective.

Prioritise legal certainty, enforceability, and risk mitigation for the Customer.

Where appropriate:
- Strengthen Supplier obligations and accountability.
- Increase clarity on deliverables, timelines, and performance standards.
- Reduce Supplier discretion that may impact service quality or continuity.
- Improve Customer remedies for non-performance.
- Strengthen audit, information, and transparency rights where market-standard.
- Ensure sufficient IP and usage rights to support the Customer's business operations.
- Address dependency and lock-in risks.`,

    market: `Review the selected clause against prevailing market practice in B2B technology and SaaS agreements.

Identify and correct material deviations from commonly accepted market standards.

Where appropriate:
- Remove unusually aggressive or outdated positions.
- Align wording with formulations typically seen in modern SaaS and IT agreements.
- Avoid party-specific optimisation beyond what is generally market-accepted.
- Focus on predictability, clarity, and enforceability in line with standard practice.`
};

// Selection limits
const MAX_SELECTION_CHARS = 10000; // ~2500 tokens

// ============================================================================
// ERROR HANDLING UTILITIES
// ============================================================================

/**
 * Safe wrapper for Office.js Word.run() calls with error handling
 */
async function safeOfficeRun(operation, errorMessage = 'An error occurred') {
    try {
        return await Word.run(async (context) => {
            return await operation(context);
        });
    } catch (error) {
        console.error('Office.js error:', error);
        showError(errorMessage + ': ' + (error.message || error));
        return null;
    }
}

/**
 * Display an error message prominently in the UI
 */
function showError(message) {
    const errorEl = document.getElementById('error-display');
    if (errorEl) {
        errorEl.textContent = message;
        errorEl.style.display = 'block';
        // Auto-hide after 10 seconds
        setTimeout(() => { errorEl.style.display = 'none'; }, 10000);
    }
    // Also log to activity log
    addLog(message, 'error');
}

/**
 * Clear the error display
 */
function clearError() {
    const errorEl = document.getElementById('error-display');
    if (errorEl) {
        errorEl.style.display = 'none';
    }
}

Office.onReady((info) => {
    if (info.host === Office.HostType.Word) {
        initialize();
    }
});

function initialize() {
    // Load saved settings and prior art
    loadSettings();
    loadPriorArt();

    // Setup event listeners
    document.getElementById("reviewBtn").onclick = handleReviewSelection;
    document.getElementById("refineBtn").onclick = handleRefineRedraft;
    document.getElementById("applyRedraftBtn").onclick = handleApplyRedraft;
    document.getElementById("discardRedraftBtn").onclick = handleDiscardRedraft;
    document.getElementById("saveSettingsBtn").onclick = saveSettings;
    document.getElementById("clearLogsBtn").onclick = clearLogs;
    document.getElementById("settingsToggle").onclick = toggleSettings;
    document.getElementById("runVerificationBtn").onclick = runVerification;

    // Refine prompt Enter key
    document.getElementById("refinePrompt").onkeydown = (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            handleRefineRedraft();
        }
    };

    // Preset chip handlers
    document.querySelectorAll('.chip').forEach(chip => {
        chip.onclick = () => handlePresetClick(chip.dataset.preset, chip);
    });

    // Submit on Enter (Shift+Enter for newline)
    document.getElementById("promptTextarea").onkeydown = (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            handleReviewSelection();
        }
    };

    // Ask section (with chat history)
    document.getElementById("askBtn").onclick = handleAskQuestion;
    document.getElementById("clearChatBtn").onclick = clearChatHistory;
    document.getElementById("askQuestion").onkeydown = (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            handleAskQuestion();
        }
    };

    // Prior Art section
    document.getElementById("priorArtToggle").onclick = togglePriorArt;
    document.getElementById("addPriorArtBtn").onclick = showAddPriorArtModal;
    document.getElementById("savePriorArtBtn").onclick = handleSavePriorArt;
    document.getElementById("cancelPriorArtBtn").onclick = hideAddPriorArtModal;
    document.getElementById("captureSelectionBtn").onclick = captureSelectionForPriorArt;
    renderPriorArtList();

    // Tab navigation
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.onclick = () => switchTab(btn.dataset.tab);
    });

    // Add Clause section
    document.getElementById("addClauseBtn").onclick = handleGenerateClause;
    document.getElementById("insertClauseBtn").onclick = handleInsertClause;
    document.getElementById("discardClauseBtn").onclick = handleDiscardClause;
    document.getElementById("autoPositionCheckbox").onchange = toggleAutoPosition;
    document.getElementById("newClausePrompt").onkeydown = (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            handleGenerateClause();
        }
    };

    // Initial UI state
    updateUIFromConfig();

    // Auto-test connection and load models
    testConnection();

    addLog("Contract Review Add-in initialized.", "info");
}

// ============================================================================
// SETTINGS & UI
// ============================================================================

function loadSettings() {
    try {
        const saved = localStorage.getItem('wordAI.config');
        if (saved) {
            const parsed = JSON.parse(saved);
            config = { ...config, ...parsed };
        }
    } catch (e) {
        console.error("Failed to load settings:", e);
    }
}

function loadPriorArt() {
    try {
        const saved = localStorage.getItem('wordAI.priorArt');
        if (saved) {
            priorArtExamples = JSON.parse(saved);
            addLog(`Loaded ${priorArtExamples.length} prior art examples`, "info");
        }
    } catch (e) {
        console.error("Failed to load prior art:", e);
    }
}

function savePriorArt() {
    try {
        localStorage.setItem('wordAI.priorArt', JSON.stringify(priorArtExamples));
    } catch (e) {
        console.error("Failed to save prior art:", e);
    }
}

function addPriorArtExample(original, revised, clauseType = '') {
    priorArtExamples.push({
        id: Date.now().toString(),
        original: original.trim(),
        revised: revised.trim(),
        clauseType: clauseType.trim(),
        addedAt: new Date().toISOString()
    });
    savePriorArt();
    renderPriorArtList();
    addLog(`Added prior art example${clauseType ? ` (${clauseType})` : ''}`, "success");
}

function deletePriorArtExample(id) {
    priorArtExamples = priorArtExamples.filter(ex => ex.id !== id);
    savePriorArt();
    renderPriorArtList();
    addLog("Prior art example deleted", "info");
}

function renderPriorArtList() {
    const list = document.getElementById('priorArtList');
    if (!list) return;

    if (priorArtExamples.length === 0) {
        list.innerHTML = '<p class="empty-state">No examples yet. Add examples from your previous contract work to teach the AI your drafting style.</p>';
        return;
    }

    list.innerHTML = priorArtExamples.map(ex => `
        <div class="prior-art-item" data-id="${ex.id}">
            <div class="prior-art-header">
                <span class="prior-art-type">${ex.clauseType || 'General'}</span>
                <button class="btn-icon delete-prior-art" title="Delete">&times;</button>
            </div>
            <div class="prior-art-preview">
                <strong>Original:</strong> ${ex.original.substring(0, 100)}${ex.original.length > 100 ? '...' : ''}
            </div>
        </div>
    `).join('');

    // Attach delete handlers
    list.querySelectorAll('.delete-prior-art').forEach(btn => {
        btn.onclick = (e) => {
            const id = e.target.closest('.prior-art-item').dataset.id;
            if (confirm('Delete this example?')) {
                deletePriorArtExample(id);
            }
        };
    });
}

function buildPriorArtPromptSection() {
    if (priorArtExamples.length === 0) return '';

    let section = `\n\nYOUR DRAFTING STYLE (from prior examples):
Learn from these examples of how you typically revise clauses:\n`;

    priorArtExamples.forEach((ex, i) => {
        section += `
Example ${i + 1}${ex.clauseType ? ` (${ex.clauseType})` : ''}:
ORIGINAL: ${ex.original}
YOUR REVISION: ${ex.revised}
`;
    });

    section += `
Apply similar drafting patterns, language choices, and level of revision to new clauses.`;

    return section;
}

function togglePriorArt() {
    const panel = document.getElementById("priorArtContent");
    const toggle = document.getElementById("priorArtToggle");
    panel.classList.toggle("active");
    toggle.classList.toggle("active");
}

function showAddPriorArtModal() {
    document.getElementById('priorArtModal').classList.add('active');
    document.getElementById('priorArtOriginal').value = '';
    document.getElementById('priorArtRevised').value = '';
    document.getElementById('priorArtClauseType').value = '';
}

function hideAddPriorArtModal() {
    document.getElementById('priorArtModal').classList.remove('active');
}

async function captureSelectionForPriorArt() {
    try {
        await Word.run(async (context) => {
            const selection = context.document.getSelection();
            selection.load("text");
            await context.sync();

            if (selection.text && selection.text.trim()) {
                // If original is empty, fill original; otherwise fill revised
                const originalField = document.getElementById('priorArtOriginal');
                const revisedField = document.getElementById('priorArtRevised');

                if (!originalField.value.trim()) {
                    originalField.value = selection.text.trim();
                    addLog("Captured selection as original text", "info");
                } else {
                    revisedField.value = selection.text.trim();
                    addLog("Captured selection as revised text", "info");
                }
            } else {
                addLog("No text selected in document", "warning");
            }
        });
    } catch (error) {
        addLog(`Could not capture selection: ${error.message}`, "error");
    }
}

function handleSavePriorArt() {
    const original = document.getElementById('priorArtOriginal').value.trim();
    const revised = document.getElementById('priorArtRevised').value.trim();
    const clauseType = document.getElementById('priorArtClauseType').value.trim();

    if (!original) {
        addLog("Please enter the original clause text", "warning");
        return;
    }
    if (!revised) {
        addLog("Please enter your revised version", "warning");
        return;
    }

    addPriorArtExample(original, revised, clauseType);
    hideAddPriorArtModal();
}

// ============================================================================
// TAB NAVIGATION
// ============================================================================

function switchTab(tabId) {
    // Update tab buttons
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.tab === tabId);
    });

    // Update tab content
    document.querySelectorAll('.tab-content').forEach(content => {
        content.classList.toggle('active', content.id === `tab-${tabId}`);
    });
}

// ============================================================================
// ADD NEW CLAUSE
// ============================================================================

let pendingClause = null; // Stores generated clause before insertion

function toggleAutoPosition() {
    const autoPosition = document.getElementById("autoPositionCheckbox").checked;
    const positionSelect = document.getElementById("clausePositionSelect");
    positionSelect.disabled = autoPosition;
}

async function handleGenerateClause() {
    if (isProcessing) {
        addLog("Already processing a request", "warning");
        return;
    }

    const prompt = document.getElementById("newClausePrompt").value.trim();
    if (!prompt) {
        showError("Please describe the clause you want to add.");
        return;
    }

    if (!config.apiKey) {
        showError("Please enter your OpenAI API key in Settings.");
        return;
    }

    const btn = document.getElementById("addClauseBtn");

    try {
        isProcessing = true;
        btn.classList.add("loading");
        btn.disabled = true;
        clearError();

        // Get full document text and structure
        let documentText = "";
        let documentStructure = [];

        await Word.run(async (context) => {
            const body = context.document.body;
            body.load("text");

            // Get paragraphs to understand structure
            const paragraphs = body.paragraphs;
            paragraphs.load("items");
            await context.sync();

            documentText = body.text;

            // Build structure map
            paragraphs.items.forEach((para, index) => {
                para.load("text,style");
            });
            await context.sync();

            documentStructure = paragraphs.items.map((para, index) => ({
                index,
                text: para.text.substring(0, 100),
                style: para.style || 'Normal'
            })).filter(p => p.text.trim());
        });

        if (!documentText.trim()) {
            throw new Error("Document is empty");
        }

        addLog("Analyzing document and generating clause...", "info");

        // Generate clause with position recommendation
        const result = await generateNewClause(prompt, documentText, documentStructure);

        pendingClause = result;

        // Display preview
        const previewDiv = document.getElementById("clausePreview");
        document.getElementById("clauseText").textContent = result.clauseText;
        document.getElementById("clausePositionLabel").textContent = result.positionLabel;
        document.getElementById("clauseRationale").textContent = result.rationale || '';
        previewDiv.style.display = "block";

        addLog(`Clause generated: ${result.positionLabel}`, "success");

    } catch (error) {
        showError(error.message);
    } finally {
        isProcessing = false;
        btn.classList.remove("loading");
        btn.disabled = false;
    }
}

async function generateNewClause(userPrompt, documentText, documentStructure) {
    // Truncate document if too long
    const maxDocLength = 6000;
    let docContext = documentText;
    if (docContext.length > maxDocLength) {
        docContext = docContext.substring(0, maxDocLength) + "\n...[document truncated]...";
    }

    // Build structure summary
    const structureSummary = documentStructure
        .filter(p => p.style.includes('Heading') || p.text.match(/^\d+\.?\s|^[A-Z]\.\s|^Article|^Section|^Clause/i))
        .map(p => `${p.index}: ${p.text}`)
        .join('\n');

    const systemPrompt = `You are an experienced commercial contract lawyer. Your task is to draft a new clause to add to an existing contract.

DOCUMENT STRUCTURE (paragraph indices and headings):
${structureSummary || 'No clear structure detected'}

FULL DOCUMENT:
${docContext}

YOUR TASK:
1. Draft the requested clause in proper legal language matching the document's style
2. Determine the best location to insert it (after which paragraph index)
3. Explain your positioning rationale briefly

DRAFTING RULES:
- Match the document's existing style, defined terms, and formatting
- Use existing defined terms (capitalized terms) consistently
- Draft professional, enforceable language
- Number the clause appropriately if the document uses numbered clauses

OUTPUT FORMAT (valid JSON only):
{
  "clauseText": "The full text of the new clause",
  "insertAfterIndex": <paragraph index number>,
  "positionLabel": "After [section/clause name]",
  "rationale": "Brief explanation of why this is the best location"
}`;

    const response = await fetch('https://api.openai.com/v1/chat/completions', {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
            'Authorization': `Bearer ${config.apiKey}`
        },
        body: JSON.stringify({
            model: config.selectedModel,
            messages: [
                { role: 'system', content: systemPrompt },
                { role: 'user', content: `Draft this clause: ${userPrompt}` }
            ],
            temperature: 0.2
        })
    });

    if (!response.ok) {
        const error = await response.json().catch(() => ({}));
        throw new Error(error.error?.message || `OpenAI API error: ${response.status}`);
    }

    const data = await response.json();
    const content = data.choices[0].message.content.trim();

    try {
        const parsed = JSON.parse(content);
        return {
            clauseText: parsed.clauseText,
            insertAfterIndex: parsed.insertAfterIndex,
            positionLabel: parsed.positionLabel,
            rationale: parsed.rationale
        };
    } catch (e) {
        // Fallback if JSON parsing fails
        addLog("Warning: Could not parse response, using as plain text", "warning");
        return {
            clauseText: content,
            insertAfterIndex: -1, // End of document
            positionLabel: "End of document",
            rationale: null
        };
    }
}

async function handleInsertClause() {
    if (!pendingClause) {
        showError("No clause to insert");
        return;
    }

    const btn = document.getElementById("insertClauseBtn");

    try {
        btn.classList.add("loading");
        btn.disabled = true;

        await Word.run(async (context) => {
            const body = context.document.body;
            const paragraphs = body.paragraphs;
            paragraphs.load("items");
            await context.sync();

            // Enable Track Changes
            if (Word.ChangeTrackingMode) {
                context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
            }

            let insertLocation;

            if (pendingClause.insertAfterIndex >= 0 && pendingClause.insertAfterIndex < paragraphs.items.length) {
                // Insert after the specified paragraph
                const targetPara = paragraphs.items[pendingClause.insertAfterIndex];
                insertLocation = targetPara.insertParagraph(pendingClause.clauseText, Word.InsertLocation.after);
            } else {
                // Insert at end of document
                insertLocation = body.insertParagraph(pendingClause.clauseText, Word.InsertLocation.end);
            }

            await context.sync();

            // Select the inserted text
            insertLocation.select();
            await context.sync();
        });

        addLog("Clause inserted successfully", "success");

        // Clear the form and preview
        handleDiscardClause();
        document.getElementById("newClausePrompt").value = '';

    } catch (error) {
        showError(`Failed to insert clause: ${error.message}`);
    } finally {
        btn.classList.remove("loading");
        btn.disabled = false;
    }
}

function handleDiscardClause() {
    pendingClause = null;
    document.getElementById("clausePreview").style.display = "none";
    document.getElementById("clauseText").textContent = '';
    document.getElementById("clauseRationale").textContent = '';
}

function saveSettings() {
    const apiKey = document.getElementById("apiKey").value.trim();
    const trackChanges = document.getElementById("trackChangesCheckbox").checked;
    const lineDiff = document.getElementById("lineDiffCheckbox").checked;
    const selectedModel = document.getElementById("modelSelect").value;

    config = {
        apiKey: apiKey,
        selectedModel: selectedModel || config.selectedModel,
        trackChangesEnabled: trackChanges,
        lineDiffEnabled: lineDiff
    };

    try {
        localStorage.setItem('wordAI.config', JSON.stringify(config));
        addLog("Settings saved.", "success");

        // Re-test connection with new settings
        testConnection();
    } catch (e) {
        addLog(`Failed to save settings: ${e.message}`, "error");
    }
}

function updateUIFromConfig() {
    document.getElementById("apiKey").value = config.apiKey;
    document.getElementById("trackChangesCheckbox").checked = config.trackChangesEnabled;
    document.getElementById("lineDiffCheckbox").checked = config.lineDiffEnabled;
}

function toggleSettings() {
    const panel = document.getElementById("settingsContent");
    const toggle = document.getElementById("settingsToggle");
    panel.classList.toggle("active");
    toggle.classList.toggle("active");
}

/**
 * Format plain text response into styled HTML
 * Handles headers, bullet points, numbered lists, and paragraphs
 */
function formatAnswerText(text) {
    // Escape HTML to prevent XSS
    const escapeHtml = (str) => str
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');

    const escaped = escapeHtml(text);
    const lines = escaped.split('\n');
    let html = '';
    let inList = false;
    let listType = null;

    for (let i = 0; i < lines.length; i++) {
        let line = lines[i].trim();
        if (!line) {
            if (inList) {
                html += listType === 'ul' ? '</ul>' : '</ol>';
                inList = false;
                listType = null;
            }
            continue;
        }

        // Check for headers (## or **)
        if (line.startsWith('## ')) {
            if (inList) { html += listType === 'ul' ? '</ul>' : '</ol>'; inList = false; }
            html += `<h4>${line.substring(3)}</h4>`;
        } else if (line.startsWith('**') && line.endsWith('**')) {
            if (inList) { html += listType === 'ul' ? '</ul>' : '</ol>'; inList = false; }
            html += `<h4>${line.substring(2, line.length - 2)}</h4>`;
        }
        // Check for bullet points
        else if (line.startsWith('- ') || line.startsWith('* ')) {
            if (!inList || listType !== 'ul') {
                if (inList) html += '</ol>';
                html += '<ul>';
                inList = true;
                listType = 'ul';
            }
            html += `<li>${line.substring(2)}</li>`;
        }
        // Check for numbered lists
        else if (/^\d+\.\s/.test(line)) {
            if (!inList || listType !== 'ol') {
                if (inList) html += '</ul>';
                html += '<ol>';
                inList = true;
                listType = 'ol';
            }
            html += `<li>${line.replace(/^\d+\.\s/, '')}</li>`;
        }
        // Regular paragraph
        else {
            if (inList) { html += listType === 'ul' ? '</ul>' : '</ol>'; inList = false; }
            // Handle inline bold
            line = line.replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>');
            html += `<p>${line}</p>`;
        }
    }

    if (inList) {
        html += listType === 'ul' ? '</ul>' : '</ol>';
    }

    return html || '<p>No response</p>';
}

async function handleAskQuestion() {
    if (isProcessing) {
        addLog("Already processing a request", "warning");
        return;
    }

    const question = document.getElementById("askQuestion").value.trim();
    if (!question) {
        showError("Please enter a question");
        return;
    }

    if (!config.apiKey) {
        showError("Please enter your OpenAI API key in Settings.");
        return;
    }

    const btn = document.getElementById("askBtn");

    try {
        isProcessing = true;
        btn.classList.add("loading");
        btn.disabled = true;
        clearError();

        // Get document context (only on first question or if chat was cleared)
        // Always use full document for context, but note selection if present
        if (chatHistory.length === 0 || !chatDocumentContext) {
            chatSelectedText = null; // Reset selection on new chat
            await Word.run(async (context) => {
                const selection = context.document.getSelection();
                const body = context.document.body;
                selection.load("text");
                body.load("text");
                await context.sync();

                // Always use full document as context
                chatDocumentContext = body.text;

                // Note if there's a selection for focus
                if (selection.text && selection.text.trim() && selection.text.trim() !== body.text.trim()) {
                    chatSelectedText = selection.text.trim();
                    addLog(`Using full document (${chatDocumentContext.length} chars) with selection focus (${chatSelectedText.length} chars)`, "info");
                } else {
                    addLog(`Using full document (${chatDocumentContext.length} chars)`, "info");
                }
            });

            if (!chatDocumentContext.trim()) {
                throw new Error("No text found in document");
            }

            // Truncate if too long
            const maxContext = 8000;
            if (chatDocumentContext.length > maxContext) {
                chatDocumentContext = chatDocumentContext.substring(0, maxContext) + "...[truncated]";
            }
        }

        // Add user message to history and render
        chatHistory.push({ role: 'user', content: question });
        renderChatHistory();

        // Clear input immediately
        document.getElementById("askQuestion").value = "";

        addLog("Asking question...", "info");

        // Build messages array with full conversation history
        // Include selection focus in system prompt if present
        let systemContent = `You are a legal contract analyst. Answer questions about the provided contract text. Be concise and specific. If something is not in the text, say so.

CONTRACT TEXT:
${chatDocumentContext}`;

        if (chatSelectedText) {
            systemContent += `

---
USER'S SELECTED TEXT (focus area):
The user has selected the following portion of the document. While you should consider the entire document context when answering, pay particular attention to this selection as it may be the focus of their question:

${chatSelectedText}
---`;
        }

        const messages = [
            {
                role: 'system',
                content: systemContent
            },
            ...chatHistory
        ];

        const response = await fetch('https://api.openai.com/v1/chat/completions', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${config.apiKey}`
            },
            body: JSON.stringify({
                model: config.selectedModel,
                messages: messages,
                temperature: 0.3
            })
        });

        if (!response.ok) {
            const error = await response.json().catch(() => ({}));
            throw new Error(error.error?.message || `OpenAI API error: ${response.status}`);
        }

        const data = await response.json();
        const answer = data.choices[0].message.content.trim();

        // Add assistant response to history and render
        chatHistory.push({ role: 'assistant', content: answer });
        renderChatHistory();

        addLog("Answer received", "success");

    } catch (error) {
        showError(error.message);
        // Remove the failed user message from history
        if (chatHistory.length > 0 && chatHistory[chatHistory.length - 1].role === 'user') {
            chatHistory.pop();
            renderChatHistory();
        }
    } finally {
        isProcessing = false;
        btn.classList.remove("loading");
        btn.disabled = false;
    }
}

function renderChatHistory() {
    const container = document.getElementById('chatHistory');
    if (!container) return;

    if (chatHistory.length === 0) {
        container.innerHTML = '';
        return;
    }

    container.innerHTML = chatHistory.map(msg => {
        const labelText = msg.role === 'user' ? 'You' : 'Assistant';
        const content = msg.role === 'assistant' ? formatAnswerText(msg.content) : escapeHtml(msg.content);
        return `
            <div class="chat-message ${msg.role}">
                <div class="chat-message-label">${labelText}</div>
                <div class="chat-message-content">${content}</div>
            </div>
        `;
    }).join('');

    // Scroll to bottom
    container.scrollTop = container.scrollHeight;
}

function escapeHtml(text) {
    return text
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/\n/g, '<br>');
}

function clearChatHistory() {
    chatHistory = [];
    chatDocumentContext = null;
    chatSelectedText = null;
    renderChatHistory();
    addLog("Chat cleared", "info");
}

function handlePresetClick(presetKey, clickedChip) {
    const preset = TONE_PRESETS[presetKey];
    if (preset) {
        document.getElementById('promptTextarea').value = preset;
        // Update active state on chips
        document.querySelectorAll('.chip').forEach(c => c.classList.remove('active'));
        if (clickedChip) clickedChip.classList.add('active');
        addLog(`Position: ${presetKey}`, "info");
    }
}

// ============================================================================
// CONNECTION & MODEL MANAGEMENT
// ============================================================================

async function testConnection() {
    const indicator = document.getElementById("statusIndicator");
    const statusText = document.getElementById("statusText");

    indicator.className = "status-indicator";

    if (!config.apiKey) {
        indicator.classList.add("error");
        statusText.textContent = "No API Key";
        populateModels([]); // Show default models
        return;
    }

    statusText.textContent = "Connecting...";

    try {
        const response = await fetch('https://api.openai.com/v1/models', {
            method: 'GET',
            headers: {
                'Authorization': `Bearer ${config.apiKey}`
            }
        });

        if (response.ok) {
            const data = await response.json();
            indicator.classList.add("connected");
            statusText.textContent = "Connected";
            addLog(`Connected to OpenAI! Found ${data.data.length} models.`, "success");
            populateModels(data.data);
        } else if (response.status === 401) {
            throw new Error('Invalid API key');
        } else {
            throw new Error(`HTTP ${response.status}`);
        }
    } catch (error) {
        indicator.classList.add("error");
        statusText.textContent = "Connection Error";
        addLog(`Connection failed: ${error.message}`, "error");
    }
}

function populateModels(models) {
    const select = document.getElementById("modelSelect");
    select.innerHTML = '';

    // Filter to GPT models only and sort
    const gptModels = models
        .filter(m => m.id && m.id.startsWith('gpt-'))
        .map(m => m.id)
        .sort()
        .reverse(); // Newest first

    // If no models or no GPT models, show defaults
    if (gptModels.length === 0) {
        ['gpt-4o-mini', 'gpt-4o', 'gpt-4-turbo', 'gpt-4', 'gpt-3.5-turbo'].forEach(modelId => {
            const option = document.createElement('option');
            option.value = modelId;
            option.textContent = modelId;
            if (modelId === config.selectedModel) {
                option.selected = true;
            }
            select.appendChild(option);
        });
        return;
    }

    gptModels.forEach(modelId => {
        const option = document.createElement('option');
        option.value = modelId;
        option.textContent = modelId;
        if (modelId === config.selectedModel) {
            option.selected = true;
        }
        select.appendChild(option);
    });

    // Ensure selected model is valid
    if (!gptModels.includes(config.selectedModel)) {
        config.selectedModel = gptModels.find(m => m.includes('gpt-4o')) || gptModels[0];
        select.value = config.selectedModel;
    }
}

// ============================================================================
// LLM INTEGRATION
// ============================================================================

async function sendPromptToLLM(prompt, selection, documentContext = null) {
    // If prompt contains {selection}, replace it; otherwise append the selection
    let fullPrompt;
    if (prompt.includes('{selection}')) {
        fullPrompt = prompt.replace(/{selection}/g, selection);
    } else {
        fullPrompt = `${prompt}\n\nCLAUSE TO REVISE:\n${selection}`;
    }

    addLog(`Sending to OpenAI (model: ${config.selectedModel})...`, "info");

    // Build document context section if available
    let documentContextSection = '';
    if (documentContext) {
        // Truncate if too long, but prioritize definitions section
        const maxContextLength = 12000;
        let contextToUse = documentContext;
        if (contextToUse.length > maxContextLength) {
            contextToUse = contextToUse.substring(0, maxContextLength) + "\n...[document truncated]...";
        }
        documentContextSection = `

FULL AGREEMENT CONTEXT:
The clause you are revising is part of a larger agreement. Use this context to:
- Identify and use defined terms correctly (capitalized terms like "Agreement", "Services", "Confidential Information", party names)
- Understand the clause structure and numbering scheme
- Add cross-references to related clauses where appropriate (e.g., "subject to Clause X", "as defined in Clause Y")
- Maintain consistency with the agreement's drafting style and tone

AGREEMENT TEXT:
${contextToUse}

---
END OF AGREEMENT CONTEXT
---`;
    }

    const systemPrompt = `You are an experienced commercial contract lawyer drafting amendments. You do not passively follow instructions - you translate them into proper legal drafting that would appear in a real commercial agreement.
${documentContextSection}

YOUR ROLE:
When the user gives an instruction (even a vague one like "make this better" or "add a cap"), you must:
1. Understand the commercial intent behind the instruction
2. Review the full agreement context to identify relevant defined terms, related clauses, and cross-reference opportunities
3. Draft the amendment as it would actually appear in a professional contract
4. Use proper legal conventions, structure, and language for this type of clause

LEVERAGING DOCUMENT CONTEXT:
- DEFINED TERMS: Identify all defined terms from the agreement (capitalized terms) and use them consistently. Never introduce new variations.
- CROSS-REFERENCES: Where appropriate, add references to related clauses (e.g., "Notwithstanding Clause 8.1", "subject to the limitations in Clause 12", "as defined in Clause 1.1")
- PARTY NAMES: Use the exact party names/defined terms from the agreement (e.g., "Supplier", "Customer", "Provider", "Client")
- STRUCTURE: Match the numbering style and clause structure of the existing agreement
- RELATED PROVISIONS: Consider how your revision interacts with other clauses (indemnities, limitations, termination, etc.)

FORMATTING CONVENTIONS - CRITICAL:
You MUST match the exact formatting conventions used in the agreement:
- NUMBERING: Match the numbering scheme exactly (e.g., "8.1", "8.1.1", "(a)", "(i)", "Article 8")
- PUNCTUATION: Match semicolons vs periods at end of list items, use of colons before lists
- LIST STYLE: Match whether lists use "(a), (b), (c)" or "(i), (ii), (iii)" or "a., b., c." or bullets
- CAPITALIZATION: Match patterns (e.g., "shall" vs "Shall", "agreement" vs "Agreement" when not a defined term)
- SENTENCE STRUCTURE: Match whether clauses use "shall" or "will" or "must" for obligations
- INDENTATION: Preserve indentation patterns for sub-clauses
- CONJUNCTIONS: Match "and/or" usage, Oxford comma patterns
- SPACING: Match spacing conventions (e.g., spaces around slashes, em-dashes)
- DEFINED TERM STYLE: Match how new terms are introduced (e.g., "(the "Term")" vs "("Term")" vs "(hereinafter "Term")")

If the agreement uses "8.1(a)" style, do NOT use "8.1.1" style. If it uses semicolons after list items, do NOT use periods.

YOU KNOW WHAT GOOD CLAUSES LOOK LIKE:
- Liability caps: "The total aggregate liability of [Party] under this Agreement shall not exceed [X] times the fees paid or payable in the [12] months preceding the claim."
- Carve-outs: "The limitations in this clause shall not apply to: (a) [Party's] indemnification obligations; (b) breaches of confidentiality; (c) gross negligence or willful misconduct."
- Warranties: "[Party] warrants that the Services will be performed in accordance with the applicable Statement of Work and in a professional manner consistent with industry standards."
- Termination: "Either party may terminate this Agreement for convenience upon [90] days' prior written notice to the other party."
- IP: "All Intellectual Property Rights in the Deliverables shall vest in [Party] upon payment in full."

THREE-POSITION FRAMEWORK:

PROVIDER-FAVORABLE:
- Liability: Cap at 3-6 months fees, only willful misconduct carve-outs, exclude all consequential damages
- IP: Provider retains all ownership, limited non-transferable license to client
- Payment: 50% upfront, net 15 days, pay now dispute later
- SLAs: 95% uptime, best efforts response, service credits max 10%
- Warranties: Professional manner only, all other warranties disclaimed, 30-day period

BALANCED:
- Liability: Cap at 12 months fees, carve-outs for gross negligence/data breaches/IP, consequential excluded except carve-outs
- IP: Each party retains background IP, client owns client-specific deliverables, provider owns generic tools
- Payment: Milestone-based with 20% holdback, net 30 days, good faith dispute withholding
- SLAs: 99% uptime, tiered response times, credits up to 25%, termination for persistent failure
- Warranties: Meet specifications and industry standards, 90 days with cure opportunity

CLIENT-FAVORABLE:
- Liability: Cap at 24 months or unlimited for certain breaches, all damages recoverable
- IP: Client owns all work product, perpetual irrevocable license, source code escrow
- Payment: Payment on acceptance, net 60 days, withholding for any defect
- SLAs: 99.9% uptime, guaranteed response with penalties, credits up to 100%, immediate termination rights
- Warranties: Achieve business objectives, full implied warranties, 12+ months

DRAFTING APPROACH:
- Write like an experienced contract lawyer, not a text editor
- If user says "add a liability cap", draft a complete, proper liability cap clause
- If user says "soften this", know what softening language looks like ("reasonable efforts", "material breach", qualifiers)
- If user says "make more favorable", know what levers to pull for this clause type
- Match the drafting style and formality of the original clause and agreement

EDITING RULES:
1. Draft proper legal language - do not just insert the user's words verbatim
2. Do NOT substitute synonyms in unchanged text (keep "shall" as "shall", "will" as "will")
3. Do NOT correct typos, grammar, or punctuation in unchanged portions
4. If change affects multiple parts of a sentence, rewrite that entire sentence cleanly
5. Leave unaffected sentences exactly as they appear

EXPLANATION (for counterparty):
Write as if speaking to the counterparty. Purpose:
- Clarify rationale behind the change
- Demonstrate the position is reasonable/market-standard
- Reference industry practice where applicable
One or two sentences. Constructive, not adversarial.

OUTPUT FORMAT (valid JSON only, no markdown):
{"revisedText": "the amended clause", "explanation": "rationale for counterparty, or null if minor", "suggestions": "other issues noticed but not changed, or null"}`;

    // Add prior art examples if available
    const priorArtSection = buildPriorArtPromptSection();
    const fullSystemPrompt = systemPrompt + priorArtSection;

    const response = await fetch('https://api.openai.com/v1/chat/completions', {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
            'Authorization': `Bearer ${config.apiKey}`
        },
        body: JSON.stringify({
            model: config.selectedModel,
            messages: [
                { role: 'system', content: fullSystemPrompt },
                { role: 'user', content: fullPrompt }
            ],
            temperature: 0
        })
    });

    if (!response.ok) {
        const error = await response.json().catch(() => ({}));
        throw new Error(error.error?.message || `OpenAI API error: ${response.status}`);
    }

    const data = await response.json();
    const content = data.choices[0].message.content.trim();

    // Parse JSON response
    try {
        const parsed = JSON.parse(content);
        return {
            revisedText: parsed.revisedText,
            explanation: parsed.explanation,
            suggestions: parsed.suggestions
        };
    } catch (e) {
        // Fallback if JSON parsing fails
        addLog("Warning: Could not parse response, using as plain text", "warning");
        return { revisedText: content, explanation: null, suggestions: null };
    }
}

async function handleReviewSelection() {
    if (isProcessing) {
        addLog("Already processing a request", "warning");
        return;
    }

    // Use balanced position as default if no prompt specified
    let promptText = document.getElementById("promptTextarea").value.trim();
    if (!promptText) {
        promptText = TONE_PRESETS.balanced;
        addLog("Using balanced position (no prompt specified)", "info");
    }

    if (!config.apiKey) {
        showError("Please enter your OpenAI API key in Settings.");
        return;
    }

    const btn = document.getElementById("reviewBtn");

    try {
        isProcessing = true;
        btn.classList.add("loading");
        btn.disabled = true;

        // 1. Get Selection and Full Document Context
        clearError();
        let selectionText = "";
        let fullDocumentText = "";
        await Word.run(async (context) => {
            const selection = context.document.getSelection();
            const body = context.document.body;
            selection.load("text");
            body.load("text");
            await context.sync();

            if (!selection.text || !selection.text.trim()) {
                throw new Error("Please select some text in the document first.");
            }

            if (selection.text.length > MAX_SELECTION_CHARS) {
                throw new Error(`Selection is too long (${selection.text.length} chars). Please select a shorter passage (max ~2500 words).`);
            }

            selectionText = selection.text;
            fullDocumentText = body.text;
        });

        addLog(`Processing selection (${selectionText.length} chars) with document context...`, "info");

        // Store original text and document context for later use
        redraftOriginalText = selectionText;
        redraftDocumentContext = fullDocumentText;

        // Initialize redraft history with the instruction
        redraftHistory = [{ role: 'user', content: promptText }];

        // 2. Call LLM with full document context
        const llmResponse = await sendPromptToLLM(promptText, selectionText, fullDocumentText);
        redraftCurrentText = llmResponse.revisedText;
        redraftExplanation = llmResponse.explanation;

        // Add assistant response to history
        redraftHistory.push({ role: 'assistant', content: JSON.stringify(llmResponse) });

        addLog("Draft ready for review", "success");

        // Show preview instead of applying immediately
        showRedraftPreview();

        // Clear the prompt field and reset chips
        document.getElementById("promptTextarea").value = '';
        document.querySelectorAll('.chip').forEach(c => c.classList.remove('active'));

    } catch (error) {
        showError(error.message);
    } finally {
        isProcessing = false;
        btn.classList.remove("loading");
        btn.disabled = false;
    }
}

function showRedraftPreview() {
    const previewDiv = document.getElementById("redraftPreview");
    document.getElementById("redraftText").value = redraftCurrentText;
    document.getElementById("refinePrompt").value = '';
    previewDiv.style.display = "block";
}

function handleDiscardRedraft() {
    redraftHistory = [];
    redraftOriginalText = null;
    redraftCurrentText = null;
    redraftExplanation = null;
    redraftDocumentContext = null;
    document.getElementById("redraftPreview").style.display = "none";
    addLog("Redraft discarded", "info");
}

async function handleRefineRedraft() {
    if (isProcessing) {
        addLog("Already processing a request", "warning");
        return;
    }

    const refinePrompt = document.getElementById("refinePrompt").value.trim();
    if (!refinePrompt) {
        showError("Please enter refinement instructions");
        return;
    }

    if (!redraftOriginalText) {
        showError("No draft to refine");
        return;
    }

    // Get current text from textarea (may have been manually edited)
    const currentDraft = document.getElementById("redraftText").value.trim();
    if (!currentDraft) {
        showError("Draft text is empty");
        return;
    }

    const btn = document.getElementById("refineBtn");

    try {
        isProcessing = true;
        btn.classList.add("loading");
        btn.disabled = true;
        clearError();

        // Add refinement request to history
        redraftHistory.push({ role: 'user', content: refinePrompt });

        addLog("Refining draft...", "info");

        // Call LLM with refinement context (using current edited text and document context)
        const llmResponse = await sendRefinePromptToLLM(refinePrompt, redraftOriginalText, currentDraft, redraftDocumentContext);
        redraftCurrentText = llmResponse.revisedText;
        redraftExplanation = llmResponse.explanation;

        // Add response to history
        redraftHistory.push({ role: 'assistant', content: JSON.stringify(llmResponse) });

        // Update preview
        showRedraftPreview();
        addLog("Draft refined", "success");

    } catch (error) {
        showError(error.message);
        // Remove failed refinement from history
        if (redraftHistory.length > 0 && redraftHistory[redraftHistory.length - 1].role === 'user') {
            redraftHistory.pop();
        }
    } finally {
        isProcessing = false;
        btn.classList.remove("loading");
        btn.disabled = false;
    }
}

async function sendRefinePromptToLLM(refinePrompt, originalText, currentDraft, documentContext = null) {
    // Build document context section if available
    let documentContextSection = '';
    if (documentContext) {
        const maxContextLength = 12000;
        let contextToUse = documentContext;
        if (contextToUse.length > maxContextLength) {
            contextToUse = contextToUse.substring(0, maxContextLength) + "\n...[document truncated]...";
        }
        documentContextSection = `

FULL AGREEMENT CONTEXT (for reference - use defined terms, add cross-references where appropriate):
${contextToUse}

---
END OF AGREEMENT CONTEXT
---`;
    }

    const systemPrompt = `You are refining a contract clause revision. The user will provide feedback on the current draft.
${documentContextSection}

ORIGINAL CLAUSE:
${originalText}

CURRENT DRAFT:
${currentDraft}

Apply the user's refinement request to improve the draft. Maintain proper legal language and the document's style.
- Use defined terms from the agreement consistently
- Add cross-references to related clauses where appropriate
- Match the drafting style of the agreement
- CRITICAL: Match ALL formatting conventions exactly (numbering scheme, list style, punctuation, capitalization patterns, "shall" vs "will", etc.)

OUTPUT FORMAT (valid JSON only):
{"revisedText": "the refined clause", "explanation": "what changed and why, or null if minor", "suggestions": null}`;

    const response = await fetch('https://api.openai.com/v1/chat/completions', {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
            'Authorization': `Bearer ${config.apiKey}`
        },
        body: JSON.stringify({
            model: config.selectedModel,
            messages: [
                { role: 'system', content: systemPrompt },
                { role: 'user', content: refinePrompt }
            ],
            temperature: 0
        })
    });

    if (!response.ok) {
        const error = await response.json().catch(() => ({}));
        throw new Error(error.error?.message || `OpenAI API error: ${response.status}`);
    }

    const data = await response.json();
    const content = data.choices[0].message.content.trim();

    try {
        return JSON.parse(content);
    } catch (e) {
        return { revisedText: content, explanation: null, suggestions: null };
    }
}

async function handleApplyRedraft() {
    if (!redraftOriginalText) {
        showError("No draft to apply");
        return;
    }

    // Get the current text from the editable textarea (may have been manually edited)
    const finalText = document.getElementById("redraftText").value.trim();
    if (!finalText) {
        showError("Draft text is empty");
        return;
    }

    const btn = document.getElementById("applyRedraftBtn");

    try {
        isProcessing = true;
        btn.classList.add("loading");
        btn.disabled = true;

        addLog("Applying changes...", "info");

        await Word.run(async (context) => {
            const selection = context.document.getSelection();

            // Enable Track Changes
            if (Word.ChangeTrackingMode) {
                context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
            }

            if (config.lineDiffEnabled) {
                await applySentenceDiffStrategy(context, selection, redraftOriginalText, finalText, addLog);
            } else {
                await applyTokenMapStrategy(context, selection, redraftOriginalText, finalText, addLog);
            }

            if (Word.ChangeTrackingMode) {
                context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
                await context.sync();
            }
        });

        // Add comment if enabled
        const addComment = document.getElementById("addCommentCheckbox").checked;
        if (addComment && redraftExplanation) {
            try {
                await Word.run(async (context) => {
                    const selection = context.document.getSelection();
                    selection.insertComment(redraftExplanation);
                    await context.sync();
                });
                addLog("Comment added", "info");
            } catch (commentError) {
                addLog("Note: Could not add comment", "warning");
            }
        }

        addLog("Changes applied successfully", "success");

        // Clear redraft state
        handleDiscardRedraft();

    } catch (error) {
        showError(error.message);
    } finally {
        isProcessing = false;
        btn.classList.remove("loading");
        btn.disabled = false;
    }
}

// ============================================================================
// VERIFICATION SCRIPT
// ============================================================================

async function runVerification() {
    const btn = document.getElementById("runVerificationBtn");

    try {
        btn.classList.add("loading");
        btn.disabled = true;
        addLog("Loading verification script...", "info");

        const module = await import('../scripts/verify-word-api.js');
        await module.runAllVerifications(addLog);

    } catch (error) {
        addLog(`Verification Error: ${error.message}`, "error");
        console.error(error);
    } finally {
        btn.classList.remove("loading");
        btn.disabled = false;
    }
}

// ============================================================================
// LOGGING
// ============================================================================

function addLog(message, type = "info") {
    const logsDiv = document.getElementById("logs");
    const entry = document.createElement("div");
    const timestamp = new Date().toLocaleTimeString();

    entry.className = `log-${type}`;
    entry.textContent = `[${timestamp}] ${message}`;

    logsDiv.appendChild(entry);
    logsDiv.scrollTop = logsDiv.scrollHeight;

    console.log(`[${type.toUpperCase()}] ${message}`);

    // Send to server log (best effort)
    fetch('/log', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ message, type, timestamp: new Date().toISOString() })
    }).catch(() => { });
}

function clearLogs() {
    document.getElementById("logs").innerHTML = "";
}
