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

let prompts = [];
let isProcessing = false;

// Tone presets
const TONE_PRESETS = {
    favorable: "Amend this clause to better protect our client's interests while remaining commercially reasonable. Focus on risk allocation, liability, and obligations.",
    soften: "Reduce absolute or rigid language in this clause. Replace definitive terms with qualified ones (e.g., 'best efforts' instead of 'shall ensure'). Keep the commercial intent intact.",
    market: "Adjust this clause to reflect common market practice. Remove any unusual or one-sided provisions. The result should be what a typical negotiation would produce.",
    plain: "Simplify complex legal language where it obscures meaning. Keep the legal effect identical but make it easier for a non-lawyer to understand."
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
    // Load saved settings and prompts
    loadSettings();
    loadPrompts();

    // Setup event listeners
    document.getElementById("reviewBtn").onclick = handleReviewSelection;
    document.getElementById("saveSettingsBtn").onclick = saveSettings;
    document.getElementById("clearLogsBtn").onclick = clearLogs;
    document.getElementById("settingsToggle").onclick = toggleSettings;
    document.getElementById("runVerificationBtn").onclick = runVerification;

    // Prompt management
    document.getElementById("promptSelect").onchange = handlePromptSelect;
    document.getElementById("savePromptBtn").onclick = showSavePromptModal;
    document.getElementById("deletePromptBtn").onclick = handleDeletePrompt;
    document.getElementById("resetPromptBtn").onclick = handleResetPrompt;
    document.getElementById("savePromptConfirmBtn").onclick = handleSavePrompt;
    document.getElementById("savePromptCancelBtn").onclick = hideSavePromptModal;

    // Preset button handlers
    document.querySelectorAll('.btn-preset').forEach(btn => {
        btn.onclick = () => handlePresetClick(btn.dataset.preset);
    });

    // Submit on Enter (Shift+Enter for newline)
    document.getElementById("promptTextarea").onkeydown = (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            handleReviewSelection();
        }
    };

    // Ask section
    document.getElementById("askToggle").onclick = toggleAskSection;
    document.getElementById("askBtn").onclick = handleAskQuestion;
    document.getElementById("askQuestion").onkeydown = (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            handleAskQuestion();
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
    const content = document.getElementById("settingsContent");
    const header = document.getElementById("settingsToggle");
    content.classList.toggle("active");
    header.classList.toggle("active");
}

function toggleAskSection() {
    const content = document.getElementById("askContent");
    const header = document.getElementById("askToggle");
    content.classList.toggle("active");
    header.classList.toggle("active");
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
    const answerDiv = document.getElementById("askAnswer");

    try {
        isProcessing = true;
        btn.classList.add("loading");
        btn.disabled = true;
        clearError();
        answerDiv.style.display = "none";

        // Get selection or full document
        let contextText = "";
        await Word.run(async (context) => {
            const selection = context.document.getSelection();
            selection.load("text");
            await context.sync();

            if (selection.text && selection.text.trim()) {
                contextText = selection.text;
                addLog(`Using selected text (${contextText.length} chars)`, "info");
            } else {
                // Get full document body
                const body = context.document.body;
                body.load("text");
                await context.sync();
                contextText = body.text;
                addLog(`Using full document (${contextText.length} chars)`, "info");
            }
        });

        if (!contextText.trim()) {
            throw new Error("No text found in document");
        }

        // Truncate if too long
        const maxContext = 8000;
        if (contextText.length > maxContext) {
            contextText = contextText.substring(0, maxContext) + "...[truncated]";
        }

        addLog("Asking question...", "info");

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
                        content: 'You are a legal contract analyst. Answer questions about the provided contract text. Be concise and specific. If something is not in the text, say so.'
                    },
                    {
                        role: 'user',
                        content: `Contract text:\n${contextText}\n\nQuestion: ${question}`
                    }
                ],
                temperature: 0.3
            })
        });

        if (!response.ok) {
            const error = await response.json().catch(() => ({}));
            throw new Error(error.error?.message || `OpenAI API error: ${response.status}`);
        }

        const data = await response.json();
        const answer = data.choices[0].message.content.trim();

        answerDiv.textContent = answer;
        answerDiv.style.display = "block";
        addLog("Answer received", "success");

        // Clear question
        document.getElementById("askQuestion").value = "";

    } catch (error) {
        showError(error.message);
    } finally {
        isProcessing = false;
        btn.classList.remove("loading");
        btn.disabled = false;
    }
}

function handlePresetClick(presetKey) {
    const preset = TONE_PRESETS[presetKey];
    if (preset) {
        document.getElementById('promptTextarea').value = preset;
        addLog(`Loaded preset: ${presetKey}`, "info");
    }
}

// ============================================================================
// PROMPT MANAGEMENT
// ============================================================================

function initializeDefaultPrompts() {
    return [
        {
            id: 'legal-review',
            name: 'Legal Review',
            template: 'Review and improve the following contract text for legal issues, ambiguities, and risks. Return ONLY the revised text with no explanations, commentary, or introductory phrases:\n\n{selection}',
            description: 'Comprehensive legal review of contract text'
        },
        {
            id: 'plain-english',
            name: 'Plain English',
            template: 'Rewrite the following legal text in plain, simple English while maintaining legal accuracy. Return ONLY the rewritten text with no explanations, commentary, or introductory phrases:\n\n{selection}',
            description: 'Convert legal jargon to plain language'
        }
    ];
}

async function loadPrompts() {
    try {
        // Try to fetch from server
        const response = await fetch('/api/prompts', {
            method: 'GET',
            headers: { 'Accept': 'application/json' }
        });

        if (response.ok) {
            prompts = await response.json();
            addLog(`Loaded ${prompts.length} prompts from server`, "info");
        } else {
            throw new Error(`Server returned ${response.status}`);
        }
    } catch (error) {
        // Fallback to localStorage or defaults
        const saved = localStorage.getItem('wordAI.prompts');
        if (saved) {
            prompts = JSON.parse(saved);
        } else {
            prompts = initializeDefaultPrompts();
        }
    }
    renderPrompts();
}

function renderPrompts() {
    const select = document.getElementById('promptSelect');
    const currentValue = select.value;

    select.innerHTML = '<option value="">Select a prompt...</option>';

    prompts.forEach(prompt => {
        const option = document.createElement('option');
        option.value = prompt.id;
        option.textContent = prompt.name;
        if (prompt.description) {
            option.title = prompt.description;
        }
        select.appendChild(option);
    });

    if (currentValue) {
        select.value = currentValue;
    }
}

function handlePromptSelect(e) {
    const promptId = e.target.value;
    if (!promptId) return;

    const prompt = prompts.find(p => p.id === promptId);
    if (prompt) {
        document.getElementById('promptTextarea').value = prompt.template;
        addLog(`Loaded prompt: ${prompt.name}`, "info");
    }
}

function showSavePromptModal() {
    document.getElementById('savePromptModal').classList.add('active');
    document.getElementById('promptName').value = '';
    document.getElementById('promptDescription').value = '';
    document.getElementById('promptName').focus();
}

function hideSavePromptModal() {
    document.getElementById('savePromptModal').classList.remove('active');
}

async function handleSavePrompt() {
    const name = document.getElementById('promptName').value.trim();
    const description = document.getElementById('promptDescription').value.trim();
    const template = document.getElementById('promptTextarea').value.trim();

    if (!name) {
        addLog('Please enter a prompt name', "warning");
        return;
    }

    if (!template) {
        addLog('Prompt template cannot be empty', "warning");
        return;
    }

    const id = name.toLowerCase().replace(/\s+/g, '-');
    const newPrompt = { id, name, template, description };

    // Update local array
    const existingIndex = prompts.findIndex(p => p.id === id);
    if (existingIndex !== -1) {
        prompts[existingIndex] = newPrompt;
    } else {
        prompts.push(newPrompt);
    }

    // Save to localStorage
    try {
        localStorage.setItem('wordAI.prompts', JSON.stringify(prompts));
        addLog(`Prompt saved: ${name}`, "success");
    } catch (e) {
        addLog(`Failed to save prompt: ${e.message}`, "error");
    }

    renderPrompts();
    hideSavePromptModal();

    document.getElementById('promptSelect').value = id;
}

function handleDeletePrompt() {
    const promptId = document.getElementById('promptSelect').value;
    if (!promptId) {
        addLog('No prompt selected', "warning");
        return;
    }

    const prompt = prompts.find(p => p.id === promptId);
    if (!prompt) return;

    if (confirm(`Delete prompt "${prompt.name}"?`)) {
        prompts = prompts.filter(p => p.id !== promptId);

        try {
            localStorage.setItem('wordAI.prompts', JSON.stringify(prompts));
            addLog(`Prompt deleted: ${prompt.name}`, "success");
        } catch (e) {
            addLog(`Failed to delete prompt: ${e.message}`, "error");
        }

        renderPrompts();
        document.getElementById('promptTextarea').value = '';
    }
}

function handleResetPrompt() {
    document.getElementById('promptTextarea').value = '';
    document.getElementById('promptSelect').value = '';
    addLog('Prompt cleared', "info");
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

async function sendPromptToLLM(prompt, selection) {
    // If prompt contains {selection}, replace it; otherwise append the selection
    let fullPrompt;
    if (prompt.includes('{selection}')) {
        fullPrompt = prompt.replace(/{selection}/g, selection);
    } else {
        fullPrompt = `${prompt}\n\nText to revise:\n${selection}`;
    }

    addLog(`Sending to OpenAI (model: ${config.selectedModel})...`, "info");

    const systemPrompt = `You are a legal contract negotiator reviewing clauses on behalf of a party. Your role is to propose reasonable, commercially balanced amendments that protect your client's interests while remaining acceptable to the counterparty.

PURPOSE:
You are helping a lawyer review and amend contract clauses. The goal is to achieve a fair, market-standard position - not to win at all costs. Amendments should be defensible and reasonable.

DRAFTING APPROACH:
- Use market-standard legal language that would be familiar to any commercial lawyer
- Propose changes that a reasonable counterparty would likely accept
- Avoid aggressive, one-sided, or unusual positions unless specifically requested
- When adding new language, integrate it naturally with the existing clause structure

DEFINED TERMS AND REFERENCES:
- Preserve all defined terms exactly as they appear (e.g., "Supplier", "Customer", "Confidential Information")
- When adding new language, use existing defined terms from the clause - do not introduce variations
- Maintain correct capitalization for defined terms (capitalized = defined term, lowercase = general meaning)
- Preserve cross-references to other clauses, schedules, or exhibits exactly as written
- If the clause references a specific party (e.g., "the Supplier"), continue using that exact term

STRICT EDITING RULES:
1. Change ONLY what is necessary to implement the requested amendment
2. Do NOT substitute synonyms (keep "shall" as "shall", "will" as "will", etc.)
3. Do NOT correct typos, grammar, spelling, or punctuation - leave errors as they are
4. Do NOT improve style, readability, or formatting
5. Do NOT add anything beyond what was requested
6. If the change affects multiple parts of a sentence, rewrite that entire sentence cleanly
7. Leave all other sentences exactly as they appear in the original

EXPLANATION (for counterparty):
When providing an explanation, write it as if speaking directly to the counterparty. The purpose is to:
- Clarify the rationale behind the change
- Demonstrate that the position is reasonable and market-standard
- Make it easy for the counterparty to accept
Keep it to one sentence. Be constructive, not adversarial.

OUTPUT FORMAT (valid JSON only, no markdown):
{"revisedText": "the amended clause", "explanation": "rationale for counterparty showing this is reasonable, or null if minor change", "suggestions": "other substantive issues noticed but not changed, or null"}`;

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

    // Use market-standard as default if no prompt specified
    let promptText = document.getElementById("promptTextarea").value.trim();
    if (!promptText) {
        promptText = TONE_PRESETS.market;
        addLog("Using market-standard rewrite (no prompt specified)", "info");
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

        // 1. Get Selection
        clearError(); // Clear any previous errors
        let selectionText = "";
        await Word.run(async (context) => {
            const selection = context.document.getSelection();
            selection.load("text");
            await context.sync();

            if (!selection.text || !selection.text.trim()) {
                throw new Error("Please select some text in the document first.");
            }

            // Validate selection length
            if (selection.text.length > MAX_SELECTION_CHARS) {
                throw new Error(`Selection is too long (${selection.text.length} chars). Please select a shorter passage (max ~2500 words).`);
            }

            selectionText = selection.text;
        });

        addLog(`Processing selection (${selectionText.length} chars)...`, "info");

        // 2. Call LLM
        const llmResponse = await sendPromptToLLM(promptText, selectionText);
        const revisedText = llmResponse.revisedText;
        const explanation = llmResponse.explanation;
        const suggestions = llmResponse.suggestions;

        addLog("✅ LLM Response received", "success");

        // 3. Apply Diff Logic with Track Changes ON
        addLog("Applying changes...", "info");

        await Word.run(async (context) => {
            // Re-get the selection to ensure we have a valid range
            const selection = context.document.getSelection();

            // Enable Track Changes before applying changes
            if (Word.ChangeTrackingMode) {
                context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
            }

            if (config.lineDiffEnabled) {
                await applySentenceDiffStrategy(context, selection, selectionText, revisedText, addLog);
            } else {
                await applyTokenMapStrategy(context, selection, selectionText, revisedText, addLog);
            }

            // Ensure Track Changes stays ON after applying changes
            if (Word.ChangeTrackingMode) {
                context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
                await context.sync();
            }
        });

        // Add explanatory comment if checkbox is checked
        const addComment = document.getElementById("addCommentCheckbox").checked;
        if (addComment && explanation) {
            try {
                await Word.run(async (context) => {
                    const selection = context.document.getSelection();
                    selection.insertComment(explanation);
                    await context.sync();
                });
                addLog("💬 Comment added", "info");
            } catch (commentError) {
                addLog("Note: Could not add comment", "warning");
            }
        }

        // Display suggestions if any
        if (suggestions) {
            addLog(`💡 Suggestions: ${suggestions}`, "info");
        }

        addLog("✅ Changes applied successfully", "success");

        // Clear the prompt field after successful application
        document.getElementById("promptTextarea").value = '';
        document.getElementById("promptSelect").value = '';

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
