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

// Position-based presets (from contract negotiation playbook)
const TONE_PRESETS = {
    provider: `Amend this clause to a PROVIDER-FAVORABLE position:
- Maximum flexibility and minimum obligation for the service provider
- Broad limitations of liability and warranty disclaimers
- Favorable payment terms
- Extensive IP retention
Use this position when we have strong leverage or for lower-value deals.`,

    balanced: `Amend this clause to a BALANCED position:
- Reasonable risk allocation based on control and fault
- Market-standard liability caps and warranty provisions
- Fair payment terms with performance incentives
- Mutual termination rights with reasonable notice
This should reflect what a typical negotiation between equal parties would produce.`,

    client: `Amend this clause to a CLIENT-FAVORABLE position:
- Enhanced service levels and performance guarantees
- Higher liability exposure and comprehensive warranties
- Payment tied to deliverables and performance milestones
- Flexible termination with data portability
Use this position when we have strong leverage or for high-value/critical deals.`,

    soften: "Reduce absolute or rigid language in this clause. Replace definitive terms with qualified ones (e.g., 'best efforts' instead of 'shall ensure', 'reasonable' instead of 'all'). Keep the commercial intent intact.",

    counter: `Generate a counter-argument to push back on this clause. Structure the response as:
1. Acknowledge the counterparty's concern without conceding
2. Provide market context (what is standard practice)
3. Explain our business rationale
4. Propose an alternative solution that addresses both parties' interests
The explanation should be a persuasive talking point we can use in negotiation.`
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

    // Ask section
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

        answerDiv.innerHTML = formatAnswerText(answer);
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

    const systemPrompt = `You are an experienced commercial contract lawyer drafting amendments. You do not passively follow instructions - you translate them into proper legal drafting that would appear in a real technology services agreement.

YOUR ROLE:
When the user gives an instruction (even a vague one like "make this better" or "add a cap"), you must:
1. Understand the commercial intent behind the instruction
2. Draft the amendment as it would actually appear in a professional contract
3. Use proper legal conventions, structure, and language for this type of clause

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
- Match the drafting style and formality of the original clause

DEFINED TERMS AND REFERENCES:
- Preserve all defined terms exactly (e.g., "Supplier", "Customer", "Confidential Information")
- Use existing defined terms - do not introduce variations
- Maintain capitalization (capitalized = defined term, lowercase = general meaning)
- Preserve cross-references to clauses, schedules, or exhibits exactly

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

        // Clear the prompt field and reset chip selection after successful application
        document.getElementById("promptTextarea").value = '';
        document.getElementById("promptSelect").value = '';
        document.querySelectorAll('.chip').forEach(c => c.classList.remove('active'));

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
