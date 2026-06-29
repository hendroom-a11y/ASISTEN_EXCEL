// Default Konfigurasi jika belum ada di localStorage
const DEFAULTS = {
    endpoint: 'https://ollama.com/v1',
    model: 'gemma4-cloud',
    apiKey: '24bcc51665174a9b81c086d0f2044f6c.0FDcdZhjzQ-44ZM4DaaFtJKz'
};

// Inisialisasi variabel setting
let config = { ...DEFAULTS };

// Menunggu Office JS siap
Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        console.log('Office JS is ready in Excel.');
        initApp();
    } else {
        console.log('Office JS loaded outside Excel (Web browser testing mode).');
        initApp();
    }
});

function initApp() {
    // Muat konfigurasi dari localStorage
    loadConfig();

    // Setup Event Listeners
    setupTabs();
    setupChat();
    setupFormula();
    setupSettings();
    
    // Perbarui UI sesuai koneksi
    updateConnectionUI();
}

// ==========================================
// KONTROL TAB & NAVIGASI
// ==========================================
function setupTabs() {
    const tabButtons = document.querySelectorAll('.tab-btn');
    const tabContents = document.querySelectorAll('.tab-content');

    tabButtons.forEach(btn => {
        btn.addEventListener('click', () => {
            const tabId = btn.getAttribute('data-tab');
            
            // Nonaktifkan tab lama
            tabButtons.forEach(b => b.classList.remove('active'));
            tabContents.forEach(c => c.classList.remove('active'));

            // Aktifkan tab baru
            btn.classList.add('active');
            document.getElementById(`tab-${tabId}`).classList.add('active');
        });
    });
}

// ==========================================
// KONFIGURASI & SETTINGS STORAGE
// ==========================================
function loadConfig() {
    config.endpoint = localStorage.getItem('ai_assistant_endpoint') || DEFAULTS.endpoint;
    config.model = localStorage.getItem('ai_assistant_model') || DEFAULTS.model;
    config.apiKey = localStorage.getItem('ai_assistant_key') || DEFAULTS.apiKey;

    // Sinkronkan ke form pengaturan
    document.getElementById('set-endpoint').value = config.endpoint;
    document.getElementById('set-model').value = config.model;
    document.getElementById('set-key').value = config.apiKey;

    // Perbarui teks model aktif di pesan selamat datang
    const activeModelElements = document.querySelectorAll('.active-model-name');
    activeModelElements.forEach(el => {
        el.textContent = config.model;
    });
}

function saveConfig(endpoint, model, apiKey) {
    config.endpoint = endpoint.trim();
    config.model = model.trim();
    config.apiKey = apiKey.trim();

    localStorage.setItem('ai_assistant_endpoint', config.endpoint);
    localStorage.setItem('ai_assistant_model', config.model);
    localStorage.setItem('ai_assistant_key', config.apiKey);

    // Sinkronkan model aktif di UI
    const activeModelElements = document.querySelectorAll('.active-model-name');
    activeModelElements.forEach(el => {
        el.textContent = config.model;
    });

    updateConnectionUI();
}

function setupSettings() {
    const btnSave = document.getElementById('btn-save-settings');
    const btnReset = document.getElementById('btn-reset-settings');
    const btnToggleKey = document.getElementById('btn-toggle-key');
    const keyInput = document.getElementById('set-key');
    const statusMsg = document.getElementById('settings-status-msg');

    btnSave.addEventListener('click', () => {
        const endpoint = document.getElementById('set-endpoint').value;
        const model = document.getElementById('set-model').value;
        const key = keyInput.value;

        if (!endpoint || !model) {
            showStatus('Endpoint dan Nama Model tidak boleh kosong!', 'error');
            return;
        }

        saveConfig(endpoint, model, key);
        showStatus('Pengaturan berhasil disimpan!', 'success');
    });

    btnReset.addEventListener('click', () => {
        if (confirm('Apakah Anda yakin ingin menyetel ulang pengaturan ke default?')) {
            saveConfig(DEFAULTS.endpoint, DEFAULTS.model, DEFAULTS.apiKey);
            loadConfig();
            showStatus('Pengaturan disetel ke default.', 'success');
        }
    });

    btnToggleKey.addEventListener('click', () => {
        if (keyInput.type === 'password') {
            keyInput.type = 'text';
            btnToggleKey.innerHTML = `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2"><path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19m-6.72-1.07a3 3 0 1 1-4.24-4.24"></path><line x1="1" y1="1" x2="23" y2="23"></line></svg>`;
        } else {
            keyInput.type = 'password';
            btnToggleKey.innerHTML = `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"></path><circle cx="12" cy="12" r="3"></circle></svg>`;
        }
    });

    function showStatus(msg, type) {
        statusMsg.textContent = msg;
        statusMsg.className = `status-msg ${type}`;
        setTimeout(() => {
            statusMsg.className = 'status-msg hidden';
        }, 3000);
    }
}

function updateConnectionUI() {
    const badge = document.getElementById('connection-badge');
    const badgeDot = badge.querySelector('.badge-dot');
    const badgeText = document.getElementById('badge-text');

    // Default status: Online (karena terhubung ke Ollama Cloud)
    badgeDot.className = 'badge-dot';
    badgeText.textContent = config.endpoint.includes('localhost') ? 'Ollama Lokal' : 'Ollama Cloud';
}

// ==========================================
// INTEGRASI API OLLAMA (OPENAI-COMPATIBLE)
// ==========================================
async function callAI(systemPrompt, userPrompt) {
    // Siapkan endpoint URL
    let url = config.endpoint;
    if (!url.endsWith('/')) url += '/';
    url += 'chat/completions';

    const headers = {
        'Content-Type': 'application/json'
    };

    if (config.apiKey && config.apiKey !== 'None') {
        headers['Authorization'] = `Bearer ${config.apiKey}`;
    }

    const body = {
        model: config.model,
        messages: [
            { role: 'system', content: systemPrompt },
            { role: 'user', content: userPrompt }
        ],
        stream: false,
        temperature: 0.3
    };

    try {
        const response = await fetch(url, {
            method: 'POST',
            headers: headers,
            body: JSON.stringify(body)
        });

        if (!response.ok) {
            const errorText = await response.text();
            throw new Error(`API Error (${response.status}): ${errorText || response.statusText}`);
        }

        const data = await response.json();
        if (data.choices && data.choices[0] && data.choices[0].message) {
            return data.choices[0].message.content;
        } else {
            throw new Error('Format response dari API tidak sesuai (missing choices).');
        }
    } catch (err) {
        console.error('Fetch error:', err);
        throw err;
    }
}

// ==========================================
// LOGIKA CHAT SIDEBAR
// ==========================================
function setupChat() {
    const chatInput = document.getElementById('chat-input');
    const btnSend = document.getElementById('btn-send-chat');
    const btnClear = document.getElementById('btn-clear-chat');
    const btnReadSelection = document.getElementById('btn-read-selection');
    const chatMessages = document.getElementById('chat-messages');

    // Auto-grow input textarea
    chatInput.addEventListener('input', () => {
        chatInput.style.height = 'auto';
        chatInput.style.height = Math.min(chatInput.scrollHeight, 80) + 'px';
    });

    // Send on Enter (tanpa Shift)
    chatInput.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            sendMessage();
        }
    });

    btnSend.addEventListener('click', sendMessage);
    btnClear.addEventListener('click', () => {
        if (confirm('Bersihkan riwayat percakapan?')) {
            chatMessages.innerHTML = `
                <div class="message system-message">
                    Percakapan dibersihkan. Anda terhubung dengan model <strong><span class="active-model-name">${config.model}</span></strong>.
                </div>
            `;
        }
    });

    btnReadSelection.addEventListener('click', async () => {
        try {
            const dataStr = await readExcelSelection();
            if (dataStr) {
                chatInput.value = `Saya telah memilih data berikut di Excel:\n---\n${dataStr}\n---\nAnalisis data tersebut dan berikan rangkuman singkat:`;
                chatInput.style.height = 'auto';
                chatInput.style.height = Math.min(chatInput.scrollHeight, 80) + 'px';
                chatInput.focus();
            }
        } catch (error) {
            appendMessage('error', `Gagal membaca sel: ${error.message}`);
        }
    });

    async function sendMessage() {
        const text = chatInput.value.trim();
        if (!text) return;

        appendMessage('user', text);
        chatInput.value = '';
        chatInput.style.height = 'auto';

        const loadingId = appendLoading();

        try {
            const systemPrompt = `Anda adalah asisten AI produktivitas ahli spreadsheet untuk Microsoft Excel. Jawab pertanyaan pengguna dengan ramah, jelas, dan berikan panduan konkret yang relevan untuk Excel. 
Gunakan Markdown untuk memformat jawaban. 
Jika menyajikan data tabel, gunakan format tabel Markdown standar agar bisa diproses menjadi tabel visual.`;
            const aiResponse = await callAI(systemPrompt, text);
            
            removeLoading(loadingId);
            appendMessage('ai', aiResponse);
        } catch (error) {
            removeLoading(loadingId);
            appendMessage('error', `Gagal mendapatkan respon AI: ${error.message}`);
        }
    }

    function appendMessage(sender, text) {
        const msgDiv = document.createElement('div');
        msgDiv.className = `message ${sender}-message`;
        
        if (sender === 'ai') {
            msgDiv.innerHTML = formatMarkdown(text);
        } else {
            msgDiv.textContent = text;
        }

        chatMessages.appendChild(msgDiv);
        chatMessages.scrollTop = chatMessages.scrollHeight;
    }

    function appendLoading() {
        const loadingId = 'loading-' + Date.now();
        const loadDiv = document.createElement('div');
        loadDiv.className = 'message loading-message';
        loadDiv.id = loadingId;
        loadDiv.innerHTML = `
            <span class="loading-dot"></span>
            <span class="loading-dot"></span>
            <span class="loading-dot"></span>
        `;
        chatMessages.appendChild(loadDiv);
        chatMessages.scrollTop = chatMessages.scrollHeight;
        return loadingId;
    }

    function removeLoading(id) {
        const el = document.getElementById(id);
        if (el) el.remove();
    }

    // Handle dynamic "Insert to Excel" button clicks via event delegation
    chatMessages.addEventListener('click', async (e) => {
        const btn = e.target.closest('.chat-insert-btn');
        if (!btn) return;

        const dataToInsert = btn.getAttribute('data-value');
        const isFormula = btn.getAttribute('data-type') === 'formula';

        try {
            const address = await writeExcelData(dataToInsert, isFormula);
            alert(`Berhasil memasukkan data ke sel ${address}!`);
        } catch (error) {
            alert(`Gagal memasukkan data: ${error.message}`);
        }
    });
}

function formatMarkdown(text) {
    // Escape HTML for security
    let escaped = text
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');

    // 1. Format Markdown Tables
    const tableRegex = /^\|(.+)\|$\n\|([\s\-|]+)\|$\n((?:^\|(.+)\|$\n?)*)/gm;
    escaped = escaped.replace(tableRegex, (match) => {
        const lines = match.trim().split('\n');
        const rows = lines.filter(l => l.trim() !== '').map(l => l.split('|').filter(c => c.trim() !== '').map(c => c.trim()));
        
        if (rows.length < 2) return match;

        const headers = rows[0];
        const dataRows = rows.slice(2); // Skip header and separator line

        let tableHtml = `<div class="table-container"><table><thead><tr>`;
        headers.forEach(h => tableHtml += `<th>${h}</th>`);
        tableHtml += `</tr></thead><tbody>`;
        
        dataRows.forEach(row => {
            tableHtml += `<tr>`;
            row.forEach(cell => tableHtml += `<td>${cell}</td>`);
            tableHtml += `</tr>`;
        });
        tableHtml += `</tbody></table>`;

        // Create 2D array for Excel insertion
        const excelData = [headers, ...dataRows];
        const dataJson = JSON.stringify(excelData).replace(/"/g, '&quot;');
        
        tableHtml += `<button class="chat-insert-btn" data-type="value" data-value="${dataJson}">
            <svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2"><polyline points="9 11 12 14 22 4"></polyline><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"></path></svg>
            Sisipkan Tabel ke Excel
        </button></div>`;
        
        return tableHtml;
    });

    // 2. Format Code Blocks
    escaped = escaped.replace(/```([\s\S]*?)```/g, (match, code) => {
        const trimmedCode = code.trim();
        const isFormula = trimmedCode.startsWith('=');
        const dataJson = trimmedCode.replace(/"/g, '&quot;');
        
        return `<div class="code-block-container">
            <pre><code>${trimmedCode}</code></pre>
            <button class="chat-insert-btn" data-type="${isFormula ? 'formula' : 'value'}" data-value="${dataJson}">
                <svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2"><polyline points="9 11 12 14 22 4"></polyline><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"></path></svg>
                Sisipkan ke Excel
            </button>
        </div>`;
    });

    // 3. Format Inline Code
    escaped = escaped.replace(/`([^`]+)`/g, (match, code) => `<code>${code}</code>`);

    // 4. Basic structural formatting (Headers, Lists, Newlines)
    escaped = escaped.replace(/^### (.*$)/gm, '<h3>$1</h3>');
    escaped = escaped.replace(/^## (.*$)/gm, '<h2>$1</h2>');
    escaped = escaped.replace(/^# (.*$)/gm, '<h1>$1</h1>');
    escaped = escaped.replace(/^\* (.*$)/gm, '<li>$1</li>');
    escaped = escaped.replace(/^- (.*$)/gm, '<li>$1</li>');
    
    // Wrap list items in <ul>
    escaped = escaped.replace(/(<li>.*<\/li>)/gs, '<ul>$1</ul>');

    // Format newlines
    return escaped.replace(/\n/g, '<br>');
}

// ==========================================
// INTEGRASI EXCEL API (READ / WRITE)
// ==========================================
async function readExcelSelection() {
    return new Promise((resolve, reject) => {
        // Cek apakah Office berjalan di lingkungan Excel sesungguhnya
        if (!Office.context || !Office.context.document) {
            // Simulasi data untuk testing browser jika tidak di dalam Excel
            resolve('A1: Nama, B1: Nilai\nA2: Ainun, B2: 85\nA3: Santi, B3: 90');
            return;
        }

        Excel.run(async (context) => {
            const range = context.workbook.getSelectedRange();
            range.load('values, address');
            await context.sync();

            const values = range.values;
            const address = range.address;

            if (!values || values.length === 0 || (values.length === 1 && values[0][0] === '')) {
                throw new Error('Silakan pilih sel yang berisi data di Excel terlebih dahulu.');
            }

            // Bangun string representasi data tabel
            let dataStr = `Alamat Sel: ${address}\n`;
            values.forEach((row, rowIndex) => {
                dataStr += `Baris ${rowIndex + 1}: ${row.join(' | ')}\n`;
            });

            resolve(dataStr);
        }).catch((error) => {
            reject(error);
        });
    });
}

async function writeExcelData(data, isFormula = false) {
    return new Promise((resolve, reject) => {
        console.log(`Attempting to write to Excel. Data:`, data);

        if (!Office.context || !Office.context.document) {
            alert(`Simulasi menulis ke Excel (Mode Browser):\n${isFormula ? 'Rumus' : 'Nilai'}: ${JSON.stringify(data)}`);
            resolve();
            return;
        }

        Excel.run(async (context) => {
            try {
                const range = context.workbook.getSelectedRange();
                range.load('address');
                await context.sync();

                let valuesToWrite;
                if (Array.isArray(data) && Array.isArray(data[0])) {
                    // Data is already a 2D array (table)
                    valuesToWrite = data;
                } else {
                    // Data is a single value, wrap it in 2D array
                    valuesToWrite = [[data]];
                }

                // Ensure formulas start with '='
                if (isFormula) {
                    valuesToWrite = valuesToWrite.map(row => 
                        row.map(cell => (typeof cell === 'string' && !cell.startsWith('=') ? '=' + cell : cell))
                    );
                    range.formulas = valuesToWrite;
                } else {
                    range.values = valuesToWrite;
                }

                await context.sync();
                console.log(`Successfully wrote to range: ${range.address}`);
                resolve(range.address);
            } catch (error) {
                console.error('Excel Write Error:', error);
                reject(error);
            }
        }).catch((error) => {
            console.error('Excel Run Error:', error);
            reject(error);
        });
    });
}

// ==========================================
// TAB: FORMULA GENERATOR LOGIC
// ==========================================
function setupFormula() {
    const promptInput = document.getElementById('formula-prompt');
    const btnGenerate = document.getElementById('btn-generate-formula');
    const resultCard = document.getElementById('formula-result-card');
    const resultFormula = document.getElementById('generated-formula-text');
    const resultExp = document.getElementById('generated-formula-explanation');
    const btnCopy = document.getElementById('btn-copy-formula');
    const btnInsert = document.getElementById('btn-insert-formula');

    let currentGeneratedFormula = '';

    btnGenerate.addEventListener('click', async () => {
        const text = promptInput.value.trim();
        if (!text) return;

        btnGenerate.disabled = true;
        btnGenerate.innerHTML = `Menganalisis...`;
        resultCard.classList.add('hidden');

        try {
            const systemPrompt = `Anda adalah pakar formula Excel. Tugas Anda adalah menerjemahkan permintaan bahasa manusia menjadi satu rumus Excel yang bekerja sempurna dan berikan penjelasan singkat.
Respons harus selalu dalam format JSON valid dan mentah (jangan dibungkus markdown \`\`\`json ... \`\`\`). Formatnya:
{
  "rumus": "=NAMA_RUMUS(...)",
  "penjelasan": "Penjelasan rinci mengapa rumus ini bekerja dan bagaimana memakainya."
}
Pastikan nama rumus selalu menggunakan huruf kapital (UPPERCASE) standar Excel Inggris (contoh: SUM, AVERAGE, VLOOKUP, IF, SUMIFS).`;

            const aiResponse = await callAI(systemPrompt, text);
            
            // Parsing JSON dari AI
            let parsed;
            try {
                // Bersihkan kemungkinan bungkusan markdown ```json yang dihasilkan model bandel
                const cleanJson = aiResponse.replace(/```json/g, '').replace(/```/g, '').trim();
                parsed = JSON.parse(cleanJson);
            } catch (jsonErr) {
                console.warn('Gagal mem-parsing JSON, mencoba ekstraksi regex...', jsonErr);
                // Fallback jika AI tidak mengeluarkan JSON murni
                const rumusMatch = aiResponse.match(/(=[A-Z0-9_]+\([^)]*\))/);
                parsed = {
                    rumus: rumusMatch ? rumusMatch[1] : aiResponse,
                    penjelasan: "Penjelasan didapatkan langsung dari teks AI:\n" + aiResponse
                };
            }

            currentGeneratedFormula = parsed.rumus;
            resultFormula.textContent = parsed.rumus;
            resultExp.textContent = parsed.penjelasan;

            resultCard.classList.remove('hidden');
        } catch (error) {
            alert(`Gagal membuat rumus: ${error.message}`);
        } finally {
            btnGenerate.disabled = false;
            btnGenerate.innerHTML = `
                <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="8" x2="12" y2="16"></line><line x1="8" y1="12" x2="16" y2="12"></line></svg>
                Buat Rumus
            `;
        }
    });

    btnCopy.addEventListener('click', () => {
        navigator.clipboard.writeText(currentGeneratedFormula).then(() => {
            const oldColor = btnCopy.style.color;
            btnCopy.style.color = '#107C41';
            setTimeout(() => btnCopy.style.color = oldColor, 1500);
        });
    });

    btnInsert.addEventListener('click', async () => {
        try {
            const address = await writeExcelData(currentGeneratedFormula, true);
            alert(`Berhasil memasukkan rumus ke sel ${address}!`);
        } catch (error) {
            alert(`Gagal menulis ke sel: ${error.message}`);
        }
    });
}
