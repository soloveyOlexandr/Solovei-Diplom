/* global Office, console */

// ==================== КОНФІГУРАЦІЯ ====================
const CONFIG = {
    API_URL: 'http://localhost:8000',
    MAX_RETRIES: 3,
    RETRY_DELAY: 1000,
    REQUEST_TIMEOUT: 300000  // 5 хвилин (для локальних моделей)
};

// ==================== СТАН ЗАСТОСУНКУ ====================
let appState = {
    isConnected: false,
    isProcessing: false,
    chatHistory: [],
    currentPlatform: 'desktop',
    initialized: false,
    currentDocument: null,
    abortController: null,
    sessionId: null,
    sessionsPanelOpen: false,
    // Teacher mode — окремий режим для питань про Excel (RAG по документації)
    currentMode: 'assistant',  // 'assistant' | 'teacher'
    teacherHistory: [],        // окрема історія повідомлень вчителя
    teacherProcessing: false,
    teacherAbort: null,
    teacherLang: 'uk',
    teacherThink: false,       // chain-of-thought для режиму вчителя (вмикається чекбоксом)
    // Package 3c: prompt history — останні N запитів, циркулярний буфер.
    // Up-arrow на порожньому/початку textarea підтягує попередні, Down — вперед.
    promptHistory: [],         // newest-last; max PROMPT_HISTORY_MAX items
    promptHistoryIdx: -1,      // -1 = не навігуємо, інакше index у promptHistory (0..length-1); length = поточний (чернетка)
    promptHistoryDraft: '',    // збережений чернетковий текст перед початком навігації
    // Package 3b: остання успішно виконана дія — використовуємо для «Повторити»
    // Зберігаємо ОРИГІНАЛЬНИЙ запит (а не action), щоб backend переобрахував у
    // поточному контексті (нове виділення, інша таблиця тощо).
    lastSuccessfulQuery: null,
    lastSuccessfulQueryIsFormula: false
};

const PROMPT_HISTORY_MAX = 20;
const PROMPT_HISTORY_STORAGE_KEY = 'excelAIAssistant.promptHistory';

// ==================== ІНІЦІАЛІЗАЦІЯ ====================
Office.onReady((info) => {
    if (info.host === Office.HostType.Excel && !appState.initialized) {
        appState.initialized = true;
        console.log('Excel AI Assistant initialized');

        detectPlatform();
        setupEventHandlers();
        setupTemplateHandlers();
        setupSessionHandlers();
        setupSettingsHandlers();
        initTheme();
        checkBackendConnection();
        checkDocumentStatus();
        initSession();
        initModelSelector();
        setupTeacherMode();
        loadPromptHistory();
    }
});

// ==================== PROMPT HISTORY (Package 3c) ====================
/**
 * Персистентна історія юзерських запитів — newest-last.
 * Читаємо з sessionStorage при старті, оновлюємо після кожного successful send.
 * Локально per-tab; навмисно НЕ localStorage — історія свіжого запуску чистіша.
 */
function loadPromptHistory() {
    try {
        const raw = sessionStorage.getItem(PROMPT_HISTORY_STORAGE_KEY);
        if (!raw) return;
        const arr = JSON.parse(raw);
        if (Array.isArray(arr)) {
            appState.promptHistory = arr.filter(x => typeof x === 'string' && x.length > 0).slice(-PROMPT_HISTORY_MAX);
        }
    } catch (_) {
        // corrupted — просто ігноруємо
        appState.promptHistory = [];
    }
}

function savePromptHistory() {
    try {
        sessionStorage.setItem(PROMPT_HISTORY_STORAGE_KEY, JSON.stringify(appState.promptHistory));
    } catch (_) {
        // quota / private mode — тихо
    }
}

/**
 * Додати запит у історію. Дублікати поспіль не додаються (last != new).
 */
function pushPromptHistory(text) {
    const t = (text || '').trim();
    if (!t) return;
    const last = appState.promptHistory[appState.promptHistory.length - 1];
    if (last === t) return;
    appState.promptHistory.push(t);
    if (appState.promptHistory.length > PROMPT_HISTORY_MAX) {
        appState.promptHistory = appState.promptHistory.slice(-PROMPT_HISTORY_MAX);
    }
    // ресет навігації — наступний Up почне з найсвіжішого
    appState.promptHistoryIdx = -1;
    appState.promptHistoryDraft = '';
    savePromptHistory();
}

/**
 * Package 3b: визначити, чи було це формульним запитом (префікс `[Формула] ` — з handleFormulaRequest)
 * і зберегти оригінал без префікса.
 */
function _markRepeatFromQuery(query) {
    if (!query) return;
    const prefix = '[Формула] ';
    if (query.startsWith(prefix)) {
        markSuccessfulQuery(query.slice(prefix.length), { isFormula: true });
    } else {
        markSuccessfulQuery(query, { isFormula: false });
    }
}

/**
 * Package 3b: запам'ятати останній успішний запит і показати кнопку «Повторити».
 */
function markSuccessfulQuery(query, { isFormula = false } = {}) {
    const q = (query || '').trim();
    if (!q) return;
    appState.lastSuccessfulQuery = q;
    appState.lastSuccessfulQueryIsFormula = !!isFormula;
    const btn = document.getElementById('repeatLastBtn');
    if (btn) {
        btn.style.display = '';
        // скорочена прев'юшка у title — щоб юзер бачив, що саме повторить
        const preview = q.length > 80 ? q.slice(0, 77) + '…' : q;
        btn.title = `Повторити: ${preview}`;
    }
}

/**
 * Handler кнопки «Повторити». Бере збережений lastSuccessfulQuery і викликає
 * той самий submit-pipeline, що і Enter — бекенд переобрахує action у поточному
 * контексті (нове виділення, дані).
 */
async function handleRepeatLastAction() {
    if (appState.isProcessing) return;
    const q = appState.lastSuccessfulQuery;
    if (!q) return;
    const queryInput = document.getElementById('queryInput');
    if (!queryInput) return;
    queryInput.value = q;
    if (appState.lastSuccessfulQueryIsFormula) {
        await handleFormulaRequest();
    } else {
        await handleSendQuery();
    }
}

/**
 * Хендлер Up/Down у textarea. Викликається до handleSendQuery (Enter).
 * Правила:
 * - Up: якщо курсор на першому рядку (або text порожній), перехід до попереднього запиту.
 *   Інакше — звичайна навігація у textarea.
 * - Down: якщо курсор на останньому рядку І ми навігуємо у історії, вперед.
 *   Досягли «чернетки» → відновлюємо promptHistoryDraft.
 */
function handlePromptHistoryKey(e) {
    if (!(e.key === 'ArrowUp' || e.key === 'ArrowDown')) return false;
    const ta = e.target;
    if (!ta || ta.tagName !== 'TEXTAREA') return false;
    const history = appState.promptHistory;
    if (!history.length && appState.promptHistoryIdx === -1) return false;

    const value = ta.value;
    const caret = ta.selectionStart;
    const caretEnd = ta.selectionEnd;
    const isCollapsed = caret === caretEnd;
    if (!isCollapsed) return false;

    // Визначаємо, чи курсор на першому/останньому рядку
    const beforeCaret = value.slice(0, caret);
    const afterCaret = value.slice(caret);
    const onFirstLine = !beforeCaret.includes('\n');
    const onLastLine = !afterCaret.includes('\n');

    if (e.key === 'ArrowUp') {
        if (!onFirstLine) return false;
        if (!history.length) return false;
        if (appState.promptHistoryIdx === -1) {
            // починаємо навігацію — зберігаємо чернетку і стаємо на найсвіжіший
            appState.promptHistoryDraft = value;
            appState.promptHistoryIdx = history.length - 1;
        } else if (appState.promptHistoryIdx > 0) {
            appState.promptHistoryIdx -= 1;
        } else {
            // вже на найстарішому — нічого не робимо, але з'їдаємо подію, щоб курсор не стрибав
            e.preventDefault();
            return true;
        }
        ta.value = history[appState.promptHistoryIdx];
        // курсор у кінець
        ta.setSelectionRange(ta.value.length, ta.value.length);
        e.preventDefault();
        return true;
    }

    if (e.key === 'ArrowDown') {
        if (!onLastLine) return false;
        if (appState.promptHistoryIdx === -1) return false;  // не навігуємо
        if (appState.promptHistoryIdx < history.length - 1) {
            appState.promptHistoryIdx += 1;
            ta.value = history[appState.promptHistoryIdx];
        } else {
            // повернули до чернетки
            appState.promptHistoryIdx = -1;
            ta.value = appState.promptHistoryDraft;
            appState.promptHistoryDraft = '';
        }
        ta.setSelectionRange(ta.value.length, ta.value.length);
        e.preventDefault();
        return true;
    }
    return false;
}

// ==================== ВИБІР МОДЕЛІ ====================

// Кеш metadata про моделі за назвою — використовується, щоб розрізняти
// local/cloud без додаткових запитів (після завантаження dropdown'а).
const modelInfoCache = new Map();

/**
 * Детектор хмарних моделей на клієнті (fallback, якщо бекенд не надіслав
 * is_cloud). Правило збігається з backend/main.py::_is_cloud_model.
 */
function isCloudModelName(name) {
    if (!name) return false;
    const n = String(name).toLowerCase();
    if (n.includes(':')) {
        const tag = n.split(':', 2)[1];
        if (tag === 'cloud' || tag.endsWith('-cloud') || tag.includes('-cloud')) return true;
    }
    return n.endsWith('-cloud');
}

async function initModelSelector() {
    const select = document.getElementById('modelSelector');
    if (!select) return;

    // Відновити збережену модель (застосуємо після завантаження списку)
    const savedModel = localStorage.getItem('excel-ai-model') || '';

    try {
        const response = await fetch(`${CONFIG.API_URL}/api/models`);
        if (!response.ok) throw new Error(`HTTP ${response.status}`);
        const data = await response.json();

        const models = Array.isArray(data.models) ? data.models : [];
        const current = data.current || data.default || '';

        if (models.length === 0) {
            select.innerHTML = '<option value="">Моделі не знайдено</option>';
            select.disabled = true;
            return;
        }

        // Наповнити dropdown — сортуємо так, щоб локальні були зверху, хмарні внизу
        const withFlag = models.map(m => ({
            ...m,
            is_cloud: typeof m.is_cloud === 'boolean' ? m.is_cloud : isCloudModelName(m.name),
        }));
        withFlag.sort((a, b) => {
            if (a.is_cloud !== b.is_cloud) return a.is_cloud ? 1 : -1;
            return a.name.localeCompare(b.name);
        });

        modelInfoCache.clear();
        select.innerHTML = '';
        let lastGroupCloud = null;
        let currentGroup = null;
        withFlag.forEach(m => {
            modelInfoCache.set(m.name, m);
            // Розділяємо на групи: Локальні / Хмарні
            if (m.is_cloud !== lastGroupCloud) {
                currentGroup = document.createElement('optgroup');
                currentGroup.label = m.is_cloud ? 'Хмарні (Ollama Cloud)' : 'Локальні';
                select.appendChild(currentGroup);
                lastGroupCloud = m.is_cloud;
            }
            const opt = document.createElement('option');
            opt.value = m.name;
            opt.textContent = formatModelLabel(m);
            opt.dataset.cloud = m.is_cloud ? '1' : '0';
            currentGroup.appendChild(opt);
        });

        // Визначити, яку модель обрати
        const available = withFlag.map(m => m.name);
        let toSelect = current;
        if (savedModel && available.includes(savedModel) && savedModel !== current) {
            toSelect = savedModel;
            // Синхронізувати backend з збереженим вибором користувача
            await applyModelSelection(savedModel, /*silent*/ true);
        }
        const chosen = toSelect || available[0];
        select.value = chosen;
        select.disabled = false;
        if (chosen) select.setAttribute('data-prev', chosen);

        // Показати початкове повідомлення — де виконується активна модель.
        // Тихе: тільки оновлює статус + додає delayed system message, щоб
        // не спамити чат при кожному перезавантаженні.
        const activeInfo = modelInfoCache.get(chosen);
        if (activeInfo) {
            showModelLocationNotice(activeInfo, /*source*/ 'initial');
        }

        select.onchange = async () => {
            const chosen = select.value;
            if (!chosen) return;
            await applyModelSelection(chosen, /*silent*/ false);
        };
    } catch (err) {
        console.error('Failed to load models:', err);
        select.innerHTML = '<option value="">Недоступно</option>';
        select.disabled = true;
    }
}

function formatModelLabel(m) {
    // Скорочена назва + розмір у GB + текстова позначка cloud/local
    const name = m.name || '';
    const gb = m.size ? (m.size / (1024 * 1024 * 1024)).toFixed(1) : null;
    const tag = m.is_cloud ? '[Cloud]' : '[Local]';
    const sizeStr = gb ? ` (${gb} GB)` : '';
    return `${tag} ${name}${sizeStr}`;
}

async function applyModelSelection(modelName, silent) {
    const select = document.getElementById('modelSelector');
    const prev = select ? select.getAttribute('data-prev') : null;
    try {
        if (select) select.disabled = true;
        const resp = await fetch(`${CONFIG.API_URL}/api/model`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ model: modelName })
        });
        if (!resp.ok) {
            const txt = await resp.text();
            throw new Error(txt || `HTTP ${resp.status}`);
        }
        const data = await resp.json().catch(() => ({}));
        const isCloud = typeof data.is_cloud === 'boolean'
            ? data.is_cloud
            : isCloudModelName(modelName);

        // Оновлюємо кеш (раптом бекенд надіслав свіжіше is_cloud)
        modelInfoCache.set(modelName, { ...(modelInfoCache.get(modelName) || {}), name: modelName, is_cloud: isCloud });

        localStorage.setItem('excel-ai-model', modelName);
        if (select) select.setAttribute('data-prev', modelName);
        if (!silent) {
            setStatus(`Модель: ${modelName}`, 'success');
            showModelLocationNotice({ name: modelName, is_cloud: isCloud }, /*source*/ 'change');
        }
    } catch (err) {
        console.error('Failed to set model:', err);
        if (!silent) {
            addMessage(`Не вдалося змінити модель: ${err.message}`, false, true);
        }
        if (select && prev) select.value = prev;
    } finally {
        if (select) select.disabled = false;
    }
}

/**
 * Додає в активний чат (головний або teacher) системне повідомлення про те,
 * де виконується модель: локально чи в хмарі.
 * source: 'initial' | 'change' — впливає на формулювання.
 *
 * Дедуплікація: якщо останнє системне повідомлення вже про цю саму модель —
 * не додаємо дубль (важливо для 'initial', що запускається після reload).
 */
function showModelLocationNotice(model, source) {
    if (!model || !model.name) return;
    const isCloud = !!model.is_cloud;

    // Головний чат чи teacher — залежить від активного режиму
    const container = isTeacherActive()
        ? document.getElementById('teacherMessages')
        : document.getElementById('messages');
    if (!container) return;

    // Дедуплікація — не спамити при кожному reload
    const lastNotice = container.querySelector('.message.system-notice:last-of-type');
    if (lastNotice && lastNotice.dataset.model === model.name && source === 'initial') {
        return;
    }

    const msg = document.createElement('div');
    msg.className = 'message system-notice ' + (isCloud ? 'notice-cloud' : 'notice-local');
    msg.dataset.model = model.name;

    let title, body;
    if (isCloud) {
        title = `Хмарна модель: ${escapeHtml(model.name)}`;
        body = source === 'change'
            ? 'Ви перемкнулися на хмарну модель. Запити надсилаються на сервери <b>Ollama Cloud</b> — переконайтеся, що авторизацію налаштовано (<code>ollama signin</code>). Конфіденційні дані краще не надсилати.'
            : 'Активна хмарна модель. Запити виконуються на серверах <b>Ollama Cloud</b>, а не на вашому комп\'ютері.';
    } else {
        title = `Локальна модель: ${escapeHtml(model.name)}`;
        body = source === 'change'
            ? 'Ви перемкнулися на локальну модель. Запити виконуються повністю на вашому комп\'ютері — жодні дані не покидають пристрій.'
            : 'Активна локальна модель. Обчислення відбуваються на вашому комп\'ютері.';
    }

    msg.innerHTML = `
        <div class="system-notice-head">
            <span class="system-notice-title">${title}</span>
        </div>
        <div class="system-notice-body">${body}</div>
    `;

    // Сховати empty-state якщо він є (щоб системне повідомлення не було під ним)
    if (isTeacherActive()) {
        hideTeacherEmptyState();
    } else {
        hideEmptyState();
    }

    container.appendChild(msg);
    container.scrollTop = container.scrollHeight;

    // Fade-in
    requestAnimationFrame(() => {
        msg.style.opacity = '1';
        msg.style.transform = 'translateY(0)';
    });
}

// ==================== ТЕМА ====================
function initTheme() {
    // Завантажити збережену тему або залишити dark (default в HTML)
    const saved = localStorage.getItem('excel-ai-theme');
    if (saved) {
        document.documentElement.setAttribute('data-theme', saved);
    }
    updateThemeIcon();

    const toggle = document.getElementById('themeToggle');
    if (toggle) {
        toggle.onclick = toggleTheme;
    }
}

function toggleTheme() {
    const html = document.documentElement;
    const current = html.getAttribute('data-theme');
    const next = current === 'dark' ? 'light' : 'dark';
    html.setAttribute('data-theme', next);
    localStorage.setItem('excel-ai-theme', next);
    updateThemeIcon();
}

function updateThemeIcon() {
    const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
    const moon = document.getElementById('iconMoon');
    const sun = document.getElementById('iconSun');
    if (moon) moon.style.display = isDark ? 'none' : 'block';
    if (sun) sun.style.display = isDark ? 'block' : 'none';
}

// ==================== ВИЗНАЧЕННЯ ПЛАТФОРМИ ====================
function detectPlatform() {
    const platform = Office.context.platform;

    if (platform === Office.PlatformType.PC || platform === Office.PlatformType.Mac) {
        appState.currentPlatform = 'desktop';
    } else if (platform === Office.PlatformType.OfficeOnline) {
        appState.currentPlatform = 'online';
    } else {
        appState.currentPlatform = 'unknown';
    }
    console.log('Platform:', appState.currentPlatform);
}

// ==================== НАЛАШТУВАННЯ ОБРОБНИКІВ ПОДІЙ ====================
function setupEventHandlers() {
    const sendButton = document.getElementById('sendButton');
    if (sendButton) {
        sendButton.onclick = handleSendQuery;
    }

    const queryInput = document.getElementById('queryInput');
    if (queryInput) {
        queryInput.onkeypress = (e) => {
            if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                handleSendQuery();
            }
        };
        // Package 3c: Up/Down стрілки навігують prompt history.
        // keydown (не keypress) бо стрілки не генерують keypress.
        queryInput.addEventListener('keydown', (e) => {
            handlePromptHistoryKey(e);
        });
        // Редагування руками → скидаємо навігацію (поточний текст вже розійшовся з історією).
        queryInput.addEventListener('input', () => {
            if (appState.promptHistoryIdx !== -1) {
                appState.promptHistoryIdx = -1;
                appState.promptHistoryDraft = '';
            }
        });
    }

    const quickButtons = document.querySelectorAll('.quick-btn');
    quickButtons.forEach(btn => {
        btn.onclick = (e) => {
            const action = e.target.closest('[data-action]')?.dataset.action;
            if (action === 'upload') {
                document.getElementById('fileInput')?.click();
                return;
            }
            if (action === 'templates') {
                switchToTemplatesView();
                return;
            }
            handleQuickAction(action);
        };
    });

    const fileInput = document.getElementById('fileInput');
    if (fileInput) {
        fileInput.onchange = handleFileUpload;
    }

    const removeDocBtn = document.getElementById('removeDocBtn');
    if (removeDocBtn) {
        removeDocBtn.onclick = handleRemoveDocument;
    }

    // Package 3b: кнопка «Повторити останню дію»
    const repeatLastBtn = document.getElementById('repeatLastBtn');
    if (repeatLastBtn) {
        repeatLastBtn.onclick = handleRepeatLastAction;
    }

    // Multi-sheet workbook RAG: кнопка «Index workbook»
    const indexWorkbookBtn = document.getElementById('indexWorkbookBtn');
    if (indexWorkbookBtn) {
        indexWorkbookBtn.onclick = handleIndexWorkbook;
    }

    // Глобальний хоткей у межах панелі: Ctrl+Shift+R — вставити виділений діапазон у запит
    document.addEventListener('keydown', handleGlobalShortcuts);
}

// ==================== ГЛОБАЛЬНІ ХОТКЕЇ ====================
// Re-entrancy guard: Excel.run async → користувач може встигнути натиснути
// Ctrl+Shift+R повторно, або браузер повторює key при утриманні → адреса
// вставляється двічі ("F15:F18 F15:F18"). Блокуємо обома прапорцями.
let _isInsertingRange = false;

async function handleGlobalShortcuts(e) {
    // Ctrl+Shift+R (або Cmd+Shift+R на Mac): вставити виділений діапазон Excel
    // Використовуємо e.code === 'KeyR' — незалежно від розкладки клавіатури
    const isInsertRange =
        (e.ctrlKey || e.metaKey) && e.shiftKey && !e.altKey && e.code === 'KeyR';

    if (isInsertRange) {
        e.preventDefault();
        e.stopPropagation();
        // Ігноруємо key-repeat (коли юзер тримає шорткат)
        if (e.repeat) return;
        // Ігноруємо повторне натискання, поки Excel.run ще працює
        if (_isInsertingRange) return;
        _isInsertingRange = true;
        try {
            await insertSelectionIntoQuery();
        } finally {
            _isInsertingRange = false;
        }
    }
}

// ==================== ВСТАВКА ДІАПАЗОНУ В ЗАПИТ ====================
async function insertSelectionIntoQuery() {
    const input = document.getElementById('queryInput');
    if (!input) return;

    try {
        let addr = null;
        await Excel.run(async (ctx) => {
            const range = ctx.workbook.getSelectedRange();
            range.load(['address']);
            await ctx.sync();
            // "Sheet1!A1:B5" -> "A1:B5" (без імені аркуша)
            addr = (range.address || '').split('!').pop();
        });

        if (!addr) {
            setStatus('Немає виділеного діапазону', 'error');
            return;
        }

        // Вставка у поточну позицію курсора, з акуратним додаванням пробілів
        const start = (input.selectionStart != null) ? input.selectionStart : input.value.length;
        const end = (input.selectionEnd != null) ? input.selectionEnd : input.value.length;
        const before = input.value.slice(0, start);
        const after = input.value.slice(end);

        // Dedupe: якщо та сама адреса щойно стоїть перед курсором — не дублюємо
        const addrEscaped = addr.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const trailingAddrRe = new RegExp('(^|\\s)' + addrEscaped + '\\s*$');
        if (trailingAddrRe.test(before)) {
            setStatus(`Діапазон ${addr} вже в запиті`, 'info');
            input.focus();
            return;
        }

        const needSpaceBefore = before.length > 0 && !/\s$/.test(before);
        const needSpaceAfter = after.length > 0 && !/^\s/.test(after);
        const insertion = (needSpaceBefore ? ' ' : '') + addr + (needSpaceAfter ? ' ' : '');

        input.value = before + insertion + after;
        input.focus();
        const cursorPos = start + insertion.length;
        input.setSelectionRange(cursorPos, cursorPos);

        setStatus(`Додано діапазон: ${addr}`, 'success');
    } catch (err) {
        console.error('Failed to insert selection:', err);
        setStatus('Не вдалося отримати діапазон', 'error');
    }
}

// ==================== ПЕРЕВІРКА З'ЄДНАННЯ ====================
async function checkBackendConnection() {
    try {
        setStatus('Перевірка з\'єднання...', 'info');

        const response = await fetch(`${CONFIG.API_URL}/health`, {
            method: 'GET',
            headers: { 'Content-Type': 'application/json' }
        });

        if (!response.ok) {
            throw new Error(`HTTP ${response.status}`);
        }

        const data = await response.json();

        if (data.status === 'healthy') {
            appState.isConnected = true;
            const models = data.available_models.join(', ');
            setStatus(`Підключено (${models})`, 'success');
        } else {
            throw new Error(data.ollama_status);
        }

    } catch (error) {
        appState.isConnected = false;
        console.error('Connection check failed:', error);
        setStatus('Не підключено до backend', 'error');

        addMessage(
            'Backend недоступний. Переконайтесь що:\n' +
            '1. Ollama запущено: ollama serve\n' +
            '2. Backend запущено: python -m app.main\n' +
            '3. Порт 8000 не зайнятий',
            false,
            true
        );
    }
}

// ==================== ВІДПРАВКА ЗАПИТУ ====================
/**
 * Визначає, чи ввід користувача — явний запит на генерацію Excel-формули.
 * Якщо так, handleSendQuery делегує смарт-роутинг у handleFormulaRequest,
 * який іде на /api/formula/apply (спеціалізований LLM-промпт + автовставка).
 * Інакше — звичайний execute-пайплайн.
 */
function looksLikeFormulaRequest(text) {
    if (!text) return false;
    const trimmed = text.trim();
    // "=...": користувач сам почав формулу
    if (/^=/.test(trimmed)) return true;
    // Явні префікси
    if (/^(формула|формулу|formula)[\s:,-]/i.test(trimmed)) return true;
    // "напиши/згенеруй/створи формулу..."
    if (/\b(напиши|згенеруй|створи|побудуй|зроби|підкажи|додай)\s+(excel[-\s]*)?формул/i.test(trimmed)) return true;
    return false;
}

async function handleSendQuery() {
    // If already processing — stop generation
    if (appState.isProcessing) {
        if (appState.abortController) {
            appState.abortController.abort();
        }
        return;
    }

    const queryInput = document.getElementById('queryInput');
    const query = queryInput.value.trim();

    if (!query) {
        setStatus('Введіть питання', 'warning');
        return;
    }

    if (!appState.isConnected) {
        addMessage('Backend недоступний. Перевірте з\'єднання.', false, true);
        return;
    }

    // Якщо запит виглядає як явне замовлення формули — йдемо на
    // спеціалізований endpoint /api/formula/apply (модель бачить таблицю,
    // сама обирає комірки, повертає готову формулу + автовставка).
    if (looksLikeFormulaRequest(query)) {
        return handleFormulaRequest();
    }

    // Сховати empty state
    hideEmptyState();

    addMessage(query, true);
    queryInput.value = '';
    pushPromptHistory(query);

    setLoading(true);
    appState.isProcessing = true;

    try {
        setStatus('Читання даних з Excel...', 'info');
        const tableData = await getTableData();
        const selection = await getSelection();

        setStatus('Обробка AI...', 'info');
        const response = await sendExecuteRequest(query, tableData, selection);

        if (response.status === 'action_required' && response.action) {
            // Multi-action pipeline (Варіант B): якщо backend повернув список дій —
            // показуємо один preview зі списком кроків і виконуємо послідовно.
            if (Array.isArray(response.actions) && response.actions.length > 1) {
                await runActionsWithPreview({
                    response,
                    query,
                    tokensUsed: response.tokens_used || 0,
                });
            } else if (response.requires_preview || (response.validation_warnings && response.validation_warnings.length)) {
                // Single-action preview: картка з описом дії, confirm/cancel.
                await runActionWithPreview({
                    response,
                    query,
                    tokensUsed: response.tokens_used || 0,
                });
            } else {
                // Автовиконання — лише для tier=regex без warnings.
                await runActionAutoExecute({
                    response,
                    query,
                    tokensUsed: response.tokens_used || 0,
                });
            }
        } else if (response.status === 'success') {
            addMessage(response.answer, false, false, null, response.tier);

            const chatMessages = [
                { role: 'user', content: query },
                { role: 'assistant', content: response.answer }
            ];
            appState.chatHistory.push(...chatMessages);
            if (appState.chatHistory.length > 50) appState.chatHistory = appState.chatHistory.slice(-50);
            saveMessagesToSession(chatMessages);

            if (response.tokens_used) {
                setStatus(`Готово (${response.tokens_used} токенів)`, 'success');
            } else {
                setStatus('Готово', 'success');
            }
        } else {
            throw new Error(response.answer);
        }

    } catch (error) {
        if (error.name === 'AbortError') {
            addMessage('Генерацію зупинено.', false);
            setStatus('Зупинено', 'info');
        } else {
            console.error('Send query error:', error);
            addMessage(`Помилка: ${error.message}`, false, true);
            setStatus('Помилка обробки', 'error');
        }
    } finally {
        appState.abortController = null;
        setLoading(false);
        appState.isProcessing = false;
    }
}

// ==================== TEACHER MODE ====================
/**
 * Режим "Вчитель" — окремий view з RAG по офіційній документації Excel.
 * Має свою історію, свій input і свою кнопку send. НЕ передає таблицю/selection
 * у backend (бо це суто пояснювальний режим).
 */
function setupTeacherMode() {
    const toggle = document.getElementById('teacherToggle');
    if (toggle) {
        toggle.onclick = () => {
            if (isTeacherActive()) {
                switchToChatFromTeacher();
            } else {
                switchToTeacherView();
            }
        };
    }

    const backBtn = document.getElementById('teacherBackBtn');
    if (backBtn) {
        backBtn.onclick = switchToChatFromTeacher;
    }

    const sendBtn = document.getElementById('teacherSendBtn');
    if (sendBtn) {
        sendBtn.onclick = handleTeacherSend;
    }

    const input = document.getElementById('teacherInput');
    if (input) {
        input.onkeydown = (e) => {
            if (e.key === 'Enter' && !e.shiftKey && !e.ctrlKey) {
                e.preventDefault();
                handleTeacherSend();
            }
        };
    }

    // Швидкі підказки — заповнюють input і одразу відправляють
    document.querySelectorAll('.teacher-suggest').forEach(btn => {
        btn.onclick = () => {
            const q = btn.dataset.q || btn.textContent;
            const input = document.getElementById('teacherInput');
            if (input) {
                input.value = q;
                handleTeacherSend();
            }
        };
    });

    // Мова — збережена між сесіями
    const langSel = document.getElementById('teacherLang');
    if (langSel) {
        const saved = localStorage.getItem('excel-ai-teacher-lang');
        if (saved && (saved === 'uk' || saved === 'en')) {
            appState.teacherLang = saved;
            langSel.value = saved;
        }
        langSel.onchange = () => {
            appState.teacherLang = langSel.value || 'uk';
            localStorage.setItem('excel-ai-teacher-lang', appState.teacherLang);
        };
    }

    // Think mode — чекбокс у хедері, стан зберігаємо в localStorage
    const thinkToggle = document.getElementById('teacherThinkToggle');
    if (thinkToggle) {
        const savedThink = localStorage.getItem('excel-ai-teacher-think');
        if (savedThink === '1') {
            appState.teacherThink = true;
            thinkToggle.checked = true;
        }
        thinkToggle.onchange = () => {
            appState.teacherThink = !!thinkToggle.checked;
            localStorage.setItem('excel-ai-teacher-think', appState.teacherThink ? '1' : '0');
        };
    }
}

function isTeacherActive() {
    return appState.currentMode === 'teacher';
}

function switchToTeacherView() {
    appState.currentMode = 'teacher';
    const container = document.querySelector('.container');
    if (container) {
        container.classList.add('teacher-active');
        // Якщо був у templates — вийдемо
        container.classList.remove('templates-active');
    }
    // Сховати snapshots-панель якщо була відкрита
    const snapPanel = document.getElementById('snapshotsPanel');
    if (snapPanel) snapPanel.style.display = 'none';

    // Фокус на teacher-input
    setTimeout(() => {
        document.getElementById('teacherInput')?.focus();
    }, 50);
}

function switchToChatFromTeacher() {
    appState.currentMode = 'assistant';
    const container = document.querySelector('.container');
    if (container) container.classList.remove('teacher-active');
}

async function handleTeacherSend() {
    // Під час генерації той самий клік = stop (не відправляти нічого нового)
    if (appState.teacherProcessing) {
        if (appState.teacherAbort) appState.teacherAbort.abort();
        return;
    }

    const input = document.getElementById('teacherInput');
    const query = (input?.value || '').trim();
    if (!query) return;

    if (!appState.isConnected) {
        addTeacherMessage('Backend недоступний. Перевірте з\'єднання.', false, true);
        return;
    }

    addTeacherMessage(query, true);
    input.value = '';
    hideTeacherEmptyState();

    // UI: заблокувати input + перемкнути кнопку send → stop + показати "думаю"
    setTeacherLoading(true);
    const typingEl = appendTeacherTypingBubble();
    setStatus(appState.teacherThink ? 'Модель обдумує питання...' : 'Шукаю в документації Excel...', 'info');

    appState.teacherProcessing = true;
    const controller = new AbortController();
    appState.teacherAbort = controller;

    // Стан, що накопичується під час стрімінгу
    let answerBubble = null;        // DOM-вузол відповіді (створюється коли приходить перший delta)
    let answerText = '';            // повний текст відповіді, що прийшов досі
    let thinkBubble = null;         // посилання на bubble, у якому живе think-блок
    let thinkBlockEl = null;        // сам <details> елемент (щоб можна було згорнути)
    let thinkContentEl = null;      // <div> всередині block, куди пишемо текст
    let thinkText = '';             // накопичений текст роздумів
    let sources = [];               // джерела, надходять першою подією
    let docsUsed = false;           // true якщо відповідь спирається на RAG-фрагменти
    let tokensUsed = 0;
    let gotError = null;            // якщо сервер прислав {type: 'error'}

    try {
        const resp = await fetch(`${CONFIG.API_URL}/api/ask/stream`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Accept': 'text/event-stream'
            },
            body: JSON.stringify({
                query,
                history: appState.teacherHistory.slice(-6),
                lang: appState.teacherLang || 'uk',
                think: !!appState.teacherThink
            }),
            signal: controller.signal
        });

        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        if (!resp.body) throw new Error('Немає body в SSE-відповіді');

        const reader = resp.body.getReader();
        const decoder = new TextDecoder('utf-8');
        let sseBuf = '';

        while (true) {
            const { value, done } = await reader.read();
            if (done) break;
            sseBuf += decoder.decode(value, { stream: true });

            // Події розділяються порожнім рядком (\n\n). Обробляємо тільки завершені.
            let sepIdx;
            while ((sepIdx = sseBuf.indexOf('\n\n')) !== -1) {
                const raw = sseBuf.slice(0, sepIdx);
                sseBuf = sseBuf.slice(sepIdx + 2);

                // Кожен SSE-event може мати кілька `data:` рядків; склеюємо
                const lines = raw.split('\n')
                    .filter(l => l.startsWith('data:'))
                    .map(l => l.slice(5).trimStart());
                if (lines.length === 0) continue;

                let event;
                try { event = JSON.parse(lines.join('\n')); }
                catch (e) { console.warn('Bad SSE event', raw); continue; }

                if (event.type === 'sources') {
                    sources = Array.isArray(event.sources) ? event.sources : [];
                    // docs_used=false означає, що RAG не знайшов нічого релевантного —
                    // модель відповідає з власних знань, джерел немає
                    docsUsed = event.docs_used !== false && sources.length > 0;
                    setStatus(appState.teacherThink ? 'Модель роздумує...' : 'Генерую відповідь...', 'info');
                } else if (event.type === 'think' && event.content) {
                    // Стрім роздумів: створюємо бульбашку і вставляємо <details> ПЕРЕД body,
                    // щоб роздуми були зверху, а відповідь — знизу
                    if (!thinkBubble) {
                        removeTeacherTypingBubble(typingEl);
                        const bubble = createTeacherAnswerBubble();
                        const { block, content } = createTeacherThinkBlock();
                        if (bubble) {
                            const body = bubble.querySelector('.teacher-answer-body');
                            if (body) bubble.insertBefore(block, body);
                            else bubble.appendChild(block);
                        }
                        thinkBubble = bubble;
                        thinkBlockEl = block;
                        thinkContentEl = content;
                        answerBubble = bubble;
                    }
                    thinkText += event.content;
                    if (thinkContentEl) {
                        thinkContentEl.textContent = thinkText;
                        // auto-scroll всередині think-блоку
                        thinkContentEl.scrollTop = thinkContentEl.scrollHeight;
                    }
                } else if (event.type === 'delta' && event.content) {
                    // Перший delta — або замінюємо typing bubble, або додаємо в existing
                    // (якщо think-блок уже створив бульбашку)
                    if (!answerBubble) {
                        removeTeacherTypingBubble(typingEl);
                        answerBubble = createTeacherAnswerBubble();
                    }
                    // Якщо був думальний блок — згортаємо його на старті відповіді,
                    // щоб не заважав читати. Користувач може розгорнути вручну.
                    if (thinkBlockEl && answerText === '') {
                        thinkBlockEl.open = false;
                    }
                    answerText += event.content;
                    updateTeacherAnswerBubble(answerBubble, answerText);
                    setStatus('Генерую відповідь...', 'info');
                } else if (event.type === 'done') {
                    tokensUsed = event.tokens_used || 0;
                } else if (event.type === 'error') {
                    gotError = event.message || 'Невідома помилка';
                }
            }
        }
    } catch (err) {
        removeTeacherTypingBubble(typingEl);
        if (err.name === 'AbortError') {
            if (answerBubble) {
                // Додаємо маркер перерваного генерування до частково отриманого тексту
                answerText += '\n\n_…генерацію зупинено._';
                updateTeacherAnswerBubble(answerBubble, answerText);
            } else {
                addTeacherMessage('Генерацію зупинено.', false);
            }
            setStatus('Зупинено', 'info');
        } else {
            console.error('Teacher stream error:', err);
            if (answerBubble) {
                answerText += `\n\n**Помилка:** ${err.message}`;
                updateTeacherAnswerBubble(answerBubble, answerText);
            } else {
                addTeacherMessage(`Помилка: ${err.message}`, false, true);
            }
            setStatus('Помилка', 'error');
        }
    } finally {
        // Прибираємо typing bubble, якщо взагалі не дочекались першого delta
        removeTeacherTypingBubble(typingEl);

        // Якщо сервер явно прислав error-event — покажемо його
        if (gotError && !answerText) {
            addTeacherMessage(`Помилка: ${gotError}`, false, true);
            setStatus('Помилка', 'error');
        } else if (answerBubble && answerText) {
            if (docsUsed && sources.length) {
                // Додаємо блок джерел під готовою відповіддю
                answerBubble.appendChild(renderTeacherSources(sources));
            } else {
                // RAG нічого релевантного не знайшов → модель відповідала з пам'яті.
                // Показуємо маркер, щоб користувач знав статус інформації.
                answerBubble.appendChild(renderTeacherNoDocsHint());
            }
        }

        // Зберегти в історію
        if (answerText) {
            const turn = [
                { role: 'user', content: query },
                { role: 'assistant', content: answerText }
            ];
            appState.teacherHistory.push(...turn);
            if (appState.teacherHistory.length > 50) {
                appState.teacherHistory = appState.teacherHistory.slice(-50);
            }
            if (tokensUsed) {
                setStatus(`Готово (${tokensUsed} токенів)`, 'success');
            } else if (!gotError) {
                setStatus('Готово', 'success');
            }
        }

        appState.teacherProcessing = false;
        appState.teacherAbort = null;
        setTeacherLoading(false);
        document.getElementById('teacherInput')?.focus();
    }
}

/**
 * Створює порожню AI-бульбашку для поступового наповнення текстом з SSE-стріму.
 */
function createTeacherAnswerBubble() {
    const messagesDiv = document.getElementById('teacherMessages');
    if (!messagesDiv) return null;

    const wrap = document.createElement('div');
    wrap.className = 'message ai-message markdown-body';
    // Внутрішній body — саме в нього пише updateTeacherAnswerBubble. Це потрібно,
    // щоб перерендер markdown не стирав think-блок або sources-блок, які живуть
    // як сусіди body всередині bubble.
    const body = document.createElement('div');
    body.className = 'teacher-answer-body';
    wrap.appendChild(body);
    messagesDiv.appendChild(wrap);
    messagesDiv.scrollTop = messagesDiv.scrollHeight;

    requestAnimationFrame(() => {
        wrap.style.opacity = '1';
        wrap.style.transform = 'translateY(0)';
    });
    return wrap;
}

/**
 * Перемальовує вміст бульбашки, рендерячи накопичений текст як Markdown.
 * Пише в .teacher-answer-body, не торкаючись sibling-елементів (think-блок, sources).
 * Зберігає скрол вниз, якщо користувач не гортав догори.
 */
function updateTeacherAnswerBubble(bubble, fullText) {
    if (!bubble) return;
    const body = bubble.querySelector('.teacher-answer-body') || bubble;
    const messagesDiv = document.getElementById('teacherMessages');
    const wasAtBottom = messagesDiv
        ? (messagesDiv.scrollHeight - messagesDiv.scrollTop - messagesDiv.clientHeight < 80)
        : true;

    body.innerHTML = renderMarkdown(fullText);
    if (messagesDiv && wasAtBottom) {
        messagesDiv.scrollTop = messagesDiv.scrollHeight;
    }
}

/**
 * Створює згортний <details>-блок для стрімінгу роздумів моделі (think mode).
 * Повертає { block, content } — де content — <div>, куди пишемо текст.
 * Відкритий за замовчуванням — користувач бачить, що модель думає;
 * може згорнути вручну.
 */
function createTeacherThinkBlock() {
    const block = document.createElement('details');
    block.className = 'teacher-think-block';
    block.open = true;

    const summary = document.createElement('summary');
    summary.textContent = 'Роздуми моделі';
    block.appendChild(summary);

    const content = document.createElement('div');
    content.className = 'teacher-think-content';
    block.appendChild(content);

    return { block, content };
}

/**
 * Блокує/розблоковує UI під час генерації у teacher mode:
 * - textarea disabled (не можна редагувати поточний запит)
 * - send-button перемикає іконку send↔stop і отримує клас .stop-mode
 */
function setTeacherLoading(isLoading) {
    const btn = document.getElementById('teacherSendBtn');
    const sendIcon = document.getElementById('teacherSendIcon');
    const stopIcon = document.getElementById('teacherStopIcon');
    const input = document.getElementById('teacherInput');

    if (input) input.disabled = isLoading;
    if (btn) {
        btn.disabled = false; // кнопка завжди активна — бо стає stop-кнопкою
        btn.classList.toggle('stop-mode', isLoading);
        btn.title = isLoading
            ? 'Зупинити генерацію'
            : 'Надіслати (Enter)';
    }
    if (sendIcon) sendIcon.style.display = isLoading ? 'none' : 'flex';
    if (stopIcon) stopIcon.style.display = isLoading ? 'flex' : 'none';
}

/**
 * Додає "пульсуючу" бульбашку у teacherMessages, що означає "AI думає".
 * Повертає DOM-елемент, щоб пізніше прибрати через removeTeacherTypingBubble.
 */
function appendTeacherTypingBubble() {
    const messagesDiv = document.getElementById('teacherMessages');
    if (!messagesDiv) return null;

    const wrap = document.createElement('div');
    wrap.className = 'message ai-message teacher-typing-bubble';
    wrap.innerHTML =
        '<div class="teacher-typing">' +
        '<span>Обмірковую відповідь</span>' +
        '<span class="teacher-typing-dots"><span></span><span></span><span></span></span>' +
        '</div>';
    messagesDiv.appendChild(wrap);
    messagesDiv.scrollTop = messagesDiv.scrollHeight;

    // .message має opacity:0 за замовчуванням — анімуємо fade-in
    requestAnimationFrame(() => {
        wrap.style.opacity = '1';
        wrap.style.transform = 'translateY(0)';
    });
    return wrap;
}

function removeTeacherTypingBubble(el) {
    if (el && el.parentNode) el.parentNode.removeChild(el);
}

function hideTeacherEmptyState() {
    const el = document.getElementById('teacherEmptyState');
    if (el) el.style.display = 'none';
}

/**
 * Додає повідомлення у teacher-view. Для AI-відповідей — рендерить Markdown
 * і додає блок "Джерела" зі списком посилань на MS Learn.
 */
function addTeacherMessage(text, isUser, isError = false, sources = []) {
    const messagesDiv = document.getElementById('teacherMessages');
    if (!messagesDiv) return;

    hideTeacherEmptyState();

    const wrap = document.createElement('div');
    let cls = 'message ';
    if (isUser) cls += 'user-message';
    else if (isError) cls += 'error-message';
    else cls += 'ai-message markdown-body';
    wrap.className = cls;

    if (isUser || isError) {
        wrap.innerHTML = escapeHtml(text).replace(/\n/g, '<br>');
    } else {
        wrap.innerHTML = renderMarkdown(text);
        if (Array.isArray(sources) && sources.length > 0) {
            wrap.appendChild(renderTeacherSources(sources));
        }
    }

    messagesDiv.appendChild(wrap);
    messagesDiv.scrollTop = messagesDiv.scrollHeight;

    // .message має opacity:0 за замовчуванням — анімуємо fade-in
    requestAnimationFrame(() => {
        wrap.style.opacity = '1';
        wrap.style.transform = 'translateY(0)';
    });
}

function renderTeacherSources(sources) {
    const box = document.createElement('div');
    box.className = 'teacher-sources';

    const title = document.createElement('div');
    title.className = 'teacher-sources-title';
    title.textContent = 'Джерела (Microsoft Learn):';
    box.appendChild(title);

    const list = document.createElement('div');
    list.className = 'teacher-sources-list';

    // Показуємо лише унікальні URL (одна стаття може дати кілька чанків)
    const seen = new Set();
    sources.forEach(s => {
        const key = s.url || s.title;
        if (!key || seen.has(key)) return;
        seen.add(key);

        const row = document.createElement('div');
        if (s.url) {
            const a = document.createElement('a');
            a.className = 'teacher-source-link';
            a.href = s.url;
            a.target = '_blank';
            a.rel = 'noopener noreferrer';
            a.textContent = s.title || s.url;
            row.appendChild(a);
        } else {
            const span = document.createElement('span');
            span.textContent = s.title || '(без назви)';
            row.appendChild(span);
        }
        if (s.section) {
            const sec = document.createElement('span');
            sec.className = 'teacher-source-section';
            sec.textContent = ' — ' + s.section;
            row.appendChild(sec);
        }
        list.appendChild(row);
    });

    box.appendChild(list);
    return box;
}

/**
 * Маркер для відповідей, які не спиралися на RAG-документацію
 * (quality gate відкинув низькорелевантні фрагменти).
 * Показує користувачу, що інформація — зі знань моделі.
 */
function renderTeacherNoDocsHint() {
    const box = document.createElement('div');
    box.className = 'teacher-sources teacher-no-docs';

    const title = document.createElement('div');
    title.className = 'teacher-sources-title';
    title.textContent = 'Без прив\'язки до документації';
    box.appendChild(title);

    const body = document.createElement('div');
    body.className = 'teacher-no-docs-body';
    body.textContent = 'Релевантних фрагментів документації для цього запиту не знайдено — відповідь базується на загальних знаннях моделі про Excel.';
    box.appendChild(body);

    return box;
}

// ==================== ОТРИМАННЯ ДАНИХ З EXCEL ====================
async function getTableData() {
    try {
        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const usedRange = sheet.getUsedRange();

            usedRange.load("values");
            sheet.load("name");

            await context.sync();

            const values = usedRange.values;

            if (values.length === 0) return null;

            const headers = values[0].map(h => String(h || ''));
            const rows = values.slice(1).map(row =>
                row.map(cell => {
                    if (cell === null || cell === undefined) return '';
                    if (typeof cell === 'number') return cell;
                    return String(cell);
                })
            );

            return {
                headers: headers,
                rows: rows,
                sheet_name: sheet.name
            };
        });

    } catch (error) {
        console.error('Error reading Excel data:', error);

        if (error.code === 'ItemNotFound' || error.code === 'InvalidReference' || error.message.includes('empty')) {
            return null;
        }

        throw new Error(`Не вдалося прочитати дані: ${error.message}`);
    }
}

// ==================== БАГАТОЛИСТКОВА ІНДЕКСАЦІЯ (Workbook RAG) ====================

/**
 * Зібрати компактне представлення ВСІХ листів workbook для індексації.
 *
 * Для кожного листа повертаємо:
 *   - name
 *   - headers (рядок 1)
 *   - sample_rows (перші 5 рядків даних)
 *   - bounds (адреса A1:LR), row_count, col_count
 *
 * Це посилається на /api/workbook/index, де backend будує одне embedding
 * на лист (nomic-embed-text) і тримає у пам'яті. Подальші запити
 * «де я записав витрати?» проходять через ReACT-тулу search_workbook.
 *
 * Для великих workbooks (50+ листів × 1000 рядків) цей виклик може зайняти
 * 5-10 секунд (limit by usedRange().values для кожного листа). Через це
 * індексація — explicit user action (кнопка), не автоматична.
 */
async function collectAllSheets() {
    return await Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();

        const out = [];
        for (const sheet of sheets.items) {
            try {
                const used = sheet.getUsedRangeOrNullObject();
                used.load(["values", "address", "rowCount", "columnCount", "isNullObject"]);
                await context.sync();
                if (used.isNullObject) {
                    out.push({
                        name: sheet.name,
                        headers: [],
                        sample_rows: [],
                        bounds: "",
                        row_count: 0,
                        col_count: 0,
                    });
                    continue;
                }
                const values = used.values || [];
                const headers = values.length ? values[0].map(h => String(h ?? '')) : [];
                // Беремо лише перші 5 data-рядків — їх достатньо для семантики
                const sampleRows = values.slice(1, 6).map(row =>
                    row.map(cell => {
                        if (cell === null || cell === undefined) return '';
                        if (typeof cell === 'number') return cell;
                        return String(cell);
                    })
                );
                // Витягаємо тільки A1:... частину з 'Sheet1!A1:F250'
                const fullAddr = used.address || '';
                const bounds = fullAddr.includes('!') ? fullAddr.split('!')[1] : fullAddr;
                out.push({
                    name: sheet.name,
                    headers: headers,
                    sample_rows: sampleRows,
                    bounds: bounds,
                    row_count: Math.max(0, (used.rowCount || 0) - 1),
                    col_count: used.columnCount || 0,
                });
            } catch (e) {
                console.warn(`[Workbook] couldn't read sheet ${sheet.name}:`, e);
                out.push({
                    name: sheet.name, headers: [], sample_rows: [],
                    bounds: "", row_count: 0, col_count: 0,
                });
            }
        }
        return out;
    });
}

/**
 * Отримати або згенерувати стабільний workbook_id для поточного файлу.
 * Зберігаємо у sessionStorage, щоб уся сесія використовувала той самий ID
 * (інакше кожен запит триггерив би новий індекс).
 */
function getWorkbookId() {
    const KEY = 'excelAIAssistant.workbookId';
    let id = sessionStorage.getItem(KEY);
    if (!id) {
        id = 'wb-' + Math.random().toString(36).slice(2, 10) + '-' + Date.now();
        try { sessionStorage.setItem(KEY, id); } catch (_) {}
    }
    return id;
}

/**
 * Натиснення на кнопку «Index workbook». Збирає всі листи, шле на
 * backend, показує результат у чаті як info-меседж.
 */
async function handleIndexWorkbook() {
    const btn = document.getElementById('indexWorkbookBtn');
    if (btn) {
        btn.disabled = true;
        btn.textContent = 'Індексую…';
    }
    try {
        addMessage('Збираю дані з усіх листів workbook…', false);
        const sheets = await collectAllSheets();
        if (!sheets.length) {
            addMessage('Немає листів для індексації.', false, true);
            return;
        }
        const workbook_id = getWorkbookId();
        const apiUrl = appState.apiBaseUrl || 'http://localhost:8000';
        const response = await fetch(`${apiUrl}/api/workbook/index`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ workbook_id, sheets }),
        });
        if (!response.ok) {
            throw new Error(`HTTP ${response.status}: ${await response.text()}`);
        }
        const data = await response.json();
        const sheetsList = sheets.map(s => `• ${s.name}${s.row_count ? ` (${s.row_count} рядків)` : ' (порожній)'}`).join('<br>');
        addMessage(
            `Workbook проіндексовано: ${data.sheets_indexed} листів` +
            (data.skipped ? `, пропущено ${data.skipped} порожніх` : '') +
            `.<br><br>Тепер агент може шукати по всіх листах через запити типу:<br>` +
            `• «де я записав витрати?»<br>` +
            `• «на якому листі продажі?»<br>` +
            `• «знайди лист зі співробітниками»<br><br>` +
            `<details><summary>Перелік листів</summary>${sheetsList}</details>`,
            false
        );
    } catch (e) {
        console.error('[Workbook Index] error:', e);
        addMessage(`Помилка індексації workbook: ${e.message}`, false, true);
    } finally {
        if (btn) {
            btn.disabled = false;
            btn.textContent = 'Index workbook';
        }
    }
}

// ==================== ОТРИМАННЯ ВИДІЛЕННЯ ====================
async function getSelection() {
    try {
        return await Excel.run(async (context) => {
            const selected = context.workbook.getSelectedRange();
            selected.load("address, cellCount");
            await context.sync();

            const fullAddr = selected.address;
            const addr = fullAddr.includes('!') ? fullAddr.split('!')[1] : fullAddr;
            const cellCount = selected.cellCount;

            // Завантажити значення тільки для розумних розмірів (≤500 комірок)
            let values = null;
            if (cellCount > 1 && cellCount <= 500) {
                selected.load("values");
                await context.sync();
                values = selected.values;
            }

            return {
                address: addr,
                cell_count: cellCount,
                values: values
            };
        });
    } catch (error) {
        console.error('Error reading selection:', error);
        return null;
    }
}

// ==================== НАДСИЛАННЯ ЗАПИТУ НА ВИКОНАННЯ ДІЇ ====================
async function sendExecuteRequest(query, tableData, selection = null, retryCount = 0) {
    try {
        const requestBody = {
            query: query,
            table_data: tableData,
            selection: selection,
            history: appState.chatHistory.slice(-6),
            platform: appState.currentPlatform,
            // Передаємо стабільний workbook_id, щоб ReACT-агент міг шукати
            // по всіх раніше проіндексованих листах через search_workbook.
            workbook_id: getWorkbookId(),
        };

        // Create abort controller — shared via appState so stop button can access it
        const controller = new AbortController();
        appState.abortController = controller;
        const timeoutId = setTimeout(() => controller.abort(), CONFIG.REQUEST_TIMEOUT);

        const response = await fetch(`${CONFIG.API_URL}/api/execute`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(requestBody),
            signal: controller.signal
        });

        clearTimeout(timeoutId);

        if (!response.ok) {
            const errorText = await response.text();
            throw new Error(`Server error: ${response.status} - ${errorText}`);
        }

        return await response.json();

    } catch (error) {
        if (error.name === 'AbortError') {
            // Re-throw as AbortError so the caller can distinguish stop vs timeout
            throw error;
        }

        if (retryCount < CONFIG.MAX_RETRIES && appState.abortController && !appState.abortController.signal.aborted) {
            console.log(`Retry ${retryCount + 1}/${CONFIG.MAX_RETRIES}`);
            await new Promise(resolve => setTimeout(resolve, CONFIG.RETRY_DELAY));
            return sendExecuteRequest(query, tableData, selection, retryCount + 1);
        }

        throw error;
    }
}

// ==================== ФОРМУЛА З NL ====================
/**
 * Генерація Excel-формули з опису природною мовою + автовставка в клітинку.
 * Приклад: "середнє значення продажів за кожен місяць" →
 *   модель повертає {formula: "=AVERAGEIFS(...)", target_cell: "D2"}, і
 *   виконуємо той самий apply_formula action, що і зі звичайного execute-пайплайну.
 */
async function handleFormulaRequest() {
    if (appState.isProcessing) {
        if (appState.abortController) {
            appState.abortController.abort();
        }
        return;
    }

    const queryInput = document.getElementById('queryInput');
    const description = queryInput.value.trim();

    if (!description) {
        setStatus('Опишіть, яку формулу згенерувати (напр. "середнє продажів за місяць")', 'warning');
        return;
    }

    if (!appState.isConnected) {
        addMessage('Backend недоступний. Перевірте з\'єднання.', false, true);
        return;
    }

    hideEmptyState();

    // Помічаємо у чаті, що це формульний запит (щоб відрізнити від звичайного)
    addMessage(`ƒx ${description}`, true);
    queryInput.value = '';
    pushPromptHistory(description);

    setLoading(true);
    appState.isProcessing = true;

    try {
        setStatus('Читання контексту Excel...', 'info');
        const tableData = await getTableData();
        const selection = await getSelection();

        setStatus('Генерація формули...', 'info');
        const response = await sendFormulaRequest(description, tableData, selection);

        if (response.status === 'action_required' && response.action) {
            // Multi-action (Варіант B) — маловірогідно для формул, але підтримуємо для однорідності.
            if (Array.isArray(response.actions) && response.actions.length > 1) {
                await runActionsWithPreview({
                    response,
                    query: `[Формула] ${description}`,
                    tokensUsed: response.tokens_used || 0,
                });
            } else if (response.requires_preview || (response.validation_warnings && response.validation_warnings.length)) {
                // Формули ЗАВЖДИ LLM-згенеровані → backend завжди ставить requires_preview=true.
                await runActionWithPreview({
                    response,
                    query: `[Формула] ${description}`,
                    tokensUsed: response.tokens_used || 0,
                });
            } else {
                await runActionAutoExecute({
                    response,
                    query: `[Формула] ${description}`,
                    tokensUsed: response.tokens_used || 0,
                });
            }
        } else if (response.status === 'success' || response.status === 'error') {
            // Модель не змогла побудувати формулу — покажемо пояснення
            addMessage(response.answer, false, response.status === 'error', null, response.tier);
            setStatus(response.status === 'error' ? 'Не вдалося згенерувати формулу' : 'Готово', response.status === 'error' ? 'error' : 'success');
        } else {
            throw new Error(response.answer || 'Невідома відповідь сервера');
        }

    } catch (error) {
        if (error.name === 'AbortError') {
            addMessage('Генерацію формули зупинено.', false);
            setStatus('Зупинено', 'info');
        } else {
            console.error('Formula request error:', error);
            addMessage(`Помилка: ${error.message}`, false, true);
            setStatus('Помилка генерації формули', 'error');
        }
    } finally {
        appState.abortController = null;
        setLoading(false);
        appState.isProcessing = false;
    }
}

async function sendFormulaRequest(description, tableData, selection = null, retryCount = 0) {
    try {
        const requestBody = {
            description: description,
            table_data: tableData,
            selection: selection,
            history: appState.chatHistory.slice(-6),
            platform: appState.currentPlatform
        };

        const controller = new AbortController();
        appState.abortController = controller;
        const timeoutId = setTimeout(() => controller.abort(), CONFIG.REQUEST_TIMEOUT);

        const response = await fetch(`${CONFIG.API_URL}/api/formula/apply`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(requestBody),
            signal: controller.signal
        });

        clearTimeout(timeoutId);

        if (!response.ok) {
            const errorText = await response.text();
            throw new Error(`Server error: ${response.status} - ${errorText}`);
        }

        return await response.json();

    } catch (error) {
        if (error.name === 'AbortError') {
            throw error;
        }

        if (retryCount < CONFIG.MAX_RETRIES && appState.abortController && !appState.abortController.signal.aborted) {
            console.log(`Formula retry ${retryCount + 1}/${CONFIG.MAX_RETRIES}`);
            await new Promise(resolve => setTimeout(resolve, CONFIG.RETRY_DELAY));
            return sendFormulaRequest(description, tableData, selection, retryCount + 1);
        }

        throw error;
    }
}

// ==================== ШВИДКІ ДІЇ ====================
async function handleQuickAction(action) {
    const queries = {
        'summarize': 'Підсумуй основні показники з цієї таблиці',
        'analyze': 'Проаналізуй дані та знайди цікаві тренди',
        'formula': 'Які формули можна використати для аналізу цих даних?'
    };

    const query = queries[action];
    if (!query) return;

    const queryInput = document.getElementById('queryInput');
    queryInput.value = query;
    await handleSendQuery();
}

// ==================== TELEMETRY / SELF-LEARNING FEEDBACK ====================
/**
 * Fire-and-forget повідомлення бекенду про результат виконання/скасування/undo.
 * Мовчки ковтає помилки — логування не має впливати на UX.
 *
 * outcome ∈ 'executed_ok' | 'executed_fail' | 'cancelled' | 'undone' | 'partial'
 */
function sendFeedback(eventId, outcome, options = {}) {
    if (!eventId) return;
    try {
        const payload = { event_id: eventId, outcome };
        if (options.exec_message) payload.exec_message = options.exec_message;
        if (options.step_results) payload.step_results = options.step_results;
        if (options.extra) payload.extra = options.extra;
        // Не await — не блокуємо UI
        fetch(`${CONFIG.API_URL}/api/log/feedback`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(payload),
        }).catch(() => { /* silent */ });
    } catch (_) { /* silent */ }
}

// ==================== UNDO ====================
/**
 * Додати «Відмінити» до останньої action-success картки.
 * Якщо передано eventId — після undo надсилаємо feedback outcome='undone'.
 */
function appendUndoButton(eventId) {
    const messagesDiv = document.getElementById('messages');
    const lastSuccess = messagesDiv.querySelector('.action-success:last-of-type');
    if (!lastSuccess) return;

    if (lastSuccess.querySelector('.undo-btn')) return;

    const btn = document.createElement('button');
    btn.className = 'undo-btn';
    btn.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/></svg> Відмінити`;
    btn.onclick = () => handleUndo(eventId);
    lastSuccess.appendChild(btn);
}

async function handleUndo(eventId) {
    const result = await undoLastAction();

    if (result.success) {
        addMessage(result.message, false, false, 'action-success');
        setStatus('Дію відкочено', 'success');
        if (eventId) sendFeedback(eventId, 'undone', { exec_message: result.message });
    } else {
        addMessage(`Помилка відкату: ${result.message}`, false, true);
        setStatus('Помилка відкату', 'error');
    }

    // Прибрати кнопку undo з попереднього повідомлення
    const allUndoBtns = document.querySelectorAll('.undo-btn');
    allUndoBtns.forEach(btn => btn.remove());
}

// ==================== ACTION PREVIEW (A+B: preview + dry-run validation) ====================
/**
 * Показує картку «пропоную виконати таку дію» у чаті.
 * Користувач клацає Виконати → фактично запускаємо `executeExcelAction(action)`
 * і замінюємо preview-картку на success-повідомлення.
 * Клік Скасувати → прибираємо картку, нічого не робимо.
 *
 * `onConfirm(action)` і `onCancel()` — коллбеки з викликаючого контексту,
 * які знають як логувати успіх/скасування, зберігати в history і т.д.
 */
const ACTION_LABEL_UK = {
    write_cell: 'Запис у клітинку',
    fill_range: 'Заповнення діапазону',
    write_table: 'Запис таблиці',
    read_cell: 'Читання клітинки',
    read_range: 'Читання діапазону',
    apply_formula: 'Застосування формули',
    clear_range: 'Очищення діапазону',
    format_range: 'Форматування',
    sort_range: 'Сортування',
    create_chart: 'Створення діаграми',
    insert_column: 'Вставка стовпця',
    delete_column: 'Видалення стовпця',
    filter_data: 'Фільтрація даних',
    merge_cells: 'Обʼєднання клітинок',
    unmerge_cells: 'Розʼєднання клітинок',
    copy_range: 'Копіювання діапазону',
    fill_formula: 'Заповнення формулою',
    clear_matching_cells: 'Очищення клітинок за умовою',
    swap_cells: 'Міняю місцями клітинки',
    swap_ranges: 'Міняю місцями діапазони',
    delete_rows_matching: 'Видалення рядків за умовою',
    highlight_matching_cells: 'Підсвічування клітинок за умовою',
};

const PARAM_LABEL_UK = {
    cell: 'Клітинка',
    range: 'Діапазон',
    value: 'Значення',
    formula: 'Формула',
    format_type: 'Тип форматування',
    color: 'Колір',
    column: 'Стовпець',
    ascending: 'За зростанням',
    chart_type: 'Тип діаграми',
    data_range: 'Діапазон даних',
    title: 'Заголовок',
    row_index: 'Номер рядка',
    start_cell: 'Початкова клітинка',
    data: 'Дані',
    condition: 'Умова',
    source: 'Звідки',
    destination: 'Куди',
    count: 'Кількість',
    direction: 'Напрямок',
    operator: 'Оператор',
    cell_a: 'Перша клітинка',
    cell_b: 'Друга клітинка',
    range_a: 'Перший діапазон',
    range_b: 'Другий діапазон',
    seed_values: 'Початкові значення',
};

/**
 * Render the ReACT trace block — chain-of-thought visualisation for the
 * agent loop. Each step is one of:
 *   thinking — LLM thought + tool call + observation (read-only inspection)
 *   action   — LLM thought + tool call queued in the plan
 *   final    — LLM signaled "done" with a summary message
 *   error    — parse / tool / validation error (model can recover)
 *
 * Goal: make the agent's reasoning VISIBLE to the user. Without this
 * panel ReACT is indistinguishable from a regular composite preview;
 * with it, the user sees the think→act→observe→repeat cycle.
 *
 * Returns HTML string OR empty string if no trace.
 */
function _renderReactTrace(trace) {
    if (!Array.isArray(trace) || trace.length === 0) return '';

    // Text-only маркери замість emoji — ліва-border колір у CSS
    // (.react-step-thinking/-action/-final/-error) вже несе візуальну
    // різницю; тут просто короткі лейбли для prefix.
    const ICONS = {
        thinking: '[?]',   // server-side inspection
        action:   '[*]',   // queued for execution
        final:    '[=]',
        error:    '[!]',
    };
    const KIND_LABEL = {
        thinking: 'inspect',
        action:   'queue',
        final:    'final',
        error:    'error',
    };

    const rows = trace.map(step => {
        const icon = ICONS[step.kind] || '·';
        const kindClass = `react-step-${step.kind || 'generic'}`;
        const num = `<span class="react-step-num">${step.iteration}.</span>`;

        // Thought line (if present)
        const thoughtHtml = step.thought
            ? `<div class="react-thought">Думка: ${escapeHtml(step.thought)}</div>`
            : '';

        // Tool/params line
        let toolHtml = '';
        if (step.tool) {
            const paramsCompact = Object.entries(step.params || {})
                .map(([k, v]) => {
                    const sv = Array.isArray(v) ? `[${v.length}]` : String(v);
                    return `${escapeHtml(k)}=${escapeHtml(sv).slice(0, 30)}`;
                })
                .join(', ');
            toolHtml = `<div class="react-tool">${icon} <code>${escapeHtml(step.tool)}</code>${paramsCompact ? `(${paramsCompact})` : ''}</div>`;
        }

        // Observation / final message / parse error
        let obsHtml = '';
        if (step.kind === 'final' && step.final_message) {
            obsHtml = `<div class="react-obs react-obs--final">${icon} ${escapeHtml(step.final_message)}</div>`;
        } else if (step.kind === 'error' && step.parse_error) {
            obsHtml = `<div class="react-obs react-obs--error">${icon} ${escapeHtml(step.parse_error)}</div>`;
        } else if (step.observation) {
            obsHtml = `<div class="react-obs">Результат: ${escapeHtml(step.observation)}</div>`;
        }

        return `<li class="react-step ${kindClass}">${num} ${thoughtHtml}${toolHtml}${obsHtml}</li>`;
    }).join('');

    const stepsCount = trace.length;
    const actionsCount = trace.filter(s => s.kind === 'action').length;
    const summary = `ReACT trace: ${stepsCount} крок${stepsCount === 1 ? '' : 'ів'}, ${actionsCount} дій у плані`;

    return `
        <details class="react-trace" open>
            <summary class="react-trace-summary">${summary}</summary>
            <ol class="react-trace-steps">${rows}</ol>
        </details>
    `;
}

function renderActionPreview(answerText, action, warnings, onConfirm, onCancel, tier = null, reactTrace = null) {
    hideEmptyState();

    const messagesDiv = document.getElementById('messages');
    const card = document.createElement('div');
    card.className = 'message ai-message action-preview-card';

    const actionLabel = ACTION_LABEL_UK[action.action] || action.action;
    const tierBadge = _tierBadgeInfo(tier);
    const tierBadgeHtml = tierBadge
        ? `<span class="tier-badge tier-badge--${tierBadge.cls}" title="Tier: ${tierBadge.label}">${tierBadge.label}</span>`
        : '';

    // Params: pretty list, скорочено для масивів
    const paramsHtml = Object.entries(action.params || {})
        .map(([key, val]) => {
            const label = PARAM_LABEL_UK[key] || key;
            let displayVal;
            if (Array.isArray(val)) {
                // write_table.data — матриця
                const rows = val.length;
                const cols = Array.isArray(val[0]) ? val[0].length : 1;
                const preview = val.slice(0, 3).map(r =>
                    Array.isArray(r) ? r.slice(0, 4).map(c => escapeHtml(String(c))).join(' | ') : escapeHtml(String(r))
                ).join('<br>');
                displayVal = `<span class="preview-meta">${rows}×${cols}</span><br><code class="preview-table">${preview}${val.length > 3 ? '<br>…' : ''}</code>`;
            } else if (typeof val === 'boolean') {
                displayVal = `<code>${val ? 'так' : 'ні'}</code>`;
            } else {
                displayVal = `<code>${escapeHtml(String(val))}</code>`;
            }
            return `<li><span class="preview-param-key">${escapeHtml(label)}:</span> ${displayVal}</li>`;
        })
        .join('');

    // Reasoning (optional)
    const reasoningHtml = action.reasoning
        ? `<div class="preview-reasoning">${escapeHtml(action.reasoning)}</div>`
        : '';

    // Warnings
    const warningsHtml = (warnings && warnings.length > 0)
        ? `<div class="preview-warnings">
              <div class="preview-warnings-title">Увага:</div>
              <ul>${warnings.map(w => `<li>${escapeHtml(w)}</li>`).join('')}</ul>
           </div>`
        : '';

    // Optional header text from answer (e.g. formula markdown)
    const headerHtml = answerText
        ? `<div class="preview-header">${renderMarkdown(answerText)}</div>`
        : '';

    const reactTraceHtml = _renderReactTrace(reactTrace);

    card.innerHTML = `
        ${headerHtml}
        <div class="preview-body">
            <div class="preview-title">
                <span class="preview-icon" aria-hidden="true"></span>
                Пропоную виконати: <strong>${escapeHtml(actionLabel)}</strong>
            </div>
            ${reactTraceHtml}
            <ul class="preview-params">${paramsHtml}</ul>
            ${reasoningHtml}
            ${warningsHtml}
            <div class="preview-actions">
                <button type="button" class="preview-confirm">Виконати</button>
                <button type="button" class="preview-cancel">Скасувати</button>
            </div>
        </div>
        ${tierBadgeHtml}
    `;

    // Animation setup
    card.style.opacity = '0';
    card.style.transform = 'translateY(10px)';
    messagesDiv.appendChild(card);
    messagesDiv.scrollTop = messagesDiv.scrollHeight;
    requestAnimationFrame(() => {
        card.style.opacity = '1';
        card.style.transform = 'translateY(0)';
    });

    const confirmBtn = card.querySelector('.preview-confirm');
    const cancelBtn = card.querySelector('.preview-cancel');

    confirmBtn.addEventListener('click', async () => {
        confirmBtn.disabled = true;
        cancelBtn.disabled = true;
        confirmBtn.textContent = 'Виконую…';
        try {
            await onConfirm(action, card);
        } finally {
            // Позначаємо картку як виконану (блокуємо повторні кліки)
            card.classList.add('action-preview-done');
        }
    });

    cancelBtn.addEventListener('click', () => {
        confirmBtn.disabled = true;
        cancelBtn.disabled = true;
        card.classList.add('action-preview-cancelled');
        // Замінюємо вміст на коротке повідомлення про скасування
        const body = card.querySelector('.preview-body');
        if (body) {
            body.innerHTML = '<div class="preview-cancelled-msg">Дію скасовано користувачем.</div>';
        }
        if (typeof onCancel === 'function') onCancel();
    });

    return card;
}

/**
 * Автовиконання дії — для Tier-1 regex без warnings (як було до preview).
 * Дублює попередній inline-код, щоб handleSendQuery/handleFormulaRequest
 * могли вибрати гілку в одному рядку.
 */
async function runActionAutoExecute({ response, query, tokensUsed }) {
    addMessage(response.answer, false, false, 'action-pending', response.tier);
    setStatus('Виконання дії в Excel...', 'info');

    const result = await executeExcelAction(response.action);
    const eventId = response.event_id;

    if (result.success) {
        addMessage(result.message, false, false, 'action-success');
        if (hasUndo()) appendUndoButton(eventId);
        setStatus(`Дію виконано (${tokensUsed} токенів)`, 'success');
        sendFeedback(eventId, 'executed_ok', { exec_message: result.message });
        _markRepeatFromQuery(query);
    } else {
        addMessage(`Помилка: ${result.message}`, false, true);
        setStatus('Помилка виконання дії', 'error');
        sendFeedback(eventId, 'executed_fail', { exec_message: result.message });
    }

    const actionMessages = [
        { role: 'user', content: query },
        { role: 'assistant', content: `${response.answer}\nРезультат: ${result.message}`, action_data: response.action }
    ];
    appState.chatHistory.push(...actionMessages);
    if (appState.chatHistory.length > 50) appState.chatHistory = appState.chatHistory.slice(-50);
    saveMessagesToSession(actionMessages);
}

/**
 * Показує preview-картку і чекає на confirm/cancel від користувача.
 * Повертає промис, який резолвиться коли картка оброблена.
 */
function runActionWithPreview({ response, query, tokensUsed }) {
    return new Promise((resolve) => {
        const warnings = response.validation_warnings || [];
        const eventId = response.event_id;

        const onConfirm = async (action, cardEl) => {
            setStatus('Виконання дії в Excel...', 'info');
            const result = await executeExcelAction(action);

            // Замість того щоб додавати окреме success-повідомлення,
            // трансформуємо preview-картку у результат — UI чистіший.
            const body = cardEl.querySelector('.preview-body');
            if (result.success) {
                cardEl.classList.remove('action-preview-card');
                cardEl.classList.add('action-success');
                if (body) {
                    body.innerHTML = `<div class="preview-result">${escapeHtml(result.message)}</div>`;
                }
                if (hasUndo()) {
                    // appendUndoButton шукає .action-success:last-of-type — додаємо до cardEl
                    if (!cardEl.querySelector('.undo-btn')) {
                        const btn = document.createElement('button');
                        btn.className = 'undo-btn';
                        btn.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/></svg> Відмінити`;
                        btn.onclick = () => handleUndo(eventId);
                        cardEl.appendChild(btn);
                    }
                }
                setStatus(`Дію виконано (${tokensUsed} токенів)`, 'success');
                sendFeedback(eventId, 'executed_ok', { exec_message: result.message });
                _markRepeatFromQuery(query);
            } else {
                cardEl.classList.remove('action-preview-card');
                cardEl.classList.add('error-message');
                if (body) {
                    body.innerHTML = `<div class="preview-result preview-error">${escapeHtml(result.message)}</div>`;
                }
                setStatus('Помилка виконання дії', 'error');
                sendFeedback(eventId, 'executed_fail', { exec_message: result.message });
            }

            const actionMessages = [
                { role: 'user', content: query },
                {
                    role: 'assistant',
                    content: `${response.answer}\nРезультат: ${result.message}`,
                    action_data: action,
                },
            ];
            appState.chatHistory.push(...actionMessages);
            if (appState.chatHistory.length > 50) appState.chatHistory = appState.chatHistory.slice(-50);
            saveMessagesToSession(actionMessages);

            resolve({ confirmed: true, success: result.success });
        };

        const onCancel = () => {
            setStatus('Дію скасовано', 'info');

            // Лишаємо слід у history щоб модель розуміла, що юзер відмовився
            const actionMessages = [
                { role: 'user', content: query },
                {
                    role: 'assistant',
                    content: `${response.answer}\n[Користувач скасував дію]`,
                    action_data: response.action,
                },
            ];
            appState.chatHistory.push(...actionMessages);
            if (appState.chatHistory.length > 50) appState.chatHistory = appState.chatHistory.slice(-50);
            saveMessagesToSession(actionMessages);

            sendFeedback(eventId, 'cancelled');
            resolve({ confirmed: false });
        };

        renderActionPreview(response.answer, response.action, warnings, onConfirm, onCancel, response.tier, response.react_trace);
    });
}

// ==================== MULTI-ACTION PREVIEW (composite pipeline) ====================
/**
 * Формує HTML-рядки параметрів дії (без <ul>-обгортки), перевикористовується
 * у single- і multi-action preview.
 */
function _formatActionParamsHtml(action) {
    return Object.entries(action.params || {})
        .map(([key, val]) => {
            const label = PARAM_LABEL_UK[key] || key;
            let displayVal;
            if (Array.isArray(val)) {
                const rows = val.length;
                const cols = Array.isArray(val[0]) ? val[0].length : 1;
                const preview = val.slice(0, 3).map(r =>
                    Array.isArray(r) ? r.slice(0, 4).map(c => escapeHtml(String(c))).join(' | ') : escapeHtml(String(r))
                ).join('<br>');
                displayVal = `<span class="preview-meta">${rows}×${cols}</span><br><code class="preview-table">${preview}${val.length > 3 ? '<br>…' : ''}</code>`;
            } else if (typeof val === 'boolean') {
                displayVal = `<code>${val ? 'так' : 'ні'}</code>`;
            } else {
                displayVal = `<code>${escapeHtml(String(val))}</code>`;
            }
            return `<li><span class="preview-param-key">${escapeHtml(label)}:</span> ${displayVal}</li>`;
        })
        .join('');
}

/**
 * Package 3a: групує послідовні дії з однаковим `action` у секції.
 * Повертає масив об'єктів { action, items: [...], startIdx, endIdx }.
 * startIdx/endIdx — 1-based номери кроків у оригінальному pipeline.
 */
function _groupConsecutiveActions(actions) {
    const groups = [];
    let current = null;
    actions.forEach((a, idx) => {
        const step = idx + 1;
        if (current && current.action === a.action) {
            current.items.push(a);
            current.endIdx = step;
        } else {
            current = { action: a.action, items: [a], startIdx: step, endIdx: step };
            groups.push(current);
        }
    });
    return groups;
}

/**
 * Рендерить групу в <li>. Якщо 1 елемент — як звичайний крок (розгорнутий).
 * Якщо ≥2 — як згорнутий заголовок "N-M. Label (count)" з деталями у <details>.
 */
function _renderPreviewGroup(group) {
    const actionLabel = ACTION_LABEL_UK[group.action] || group.action;
    if (group.items.length === 1) {
        const a = group.items[0];
        const paramsHtml = _formatActionParamsHtml(a);
        const reasoningHtml = a.reasoning
            ? `<div class="preview-reasoning">${escapeHtml(a.reasoning)}</div>`
            : '';
        return `
            <li class="preview-step" data-step="${group.startIdx}">
                <div class="preview-step-title">
                    <span class="preview-step-num">${group.startIdx}.</span>
                    <strong>${escapeHtml(actionLabel)}</strong>
                </div>
                <ul class="preview-params">${paramsHtml}</ul>
                ${reasoningHtml}
            </li>
        `;
    }
    // Згорнута секція ≥2 кроків
    const range = `${group.startIdx}–${group.endIdx}`;
    const itemsHtml = group.items.map((a, i) => {
        const paramsHtml = _formatActionParamsHtml(a);
        const reasoningHtml = a.reasoning
            ? `<div class="preview-reasoning">${escapeHtml(a.reasoning)}</div>`
            : '';
        const subStep = group.startIdx + i;
        return `
            <li class="preview-step preview-substep" data-step="${subStep}">
                <div class="preview-step-title">
                    <span class="preview-step-num">${subStep}.</span>
                </div>
                <ul class="preview-params">${paramsHtml}</ul>
                ${reasoningHtml}
            </li>
        `;
    }).join('');
    return `
        <li class="preview-step preview-group" data-range="${range}">
            <details class="preview-group-details">
                <summary class="preview-group-summary">
                    <span class="preview-step-num">${range}.</span>
                    <strong>${escapeHtml(actionLabel)}</strong>
                    <span class="preview-group-count">×${group.items.length}</span>
                </summary>
                <ol class="preview-group-items">${itemsHtml}</ol>
            </details>
        </li>
    `;
}

/**
 * Preview-картка для списку дій (Варіант B: multi-action pipeline).
 * Показує пронумерований список кроків; користувач клацає «Виконати» — ми
 * виконуємо їх послідовно і пропонуємо один merged undo, що відкочує всі кроки.
 */
function renderMultiActionPreview(answerText, actions, warnings, onConfirm, onCancel, tier = null, reactTrace = null) {
    hideEmptyState();

    const messagesDiv = document.getElementById('messages');
    const card = document.createElement('div');
    card.className = 'message ai-message action-preview-card action-preview-multi';
    const tierBadge = _tierBadgeInfo(tier);
    const tierBadgeHtml = tierBadge
        ? `<span class="tier-badge tier-badge--${tierBadge.cls}" title="Tier: ${tierBadge.label}">${tierBadge.label}</span>`
        : '';

    // Package 3a: групуємо послідовні однотипні дії у згорнуті секції.
    // Наприклад, 5× format_range поспіль → один заголовок "1-5. Форматування (5)"
    // з кнопкою «Розгорнути». Це полегшує огляд довгих pipeline'ів.
    const groups = _groupConsecutiveActions(actions);
    const stepsHtml = groups.map((grp) => _renderPreviewGroup(grp)).join('');

    const warningsHtml = (warnings && warnings.length > 0)
        ? `<div class="preview-warnings">
              <div class="preview-warnings-title">Увага:</div>
              <ul>${warnings.map(w => `<li>${escapeHtml(w)}</li>`).join('')}</ul>
           </div>`
        : '';

    const headerHtml = answerText
        ? `<div class="preview-header">${renderMarkdown(answerText)}</div>`
        : '';

    const reactTraceHtml = _renderReactTrace(reactTrace);

    card.innerHTML = `
        ${headerHtml}
        <div class="preview-body">
            <div class="preview-title">
                <span class="preview-icon" aria-hidden="true"></span>
                Пропоную виконати <strong>${actions.length}</strong> ${actions.length > 1 ? 'кроки' : 'крок'}:
            </div>
            ${reactTraceHtml}
            <ol class="preview-steps">${stepsHtml}</ol>
            ${warningsHtml}
            <div class="preview-actions">
                <button type="button" class="preview-confirm">Виконати всі</button>
                <button type="button" class="preview-cancel">Скасувати</button>
            </div>
        </div>
        ${tierBadgeHtml}
    `;

    card.style.opacity = '0';
    card.style.transform = 'translateY(10px)';
    messagesDiv.appendChild(card);
    messagesDiv.scrollTop = messagesDiv.scrollHeight;
    requestAnimationFrame(() => {
        card.style.opacity = '1';
        card.style.transform = 'translateY(0)';
    });

    const confirmBtn = card.querySelector('.preview-confirm');
    const cancelBtn = card.querySelector('.preview-cancel');

    confirmBtn.addEventListener('click', async () => {
        confirmBtn.disabled = true;
        cancelBtn.disabled = true;
        confirmBtn.textContent = 'Виконую…';
        try {
            await onConfirm(actions, card);
        } finally {
            card.classList.add('action-preview-done');
        }
    });

    cancelBtn.addEventListener('click', () => {
        confirmBtn.disabled = true;
        cancelBtn.disabled = true;
        card.classList.add('action-preview-cancelled');
        const body = card.querySelector('.preview-body');
        if (body) {
            body.innerHTML = '<div class="preview-cancelled-msg">Дію скасовано користувачем.</div>';
        }
        if (typeof onCancel === 'function') onCancel();
    });

    return card;
}

/**
 * Виконати merged undo — відкотити останні N дій (що були додані цією pipeline).
 * Викликається з кнопки «Відмінити» у success-картці multi-action.
 * `eventId` — event_id того pipeline (для feedback-логування).
 */
async function handleMergedUndo(count, eventId) {
    if (!count || count <= 0) return;

    let successCount = 0;
    let lastMessage = '';
    let hadError = false;

    for (let i = 0; i < count; i++) {
        if (!hasUndo()) break;
        const result = await undoLastAction();
        if (result.success) {
            successCount += 1;
            lastMessage = result.message;
        } else {
            hadError = true;
            lastMessage = result.message;
            break;
        }
    }

    if (successCount > 0 && !hadError) {
        addMessage(`Відкочено ${successCount} ${successCount === 1 ? 'крок' : 'кроки'}`, false, false, 'action-success');
        setStatus('Дії відкочено', 'success');
        sendFeedback(eventId, 'undone', {
            exec_message: `Rolled back ${successCount} steps`,
            extra: { undo_success_count: successCount },
        });
    } else if (successCount > 0 && hadError) {
        addMessage(`Частково відкочено (${successCount}). Далі: ${lastMessage}`, false, true);
        setStatus('Частковий відкат', 'error');
        sendFeedback(eventId, 'partial', {
            exec_message: `Partial undo: ${successCount} ok, then failed: ${lastMessage}`,
            extra: { undo_success_count: successCount, undo_error: lastMessage },
        });
    } else {
        addMessage(`Помилка відкату: ${lastMessage || 'немає дій'}`, false, true);
        setStatus('Помилка відкату', 'error');
    }

    const allUndoBtns = document.querySelectorAll('.undo-btn');
    allUndoBtns.forEach(btn => btn.remove());
}

/**
 * Показати multi-action preview і послідовно виконати список дій.
 * Успіх/помилка по кожному кроку збираються у підсумок; одна кнопка undo
 * відкочує всі ті кроки, що фактично потрапили у undoStack.
 */
function runActionsWithPreview({ response, query, tokensUsed }) {
    return new Promise((resolve) => {
        const warnings = response.validation_warnings || [];
        const actions = response.actions || [];
        const eventId = response.event_id;

        const onConfirm = async (actionList, cardEl) => {
            setStatus('Виконання кроків у Excel...', 'info');

            const results = [];
            let stoppedAt = null;
            const undoDepthBefore = (typeof getUndoDepth === 'function')
                ? getUndoDepth()
                : null;

            for (let i = 0; i < actionList.length; i++) {
                const step = actionList[i];
                try {
                    const res = await executeExcelAction(step);
                    results.push(res);
                    if (!res.success) {
                        stoppedAt = i;
                        break;
                    }
                } catch (err) {
                    results.push({ success: false, message: err && err.message ? err.message : String(err) });
                    stoppedAt = i;
                    break;
                }
            }

            const successCount = results.filter(r => r.success).length;
            const allSuccess = stoppedAt === null && successCount === actionList.length;

            // Кількість undo-записів, доданих цією pipeline (для merged-undo).
            const undoAdded = (undoDepthBefore !== null && typeof getUndoDepth === 'function')
                ? Math.max(0, getUndoDepth() - undoDepthBefore)
                : successCount;

            const body = cardEl.querySelector('.preview-body');
            if (allSuccess) {
                cardEl.classList.remove('action-preview-card');
                cardEl.classList.add('action-success');
                const stepLines = results
                    .map((r, idx) => `<li>Крок ${idx + 1}: ${escapeHtml(r.message)}</li>`)
                    .join('');
                if (body) {
                    body.innerHTML = `
                        <div class="preview-result">Усі ${actionList.length} кроки виконано</div>
                        <ul class="preview-step-results">${stepLines}</ul>
                    `;
                }
                if (undoAdded > 0) {
                    const btn = document.createElement('button');
                    btn.className = 'undo-btn';
                    btn.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/></svg> Відмінити всі (${undoAdded})`;
                    btn.onclick = () => handleMergedUndo(undoAdded, eventId);
                    cardEl.appendChild(btn);
                }
                setStatus(`Виконано ${actionList.length} кроків (${tokensUsed} токенів)`, 'success');
                sendFeedback(eventId, 'executed_ok', {
                    exec_message: `${actionList.length} steps OK`,
                    step_results: results.map((r, idx) => ({ step: idx + 1, success: r.success, message: r.message })),
                });
                _markRepeatFromQuery(query);
            } else {
                cardEl.classList.remove('action-preview-card');
                cardEl.classList.add('error-message');
                const stepLines = results
                    .map((r, idx) => `<li>${r.success ? 'OK' : 'FAIL'} Крок ${idx + 1}: ${escapeHtml(r.message)}</li>`)
                    .join('');
                const remaining = actionList.length - results.length;
                const remainingLine = remaining > 0
                    ? `<li class="preview-step-skipped">⊘ Пропущено кроків: ${remaining}</li>`
                    : '';
                if (body) {
                    body.innerHTML = `
                        <div class="preview-result preview-error">Pipeline зупинено на кроці ${(stoppedAt ?? results.length - 1) + 1}</div>
                        <ul class="preview-step-results">${stepLines}${remainingLine}</ul>
                    `;
                }
                // Якщо частина кроків встигла пройти — пропонуємо відкотити їх
                if (undoAdded > 0) {
                    const btn = document.createElement('button');
                    btn.className = 'undo-btn';
                    btn.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/></svg> Відмінити успішні (${undoAdded})`;
                    btn.onclick = () => handleMergedUndo(undoAdded, eventId);
                    cardEl.appendChild(btn);
                }
                setStatus('Помилка під час виконання pipeline', 'error');
                sendFeedback(eventId, successCount > 0 ? 'partial' : 'executed_fail', {
                    exec_message: `Pipeline stopped at step ${(stoppedAt ?? results.length - 1) + 1}`,
                    step_results: results.map((r, idx) => ({ step: idx + 1, success: r.success, message: r.message })),
                    extra: { success_count: successCount, total: actionList.length },
                });
            }

            const resultSummary = results
                .map((r, idx) => `Крок ${idx + 1}: ${r.success ? 'OK' : 'Помилка'} — ${r.message}`)
                .join('\n');
            const actionMessages = [
                { role: 'user', content: query },
                {
                    role: 'assistant',
                    content: `${response.answer}\nРезультат:\n${resultSummary}`,
                    action_data: actionList,
                },
            ];
            appState.chatHistory.push(...actionMessages);
            if (appState.chatHistory.length > 50) appState.chatHistory = appState.chatHistory.slice(-50);
            saveMessagesToSession(actionMessages);

            resolve({ confirmed: true, success: allSuccess, successCount, total: actionList.length });
        };

        const onCancel = () => {
            setStatus('Дію скасовано', 'info');
            const actionMessages = [
                { role: 'user', content: query },
                {
                    role: 'assistant',
                    content: `${response.answer}\n[Користувач скасував pipeline (${actions.length} кроків)]`,
                    action_data: actions,
                },
            ];
            appState.chatHistory.push(...actionMessages);
            if (appState.chatHistory.length > 50) appState.chatHistory = appState.chatHistory.slice(-50);
            saveMessagesToSession(actionMessages);
            sendFeedback(eventId, 'cancelled', { extra: { actions_count: actions.length } });
            resolve({ confirmed: false });
        };

        renderMultiActionPreview(response.answer, actions, warnings, onConfirm, onCancel, response.tier, response.react_trace);
    });
}

// ==================== EMPTY STATE ====================
function hideEmptyState() {
    const empty = document.getElementById('emptyState');
    if (empty) empty.remove();
}

// ==================== ДОДАВАННЯ ПОВІДОМЛЕННЯ ====================
/**
 * Повертає пару (label, css-suffix) для бейджа Tier.
 * null → бейдж не показується.
 */
function _tierBadgeInfo(tier) {
    if (!tier) return null;
    const t = String(tier).toLowerCase();
    if (t === 'regex') return { label: 'regex', cls: 'regex' };
    if (t === 'llm' || t === 'llm_tools') return { label: 'LLM', cls: 'llm' };
    if (t === 'chat' || t === 'llm_chat') return { label: 'chat', cls: 'chat' };
    if (t === 'composite') return { label: 'composite', cls: 'composite' };
    if (t === 'doc') return { label: 'doc', cls: 'doc' };
    // ReACT — багатоетапний агент: thought → tool → observation → ... → план
    if (t === 'react') return { label: 'ReACT', cls: 'react' };
    return { label: t, cls: 'generic' };
}

function addMessage(text, isUser, isError = false, actionType = null, tier = null) {
    hideEmptyState();

    const messagesDiv = document.getElementById('messages');
    const messageDiv = document.createElement('div');

    let className = 'message ';
    if (isUser) {
        className += 'user-message';
    } else if (isError) {
        className += 'error-message';
    } else if (actionType === 'action-success') {
        className += 'ai-message action-success';
    } else if (actionType === 'action-pending') {
        className += 'ai-message action-pending';
    } else {
        className += 'ai-message';
    }

    messageDiv.className = className;

    let html;
    if (isUser || isError) {
        // Для користувацьких/помилкових повідомлень — лише escape + <br>
        html = escapeHtml(text).replace(/\n/g, '<br>');
    } else {
        // Для AI-відповідей — рендеримо Markdown
        html = renderMarkdown(text);
        messageDiv.classList.add('markdown-body');
    }

    // Tier badge — крихітний пілл у правому верхньому кутку AI-повідомлення.
    // Хелпує при тестуванні розуміти, який tier (regex / LLM / chat / composite)
    // обробив запит — без DevTools.
    const badge = _tierBadgeInfo(tier);
    if (badge && !isUser && !isError) {
        html += `<span class="tier-badge tier-badge--${badge.cls}" title="Tier: ${badge.label}">${badge.label}</span>`;
    }

    messageDiv.innerHTML = html;
    messagesDiv.appendChild(messageDiv);

    messagesDiv.scrollTop = messagesDiv.scrollHeight;

    // Анімація появи
    requestAnimationFrame(() => {
        messageDiv.style.opacity = '1';
        messageDiv.style.transform = 'translateY(0)';
    });
}

// ==================== MARKDOWN RENDERING ====================
/**
 * Мінімальний безпечний рендер Markdown для AI-відповідей.
 * Пайплайн: escape → вилучити code-блоки в плейсхолдери → обробити inline
 * Markdown → повернути коди → обгорнути блоки.
 */
function renderMarkdown(src) {
    if (!src) return '';

    const codeBlocks = [];
    const inlineCodes = [];

    // 1) Прибрати ``` fenced code blocks ```
    let text = src.replace(/```([a-zA-Z0-9_+-]*)\n([\s\S]*?)```/g, (_, lang, code) => {
        const idx = codeBlocks.length;
        codeBlocks.push({ lang: lang || '', code });
        return `\u0000CODEBLOCK${idx}\u0000`;
    });

    // 2) Escape HTML у решті тексту
    text = escapeHtml(text);

    // 3) Прибрати `inline code`
    text = text.replace(/`([^`\n]+)`/g, (_, code) => {
        const idx = inlineCodes.length;
        inlineCodes.push(code);
        return `\u0000INLINE${idx}\u0000`;
    });

    // 4) Заголовки (#, ##, ###)
    text = text.replace(/^######\s+(.+)$/gm, '<h6>$1</h6>');
    text = text.replace(/^#####\s+(.+)$/gm, '<h5>$1</h5>');
    text = text.replace(/^####\s+(.+)$/gm, '<h4>$1</h4>');
    text = text.replace(/^###\s+(.+)$/gm, '<h3>$1</h3>');
    text = text.replace(/^##\s+(.+)$/gm, '<h2>$1</h2>');
    text = text.replace(/^#\s+(.+)$/gm, '<h1>$1</h1>');

    // 5) Горизонтальна лінія
    text = text.replace(/^\s*---+\s*$/gm, '<hr>');

    // 6) Посилання [text](url) — тільки http/https, щоб не впустити javascript:
    text = text.replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g,
        (_, label, url) => `<a href="${url}" target="_blank" rel="noopener noreferrer">${label}</a>`);

    // 7) Жирний + курсив
    text = text.replace(/\*\*\*([^*\n]+)\*\*\*/g, '<strong><em>$1</em></strong>');
    text = text.replace(/___([^_\n]+)___/g, '<strong><em>$1</em></strong>');
    text = text.replace(/\*\*([^*\n]+)\*\*/g, '<strong>$1</strong>');
    text = text.replace(/__([^_\n]+)__/g, '<strong>$1</strong>');
    text = text.replace(/(^|[\s(])\*([^*\n]+)\*(?=[\s.,:;!?)]|$)/g, '$1<em>$2</em>');
    text = text.replace(/(^|[\s(])_([^_\n]+)_(?=[\s.,:;!?)]|$)/g, '$1<em>$2</em>');

    // 8) Списки: згрупувати суцільні рядки, що починаються з -, *, 1.
    const lines = text.split('\n');
    const out = [];
    let i = 0;
    while (i < lines.length) {
        const line = lines[i];
        const ul = /^\s*[-*]\s+(.+)$/.exec(line);
        const ol = /^\s*(\d+)\.\s+(.+)$/.exec(line);
        if (ul) {
            const items = [];
            while (i < lines.length) {
                const m = /^\s*[-*]\s+(.+)$/.exec(lines[i]);
                if (!m) break;
                items.push(`<li>${m[1]}</li>`);
                i++;
            }
            out.push(`<ul>${items.join('')}</ul>`);
            continue;
        }
        if (ol) {
            const items = [];
            let start = ol[1];
            while (i < lines.length) {
                const m = /^\s*\d+\.\s+(.+)$/.exec(lines[i]);
                if (!m) break;
                items.push(`<li>${m[1]}</li>`);
                i++;
            }
            out.push(`<ol start="${start}">${items.join('')}</ol>`);
            continue;
        }
        out.push(line);
        i++;
    }
    text = out.join('\n');

    // 9) Підсвічування Excel-формул (не всередині інлайн-коду — вони вже в плейсхолдерах)
    text = text.replace(
        /=([A-ZА-ЯҐЄІЇ0-9()+\-*\/,:\s.$]+)(?=[\s<]|$)/gi,
        '<code class="excel-formula">=$1</code>'
    );

    // 10) Параграфи / переноси рядків:
    // рядки, що не є блоковими тегами, перетворити на <p> блоки,
    // всередині абзацу \n → <br>.
    text = paragraphize(text);

    // 11) Повернути inline code
    text = text.replace(/\u0000INLINE(\d+)\u0000/g, (_, idx) => {
        const code = escapeHtml(inlineCodes[Number(idx)]);
        return `<code>${code}</code>`;
    });

    // 12) Повернути code-блоки
    text = text.replace(/\u0000CODEBLOCK(\d+)\u0000/g, (_, idx) => {
        const { lang, code } = codeBlocks[Number(idx)];
        const safe = escapeHtml(code);
        const cls = lang ? ` class="lang-${escapeHtml(lang)}"` : '';
        return `<pre><code${cls}>${safe}</code></pre>`;
    });

    return text;
}

/** Обгортає не-блокові рядки у <p>, зберігаючи блоки (h1-h6, ul/ol, pre, hr). */
function paragraphize(text) {
    const blocks = text.split(/\n{2,}/);
    const blockTag = /^\s*<(h[1-6]|ul|ol|pre|hr|blockquote|table)[\s>]/i;
    return blocks.map(block => {
        const trimmed = block.trim();
        if (!trimmed) return '';
        if (blockTag.test(trimmed)) return trimmed;
        // Один абзац: одинарні \n стають <br>
        return `<p>${trimmed.replace(/\n/g, '<br>')}</p>`;
    }).join('\n');
}

// ==================== ІНДИКАТОР ЗАВАНТАЖЕННЯ ====================
function setLoading(isLoading) {
    const sendButton = document.getElementById('sendButton');
    const sendIconEl = document.getElementById('sendIcon');
    const stopIconEl = document.getElementById('stopIcon');
    const queryInput = document.getElementById('queryInput');

    if (queryInput) queryInput.disabled = isLoading;

    if (sendButton) {
        // Button stays enabled — it becomes the stop button
        sendButton.disabled = false;
        sendButton.classList.toggle('stop-mode', isLoading);
    }

    if (sendIconEl && stopIconEl) {
        sendIconEl.style.display = isLoading ? 'none' : 'flex';
        stopIconEl.style.display = isLoading ? 'flex' : 'none';
    }
}

// ==================== СТАТУС ====================
function setStatus(message, type = 'info') {
    const statusDiv = document.getElementById('status');
    if (!statusDiv) return;

    statusDiv.textContent = message;

    // В темній темі статус використовує кольори теми
    const colors = {
        'success': '#22c55e',
        'error': '#ef4444',
        'warning': '#f59e0b',
        'info': 'var(--text-muted)'
    };

    statusDiv.style.color = colors[type] || colors.info;

    if (type === 'info') {
        setTimeout(() => {
            if (statusDiv.textContent === message) {
                statusDiv.textContent = '';
            }
        }, 5000);
    }
}

// ==================== ДОДАТКОВІ ФУНКЦІЇ ====================
function clearChat() {
    const messagesDiv = document.getElementById('messages');
    if (messagesDiv) {
        messagesDiv.innerHTML = `
            <div class="empty-state" id="emptyState">
                <svg class="empty-state-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">
                    <rect x="2" y="3" width="20" height="14" rx="2" ry="2"/>
                    <line x1="8" y1="21" x2="16" y2="21"/>
                    <line x1="12" y1="17" x2="12" y2="21"/>
                </svg>
                <div class="empty-state-text">
                    Спробуйте: &laquo;Запиши 100 в A1&raquo;<br>
                    або &laquo;Побудуй графік&raquo;
                </div>
            </div>`;
        appState.chatHistory = [];
    }
}

function exportChatHistory() {
    if (appState.chatHistory.length === 0) {
        setStatus('Немає історії для експорту', 'warning');
        return;
    }

    const text = appState.chatHistory
        .map(msg => `${msg.role === 'user' ? 'Користувач' : 'AI'}: ${msg.content}`)
        .join('\n\n');

    const blob = new Blob([text], { type: 'text/plain' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `chat-history-${new Date().toISOString().slice(0, 10)}.txt`;
    a.click();
    URL.revokeObjectURL(url);

    setStatus('Історію експортовано', 'success');
}

// ==================== ДОКУМЕНТИ ====================

async function checkDocumentStatus() {
    try {
        const response = await fetch(`${CONFIG.API_URL}/api/document`);
        if (!response.ok) return;
        const data = await response.json();
        if (data.has_document && data.document) {
            appState.currentDocument = data.document;
            showDocumentBar(data.document);
        }
    } catch (e) {
        console.error('Document status check failed:', e);
    }
}

async function handleFileUpload() {
    const fileInput = document.getElementById('fileInput');
    const file = fileInput?.files?.[0];
    if (!file) return;

    // Скинути input щоб можна було повторно вибрати той самий файл
    fileInput.value = '';

    if (!appState.isConnected) {
        addMessage('Backend недоступний. Перевірте з\'єднання.', false, true);
        return;
    }

    setStatus('Завантаження документа...', 'info');
    setLoading(true);

    try {
        const formData = new FormData();
        formData.append('file', file);

        const response = await fetch(`${CONFIG.API_URL}/api/upload`, {
            method: 'POST',
            body: formData
        });

        if (!response.ok) {
            const err = await response.json().catch(() => ({ detail: response.statusText }));
            throw new Error(err.detail || 'Помилка завантаження');
        }

        const data = await response.json();
        appState.currentDocument = data.document;
        showDocumentBar(data.document);

        hideEmptyState();
        addMessage(
            `Документ "${data.document.filename}" завантажено.\n` +
            `${data.document.total_chars} символів` +
            (data.document.is_small ? ' (повний текст в контексті)' : ` → ${data.document.total_chunks} фрагментів (RAG)`),
            false
        );
        setStatus('Документ завантажено', 'success');

    } catch (error) {
        console.error('Upload error:', error);
        addMessage(`Помилка завантаження: ${error.message}`, false, true);
        setStatus('Помилка завантаження', 'error');
    } finally {
        setLoading(false);
    }
}

async function handleRemoveDocument() {
    if (!appState.currentDocument) return;

    try {
        const response = await fetch(`${CONFIG.API_URL}/api/document`, { method: 'DELETE' });
        if (!response.ok) throw new Error('Помилка видалення');

        const name = appState.currentDocument.filename;
        appState.currentDocument = null;
        hideDocumentBar();
        addMessage(`Документ "${name}" видалено.`, false);
        setStatus('Документ видалено', 'success');
    } catch (error) {
        console.error('Remove document error:', error);
        setStatus('Помилка видалення документа', 'error');
    }
}

function showDocumentBar(doc) {
    const bar = document.getElementById('documentBar');
    const nameEl = document.getElementById('docFileName');
    const metaEl = document.getElementById('docMeta');
    if (!bar || !nameEl || !metaEl) return;

    nameEl.textContent = doc.filename;
    const sizeKb = Math.round(doc.size_bytes / 1024);
    metaEl.textContent = doc.is_small ? `${sizeKb} KB` : `${sizeKb} KB · ${doc.total_chunks} chunks`;
    bar.style.display = 'flex';
}

function hideDocumentBar() {
    const bar = document.getElementById('documentBar');
    if (bar) bar.style.display = 'none';
}

// ==================== ШАБЛОНИ ТАБЛИЦЬ ====================

const BUILTIN_TEMPLATES = [
    {
        id: 'budget',
        name: 'Бюджет',
        icon: '\u{1F4B0}',
        description: '4 стовпці \u00B7 фінансовий облік',
        headers: ['\u041A\u0430\u0442\u0435\u0433\u043E\u0440\u0456\u044F', '\u041F\u043B\u0430\u043D', '\u0424\u0430\u043A\u0442', '\u0420\u0456\u0437\u043D\u0438\u0446\u044F'],
        sampleRows: [
            ['\u0407\u0436\u0430', 5000, 3200, '=B2-C2'],
            ['\u0422\u0440\u0430\u043D\u0441\u043F\u043E\u0440\u0442', 2000, 1800, '=B3-C3'],
            ['\u0420\u043E\u0437\u0432\u0430\u0433\u0438', 3000, 2500, '=B4-C4']
        ],
        formatting: { headerBold: true, headerFill: '#4f8cff' }
    },
    {
        id: 'schedule',
        name: 'Розклад',
        icon: '\u{1F4C5}',
        description: '4 стовпці \u00B7 планування',
        headers: ['\u0414\u0435\u043D\u044C', '\u0427\u0430\u0441', '\u0417\u0430\u0434\u0430\u0447\u0430', '\u0421\u0442\u0430\u0442\u0443\u0441'],
        sampleRows: [
            ['\u041F\u043E\u043D\u0435\u0434\u0456\u043B\u043E\u043A', '09:00', '\u0417\u0443\u0441\u0442\u0440\u0456\u0447 \u0437 \u043A\u043E\u043C\u0430\u043D\u0434\u043E\u044E', '\u0417\u0430\u043F\u043B\u0430\u043D\u043E\u0432\u0430\u043D\u043E'],
            ['\u0412\u0456\u0432\u0442\u043E\u0440\u043E\u043A', '14:00', '\u041F\u0440\u0435\u0437\u0435\u043D\u0442\u0430\u0446\u0456\u044F', '\u0412 \u043F\u0440\u043E\u0446\u0435\u0441\u0456'],
            ['\u0421\u0435\u0440\u0435\u0434\u0430', '10:00', '\u041A\u043E\u0434-\u0440\u0435\u0432\u2019\u044E', '\u0417\u0430\u043F\u043B\u0430\u043D\u043E\u0432\u0430\u043D\u043E']
        ],
        formatting: { headerBold: true, headerFill: '#22c55e' }
    },
    {
        id: 'inventory',
        name: 'Інвентар',
        icon: '\u{1F4E6}',
        description: '5 стовпців \u00B7 облік товарів',
        headers: ['\u0422\u043E\u0432\u0430\u0440', '\u041A\u0456\u043B\u044C\u043A\u0456\u0441\u0442\u044C', '\u0426\u0456\u043D\u0430', '\u0421\u0443\u043C\u0430', '\u041D\u0430\u044F\u0432\u043D\u0456\u0441\u0442\u044C'],
        sampleRows: [
            ['\u041D\u043E\u0443\u0442\u0431\u0443\u043A', 10, 25000, '=B2*C2', '\u0422\u0430\u043A'],
            ['\u041C\u043E\u043D\u0456\u0442\u043E\u0440', 15, 8000, '=B3*C3', '\u0422\u0430\u043A'],
            ['\u041A\u043B\u0430\u0432\u0456\u0430\u0442\u0443\u0440\u0430', 50, 1200, '=B4*C4', '\u0422\u0430\u043A']
        ],
        formatting: { headerBold: true, headerFill: '#8b5cf6' }
    },
    {
        id: 'contacts',
        name: 'Контакти',
        icon: '\u{1F465}',
        description: '4 стовпці \u00B7 база контактів',
        headers: ['\u0406\u043C\u2019\u044F', '\u0422\u0435\u043B\u0435\u0444\u043E\u043D', 'Email', '\u041A\u043E\u043C\u043F\u0430\u043D\u0456\u044F'],
        sampleRows: [
            ['\u0406\u0432\u0430\u043D \u041F\u0435\u0442\u0440\u0435\u043D\u043A\u043E', '+380501234567', 'ivan@example.com', '\u0422\u041E\u0412 "\u041F\u0440\u0438\u043A\u043B\u0430\u0434"'],
            ['\u041E\u043B\u0435\u043D\u0430 \u041A\u043E\u0432\u0430\u043B\u0435\u043D\u043A\u043E', '+380671234567', 'olena@example.com', '\u0424\u041E\u041F \u041A\u043E\u0432\u0430\u043B\u0435\u043D\u043A\u043E']
        ],
        formatting: { headerBold: true, headerFill: '#f59e0b' }
    },
    {
        id: 'tasks',
        name: 'Задачі',
        icon: '\u2705',
        description: '4 стовпці \u00B7 трекер задач',
        headers: ['\u0417\u0430\u0434\u0430\u0447\u0430', '\u041F\u0440\u0456\u043E\u0440\u0438\u0442\u0435\u0442', '\u0414\u0435\u0434\u043B\u0430\u0439\u043D', '\u0421\u0442\u0430\u0442\u0443\u0441'],
        sampleRows: [
            ['\u041D\u0430\u043F\u0438\u0441\u0430\u0442\u0438 \u0422\u0417', '\u0412\u0438\u0441\u043E\u043A\u0438\u0439', '2024-04-15', '\u0412 \u043F\u0440\u043E\u0446\u0435\u0441\u0456'],
            ['\u0422\u0435\u0441\u0442\u0443\u0432\u0430\u043D\u043D\u044F', '\u0421\u0435\u0440\u0435\u0434\u043D\u0456\u0439', '2024-04-20', '\u041E\u0447\u0456\u043A\u0443\u0454'],
            ['\u0414\u0435\u043F\u043B\u043E\u0439', '\u0412\u0438\u0441\u043E\u043A\u0438\u0439', '2024-04-25', '\u041D\u0435 \u0440\u043E\u0437\u043F\u043E\u0447\u0430\u0442\u043E']
        ],
        formatting: { headerBold: true, headerFill: '#ef4444' }
    },
    {
        id: 'grades',
        name: 'Оцінки',
        icon: '\u{1F4DD}',
        description: '4 стовпці \u00B7 журнал оцінок',
        headers: ['\u0421\u0442\u0443\u0434\u0435\u043D\u0442', '\u041F\u0440\u0435\u0434\u043C\u0435\u0442', '\u0411\u0430\u043B', '\u041E\u0446\u0456\u043D\u043A\u0430'],
        sampleRows: [
            ['\u041F\u0435\u0442\u0440\u0435\u043D\u043A\u043E \u0410.', '\u041C\u0430\u0442\u0435\u043C\u0430\u0442\u0438\u043A\u0430', 92, '\u0412\u0456\u0434\u043C\u0456\u043D\u043D\u043E'],
            ['\u041A\u043E\u0432\u0430\u043B\u0435\u043D\u043A\u043E \u0411.', '\u0424\u0456\u0437\u0438\u043A\u0430', 78, '\u0414\u043E\u0431\u0440\u0435'],
            ['\u0421\u0438\u0434\u043E\u0440\u0435\u043D\u043A\u043E \u0412.', '\u0406\u0441\u0442\u043E\u0440\u0456\u044F', 85, '\u0414\u043E\u0431\u0440\u0435']
        ],
        formatting: { headerBold: true, headerFill: '#4f8cff' }
    }
];

function getCustomTemplates() {
    try {
        return JSON.parse(localStorage.getItem('excel-ai-custom-templates') || '[]');
    } catch {
        return [];
    }
}

function saveCustomTemplates(templates) {
    localStorage.setItem('excel-ai-custom-templates', JSON.stringify(templates));
}

function switchToTemplatesView() {
    document.querySelector('.container').classList.add('templates-active');
    renderTemplates();
}

function switchToChatView() {
    document.querySelector('.container').classList.remove('templates-active');
    hideTemplateForm();
}

function renderTemplates() {
    const builtinContainer = document.getElementById('builtinTemplates');
    const customContainer = document.getElementById('customTemplates');
    const noCustomMsg = document.getElementById('noCustomTemplates');

    if (builtinContainer) {
        builtinContainer.innerHTML = '';
        BUILTIN_TEMPLATES.forEach(tpl => {
            builtinContainer.appendChild(createTemplateCard(tpl, false));
        });
    }

    const custom = getCustomTemplates();
    if (customContainer) {
        customContainer.innerHTML = '';
        custom.forEach(tpl => {
            customContainer.appendChild(createTemplateCard(tpl, true));
        });
    }

    if (noCustomMsg) {
        noCustomMsg.style.display = custom.length === 0 ? 'block' : 'none';
    }
}

function createTemplateCard(template, isCustom) {
    const card = document.createElement('div');
    card.className = 'template-card';

    card.innerHTML =
        '<div class="template-card-icon">' + template.icon + '</div>' +
        '<div class="template-card-info">' +
            '<div class="template-card-name">' + escapeHtml(template.name) + '</div>' +
            '<div class="template-card-desc">' + escapeHtml(template.description) + '</div>' +
        '</div>' +
        (isCustom ? '<button class="template-card-delete" title="Видалити">&times;</button>' : '');

    card.onclick = (e) => {
        if (e.target.closest('.template-card-delete')) return;
        applyTemplate(template);
    };

    if (isCustom) {
        const deleteBtn = card.querySelector('.template-card-delete');
        if (deleteBtn) {
            deleteBtn.onclick = (e) => {
                e.stopPropagation();
                deleteCustomTemplate(template.id);
            };
        }
    }

    return card;
}

function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
}

async function applyTemplate(template) {
    try {
        await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();

            // Write headers
            const headerRange = sheet.getRangeByIndexes(0, 0, 1, template.headers.length);
            headerRange.values = [template.headers];

            // Write sample rows
            if (template.sampleRows && template.sampleRows.length > 0) {
                for (let i = 0; i < template.sampleRows.length; i++) {
                    const row = template.sampleRows[i];
                    for (let j = 0; j < row.length; j++) {
                        const cell = sheet.getRangeByIndexes(i + 1, j, 1, 1);
                        const value = row[j];
                        if (typeof value === 'string' && value.startsWith('=')) {
                            cell.formulas = [[value]];
                        } else {
                            cell.values = [[value]];
                        }
                    }
                }
            }

            // Apply formatting
            if (template.formatting) {
                if (template.formatting.headerBold) {
                    headerRange.format.font.bold = true;
                }
                if (template.formatting.headerFill && template.formatting.headerFill !== 'none') {
                    headerRange.format.fill.color = template.formatting.headerFill;
                    headerRange.format.font.color = '#FFFFFF';
                }
                headerRange.format.autofitColumns();
            }

            await context.sync();
        });

        // Switch back to chat and show success
        switchToChatView();
        hideEmptyState();
        addMessage(
            'Шаблон "' + template.name + '" застосовано (' +
            template.headers.length + ' стовпців' +
            (template.sampleRows ? ', ' + template.sampleRows.length + ' рядків даних' : '') +
            ').',
            false, false, 'action-success'
        );
        setStatus('Шаблон застосовано', 'success');

    } catch (error) {
        console.error('Apply template error:', error);
        addMessage('Помилка застосування шаблону: ' + error.message, false, true);
        setStatus('Помилка шаблону', 'error');
    }
}

function showTemplateForm() {
    const overlay = document.getElementById('templateFormOverlay');
    if (overlay) overlay.style.display = 'flex';

    // Reset form
    const nameInput = document.getElementById('tplName');
    const boldCheck = document.getElementById('tplBoldHeaders');

    if (nameInput) nameInput.value = '';
    if (boldCheck) boldCheck.checked = true;

    // Reset dynamic inputs
    resetDynamicContainer('tplHeadersContainer', 'Стовпець 1', 'headers');
    resetSampleRows();

    // Reset color selection to first
    const swatches = document.querySelectorAll('#tplColorOptions .color-swatch');
    swatches.forEach((s, i) => s.classList.toggle('active', i === 0));
}

function resetDynamicContainer(containerId, placeholder, group) {
    const container = document.getElementById(containerId);
    if (!container) return;
    container.innerHTML = '';
    addDynamicInput(container, placeholder, group, 1);
}

function addDynamicInput(container, placeholderPrefix, group, index) {
    const row = document.createElement('div');
    row.className = 'dynamic-input-row';

    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'template-input dynamic-input';
    input.placeholder = placeholderPrefix.replace(/\d+$/, '') + index;
    input.dataset.group = group;

    const removeBtn = document.createElement('button');
    removeBtn.type = 'button';
    removeBtn.className = 'dynamic-remove-btn';
    removeBtn.innerHTML = '&times;';
    removeBtn.title = 'Видалити';
    removeBtn.style.visibility = 'hidden';

    row.appendChild(input);
    row.appendChild(removeBtn);
    container.appendChild(row);

    // Auto-add next field on input
    input.addEventListener('input', () => {
        const rows = container.querySelectorAll('.dynamic-input-row');
        const lastRow = rows[rows.length - 1];
        const lastInput = lastRow.querySelector('.dynamic-input');

        // If this is the last input and it now has content, add a new one
        if (input === lastInput && input.value.trim() !== '') {
            addDynamicInput(container, placeholderPrefix, group, rows.length + 1);
        }

        // Show/hide remove buttons (hide if only 1 row)
        updateRemoveButtons(container);
    });

    removeBtn.addEventListener('click', () => {
        row.remove();
        updateRemoveButtons(container);
        // Ensure there's always at least one input
        const remaining = container.querySelectorAll('.dynamic-input-row');
        if (remaining.length === 0) {
            addDynamicInput(container, placeholderPrefix, group, 1);
        }
        // Re-number placeholders
        renumberPlaceholders(container, placeholderPrefix);
    });

    updateRemoveButtons(container);
    return input;
}

function updateRemoveButtons(container) {
    const rows = container.querySelectorAll('.dynamic-input-row');
    rows.forEach((row, i) => {
        const btn = row.querySelector('.dynamic-remove-btn');
        if (!btn) return;
        // Show remove on all rows except if it's the only empty one
        const isLast = i === rows.length - 1;
        const input = row.querySelector('.dynamic-input');
        const hasContent = input && input.value.trim() !== '';
        btn.style.visibility = (rows.length <= 1 && !hasContent) || (isLast && !hasContent) ? 'hidden' : 'visible';
    });
}

function renumberPlaceholders(container, prefix) {
    const inputs = container.querySelectorAll('.dynamic-input');
    const base = prefix.replace(/\d+$/, '');
    inputs.forEach((input, i) => {
        input.placeholder = base + (i + 1);
    });
}

function getDynamicValues(containerId) {
    const container = document.getElementById(containerId);
    if (!container) return [];
    const inputs = container.querySelectorAll('.dynamic-input');
    return Array.from(inputs).map(i => i.value.trim()).filter(Boolean);
}

// ---- Sample rows (multi-row support) ----

let sampleRowCount = 0;

function resetSampleRows() {
    sampleRowCount = 0;
    const container = document.getElementById('tplSampleRows');
    if (container) container.innerHTML = '';
    addSampleRow();
}

function addSampleRow() {
    sampleRowCount++;
    const container = document.getElementById('tplSampleRows');
    if (!container) return;

    const group = document.createElement('div');
    group.className = 'sample-row-group';
    group.dataset.rowIndex = sampleRowCount;

    const header = document.createElement('div');
    header.className = 'sample-row-header';

    const label = document.createElement('span');
    label.className = 'sample-row-label';
    label.textContent = '\u0420\u044F\u0434\u043E\u043A ' + sampleRowCount;

    const deleteBtn = document.createElement('button');
    deleteBtn.type = 'button';
    deleteBtn.className = 'dynamic-remove-btn';
    deleteBtn.innerHTML = '&times;';
    deleteBtn.title = '\u0412\u0438\u0434\u0430\u043B\u0438\u0442\u0438 \u0440\u044F\u0434\u043E\u043A';

    deleteBtn.addEventListener('click', () => {
        group.remove();
        renumberSampleRows();
    });

    header.appendChild(label);
    header.appendChild(deleteBtn);

    const inputsDiv = document.createElement('div');
    inputsDiv.className = 'dynamic-inputs';

    group.appendChild(header);
    group.appendChild(inputsDiv);
    container.appendChild(group);

    addDynamicInput(inputsDiv, '\u0417\u043D\u0430\u0447\u0435\u043D\u043D\u044F ', 'sample-' + sampleRowCount, 1);
    updateSampleRowDeleteButtons();
}

function renumberSampleRows() {
    const container = document.getElementById('tplSampleRows');
    if (!container) return;
    const groups = container.querySelectorAll('.sample-row-group');
    groups.forEach((group, i) => {
        const label = group.querySelector('.sample-row-label');
        if (label) label.textContent = '\u0420\u044F\u0434\u043E\u043A ' + (i + 1);
    });
    sampleRowCount = groups.length;
    updateSampleRowDeleteButtons();
}

function updateSampleRowDeleteButtons() {
    const container = document.getElementById('tplSampleRows');
    if (!container) return;
    const groups = container.querySelectorAll('.sample-row-group');
    groups.forEach(group => {
        const btn = group.querySelector('.sample-row-header .dynamic-remove-btn');
        if (btn) btn.style.visibility = groups.length <= 1 ? 'hidden' : 'visible';
    });
}

function getAllSampleRows() {
    const container = document.getElementById('tplSampleRows');
    if (!container) return [];
    const groups = container.querySelectorAll('.sample-row-group');
    const rows = [];
    groups.forEach(group => {
        const inputs = group.querySelectorAll('.dynamic-input');
        const values = Array.from(inputs).map(i => i.value.trim()).filter(Boolean);
        if (values.length > 0) {
            rows.push(values.map(v => {
                const num = Number(v);
                return isNaN(num) ? v : num;
            }));
        }
    });
    return rows;
}

function hideTemplateForm() {
    const overlay = document.getElementById('templateFormOverlay');
    if (overlay) overlay.style.display = 'none';
}

function getSelectedColor() {
    const active = document.querySelector('#tplColorOptions .color-swatch.active');
    return active ? active.dataset.color : '#4f8cff';
}

function saveNewTemplate() {
    const name = document.getElementById('tplName')?.value.trim();
    const boldHeaders = document.getElementById('tplBoldHeaders')?.checked ?? true;
    const headerFill = getSelectedColor();

    if (!name) {
        setStatus('Введіть назву шаблону', 'warning');
        return;
    }

    const headers = getDynamicValues('tplHeadersContainer');
    if (headers.length === 0) {
        setStatus('Введіть хоча б один заголовок', 'warning');
        return;
    }

    const sampleRows = getAllSampleRows();

    const template = {
        id: 'custom_' + Date.now(),
        name: name,
        icon: '\u{1F4CB}',
        description: headers.length + ' стовпців \u00B7 власний шаблон',
        headers: headers,
        sampleRows: sampleRows.length > 0 ? sampleRows : [],
        formatting: {
            headerBold: boldHeaders,
            headerFill: headerFill
        }
    };

    const customs = getCustomTemplates();
    customs.push(template);
    saveCustomTemplates(customs);

    hideTemplateForm();
    renderTemplates();
    setStatus('Шаблон збережено', 'success');
}

function deleteCustomTemplate(id) {
    const customs = getCustomTemplates().filter(t => t.id !== id);
    saveCustomTemplates(customs);
    renderTemplates();
}

function setupTemplateHandlers() {
    const backBtn = document.getElementById('backToChat');
    if (backBtn) backBtn.onclick = switchToChatView;

    const createBtn = document.getElementById('createTemplateBtn');
    if (createBtn) createBtn.onclick = showTemplateForm;

    const saveBtn = document.getElementById('tplSaveBtn');
    if (saveBtn) saveBtn.onclick = saveNewTemplate;

    const cancelBtn = document.getElementById('tplCancelBtn');
    if (cancelBtn) cancelBtn.onclick = hideTemplateForm;

    const addRowBtn = document.getElementById('addSampleRowBtn');
    if (addRowBtn) addRowBtn.onclick = addSampleRow;

    // Color swatch selection
    const colorContainer = document.getElementById('tplColorOptions');
    if (colorContainer) {
        colorContainer.onclick = (e) => {
            const swatch = e.target.closest('.color-swatch');
            if (!swatch) return;
            colorContainer.querySelectorAll('.color-swatch').forEach(s => s.classList.remove('active'));
            swatch.classList.add('active');
        };
    }
}

// ==================== ЗНІМКИ СТАНУ ДОКУМЕНТА ====================

function setupSessionHandlers() {
    const toggleBtn = document.getElementById('snapshotsToggle');
    if (toggleBtn) toggleBtn.onclick = toggleSnapshotsPanel;

    const saveBtn = document.getElementById('saveStateBtn');
    if (saveBtn) saveBtn.onclick = showSaveSnapshotForm;

    const confirmBtn = document.getElementById('snapshotSaveConfirm');
    if (confirmBtn) confirmBtn.onclick = saveSnapshot;

    const cancelBtn = document.getElementById('snapshotSaveCancel');
    if (cancelBtn) cancelBtn.onclick = hideSaveSnapshotForm;
}

// Keep chat auto-save working silently (sessions backend still exists)
async function initSession() {
    const savedId = localStorage.getItem('excel-ai-session-id');
    if (savedId) {
        try {
            const resp = await fetch(`${CONFIG.API_URL}/api/sessions/${savedId}`);
            if (resp.ok) {
                appState.sessionId = savedId;
                return;
            }
        } catch (e) { /* ignore */ }
    }
    try {
        const resp = await fetch(`${CONFIG.API_URL}/api/sessions`, { method: 'POST' });
        if (resp.ok) {
            const session = await resp.json();
            appState.sessionId = session.id;
            localStorage.setItem('excel-ai-session-id', session.id);
        }
    } catch (e) { /* ignore */ }
}

async function saveMessagesToSession(messages) {
    if (!appState.sessionId) return;
    try {
        await fetch(`${CONFIG.API_URL}/api/sessions/${appState.sessionId}/messages`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ messages })
        });
    } catch (e) {
        console.error('Failed to save messages:', e);
    }
}

// ── Snapshots panel ──────────────────────────────────

function toggleSnapshotsPanel() {
    const panel = document.getElementById('snapshotsPanel');
    if (!panel) return;
    const isOpen = panel.style.display !== 'none';
    if (isOpen) {
        panel.style.display = 'none';
    } else {
        panel.style.display = 'flex';
        renderSnapshotsList();
    }
}

function closeSnapshotsPanel() {
    const panel = document.getElementById('snapshotsPanel');
    if (panel) panel.style.display = 'none';
}

async function renderSnapshotsList() {
    const listEl = document.getElementById('snapshotsList');
    if (!listEl) return;

    try {
        const resp = await fetch(`${CONFIG.API_URL}/api/snapshots`);
        if (!resp.ok) return;
        const data = await resp.json();
        const snapshots = data.snapshots || [];

        if (snapshots.length === 0) {
            listEl.innerHTML = '<div class="sessions-empty">Немає збережених станів</div>';
            return;
        }

        listEl.innerHTML = '';
        snapshots.forEach(s => {
            const item = document.createElement('div');
            item.className = 'session-item';

            const info = document.createElement('div');
            info.className = 'session-item-info';

            const name = document.createElement('div');
            name.className = 'session-item-name';
            name.textContent = s.name;

            const meta = document.createElement('div');
            meta.className = 'session-item-date';
            meta.textContent = s.sheet_name + ' \u00B7 ' + s.row_count + '\u00D7' + s.col_count + ' \u00B7 ' + formatSnapshotDate(s.created_at);

            info.appendChild(name);
            info.appendChild(meta);

            const deleteBtn = document.createElement('button');
            deleteBtn.className = 'session-item-delete';
            deleteBtn.innerHTML = '&times;';
            deleteBtn.title = 'Видалити';

            item.appendChild(info);
            item.appendChild(deleteBtn);
            listEl.appendChild(item);

            item.onclick = (e) => {
                if (e.target.closest('.session-item-delete')) return;
                restoreSnapshot(s.id, s.name);
            };

            deleteBtn.onclick = (e) => {
                e.stopPropagation();
                deleteSnapshot(s.id);
            };
        });
    } catch (e) {
        console.error('Failed to load snapshots:', e);
    }
}

// ── Save snapshot ────────────────────────────────────

function showSaveSnapshotForm() {
    const panel = document.getElementById('snapshotsPanel');
    const form = document.getElementById('snapshotSaveForm');
    const input = document.getElementById('snapshotNameInput');
    if (panel) panel.style.display = 'flex';
    if (form) form.style.display = 'flex';
    if (input) {
        const now = new Date();
        input.value = now.toLocaleString('uk-UA', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' });
        input.focus();
        input.select();
    }
    renderSnapshotsList();
}

function hideSaveSnapshotForm() {
    const form = document.getElementById('snapshotSaveForm');
    if (form) form.style.display = 'none';
}

async function saveSnapshot() {
    const input = document.getElementById('snapshotNameInput');
    const name = input?.value.trim();
    if (!name) {
        setStatus('Введіть назву знімку', 'warning');
        return;
    }

    setStatus('Збереження стану...', 'info');

    try {
        const state = await captureDocumentState();
        if (!state) {
            setStatus('Таблиця порожня', 'warning');
            return;
        }

        const resp = await fetch(`${CONFIG.API_URL}/api/snapshots`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                name: name,
                sheet_name: state.sheet_name,
                row_count: state.row_count,
                col_count: state.col_count,
                formulas: state.formulas,
                number_formats: state.number_formats,
                cell_styles: state.cell_styles
            })
        });

        if (!resp.ok) throw new Error('Помилка збереження');

        hideSaveSnapshotForm();
        await renderSnapshotsList();
        setStatus('Стан збережено', 'success');

    } catch (error) {
        console.error('Save snapshot error:', error);
        setStatus('Помилка збереження', 'error');
    }
}

async function captureDocumentState() {
    try {
        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const usedRange = sheet.getUsedRange();

            usedRange.load('formulas, numberFormat, rowCount, columnCount');
            sheet.load('name');

            // Capture per-cell formatting (fill color, font color, bold)
            const cellProps = usedRange.getCellProperties({
                format: {
                    fill: { color: true },
                    font: { color: true, bold: true, italic: true }
                }
            });

            await context.sync();

            // Compact cell styles: only store non-default values, 0 = default
            const cellStyles = cellProps.value.map(row =>
                row.map(cell => {
                    const s = {};
                    const fill = cell.format && cell.format.fill;
                    const font = cell.format && cell.format.font;
                    if (fill && fill.color && fill.color !== '' && fill.color.toUpperCase() !== '#FFFFFF') {
                        s.bg = fill.color;
                    }
                    if (font && font.color && font.color.toUpperCase() !== '#000000') {
                        s.fc = font.color;
                    }
                    if (font && font.bold) s.b = 1;
                    if (font && font.italic) s.i = 1;
                    return Object.keys(s).length > 0 ? s : 0;
                })
            );

            return {
                sheet_name: sheet.name,
                row_count: usedRange.rowCount,
                col_count: usedRange.columnCount,
                formulas: usedRange.formulas,
                number_formats: usedRange.numberFormat,
                cell_styles: cellStyles
            };
        });
    } catch (error) {
        if (error.code === 'ItemNotFound' || error.code === 'InvalidReference') {
            return null;
        }
        throw error;
    }
}

// ── Restore snapshot ─────────────────────────────────

async function restoreSnapshot(snapshotId, snapshotName) {
    setStatus('Відновлення стану...', 'info');

    try {
        const resp = await fetch(`${CONFIG.API_URL}/api/snapshots/${snapshotId}`);
        if (!resp.ok) throw new Error('Знімок не знайдено');
        const snap = await resp.json();

        await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();

            // Clear current data
            const usedRange = sheet.getUsedRange();
            usedRange.load('address');
            await context.sync();
            usedRange.clear();
            await context.sync();

            // Write back formulas (includes plain values)
            const formulas = snap.data.formulas;
            const numberFormats = snap.data.number_formats;
            const cellStyles = snap.data.cell_styles;

            if (formulas && formulas.length > 0) {
                const range = sheet.getRangeByIndexes(0, 0, snap.row_count, snap.col_count);
                range.formulas = formulas;
                if (numberFormats && numberFormats.length > 0) {
                    range.numberFormat = numberFormats;
                }

                // Restore per-cell formatting (fill, font color, bold, italic)
                if (cellStyles && cellStyles.length > 0) {
                    const propsArray = cellStyles.map(row =>
                        row.map(s => {
                            if (!s || s === 0) return {};
                            const props = { format: {} };
                            if (s.bg) props.format.fill = { color: s.bg };
                            const font = {};
                            if (s.fc) font.color = s.fc;
                            if (s.b) font.bold = true;
                            if (s.i) font.italic = true;
                            if (Object.keys(font).length > 0) props.format.font = font;
                            return props;
                        })
                    );
                    range.setCellProperties(propsArray);
                }

                range.format.autofitColumns();
            }

            await context.sync();
        });

        closeSnapshotsPanel();
        hideEmptyState();
        addMessage('Стан "' + snapshotName + '" відновлено (' + snap.row_count + ' рядків \u00D7 ' + snap.col_count + ' стовпців).', false, false, 'action-success');
        setStatus('Стан відновлено', 'success');

    } catch (error) {
        console.error('Restore snapshot error:', error);
        if (error.code === 'ItemNotFound') {
            setStatus('Таблиця порожня, нічого очищати', 'warning');
        } else {
            addMessage('Помилка відновлення: ' + error.message, false, true);
            setStatus('Помилка відновлення', 'error');
        }
    }
}

async function deleteSnapshot(snapshotId) {
    try {
        const resp = await fetch(`${CONFIG.API_URL}/api/snapshots/${snapshotId}`, { method: 'DELETE' });
        if (!resp.ok) return;
        await renderSnapshotsList();
    } catch (e) {
        console.error('Failed to delete snapshot:', e);
    }
}

function formatSnapshotDate(isoStr) {
    try {
        const d = new Date(isoStr);
        const now = new Date();
        const diffMs = now - d;
        const diffMin = Math.floor(diffMs / 60000);

        if (diffMin < 1) return 'щойно';
        if (diffMin < 60) return diffMin + ' хв тому';

        const diffHrs = Math.floor(diffMin / 60);
        if (diffHrs < 24) return diffHrs + ' год тому';

        const diffDays = Math.floor(diffHrs / 24);
        if (diffDays === 1) return 'вчора';
        if (diffDays < 7) return diffDays + ' дн тому';

        return d.toLocaleDateString('uk-UA', { day: 'numeric', month: 'short' });
    } catch {
        return '';
    }
}

// ==================== SETTINGS PANEL (logging toggle) ====================

function setupSettingsHandlers() {
    const toggleBtn = document.getElementById('settingsToggle');
    if (toggleBtn) toggleBtn.onclick = toggleSettingsPanel;

    const chk = document.getElementById('loggingToggle');
    if (chk) chk.onchange = onLoggingToggleChange;
}

function toggleSettingsPanel() {
    const panel = document.getElementById('settingsPanel');
    if (!panel) return;
    const isOpen = panel.style.display !== 'none';
    // Закриваємо інші dropdown-панелі, щоб не перекривали
    const others = ['snapshotsPanel'];
    others.forEach(id => {
        const p = document.getElementById(id);
        if (p) p.style.display = 'none';
    });
    panel.style.display = isOpen ? 'none' : 'block';
    if (!isOpen) {
        // При відкритті — перечитуємо актуальний стан із backend
        refreshLoggingSettings();
    }
}

async function refreshLoggingSettings() {
    const chk = document.getElementById('loggingToggle');
    const hint = document.getElementById('loggingStats');
    if (!chk) return;
    try {
        const resp = await fetch(`${CONFIG.API_URL}/api/log/settings`);
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        chk.checked = !!data.enabled;
        if (hint) {
            const mode = data.table_data_mode === 'full' ? 'повні дані таблиці' : 'редаговано (без вмісту)';
            hint.textContent = `Зберігається ${data.retention_days} днів. Режим збереження таблиць: ${mode}.`;
        }
    } catch (e) {
        if (hint) hint.textContent = `Не вдалося прочитати: ${e.message}`;
    }
}

async function onLoggingToggleChange(ev) {
    const chk = ev.target;
    const hint = document.getElementById('loggingStats');
    const newValue = !!chk.checked;
    try {
        const resp = await fetch(`${CONFIG.API_URL}/api/log/settings`, {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ enabled: newValue }),
        });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        chk.checked = !!data.enabled;
        if (hint) {
            const mode = data.table_data_mode === 'full' ? 'повні дані таблиці' : 'редаговано (без вмісту)';
            hint.textContent = `Зберігається ${data.retention_days} днів. Режим збереження таблиць: ${mode}. ${data.enabled ? 'Логування увімкнено.' : 'Логування вимкнено.'}`;
        }
    } catch (e) {
        // Повертаємо попередній стан, якщо PUT не пройшов
        chk.checked = !newValue;
        if (hint) hint.textContent = `Помилка: ${e.message}`;
    }
}
