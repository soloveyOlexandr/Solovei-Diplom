/* global Excel, console */

/**
 * Excel Actions Executor
 * Виконує дії в Excel через Office.js API на основі JSON-команд від LLM.
 * Підтримує Undo — перед кожною дією зберігає snapshot.
 */

// ==================== UNDO STACK ====================

const undoStack = [];
const MAX_UNDO = 20;

/**
 * Відкотити останню дію.
 * @returns {Promise<{success: boolean, message: string}>}
 */
async function undoLastAction() {
    if (undoStack.length === 0) {
        return { success: false, message: 'Немає дій для відкату' };
    }

    const entry = undoStack.pop();

    try {
        console.log(`Undo: ${entry.type}`, entry);
        const result = await UNDO_HANDLERS[entry.type](entry);
        console.log('Undo result:', result);
        return result;
    } catch (error) {
        console.error('Undo error:', error);
        return { success: false, message: `Помилка відкату: ${error.message}` };
    }
}

function hasUndo() {
    return undoStack.length > 0;
}

/**
 * Повертає поточну глибину undo-стеку. Потрібно для multi-action pipeline:
 * фіксуємо depth перед запуском, після — рахуємо скільки кроків реально
 * потрапили у стек, щоб merged-undo знав скільки pop'ів зробити.
 */
function getUndoDepth() {
    return undoStack.length;
}

function pushUndo(entry) {
    undoStack.push(entry);
    if (undoStack.length > MAX_UNDO) {
        undoStack.shift();
    }
}

// ==================== SNAPSHOT HELPERS ====================

async function snapshotCell(cell) {
    try {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(cell);
            range.load("values, formulas");
            await ctx.sync();
            return {
                value: range.values ? range.values[0][0] : null,
                formula: range.formulas ? range.formulas[0][0] : null
            };
        });
    } catch (e) {
        console.warn(`snapshotCell failed for ${cell}:`, e.message);
        return { value: null, formula: null };
    }
}

async function snapshotRange(rangeAddr) {
    try {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(rangeAddr);
            range.load("values, formulas, rowCount, columnCount");
            await ctx.sync();

            // Skip snapshot for very large ranges (>50k cells) to avoid memory issues
            const totalCells = range.rowCount * range.columnCount;
            if (totalCells > 50000) {
                return {
                    values: [],
                    formulas: [],
                    tooLarge: true
                };
            }

            return {
                values: range.values ? range.values.map(row => [...row]) : [],
                formulas: range.formulas ? range.formulas.map(row => [...row]) : []
            };
        });
    } catch (e) {
        console.warn(`snapshotRange failed for ${rangeAddr}:`, e.message);
        return { values: [], formulas: [], failed: true };
    }
}

async function snapshotFormat(rangeAddr) {
    return await Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet();
        const range = sheet.getRange(rangeAddr);
        range.format.font.load("bold, italic, underline");
        range.format.fill.load("color");
        await ctx.sync();
        return {
            bold: range.format.font.bold,
            italic: range.format.font.italic,
            underline: range.format.font.underline,
            fillColor: range.format.fill.color
        };
    });
}

/**
 * Звужує `rangeAddr` до перетину з фактично заповненим діапазоном аркуша
 * (worksheet.getUsedRange). Використовуємо перед деструктивними діями на
 * великих діапазонах (типу A1:Z10000), щоб:
 *   1) Undo-snapshot був малий і реально зберігався
 *   2) не "чистити" сотні тисяч і так порожніх клітинок
 *
 * Повертає `{ addr, rowCount, columnCount, shrunk }` або `null`,
 * якщо перетину немає (нема що робити).
 */
async function shrinkRangeToUsed(rangeAddr) {
    try {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const requested = sheet.getRange(rangeAddr);
            requested.load("address, rowCount, columnCount");

            // valuesOnly: true — ігнорувати клітинки з лише форматуванням.
            // Якщо аркуш повністю порожній, getUsedRange повертає null object.
            const used = sheet.getUsedRange(true);
            used.load("isNullObject, address");
            await ctx.sync();

            if (used.isNullObject) {
                return null; // аркуш порожній
            }

            const intersection = requested.getIntersectionOrNullObject(used);
            intersection.load("isNullObject, address, rowCount, columnCount");
            await ctx.sync();

            if (intersection.isNullObject) {
                return null; // запитаний діапазон цілком поза даними
            }

            // Звужена адреса без префіксу аркуша (Sheet1!A1:B2 → A1:B2)
            const raw = intersection.address || "";
            const addr = raw.includes("!") ? raw.split("!", 2)[1] : raw;

            const originalCells = (requested.rowCount || 0) * (requested.columnCount || 0);
            const shrunkCells = (intersection.rowCount || 0) * (intersection.columnCount || 0);

            return {
                addr,
                rowCount: intersection.rowCount,
                columnCount: intersection.columnCount,
                shrunk: shrunkCells < originalCells,
                originalAddr: rangeAddr,
                originalCells,
                shrunkCells,
            };
        });
    } catch (e) {
        console.warn(`shrinkRangeToUsed failed for ${rangeAddr}:`, e.message);
        return null;
    }
}

// ==================== UNDO HANDLERS ====================

const UNDO_HANDLERS = {
    // Відновити одну комірку (value або formula)
    restore_cell: async (entry) => {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(entry.cell);

            // Якщо була формула — відновити формулу, інакше — значення
            if (entry.snapshot.formula && entry.snapshot.formula.toString().startsWith('=')) {
                range.formulas = [[entry.snapshot.formula]];
            } else {
                range.values = [[entry.snapshot.value]];
            }

            await ctx.sync();
            return { success: true, message: `Комірку ${entry.cell} відновлено` };
        });
    },

    // Відновити діапазон (values + formulas)
    restore_range: async (entry) => {
        // Skip restore if snapshot was too large or failed
        if (!entry.snapshot || entry.snapshot.tooLarge || entry.snapshot.failed ||
            !entry.snapshot.values || entry.snapshot.values.length === 0) {
            return { success: false, message: `Відкат неможливий: діапазон ${entry.range} був занадто великий для збереження` };
        }

        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(entry.range);

            // Перевірити чи є формули
            const hasFormulas = entry.snapshot.formulas && entry.snapshot.formulas.some(row =>
                row.some(cell => cell && cell.toString().startsWith('='))
            );

            if (hasFormulas) {
                range.formulas = entry.snapshot.formulas;
            } else {
                range.values = entry.snapshot.values;
            }

            await ctx.sync();
            return { success: true, message: `Діапазон ${entry.range} відновлено` };
        });
    },

    // Відновити форматування
    restore_format: async (entry) => {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(entry.range);
            const fmt = entry.snapshot;

            if (fmt.bold !== undefined) range.format.font.bold = fmt.bold;
            if (fmt.italic !== undefined) range.format.font.italic = fmt.italic;
            if (fmt.underline !== undefined) range.format.font.underline = fmt.underline;
            if (fmt.fillColor !== undefined && fmt.fillColor !== '') {
                range.format.fill.color = fmt.fillColor;
            } else {
                range.format.fill.clear();
            }

            await ctx.sync();
            return { success: true, message: `Форматування ${entry.range} відновлено` };
        });
    },

    // Видалити вставлений рядок
    delete_row: async (entry) => {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(`${entry.rowIndex}:${entry.rowIndex}`);
            range.delete(Excel.DeleteShiftDirection.up);
            await ctx.sync();
            return { success: true, message: `Рядок ${entry.rowIndex} видалено` };
        });
    },

    // Видалити вставлений стовпчик
    delete_column: async (entry) => {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(`${entry.column}:${entry.column}`);
            range.delete(Excel.DeleteShiftDirection.left);
            await ctx.sync();
            return { success: true, message: `Стовпчик ${entry.column} видалено` };
        });
    },

    // Видалити створений графік
    delete_chart: async (entry) => {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const charts = sheet.charts;
            charts.load("items/name");
            await ctx.sync();

            // Видалити останній графік (той що додали)
            if (charts.items.length > 0) {
                const chart = charts.items[charts.items.length - 1];
                chart.delete();
                await ctx.sync();
                return { success: true, message: 'Графік видалено' };
            }
            return { success: false, message: 'Графік не знайдено' };
        });
    },

    // Зняти фільтр
    remove_filter: async (entry) => {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            sheet.autoFilter.remove();
            await ctx.sync();
            return { success: true, message: `Фільтр знято з ${entry.range}` };
        });
    },

    // Відкат merge_cells — розʼєднати і повернути оригінальні значення
    restore_merge: async (entry) => {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(entry.range);
            try { range.unmerge(); } catch (_) { /* уже розʼєднано */ }
            await ctx.sync();
            if (entry.snapshot && entry.snapshot.values && entry.snapshot.values.length > 0) {
                range.values = entry.snapshot.values;
                await ctx.sync();
            }
            return { success: true, message: `Обʼєднання ${entry.range} скасовано` };
        });
    },

    // Відкат unmerge_cells — знову обʼєднати
    remerge: async (entry) => {
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(entry.range);
            try { range.merge(true); } catch (_) { /* уже обʼєднано */ }
            await ctx.sync();
            return { success: true, message: `${entry.range} обʼєднано назад` };
        });
    },

    // Відкат highlight_matching_cells — повернути старі кольори per-cell
    restore_highlight_cells: async (entry) => {
        if (!entry.cells || entry.cells.length === 0) {
            return { success: true, message: 'Нічого відкочувати (highlight)' };
        }
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            for (const c of entry.cells) {
                const cell = sheet.getRangeByIndexes(c.r, c.c, 1, 1);
                // Якщо попередній колір був undefined (не було заливки) — очищуємо
                if (!c.color || c.color === '' || c.color === '#FFFFFF' || c.color === '#ffffff') {
                    cell.format.fill.clear();
                } else {
                    cell.format.fill.color = c.color;
                }
            }
            await ctx.sync();
            return { success: true, message: `Відновлено кольори ${entry.cells.length} клітинок` };
        });
    },

    // Відкат delete_columns_matching — вставити стовпці назад і відновити значення.
    // Кожен snapshot зберігає абсолютний columnIndex ДО видалення + усі рядки
    // used range на той момент. Вставляємо ЗЛІВА-НАПРАВО (за зростанням columnIndex):
    // кожен insert зсуває тільки стовпці праворуч, тож усі збережені індекси
    // лишаються правильними.
    restore_deleted_columns: async (entry) => {
        if (!entry.cols || entry.cols.length === 0) {
            return { success: false, message: 'Немає даних для відкату delete_columns_matching' };
        }
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            const cols = [...entry.cols].sort((a, b) => a.columnIndex - b.columnIndex);
            for (const col of cols) {
                const c = sheet.getRangeByIndexes(0, col.columnIndex, 1, 1).getEntireColumn();
                c.insert('Right');
            }
            await ctx.sync();

            for (const col of cols) {
                const target = sheet.getRangeByIndexes(col.rowIndex, col.columnIndex, col.rowCount, 1);
                // Пишемо формулами, де вони були
                const merged = col.values.map((vr, ri) => vr.map((v, ci) => {
                    const f = col.formulas[ri][ci];
                    return (f && f.toString().startsWith('=')) ? f : v;
                }));
                target.formulas = merged;
            }
            await ctx.sync();
            return { success: true, message: `Відновлено ${cols.length} видалених стовпців` };
        });
    },

    // Відкат delete_rows_matching — вставити рядки назад і відновити значення.
    // Рядки зберігалися з абсолютними rowIndex ДО видалення. Вставляємо знизу-вгору,
    // щоб індекси залишалися валідними при послідовних insert.
    restore_deleted_rows: async (entry) => {
        if (!entry.rows || entry.rows.length === 0) {
            return { success: false, message: 'Немає даних для відкату delete_rows_matching' };
        }
        return await Excel.run(async (ctx) => {
            const sheet = ctx.workbook.worksheets.getActiveWorksheet();
            // Сортуємо ПО ЗРОСТАННЮ rowIndex — вставляємо зверху-вниз,
            // тоді кожен наступний insert зсуває ТІЛЬКИ рядки нижче,
            // і всі абсолютні rowIndex лишаються правильними.
            const rows = [...entry.rows].sort((a, b) => a.rowIndex - b.rowIndex);
            for (const row of rows) {
                const r = sheet.getRangeByIndexes(row.rowIndex, 0, 1, 1).getEntireRow();
                r.insert('Down');
            }
            await ctx.sync();

            for (const row of rows) {
                const target = sheet.getRangeByIndexes(row.rowIndex, row.columnIndex, 1, row.columnCount);
                // Пишемо формулами (щоб зберегти формули, де були)
                const merged = row.values.map((vr, ri) => vr.map((v, ci) => {
                    const f = row.formulas[ri][ci];
                    return (f && f.toString().startsWith('=')) ? f : v;
                }));
                target.formulas = merged;
            }
            await ctx.sync();
            return { success: true, message: `Відновлено ${rows.length} видалених рядків` };
        });
    },

    /**
     * Композитний undo-entry: група sub-entries, що мають відкотитися як одна
     * атомарна операція. Використовується для дій, які зачіпають кілька
     * незалежних комірок/діапазонів (наприклад swap_cells, swap_ranges).
     * Один pop = всі sub-entries виконуються поспіль.
     *
     * Sub-entries виконуються у ЗВОРОТНОМУ порядку відносно того, як вони
     * були додані у .entries (LIFO), щоб перекривні операції коректно
     * знімалися шар за шаром. Для незалежних комірок порядок не важливий.
     */
    composite: async (entry) => {
        const sub = Array.isArray(entry.entries) ? [...entry.entries].reverse() : [];
        const results = [];
        for (const e of sub) {
            const handler = UNDO_HANDLERS[e.type];
            if (!handler) {
                results.push({ success: false, message: `Невідомий тип undo: ${e.type}` });
                continue;
            }
            try {
                results.push(await handler(e));
            } catch (err) {
                results.push({ success: false, message: err.message || String(err) });
            }
        }
        const allOk = results.length > 0 && results.every(r => r.success);
        const msgs = results.map(r => r.message).join('; ');
        return {
            success: allOk,
            message: allOk ? `Відкочено: ${msgs}` : `Частковий відкат: ${msgs}`
        };
    }
};

// ==================== ГОЛОВНИЙ ВИКОНАВЕЦЬ ====================

/**
 * Виконати дію в Excel.
 * @param {Object} action - { action: string, params: object, reasoning: string }
 * @returns {Promise<{success: boolean, message: string, data?: any}>}
 */
async function executeExcelAction(action) {
    const executor = ACTION_HANDLERS[action.action];

    if (!executor) {
        return {
            success: false,
            message: `Невідома дія: ${action.action}`
        };
    }

    try {
        console.log(`Executing action: ${action.action}`, action.params);
        const result = await executor(action.params);
        console.log(`Action result:`, result);
        return result;
    } catch (error) {
        console.error(`Action error (${action.action}):`, error);
        return {
            success: false,
            message: `Помилка виконання ${action.action}: ${error.message}`
        };
    }
}

// ==================== ОБРОБНИКИ ДІЙ ====================

const ACTION_HANDLERS = {

    // --- Записати значення в комірку (або діапазон якщо адреса містить ":") ---
    write_cell: async (params) => {
        const { cell, value } = params;

        // Якщо адреса містить ":" — це діапазон, перенаправити на fill_range
        if (cell && cell.includes(':')) {
            return await ACTION_HANDLERS.fill_range({ range: cell, value });
        }

        // Snapshot перед зміною
        const snapshot = await snapshotCell(cell);
        pushUndo({ type: 'restore_cell', cell, snapshot });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(cell);
            range.values = [[value]];
            await context.sync();

            return {
                success: true,
                message: `Записано "${value}" в комірку ${cell}`
            };
        });
    },

    // --- Заповнити діапазон одним значенням ---
    fill_range: async (params) => {
        let { range: rangeAddr, value } = params;

        // Якщо range = "SELECTION" — підставити поточне виділення
        if (rangeAddr === 'SELECTION') {
            const sel = await Excel.run(async (ctx) => {
                const s = ctx.workbook.getSelectedRange();
                s.load("address");
                await ctx.sync();
                const full = s.address;
                return full.includes('!') ? full.split('!')[1] : full;
            });
            rangeAddr = sel;
        }

        // Snapshot перед зміною
        const snapshot = await snapshotRange(rangeAddr);
        pushUndo({ type: 'restore_range', range: rangeAddr, snapshot });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(rangeAddr);
            range.load("rowCount, columnCount");
            await context.sync();

            // Створити 2D масив зі значенням
            const rows = range.rowCount;
            const cols = range.columnCount;
            const fillValues = Array.from({ length: rows }, () =>
                Array.from({ length: cols }, () => value)
            );

            range.values = fillValues;
            await context.sync();

            return {
                success: true,
                message: `Діапазон ${rangeAddr} (${rows}x${cols}) заповнено значенням "${value}"`
            };
        });
    },

    // --- Прочитати значення з комірки (без undo — read-only) ---
    read_cell: async (params) => {
        const { cell } = params;

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(cell);
            range.load("values");
            await context.sync();

            const value = range.values[0][0];
            return {
                success: true,
                message: `Комірка ${cell}: ${value === "" ? "(порожня)" : value}`,
                data: value
            };
        });
    },

    // --- Прочитати діапазон (без undo — read-only) ---
    read_range: async (params) => {
        const { range: rangeAddr } = params;

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(rangeAddr);
            range.load("values");
            await context.sync();

            const values = range.values;
            const rowCount = values.length;
            const colCount = values[0] ? values[0].length : 0;

            const lines = values.map(row => row.join("\t"));
            const preview = lines.slice(0, 10).join("\n");

            return {
                success: true,
                message: `Діапазон ${rangeAddr} (${rowCount} рядків, ${colCount} колонок):\n${preview}`,
                data: values
            };
        });
    },

    // --- Застосувати формулу ---
    apply_formula: async (params) => {
        const { cell, formula } = params;

        // Snapshot перед зміною
        const snapshot = await snapshotCell(cell);
        pushUndo({ type: 'restore_cell', cell, snapshot });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(cell);
            range.formulas = [[formula]];
            await context.sync();

            range.load("values");
            await context.sync();
            const result = range.values[0][0];

            return {
                success: true,
                message: `Формулу ${formula} застосовано до ${cell}. Результат: ${result}`
            };
        });
    },

    // --- Очистити діапазон ---
    clear_range: async (params) => {
        const { range: rangeAddr } = params;

        // Перед деструктивною дією звужуємо діапазон до реально заповнених клітинок.
        // Це рятує від ситуації, коли модель просить очистити A1:Z10000 на таблиці
        // з 20 рядків: snapshot для undo виходить занадто великий (50k+ cells),
        // Undo не відновиться. Перетин з usedRange = невеликий → snapshot легкий
        // і Undo працює.
        const shrunk = await shrinkRangeToUsed(rangeAddr);

        // Перетин порожній → нема що чистити (запобігаємо "очищено" на пустоті).
        if (shrunk === null) {
            return {
                success: true,
                message: `У ${rangeAddr} немає заповнених клітинок — нічого очищати.`
            };
        }

        const targetAddr = shrunk.addr;

        // Snapshot перед очищенням (вже на звуженому діапазоні)
        const snapshot = await snapshotRange(targetAddr);
        pushUndo({ type: 'restore_range', range: targetAddr, snapshot });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(targetAddr);
            range.clear();
            await context.sync();

            const note = shrunk.shrunk
                ? ` (звужено з ${rangeAddr} до ${shrunk.shrunkCells} заповнених клітинок)`
                : "";
            return {
                success: true,
                message: `Діапазон ${targetAddr} очищено${note}`
            };
        });
    },

    // --- Форматувати діапазон ---
    format_range: async (params) => {
        const { range: rangeAddr, format_type, color } = params;

        // Snapshot форматування
        const snapshot = await snapshotFormat(rangeAddr);
        pushUndo({ type: 'restore_format', range: rangeAddr, snapshot });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(rangeAddr);

            switch (format_type) {
                case 'bold':
                    range.format.font.bold = true;
                    break;
                case 'italic':
                    range.format.font.italic = true;
                    break;
                case 'underline':
                    range.format.font.underline = "Single";
                    break;
                case 'fill':
                    if (color) {
                        range.format.fill.color = color;
                    }
                    break;
                default:
                    return {
                        success: false,
                        message: `Невідомий тип форматування: ${format_type}`
                    };
            }

            await context.sync();
            return {
                success: true,
                message: `Форматування "${format_type}" застосовано до ${rangeAddr}`
            };
        });
    },

    // --- Сортування діапазону ---
    sort_range: async (params) => {
        const { range: rangeAddr, column, ascending } = params;

        // Snapshot значень перед сортуванням
        const snapshot = await snapshotRange(rangeAddr);
        pushUndo({ type: 'restore_range', range: rangeAddr, snapshot });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(rangeAddr);

            const colIndex = column.toUpperCase().charCodeAt(0) - 65;

            range.sort.apply([{
                key: colIndex,
                ascending: ascending !== false
            }]);

            await context.sync();
            return {
                success: true,
                message: `Діапазон ${rangeAddr} відсортовано за колонкою ${column} (${ascending !== false ? 'за зростанням' : 'за спаданням'})`
            };
        });
    },

    // --- Створити графік ---
    create_chart: async (params) => {
        const {
            data_range,
            chart_type,
            title,
            // Опційні: коли backend (auto-chart) вирахував окремі діапазони
            // для категорій та значень. Це КРИТИЧНО для pie/scatter, бо
            // інакше Excel плутає порядок колонок (першу читає як labels).
            category_range,    // напр. "C1:C13" — текстові категорії
            values_range,      // напр. "B1:B13" — числові значення
            x_values_range,    // напр. "A1:A50" — для scatter X axis
        } = params;

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();

            const chartTypeMap = {
                'line': Excel.ChartType.line,
                'bar': Excel.ChartType.barClustered,
                'column': Excel.ChartType.columnClustered,
                'pie': Excel.ChartType.pie,
                'area': Excel.ChartType.area,
                // scatter — точки без сполучних ліній; для кореляції
                'scatter': Excel.ChartType.xyscatter
            };
            const excelChartType = chartTypeMap[chart_type] || Excel.ChartType.columnClustered;

            let chart;
            let usedDescription;

            if (values_range && (category_range || x_values_range)) {
                // === ШЛЯХ A: окремі ranges (auto-chart resolved) ===
                // Створюємо чарт з values_range як основою, потім явно
                // прив'язуємо категорії/X через chart.series.setXAxisValues().
                // Це гарантує правильний порядок незалежно від того, як
                // колонки розташовані на листі.
                const valRange = sheet.getRange(values_range);
                chart = sheet.charts.add(
                    excelChartType,
                    valRange,
                    Excel.ChartSeriesBy.columns
                );
                await context.sync();

                const series0 = chart.series.getItemAt(0);
                if (chart_type === 'scatter' && x_values_range) {
                    const xRange = sheet.getRange(x_values_range);
                    series0.setXAxisValues(xRange);
                } else if (category_range) {
                    const catRange = sheet.getRange(category_range);
                    series0.setXAxisValues(catRange);
                }
                usedDescription = `${values_range} × ${category_range || x_values_range}`;
            } else {
                // === ШЛЯХ B: backward-compat — один прямокутний range ===
                // Користувач вказав явний діапазон (наприклад «графік для A1:B10»),
                // або backend не визначив окремі series. Excel сам інтерпретує
                // першу колонку як labels.
                const range = sheet.getRange(data_range);
                range.load(["rowCount", "columnCount"]);
                await context.sync();
                chart = sheet.charts.add(
                    excelChartType,
                    range,
                    Excel.ChartSeriesBy.columns
                );
                usedDescription = data_range;
            }

            if (title) {
                chart.title.text = title;
            }
            chart.setPosition("G2", "O15");
            await context.sync();

            // Undo — видалити графік
            pushUndo({ type: 'delete_chart' });

            return {
                success: true,
                message: `Графік "${title || chart_type}" створено на основі ${usedDescription}`
            };
        });
    },

    // --- Вставити рядок ---
    insert_row: async (params) => {
        const { row_index } = params;

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(`${row_index}:${row_index}`);
            range.insert(Excel.InsertShiftDirection.down);
            await context.sync();

            // Undo — видалити цей рядок
            pushUndo({ type: 'delete_row', rowIndex: row_index });

            return {
                success: true,
                message: `Порожній рядок вставлено перед рядком ${row_index}`
            };
        });
    },

    // --- Вставити стовпчик ---
    insert_column: async (params) => {
        const { column } = params;

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(`${column}:${column}`);
            range.insert(Excel.InsertShiftDirection.right);
            await context.sync();

            // Undo — видалити цей стовпчик
            pushUndo({ type: 'delete_column', column: column });

            return {
                success: true,
                message: `Порожній стовпчик вставлено перед стовпцем ${column}`
            };
        });
    },

    // --- Записати таблицю (2D масив) ---
    write_table: async (params) => {
        const { start_cell, data } = params;

        if (!data || !Array.isArray(data) || data.length === 0) {
            return { success: false, message: 'Порожні дані для запису' };
        }

        // Визначити розмір діапазону
        const rows = data.length;
        const cols = Math.max(...data.map(r => (Array.isArray(r) ? r.length : 1)));

        // Нормалізувати: кожен рядок має мати однакову кількість стовпців
        const normalized = data.map(row => {
            const r = Array.isArray(row) ? row : [row];
            while (r.length < cols) r.push('');
            return r;
        });

        // Обчислити кінцеву комірку для snapshot
        const match = start_cell.match(/^([A-Za-z]+)(\d+)$/);
        if (!match) {
            return { success: false, message: `Некоректна адреса: ${start_cell}` };
        }
        const startCol = match[1].toUpperCase();
        const startRow = parseInt(match[2], 10);

        // Перетворити літеру стовпця в число і назад
        function colToNum(col) {
            let n = 0;
            for (let i = 0; i < col.length; i++) {
                n = n * 26 + (col.charCodeAt(i) - 64);
            }
            return n;
        }
        function numToCol(n) {
            let s = '';
            while (n > 0) {
                n--;
                s = String.fromCharCode(65 + (n % 26)) + s;
                n = Math.floor(n / 26);
            }
            return s;
        }

        const endCol = numToCol(colToNum(startCol) + cols - 1);
        const endRow = startRow + rows - 1;
        const rangeAddr = `${start_cell}:${endCol}${endRow}`;

        // Snapshot перед записом
        const snapshot = await snapshotRange(rangeAddr);
        pushUndo({ type: 'restore_range', range: rangeAddr, snapshot });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(rangeAddr);
            range.values = normalized;
            await context.sync();

            return {
                success: true,
                message: `Таблицю ${rows}×${cols} записано в ${rangeAddr}`
            };
        });
    },

    // --- Обʼєднати комірки (merge) ---
    merge_cells: async (params) => {
        const { range: rangeAddr } = params;

        // Snapshot поточних значень (merge зберігає тільки значення верхньої лівої)
        const snapshot = await snapshotRange(rangeAddr);
        pushUndo({ type: 'restore_merge', range: rangeAddr, snapshot });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(rangeAddr);
            // true = звʼязне обʼєднання (не across)
            range.merge(true);
            await context.sync();
            return {
                success: true,
                message: `Комірки ${rangeAddr} обʼєднано`
            };
        });
    },

    // --- Розʼєднати комірки (unmerge) ---
    unmerge_cells: async (params) => {
        const { range: rangeAddr } = params;

        // Undo розʼєднання — merge назад (без snapshot значень, бо unmerge їх не втрачає)
        pushUndo({ type: 'remerge', range: rangeAddr });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(rangeAddr);
            range.unmerge();
            await context.sync();
            return {
                success: true,
                message: `Комірки ${rangeAddr} розʼєднано`
            };
        });
    },

    // --- Скопіювати значення з одного діапазону в інший ---
    copy_range: async (params) => {
        const { source, destination } = params;
        if (!source || !destination) {
            return { success: false, message: 'copy_range: не вказано source або destination' };
        }

        // Отримаємо розмір джерела, щоб snapshot-нути target правильної форми
        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const src = sheet.getRange(source);
            src.load('values, rowCount, columnCount');
            await context.sync();

            const rows = src.rowCount;
            const cols = src.columnCount;
            const values = src.values;

            // Нормалізувати destination: якщо тільки стартова комірка — розтягнути
            let destAddr = destination;
            if (!destAddr.includes(':')) {
                const m = destAddr.match(/^([A-Za-z]+)(\d+)$/);
                if (!m) {
                    return { success: false, message: `Некоректна адреса destination: ${destAddr}` };
                }
                const startCol = m[1].toUpperCase();
                const startRow = parseInt(m[2], 10);
                const colToNum = (c) => { let n = 0; for (let i = 0; i < c.length; i++) n = n * 26 + (c.charCodeAt(i) - 64); return n; };
                const numToCol = (n) => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26); } return s; };
                const endCol = numToCol(colToNum(startCol) + cols - 1);
                const endRow = startRow + rows - 1;
                destAddr = `${startCol}${startRow}:${endCol}${endRow}`;
            }

            // Snapshot destination перед перезаписом
            const snap = await snapshotRange(destAddr);
            pushUndo({ type: 'restore_range', range: destAddr, snapshot: snap });

            const dest = sheet.getRange(destAddr);
            dest.values = values;
            await context.sync();

            return {
                success: true,
                message: `Скопійовано ${source} → ${destAddr} (${rows}×${cols})`
            };
        });
    },

    // --- Вставити формулу і автозаповнити на count клітинок ---
    fill_formula: async (params) => {
        const { start_cell, formula, count } = params;
        const direction = (params.direction || 'down').toLowerCase();
        const seedValues = Array.isArray(params.seed_values) ? params.seed_values : [];

        if (!start_cell || !formula || !count || count < 1) {
            return { success: false, message: 'fill_formula: потрібні start_cell, formula, count≥1' };
        }
        if (!formula.toString().startsWith('=')) {
            return { success: false, message: 'fill_formula: formula має починатися з =' };
        }
        if (!['down', 'right', 'up', 'left'].includes(direction)) {
            return { success: false, message: `fill_formula: невідомий direction "${direction}"` };
        }
        if (seedValues.length >= count) {
            return { success: false, message: `fill_formula: seed_values (${seedValues.length}) має бути менше за count (${count})` };
        }

        // Обчислити цільовий діапазон
        const m = start_cell.match(/^([A-Za-z]+)(\d+)$/);
        if (!m) {
            return { success: false, message: `Некоректна адреса: ${start_cell}` };
        }
        const startCol = m[1].toUpperCase();
        const startRow = parseInt(m[2], 10);
        const colToNum = (c) => { let n = 0; for (let i = 0; i < c.length; i++) n = n * 26 + (c.charCodeAt(i) - 64); return n; };
        const numToCol = (n) => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26); } return s; };

        const startColNum = colToNum(startCol);
        // Обчислення розмірів усього заповнення
        let endColNum = startColNum;
        let endRow = startRow;
        if (direction === 'right') {
            endColNum = startColNum + count - 1;
        } else if (direction === 'left') {
            endColNum = startColNum - count + 1;
            if (endColNum < 1) return { success: false, message: `fill_formula: direction=left, count=${count} виходить за межі стовпця A` };
        } else if (direction === 'up') {
            endRow = startRow - count + 1;
            if (endRow < 1) return { success: false, message: `fill_formula: direction=up, count=${count} виходить за межі рядка 1` };
        } else { // down
            endRow = startRow + count - 1;
        }
        const destAddr = `${numToCol(Math.min(startColNum, endColNum))}${Math.min(startRow, endRow)}:${numToCol(Math.max(startColNum, endColNum))}${Math.max(startRow, endRow)}`;

        // Snapshot усього діапазону
        const snap = await snapshotRange(destAddr);
        pushUndo({ type: 'restore_range', range: destAddr, snapshot: snap });

        // Крокуючий вектор напрямку: (dRow, dCol) на кожен крок
        const stepRow = (direction === 'down') ? 1 : (direction === 'up') ? -1 : 0;
        const stepCol = (direction === 'right') ? 1 : (direction === 'left') ? -1 : 0;

        // Адреса i-ї комірки послідовності (0-індекс)
        const cellAt = (i) => `${numToCol(startColNum + stepCol * i)}${startRow + stepRow * i}`;
        // Адреса комірки, з якої починається формульна частина (після seed_values)
        const formulaFirstCell = cellAt(seedValues.length);
        const formulaCount = count - seedValues.length;

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();

            // 1) Записуємо seed_values (якщо є)
            for (let i = 0; i < seedValues.length; i++) {
                const cellAddr = cellAt(i);
                const r = sheet.getRange(cellAddr);
                r.values = [[seedValues[i]]];
            }

            // 2) Вставляємо формулу у formulaFirstCell
            const source = sheet.getRange(formulaFirstCell);
            source.formulas = [[formula]];

            if (formulaCount === 1) {
                await context.sync();
                const msg = seedValues.length > 0
                    ? `Записано seed ${seedValues.join(', ')} + формулу ${formula} у ${formulaFirstCell}`
                    : `Формулу ${formula} записано у ${formulaFirstCell}`;
                return { success: true, message: msg };
            }

            // 3) autoFill від formulaFirstCell до кінця діапазону
            const lastCell = cellAt(count - 1);
            const fillRangeAddr = `${formulaFirstCell}:${lastCell}`;
            const dest = sheet.getRange(fillRangeAddr);
            const autoFillType = (typeof Excel !== 'undefined' && Excel.AutoFillType)
                ? Excel.AutoFillType.fillDefault
                : 'FillDefault';
            try {
                source.autoFill(dest, autoFillType);
                await context.sync();
            } catch (e) {
                // Fallback: вручну прописати відносні формули через relative-shift
                console.warn('autoFill failed, falling back to manual fill:', e.message);
                const shifted = [];
                for (let i = 0; i < formulaCount; i++) {
                    const dRow = stepRow * i;
                    const dCol = stepCol * i;
                    if (direction === 'down' || direction === 'up') {
                        shifted.push([_shiftFormula(formula, dRow, dCol)]);
                    } else {
                        if (shifted.length === 0) shifted.push([]);
                        shifted[0].push(_shiftFormula(formula, dRow, dCol));
                    }
                }
                sheet.getRange(fillRangeAddr).formulas = shifted;
                await context.sync();
            }

            const seedNote = seedValues.length > 0 ? ` (seed: ${seedValues.join(', ')})` : '';
            return {
                success: true,
                message: `Формулу ${formula} автозаповнено у ${destAddr} (${count} комірок, ${direction})${seedNote}`
            };
        });
    },

    // --- Поміняти місцями значення двох окремих комірок ---
    swap_cells: async (params) => {
        const { cell_a, cell_b } = params;
        if (!cell_a || !cell_b) {
            return { success: false, message: 'swap_cells: потрібні cell_a та cell_b' };
        }
        if (cell_a.toUpperCase() === cell_b.toUpperCase()) {
            return { success: false, message: 'swap_cells: cell_a та cell_b — одна й та сама комірка' };
        }

        // Snapshot обох комірок. Пушимо ОДИН composite-entry, щоб
        // одне Ctrl+Z відкотило ОБИДВІ комірки (інакше перший Undo
        // повертав лише одну — саме той баг, що виявив тестер).
        const snapA = await snapshotCell(cell_a);
        const snapB = await snapshotCell(cell_b);
        pushUndo({
            type: 'composite',
            entries: [
                { type: 'restore_cell', cell: cell_a, snapshot: snapA },
                { type: 'restore_cell', cell: cell_b, snapshot: snapB },
            ]
        });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const a = sheet.getRange(cell_a);
            const b = sheet.getRange(cell_b);
            a.load('values, formulas');
            b.load('values, formulas');
            await context.sync();

            const aHasFormula = a.formulas && a.formulas[0][0] && a.formulas[0][0].toString().startsWith('=');
            const bHasFormula = b.formulas && b.formulas[0][0] && b.formulas[0][0].toString().startsWith('=');
            const aVal = aHasFormula ? a.formulas[0][0] : a.values[0][0];
            const bVal = bHasFormula ? b.formulas[0][0] : b.values[0][0];

            if (bHasFormula) {
                a.formulas = [[bVal]];
            } else {
                a.values = [[bVal]];
            }
            if (aHasFormula) {
                b.formulas = [[aVal]];
            } else {
                b.values = [[aVal]];
            }
            await context.sync();

            return { success: true, message: `Значення ${cell_a} ↔ ${cell_b} помінялися місцями` };
        });
    },

    // --- Поміняти місцями два діапазони однакового розміру ---
    swap_ranges: async (params) => {
        const { range_a, range_b } = params;
        if (!range_a || !range_b) {
            return { success: false, message: 'swap_ranges: потрібні range_a та range_b' };
        }

        // Звужуємо обидва до перетину з usedRange (щоб C:C ↔ D:D не тягнуло 1M рядків)
        const shrunkA = await shrinkRangeToUsed(range_a);
        const shrunkB = await shrinkRangeToUsed(range_b);

        // Обʼєднати дві зони: беремо максимальні rowCount / columnCount з обох,
        // бо для swap нам потрібна симетрична область (якщо в A 10 рядків а в B 12 —
        // треба swap-ати 12 рядків щоб не втратити дані у B).
        let addrA, addrB, rowCount, columnCount;

        if (shrunkA === null && shrunkB === null) {
            // обидва порожні — нічого не робимо
            return { success: true, message: `${range_a} та ${range_b} обидва порожні — нічого міняти` };
        }

        // Визначаємо розмір зони для свопу по більшому з двох
        const infoA = shrunkA || { rowCount: 0, columnCount: 0 };
        const infoB = shrunkB || { rowCount: 0, columnCount: 0 };
        rowCount = Math.max(infoA.rowCount || 0, infoB.rowCount || 0);
        columnCount = Math.max(infoA.columnCount || 0, infoB.columnCount || 0);

        if (rowCount === 0 || columnCount === 0) {
            return { success: true, message: `${range_a} та ${range_b} — нема що міняти` };
        }

        // Зводимо обидва діапазони до однакового розміру (rowCount × columnCount),
        // починаючи з першої клітинки кожного.
        const resolveStart = async (raddr) => {
            return await Excel.run(async (ctx) => {
                const s = ctx.workbook.worksheets.getActiveWorksheet();
                const r = s.getRange(raddr);
                r.load('address, rowIndex, columnIndex');
                await ctx.sync();
                return { rowIndex: r.rowIndex, columnIndex: r.columnIndex };
            });
        };
        const startA = await resolveStart(shrunkA ? shrunkA.addr : range_a);
        const startB = await resolveStart(shrunkB ? shrunkB.addr : range_b);

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const rangeAFixed = sheet.getRangeByIndexes(startA.rowIndex, startA.columnIndex, rowCount, columnCount);
            const rangeBFixed = sheet.getRangeByIndexes(startB.rowIndex, startB.columnIndex, rowCount, columnCount);
            rangeAFixed.load('address, values, formulas');
            rangeBFixed.load('address, values, formulas');
            await context.sync();

            addrA = rangeAFixed.address.includes('!') ? rangeAFixed.address.split('!')[1] : rangeAFixed.address;
            addrB = rangeBFixed.address.includes('!') ? rangeBFixed.address.split('!')[1] : rangeBFixed.address;

            // Перетин = катастрофа. Перевіряємо координатами.
            const aTop = startA.rowIndex, aLeft = startA.columnIndex;
            const aBottom = aTop + rowCount - 1, aRight = aLeft + columnCount - 1;
            const bTop = startB.rowIndex, bLeft = startB.columnIndex;
            const bBottom = bTop + rowCount - 1, bRight = bLeft + columnCount - 1;
            const overlap = !(aBottom < bTop || aTop > bBottom || aRight < bLeft || aLeft > bRight);
            if (overlap) {
                return { success: false, message: `swap_ranges: ${addrA} і ${addrB} перетинаються` };
            }

            // Snapshot обох зон ДЛЯ UNDO (на фактичних розмірах).
            // Пушимо ОДИН composite-entry: одне Ctrl+Z відкотить обидва
            // діапазони атомарно (див. коментар у swap_cells про той самий баг).
            const snapA = {
                values: rangeAFixed.values.map(r => [...r]),
                formulas: rangeAFixed.formulas.map(r => [...r]),
            };
            const snapB = {
                values: rangeBFixed.values.map(r => [...r]),
                formulas: rangeBFixed.formulas.map(r => [...r]),
            };
            pushUndo({
                type: 'composite',
                entries: [
                    { type: 'restore_range', range: addrA, snapshot: snapA },
                    { type: 'restore_range', range: addrB, snapshot: snapB },
                ]
            });

            // Формуємо нові матриці: збираємо values з formulas там, де є формула
            const mergeCell = (val, fml) => (fml && fml.toString().startsWith('=')) ? fml : val;
            const valsA = rangeAFixed.values.map((row, r) => row.map((v, c) => mergeCell(v, rangeAFixed.formulas[r][c])));
            const valsB = rangeBFixed.values.map((row, r) => row.map((v, c) => mergeCell(v, rangeBFixed.formulas[r][c])));

            // Пишемо формулами (щоб формули лишалися формулами)
            rangeAFixed.formulas = valsB;
            rangeBFixed.formulas = valsA;
            await context.sync();

            return { success: true, message: `${addrA} ↔ ${addrB} помінялися місцями (${rowCount}×${columnCount})` };
        });
    },

    // --- Видалити ЦІЛІ рядки, де в column значення задовольняє умові ---
    delete_rows_matching: async (params) => {
        const { column, operator } = params;
        const value = params.value;
        const rangeAddr = params.range || null;

        if (!column || !operator) {
            return { success: false, message: 'delete_rows_matching: потрібні column та operator' };
        }
        if (!/^[A-Za-z]+$/.test(column)) {
            return { success: false, message: `delete_rows_matching: column "${column}" має бути буквою (A, B, AA...)` };
        }
        const match = _buildMatcher(operator, value);
        if (!match) {
            return { success: false, message: `delete_rows_matching: невідомий оператор "${operator}"` };
        }

        // Сканування ведемо на used range (або на звуженому вхідному діапазоні)
        const scanAddr = rangeAddr
            ? (await shrinkRangeToUsed(rangeAddr))
            : null;

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();

            // Визначаємо зону сканування
            let scanRange;
            if (scanAddr !== null) {
                scanRange = sheet.getRange(scanAddr.addr);
            } else {
                // Весь used range таблиці
                const used = sheet.getUsedRange(true);
                used.load('isNullObject');
                await context.sync();
                if (used.isNullObject) {
                    return { success: true, message: 'Аркуш порожній — нічого видаляти' };
                }
                scanRange = used;
            }
            scanRange.load('rowIndex, columnIndex, rowCount, columnCount, address');
            await context.sync();

            // Індекс потрібного стовпця у числовому форматі
            const colToNum = (c) => { let n = 0; for (let i = 0; i < c.length; i++) n = n * 26 + (c.toUpperCase().charCodeAt(i) - 64); return n; };
            const targetColIdx = colToNum(column) - 1; // 0-based worksheet-level

            // Витягуємо значення з потрібного стовпця в межах сканованих рядків
            const firstRow = scanRange.rowIndex;
            const rowCount = scanRange.rowCount;
            const columnRange = sheet.getRangeByIndexes(firstRow, targetColIdx, rowCount, 1);
            columnRange.load('values');
            await context.sync();

            // Збираємо індекси рядків, що задовольняють умові (абсолютні, 0-based)
            const rowsToDelete = [];
            for (let i = 0; i < columnRange.values.length; i++) {
                const v = columnRange.values[i][0];
                if (match(v)) {
                    rowsToDelete.push(firstRow + i);
                }
            }

            if (rowsToDelete.length === 0) {
                return { success: true, message: `Не знайдено рядків, де ${column} ${operator}${value !== undefined ? ' ' + value : ''}` };
            }

            // Snapshot видалюваних рядків ЦІЛКОМ (для undo)
            // Беремо усі стовпці used range по цих рядках
            const sheetUsed = sheet.getUsedRange(true);
            sheetUsed.load('columnIndex, columnCount');
            await context.sync();
            const snapCols = sheetUsed.columnCount;
            const snapColStart = sheetUsed.columnIndex;

            const rowSnapshots = [];
            for (const absRow of rowsToDelete) {
                const rng = sheet.getRangeByIndexes(absRow, snapColStart, 1, snapCols);
                rng.load('values, formulas, address');
                rowSnapshots.push({ absRow, rng });
            }
            await context.sync();

            const undoEntry = {
                type: 'restore_deleted_rows',
                rows: rowSnapshots.map(s => ({
                    rowIndex: s.absRow,
                    columnIndex: snapColStart,
                    columnCount: snapCols,
                    values: s.rng.values.map(r => [...r]),
                    formulas: s.rng.formulas.map(r => [...r]),
                })),
            };
            pushUndo(undoEntry);

            // Видаляємо рядки ЗВЕРХУ-ВНИЗ з кінця (щоб індекси не зсувались)
            rowsToDelete.sort((a, b) => b - a);
            for (const absRow of rowsToDelete) {
                const r = sheet.getRangeByIndexes(absRow, 0, 1, 1).getEntireRow();
                r.delete('Up');
            }
            await context.sync();

            return {
                success: true,
                message: `Видалено ${rowsToDelete.length} рядків (де ${column} ${operator}${value !== undefined ? ' ' + value : ''})`
            };
        });
    },

    // --- Видалити ЦІЛІ стовпці, де в заданому рядку значення задовольняє умові ---
    delete_columns_matching: async (params) => {
        const rowParam = params.row;
        const operator = params.operator;
        const value = params.value;
        const rangeAddr = params.range || null;

        // row має бути додатнім цілим (1-based)
        const rowNum = parseInt(rowParam, 10);
        if (!Number.isFinite(rowNum) || rowNum < 1) {
            return { success: false, message: `delete_columns_matching: row "${rowParam}" має бути додатнім цілим (1, 2, 3...)` };
        }
        if (!operator) {
            return { success: false, message: 'delete_columns_matching: потрібен operator' };
        }
        const match = _buildMatcher(operator, value);
        if (!match) {
            return { success: false, message: `delete_columns_matching: невідомий оператор "${operator}"` };
        }

        // Сканування ведемо на used range (або на звуженому вхідному діапазоні)
        const scanAddr = rangeAddr
            ? (await shrinkRangeToUsed(rangeAddr))
            : null;

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();

            // Визначаємо зону сканування — нам потрібні її columnIndex і columnCount
            let scanRange;
            if (scanAddr !== null) {
                scanRange = sheet.getRange(scanAddr.addr);
            } else {
                const used = sheet.getUsedRange(true);
                used.load('isNullObject');
                await context.sync();
                if (used.isNullObject) {
                    return { success: true, message: 'Аркуш порожній — нічого видаляти' };
                }
                scanRange = used;
            }
            scanRange.load('rowIndex, columnIndex, rowCount, columnCount, address');
            await context.sync();

            // Переводимо 1-based row у 0-based worksheet-level rowIndex
            const targetRowIdx = rowNum - 1;
            const firstCol = scanRange.columnIndex;
            const colCount = scanRange.columnCount;

            // Витягуємо значення з потрібного рядка в межах сканованих колонок
            const rowRange = sheet.getRangeByIndexes(targetRowIdx, firstCol, 1, colCount);
            rowRange.load('values');
            await context.sync();

            // Збираємо абсолютні columnIndex-и, що задовольняють умові
            const colsToDelete = [];
            for (let i = 0; i < rowRange.values[0].length; i++) {
                const v = rowRange.values[0][i];
                if (match(v)) {
                    colsToDelete.push(firstCol + i);
                }
            }

            if (colsToDelete.length === 0) {
                return {
                    success: true,
                    message: `Не знайдено стовпців, де у рядку ${rowNum} ${operator}${value !== undefined ? ' ' + value : ''}`
                };
            }

            // Snapshot видалюваних стовпців ЦІЛКОМ (для undo).
            // Беремо всі рядки used range по цих колонках.
            const sheetUsed = sheet.getUsedRange(true);
            sheetUsed.load('rowIndex, rowCount');
            await context.sync();
            const snapRowStart = sheetUsed.rowIndex;
            const snapRows = sheetUsed.rowCount;

            const colSnapshots = [];
            for (const absCol of colsToDelete) {
                const rng = sheet.getRangeByIndexes(snapRowStart, absCol, snapRows, 1);
                rng.load('values, formulas, address');
                colSnapshots.push({ absCol, rng });
            }
            await context.sync();

            const undoEntry = {
                type: 'restore_deleted_columns',
                cols: colSnapshots.map(s => ({
                    columnIndex: s.absCol,
                    rowIndex: snapRowStart,
                    rowCount: snapRows,
                    values: s.rng.values.map(r => [...r]),
                    formulas: s.rng.formulas.map(r => [...r]),
                })),
            };
            pushUndo(undoEntry);

            // Видаляємо стовпці СПРАВА-НАЛІВО (щоб індекси не зсувались під час ітерації)
            colsToDelete.sort((a, b) => b - a);
            for (const absCol of colsToDelete) {
                const c = sheet.getRangeByIndexes(0, absCol, 1, 1).getEntireColumn();
                c.delete('Left');
            }
            await context.sync();

            return {
                success: true,
                message: `Видалено ${colsToDelete.length} стовпців (де у рядку ${rowNum} ${operator}${value !== undefined ? ' ' + value : ''})`
            };
        });
    },

    // --- Очистити ТІЛЬКИ комірки, що задовольняють умові ---
    clear_matching_cells: async (params) => {
        const { range: rangeAddr, operator } = params;
        const value = params.value;

        if (!rangeAddr || !operator) {
            return { success: false, message: 'clear_matching_cells: потрібні range та operator' };
        }

        const match = _buildMatcher(operator, value);
        if (!match) {
            return { success: false, message: `clear_matching_cells: невідомий оператор "${operator}"` };
        }

        // Звужуємо діапазон до фактично заповнених клітинок — щоб snapshot
        // для undo не роздувався на A1:Z10000 і scan був швидкий.
        // Якщо оператор = "empty" (шукаємо порожні), звужувати немає сенсу —
        // його мета саме в порожніх клітинках; тоді користуємо оригінал.
        let targetAddr = rangeAddr;
        let shrunkInfo = null;
        if (operator !== 'empty') {
            shrunkInfo = await shrinkRangeToUsed(rangeAddr);
            if (shrunkInfo === null) {
                return {
                    success: true,
                    message: `У ${rangeAddr} немає заповнених клітинок — нічого очищати.`
                };
            }
            targetAddr = shrunkInfo.addr;
        }

        // Snapshot перед зміною (щоб undo повернув значення) — на звуженому діапазоні
        const snapshot = await snapshotRange(targetAddr);
        pushUndo({ type: 'restore_range', range: targetAddr, snapshot });

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(targetAddr);
            range.load('values, rowCount, columnCount');
            await context.sync();

            const values = range.values.map(row => [...row]);
            let cleared = 0;
            for (let r = 0; r < values.length; r++) {
                for (let c = 0; c < values[r].length; c++) {
                    if (match(values[r][c])) {
                        values[r][c] = '';
                        cleared++;
                    }
                }
            }
            range.values = values;
            await context.sync();

            const opLabel = operator + (value !== undefined && !['empty', 'not_empty'].includes(operator) ? ` ${value}` : '');
            const note = (shrunkInfo && shrunkInfo.shrunk)
                ? ` (з ${rangeAddr} розглянуто лише ${shrunkInfo.shrunkCells} заповнених)`
                : "";
            return {
                success: true,
                message: `Очищено ${cleared} комірок у ${targetAddr} (де ${opLabel})${note}`
            };
        });
    },

    // --- Зафарбувати ТІЛЬКИ комірки, що задовольняють умові ---
    highlight_matching_cells: async (params) => {
        const { range: rangeAddr, operator, color } = params;
        const value = params.value;

        if (!rangeAddr || !operator || !color) {
            return { success: false, message: 'highlight_matching_cells: потрібні range, operator, color' };
        }
        const match = _buildMatcher(operator, value);
        if (!match) {
            return { success: false, message: `highlight_matching_cells: невідомий оператор "${operator}"` };
        }

        // Звужуємо до usedRange (для «порожніх» не звужуємо)
        let targetAddr = rangeAddr;
        let shrunkInfo = null;
        if (operator !== 'empty') {
            shrunkInfo = await shrinkRangeToUsed(rangeAddr);
            if (shrunkInfo === null) {
                return {
                    success: true,
                    message: `У ${rangeAddr} немає заповнених клітинок — нічого фарбувати.`
                };
            }
            targetAddr = shrunkInfo.addr;
        }

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(targetAddr);
            range.load('values, rowCount, columnCount, rowIndex, columnIndex');
            await context.sync();

            // Зберігаємо попередні кольори для undo (per-cell fill)
            const prevColors = [];
            let painted = 0;
            for (let r = 0; r < range.values.length; r++) {
                for (let c = 0; c < range.values[r].length; c++) {
                    if (match(range.values[r][c])) {
                        const cell = sheet.getRangeByIndexes(range.rowIndex + r, range.columnIndex + c, 1, 1);
                        cell.format.fill.load('color');
                        prevColors.push({ r: range.rowIndex + r, c: range.columnIndex + c, cell });
                    }
                }
            }
            await context.sync();

            const undoCells = prevColors.map(p => ({ r: p.r, c: p.c, color: p.cell.format.fill.color }));

            for (const p of prevColors) {
                p.cell.format.fill.color = color;
                painted++;
            }
            await context.sync();

            pushUndo({ type: 'restore_highlight_cells', cells: undoCells });

            const opLabel = operator + (value !== undefined && !['empty', 'not_empty'].includes(operator) ? ` ${value}` : '');
            return {
                success: true,
                message: `Зафарбовано ${painted} комірок у ${targetAddr} (де ${opLabel}) у ${color}`
            };
        });
    },

    // --- Фільтрація даних ---
    filter_data: async (params) => {
        const { range: rangeAddr, column, condition } = params;

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const range = sheet.getRange(rangeAddr);

            const colIndex = column.toUpperCase().charCodeAt(0) - 65;

            const criteria = {};
            if (condition.startsWith('>') || condition.startsWith('<')) {
                criteria.filterOn = Excel.FilterOn.custom;
                criteria.criterion1 = condition;
            } else if (condition.startsWith('=')) {
                criteria.filterOn = Excel.FilterOn.values;
                criteria.values = [condition.slice(1)];
            } else {
                criteria.filterOn = Excel.FilterOn.values;
                criteria.values = [condition];
            }

            sheet.autoFilter.apply(range, colIndex, criteria);
            await context.sync();

            // Undo — зняти фільтр
            pushUndo({ type: 'remove_filter', range: rangeAddr });

            return {
                success: true,
                message: `Фільтр "${condition}" застосовано до колонки ${column} в ${rangeAddr}`
            };
        });
    }
};

// ==================== ДОПОМІЖНІ ФУНКЦІЇ ДЛЯ НОВИХ ДІЙ ====================

/**
 * Побудувати функцію-матчер для clear_matching_cells.
 * Повертає (cellValue) => boolean або null якщо оператор невідомий.
 */
function _buildMatcher(operator, value) {
    const op = (operator || '').toLowerCase().trim();
    const num = (v) => {
        if (typeof v === 'number') return v;
        if (v === null || v === undefined || v === '') return null;
        const n = parseFloat(String(v).replace(',', '.'));
        return Number.isFinite(n) ? n : null;
    };
    const str = (v) => (v === null || v === undefined) ? '' : String(v);
    const targetNum = num(value);
    const targetStr = str(value);

    switch (op) {
        case 'eq': case '=': case '==':
            return (v) => {
                if (targetNum !== null) {
                    const n = num(v);
                    if (n !== null) return n === targetNum;
                }
                return str(v) === targetStr;
            };
        case 'ne': case '!=': case '<>':
            return (v) => {
                if (v === '' || v === null || v === undefined) return false; // не чіпаємо порожні
                if (targetNum !== null) {
                    const n = num(v);
                    if (n !== null) return n !== targetNum;
                }
                return str(v) !== targetStr;
            };
        case 'lt': case '<':
            return (v) => { const n = num(v); return n !== null && targetNum !== null && n < targetNum; };
        case 'gt': case '>':
            return (v) => { const n = num(v); return n !== null && targetNum !== null && n > targetNum; };
        case 'le': case '<=':
            return (v) => { const n = num(v); return n !== null && targetNum !== null && n <= targetNum; };
        case 'ge': case '>=':
            return (v) => { const n = num(v); return n !== null && targetNum !== null && n >= targetNum; };
        case 'contains':
            return (v) => str(v).toLowerCase().includes(targetStr.toLowerCase());
        case 'startswith':
            return (v) => str(v).toLowerCase().startsWith(targetStr.toLowerCase());
        case 'endswith':
            return (v) => str(v).toLowerCase().endsWith(targetStr.toLowerCase());
        case 'mod0': case 'divisible':
            return (v) => {
                const n = num(v);
                return n !== null && targetNum !== null && targetNum !== 0 && (n % targetNum === 0);
            };
        case 'empty':
            return (v) => v === '' || v === null || v === undefined;
        case 'not_empty': case 'notempty':
            return (v) => !(v === '' || v === null || v === undefined);
        default:
            return null;
    }
}

/**
 * Груба підмога для fill_formula autoFill fallback: зміщує відносні посилання
 * (A1 → A2, B$3 → C$3) на dRow/dCol. Абсолютні ($A$1) не чіпає.
 * Використовується ТІЛЬКИ якщо range.autoFill кинув exception — це рідкісний
 * сценарій у деяких версіях Office.js.
 */
function _shiftFormula(formula, dRow, dCol) {
    return formula.replace(
        /(\$?)([A-Za-z]+)(\$?)(\d+)/g,
        (match, colLock, col, rowLock, row) => {
            const colToNum = (c) => { let n = 0; for (let i = 0; i < c.length; i++) n = n * 26 + (c.charCodeAt(i) - 64); return n; };
            const numToCol = (n) => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26); } return s; };
            const newCol = colLock ? col : numToCol(colToNum(col.toUpperCase()) + dCol);
            const newRow = rowLock ? row : String(parseInt(row, 10) + dRow);
            return `${colLock}${newCol}${rowLock}${newRow}`;
        }
    );
}
