/* ============================================================
   Financial Model Audit Tool — Main Logic
   Author: Antigravity | Version: 1.1.0
   ============================================================ */

let currentIssues = [];
let scanScope = 'activeSheet';
let lastScanTime = null;

// ── Rule check result tracking for "Passed" count ──────────
const ruleResults = {
    bs: null,
    cf: null,
    assumptions: null,
    formulas: null,
    hardcoded: null
};

Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        document.getElementById("run-audit-btn").onclick = runAudit;
        document.getElementById("export-report-btn").onclick = exportReport;

        // Scope selectors — use currentTarget to handle icon children
        document.querySelectorAll('.scope-btn').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const target = e.currentTarget;
                document.querySelectorAll('.scope-btn').forEach(b => b.classList.remove('active'));
                target.classList.add('active');
                scanScope = target.dataset.scope;
            });
        });

        // Filter pills — use currentTarget for robustness
        document.querySelectorAll('.filter-pill').forEach(pill => {
            pill.addEventListener('click', (e) => {
                const target = e.currentTarget;
                document.querySelectorAll('.filter-pill').forEach(p => p.classList.remove('active'));
                target.classList.add('active');
                renderIssues(target.dataset.filter);
            });
        });

        // Select All / Deselect All rule toggles
        const ruleCheckboxes = () => document.querySelectorAll('.checks-grid input[type="checkbox"]');
        document.getElementById('btn-select-all').addEventListener('click', () => {
            ruleCheckboxes().forEach(cb => { cb.checked = true; });
        });
        document.getElementById('btn-deselect-all').addEventListener('click', () => {
            ruleCheckboxes().forEach(cb => { cb.checked = false; });
        });
    }
});

/**
 * Main function to run the audit process
 */
async function runAudit() {
    const runBtn = document.getElementById("run-audit-btn");
    const spinner = document.getElementById("audit-spinner");
    const btnIcon = runBtn.querySelector('.btn-icon');
    const btnText = runBtn.querySelector('span');

    try {
        // Reset state
        currentIssues = [];
        lastScanTime = null;
        Object.keys(ruleResults).forEach(k => ruleResults[k] = null);

        // Reset UI
        runBtn.disabled = true;
        btnIcon.classList.add('hidden');
        spinner.style.display = 'block';
        btnText.innerText = "Auditing...";

        document.getElementById("results-summary").classList.add("hidden");
        document.getElementById("issues-section").classList.add("hidden");

        // Reset filter pills to "ALL"
        document.querySelectorAll('.filter-pill').forEach(p => p.classList.remove('active'));
        const allPill = document.querySelector('.filter-pill[data-filter="ALL"]');
        if (allPill) allPill.classList.add('active');

        showProgress(true);
        updateProgress(5, "Initializing Excel application context...");

        await Excel.run(async (context) => {
            // Optimize performance — use correct API property name
            context.application.calculationMode = Excel.CalculationMode.manual;

            try {
                let sheetsToScan = [];
                if (scanScope === 'activeSheet') {
                    const sheet = context.workbook.worksheets.getActiveWorksheet();
                    sheet.load("name");
                    await context.sync();
                    sheetsToScan.push(sheet);
                } else {
                    const sheets = context.workbook.worksheets;
                    sheets.load("items/name");
                    await context.sync();
                    sheetsToScan = sheets.items.filter(s => s.name !== "Audit_Report");
                }

                const totalSheets = sheetsToScan.length;

                for (let i = 0; i < totalSheets; i++) {
                    const sheet = sheetsToScan[i];
                    updateProgress(10 + (i / totalSheets) * 80, `Scanning sheet: "${sheet.name}"...`);
                    await scanWorksheet(context, sheet);
                }

                updateProgress(95, "Compiling results...");

            } finally {
                context.application.calculationMode = Excel.CalculationMode.automatic;
                await context.sync();
            }
        });

        lastScanTime = new Date();
        updateProgress(100, "Audit complete!");
        setTimeout(() => showProgress(false), 900);

        displayResults();
        showToast("Audit completed successfully", "success");

    } catch (error) {
        console.error("Audit error:", error);
        showToast("Error during audit: " + (error.message || "Unknown error"), "error");
        showProgress(false);
    } finally {
        runBtn.disabled = false;
        btnIcon.classList.remove('hidden');
        spinner.style.display = 'none';
        btnText.innerText = "Run Audit";
    }
}

/**
 * Scans a single worksheet for issues based on selected rules.
 */
async function scanWorksheet(context, sheet) {
    const usedRange = sheet.getUsedRangeOrNullObject();
    usedRange.load(["address", "values", "formulas", "formulasR1C1", "numberFormat",
                    "rowCount", "columnCount", "rowIndex", "columnIndex"]);
    await context.sync();

    if (usedRange.isNullObject) return; // Empty sheet — skip

    const rules = {
        bs:          document.getElementById('rule-bs').checked,
        cf:          document.getElementById('rule-cf').checked,
        assumptions: document.getElementById('rule-assumptions').checked,
        formulas:    document.getElementById('rule-formulas').checked,
        hardcoded:   document.getElementById('rule-hardcoded').checked,
        circular:    document.getElementById('rule-circular').checked
    };

    const values      = usedRange.values;
    const formulas    = usedRange.formulas;
    const formulasR1C1 = usedRange.formulasR1C1;
    const formats     = usedRange.numberFormat;
    const startRow    = usedRange.rowIndex;
    const startCol    = usedRange.columnIndex;

    // Track per-rule hit flags for this sheet
    const ruleHits = { bs: false, cf: false, assumptions: false, formulas: false, hardcoded: false, circular: false };

    // ── Pass 1: Gather keyword-row locations ────────────────
    const keywords = {};

    for (let r = 0; r < values.length; r++) {
        for (let c = 0; c < values[r].length; c++) {
            const val = values[r][c];
            if (typeof val !== 'string') continue;
            const lower = val.toLowerCase().trim();

            if (rules.bs) {
                if (lower.includes('total assets'))
                    keywords.totalAssets = { r, c };
                if (lower.includes('total liabilities & equity') ||
                    lower.includes('total liabilities and equity') ||
                    lower.includes('total equity & liabilities'))
                    keywords.totalLiabEq = { r, c };
            }
            if (rules.cf) {
                if (lower === 'net income' || lower === 'net profit')
                    keywords.netIncome = { r, c };
                if (lower.includes('cash from operating') ||
                    lower.includes('operating cash flow') ||
                    lower === 'cfo' ||
                    lower.includes('net cash from operations'))
                    keywords.cfo = { r, c };
            }
            if (rules.assumptions) {
                if (lower.includes('revenue') && lower.includes('growth')) keywords.revGrowthRow = r;
                if (lower.includes('gross margin') || lower.includes('net margin') || lower.includes('ebitda margin')) keywords.marginRow = r;
                if (lower.includes('tax rate') || lower.includes('effective tax')) keywords.taxRateRow = r;
                if (lower.includes('discount rate') || lower === 'wacc') keywords.waccRow = r;
            }
        }
    }

    // ── Pass 2: Cell-level checks ────────────────────────────
    for (let r = 0; r < values.length; r++) {
        for (let c = 0; c < values[r].length; c++) {
            const cellAddress = getCellAddress(sheet.name, startRow + r, startCol + c);
            const val    = values[r][c];
            const form   = formulas[r][c];
            const formR1C1 = formulasR1C1[r][c];
            const isFormula = typeof form === 'string' && form.startsWith('=');

            // ── Rule: Formula Errors (broken cell values) ──
            if (rules.formulas && typeof val === 'string' && val.startsWith('#')) {
                addIssue("ERROR", cellAddress, `Broken formula: ${val}`, sheet.name);
                ruleHits.formulas = true;
            }

            // ── Rule: Circular References ──────────────────
            if (rules.circular && isFormula) {
                const f = form.toUpperCase();
                // R1C1 self-reference pattern: R[0]C means same row, RC same cell
                if (formR1C1 === 'RC' || (formR1C1.includes('R[0]') && formR1C1.includes('C[0]'))) {
                    addIssue("ERROR", cellAddress, `Possible circular reference detected in formula: ${form}`, sheet.name);
                    ruleHits.circular = true;
                }
            }

            // ── Rule: Hardcoded values in formula context ──
            if (rules.hardcoded && typeof val === 'number' && !isFormula) {
                const leftIsFormula  = c > 0 && typeof formulas[r][c-1] === 'string' && formulas[r][c-1].startsWith('=');
                const rightIsFormula = c < values[r].length - 1 && typeof formulas[r][c+1] === 'string' && formulas[r][c+1].startsWith('=');

                if (leftIsFormula && rightIsFormula) {
                    addIssue("WARNING", cellAddress,
                        `Hardcoded number (${formatNum(val)}) sandwiched between formulas — possible override.`, sheet.name);
                    ruleHits.hardcoded = true;
                } else if (val !== 0 && Math.abs(val) > 1000) {
                    addIssue("INFO", cellAddress,
                        `Large hardcoded constant: ${formatNum(val)}`, sheet.name);
                }
            }

            // ── Rule: Inconsistent Formulas in a column ───
            if (rules.formulas && r > 0 && isFormula) {
                const aboveForm = formulas[r - 1][c];
                const aboveR1C1 = formulasR1C1[r - 1][c];
                const aboveIsFormula = typeof aboveForm === 'string' && aboveForm.startsWith('=');

                // Only flag if the ABOVE cell is also a formula and patterns differ,
                // AND the row-label in column 0 is the same (same data series).
                if (aboveIsFormula && formR1C1 !== aboveR1C1) {
                    const sameLabel = c > 0 && values[r][0] !== '' && values[r][0] === values[r - 1][0];
                    if (sameLabel) {
                        addIssue("WARNING", cellAddress,
                            `Inconsistent formula — pattern differs from cell above (${getCellAddress(sheet.name, startRow + r - 1, startCol + c)}).`, sheet.name);
                        ruleHits.formulas = true;
                    }
                }
            }

            // ── Rule: Unusual Assumptions (numeric rows) ──
            if (rules.assumptions && typeof val === 'number') {
                const fmt = (formats[r] && formats[r][c]) ? String(formats[r][c]) : '';
                const isPct = fmt.includes('%');

                if (keywords.revGrowthRow === r && val < 0 && isPct) {
                    addIssue("WARNING", cellAddress,
                        `Negative revenue growth assumption: ${toPct(val)}`, sheet.name);
                    ruleHits.assumptions = true;
                }
                if (keywords.marginRow === r) {
                    if (val > 1 || val < -0.5) {
                        addIssue("ERROR", cellAddress,
                            `Extreme margin: ${toPct(val)} — expected between −50% and 100%.`, sheet.name);
                        ruleHits.assumptions = true;
                    }
                }
                if (keywords.taxRateRow === r) {
                    if (val < 0 || val > 0.60) {
                        addIssue("ERROR", cellAddress,
                            `Unrealistic tax rate: ${toPct(val)} — expected 0%–60%.`, sheet.name);
                        ruleHits.assumptions = true;
                    }
                }
                if (keywords.waccRow === r) {
                    if (val < 0 || val > 0.50) {
                        addIssue("WARNING", cellAddress,
                            `Unusual WACC/discount rate: ${toPct(val)} — expected 0%–50%.`, sheet.name);
                        ruleHits.assumptions = true;
                    }
                }
            }
        }
    }

    // ── Rule: Balance Sheet Check ─────────────────────────────
    if (rules.bs && keywords.totalAssets && keywords.totalLiabEq) {
        const rowA = keywords.totalAssets.r;
        const rowL = keywords.totalLiabEq.r;
        let balanceChecked = false;
        let balanceOk = true;

        for (let c = 1; c < values[rowA].length; c++) {
            const assetVal  = values[rowA][c];
            const liabEqVal = values[rowL][c];
            if (typeof assetVal !== 'number' || typeof liabEqVal !== 'number') continue;
            if (assetVal === 0 && liabEqVal === 0) continue; // skip blank/zero columns

            balanceChecked = true;
            const diff = Math.abs(assetVal - liabEqVal);
            const cellA = getCellAddress(sheet.name, startRow + rowA, startCol + c);

            if (diff > 1) {
                addIssue("ERROR", cellA,
                    `Balance sheet does not balance. Assets: ${formatNum(assetVal)}, L+E: ${formatNum(liabEqVal)}, Diff: ${formatNum(diff)}`, sheet.name);
                balanceOk = false;
                ruleHits.bs = true;
            }
        }

        if (balanceChecked && balanceOk) {
            // Only add one "pass" info per sheet, not per column
            addIssue("INFO",
                getCellAddress(sheet.name, startRow + rowA, startCol + 1),
                `Balance sheet balances correctly across all checked columns.`, sheet.name);
        }
    }

    // ── Rule: Cash Flow Consistency ───────────────────────────
    if (rules.cf && keywords.netIncome && keywords.cfo) {
        const niRow  = keywords.netIncome.r;
        const cfoRow = keywords.cfo.r;
        let cfChecked = false;
        let cfConsistent = true;

        for (let c = 1; c < values[niRow].length; c++) {
            const ni  = values[niRow][c];
            const cfo = values[cfoRow][c];
            if (typeof ni !== 'number' || typeof cfo !== 'number') continue;
            if (ni === 0 && cfo === 0) continue;

            cfChecked = true;
            // CFO can legitimately differ from NI, but if signs are opposite it's suspicious
            if (Math.sign(ni) !== Math.sign(cfo) && Math.abs(ni) > 100 && Math.abs(cfo) > 100) {
                const cell = getCellAddress(sheet.name, startRow + cfoRow, startCol + c);
                addIssue("WARNING", cell,
                    `Cash flow sign mismatch: Net Income = ${formatNum(ni)}, CFO = ${formatNum(cfo)}. Consider reviewing adjustments.`, sheet.name);
                ruleHits.cf = true;
                cfConsistent = false;
            }
        }
        if (cfChecked && cfConsistent) {
            addIssue("INFO",
                getCellAddress(sheet.name, startRow + cfoRow, startCol + 1),
                `Cash flow signs are consistent with Net Income.`, sheet.name);
        }
    }

    // Update global rule results: if any rule fired as error/warning, mark as hit
    Object.keys(ruleHits).forEach(k => {
        if (ruleHits[k]) ruleResults[k] = 'hit';
        else if (rules[k] && ruleResults[k] === null) ruleResults[k] = 'pass';
    });
}

/* ── Helpers ──────────────────────────────────────────────── */

/**
 * Adds an issue to the current array (deduplicates)
 */
function addIssue(type, cell, desc, sheetName) {
    const isDup = currentIssues.some(i => i.cell === cell && i.desc === desc);
    if (!isDup) {
        currentIssues.push({ type, cell, desc, sheet: sheetName || '' });
    }
}

/**
 * Helper to get A1 format address from zero-based row/col indices
 */
function getCellAddress(sheetName, row, col) {
    let dividend = col + 1;
    let colName = '';
    while (dividend > 0) {
        const modulo = (dividend - 1) % 26;
        colName = String.fromCharCode(65 + modulo) + colName;
        dividend = Math.floor((dividend - modulo) / 26);
    }
    return `'${sheetName}'!${colName}${row + 1}`;
}

/**
 * Format a number with locale separators
 */
function formatNum(val) {
    return Number(val).toLocaleString(undefined, { maximumFractionDigits: 2 });
}

/**
 * Format a decimal as a percentage string
 */
function toPct(val) {
    return (val * 100).toFixed(1) + '%';
}

/* ── Progress UI ──────────────────────────────────────────── */

function showProgress(show) {
    const pa = document.getElementById("progress-area");
    if (show) {
        pa.classList.add("visible");
        document.getElementById("progress-bar").style.width = "0%";
        document.getElementById("progress-pct").innerText = "0%";
        document.getElementById("progress-step").innerText = "Initializing...";
    } else {
        pa.classList.remove("visible");
    }
}

function updateProgress(percent, text) {
    const p = Math.min(100, Math.round(percent));
    document.getElementById("progress-bar").style.width = p + "%";
    document.getElementById("progress-pct").innerText = p + "%";
    document.getElementById("progress-step").innerText = text;
}

/* ── Results Display ──────────────────────────────────────── */

/**
 * Displays results in the TaskPane.
 * "Passed" = number of *enabled* rules that produced zero errors/warnings.
 */
function displayResults() {
    const errCount  = currentIssues.filter(i => i.type === "ERROR").length;
    const warnCount = currentIssues.filter(i => i.type === "WARNING").length;

    // Count rules that were enabled AND produced no error/warning
    const rules = {
        bs:          document.getElementById('rule-bs').checked,
        cf:          document.getElementById('rule-cf').checked,
        assumptions: document.getElementById('rule-assumptions').checked,
        formulas:    document.getElementById('rule-formulas').checked,
        hardcoded:   document.getElementById('rule-hardcoded').checked,
        circular:    document.getElementById('rule-circular').checked
    };

    // A rule "passes" if it was enabled and had no ERROR/WARNING issues
    let passCount = 0;
    const ruleNames = Object.keys(rules);
    const categoryMap = {
        bs:          i => i.desc.toLowerCase().includes('balance'),
        cf:          i => i.desc.toLowerCase().includes('cash flow') || i.desc.toLowerCase().includes('cfo'),
        assumptions: i => i.desc.toLowerCase().includes('margin') || i.desc.toLowerCase().includes('growth') ||
                          i.desc.toLowerCase().includes('tax rate') || i.desc.toLowerCase().includes('wacc'),
        formulas:    i => i.desc.toLowerCase().includes('formula') || i.desc.toLowerCase().includes('inconsistent'),
        hardcoded:   i => i.desc.toLowerCase().includes('hardcoded') || i.desc.toLowerCase().includes('override'),
        circular:    i => i.desc.toLowerCase().includes('circular')
    };

    ruleNames.forEach(rule => {
        if (!rules[rule]) return; // rule disabled
        const hasIssue = currentIssues.some(i =>
            (i.type === 'ERROR' || i.type === 'WARNING') && categoryMap[rule] && categoryMap[rule](i)
        );
        if (!hasIssue) passCount++;
    });

    document.getElementById("count-errors").innerText   = errCount;
    document.getElementById("count-warnings").innerText = warnCount;
    document.getElementById("count-passed").innerText   = passCount;

    document.getElementById("results-summary").classList.remove("hidden");
    document.getElementById("issues-section").classList.remove("hidden");
    document.getElementById("export-report-btn").disabled = currentIssues.length === 0;

    // Update issues count badge
    const countBadge = document.getElementById("issues-count");
    if (countBadge) countBadge.innerText = currentIssues.length + " total";

    // Update scan timestamp
    if (lastScanTime) {
        const tsEl = document.getElementById("scan-timestamp");
        if (tsEl) {
            tsEl.innerText = "Last scan: " + lastScanTime.toLocaleTimeString();
        }
    }

    renderIssues("ALL");
}

/**
 * Renders the issue list based on filter
 */
function renderIssues(filter) {
    const list = document.getElementById("issues-list");
    list.innerHTML = "";

    const filtered = filter === "ALL"
        ? currentIssues
        : currentIssues.filter(i => i.type === filter);

    if (filtered.length === 0) {
        list.innerHTML = `
            <div class="empty-state">
                <i class="fa-solid fa-circle-check empty-state-icon" style="color: var(--success);"></i>
                <div class="empty-state-text">No issues found for this filter.</div>
            </div>
        `;
        return;
    }

    filtered.forEach((issue, idx) => {
        const el = document.createElement("div");
        el.className = "issue-item";
        el.dataset.type = issue.type;
        el.setAttribute('role', 'button');
        el.setAttribute('tabindex', '0');
        el.setAttribute('aria-label', `${issue.type} in ${issue.cell}: ${issue.desc}`);

        el.innerHTML = `
            <div class="issue-badge ${issue.type}">${issue.type}</div>
            <div class="issue-body">
                <div class="issue-cell">${escapeHtml(issue.cell)}</div>
                <div class="issue-desc">${escapeHtml(issue.desc)}</div>
            </div>
            <button class="issue-nav-btn" title="Navigate to cell" aria-label="Go to ${issue.cell}">
                <i class="fa-solid fa-location-arrow"></i>
            </button>
        `;

        // Only navigate on the nav button click, not the whole item
        const navBtn = el.querySelector('.issue-nav-btn');
        navBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            navigateToCell(issue.cell);
        });

        // Keyboard support
        el.addEventListener('keydown', (e) => {
            if (e.key === 'Enter' || e.key === ' ') navigateToCell(issue.cell);
        });

        list.appendChild(el);
    });
}

/**
 * Escape HTML to prevent XSS in issue descriptions
 */
function escapeHtml(str) {
    return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

/* ── Navigation ───────────────────────────────────────────── */

/**
 * Navigates to a specific cell in Excel and briefly highlights it.
 */
async function navigateToCell(address) {
    try {
        await Excel.run(async (context) => {
            const parts = address.split('!');
            const sheetName = parts[0].replace(/'/g, '');
            const cellRef   = parts[1];

            const sheet = context.workbook.worksheets.getItem(sheetName);
            const range = sheet.getRange(cellRef);
            range.select();
            range.format.fill.color = "#FFD700";
            await context.sync();

            setTimeout(async () => {
                try {
                    await Excel.run(async (ctx2) => {
                        const r2 = ctx2.workbook.worksheets
                            .getItem(sheetName).getRange(cellRef);
                        r2.format.fill.clear();
                        await ctx2.sync();
                    });
                } catch (_) { /* ignore cleanup errors */ }
            }, 2000);
        });
    } catch (error) {
        console.error("Navigation error:", error);
        showToast("Could not navigate to cell.", "error");
    }
}

/* ── Export ───────────────────────────────────────────────── */

/**
 * Exports the audit report to a new worksheet with full formatting.
 */
async function exportReport() {
    if (currentIssues.length === 0) {
        showToast("No issues to export.", "info");
        return;
    }

    try {
        await Excel.run(async (context) => {
            const sheets = context.workbook.worksheets;

            // Remove existing report sheet if present
            try {
                const oldSheet = sheets.getItemOrNullObject("Audit_Report");
                oldSheet.load("name");
                await context.sync();
                if (!oldSheet.isNullObject) {
                    oldSheet.delete();
                    await context.sync();
                }
            } catch (e) { /* ignore */ }

            const reportSheet = sheets.add("Audit_Report");
            reportSheet.activate();

            const scanDate = lastScanTime
                ? lastScanTime.toLocaleString()
                : new Date().toLocaleString();

            // ── Title row ────────────────────────────────────
            const titleRange = reportSheet.getRange("A1:D1");
            titleRange.merge();
            titleRange.values = [["Financial Model Audit Report — " + scanDate]];
            titleRange.format.font.bold = true;
            titleRange.format.font.size = 13;
            titleRange.format.font.color = "#e8eaf6";
            titleRange.format.fill.color = "#1a1d27";
            titleRange.format.rowHeight = 24;

            // ── Summary row ──────────────────────────────────
            const errCount  = currentIssues.filter(i => i.type === "ERROR").length;
            const warnCount = currentIssues.filter(i => i.type === "WARNING").length;
            const infoCount = currentIssues.filter(i => i.type === "INFO").length;

            const summaryRange = reportSheet.getRange("A2:D2");
            summaryRange.merge();
            summaryRange.values = [[
                `Errors: ${errCount}   Warnings: ${warnCount}   Info: ${infoCount}   Total: ${currentIssues.length}`
            ]];
            summaryRange.format.font.italic = true;
            summaryRange.format.font.color = "#9fa8c7";
            summaryRange.format.fill.color = "#1e2130";

            // ── Header row ───────────────────────────────────
            const headerRange = reportSheet.getRange("A3:D3");
            headerRange.values = [["#", "Severity", "Cell Address", "Description"]];
            headerRange.format.font.bold = true;
            headerRange.format.font.color = "#ffffff";
            headerRange.format.fill.color = "#2b3044";

            // ── Data rows ────────────────────────────────────
            const data = currentIssues.map((issue, idx) => [
                idx + 1,
                issue.type,
                issue.cell,
                issue.desc
            ]);

            const dataRange = reportSheet.getRange(`A4:D${currentIssues.length + 3}`);
            dataRange.values = data;

            // Row-level color coding
            for (let i = 0; i < currentIssues.length; i++) {
                const rowRange = reportSheet.getRange(`A${i + 4}:D${i + 4}`);
                const type = currentIssues[i].type;

                if (type === 'ERROR') {
                    rowRange.format.fill.color = "rgba(255,77,106,0.08)"; // Excel doesn't support rgba, use hex
                    rowRange.format.fill.color = "#2d1a1e";
                    rowRange.getCell(0, 1).format.font.color = "#ff4d6a";
                    rowRange.getCell(0, 1).format.font.bold = true;
                } else if (type === 'WARNING') {
                    rowRange.format.fill.color = "#2d2415";
                    rowRange.getCell(0, 1).format.font.color = "#ffa94d";
                    rowRange.getCell(0, 1).format.font.bold = true;
                } else {
                    rowRange.format.fill.color = "#15202d";
                    rowRange.getCell(0, 1).format.font.color = "#4fc3f7";
                }

                // Alternating row shade for readability
                if (i % 2 === 0) {
                    const baseColor = type === 'ERROR' ? "#2d1a1e" :
                                      type === 'WARNING' ? "#2d2415" : "#15202d";
                    // Already set above
                }
            }

            // Auto-fit columns
            reportSheet.getRange("A:D").format.autofitColumns();

            // Freeze first 3 rows
            reportSheet.freezePanes.freezeRows(3);

            await context.sync();
            showToast(`Report exported: ${currentIssues.length} issues written to "Audit_Report"`, "success");
        });
    } catch (error) {
        console.error("Export error:", error);
        showToast("Failed to export report: " + (error.message || "Unknown error"), "error");
    }
}

/* ── Toast ────────────────────────────────────────────────── */

let toastTimer = null;

/**
 * Shows a toast notification message.
 */
function showToast(message, type = 'info') {
    const toast = document.getElementById('toast');
    const msg   = document.getElementById('toast-msg');
    const icon  = document.getElementById('toast-icon');

    toast.className = `status-toast visible ${type}`;
    msg.innerText = message;

    const icons = { success: 'fa-circle-check', error: 'fa-circle-exclamation', info: 'fa-circle-info' };
    icon.className = `fa-solid ${icons[type] || icons.info}`;

    // Clear any existing timer before setting a new one
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
        toast.classList.remove('visible');
        toastTimer = null;
    }, 3500);
}
