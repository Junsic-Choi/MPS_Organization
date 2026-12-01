const fs = require("fs");
const path = require("path");
const { execSync, spawn } = require("child_process");
const { slimSapExportFile } = require("./sap_files");

// =====================================================================================
// SAP ERP 원클릭 동기화 엔진 (ZPPM6680 생산계획 + ZPPR6470 가공품/A급 유니트 소요량)
//
// [속도 최적화]
//  1. SAP 세션 병렬 실행: 추가 세션(기본 2개)을 열어 조회 작업을 동시에 처리합니다.
//     - 오더 목록은 클립보드로 붙여넣으므로 "입력 단계"만 직렬화(clipboard lock)하고
//       SAP 조회/엑셀 내보내기는 세션별로 동시에 진행합니다.
//     - 작업별 고유 파일명으로 내보내 병렬 작업 간 파일 혼선이 없습니다.
//  2. A급 유니트(PS/PZ)는 1840 남산 자체 라인(Ver 0AM*/0AT*/0ARD) 오더만 조회합니다.
//     (기존: 1840 전체 오더 5,500여 건을 1,000건씩 6회 → 남산 1,100여 건만 조회)
//  3. 모든 SAP 호출을 비동기(spawn)로 처리해 대시보드 서버가 동기화 중에도 멈추지 않습니다.
//  4. 조회 결과는 마지막에 한 번에 병합/저장(원자적 교체)하므로 중간 실패 시 기존 파일이 보존됩니다.
// =====================================================================================

const WORKSPACE_DIR = path.resolve(__dirname, "..");
const USER_PROFILE = process.env.USERPROFILE || path.join("C:\\Users", process.env.USERNAME || "");
const SAP_GUI_DIR = path.join(USER_PROFILE, "Documents", "SAP", "SAP GUI");
const TMP_DIR = path.join(WORKSPACE_DIR, ".sap_cache", "sync_tmp");

// SAP XXL export 기본 저장 위치 후보 (지정 경로가 무시되는 예외 상황 대비)
const WATCH_DIRS = [
    SAP_GUI_DIR,
    path.join(USER_PROFILE, "Desktop", "원본데이터"),
    path.join(USER_PROFILE, "Desktop"),
    path.join(USER_PROFILE, "Downloads"),
    process.env.TEMP || path.join(USER_PROFILE, "AppData", "Local", "Temp")
];

const SYNC_STATE_PATH = path.join(WORKSPACE_DIR, "sap_cache", "last_sync_state.json");
const PREF_PATH = path.join(WORKSPACE_DIR, "preferences.json");

const DEFAULT_PARALLEL_SESSIONS = 3;      // 동기화 전용으로 새로 여는 SAP 세션 수 (기존 작업 세션은 사용 안 함)
const MAX_PARALLEL_SESSIONS = 4;
// A급 유니트 조회 1회 최대 오더 수 (SAP 메모리 덤프 방지)
// 남산 자체 라인 오더는 오더당 A급 품목이 많아(약 30행/오더) 500건 조회 시 메모리 덤프가 발생하고
// 결과 파일도 55MB를 넘어 Excel 로딩이 SAP GUI를 장시간 붙잡음 → 130건(약 15MB)으로 제한
// 그래도 덤프(ERROR_SAP_MEMORY)가 나면 해당 배치를 절반으로 나눠 자동 재조회
const UNIT_A_BATCH_SIZE = 130;
const MIN_SPLIT_BATCH = 30;
const QUERY_TIMEOUT_MS = 20 * 60 * 1000;  // SAP 조회 1건 최대 대기 시간
const EXPORT_TIMEOUT_MS = 6 * 60 * 1000;  // 엑셀(XXL) 내보내기 1건 최대 대기 시간
const EXPORT_WAIT_MS = 120 * 1000;        // 내보내기 VBS 종료 후 파일 기록 대기 시간

const GRID_IDS = {
    "zppm6680.vbs": "wnd[0]/usr/cntlCC_CONTAINER_0100/shellcont/shell/shellcont/shell",
    "zppr6470.vbs": "wnd[0]/usr/cntlCON_S100/shellcont/shell"
};

// 남산 자체 라인 생산버전 (MC: 0AM*, TC: 0AT*, 시제작실: 0ARD)
// 협력사(9A**) / 공정외주(0ASY) / PHAN 등은 제외
function isNamsanVer(ver) {
    const v = String(ver || "").trim().toUpperCase();
    return v.startsWith("0AM") || v.startsWith("0AT") || v === "0ARD";
}

let currentSyncState = {
    running: false,
    currentStep: 0,
    totalSteps: 4,
    statusText: "",
    error: null,
    startedAt: null,
    finishedAt: null,
    results: {}
};

function loadPersistedSyncState() {
    try {
        if (fs.existsSync(SYNC_STATE_PATH)) {
            const saved = JSON.parse(fs.readFileSync(SYNC_STATE_PATH, "utf8"));
            if (saved && saved.finishedAt) {
                currentSyncState.startedAt = saved.startedAt || null;
                currentSyncState.finishedAt = saved.finishedAt;
                currentSyncState.statusText = saved.statusText || "✅ SAP 최신 데이터 동기화 완료!";
                currentSyncState.results = saved.results || {};
                return;
            }
        }
    } catch (e) {}

    // Fallback: infer from existing SAP MHTML files on disk
    try {
        const sapFiles = ["sap_1840.mhtml", "sap_component_1840.mhtml", "sap_1842.mhtml", "sap_component_1842.mhtml"];
        let minMtime = Infinity;
        let maxMtime = 0;
        let foundCount = 0;
        sapFiles.forEach(fn => {
            const fp = path.join(WORKSPACE_DIR, fn);
            if (fs.existsSync(fp)) {
                const ms = fs.statSync(fp).mtimeMs;
                if (ms < minMtime) minMtime = ms;
                if (ms > maxMtime) maxMtime = ms;
                foundCount++;
            }
        });
        if (foundCount > 0 && maxMtime > 0) {
            currentSyncState.finishedAt = new Date(maxMtime).toISOString();
            if (minMtime < maxMtime && (maxMtime - minMtime) < 6 * 3600 * 1000) {
                currentSyncState.startedAt = new Date(minMtime).toISOString();
            }
            currentSyncState.statusText = "✅ SAP 최신 데이터 동기화 완료!";
        }
    } catch (e) {}
}

function savePersistedSyncState() {
    try {
        const dir = path.dirname(SYNC_STATE_PATH);
        if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
        fs.writeFileSync(SYNC_STATE_PATH, JSON.stringify({
            startedAt: currentSyncState.startedAt,
            finishedAt: currentSyncState.finishedAt,
            statusText: currentSyncState.statusText,
            results: currentSyncState.results
        }, null, 2), "utf8");
    } catch (e) {}
}

loadPersistedSyncState();

function getSyncStatus() {
    return { ...currentSyncState, results: { ...currentSyncState.results } };
}

const sleep = ms => new Promise(r => setTimeout(r, ms));

// -------------------------------------------------------------------------------------
// 사용자 중단 (동기화 중지 버튼)
// - 실행 중인 SAP 조회/내보내기 VBS를 강제 종료하고, 남은 작업은 시작하지 않음
// - 동기화 전용으로 연 SAP 세션은 finally에서 닫힘
// - 수집 결과는 저장하지 않으므로 기존 SAP 데이터 4개 파일은 그대로 유지
// -------------------------------------------------------------------------------------
let cancelRequested = false;
const activeSapChildren = new Set();

function makeCancelError() {
    const e = new Error("사용자가 동기화를 중단했습니다. (기존 데이터는 그대로 유지)");
    e.cancelled = true;
    e.fatal = true;
    return e;
}

function killProcessTree(pid) {
    if (!pid) return;
    try { execSync(`taskkill /PID ${pid} /T /F`, { stdio: "ignore" }); } catch (e) {}
}

function requestSyncCancel() {
    if (!currentSyncState.running) return { ok: false, message: "진행 중인 동기화가 없습니다." };
    if (cancelRequested) return { ok: true, message: "이미 중단 요청을 받았습니다. SAP 작업을 정리하는 중입니다." };
    cancelRequested = true;
    currentSyncState.cancelRequested = true;
    currentSyncState.statusText = "⏹ 중단 요청됨 - SAP 작업 정리 중...";
    const n = activeSapChildren.size;
    for (const child of activeSapChildren) killProcessTree(child.pid);
    console.warn(`[Sync] 사용자 중단 요청 → 실행 중인 SAP 작업 ${n}개 종료`);
    return { ok: true, message: "동기화 중단을 요청했습니다. SAP 세션을 정리한 뒤 멈춥니다. (기존 데이터 유지)" };
}

// -------------------------------------------------------------------------------------
// Excel / export file housekeeping
// -------------------------------------------------------------------------------------
function clearExcelResiliencyRegistry() {
    // Excel 복구 팝업("마지막으로 'export.MHTML'을 열었을 때 오류가 발생했습니다...") 방지
    const regCmds = [
        'reg delete "HKCU\\Software\\Microsoft\\Office\\16.0\\Excel\\Resiliency\\DocumentRecovery" /f',
        'reg delete "HKCU\\Software\\Microsoft\\Office\\16.0\\Excel\\Resiliency\\DisabledItems" /f',
        'reg delete "HKCU\\Software\\Microsoft\\Office\\16.0\\Excel\\Resiliency\\StartupItems" /f',
        'reg add "HKCU\\Software\\Microsoft\\Office\\16.0\\Excel" /v ExcelWorkbookAutoRecoverDirty /t REG_DWORD /d 0 /f',
        'reg delete "HKCU\\Software\\Microsoft\\Office\\15.0\\Excel\\Resiliency\\DocumentRecovery" /f',
        'reg delete "HKCU\\Software\\Microsoft\\Office\\15.0\\Excel\\Resiliency\\DisabledItems" /f',
        'reg delete "HKCU\\Software\\Microsoft\\Office\\15.0\\Excel\\Resiliency\\StartupItems" /f'
    ];
    for (const cmd of regCmds) {
        try { execSync(cmd, { stdio: "ignore" }); } catch (e) {}
    }
}

function listExportFiles() {
    const found = [];
    WATCH_DIRS.forEach(dir => {
        if (!fs.existsSync(dir)) return;
        try {
            fs.readdirSync(dir).forEach(f => {
                if (/^export.*\.mhtml$/i.test(f)) found.push(path.join(dir, f));
            });
        } catch (e) {}
    });
    return found;
}

function runProcess(cmd, args, { env, timeoutMs = 30000, onLine, cancellable = false } = {}) {
    return new Promise((resolve) => {
        if (cancellable && cancelRequested) {
            resolve({ code: -2, stdout: "", stderr: "CANCELLED", timedOut: false, cancelled: true });
            return;
        }
        let stdout = "";
        let stderr = "";
        let lineBuf = "";
        let settled = false;
        let timedOut = false;
        const child = spawn(cmd, args, {
            cwd: __dirname,
            env: { ...process.env, ...(env || {}) },
            windowsHide: true
        });
        if (cancellable) activeSapChildren.add(child);
        const timer = setTimeout(() => {
            timedOut = true;
            try { child.kill(); } catch (e) {}
        }, timeoutMs);
        child.stdout.on("data", d => {
            const s = d.toString("utf8");
            stdout += s;
            if (onLine) {
                lineBuf += s;
                let idx;
                while ((idx = lineBuf.indexOf("\n")) !== -1) {
                    const line = lineBuf.slice(0, idx).trim();
                    lineBuf = lineBuf.slice(idx + 1);
                    if (line) onLine(line);
                }
            }
        });
        child.stderr.on("data", d => { stderr += d.toString("utf8"); });
        const finish = (code) => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            activeSapChildren.delete(child);
            if (onLine && lineBuf.trim()) onLine(lineBuf.trim());
            resolve({ code, stdout, stderr, timedOut, cancelled: cancellable && cancelRequested });
        };
        child.on("error", () => finish(-1));
        child.on("close", code => finish(code));
    });
}

function tryUnlink(p) {
    try { fs.unlinkSync(p); return true; } catch (e) { return false; }
}

// SAP가 Excel로 연 export 파일만 경로 기준으로 닫음 (사용자 작업 중인 Excel/워크북은 건드리지 않음)
async function closeExportWorkbooks(filePaths) {
    const script = path.join(__dirname, "close_sap_excel.vbs");
    if (!fs.existsSync(script) || !filePaths || filePaths.length === 0) return;
    await runProcess("cscript", ["//Nologo", "//T:20", script, ...filePaths], { timeoutMs: 25000 });
}

// export 파일 삭제 → 잠겨 있으면(Excel에서 열림) 해당 워크북만 닫고 다시 삭제. Excel 프로세스는 강제 종료하지 않음
async function removeExportFiles(filePaths) {
    let locked = filePaths.filter(p => fs.existsSync(p) && !tryUnlink(p));
    if (locked.length === 0) return [];
    await closeExportWorkbooks(locked);
    await sleep(800);
    locked = locked.filter(p => fs.existsSync(p) && !tryUnlink(p));
    return locked;
}

// SAP가 연 export 엑셀 창을 "완전히 열린 직후" 자동으로 닫는 감시 프로세스 (excel_export_closer.ps1)
function startExportCloser(sinceIso) {
    const script = path.join(__dirname, "excel_export_closer.ps1");
    if (!fs.existsSync(script)) return null;
    const stopFile = path.join(TMP_DIR, "closer.stop");
    tryUnlink(stopFile);
    const done = runProcess("powershell", [
        "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script,
        "-ExportDir", SAP_GUI_DIR, "-StopFile", stopFile, "-SinceIso", sinceIso, "-TmpDir", TMP_DIR
    ], {
        timeoutMs: 3 * 60 * 60 * 1000,
        onLine: line => console.log(`[ExcelCloser] ${line}`)
    });
    return { stopFile, done };
}

async function stopExportCloser(closer) {
    if (!closer) return;
    try { fs.writeFileSync(closer.stopFile, "stop"); } catch (e) {}
    await Promise.race([closer.done, sleep(30000)]);
    tryUnlink(closer.stopFile);
}

// 동기화 종료 시 export*.mhtml 정리
async function finalExcelCleanup() {
    await sleep(500);
    const leftovers = await removeExportFiles(listExportFiles());
    if (leftovers.length > 0) {
        console.warn(`[Sync] 삭제하지 못한 export 파일 ${leftovers.length}개 (다음 동기화 시 정리): ${leftovers.map(p => path.basename(p)).join(", ")}`);
    }
    clearExcelResiliencyRegistry();
}

// -------------------------------------------------------------------------------------
// MHTML helpers
// -------------------------------------------------------------------------------------
function rowCells(trHtml, maxCells = Infinity) {
    const cells = [];
    const re = /<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi;
    let m;
    while ((m = re.exec(trHtml)) !== null && cells.length < maxCells) {
        cells.push(m[1].replace(/<[^>]+>/g, "").replace(/&nbsp;/g, " ").trim());
    }
    return cells;
}

// 생산계획(ZPPM6680)에서 판매문서 목록 추출: 전체 / 남산 자체 라인(Ver 0AM*/0AT*/0ARD)
function extractPlanSalesDocs(filePath) {
    const result = { all: [], namsan: [], verCounts: {} };
    if (!fs.existsSync(filePath)) return result;
    const content = fs.readFileSync(filePath, "utf8");
    const rows = content.match(/<tr[^>]*>[\s\S]*?<\/tr>/gi) || [];
    if (rows.length < 2) return result;

    let headerIdx = -1, salesDocIdx = -1, verIdx = -1;
    for (let i = 0; i < Math.min(10, rows.length); i++) {
        const cells = rowCells(rows[i]).map(c => c.toUpperCase());
        const sd = cells.findIndex(c => c.includes("SALES DOC") || c.includes("SALESDOC") || c.includes("판매문서") || c.includes("S/O ORDER"));
        if (sd !== -1) {
            headerIdx = i;
            salesDocIdx = sd;
            verIdx = cells.findIndex(c => c === "VER." || c === "VER" || c === "버전");
            break;
        }
    }
    if (salesDocIdx === -1) { headerIdx = 0; salesDocIdx = 11; }

    const all = new Set();
    const namsan = new Set();
    for (let i = headerIdx + 1; i < rows.length; i++) {
        const cells = rowCells(rows[i]);
        const doc = cells[salesDocIdx];
        if (!doc || !/^\d{5,12}$/.test(doc)) continue;
        all.add(doc);
        const ver = verIdx !== -1 ? (cells[verIdx] || "") : "";
        result.verCounts[ver] = (result.verCounts[ver] || 0) + 1;
        if (isNamsanVer(ver)) namsan.add(doc);
    }
    result.all = Array.from(all);
    result.namsan = Array.from(namsan);
    return result;
}

// ZPPR6470 결과 파일 병합
//  - primaryFiles: 사내 가공품(e) 분할 조회 결과 (서로 겹치지 않는 오더 범위)
//  - appendFiles : A급 유니트(PS/PZ) 조회 결과 (e 결과와 겹치는 행은 제외)
//  중복 판정 키: Order + Reservation + Item (SAP 예약 품목 고유 키)
function mergeComponentExports(primaryFiles, appendFiles, targetPath) {
    const files = [...primaryFiles, ...appendFiles].filter(f => f && fs.existsSync(f));
    if (files.length === 0) return null;

    const templateContent = fs.readFileSync(files[0], "utf8");
    const firstTrStart = templateContent.search(/<tr[^>]*>/i);
    const firstTrEnd = templateContent.indexOf("</tr>", firstTrStart);
    const tableEnd = templateContent.lastIndexOf("</table>");
    if (firstTrStart === -1 || firstTrEnd === -1 || tableEnd === -1) {
        throw new Error(`ZPPR6470 결과 파일 형식을 인식할 수 없습니다: ${path.basename(files[0])}`);
    }
    const headerCells = rowCells(templateContent.slice(firstTrStart, firstTrEnd + 5)).map(c => c.toUpperCase());
    const findCol = (name, fallback) => {
        const i = headerCells.indexOf(name);
        return i !== -1 ? i : fallback;
    };
    const iOrder = findCol("ORDER", 4);
    const iResv = findCol("RESERVATION", 5);
    const iItem = headerCells.findIndex(c => c.startsWith("ITEM NO")) !== -1
        ? headerCells.findIndex(c => c.startsWith("ITEM NO"))
        : 6;
    const keyCellCount = Math.max(iOrder, iResv, iItem) + 1;

    const seen = new Set();
    const outRows = [];
    let primaryRows = 0;
    let appendedRows = 0;

    // 열 이름(같은 이름이 여러 개면 순번까지)으로 기준 파일의 열 위치를 찾는 표
    const colKeys = (hdr) => { const seenName = {}; return hdr.map(h => { seenName[h] = (seenName[h] || 0) + 1; return h + "#" + seenName[h]; }); };
    const templateKeys = colKeys(headerCells);
    const addFile = (filePath, isAppend) => {
        const content = filePath === files[0] ? templateContent : fs.readFileSync(filePath, "utf8");
        const trs = content.match(/<tr[^>]*>[\s\S]*?<\/tr>/gi) || [];
        if (trs.length === 0) return;
        const fileKeys = colKeys(rowCells(trs[0]).map(c => c.toUpperCase()));
        const sameLayout = fileKeys.length === templateKeys.length && fileKeys.every((k, i) => k === templateKeys[i]);
        let remap = null;
        if (!sameLayout) {
            const pos = new Map(fileKeys.map((k, i) => [k, i]));
            remap = templateKeys.map(k => (pos.has(k) ? pos.get(k) : -1));
            console.warn(`[Sync] 병합: ${path.basename(filePath)} 열 구성이 달라 열 이름 기준으로 맞춤 (${fileKeys.length}열 → ${templateKeys.length}열)`);
        }
        for (let i = 1; i < trs.length; i++) { // 0 = header row
            let tr = trs[i];
            if (remap) {
                const all = rowCells(tr);
                tr = "<tr>" + remap.map(j => "<td>" + (j === -1 ? "" : (all[j] || "")) + "</td>").join("") + "</tr>";
            }
            const cells = rowCells(tr, keyCellCount);
            const key = `${cells[iOrder] || ""}|${cells[iResv] || ""}|${cells[iItem] || ""}`;
            if (key !== "||" && seen.has(key)) continue;
            seen.add(key);
            outRows.push(tr);
            if (isAppend) appendedRows++; else primaryRows++;
        }
    };
    primaryFiles.filter(f => f && fs.existsSync(f)).forEach(f => addFile(f, false));
    appendFiles.filter(f => f && fs.existsSync(f)).forEach(f => addFile(f, true));

    const merged = templateContent.slice(0, firstTrEnd + 5) + "\r\n" +
        outRows.join("\r\n") + "\r\n" +
        templateContent.slice(tableEnd);
    fs.writeFileSync(targetPath, merged, "utf8");
    return { primaryRows, appendedRows, totalRows: outRows.length };
}

function archiveCurrentSapSnapshot() {
    try {
        const files = ['sap_1840.mhtml', 'sap_1842.mhtml', 'sap_component_1840.mhtml', 'sap_component_1842.mhtml'];
        const existing = files.filter(f => fs.existsSync(path.join(WORKSPACE_DIR, f)));
        if (existing.length === 0) return null;

        const historyDir = path.join(WORKSPACE_DIR, 'sap_history');
        if (!fs.existsSync(historyDir)) fs.mkdirSync(historyDir, { recursive: true });

        const now = new Date();
        const pad = n => String(n).padStart(2, '0');
        const tsId = `${now.getFullYear()}${pad(now.getMonth()+1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
        const snapshotDir = path.join(historyDir, tsId);
        fs.mkdirSync(snapshotDir, { recursive: true });

        // 스냅샷은 gzip 압축본(.mhtml.gz)으로 보관 (부품 소요 파일이 100MB를 넘어 원본 보관 시 디스크 부담)
        const { writeGzipCopy } = require("./sap_files");
        const stats = {};
        existing.forEach(f => {
            const src = path.join(WORKSPACE_DIR, f);
            const dst = path.join(snapshotDir, f);
            writeGzipCopy(src, dst);
            const st = fs.statSync(src);
            stats[f] = { size: st.size, mtime: st.mtime, compressed: true };
        });

        const meta = {
            id: tsId,
            title: `${now.getFullYear()}-${pad(now.getMonth()+1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}`,
            timestamp: now.getTime(),
            createdAt: now.toISOString(),
            files: existing,
            fileStats: stats
        };
        fs.writeFileSync(path.join(snapshotDir, 'metadata.json'), JSON.stringify(meta, null, 2), 'utf8');
        console.log(`[Snapshot] Archived current SAP files to sap_history/${tsId}`);

        // Auto-prune old snapshots (keep latest 5) to prevent disk bloat
        try {
            const dirs = fs.readdirSync(historyDir)
                .filter(d => {
                    try { return fs.statSync(path.join(historyDir, d)).isDirectory(); } catch (e) { return false; }
                })
                .sort()
                .reverse();
            const MAX_SNAPSHOTS = 5;
            if (dirs.length > MAX_SNAPSHOTS) {
                for (let i = MAX_SNAPSHOTS; i < dirs.length; i++) {
                    fs.rmSync(path.join(historyDir, dirs[i]), { recursive: true, force: true });
                    console.log(`[Snapshot] Pruned old snapshot sap_history/${dirs[i]}`);
                }
            }
        } catch (pruneErr) {
            console.warn('[Snapshot] Failed to prune old snapshots:', pruneErr.message);
        }

        return tsId;
    } catch (e) {
        console.error('[Snapshot] Archive error:', e.message);
        return null;
    }
}

function setClipboardText(textList) {
    const data = (textList || []).join("\r\n");
    execSync("clip", { input: data });
}

function getDefaultMonths() {
    const now = new Date();
    const y = now.getFullYear();
    const m = now.getMonth();
    const dStart = new Date(y, m - 1, 1);
    const dEnd = new Date(y, m + 4, 1);
    const fmt = d => d.getFullYear() + "." + String(d.getMonth() + 1).padStart(2, "0");
    return { start: fmt(dStart), end: fmt(dEnd) };
}

function getParallelSetting(options) {
    let n = Number(options.parallel || process.env.SAP_SYNC_PARALLEL || 0);
    if (!n) {
        try {
            const pref = JSON.parse(fs.readFileSync(PREF_PATH, "utf8"));
            n = Number(pref && pref.sapSyncParallel) || 0;
        } catch (e) {}
    }
    if (!n) n = DEFAULT_PARALLEL_SESSIONS;
    return Math.max(1, Math.min(MAX_PARALLEL_SESSIONS, Math.floor(n)));
}

function splitEvenly(list, maxSize) {
    if (list.length === 0) return [];
    const count = Math.ceil(list.length / maxSize);
    const size = Math.ceil(list.length / count);
    const out = [];
    for (let i = 0; i < list.length; i += size) out.push(list.slice(i, i + size));
    return out;
}

const FATAL_MARKERS = ["ERROR_NO_SAPGUI", "ERROR_NO_SCRIPTING", "ERROR_NO_CONNECTION"];

function mapVbsError(out, fallback) {
    if (out.includes("ERROR_NO_SAPGUI")) return "SAP Logon이 실행되어 있지 않습니다. SAP Logon을 먼저 실행하고 로그인해 주세요.";
    if (out.includes("ERROR_NO_SCRIPTING")) return "SAP GUI 스크립팅이 비활성화되어 있습니다. SAP 옵션에서 스크립팅 설정을 확인해 주세요.";
    if (out.includes("ERROR_NO_CONNECTION")) return "로그인된 SAP 연결이 없습니다. SAP 시스템에 로그인해 주세요.";
    if (out.includes("ERROR_NO_SESSION")) return "활성화된 SAP 세션 창(화면)이 없습니다.";
    if (out.includes("ERROR_ZERO_ROWS")) return `SAP ERP 조회 결과가 0건입니다. (${out.trim()}) SAP의 조회 조건(기간/버전/플랜트)을 확인해 주세요.`;
    return out.trim() || fallback;
}

// -------------------------------------------------------------------------------------
// SAP session management
// -------------------------------------------------------------------------------------
// 동기화 전용 SAP 세션을 새로 엽니다 (사용자가 작업 중인 기존 세션은 건드리지 않음)
async function openSapSessions(newSessionsWanted) {
    const script = path.join(__dirname, "sap_sessions.vbs");
    const res = await runProcess("cscript", ["//Nologo", script, "open", String(Math.max(0, newSessionsWanted))], { timeoutMs: 60000, cancellable: true });
    const out = res.stdout + " " + res.stderr;
    if (res.code !== 0) {
        if (FATAL_MARKERS.some(m => out.includes(m)) || out.includes("ERROR_NO_SESSION")) {
            throw new Error(mapVbsError(out, "SAP 세션 확인 실패"));
        }
        return { main: null, created: [] };
    }
    const main = (out.match(/MAIN:(\d+)/) || [])[1] || null;
    const before = ((out.match(/BEFORE:([\d,]*)/) || [])[1] || "").split(",").filter(Boolean);
    const after = [...out.matchAll(/SESSION:(\d+)/g)].map(m => m[1]);
    const created = after.filter(s => !before.includes(s));
    return { main, created };
}

async function closeSapSessions(sesNums) {
    if (!sesNums || sesNums.length === 0) return;
    const script = path.join(__dirname, "sap_sessions.vbs");
    await runProcess("cscript", ["//Nologo", script, "close", ...sesNums.map(String)], { timeoutMs: 30000 });
}

// 클립보드 입력 구간 직렬화 (병렬 작업이 서로의 오더 목록을 덮어쓰지 않도록)
// 엑셀(XXL) 내보내기 구간 직렬화 (세션 간 동시 내보내기 시 SAP GUI 'Select Spreadsheet' 대화상자 교착 방지)
function createLock() {
    let chain = Promise.resolve();
    return (fn) => {
        const run = chain.then(fn, fn);
        chain = run.catch(() => {});
        return run;
    };
}
const withClipboardLock = createLock();
const withExportLock = createLock();

function makeJobError(job, phase, res) {
    if (cancelRequested || res.cancelled) return makeCancelError();
    const out = (res.stdout + " " + res.stderr).trim();
    if (res.timedOut) {
        const err = new Error(phase === "export"
            ? `${job.label} 엑셀 내보내기가 ${EXPORT_TIMEOUT_MS / 60000}분 내에 끝나지 않았습니다. SAP 화면에 열린 팝업(예: 'Select Spreadsheet')을 닫은 뒤 다시 동기화해 주세요.`
            : `${job.label} SAP 조회가 ${QUERY_TIMEOUT_MS / 60000}분 내에 끝나지 않았습니다. SAP 화면 상태를 확인한 뒤 다시 동기화해 주세요.`);
        err.fatal = true; // SAP GUI가 멈춘 상태에서는 재시도해도 같은 세션에서 다시 멈춤
        err.timedOut = true;
        err.phase = phase;
        return err;
    }
    const err = new Error(mapVbsError(out, `${job.label} 실행 실패 (exit ${res.code})`));
    err.fatal = FATAL_MARKERS.some(m => out.includes(m)) || out.includes("ERROR_ZERO_ROWS");
    err.sapMemory = out.includes("ERROR_SAP_MEMORY");
    return err;
}

// 작업 1건: ① SAP 조회(세션별 병렬) → ② 엑셀 내보내기(전체 세션 중 1개씩) → 결과 파일 경로 (0건이면 null)
// CV Note 수집 사용 여부 (문제 시 false로 끄면 기존 동기화와 동일)
const CVNOTE_ENABLED = true;

function runJob(job, sesNum) {
    return job.kind === "cvnote" ? runCvNoteJob(job, sesNum) : runSapExportJob(job, sesNum);
}

// CV Note 1묶음: S/O 목록을 클립보드로 넣고 ZPPM6860_1에서 한 건씩 읽음 → 결과 파일 경로
async function runCvNoteJob(job, sesNum) {
    const env = { CVNOTE_OUT: path.join(TMP_DIR, `${job.key}.tsv`), CVNOTE_PLANT: job.plant || "1840" };
    if (sesNum !== null && sesNum !== undefined) env.SAP_SES = String(sesNum);
    tryUnlink(env.CVNOTE_OUT);
    const args = ["//Nologo", path.join(__dirname, "zppm6860_cvnote.vbs")];
    // ZPPM6860_1은 조회가 느림(S/O 100건에 약 2분) + 1건씩 팝업 읽기(약 1초). 여유 있게 잡고, 끊겨도 읽은 만큼은 사용
    const timeoutMs = 15 * 60 * 1000 + job.docs.length * 6000;
    let runPromise;
    await withClipboardLock(async () => {
        setClipboardText(job.docs);
        let markInputDone;
        const inputDone = new Promise(r => { markInputDone = r; });
        runPromise = runProcess("cscript", args, {
            env, timeoutMs, cancellable: true,
            onLine: line => {
                if (line.includes("INPUT_DONE")) markInputDone();
                const m = line.match(/PROGRESS:(\d+)/);
                if (m) job.progress = Number(m[1]);
            }
        });
        await Promise.race([inputDone, runPromise]);
    });
    const res = await runPromise;
    if (res.code !== 0) {
        // 시간 초과 등으로 끊겨도 25건마다 중간 저장된 결과가 있으면 그만큼은 반영
        const partial = fs.existsSync(env.CVNOTE_OUT) ? fs.readFileSync(env.CVNOTE_OUT, "utf8").split(/\r?\n/).filter(l => l.trim()).length : 0;
        if (partial > 0 && !cancelRequested) {
            console.warn(`[Sync] ${job.label} 중간에 끊김 → 읽은 ${partial}건만 반영 (${res.timedOut ? "시간 초과" : "exit " + res.code})`);
            return env.CVNOTE_OUT;
        }
        throw makeJobError(job, "query", res);
    }
    if ((res.stdout || "").includes("INFO_ZERO_ROWS")) return null;
    if (!fs.existsSync(env.CVNOTE_OUT)) throw new Error(`${job.label} 결과 파일이 없습니다.`);
    const n = Number(((res.stdout || "").match(/QUERY_DONE:(\d+)/) || [])[1] || 0);
    console.log(`[Sync] ${job.label} → ${n}건 읽음 (ses[${sesNum}])`);
    return env.CVNOTE_OUT;
}

async function runSapExportJob(job, sesNum) {
    const baseEnv = {};
    if (sesNum !== null && sesNum !== undefined) baseEnv.SAP_SES = String(sesNum);

    // ① 조회
    const queryArgs = ["//Nologo", path.join(__dirname, job.vbs), ...job.args];
    let queryPromise;
    if (job.docs) {
        // 입력 단계(클립보드 붙여넣기)가 끝날 때(INPUT_DONE)까지만 클립보드 잠금 유지
        await withClipboardLock(async () => {
            setClipboardText(job.docs);
            let markInputDone;
            const inputDone = new Promise(r => { markInputDone = r; });
            queryPromise = runProcess("cscript", queryArgs, {
                env: baseEnv,
                timeoutMs: QUERY_TIMEOUT_MS,
                cancellable: true,
                onLine: line => { if (line.includes("INPUT_DONE")) markInputDone(); }
            });
            await Promise.race([inputDone, queryPromise]);
        });
    } else {
        queryPromise = runProcess("cscript", queryArgs, { env: baseEnv, timeoutMs: QUERY_TIMEOUT_MS, cancellable: true });
    }
    const qRes = await queryPromise;
    if (qRes.code !== 0) throw makeJobError(job, "query", qRes);
    const qOut = qRes.stdout + " " + qRes.stderr;
    if (qOut.includes("INFO_ZERO_ROWS")) return null;
    const rowCount = Number((qOut.match(/QUERY_DONE:(\d+)/) || [])[1] || 0);

    // ② 내보내기 (직렬)
    return withExportLock(async () => {
        markExportBusy(true);
        try {
            return await runExportPhase(job, sesNum, baseEnv, rowCount);
        } finally {
            markExportBusy(false);
        }
    });
}

// SAP가 엑셀(XXL)로 파일을 넘기는 동안에는 자동 닫기(excel_export_closer.ps1)가 Excel을 건드리지 않도록
// 표시 파일을 둠. 내보내기가 끝난 뒤에도 Excel이 파일을 받는 시간을 위해 15초 더 유지
const EXPORT_BUSY_FLAG = path.join(TMP_DIR, "export.busy");
let exportBusyTimer = null;
function markExportBusy(busy) {
    try {
        if (exportBusyTimer) { clearTimeout(exportBusyTimer); exportBusyTimer = null; }
        if (busy) {
            if (!fs.existsSync(TMP_DIR)) fs.mkdirSync(TMP_DIR, { recursive: true });
            fs.writeFileSync(EXPORT_BUSY_FLAG, new Date().toISOString());
        } else {
            exportBusyTimer = setTimeout(() => tryUnlink(EXPORT_BUSY_FLAG), 15000);
        }
    } catch (e) {}
}

async function runExportPhase(job, sesNum, baseEnv, rowCount) {
    {
        const exportFile = `export_${job.key}_${Date.now()}.MHTML`;
        const exportPath = path.join(SAP_GUI_DIR, exportFile);
        const xRes = await runProcess("cscript", ["//Nologo", path.join(__dirname, "export_grid.vbs")], {
            env: { ...baseEnv, SAP_EXPORT_DIR: SAP_GUI_DIR, SAP_EXPORT_FILE: exportFile, SAP_GRID_ID: GRID_IDS[job.vbs] },
            timeoutMs: EXPORT_TIMEOUT_MS,
            cancellable: true
        });
        if (xRes.code !== 0) throw makeJobError(job, "export", xRes);

        // 내보내기 파일이 완전히 기록될 때까지 대기 (크기 안정화 확인)
        const deadline = Date.now() + EXPORT_WAIT_MS;
        let lastSize = -1;
        let foundPath = null;
        while (Date.now() < deadline) {
            if (cancelRequested) throw makeCancelError();
            let candidate = fs.existsSync(exportPath) ? exportPath : null;
            if (!candidate) {
                for (const dir of WATCH_DIRS) {
                    const p = path.join(dir, exportFile);
                    if (fs.existsSync(p)) { candidate = p; break; }
                }
            }
            if (candidate) {
                let size = -1;
                try { size = fs.statSync(candidate).size; } catch (e) {}
                if (size > 1000 && size === lastSize) { foundPath = candidate; break; }
                lastSize = size;
            }
            await sleep(500);
        }
        if (!foundPath) {
            throw new Error(`${job.label} 결과 파일(${exportFile}) 생성 대기시간 초과`);
        }

        const tmpPath = path.join(TMP_DIR, `${job.key}.mhtml`);
        let copied = false;
        for (let retry = 0; retry < 10 && !copied; retry++) {
            try {
                fs.copyFileSync(foundPath, tmpPath);
                copied = true;
            } catch (e) {
                await sleep(500);
            }
        }
        if (!copied) fs.copyFileSync(foundPath, tmpPath);

        // 주의: export 파일은 여기서 지우지 않음. SAP가 넘긴 파일을 Excel이 아직 여는 중에 삭제하면
        // Excel이 "파일을 찾을 수 없습니다" 모달을 띄우고, 다음 내보내기에서 SAP GUI가 그 Excel을 기다리며 멈춤.
        // → 모든 작업이 끝난 뒤 finalExcelCleanup()에서 경로 기준으로 닫고 삭제
        // 서식 제거 + (부품 소요는) 필요한 열만 남김 → 저장 용량·서버 읽기 시간 절감. 실패하면 원본 그대로 사용
        const slim = slimSapExportFile(tmpPath, job.vbs === "zppr6470.vbs" ? "component" : "plan");
        const sizeMb = (fs.statSync(tmpPath).size / 1024 / 1024).toFixed(2);
        const slimText = slim ? `, 슬림화 ${(slim.before / 1024 / 1024).toFixed(1)}→${sizeMb} MB · 열 ${slim.colsBefore}→${slim.cols}` : `, ${sizeMb} MB (슬림화 안 함)`;
        console.log(`[Sync] ${job.label} → ${rowCount.toLocaleString()}행${slimText} (ses[${sesNum}])`);
        return tmpPath;
    }
}

// A급 유니트 조회가 끝내 실패한 오더는 직전 데이터(현재 sap_component_1840)에서 해당 오더의 A급 행을 가져와
// 빈 채로 교체되지 않게 함 (빠지면 변동 분석에서 가짜 '삭제'가 수천 건 잡힘)
function buildUnitAFallbackFile(prevFilePath, salesDocs, outPath) {
    const { readSapText } = require("./sap_files");
    const content = readSapText(prevFilePath);
    if (!content) return null;
    const docSet = new Set(salesDocs.map(String));
    const trs = content.match(/<tr[^>]*>[\s\S]*?<\/tr>/gi) || [];
    if (trs.length < 2) return null;
    const header = rowCells(trs[0]).map(c => c.toUpperCase());
    const iSO = header.indexOf("S/O ORDER");
    const iWare = header.indexOf("WAREHOUSE CONTROLLER");
    if (iSO === -1 || iWare === -1) return null;
    const need = Math.max(iSO, iWare) + 1;
    const keep = [];
    for (let i = 1; i < trs.length; i++) {
        const cells = rowCells(trs[i], need);
        const ware = (cells[iWare] || "").trim();
        if ((ware === "PS" || ware === "PZ") && docSet.has((cells[iSO] || "").trim())) keep.push(trs[i]);
    }
    if (keep.length === 0) return null;
    const firstTrStart = content.search(/<tr[^>]*>/i);
    const firstTrEnd = content.indexOf("</tr>", firstTrStart);
    const tableEnd = content.lastIndexOf("</table>");
    fs.writeFileSync(outPath, content.slice(0, firstTrEnd + 5) + "\r\n" + keep.join("\r\n") + "\r\n" + content.slice(tableEnd), "utf8");
    slimSapExportFile(outPath, "component");
    return { file: outPath, rows: keep.length };
}

// -------------------------------------------------------------------------------------
// Main pipeline
// -------------------------------------------------------------------------------------
const CARD_BY_GROUP = {
    plan1840: "sap-card-1840",
    comp1840: "sap-card-comp-1840",
    plan1842: "sap-card-1842",
    comp1842: "sap-card-comp-1842"
};
const STEP_BY_GROUP = { plan1840: 1, comp1840: 2, cvnote: 2, plan1842: 3, comp1842: 4 };

async function runSapSync(options = {}) {
    if (currentSyncState.running) {
        throw new Error("이미 SAP 동기화 작업이 진행 중입니다.");
    }

    const defaults = getDefaultMonths();
    const startMonth = options.startMonth || defaults.start;
    const endMonth = options.endMonth || defaults.end;
    const onProgress = options.onProgress || (() => {});
    const parallelWanted = getParallelSetting(options);

    cancelRequested = false;
    currentSyncState = {
        running: true,
        currentStep: 1,
        totalSteps: 4,
        progressPct: 0,
        activeCards: [],
        statusText: "동기화 시작...",
        error: null,
        startedAt: new Date().toISOString(),
        finishedAt: null,
        results: { startMonth, endMonth }
    };

    const t0 = Date.now();
    let ownSessions = [];
    let exportCloser = null;

    try {
        console.log("\n=======================================================");
        console.log(`  [SAP One-Stop Sync] ${startMonth} ~ ${endMonth} (parallel sessions: ${parallelWanted})`);
        console.log("=======================================================\n");

        if (!fs.existsSync(TMP_DIR)) fs.mkdirSync(TMP_DIR, { recursive: true });
        fs.readdirSync(TMP_DIR).forEach(f => tryUnlink(path.join(TMP_DIR, f)));
        if (!fs.existsSync(SAP_GUI_DIR)) fs.mkdirSync(SAP_GUI_DIR, { recursive: true });

        await removeExportFiles(listExportFiles());
        clearExcelResiliencyRegistry();
        exportCloser = startExportCloser(currentSyncState.startedAt);

        // --- SAP 세션 준비 (병렬) ---
        currentSyncState.statusText = `SAP 세션 준비 중 (병렬 ${parallelWanted}개)...`;
        onProgress(currentSyncState);
        // 사용자가 SAP에서 작업 중인 화면(기존 세션)을 보호하기 위해 동기화 전용 세션을 새로 열어 사용.
        // 새 세션을 하나도 열 수 없을 때(세션 한도 등)만 기존 첫 번째 세션을 사용
        const sesInfo = await openSapSessions(parallelWanted);
        ownSessions = sesInfo.created;
        if (cancelRequested) throw makeCancelError();
        const sessions = ownSessions.length > 0 ? [...ownSessions] : [sesInfo.main !== null ? sesInfo.main : null];
        if (ownSessions.length === 0) {
            console.warn("[Sync] 새 SAP 세션을 열 수 없어 기존 세션을 사용합니다. (작업 중인 SAP 화면이 바뀔 수 있음)");
        }
        currentSyncState.results.parallelSessions = sessions.length;
        currentSyncState.results.usedExistingSession = ownSessions.length === 0;
        console.log(`[Sync] Using SAP sessions: ${sessions.map(s => `ses[${s}]`).join(", ")}`);

        // --- 작업 큐 / 스케줄러 ---
        const queue = [];
        const running = new Set();
        const results = {};
        const warnings = [];
        let doneWeight = 0;
        let plannedWeight = 1 + 0.3 + 4 + 2 + 1; // 초기 추정치 (계획 확정 후 재계산)
        let aborted = null;
        const failedUnitADocs = [];   // 재시도까지 실패한 A급 묶음의 오더 (직전 데이터로 대체)
        let cvNoteDocs = null;        // CV Note를 요청한 S/O 목록 (이 목록에 있는 S/O만 저장)
        const stuckSessions = [];     // 응답이 없어 제외한 SAP 세션
        let activeWorkers = sessions.length;
        let waiters = [];
        const notify = () => { const ws = waiters; waiters = []; ws.forEach(w => w()); };

        const updateProgress = () => {
            const groups = [...new Set([...running].map(j => j.group))];
            currentSyncState.activeCards = groups.map(g => CARD_BY_GROUP[g]).filter(Boolean);
            currentSyncState.currentStep = groups.length ? Math.max(...groups.map(g => STEP_BY_GROUP[g] || 1)) : currentSyncState.currentStep;
            currentSyncState.progressPct = Math.min(99, Math.round(3 + 95 * doneWeight / Math.max(plannedWeight, doneWeight + 0.01)));
            const runningLabels = [...running].map(j => j.label).join(" · ");
            currentSyncState.statusText = `[SAP 병렬 ${sessions.length}세션] ${runningLabels || "결과 정리 중"}`;
            onProgress(currentSyncState);
        };

        const addJob = (job) => {
            queue.push(job);
            queue.sort((a, b) => (b.priority || 0) - (a.priority || 0));
            notify();
        };

        const nextJob = async () => {
            while (true) {
                if (aborted || cancelRequested) return null;
                if (queue.length > 0) {
                    // 꺼내는 즉시 실행 중으로 표시해야 다른 워커가 "할 일 없음"으로 오판해 종료하지 않음
                    const job = queue.shift();
                    running.add(job);
                    return job;
                }
                if (running.size === 0) return null;
                await new Promise(r => { waiters.push(r); });
            }
        };

        const worker = async (sesNum) => {
            while (true) {
                const job = await nextJob();
                if (!job) { notify(); return; }
                updateProgress();
                const jt = Date.now();
                try {
                    let out;
                    try {
                        out = await runJob(job, sesNum);
                    } catch (e1) {
                        // SAP 메모리 덤프: 오더 목록을 절반으로 나눠 다시 큐에 넣음 (현재 작업은 성공 처리)
                        if (e1.sapMemory && job.docs && job.docs.length >= MIN_SPLIT_BATCH * 2) {
                            const half = Math.ceil(job.docs.length / 2);
                            [job.docs.slice(0, half), job.docs.slice(half)].forEach((docs, i) => addJob({
                                ...job,
                                key: `${job.key}_${i}`,
                                docs,
                                weight: (job.weight || 1) / 2,
                                label: `${job.label.replace(/\s*\(\d+개 오더\)$/, "")} [분할 ${i + 1}/2] (${docs.length}개 오더)`
                            }));
                            console.warn(`[Sync] ${job.label}: SAP 메모리 한도 초과 → ${half}건씩 분할 재조회`);
                            currentSyncState.results.memorySplits = (currentSyncState.results.memorySplits || 0) + 1;
                            plannedWeight += job.weight || 1; // 분할 작업만큼 진행률 분모 보정
                            continue;
                        }
                        if (e1.fatal) throw e1;
                        console.warn(`[Sync] ${job.label} 1차 실패 → 재시도: ${e1.message}`);
                        out = await runJob(job, sesNum);
                    }
                    results[job.key] = out;
                    console.log(`[Sync] ✔ ${job.label} (${((Date.now() - jt) / 1000).toFixed(0)}s, ses[${sesNum}])`);
                    if (job.onDone) job.onDone(out);
                } catch (err) {
                    // 시간 초과로 멈춘 SAP 세션은 이후 작업에 쓰지 않음 (같은 세션에서 계속 멈추는 것 방지)
                    const sessionStuck = !!err.timedOut && !cancelRequested;
                    if (cancelRequested || err.cancelled) {
                        if (!aborted) aborted = makeCancelError();
                    } else if (job.optional && !job._retried) {
                        // A급 유니트: 마지막에 다른 세션에서 한 번 더 시도
                        console.warn(`[Sync] ${job.label} 실패 → 나중에 재시도: ${err.message}`);
                        addJob({ ...job, _retried: true, priority: 5, label: `${job.label} [재시도]` });
                        plannedWeight += job.weight || 1;
                    } else if (job.optional) {
                        warnings.push(`${job.label}: ${err.message} → 직전 데이터로 대체`);
                        if (job.docs && String(job.key).startsWith("comp1840_unitA")) failedUnitADocs.push(...job.docs);
                        console.warn(`[Sync] ✖ ${job.label} 재시도도 실패 → 직전 데이터로 대체: ${err.message}`);
                    } else if (err.timedOut && !job._retried && sessions.length > 1 && activeWorkers > 1) {
                        // 필수 작업(생산계획·사내 가공품)이 시간 초과로 멈추면 동기화 전체를 버리지 않고,
                        // 멈춘 세션은 빼고 다른 세션에서 가장 먼저 한 번 더 시도 (11/26 사내 가공품 3/3 내보내기 멈춤으로 전체 실패)
                        console.warn(`[Sync] ${job.label} 시간 초과 → 다른 세션에서 재시도: ${err.message}`);
                        warnings.push(`${job.label}: 시간 초과로 다른 세션에서 재시도함`);
                        addJob({ ...job, _retried: true, priority: 200, label: `${job.label} [재시도]` });
                        plannedWeight += job.weight || 1;
                    } else if (!aborted) {
                        aborted = err;
                    }
                    if (sessionStuck && sessions.length > 1 && activeWorkers > 1) {
                        console.warn(`[Sync] ses[${sesNum}] 응답 없음 → 이 세션은 이번 동기화에서 제외`);
                        stuckSessions.push(sesNum);
                        running.delete(job);
                        doneWeight += job.weight || 1;
                        activeWorkers--;
                        updateProgress();
                        notify();
                        return;
                    }
                } finally {
                    if (running.has(job)) {
                        running.delete(job);
                        doneWeight += job.weight || 1;
                        updateProgress();
                        notify();
                    }
                }
            }
        };

        // 1840 생산계획 → 판매문서 추출 → 가공품(e) / 남산 A급 유니트 작업 생성
        addJob({
            key: "plan1840", group: "plan1840", label: "남산(1840) 생산계획(ZPPM6680)",
            vbs: "zppm6680.vbs", args: ["1840", startMonth, endMonth], weight: 1, priority: 100,
            onDone: (file) => {
                const docs = extractPlanSalesDocs(file);
                currentSyncState.results.docs1840Count = docs.all.length;
                currentSyncState.results.docs1840NamsanCount = docs.namsan.length;
                console.log(`[Sync] 1840 Sales Docs: 전체 ${docs.all.length}건 / 남산 자체 라인 ${docs.namsan.length}건`);
                if (docs.all.length === 0) return;

                // 사내 가공품(e): 병렬 세션 수만큼 균등 분할 (단일 세션이면 1회 조회)
                const eChunks = sessions.length > 1
                    ? splitEvenly(docs.all, Math.max(1000, Math.ceil(docs.all.length / sessions.length)))
                    : [docs.all];
                // A급 유니트(PS/PZ): 남산 자체 라인 오더만, 1,000건 이하로 균등 분할
                const aChunks = splitEvenly(docs.namsan, UNIT_A_BATCH_SIZE);

                plannedWeight += 2 * aChunks.length - 2; // A급 배치 수 확정에 따른 추정치 보정
                eChunks.forEach((chunk, i) => addJob({
                    key: `comp1840_e_${i}`, group: "comp1840",
                    label: `남산(1840) 사내 가공품(e) ${i + 1}/${eChunks.length} (${chunk.length}개 오더)`,
                    vbs: "zppr6470.vbs", args: ["1840", "e", "", "18", ""], docs: chunk,
                    weight: 4 / eChunks.length, priority: 60
                }));
                aChunks.forEach((chunk, i) => addJob({
                    key: `comp1840_unitA_${i}`, group: "comp1840",
                    label: `남산(1840) A급 유니트 PS/PZ ${i + 1}/${aChunks.length} (${chunk.length}개 오더)`,
                    vbs: "zppr6470.vbs", args: ["1840", "", "", "18", "PS,PZ"], docs: chunk,
                    weight: 2, priority: 50, optional: true
                }));
                currentSyncState.results.eChunks = eChunks.length;
                currentSyncState.results.unitABatches = aChunks.length;

                // CV Note(ZPPM6860_1): 남산 자체 라인 S/O. 1건당 약 1초라 세션 수만큼 나눠 병렬로 읽음 (실패해도 동기화는 계속)
                if (CVNOTE_ENABLED && docs.namsan.length > 0) {
                    const cvChunks = splitEvenly(docs.namsan, Math.max(100, Math.ceil(docs.namsan.length / sessions.length)));
                    cvChunks.forEach((chunk, i) => addJob({
                        key: `cvnote_${i}`, group: "cvnote", kind: "cvnote", plant: "1840",
                        label: `남산 CV Note ${i + 1}/${cvChunks.length} (${chunk.length}개 S/O)`,
                        docs: chunk, weight: chunk.length / 250, priority: 20, optional: true
                    }));
                    plannedWeight += docs.namsan.length / 250;
                    currentSyncState.results.cvNoteBatches = (currentSyncState.results.cvNoteBatches || 0) + cvChunks.length;
                    cvNoteDocs = (cvNoteDocs || []).concat(docs.namsan);
                }
            }
        });

        // 1842 생산계획 → 성주 가공품(F/44)
        addJob({
            key: "plan1842", group: "plan1842", label: "성주(1842) 생산계획(ZPPM6680)",
            vbs: "zppm6680.vbs", args: ["1842", startMonth, endMonth], weight: 0.3, priority: 90,
            onDone: (file) => {
                const docs = extractPlanSalesDocs(file);
                currentSyncState.results.docs1842Count = docs.all.length;
                console.log(`[Sync] 1842 Sales Docs: ${docs.all.length}건`);
                if (docs.all.length === 0) return;
                addJob({
                    key: "comp1842", group: "comp1842",
                    label: `성주(1842) 가공품(F/44) (${docs.all.length}개 오더)`,
                    vbs: "zppr6470.vbs", args: ["1842", "F", "44", "18"], docs: docs.all,
                    weight: 1, priority: 40
                });
                // CV Note(ZPPM6860_1): 성주 S/O 전체. 남산 묶음과 같은 방식(실패해도 동기화는 계속)
                if (CVNOTE_ENABLED) {
                    const cvChunks = splitEvenly(docs.all, Math.max(100, Math.ceil(docs.all.length / sessions.length)));
                    cvChunks.forEach((chunk, i) => addJob({
                        key: `cvnote_1842_${i}`, group: "cvnote", kind: "cvnote", plant: "1842",
                        label: `성주 CV Note ${i + 1}/${cvChunks.length} (${chunk.length}개 S/O)`,
                        docs: chunk, weight: chunk.length / 250, priority: 19, optional: true
                    }));
                    plannedWeight += docs.all.length / 250;
                    currentSyncState.results.cvNoteBatches = (currentSyncState.results.cvNoteBatches || 0) + cvChunks.length;
                    cvNoteDocs = (cvNoteDocs || []).concat(docs.all);
                }
            }
        });

        updateProgress();
        await Promise.all(sessions.map(s => worker(s)));
        if (cancelRequested) throw makeCancelError();
        if (aborted) throw aborted;

        // --- 결과 병합 및 원자적 저장 ---
        currentSyncState.statusText = "수집 결과 병합 및 저장 중...";
        currentSyncState.activeCards = [];
        onProgress(currentSyncState);

        if (!results.plan1840) throw new Error("남산(1840) 생산계획 결과가 없습니다.");
        if (!results.plan1842) throw new Error("성주(1842) 생산계획 결과가 없습니다.");

        const eFiles = Object.keys(results).filter(k => k.startsWith("comp1840_e_")).sort().map(k => results[k]).filter(Boolean);
        const aFiles = Object.keys(results).filter(k => k.startsWith("comp1840_unitA_")).sort().map(k => results[k]).filter(Boolean);
        if (failedUnitADocs.length > 0) {
            const fb = buildUnitAFallbackFile(path.join(WORKSPACE_DIR, "sap_component_1840.mhtml"), failedUnitADocs, path.join(TMP_DIR, "unitA_fallback.mhtml"));
            if (fb) {
                aFiles.push(fb.file);
                currentSyncState.results.unitAFallbackRows = fb.rows;
                console.warn(`[Sync] A급 조회 실패 오더 ${failedUnitADocs.length}건 → 직전 데이터 ${fb.rows}행으로 대체`);
            }
        }
        if (stuckSessions.length) currentSyncState.results.stuckSessions = stuckSessions;

        const staged = [];
        const stage = (src, finalName) => {
            if (!src || !fs.existsSync(src)) return;
            staged.push({ src, dest: path.join(WORKSPACE_DIR, finalName) });
        };
        stage(results.plan1840, "sap_1840.mhtml");
        stage(results.plan1842, "sap_1842.mhtml");

        if (eFiles.length > 0 || aFiles.length > 0) {
            const mergedPath = path.join(TMP_DIR, "merged_component_1840.mhtml");
            const m = mergeComponentExports(eFiles, aFiles, mergedPath);
            currentSyncState.results.comp1840Rows = m ? m.totalRows : 0;
            currentSyncState.results.unitAMergedRows = m ? m.appendedRows : 0;
            console.log(`[Sync] component_1840 병합: 가공품 ${m ? m.primaryRows : 0}행 + 남산 A급 ${m ? m.appendedRows : 0}행`);
            stage(mergedPath, "sap_component_1840.mhtml");
        }
        stage(results.comp1842, "sap_component_1842.mhtml");

        // 수집이 모두 성공한 경우에만 이전 데이터를 스냅샷으로 보관 후 교체 (실패 시 중복 스냅샷 방지)
        if (cancelRequested) throw makeCancelError();
        archiveCurrentSapSnapshot();
        for (const { src, dest } of staged) {
            fs.copyFileSync(src, dest);
        }
        // CV Note 반영 (읽은 묶음만. 실패한 묶음의 S/O는 이전 내용 유지)
        const cvFiles = Object.keys(results).filter(k => k.startsWith("cvnote_")).map(k => results[k]).filter(Boolean);
        if (cvFiles.length > 0) {
            try {
                currentSyncState.results.cvNotes = require("./cv_notes").ingestCvNoteFiles(cvFiles, cvNoteDocs);
            } catch (e) {
                console.warn("[CvNotes] update failed:", e.message);
                warnings.push(`CV Note 저장 실패: ${e.message}`);
            }
        }

        // 부품 생산 이력 대장에 새 소요 데이터 반영 (시스템 생산 이력X 판정용)
        try {
            require("./component_history").ingestComponentFiles(
                ["sap_component_1840.mhtml", "sap_component_1842.mhtml"].map(f => path.join(WORKSPACE_DIR, f))
            );
        } catch (e) {
            console.warn("[ComponentHistory] update failed:", e.message);
        }

        currentSyncState.results.warnings = warnings;
        currentSyncState.results.elapsedSec = Math.round((Date.now() - t0) / 1000);
        currentSyncState.progressPct = 100;
        currentSyncState.currentStep = 4;
        currentSyncState.activeCards = [];
        currentSyncState.statusText = warnings.length
            ? `✅ SAP 동기화 완료 (경고 ${warnings.length}건: ${warnings.join(" / ")})`
            : "✅ SAP 최신 데이터 동기화 완료! (남산/성주 4개 파일 갱신됨)";
        currentSyncState.finishedAt = new Date().toISOString();
        savePersistedSyncState();
        onProgress(currentSyncState);
        console.log("\n=======================================================");
        console.log(`  [SAP One-Stop Sync] COMPLETED in ${currentSyncState.results.elapsedSec}s`);
        console.log("=======================================================\n");

    } catch (err) {
        console.error("[Sync Error]", err.message);
        if (cancelRequested && !err.cancelled) err = makeCancelError();
        currentSyncState.error = err.message;
        currentSyncState.cancelled = !!err.cancelled;
        currentSyncState.statusText = err.cancelled
            ? "⏹ 동기화를 중단했습니다. (기존 데이터 그대로 유지)"
            : "❌ 동기화 실패: " + err.message;
        currentSyncState.activeCards = [];
        onProgress(currentSyncState);
        throw err;
    } finally {
        try { await closeSapSessions(ownSessions); } catch (e) {}
        try { await stopExportCloser(exportCloser); } catch (e) {}
        try { await finalExcelCleanup(); } catch (e) {}
        try {
            if (fs.existsSync(TMP_DIR)) fs.readdirSync(TMP_DIR).forEach(f => tryUnlink(path.join(TMP_DIR, f)));
        } catch (e) {}
        currentSyncState.running = false;
        cancelRequested = false;
    }

    return currentSyncState;
}

// CV Note만 따로 수집 (기준 데이터 만들기 / 수동 갱신용). 현재 생산계획(sap_1840)의 남산 자체 라인 S/O 대상
// - 동기화 전용 SAP 세션을 새로 열 수 있을 때만 실행 (사용자가 쓰는 SAP 화면은 건드리지 않음)
// - SAP 데이터 파일(생산계획/부품 소요)은 바꾸지 않고 sap_cache/cv_notes.json 만 갱신
async function runCvNoteOnly(options = {}) {
    if (currentSyncState.running) throw new Error("SAP 동기화가 진행 중입니다. 끝난 뒤 다시 실행해 주세요.");
    const docs1840 = extractPlanSalesDocs(path.join(WORKSPACE_DIR, "sap_1840.mhtml")).namsan;
    let docs1842 = [];
    try { docs1842 = extractPlanSalesDocs(path.join(WORKSPACE_DIR, "sap_1842.mhtml")).all; } catch (e) {}
    const docs = docs1840.concat(docs1842);
    if (docs.length === 0) throw new Error("생산계획(sap_1840/1842)에서 S/O를 찾지 못했습니다.");
    if (!fs.existsSync(TMP_DIR)) fs.mkdirSync(TMP_DIR, { recursive: true });
    const t0 = Date.now();
    const sesInfo = await openSapSessions(getParallelSetting(options));
    const own = sesInfo.created;
    if (own.length === 0) {
        throw new Error("새 SAP 세션을 열 수 없습니다. SAP 창을 몇 개 닫은 뒤 다시 실행해 주세요. (작업 중인 화면은 사용하지 않음)");
    }
    const files = [];
    try {
        // 세션마다 남산/성주 묶음을 차례로 처리 (조회 화면의 플랜트가 달라서 묶음을 플랜트별로 나눔)
        const chunks = [
            ...splitEvenly(docs1840, Math.max(1, Math.ceil(docs1840.length / own.length))).map(d => ({ plant: "1840", docs: d })),
            ...(docs1842.length ? splitEvenly(docs1842, Math.max(1, Math.ceil(docs1842.length / own.length))).map(d => ({ plant: "1842", docs: d })) : [])
        ].filter(c => c.docs.length);
        console.log(`[CvNoteOnly] 남산 S/O ${docs1840.length}건 + 성주 S/O ${docs1842.length}건 → SAP 세션 ${own.length}개 (${own.map(x => "ses[" + x + "]").join(", ")})`);
        const perSession = own.map(() => []);
        chunks.forEach((c, i) => perSession[i % own.length].push({ ...c, i }));
        const settled = await Promise.all(perSession.map(async (list, si) => {
            const out = [];
            for (const c of list) {
                try {
                    out.push({ status: "fulfilled", value: await runCvNoteJob({ key: `cvonly_${c.i}`, plant: c.plant, label: `CV Note ${c.plant} ${c.i + 1}/${chunks.length} (${c.docs.length}개 S/O)`, docs: c.docs }, own[si]) });
                } catch (e) { out.push({ status: "rejected", reason: e }); }
            }
            return out;
        }));
        const results = settled.flat();
        results.forEach((r, i) => {
            if (r.status === "fulfilled" && r.value) files.push(r.value);
            else if (r.status === "rejected") console.warn(`[CvNoteOnly] 묶음 ${i + 1} 실패: ${r.reason && r.reason.message}`);
        });
        const summary = files.length ? require("./cv_notes").ingestCvNoteFiles(files, docs) : null;
        const sec = Math.round((Date.now() - t0) / 1000);
        console.log(`[CvNoteOnly] 완료 ${Math.floor(sec / 60)}분 ${sec % 60}초 · 성공 묶음 ${files.length}/${chunks.length}`);
        return { summary, batches: chunks.length, okBatches: files.length, elapsedSec: sec };
    } finally {
        try { await closeSapSessions(own); } catch (e) {}
        files.forEach(p => tryUnlink(p));
    }
}

if (require.main === module && process.argv.includes("--cvnote-only")) {
    runCvNoteOnly({})
        .then(r => { console.log(JSON.stringify(r)); process.exit(r.okBatches > 0 ? 0 : 1); })
        .catch(err => { console.error("CV Note 수집 실패:", err.message); process.exit(1); });
} else if (require.main === module) {
    const args = process.argv.slice(2);
    let startArg = null, endArg = null, parallelArg = null;
    for (let i = 0; i < args.length; i++) {
        if (args[i] === "--start" && args[i + 1]) startArg = args[i + 1];
        if (args[i] === "--end" && args[i + 1]) endArg = args[i + 1];
        if (args[i] === "--parallel" && args[i + 1]) parallelArg = args[i + 1];
    }
    runSapSync({ startMonth: startArg, endMonth: endArg, parallel: parallelArg })
        .then(() => process.exit(0))
        .catch(err => {
            console.error("Fatal Sync Failure:", err.message);
            process.exit(1);
        });
}

module.exports = { runSapSync, runCvNoteOnly, getSyncStatus, requestSyncCancel, isNamsanVer, extractPlanSalesDocs, mergeComponentExports, buildUnitAFallbackFile };
