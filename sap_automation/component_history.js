// =====================================================================================
// 부품(가공품/A급 유니트) 생산 이력 대장
//
// "시스템 생산 이력X" 판정용: 품번별로 지금까지 SAP 소요 데이터에서 확인된 "가장 이른 생산월(YYYYMM)"을
// 영구 보관합니다. SAP 동기화 데이터는 조회 기간(전월~+4개월)과 스냅샷 5개만 남기 때문에, 이 대장이 없으면
// 오래전부터 양산 중인 부품도 조회 기간 첫 달에 '이력 없음'으로 잡힙니다.
//
// - 최초 1회: 남아 있는 과거 자료(구 SAP 부품 파일, sap_history 스냅샷, 변동분석 캐시)로 대장을 생성
// - 이후: SAP 동기화/업로드 때마다 새 부품 파일을 반영 (기존 기록은 지우지 않고 더 이른 월만 갱신)
// - 판정: 품번의 최초 생산월 >= 해당 행의 생산월  →  이전 생산월 소요 이력 없음 (시스템 생산 이력X)
// =====================================================================================
const fs = require("fs");
const path = require("path");
const { resolveSapPath, readSapText } = require("./sap_files");

const WORKSPACE_DIR = path.resolve(__dirname, "..");
// .sap_cache(재생성 가능한 캐시)와 분리해 보관: 지우면 과거 이력이 사라짐
const REGISTRY_PATH = path.join(WORKSPACE_DIR, "sap_cache", "component_history.json");

let registry = null;

function emptyRegistry() {
    return { version: 1, createdAt: new Date().toISOString(), updatedAt: null, firstYm: {}, ingested: {} };
}

function loadRegistry() {
    if (registry) return registry;
    try {
        if (fs.existsSync(REGISTRY_PATH)) {
            const data = JSON.parse(fs.readFileSync(REGISTRY_PATH, "utf8"));
            if (data && data.firstYm) {
                registry = { ...emptyRegistry(), ...data };
                return registry;
            }
        }
    } catch (e) {
        console.warn("[ComponentHistory] registry read failed:", e.message);
    }
    registry = null;
    return null;
}

function saveRegistry() {
    if (!registry) return;
    registry.updatedAt = new Date().toISOString();
    const dir = path.dirname(REGISTRY_PATH);
    if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
    const tmp = REGISTRY_PATH + ".tmp";
    fs.writeFileSync(tmp, JSON.stringify(registry), "utf8");
    fs.renameSync(tmp, REGISTRY_PATH);
}

function toYm(value) {
    const digits = String(value || "").replace(/\D/g, "");
    if (digits.length < 6) return 0;
    const ym = Number(digits.slice(0, 6));
    const mm = ym % 100;
    return mm >= 1 && mm <= 12 ? ym : 0;
}

function record(comp, ym) {
    const key = String(comp || "").trim().toUpperCase();
    if (!key || !ym) return false;
    const prev = registry.firstYm[key];
    if (!prev || ym < prev) {
        registry.firstYm[key] = ym;
        return true;
    }
    return false;
}

function fileSignature(filePath) {
    try {
        const st = fs.statSync(filePath);
        return `${st.size}:${Math.round(st.mtimeMs)}`;
    } catch (e) {
        return null;
    }
}

// ZPPR6470 부품 소요 MHTML (Component / Prod.Month 열)
function ingestComponentMhtml(filePath) {
    let content = readSapText(filePath) || "";
    if (/Content-Transfer-Encoding:\s*quoted-printable/i.test(content.slice(0, 3000))) {
        content = content.replace(/=\r?\n/g, "").replace(/=([0-9A-F]{2})/gi, (_, h) => String.fromCharCode(parseInt(h, 16)));
    }
    const rowRe = /<tr[^>]*>([\s\S]*?)<\/tr>/gi;
    const cellRe = /<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi;
    let m;
    let iComp = -1, iMon = -1, iDel = -1;
    let rows = 0, changed = 0;
    while ((m = rowRe.exec(content)) !== null) {
        const cells = [];
        let c;
        cellRe.lastIndex = 0;
        while ((c = cellRe.exec(m[1])) !== null) cells.push(c[1].replace(/<[^>]+>/g, "").trim());
        if (iComp === -1) {
            const up = cells.map(x => x.toUpperCase());
            if (up.includes("COMPONENT")) {
                iComp = up.indexOf("COMPONENT");
                iMon = up.findIndex(x => x.includes("PROD.MON"));
                iDel = up.findIndex(x => x.includes("DELETED ITEM"));
            }
            continue;
        }
        if (iDel !== -1 && (cells[iDel] || "").toUpperCase() === "X") continue;
        rows++;
        if (record(cells[iComp], toYm(cells[iMon]))) changed++;
    }
    return { rows, changed };
}

// 과거 변동분석 캐시(.sap_cache/diff_*.cache.json): records[].component / prodMonth
function ingestDiffCache(filePath) {
    const data = JSON.parse(fs.readFileSync(filePath, "utf8"));
    let rows = 0, changed = 0;
    (data.records || []).forEach(r => {
        rows++;
        if (record(r.component, toYm(r.prodMonth))) changed++;
    });
    return { rows, changed };
}

function ingestFile(filePath, kind) {
    if (!registry) return null;
    const real = kind === "diffcache" ? (fs.existsSync(filePath) ? filePath : null) : resolveSapPath(filePath);
    if (!real) return null;
    const sig = fileSignature(real);
    const rel = path.relative(WORKSPACE_DIR, filePath);
    if (sig && registry.ingested[rel] === sig) return null; // 이미 반영된 동일 파일
    const res = kind === "diffcache" ? ingestDiffCache(filePath) : ingestComponentMhtml(filePath);
    if (sig) registry.ingested[rel] = sig;
    return res;
}

function listSeedSources() {
    const out = [];
    const add = (p, kind = "mhtml") => {
        const real = kind === "mhtml" ? resolveSapPath(p) : (fs.existsSync(p) ? p : null);
        if (real) out.push({ p: real.endsWith(".gz") ? real.slice(0, -3) : real, kind });
    };
    // 구 SAP 부품 소요 파일 (단일 파일 시절, 26.06~): sap_cache/history_sources 에 보관
    add(path.join(WORKSPACE_DIR, "sap_cache", "history_sources", "sap_component.mhtml"));
    add(path.join(WORKSPACE_DIR, "sap_cache", "history_sources", "component.MHTML"));
    // 동기화 스냅샷
    const hist = path.join(WORKSPACE_DIR, "sap_history");
    if (fs.existsSync(hist)) {
        fs.readdirSync(hist).sort().forEach(d => {
            add(path.join(hist, d, "sap_component_1840.mhtml"));
            add(path.join(hist, d, "sap_component_1842.mhtml"));
        });
    }
    // 과거 변동분석 캐시 (삭제된 스냅샷의 부품 기록이 남아 있음)
    const cacheDir = path.join(WORKSPACE_DIR, ".sap_cache");
    if (fs.existsSync(cacheDir)) {
        fs.readdirSync(cacheDir)
            .filter(f => /^diff_.*\.cache\.json$/i.test(f))
            .sort()
            .forEach(f => add(path.join(cacheDir, f), "diffcache"));
    }
    return out;
}

const CURRENT_FILES = ["sap_component_1840.mhtml", "sap_component_1842.mhtml"];

// 대장이 없으면 남아 있는 과거 자료로 생성하고, 현재 부품 파일 변경분을 반영
function ensureRegistry() {
    const t0 = Date.now();
    let seeded = false;
    if (!loadRegistry()) {
        registry = emptyRegistry();
        seeded = true;
        for (const { p, kind } of listSeedSources()) {
            try { ingestFile(p, kind); } catch (e) { console.warn(`[ComponentHistory] seed skip ${p}: ${e.message}`); }
        }
    }
    let changed = 0;
    for (const f of CURRENT_FILES) {
        try {
            const res = ingestFile(path.join(WORKSPACE_DIR, f), "mhtml");
            if (res) changed += res.changed;
        } catch (e) {
            console.warn(`[ComponentHistory] ingest skip ${f}: ${e.message}`);
        }
    }
    if (seeded || changed > 0) saveRegistry();
    if (seeded) {
        console.log(`[ComponentHistory] registry created: ${Object.keys(registry.firstYm).length} components (${Date.now() - t0}ms)`);
    }
    return registry;
}

// 특정 파일(동기화/업로드 직후)을 대장에 반영
function ingestComponentFiles(filePaths) {
    if (!loadRegistry()) return ensureRegistry();
    let changed = 0;
    for (const p of filePaths) {
        try {
            const res = ingestFile(p, "mhtml");
            if (res) changed += res.changed;
        } catch (e) {
            console.warn(`[ComponentHistory] ingest skip ${p}: ${e.message}`);
        }
    }
    saveRegistry();
    return registry;
}

function getFirstYmMap() {
    return (loadRegistry() || ensureRegistry()).firstYm;
}

function getRegistryInfo() {
    const reg = loadRegistry();
    if (!reg) return null;
    const yms = Object.values(reg.firstYm);
    return {
        components: yms.length,
        earliestYm: yms.length ? Math.min(...yms) : null,
        updatedAt: reg.updatedAt,
        sources: Object.keys(reg.ingested).length
    };
}

module.exports = { ensureRegistry, ingestComponentFiles, getFirstYmMap, getRegistryInfo, toYm };
