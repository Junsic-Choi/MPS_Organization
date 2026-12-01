// =====================================================================================
// P03/P04 품번별 담당자(Inv.Manager) 대장 + 미등록 품번의 담당자 추천
//
// - 대장: SAP 부품 소요 파일(현재 + sap_history 스냅샷 + 과거 원본)에서 담당자가 등록된 P03/P04 품번을 모음
//         동기화할 때마다 현재 파일 내용을 더해 누적 (sap_cache/part_manager_registry.json)
// - 추천 순서
//   1) 이전 차수: 품번 끝 영문자(차수)만 다른 품번의 담당자 (예: 160101-00270C → 160101-00270B)
//   2) 추정: 같은 기종·같은 품목(품명 앞부분) → 같은 기종군·같은 품목 → 같은 기종 같은 MRP → 같은 품목 순으로
//            담당자별 점수를 더해 가장 많은 담당자 (근거와 확신도 함께 표시)
// =====================================================================================
const fs = require("fs");
const path = require("path");
const { readSapText } = require("./sap_files");

const WORKSPACE_DIR = path.resolve(__dirname, "..");
const REGISTRY_PATH = path.join(WORKSPACE_DIR, "sap_cache", "part_manager_registry.json");
const CURRENT_FILES = ["sap_component_1840.mhtml", "sap_component_1842.mhtml"];

function listSourceFiles() {
    const files = CURRENT_FILES.map(f => path.join(WORKSPACE_DIR, f));
    const hist = path.join(WORKSPACE_DIR, "sap_history");
    try {
        for (const d of fs.readdirSync(hist)) {
            for (const f of CURRENT_FILES) files.push(path.join(hist, d, f));
        }
    } catch (e) {}
    const src = path.join(WORKSPACE_DIR, "sap_cache", "history_sources");
    try {
        for (const f of fs.readdirSync(src)) if (/\.mhtml$/i.test(f)) files.push(path.join(src, f));
    } catch (e) {}
    return files;
}

// 부품 소요 파일 1개에서 P03/P04 행 요약 (담당자 있는 행/없는 행 모두)
function parseComponentFile(filePath, onRow) {
    const content = readSapText(filePath);
    if (!content) return 0;
    const rowRe = /<tr[^>]*>([\s\S]*?)<\/tr>/gi;
    const cellRe = /<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi;
    let m, idx = null, n = 0;
    while ((m = rowRe.exec(content)) !== null) {
        const cells = [];
        let c;
        cellRe.lastIndex = 0;
        while ((c = cellRe.exec(m[1])) !== null) cells.push(c[1].replace(/<[^>]+>/g, "").trim());
        if (!idx) {
            const up = cells.map(x => x.toUpperCase());
            if (!up.includes("COMPONENT")) continue;
            const inv = up.map((h, i) => (h === "INV.MANAGER" ? i : -1)).filter(i => i >= 0);
            idx = {
                comp: up.indexOf("COMPONENT"),
                desc: up.findIndex(h => h.startsWith("COMP.DESC")),
                mrp: up.indexOf("MRP CONTROLLER"),
                plant: up.indexOf("PLANT"),
                mat: up.indexOf("MATERIAL NUMBER"),
                invName: inv[0] !== undefined ? inv[0] : -1,
                invCode: inv[1] !== undefined ? inv[1] : -1
            };
            if (idx.comp === -1 || idx.mrp === -1) return 0;
            continue;
        }
        const mrp = (cells[idx.mrp] || "").toUpperCase();
        if (mrp !== "P03" && mrp !== "P04") continue;
        const comp = (cells[idx.comp] || "").trim();
        if (!comp) continue;
        onRow({
            comp, mrp,
            desc: idx.desc !== -1 ? cells[idx.desc] || "" : "",
            plant: idx.plant !== -1 ? cells[idx.plant] || "" : "",
            model: idx.mat !== -1 ? (cells[idx.mat] || "").split("-")[0].trim() : "",
            invName: idx.invName !== -1 ? (cells[idx.invName] || "").trim() : "",
            invCode: idx.invCode !== -1 ? (cells[idx.invCode] || "").trim() : ""
        });
        n++;
    }
    return n;
}

function loadRegistry() {
    try {
        if (fs.existsSync(REGISTRY_PATH)) {
            const d = JSON.parse(fs.readFileSync(REGISTRY_PATH, "utf8"));
            if (d && d.parts) return d;
        }
    } catch (e) {
        console.warn("[PartManagers] registry read failed:", e.message);
    }
    return { version: 2, updatedAt: null, scannedFiles: {}, parts: {}, codeNames: {} };
}

function saveRegistry(reg) {
    reg.updatedAt = new Date().toISOString();
    fs.mkdirSync(path.dirname(REGISTRY_PATH), { recursive: true });
    const tmp = REGISTRY_PATH + ".tmp";
    fs.writeFileSync(tmp, JSON.stringify(reg), "utf8");
    fs.renameSync(tmp, REGISTRY_PATH);
}

function fileSig(p) {
    for (const cand of [p, p + ".gz"]) {
        try { const st = fs.statSync(cand); return `${st.size}:${Math.round(st.mtimeMs)}`; } catch (e) {}
    }
    return null;
}

// 아직 읽지 않은(또는 바뀐) 원본 파일만 읽어 대장에 더함. 반환: 새로 읽은 파일 수
function updateRegistry() {
    // 담당자 코드는 플랜트마다 다름(예: 1840 EH=김균태, 1842 EH=박시찬) → 플랜트|품번 단위로 보관
    const reg = loadRegistry();
    if (reg.version !== 2) { reg.version = 2; reg.parts = {}; reg.scannedFiles = {}; reg.codeNames = {}; }
    let scanned = 0;
    for (const f of listSourceFiles()) {
        const sig = fileSig(f);
        if (!sig || reg.scannedFiles[f] === sig) continue;
        const isCurrent = CURRENT_FILES.some(c => f === path.join(WORKSPACE_DIR, c));
        parseComponentFile(f, r => {
            if (!r.invCode || !r.plant) return;
            // 코드별 현재 담당자 이름은 최신(현재) 파일 기준, 플랜트별
            if (r.invName && (isCurrent || !((reg.codeNames[r.plant] || {})[r.invCode]))) {
                (reg.codeNames[r.plant] = reg.codeNames[r.plant] || {})[r.invCode] = r.invName;
            }
            const key = `${r.plant}|${r.comp}`;
            const p = reg.parts[key] || (reg.parts[key] = { comp: r.comp, plant: r.plant, code: "", name: "", desc: "", mrp: r.mrp, models: [] });
            p.code = r.invCode;
            if (r.invName) p.name = r.invName;
            if (r.desc) p.desc = r.desc;
            p.mrp = r.mrp;
            if (r.model && !p.models.includes(r.model) && p.models.length < 30) p.models.push(r.model);
        });
        reg.scannedFiles[f] = sig;
        scanned++;
    }
    if (scanned > 0) {
        saveRegistry(reg);
        console.log(`[PartManagers] 담당자 대장 갱신: 파일 ${scanned}개 · 등록 ${Object.keys(reg.parts).length}건(플랜트별)`);
    }
    return scanned;
}

// ---------- 추천 ----------
const splitRev = (comp) => {
    const m = String(comp).match(/^(.*\d)([A-Z]{1,2})$/);
    return m ? { base: m[1], rev: m[2] } : { base: String(comp), rev: "" };
};
const descHead = (d) => String(d || "").split(/[;,]/)[0].trim().toUpperCase();
const family = (model) => (String(model || "").toUpperCase().match(/^[A-Z]+/) || [""])[0];

let indexCache = null;
function getIndex() {
    const st = (() => { try { return fs.statSync(REGISTRY_PATH).mtimeMs; } catch (e) { return 0; } })();
    if (indexCache && indexCache.mtime === st) return indexCache;
    const reg = loadRegistry();
    const byBase = new Map();
    const list = [];
    for (const p of Object.values(reg.parts)) {
        const { base, rev } = splitRev(p.comp);
        if (!byBase.has(base)) byBase.set(base, []);
        byBase.get(base).push({ ...p, rev });
        list.push({ ...p, head: descHead(p.desc), fams: [...new Set((p.models || []).map(family))] });
    }
    indexCache = { mtime: st, byBase, list, names: reg.codeNames || {} };
    return indexCache;
}

const nameOf = (ix, plant, code, fallback = "") => ((ix.names[plant] || {})[code]) || fallback;

function suggestForPlant(ix, part, plant) {
    const { base, rev } = splitRev(part.comp);
    // 1) 이전 차수: 같은 플랜트의 같은 기본 번호(차수만 다름). 앞 차수 중 가장 가까운 것 → 없으면 다른 차수
    const sibs = (ix.byBase.get(base) || []).filter(s => s.comp !== part.comp && s.code && s.plant === plant);
    if (sibs.length) {
        const before = sibs.filter(s => s.rev < rev).sort((a, b) => (a.rev < b.rev ? 1 : -1));
        const pick = before[0] || sibs.sort((a, b) => (a.rev > b.rev ? 1 : -1))[0];
        return {
            plant, code: pick.code, name: nameOf(ix, plant, pick.code, pick.name),
            method: "이전 차수", basis: `${pick.comp}${before[0] ? "" : " (다른 차수)"} 담당자`, confidence: "높음"
        };
    }
    // 2) 추정: 같은 플랜트에서 기종·품목이 비슷한 등록 품번의 담당자 점수 합산
    const head = descHead(part.desc);
    const models = new Set((part.models || []).map(m => String(m).toUpperCase()));
    const fams = new Set([...models].map(family).filter(Boolean));
    const score = {};
    const why = {};
    const add = (code, w, reason) => {
        score[code] = (score[code] || 0) + w;
        (why[code] = why[code] || {})[reason] = (why[code][reason] || 0) + 1;
    };
    for (const p of ix.list) {
        if (!p.code || p.plant !== plant) continue;
        const sameModel = (p.models || []).some(m => models.has(String(m).toUpperCase()));
        const sameFam = p.fams.some(f => fams.has(f));
        const sameHead = head && p.head === head;
        if (sameModel && sameHead) add(p.code, 6, "같은 기종·같은 품목");
        else if (sameFam && sameHead) add(p.code, 4, "같은 기종군·같은 품목");
        else if (sameModel && p.mrp === part.mrp) add(p.code, 2, "같은 기종·같은 MRP");
        else if (sameHead && p.mrp === part.mrp) add(p.code, 1, "같은 품목·같은 MRP");
        else if (sameHead) add(p.code, 0.5, "같은 품목");
    }
    const ranked = Object.entries(score).sort((a, b) => b[1] - a[1]);
    if (!ranked.length) return { plant, code: "", name: "", method: "추정 불가", basis: `${plant}에 비슷한 등록 품번 없음`, confidence: "" };
    const [code, top] = ranked[0];
    const total = ranked.reduce((s, x) => s + x[1], 0);
    const share = top / total;
    const reasons = Object.entries(why[code]).sort((a, b) => b[1] - a[1]).slice(0, 2).map(([r, n]) => `${r} ${n}건`).join(", ");
    return {
        plant, code, name: nameOf(ix, plant, code),
        method: "추정", basis: reasons + (ranked[1] ? ` (다음 후보 ${ranked[1][0]})` : ""),
        confidence: share >= 0.75 ? "높음" : share >= 0.5 ? "보통" : "낮음"
    };
}

// 품번이 쓰이는 플랜트마다 추천. 대표값은 이전 차수 > 확신도 높은 순
function suggestManager(part) {
    const ix = getIndex();
    const plants = (part.plants && part.plants.length) ? part.plants : ["1840"];
    const all = plants.map(pl => suggestForPlant(ix, part, pl));
    const rank = s => (s.method === "이전 차수" ? 4 : s.confidence === "높음" ? 3 : s.confidence === "보통" ? 2 : s.code ? 1 : 0);
    const best = all.slice().sort((a, b) => rank(b) - rank(a))[0];
    return { ...best, byPlant: all.length > 1 ? all : undefined };
}

module.exports = { updateRegistry, suggestManager, splitRev };
