// =====================================================================================
// P03/P04 초도품(담당자 미등록) 누적 리스트 — 자재마스터 일괄 변경용
//
// 대상: MRP Controller P03(유니트) / P04(가공품) 부품 중 SAP Inv.Manager(담당자)가 비어 있는 품번
// - SAP 동기화가 끝날 때마다 현재 부품 소요 파일을 훑어 새 품번을 추가 (기존 기록은 유지)
// - 이후 동기화에서 SAP에 담당자가 등록된 것이 보이면 '담당자 등록 확인'으로 자동 표시
// - 화면에서 자재마스터 변경을 끝낸 품번은 '완료'로 표시 (미완료만 복사/엑셀)
// 저장: sap_cache/new_part_list.json (지우면 누적 기록이 사라짐)
// =====================================================================================
const fs = require("fs");
const path = require("path");
const { readSapText } = require("./sap_files");
const partManagers = require("./part_managers");

const WORKSPACE_DIR = path.resolve(__dirname, "..");
const LIST_PATH = path.join(WORKSPACE_DIR, "sap_cache", "new_part_list.json");
const CURRENT_FILES = ["sap_component_1840.mhtml", "sap_component_1842.mhtml"];

function loadList() {
    try {
        if (fs.existsSync(LIST_PATH)) {
            const data = JSON.parse(fs.readFileSync(LIST_PATH, "utf8"));
            if (data && data.parts) return data;
        }
    } catch (e) {
        console.warn("[NewParts] list read failed:", e.message);
    }
    return { version: 1, createdAt: new Date().toISOString(), updatedAt: null, scannedSig: {}, parts: {} };
}

function saveList(list) {
    list.updatedAt = new Date().toISOString();
    fs.mkdirSync(path.dirname(LIST_PATH), { recursive: true });
    const tmp = LIST_PATH + ".tmp";
    fs.writeFileSync(tmp, JSON.stringify(list, null, 1), "utf8");
    fs.renameSync(tmp, LIST_PATH);
}

function fileSig(p) {
    for (const cand of [p, p + ".gz"]) {
        try { const st = fs.statSync(cand); return `${st.size}:${Math.round(st.mtimeMs)}`; } catch (e) {}
    }
    return null;
}

// 현재 부품 소요 파일에서 P03/P04 행을 품번별로 요약
function scanCurrentFiles() {
    const byComp = new Map();
    for (const f of CURRENT_FILES) {
        const content = readSapText(path.join(WORKSPACE_DIR, f));
        if (!content) continue;
        const rowRe = /<tr[^>]*>([\s\S]*?)<\/tr>/gi;
        const cellRe = /<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi;
        let m, header = null, idx = null;
        while ((m = rowRe.exec(content)) !== null) {
            const cells = [];
            let c;
            cellRe.lastIndex = 0;
            while ((c = cellRe.exec(m[1])) !== null) cells.push(c[1].replace(/<[^>]+>/g, "").trim());
            if (!header) {
                const up = cells.map(x => x.toUpperCase());
                if (!up.includes("COMPONENT")) continue;
                header = up;
                const inv = up.map((h, i) => (h === "INV.MANAGER" ? i : -1)).filter(i => i >= 0);
                idx = {
                    comp: up.indexOf("COMPONENT"),
                    desc: up.findIndex(h => h.startsWith("COMP.DESC")),
                    mrp: up.indexOf("MRP CONTROLLER"),
                    plant: up.indexOf("PLANT"),
                    serial: up.indexOf("SERIAL NO"),
                    order: up.indexOf("ORDER"),
                    so: up.indexOf("S/O ORDER"),
                    mat: up.indexOf("MATERIAL NUMBER"),
                    matDesc: up.indexOf("MATERIAL DESCRIPTION"),
                    month: up.findIndex(h => h.includes("PROD.MON")),
                    del: up.indexOf("DELETED ITEM"),
                    invName: inv[0] !== undefined ? inv[0] : -1,
                    invCode: inv[1] !== undefined ? inv[1] : -1
                };
                continue;
            }
            const mrp = (cells[idx.mrp] || "").toUpperCase();
            if (mrp !== "P03" && mrp !== "P04") continue;
            if (idx.del !== -1 && (cells[idx.del] || "").toUpperCase() === "X") continue;
            const comp = (cells[idx.comp] || "").trim();
            if (!comp) continue;
            const invName = idx.invName !== -1 ? (cells[idx.invName] || "").trim() : "";
            const invCode = idx.invCode !== -1 ? (cells[idx.invCode] || "").trim() : "";
            if (!byComp.has(comp)) {
                byComp.set(comp, {
                    comp, desc: cells[idx.desc] || "", mrp, plants: new Set(), machines: new Set(),
                    models: new Set(), firstYm: 0, registered: false, invManager: ""
                });
            }
            const e = byComp.get(comp);
            if (invName || invCode) {
                e.registered = true;
                e.invManager = invName && invCode ? `${invName} (${invCode})` : (invName || invCode);
            }
            if (cells[idx.plant]) e.plants.add(cells[idx.plant]);
            const machine = cells[idx.serial] || cells[idx.order] || cells[idx.so];
            if (machine) e.machines.add(machine);
            const model = (cells[idx.mat] || "").split("-")[0];
            if (model && e.models.size < 6) e.models.add(model);
            const ym = Number(String(cells[idx.month] || "").replace(/\D/g, "").slice(0, 6)) || 0;
            if (ym && (!e.firstYm || ym < e.firstYm)) e.firstYm = ym;
        }
    }
    return byComp;
}

// 동기화 후 호출: 담당자 미등록 P03/P04 품번 누적 + 기존 품번의 SAP 담당자 등록 여부 갱신
function updateNewPartList({ force = false } = {}) {
    // 담당자 대장(추천 근거)도 함께 갱신
    try { partManagers.updateRegistry(); } catch (e) { console.warn("[PartManagers] update failed:", e.message); }
    const list = loadList();
    const sigs = Object.fromEntries(CURRENT_FILES.map(f => [f, fileSig(path.join(WORKSPACE_DIR, f))]));
    if (!force && JSON.stringify(sigs) === JSON.stringify(list.scannedSig || {})) {
        return { changed: false, total: Object.keys(list.parts).length };
    }
    const now = new Date().toISOString();
    const scanned = scanCurrentFiles();
    let added = 0, registeredNow = 0;
    for (const e of scanned.values()) {
        const prev = list.parts[e.comp];
        if (!e.registered) {
            if (!prev) {
                list.parts[e.comp] = {
                    comp: e.comp, desc: e.desc, mrp: e.mrp,
                    plants: [...e.plants].sort(), firstProdYm: e.firstYm || null,
                    machineCount: e.machines.size, models: [...e.models],
                    firstSeenAt: now, lastSeenAt: now,
                    status: "pending", doneAt: null,
                    sapRegisteredAt: null, sapInvManager: ""
                };
                added++;
            } else {
                Object.assign(prev, {
                    desc: e.desc || prev.desc, mrp: e.mrp,
                    plants: [...new Set([...(prev.plants || []), ...e.plants])].sort(),
                    machineCount: e.machines.size, models: [...new Set([...(prev.models || []), ...e.models])].slice(0, 8),
                    firstProdYm: prev.firstProdYm && e.firstYm ? Math.min(prev.firstProdYm, e.firstYm) : (prev.firstProdYm || e.firstYm || null),
                    lastSeenAt: now, sapRegisteredAt: null, sapInvManager: ""
                });
            }
        } else if (prev && !prev.sapRegisteredAt) {
            // 리스트에 있던 품번이 SAP에서 담당자 등록됨
            prev.sapRegisteredAt = now;
            prev.sapInvManager = e.invManager;
            prev.lastSeenAt = now;
            registeredNow++;
        }
    }
    list.scannedSig = sigs;
    saveList(list);
    console.log(`[NewParts] P03/P04 담당자 미등록 리스트 갱신: 신규 ${added} · SAP 등록 확인 ${registeredNow} · 누적 ${Object.keys(list.parts).length}`);
    return { changed: true, added, registeredNow, total: Object.keys(list.parts).length };
}

function getNewPartList() {
    const list = loadList();
    const parts = Object.values(list.parts).map(p => {
        let suggestion = null;
        try { suggestion = partManagers.suggestManager(p); } catch (e) {}
        return { ...p, suggestion };
    }).sort((a, b) =>
        (a.status === "done") - (b.status === "done") ||
        String(b.firstSeenAt).localeCompare(String(a.firstSeenAt)) ||
        a.comp.localeCompare(b.comp));
    return { updatedAt: list.updatedAt, parts };
}

function setPartStatus(components, status) {
    const list = loadList();
    const now = new Date().toISOString();
    let n = 0;
    for (const comp of components || []) {
        const p = list.parts[comp];
        if (!p) continue;
        p.status = status === "done" ? "done" : "pending";
        p.doneAt = p.status === "done" ? now : null;
        n++;
    }
    saveList(list);
    return n;
}

module.exports = { updateNewPartList, getNewPartList, setPartStatus };
