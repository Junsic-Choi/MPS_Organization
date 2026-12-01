// =====================================================================================
// CV Note (ZPPM6860_1) 저장소 — S/O별 특별 시방·설변 메모
//
// - 저녁 SAP 동기화 때 남산 자체 라인 S/O의 CV Note를 읽어 온 결과(zppm6860_cvnote.vbs 출력)를 반영
// - 이전 내용과 달라진 S/O는 변경 이력(changes)에 줄 단위 추가/삭제와 함께 기록 → 대시보드 "변경 알림"
// - 읽기에 실패한 S/O는 이전 내용을 그대로 유지
// 저장: sap_cache/cv_notes.json
// =====================================================================================
const fs = require("fs");
const path = require("path");

const WORKSPACE_DIR = path.resolve(__dirname, "..");
const STORE_PATH = path.join(WORKSPACE_DIR, "sap_cache", "cv_notes.json");
const MAX_CHANGES = 2000;
const KEEP_CHANGE_DAYS = 365;

function loadStore() {
    try {
        if (fs.existsSync(STORE_PATH)) {
            const d = JSON.parse(fs.readFileSync(STORE_PATH, "utf8"));
            if (d && d.notes) return d;
        }
    } catch (e) {
        console.warn("[CvNotes] store read failed:", e.message);
    }
    return { version: 1, updatedAt: null, lastRunAt: null, notes: {}, changes: [] };
}

function saveStore(store) {
    fs.mkdirSync(path.dirname(STORE_PATH), { recursive: true });
    const tmp = STORE_PATH + ".tmp";
    fs.writeFileSync(tmp, JSON.stringify(store), "utf8");
    fs.renameSync(tmp, STORE_PATH);
}

function unescapeText(s) {
    let out = "";
    for (let i = 0; i < s.length; i++) {
        const c = s[i];
        if (c === "\\" && i + 1 < s.length) {
            const n = s[i + 1];
            if (n === "n") { out += "\n"; i++; continue; }
            if (n === "\\") { out += "\\"; i++; continue; }
        }
        out += c;
    }
    return out;
}

// 줄 끝 공백·빈 줄 끝을 정리한 비교용 텍스트
function normalizeText(t) {
    return String(t || "").split("\n").map(l => l.replace(/\s+$/, "")).join("\n").replace(/^\n+/, "").replace(/\n+$/, "");
}

function parseOutputFile(filePath) {
    const records = [];
    if (!filePath || !fs.existsSync(filePath)) return records;
    let text = fs.readFileSync(filePath, "utf8");
    if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
    for (const line of text.split(/\r?\n/)) {
        if (!line.trim()) continue;
        const parts = line.split("\t");
        if (parts.length < 6) continue;
        const [so, serial, changedOn, changedAt, status] = parts;
        // 형식 검증: 깨진 줄(중간이 잘리거나 섞인 줄)은 버림 → 잘못된 S/O·내용이 저장되지 않게
        if (!/^\d{9,10}$/.test(so.trim())) continue;
        if (!/^(OK|ERR_[A-Z_]+)$/.test(status.trim())) continue;
        if (changedOn.trim() && !/^\d{4}\.\d{2}\.\d{2}$/.test(changedOn.trim())) continue;
        records.push({
            so: so.trim(), serial: serial.trim(), changedOn: changedOn.trim(), changedAt: changedAt.trim(),
            status: status.trim(), text: normalizeText(unescapeText(parts.slice(5).join("\t")))
        });
    }
    return records;
}

// CV Note를 "항목" 단위로 나눔: 쉼표·줄바꿈 기준, 괄호 안의 쉼표/줄바꿈은 같은 항목으로 이어 붙임
//  예) "[Hyd line for Fixture 4AB_70bar(with\nSOL VALVE Assay & HYD. UNIT)]" → 1개 항목
// 짝이 맞는 괄호 위치 표시 (짝이 없는 괄호는 일반 글자로 취급 → 뒤 내용이 통째로 묶이지 않게)
function bracketBalance(s) {
    const pairs = { ")": "(", "]": "[", "}": "{" };
    const stack = [];
    let unmatchedClose = 0;
    for (const ch of s) {
        if ("([{".includes(ch)) stack.push(ch);
        else if (pairs[ch]) {
            if (stack.length && stack[stack.length - 1] === pairs[ch]) stack.pop();
            else unmatchedClose++;
        }
    }
    return { open: stack.length, close: unmatchedClose };
}

function splitLineByComma(line) {
    // 짝이 맞는 괄호 안의 쉼표는 나누지 않음
    const inside = new Array(line.length).fill(false);
    const stack = [];
    const pairs = { ")": "(", "]": "[", "}": "{" };
    for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if ("([{".includes(ch)) stack.push([ch, i]);
        else if (pairs[ch] && stack.length && stack[stack.length - 1][0] === pairs[ch]) {
            const [, start] = stack.pop();
            for (let k = start + 1; k < i; k++) inside[k] = true;
        }
    }
    const out = [];
    let buf = "";
    for (let i = 0; i < line.length; i++) {
        if (line[i] === "," && !inside[i]) { if (buf.trim()) out.push(buf.trim()); buf = ""; continue; }
        buf += line[i];
    }
    if (buf.trim()) out.push(buf.trim());
    return out;
}

function splitItems(text) {
    const lines = normalizeText(text).split("\n").map(l => l.trim()).filter(Boolean);
    const merged = [];
    for (let i = 0; i < lines.length; i++) {
        let cur = lines[i];
        // 줄 끝에서 열린 괄호가 바로 다음 1~2줄에서 닫히면 한 항목으로 이어 붙임
        for (let k = 0; k < 2 && i + 1 < lines.length; k++) {
            if (bracketBalance(cur).open > 0 && bracketBalance(lines[i + 1]).close > 0) cur += " " + lines[++i];
            else break;
        }
        merged.push(cur);
    }
    return merged.flatMap(splitLineByComma);
}

// 비교용 키: 앞머리 "SQ:", 끝의 쉼표·마침표·슬래시, 공백 차이, 대소문자는 무시
function itemKey(item) {
    return String(item).toUpperCase()
        .replace(/^\s*SQ\s*:\s*/, "")
        .replace(/[\s,;.\/]+$/, "")
        .replace(/\s+/g, " ")
        .trim();
}

// 실제로 내용이 바뀐 항목만 (서식·줄바꿈·"SQ:" 앞머리만 바뀐 것은 제외)
function lineDiff(before, after) {
    const a = splitItems(before).filter(i => itemKey(i));
    const b = splitItems(after).filter(i => itemKey(i));
    const keysA = new Set(a.map(itemKey)), keysB = new Set(b.map(itemKey));
    const uniq = (list) => { const seen = new Set(); return list.filter(i => { const k = itemKey(i); if (seen.has(k)) return false; seen.add(k); return true; }); };
    return {
        added: uniq(b.filter(i => !keysA.has(itemKey(i)))),
        removed: uniq(a.filter(i => !keysB.has(itemKey(i))))
    };
}

// 동기화 결과 반영. 반환: { read, changed, added, failed }
function ingestCvNoteFiles(files, allowedSos = null) {
    // allowedSos: 이번에 요청한 S/O 목록. 목록에 없는 S/O(깨진 줄 등)는 저장하지 않음
    const allowed = allowedSos ? new Set(allowedSos.map(String)) : null;
    const store = loadStore();
    const now = new Date().toISOString();
    let read = 0, changed = 0, added = 0, failed = 0, corrected = 0;
    for (const f of files || []) {
        for (const r of parseOutputFile(f)) {
            if (!r.so || (allowed && !allowed.has(r.so))) continue;
            const prev = store.notes[r.so];
            if (r.status !== "OK") {
                failed++;
                if (prev) prev.lastError = `${r.status} (${now.slice(0, 10)})`;
                continue;
            }
            read++;
            if (!prev) {
                added++;
            } else if (normalizeText(prev.text) !== r.text && (() => { const d = lineDiff(prev.text, r.text); return d.added.length || d.removed.length; })()) {
                // 서식(줄바꿈·SQ: 앞머리·쉼표)만 바뀐 경우는 변경으로 치지 않음
                const d = lineDiff(prev.text, r.text);
                const sameSapStamp = prev.changedOn && prev.changedOn === r.changedOn && (prev.changedAt || "") === (r.changedAt || "");
                if (sameSapStamp && d.removed.length === 0) {
                    // SAP 변경일·시각이 그대로인데 줄만 늘어남 = 예전 수집 때 줄을 놓쳤던 것(읽기 보정). 변경 알림 없이 내용만 갱신
                    corrected++;
                } else {
                store.changes.unshift({
                    so: r.so, serial: r.serial || prev.serial || "", detectedAt: now,
                    sapChangedOn: r.changedOn, sapChangedAt: r.changedAt,
                    added: d.added, removed: d.removed, before: prev.text, after: r.text
                });
                changed++;
                }
            }
            store.notes[r.so] = {
                serial: r.serial || (prev && prev.serial) || "", text: r.text,
                changedOn: r.changedOn, changedAt: r.changedAt, fetchedAt: now,
                firstSeenAt: prev ? prev.firstSeenAt || prev.fetchedAt : now
            };
        }
    }
    const cutoff = Date.now() - KEEP_CHANGE_DAYS * 86400000;
    store.changes = store.changes.filter(c => new Date(c.detectedAt).getTime() >= cutoff).slice(0, MAX_CHANGES);
    store.lastRunAt = now;
    if (read > 0) store.updatedAt = now;
    saveStore(store);
    console.log(`[CvNotes] 반영: 읽음 ${read} · 새 S/O ${added} · 내용 변경 ${changed} · 읽기 보정 ${corrected} · 실패 ${failed} · 보관 ${Object.keys(store.notes).length}`);
    return { read, changed, added, failed, corrected };
}

function getCvNotes() {
    const s = loadStore();
    // 저장된 변경 이력도 현재 비교 방식으로 다시 계산 (서식만 바뀐 건 제외)
    const changes = s.changes.map(c => {
        if (c.before === undefined || c.after === undefined) return c;
        const d = lineDiff(c.before, c.after);
        return { ...c, added: d.added, removed: d.removed };
    }).filter(c => (c.added || []).length || (c.removed || []).length);
    return { updatedAt: s.updatedAt, lastRunAt: s.lastRunAt, notes: s.notes, changes: changes.slice(0, 500) };
}

module.exports = { ingestCvNoteFiles, getCvNotes, parseOutputFile, lineDiff, normalizeText, splitItems };
