// SAP 내보내기 파일 읽기 도우미: 원본(.mhtml)과 gzip 압축본(.mhtml.gz)을 똑같이 다룸
// - 현재(라이브) 파일은 원본 그대로 두고, sap_history 스냅샷은 압축 보관(디스크 절감)
const fs = require("fs");
const path = require("path");
const zlib = require("zlib");

// 원본 또는 .gz 중 존재하는 실제 경로 (없으면 null)
function resolveSapPath(filePath) {
    if (!filePath) return null;
    if (fs.existsSync(filePath)) return filePath;
    if (fs.existsSync(filePath + ".gz")) return filePath + ".gz";
    return null;
}

function readSapText(filePath) {
    const real = resolveSapPath(filePath);
    if (!real) return null;
    const buf = fs.readFileSync(real);
    return real.endsWith(".gz") ? zlib.gunzipSync(buf).toString("utf8") : buf.toString("utf8");
}

function sapFileMtime(filePath) {
    const real = resolveSapPath(filePath);
    if (!real) return 0;
    try { return fs.statSync(real).mtimeMs; } catch (e) { return 0; }
}

// 원본을 gzip으로 압축 저장 (검증 후 원본 삭제). 이미 압축돼 있으면 건너뜀
function gzipFileInPlace(filePath) {
    if (!fs.existsSync(filePath) || filePath.endsWith(".gz")) return false;
    const raw = fs.readFileSync(filePath);
    const gz = zlib.gzipSync(raw, { level: 6 });
    const check = zlib.gunzipSync(gz);
    if (check.length !== raw.length) throw new Error(`gzip 검증 실패: ${filePath}`);
    const st = fs.statSync(filePath);
    fs.writeFileSync(filePath + ".gz", gz);
    fs.utimesSync(filePath + ".gz", st.atime, st.mtime); // 원본 수정 시각 유지 (캐시 서명 안정)
    fs.unlinkSync(filePath);
    return { before: raw.length, after: gz.length };
}

// 스냅샷 보관: 원본을 읽어 스냅샷 폴더에 .gz 로 저장
function writeGzipCopy(srcPath, destPathNoGz) {
    const raw = fs.readFileSync(srcPath);
    fs.writeFileSync(destPathNoGz + ".gz", zlib.gzipSync(raw, { level: 6 }));
    const st = fs.statSync(srcPath);
    fs.utimesSync(destPathNoGz + ".gz", st.atime, st.mtime);
    return raw.length;
}

// =====================================================================================
// SAP 내보내기 파일 슬림화 (동기화 직후 적용)
// SAP가 Excel용으로 넘긴 MHTML은 셀마다 서식(class/style/x:str)이 붙어 행당 약 3.7KB나 된다.
// - 서식 속성을 모두 지우고 <tr><td>값</td>…</tr> 형태로 다시 씀 (셀 값은 원문 그대로)
// - 부품 소요(ZPPR6470)는 대시보드·메일·초도품 리스트·이력 대장이 읽는 열만 남김
//   (열 이름에 아래 단어가 하나라도 들어가면 유지 → 열 찾기 규칙(첫 번째 일치/정확히 일치)이 원본과 같은 열을 가리킴.
//    'Warehouse Controller' 2개처럼 이웃 열을 함께 쓰는 경우도 둘 다 유지되어 순서가 그대로)
// - 생산계획(ZPPM6680)은 지번 현황판 등 다른 화면도 읽으므로 열은 모두 유지하고 서식만 제거
// - 이미 슬림한 파일에 다시 적용해도 결과가 같음(멱등). 형식이 예상과 다르면 원본을 그대로 둠
// =====================================================================================
const COMPONENT_KEEP_TOKENS = [
    "COMPONENT", "COMP.DESC", "PROD", "MATERIAL", "ORDER", "SERIAL", "S/O", "SALES", "TYPE", "STOCK",
    "PLANT", "MONTH", "REQUIREMENT", "BASE UNIT", "DELETE", "WAREHOUSE", "SORT", "MRP", "PROCUREMENT",
    "VERSION", "INV", "MANAGER", "DESCRIPTION", "ITEM NO", "RESERVATION", "PARENT", "QTY", "QUANTITY", "DATE",
    "SOLD-TO", "SHIP-TO"   // 호기별 판매처/출하처 표시용
];
const COMPONENT_KEEP_EXACT = new Set(["NO", "PR", "PO", "OP.", "VER", "VER."]);

function htmlCellText(inner) {
    return inner.replace(/<[^>]+>/g, "").trim();
}

function slimSapExportText(content, kind) {
    const firstTr = content.search(/<tr[\s>]/i);
    const tableEnd = content.lastIndexOf("</table>");
    if (firstTr === -1 || tableEnd === -1 || tableEnd < firstTr) return null;
    const prefix = content.slice(0, firstTr).replace(/<col\b[^>]*>/gi, "");
    const suffix = content.slice(tableEnd);
    const body = content.slice(firstTr, tableEnd);

    const trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
    const tdRe = /<td\b[^>]*>([\s\S]*?)<\/td>|<td\b[^>]*\/>/gi;
    const rows = [];
    let m;
    while ((m = trRe.exec(body)) !== null) {
        const cells = [];
        let c;
        tdRe.lastIndex = 0;
        while ((c = tdRe.exec(m[1])) !== null) cells.push(c[1] !== undefined ? c[1] : "");
        rows.push(cells);
    }
    if (rows.length < 1) return null;
    const header = rows[0].map(h => htmlCellText(h).toUpperCase());
    const width = header.length;
    if (width === 0) return null;
    // 모든 행의 칸 수가 머리글과 같아야 안전하게 열을 고를 수 있음 (병합 셀 등 예외 형식이면 중단)
    if (rows.some(r => r.length !== width)) return null;

    let keepIdx;
    if (kind === "component") {
        if (!header.includes("COMPONENT")) return null;
        keepIdx = header
            .map((h, i) => (COMPONENT_KEEP_EXACT.has(h) || COMPONENT_KEEP_TOKENS.some(t => h.includes(t))) ? i : -1)
            .filter(i => i !== -1);
    } else {
        keepIdx = header.map((_, i) => i);
    }
    const out = new Array(rows.length);
    for (let r = 0; r < rows.length; r++) {
        const cells = rows[r];
        let s = "<tr>";
        for (const i of keepIdx) s += "<td>" + cells[i].trim() + "</td>";
        out[r] = s + "</tr>";
    }
    return { text: prefix + out.join("\r\n") + "\r\n" + suffix, rows: rows.length - 1, cols: keepIdx.length, colsBefore: width };
}

// 파일을 제자리에서 슬림화 (수정 시각 유지 옵션). 실패하거나 형식이 다르면 원본 유지 후 null
function slimSapExportFile(filePath, kind, { keepMtime = false } = {}) {
    try {
        const raw = fs.readFileSync(filePath, "utf8");
        const r = slimSapExportText(raw, kind);
        if (!r) return null;
        const st = fs.statSync(filePath);
        const tmp = filePath + ".slim_tmp";
        fs.writeFileSync(tmp, r.text, "utf8");
        fs.renameSync(tmp, filePath);
        if (keepMtime) fs.utimesSync(filePath, st.atimeMs / 1000, st.mtimeMs / 1000);
        return { before: Buffer.byteLength(raw, "utf8"), after: Buffer.byteLength(r.text, "utf8"), rows: r.rows, cols: r.cols, colsBefore: r.colsBefore };
    } catch (e) {
        console.warn(`[SapFiles] 슬림화 건너뜀 (${path.basename(filePath)}): ${e.message}`);
        return null;
    }
}

module.exports = { resolveSapPath, readSapText, sapFileMtime, gzipFileInPlace, writeGzipCopy, slimSapExportText, slimSapExportFile };
