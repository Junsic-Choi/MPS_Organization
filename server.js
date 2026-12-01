const express = require('express');
const path = require('path');
const cors = require('cors');
const { exec, execSync, spawn } = require('child_process');
const fs = require('fs');
const os = require('os');
const zlib = require('zlib');
const crypto = require('crypto');
const multer = require('multer');
const XLSX = require('xlsx');
const { processMpsFile } = require('./extractor');


const upload = multer({ 
    storage: multer.memoryStorage(),
    limits: { fileSize: 50 * 1024 * 1024 } // 50MB 제한
});

const app = express();
console.log('--- Server Initializing ---');
const PORT = 8890;

app.use(cors());
app.use(express.json({ limit: '60mb' })); // 변동 내역 엑셀 다운로드 시 수만 건 목록 전송

// [보안] 정적 파일은 화면에 필요한 파일만 공개 (SAP 원본, MPS 엑셀, preferences.json, 서버 소스 등 차단)
const PUBLIC_STATIC = /^\/(dashboard\.(html|js|css)|match_key\.js|docs\/[^/]+\.(html|css|png|jpg|svg))$/i;
app.use((req, res, next) => {
    if (req.path === '/' || req.path.startsWith('/api/')) return next();
    let p = req.path;
    try { p = decodeURIComponent(req.path); } catch (e) {}
    if (PUBLIC_STATIC.test(p) && !p.includes('..')) return next();
    return res.status(404).send('Not found');
});
app.use(express.static(__dirname, { index: false, dotfiles: 'deny' }));

// ==========================================
// [보안 및 사내망 공유 관리자 권한 인증 시스템]
// ==========================================
// 서버 시작 시 무작위 관리자 세션 토큰 생성
const ADMIN_SECRET = crypto.randomBytes(16).toString('hex');
const PREF_FILE = path.join(process.pkg ? path.dirname(process.execPath) : __dirname, 'preferences.json');

// 관리자 PIN은 preferences.json(외부 비공개)의 adminPin 에만 보관.
// 처음 실행 시 기존 PIN을 이어받아 저장하며, 대시보드 '관리자 PIN 변경'으로 바꿀 수 있음
function getConfiguredAdminPin() {
    try {
        const pref = fs.existsSync(PREF_FILE) ? JSON.parse(fs.readFileSync(PREF_FILE, 'utf8')) : {};
        if (pref && pref.adminPin) return String(pref.adminPin);
        const migrated = { ...(pref || {}), adminPin: 'dnpc1234' }; // 기존 PIN 1회 이관 (이후 화면에서 변경 권장)
        fs.writeFileSync(PREF_FILE, JSON.stringify(migrated, null, 2), 'utf8');
        return migrated.adminPin;
    } catch (e) {
        return null; // 설정을 읽을 수 없으면 원격 관리자 인증 불가 (로컬 접속만 관리자)
    }
}

// ==========================================
// [작업 이력] 동기화 / 메일 발송 / 예약 실행 / 관리자 작업 기록 (최근 500건)
// ==========================================
const ACTIVITY_LOG_PATH = path.join(process.pkg ? path.dirname(process.execPath) : __dirname, 'sap_cache', 'activity_log.json');
function logActivity(type, message, extra = {}) {
    try {
        let list = [];
        if (fs.existsSync(ACTIVITY_LOG_PATH)) {
            try { list = JSON.parse(fs.readFileSync(ACTIVITY_LOG_PATH, 'utf8')) || []; } catch (e) { list = []; }
        }
        list.push({ at: new Date().toISOString(), type, message, ...extra });
        if (list.length > 500) list = list.slice(list.length - 500);
        fs.mkdirSync(path.dirname(ACTIVITY_LOG_PATH), { recursive: true });
        fs.writeFileSync(ACTIVITY_LOG_PATH, JSON.stringify(list, null, 1), 'utf8');
    } catch (e) {
        console.warn('[ActivityLog] write failed:', e.message);
    }
    console.log(`[Activity] ${type}: ${message}`);
}

function getPrimaryLanIp() {
    try {
        const ifaces = os.networkInterfaces();
        for (const name of Object.keys(ifaces)) {
            for (const iface of ifaces[name]) {
                if (iface.family === 'IPv4' && !iface.internal) {
                    return iface.address;
                }
            }
        }
    } catch (e) {}
    return '127.0.0.1';
}

function getLocalIpList() {
    const ips = new Set(['127.0.0.1', '::1', 'localhost', '::ffff:127.0.0.1']);
    try {
        const ifaces = os.networkInterfaces();
        for (const name of Object.keys(ifaces)) {
            for (const iface of ifaces[name]) {
                if (iface.address) {
                    const addr = iface.address.toLowerCase();
                    ips.add(addr);
                    if (addr.startsWith('::ffff:')) {
                        ips.add(addr.replace('::ffff:', ''));
                    }
                }
            }
        }
    } catch (e) {}
    return ips;
}

function cleanIp(ip) {
    if (!ip) return '';
    let str = String(ip).trim().toLowerCase();
    if (str.startsWith('::ffff:')) {
        str = str.replace('::ffff:', '');
    }
    return str;
}

function isLocalClient(req) {
    const rawIp = req.ip || req.connection?.remoteAddress || req.socket?.remoteAddress || '';
    const cleaned = cleanIp(rawIp);
    const localIps = getLocalIpList();
    return localIps.has(cleaned) || cleaned === '127.0.0.1' || cleaned === '::1';
}

function verifyAdmin(req) {
    // 1. 호스트 PC 로컬 접속(localhost, 127.0.0.1, 또는 호스트 본인 IP)은 자동으로 관리자 승인
    if (isLocalClient(req)) return true;
    
    // 2. 외부 사내망에서 관리자 인증을 거친 토큰 확인 (헤더 또는 쿼리)
    const token = req.headers['x-admin-token'] || req.query.admin_token;
    if (token && token === ADMIN_SECRET) return true;
    
    return false;
}

function requireAdmin(req, res, next) {
    if (verifyAdmin(req)) {
        return next();
    }
    return res.status(403).json({
        success: false,
        error: '관리자 권한이 필요합니다. (사내 조회 전용 모드에서는 데이터 동기화 및 서버 관리 기능이 제한됩니다.)'
    });
}

// 관리자 권한 상태 조회 API (클라이언트 UI 분기용)
app.get('/api/auth/status', (req, res) => {
    const isLocal = isLocalClient(req);
    const isAdmin = verifyAdmin(req);
    const clientIp = cleanIp(req.ip || req.connection?.remoteAddress || req.socket?.remoteAddress || '');
    const hostIp = getPrimaryLanIp();
    res.json({
        success: true,
        isAdmin,
        isLocal,
        clientIp,
        hostIp,
        port: PORT
    });
});

// 관리자 PIN 인증 API (원격 접속 시 PIN 번호로 관리자 권한 해제)
app.post('/api/auth/verify-pin', (req, res) => {
    const { pin } = req.body || {};
    const configuredPin = getConfiguredAdminPin();
    if (pin && configuredPin && String(pin) === configuredPin) {
        logActivity('admin-login', `원격 관리자 인증 (${cleanIp(req.ip)})`);
        return res.json({ success: true, token: ADMIN_SECRET, message: '관리자 인증 성공' });
    }
    return res.status(401).json({ success: false, error: '관리자 PIN 번호가 일치하지 않습니다.' });
});

// 관리자 PIN 변경 (관리자 전용)
app.post('/api/auth/change-pin', requireAdmin, (req, res) => {
    try {
        const { newPin } = req.body || {};
        const pinStr = String(newPin || '').trim();
        if (!/^[A-Za-z0-9!@#$%^&*._-]{6,32}$/.test(pinStr)) {
            return res.status(400).json({ success: false, error: 'PIN은 6~32자의 영문/숫자/기호로 입력해 주세요.' });
        }
        const pref = fs.existsSync(PREF_FILE) ? JSON.parse(fs.readFileSync(PREF_FILE, 'utf8')) : {};
        pref.adminPin = pinStr;
        fs.writeFileSync(PREF_FILE, JSON.stringify(pref, null, 2), 'utf8');
        logActivity('admin-pin', '관리자 PIN 변경');
        res.json({ success: true, message: '관리자 PIN이 변경되었습니다.' });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

// 루트 경로(/) 접속 시 대시보드로 리다이렉트
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'dashboard.html'));
});

// 가용 파일 목록 조회 API
app.get('/api/list-files', (req, res) => {
    try {
        const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
        const files = fs.readdirSync(uploadDir)
            .filter(f => f.startsWith('MPS') && f.endsWith('.xlsx'))
            .sort().reverse(); // 최신순 (이름 기준)
        const filesWithDetails = files.map(filename => {
            const filePath = path.join(uploadDir, filename);
            const stats = fs.statSync(filePath);
            return {
                filename,
                size: stats.size,
                mtime: stats.mtime
            };
        });
        res.json({ success: true, files: filesWithDetails });
    } catch (err) {
        res.status(500).json({ success: false, error: err.message });
    }
});

// 서버 저장 MPS 파일 삭제 API (관리자 전용)
app.post('/api/delete-file', requireAdmin, (req, res) => {
    try {
        const { filename } = req.body || {};
        if (!filename || typeof filename !== 'string') {
            return res.status(400).json({ success: false, error: '삭제할 파일명이 올바르지 않습니다.' });
        }

        // 보안 검증: 경로 조작(Path Traversal) 방지 및 MPS .xlsx 확장자 확인
        const cleanName = path.basename(filename);
        if (cleanName !== filename || !cleanName.startsWith('MPS') || !cleanName.endsWith('.xlsx')) {
            return res.status(400).json({ success: false, error: '유효한 MPS 엑셀(.xlsx) 파일만 삭제할 수 있습니다.' });
        }

        const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
        const targetPath = path.join(uploadDir, cleanName);

        if (!fs.existsSync(targetPath)) {
            return res.status(404).json({ success: false, error: '삭제 대상 파일이 서버에 존재하지 않습니다.' });
        }

        fs.unlinkSync(targetPath);
        console.log(`[api/delete-file] Deleted MPS file: ${cleanName}`);
        res.json({ success: true, message: `${cleanName} 파일이 삭제되었습니다.` });
    } catch (err) {
        console.error('[api/delete-file] Delete failed:', err);
        res.status(500).json({ success: false, error: err.message });
    }
});

// [Live] 서버 사이드 실시간 추출 API (브라우저 메모리 부족 해결용 - 관리자 전용)
app.post('/api/extract-live', requireAdmin, upload.single('file'), async (req, res) => {
    try {
        console.log(`[api] Received extract request: ${req.file ? req.file.originalname : 'No file'}`);
        
        if (!req.file) {
            return res.status(400).json({ success: false, error: '파일이 업로드되지 않았습니다. (Multipart field name: file)' });
        }

        let rules = {};
        if (req.body.rules) {
            try {
                rules = JSON.parse(req.body.rules);
            } catch (e) {
                console.error('[api] Failed to parse rules:', e.message);
            }
        }
        
        console.log(`[api] Live extract started: ${req.file.originalname} (${req.file.size} bytes)`);
        
        // 업로드된 파일을 서버에 저장 (exe 실행 시 exe 파일과 같은 폴더에 저장되도록 유도)
        const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
        const savePath = path.join(uploadDir, req.file.originalname);
        fs.writeFileSync(savePath, req.file.buffer);
        console.log(`[api] File saved to server: ${savePath}`);
        
        const result = await processMpsFile(req.file.buffer, rules);
        
        console.log(`[api] Live extract success: ${result.finalResults.length} rows`);
        res.json({ success: true, ...result });
    } catch (err) {
        console.error(`[api] Live extract failed:`, err);
        res.status(500).json({ 
            success: false, 
            error: err.message,
            stack: process.env.NODE_ENV === 'development' ? err.stack : undefined 
        });
    }
});

// ==========================================
// [고속 인메모리 + 디스크 캐시 & Gzip 압축 전송 엔진]
// ==========================================
const SAP_CACHE_DIR = path.join(process.pkg ? path.dirname(process.execPath) : __dirname, '.sap_cache');
if (!fs.existsSync(SAP_CACHE_DIR)) {
    try { fs.mkdirSync(SAP_CACHE_DIR, { recursive: true }); } catch (e) {}
}

const mpsExtractMemoryCache = new Map();
const sapParsedMemoryCache = {};
const sapDiffMemoryCache = new Map();

function sendCompressedJson(req, res, jsonBuf, gzipBuf) {
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    const acceptEncoding = req.headers['accept-encoding'] || '';
    if (gzipBuf && acceptEncoding.includes('gzip')) {
        res.setHeader('Content-Encoding', 'gzip');
        return res.send(gzipBuf);
    }
    return res.send(jsonBuf);
}

function extractMhtmlRowCells(trHtml) {
    const cells = [];
    let p = 0;
    while (true) {
        let tdStart = trHtml.indexOf('<td', p);
        let thStart = trHtml.indexOf('<th', p);
        if (thStart !== -1 && (tdStart === -1 || thStart < tdStart)) tdStart = thStart;
        if (tdStart === -1) break;
        const gt = trHtml.indexOf('>', tdStart);
        if (gt === -1) break;
        let tdEnd = trHtml.indexOf('</td', gt);
        let thEnd = trHtml.indexOf('</th', gt);
        if (thEnd !== -1 && (tdEnd === -1 || thEnd < tdEnd)) tdEnd = thEnd;
        if (tdEnd === -1) break;
        let raw = trHtml.slice(gt + 1, tdEnd);
        if (raw.indexOf('<') !== -1) raw = raw.replace(/<[^>]+>/g, '');
        if (raw.indexOf('&') !== -1) {
            raw = raw
                .replace(/&amp;/g, '&')
                .replace(/&lt;/g, '<')
                .replace(/&gt;/g, '>')
                .replace(/&quot;/g, '"')
                .replace(/&#39;/g, "'")
                .replace(/&nbsp;/g, ' ');
        }
        cells.push(raw.trim());
        p = tdEnd + 5;
    }
    return cells;
}

function forEachMhtmlRow(rawContent, rowCallback) {
    if (!rawContent) return;
    // Check if header declares quoted-printable in first 2KB
    const headChunk = rawContent.slice(0, 2048);
    let content = rawContent;
    if (/Content-Transfer-Encoding:\s*quoted-printable/i.test(headChunk)) {
        content = rawContent
            .replace(/=\r?\n/g, '')
            .replace(/=([0-9A-F]{2})/gi, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
    }
    let pos = 0;
    let rowIdx = 0;
    while (true) {
        const trStart = content.indexOf('<tr', pos);
        if (trStart === -1) break;
        const trOpenEnd = content.indexOf('>', trStart);
        if (trOpenEnd === -1) break;
        const trEnd = content.indexOf('</tr>', trOpenEnd);
        if (trEnd === -1) break;
        const trInner = content.slice(trOpenEnd + 1, trEnd);
        pos = trEnd + 5;
        const cells = extractMhtmlRowCells(trInner);
        if (cells.length > 0) {
            rowCallback(cells, rowIdx);
            rowIdx++;
        }
    }
}

// v2: 행 마지막에 생산년월(YYYYMM) 추가 → 연도 경계(27.01 < 26.10 오판) 해소 및 부품 생산 이력 판정에 사용
// v3: [7] 완제품 = Material Number(오더 자재)로 변경, [18] 바로 위 조립품(Parent Mat.) 추가
const COMPACT_COMP_FORMAT = 'compact_comp_v3';

// 생산계획(ZPPM6680)에서 오더 → 시리얼, S/O → 시리얼(호기가 1대뿐인 S/O만) 매핑 생성
// 부품 소요(ZPPR6470)의 계획 오더 행은 시리얼이 비어 있는 경우가 있어 이 매핑으로 보완
function buildPlanSerialMaps(planPath) {
    const orderToSerial = new Map();
    const soSerials = new Map();
    if (!planPath || !fs.existsSync(planPath)) return null;
    let idxSerial = -1, idxSO = -1, idxOrder = -1;
    let hasHeaders = false;
    forEachMhtmlRow(fs.readFileSync(planPath, 'utf8'), (cells, rowIdx) => {
        if (!hasHeaders) {
            if (rowIdx > 5) return;
            const up = cells.map(c => c.toUpperCase());
            if (up.some(h => h.includes('SERIAL')) && up.some(h => h.includes('ORDER'))) {
                idxSerial = up.findIndex(h => h.includes('SERIAL'));
                idxSO = up.findIndex(h => h.includes('SALES DOC'));
                idxOrder = up.findIndex(h => h === 'ORDER');
                hasHeaders = true;
            }
            return;
        }
        const serial = (cells[idxSerial] || '').trim();
        if (!serial || serial === '-') return;
        const order = idxOrder !== -1 ? (cells[idxOrder] || '').trim() : '';
        const so = idxSO !== -1 ? (cells[idxSO] || '').trim() : '';
        if (order) orderToSerial.set(order, serial);
        if (so && so !== '0') {
            if (!soSerials.has(so)) soSerials.set(so, new Set());
            soSerials.get(so).add(serial);
        }
    });
    const soToSerial = new Map();
    for (const [so, set] of soSerials) {
        if (set.size === 1) soToSerial.set(so, [...set][0]);
    }
    return { orderToSerial, soToSerial };
}

function getPlanPathForComponentType(type) {
    const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
    const plant = type.replace('component_', '');
    return path.join(uploadDir, `sap_${plant}.mhtml`);
}

function getPlanSignature(type) {
    if (!type.startsWith('component')) return '';
    try {
        const st = fs.statSync(getPlanPathForComponentType(type));
        return `${st.size}:${Math.round(st.mtimeMs)}`;
    } catch (e) {
        return 'none';
    }
}

function parseSapMhtmlServerSide(filePath, type) {
    const rawContent = fs.readFileSync(filePath, 'utf8');
    const isComponent = type.startsWith('component');
    const planMaps = isComponent ? buildPlanSerialMaps(getPlanPathForComponentType(type)) : null;
    let serialFilled = 0;
    const rows = [];
    const previewSampleRows = [];
    let previewHeaders = [];
    let headerCells = null;
    let mapping = null;
    let totalRawRows = 0;

    forEachMhtmlRow(rawContent, (cells, rowIdx) => {
        if (rowIdx === 0) {
            previewHeaders = cells.filter(c => c.length > 0).slice(0, 15);
        } else if (previewSampleRows.length < 10) {
            previewSampleRows.push(cells.slice(0, 15));
        }

        if (!mapping) {
            const upper = cells.map(c => c.toUpperCase());
            const isHeader = isComponent
                ? upper.some(c => c.includes('COMPONENT') || c.includes('COMP.DESC'))
                : upper.some(c => c.includes('MATERIAL') || c.includes('PROD'));

            if (isHeader && rowIdx < 10) {
                headerCells = upper;
                if (isComponent) {
                    const findIdx = (keywords) => {
                        let idx = headerCells.findIndex(cell => keywords.some(k => cell === k));
                        if (idx !== -1) return idx;
                        return headerCells.findIndex(cell => keywords.some(k => cell.includes(k)));
                    };
                    mapping = {
                        mon: findIdx(['PROD.MONTH', 'PROD.MON', '생산월', 'MONTH']),
                        salesDoc: findIdx(['S/O ORDER', 'SALES DOC', '판매문서', 'SALESDOC']),
                        serial: findIdx(['SERIAL NO', 'SERIALNO', '시리얼']),
                        order: findIdx(['ORDER', '오더']),
                        component: findIdx(['COMPONENT', '하위자재', '부품']),
                        compDesc: findIdx(['COMP.DESC.', 'COMP.DESC', '자재명', '부품명']),
                        qty: findIdx(['REQUIREMENT QUANTITY', 'REQUIREMENT QTY', '소요량', '소요']),
                        // 완제품(오더 자재) = 'Material Number'. 'Parent Mat.'는 BOM상 바로 위 조립품(서브 ASSY)이라 별도 보관
                        parentMat: (() => {
                            const i = headerCells.findIndex(cell => cell === 'MATERIAL NUMBER');
                            return i !== -1 ? i : findIdx(['MATERIAL', 'PARENT MAT.', '모자재']);
                        })(),
                        directParent: findIdx(['PARENT MAT.', '모자재']),
                        reqDate: findIdx(['REQUIREMENT DATE', '소요예정일']),
                        sortString: findIdx(['SORT STRING', '정렬 문자열', '정렬']),
                        deletedItem: findIdx(['DELETED ITEM', 'DELETED', 'DELETE ITEM', '삭제']),
                        wareCtrl: findIdx(['WAREHOUSE CONTROLLER', '창고관리자', '창고 관리자']),
                        plant: findIdx(['PLANT', '플랜트']),
                        procType: findIdx(['PROCUREMENT TYPE', 'PROCUREMENT', '조달유형', '조달']),
                        specProc: findIdx(['SPECIAL PROCUREMENT', '특별조달'])
                    };
                } else {
                    const findIdx = (keywords) => {
                        let idx = headerCells.findIndex(cell => keywords.some(k => cell === k));
                        if (idx !== -1) return idx;
                        return headerCells.findIndex(cell => keywords.some(k => {
                            if (k === 'MATERIAL' && cell.includes('DESCRIPTION')) return false;
                            return cell.includes(k);
                        }));
                    };
                    mapping = {
                        mon: findIdx(['PROD.MON', 'MONTH', '생산월']),
                        model: findIdx(['MATERIAL DESCRIPTION', 'MODEL', '기종']),
                        material: findIdx(['MATERIAL', '품명', '자재코드']),
                        customer: findIdx(['CUSTOMER NAME', 'CUSTOMER', '고객']),
                        serial: findIdx(['SERIAL NO', 'S/O SERIAL', '시리얼']),
                        order: findIdx(['ORDER', '오더', '주문']),
                        salesDoc: findIdx(['SALES DOC', 'SALESDOC', '판매문서']),
                        startDate: findIdx(['START DATE', '시작일', 'STARTDATE']),
                        ver: findIdx(['VER.', 'VERSION', '버전']),
                        deletedItem: findIdx(['DELETED ITEM', 'DELETED', 'DELETE ITEM', '삭제'])
                    };
                }
                return;
            }
        }

        if (!mapping) return;
        totalRawRows++;
        if (cells.length < 5) return;

        // 삭제 품목 (Deleted Item = X) 자동 제외
        if (mapping.deletedItem !== -1 && (cells[mapping.deletedItem] || '').trim().toUpperCase() === 'X') {
            return;
        }

        const monVal = cells[mapping.mon] || '';
        const dateDigits = monVal.replace(/[^0-9]/g, '');
        let mNum = null;
        if (dateDigits.length >= 6) mNum = parseInt(dateDigits.substring(4, 6), 10);
        else if (dateDigits.length >= 1) mNum = parseInt(dateDigits, 10);
        if (!mNum || mNum > 12) return;

        if (isComponent) {
            let wCtrl = '';
            let wDesc = '';
            if (mapping.wareCtrl !== -1) {
                wCtrl = (cells[mapping.wareCtrl] || '').trim();
                if (cells.length > mapping.wareCtrl + 1) {
                    wDesc = (cells[mapping.wareCtrl + 1] || '').trim();
                }
            }
            const sortStr = cells[mapping.sortString] || '';
            const isUnitA = (wCtrl === 'PS' || wCtrl === 'PZ' || wDesc.includes('A급') || sortStr.includes('A급'));
            const plant = mapping.plant !== -1 ? (cells[mapping.plant] || '').trim() : '';
            const procType = mapping.procType !== -1 ? (cells[mapping.procType] || '').trim().toUpperCase() : '';
            const specProc = mapping.specProc !== -1 ? (cells[mapping.specProc] || '').trim().toUpperCase() : '';
            const isInhouse = procType ? (procType === 'E' || (plant === '1842' && !isUnitA)) : (!isUnitA);
            const prodYm = dateDigits.length >= 6 ? Number(dateDigits.substring(0, 6)) : 0;

            // 시리얼이 비어 있는 계획 오더 행은 생산계획에서 보완 (오더 기준 → 호기 1대뿐인 S/O 기준)
            let serial = (cells[mapping.serial] || '').trim();
            if ((!serial || serial === '-') && planMaps) {
                const orderNo = (cells[mapping.order] || '').trim();
                const soNo = (cells[mapping.salesDoc] || '').trim();
                const filled = planMaps.orderToSerial.get(orderNo) || planMaps.soToSerial.get(soNo) || '';
                if (filled) {
                    serial = filled;
                    serialFilled++;
                }
            }

            rows.push([
                mNum + '월',
                cells[mapping.salesDoc] || '',
                serial,
                cells[mapping.order] || '',
                cells[mapping.component] || '',
                cells[mapping.compDesc] || '',
                parseFloat(cells[mapping.qty]) || 0,
                cells[mapping.parentMat] || '',
                cells[mapping.reqDate] || '',
                sortStr,
                wCtrl,
                wDesc,
                isUnitA ? 1 : 0,
                plant,
                procType,
                specProc,
                isInhouse ? 1 : 0,
                prodYm,
                mapping.directParent !== -1 ? (cells[mapping.directParent] || '') : ''
            ]);
        } else {
            rows.push([
                mNum + '월',
                cells[mapping.model] || '',
                cells[mapping.material] || '',
                cells[mapping.customer] || '',
                cells[mapping.serial] || '',
                cells[mapping.order] || '',
                cells[mapping.salesDoc] || '',
                cells[mapping.startDate] || '',
                cells[mapping.ver] || ''
            ]);
        }
    });

    if (isComponent) {
        console.log(`[SAP Cache] ${type}: 생산계획으로 시리얼 보완 ${serialFilled}행`);
    }
    return {
        format: isComponent ? COMPACT_COMP_FORMAT : 'compact_plan_v1',
        planSig: isComponent ? getPlanSignature(type) : '',
        totalRows: totalRawRows,
        previewHeaders,
        previewSampleRows,
        rows
    };
}

function getOrBuildSapCache(type) {
    const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
    const filePath = path.join(uploadDir, `sap_${type}.mhtml`);
    if (!fs.existsSync(filePath)) {
        delete sapParsedMemoryCache[type];
        return null;
    }

    const stat = fs.statSync(filePath);
    // 부품 소요 캐시는 생산계획(시리얼 보완용) 파일이 바뀌어도 다시 생성
    const planSig = getPlanSignature(type);
    const mem = sapParsedMemoryCache[type];
    if (mem && mem.mtimeMs === stat.mtimeMs && mem.size === stat.size && (mem.planSig || '') === planSig) {
        return mem;
    }

    const diskCachePath = path.join(SAP_CACHE_DIR, `sap_${type}.cache.json`);
    if (fs.existsSync(diskCachePath)) {
        try {
            const diskData = JSON.parse(fs.readFileSync(diskCachePath, 'utf8'));
            const formatOk = !type.startsWith('component') || (diskData.format === COMPACT_COMP_FORMAT && (diskData.planSig || '') === planSig);
            if (diskData && formatOk && diskData.mtimeMs === stat.mtimeMs && diskData.size === stat.size && Array.isArray(diskData.rows)) {
                const apiPayload = {
                    success: true,
                    exists: true,
                    mtime: stat.mtime,
                    mtimeMs: stat.mtimeMs,
                    format: diskData.format,
                    rows: diskData.rows
                };
                const jsonBuf = Buffer.from(JSON.stringify(apiPayload), 'utf8');
                const gzipBuf = zlib.gzipSync(jsonBuf);
                const entry = {
                    mtimeMs: stat.mtimeMs,
                    mtime: stat.mtime,
                    size: stat.size,
                    sizeStr: (stat.size / 1024 / 1024).toFixed(2) + ' MB',
                    totalRows: diskData.totalRows || diskData.rows.length,
                    previewHeaders: diskData.previewHeaders || [],
                    previewSampleRows: diskData.previewSampleRows || [],
                    format: diskData.format,
                    planSig,
                    rows: diskData.rows,
                    jsonBuffer: jsonBuf,
                    gzipBuffer: gzipBuf
                };
                sapParsedMemoryCache[type] = entry;
                console.log(`[SAP Cache] Loaded pre-compiled cache from disk for sap_${type}.mhtml (${entry.rows.length} rows, gzip: ${(gzipBuf.length / 1024).toFixed(0)} KB)`);
                return entry;
            }
        } catch (e) {
            console.warn(`[SAP Cache] Disk cache read failed for ${type}, rebuilding:`, e.message);
        }
    }

    const t0 = Date.now();
    console.log(`[SAP Cache] Compiling sap_${type}.mhtml (${(stat.size / 1024 / 1024).toFixed(2)} MB)...`);
    const parsed = parseSapMhtmlServerSide(filePath, type);

    const diskPayload = {
        mtimeMs: stat.mtimeMs,
        size: stat.size,
        format: parsed.format,
        planSig: parsed.planSig || '',
        totalRows: parsed.totalRows,
        previewHeaders: parsed.previewHeaders,
        previewSampleRows: parsed.previewSampleRows,
        rows: parsed.rows
    };
    try {
        fs.writeFileSync(diskCachePath, JSON.stringify(diskPayload), 'utf8');
    } catch (e) {
        console.warn(`[SAP Cache] Failed to write disk cache for ${type}:`, e.message);
    }

    const apiPayload = {
        success: true,
        exists: true,
        mtime: stat.mtime,
        mtimeMs: stat.mtimeMs,
        format: parsed.format,
        rows: parsed.rows
    };
    const jsonBuf = Buffer.from(JSON.stringify(apiPayload), 'utf8');
    const gzipBuf = zlib.gzipSync(jsonBuf);

    const entry = {
        mtimeMs: stat.mtimeMs,
        mtime: stat.mtime,
        size: stat.size,
        sizeStr: (stat.size / 1024 / 1024).toFixed(2) + ' MB',
        totalRows: parsed.totalRows,
        previewHeaders: parsed.previewHeaders,
        previewSampleRows: parsed.previewSampleRows,
        format: parsed.format,
        planSig: parsed.planSig || '',
        rows: parsed.rows,
        jsonBuffer: jsonBuf,
        gzipBuffer: gzipBuf
    };
    sapParsedMemoryCache[type] = entry;
    console.log(`[SAP Cache] Compiled sap_${type}.mhtml in ${Date.now() - t0}ms (${parsed.rows.length} active rows, gzip: ${(gzipBuf.length / 1024).toFixed(0)} KB)`);
    return entry;
}

// [Saved] 서버에 저장된 파일 직접 추출 API (인메모리 + Gzip 캐시 적용)
app.post('/api/extract-saved', async (req, res) => {
    try {
        const { filename, rules: rulesStr } = req.body;
        if (!filename) {
            return res.status(400).json({ success: false, error: '파일명이 제공되지 않았습니다.' });
        }
        
        const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
        const filePath = path.join(uploadDir, filename);
        if (!fs.existsSync(filePath)) {
            return res.status(404).json({ success: false, error: `파일을 찾을 수 없습니다: ${filename}` });
        }
        
        let rules = {};
        if (rulesStr) {
            try {
                rules = typeof rulesStr === 'object' ? rulesStr : JSON.parse(rulesStr);
            } catch (e) {
                console.error('[api] Failed to parse rules:', e.message);
            }
        }

        const stat = fs.statSync(filePath);
        const rulesKey = crypto.createHash('md5').update(JSON.stringify(rules || {})).digest('hex');
        const cacheKey = `${filename}:${stat.mtimeMs}:${stat.size}:${rulesKey}`;

        if (mpsExtractMemoryCache.has(cacheKey)) {
            const cached = mpsExtractMemoryCache.get(cacheKey);
            return sendCompressedJson(req, res, cached.jsonBuffer, cached.gzipBuffer);
        }
        
        console.log(`[api] Saved file extract started: ${filename}`);
        const fileBuffer = fs.readFileSync(filePath);
        const result = await processMpsFile(fileBuffer, rules);
        
        const responseObj = { success: true, ...result };
        const jsonBuffer = Buffer.from(JSON.stringify(responseObj), 'utf8');
        const gzipBuffer = zlib.gzipSync(jsonBuffer);

        if (mpsExtractMemoryCache.size > 15) {
            const firstKey = mpsExtractMemoryCache.keys().next().value;
            mpsExtractMemoryCache.delete(firstKey);
        }
        mpsExtractMemoryCache.set(cacheKey, { jsonBuffer, gzipBuffer });

        console.log(`[api] Saved file extract success: ${result.finalResults.length} rows (cached)`);
        return sendCompressedJson(req, res, jsonBuffer, gzipBuffer);
    } catch (err) {
        console.error(`[api] Saved file extract failed:`, err);
        res.status(500).json({ success: false, error: err.message });
    }
});

// 개인화 설정 로드 API
app.get('/api/preferences', (req, res) => {
    try {
        const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
        const prefPath = path.join(uploadDir, 'preferences.json');
        if (fs.existsSync(prefPath)) {
            const data = JSON.parse(fs.readFileSync(prefPath, 'utf8'));
            delete data.adminPin; // [보안] PIN은 절대 내려보내지 않음
            res.json({ success: true, preferences: data });
        } else {
            res.json({ success: true, preferences: null });
        }
    } catch (err) {
        console.error('[api] Load preferences failed:', err.message);
        res.status(500).json({ success: false, error: err.message });
    }
});

// 개인화 설정 저장 API (관리자 전용 - 기존 설정과 병합 저장)
app.post('/api/preferences', requireAdmin, (req, res) => {
    try {
        const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
        const prefPath = path.join(uploadDir, 'preferences.json');
        let existing = {};
        if (fs.existsSync(prefPath)) {
            try {
                existing = JSON.parse(fs.readFileSync(prefPath, 'utf8')) || {};
            } catch (e) {}
        }
        const patch = { ...(req.body || {}) };
        delete patch.adminPin; // PIN 변경은 /api/auth/change-pin 으로만
        const updated = { ...existing, ...patch };
        fs.writeFileSync(prefPath, JSON.stringify(updated, null, 2), 'utf8');
        if (req.body && (req.body.siteMasterText !== undefined || req.body.ruleMasterText !== undefined)) {
            mpsExtractMemoryCache.clear();
        }
        const safe = { ...updated };
        delete safe.adminPin;
        res.json({ success: true, preferences: safe });
    } catch (err) {
        console.error('[api] Save preferences failed:', err.message);
        res.status(500).json({ success: false, error: err.message });
    }
});

// SAP 파일 업로드 API (덮어쓰기 - 관리자 전용)
app.post('/api/upload-sap', requireAdmin, upload.single('file'), (req, res) => {
    try {
        const { type } = req.body;
        if (!type || !['1842', '1840', 'component_1842', 'component_1840'].includes(type)) {
            return res.status(400).json({ success: false, error: '올바른 타입(1842, 1840, component_1842 또는 component_1840)을 지정해주세요.' });
        }
        if (!req.file) {
            return res.status(400).json({ success: false, error: '업로드된 파일이 없습니다.' });
        }
        const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
        const savePath = path.join(uploadDir, `sap_${type}.mhtml`);
        fs.writeFileSync(savePath, req.file.buffer);
        delete sapParsedMemoryCache[type];
        sapDiffMemoryCache.clear();
        setTimeout(() => {
            try { getOrBuildSapCache(type); } catch (e) {}
            if (type.startsWith('component')) {
                try { componentHistory.ensureRegistry(); } catch (e) { console.warn('[ComponentHistory]', e.message); }
            }
        }, 50);
        console.log(`[sap-upload] Saved sap_${type}.mhtml to server`);
        res.json({ success: true });
    } catch (err) {
        console.error('[sap-upload] Failed to save SAP file:', err);
        res.status(500).json({ success: false, error: err.message });
    }
});

// SAP 파일 삭제 API (관리자 전용)
app.post('/api/clear-sap', requireAdmin, (req, res) => {
    try {
        const { type } = req.body;
        if (!type || !['1842', '1840', 'component_1842', 'component_1840'].includes(type)) {
            return res.status(400).json({ success: false, error: '올바른 타입(1842, 1840, component_1842 또는 component_1840)을 지정해주세요.' });
        }
        const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
        const savePath = path.join(uploadDir, `sap_${type}.mhtml`);
        if (fs.existsSync(savePath)) {
            fs.unlinkSync(savePath);
            console.log(`[sap-clear] Deleted sap_${type}.mhtml`);
        }
        delete sapParsedMemoryCache[type];
        sapDiffMemoryCache.clear();
        const diskCachePath = path.join(SAP_CACHE_DIR, `sap_${type}.cache.json`);
        if (fs.existsSync(diskCachePath)) {
            try { fs.unlinkSync(diskCachePath); } catch (e) {}
        }
        res.json({ success: true });
    } catch (err) {
        console.error('[sap-clear] Failed to clear SAP file:', err);
        res.status(500).json({ success: false, error: err.message });
    }
});

// SAP 파일 로드 API (초고속 사전 파싱 + Gzip 압축 캐시 전송)
app.get('/api/load-sap/:type', (req, res) => {
    try {
        const { type } = req.params;
        if (!['1842', '1840', 'component_1842', 'component_1840'].includes(type)) {
            return res.status(400).json({ success: false, error: '올바른 타입(1842, 1840, component_1842 또는 component_1840)을 지정해주세요.' });
        }
        const cached = getOrBuildSapCache(type);
        if (!cached) {
            return res.json({ success: true, exists: false });
        }

        // 클라이언트가 이미 동일한 mtimeMs 데이터를 보유 중이면 전송 생략
        const clientMtime = Number(req.query.mtimeMs || 0);
        if (clientMtime && Math.abs(clientMtime - cached.mtimeMs) < 1) {
            return res.json({
                success: true,
                exists: true,
                unchanged: true,
                mtime: cached.mtime,
                mtimeMs: cached.mtimeMs
            });
        }

        return sendCompressedJson(req, res, cached.jsonBuffer, cached.gzipBuffer);
    } catch (err) {
        console.error('[sap-load] Failed to load SAP file:', err);
        res.status(500).json({ success: false, error: err.message });
    }
});

// Heartbeat state
let lastHeartbeat = Date.now();
let hasReceivedHeartbeat = false;

app.post('/api/heartbeat', (req, res) => {
    lastHeartbeat = Date.now();
    hasReceivedHeartbeat = true;
    res.sendStatus(200);
});

// SAP ERP 자동 동기화 API (관리자 전용)
const { runSapSync, getSyncStatus, requestSyncCancel, isNamsanVer } = require('./sap_automation/sync_engine');
const componentHistory = require('./sap_automation/component_history');
const newParts = require('./sap_automation/new_parts');
const cvNotes = require('./sap_automation/cv_notes');

// CV Note(ZPPM6860_1 특별 시방·설변 메모): S/O별 최신 내용 + 변경 이력 (저녁 동기화 때 갱신)
app.get('/api/cv-notes', (req, res) => {
    try {
        const data = cvNotes.getCvNotes();
        const buf = Buffer.from(JSON.stringify({ success: true, ...data }), 'utf8');
        sendCompressedJson(req, res, buf, zlib.gzipSync(buf));
    } catch (err) {
        res.status(500).json({ success: false, error: err.message });
    }
});

// ==========================================
// [P03/P04 초도품(담당자 미등록) 누적 리스트] 자재마스터 일괄 변경용
// ==========================================
app.get('/api/new-parts', (req, res) => {
    try {
        res.json({ success: true, ...newParts.getNewPartList() });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

app.post('/api/new-parts/status', requireAdmin, (req, res) => {
    try {
        const { components, status } = req.body || {};
        if (!Array.isArray(components) || components.length === 0) {
            return res.status(400).json({ success: false, error: '품번을 선택해 주세요.' });
        }
        const n = newParts.setPartStatus(components, status);
        logActivity('new-parts', `초도품 리스트 ${status === 'done' ? '완료 표시' : '완료 취소'} ${n}건`);
        res.json({ success: true, updated: n, ...newParts.getNewPartList() });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

app.get('/api/new-parts/excel', (req, res) => {
    try {
        const scope = req.query.scope || 'pending';
        const { parts } = newParts.getNewPartList();
        const rows = parts
            .filter(p => scope === 'all' || (p.status !== 'done' && !p.sapRegisteredAt))
            .map(p => ({
                '품번': p.comp,
                '품명': p.desc,
                'MRP Controller': p.mrp,
                '구분': p.mrp === 'P03' ? '유니트' : '가공품',
                '플랜트': (p.plants || []).join(', '),
                '최초 생산월': p.firstProdYm ? `${String(p.firstProdYm).slice(0, 4)}.${String(p.firstProdYm).slice(4, 6)}` : '',
                '사용 호기/오더 수': p.machineCount || 0,
                '기종 예시': (p.models || []).join(', '),
                '처음 발견': (p.firstSeenAt || '').slice(0, 10),
                '최근 확인': (p.lastSeenAt || '').slice(0, 10),
                '상태': p.status === 'done' ? '완료' : (p.sapRegisteredAt ? 'SAP 담당자 등록 확인' : '미처리'),
                'SAP 담당자': p.sapInvManager || '',
                '추천 담당자 코드': (p.suggestion && p.suggestion.code) || '',
                '추천 담당자': (p.suggestion && p.suggestion.name) || '',
                '추천 방법': (p.suggestion && p.suggestion.method) || '',
                '추천 근거': (p.suggestion && p.suggestion.basis) || '',
                '확신도': (p.suggestion && p.suggestion.confidence) || ''
            }));
        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{ '품번': '(해당 없음)' }]);
        ws['!cols'] = [{ wch: 16 }, { wch: 34 }, { wch: 14 }, { wch: 8 }, { wch: 10 }, { wch: 11 }, { wch: 14 }, { wch: 26 }, { wch: 11 }, { wch: 11 }, { wch: 20 }, { wch: 16 }, { wch: 14 }, { wch: 10 }, { wch: 10 }, { wch: 40 }, { wch: 8 }];
        if (ws['!ref']) ws['!autofilter'] = { ref: ws['!ref'] };
        XLSX.utils.book_append_sheet(wb, ws, 'P03_P04_초도품');
        const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
        const d = new Date();
        const name = `P03_P04_초도품_담당자미등록_${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}.xlsx`;
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(name)}`);
        res.send(buf);
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});
const { resolveSapPath, readSapText, sapFileMtime, gzipFileInPlace } = require('./sap_automation/sap_files');

// 과거 스냅샷(sap_history) 원본 MHTML을 gzip으로 압축 (서버 시작 시 1회, 파일마다 순차 처리)
function compressOldSnapshots() {
    const histDir = path.join(__dirname, 'sap_history');
    if (!fs.existsSync(histDir)) return;
    const queue = [];
    fs.readdirSync(histDir).forEach(d => {
        const dir = path.join(histDir, d);
        try {
            if (!fs.statSync(dir).isDirectory()) return;
            fs.readdirSync(dir).filter(f => /.mhtml$/i.test(f)).forEach(f => queue.push(path.join(dir, f)));
        } catch (e) {}
    });
    if (queue.length === 0) return;
    let saved = 0;
    const next = () => {
        const p = queue.shift();
        if (!p) {
            if (saved > 0) console.log(`[Snapshot] 과거 스냅샷 압축 완료: ${(saved / 1024 / 1024).toFixed(0)} MB 절감`);
            return;
        }
        try {
            const r = gzipFileInPlace(p);
            if (r) saved += r.before - r.after;
        } catch (e) {
            console.warn('[Snapshot] 압축 실패:', p, e.message);
        }
        setTimeout(next, 50);
    };
    setTimeout(next, 3000);
}

// 부품 생산 이력 대장 (시스템 생산 이력X 판정용): 품번 → 최초 생산년월(YYYYMM)
let componentHistoryGzip = null;
app.get('/api/component-history', (req, res) => {
    try {
        const firstYm = componentHistory.getFirstYmMap();
        const info = componentHistory.getRegistryInfo();
        if (!componentHistoryGzip || componentHistoryGzip.updatedAt !== (info && info.updatedAt)) {
            const jsonBuf = Buffer.from(JSON.stringify({ success: true, info, firstYm }), 'utf8');
            componentHistoryGzip = { updatedAt: info && info.updatedAt, jsonBuf, gzipBuf: zlib.gzipSync(jsonBuf) };
        }
        sendCompressedJson(req, res, componentHistoryGzip.jsonBuf, componentHistoryGzip.gzipBuf);
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

app.post('/api/sync-sap', requireAdmin, async (req, res) => {
    try {
        const { startMonth, endMonth } = req.body || {};
        const status = getSyncStatus();
        if (status.running) {
            return res.json({ success: true, message: '이미 SAP 동기화가 진행 중입니다.', status });
        }
        // Run in background so request doesn't timeout
        const trigger = (req.body && req.body.trigger) === 'bat' ? 'bat' : 'manual';
        logActivity('sync-start', `SAP 동기화 시작 (${trigger === 'bat' ? '원클릭 배치' : '대시보드'})`);
        runSapSync({ startMonth, endMonth }).then(() => {
            // 캐시 갱신 + 부품 이력 대장 + (자동 발송 ON일 때만) 메일
            afterSapSyncSuccess({ trigger });
        }).catch(e => {
            console.error('[SAP Sync Error in background]:', e.message);
            if (e.cancelled) logActivity('sync-cancel', 'SAP 동기화 사용자 중단 (기존 데이터 유지)', { trigger });
            else {
                logActivity('sync-fail', `SAP 동기화 실패: ${e.message}`, { trigger });
                // 실패하면 바로 알림 (아침에 "새 동기화 없음"으로 메일이 빠지기 전에 다시 돌릴 수 있게)
                if (getDiffEmailConfig().failureAlert !== false) {
                    sendAdminAlert(`SAP 동기화 실패 (${fmtDateKey()})`, [
                        e.message,
                        '기존 데이터는 그대로 유지됩니다. 대시보드에서 [SAP 최신 데이터 동기화]를 다시 눌러 주세요.',
                        '다시 돌리지 않으면 다음 날 07:00 설변 메일은 "새 동기화 없음"으로 생략됩니다.'
                    ]).catch(() => {});
                }
            }
        });
        res.json({ success: true, message: 'SAP 동기화가 시작되었습니다.' });
    } catch (err) {
        res.status(500).json({ success: false, error: err.message });
    }
});

const fnToTypeMap = {
    'sap_1840.mhtml': '1840',
    'sap_1842.mhtml': '1842',
    'sap_component_1840.mhtml': 'component_1840',
    'sap_component_1842.mhtml': 'component_1842'
};

function getSapFileStats(fn, fp) {
    if (!fs.existsSync(fp)) return null;
    const type = fnToTypeMap[fn];
    if (type) {
        const cached = getOrBuildSapCache(type);
        if (cached) {
            return {
                size: cached.sizeStr,
                mtime: cached.mtime,
                mtimeMs: cached.mtimeMs,
                rows: cached.totalRows
            };
        }
    }
    const stat = fs.statSync(fp);
    return {
        size: (stat.size / 1024 / 1024).toFixed(2) + ' MB',
        mtime: stat.mtime,
        mtimeMs: stat.mtimeMs,
        rows: 0
    };
}

// SAP 동기화 중단: 실행 중인 SAP 작업을 멈추고 동기화용 세션을 닫음. 수집 결과는 버리고 기존 데이터 유지
app.post('/api/sync-sap/cancel', requireAdmin, (req, res) => {
    try {
        const r = requestSyncCancel();
        if (r.ok) logActivity('sync-cancel-request', 'SAP 동기화 중단 요청');
        res.json({ success: r.ok, message: r.message, error: r.ok ? undefined : r.message });
    } catch (err) {
        res.status(500).json({ success: false, error: err.message });
    }
});

app.get('/api/sync-sap/status', (req, res) => {
    try {
        const status = getSyncStatus();
        const files = {};
        let maxMtimeMs = 0;
        let minMtimeMs = Infinity;
        ['sap_1840.mhtml', 'sap_1842.mhtml', 'sap_component_1840.mhtml', 'sap_component_1842.mhtml'].forEach(fn => {
            const fp = path.join(__dirname, fn);
            const stat = getSapFileStats(fn, fp);
            files[fn] = stat;
            if (stat && stat.mtimeMs) {
                if (stat.mtimeMs > maxMtimeMs) maxMtimeMs = stat.mtimeMs;
                if (stat.mtimeMs < minMtimeMs) minMtimeMs = stat.mtimeMs;
            }
        });
        if (!status.running && maxMtimeMs > 0) {
            const finishedMs = status.finishedAt ? new Date(status.finishedAt).getTime() : 0;
            if (!finishedMs || maxMtimeMs > finishedMs + 5000) {
                // 파일이 기록된 동기화 결과보다 최신이면(수동 업로드/중단된 동기화 등) 종료 시각을 파일 기준으로 보정하되,
                // 이전 동기화의 시작 시각과 섞여 소요시간이 비정상(예: 1414분)으로 표시되지 않도록 시작 시각도 재산정
                status.finishedAt = new Date(maxMtimeMs).toISOString();
                const startedMs = status.startedAt ? new Date(status.startedAt).getTime() : 0;
                if (!startedMs || startedMs > maxMtimeMs || (maxMtimeMs - startedMs) > 6 * 3600 * 1000) {
                    status.startedAt = (minMtimeMs < maxMtimeMs && (maxMtimeMs - minMtimeMs) < 6 * 3600 * 1000)
                        ? new Date(minMtimeMs).toISOString()
                        : null;
                }
            }
        }
        res.json({ success: true, ...status, files });
    } catch (err) {
        res.status(500).json({ success: false, error: err.message });
    }
});

app.get('/api/download-sap/:filename', (req, res) => {
    const valid = ['sap_1840.mhtml', 'sap_1842.mhtml', 'sap_component_1840.mhtml', 'sap_component_1842.mhtml'];
    const fn = req.params.filename;
    if (!valid.includes(fn)) return res.status(400).send('Invalid file name');
    const fp = path.join(__dirname, fn);
    if (!fs.existsSync(fp)) return res.status(404).send('File not found');
    res.download(fp, fn);
});

app.get('/api/sap-preview', (req, res) => {
    try {
        const targetFiles = {
            '1840': { name: '1840 남산 생산계획', file: 'sap_1840.mhtml', type: '1840' },
            'comp_1840': { name: '1840 남산 부품소요량', file: 'sap_component_1840.mhtml', type: 'component_1840' },
            '1842': { name: '1842 성주 생산계획', file: 'sap_1842.mhtml', type: '1842' },
            'comp_1842': { name: '1842 성주 부품소요량', file: 'sap_component_1842.mhtml', type: 'component_1842' }
        };
        const result = {};
        for (const [key, info] of Object.entries(targetFiles)) {
            const cached = getOrBuildSapCache(info.type);
            if (!cached) {
                result[key] = { exists: false, name: info.name, file: info.file };
                continue;
            }
            result[key] = {
                exists: true,
                name: info.name,
                file: info.file,
                size: cached.sizeStr,
                mtime: cached.mtime,
                totalRows: cached.totalRows,
                headers: cached.previewHeaders || [],
                sampleRows: cached.previewSampleRows || []
            };
        }
        res.json({ success: true, data: result });
    } catch (err) {
        res.status(500).json({ success: false, error: err.message });
    }
});
// ==========================================
// SAP Diff & Engineering Change (설변) APIs
// ==========================================
const HISTORY_DIR = path.join(__dirname, 'sap_history');

function parsePlanMhtml(filePath) {
    const orderToSerial = new Map();
    const soToSerial = new Map();
    const orderToMonth = new Map();
    const orderToMatDesc = new Map();
    const orderToVer = new Map();
    if (!resolveSapPath(filePath)) return { orderToSerial, soToSerial, orderToMonth, orderToMatDesc, orderToVer };

    try {
        const content = readSapText(filePath); // 스냅샷은 .gz 압축본일 수 있음
        let idxSerial = -1, idxSO = -1, idxOrder = -1, idxMonth = -1, idxMatDesc = -1, idxVer = -1;
        let hasHeaders = false;

        forEachMhtmlRow(content, (cells, rowIdx) => {
            if (!hasHeaders && rowIdx < 5) {
                const headers = cells.map(c => c.toUpperCase());
                if (headers.some(h => h.includes('MATERIAL') || h.includes('ORDER') || h.includes('SERIAL'))) {
                    idxSerial = headers.findIndex(h => h.includes('SERIAL') || h.includes('호기'));
                    idxSO = headers.findIndex(h => h.includes('SALES DOC') || h.includes('S/O') || h.includes('SALES'));
                    idxOrder = headers.findIndex(h => h === 'ORDER' || (h.includes('ORDER') && !h.includes('TYPE') && !h.includes('S/O')));
                    idxMonth = headers.findIndex(h => h.includes('PROD.MON') || h.includes('PROD.MONTH') || h.includes('생산월'));
                    idxMatDesc = headers.findIndex(h => h.includes('MATERIAL DESCRIPTION') || h.includes('자재내역'));
                    idxVer = headers.findIndex(h => h === 'VER.' || h === 'VER' || h === '버전');
                    hasHeaders = true;
                    return;
                }
            }
            if (!hasHeaders) return;

            const order = idxOrder !== -1 ? (cells[idxOrder] || '') : '';
            const so = idxSO !== -1 ? (cells[idxSO] || '') : '';
            const serial = idxSerial !== -1 ? (cells[idxSerial] || '') : '';
            const month = idxMonth !== -1 ? (cells[idxMonth] || '') : '';
            const matDesc = idxMatDesc !== -1 ? (cells[idxMatDesc] || '') : '';

            if (order && serial) orderToSerial.set(order, serial);
            if (so && so !== '0' && so !== '-' && serial) soToSerial.set(so, serial);
            if (order && month) orderToMonth.set(order, month);
            if (order && matDesc) orderToMatDesc.set(order, matDesc);
            const ver = idxVer !== -1 ? (cells[idxVer] || '') : '';
            if (order && ver) orderToVer.set(order, ver);
        });
    } catch (e) {
        console.error('[SAP Diff] parsePlanMhtml error:', e.message);
    }
    return { orderToSerial, soToSerial, orderToMonth, orderToMatDesc, orderToVer };
}

// ------------------------------------------------------------------
// [MC/TC 구분] 완제품(기계) 기준. ① 컨트롤 사양(F0MP/IMP=밀링, F0TP/ITP=선반) ② 시리얼 앞자리 ③ 기종 앞자리
// ------------------------------------------------------------------
const TC_MODEL_PREFIX = ['PUMA', 'LYNX', 'PV', 'DNT', 'GT', 'TT', 'TW', 'TL', 'TTB', 'SMX', 'DNX', 'LEO', 'XG', 'DST', 'ST', 'DNC', 'VTR', 'VT', 'L', 'P'];
const MC_MODEL_PREFIX = ['DNM', 'DVF', 'DVM', 'NHP', 'NHM', 'NHC', 'HFP', 'HM', 'HC', 'VCF', 'VC', 'VF', 'VM', 'VX', 'SVM', 'BVM', 'BM', 'DBC', 'DBM', 'DC', 'DHF', 'DEM', 'MD', 'MP', 'ORH', 'GVX', 'FM', 'NX', 'M', 'T'];
function classifyDivision(material, matDesc, serial) {
    const mat = String(material || '').toUpperCase();
    const desc = String(matDesc || '').toUpperCase();
    if (/-F0MP-|\/F0IMP|_IMP|F0IMP/.test(mat + ' ' + desc)) return 'MC';
    if (/-F0TP-|\/F0ITP|_ITP|F0ITP/.test(mat + ' ' + desc)) return 'TC';
    const sp = String(serial || '').toUpperCase().slice(0, 2);
    if (['ML', 'MS', 'MM', 'MT'].includes(sp)) return 'TC';
    if (['MV', 'MH', 'MB', 'MD'].includes(sp)) return 'MC';
    const model = (mat.match(/^[A-Z]+/) || desc.match(/^[A-Z]+/) || [''])[0];
    if (model) {
        const best = [...TC_MODEL_PREFIX.map(p => [p, 'TC']), ...MC_MODEL_PREFIX.map(p => [p, 'MC'])]
            .filter(([p]) => model.startsWith(p))
            .sort((a, b) => b[0].length - a[0].length)[0];
        if (best) return best[1];
    }
    return '기타';
}

// [자재 구분] A급 유니트(창고관리자 PS/PZ) > 유니트(MRP Controller P03) > 가공품(P04) > 기타
// 메일/엑셀 묶음 안의 정렬 순서: 신규투입 → 삭제/제외 → 품번변경 → 수량변동
const CHANGE_TYPE_ORDER = { NEW: 0, DELETED: 1, REPLACED: 2, QTY_CHANGE: 3 };

function classifyPart(isUnitA, mrpCtrl) {
    if (isUnitA) return 'A급';
    const m = String(mrpCtrl || '').trim().toUpperCase();
    if (m === 'P03') return '유니트';
    if (m === 'P04') return '가공품';
    return '기타';
}

function parseComponentMhtml(filePath, planData = null) {
    if (!resolveSapPath(filePath)) return [];
    const content = readSapText(filePath);

    let idxPlant = -1, idxSerial = -1, idxSO = -1, idxOrder = -1, idxMonth = -1;
    let idxMat = -1, idxMatDesc = -1, idxComp = -1, idxCompDesc = -1, idxQty = -1;
    let idxUnit = -1, idxDel = -1, idxWareCtrl = -1, idxSortStr = -1;
    let idxInvName = -1, idxInvCode = -1, idxProdVer = -1, idxMrp = -1, idxProc = -1, idxSpec = -1;
    let hasHeaders = false;
    const records = [];

    forEachMhtmlRow(content, (cells, rowIdx) => {
        if (!hasHeaders && rowIdx < 10) {
            const headers = cells.map(c => c.toUpperCase());
            if (headers.some(h => h.includes('COMPONENT') || h.includes('COMP.DESC'))) {
                idxPlant = headers.findIndex(h => h.includes('PLANT') || h.includes('플랜트'));
                idxSerial = headers.findIndex(h => h.includes('SERIAL') || h.includes('호기'));
                // 판매오더 번호 = 'S/O Order'. (앞쪽 'S/O Stock'(수량, 대부분 0)이 잡히면 시리얼 없는 계획오더가 전부 같은 키로 합산됨)
                idxSO = headers.findIndex(h => h === 'S/O ORDER');
                if (idxSO === -1) idxSO = headers.findIndex(h => (h.includes('S/O') && !h.includes('STOCK') && !h.includes('TYPE')) || h.includes('SALES'));
                idxOrder = headers.findIndex(h => h === 'ORDER' || (h.includes('ORDER') && !h.includes('TYPE') && !h.includes('S/O')));
                idxMonth = headers.findIndex(h => h.includes('PROD.MONTH') || h.includes('PROD.MON') || h.includes('생산월'));
                // 완제품(기계) 품번 = 'Material Number' 우선 (앞쪽 'Material Type'(SEMI 등)이 잡히지 않도록)
                idxMat = headers.findIndex(h => h === 'MATERIAL NUMBER');
                if (idxMat === -1) idxMat = headers.findIndex(h => h.includes('MATERIAL NUMBER') || (h.includes('MATERIAL') && !h.includes('DESCRIPTION') && !h.includes('TYPE')) || h.includes('자재'));
                idxMatDesc = headers.findIndex(h => h.includes('MATERIAL DESCRIPTION') || h.includes('자재내역'));
                idxComp = headers.findIndex(h => h === 'COMPONENT' || h.includes('구성부품'));
                idxCompDesc = headers.findIndex(h => h.includes('COMP.DESC') || h.includes('구성부품내역'));
                idxQty = headers.findIndex(h => h.includes('REQUIREMENT QUANTITY') || h.includes('REQUIREMENT QTY') || h.includes('소요량'));
                idxUnit = headers.findIndex(h => h.includes('BASE UNIT') || h.includes('단위'));
                idxDel = headers.findIndex(h => h.includes('DELETED ITEM') || h.includes('DELETED') || h.includes('삭제'));
                idxWareCtrl = headers.findIndex(h => h.includes('WAREHOUSE CONTROLLER') || h.includes('창고관리자') || h.includes('창고 관리자'));
                idxSortStr = headers.findIndex(h => h.includes('SORT STRING') || h.includes('정렬 문자열') || h.includes('정렬'));
                idxMrp = headers.findIndex(h => h === 'MRP CONTROLLER' || h.includes('MRP CONTROLLER') || h.includes('MRP 관리자'));
                idxProc = headers.findIndex(h => h === 'PROCUREMENT TYPE' || h.includes('조달유형') || h.includes('조달 구분'));
                idxSpec = headers.findIndex(h => h === 'SPECIAL PROCUREMENT' || h.includes('특별조달'));
                idxProdVer = headers.findIndex(h => h === 'PRODUCTION VERSION' || h.includes('PRODUCTION VERSION') || h.includes('생산버전'));
                const invIndices = headers
                    .map((h, i) => (h.includes('INV.MANAGER') || h.includes('INV. MANAGER') || h.includes('INVENTORY MANAGER') || h.includes('재고관리자') || h.includes('담당자')) ? i : -1)
                    .filter(i => i !== -1);
                if (invIndices.length > 0) idxInvName = invIndices[0];
                if (invIndices.length > 1) idxInvCode = invIndices[1];
                hasHeaders = true;
                return;
            }
        }
        if (!hasHeaders) return;

        const comp = cells[idxComp] || '';
        if (!comp) return;

        // SAP 삭제 품목 (Deleted Item = 'X') 필터링
        if (idxDel !== -1) {
            const delVal = (cells[idxDel] || '').toUpperCase();
            if (delVal === 'X' || delVal === 'TRUE') return;
        }

        let wareCtrl = '';
        let wareCtrlDesc = '';
        if (idxWareCtrl !== -1) {
            wareCtrl = (cells[idxWareCtrl] || '').trim();
            if (cells.length > idxWareCtrl + 1) {
                wareCtrlDesc = (cells[idxWareCtrl + 1] || '').trim();
            }
        }
        const sortStr = idxSortStr !== -1 ? (cells[idxSortStr] || '').trim() : '';
        const isUnitA = (wareCtrl === 'PS' || wareCtrl === 'PZ' || wareCtrlDesc.includes('A급') || sortStr.includes('A급'));

        const plant = cells[idxPlant] || '';
        const soOrder = cells[idxSO] || '';
        const order = cells[idxOrder] || '';

        // A급 유니트(PS, PZ)는 1840 남산 자체 라인(Ver 0AM*/0AT*/0ARD) 오더만 변동 분석에 포함
        // (협력사/공정외주 오더 및 1842 성주의 A급 유니트는 제외)
        let prodVer = idxProdVer !== -1 ? (cells[idxProdVer] || '').trim() : '';
        if (!prodVer && planData && planData.orderToVer) {
            prodVer = planData.orderToVer.get(order) || '';
        }
        if (isUnitA && !(plant === '1840' && isNamsanVer(prodVer))) return;

        const qty = parseFloat((cells[idxQty] || '0').replace(/,/g, '')) || 0;
        if (qty <= 0) return;
        let serial = cells[idxSerial] || '';
        let prodMonth = cells[idxMonth] || '';
        let matDesc = cells[idxMatDesc] || '';

        if (planData) {
            if (!serial || serial === '-') {
                const validSo = (soOrder && soOrder !== '0' && soOrder !== '-') ? soOrder : '';
                serial = planData.orderToSerial?.get(order) || (validSo ? planData.soToSerial?.get(validSo) : '') || '';
            }
            if (!prodMonth && planData.orderToMonth) {
                prodMonth = planData.orderToMonth.get(order) || '';
            }
            if (!matDesc && planData.orderToMatDesc) {
                matDesc = planData.orderToMatDesc.get(order) || '';
            }
        }

        const invManagerName = idxInvName !== -1 ? (cells[idxInvName] || '').trim() : '';
        const invManagerCode = idxInvCode !== -1 ? (cells[idxInvCode] || '').trim() : '';
        const invManager = invManagerName && invManagerCode
            ? `${invManagerName} (${invManagerCode})`
            : (invManagerName || invManagerCode || '');

        const material = cells[idxMat] || '';
        const mrpCtrl = idxMrp !== -1 ? (cells[idxMrp] || '').trim() : '';
        // 변동 분석 대상은 가공품(MRP Controller P04) / 유니트(P03) / A급(창고관리자 PS/PZ)만.
        // ZPPR6470은 조달구분 e(사내 생산) 부품을 MRP Controller와 무관하게 모두 가져오므로 여기서 제외
        // (예: AIR SUPPLY UNIT - MRP XXX / 창고 A4, 1842 MRP ZZ)
        if (classifyPart(isUnitA, mrpCtrl) === '기타') return;
        const procType = idxProc !== -1 ? (cells[idxProc] || '').trim().toUpperCase() : '';
        const specProc = idxSpec !== -1 ? (cells[idxSpec] || '').trim() : '';
        // [팀 피드백] TC A급 유니트는 조달구분 F + 특별조달 30 인 것만 대상
        if (isUnitA && classifyDivision(material, matDesc, serial) === 'TC' && !(procType === 'F' && specProc === '30')) return;
        records.push({
            plant,
            serial,
            soOrder,
            order,
            prodMonth,
            material,
            matDesc,
            component: comp,
            compDesc: cells[idxCompDesc] || '',
            qty,
            unit: cells[idxUnit] || '',
            wareCtrl,
            wareCtrlDesc,
            sortStr,
            isUnitA,
            mrpCtrl,
            partClass: classifyPart(isUnitA, mrpCtrl),
            division: classifyDivision(material, matDesc, serial),
            prodVer,
            invManagerName,
            invManagerCode,
            invManager
        });
    });
    return records;
}

function getSnapshotDir(snapshotId) {
    if (!snapshotId || snapshotId === 'current') return __dirname;
    return path.join(HISTORY_DIR, snapshotId);
}

function loadComponentDataset(snapshotId) {
    const dir = getSnapshotDir(snapshotId);
    const f1840 = path.join(dir, 'sap_component_1840.mhtml');
    const f1842 = path.join(dir, 'sap_component_1842.mhtml');
    const plan1840 = path.join(dir, 'sap_1840.mhtml');
    const plan1842 = path.join(dir, 'sap_1842.mhtml');

    const mtimeSig = [f1840, f1842, plan1840, plan1842].map(p => sapFileMtime(p)).join('_');

    // v4: 1840 남산 자체 라인 A급 유니트 포함
    const memKey = `v8:${snapshotId}:${mtimeSig}`;
    if (sapDiffMemoryCache.has(memKey)) {
        return sapDiffMemoryCache.get(memKey);
    }

    const safeSnapId = String(snapshotId || 'current').replace(/[^a-zA-Z0-9_-]/g, '_');
    const diskDiffCachePath = path.join(SAP_CACHE_DIR, `diff_v8_${safeSnapId}.cache.json`);
    if (fs.existsSync(diskDiffCachePath)) {
        try {
            const cachedDisk = JSON.parse(fs.readFileSync(diskDiffCachePath, 'utf8'));
            if (cachedDisk && cachedDisk.mtimeSig === mtimeSig && Array.isArray(cachedDisk.records)) {
                sapDiffMemoryCache.set(memKey, cachedDisk.records);
                return cachedDisk.records;
            }
        } catch (e) {}
    }

    const pData1840 = parsePlanMhtml(plan1840);
    const pData1842 = parsePlanMhtml(plan1842);

    const records = [];
    if (resolveSapPath(f1840)) records.push(...parseComponentMhtml(f1840, pData1840));
    if (resolveSapPath(f1842)) records.push(...parseComponentMhtml(f1842, pData1842));

    try {
        fs.writeFileSync(diskDiffCachePath, JSON.stringify({ mtimeSig, records }), 'utf8');
    } catch (e) {}
    sapDiffMemoryCache.set(memKey, records);
    return records;
}

// 데이터 수집 시각(= SAP 파일 기록 시각) 표기. 스냅샷 '보관 시각'과 구분하기 위해 사용
function fmtDataTime(ms) {
    if (!ms) return '';
    const d = new Date(ms);
    const pad = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

// 현재(라이브) 데이터의 수집 시각: 4개 SAP 파일 중 가장 늦은 기록 시각
// 메일 공지: SAP 데이터가 전날보다 오래된 경우(주말·휴일 다음 날 등) 데이터 기준 시각을 알림
function buildDataBasisNoticeHtml(now = new Date()) {
    const at = getCurrentDataAt();
    if (!at) return '';
    const d = new Date(at);
    const dayStart = x => new Date(x.getFullYear(), x.getMonth(), x.getDate()).getTime();
    const gapDays = Math.round((dayStart(now) - dayStart(d)) / 86400000);
    if (gapDays < 2) return '';
    const wd = ['일', '월', '화', '수', '목', '금', '토'][d.getDay()];
    const hm = `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
    const why = (now.getDay() === 1 && gapDays <= 3) ? '주말 동안에는 SAP 동기화와 메일 발송이 없어' : '최근 SAP 동기화가 없어';
    return `<div style="font-family:'Malgun Gothic','맑은 고딕',sans-serif; background:#eff6ff; color:#1e3a8a; border:1px solid #bfdbfe; padding:8px 12px; border-radius:6px; margin-bottom:12px; font-size:10pt;">📅 <b>공지</b> · ${why}, 이 메일은 <b>${d.getMonth() + 1}/${d.getDate()}(${wd}) ${hm} SAP 동기화 데이터</b> 기준입니다. 그 이후 SAP 변경분은 다음 동기화 때 반영됩니다.</div>`;
}

function getCurrentDataAt() {
    const base = process.pkg ? path.dirname(process.execPath) : __dirname;
    return Math.max(0, ...['sap_1840.mhtml', 'sap_1842.mhtml', 'sap_component_1840.mhtml', 'sap_component_1842.mhtml']
        .map(f => sapFileMtime(path.join(base, f))));
}

function getSnapshotList() {
    const curAt = getCurrentDataAt();
    const list = [
        {
            id: 'current',
            title: curAt ? `최신 데이터 (${fmtDataTime(curAt)} 수집)` : '현재 수집 데이터 (최신 Live)',
            timestamp: Date.now(),
            dataAt: curAt,
            isCurrent: true
        }
    ];
    if (fs.existsSync(HISTORY_DIR)) {
        const dirs = fs.readdirSync(HISTORY_DIR).filter(d => {
            const full = path.join(HISTORY_DIR, d);
            return fs.statSync(full).isDirectory();
        });
        dirs.forEach(d => {
            const metaPath = path.join(HISTORY_DIR, d, 'metadata.json');
            if (fs.existsSync(metaPath)) {
                try {
                    const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8'));
                    // 스냅샷 제목은 '데이터 수집 시각' 기준 (보관 시각은 동기화를 다시 돌린 시각이라 혼동됨)
                    const dataAt = Math.max(0, ...Object.values(meta.fileStats || {}).map(s => new Date(s.mtime).getTime() || 0));
                    list.push({
                        id: meta.id || d,
                        title: dataAt ? `${fmtDataTime(dataAt)} 수집 데이터` : (meta.title || d),
                        timestamp: meta.timestamp || 0,
                        dataAt,
                        archivedTitle: meta.title || d,
                        createdAt: meta.createdAt || ''
                    });
                } catch (e) {
                    list.push({ id: d, title: d, timestamp: 0 });
                }
            } else {
                list.push({ id: d, title: d, timestamp: 0 });
            }
        });
    }
    return list.sort((a, b) => {
        if (a.id === 'current') return -1;
        if (b.id === 'current') return 1;
        return (b.timestamp || 0) - (a.timestamp || 0);
    });
}

function scoreComponentSimilarity(delItem, newItem) {
    const compA = (delItem.component || '').trim().toUpperCase();
    const compB = (newItem.component || '').trim().toUpperCase();
    const prefixA = compA.split('-')[0];
    const prefixB = compB.split('-')[0];
    const samePrefix = prefixA && prefixA.length >= 4 && prefixA === prefixB;

    const descA = (delItem.compDesc || '').trim().toUpperCase();
    const descB = (newItem.compDesc || '').trim().toUpperCase();
    const mainA = descA.split(/[;,]/)[0].trim();
    const mainB = descB.split(/[;,]/)[0].trim();
    const subA = descA.split(/[;,]/).slice(1).join(' ').trim();
    const subB = descB.split(/[;,]/).slice(1).join(' ').trim();

    // Check directional/positional conflicts (e.g., LEFT vs RIGHT, UP vs BOTTOM, UPPER vs LOWER)
    const hasDirConflict = (a, b, w1, w2) => {
        const re1 = new RegExp(`\\b${w1}\\b`);
        const re2 = new RegExp(`\\b${w2}\\b`);
        return (re1.test(a) && re2.test(b)) || (re2.test(a) && re1.test(b));
    };
    if (
        hasDirConflict(descA, descB, 'LEFT', 'RIGHT') ||
        hasDirConflict(descA, descB, 'LH', 'RH') ||
        hasDirConflict(descA, descB, 'UP', 'BOTTOM') ||
        hasDirConflict(descA, descB, 'UPPER', 'LOWER') ||
        hasDirConflict(descA, descB, 'FRONT', 'REAR')
    ) {
        return -100;
    }

    let score = 0;
    if (descA && descA === descB) {
        score += 200;
    } else if (descA && descB && (descA.startsWith(descB) || descB.startsWith(descA))) {
        score += 150;
    }

    if (mainA && mainA === mainB) {
        score += 70;
    } else if (mainA && mainB && (mainA.includes(mainB) || mainB.includes(mainA))) {
        score += 40;
    }

    if (samePrefix) {
        score += 50;
    }

    const tokensA = subA.split(/[\s_(),/&;-]+/).filter(Boolean);
    const tokensB = subB.split(/[\s_(),/&;-]+/).filter(Boolean);
    const usedB = new Set();
    for (const tA of tokensA) {
        for (let j = 0; j < tokensB.length; j++) {
            if (usedB.has(j)) continue;
            const tB = tokensB[j];
            if (tA === tB) {
                score += 25;
                usedB.add(j);
                break;
            } else if (tA.length >= 3 && tB.length >= 3 && (tA.includes(tB) || tB.includes(tA))) {
                score += 20;
                usedB.add(j);
                break;
            }
        }
    }

    return score;
}

function pairComponentReplacements(changes) {
    // Group by machine (plant + serial, or plant + order if serial is absent)
    const groups = new Map();
    changes.forEach((c, idx) => {
        const validSo = (c.soOrder && c.soOrder !== '0' && c.soOrder !== '-') ? c.soOrder : '';
        const machineKey = `${c.plant || ''}|${c.serial || c.order || validSo || c.matDesc || idx}`;
        if (!groups.has(machineKey)) {
            groups.set(machineKey, []);
        }
        groups.get(machineKey).push(c);
    });

    const groupedChanges = [];

    for (const [, items] of groups) {
        const deletedList = items.filter(i => i.changeType === 'DELETED');
        const newList = items.filter(i => i.changeType === 'NEW');
        const qtyList = items.filter(i => i.changeType === 'QTY_CHANGE');

        const candidatePairs = [];
        deletedList.forEach((delItem, dIdx) => {
            newList.forEach((newItem, nIdx) => {
                const score = scoreComponentSimilarity(delItem, newItem);
                if (score >= 70) {
                    candidatePairs.push({ dIdx, nIdx, score });
                }
            });
        });

        // Sort candidate pairs by score descending for greedy best-first 1:1 matching
        candidatePairs.sort((a, b) => b.score - a.score);

        const matchedDel = new Set();
        const matchedNew = new Set();
        const machineResults = [];

        for (const pair of candidatePairs) {
            if (matchedDel.has(pair.dIdx) || matchedNew.has(pair.nIdx)) continue;
            matchedDel.add(pair.dIdx);
            matchedNew.add(pair.nIdx);

            const delItem = deletedList[pair.dIdx];
            const newItem = newList[pair.nIdx];
            machineResults.push({
                changeType: 'REPLACED',
                plant: newItem.plant || delItem.plant,
                soOrder: newItem.soOrder || delItem.soOrder,
                serial: newItem.serial || delItem.serial,
                order: newItem.order || delItem.order,
                prodMonth: newItem.prodMonth || delItem.prodMonth,
                material: newItem.material || delItem.material,
                matDesc: newItem.matDesc || delItem.matDesc,
                oldComponent: delItem.component,
                component: newItem.component,
                oldCompDesc: delItem.compDesc,
                compDesc: newItem.compDesc,
                unit: newItem.unit || delItem.unit,
                wareCtrl: newItem.wareCtrl || delItem.wareCtrl || '',
                wareCtrlDesc: newItem.wareCtrlDesc || delItem.wareCtrlDesc || '',
                isUnitA: !!(newItem.isUnitA || delItem.isUnitA),
                partClass: newItem.partClass || delItem.partClass, division: newItem.division || delItem.division, mrpCtrl: newItem.mrpCtrl || delItem.mrpCtrl || '',
                oldInvManager: delItem.invManager || '',
                invManager: newItem.invManager || '',
                invManagerName: newItem.invManagerName || '',
                invManagerCode: newItem.invManagerCode || '',
                oldQty: delItem.oldQty,
                newQty: newItem.newQty,
                diffQty: newItem.newQty - delItem.oldQty,
                matchScore: pair.score
            });
        }

        // Add remaining unmatched NEW, DELETED, and QTY_CHANGE items for this machine
        newList.forEach((newItem, nIdx) => {
            if (!matchedNew.has(nIdx)) machineResults.push(newItem);
        });
        deletedList.forEach((delItem, dIdx) => {
            if (!matchedDel.has(dIdx)) machineResults.push(delItem);
        });
        qtyList.forEach(qItem => {
            machineResults.push(qItem);
        });

        // Sort items within the same machine: REPLACED first, then by compDesc
        const typeOrder = { REPLACED: 1, NEW: 2, DELETED: 3, QTY_CHANGE: 4 };
        machineResults.sort((a, b) => {
            const tDiff = (typeOrder[a.changeType] || 9) - (typeOrder[b.changeType] || 9);
            if (tDiff !== 0) return tDiff;
            return (a.compDesc || '').localeCompare(b.compDesc || '', 'ko');
        });

        groupedChanges.push(...machineResults);
    }

    // Sort all grouped changes by plant -> serial/order -> type -> compDesc
    groupedChanges.sort((a, b) => {
        if (a.plant !== b.plant) return (a.plant || '').localeCompare(b.plant || '');
        const aHasSerial = a.serial ? 0 : 1;
        const bHasSerial = b.serial ? 0 : 1;
        if (aHasSerial !== bHasSerial) return aHasSerial - bHasSerial;
        const keyA = a.serial || a.order || a.soOrder || '';
        const keyB = b.serial || b.order || b.soOrder || '';
        if (keyA !== keyB) return keyA.localeCompare(keyB, 'ko');
        return (a.compDesc || '').localeCompare(b.compDesc || '', 'ko');
    });

    return groupedChanges;
}

function calculateComponentDiff(recordsA, recordsB) {
    // [비교 단위 = 기계 1대] 시리얼, 없으면 오더번호. (예전에는 시리얼 없는 계획오더를 S/O 단위로 합산해
    // 같은 S/O에 기계가 추가되면 '수량 3→4'처럼 보이고 어떤 오더가 바뀌었는지 알 수 없었음)
    const orderToSerialAll = new Map();
    for (const r of [...recordsA, ...recordsB]) {
        if (r.order && r.serial && r.serial !== '-') orderToSerialAll.set(r.order, r.serial);
    }
    const serialOf = (r) => (r.serial && r.serial !== '-') ? r.serial : (orderToSerialAll.get(r.order) || '');
    const machineIdOf = (r) => {
        const s = serialOf(r);
        return `${r.plant || ''}|${s ? 'S:' + s : 'ORD:' + (r.order || r.soOrder || '')}`;
    };
    const getAffectedOrderKey = (r) => machineIdOf(r);

    const aggregate = (records) => {
        const map = new Map();
        for (const r of records) {
            const key = machineIdOf(r) + '|' + r.component;
            if (!map.has(key)) {
                map.set(key, { ...r, serial: serialOf(r), qty: 0 });
            }
            map.get(key).qty += r.qty;
        }
        return map;
    };

    const mapA = aggregate(recordsA);
    const mapB = aggregate(recordsB);

    const changes = [];
    const ordersAffected = new Set();

    // Check items in B
    for (const [key, itemB] of mapB) {
        if (!mapA.has(key)) {
            changes.push({
                changeType: 'NEW',
                plant: itemB.plant,
                soOrder: itemB.soOrder,
                serial: itemB.serial,
                order: itemB.order,
                prodMonth: itemB.prodMonth,
                material: itemB.material,
                matDesc: itemB.matDesc,
                component: itemB.component,
                compDesc: itemB.compDesc,
                unit: itemB.unit,
                wareCtrl: itemB.wareCtrl || '',
                wareCtrlDesc: itemB.wareCtrlDesc || '',
                isUnitA: !!itemB.isUnitA,
                partClass: itemB.partClass, division: itemB.division, mrpCtrl: itemB.mrpCtrl || '',
                invManager: itemB.invManager || '',
                invManagerName: itemB.invManagerName || '',
                invManagerCode: itemB.invManagerCode || '',
                oldQty: 0,
                newQty: itemB.qty,
                diffQty: itemB.qty
            });
            ordersAffected.add(getAffectedOrderKey(itemB));
        } else {
            const itemA = mapA.get(key);
            if (Math.abs(itemA.qty - itemB.qty) > 0.0001) {
                const diff = itemB.qty - itemA.qty;
                changes.push({
                    changeType: 'QTY_CHANGE',
                    plant: itemB.plant,
                    soOrder: itemB.soOrder,
                    serial: itemB.serial,
                    order: itemB.order,
                    prodMonth: itemB.prodMonth,
                    material: itemB.material,
                    matDesc: itemB.matDesc,
                    component: itemB.component,
                    compDesc: itemB.compDesc,
                    unit: itemB.unit,
                    wareCtrl: itemB.wareCtrl || itemA.wareCtrl || '',
                    wareCtrlDesc: itemB.wareCtrlDesc || itemA.wareCtrlDesc || '',
                    isUnitA: !!(itemB.isUnitA || itemA.isUnitA),
                    partClass: itemB.partClass || itemA.partClass, division: itemB.division || itemA.division, mrpCtrl: itemB.mrpCtrl || itemA.mrpCtrl || '',
                    invManager: itemB.invManager || itemA.invManager || '',
                    invManagerName: itemB.invManagerName || itemA.invManagerName || '',
                    invManagerCode: itemB.invManagerCode || itemA.invManagerCode || '',
                    oldQty: itemA.qty,
                    newQty: itemB.qty,
                    diffQty: diff
                });
                ordersAffected.add(getAffectedOrderKey(itemB));
            }
        }
    }

    // Check items deleted from A
    for (const [key, itemA] of mapA) {
        if (!mapB.has(key)) {
            changes.push({
                changeType: 'DELETED',
                plant: itemA.plant,
                soOrder: itemA.soOrder,
                serial: itemA.serial,
                order: itemA.order,
                prodMonth: itemA.prodMonth,
                material: itemA.material,
                matDesc: itemA.matDesc,
                component: itemA.component,
                compDesc: itemA.compDesc,
                unit: itemA.unit,
                wareCtrl: itemA.wareCtrl || '',
                wareCtrlDesc: itemA.wareCtrlDesc || '',
                isUnitA: !!itemA.isUnitA,
                partClass: itemA.partClass, division: itemA.division, mrpCtrl: itemA.mrpCtrl || '',
                invManager: itemA.invManager || '',
                invManagerName: itemA.invManagerName || '',
                invManagerCode: itemA.invManagerCode || '',
                oldQty: itemA.qty,
                newQty: 0,
                diffQty: -itemA.qty
            });
            ordersAffected.add(getAffectedOrderKey(itemA));
        }
    }

    // Also collect all active components in recordsB (current target dataset) that have NO Inv.Manager registered (초도품 / 담당자 미등록)
    const unregMap = new Map();
    for (const r of recordsB) {
        if (!r.invManager) {
            const uKey = machineIdOf(r) + '|' + r.component;
            if (!unregMap.has(uKey)) {
                unregMap.set(uKey, {
                    changeType: 'UNREGISTERED_ALL',
                    plant: r.plant,
                    partClass: r.partClass,
                    division: r.division,
                    isUnitA: !!r.isUnitA,
                    soOrder: r.soOrder,
                    serial: r.serial,
                    order: r.order,
                    prodMonth: r.prodMonth,
                    material: r.material,
                    matDesc: r.matDesc,
                    component: r.component,
                    compDesc: r.compDesc,
                    unit: r.unit,
                    invManager: '',
                    oldQty: 0,
                    newQty: r.qty,
                    diffQty: r.qty
                });
            } else {
                unregMap.get(uKey).newQty += r.qty;
                unregMap.get(uKey).diffQty += r.qty;
            }
        }
    }
    const unregisteredAll = Array.from(unregMap.values()).sort((a, b) => {
        if (a.plant !== b.plant) return (a.plant || '').localeCompare(b.plant || '');
        const aHasSerial = a.serial ? 0 : 1;
        const bHasSerial = b.serial ? 0 : 1;
        if (aHasSerial !== bHasSerial) return aHasSerial - bHasSerial;
        const keyA = a.serial || a.order || a.soOrder || '';
        const keyB = b.serial || b.order || b.soOrder || '';
        if (keyA !== keyB) return keyA.localeCompare(keyB, 'ko');
        return (a.compDesc || '').localeCompare(b.compDesc || '', 'ko');
    });
    const uniqueUnregisteredParts = new Set(unregisteredAll.map(u => u.component)).size;

    // ------------------------------------------------------------------
    // [설변 / 오더 유입·종료 분리]
    // 같은 기계(시리얼, 없으면 오더번호)가 이전/최신 양쪽에 모두 있을 때만 설계변경 비교 대상.
    // 최신에만 있는 기계 = 신규 오더 유입, 이전에만 있는 기계 = 오더 종료/조회기간 이탈 → 기계 단위 요약
    // ------------------------------------------------------------------
    const machinesA = new Set(recordsA.map(machineIdOf));
    const machinesB = new Set(recordsB.map(machineIdOf));

    const summarizeMachines = (records, onlyIn, otherSet, flowType) => {
        const map = new Map();
        for (const r of records) {
            const id = machineIdOf(r);
            if (otherSet.has(id)) continue;
            if (!map.has(id)) {
                map.set(id, {
                    changeType: flowType,
                    plant: r.plant,
                    serial: (r.serial && r.serial !== '-') ? r.serial : (orderToSerialAll.get(r.order) || ''),
                    soOrder: r.soOrder,
                    order: r.order,
                    prodMonth: r.prodMonth,
                    material: r.material,
                    matDesc: r.matDesc,
                    division: r.division,
                    _parts: new Set(),
                    _unitA: new Set(),
                    _unreg: new Set()
                });
            }
            const m = map.get(id);
            m._parts.add(r.component);
            if (r.isUnitA) m._unitA.add(r.component);
            if (!r.invManager) m._unreg.add(r.component);
        }
        return Array.from(map.values()).map(m => {
            const partCount = m._parts.size;
            const unitACount = m._unitA.size;
            const out = {
                ...m,
                component: `부품 ${partCount}종`,
                compDesc: flowType === 'ORDER_NEW'
                    ? `신규 오더 유입 · 사내가공품 ${partCount - unitACount}종${unitACount ? ` · A급 ${unitACount}종` : ''}`
                    : `오더 종료/조회기간 이탈 · 사내가공품 ${partCount - unitACount}종${unitACount ? ` · A급 ${unitACount}종` : ''}`,
                partCount,
                unitACount,
                unregisteredCount: m._unreg.size,
                invManager: 'n/a',
                oldQty: flowType === 'ORDER_REMOVED' ? partCount : 0,
                newQty: flowType === 'ORDER_NEW' ? partCount : 0,
                diffQty: flowType === 'ORDER_NEW' ? partCount : -partCount
            };
            delete out._parts; delete out._unitA; delete out._unreg;
            return out;
        }).sort((a, b) => (a.plant || '').localeCompare(b.plant || '') || String(a.prodMonth).localeCompare(String(b.prodMonth)) || (a.serial || a.order || '').localeCompare(b.serial || b.order || ''));
    };
    const newOrders = summarizeMachines(recordsB, 'B', machinesA, 'ORDER_NEW');
    const removedOrders = summarizeMachines(recordsA, 'A', machinesB, 'ORDER_REMOVED');

    const allChangesCount = changes.length;
    const engChanges = changes.filter(c => machinesA.has(machineIdOf(c)) && machinesB.has(machineIdOf(c)));
    changes.length = 0;
    changes.push(...engChanges);
    ordersAffected.clear();
    changes.forEach(c => ordersAffected.add(getAffectedOrderKey(c)));

    // Sort raw changes by plant -> serial/order -> compDesc so even ungrouped view stays organized by machine
    changes.sort((a, b) => {
        if (a.plant !== b.plant) return (a.plant || '').localeCompare(b.plant || '');
        const aHasSerial = a.serial ? 0 : 1;
        const bHasSerial = b.serial ? 0 : 1;
        if (aHasSerial !== bHasSerial) return aHasSerial - bHasSerial;
        const keyA = a.serial || a.order || a.soOrder || '';
        const keyB = b.serial || b.order || b.soOrder || '';
        if (keyA !== keyB) return keyA.localeCompare(keyB, 'ko');
        return (a.compDesc || '').localeCompare(b.compDesc || '', 'ko');
    });

    const groupedChanges = pairComponentReplacements(changes);
    const totalReplaced = groupedChanges.filter(c => c.changeType === 'REPLACED').length;
    const totalPureNew = groupedChanges.filter(c => c.changeType === 'NEW').length;
    const totalPureDeleted = groupedChanges.filter(c => c.changeType === 'DELETED').length;
    const totalDiffUnregistered = groupedChanges.filter(c => c.changeType !== 'DELETED' && !c.invManager).length;

    const summary = {
        totalReplaced,
        totalPureNew,
        totalPureDeleted,
        totalNew: changes.filter(c => c.changeType === 'NEW').length,
        totalDeleted: changes.filter(c => c.changeType === 'DELETED').length,
        totalQtyChanged: changes.filter(c => c.changeType === 'QTY_CHANGE').length,
        totalOrdersAffected: ordersAffected.size,
        totalChanges: changes.length,
        totalGroupedChanges: groupedChanges.length,
        totalDiffUnregistered,
        totalAllUnregisteredRows: unregisteredAll.length,
        uniqueUnregisteredParts,
        // 오더 유입/종료 (설변 비교에서 제외, 기계 단위 요약)
        totalNewOrders: newOrders.length,
        totalRemovedOrders: removedOrders.length,
        newOrderParts: newOrders.reduce((s, m) => s + m.partCount, 0),
        removedOrderParts: removedOrders.reduce((s, m) => s + m.partCount, 0),
        rawChangesBeforeSplit: allChangesCount
    };

    return { summary, changes, groupedChanges, unregisteredAll, orderFlow: [...newOrders, ...removedOrders] };
}

app.get('/api/sap-diff/history', (req, res) => {
    try {
        const list = getSnapshotList();
        res.json({ success: true, snapshots: list });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

app.post('/api/sap-diff/compare', (req, res) => {
    try {
        const snapshots = getSnapshotList();
        let targetId = req.body.targetId || 'current';
        let baseId = req.body.baseId;

        if (!baseId) {
            const prev = snapshots.find(s => s.id !== targetId);
            baseId = prev ? prev.id : targetId;
        }

        const baseTitle = (snapshots.find(s => s.id === baseId) || {}).title || baseId;
        const targetTitle = (snapshots.find(s => s.id === targetId) || {}).title || targetId;

        const baseRecords = loadComponentDataset(baseId);
        const targetRecords = loadComponentDataset(targetId);

        const diffResult = calculateComponentDiff(baseRecords, targetRecords);
        const sentHist = loadSentHistory();

        // 변동이 수만 건이면 응답이 수십 MB가 되므로 gzip 압축 전송
        const jsonBuf = Buffer.from(JSON.stringify({
            success: true,
            baseId,
            baseTitle,
            targetId,
            targetTitle,
            summary: diffResult.summary,
            changes: annotateSentHistory(diffResult.changes, sentHist),
            groupedChanges: annotateSentHistory(diffResult.groupedChanges, sentHist),
            unregisteredAll: diffResult.unregisteredAll,
            orderFlow: diffResult.orderFlow
        }), 'utf8');
        const gzipBuf = (req.headers['accept-encoding'] || '').includes('gzip') ? zlib.gzipSync(jsonBuf) : null;
        sendCompressedJson(req, res, jsonBuf, gzipBuf);
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

function buildDiffExcelBuffer(changes, options = {}) {
    const showSentCol = options.showSentCol !== false && changes.some(c => c.previouslySentAt !== undefined);
    const DIV_ORDER = { MC: 0, TC: 1, '기타': 2 };
    const CLS_ORDER = { '가공품': 0, '유니트': 1, 'A급': 2, '기타': 3 };
    const PLANT_ORDER = { '1840': 0, '1842': 1 };
    const sorted = changes.map((c, i) => ({ c, i })).sort((a, b) =>
        ((PLANT_ORDER[a.c.plant] ?? 9) - (PLANT_ORDER[b.c.plant] ?? 9)) ||
        ((DIV_ORDER[a.c.division] ?? 9) - (DIV_ORDER[b.c.division] ?? 9)) ||
        ((CLS_ORDER[a.c.partClass] ?? 9) - (CLS_ORDER[b.c.partClass] ?? 9)) ||
        ((CHANGE_TYPE_ORDER[a.c.changeType] ?? 9) - (CHANGE_TYPE_ORDER[b.c.changeType] ?? 9)) || (a.i - b.i)).map(x => x.c);
    const rows = sorted.map(c => {
        const row = {
            '변동유형': ({
                REPLACED: '품번변경(설변교체)', UNREGISTERED_ALL: '초도/담당자미등록', NEW: '신규 투입',
                DELETED: '삭제/제외', QTY_CHANGE: '소요량 변동',
                ORDER_NEW: '신규 오더 유입(설변 아님)', ORDER_REMOVED: '오더 종료/조회기간 이탈(설변 아님)'
            })[c.changeType] || c.changeType,
        };
        if (showSentCol) {
            row['발송이력'] = c.previouslySentAt ? `기발송 (${new Date(c.previouslySentAt).getMonth() + 1}/${new Date(c.previouslySentAt).getDate()})` : 'NEW';
        }
        Object.assign(row, {
            '구분(MC/TC)': c.division || '-',
            '자재 구분': ({ '가공품': '가공품 (P04)', '유니트': '유니트 (P03)', 'A급': 'A급 유니트 (' + (c.wareCtrl || 'PS/PZ') + ')' })[c.partClass] || (c.isUnitA ? 'A급 유니트' : `기타 (MRP ${c.mrpCtrl || '-'} · 창고 ${c.wareCtrl || '-'})`),
            '플랜트': c.plant === '1840' ? '1840 (남산)' : (c.plant === '1842' ? '1842 (성주)' : c.plant),
            'S/O번호': (c.soOrder && c.soOrder !== '0') ? c.soOrder : '-',
            '호기(시리얼)': c.serial || '-',
            '계획오더': c.order || '-',
            '생산월': c.prodMonth || '-',
            '모품번(기종)': c.material || '-',
            '기종내역': c.matDesc || '-',
            '이전 가공품번': c.changeType === 'REPLACED' ? (c.oldComponent || '') : (c.changeType === 'DELETED' ? c.component : '-'),
            '변경/최신 가공품번': c.changeType === 'DELETED' ? '-' : (c.component || ''),
            '가공품명(Comp.Desc)': c.changeType === 'REPLACED' && c.oldCompDesc && c.oldCompDesc !== c.compDesc
                ? `${c.compDesc} (이전: ${c.oldCompDesc})`
                : (c.compDesc || ''),
            '담당자(Inv.Manager)': c.invManager || '🚨 미등록',
            '이전품번 담당자': c.oldInvManager || '-',
            '단위': c.unit || '',
            '이전 소요량': c.oldQty,
            '최신 소요량': c.newQty,
            '소요량 차이(+/-)': c.diffQty
        });
        return row;
    });

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(rows);
    const cols = [
        { wch: 16 }
    ];
    if (showSentCol) cols.push({ wch: 14 });
    cols.push(
        { wch: 11 }, { wch: 18 },
        { wch: 14 }, { wch: 12 }, { wch: 16 },
        { wch: 14 }, { wch: 10 }, { wch: 14 }, { wch: 28 },
        { wch: 18 }, { wch: 18 }, { wch: 32 }, { wch: 16 },
        { wch: 16 }, { wch: 8 }, { wch: 12 }, { wch: 12 }, { wch: 14 }
    );
    ws['!cols'] = cols;
    // 첫 줄에 필터 버튼(▼): 변동유형·구분(MC/TC)·자재 구분 등으로 바로 걸러 보기
    if (ws['!ref']) ws['!autofilter'] = { ref: ws['!ref'] };
    XLSX.utils.book_append_sheet(wb, ws, 'ERP설변_가공품변동');

    // 설변 비교에서 제외한 오더 유입/종료 (기계 단위 요약)
    if (Array.isArray(options.orderFlow) && options.orderFlow.length > 0) {
        const flowRows = options.orderFlow.map(m => ({
            '구분': m.changeType === 'ORDER_NEW' ? '신규 오더 유입' : '오더 종료/조회기간 이탈',
            'MC/TC': m.division || '-',
            '플랜트': m.plant === '1840' ? '1840 (남산)' : (m.plant === '1842' ? '1842 (성주)' : m.plant),
            '생산월': m.prodMonth || '-',
            '호기(시리얼)': m.serial || '-',
            'S/O번호': (m.soOrder && m.soOrder !== '0') ? m.soOrder : '-',
            '오더': m.order || '-',
            '모품번(기종)': m.material || '-',
            '기종내역': m.matDesc || '-',
            '부품 종수': m.partCount || 0,
            'A급 유니트 종수': m.unitACount || 0,
            '담당자 미등록 종수': m.unregisteredCount || 0
        }));
        const wsFlow = XLSX.utils.json_to_sheet(flowRows);
        if (wsFlow['!ref']) wsFlow['!autofilter'] = { ref: wsFlow['!ref'] };
        wsFlow['!cols'] = [{ wch: 20 }, { wch: 8 }, { wch: 13 }, { wch: 10 }, { wch: 16 }, { wch: 13 }, { wch: 14 }, { wch: 22 }, { wch: 34 }, { wch: 10 }, { wch: 14 }, { wch: 16 }];
        XLSX.utils.book_append_sheet(wb, wsFlow, '오더 유입·종료');
    }
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

app.post('/api/sap-diff/export-excel', (req, res) => {
    try {
        const { changes } = req.body;
        if (!Array.isArray(changes)) {
            return res.status(400).send('Invalid changes data');
        }
        const buf = buildDiffExcelBuffer(changes);
        const dateStr = new Date().toISOString().slice(0, 10).replace(/-/g, '');
        const filename = `ERP_Component_Changes_${dateStr}.xlsx`;

        res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.send(buf);
    } catch (e) {
        res.status(500).send(e.message);
    }
});

// ==========================================
// SAP 설변/가공품 변동 내역 Outlook 자동 메일 발송 시스템
// ==========================================
const DEFAULT_SCHEDULE_CONFIG = {
    enabled: false,        // 매일 아침 예약 발송 (기본 OFF)
    time: '07:00',         // 메일 발송 시각
    syncBefore: false,     // 발송 전에 SAP 동기화 실행 여부. SAP는 3시간 무사용 시 로그아웃되므로 기본은
                           // '퇴근 전 수동 동기화 → 다음 날 아침 그 데이터로 발송' 방식 (끄면 마지막 동기화 데이터 사용)
    leadMinutes: 25,       // 동기화 시작 = 발송 시각 - 25분 (평균 동기화 17~20분)
    weekdaysOnly: true     // 토/일 제외
};

const DEFAULT_DIFF_EMAIL_CONFIG = {
    autoAfterSync: false,  // 대시보드에서 동기화 완료 직후 자동 발송 (기본 OFF)
    testMode: true,        // 테스트 모드: 모든 메일을 테스트 수신자 1명에게만 발송, 기발송 이력 미기록
    testTo: 'junsic.choi@dncompany.com',
    to: '',                // 팀 수신자 (테스트 모드 OFF일 때만 사용)
    cc: '',
    adminTo: '',           // 보류/실패 알림 수신자 (비우면 테스트 수신자)
    sentMode: 'mark',      // 'mark' = 이미 보낸 항목 표시, 'exclude' = 이미 보낸 항목 제외, 'none' = 구분 안 함
    maxBodyRows: 150,      // 메일 본문 최대 표시 건수 (전체는 첨부 엑셀)
    holdThreshold: 800,    // 설변 건수가 이 값을 넘으면 팀 발송 보류 + 관리자 알림
    failureAlert: true,    // 예약 실행 중 동기화/발송 실패 시 관리자 알림
    schedule: { ...DEFAULT_SCHEDULE_CONFIG },
    lastSentAt: null,
    lastSentStatus: '',
    lastScheduleRunDate: null,
    lastScheduleStatus: ''
};

// ---- 메일 기발송 이력 관리 (항목별 서명 기반) ----
const SENT_HISTORY_PATH = path.join(SAP_CACHE_DIR, 'sent_diff_history.json');
const SENT_HISTORY_RETENTION_DAYS = 90;

function getDiffItemSignature(c) {
    const machine = c.serial || c.order || ((c.soOrder && c.soOrder !== '0' && c.soOrder !== '-') ? c.soOrder : '') || '';
    const oldComp = c.changeType === 'REPLACED' ? (c.oldComponent || '') : (c.changeType === 'DELETED' ? (c.component || '') : '');
    const newComp = c.changeType === 'DELETED' ? '' : (c.component || '');
    const qtyPart = c.changeType === 'QTY_CHANGE' ? `${c.oldQty}->${c.newQty}` : '';
    return [c.changeType, c.plant || '', machine, oldComp, newComp, qtyPart].join('|');
}

function loadSentHistory() {
    try {
        if (fs.existsSync(SENT_HISTORY_PATH)) {
            const data = JSON.parse(fs.readFileSync(SENT_HISTORY_PATH, 'utf8'));
            if (data && typeof data === 'object') return data;
        }
    } catch (e) {}
    return {};
}

function saveSentHistory(history) {
    try {
        const cutoff = Date.now() - SENT_HISTORY_RETENTION_DAYS * 24 * 3600 * 1000;
        const pruned = {};
        Object.entries(history).forEach(([k, v]) => {
            const t = v && v.firstSentAt ? new Date(v.firstSentAt).getTime() : 0;
            if (t >= cutoff) pruned[k] = v;
        });
        fs.writeFileSync(SENT_HISTORY_PATH, JSON.stringify(pruned, null, 2), 'utf8');
    } catch (e) {
        console.error('[SAP Diff Email] Failed to save sent history:', e.message);
    }
}

function annotateSentHistory(list, history) {
    const hist = history || loadSentHistory();
    return (list || []).map(c => {
        const rec = hist[getDiffItemSignature(c)];
        if (rec) {
            return { ...c, previouslySentAt: rec.firstSentAt, sentCount: rec.sentCount || 1 };
        }
        return { ...c, previouslySentAt: null, sentCount: 0 };
    });
}

function getDiffEmailConfig() {
    try {
        const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
        const prefPath = path.join(uploadDir, 'preferences.json');
        if (fs.existsSync(prefPath)) {
            const pref = JSON.parse(fs.readFileSync(prefPath, 'utf8')) || {};
            if (pref.diffEmailConfig) {
                const saved = { ...pref.diffEmailConfig };
                // 구 설정 이관: enabled → autoAfterSync, 기존 수신자(to)는 팀 수신자로 유지
                if (saved.autoAfterSync === undefined && saved.enabled !== undefined) saved.autoAfterSync = !!saved.enabled;
                delete saved.enabled;
                return {
                    ...DEFAULT_DIFF_EMAIL_CONFIG,
                    ...saved,
                    schedule: { ...DEFAULT_SCHEDULE_CONFIG, ...(saved.schedule || {}) }
                };
            }
        }
    } catch (e) {}
    return { ...DEFAULT_DIFF_EMAIL_CONFIG };
}

function saveDiffEmailConfig(patch) {
    const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
    const prefPath = path.join(uploadDir, 'preferences.json');
    let existing = {};
    if (fs.existsSync(prefPath)) {
        try { existing = JSON.parse(fs.readFileSync(prefPath, 'utf8')) || {}; } catch (e) {}
    }
    const current = getDiffEmailConfig();
    const merged = { ...current, ...(patch || {}) };
    if (patch && patch.schedule) merged.schedule = { ...current.schedule, ...patch.schedule };
    delete merged.enabled;
    existing.diffEmailConfig = merged;
    fs.writeFileSync(prefPath, JSON.stringify(existing, null, 2), 'utf8');
    return merged;
}

function escapeHtml(str) {
    return String(str ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function buildDiffEmailHtml(summary, groupedChanges, baseTitle, targetTitle, options = {}) {
    const sentMode = options.sentMode || 'mark';
    const showSentBadges = options.showSentBadges !== false && sentMode !== 'none';
    const now = new Date();
    const pad = n => String(n).padStart(2, '0');
    const nowStr = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}`;
    const fontStack = `'Pretendard','Noto Sans KR','Noto Sans CJK KR','LG Smart UI','Segoe UI','Apple SD Gothic Neo','Malgun Gothic',sans-serif`;
    const numFontStack = `'Segoe UI','Pretendard','Noto Sans KR','Malgun Gothic',sans-serif`;

    // 본문 표시 건수 제한: 사내 가공품 설변(품번변경 > 신규 > 삭제 > 수량) 우선, A급 유니트는 그 다음.
    // 고른 행은 원래 순서(호기별 묶음)를 유지하고, 전체 목록은 첨부 엑셀로 제공
    const totalRowsAll = groupedChanges.length;
    const maxBodyRows = options.maxBodyRows || totalRowsAll;
    const rowPriority = c => ({ '가공품': 0, '유니트': 10, 'A급': 20 }[c.partClass] ?? (c.isUnitA ? 20 : 30)) + ((CHANGE_TYPE_ORDER[c.changeType] ?? 4) + 1);
    const bodyList = totalRowsAll > maxBodyRows
        ? groupedChanges.map((c, i) => ({ c, i })).sort((a, b) => rowPriority(a.c) - rowPriority(b.c) || a.i - b.i)
            .slice(0, maxBodyRows).sort((a, b) => a.i - b.i).map(x => x.c)
        : groupedChanges;
    const flow = options.flowSummary || {};
    const testBanner = options.testMode
        ? `<tr><td style="padding:10px 30px; background-color:#fef3c7; color:#92400e; font-family:${fontStack}; font-size:10pt; font-weight:700;">🧪 테스트 발송입니다. (테스트 모드: 지정된 테스트 수신자에게만 발송되며 기발송 이력에 기록되지 않습니다)</td></tr>`
        : '';

    const renderRow = (c, idx) => {
        let badgeBg = '#ede9fe', badgeColor = '#5b21b6', badgeText = '품번변경';
        if (c.changeType === 'NEW') {
            badgeBg = '#d1fae5'; badgeColor = '#065f46'; badgeText = '신규투입';
        } else if (c.changeType === 'DELETED') {
            badgeBg = '#fee2e2'; badgeColor = '#991b1b'; badgeText = '삭제/제외';
        } else if (c.changeType === 'QTY_CHANGE') {
            badgeBg = '#fef3c7'; badgeColor = '#92400e'; badgeText = '수량변동';
        }

        const plantBadge = c.plant === '1840'
            ? `<span style="font-family:${fontStack}; color:#1d4ed8; font-weight:700; font-size:10pt;">1840 남산</span>`
            : (c.plant === '1842' ? `<span style="font-family:${fontStack}; color:#6d28d9; font-weight:700; font-size:10pt;">1842 성주</span>` : escapeHtml(c.plant || '-'));
        const monthSub = c.prodMonth ? `<div style="font-family:${numFontStack}; font-size:9pt; color:#64748b; margin-top:2px;">${escapeHtml(c.prodMonth)}</div>` : '';

        const serialMain = c.serial
            ? `<div style="font-family:${numFontStack}; font-weight:700; color:#0f172a; font-size:10pt; letter-spacing:0;">${escapeHtml(c.serial)}</div>`
            : `<div style="font-family:${fontStack}; color:#64748b; font-size:9.5pt;">호기 미지정</div>`;
        const orderOrSo = (c.soOrder && c.soOrder !== '0' && c.soOrder !== '-')
            ? `S/O ${escapeHtml(c.soOrder)}`
            : (c.order ? `오더 ${escapeHtml(c.order)}` : '');
        const orderSub = orderOrSo ? `<div style="font-family:${numFontStack}; font-size:9pt; color:#64748b; margin-top:2px;">${orderOrSo}</div>` : '';

        const matTitle = c.matDesc ? escapeHtml(c.matDesc) : escapeHtml(c.material || '-');
        const matSub = (c.material && c.material !== 'SEMI' && c.matDesc)
            ? `<div style="font-family:${numFontStack}; font-size:9pt; color:#64748b; margin-top:2px;">${escapeHtml(c.material)}</div>`
            : '';

        let partNumHtml = '';
        if (c.changeType === 'REPLACED') {
            partNumHtml = `
                <div style="font-family:${numFontStack}; font-size:9.5pt; color:#94a3b8; text-decoration:line-through;">${escapeHtml(c.oldComponent || '-')}</div>
                <div style="font-family:${numFontStack}; font-size:10.5pt; font-weight:700; color:#0f172a; margin-top:3px;">
                    <span style="color:#7c3aed; font-weight:700;">➔</span> <span style="background-color:#f5f3ff; color:#5b21b6; padding:2px 6px; font-weight:700;">${escapeHtml(c.component || '-')}</span>
                </div>`;
        } else if (c.changeType === 'DELETED') {
            partNumHtml = `<div style="font-family:${numFontStack}; font-size:10pt; font-weight:700; color:#dc2626; text-decoration:line-through;">${escapeHtml(c.component || '-')}</div>`;
        } else {
            partNumHtml = `<div style="font-family:${numFontStack}; font-size:10.5pt; font-weight:700; color:#0284c7;">${escapeHtml(c.component || '-')}</div>`;
        }

        const unitABadgeMail = c.isUnitA
            ? `<span style="font-family:${fontStack}; background:#fef3c7; color:#92400e; border:1px solid #fcd34d; padding:0 5px; border-radius:4px; font-size:8.5pt; font-weight:700; margin-right:4px;">A급 ${escapeHtml(c.wareCtrl || '')}</span>`
            : '';
        let partDescHtml = `<div style="font-family:${fontStack}; font-weight:600; color:#0f172a; font-size:10pt;">${unitABadgeMail}${escapeHtml(c.compDesc || '-')}</div>`;
        if (c.changeType === 'REPLACED' && c.oldCompDesc && c.oldCompDesc !== c.compDesc) {
            partDescHtml += `<div style="font-family:${fontStack}; font-size:9pt; color:#64748b; margin-top:3px;">이전 품명: ${escapeHtml(c.oldCompDesc)}</div>`;
        }

        const isUnreg = c.changeType !== 'DELETED' && !c.invManager;
        let invHtml = '';
        if (c.invManager) {
            invHtml = `<span style="font-family:${fontStack}; background-color:#eff6ff; color:#1d4ed8; padding:3px 9px; font-weight:700; font-size:9.5pt;">${escapeHtml(c.invManager)}</span>`;
            if (c.changeType === 'REPLACED' && c.oldInvManager && c.oldInvManager !== c.invManager) {
                invHtml += `<div style="font-family:${fontStack}; font-size:8.5pt; color:#64748b; margin-top:3px;">이전: ${escapeHtml(c.oldInvManager)}</div>`;
            }
        } else if (c.changeType === 'DELETED') {
            invHtml = `<span style="font-family:${fontStack}; color:#94a3b8; font-size:9.5pt;">${escapeHtml(c.oldInvManager || '-')}</span>`;
        } else {
            invHtml = `<span style="font-family:${fontStack}; background-color:#ffe4e6; color:#be123c; padding:3px 9px; font-weight:700; font-size:9.5pt;">미등록</span>`;
            if (c.oldInvManager) {
                invHtml += `<div style="font-family:${fontStack}; font-size:8.5pt; color:#b45309; font-weight:600; margin-top:4px;">이전담당: ${escapeHtml(c.oldInvManager)}</div>`;
            }
        }

        const oldQ = Number(c.oldQty || 0).toLocaleString();
        const newQ = Number(c.newQty || 0).toLocaleString();
        const diffNum = Number(c.diffQty || 0);
        const unitStr = c.unit ? ` ${escapeHtml(c.unit)}` : '';
        let qtySubHtml = '';
        if (c.changeType === 'REPLACED' && diffNum === 0) {
            qtySubHtml = `<span style="font-family:${fontStack}; color:#6d28d9; font-weight:700; font-size:9pt;">1:1 교체</span>`;
        } else if (diffNum > 0) {
            qtySubHtml = `<span style="font-family:${numFontStack}; color:#059669; font-weight:700; font-size:9pt;">+${diffNum.toLocaleString()}${unitStr}</span>`;
        } else if (diffNum < 0) {
            qtySubHtml = `<span style="font-family:${numFontStack}; color:#dc2626; font-weight:700; font-size:9pt;">${diffNum.toLocaleString()}${unitStr}</span>`;
        }

        const rowBg = isUnreg ? '#fff5f7' : (idx % 2 === 0 ? '#ffffff' : '#f8fafc');
        const sentBadgeHtml = c.previouslySentAt
            ? (() => {
                const sd = new Date(c.previouslySentAt);
                return `<div style="margin-top:5px;"><span style="font-family:${fontStack}; background-color:#f1f5f9; color:#64748b; border:1px solid #cbd5e1; padding:2px 6px; font-weight:600; font-size:8pt;">기발송 ${sd.getMonth() + 1}/${sd.getDate()}</span></div>`;
            })()
            : `<div style="margin-top:5px;"><span style="font-family:${fontStack}; background-color:#fef9c3; color:#a16207; padding:2px 6px; font-weight:700; font-size:8pt;">NEW</span></div>`;

        return `<tr style="background-color:${rowBg};">
            <td style="font-family:${fontStack}; padding:12px 10px; border-bottom:1px solid #e2e8f0; text-align:center; vertical-align:middle;">
                <span style="font-family:${fontStack}; background-color:${badgeBg}; color:${badgeColor}; padding:4px 9px; font-weight:700; font-size:9pt; display:inline-block;">${badgeText}</span>
                ${showSentBadges ? sentBadgeHtml : ''}
            </td>
            <td style="font-family:${fontStack}; padding:12px 10px; border-bottom:1px solid #e2e8f0; text-align:center; vertical-align:middle;">
                ${plantBadge}${monthSub}
            </td>
            <td style="font-family:${numFontStack}; padding:12px 10px; border-bottom:1px solid #e2e8f0; vertical-align:middle;">
                ${serialMain}${orderSub}
            </td>
            <td style="font-family:${numFontStack}; padding:12px 10px; border-bottom:1px solid #e2e8f0; vertical-align:middle; color:#1e293b; font-size:9.5pt;">
                <div style="font-weight:600;">${matTitle}</div>${matSub}
            </td>
            <td style="font-family:${numFontStack}; padding:12px 10px; border-bottom:1px solid #e2e8f0; vertical-align:middle;">
                ${partNumHtml}
            </td>
            <td style="font-family:${fontStack}; padding:12px 10px; border-bottom:1px solid #e2e8f0; vertical-align:middle;">
                ${partDescHtml}
            </td>
            <td style="font-family:${fontStack}; padding:12px 10px; border-bottom:1px solid #e2e8f0; text-align:center; vertical-align:middle;">
                ${invHtml}
            </td>
            <td style="font-family:${numFontStack}; padding:12px 12px; border-bottom:1px solid #e2e8f0; text-align:right; vertical-align:middle;">
                <div style="font-size:10pt; color:#334155;"><span style="color:#94a3b8;">${oldQ}</span> ➔ <b style="color:#0f172a;">${newQ}</b><span style="font-size:9pt; color:#64748b;">${unitStr}</span></div>
                <div style="margin-top:2px;">${qtySubHtml}</div>
            </td>
        </tr>`;
    };

    // [플랜트·구분별 묶음] 1840 남산 → 1842 성주, 그 안에서 MC → TC → 기타,
    // 다시 그 안에서 가공품(P04) → 유니트(P03) → A급 → 기타 순으로 머리줄과 함께 표시
    const PLANT_ORDER = { '1840': 0, '1842': 1 };
    const DIV_ORDER = { MC: 0, TC: 1, '기타': 2 };
    const CLS_ORDER = { '가공품': 0, '유니트': 1, 'A급': 2, '기타': 3 };
    const plantKeyOf = c => (c.plant === '1840' || c.plant === '1842') ? c.plant : (c.plant || '기타');
    const groupKeyOf = c => `${plantKeyOf(c)}|${c.division || '기타'}|${c.partClass || (c.isUnitA ? 'A급' : '기타')}`;
    const groupCounts = {};
    const plantCounts = {};
    groupedChanges.forEach(c => {
        const k = groupKeyOf(c); groupCounts[k] = (groupCounts[k] || 0) + 1;
        const p = plantKeyOf(c); plantCounts[p] = (plantCounts[p] || 0) + 1;
    });
    const orderedBody = bodyList.map((c, i) => ({ c, i })).sort((a, b) => {
        const [pa, da, ca] = groupKeyOf(a.c).split('|');
        const [pb, db, cb] = groupKeyOf(b.c).split('|');
        return ((PLANT_ORDER[pa] ?? 9) - (PLANT_ORDER[pb] ?? 9)) ||
            ((DIV_ORDER[da] ?? 9) - (DIV_ORDER[db] ?? 9)) || ((CLS_ORDER[ca] ?? 9) - (CLS_ORDER[cb] ?? 9)) ||
            ((CHANGE_TYPE_ORDER[a.c.changeType] ?? 9) - (CHANGE_TYPE_ORDER[b.c.changeType] ?? 9)) || (a.i - b.i);
    }).map(x => x.c);
    const clsLabel = { '가공품': '가공품 (P04)', '유니트': '유니트 (P03)', 'A급': 'A급 유니트 (PS/PZ · 남산)', '기타': '기타 (MRP Controller P03/P04 아님)' };
    const divColor = { MC: '#1d4ed8', TC: '#047857', '기타': '#475569' };
    const plantLabel = { '1840': '1840 남산', '1842': '1842 성주' };
    const plantColor = { '1840': '#1d4ed8', '1842': '#6d28d9' };
    let lastGroup = '';
    let lastPlant = '';
    const rowParts = [];
    orderedBody.forEach((c, idx) => {
        const g = groupKeyOf(c);
        const pl = plantKeyOf(c);
        if (pl !== lastPlant) {
            lastPlant = pl;
            const shownP = orderedBody.filter(x => plantKeyOf(x) === pl).length;
            const totalP = plantCounts[pl] || shownP;
            rowParts.push(`<tr><td colspan="8" style="font-family:${fontStack}; padding:16px 10px 8px; background-color:#ffffff; border-bottom:3px solid ${plantColor[pl] || '#475569'}; font-size:13pt; font-weight:800; color:${plantColor[pl] || '#0f172a'};">🏭 ${escapeHtml(plantLabel[pl] || pl)}<span style="font-weight:600; color:#64748b; font-size:10pt;"> · ${totalP}건${shownP < totalP ? ` (본문 ${shownP}건 표시)` : ''}</span></td></tr>`);
        }
        if (g !== lastGroup) {
            lastGroup = g;
            const [, dv, cl] = g.split('|');
            const shown = orderedBody.filter(x => groupKeyOf(x) === g).length;
            const total = groupCounts[g] || shown;
            rowParts.push(`<tr><td colspan="8" style="font-family:${fontStack}; padding:10px 10px 7px; background-color:#f1f5f9; border-top:2px solid ${divColor[dv] || '#475569'}; font-size:10.5pt; font-weight:700; color:#0f172a;"><span style="color:${divColor[dv] || '#475569'};">[${escapeHtml(dv)}]</span> ${escapeHtml(clsLabel[cl] || cl)}<span style="font-weight:600; color:#64748b; font-size:9.5pt;"> · ${total}건${shown < total ? ` (본문 ${shown}건 표시)` : ''}</span></td></tr>`);
        }
        rowParts.push(renderRow(c, idx));
    });
    const rowsHtml = rowParts.join('\r\n');

    // 플랜트·구분 × 자재구분 건수 요약표
    const matrixCell = (key, cl) => groupCounts[`${key}|${cl}`] || 0;
    const plantsPresent = ['1840', '1842', ...Object.keys(plantCounts).filter(p => p !== '1840' && p !== '1842')].filter(p => plantCounts[p]);
    const divsPresent = [];
    plantsPresent.forEach(p => ['MC', 'TC', '기타'].forEach(dv => {
        if (['가공품', '유니트', 'A급', '기타'].some(cl => matrixCell(`${p}|${dv}`, cl))) divsPresent.push(`${p}|${dv}`);
    }));
    const matrixHtml = `<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse; font-family:${fontStack}; font-size:10pt; margin-bottom:14px;">
        <tr style="background-color:#f8fafc; color:#334155;">
            <th style="padding:7px 14px; border:1px solid #e2e8f0; text-align:left;">구분</th>
            <th style="padding:7px 14px; border:1px solid #e2e8f0;">가공품 (P04)</th>
            <th style="padding:7px 14px; border:1px solid #e2e8f0;">유니트 (P03)</th>
            <th style="padding:7px 14px; border:1px solid #e2e8f0;">A급 유니트</th>
            <th style="padding:7px 14px; border:1px solid #e2e8f0;">기타</th>
            <th style="padding:7px 14px; border:1px solid #e2e8f0;">합계</th>
        </tr>
        ${divsPresent.map(key => {
            const [pl, dv] = key.split('|');
            const vals = ['가공품', '유니트', 'A급', '기타'].map(cl => matrixCell(key, cl));
            const sum = vals.reduce((a, b) => a + b, 0);
            return `<tr><td style="padding:7px 14px; border:1px solid #e2e8f0; font-weight:700; white-space:nowrap;"><span style="color:${plantColor[pl] || '#475569'};">${escapeHtml(plantLabel[pl] || pl)}</span> <span style="color:${divColor[dv] || '#475569'};">${escapeHtml(dv)}</span></td>${vals.map(v => `<td style="padding:7px 14px; border:1px solid #e2e8f0; text-align:center; font-family:${numFontStack}; ${v ? 'font-weight:700; color:#0f172a;' : 'color:#cbd5e1;'}">${v}</td>`).join('')}<td style="padding:7px 14px; border:1px solid #e2e8f0; text-align:center; font-weight:700; font-family:${numFontStack};">${sum}</td></tr>`;
        }).join('')}
    </table>`;

    return `<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<style>
    body, table, th, td, div, p, span {
        font-family: 'Pretendard', 'Noto Sans KR', 'Noto Sans CJK KR', 'LG Smart UI', 'Segoe UI', 'Apple SD Gothic Neo', 'Malgun Gothic', sans-serif !important;
        mso-ascii-font-family: 'Segoe UI', 'Noto Sans KR', sans-serif;
        mso-fareast-font-family: 'Noto Sans KR', 'Noto Sans CJK KR', 'LG Smart UI', 'Malgun Gothic', sans-serif;
        mso-hansi-font-family: 'Segoe UI', 'Noto Sans KR', sans-serif;
        letter-spacing: -0.2px;
    }
</style>
</head>
<body style="margin:0; padding:0; background-color:#f1f5f9; font-family:${fontStack}; color:#0f172a;">
    <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#f1f5f9; padding:24px 16px; font-family:${fontStack};">
        <tr>
            <td align="center" style="font-family:${fontStack};">
                <table width="100%" cellpadding="0" cellspacing="0" border="0" style="max-width:1180px; background-color:#ffffff; border:1px solid #e2e8f0; border-top:4px solid #2563eb; font-family:${fontStack};">
                    ${testBanner}
                    <!-- Header Section -->
                    <tr>
                        <td style="padding:26px 30px 20px 30px; border-bottom:1px solid #f1f5f9; font-family:${fontStack};">
                            <div style="font-family:${numFontStack}; font-size:9pt; font-weight:700; color:#2563eb; letter-spacing:0.8px; margin-bottom:5px;">SAP ERP ENGINEERING CHANGE &amp; BOM MONITOR</div>
                            <div style="font-family:${fontStack}; font-size:16pt; font-weight:700; color:#0f172a; margin-bottom:8px; letter-spacing:-0.4px;">설계변경(설변) 및 하위 가공품 소요량 변동 리포트</div>
                            <div style="font-family:${fontStack}; font-size:10pt; color:#64748b;">
                                비교 구간: <b style="color:#1e293b;">${escapeHtml(baseTitle)}</b> &nbsp;➔&nbsp; <b style="color:#2563eb;">${escapeHtml(targetTitle)}</b>
                                &nbsp;&nbsp;|&nbsp;&nbsp; 발송 일시: <b style="color:#1e293b;">${nowStr}</b>
                            </div>
                        </td>
                    </tr>

                    <!-- KPI Cards Section -->
                    <tr>
                        <td style="padding:20px 30px 12px 30px; font-family:${fontStack};">
                            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="font-family:${fontStack};">
                                <tr>
                                    <td width="19%" style="font-family:${fontStack}; background-color:#f8fafc; border:1px solid #e2e8f0; border-top:3px solid #7c3aed; padding:14px 16px;">
                                        <div style="font-size:9.5pt; color:#475569; font-weight:700;">품번 변경 (설변 A➔B)</div>
                                        <div style="font-family:${numFontStack}; font-size:17pt; font-weight:700; color:#6d28d9; margin-top:5px;">${summary.totalReplaced || 0}<span style="font-family:${fontStack}; font-size:10pt; font-weight:600; color:#64748b;"> 쌍</span></div>
                                    </td>
                                    <td width="1%">&nbsp;</td>
                                    <td width="19%" style="font-family:${fontStack}; background-color:#f8fafc; border:1px solid #e2e8f0; border-top:3px solid #10b981; padding:14px 16px;">
                                        <div style="font-size:9.5pt; color:#475569; font-weight:700;">순수 신규 투입</div>
                                        <div style="font-family:${numFontStack}; font-size:17pt; font-weight:700; color:#059669; margin-top:5px;">${summary.totalPureNew || 0}<span style="font-family:${fontStack}; font-size:9.5pt; font-weight:600; color:#64748b;"> 건 (전체 ${summary.totalNew || 0})</span></div>
                                    </td>
                                    <td width="1%">&nbsp;</td>
                                    <td width="19%" style="font-family:${fontStack}; background-color:#f8fafc; border:1px solid #e2e8f0; border-top:3px solid #ef4444; padding:14px 16px;">
                                        <div style="font-size:9.5pt; color:#475569; font-weight:700;">순수 삭제/제외</div>
                                        <div style="font-family:${numFontStack}; font-size:17pt; font-weight:700; color:#dc2626; margin-top:5px;">${summary.totalPureDeleted || 0}<span style="font-family:${fontStack}; font-size:9.5pt; font-weight:600; color:#64748b;"> 건 (전체 ${summary.totalDeleted || 0})</span></div>
                                    </td>
                                    <td width="1%">&nbsp;</td>
                                    <td width="19%" style="font-family:${fontStack}; background-color:#f8fafc; border:1px solid #e2e8f0; border-top:3px solid #f59e0b; padding:14px 16px;">
                                        <div style="font-size:9.5pt; color:#475569; font-weight:700;">소요 수량 변동</div>
                                        <div style="font-family:${numFontStack}; font-size:17pt; font-weight:700; color:#d97706; margin-top:5px;">${summary.totalQtyChanged || 0}<span style="font-family:${fontStack}; font-size:10pt; font-weight:600; color:#64748b;"> 건</span></div>
                                    </td>
                                    <td width="1%">&nbsp;</td>
                                    <td width="20%" style="font-family:${fontStack}; background-color:#fff1f2; border:1px solid #fecdd3; border-top:3px solid #e11d48; padding:14px 16px;">
                                        <div style="font-size:9.5pt; color:#be123c; font-weight:700;">변동중 담당자 미등록</div>
                                        <div style="font-family:${numFontStack}; font-size:17pt; font-weight:700; color:#e11d48; margin-top:5px;">${summary.totalDiffUnregistered || 0}<span style="font-family:${fontStack}; font-size:9.5pt; font-weight:600; color:#9f1239;"> 건 (전체 ${summary.uniqueUnregisteredParts || 0}품번)</span></div>
                                    </td>
                                </tr>
                            </table>
                        </td>
                    </tr>

                    <!-- Table Section -->
                    <tr>
                        <td style="padding:12px 30px 30px 30px; font-family:${fontStack};">
                            <div style="font-family:${fontStack}; font-size:9.5pt; color:#475569; background-color:#f8fafc; border:1px solid #e2e8f0; padding:10px 14px; margin-bottom:12px; line-height:1.6;">
                                <b style="color:#0f172a;">📌 집계 기준</b><br>
                                · <b>설계변경</b>: 이전·최신 두 시점에 모두 있는 호기(기계)의 부품 소요 변화만 집계합니다.<br>
                                · <b>오더 변동(설변 아님)</b>: 신규 유입 <b>${Number(flow.totalNewOrders || 0)}대</b>(부품 ${Number(flow.newOrderParts || 0).toLocaleString()}종) · 생산 종료/조회기간 이탈 <b>${Number(flow.totalRemovedOrders || 0)}대</b>(부품 ${Number(flow.removedOrderParts || 0).toLocaleString()}종) — 첨부 엑셀 '오더 유입·종료' 시트 참고<br>
                                · <b>대상</b>: 가공품(MRP Controller P04) · 유니트(P03) · A급 유니트(창고관리자 PS/PZ, 1840 남산 자체 라인 Ver 0AM*/0AT*만 · <b>TC는 조달구분 F + 특별조달 30만</b>) — 그 외 부품은 집계 제외 · 담당자 미등록 = SAP Inv.Manager 공란<br>· <b>구분</b>: MC/TC는 완제품(기계)의 컨트롤 사양·시리얼·기종으로 판정
                            </div>
                            ${matrixHtml}
                            <div style="font-family:${fontStack}; font-size:10pt; color:#64748b; margin-bottom:12px;">
                                총 <b style="color:#0f172a;">${totalRowsAll.toLocaleString()}건</b>의 설계변경 내역이 감지되었습니다.
                                ${totalRowsAll > bodyList.length
                                    ? `본문에는 우선순위 상위 <b style="color:#0f172a;">${bodyList.length}건</b>만 표시합니다 (사내 가공품 설변 우선). <b>전체 목록은 첨부 Excel</b>을 확인해 주세요.`
                                    : '상세 원본 데이터는 첨부된 Excel 파일을 참고해 주세요.'}
                            </div>
                            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse; border-top:2px solid #0f172a; font-family:${fontStack};">
                                <thead>
                                    <tr style="background-color:#f8fafc; color:#334155; font-size:9.5pt; text-align:left;">
                                        <th style="font-family:${fontStack}; padding:11px 10px; border-bottom:1px solid #cbd5e1; text-align:center; width:78px;">구분</th>
                                        <th style="font-family:${fontStack}; padding:11px 10px; border-bottom:1px solid #cbd5e1; text-align:center; width:88px;">플랜트/월</th>
                                        <th style="font-family:${fontStack}; padding:11px 10px; border-bottom:1px solid #cbd5e1; width:130px;">호기(Serial)/오더</th>
                                        <th style="font-family:${fontStack}; padding:11px 10px; border-bottom:1px solid #cbd5e1; width:175px;">완제품 기종내역</th>
                                        <th style="font-family:${fontStack}; padding:11px 10px; border-bottom:1px solid #cbd5e1; width:170px;">가공품 품번 (이전 ➔ 변경)</th>
                                        <th style="font-family:${fontStack}; padding:11px 10px; border-bottom:1px solid #cbd5e1;">가공품 품명 (Comp.Desc)</th>
                                        <th style="font-family:${fontStack}; padding:11px 10px; border-bottom:1px solid #cbd5e1; text-align:center; width:115px;">담당자 (Inv.Mgr)</th>
                                        <th style="font-family:${fontStack}; padding:11px 12px; border-bottom:1px solid #cbd5e1; text-align:right; width:110px;">소요량 (이전➔최신)</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    ${rowsHtml}
                                </tbody>
                            </table>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
    </table>
</body>
</html>`;
}

// ==========================================
// [메일 발송] Outlook (비동기 - 발송 중에도 서버가 멈추지 않음)
// ==========================================
function sendOutlookMail({ subject, to, cc, htmlBody, attachmentBuffer, attachmentName }) {
    return new Promise((resolve, reject) => {
        const stamp = `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
        const htmlPath = path.join(SAP_CACHE_DIR, `mail_body_${stamp}.html`);
        const payloadPath = path.join(SAP_CACHE_DIR, `mail_payload_${stamp}.json`);
        const attachPath = attachmentBuffer ? path.join(SAP_CACHE_DIR, attachmentName || `attach_${stamp}.xlsx`) : '';
        const cleanup = () => {
            [htmlPath, payloadPath, attachPath].forEach(p => { if (p) { try { fs.unlinkSync(p); } catch (e) {} } });
        };
        try {
            fs.writeFileSync(htmlPath, htmlBody, 'utf8');
            if (attachPath) fs.writeFileSync(attachPath, attachmentBuffer);
            fs.writeFileSync(payloadPath, JSON.stringify({
                subject, to, cc: cc || '', htmlBodyPath: htmlPath, attachmentPath: attachPath
            }, null, 2), 'utf8');
        } catch (e) {
            cleanup();
            return reject(e);
        }
        const psScript = path.join(__dirname, 'sap_automation', 'send_outlook_mail.ps1');
        const child = spawn('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', psScript, '-PayloadPath', payloadPath], { windowsHide: true });
        let out = '';
        let err = '';
        const timer = setTimeout(() => { try { child.kill(); } catch (e) {} }, 90000);
        child.stdout.on('data', d => { out += d.toString(); });
        child.stderr.on('data', d => { err += d.toString(); });
        child.on('error', e => { clearTimeout(timer); cleanup(); reject(e); });
        child.on('close', code => {
            clearTimeout(timer);
            cleanup();
            if (code === 0 && out.includes('SENT_OK')) return resolve();
            reject(new Error(`Outlook 발송 실패 (code ${code}): ${((err || out).trim().slice(0, 300)) || '시간 초과 또는 Outlook 응답 없음'}`));
        });
    });
}

function resolveRecipients(cfg) {
    if (cfg.testMode) return { to: String(cfg.testTo || '').trim(), cc: '', isTest: true };
    return { to: String(cfg.to || '').trim(), cc: String(cfg.cc || '').trim(), isTest: false };
}

function getAlertRecipient(cfg) {
    return String(cfg.adminTo || cfg.testTo || '').trim();
}

function fmtDateKey(d = new Date()) {
    const pad = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}

// 관리자 알림 메일 (발송 보류 / 예약 실행 실패 등)
async function sendAdminAlert(title, lines) {
    const cfg = getDiffEmailConfig();
    const to = getAlertRecipient(cfg);
    if (!to) {
        logActivity('alert-skip', `알림 수신자 미설정으로 알림 생략: ${title}`);
        return { skipped: true };
    }
    const body = `<div style="font-family:'Malgun Gothic',sans-serif; font-size:10.5pt; color:#0f172a;">
        <div style="font-size:13pt; font-weight:700; margin-bottom:10px;">${escapeHtml(title)}</div>
        <ul style="line-height:1.7;">${(lines || []).map(l => `<li>${escapeHtml(l)}</li>`).join('')}</ul>
        <div style="color:#64748b; font-size:9pt; margin-top:12px;">MPS 대시보드 자동 알림 · ${new Date().toLocaleString('ko-KR')}</div>
    </div>`;
    try {
        await sendOutlookMail({ subject: `[MPS 대시보드 알림] ${title}`, to, cc: '', htmlBody: body });
        logActivity('alert-sent', `${title} → ${to}`);
        return { sent: true, to };
    } catch (e) {
        logActivity('alert-fail', `${title}: ${e.message}`);
        return { failed: true, error: e.message };
    }
}

// 메일 내용 준비 (발송/미리보기 공용). 발송 불가 사유가 있으면 { skipped / held } 반환
function prepareSapDiffEmail(options = {}) {
    const cfg = getDiffEmailConfig();
    // testToMe: 설정(테스트 모드·수신자)은 그대로 두고 이번 한 번만 테스트 수신자에게 보냄
    const rcpt = options.testToMe ? { to: String(cfg.testTo || '').trim(), cc: '', isTest: true } : resolveRecipients(cfg);

    const snapshots = getSnapshotList();
    const targetId = options.targetId || 'current';
    let baseId = options.baseId;
    if (!baseId) {
        const prev = snapshots.find(s => s.id !== targetId);
        baseId = prev ? prev.id : targetId;
    }
    if (baseId === targetId) {
        return { skipped: true, reason: '비교할 이전 스냅샷 데이터가 없습니다.' };
    }
    const baseTitle = (snapshots.find(s => s.id === baseId) || {}).title || baseId;
    const targetTitle = (snapshots.find(s => s.id === targetId) || {}).title || targetId;

    const diffResult = calculateComponentDiff(loadComponentDataset(baseId), loadComponentDataset(targetId));
    const { summary, groupedChanges, orderFlow } = diffResult;

    if (groupedChanges.length === 0) {
        return { skipped: true, reason: `설계변경 0건으로 발송 생략 (${baseTitle} → ${targetTitle})`, summary };
    }

    const sentMode = cfg.sentMode || 'mark';
    const sentHist = loadSentHistory();
    let changesToSend = annotateSentHistory(groupedChanges, sentHist);
    if (sentMode === 'exclude') {
        changesToSend = changesToSend.filter(c => !c.previouslySentAt);
        if (changesToSend.length === 0) {
            return { skipped: true, allExcluded: true, reason: `기발송 항목 제외 후 신규 변동 0건으로 발송 생략 (${baseTitle} → ${targetTitle})`, summary };
        }
    }

    const holdThreshold = Number(cfg.holdThreshold) || 800;
    const held = changesToSend.length > holdThreshold && !options.forceLarge;

    const now = new Date();
    const pad = n => String(n).padStart(2, '0');
    const dateStr = fmtDateKey(now);
    const fileDateStr = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}`;
    const replacedCount = changesToSend.filter(c => c.changeType === 'REPLACED').length;
    const newCount = changesToSend.filter(c => c.changeType === 'NEW').length;
    const unregCount = changesToSend.filter(c => c.changeType !== 'DELETED' && !c.invManager).length;
    const modePrefix = sentMode === 'exclude' ? '[신규변동만] ' : '';
    const subject = `${rcpt.isTest ? '[테스트] ' : ''}${modePrefix}[ERP 설변/가공품 변동 알림] ${dateStr} (품번변경 ${replacedCount}쌍 · 신규 ${newCount}건 · 담당자미등록 ${unregCount}건)`;

    const htmlBody = buildDataBasisNoticeHtml(now) + buildDiffEmailHtml(summary, changesToSend, baseTitle, targetTitle, {
        sentMode,
        showSentBadges: sentMode === 'mark' && !rcpt.isTest,
        maxBodyRows: Number(cfg.maxBodyRows) || 150,
        testMode: rcpt.isTest,
        flowSummary: summary
    });

    return {
        cfg, rcpt, baseId, targetId, baseTitle, targetTitle, summary, orderFlow,
        changesToSend, sentHist, sentMode, held, holdThreshold, subject, htmlBody, dateStr, fileDateStr
    };
}

async function sendSapDiffEmail(options = {}) {
    const cfg = getDiffEmailConfig();
    const trigger = options.trigger || 'manual';
    if (trigger === 'auto' && !cfg.autoAfterSync) {
        return { skipped: true, reason: '동기화 직후 자동 발송이 꺼져 있습니다.' };
    }
    const rcpt = options.testToMe ? { to: String(cfg.testTo || '').trim(), cc: '', isTest: true } : resolveRecipients(cfg);
    if (!rcpt.to) {
        return { skipped: true, reason: rcpt.isTest ? '테스트 수신자 이메일이 설정되지 않았습니다.' : '받는 사람(To) 이메일이 설정되지 않았습니다.' };
    }

    const prep = prepareSapDiffEmail(options);
    if (prep.skipped) {
        saveDiffEmailConfig({ lastSentStatus: prep.reason });
        logActivity('mail-skip', prep.reason, { trigger });
        return prep;
    }

    if (prep.held) {
        const msg = `설변 ${prep.changesToSend.length.toLocaleString()}건으로 보류 기준(${prep.holdThreshold}건) 초과 → 발송 보류`;
        saveDiffEmailConfig({ lastSentStatus: msg });
        logActivity('mail-hold', msg, { trigger });
        const alert = await sendAdminAlert(`설변 메일 발송 보류 (${prep.dateStr})`, [
            msg,
            `비교 구간: ${prep.baseTitle} → ${prep.targetTitle}`,
            `품번변경 ${prep.summary.totalReplaced || 0}쌍 / A급 유니트 포함 행 ${prep.changesToSend.filter(c => c.isUnitA).length.toLocaleString()}건`,
            `신규 오더 유입 ${prep.summary.totalNewOrders || 0}대 / 오더 종료 ${prep.summary.totalRemovedOrders || 0}대 (설변 집계 제외)`,
            '대시보드 > 설변/가공품 변동 분석에서 내용을 확인한 뒤, 필요하면 보류 기준을 조정하거나 수동 발송해 주세요.'
        ]);
        return { held: true, skipped: true, reason: `${msg} (관리자 알림: ${alert.sent ? '발송됨' : '생략/실패'})`, summary: prep.summary };
    }

    const excelBuf = buildDiffExcelBuffer(prep.changesToSend, {
        showSentCol: prep.sentMode === 'mark' && !rcpt.isTest,
        orderFlow: prep.orderFlow
    });

    try {
        await sendOutlookMail({
            subject: prep.subject,
            to: rcpt.to,
            cc: rcpt.cc,
            htmlBody: prep.htmlBody,
            attachmentBuffer: excelBuf,
            attachmentName: `ERP_설변_가공품변동_${prep.fileDateStr}.xlsx`
        });
    } catch (e) {
        const msg = `발송 실패: ${e.message}`;
        saveDiffEmailConfig({ lastSentStatus: msg });
        logActivity('mail-fail', msg, { trigger });
        throw e;
    }

    const sentAt = new Date().toISOString();
    const modeLabel = prep.sentMode === 'exclude' ? '기발송제외' : (prep.sentMode === 'mark' ? '기발송표시' : '구분없음');
    const statusMsg = `${rcpt.isTest ? '[테스트] ' : ''}발송 성공 (${rcpt.to}, ${prep.changesToSend.length}건 / ${modeLabel})`;

    // 기발송 이력: 실제 팀 발송일 때만 기록 (테스트 발송은 기록하지 않음)
    if (!rcpt.isTest) {
        prep.changesToSend.forEach(c => {
            const sig = getDiffItemSignature(c);
            const prev = prep.sentHist[sig] || {};
            prep.sentHist[sig] = {
                firstSentAt: prev.firstSentAt || sentAt,
                lastSentAt: sentAt,
                sentCount: (prev.sentCount || 0) + 1,
                changeType: c.changeType,
                plant: c.plant,
                serial: c.serial,
                component: c.component
            };
        });
        saveSentHistory(prep.sentHist);
    }

    const mailedPatch = { lastSentAt: sentAt, lastSentStatus: statusMsg };
    // 팀 발송 또는 예약 발송에 사용한 데이터 시각 기록 (같은 데이터 중복 예약 발송 방지)
    if ((!rcpt.isTest || trigger === 'schedule') && (options.targetId || 'current') === 'current') {
        mailedPatch.lastMailedDataAt = getCurrentDataAt();
    }
    saveDiffEmailConfig(mailedPatch);
    logActivity('mail-sent', statusMsg, { trigger, test: rcpt.isTest, rows: prep.changesToSend.length });
    return {
        sent: true, sentAt, to: rcpt.to, cc: rcpt.cc, test: rcpt.isTest,
        summary: prep.summary, totalRows: prep.changesToSend.length, sentMode: prep.sentMode
    };
}

// ==========================================
// [동기화 완료 후처리] 캐시 갱신 + 부품 이력 대장 + (설정 시) 자동 메일
// ==========================================
function afterSapSyncSuccess(opts = {}) {
    sapDiffMemoryCache.clear();
    try { componentHistory.ensureRegistry(); } catch (e) { console.warn('[ComponentHistory]', e.message); }
    try { newParts.updateNewPartList(); } catch (e) { console.warn('[NewParts]', e.message); }
    ['1842', '1840', 'component_1842', 'component_1840'].forEach(t => {
        try { getOrBuildSapCache(t); } catch (e) {}
    });
    const st = getSyncStatus();
    logActivity('sync-done', `SAP 동기화 완료 (${st.results && st.results.elapsedSec ? Math.round(st.results.elapsedSec / 60) + '분' : '-'})`, { trigger: opts.trigger || 'manual' });
    if (!opts.skipAutoMail) {
        setTimeout(() => {
            sendSapDiffEmail({ trigger: 'auto' }).catch(err => console.error('[SAP Diff Auto Email] Error:', err.message));
        }, 1000);
    }
}

// ==========================================
// [예약 발송] 매일 지정 시각 (기본 07:00, 기본 OFF)
//   동기화 먼저 실행(발송 25분 전 시작) → 발송 시각에 메일. 실패 시 관리자 알림
// ==========================================
let scheduleRuntime = { running: false, phase: 'idle', message: '', startedAt: null };

function getNextScheduleInfo(sc) {
    if (!sc.enabled) return null;
    const [hh, mm] = String(sc.time || '07:00').split(':').map(Number);
    const d = new Date();
    const lastRun = getDiffEmailConfig().lastScheduleRunDate;
    for (let i = 0; i < 8; i++) {
        const cand = new Date(d.getFullYear(), d.getMonth(), d.getDate() + i, hh, mm, 0, 0);
        if (sc.weekdaysOnly && (cand.getDay() === 0 || cand.getDay() === 6)) continue;
        if (i === 0 && (lastRun === fmtDateKey(cand) || cand <= d)) continue;
        {
            return {
                sendAt: cand.toISOString(),
                syncStartAt: sc.syncBefore ? new Date(cand.getTime() - (Number(sc.leadMinutes) || 25) * 60000).toISOString() : null
            };
        }
    }
    return null;
}

async function runScheduledJob(sc, sendAt) {
    scheduleRuntime = { running: true, phase: 'start', message: '예약 실행 시작', startedAt: new Date().toISOString() };
    logActivity('schedule-start', `예약 실행 시작 (발송 예정 ${sendAt.toLocaleTimeString('ko-KR')})`);
    const cfg = getDiffEmailConfig();
    try {
        if (sc.syncBefore) {
            scheduleRuntime.phase = 'sync';
            scheduleRuntime.message = 'SAP 최신 동기화 중';
            const st = getSyncStatus();
            if (st.running) {
                // 다른 동기화가 진행 중이면 끝날 때까지 대기 (최대 60분)
                const deadline = Date.now() + 60 * 60000;
                while (getSyncStatus().running && Date.now() < deadline) await new Promise(r => setTimeout(r, 15000));
                if (getSyncStatus().running) throw new Error('진행 중인 SAP 동기화가 60분 내에 끝나지 않았습니다.');
                if (getSyncStatus().error) throw new Error(getSyncStatus().error);
            } else {
                await runSapSync({});
                afterSapSyncSuccess({ trigger: 'schedule', skipAutoMail: true });
            }
        }
        if (!sc.syncBefore) {
            // 전날 동기화를 안 한 경우: 이미 메일로 보낸 데이터와 같으면 같은 내용을 다시 보내지 않음
            const dataAt = getCurrentDataAt();
            const lastMailed = Number(getDiffEmailConfig().lastMailedDataAt) || 0;
            if (lastMailed && dataAt <= lastMailed) {
                const msg = `새 동기화가 없어 오늘 발송 생략 (마지막 데이터 ${fmtDataTime(dataAt)} 수집분은 이미 발송됨)`;
                saveDiffEmailConfig({ lastScheduleStatus: msg });
                logActivity('schedule-skip', msg);
                if (cfg.failureAlert) {
                    await sendAdminAlert(`오늘 설변 메일 생략 - 새 동기화 없음 (${fmtDateKey()})`, [
                        msg,
                        '퇴근 전에 대시보드에서 [SAP 최신 데이터 동기화]를 눌러 두면 다음 날 아침 그 데이터로 발송됩니다.',
                        '지금 보내려면: 동기화 후 메일 설정 > [지금 발송]'
                    ]);
                }
                return;
            }
        }
        const waitMs = sendAt.getTime() - Date.now();
        if (waitMs > 0) {
            scheduleRuntime.phase = 'wait';
            scheduleRuntime.message = `발송 시각(${sc.time}) 대기 중`;
            await new Promise(r => setTimeout(r, waitMs));
        }
        scheduleRuntime.phase = 'mail';
        scheduleRuntime.message = '메일 발송 중';
        const r = await sendSapDiffEmail({ trigger: 'schedule' });
        const status = r.sent ? `예약 발송 완료 (${r.to}, ${r.totalRows}건)` : `예약 실행 완료 - ${r.reason}`;
        saveDiffEmailConfig({ lastScheduleStatus: status });
        logActivity('schedule-done', status);
        if (getCvMailConfig().enabled) {
            try {
                await sendCvNoteEmail({ trigger: 'schedule' });
            } catch (cvErr) {
                saveCvMailConfig({ lastStatus: `${fmtDateKey()} 발송 실패: ${cvErr.message}` });
                logActivity('cvmail-fail', `CV Note 메일 실패: ${cvErr.message}`);
            }
            try {
                const nm = await sendNewMonthCvEmail({ trigger: 'schedule' });
                if (nm.skipped) logActivity('cv-newmonth-skip', nm.reason);
            } catch (nmErr) {
                logActivity('cv-newmonth-fail', `새 달 CV NOTE 메일 실패: ${nmErr.message}`);
            }
        }
    } catch (e) {
        const msg = `예약 실행 실패 (${scheduleRuntime.phase === 'sync' ? 'SAP 동기화' : '메일 발송'}): ${e.message}`;
        saveDiffEmailConfig({ lastScheduleStatus: msg });
        logActivity('schedule-fail', msg);
        if (cfg.failureAlert) {
            await sendAdminAlert(`예약 실행 실패 (${fmtDateKey()})`, [
                msg,
                '오늘 설변 메일은 발송되지 않았습니다.',
                'SAP Logon 로그인 상태, PC 절전/잠금 여부를 확인한 뒤 대시보드에서 수동으로 동기화·발송해 주세요.'
            ]);
        }
    } finally {
        scheduleRuntime = { running: false, phase: 'idle', message: '', startedAt: null };
    }
}

function scheduleTick() {
    try {
        const cfg = getDiffEmailConfig();
        const sc = cfg.schedule || DEFAULT_SCHEDULE_CONFIG;
        if (!sc.enabled || scheduleRuntime.running) return;
        const now = new Date();
        if (sc.weekdaysOnly && (now.getDay() === 0 || now.getDay() === 6)) return;
        const todayKey = fmtDateKey(now);
        if (cfg.lastScheduleRunDate === todayKey) return;
        const [hh, mm] = String(sc.time || '07:00').split(':').map(Number);
        const sendAt = new Date(now.getFullYear(), now.getMonth(), now.getDate(), hh, mm, 0, 0);
        const startAt = sc.syncBefore ? new Date(sendAt.getTime() - (Number(sc.leadMinutes) || 25) * 60000) : sendAt;
        if (now < startAt) return;
        if (now.getTime() - startAt.getTime() > 2 * 3600 * 1000) {
            // PC가 꺼져 있었거나 서버가 늦게 켜져 시작 시각을 2시간 넘게 지난 경우: 오늘은 생략
            saveDiffEmailConfig({ lastScheduleRunDate: todayKey, lastScheduleStatus: `예약 시각(${sc.time})을 2시간 이상 지나 오늘 실행을 생략했습니다. (PC/서버 꺼짐 등)` });
            logActivity('schedule-missed', `예약 시각 경과로 ${todayKey} 실행 생략`);
            return;
        }
        saveDiffEmailConfig({ lastScheduleRunDate: todayKey });
        runScheduledJob(sc, sendAt).catch(e => console.error('[Schedule] error:', e.message));
    } catch (e) {
        console.error('[Schedule] tick error:', e.message);
    }
}
setInterval(scheduleTick, 30000);

// ==========================================
// [메일/예약 설정 API]
// ==========================================
// =====================================================================================
// CV Note 변경 메일 (설변 메일과 별도, 변동이 있는 날만)
// - 07:00 예약 발송 때 설변 메일 다음에 확인. 지난번 CV Note 메일 이후 새로 바뀐 S/O만 담음
// - 받는 사람: cvMail.testOnly(기본 켜짐) 또는 테스트 모드면 테스트 수신자만, 아니면 설변 메일과 같은 To/Cc
// =====================================================================================
const DEFAULT_CV_MAIL = { enabled: false, testOnly: true, lastSentDetectedAt: null, lastSentAt: null, lastStatus: '' };

function getCvMailConfig(cfg = getDiffEmailConfig()) {
    return { ...DEFAULT_CV_MAIL, ...(cfg.cvMail || {}) };
}

function saveCvMailConfig(patch) {
    const cur = getCvMailConfig();
    saveDiffEmailConfig({ cvMail: { ...cur, ...patch } });
}

// 발송 대상 변경 목록: 기준 시각 이후 감지된 것. 기준이 없으면 가장 최근 수집에서 감지된 것만
function selectCvChanges(sinceIso) {
    const data = cvNotes.getCvNotes();
    const changes = data.changes || [];
    if (sinceIso) return changes.filter(c => c.detectedAt > sinceIso);
    if (!data.lastRunAt) return [];
    const runMs = new Date(data.lastRunAt).getTime();
    return changes.filter(c => Math.abs(new Date(c.detectedAt).getTime() - runMs) < 5 * 60000);
}

// 판매오더 → 기종·생산월·고객 (SAP 생산계획 1840/1842)
function buildSoPlanInfo() {
    const map = new Map();
    for (const type of ['1840', '1842']) {
        const cached = getOrBuildSapCache(type);
        if (!cached || !Array.isArray(cached.rows)) continue;
        for (const r of cached.rows) {
            const so = String(r[6] || '').trim();
            if (!so || map.has(so)) continue;
            map.set(so, { plant: type, month: r[0] || '', model: String(r[2] || '').split('-')[0], material: r[2] || '', matDesc: String(r[1] || ''), customer: r[3] || '', serial: r[4] || '', ver: r[8] || '' });
        }
    }
    return map;
}

function buildCvNoteEmailHtml(changes, { isTest } = {}) {
    const info = buildSoPlanInfo();
    const monthNum = m => parseInt(String(m || '').replace(/\D/g, ''), 10) || 99;
    // 플랜트(남산 1840 → 성주 1842) → 구분(MC → TC → 기타) 순으로 묶어서 표시
    const PLANT_ORDER = { '1840': 0, '1842': 1 };
    const DIV_ORDER = { MC: 0, TC: 1, '기타': 2 };
    const rows = changes.map(c => {
        const p = info.get(c.so) || {};
        const div = classifyDivision(p.material, p.matDesc, c.serial || p.serial);
        return { c, p, plant: p.plant || '1840', div };
    }).sort((a, b) => ((PLANT_ORDER[a.plant] ?? 9) - (PLANT_ORDER[b.plant] ?? 9)) || ((DIV_ORDER[a.div] ?? 9) - (DIV_ORDER[b.div] ?? 9)) ||
        monthNum(a.p.month) - monthNum(b.p.month) || String(a.p.model).localeCompare(String(b.p.model)) || a.c.so.localeCompare(b.c.so));
    const font = "'Malgun Gothic','맑은 고딕',sans-serif";
    const plantLabel = { '1840': '1840 남산', '1842': '1842 성주' };
    const plantColor = { '1840': '#1d4ed8', '1842': '#6d28d9' };
    const divColor = { MC: '#1d4ed8', TC: '#047857', '기타': '#475569' };
    const groupCount = {};
    rows.forEach(r => { groupCount[r.plant] = (groupCount[r.plant] || 0) + 1; groupCount[r.plant + '|' + r.div] = (groupCount[r.plant + '|' + r.div] || 0) + 1; });
    let lastPlant = '', lastGroup = '';
    const items = rows.map(({ c, p, plant, div }) => {
        let head = '';
        if (plant !== lastPlant) {
            lastPlant = plant; lastGroup = '';
            head += `<tr><td colspan="4" style="padding:12px 10px 8px; background:#ffffff; color:${plantColor[plant] || '#0f172a'}; font-size:12pt; font-weight:700; border-bottom:2px solid ${plantColor[plant] || '#475569'};">🏭 ${escapeHtml(plantLabel[plant] || plant)} <span style="color:#64748b; font-size:9.5pt; font-weight:600;">· ${groupCount[plant]}건</span></td></tr>`;
        }
        if (plant + '|' + div !== lastGroup) {
            lastGroup = plant + '|' + div;
            head += `<tr><td colspan="4" style="padding:8px 10px 6px; background:#f1f5f9; color:#0f172a; font-size:10.5pt; font-weight:700; border-top:2px solid ${divColor[div] || '#475569'};"><span style="color:${divColor[div] || '#475569'};">[${escapeHtml(div)}]</span> <span style="color:#64748b; font-size:9.5pt; font-weight:600;">· ${groupCount[lastGroup]}건</span></td></tr>`;
        }
        return head + renderCvRow(c, p);
    }).join('');
    function renderCvRow(c, p) {
        const add = (c.added || []).map(l => `<div style="color:#047857;">+ ${escapeHtml(l)}</div>`).join('');
        const del = (c.removed || []).map(l => `<div style="color:#b91c1c; text-decoration:line-through;">− ${escapeHtml(l)}</div>`).join('');
        const serial = c.serial || p.serial || '-';
        return `<tr>
            <td style="padding:8px 10px; border-bottom:1px solid #e2e8f0; color:#0f172a; background:#ffffff; vertical-align:top; white-space:nowrap;">
                <div style="font-weight:700; color:#0f172a;">${escapeHtml(serial)}</div>
                <div style="color:#64748b; font-size:9pt;">S/O ${escapeHtml(c.so)}</div>
            </td>
            <td style="padding:8px 10px; border-bottom:1px solid #e2e8f0; color:#0f172a; background:#ffffff; vertical-align:top; white-space:nowrap;">
                <div style="font-weight:600;">${escapeHtml(p.model || '-')}</div>
                <div style="color:#64748b; font-size:9pt;">${escapeHtml(p.month || '')}${p.customer ? ' · ' + escapeHtml(p.customer) : ''}</div>
            </td>
            <td style="padding:8px 10px; border-bottom:1px solid #e2e8f0; color:#0f172a; background:#ffffff; vertical-align:top; font-family:Consolas,${font}; font-size:9.5pt; line-height:1.55;">${add}${del}</td>
            <td style="padding:8px 10px; border-bottom:1px solid #e2e8f0; color:#0f172a; background:#ffffff; vertical-align:top; color:#64748b; font-size:9pt; white-space:nowrap;">${escapeHtml(c.sapChangedOn || '')}</td>
        </tr>`;
    }
    const addN = rows.reduce((s, r) => s + (r.c.added || []).length, 0);
    const delN = rows.reduce((s, r) => s + (r.c.removed || []).length, 0);
    const groupSummary = ['1840', '1842'].filter(pl => groupCount[pl]).map(pl =>
        `${plantLabel[pl]} ${['MC', 'TC', '기타'].filter(d => groupCount[pl + '|' + d]).map(d => `${d} ${groupCount[pl + '|' + d]}`).join(' · ')}`).join(' / ');
    return `<div style="font-family:${font}; font-size:10.5pt; color:#0f172a; max-width:980px;">
        ${isTest ? '<div style="background:#fef3c7; color:#92400e; padding:6px 10px; border-radius:6px; margin-bottom:10px; font-size:9.5pt;">🧪 테스트 발송입니다 (테스트 수신자에게만 발송).</div>' : ''}
        ${buildDataBasisNoticeHtml()}
        <div style="font-size:14pt; font-weight:700; margin-bottom:4px;">📝 CV Note 변경 알림</div>
        <div style="color:#475569; margin-bottom:12px;">ZPPM6860_1 CV Note(특별 시방·설변 메모)가 이전 수집과 달라진 호기 <b>${rows.length}건</b> · 추가 항목 ${addN} · 삭제 항목 ${delN}${groupSummary ? `<br><span style="font-size:9.5pt;">${escapeHtml(groupSummary)}</span>` : ''}</div>
        <table style="width:100%; border-collapse:collapse; font-size:10pt;">
            <thead><tr style="background:#f1f5f9; color:#334155; text-align:left;">
                <th style="padding:8px 10px;">호기 / S/O</th><th style="padding:8px 10px;">기종 / 생산월</th>
                <th style="padding:8px 10px;">바뀐 항목 (<span style="color:#047857;">+ 추가</span> · <span style="color:#b91c1c;">− 삭제</span>)</th><th style="padding:8px 10px;">SAP 변경일</th>
            </tr></thead>
            <tbody>${items}</tbody>
        </table>
        <div style="color:#94a3b8; font-size:8.5pt; margin-top:14px; line-height:1.6;">
            · 1840 남산 자체 라인 + 1842 성주 S/O 대상, 저녁 SAP 동기화 때 수집 · 줄바꿈·"SQ:" 앞머리·쉼표만 바뀐 것은 제외<br>
            · 전체 내용은 MPS 대시보드에서 호기 상세 팝업(📝 CV Note) 또는 [📝 CV Note 변경]에서 확인 · ${new Date().toLocaleString('ko-KR')}
        </div>
    </div>`;
}

// options: { trigger: 'schedule'|'manual', testToMe: bool, preview: bool }
async function sendCvNoteEmail(options = {}) {
    const cfg = getDiffEmailConfig();
    const cv = getCvMailConfig(cfg);
    const trigger = options.trigger || 'manual';
    // 예약 발송·팀 수동 발송은 '지난번 보낸 이후' 변경만, 테스트 발송은 최근 수집분
    const advances = trigger === 'schedule' || !!options.toTeam;
    // sinceIso: 테스트 발송에서 특정 시각 이후 변경으로 다시 보낼 때 (예약·팀 발송 기준은 그대로)
    const changes = selectCvChanges(advances ? cv.lastSentDetectedAt : (options.sinceIso || null));
    const isTest = options.toTeam ? false : !!(options.testToMe || cv.testOnly || cfg.testMode);
    const to = isTest ? String(cfg.testTo || '').trim() : String(cfg.to || '').trim();
    const cc = isTest ? '' : String(cfg.cc || '').trim();
    const d = new Date();
    const subject = `${isTest ? '[테스트] ' : ''}[CV Note 변경] ${d.getMonth() + 1}/${d.getDate()} · ${changes.length}건`;
    if (options.preview) {
        return { preview: true, subject, to, cc, count: changes.length, html: changes.length ? buildCvNoteEmailHtml(changes, { isTest }) : '' };
    }
    if (changes.length === 0) {
        const msg = 'CV Note 변경 없음 → 발송 안 함';
        if (trigger === 'schedule') saveCvMailConfig({ lastStatus: `${fmtDateKey()} ${msg}` });
        logActivity('cvmail-skip', msg, { trigger });
        return { skipped: true, reason: msg };
    }
    if (!to) return { skipped: true, reason: isTest ? '테스트 수신자가 비어 있습니다.' : '팀 수신자(To)가 비어 있습니다.' };
    await sendOutlookMail({ subject, to, cc, htmlBody: buildCvNoteEmailHtml(changes, { isTest }) });
    const maxDetected = changes.reduce((m, c) => (c.detectedAt > m ? c.detectedAt : m), '');
    const status = `${fmtDateKey()} 발송 ${changes.length}건 → ${to}${isTest ? ' (테스트)' : ''}`;
    // 예약 발송일 때만 "여기까지 보냄" 기준을 옮김 (수동 테스트 발송은 다음 예약 발송에 영향 없음)
    if (advances) saveCvMailConfig({ lastSentDetectedAt: maxDetected, lastSentAt: new Date().toISOString(), lastStatus: status });
    logActivity('cvmail-sent', status, { trigger });
    return { sent: true, to, count: changes.length, isTest };
}

app.post('/api/cv-notes/preview-email', requireAdmin, async (req, res) => {
    try {
        res.json({ success: true, ...(await sendCvNoteEmail({ preview: true, testToMe: !!(req.body && req.body.testToMe) })) });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

app.post('/api/cv-notes/send-email', requireAdmin, async (req, res) => {
    try {
        // 수동 발송은 항상 테스트 수신자에게만 (팀 발송은 예약 발송으로만)
        // 기본은 테스트 수신자에게만. toTeam: true 이면 팀(To/Cc)에게 보내고 '여기까지 보냄' 기준을 옮김
        const toTeam = !!(req.body && req.body.toTeam);
        const sinceIso = (!toTeam && req.body && typeof req.body.sinceIso === 'string') ? req.body.sinceIso : null;
        const r = await sendCvNoteEmail({ trigger: 'manual', testToMe: !toTeam, toTeam, sinceIso });
        res.json({ success: !r.skipped || r.reason === 'CV Note 변경 없음 → 발송 안 함', ...r });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

// =====================================================================================
// 새 달 CV NOTE 전량 메일 (MPSyyMM-1 파일이 들어올 때 최초 1회)
// - "-1" 파일은 새 생산월이 추가됨 (예: MPS2611-1 → 3월 추가, MPS2612-1 → 4월 추가)
// - 새 "-1" 파일과 직전 달 마지막 MPS 파일의 생산월을 비교해 새로 생긴 달을 찾고,
//   그 달의 1840 남산 자체 라인 S/O CV Note 전체를 정리해서 보냄
// - 보내는 시점: CV Note가 그 파일이 들어온 뒤 한 번 이상 수집된 다음의 07:00 예약 발송
// - 받는 사람: CV Note 변경 메일과 같음 (테스트 수신자에게만 설정이면 테스트 수신자)
// =====================================================================================
const mpsMonthCache = new Map();

function listMpsFiles() {
    const uploadDir = process.pkg ? path.dirname(process.execPath) : __dirname;
    return fs.readdirSync(uploadDir)
        .map(f => { const m = f.match(/^MPS(\d{2})(\d{2})-(\d+)\.xlsx$/i); return m ? { file: f, ym: Number(m[1] + m[2]), rev: Number(m[3]), path: path.join(uploadDir, f) } : null; })
        .filter(Boolean)
        .sort((a, b) => a.ym - b.ym || a.rev - b.rev);
}

async function getMpsMonths(info) {
    const st = fs.statSync(info.path);
    const key = `${info.file}:${st.mtimeMs}`;
    if (mpsMonthCache.has(key)) return mpsMonthCache.get(key);
    const r = await processMpsFile(fs.readFileSync(info.path), {});
    const months = new Set([...(r.finalResults || []), ...(r.unusedData || [])].map(x => x.Month).filter(Boolean));
    mpsMonthCache.set(key, months);
    return months;
}

// 가장 최근 "-1" 파일 기준 새 달 정보. 반환 { file, newMonths:[], mtimeMs } 또는 null
async function findNewMonthCandidate() {
    const files = listMpsFiles();
    const firsts = files.filter(f => f.rev === 1);
    if (!firsts.length) return null;
    const cur = firsts[firsts.length - 1];
    const mm = cur.ym % 100;
    const label = k => `${((mm - 1 + k) % 12) + 1}월`;
    return { file: cur.file, newMonths: [label(2), label(3)], basis: `${cur.file} 기준 M+2 · M+3`, mtimeMs: fs.statSync(cur.path).mtimeMs };
}

function buildNewMonthCvRows(newMonths) {
    const notes = cvNotes.getCvNotes().notes || {};
    const rows = [];
    const seen = new Set();
    const cached = getOrBuildSapCache('1840');
    for (const r of (cached && cached.rows) || []) {
        const month = r[0] || '', so = String(r[6] || '').trim(), ver = r[8] || '';
        if (!so || seen.has(so) || !newMonths.includes(month) || !isNamsanVer(ver)) continue;
        const modelRaw = String(r[1] || '');
        const material = String(r[2] || '');
        const n = notes[so];
        const serial = r[4] || (n && n.serial) || '';
        // 한 달에 한 번 보내는 새 달 메일은 MC 기종만
        if (classifyDivision(material, modelRaw, serial) !== 'MC') continue;
        seen.add(so);
        const [modelPart, specPart] = modelRaw.split('/');
        rows.push({
            so, month, material, customer: r[3] || '', serial, order: r[5] || '', ver,
            model: (modelPart || material.split('-')[0] || '').trim(),
            spec: (specPart || '').trim(),
            text: n ? n.text || '' : null
        });
    }
    rows.sort((x, y) => x.model.localeCompare(y.model) || x.material.localeCompare(y.material) || (x.serial || '~').localeCompare(y.serial || '~') || x.so.localeCompare(y.so));
    return rows;
}

function buildNewMonthCvHtml(cand, rows, { isTest } = {}) {
    const font = "'Malgun Gothic','맑은 고딕',sans-serif";
    const td = 'padding:8px 10px; border-bottom:1px solid #e2e8f0; color:#0f172a; background:#ffffff; vertical-align:top;';
    const withText = rows.filter(r => r.text);
    const empty = rows.filter(r => r.text === '');
    const missing = rows.filter(r => r.text === null);
    const monthLabel = cand.newMonths.join(', ');
    const serialHtml = r => r.serial
        ? `<div style="font-weight:700;">${escapeHtml(r.serial)}</div>`
        : '<div style="font-weight:700; color:#b45309;">호기 미배정</div>';
    const body = withText.map(r => `<tr>
        <td style="${td} white-space:nowrap;">
            ${serialHtml(r)}
            <div style="color:#64748b; font-size:9pt;">생산오더 ${escapeHtml(r.order || '-')}</div></td>
        <td style="${td} white-space:nowrap;"><div style="font-weight:600;">${escapeHtml(r.so)}</div><div style="color:#64748b; font-size:9pt;">${escapeHtml(r.month)} · Ver ${escapeHtml(r.ver)}</div></td>
        <td style="${td}">
            <div style="font-weight:700;">${escapeHtml(r.model || '-')}</div>
            <div style="color:#334155; font-size:9pt;">${escapeHtml(r.material)}</div>
            ${r.spec ? `<div style="color:#64748b; font-size:8.5pt;">${escapeHtml(r.spec)}</div>` : ''}</td>
        <td style="${td} font-size:9.5pt;">${escapeHtml(r.customer || '-')}</td>
        <td style="${td} font-family:Consolas,${font}; font-size:9.5pt; line-height:1.5; white-space:pre-wrap;">${escapeHtml(r.text)}</td>
    </tr>`).join('');
    const list = arr => arr.map(r => `${escapeHtml(r.serial || ('S/O ' + r.so))}(${escapeHtml(r.model)})`).join(', ');
    const assigned = rows.filter(r => r.serial).length;
    return `<div style="font-family:${font}; font-size:10.5pt; color:#0f172a; max-width:1100px;">
        ${isTest ? '<div style="background:#fef3c7; color:#92400e; padding:6px 10px; border-radius:6px; margin-bottom:10px; font-size:9.5pt;">🧪 테스트 발송입니다 (테스트 수신자에게만 발송).</div>' : ''}
        <div style="font-size:14pt; font-weight:700; margin-bottom:4px;">📝 MPS ${escapeHtml(monthLabel)}${cand.file ? ' 추가' : ''} CV NOTE 작성 내역 (MC)</div>
        <div style="color:#475569; margin-bottom:12px;">${cand.file ? escapeHtml(cand.file) + ' 기준 대상 월' : '대상 월'} <b>${escapeHtml(monthLabel)}</b> · 1840 남산 자체 라인 <b>MC 기종 S/O ${rows.length}건</b> 중 CV Note 작성 <b>${withText.length}건</b> · 미작성 ${empty.length}건${missing.length ? ` · 미수집 ${missing.length}건` : ''} · 호기 배정 ${assigned}건</div>
        <table style="width:100%; border-collapse:collapse; font-size:10pt;">
            <thead><tr style="background:#f1f5f9; color:#334155; text-align:left;">
                <th style="padding:8px 10px;">호기 / 생산오더</th><th style="padding:8px 10px;">S/O</th><th style="padding:8px 10px;">기종 / 완제품 품번 · 사양</th><th style="padding:8px 10px;">고객</th><th style="padding:8px 10px;">CV Note</th>
            </tr></thead>
            <tbody>${body || '<tr><td colspan="5" style="padding:16px; text-align:center; color:#64748b; background:#ffffff;">CV Note가 작성된 S/O가 없습니다.</td></tr>'}</tbody>
        </table>
        ${empty.length ? `<div style="margin-top:12px; font-size:9.5pt; color:#475569;"><b>CV Note 미작성 ${empty.length}건:</b> ${list(empty)}</div>` : ''}
        ${missing.length ? `<div style="margin-top:6px; font-size:9.5pt; color:#94a3b8;"><b>아직 수집되지 않은 S/O ${missing.length}건:</b> ${list(missing)}</div>` : ''}
        <div style="color:#94a3b8; font-size:8.5pt; margin-top:14px; line-height:1.6;">· 기준: ${escapeHtml(cand.basis || '')} · MC 기종만 (컨트롤 사양·시리얼·기종으로 판정)<br>· 호기는 SAP에 배정된 경우만 표시 (계획오더 단계는 "호기 미배정") · SAP 생산계획(ZPPM6680)·CV Note(ZPPM6860_1) · ${new Date().toLocaleString('ko-KR')}</div>
    </div>`;
}

// options: { trigger: 'schedule'|'manual', preview, testToMe, force }
// 월 1회 MC CV NOTE 메일 받는 사람: 본인(테스트 수신자) + 지정 추가 수신자 (팀 메일과 별개)
const NEW_MONTH_EXTRA_TO = 'jimin.lee@dncompany.com';
const NEW_MONTH_EXTRA_CC = 'yoongho@dncompany.com';
// 대상은 1840 남산 자체 라인 MC만 (성주는 이 메일에 넣지 않음)

// options: { trigger: 'schedule'|'manual', preview, months: ['1월'] (수동 지정), toMeOnly }
async function sendNewMonthCvEmail(options = {}) {
    const cfg = getDiffEmailConfig();
    const cv = getCvMailConfig(cfg);
    let cand;
    if (Array.isArray(options.months) && options.months.length) {
        cand = { file: '', newMonths: options.months, basis: '수동 지정', mtimeMs: 0 };
    } else {
        cand = await findNewMonthCandidate();
        if (!cand) return { skipped: true, reason: "MPS '-1' 파일이 없습니다." };
    }
    const rows = buildNewMonthCvRows(cand.newMonths);
    const me = String(cfg.testTo || '').trim();
    const extra = cv.newMonthExtraTo !== undefined ? String(cv.newMonthExtraTo || '').trim() : NEW_MONTH_EXTRA_TO;
    const to = options.toMeOnly ? me : [me, extra].filter(Boolean).join('; ');
    const extraCc = cv.newMonthExtraCc !== undefined ? String(cv.newMonthExtraCc || '').trim() : NEW_MONTH_EXTRA_CC;
    const cc = options.toMeOnly ? '' : extraCc;
    const monthText = cand.newMonths.join('·');
    const subject = cand.file ? `MPS ${monthText} 추가 CV NOTE 작성 내역` : `MPS ${monthText} CV NOTE 작성 내역`;
    if (options.preview) return { preview: true, subject, to, cc, file: cand.file, newMonths: cand.newMonths, count: rows.length, html: buildNewMonthCvHtml(cand, rows, {}) };
    if (options.trigger === 'schedule') {
        if (cv.newMonthSentFor === cand.file) return { skipped: true, reason: `${cand.file} 월 CV NOTE 메일은 이미 보냄` };
        // 파일이 들어온 뒤 CV Note를 한 번 이상 수집했을 때만 (그 전이면 다음 날로 미룸)
        const lastRun = cvNotes.getCvNotes().lastRunAt;
        if (!lastRun || new Date(lastRun).getTime() < cand.mtimeMs) return { skipped: true, reason: `${cand.file} 이후 CV Note 수집 대기` };
        if (rows.length === 0) return { skipped: true, reason: `${monthText} MC S/O가 SAP 생산계획에 아직 없음` };
    }
    if (!to) return { skipped: true, reason: '받는 사람이 비어 있습니다.' };
    await sendOutlookMail({ subject, to, cc, htmlBody: buildNewMonthCvHtml(cand, rows, {}) });
    const status = `${fmtDateKey()} ${cand.file || '수동'} ${monthText} MC CV NOTE ${rows.length}건 → ${to}${cc ? ' (참조 ' + cc + ')' : ''}`;
    if (options.trigger === 'schedule') saveCvMailConfig({ newMonthSentFor: cand.file, newMonthStatus: status });
    logActivity('cv-newmonth-sent', status, { trigger: options.trigger || 'manual' });
    return { sent: true, to, cc, count: rows.length, subject };
}

// 월 지정 수동 발송 (본인에게만)
app.post('/api/cv-notes/month-send', requireAdmin, async (req, res) => {
    try {
        const months = (req.body && Array.isArray(req.body.months) ? req.body.months : []).filter(m => /^(1[0-2]|[1-9])월$/.test(m));
        if (!months.length) return res.status(400).json({ success: false, error: "months 예: ['1월']" });
        res.json({ success: true, ...(await sendNewMonthCvEmail({ trigger: 'manual', months, toMeOnly: true })) });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

// 처음 켤 때: 지금 있는 가장 최근 '-1' 파일은 이미 지난 달로 보고 기준으로만 잡음 (이후 새로 들어오는 '-1' 파일부터 발송)
setTimeout(() => {
    try {
        const cv = getCvMailConfig();
        if (cv.newMonthSentFor === undefined) {
            const firsts = listMpsFiles().filter(f => f.rev === 1);
            const base = firsts.length ? firsts[firsts.length - 1].file : '';
            saveCvMailConfig({ newMonthSentFor: base, newMonthStatus: base ? `${base}까지는 이미 지난 달로 보고 발송 안 함 (기준)` : '' });
            console.log('[CvNewMonth] 기준 파일:', base || '(없음)');
        }
    } catch (e) { console.warn('[CvNewMonth] 기준 설정 실패:', e.message); }
}, 3000);

app.post('/api/cv-notes/new-month-preview', requireAdmin, async (req, res) => {
    try {
        res.json({ success: true, ...(await sendNewMonthCvEmail({ preview: true, testToMe: true })) });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

function getEmailConfigForClient() {
    const cfg = getDiffEmailConfig();
    return {
        ...cfg,
        nextSchedule: getNextScheduleInfo(cfg.schedule || DEFAULT_SCHEDULE_CONFIG),
        currentDataAt: getCurrentDataAt(),
        cvMail: getCvMailConfig(cfg),
        scheduleRuntime
    };
}

app.get('/api/sap-diff/email-config', (req, res) => {
    try {
        res.json({ success: true, config: getEmailConfigForClient() });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

app.post('/api/sap-diff/email-config', requireAdmin, (req, res) => {
    try {
        const b = req.body || {};
        const patch = {};
        const str = v => (typeof v === 'string' ? v.trim() : undefined);
        if (typeof b.autoAfterSync === 'boolean') patch.autoAfterSync = b.autoAfterSync;
        if (typeof b.testMode === 'boolean') patch.testMode = b.testMode;
        if (str(b.testTo) !== undefined) patch.testTo = str(b.testTo);
        if (str(b.to) !== undefined) patch.to = str(b.to);
        if (str(b.cc) !== undefined) patch.cc = str(b.cc);
        if (str(b.adminTo) !== undefined) patch.adminTo = str(b.adminTo);
        if (['mark', 'exclude', 'none'].includes(b.sentMode)) patch.sentMode = b.sentMode;
        if (b.maxBodyRows !== undefined) patch.maxBodyRows = Math.max(20, Math.min(1000, Number(b.maxBodyRows) || 150));
        if (b.holdThreshold !== undefined) patch.holdThreshold = Math.max(50, Math.min(100000, Number(b.holdThreshold) || 800));
        if (typeof b.failureAlert === 'boolean') patch.failureAlert = b.failureAlert;
        if (b.cvMail && typeof b.cvMail === 'object') {
            const cur = getCvMailConfig();
            const cvPatch = {};
            if (typeof b.cvMail.enabled === 'boolean') cvPatch.enabled = b.cvMail.enabled;
            if (typeof b.cvMail.testOnly === 'boolean') cvPatch.testOnly = b.cvMail.testOnly;
            patch.cvMail = { ...cur, ...cvPatch };
        }
        if (b.schedule && typeof b.schedule === 'object') {
            const s = {};
            if (typeof b.schedule.enabled === 'boolean') s.enabled = b.schedule.enabled;
            if (/^([01]\d|2[0-3]):[0-5]\d$/.test(String(b.schedule.time || ''))) s.time = b.schedule.time;
            if (typeof b.schedule.syncBefore === 'boolean') s.syncBefore = b.schedule.syncBefore;
            if (typeof b.schedule.weekdaysOnly === 'boolean') s.weekdaysOnly = b.schedule.weekdaysOnly;
            if (b.schedule.leadMinutes !== undefined) s.leadMinutes = Math.max(10, Math.min(120, Number(b.schedule.leadMinutes) || 25));
            patch.schedule = s;
            // 예약을 새로 켜는 경우 오늘 이미 지난 시각이면 내일부터 실행되도록 표시
            if (s.enabled) {
                const cur = getDiffEmailConfig();
                const sc = { ...cur.schedule, ...s };
                const [hh, mm] = String(sc.time).split(':').map(Number);
                const now = new Date();
                const startAt = new Date(now.getFullYear(), now.getMonth(), now.getDate(), hh, mm - (sc.syncBefore ? (Number(sc.leadMinutes) || 25) : 0), 0, 0);
                if (!cur.schedule.enabled && now > startAt) patch.lastScheduleRunDate = fmtDateKey(now);
            }
        }
        if (patch.testMode === false && !String((patch.to !== undefined ? patch.to : getDiffEmailConfig().to) || '').trim()) {
            return res.status(400).json({ success: false, error: '테스트 모드를 끄려면 팀 수신자(To)를 먼저 입력해 주세요.' });
        }
        saveDiffEmailConfig(patch);
        logActivity('mail-config', `메일/예약 설정 변경: ${Object.keys(patch).join(', ')}`);
        res.json({ success: true, config: getEmailConfigForClient() });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

app.post('/api/sap-diff/reset-sent-history', requireAdmin, (req, res) => {
    try {
        saveSentHistory({});
        logActivity('mail-history-reset', '기발송 이력 초기화');
        res.json({ success: true, message: '기발송 이력이 초기화되었습니다.' });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

// 메일 미리보기 (발송하지 않음)
app.post('/api/sap-diff/preview-email', requireAdmin, (req, res) => {
    try {
        const { baseId, targetId } = req.body || {};
        const prep = prepareSapDiffEmail({ baseId, targetId });
        if (prep.skipped) return res.json({ success: true, skipped: true, reason: prep.reason });
        const rcpt = prep.rcpt;
        res.json({
            success: true,
            subject: prep.subject,
            to: rcpt.to,
            cc: rcpt.cc,
            test: rcpt.isTest,
            held: prep.held,
            holdThreshold: prep.holdThreshold,
            totalRows: prep.changesToSend.length,
            html: prep.htmlBody
        });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

// 지금 발송 (수동) - 수신자는 설정(테스트 모드면 테스트 수신자)을 따름
app.post('/api/sap-diff/send-email', requireAdmin, async (req, res) => {
    try {
        const { baseId, targetId, forceLarge, testToMe } = req.body || {};
        const result = await sendSapDiffEmail({ baseId, targetId, forceLarge: !!forceLarge, testToMe: !!testToMe, trigger: 'manual' });
        res.json({ success: true, ...result, config: getEmailConfigForClient() });
    } catch (e) {
        console.error('[SAP Diff Email] Send error:', e.message);
        res.status(500).json({ success: false, error: e.message });
    }
});

// 작업 이력 (최근 100건)
app.get('/api/activity-log', (req, res) => {
    try {
        let list = [];
        if (fs.existsSync(ACTIVITY_LOG_PATH)) list = JSON.parse(fs.readFileSync(ACTIVITY_LOG_PATH, 'utf8')) || [];
        res.json({ success: true, entries: list.slice(-100).reverse() });
    } catch (e) {
        res.status(500).json({ success: false, error: e.message });
    }
});

// 서버 종료 API (관리자 전용)
app.post('/api/shutdown', requireAdmin, (req, res) => {
    console.log('[api] Shutdown requested by admin. Exiting...');
    // 자동 재시작 감시기(server_watchdog.bat)가 다시 켜지 않도록 종료 플래그 기록
    try {
        const stopFlag = path.join(process.pkg ? path.dirname(process.execPath) : __dirname, 'sap_cache', 'server.stop');
        fs.mkdirSync(path.dirname(stopFlag), { recursive: true });
        fs.writeFileSync(stopFlag, new Date().toISOString(), 'utf8');
    } catch (e) {}
    logActivity('server-stop', '관리자가 서버 종료');
    res.json({ success: true, message: 'Server is shutting down...' });
    setTimeout(() => {
        process.exit(0);
    }, 1000);
});

// Multer & General Error Handler
app.use((err, req, res, next) => {
    if (err instanceof multer.MulterError) {
        console.error('[Multer Error]', err);
        return res.status(400).json({ success: false, error: `파일 업로드 오류: ${err.message} (${err.code})` });
    }
    console.error('[Global Error]', err);
    res.status(500).json({ success: false, error: `서버 내부 오류: ${err.message}` });
});

let logClients = [];
app.get('/api/logs', (req, res) => {
    res.setHeader('Content-Type', 'text/event-stream');
    res.setHeader('Cache-Control', 'no-cache');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders();
    const sendLog = (data) => res.write(`data: ${JSON.stringify(data)}\n\n`);
    logClients.push(sendLog);
    req.on('close', () => logClients = logClients.filter(c => c !== sendLog));
});

function broadcastLog(msg) {
    logClients.forEach(client => client({ msg, time: new Date().toLocaleTimeString() }));
}

const server = app.listen(PORT, '0.0.0.0', () => {
    console.log(`MPS Server LIVE on Port ${PORT}`);
    // Pre-warm SAP cache asynchronously right after server starts
    setTimeout(() => {
        try {
            ['1842', '1840', 'component_1842', 'component_1840'].forEach(t => {
                try { getOrBuildSapCache(t); } catch (e) {}
            });
            componentHistory.ensureRegistry();
            try { newParts.updateNewPartList(); } catch (e) { console.warn('[NewParts]', e.message); }
            getConfiguredAdminPin(); // 관리자 PIN을 preferences.json 으로 1회 이관
            compressOldSnapshots();  // 과거 스냅샷 gzip 압축 (디스크 절감)
        } catch (e) {}
    }, 100);
});

server.on('error', (err) => {
    console.error(`[CRITICAL] Server failed to start: ${err.message}`);
    process.exit(1);
});

// 이벤트 루프 강제 유지용 (서버 상시 대기 모드)
setInterval(() => {
    if (!server.listening) {
        console.log('Server not listening, exiting...');
        process.exit(1);
    }
}, 60000);

// [상시 유지 모드] 컴퓨터를 오래 켜두거나 브라우저 탭이 절전 모드로 전환되어도
// 백그라운드 서버가 스스로 꺼지지 않고 상시 연결을 유지합니다.
// (서버 수동 종료는 대시보드의 '서버 종료' 버튼 또는 배치 파일 실행 시 자동 정리됩니다)

